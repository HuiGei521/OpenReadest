import { partialMD5 } from './md5';
import { getBaseFilename } from './path';
import { detectLanguage } from './lang';

interface Metadata {
  bookTitle: string;
  author: string;
  language: string;
  identifier: string;
}

interface Chapter {
  title: string;
  html: string;
  text: string;
}

interface Docx2EpubOptions {
  file: File;
  // 书名用的文件名，由调用方解码后传入（不重新包 File，见 txt.ts 里的说明）
  filename?: string;
  author?: string;
  language?: string;
}

interface ConversionResult {
  file: File;
  bookTitle: string;
  chapterCount: number;
  language: string;
}

const zipWriteOptions = {
  lastAccessDate: new Date(0),
  lastModDate: new Date(0),
};

const PARAGRAPHS_PER_CHAPTER = 150;

// Files received through the iOS share sheet / WeChat often arrive with a
// percent-encoded name such as `%5B%E8%80%85%5D.docx`. Using that verbatim ends
// up in the book title and in the local storage path, which then fails to
// resolve on reopen, so normalise it once here.
export const safeDecodeFilename = (name: string): string => {
  if (!name || !/%[0-9A-Fa-f]{2}/.test(name)) return name;
  try {
    return decodeURIComponent(name);
  } catch {
    return name;
  }
};

// 网上下来的「.docx」经常只是改了后缀：实际是网页（HTML）、RTF，甚至纯文本。
// 先看文件头判断真实容器，再决定用哪条转换路径，避免直接报 missing zip header。
export type ContainerKind = 'docx' | 'doc' | 'rtf' | 'html' | 'text' | 'unknown';

const decodeBytes = (bytes: Uint8Array): string => {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(bytes);
    } catch {
      return new TextDecoder('utf-8').decode(bytes);
    }
  }
};

// RTF 里的中文是 `\'b0\'a1` 这种按字节转义的，连续的十六进制串必须整体按 GBK 解码
const rtfToPlainText = (rtf: string): string => {
  let out = rtf.replace(/(?:\\'[0-9a-fA-F]{2})+/g, (run) => {
    const bytes = new Uint8Array((run.match(/[0-9a-fA-F]{2}/g) || []).map((h) => parseInt(h, 16)));
    return `\u0000${decodeBytes(bytes)}\u0000`;
  });
  // 丢弃 \* 目标组，以及字体表/样式表/图片这类不产生正文的组
  out = out.replace(
    /\{\\(?:\*|fonttbl|colortbl|stylesheet|info|pict|header|footer|headerl|headerr|footerl|footerr|listtable|listoverridetable|rsidtbl|generator|xmlnstbl|filetbl|revtbl|themedata|datastore)\b[\s\S]*?\}/g,
    '',
  );
  out = out.replace(/\\par[d]?\b/g, '\n');
  out = out.replace(/\\line\b/g, '\n');
  out = out.replace(/\\tab\b/g, '\t');
  out = out.replace(/\\u(-?\d+)\s?\??/g, (_m, code: string) => {
    const n = Number(code);
    return String.fromCharCode(n < 0 ? n + 65536 : n);
  });
  out = out.replace(/\\[a-zA-Z]+-?\d*\s?/g, '');
  out = out.replace(/\\[^a-zA-Z]/g, '');
  out = out.replace(/[{}]/g, '');
  out = out.replace(/\u0000/g, '');
  return out.replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
};

const htmlToPlainText = (html: string): string => {
  let out = html.replace(/<(script|style)[\s\S]*?<\/\1>/gi, '');
  out = out.replace(/<br\s*\/?>/gi, '\n');
  out = out.replace(/<\/(p|div|h[1-6]|li|tr|section|article)>/gi, '\n');
  out = out.replace(/<[^>]+>/g, '');
  out = out
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#(\d+);/g, (_m, d: string) => String.fromCharCode(Number(d)))
    .replace(/&#x([0-9a-f]+);/gi, (_m, h: string) => String.fromCharCode(parseInt(h, 16)))
    .replace(/&amp;/gi, '&');
  return out.replace(/\r/g, '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
};

export const detectContainer = async (file: File): Promise<ContainerKind> => {
  const head = new Uint8Array(await file.slice(0, 8).arrayBuffer());
  if (head[0] === 0x50 && head[1] === 0x4b) return 'docx';
  if (head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0) return 'doc';
  const sample = new Uint8Array(await file.slice(0, 600).arrayBuffer());
  // 去掉 UTF-8 / UTF-16 BOM 的原始字节，否则开头的 «ï»¿» 会让下面的判别全部失效
  let offset = 0;
  if (sample[0] === 0xef && sample[1] === 0xbb && sample[2] === 0xbf) offset = 3;
  else if ((sample[0] === 0xff && sample[1] === 0xfe) || (sample[0] === 0xfe && sample[1] === 0xff))
    offset = 2;
  const body = sample.subarray(offset);
  const ascii = String.fromCharCode(...Array.from(body)).replace(/^[\s\u0000]+/, '');
  if (ascii.startsWith('{\\rtf')) return 'rtf';
  if (/^<(\?xml|!doctype|html|head|body|meta|table|div|p[\s>])/i.test(ascii)) return 'html';
  const printable =
    sample.filter((b) => b === 9 || b === 10 || b === 13 || (b >= 32 && b !== 127)).length /
    Math.max(sample.length, 1);
  if (printable > 0.9) return 'text';
  return 'unknown';
};

export const extractPlainText = async (
  file: File,
  kind: Extract<ContainerKind, 'rtf' | 'html'>,
): Promise<string> => {
  const raw = decodeBytes(new Uint8Array(await file.arrayBuffer()));
  return kind === 'rtf' ? rtfToPlainText(raw) : htmlToPlainText(raw);
};

// Sniff the container format instead of trusting the extension: share-sheet
// copies can lose it, and a renamed `.doc` must not be fed to mammoth.
// A bare zip header is not enough — the EPUB produced by the txt/markdown
// converter is a zip too, so the entry list has to be inspected.
export const looksLikeDocx = async (file: File): Promise<boolean> => {
  try {
    const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
    if (!(head[0] === 0x50 && head[1] === 0x4b && head[2] === 0x03 && head[3] === 0x04)) {
      return false;
    }
    const { configure, ZipReader, BlobReader } = await import('@zip.js/zip.js');
    configure({ useWebWorkers: false });
    const reader = new ZipReader(new BlobReader(file));
    const names = (await reader.getEntries()).map((entry) => entry.filename);
    await reader.close();
    return names.includes('word/document.xml') && !names.includes('META-INF/container.xml');
  } catch {
    return false;
  }
};

// mammoth emits HTML, but EPUB content documents are parsed as XML: stray
// `<br>`, `<img>` without the slash and `&nbsp;` (undefined in XHTML) make the
// whole chapter fail to parse, which the reader reports as a broken book.
export const sanitizeHtml = (html: string): string =>
  html
    .replace(/&nbsp;/g, '&#160;')
    .replace(/\u00a0/g, '&#160;')
    .replace(/<br\s*\/?>/gi, '<br/>')
    .replace(/<hr\s*\/?>/gi, '<hr/>')
    .replace(/<img([^>]*?)\s*\/?>/gi, '<img$1/>')
    .replace(/&(?!(?:[a-zA-Z][a-zA-Z0-9]{1,31}|#\d{1,7}|#x[0-9a-fA-F]{1,6});)/g, '&amp;');

// mammoth is published as a CommonJS module (`export =`), so the default export
// shape differs between bundlers; normalise it once here.
type MammothModule = typeof import('mammoth');
const loadMammoth = async (): Promise<MammothModule> => {
  const mod = (await import('mammoth')) as unknown as MammothModule & { default?: MammothModule };
  return (mod.default ?? mod) as MammothModule;
};

const escapeXml = (str: string) => {
  if (!str) return '';
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
};

// Strip every tag so the plain text can be used for language detection and TOC
// titles; entities left behind are harmless for both purposes.
const stripTags = (html: string) => html.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();

// 盗版站点在正文里塞的防采集噪声：随机 ASCII 串和站名水印。
// 按「单字母词占比 / 数字标点混排」识别，正常英文句子不会被误删。
const URL_JUNK =
  /_?\s*(?:https?:\/\/)?(?:www\.[A-Za-z0-9.\-]{2,40}|[A-Za-z0-9-]+\.(?:vip|com|net|org|cc|me|xyz|top|info|shop|club))\b/gi;
const JUNK_RUN = /[!-~ ]{4,}/g;
const SENTINEL = '\u0000';

// 盗版站点塞进正文的站名水印。站点名一律整段删掉（出现在任何位置都是水印）；
// 通用词只在段落首尾、且与标点/空格相邻时删，避免误伤「书屋」「公众号」这类正文用词。
const BRAND_WATERMARKS = ['帅同社区', '帅同书吧', '帅同社区备用', '帅同'];
const GENERIC_WATERMARKS = [
  '书屋',
  '小说网',
  '文学网',
  '书友群',
  '公众号',
  '最新章节',
  '无弹窗',
  '手打',
  '精校',
  '免费阅读',
  '更新最快',
  '一秒记住',
];

const stripWatermarks = (text: string): string => {
  let out = text;
  for (const brand of BRAND_WATERMARKS) {
    out = out.split(brand).join('');
  }
  for (const word of GENERIC_WATERMARKS) {
    out = out.replace(
      new RegExp(`^[\\s\\[【(（|\\-]*${word}[\\s\\]】)）|\\-，,。.、:：]*`),
      '',
    );
    out = out.replace(
      new RegExp(`[\\s\\[【(（|\\-，,。.、:：]*${word}[\\s\\]】)）|\\-]*$`),
      '',
    );
  }
  return out;
};

const isJunkRun = (run: string): boolean => {
  const tokens = run.match(/[A-Za-z0-9]+/g) || [];
  const digits = (run.match(/[0-9]/g) || []).length;
  const puncts = (run.match(/[;:|\\()+\-*"'\/,.?!}{[\]]/g) || []).length;
  const density = (digits + puncts) / Math.max(run.length, 1);
  // 只剩标点的短片段，如 `[……]` / `* * *`
  if (tokens.length === 0) return puncts >= 2 && run.trim().length <= 8;
  // 随机串的典型特征：大量单字母「词」被空格或标点隔开
  if (tokens.length >= 3) {
    const singles = tokens.filter((t) => t.length === 1).length;
    if (singles / tokens.length >= 0.5) return true;
  }
  // 短片段里数字和标点混杂，如 `s6 T:`、`4 }*`
  if (run.length <= 16 && digits >= 1 && puncts >= 2) return true;
  // 符号密度极高。正常英文句子约 0.15，随机串通常在 0.4 以上
  if (density >= 0.4 && puncts >= 3) return true;
  return false;
};

export const cleanNoise = (text: string): string => {
  // 早期版本要求「文本里必须含中文」才清洗，结果单独成段的全 ASCII 噪声行
  // （如 `4 }* y. s6 T: E) t.|' X. H' g`）直接被跳过。规则本身按签名识别，
  // 不需要中文前提，正常英文句子不会命中。
  if (!text) return text;
  const cleaned = text
    .replace(URL_JUNK, SENTINEL)
    .replace(JUNK_RUN, (run) => (isJunkRun(run) ? SENTINEL : run))
    .replace(new RegExp(`${SENTINEL}[\\s]*[\\u4e00-\\u9fff]{2,8}(?=[\\s]*$)`), SENTINEL)
    .split(SENTINEL)
    .join('')
    .replace(/[ \t]{2,}/g, ' ');
  // 水印放在最后处理，这样「噪声串 + 站名」同段时能一起清干净
  return stripWatermarks(cleaned).replace(/[ \t]{2,}/g, ' ').trim();
};

export const cleanHtml = (html: string): string =>
  html.replace(
    /<(p|li|h[1-6]|td|th)([^>]*)>([\s\S]*?)<\/\1>/g,
    (_m, tag: string, attrs: string, inner: string) => {
      let body = inner.replace(URL_JUNK, ' ');
      body = body.replace(/[!-~ ]{6,}(?:<[^>]+>)*[\u4e00-\u9fff]{2,8}\s*$/, '');
      body = body
        .split(/(<[^>]+>)/)
        .map((part) => (part.startsWith('<') ? part : cleanNoise(part)))
        .join('');
      body = body.replace(/(<[^>]+>)\s*(?=<\/)/g, '$1');
      return `<${tag}${attrs}>${body}</${tag}>`;
    },
  );

// Word's "Heading 1"/"Heading 2" styles are mapped by mammoth to <h1>/<h2>, so
// those become the chapter boundaries. Documents written without heading styles
// fall back to fixed-size paragraph chunks, which still keeps a huge single
// xhtml file from being produced.
export class DocxToEpubConverter {
  public async convert(options: Docx2EpubOptions): Promise<ConversionResult> {
    const { file: docxFile, author: providedAuthor, language: providedLanguage } = options;

    const mammoth = await loadMammoth();
    const arrayBuffer = await docxFile.arrayBuffer();
    const head = new Uint8Array(arrayBuffer.slice(0, 4));
    if (head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0) {
      throw new Error(
        'This is a legacy .doc (Word 97-2003) file. Open it in Word/WPS and save as .docx.',
      );
    }
    if (!(head[0] === 0x50 && head[1] === 0x4b)) {
      throw new Error('Not a valid .docx file (missing zip header); the file may be corrupted.');
    }
    const converted = await mammoth.convertToHtml({ arrayBuffer });
    const raw = sanitizeHtml((converted.value || '').trim());
    let html = '';
    try {
      html = cleanHtml(raw);
    } catch (error) {
      // 清洗出错绝不能连累整本书：退回未清洗的 HTML，宁可留噪声也别空白
      console.warn('Failed to clean docx html, falling back to raw html:', error);
      html = raw;
    }
    // 清洗规则如果把这本当真吃空了（比如整篇都是被判成噪声的行），同样退回原始内容
    if (!html || !stripTags(html)) {
      if (stripTags(raw)) console.warn('Cleaning removed all text, falling back to raw html');
      html = raw;
    }
    if (!html || !stripTags(html)) {
      throw new Error(
        `No readable text found in the document (${converted.value?.length ?? 0} chars were extracted).`,
      );
    }

    const bookTitle = safeDecodeFilename(
      getBaseFilename(options.filename || docxFile.name || 'book.docx'),
    );
    const chapters = this.splitChapters(html, bookTitle);
    const sample = chapters
      .map((chapter) => chapter.text)
      .join('\n')
      .slice(0, 4096);
    const language = providedLanguage || detectLanguage(sample) || 'zh';
    const metadata: Metadata = {
      bookTitle,
      author: providedAuthor || '',
      language,
      identifier: await partialMD5(docxFile),
    };

    const blob = await this.createEpub(chapters, metadata);
    return {
      file: new File([blob], `${bookTitle}.epub`),
      bookTitle,
      chapterCount: chapters.length,
      language,
    };
  }

  private splitChapters(html: string, fallbackTitle: string): Chapter[] {
    const headingRegex = /<h([1-2])[^>]*>([\s\S]*?)<\/h\1>/gi;
    const marks: { index: number; title: string }[] = [];
    let match: RegExpExecArray | null;
    while ((match = headingRegex.exec(html)) !== null) {
      marks.push({ index: match.index, title: stripTags(match[2] ?? '') });
    }

    if (marks.length === 0) {
      return this.splitByParagraphs(html, fallbackTitle);
    }

    const chapters: Chapter[] = [];
    const preface = html.slice(0, marks[0]!.index).trim();
    if (stripTags(preface)) {
      chapters.push({ title: fallbackTitle, html: preface, text: stripTags(preface) });
    }

    for (let i = 0; i < marks.length; i++) {
      const start = marks[i]!.index;
      const end = i + 1 < marks.length ? marks[i + 1]!.index : html.length;
      const body = html.slice(start, end).trim();
      if (!stripTags(body)) continue;
      chapters.push({
        title: marks[i]!.title || `${fallbackTitle} ${i + 1}`,
        html: body,
        text: stripTags(body),
      });
    }

    return chapters.length > 0 ? chapters : this.splitByParagraphs(html, fallbackTitle);
  }

  private splitByParagraphs(html: string, fallbackTitle: string): Chapter[] {
    const paragraphs = html.split(/(?<=<\/p>)/i).filter((part) => part.trim());
    if (paragraphs.length === 0) {
      return [{ title: fallbackTitle, html: `<p>${html}</p>`, text: stripTags(html) }];
    }

    const chapters: Chapter[] = [];
    for (let i = 0; i < paragraphs.length; i += PARAGRAPHS_PER_CHAPTER) {
      const chunk = paragraphs.slice(i, i + PARAGRAPHS_PER_CHAPTER).join('').trim();
      if (!chunk) continue;
      const title = `${fallbackTitle} ${chapters.length + 1}`;
      chapters.push({ title, html: chunk, text: stripTags(chunk) });
    }
    return chapters;
  }

  private async createEpub(chapters: Chapter[], metadata: Metadata): Promise<Blob> {
    const { BlobWriter, TextReader, ZipWriter } = await import('@zip.js/zip.js');
    const { bookTitle, author, language, identifier } = metadata;

    const zipWriter = new ZipWriter(new BlobWriter('application/epub+zip'), {
      extendedTimestamp: false,
    });
    await zipWriter.add('mimetype', new TextReader('application/epub+zip'), {
      ...zipWriteOptions,
      level: 0,
    });

    const containerXml = `<?xml version="1.0" encoding="UTF-8"?>
    <container xmlns="urn:oasis:names:tc:opendocument:xmlns:container" version="1.0">
      <rootfiles>
        <rootfile full-path="content.opf" media-type="application/oebps-package+xml"/>
      </rootfiles>
    </container>`.trim();
    await zipWriter.add('META-INF/container.xml', new TextReader(containerXml), zipWriteOptions);

    let navPoints = '';
    for (let i = 0; i < chapters.length; i++) {
      const id = `chapter${i + 1}`;
      navPoints +=
        `<navPoint id="navPoint-${id}" playOrder="${i + 1}">\n` +
        `<navLabel><text>${escapeXml(chapters[i]!.title)}</text></navLabel>\n` +
        `<content src="./OEBPS/${id}.xhtml" />\n` +
        `</navPoint>\n`;
    }

    const tocNcx = `<?xml version="1.0" encoding="UTF-8"?>
    <ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
      <head>
        <meta name="dtb:uid" content="book-id" />
        <meta name="dtb:depth" content="1" />
        <meta name="dtb:totalPageCount" content="0" />
        <meta name="dtb:maxPageNumber" content="0" />
      </head>
      <docTitle>
        <text>${escapeXml(bookTitle)}</text>
      </docTitle>
      <docAuthor>
        <text>${escapeXml(author)}</text>
      </docAuthor>
      <navMap>
        ${navPoints}
      </navMap>
    </ncx>`.trim();
    await zipWriter.add('toc.ncx', new TextReader(tocNcx), zipWriteOptions);

    const manifest = chapters
      .map(
        (_, index) =>
          `<item id="chap${index + 1}" href="OEBPS/chapter${index + 1}.xhtml" media-type="application/xhtml+xml"/>`,
      )
      .join('\n');
    const spine = chapters.map((_, index) => `<itemref idref="chap${index + 1}"/>`).join('\n');

    const css = `
      body { line-height: 1.6; font-size: 1em; font-family: 'Arial', sans-serif; text-align: justify; }
      p { text-indent: 2em; margin: 0 0 0.4em 0; }
      img { max-width: 100%; height: auto; }
      table { max-width: 100%; border-collapse: collapse; }
      td, th { border: 1px solid #ccc; padding: 0.2em 0.4em; }
    `;
    await zipWriter.add('style.css', new TextReader(css), zipWriteOptions);

    for (let i = 0; i < chapters.length; i++) {
      const chapter = chapters[i]!;
      const lang = detectLanguage(chapter.text) || language;
      const chapterContent = `<?xml version="1.0" encoding="UTF-8"?>
        <!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.1//EN" "http://www.w3.org/TR/xhtml11/DTD/xhtml11.dtd">
        <html xmlns="http://www.w3.org/1999/xhtml" lang="${lang}" xml:lang="${lang}">
          <head>
            <meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>
            <title>${escapeXml(chapter.title)}</title>
            <link rel="stylesheet" type="text/css" href="../style.css"/>
          </head>
          <body>${chapter.html}</body>
        </html>`.trim();
      await zipWriter.add(
        `OEBPS/chapter${i + 1}.xhtml`,
        new TextReader(chapterContent),
        zipWriteOptions,
      );
    }

    const contentOpf = `<?xml version="1.0" encoding="UTF-8"?>
      <package xmlns="http://www.idpf.org/2007/opf" unique-identifier="book-id" version="2.0">
        <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
          <dc:title>${escapeXml(bookTitle)}</dc:title>
          <dc:language>${language}</dc:language>
          <dc:creator>${escapeXml(author)}</dc:creator>
          <dc:identifier id="book-id">${identifier}</dc:identifier>
        </metadata>
        <manifest>
          ${manifest}
          <item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
          <item id="css" href="style.css" media-type="text/css"/>
        </manifest>
        <spine toc="ncx">
          ${spine}
        </spine>
      </package>`.trim();
    await zipWriter.add('content.opf', new TextReader(contentOpf), zipWriteOptions);

    return await zipWriter.close();
  }
}