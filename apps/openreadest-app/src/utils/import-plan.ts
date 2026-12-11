import { getBaseFilename } from './path';
import { detectContainer, looksLikeDocx, safeDecodeFilename } from './docx';

// How a dropped file should be turned into something DocumentLoader can open.
// Kept as a pure planning step so the routing can be unit-tested without the
// whole AppService/filesystem stack.
export type ImportPlan =
  // 原生格式（epub/pdf/mobi/cbz/fb2…），DocumentLoader 直接解析
  | { action: 'native' }
  // 需要先转 EPUB
  | {
      action: 'convert';
      // 书名用的文件名（已解码）
      filename: string;
      source: 'txt' | 'docx' | 'extracted';
      // source === 'extracted' 时说明原文容器
      extract?: 'rtf' | 'html';
    }
  // 明确不支持/无法读取，消息直接展示给用户
  | { action: 'reject'; message: string };

export const EMPTY_FILE_MESSAGE =
  'The file is empty (0 bytes), so there is nothing to read. Re-download it — an unfinished download or an iCloud placeholder looks exactly like this.';

const LEGACY_DOC_MESSAGE =
  'This is a legacy .doc (Word 97-2003) file. Open it in Word/WPS and save as .docx.';

const asTxtName = (filename: string) => `${getBaseFilename(filename)}.txt`;

export const planBookImport = async (file: File, rawFilename: string): Promise<ImportPlan> => {
  // 文件名可能带着百分号编码（`%5B%E8%80%85%5D.docx`），统一在这里解码一次，
  // 免得调用方忘记处理，最后把编码串当书名。
  const filename = safeDecodeFilename(rawFilename);
  if (!file) return { action: 'reject', message: EMPTY_FILE_MESSAGE };
  const size = typeof file.size === 'number' ? file.size : undefined;
  if (size === 0) return { action: 'reject', message: EMPTY_FILE_MESSAGE };

  if (/\.txt$/i.test(filename)) return { action: 'convert', filename, source: 'txt' };
  // .md / .epub 自身就是可读容器，不能再进 docx 分支
  if (/\.(md|epub)$/i.test(filename)) return { action: 'native' };

  const namedDocx = /\.docx$/i.test(filename);
  if (!namedDocx && !(await looksLikeDocx(file))) return { action: 'native' };

  const kind = await detectContainer(file);
  switch (kind) {
    case 'docx':
      return { action: 'convert', filename, source: 'docx' };
    case 'doc':
      return { action: 'reject', message: LEGACY_DOC_MESSAGE };
    case 'rtf':
      return {
        action: 'convert',
        filename: asTxtName(filename),
        source: 'extracted',
        extract: 'rtf',
      };
    case 'html':
      return {
        action: 'convert',
        filename: asTxtName(filename),
        source: 'extracted',
        extract: 'html',
      };
    case 'text':
      // 只是改了个后缀的纯文本：保留原始字节，让编码探测决定 GBK/BIG5
      return { action: 'convert', filename: asTxtName(filename), source: 'txt' };
    default: {
      const head = new Uint8Array(await file.slice(0, 8).arrayBuffer());
      const hex = Array.from(head)
        .map((b) => b.toString(16).padStart(2, '0'))
        .join(' ');
      return {
        action: 'reject',
        message: `Unrecognized file format for a .docx file (header: ${hex || 'none'}, ${file.size} bytes). The file is not a Word document.`,
      };
    }
  }
};
