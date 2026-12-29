import JSZip from 'jszip';
import * as Y from 'yjs';
import {
  type DocType,
  type ImportWarning,
  type SheetCellData,
  UniverYjsModel,
  YDOC_ROOTS,
  initializeUnifiedYDoc,
} from '@online-office/shared-schema';
import { parseDocxHighFidelity } from './docx-importer.js';
import {
  type StoreMediaAssetFn,
  populateSlideYDocFromPptxHighFidelity,
} from './pptx-importer.js';
import { populateSheetYDocFromXlsxHighFidelity } from './xlsx-importer.js';

export interface ImportedFileStats {
  fileName: string;
  extension: string;
  byteSize: number;
  summary: string;
  warnings: ImportWarning[];
}

export const MAX_UPLOAD_BINARY_BYTES = 35 * 1024 * 1024;
export const MAX_ZIP_ENTRIES = 2500;
export const MAX_ZIP_UNCOMPRESSED_BYTES = 120 * 1024 * 1024;

const LEGACY_FORMAT_HINTS: Record<string, string> = {
  '.doc': '.docx',
  '.xls': '.xlsx',
  '.ppt': '.pptx',
  '.wps': '.docx',
  '.et': '.xlsx',
  '.dps': '.pptx',
  '.rtf': '.docx',
  '.odt': '.docx',
  '.ods': '.xlsx',
  '.odp': '.pptx',
};

const EXTENSION_TO_DOC_TYPE: Record<string, DocType> = {
  '.docx': 'doc',
  '.docm': 'doc',
  '.dotx': 'doc',
  '.dotm': 'doc',
  '.md': 'doc',
  '.markdown': 'doc',
  '.txt': 'doc',
  '.html': 'doc',
  '.htm': 'doc',
  '.xlsx': 'sheet',
  '.xlsm': 'sheet',
  '.xltx': 'sheet',
  '.xltm': 'sheet',
  '.csv': 'sheet',
  '.tsv': 'sheet',
  '.pptx': 'slide',
  '.pptm': 'slide',
  '.potx': 'slide',
  '.potm': 'slide',
  '.pdf': 'pdf',
};

const OOXML_WORD_EXTS = new Set(['.docx', '.docm', '.dotx', '.dotm']);
const OOXML_SHEET_EXTS = new Set(['.xlsx', '.xlsm', '.xltx', '.xltm']);
const OOXML_SLIDE_EXTS = new Set(['.pptx', '.pptm', '.potx', '.potm']);

export function getFileExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx >= 0 ? fileName.slice(idx).toLowerCase() : '';
}

export function stripFileExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx > 0 ? fileName.slice(0, idx) : fileName;
}

export function guessMimeTypeForFileName(fileName: string, docType?: DocType): string {
  const ext = getFileExtension(fileName);
  const byExt: Record<string, string> = {
    '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.docm': 'application/vnd.ms-word.document.macroEnabled.12',
    '.dotx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
    '.dotm': 'application/vnd.ms-word.template.macroEnabled.12',
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12',
    '.xltx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
    '.xltm': 'application/vnd.ms-excel.template.macroEnabled.12',
    '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    '.pptm': 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
    '.potx': 'application/vnd.openxmlformats-officedocument.presentationml.template',
    '.potm': 'application/vnd.ms-powerpoint.template.macroEnabled.12',
    '.pdf': 'application/pdf',
    '.csv': 'text/csv; charset=utf-8',
    '.tsv': 'text/tab-separated-values; charset=utf-8',
    '.md': 'text/markdown; charset=utf-8',
    '.markdown': 'text/markdown; charset=utf-8',
    '.html': 'text/html; charset=utf-8',
    '.htm': 'text/html; charset=utf-8',
    '.txt': 'text/plain; charset=utf-8',
  };
  if (byExt[ext]) return byExt[ext];
  if (docType === 'pdf') return 'application/pdf';
  if (docType === 'slide') return byExt['.pptx'];
  if (docType === 'sheet') return byExt['.xlsx'];
  if (docType === 'doc') return byExt['.docx'];
  return 'application/octet-stream';
}

export function detectDocTypeFromFileName(fileName: string): DocType {
  const ext = getFileExtension(fileName);
  if (LEGACY_FORMAT_HINTS[ext]) {
    throw Object.assign(
      new Error(
        `暂不支持 ${ext} 格式，请在本地 Office / WPS 中另存为 ${LEGACY_FORMAT_HINTS[ext]} 后再上传`,
      ),
      { statusCode: 400 },
    );
  }
  const detected = EXTENSION_TO_DOC_TYPE[ext];
  if (!detected) {
    throw Object.assign(
      new Error(
        `暂不支持 ${ext || '无扩展名'} 格式，当前支持：Word（.docx/.docm/.dotx/.md/.txt/.html）、Excel（.xlsx/.xlsm/.xltx/.csv/.tsv）、PPT（.pptx/.pptm/.potx）、PDF（.pdf）`,
      ),
      { statusCode: 400 },
    );
  }
  return detected;
}

export function stripBase64DataUrlPrefix(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.startsWith('data:')) {
    const comma = trimmed.indexOf(',');
    if (comma >= 0) return trimmed.slice(comma + 1).trim();
  }
  return trimmed;
}

export interface SniffUploadResult {
  effectiveFormat: 'ooxml' | 'pdf' | 'html-fallback' | 'text' | 'delimited';
  warnings: ImportWarning[];
}

function isOle2Magic(buf: Buffer): boolean {
  return (
    buf.length >= 8 &&
    buf[0] === 0xd0 &&
    buf[1] === 0xcf &&
    buf[2] === 0x11 &&
    buf[3] === 0xe0 &&
    buf[4] === 0xa1 &&
    buf[5] === 0xb1 &&
    buf[6] === 0x1a &&
    buf[7] === 0xe1
  );
}

function isZipMagic(buf: Buffer): boolean {
  return (
    buf.length >= 4 &&
    buf[0] === 0x50 &&
    buf[1] === 0x4b &&
    (buf[2] === 0x03 || buf[2] === 0x05 || buf[2] === 0x07) &&
    (buf[3] === 0x04 || buf[3] === 0x06 || buf[3] === 0x08)
  );
}

function containsOle2EncryptedMarker(buf: Buffer): boolean {
  const sample = buf.subarray(0, Math.min(buf.length, 256 * 1024));
  const utf16 = sample.toString('utf16le');
  if (utf16.includes('EncryptedPackage') || utf16.includes('EncryptionInfo')) return true;
  const latin1 = sample.toString('latin1');
  return latin1.includes('EncryptedPackage') || latin1.includes('EncryptionInfo');
}

function looksLikeHtmlOrMhtml(buf: Buffer): boolean {
  const head = decodeTextBuffer(buf.subarray(0, Math.min(buf.length, 4096))).trimStart().toLowerCase();
  return (
    head.startsWith('<!doctype html') ||
    head.startsWith('<html') ||
    head.startsWith('<head') ||
    head.startsWith('<body') ||
    head.startsWith('<table') ||
    (head.startsWith('mime-version:') && head.includes('text/html')) ||
    (head.startsWith('<?xml') && (head.includes('urn:schemas-microsoft-com:office:word') || head.includes('<html')))
  );
}

export function sniffAndValidateUploadBuffer(
  fileName: string,
  buffer: Buffer,
  docType: DocType,
): SniffUploadResult {
  if (!buffer || buffer.byteLength === 0) {
    throw Object.assign(new Error(`文件「${fileName}」为空文件（0 字节），无法解析导入`), {
      statusCode: 400,
    });
  }
  if (buffer.byteLength > MAX_UPLOAD_BINARY_BYTES) {
    throw Object.assign(
      new Error(
        `文件「${fileName}」超过 ${Math.round(MAX_UPLOAD_BINARY_BYTES / (1024 * 1024))}MB 限制，请压缩后重新上传`,
      ),
      { statusCode: 413 },
    );
  }

  const ext = getFileExtension(fileName);
  if (docType === 'pdf') {
    const head = buffer.subarray(0, 1024).toString('latin1');
    if (!head.includes('%PDF-')) {
      throw Object.assign(new Error('上传的文件不是有效的 PDF 文档（文件头缺少 %PDF- 标识）'), {
        statusCode: 400,
      });
    }
    return { effectiveFormat: 'pdf', warnings: [] };
  }

  const isOoxmlExt =
    OOXML_WORD_EXTS.has(ext) || OOXML_SHEET_EXTS.has(ext) || OOXML_SLIDE_EXTS.has(ext);
  if (isOoxmlExt) {
    if (isOle2Magic(buffer)) {
      if (containsOle2EncryptedMarker(buffer)) {
        throw Object.assign(
          new Error(
            '检测到该 Office 文件已设置打开密码或被企业加密保护（EncryptedPackage），请先在 Office / WPS 中解除密码后再上传。',
          ),
          { statusCode: 400 },
        );
      }
      throw Object.assign(
        new Error(
          `检测到「${fileName}」实际为旧版二进制 Office（OLE2）格式，请先在 Office / WPS 中另存为标准 ${docType === 'doc' ? '.docx' : docType === 'sheet' ? '.xlsx' : '.pptx'} 格式后再上传。`,
        ),
        { statusCode: 400 },
      );
    }

    const headAscii = buffer.subarray(0, 64).toString('latin1').trimStart();
    if (headAscii.startsWith('{\\rtf')) {
      throw Object.assign(
        new Error(
          `检测到「${fileName}」实际为 RTF 富文本格式，请先在 Word / WPS 中另存为标准 .docx 后上传。`,
        ),
        { statusCode: 400 },
      );
    }

    if (!isZipMagic(buffer)) {
      // Many Chinese OA / ERP systems export HTML content with a .docx or .doc filename
      if (docType === 'doc' && looksLikeHtmlOrMhtml(buffer)) {
        return {
          effectiveFormat: 'html-fallback',
          warnings: [
            {
              code: 'DOCX_HTML_FALLBACK',
              feature: 'HTML 伪装文档兼容解析',
              count: 1,
              message:
                '检测到该文件实际为 HTML 网页导出内容（非标准 OOXML 压缩包），已自动切换为 HTML 文档解析引擎导入。',
            },
          ],
        };
      }
      throw Object.assign(
        new Error(
          `无法解析「${fileName}」：文件头不是有效的 Office ZIP 压缩包，可能已损坏、被加密软件加壳或格式不匹配。`,
        ),
        { statusCode: 400 },
      );
    }
    return { effectiveFormat: 'ooxml', warnings: [] };
  }

  if (docType === 'sheet' && (ext === '.csv' || ext === '.tsv')) {
    return { effectiveFormat: 'delimited', warnings: [] };
  }
  return { effectiveFormat: 'text', warnings: [] };
}

export function assertSafeZipArchive(
  zip: JSZip,
  maxEntries = MAX_ZIP_ENTRIES,
  maxTotalUncompressedBytes = MAX_ZIP_UNCOMPRESSED_BYTES,
): void {
  const entries = Object.values(zip.files);
  if (entries.length > maxEntries) {
    throw Object.assign(
      new Error(`压缩包内文件条目数（${entries.length}）超过安全上限（${maxEntries}），已拒绝解析以防 ZIP 炸弹攻击`),
      { statusCode: 400 },
    );
  }
  let totalUncompressed = 0;
  for (const entry of entries) {
    const internalData = (entry as unknown as { _data?: { uncompressedSize?: number } })._data;
    const size = Number(internalData?.uncompressedSize ?? 0);
    if (Number.isFinite(size) && size > 0) {
      totalUncompressed += size;
      if (totalUncompressed > maxTotalUncompressedBytes) {
        throw Object.assign(
          new Error(
            `压缩包解压体积超过安全上限（${Math.round(maxTotalUncompressedBytes / (1024 * 1024))}MB），已拒绝解析以防内存溢出`,
          ),
          { statusCode: 400 },
        );
      }
    }
  }
}

export function decodeTextBuffer(buf: Buffer): string {
  // UTF-16LE BOM (FF FE) — common in Excel "Unicode Text" & Windows Notepad
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    try {
      return new TextDecoder('utf-16le').decode(buf.subarray(2));
    } catch {
      return buf.subarray(2).toString('utf16le');
    }
  }
  // UTF-16BE BOM (FE FF)
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    try {
      return new TextDecoder('utf-16be').decode(buf.subarray(2));
    } catch {
      const swapped = Buffer.from(buf.subarray(2));
      swapped.swap16();
      return swapped.toString('utf16le');
    }
  }
  // UTF-8 BOM (EF BB BF)
  const bytes =
    buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf
      ? buf.subarray(3)
      : buf;
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(bytes);
    } catch {
      return bytes.toString('utf8');
    }
  }
}

function mergeWarnings(base: ImportWarning[], extra: ImportWarning[]): ImportWarning[] {
  if (extra.length === 0) return base;
  const map = new Map<string, ImportWarning>();
  for (const w of base) map.set(w.code, w);
  for (const w of extra) {
    if (!map.has(w.code)) map.set(w.code, w);
  }
  return Array.from(map.values());
}

/**
 * Inspects an OOXML archive (.docx/.docm/.dotx / .xlsx/.xlsm/.xltx / .pptx/.pptm/.potx)
 * for advanced features that cannot be edited 1:1 in browser CRDT models, so users
 * receive honest format-loss notices alongside a "Download Original File" action.
 */
export async function detectOoxmlImportWarnings(
  ext: string,
  buffer: Buffer,
): Promise<ImportWarning[]> {
  const isWord = OOXML_WORD_EXTS.has(ext);
  const isSheet = OOXML_SHEET_EXTS.has(ext);
  const isSlide = OOXML_SLIDE_EXTS.has(ext);
  if (!isWord && !isSheet && !isSlide) return [];
  if (!isZipMagic(buffer)) return [];

  const warnings: ImportWarning[] = [];
  try {
    const zip = await JSZip.loadAsync(buffer);
    assertSafeZipArchive(zip);
    const names = Object.keys(zip.files);
    const lowerNames = names.map((n) => n.toLowerCase());

    if (isWord) {
      const diagramCount = lowerNames.filter((n) => n.startsWith('word/diagrams/') && n.endsWith('.xml')).length;
      if (diagramCount > 0) {
        warnings.push({
          code: 'DOCX_SMARTART',
          feature: 'SmartArt 图形',
          count: diagramCount,
          message: '原文档包含 SmartArt 图形，在线编辑暂不支持直接编辑图形节点（已保留原件可供下载）。',
        });
      }
      const oleCount = lowerNames.filter((n) => n.startsWith('word/embeddings/')).length;
      if (oleCount > 0) {
        warnings.push({
          code: 'DOCX_EMBEDDED_OLE',
          feature: '嵌入式 OLE 对象',
          count: oleCount,
          message: `原文档包含 ${oleCount} 个嵌入式对象，已保留原件可供下载。`,
        });
      }
      const chartCount = lowerNames.filter((n) => n.startsWith('word/charts/') && n.endsWith('.xml')).length;
      if (chartCount > 0) {
        warnings.push({
          code: 'DOCX_CHARTS',
          feature: 'Word 嵌入式图表',
          count: chartCount,
          message: `原文档包含 ${chartCount} 个 Word 嵌入式图表，在线正文暂不支持交互式编辑图表，请下载原件查看完整图表。`,
        });
      }
      const unsupportedMedia = lowerNames.filter((n) =>
        /^word\/media\/.*\.(emf|wmf|tif|tiff)$/i.test(n),
      ).length;
      if (unsupportedMedia > 0) {
        warnings.push({
          code: 'DOCX_UNSUPPORTED_IMAGE_EMF_WMF',
          feature: 'EMF / WMF / TIFF 矢量图像',
          count: unsupportedMedia,
          message: `原文档包含 ${unsupportedMedia} 张浏览器不支持原生渲染的 EMF/WMF/TIFF 图片，已跳过显示（可下载原件查看）。`,
        });
      }
      if (lowerNames.some((n) => n.includes('vbaproject.bin'))) {
        warnings.push({
          code: 'DOCX_MACROS',
          feature: 'VBA 宏脚本',
          count: 1,
          message: '出于安全原因，在线模式不会执行 Word VBA 宏脚本（已保留原件可供下载）。',
        });
      }
      if (lowerNames.includes('word/comments.xml')) {
        warnings.push({
          code: 'DOCX_COMMENTS',
          feature: 'Word 原生批注',
          count: 1,
          message: '原文档包含 Word 批注记录，可在右侧协同评论区继续批注，历史批注可下载原件查看。',
        });
      }
      if (lowerNames.includes('word/endnotes.xml')) {
        warnings.push({
          code: 'DOCX_ENDNOTES',
          feature: '尾注内容',
          count: 1,
          message: '原文档包含尾注部分，建议需要完整核对尾注排版时下载原件。',
        });
      }
      const docXmlEntry =
        zip.file('word/document.xml') ??
        Object.values(zip.files).find((f) => f.name.toLowerCase() === 'word/document.xml');
      const docXml = await docXmlEntry?.async('string');
      if (docXml) {
        const revMatches = docXml.match(/<w:(ins|del|moveTo)\b/g);
        if (revMatches && revMatches.length > 0) {
          warnings.push({
            code: 'DOCX_TRACK_CHANGES',
            feature: '修订痕迹',
            count: revMatches.length,
            message: `原文档包含 ${revMatches.length} 处修订痕迹，已按最新接受正文导入，导出 .docx 将不包含历史修订标记。`,
          });
        }
        const mathMatches = docXml.match(/<m:oMath\b/g);
        if (mathMatches && mathMatches.length > 0) {
          warnings.push({
            code: 'DOCX_MATH',
            feature: 'OMML 数学公式',
            count: mathMatches.length,
            message: `原文档包含 ${mathMatches.length} 处 Word 数学公式，已提取可读表达式，复杂排版可下载原件核对。`,
          });
        }
      }
    } else if (isSheet) {
      if (lowerNames.some((n) => n.includes('vbaproject.bin'))) {
        warnings.push({
          code: 'XLSX_VBA_MACROS',
          feature: 'VBA 宏脚本',
          count: 1,
          message: '原工作簿包含 VBA 宏（.xlsm/.xltm），在线表格仅编辑数据与公式，不执行宏代码（可随时下载原件）。',
        });
      }
      const pivotCount = lowerNames.filter((n) => n.startsWith('xl/pivottables/') && n.endsWith('.xml')).length;
      if (pivotCount > 0) {
        warnings.push({
          code: 'XLSX_PIVOT_TABLES',
          feature: '数据透视表',
          count: pivotCount,
          message: `原工作簿包含 ${pivotCount} 个数据透视表，已保留缓存单元格值，动态刷新透视结构需在本地 Excel 打开原件。`,
        });
      }
      const chartSheetCount = lowerNames.filter((n) => n.startsWith('xl/chartsheets/') && n.endsWith('.xml')).length;
      const chartExCount = lowerNames.filter((n) => n.startsWith('xl/charts/chartex') && n.endsWith('.xml')).length;
      if (chartSheetCount > 0 || chartExCount > 0) {
        warnings.push({
          code: 'XLSX_CHARTS',
          feature: '高级扩展图表 / 图表工作表',
          count: chartSheetCount + chartExCount,
          message: `原工作簿包含 ${chartSheetCount + chartExCount} 个独立图表页或 Office 2016+ 扩展图表（如瀑布图/漏斗图），常规图表已原生解析，其余可下载原件查看。`,
        });
      }
      const extLinks = lowerNames.filter((n) => n.startsWith('xl/externallinks/') && n.endsWith('.xml')).length;
      if (extLinks > 0) {
        warnings.push({
          code: 'XLSX_EXTERNAL_LINKS',
          feature: '外部工作簿引用',
          count: extLinks,
          message: `原工作簿包含 ${extLinks} 个外部工作簿链接，在线模式已锁定保留其上次缓存计算值。`,
        });
      }
    } else if (isSlide) {
      if (lowerNames.some((n) => n.includes('vbaproject.bin'))) {
        warnings.push({
          code: 'PPTX_VBA_MACROS',
          feature: 'VBA 宏脚本',
          count: 1,
          message: '原演示文稿包含 VBA 宏（.pptm），在线模式出于安全考虑不会执行宏代码（已保留原件可供下载）。',
        });
      }
      const diagramCount = lowerNames.filter((n) => n.startsWith('ppt/diagrams/') && n.endsWith('.xml')).length;
      if (diagramCount > 0) {
        warnings.push({
          code: 'PPTX_SMARTART',
          feature: 'SmartArt 流程图',
          count: diagramCount,
          message: '原演示文稿包含 SmartArt 图形，已按可编辑矢量形状/文本导入，复杂 SmartArt 可下载原件对比。',
        });
      }
      const unsupportedMedia = lowerNames.filter((n) =>
        /^ppt\/media\/.*\.(emf|wmf|tif|tiff)$/i.test(n),
      ).length;
      if (unsupportedMedia > 0) {
        warnings.push({
          code: 'PPTX_UNSUPPORTED_MEDIA',
          feature: 'EMF / WMF / TIFF 矢量图像',
          count: unsupportedMedia,
          message: `原演示文稿包含 ${unsupportedMedia} 张浏览器不支持原生显示的 EMF/WMF/TIFF 图片，请下载原件查看完整矢量图。`,
        });
      }
      const mediaAv = lowerNames.filter((n) =>
        /^ppt\/media\/.*\.(mp4|mov|avi|wmv|mp3|wav|m4a)$/i.test(n),
      ).length;
      if (mediaAv > 0) {
        warnings.push({
          code: 'PPTX_MEDIA_AV',
          feature: '内嵌音视频',
          count: mediaAv,
          message: `原演示文稿包含 ${mediaAv} 个内嵌音视频文件，在线协同暂不支持回放，请下载原件演示。`,
        });
      }
      const oleCount = lowerNames.filter((n) => n.startsWith('ppt/embeddings/')).length;
      if (oleCount > 0) {
        warnings.push({
          code: 'PPTX_EMBEDDED_OLE',
          feature: '嵌入对象',
          count: oleCount,
          message: `原演示文稿包含 ${oleCount} 个嵌入对象（图表数据已独立解析），其余对象请下载原件查看。`,
        });
      }
    }
  } catch (err) {
    if ((err as { statusCode?: number })?.statusCode === 400) {
      throw err;
    }
    // Let the primary parser report corrupt ZIP errors cleanly
  }
  return warnings;
}

// ============================================================================
// TipTap / ProseMirror Builders for Markdown / HTML / Plain Text
// ============================================================================
interface InlineRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  code?: boolean;
  href?: string;
}

/**
 * Fix Yjs Y.XmlText mark-bleeding: track previous mark keys and explicitly
 * pass `null` for deactivated marks so `**Bold** normal` never bleeds bold.
 */
function appendRunsToElement(el: Y.XmlElement, runs: InlineRun[]): void {
  const nonEmpty = runs.filter((r) => r.text.length > 0);
  if (nonEmpty.length === 0) return;
  const xmlText = new Y.XmlText();
  let offset = 0;
  let prevMarkKeys = new Set<string>();

  for (const run of nonEmpty) {
    const marks: Record<string, Record<string, unknown>> = {};
    if (run.bold) marks.bold = {};
    if (run.italic) marks.italic = {};
    if (run.underline) marks.underline = {};
    if (run.strike) marks.strike = {};
    if (run.code) marks.code = {};
    if (run.href && /^(https?:|mailto:)/i.test(run.href)) {
      marks.link = { href: run.href };
    }

    const nextMarkKeys = new Set(Object.keys(marks));
    const insertAttrs: Record<string, unknown> = { ...marks };
    for (const oldKey of prevMarkKeys) {
      if (!nextMarkKeys.has(oldKey)) {
        insertAttrs[oldKey] = null;
      }
    }

    xmlText.insert(offset, run.text, Object.keys(insertAttrs).length > 0 ? insertAttrs : undefined);
    offset += run.text.length;
    prevMarkKeys = nextMarkKeys;
  }
  el.insert(0, [xmlText]);
}

function makeParagraph(runs: InlineRun[]): Y.XmlElement {
  const p = new Y.XmlElement('paragraph');
  appendRunsToElement(p, runs);
  return p;
}

function makeHeading(level: number, runs: InlineRun[]): Y.XmlElement {
  const h = new Y.XmlElement('heading');
  h.setAttribute('level', Math.max(1, Math.min(6, level)) as unknown as string);
  appendRunsToElement(h, runs);
  return h;
}

function makeListNode(ordered: boolean, items: InlineRun[][]): Y.XmlElement {
  const list = new Y.XmlElement(ordered ? 'orderedList' : 'bulletList');
  list.insert(
    0,
    items.map((runs) => {
      const li = new Y.XmlElement('listItem');
      li.insert(0, [makeParagraph(runs)]);
      return li;
    }),
  );
  return list;
}

function makeTaskListNode(items: Array<{ checked: boolean; runs: InlineRun[] }>): Y.XmlElement {
  const list = new Y.XmlElement('taskList');
  list.insert(
    0,
    items.map((item) => {
      const ti = new Y.XmlElement('taskItem');
      ti.setAttribute('checked', item.checked as unknown as string);
      ti.insert(0, [makeParagraph(item.runs)]);
      return ti;
    }),
  );
  return list;
}

function makeTableNode(rows: InlineRun[][][]): Y.XmlElement {
  const table = new Y.XmlElement('table');
  const maxCols = Math.max(1, ...rows.map((r) => r.length));
  const rowEls = rows.map((cells, rIdx) => {
    const tr = new Y.XmlElement('tableRow');
    const cellEls: Y.XmlElement[] = [];
    for (let c = 0; c < maxCols; c++) {
      const td = new Y.XmlElement(rIdx === 0 ? 'tableHeader' : 'tableCell');
      td.insert(0, [makeParagraph(cells[c] ?? [])]);
      cellEls.push(td);
    }
    tr.insert(0, cellEls);
    return tr;
  });
  table.insert(0, rowEls);
  return table;
}

function parseInlineMarkdown(line: string): InlineRun[] {
  const runs: InlineRun[] = [];
  const tokenRe =
    /(\[[^\]]+\]\((?:https?:\/\/|mailto:)[^)\s]+\)|\*\*[^*]+\*\*|__[^_]+__|~~[^~]+~~|`[^`]+`|\*[^*]+\*|_[^_]+_)/g;
  let lastIdx = 0;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(line)) !== null) {
    if (m.index > lastIdx) runs.push({ text: line.slice(lastIdx, m.index) });
    const tok = m[0];
    if (tok.startsWith('[')) {
      const linkMatch = tok.match(/^\[([^\]]+)\]\(([^)]+)\)$/);
      if (linkMatch) {
        runs.push({ text: linkMatch[1], href: linkMatch[2], underline: true });
      } else {
        runs.push({ text: tok });
      }
    } else if ((tok.startsWith('**') && tok.endsWith('**')) || (tok.startsWith('__') && tok.endsWith('__'))) {
      runs.push({ text: tok.slice(2, -2), bold: true });
    } else if (tok.startsWith('~~') && tok.endsWith('~~')) {
      runs.push({ text: tok.slice(2, -2), strike: true });
    } else if (tok.startsWith('`') && tok.endsWith('`')) {
      runs.push({ text: tok.slice(1, -1), code: true });
    } else {
      runs.push({ text: tok.slice(1, -1), italic: true });
    }
    lastIdx = m.index + tok.length;
  }
  if (lastIdx < line.length) runs.push({ text: line.slice(lastIdx) });
  return runs.length > 0 ? runs : [{ text: line }];
}

function parseMarkdownToXmlElements(md: string): { elements: Y.XmlElement[]; blockCount: number } {
  const lines = md.replace(/\r\n/g, '\n').split('\n');
  const elements: Y.XmlElement[] = [];
  let i = 0;

  while (i < lines.length) {
    const raw = lines[i];
    const trimmed = raw.trim();
    if (!trimmed) {
      i++;
      continue;
    }

    if (trimmed.startsWith('```')) {
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith('```')) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      const cb = new Y.XmlElement('codeBlock');
      cb.insert(0, [new Y.XmlText(codeLines.join('\n'))]);
      elements.push(cb);
      continue;
    }

    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      elements.push(new Y.XmlElement('horizontalRule'));
      i++;
      continue;
    }

    const hMatch = trimmed.match(/^(#{1,6})\s+(.+)$/);
    if (hMatch) {
      elements.push(makeHeading(hMatch[1].length, parseInlineMarkdown(hMatch[2].trim())));
      i++;
      continue;
    }

    if (trimmed.startsWith('>')) {
      const quoteLines: string[] = [];
      while (i < lines.length && lines[i].trim().startsWith('>')) {
        quoteLines.push(lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      const bq = new Y.XmlElement('blockquote');
      bq.insert(0, [makeParagraph(parseInlineMarkdown(quoteLines.join('\n')))]);
      elements.push(bq);
      continue;
    }

    if (trimmed.includes('|') && i + 1 < lines.length && /^\s*\|?[\s:-]+\|[\s|:-]*$/.test(lines[i + 1])) {
      const splitPipeRow = (r: string) =>
        r
          .trim()
          .replace(/^\|/, '')
          .replace(/\|$/, '')
          .split('|')
          .map((cell) => parseInlineMarkdown(cell.trim()));
      const tableRows: InlineRun[][][] = [splitPipeRow(lines[i])];
      i += 2;
      while (i < lines.length && lines[i].includes('|') && lines[i].trim()) {
        tableRows.push(splitPipeRow(lines[i]));
        i++;
      }
      elements.push(makeTableNode(tableRows));
      continue;
    }

    if (/^[-*+]\s+\[([ xX])\]\s+/.test(trimmed)) {
      const taskItems: Array<{ checked: boolean; runs: InlineRun[] }> = [];
      while (i < lines.length && /^\s*[-*+]\s+\[([ xX])\]\s+/.test(lines[i])) {
        const tm = lines[i].match(/^\s*[-*+]\s+\[([ xX])\]\s+(.*)$/);
        if (tm) {
          taskItems.push({
            checked: tm[1].toLowerCase() === 'x',
            runs: parseInlineMarkdown(tm[2].trim()),
          });
        }
        i++;
      }
      elements.push(makeTaskListNode(taskItems));
      continue;
    }

    if (/^[-*+]\s+/.test(trimmed)) {
      const items: InlineRun[][] = [];
      while (i < lines.length && /^\s*[-*+]\s+/.test(lines[i]) && !/^\s*[-*+]\s+\[[ xX]\]\s+/.test(lines[i])) {
        items.push(parseInlineMarkdown(lines[i].replace(/^\s*[-*+]\s+/, '').trim()));
        i++;
      }
      elements.push(makeListNode(false, items));
      continue;
    }

    if (/^\d+\.\s+/.test(trimmed)) {
      const items: InlineRun[][] = [];
      while (i < lines.length && /^\s*\d+\.\s+/.test(lines[i])) {
        items.push(parseInlineMarkdown(lines[i].replace(/^\s*\d+\.\s+/, '').trim()));
        i++;
      }
      elements.push(makeListNode(true, items));
      continue;
    }

    elements.push(makeParagraph(parseInlineMarkdown(raw)));
    i++;
  }

  if (elements.length === 0) elements.push(makeParagraph([{ text: '' }]));
  return { elements, blockCount: elements.length };
}

function decodeHtmlEntities(str: string): string {
  return str
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : '';
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      const cp = Number(dec);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : '';
    });
}

function stripHtmlTags(str: string): string {
  return decodeHtmlEntities(str.replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')).trim();
}

function parseInlineHtml(htmlSnippet: string): InlineRun[] {
  const runs: InlineRun[] = [];
  const state: { bold: number; italic: number; underline: number; strike: number; code: number; hrefs: string[] } = {
    bold: 0,
    italic: 0,
    underline: 0,
    strike: 0,
    code: 0,
    hrefs: [],
  };
  const tokenRe = /(<\/?[a-zA-Z0-9]+(?:\s+[^>]*)?>)/g;
  let lastIdx = 0;
  let m: RegExpExecArray | null;

  const pushText = (rawChunk: string) => {
    const decoded = decodeHtmlEntities(rawChunk);
    if (!decoded) return;
    const href = state.hrefs.length > 0 ? state.hrefs[state.hrefs.length - 1] : undefined;
    runs.push({
      text: decoded,
      bold: state.bold > 0 || undefined,
      italic: state.italic > 0 || undefined,
      underline: state.underline > 0 || Boolean(href) || undefined,
      strike: state.strike > 0 || undefined,
      code: state.code > 0 || undefined,
      href,
    });
  };

  while ((m = tokenRe.exec(htmlSnippet)) !== null) {
    if (m.index > lastIdx) {
      pushText(htmlSnippet.slice(lastIdx, m.index));
    }
    const tagStr = m[0];
    const isClose = tagStr.startsWith('</');
    const tagNameMatch = tagStr.match(/^<\/?([a-zA-Z0-9]+)/);
    const tag = tagNameMatch ? tagNameMatch[1].toLowerCase() : '';
    if (tag === 'br') {
      pushText('\n');
    } else if (tag === 'strong' || tag === 'b') {
      state.bold = Math.max(0, state.bold + (isClose ? -1 : 1));
    } else if (tag === 'em' || tag === 'i') {
      state.italic = Math.max(0, state.italic + (isClose ? -1 : 1));
    } else if (tag === 'u') {
      state.underline = Math.max(0, state.underline + (isClose ? -1 : 1));
    } else if (tag === 's' || tag === 'del' || tag === 'strike') {
      state.strike = Math.max(0, state.strike + (isClose ? -1 : 1));
    } else if (tag === 'code') {
      state.code = Math.max(0, state.code + (isClose ? -1 : 1));
    } else if (tag === 'a') {
      if (isClose) {
        state.hrefs.pop();
      } else {
        const hrefMatch = tagStr.match(/\bhref\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s>]+))/i);
        const href = decodeHtmlEntities(hrefMatch?.[1] ?? hrefMatch?.[2] ?? hrefMatch?.[3] ?? '').trim();
        state.hrefs.push(/^(https?:|mailto:)/i.test(href) ? href : '');
      }
    }
    lastIdx = m.index + tagStr.length;
  }
  if (lastIdx < htmlSnippet.length) {
    pushText(htmlSnippet.slice(lastIdx));
  }
  // Trim outer whitespace cleanly
  if (runs.length > 0) {
    runs[0].text = runs[0].text.replace(/^\s+/, '');
    runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
  }
  return runs.filter((r) => r.text.length > 0);
}

function parseHtmlToXmlElements(html: string): { elements: Y.XmlElement[]; blockCount: number } {
  const bodyMatch = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
  const content = (bodyMatch ? bodyMatch[1] : html)
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<!--[\s\S]*?-->/g, '');

  const elements: Y.XmlElement[] = [];
  const blockRe = /<(h[1-6]|p|ol|ul|blockquote|pre|tr|div)\b[^>]*>([\s\S]*?)<\/\1>/gi;
  let match: RegExpExecArray | null;
  let pendingTableRows: InlineRun[][][] = [];

  const flushTable = () => {
    if (pendingTableRows.length > 0) {
      elements.push(makeTableNode(pendingTableRows));
      pendingTableRows = [];
    }
  };

  while ((match = blockRe.exec(content)) !== null) {
    const tag = match[1].toLowerCase();
    const inner = match[2];

    // Skip wrapper <div>s that contain child block tags so inner elements are parsed cleanly
    if (tag === 'div' && /<(h[1-6]|p|ol|ul|blockquote|pre|table|tr|div)\b/i.test(inner)) {
      blockRe.lastIndex = match.index + match[0].indexOf('>') + 1;
      continue;
    }

    if (tag === 'tr') {
      const cells: InlineRun[][] = [];
      const cellRe = /<(th|td)\b[^>]*>([\s\S]*?)<\/\1>/gi;
      let cm: RegExpExecArray | null;
      while ((cm = cellRe.exec(inner)) !== null) {
        const cellRuns = parseInlineHtml(cm[2]);
        cells.push(cellRuns.length > 0 ? cellRuns : [{ text: stripHtmlTags(cm[2]) }]);
      }
      if (cells.length > 0) pendingTableRows.push(cells);
      continue;
    }

    flushTable();

    if (tag === 'ol' || tag === 'ul') {
      const liRe = /<li\b[^>]*>([\s\S]*?)<\/li>/gi;
      const items: InlineRun[][] = [];
      let lm: RegExpExecArray | null;
      while ((lm = liRe.exec(inner)) !== null) {
        const runs = parseInlineHtml(lm[1]);
        if (runs.length > 0) items.push(runs);
      }
      if (items.length > 0) {
        elements.push(makeListNode(tag === 'ol', items));
      }
      continue;
    }

    if (tag === 'pre') {
      const text = stripHtmlTags(inner);
      if (text) {
        const cb = new Y.XmlElement('codeBlock');
        cb.insert(0, [new Y.XmlText(text)]);
        elements.push(cb);
      }
      continue;
    }

    const runs = parseInlineHtml(inner);
    if (runs.length === 0) continue;

    if (tag.startsWith('h')) {
      elements.push(makeHeading(Number(tag[1]), runs));
    } else if (tag === 'blockquote') {
      const bq = new Y.XmlElement('blockquote');
      bq.insert(0, [makeParagraph(runs)]);
      elements.push(bq);
    } else {
      elements.push(makeParagraph(runs));
    }
  }
  flushTable();

  if (elements.length === 0) {
    const fallback = stripHtmlTags(content);
    for (const line of fallback.split(/\r?\n/)) {
      if (line.trim()) elements.push(makeParagraph([{ text: line.trim() }]));
    }
  }
  if (elements.length === 0) elements.push(makeParagraph([{ text: '' }]));
  return { elements, blockCount: elements.length };
}

function parsePlainTextToXmlElements(text: string): { elements: Y.XmlElement[]; blockCount: number } {
  const lines = text.replace(/\r\n/g, '\n').split('\n');
  const elements = lines.map((line) => makeParagraph([{ text: line }]));
  if (elements.length === 0) elements.push(makeParagraph([{ text: '' }]));
  return { elements, blockCount: elements.length };
}

// ============================================================================
// Delimited Text (.csv / .tsv) -> UniverYjsModel Importer
// ============================================================================
interface ParsedDelimitedCell {
  value: string;
  quoted: boolean;
}

function detectBestDelimiter(text: string, ext: string): { delimiter: string; bodyText: string } {
  // Support Excel `sep=X` directive on first line
  const sepMatch = text.match(/^sep=(.)\r?\n/i);
  if (sepMatch && sepMatch[1]) {
    return { delimiter: sepMatch[1], bodyText: text.slice(sepMatch[0].length) };
  }
  if (ext === '.tsv') {
    return { delimiter: '\t', bodyText: text };
  }

  // Quote-aware scoring across first 10 non-empty lines for `,`, `;`, `\t`
  const sampleLines = text
    .split(/\r?\n/)
    .filter((l) => l.trim().length > 0)
    .slice(0, 10);
  if (sampleLines.length === 0) return { delimiter: ',', bodyText: text };

  const candidates = [',', ';', '\t'];
  let bestDelim = ',';
  let bestScore = -1;

  for (const delim of candidates) {
    const counts: number[] = [];
    for (const line of sampleLines) {
      let inQ = false;
      let count = 0;
      for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (inQ) {
          if (ch === '"') {
            if (line[i + 1] === '"') i++;
            else inQ = false;
          }
        } else if (ch === '"' && (i === 0 || line[i - 1] === delim)) {
          inQ = true;
        } else if (ch === delim) {
          count++;
        }
      }
      counts.push(count);
    }
    const nonZero = counts.filter((c) => c > 0);
    if (nonZero.length === 0) continue;
    const avg = nonZero.reduce((a, b) => a + b, 0) / counts.length;
    const mode = nonZero[0];
    const consistency = counts.filter((c) => c === mode).length / counts.length;
    const score = avg * (0.5 + consistency);
    if (score > bestScore) {
      bestScore = score;
      bestDelim = delim;
    }
  }

  return { delimiter: bestDelim, bodyText: text };
}

function parseDelimitedText(text: string, delimiter: string): ParsedDelimitedCell[][] {
  const rows: ParsedDelimitedCell[][] = [];
  let row: ParsedDelimitedCell[] = [];
  let field = '';
  let inQuotes = false;
  let wasQuoted = false;

  const pushField = () => {
    row.push({ value: field, quoted: wasQuoted });
    field = '';
    wasQuoted = false;
  };

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"' && field.length === 0 && !wasQuoted) {
      // Only enter quote mode at start of field so mid-field `24" Monitor,Black` never corrupts parsing
      inQuotes = true;
      wasQuoted = true;
    } else if (ch === delimiter) {
      pushField();
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++;
      pushField();
      rows.push(row);
      row = [];
    } else if (ch === '\n') {
      pushField();
      rows.push(row);
      row = [];
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || row.length > 0 || wasQuoted) {
    pushField();
    rows.push(row);
  }
  while (rows.length > 1 && rows[rows.length - 1].every((c) => c.value === '')) {
    rows.pop();
  }
  return rows;
}

const CSV_TEXT_STYLE_ID = 'csv_text_at';
const CSV_WRAP_STYLE_ID = 'csv_wrap_tb';
const CSV_TEXT_WRAP_STYLE_ID = 'csv_text_wrap';

function parseRawStringToSheetCell(entry: ParsedDelimitedCell): SheetCellData | null {
  const raw = entry.value;
  const trimmed = raw.trim();
  if (!trimmed) return null;

  const hasNewline = raw.includes('\n') || raw.includes('\r');

  // Only treat as formula when it looks like genuine formula syntax (not decorative "=== Divider ===")
  if (
    !entry.quoted &&
    trimmed.length > 1 &&
    trimmed.startsWith('=') &&
    /^=(?:[A-Za-z_][A-Za-z0-9_.]*\s*\(|[($+\-0-9])/.test(trimmed)
  ) {
    return { f: trimmed };
  }

  const isPlainNumeric = /^-?\d+(\.\d+)?$/.test(trimmed);
  if (isPlainNumeric) {
    const unsigned = trimmed.startsWith('-') ? trimmed.slice(1) : trimmed;
    const intPart = unsigned.split('.')[0];
    const hasLeadingZero = intPart.length > 1 && intPart.startsWith('0');
    const exceedsSafePrecision = intPart.length > 15;

    // Preserve 18-digit Chinese IDs, 19-digit bank cards, leading-zero codes ("001234"), and explicitly quoted numbers
    if (entry.quoted || hasLeadingZero || exceedsSafePrecision) {
      return {
        v: raw,
        t: 4,
        s: hasNewline ? CSV_TEXT_WRAP_STYLE_ID : CSV_TEXT_STYLE_ID,
      };
    }

    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return { v: num, t: 2 };
    }
  }

  if (hasNewline) {
    return { v: raw, t: 1, s: CSV_WRAP_STYLE_ID };
  }
  return { v: raw };
}

function populateSheetYDocFromDelimited(
  ydoc: Y.Doc,
  docId: string,
  title: string,
  ext: string,
  buffer: Buffer,
): string {
  const sheetId = 'sheet_01';
  const text = decodeTextBuffer(buffer);
  const { delimiter, bodyText } = detectBestDelimiter(text, ext);
  const rows = parseDelimitedText(bodyText, delimiter);
  const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      const cell = parseRawStringToSheetCell(rows[r][c]);
      if (cell) updates.push({ row: r, col: c, cell });
    }
  }

  ydoc.transact(() => {
    const workbook = ydoc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
    workbook.set('id', docId);
    workbook.set('name', title);
    workbook.set('locale', 'zhCN');
    workbook.set('styles', {
      [CSV_TEXT_STYLE_ID]: { n: { pattern: '@' } },
      [CSV_WRAP_STYLE_ID]: { tb: 3 },
      [CSV_TEXT_WRAP_STYLE_ID]: { n: { pattern: '@' }, tb: 3 },
    });

    const sheetOrder = new Y.Array<string>();
    const sheetsMap = new Y.Map<Y.Map<unknown>>();
    workbook.set('sheetOrder', sheetOrder);
    workbook.set('sheets', sheetsMap);

    const sheet = new Y.Map<unknown>();
    const meta = new Y.Map<unknown>();
    meta.set('name', '工作表1');
    meta.set('defaultRowHeight', 26);
    meta.set('defaultColumnWidth', 130);
    sheet.set('meta', meta);
    sheet.set('rowOrder', new Y.Array<string>());
    sheet.set('colOrder', new Y.Array<string>());
    sheet.set('rowMeta', new Y.Map());
    sheet.set('colMeta', new Y.Map());
    sheet.set('cells', new Y.Map());
    sheet.set('mergeData', new Y.Map());
    sheetsMap.set(sheetId, sheet);
    sheetOrder.push([sheetId]);
  }, 'system-import');

  if (updates.length > 0) {
    new UniverYjsModel(ydoc).setRangeCells(sheetId, updates, 'system-import');
  }

  return `1 个工作表，导入 ${updates.length} 个单元格`;
}

// ============================================================================
// Unified Entry Point: Populate Y.Doc from ANY Supported Office File
// ============================================================================
export async function populateYDocFromUploadedFile(params: {
  ydoc: Y.Doc;
  docId: string;
  docType: DocType;
  title: string;
  fileName: string;
  fileBuffer: Buffer;
  baseAssetId?: string;
  baseAssetSha256?: string;
  storeMediaAsset?: StoreMediaAssetFn;
}): Promise<ImportedFileStats> {
  const ext = getFileExtension(params.fileName);
  const sniff = sniffAndValidateUploadBuffer(params.fileName, params.fileBuffer, params.docType);

  if (params.docType === 'pdf') {
    initializeUnifiedYDoc(params.ydoc, {
      docId: params.docId,
      docType: 'pdf',
      title: params.title,
      docEpoch: 1,
      baseAssetId: params.baseAssetId,
      baseAssetSha256: params.baseAssetSha256,
    });
    params.ydoc.transact(() => {
      params.ydoc.getMap<unknown>(YDOC_ROOTS.META).set('sourceFileName', params.fileName);
    }, 'system-import');
    return {
      fileName: params.fileName,
      extension: ext || '.pdf',
      byteSize: params.fileBuffer.byteLength,
      summary: `PDF 原文件（${(params.fileBuffer.byteLength / 1024).toFixed(1)} KB）`,
      warnings: [],
    };
  }

  let warnings = mergeWarnings(
    sniff.warnings,
    sniff.effectiveFormat === 'ooxml' ? await detectOoxmlImportWarnings(ext, params.fileBuffer) : [],
  );

  params.ydoc.transact(() => {
    const meta = params.ydoc.getMap<unknown>(YDOC_ROOTS.META);
    meta.set('schemaVersion', '1.0');
    meta.set('docId', params.docId);
    meta.set('docType', params.docType);
    meta.set('title', params.title);
    meta.set('docEpoch', 1);
    meta.set('sourceFileName', params.fileName);
    if (warnings.length > 0) {
      meta.set('importWarnings', warnings);
    }
    params.ydoc.getMap(YDOC_ROOTS.COMMENTS);
    params.ydoc.getMap(YDOC_ROOTS.ASSETS);
  }, 'system-import');

  if (params.docType === 'doc') {
    let parsed: {
      elements: Y.XmlElement[];
      blockCount: number;
      imageCount?: number;
      tableCount?: number;
      warnings?: ImportWarning[];
    };
    if (OOXML_WORD_EXTS.has(ext) && sniff.effectiveFormat === 'ooxml') {
      parsed = await parseDocxHighFidelity({
        ydoc: params.ydoc,
        buffer: params.fileBuffer,
        storeMediaAsset: params.storeMediaAsset,
      });
    } else if (sniff.effectiveFormat === 'html-fallback' || ext === '.html' || ext === '.htm') {
      parsed = parseHtmlToXmlElements(decodeTextBuffer(params.fileBuffer));
    } else if (ext === '.md' || ext === '.markdown') {
      parsed = parseMarkdownToXmlElements(decodeTextBuffer(params.fileBuffer));
    } else {
      parsed = parsePlainTextToXmlElements(decodeTextBuffer(params.fileBuffer));
    }

    if (parsed.warnings && parsed.warnings.length > 0) {
      warnings = mergeWarnings(warnings, parsed.warnings);
    }

    params.ydoc.transact(() => {
      const fragment = params.ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      fragment.insert(0, parsed.elements);
      if (warnings.length > 0) {
        params.ydoc.getMap<unknown>(YDOC_ROOTS.META).set('importWarnings', warnings);
      }
    }, 'system-import');

    const extra: string[] = [];
    if (parsed.imageCount) extra.push(`${parsed.imageCount} 张高清图片`);
    if (parsed.tableCount) extra.push(`${parsed.tableCount} 个表格`);
    return {
      fileName: params.fileName,
      extension: ext || '.docx',
      byteSize: params.fileBuffer.byteLength,
      summary: `高保真导入 ${parsed.blockCount} 个文档区块${extra.length ? `（含 ${extra.join('、')}）` : ''}`,
      warnings,
    };
  }

  if (params.docType === 'sheet') {
    const sheetExt = ext || '.xlsx';
    const summary =
      sheetExt === '.csv' || sheetExt === '.tsv'
        ? populateSheetYDocFromDelimited(
            params.ydoc,
            params.docId,
            params.title,
            sheetExt,
            params.fileBuffer,
          )
        : await populateSheetYDocFromXlsxHighFidelity({
            ydoc: params.ydoc,
            docId: params.docId,
            title: params.title,
            buffer: params.fileBuffer,
            storeMediaAsset: params.storeMediaAsset,
          });
    return {
      fileName: params.fileName,
      extension: sheetExt,
      byteSize: params.fileBuffer.byteLength,
      summary,
      warnings,
    };
  }

  const summary = await populateSlideYDocFromPptxHighFidelity({
    ydoc: params.ydoc,
    buffer: params.fileBuffer,
    storeMediaAsset: params.storeMediaAsset,
  });
  return {
    fileName: params.fileName,
    extension: ext || '.pptx',
    byteSize: params.fileBuffer.byteLength,
    summary,
    warnings,
  };
}
