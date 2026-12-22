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

const LEGACY_FORMAT_HINTS: Record<string, string> = {
  '.doc': '.docx',
  '.xls': '.xlsx',
  '.ppt': '.pptx',
};

const EXTENSION_TO_DOC_TYPE: Record<string, DocType> = {
  '.docx': 'doc',
  '.md': 'doc',
  '.markdown': 'doc',
  '.txt': 'doc',
  '.html': 'doc',
  '.htm': 'doc',
  '.xlsx': 'sheet',
  '.xlsm': 'sheet',
  '.csv': 'sheet',
  '.tsv': 'sheet',
  '.pptx': 'slide',
  '.pdf': 'pdf',
};

export function getFileExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx >= 0 ? fileName.slice(idx).toLowerCase() : '';
}

export function stripFileExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx > 0 ? fileName.slice(0, idx) : fileName;
}

export function detectDocTypeFromFileName(fileName: string): DocType {
  const ext = getFileExtension(fileName);
  if (LEGACY_FORMAT_HINTS[ext]) {
    throw Object.assign(
      new Error(
        `暂不支持旧版二进制 ${ext} 格式，请在本地 Office / WPS 中另存为 ${LEGACY_FORMAT_HINTS[ext]} 后再上传`,
      ),
      { statusCode: 400 },
    );
  }
  const detected = EXTENSION_TO_DOC_TYPE[ext];
  if (!detected) {
    throw Object.assign(
      new Error(
        `暂不支持 ${ext || '无扩展名'} 格式，当前支持：Word（.docx/.md/.txt/.html）、Excel（.xlsx/.xlsm/.csv/.tsv）、PPT（.pptx）、PDF（.pdf）`,
      ),
      { statusCode: 400 },
    );
  }
  return detected;
}

function decodeTextBuffer(buf: Buffer): string {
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

/**
 * Inspects an OOXML archive (.docx / .xlsx / .xlsm / .pptx) for advanced features
 * that cannot be edited 1:1 in browser CRDT models, so users receive honest format-loss
 * notices alongside a "Download Original File" action.
 */
export async function detectOoxmlImportWarnings(
  ext: string,
  buffer: Buffer,
): Promise<ImportWarning[]> {
  if (!['.docx', '.xlsx', '.xlsm', '.pptx'].includes(ext)) return [];
  const warnings: ImportWarning[] = [];
  try {
    const zip = await JSZip.loadAsync(buffer);
    const names = Object.keys(zip.files);

    if (ext === '.docx') {
      const diagramCount = names.filter((n) => n.startsWith('word/diagrams/') && n.endsWith('.xml')).length;
      if (diagramCount > 0) {
        warnings.push({
          code: 'DOCX_SMARTART',
          feature: 'SmartArt 图形',
          count: diagramCount,
          message: '原文档包含 SmartArt 图形，在线编辑暂不支持直接编辑图形节点（已保留原件可供下载）。',
        });
      }
      const oleCount = names.filter((n) => n.startsWith('word/embeddings/')).length;
      if (oleCount > 0) {
        warnings.push({
          code: 'DOCX_EMBEDDED_OLE',
          feature: '嵌入式 OLE 对象',
          count: oleCount,
          message: `原文档包含 ${oleCount} 个嵌入式对象，已保留原件可供下载。`,
        });
      }
      if (names.some((n) => n.toLowerCase().includes('vbaproject.bin'))) {
        warnings.push({
          code: 'DOCX_MACROS',
          feature: 'VBA 宏脚本',
          count: 1,
          message: '出于安全原因，在线模式不会执行 VBA 宏脚本。',
        });
      }
      const docXml = await zip.file('word/document.xml')?.async('string');
      if (docXml) {
        const revMatches = docXml.match(/<w:(ins|del)\b/g);
        if (revMatches && revMatches.length > 0) {
          warnings.push({
            code: 'DOCX_TRACK_CHANGES',
            feature: '修订痕迹',
            count: revMatches.length,
            message: `原文档包含 ${revMatches.length} 处修订痕迹，已按最新正文导入，导出 .docx 将不包含历史修订标记。`,
          });
        }
        const mathMatches = docXml.match(/<m:oMath\b/g);
        if (mathMatches && mathMatches.length > 0) {
          warnings.push({
            code: 'DOCX_MATH',
            feature: 'OMML 数学公式',
            count: mathMatches.length,
            message: `原文档包含 ${mathMatches.length} 处 Word 数学公式，已提取文本内容，复杂排版可下载原件核对。`,
          });
        }
      }
    } else if (ext === '.xlsx' || ext === '.xlsm') {
      if (names.some((n) => n.toLowerCase().includes('vbaproject.bin'))) {
        warnings.push({
          code: 'XLSX_VBA_MACROS',
          feature: 'VBA 宏脚本',
          count: 1,
          message: '原工作簿包含 VBA 宏（.xlsm），在线表格仅编辑数据与公式，不执行宏代码（可随时下载原件）。',
        });
      }
      const pivotCount = names.filter((n) => n.startsWith('xl/pivotTables/') && n.endsWith('.xml')).length;
      if (pivotCount > 0) {
        warnings.push({
          code: 'XLSX_PIVOT_TABLES',
          feature: '数据透视表',
          count: pivotCount,
          message: `原工作簿包含 ${pivotCount} 个数据透视表，已保留缓存单元格值，动态刷新透视结构需在本地 Excel 打开原件。`,
        });
      }
      const chartCount = names.filter((n) => n.startsWith('xl/charts/') && n.endsWith('.xml')).length;
      if (chartCount > 0) {
        warnings.push({
          code: 'XLSX_CHARTS',
          feature: '嵌入式图表',
          count: chartCount,
          message: `原工作簿包含 ${chartCount} 个 Excel 图表，表格数据与公式已完整导入，图表对象可下载原件查看。`,
        });
      }
      const extLinks = names.filter((n) => n.startsWith('xl/externalLinks/') && n.endsWith('.xml')).length;
      if (extLinks > 0) {
        warnings.push({
          code: 'XLSX_EXTERNAL_LINKS',
          feature: '外部工作簿引用',
          count: extLinks,
          message: `原工作簿包含 ${extLinks} 个外部工作簿链接，在线模式使用其上次缓存计算值。`,
        });
      }
    } else if (ext === '.pptx') {
      const diagramCount = names.filter((n) => n.startsWith('ppt/diagrams/') && n.endsWith('.xml')).length;
      if (diagramCount > 0) {
        warnings.push({
          code: 'PPTX_SMARTART',
          feature: 'SmartArt 流程图',
          count: diagramCount,
          message: '原演示文稿包含 SmartArt 图形，已按可编辑矢量形状/文本导入，复杂SmartArt可下载原件对比。',
        });
      }
      const mediaAv = names.filter((n) =>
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
      const oleCount = names.filter((n) => n.startsWith('ppt/embeddings/')).length;
      if (oleCount > 0) {
        warnings.push({
          code: 'PPTX_EMBEDDED_OLE',
          feature: '嵌入对象',
          count: oleCount,
          message: `原演示文稿包含 ${oleCount} 个嵌入对象（图表数据已独立解析），其余对象请下载原件查看。`,
        });
      }
    }
  } catch {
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
}

function appendRunsToElement(el: Y.XmlElement, runs: InlineRun[]): void {
  const nonEmpty = runs.filter((r) => r.text.length > 0);
  if (nonEmpty.length === 0) return;
  const xmlText = new Y.XmlText();
  let offset = 0;
  for (const run of nonEmpty) {
    const marks: Record<string, Record<string, never>> = {};
    if (run.bold) marks.bold = {};
    if (run.italic) marks.italic = {};
    if (run.underline) marks.underline = {};
    if (run.strike) marks.strike = {};
    if (run.code) marks.code = {};
    const hasMarks = Object.keys(marks).length > 0;
    xmlText.insert(offset, run.text, hasMarks ? marks : undefined);
    offset += run.text.length;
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
  const tokenRe = /(\*\*[^*]+\*\*|__[^_]+__|~~[^~]+~~|`[^`]+`|\*[^*]+\*|_[^_]+_)/g;
  let lastIdx = 0;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(line)) !== null) {
    if (m.index > lastIdx) runs.push({ text: line.slice(lastIdx, m.index) });
    const tok = m[0];
    if ((tok.startsWith('**') && tok.endsWith('**')) || (tok.startsWith('__') && tok.endsWith('__'))) {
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

    if (/^[-*+]\s+/.test(trimmed)) {
      const items: InlineRun[][] = [];
      while (i < lines.length && /^\s*[-*+]\s+/.test(lines[i])) {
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
    .replace(/&#39;/gi, "'")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)));
}

function stripHtmlTags(str: string): string {
  return decodeHtmlEntities(str.replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')).trim();
}

function parseHtmlToXmlElements(html: string): { elements: Y.XmlElement[]; blockCount: number } {
  const bodyMatch = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
  const content = (bodyMatch ? bodyMatch[1] : html)
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<style[\s\S]*?<\/style>/gi, '');

  const elements: Y.XmlElement[] = [];
  const blockRe = /<(h[1-6]|p|li|blockquote|pre|tr)\b[^>]*>([\s\S]*?)<\/\1>/gi;
  let match: RegExpExecArray | null;
  let pendingTableRows: InlineRun[][][] = [];
  let pendingListItems: InlineRun[][] = [];

  const flushTable = () => {
    if (pendingTableRows.length > 0) {
      elements.push(makeTableNode(pendingTableRows));
      pendingTableRows = [];
    }
  };
  const flushList = () => {
    if (pendingListItems.length > 0) {
      elements.push(makeListNode(false, pendingListItems));
      pendingListItems = [];
    }
  };

  while ((match = blockRe.exec(content)) !== null) {
    const tag = match[1].toLowerCase();
    const inner = match[2];

    if (tag === 'tr') {
      flushList();
      const cells: InlineRun[][] = [];
      const cellRe = /<(th|td)\b[^>]*>([\s\S]*?)<\/\1>/gi;
      let cm: RegExpExecArray | null;
      while ((cm = cellRe.exec(inner)) !== null) {
        cells.push([{ text: stripHtmlTags(cm[2]) }]);
      }
      if (cells.length > 0) pendingTableRows.push(cells);
      continue;
    }

    flushTable();
    const text = stripHtmlTags(inner);
    if (!text) continue;

    if (tag === 'li') {
      pendingListItems.push([{ text }]);
      continue;
    }
    flushList();

    if (tag.startsWith('h')) {
      elements.push(makeHeading(Number(tag[1]), [{ text }]));
    } else if (tag === 'blockquote') {
      const bq = new Y.XmlElement('blockquote');
      bq.insert(0, [makeParagraph([{ text }])]);
      elements.push(bq);
    } else if (tag === 'pre') {
      const cb = new Y.XmlElement('codeBlock');
      cb.insert(0, [new Y.XmlText(text)]);
      elements.push(cb);
    } else {
      elements.push(makeParagraph([{ text }]));
    }
  }
  flushTable();
  flushList();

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
function parseDelimitedText(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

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
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  while (rows.length > 1 && rows[rows.length - 1].every((c) => c === '')) {
    rows.pop();
  }
  return rows;
}

function parseRawStringToSheetCell(raw: string): SheetCellData | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  if (trimmed.startsWith('=')) return { f: trimmed };
  if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) return { v: num };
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
  const workbook = ydoc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
  workbook.set('id', docId);
  workbook.set('name', title);
  workbook.set('locale', 'zhCN');

  const sheetOrder = new Y.Array<string>();
  const sheetsMap = new Y.Map<Y.Map<unknown>>();
  workbook.set('sheetOrder', sheetOrder);
  workbook.set('sheets', sheetsMap);

  const sheetId = 'sheet_01';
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

  const text = decodeTextBuffer(buffer);
  const firstLine = text.split(/\r?\n/, 1)[0] ?? '';
  const delimiter =
    ext === '.tsv'
      ? '\t'
      : !firstLine.includes(',') && firstLine.includes(';')
        ? ';'
        : ',';
  const rows = parseDelimitedText(text, delimiter);
  const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      const cell = parseRawStringToSheetCell(rows[r][c]);
      if (cell) updates.push({ row: r, col: c, cell });
    }
  }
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

  if (params.docType === 'pdf') {
    const head = params.fileBuffer.subarray(0, 1024).toString('latin1');
    if (!head.includes('%PDF-')) {
      throw Object.assign(new Error('上传的文件不是有效的 PDF 文档'), { statusCode: 400 });
    }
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

  const warnings = await detectOoxmlImportWarnings(ext, params.fileBuffer);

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
    let parsed: { elements: Y.XmlElement[]; blockCount: number; imageCount?: number; tableCount?: number };
    if (ext === '.docx') {
      parsed = await parseDocxHighFidelity({
        ydoc: params.ydoc,
        buffer: params.fileBuffer,
        storeMediaAsset: params.storeMediaAsset,
      });
    } else if (ext === '.md' || ext === '.markdown') {
      parsed = parseMarkdownToXmlElements(decodeTextBuffer(params.fileBuffer));
    } else if (ext === '.html' || ext === '.htm') {
      parsed = parseHtmlToXmlElements(decodeTextBuffer(params.fileBuffer));
    } else {
      parsed = parsePlainTextToXmlElements(decodeTextBuffer(params.fileBuffer));
    }
    params.ydoc.transact(() => {
      const fragment = params.ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      fragment.insert(0, parsed.elements);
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
