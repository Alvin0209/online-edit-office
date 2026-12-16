import ExcelJS from 'exceljs';
import * as Y from 'yjs';
import {
  type DocType,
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
        `暂不支持 ${ext || '无扩展名'} 格式，当前支持：Word（.docx/.md/.txt/.html）、Excel（.xlsx/.csv/.tsv）、PPT（.pptx）、PDF（.pdf）`,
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
// High-Fidelity Excel (.xlsx / .csv / .tsv) -> UniverYjsModel Importer
// ============================================================================
function colLettersToZeroIndex(letters: string): number {
  let num = 0;
  for (let i = 0; i < letters.length; i++) {
    num = num * 26 + (letters.charCodeAt(i) - 64);
  }
  return num - 1;
}

function parseExcelRangeRef(
  ref: string,
): { startRow: number; endRow: number; startCol: number; endCol: number } | null {
  const m = ref.trim().toUpperCase().match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
  if (!m) return null;
  return {
    startCol: colLettersToZeroIndex(m[1]),
    startRow: Number(m[2]) - 1,
    endCol: colLettersToZeroIndex(m[3]),
    endRow: Number(m[4]) - 1,
  };
}

function formatDateCell(d: Date): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  const datePart = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  const h = d.getUTCHours();
  const min = d.getUTCMinutes();
  const s = d.getUTCSeconds();
  if (h === 0 && min === 0 && s === 0) return datePart;
  return `${datePart} ${pad(h)}:${pad(min)}:${pad(s)}`;
}

function extractExcelJsCell(cell: ExcelJS.Cell): SheetCellData | null {
  const val = cell.value;
  if (val === null || val === undefined) return null;

  if (cell.formula) {
    const formula = cell.formula.startsWith('=') ? cell.formula : `=${cell.formula}`;
    const res = cell.result;
    if (typeof res === 'number' || typeof res === 'string' || typeof res === 'boolean') {
      return { f: formula, v: res };
    }
    return { f: formula };
  }

  if (typeof val === 'number' || typeof val === 'boolean') return { v: val };
  if (typeof val === 'string') return val.length > 0 ? { v: val } : null;
  if (val instanceof Date) return { v: formatDateCell(val) };
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      const joined = val.richText.map((part) => part.text ?? '').join('');
      return joined ? { v: joined } : null;
    }
    if ('text' in val && val.text !== undefined) {
      const t = val.text as unknown;
      if (typeof t === 'object' && t !== null && 'richText' in (t as Record<string, unknown>)) {
        const parts = (t as { richText: Array<{ text?: string }> }).richText;
        const joined = parts.map((p) => p.text ?? '').join('');
        return joined ? { v: joined } : null;
      }
      return { v: String(t) };
    }
    if ('error' in val && val.error) return { v: String(val.error) };
  }
  return { v: String(val) };
}

function excelArgbToHex(argb: string | undefined): string | undefined {
  if (!argb) return undefined;
  const clean = argb.trim().replace(/^#/, '');
  if (clean.length === 8) return `#${clean.slice(2).toUpperCase()}`;
  if (clean.length === 6) return `#${clean.toUpperCase()}`;
  return undefined;
}

function buildUniverCellStyle(cell: ExcelJS.Cell): Record<string, unknown> | null {
  const out: Record<string, unknown> = {};
  const fill = cell.fill as
    | { type?: string; pattern?: string; fgColor?: { argb?: string } }
    | undefined;
  if (fill && fill.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    const rgb = excelArgbToHex(fill.fgColor?.argb);
    if (rgb && rgb !== '#000000') out.bg = { rgb };
  }
  const font = cell.font;
  if (font) {
    if (font.bold) out.bl = 1;
    if (font.italic) out.it = 1;
    if (font.underline) out.ul = { s: 1 };
    if (font.strike) out.st = { s: 1 };
    if (font.size && Number.isFinite(font.size)) out.fs = Math.round(font.size);
    if (font.name) out.ff = font.name;
    const cl = excelArgbToHex(font.color?.argb);
    if (cl) out.cl = { rgb: cl };
  }
  const align = cell.alignment;
  if (align) {
    if (align.horizontal === 'left') out.ht = 1;
    else if (align.horizontal === 'center') out.ht = 2;
    else if (align.horizontal === 'right') out.ht = 3;
    if (align.vertical === 'top') out.vt = 1;
    else if (align.vertical === 'middle') out.vt = 2;
    else if (align.vertical === 'bottom') out.vt = 3;
    if (align.wrapText) out.tb = 3;
  }
  const b = cell.border;
  if (b) {
    const bd: Record<string, unknown> = {};
    const mapSide = (side: Partial<ExcelJS.Border> | undefined) => {
      if (!side || !side.style) return undefined;
      const cl = excelArgbToHex(side.color?.argb) ?? '#CBD5E1';
      const s = side.style === 'thick' || side.style === 'medium' ? 2 : 1;
      return { s, cl: { rgb: cl } };
    };
    const t = mapSide(b.top);
    const bt = mapSide(b.bottom);
    const l = mapSide(b.left);
    const r = mapSide(b.right);
    if (t) bd.t = t;
    if (bt) bd.b = bt;
    if (l) bd.l = l;
    if (r) bd.r = r;
    if (Object.keys(bd).length > 0) out.bd = bd;
  }
  if (cell.numFmt && cell.numFmt !== 'General' && cell.numFmt !== '@') {
    out.n = { pattern: cell.numFmt };
  }
  return Object.keys(out).length > 0 ? out : null;
}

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

async function populateSheetYDocFromFile(
  ydoc: Y.Doc,
  docId: string,
  title: string,
  ext: string,
  buffer: Buffer,
): Promise<string> {
  const workbook = ydoc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
  workbook.set('id', docId);
  workbook.set('name', title);
  workbook.set('locale', 'zhCN');
  const stylesDict: Record<string, Record<string, unknown>> = {};
  const styleSigToId = new Map<string, string>();
  const registerStyle = (st: Record<string, unknown>): string => {
    const sig = JSON.stringify(st);
    const hit = styleSigToId.get(sig);
    if (hit) return hit;
    const id = `xs_${styleSigToId.size + 1}`;
    styleSigToId.set(sig, id);
    stylesDict[id] = st;
    return id;
  };
  const sheetOrder = new Y.Array<string>();
  const sheetsMap = new Y.Map<Y.Map<unknown>>();
  workbook.set('sheetOrder', sheetOrder);
  workbook.set('sheets', sheetsMap);

  const model = new UniverYjsModel(ydoc);
  let totalSheets = 0;
  let totalCells = 0;

  const createSheetContainer = (sheetId: string, sheetName: string) => {
    const sheet = new Y.Map<unknown>();
    const meta = new Y.Map<unknown>();
    meta.set('name', sheetName);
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
    return sheet;
  };

  if (ext === '.csv' || ext === '.tsv') {
    const text = decodeTextBuffer(buffer);
    const firstLine = text.split(/\r?\n/, 1)[0] ?? '';
    const delimiter =
      ext === '.tsv'
        ? '\t'
        : !firstLine.includes(',') && firstLine.includes(';')
          ? ';'
          : ',';
    const rows = parseDelimitedText(text, delimiter);
    const sheetId = 'sheet_01';
    createSheetContainer(sheetId, '工作表1');

    const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
    for (let r = 0; r < rows.length; r++) {
      for (let c = 0; c < rows[r].length; c++) {
        const cell = parseRawStringToSheetCell(rows[r][c]);
        if (cell) updates.push({ row: r, col: c, cell });
      }
    }
    if (updates.length > 0) model.setRangeCells(sheetId, updates, 'system-import');
    totalSheets = 1;
    totalCells = updates.length;
  } else {
    const excelWb = new ExcelJS.Workbook();
    try {
      await excelWb.xlsx.load(buffer as unknown as ArrayBuffer);
    } catch {
      throw Object.assign(new Error('无法解析 .xlsx 表格，请确认文件未损坏且未设置打开密码'), {
        statusCode: 400,
      });
    }

    const worksheets = excelWb.worksheets;
    if (worksheets.length === 0) {
      createSheetContainer('sheet_01', '工作表1');
      totalSheets = 1;
    } else {
      worksheets.forEach((ws, idx) => {
        const sheetId = `sheet_${String(idx + 1).padStart(2, '0')}`;
        const sheetMap = createSheetContainer(sheetId, ws.name || `工作表${idx + 1}`);
        const meta = sheetMap.get('meta') as Y.Map<unknown>;
        const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
        const rowData: Record<number, { h: number }> = {};
        const columnData: Record<number, { w: number }> = {};

        ws.columns?.forEach((col, cIdx) => {
          if (col?.width && Number.isFinite(col.width)) {
            columnData[cIdx] = { w: Math.max(42, Math.min(480, Math.round(col.width * 7.8))) };
          }
        });
        if (Object.keys(columnData).length > 0) meta.set('columnData', columnData);

        const view0 = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
        if (view0 && view0.state === 'frozen' && ((view0.xSplit ?? 0) > 0 || (view0.ySplit ?? 0) > 0)) {
          meta.set('freeze', {
            xSplit: view0.xSplit ?? 0,
            ySplit: view0.ySplit ?? 0,
            startRow: view0.ySplit ?? 0,
            startColumn: view0.xSplit ?? 0,
          });
        }

        ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
          if (row.height && Number.isFinite(row.height)) {
            rowData[rowNumber - 1] = {
              h: Math.max(18, Math.min(260, Math.round(row.height * 1.333))),
            };
          }
          row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
            if (cell.isMerged && cell.master && cell.master !== cell) return;
            const parsed = extractExcelJsCell(cell);
            const cellStyle = buildUniverCellStyle(cell);
            if (parsed || cellStyle) {
              const finalCell: SheetCellData = parsed ? { ...parsed } : {};
              if (cellStyle) finalCell.s = registerStyle(cellStyle);
              updates.push({ row: rowNumber - 1, col: colNumber - 1, cell: finalCell });
            }
          });
        });

        if (Object.keys(rowData).length > 0) meta.set('rowData', rowData);
        if (updates.length > 0) {
          model.setRangeCells(sheetId, updates, 'system-import');
          totalCells += updates.length;
        }

        const rawMerges = (ws.model as { merges?: string[] } | undefined)?.merges ?? [];
        if (rawMerges.length > 0) {
          const rowOrder = sheetMap.get('rowOrder') as Y.Array<string>;
          const colOrder = sheetMap.get('colOrder') as Y.Array<string>;
          const mergeMap = sheetMap.get('mergeData') as Y.Map<Record<string, string>>;
          rawMerges.forEach((ref, mIdx) => {
            const parsed = parseExcelRangeRef(ref);
            if (!parsed) return;
            if (parsed.endRow >= rowOrder.length || parsed.endCol >= colOrder.length) {
              model.setRangeCells(
                sheetId,
                [{ row: parsed.endRow, col: parsed.endCol, cell: null }],
                'system-import',
              );
            }
            const startRowId = rowOrder.get(parsed.startRow);
            const endRowId = rowOrder.get(parsed.endRow);
            const startColId = colOrder.get(parsed.startCol);
            const endColId = colOrder.get(parsed.endCol);
            if (startRowId && endRowId && startColId && endColId) {
              mergeMap.set(`m_${idx}_${mIdx}`, { startRowId, endRowId, startColId, endColId });
            }
          });
        }
        totalSheets++;
      });
    }
  }

  if (Object.keys(stylesDict).length > 0) {
    workbook.set('styles', stylesDict);
  }

  return `${totalSheets} 个工作表，高保真导入 ${totalCells} 个单元格与 ${Object.keys(stylesDict).length} 套样式`;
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
    return {
      fileName: params.fileName,
      extension: ext || '.pdf',
      byteSize: params.fileBuffer.byteLength,
      summary: `PDF 原文件（${(params.fileBuffer.byteLength / 1024).toFixed(1)} KB）`,
    };
  }

  params.ydoc.transact(() => {
    const meta = params.ydoc.getMap<unknown>(YDOC_ROOTS.META);
    meta.set('schemaVersion', '1.0');
    meta.set('docId', params.docId);
    meta.set('docType', params.docType);
    meta.set('title', params.title);
    meta.set('docEpoch', 1);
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
    };
  }

  if (params.docType === 'sheet') {
    const sheetExt = ext || '.xlsx';
    const summary =
      sheetExt === '.csv' || sheetExt === '.tsv'
        ? await populateSheetYDocFromFile(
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
  };
}
