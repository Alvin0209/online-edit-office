import * as Y from 'yjs';
import {
  type PdfAnnotationType,
  type SheetCellData,
  type SheetChartConfig,
  type SheetChartPalette,
  type SheetChartSeriesSpec,
  type SheetChartType,
  type SlideChartData,
  type SlideChartSeries,
  type SlideElementData,
  type SlidePageData,
  type SlideParagraph,
  type SlideShapeKind,
  type SlideTableCell,
  type SlideTableData,
  YDOC_ROOTS,
} from './types.js';
import {
  type SheetSnapshotView,
  UniverYjsModel,
  type WorkbookSnapshotView,
} from './univer-bridge.js';
import { SlidesYjsModel } from './slide-bridge.js';
import { PdfYjsModel } from './pdf-bridge.js';
import { isKnownPresetGeometry } from './pptx-preset-geometries.js';

// ============================================================================
// A1 Coordinate Utilities (Human-Friendly, Deterministic, Zero Off-By-One)
// ============================================================================

export function colIndexToLetters(colIdx: number): string {
  let n = Math.max(0, Math.floor(colIdx)) + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

/**
 * Normalizes fullwidth ASCII letters/digits/punctuation and trims spaces around `:` and `!`
 * while preserving spaces inside quoted sheet names (e.g. `'Q1 汇总' ！ ＄Ｃ＄１２` -> `'Q1 汇总'!$C$12`).
 */
export function normalizeA1Ref(raw: string): string {
  if (typeof raw !== 'string') return '';
  let out = '';
  for (let i = 0; i < raw.length; i++) {
    const code = raw.charCodeAt(i);
    if (code === 0x3000) {
      out += ' ';
    } else if (
      (code >= 0xff21 && code <= 0xff3a) || // Ａ-Ｚ
      (code >= 0xff41 && code <= 0xff5a) || // ａ-ｚ
      (code >= 0xff10 && code <= 0xff19) || // ０-９
      code === 0xff1a || // ：
      code === 0xff01 || // ！
      code === 0xff04 || // ＄
      code === 0xff07 // ＇
    ) {
      out += String.fromCharCode(code - 0xfee0);
    } else {
      out += raw[i];
    }
  }
  const trimmed = out.trim();
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx >= 0) {
    const sheetPart = trimmed.slice(0, bangIdx).trim();
    const bodyPart = trimmed.slice(bangIdx + 1).trim().replace(/\s*:\s*/g, ':');
    return `${sheetPart}!${bodyPart}`;
  }
  return trimmed.replace(/\s*:\s*/g, ':');
}

export function colLettersToIndex(letters: string): number {
  const clean = normalizeA1Ref(letters).trim().toUpperCase();
  if (!/^[A-Z]+$/.test(clean)) {
    throw new Error(`Invalid column letters: "${letters}"`);
  }
  let idx = 0;
  for (let i = 0; i < clean.length; i++) {
    idx = idx * 26 + (clean.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function formatA1Cell(row: number, col: number): string {
  return `${colIndexToLetters(col)}${row + 1}`;
}

export function formatA1Range(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): string {
  const start = formatA1Cell(startRow, startCol);
  if (startRow === endRow && startCol === endCol) return start;
  return `${start}:${formatA1Cell(endRow, endCol)}`;
}

export interface ParsedA1Cell {
  sheetName?: string;
  row: number;
  col: number;
}

export interface ParsedA1Range {
  sheetName?: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

function splitSheetPrefix(ref: string): { sheetName?: string; body: string } {
  const trimmed = normalizeA1Ref(ref);
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx < 0) return { body: trimmed };
  let rawSheet = trimmed.slice(0, bangIdx).trim();
  if (
    (rawSheet.startsWith("'") && rawSheet.endsWith("'")) ||
    (rawSheet.startsWith('"') && rawSheet.endsWith('"'))
  ) {
    rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
  }
  return {
    sheetName: rawSheet || undefined,
    body: trimmed.slice(bangIdx + 1).trim(),
  };
}

export function parseA1Cell(ref: string): ParsedA1Cell {
  const { sheetName, body } = splitSheetPrefix(ref);
  const m = body.match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) {
    throw new Error(`Invalid A1 cell reference: "${ref}"`);
  }
  const col = colLettersToIndex(m[1]);
  const rowNum = Number(m[2]);
  if (!Number.isInteger(rowNum) || rowNum < 1 || rowNum > 1_048_576) {
    throw new Error(`Row out of range in "${ref}"`);
  }
  return { sheetName, row: rowNum - 1, col };
}

export function parseA1Range(ref: string, maxRowsHint = 200): ParsedA1Range {
  const { sheetName, body } = splitSheetPrefix(ref);
  const parts = body.split(':').map((p) => p.trim());
  if (parts.length === 1) {
    // Support whole-column "A" or whole-row "1" or single cell "B2"
    if (/^\$?[A-Za-z]+$/.test(parts[0])) {
      const c = colLettersToIndex(parts[0].replace(/^\$/, ''));
      return { sheetName, startRow: 0, startCol: c, endRow: Math.max(0, maxRowsHint - 1), endCol: c };
    }
    if (/^\$?\d+$/.test(parts[0])) {
      const r = Number(parts[0].replace(/^\$/, '')) - 1;
      if (r < 0) throw new Error(`Invalid row reference: "${ref}"`);
      return { sheetName, startRow: r, startCol: 0, endRow: r, endCol: 25 };
    }
    const cell = parseA1Cell(parts[0]);
    return {
      sheetName,
      startRow: cell.row,
      startCol: cell.col,
      endRow: cell.row,
      endCol: cell.col,
    };
  }
  if (parts.length !== 2) {
    throw new Error(`Invalid A1 range reference: "${ref}"`);
  }
  // Support whole-column range "A:F"
  if (/^\$?[A-Za-z]+$/.test(parts[0]) && /^\$?[A-Za-z]+$/.test(parts[1])) {
    const c1 = colLettersToIndex(parts[0].replace(/^\$/, ''));
    const c2 = colLettersToIndex(parts[1].replace(/^\$/, ''));
    return {
      sheetName,
      startRow: 0,
      startCol: Math.min(c1, c2),
      endRow: Math.max(0, maxRowsHint - 1),
      endCol: Math.max(c1, c2),
    };
  }
  // Support whole-row range "2:10"
  if (/^\$?\d+$/.test(parts[0]) && /^\$?\d+$/.test(parts[1])) {
    const r1 = Number(parts[0].replace(/^\$/, '')) - 1;
    const r2 = Number(parts[1].replace(/^\$/, '')) - 1;
    if (r1 < 0 || r2 < 0) throw new Error(`Invalid row range: "${ref}"`);
    return {
      sheetName,
      startRow: Math.min(r1, r2),
      startCol: 0,
      endRow: Math.max(r1, r2),
      endCol: 25,
    };
  }

  const p1 = parseA1Cell(parts[0]);
  const p2 = parseA1Cell(parts[1]);
  return {
    sheetName: sheetName ?? p1.sheetName ?? p2.sheetName,
    startRow: Math.min(p1.row, p2.row),
    startCol: Math.min(p1.col, p2.col),
    endRow: Math.max(p1.row, p2.row),
    endCol: Math.max(p1.col, p2.col),
  };
}

/**
 * Shifts relative A1 references inside an Excel formula by (deltaRow, deltaCol)
 * while respecting $ absolute locks and skipping string literals.
 */
export function shiftFormulaReferences(
  formula: string,
  deltaRow: number,
  deltaCol: number,
): string {
  if (!formula || (deltaRow === 0 && deltaCol === 0)) return formula;
  let out = '';
  let i = 0;
  let inQuotes = false;
  let inSingleQuotes = false;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' && !inSingleQuotes) {
      inQuotes = !inQuotes;
      out += ch;
      i++;
      continue;
    }
    if (inQuotes) {
      out += ch;
      i++;
      continue;
    }
    if (ch === "'") {
      if (inSingleQuotes && formula[i + 1] === "'") {
        out += "''";
        i += 2;
        continue;
      }
      inSingleQuotes = !inSingleQuotes;
      out += ch;
      i++;
      continue;
    }
    if (inSingleQuotes) {
      out += ch;
      i++;
      continue;
    }
    // Avoid matching mid-identifier (e.g. "LOG10" or "SUMIF" or "Sheet1")
    const prev = i > 0 ? formula[i - 1] : '';
    const isBoundary = !/[A-Za-z0-9_.]/.test(prev);
    if (isBoundary) {
      const sub = formula.slice(i);
      const m = sub.match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/);
      if (m) {
        const [full, colLock, colStr, rowLock, rowStr] = m;
        // Skip if immediately followed by '!' (sheet name like Q1!)
        if (formula[i + full.length] !== '!') {
          const origCol = colLettersToIndex(colStr);
          const origRow = Number(rowStr) - 1;
          const nextCol = colLock ? origCol : Math.max(0, origCol + deltaCol);
          const nextRow = rowLock ? origRow : Math.max(0, origRow + deltaRow);
          out += `${colLock}${colIndexToLetters(nextCol)}${rowLock}${nextRow + 1}`;
          i += full.length;
          continue;
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

// ============================================================================
// Spreadsheet Read & Introspection Tools (LLM-Optimized & Token-Bounded)
// ============================================================================

const EXCEL_ERROR_RE = /^#(REF!|NAME\?|VALUE!|DIV\/0!|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i;

function extractCellDisplayValue(cell: SheetCellData | undefined): string | number | boolean | null {
  if (!cell) return null;
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  if (cell.p && typeof cell.p === 'object') {
    const body = (cell.p as Record<string, unknown>).body as Record<string, unknown> | undefined;
    if (body && typeof body.dataStream === 'string') {
      const cleaned = body.dataStream.replace(/\r?\n+$/g, '').trim();
      if (cleaned) return cleaned;
    }
  }
  return null;
}

function getSheetBounds(sheet: SheetSnapshotView): {
  populatedCells: number;
  formulaCount: number;
  usedRows: number;
  usedCols: number;
  errorCells: Array<{ ref: string; value: string; formula?: string }>;
} {
  let populatedCells = 0;
  let formulaCount = 0;
  let maxR = -1;
  let maxC = -1;
  const errorCells: Array<{ ref: string; value: string; formula?: string }> = [];

  for (const [rKey, rowObj] of Object.entries(sheet.cellData)) {
    const r = Number(rKey);
    if (!Number.isInteger(r) || r < 0) continue;
    for (const [cKey, cell] of Object.entries(rowObj)) {
      const c = Number(cKey);
      if (!Number.isInteger(c) || c < 0) continue;
      const val = extractCellDisplayValue(cell);
      const hasFormula = typeof cell.f === 'string' && cell.f.trim().length > 0;
      if (val !== null || hasFormula) {
        populatedCells++;
        if (hasFormula) formulaCount++;
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
        if (typeof val === 'string' && EXCEL_ERROR_RE.test(val.trim()) && errorCells.length < 30) {
          errorCells.push({
            ref: formatA1Cell(r, c),
            value: val.trim(),
            ...(hasFormula ? { formula: cell.f!.trim() } : {}),
          });
        }
      }
    }
  }
  return {
    populatedCells,
    formulaCount,
    usedRows: maxR + 1,
    usedCols: maxC + 1,
    errorCells,
  };
}

export function resolveSheetFromSnapshot(
  wb: WorkbookSnapshotView,
  sheetName?: string,
): SheetSnapshotView {
  const ordered = wb.sheetOrder
    .map((id) => wb.sheets[id])
    .filter((s): s is SheetSnapshotView => Boolean(s));
  if (ordered.length === 0) {
    throw new Error('Workbook contains no sheets.');
  }
  if (!sheetName || !sheetName.trim()) {
    if (wb.activeSheetId && wb.sheets[wb.activeSheetId]) {
      return wb.sheets[wb.activeSheetId];
    }
    return ordered[0];
  }
  const wanted = sheetName.trim();
  const wantedLower = wanted.toLowerCase();
  const match =
    ordered.find((s) => s.name === wanted) ??
    ordered.find((s) => s.name.toLowerCase() === wantedLower) ??
    ordered.find((s) => s.id === wanted);
  if (!match) {
    throw new Error(
      `Sheet "${wanted}" not found. Available sheets: ${ordered.map((s) => s.name).join(', ')}`,
    );
  }
  return match;
}

export interface SheetColumnProfile {
  col: string;
  header: string;
  inferredType: 'number' | 'string' | 'formula' | 'mixed' | 'empty';
  nonEmptyCount: number;
  sampleValues: Array<string | number | boolean>;
  min?: number;
  max?: number;
  sum?: number;
}

export interface SheetOverviewResult {
  workbookName: string;
  activeSheetName: string;
  sheets: Array<{
    id: string;
    name: string;
    usedRows: number;
    usedCols: number;
    usedRangeA1: string;
    populatedCells: number;
    formulaCount: number;
    mergeCount: number;
    merges: string[];
    errorCells: Array<{ ref: string; value: string; formula?: string }>;
    charts: Array<{
      id: string;
      chartType: SheetChartType;
      title: string;
      dataRange?: string;
      categoriesRange?: string;
      seriesCount: number;
    }>;
    columns: SheetColumnProfile[];
    sampleRows: Array<{ row: number; cells: Record<string, string | number | boolean | null> }>;
  }>;
}

export function getSheetOverview(
  ydoc: Y.Doc,
  opts?: { sampleRows?: number; maxProfileCols?: number; sheetName?: string },
): SheetOverviewResult {
  const sampleRowLimit = Math.max(1, Math.min(20, opts?.sampleRows ?? 6));
  const maxProfileCols = Math.max(1, Math.min(40, opts?.maxProfileCols ?? 20));
  const wb = new UniverYjsModel(ydoc).toWorkbookSnapshot();
  const activeSheet = resolveSheetFromSnapshot(wb, opts?.sheetName);

  const sheets = wb.sheetOrder
    .map((id) => wb.sheets[id])
    .filter((s): s is SheetSnapshotView => Boolean(s))
    .map((sheet) => {
      const bounds = getSheetBounds(sheet);
      const colLimit = Math.min(bounds.usedCols, maxProfileCols);
      // Detect likely header row (first row with >= 2 non-empty cells, else row 0)
      let headerRowIdx = 0;
      for (let r = 0; r < Math.min(5, bounds.usedRows); r++) {
        const rowCells = sheet.cellData[r];
        if (!rowCells) continue;
        const count = Object.values(rowCells).filter((c) => extractCellDisplayValue(c) !== null).length;
        if (count >= 2) {
          headerRowIdx = r;
          break;
        }
      }

      const columns: SheetColumnProfile[] = [];
      for (let c = 0; c < colLimit; c++) {
        const colLetter = colIndexToLetters(c);
        const headerVal = extractCellDisplayValue(sheet.cellData[headerRowIdx]?.[c]);
        let numCount = 0;
        let strCount = 0;
        let formulaColCount = 0;
        let nonEmpty = 0;
        let minVal = Infinity;
        let maxVal = -Infinity;
        let sumVal = 0;
        const samples: Array<string | number | boolean> = [];

        const scanRows = Math.min(bounds.usedRows, 500);
        for (let r = headerRowIdx + 1; r < scanRows; r++) {
          const cell = sheet.cellData[r]?.[c];
          if (!cell) continue;
          const v = extractCellDisplayValue(cell);
          const hasF = typeof cell.f === 'string' && cell.f.trim().length > 0;
          if (v === null && !hasF) continue;
          nonEmpty++;
          if (hasF) formulaColCount++;
          if (typeof v === 'number' && Number.isFinite(v)) {
            numCount++;
            if (v < minVal) minVal = v;
            if (v > maxVal) maxVal = v;
            sumVal += v;
          } else if (v !== null) {
            strCount++;
          }
          if (samples.length < 4 && v !== null) {
            samples.push(v);
          }
        }

        let inferredType: SheetColumnProfile['inferredType'] = 'empty';
        if (nonEmpty > 0) {
          if (formulaColCount >= nonEmpty * 0.6) inferredType = 'formula';
          else if (numCount > 0 && strCount === 0) inferredType = 'number';
          else if (strCount > 0 && numCount === 0) inferredType = 'string';
          else inferredType = 'mixed';
        }

        columns.push({
          col: colLetter,
          header: headerVal !== null ? String(headerVal) : `(列 ${colLetter})`,
          inferredType,
          nonEmptyCount: nonEmpty,
          sampleValues: samples,
          ...(numCount > 0
            ? {
                min: Number(minVal.toFixed(4)),
                max: Number(maxVal.toFixed(4)),
                sum: Number(sumVal.toFixed(4)),
              }
            : {}),
        });
      }

      const sampleRows: Array<{ row: number; cells: Record<string, string | number | boolean | null> }> = [];
      for (let r = 0; r < Math.min(bounds.usedRows, sampleRowLimit); r++) {
        const rowCells = sheet.cellData[r];
        if (!rowCells) continue;
        const cells: Record<string, string | number | boolean | null> = {};
        let hasAny = false;
        for (let c = 0; c < colLimit; c++) {
          const cell = rowCells[c];
          if (!cell) continue;
          const v = extractCellDisplayValue(cell);
          const f = typeof cell.f === 'string' && cell.f.trim() ? cell.f.trim() : null;
          if (v !== null || f !== null) {
            cells[formatA1Cell(r, c)] = f ? (v !== null ? `${v} (${f})` : f) : v;
            hasAny = true;
          }
        }
        if (hasAny) sampleRows.push({ row: r + 1, cells });
      }

      return {
        id: sheet.id,
        name: sheet.name,
        usedRows: bounds.usedRows,
        usedCols: bounds.usedCols,
        usedRangeA1:
          bounds.usedRows > 0 && bounds.usedCols > 0
            ? formatA1Range(0, 0, bounds.usedRows - 1, bounds.usedCols - 1)
            : 'A1',
        populatedCells: bounds.populatedCells,
        formulaCount: bounds.formulaCount,
        mergeCount: sheet.mergeData.length,
        merges: sheet.mergeData
          .slice(0, 30)
          .map((m) => formatA1Range(m.startRow, m.startColumn, m.endRow, m.endColumn)),
        errorCells: bounds.errorCells,
        charts: (wb.charts ?? [])
          .filter((ch) => ch.sheetId === sheet.id)
          .map((ch) => ({
            id: ch.id,
            chartType: ch.chartType,
            title: ch.title,
            ...(ch.dataRange ? { dataRange: ch.dataRange } : {}),
            ...(ch.categoriesRange ? { categoriesRange: ch.categoriesRange } : {}),
            seriesCount: ch.series?.length ?? 0,
          })),
        columns,
        sampleRows,
      };
    });

  return {
    workbookName: wb.name,
    activeSheetName: activeSheet.name,
    sheets,
  };
}

export function readSheetRange(
  ydoc: Y.Doc,
  opts: {
    sheetName?: string;
    range?: string;
    maxRows?: number;
    maxCols?: number;
    includeFormulas?: boolean;
  },
) {
  const wb = new UniverYjsModel(ydoc).toWorkbookSnapshot();
  const parsed = opts.range ? parseA1Range(opts.range, 500) : null;
  const sheet = resolveSheetFromSnapshot(wb, parsed?.sheetName ?? opts.sheetName);
  const bounds = getSheetBounds(sheet);

  const maxRows = Math.max(1, Math.min(300, opts.maxRows ?? 100));
  const maxCols = Math.max(1, Math.min(50, opts.maxCols ?? 26));
  const includeFormulas = opts.includeFormulas !== false;

  const startRow = parsed ? parsed.startRow : 0;
  const startCol = parsed ? parsed.startCol : 0;
  const rawEndRow = parsed ? parsed.endRow : Math.max(0, bounds.usedRows - 1);
  const rawEndCol = parsed ? parsed.endCol : Math.max(0, bounds.usedCols - 1);

  const endRow = Math.min(rawEndRow, startRow + maxRows - 1);
  const endCol = Math.min(rawEndCol, startCol + maxCols - 1);

  const columns: string[] = [];
  for (let c = startCol; c <= endCol; c++) columns.push(colIndexToLetters(c));

  const rows: Array<{
    row: number;
    values: Array<string | number | boolean | null>;
    formulas?: Record<string, string>;
  }> = [];

  for (let r = startRow; r <= endRow; r++) {
    const rowCells = sheet.cellData[r];
    const values: Array<string | number | boolean | null> = [];
    const formulas: Record<string, string> = {};
    let hasContent = false;
    for (let c = startCol; c <= endCol; c++) {
      const cell = rowCells?.[c];
      const v = extractCellDisplayValue(cell);
      const f = typeof cell?.f === 'string' && cell.f.trim() ? cell.f.trim() : null;
      if (v !== null || f !== null) hasContent = true;
      if (includeFormulas && f) {
        formulas[formatA1Cell(r, c)] = f;
        values.push(v !== null ? v : f);
      } else {
        values.push(v);
      }
    }
    if (hasContent || parsed) {
      rows.push({
        row: r + 1,
        values,
        ...(Object.keys(formulas).length > 0 ? { formulas } : {}),
      });
    }
  }

  return {
    sheetId: sheet.id,
    sheetName: sheet.name,
    rangeA1: formatA1Range(startRow, startCol, endRow, endCol),
    usedRows: bounds.usedRows,
    usedCols: bounds.usedCols,
    truncatedRows: rawEndRow > endRow,
    truncatedCols: rawEndCol > endCol,
    columns,
    rows,
  };
}

export function querySheetCells(
  ydoc: Y.Doc,
  opts: {
    sheetName?: string;
    query?: string;
    column?: string;
    formulaOnly?: boolean;
    errorsOnly?: boolean;
    minValue?: number;
    maxValue?: number;
    limit?: number;
  },
) {
  const wb = new UniverYjsModel(ydoc).toWorkbookSnapshot();
  const sheet = resolveSheetFromSnapshot(wb, opts.sheetName);
  const limit = Math.max(1, Math.min(200, opts.limit ?? 50));
  const targetCol = opts.column ? colLettersToIndex(opts.column) : null;
  const queryLower = opts.query?.trim().toLowerCase();

  const matches: Array<{
    ref: string;
    row: number;
    col: string;
    value: string | number | boolean | null;
    formula?: string;
  }> = [];

  const rowNums = Object.keys(sheet.cellData)
    .map(Number)
    .filter((n) => Number.isInteger(n) && n >= 0)
    .sort((a, b) => a - b);

  for (const r of rowNums) {
    const rowObj = sheet.cellData[r];
    if (!rowObj) continue;
    const colNums = Object.keys(rowObj)
      .map(Number)
      .filter((n) => Number.isInteger(n) && n >= 0)
      .sort((a, b) => a - b);

    for (const c of colNums) {
      if (targetCol !== null && c !== targetCol) continue;
      const cell = rowObj[c];
      const v = extractCellDisplayValue(cell);
      const f = typeof cell.f === 'string' && cell.f.trim() ? cell.f.trim() : undefined;
      if (v === null && !f) continue;

      if (opts.formulaOnly && !f) continue;
      if (opts.errorsOnly && !(typeof v === 'string' && EXCEL_ERROR_RE.test(v.trim()))) continue;
      if (opts.minValue !== undefined && !(typeof v === 'number' && v >= opts.minValue)) continue;
      if (opts.maxValue !== undefined && !(typeof v === 'number' && v <= opts.maxValue)) continue;
      if (queryLower) {
        const hay = `${v ?? ''} ${f ?? ''}`.toLowerCase();
        if (!hay.includes(queryLower)) continue;
      }

      matches.push({
        ref: formatA1Cell(r, c),
        row: r + 1,
        col: colIndexToLetters(c),
        value: v,
        ...(f ? { formula: f } : {}),
      });
      if (matches.length >= limit) break;
    }
    if (matches.length >= limit) break;
  }

  return {
    sheetName: sheet.name,
    matchCount: matches.length,
    truncated: matches.length >= limit,
    matches,
  };
}

// ============================================================================
// Unified Structured Spreadsheet Operations (Shared by AI Copilot & MCP!)
// ============================================================================

export interface SheetCellStylePatch {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  fontFamily?: string;
  textColor?: string;
  bgColor?: string;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  numberFormat?: string;
  border?: 'thin' | 'medium' | 'none';
  borderColor?: string;
}

export type SheetToolOperation =
  | {
      op: 'write_range';
      sheetName?: string;
      startCell: string;
      values: Array<Array<string | number | boolean | null>>;
    }
  | {
      op: 'fill_formula';
      sheetName?: string;
      sourceCell: string;
      targetRange: string;
      formula?: string;
    }
  | {
      op: 'clear_range';
      sheetName?: string;
      range: string;
      clearStyles?: boolean;
    }
  | {
      op: 'format_range';
      sheetName?: string;
      range: string;
      style: SheetCellStylePatch;
    }
  | {
      op: 'insert_rows';
      sheetName?: string;
      atRow: number; // 1-based
      count: number;
    }
  | {
      op: 'delete_rows';
      sheetName?: string;
      atRow: number; // 1-based
      count: number;
    }
  | {
      op: 'insert_cols';
      sheetName?: string;
      atCol: string; // e.g. 'C'
      count: number;
    }
  | {
      op: 'delete_cols';
      sheetName?: string;
      atCol: string; // e.g. 'C'
      count: number;
    }
  | {
      op: 'merge_cells';
      sheetName?: string;
      range: string;
    }
  | {
      op: 'unmerge_cells';
      sheetName?: string;
      range: string;
    }
  | {
      op: 'set_column_width';
      sheetName?: string;
      range: string; // e.g. 'A:E' or 'C'
      width: number;
    }
  | {
      op: 'set_row_height';
      sheetName?: string;
      startRow: number; // 1-based
      endRow?: number;
      height: number;
    }
  | {
      op: 'set_freeze';
      sheetName?: string;
      rows: number;
      cols: number;
    }
  | {
      op: 'create_sheet';
      name: string;
      index?: number;
    }
  | {
      op: 'rename_sheet';
      sheetName: string;
      newName: string;
    }
  | {
      op: 'delete_sheet';
      sheetName: string;
    }
  | {
      op: 'sort_range';
      sheetName?: string;
      range: string;
      sortByCol: string; // column letter e.g. 'C'
      order?: 'asc' | 'desc';
      hasHeader?: boolean;
    }
  | {
      op: 'deduplicate_rows';
      sheetName?: string;
      range: string;
      keyCols?: string[];
      hasHeader?: boolean;
    }
  | {
      op: 'create_summary_sheet';
      sourceSheetName?: string;
      targetSheetName: string;
      groupByCol: string;
      valueCols: string[];
      aggregation?: 'SUM' | 'COUNT' | 'AVERAGE';
      headerRow?: number; // 1-based, default 1
    }
  | {
      op: 'add_chart';
      sheetName?: string;
      chartType: SheetChartType;
      title: string;
      subtitle?: string;
      dataRange?: string;
      categoriesRange?: string;
      series?: SheetChartSeriesSpec[];
      anchorCell?: string;
      anchorRow?: number;
      anchorCol?: number;
      colSpan?: number;
      rowSpan?: number;
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      showLegend?: boolean;
      legendPosition?: 'top' | 'bottom' | 'right';
      showDataLabels?: boolean;
      smooth?: boolean;
      palette?: SheetChartPalette;
      unitSuffix?: string;
    }
  | {
      op: 'update_chart';
      chartId?: string;
      titleMatch?: string;
      sheetName?: string;
      chartType?: SheetChartType;
      title?: string;
      subtitle?: string;
      dataRange?: string;
      categoriesRange?: string;
      series?: SheetChartSeriesSpec[];
      anchorCell?: string;
      anchorRow?: number;
      anchorCol?: number;
      colSpan?: number;
      rowSpan?: number;
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      showLegend?: boolean;
      legendPosition?: 'top' | 'bottom' | 'right';
      showDataLabels?: boolean;
      smooth?: boolean;
      palette?: SheetChartPalette;
      unitSuffix?: string;
    }
  | {
      op: 'delete_chart';
      chartId?: string;
      titleMatch?: string;
      sheetName?: string;
    }
  | {
      op: 'auto_fit';
      sheetName?: string;
      range?: string;
      columns?: boolean;
      rows?: boolean;
    }
  | {
      op: 'set_filter';
      sheetName?: string;
      range?: string;
      clear?: boolean;
    }
  | {
      op: 'add_conditional_format';
      sheetName?: string;
      range: string;
      ruleType:
        | 'dataBar'
        | 'colorScale'
        | 'greaterThan'
        | 'lessThan'
        | 'between'
        | 'equal'
        | 'textContains'
        | 'negative';
      value?: number | string;
      value2?: number;
      bgColor?: string;
      textColor?: string;
      positiveColor?: string;
      negativeColor?: string;
      minColor?: string;
      midColor?: string;
      maxColor?: string;
    }
  | {
      op: 'set_cell_note';
      sheetName?: string;
      cell: string;
      note: string;
    }
  | {
      op: 'create_styled_table';
      sheetName?: string;
      startCell?: string;
      headers: string[];
      rows: Array<Array<string | number | boolean | null>>;
      totalRow?: boolean;
      totalLabel?: string;
      numberFormats?: Record<string, string>;
      theme?: 'business' | 'emerald' | 'slate';
      freezeHeader?: boolean;
      autoFit?: boolean;
    }
  | {
      op: 'add_total_row';
      sheetName?: string;
      label?: string;
      startRow?: number;
      endRow?: number;
    }
  | {
      op: 'add_calculated_column';
      sheetName?: string;
      header: string;
      formula: string;
      col?: string;
      startRow?: number;
      endRow?: number;
      numberFormat?: string;
    };

export interface SheetCellDiffItem {
  sheetName: string;
  ref: string;
  before: string;
  after: string;
}

export interface SheetBatchApplyResult {
  dryRun: boolean;
  operationsApplied: number;
  affectedCellCount: number;
  affectedRanges: string[];
  summaryLines: string[];
  cellDiffs: SheetCellDiffItem[];
  isHighRisk: boolean;
  warnings: string[];
}

function hashStyleObj(obj: Record<string, unknown>): string {
  const str = JSON.stringify(obj);
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `ai_st_${(h >>> 0).toString(36)}`;
}

const NAMED_HEX_COLORS: Record<string, string> = {
  red: '#DC2626',
  blue: '#2563EB',
  green: '#16A34A',
  gray: '#64748B',
  grey: '#64748B',
  yellow: '#EAB308',
  orange: '#EA580C',
  white: '#FFFFFF',
  black: '#000000',
  purple: '#7C3AED',
  cyan: '#0891B2',
  teal: '#0D9488',
  pink: '#EC4899',
  navy: '#1E3A8A',
  lightgray: '#F1F5F9',
  lightgrey: '#F1F5F9',
  lightblue: '#EFF6FF',
  lightgreen: '#ECFDF5',
  lightyellow: '#FEF9C3',
  lightred: '#FEE2E2',
};

function normalizeHexColor(raw?: string): string | undefined {
  if (!raw || typeof raw !== 'string') return undefined;
  const clean = raw.trim();
  if (!clean) return undefined;
  const lower = clean.toLowerCase();
  if (NAMED_HEX_COLORS[lower]) return NAMED_HEX_COLORS[lower];
  if (/^#[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  if (/^#[0-9a-fA-F]{3}$/.test(clean)) {
    const h = clean.slice(1).toUpperCase();
    return `#${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`;
  }
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    const h = clean.toUpperCase();
    return `#${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`;
  }
  return undefined;
}

function normalizeSheetStylePatch(raw: unknown): SheetCellStylePatch {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {};
  const s = raw as Record<string, unknown>;
  const patch: SheetCellStylePatch = {};
  if (s.bold !== undefined) patch.bold = Boolean(s.bold);
  else if (typeof s.fontWeight === 'string' && s.fontWeight.toLowerCase() === 'bold') patch.bold = true;
  if (s.italic !== undefined) patch.italic = Boolean(s.italic);
  if (s.underline !== undefined) patch.underline = Boolean(s.underline);
  if (s.strike !== undefined) patch.strike = Boolean(s.strike);
  const fs = typeof s.fontSize === 'number' ? s.fontSize : typeof s.fontSize === 'string' ? Number(s.fontSize) : undefined;
  if (fs !== undefined && Number.isFinite(fs)) patch.fontSize = fs;
  if (typeof s.fontFamily === 'string' && s.fontFamily.trim()) patch.fontFamily = s.fontFamily.trim();
  const rawTextColor = s.textColor ?? s.color;
  if (typeof rawTextColor === 'string' && rawTextColor.trim()) patch.textColor = rawTextColor.trim();
  const rawBgColor = s.bgColor ?? s.backgroundColor ?? s.fill ?? s.fillColor;
  if (typeof rawBgColor === 'string' && rawBgColor.trim()) patch.bgColor = rawBgColor.trim();
  const rawAlign = String(s.align ?? s.horizontalAlign ?? s.textAlign ?? '').trim().toLowerCase();
  if (rawAlign === 'left' || rawAlign === 'center' || rawAlign === 'right') patch.align = rawAlign;
  const rawVAlign = String(s.verticalAlign ?? s.vAlign ?? '').trim().toLowerCase();
  if (rawVAlign === 'top' || rawVAlign === 'middle' || rawVAlign === 'bottom') patch.verticalAlign = rawVAlign;
  else if (rawVAlign === 'center') patch.verticalAlign = 'middle';
  const rawWrap = s.wrapText ?? s.wrap;
  if (rawWrap !== undefined) patch.wrapText = Boolean(rawWrap);
  const rawNumFmt = s.numberFormat ?? s.numFmt ?? s.format;
  if (typeof rawNumFmt === 'string' && rawNumFmt.trim()) patch.numberFormat = rawNumFmt.trim();
  const rawBorder = String(s.border ?? '').trim().toLowerCase();
  if (rawBorder === 'thin' || rawBorder === 'medium' || rawBorder === 'none') patch.border = rawBorder;
  else if (s.border === true) patch.border = 'thin';
  if (typeof s.borderColor === 'string' && s.borderColor.trim()) patch.borderColor = s.borderColor.trim();
  return patch;
}

function compileStylePatchToUniver(
  existing: Record<string, unknown> | undefined,
  rawPatch: SheetCellStylePatch,
): Record<string, unknown> {
  const patch = normalizeSheetStylePatch(rawPatch);
  const next: Record<string, unknown> = existing ? { ...existing } : {};
  if (patch.bold !== undefined) next.bl = patch.bold ? 1 : 0;
  if (patch.italic !== undefined) next.it = patch.italic ? 1 : 0;
  if (patch.underline !== undefined) next.ul = { s: patch.underline ? 1 : 0 };
  if (patch.strike !== undefined) next.st = { s: patch.strike ? 1 : 0 };
  if (patch.fontSize !== undefined && Number.isFinite(patch.fontSize)) {
    next.fs = Math.max(6, Math.min(72, Math.round(patch.fontSize)));
  }
  if (patch.fontFamily) next.ff = patch.fontFamily.trim();
  const textRgb = normalizeHexColor(patch.textColor);
  if (textRgb) next.cl = { rgb: textRgb };
  const bgRgb = normalizeHexColor(patch.bgColor);
  if (bgRgb) next.bg = { rgb: bgRgb };
  if (patch.align) {
    next.ht = patch.align === 'left' ? 1 : patch.align === 'center' ? 2 : 3;
  }
  if (patch.verticalAlign) {
    next.vt = patch.verticalAlign === 'top' ? 1 : patch.verticalAlign === 'middle' ? 2 : 3;
  }
  if (patch.wrapText !== undefined) {
    next.tb = patch.wrapText ? 3 : 1;
  }
  if (patch.numberFormat) {
    next.n = { pattern: patch.numberFormat };
  }
  if (patch.border) {
    if (patch.border === 'none') {
      delete next.bd;
    } else {
      const bColor = normalizeHexColor(patch.borderColor) ?? '#CBD5E1';
      const s = patch.border === 'medium' ? 8 : 1;
      const side = { s, cl: { rgb: bColor } };
      next.bd = { t: side, b: side, l: side, r: side };
    }
  }
  return next;
}

function formatCellCompact(cell: SheetCellData | undefined): string {
  if (!cell) return '(空)';
  if (typeof cell.f === 'string' && cell.f.trim()) {
    return cell.v !== undefined && cell.v !== null ? `${cell.f.trim()} [${cell.v}]` : cell.f.trim();
  }
  const v = extractCellDisplayValue(cell);
  return v === null ? '(空)' : String(v);
}

function validateFormulaSyntaxBasic(formula: string): string | null {
  const f = formula.trim();
  if (!f.startsWith('=')) return null;
  let depth = 0;
  let inQuotes = false;
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (ch === '"') inQuotes = !inQuotes;
    if (inQuotes) continue;
    if (ch === '(') depth++;
    else if (ch === ')') depth--;
    if (depth < 0) return `公式括号不匹配: ${f}`;
  }
  if (inQuotes) return `公式引号未闭合: ${f}`;
  if (depth !== 0) return `公式括号未闭合: ${f}`;
  return null;
}

const CHINESE_FORMULA_FUNCTIONS: Array<[string, string]> = [
  ['多条件求和', 'SUMIFS'],
  ['条件求和', 'SUMIF'],
  ['四舍五入', 'ROUND'],
  ['平均值', 'AVERAGE'],
  ['最大值', 'MAX'],
  ['最小值', 'MIN'],
  ['平均', 'AVERAGE'],
  ['求和', 'SUM'],
  ['计数', 'COUNT'],
  ['如果', 'IF'],
];

const FULLWIDTH_FORMULA_CHAR_MAP: Record<string, string> = {
  '＝': '=',
  '（': '(',
  '）': ')',
  '，': ',',
  '：': ':',
  '！': '!',
  '＋': '+',
  '－': '-',
  '＊': '*',
  '／': '/',
  '＜': '<',
  '＞': '>',
  '＄': '$',
  '＇': "'",
  '％': '%',
  '＾': '^',
  '＆': '&',
  '．': '.',
};

function transformOutsideFormulaQuotes(
  formula: string,
  transformChunk: (chunk: string) => string,
): string {
  let out = '';
  let buf = '';
  let inDouble = false;
  let inSingle = false;
  const flush = () => {
    if (buf) {
      out += transformChunk(buf);
      buf = '';
    }
  };
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (inDouble) {
      out += ch;
      if (ch === '"') {
        if (formula[i + 1] === '"') {
          out += '"';
          i++;
        } else {
          inDouble = false;
        }
      }
      continue;
    }
    if (inSingle) {
      out += ch;
      if (ch === "'") {
        if (formula[i + 1] === "'") {
          out += "'";
          i++;
        } else {
          inSingle = false;
        }
      }
      continue;
    }
    if (ch === '"') {
      flush();
      inDouble = true;
      out += ch;
      continue;
    }
    if (ch === "'") {
      flush();
      inSingle = true;
      out += ch;
      continue;
    }
    buf += ch;
  }
  flush();
  return out;
}

/**
 * Automatically wraps unquoted sheet names containing CJK or spaces before `!` in single quotes
 * (e.g. `=利润表!C4` -> `='利润表'!C4`) so Univer's formula engine never throws `#NAME?`.
 */
export function sanitizeExcelFormulaSheetRefs(formula: string, knownSheetNames: string[]): string {
  if (!formula.startsWith('=') || !formula.includes('!')) return formula;
  // Sort longest names first so partial matches don't collide
  const sorted = [...knownSheetNames]
    .filter((n) => n && (/[^A-Za-z0-9_]/.test(n) || /^\d/.test(n)))
    .sort((a, b) => b.length - a.length);
  return transformOutsideFormulaQuotes(formula, (chunk) => {
    let next = chunk;
    for (const name of sorted) {
      const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const re = new RegExp(`(?<![A-Za-z0-9_'])${escaped}!`, 'g');
      const quoted = `'${name.replace(/'/g, "''")}'!`;
      next = next.replace(re, quoted);
    }
    return next;
  });
}

/**
 * Normalizes LLM-generated Excel formulas: converts leading fullwidth `＝` to `=`,
 * fixes fullwidth punctuation/operators/letters/digits and smart quotes outside string literals,
 * translates common Chinese function names (`求和`->`SUM`, `如果`->`IF`, etc.),
 * and quotes unquoted CJK or spaced sheet references before `!`.
 */
export function normalizeExcelFormula(raw: string, knownSheetNames?: string[]): string {
  if (typeof raw !== 'string') return '';
  let trimmed = raw.trim();
  if (!trimmed) return '';
  if (trimmed.startsWith('＝')) {
    trimmed = `=${trimmed.slice(1)}`;
  }
  if (!trimmed.startsWith('=')) return trimmed;

  // Step 1: Convert smart quotes & fullwidth punctuation/alphanumerics outside double-quoted literals
  let normalized = '';
  let inQuotes = false;
  let openedBySmartQuote = false;
  let inSingle = false;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (inQuotes) {
      if (openedBySmartQuote && ch === '”') {
        normalized += '"';
        inQuotes = false;
        openedBySmartQuote = false;
      } else if (!openedBySmartQuote && ch === '"') {
        normalized += '"';
        if (trimmed[i + 1] === '"') {
          normalized += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        normalized += ch;
      }
      continue;
    }
    if (inSingle) {
      if (ch === "'" || ch === '＇') {
        normalized += "'";
        if (trimmed[i + 1] === "'" || trimmed[i + 1] === '＇') {
          normalized += "'";
          i++;
        } else {
          inSingle = false;
        }
      } else {
        normalized += ch;
      }
      continue;
    }
    if (ch === '"') {
      inQuotes = true;
      openedBySmartQuote = false;
      normalized += '"';
      continue;
    }
    if (ch === '“') {
      inQuotes = true;
      openedBySmartQuote = true;
      normalized += '"';
      continue;
    }
    if (ch === '”') {
      normalized += '"';
      continue;
    }
    if (ch === "'" || ch === '＇') {
      inSingle = true;
      normalized += "'";
      continue;
    }
    const mapped = FULLWIDTH_FORMULA_CHAR_MAP[ch];
    if (mapped) {
      normalized += mapped;
      continue;
    }
    const code = ch.charCodeAt(0);
    if (
      (code >= 0xff21 && code <= 0xff3a) ||
      (code >= 0xff41 && code <= 0xff5a) ||
      (code >= 0xff10 && code <= 0xff19)
    ) {
      normalized += String.fromCharCode(code - 0xfee0);
    } else if (code === 0x3000) {
      normalized += ' ';
    } else {
      normalized += ch;
    }
  }

  // Step 2: Map common Chinese Excel function names outside quoted strings
  normalized = transformOutsideFormulaQuotes(normalized, (chunk) => {
    let next = chunk;
    for (const [zh, en] of CHINESE_FORMULA_FUNCTIONS) {
      const re = new RegExp(`(?<![\\u4e00-\\u9fffA-Za-z0-9_])${zh}(?=\\s*\\()`, 'g');
      next = next.replace(re, en);
    }
    return next;
  });

  // Step 3: Quote known sheet names containing spaces/CJK/symbols
  if (knownSheetNames && knownSheetNames.length > 0) {
    normalized = sanitizeExcelFormulaSheetRefs(normalized, knownSheetNames);
  }

  // Step 4: Quote any remaining unquoted CJK or multi-word sheet names before `!` outside string literals
  if (normalized.includes('!')) {
    normalized = transformOutsideFormulaQuotes(normalized, (chunk) =>
      chunk
        .replace(
          /(?<=[=(,:+\-*/<>\s]|^)([A-Za-z0-9_\-\u4e00-\u9fff\u3400-\u4dbf]+(?: [A-Za-z0-9_\-\u4e00-\u9fff\u3400-\u4dbf]+)+)!/g,
          "'$1'!",
        )
        .replace(
          /(?<![A-Za-z0-9_'\u4e00-\u9fff])([A-Za-z0-9_\-\u4e00-\u9fff\u3400-\u4dbf]*[\u4e00-\u9fff\u3400-\u4dbf][A-Za-z0-9_\-\u4e00-\u9fff\u3400-\u4dbf]*)!/g,
          "'$1'!",
        ),
    );
  }

  return normalized;
}

const VALID_CHART_TYPES = new Set<SheetChartType>([
  'column',
  'stacked_column',
  'bar',
  'line',
  'area',
  'pie',
  'doughnut',
  'combo',
  'scatter',
]);

const VALID_PALETTES = new Set<SheetChartPalette>(['business', 'ocean', 'emerald', 'warm', 'vivid']);

function normalizeChartType(raw: unknown): SheetChartType {
  const s = String(raw ?? 'column').trim().toLowerCase();
  if (VALID_CHART_TYPES.has(s as SheetChartType)) return s as SheetChartType;
  if (['col', 'vertical_bar', 'bar_vertical', '柱状图', '柱形图', '簇状柱形图'].includes(s)) return 'column';
  if (['stacked', 'stacked_bar', 'stacked_col', '堆叠柱状图', '堆积柱形图'].includes(s)) return 'stacked_column';
  if (['horizontal_bar', 'hbar', '条形图', '横向柱状图'].includes(s)) return 'bar';
  if (['折线图', '趋势图', '曲线图'].includes(s)) return 'line';
  if (['面积图', '堆叠面积图'].includes(s)) return 'area';
  if (['饼图', '占比图'].includes(s)) return 'pie';
  if (['donut', 'ring', '环形图', '圆环图'].includes(s)) return 'doughnut';
  if (['combination', 'mixed', 'dual_axis', 'column_line', 'bar_line', '组合图', '柱折图', '柱折组合图'].includes(s)) return 'combo';
  if (['xy', 'bubble', '散点图'].includes(s)) return 'scatter';
  return 'column';
}

function normalizeChartSeriesList(raw: unknown): SheetChartSeriesSpec[] | undefined {
  if (!Array.isArray(raw) || raw.length === 0) return undefined;
  const out: SheetChartSeriesSpec[] = [];
  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Record<string, unknown>;
    const valuesRange =
      typeof obj.valuesRange === 'string' && obj.valuesRange.trim()
        ? obj.valuesRange.trim()
        : typeof obj.range === 'string' && obj.range.trim()
          ? obj.range.trim()
          : typeof obj.values === 'string' && obj.values.trim()
            ? obj.values.trim()
            : '';
    if (!valuesRange) continue;
    const spec: SheetChartSeriesSpec = { valuesRange };
    if (typeof obj.name === 'string' && obj.name.trim()) spec.name = obj.name.trim();
    if (typeof obj.color === 'string' && normalizeHexColor(obj.color)) spec.color = normalizeHexColor(obj.color);
    if (obj.seriesType === 'line' || obj.type === 'line') spec.seriesType = 'line';
    else if (obj.seriesType === 'column' || obj.type === 'column' || obj.type === 'bar') spec.seriesType = 'column';
    if (obj.yAxis === 'right' || obj.axis === 'right' || obj.secondaryAxis === true) spec.yAxis = 'right';
    else if (obj.yAxis === 'left' || obj.axis === 'left') spec.yAxis = 'left';
    out.push(spec);
  }
  return out.length > 0 ? out : undefined;
}

function estimateCjkDisplayWidthPx(text: string, fontSize = 11): number {
  let units = 0;
  for (const ch of text) {
    units += ch.charCodeAt(0) > 255 ? 1.85 : 0.95;
  }
  return Math.ceil(units * (fontSize * 0.72) + 22);
}

/**
 * Computes CJK-aware optimal column widths and wrapped multi-line row heights for a worksheet
 * without letting wide merged banner titles blow up column A.
 */
export function computeSheetAutoFit(
  sheet: SheetSnapshotView,
  stylesDict: Record<string, Record<string, unknown>> | undefined,
  opts?: {
    range?: ParsedA1Range;
    columns?: boolean;
    rows?: boolean;
  },
): {
  colUpdates: Array<{ col: number; data: { w: number } }>;
  rowUpdates: Array<{ row: number; data: { h: number } }>;
} {
  const fitCols = opts?.columns !== false;
  const fitRows = opts?.rows !== false;
  const bounds = getSheetBounds(sheet);
  const sr = opts?.range ? opts.range.startRow : 0;
  const er = opts?.range ? Math.min(opts.range.endRow, Math.max(bounds.usedRows - 1, opts.range.startRow)) : Math.max(0, bounds.usedRows - 1);
  const sc = opts?.range ? opts.range.startCol : 0;
  const ec = opts?.range ? Math.min(opts.range.endCol, Math.max(bounds.usedCols - 1, opts.range.startCol)) : Math.max(0, bounds.usedCols - 1);

  // Build quick merge lookup for horizontal spans
  const mergeSpanWidthCols = new Map<string, number>();
  for (const m of sheet.mergeData) {
    mergeSpanWidthCols.set(`${m.startRow}:${m.startColumn}`, m.endColumn - m.startColumn + 1);
  }

  const colWidthMap = new Map<number, number>();
  for (let c = sc; c <= ec; c++) {
    const existingW = sheet.columnData?.[c]?.w;
    colWidthMap.set(c, typeof existingW === 'number' && existingW > 0 ? existingW : (sheet.defaultColumnWidth ?? 116));
  }

  const colUpdates: Array<{ col: number; data: { w: number } }> = [];
  if (fitCols && bounds.usedRows > 0 && bounds.usedCols > 0) {
    for (let c = sc; c <= ec; c++) {
      let maxW = 76;
      for (let r = sr; r <= er; r++) {
        const cell = sheet.cellData[r]?.[c];
        if (!cell) continue;
        // Skip multi-column merged banner titles so they don't over-widen column A
        const spanCols = mergeSpanWidthCols.get(`${r}:${c}`) ?? 1;
        if (spanCols > 1) continue;
        const val = extractCellDisplayValue(cell);
        const text =
          val !== null
            ? String(val)
            : typeof cell.f === 'string' && cell.f
              ? '123,456.78%'
              : '';
        if (!text) continue;
        const style = typeof cell.s === 'string' ? stylesDict?.[cell.s] : undefined;
        const fs = typeof style?.fs === 'number' ? style.fs : 11;
        const isWrap = style?.tb === 3;
        const lines = text.split(/\r?\n/);
        const longest = lines.reduce((a, b) => (b.length > a.length ? b : a), '');
        const needed = estimateCjkDisplayWidthPx(longest, fs);
        // Cap wrapped description columns at 320px so row height wraps gracefully instead of stretching off-screen
        const capped = isWrap ? Math.min(320, needed) : Math.min(380, needed);
        if (capped > maxW) maxW = capped;
      }
      const finalW = Math.max(76, Math.min(380, Math.round(maxW)));
      colWidthMap.set(c, finalW);
      colUpdates.push({ col: c, data: { w: finalW } });
    }
  }

  const rowUpdates: Array<{ row: number; data: { h: number } }> = [];
  if (fitRows && bounds.usedRows > 0 && bounds.usedCols > 0) {
    for (let r = sr; r <= er; r++) {
      const rowCells = sheet.cellData[r];
      if (!rowCells) continue;
      let maxH = sheet.rowData?.[r]?.h ?? (sheet.defaultRowHeight ?? 26);
      let needsBump = false;
      for (let c = sc; c <= ec; c++) {
        const cell = rowCells[c];
        if (!cell) continue;
        const val = extractCellDisplayValue(cell);
        if (val === null) continue;
        const text = String(val);
        if (!text) continue;
        const style = typeof cell.s === 'string' ? stylesDict?.[cell.s] : undefined;
        const fs = typeof style?.fs === 'number' ? style.fs : 11;
        const isWrap = style?.tb === 3;
        const hasNewline = text.includes('\n');
        if (!isWrap && !hasNewline && fs <= 13) continue;

        const spanCols = mergeSpanWidthCols.get(`${r}:${c}`) ?? 1;
        let availW = 0;
        for (let k = 0; k < spanCols; k++) {
          availW += colWidthMap.get(c + k) ?? sheet.columnData?.[c + k]?.w ?? (sheet.defaultColumnWidth ?? 116);
        }
        const effectiveW = Math.max(60, availW - 16);
        const explicitLines = text.split(/\r?\n/);
        let totalLines = 0;
        for (const ln of explicitLines) {
          if (!isWrap) {
            totalLines += 1;
          } else {
            const linePx = estimateCjkDisplayWidthPx(ln, fs) - 18;
            totalLines += Math.max(1, Math.ceil(linePx / effectiveW));
          }
        }
        const lineHeightPx = Math.max(19, Math.round(fs * 1.65));
        const neededH = Math.min(240, Math.max(26, totalLines * lineHeightPx + 10));
        if (neededH > maxH) {
          maxH = neededH;
          needsBump = true;
        }
      }
      if (needsBump || maxH > (sheet.rowData?.[r]?.h ?? 26)) {
        rowUpdates.push({ row: r, data: { h: Math.round(maxH) } });
      }
    }
  }

  return { colUpdates, rowUpdates };
}

/**
 * Computes a clean, non-overlapping Excel cell anchor (anchorRow, anchorCol, colSpan, rowSpan)
 * so charts are embedded right inside empty worksheet cells beside or below the data table
 * (never floating on top of frozen headers or data cells!).
 */
export function computeSmartChartAnchor(
  sheet: SheetSnapshotView,
  existingChartsOnSheet: SheetChartConfig[],
  preferred?: { anchorRow?: number; anchorCol?: number; colSpan?: number; rowSpan?: number },
): { anchorRow: number; anchorCol: number; colSpan: number; rowSpan: number; w: number; h: number } {
  const colSpan = Math.max(3, Math.min(12, Math.round(preferred?.colSpan ?? 5)));
  const rowSpan = Math.max(8, Math.min(26, Math.round(preferred?.rowSpan ?? 13)));
  const w = colSpan * 100;
  const h = rowSpan * 25;

  if (preferred?.anchorRow !== undefined && preferred?.anchorCol !== undefined) {
    return {
      anchorRow: Math.max(0, Math.floor(preferred.anchorRow)),
      anchorCol: Math.max(0, Math.floor(preferred.anchorCol)),
      colSpan,
      rowSpan,
      w,
      h,
    };
  }

  const bounds = getSheetBounds(sheet);
  const frozenRows = sheet.freeze?.ySplit ?? 0;
  const usedCols = Math.max(1, bounds.usedCols);
  const usedRows = Math.max(1, bounds.usedRows);
  const idx = existingChartsOnSheet.length;

  // Standard tables (<= 10 columns): dock charts neatly in empty columns immediately to the right of data!
  // Start below frozen header rows so the chart never sits under frozen row panes.
  if (usedCols <= 10) {
    const baseCol = Math.max(usedCols + 1, 5);
    const baseRow = Math.max(frozenRows, 1);
    const stackIdx = idx % 3;
    const panelColIdx = Math.floor(idx / 3);
    const anchorCol = baseCol + panelColIdx * (colSpan + 1);
    const anchorRow = baseRow + stackIdx * (rowSpan + 1);
    return { anchorRow, anchorCol, colSpan, rowSpan, w, h };
  }

  // Wide tables (> 10 columns): arrange charts cleanly in a 2-column dashboard below the table!
  const baseRow = Math.max(frozenRows, usedRows + 2);
  const anchorCol = (idx % 2) * (colSpan + 1);
  const anchorRow = baseRow + Math.floor(idx / 2) * (rowSpan + 1);
  return { anchorRow, anchorCol, colSpan, rowSpan, w, h };
}

const MAX_CELLS_PER_BATCH = 5_000;
const MAX_OPS_PER_BATCH = 80;

const SHEET_OP_ALIASES: Record<string, SheetToolOperation['op']> = {
  write_range: 'write_range',
  set_cell: 'write_range',
  set_cells: 'write_range',
  set_value: 'write_range',
  write_cell: 'write_range',
  write_cells: 'write_range',
  update_cell: 'write_range',
  update_range: 'write_range',
  set_range: 'write_range',
  fill_formula: 'fill_formula',
  set_formula: 'fill_formula',
  write_formula: 'fill_formula',
  apply_formula: 'fill_formula',
  autofill: 'fill_formula',
  clear_range: 'clear_range',
  format_range: 'format_range',
  style_range: 'format_range',
  set_style: 'format_range',
  format_cells: 'format_range',
  format_cell: 'format_range',
  insert_rows: 'insert_rows',
  delete_rows: 'delete_rows',
  insert_cols: 'insert_cols',
  delete_cols: 'delete_cols',
  merge_cells: 'merge_cells',
  merge: 'merge_cells',
  unmerge_cells: 'unmerge_cells',
  unmerge: 'unmerge_cells',
  set_column_width: 'set_column_width',
  set_row_height: 'set_row_height',
  set_freeze: 'set_freeze',
  freeze: 'set_freeze',
  freeze_panes: 'set_freeze',
  create_sheet: 'create_sheet',
  add_sheet: 'create_sheet',
  new_sheet: 'create_sheet',
  insert_sheet: 'create_sheet',
  rename_sheet: 'rename_sheet',
  delete_sheet: 'delete_sheet',
  sort_range: 'sort_range',
  sort: 'sort_range',
  deduplicate_rows: 'deduplicate_rows',
  dedupe: 'deduplicate_rows',
  deduplicate: 'deduplicate_rows',
  create_summary_sheet: 'create_summary_sheet',
  add_chart: 'add_chart',
  chart: 'add_chart',
  create_chart: 'add_chart',
  insert_chart: 'add_chart',
  update_chart: 'update_chart',
  delete_chart: 'delete_chart',
  auto_fit: 'auto_fit',
  autofit: 'auto_fit',
  auto_resize: 'auto_fit',
  set_filter: 'set_filter',
  filter: 'set_filter',
  add_conditional_format: 'add_conditional_format',
  conditional_format: 'add_conditional_format',
  set_cell_note: 'set_cell_note',
  add_note: 'set_cell_note',
  add_comment: 'set_cell_note',
  create_styled_table: 'create_styled_table',
  create_table: 'create_styled_table',
  styled_table: 'create_styled_table',
  add_total_row: 'add_total_row',
  append_total_row: 'add_total_row',
  total_row: 'add_total_row',
  add_calculated_column: 'add_calculated_column',
  add_formula_column: 'add_calculated_column',
  calculated_column: 'add_calculated_column',
};

const FLAT_STYLE_KEYS = [
  'bold',
  'italic',
  'underline',
  'strike',
  'fontSize',
  'fontFamily',
  'fontWeight',
  'textColor',
  'color',
  'bgColor',
  'backgroundColor',
  'fill',
  'fillColor',
  'align',
  'horizontalAlign',
  'textAlign',
  'verticalAlign',
  'vAlign',
  'wrapText',
  'wrap',
  'numberFormat',
  'numFmt',
  'format',
  'border',
  'borderColor',
];

/**
 * Normalizes common LLM field aliases into canonical SheetToolOperation shapes
 * and emits crystal-clear actionable errors when required parameters are missing.
 */
export function normalizeSheetOperation(rawOp: unknown): SheetToolOperation {
  if (!rawOp || typeof rawOp !== 'object' || Array.isArray(rawOp)) {
    throw new Error('操作项必须是 JSON 对象，且包含 "op" 字段');
  }
  const r = rawOp as Record<string, unknown>;
  const rawOpName = String(r.op ?? r.action ?? r.type ?? '').trim();
  if (!rawOpName) throw new Error('缺少必需字段 "op"');
  const typeIsOp = r.op === undefined && r.action === undefined;
  const op = SHEET_OP_ALIASES[rawOpName.toLowerCase()] ?? rawOpName;

  const str = (...keys: string[]): string | undefined => {
    for (const k of keys) {
      const v = r[k];
      if (typeof v === 'string' && v.trim()) return v.trim();
    }
    return undefined;
  };
  const sheetAlias = (): string | undefined =>
    str('sheetName', 'sheet', 'sheetId', 'sheet_id', 'sheet_name', 'tabName', 'worksheet', 'worksheetName');
  const num = (...keys: string[]): number | undefined => {
    for (const k of keys) {
      const v = r[k];
      if (typeof v === 'number' && Number.isFinite(v)) return v;
      if (typeof v === 'string' && v.trim() && Number.isFinite(Number(v))) return Number(v);
    }
    return undefined;
  };

  switch (op) {
    case 'write_range': {
      const rawRef = str('startCell', 'cell', 'ref', 'targetCell', 'range', 'targetRange');
      if (!rawRef) {
        throw new Error('write_range 缺少 "startCell"（例如 "A1"）');
      }
      // If LLM passed a range like "A1:C4" or "'Sheet1'!A1:C4", extract top-left cell
      const parsed = parseA1Range(rawRef);
      const startCell = formatA1Cell(parsed.startRow, parsed.startCol);
      const sheetName = parsed.sheetName ?? sheetAlias();
      const rawValues = r.values ?? r.rows ?? r.data;
      let values: Array<Array<string | number | boolean | null>>;
      if (Array.isArray(rawValues) && rawValues.length > 0) {
        values = Array.isArray(rawValues[0])
          ? (rawValues as Array<Array<string | number | boolean | null>>)
          : [rawValues as Array<string | number | boolean | null>];
      } else if (r.value !== undefined) {
        values = [[r.value as string | number | boolean | null]];
      } else if (r.formula !== undefined) {
        values = [[String(r.formula)]];
      } else {
        throw new Error('write_range 缺少非空二维数组 "values"（例如 [["标题", "金额"], ["收入", 100]]）');
      }
      return { op: 'write_range', ...(sheetName ? { sheetName } : {}), startCell, values };
    }

    case 'fill_formula': {
      const rawSource = str('sourceCell', 'startCell', 'cell', 'ref');
      const rawTarget = str('targetRange', 'range') ?? rawSource;
      if (!rawSource || !rawTarget) {
        throw new Error('fill_formula 需要 "sourceCell"（如 "E2"）和 "targetRange"（如 "E2:E20"）');
      }
      const sourceCell = normalizeA1Ref(rawSource);
      const targetRange = normalizeA1Ref(rawTarget);
      const formula = str('formula', 'value');
      const sheetName = sheetAlias();
      return {
        op: 'fill_formula',
        ...(sheetName ? { sheetName } : {}),
        sourceCell,
        targetRange,
        ...(formula ? { formula } : {}),
      };
    }

    case 'clear_range': {
      const range = str('range', 'cell', 'targetRange');
      if (!range) throw new Error('clear_range 缺少 "range"（如 "A5:D10"）');
      const sheetName = sheetAlias();
      return {
        op: 'clear_range',
        ...(sheetName ? { sheetName } : {}),
        range: normalizeA1Ref(range),
        ...(r.clearStyles !== undefined ? { clearStyles: Boolean(r.clearStyles) } : {}),
      };
    }

    case 'format_range': {
      const range = str('range', 'cell', 'targetRange', 'cells');
      if (!range) throw new Error('format_range 缺少 "range"（如 "A1:E1"）');
      const lifted: Record<string, unknown> = {};
      for (const k of FLAT_STYLE_KEYS) {
        if (r[k] !== undefined) lifted[k] = r[k];
      }
      const nested = r.style && typeof r.style === 'object' && !Array.isArray(r.style)
        ? (r.style as Record<string, unknown>)
        : {};
      const style = normalizeSheetStylePatch({ ...lifted, ...nested });
      const sheetName = sheetAlias();
      return { op: 'format_range', ...(sheetName ? { sheetName } : {}), range: normalizeA1Ref(range), style };
    }

    case 'insert_rows':
    case 'delete_rows': {
      const atRow = num('atRow', 'row', 'startRow', 'index');
      if (atRow === undefined || atRow < 1) {
        throw new Error(`${op} 缺少 1-based 行号 "atRow"（如 5）`);
      }
      const count = num('count') ?? 1;
      const sheetName = sheetAlias();
      return { op, ...(sheetName ? { sheetName } : {}), atRow, count };
    }

    case 'insert_cols':
    case 'delete_cols': {
      const atCol = str('atCol', 'col', 'column');
      if (!atCol) throw new Error(`${op} 缺少列字母 "atCol"（如 "C"）`);
      const count = num('count') ?? 1;
      const sheetName = sheetAlias();
      return { op, ...(sheetName ? { sheetName } : {}), atCol: normalizeA1Ref(atCol), count };
    }

    case 'merge_cells':
    case 'unmerge_cells': {
      const range = str('range', 'cells', 'targetRange');
      if (!range) throw new Error(`${op} 缺少 "range"（如 "A1:E1"）`);
      const sheetName = sheetAlias();
      return { op, ...(sheetName ? { sheetName } : {}), range: normalizeA1Ref(range) };
    }

    case 'set_column_width': {
      const range = str('range', 'col', 'column', 'columns');
      const width = num('width', 'w');
      if (!range || width === undefined) {
        throw new Error('set_column_width 需要 "range"（如 "A:E"）和 "width"（如 160）');
      }
      const sheetName = sheetAlias();
      return { op: 'set_column_width', ...(sheetName ? { sheetName } : {}), range: normalizeA1Ref(range), width };
    }

    case 'set_row_height': {
      const startRow = num('startRow', 'row', 'atRow');
      const endRow = num('endRow');
      const height = num('height', 'h');
      if (startRow === undefined || height === undefined) {
        throw new Error('set_row_height 需要 "startRow"（1-based）和 "height"（如 32）');
      }
      const sheetName = sheetAlias();
      return {
        op: 'set_row_height',
        ...(sheetName ? { sheetName } : {}),
        startRow,
        ...(endRow !== undefined ? { endRow } : {}),
        height,
      };
    }

    case 'set_freeze': {
      const sheetName = sheetAlias();
      let rows = num('rows', 'freezeRows', 'ySplit', 'row');
      let cols = num('cols', 'freezeCols', 'xSplit', 'col');
      const cellRef = str('cell', 'atCell');
      if (rows === undefined && cols === undefined && cellRef) {
        const p = parseA1Cell(cellRef);
        rows = p.row;
        cols = p.col;
      }
      if (rows === undefined && cols === undefined) {
        throw new Error('set_freeze 需要 "rows"（冻结前几行，如 1）与 "cols"（冻结前几列，如 0）');
      }
      return {
        op: 'set_freeze',
        ...(sheetName ? { sheetName } : {}),
        rows: rows ?? 0,
        cols: cols ?? 0,
      };
    }

    case 'create_sheet': {
      const name = str('name', 'sheetName', 'title', 'newName', 'tabName', 'worksheet', 'worksheetName', 'sheet_name');
      if (!name) throw new Error('create_sheet 缺少工作表名 "name"（例如 "财务摘要"）');
      const index = num('index');
      return { op: 'create_sheet', name, ...(index !== undefined ? { index } : {}) };
    }

    case 'rename_sheet': {
      const sheetName = str('sheetName', 'oldName', 'fromName', 'sheet', 'sheetId', 'sheet_id', 'sheet_name', 'tabName', 'worksheet', 'worksheetName') ?? '';
      const newName = str('newName', 'name', 'toName', 'title');
      if (!newName) {
        throw new Error('rename_sheet 缺少新工作表名 "newName"（例如 "利润表2026"）');
      }
      return { op: 'rename_sheet', sheetName, newName };
    }

    case 'delete_sheet': {
      const sheetName = str('sheetName', 'name', 'sheet', 'sheetId', 'sheet_id', 'sheet_name', 'tabName', 'worksheet', 'worksheetName');
      if (!sheetName) throw new Error('delete_sheet 缺少 "sheetName"');
      return { op: 'delete_sheet', sheetName };
    }

    case 'sort_range': {
      const range = str('range', 'targetRange');
      const sortByCol = str('sortByCol', 'column', 'col');
      if (!range || !sortByCol) {
        throw new Error('sort_range 需要 "range"（如 "A1:E20"）和 "sortByCol"（如 "C"）');
      }
      const sheetName = sheetAlias();
      const order = r.order === 'desc' ? 'desc' : 'asc';
      return {
        op: 'sort_range',
        ...(sheetName ? { sheetName } : {}),
        range: normalizeA1Ref(range),
        sortByCol: normalizeA1Ref(sortByCol),
        order,
        hasHeader: r.hasHeader !== false,
      };
    }

    case 'deduplicate_rows': {
      const range = str('range', 'targetRange');
      if (!range) throw new Error('deduplicate_rows 需要 "range"（如 "A1:E20"）');
      const sheetName = sheetAlias();
      const keyCols = Array.isArray(r.keyCols)
        ? r.keyCols.filter((k): k is string => typeof k === 'string' && k.trim().length > 0).map(normalizeA1Ref)
        : undefined;
      return {
        op: 'deduplicate_rows',
        ...(sheetName ? { sheetName } : {}),
        range: normalizeA1Ref(range),
        ...(keyCols && keyCols.length > 0 ? { keyCols } : {}),
        hasHeader: r.hasHeader !== false,
      };
    }

    case 'create_summary_sheet': {
      const sourceSheetName = str('sourceSheetName', 'sheetName', 'sourceSheet', 'sheet', 'sheet_name', 'worksheet', 'worksheetName');
      const targetSheetName = str('targetSheetName', 'name', 'targetSheet') ?? '智能汇总';
      const groupByCol = str('groupByCol', 'groupCol', 'groupBy');
      const rawValCols = r.valueCols ?? r.sumCols ?? r.metricsCols;
      const valueCols = Array.isArray(rawValCols)
        ? rawValCols.filter((c): c is string => typeof c === 'string' && c.trim().length > 0).map(normalizeA1Ref)
        : typeof rawValCols === 'string' && rawValCols.trim()
          ? [normalizeA1Ref(rawValCols)]
          : [];
      if (!groupByCol || valueCols.length === 0) {
        throw new Error('create_summary_sheet 需要 "groupByCol"（如 "A"）和 "valueCols"（如 ["C","D"]）');
      }
      const agg =
        r.aggregation === 'COUNT' || r.aggregation === 'AVERAGE' ? r.aggregation : 'SUM';
      const headerRow = num('headerRow');
      return {
        op: 'create_summary_sheet',
        ...(sourceSheetName ? { sourceSheetName } : {}),
        targetSheetName,
        groupByCol: normalizeA1Ref(groupByCol),
        valueCols,
        aggregation: agg,
        ...(headerRow !== undefined ? { headerRow } : {}),
      };
    }

    case 'add_chart': {
      const sheetName = sheetAlias();
      const chartType = normalizeChartType(r.chartType ?? r.kind ?? (typeIsOp ? undefined : r.type));
      const title = str('title', 'name', 'chartTitle') ?? '数据图表';
      const subtitle = str('subtitle');
      const rawDataRange = str('dataRange', 'range', 'sourceRange');
      const dataRange = rawDataRange ? normalizeA1Ref(rawDataRange) : undefined;
      const rawCatRange = str('categoriesRange', 'xRange', 'labelsRange', 'categories');
      const categoriesRange = rawCatRange ? normalizeA1Ref(rawCatRange) : undefined;
      const series = normalizeChartSeriesList(r.series);
      if (!dataRange && (!series || series.length === 0)) {
        throw new Error('add_chart 需要提供 "dataRange"（如 "A4:D12"）或 "series"（包含 valuesRange 的系列数组）');
      }
      const anchorCell = str('anchorCell', 'positionCell', 'cell');
      let anchorRow = num('anchorRow');
      let anchorCol = num('anchorCol');
      if (anchorCell && anchorRow === undefined && anchorCol === undefined) {
        try {
          const p = parseA1Cell(anchorCell);
          anchorRow = p.row;
          anchorCol = p.col;
        } catch {
          // ignore invalid anchor hint and use smart placement
        }
      }
      const colSpan = num('colSpan');
      const rowSpan = num('rowSpan');
      const x = num('x');
      const y = num('y');
      const w = num('w', 'width');
      const h = num('h', 'height');
      const rawPalette = str('palette', 'theme');
      const palette = rawPalette && VALID_PALETTES.has(rawPalette as SheetChartPalette)
        ? (rawPalette as SheetChartPalette)
        : undefined;
      const rawLegendPos = str('legendPosition', 'legendPos');
      const legendPosition =
        rawLegendPos === 'top' || rawLegendPos === 'bottom' || rawLegendPos === 'right'
          ? rawLegendPos
          : undefined;
      const unitSuffix = str('unitSuffix', 'unit');
      return {
        op: 'add_chart',
        ...(sheetName ? { sheetName } : {}),
        chartType,
        title,
        ...(subtitle ? { subtitle } : {}),
        ...(dataRange ? { dataRange } : {}),
        ...(categoriesRange ? { categoriesRange } : {}),
        ...(series ? { series } : {}),
        ...(anchorCell ? { anchorCell: normalizeA1Ref(anchorCell) } : {}),
        ...(anchorRow !== undefined ? { anchorRow } : {}),
        ...(anchorCol !== undefined ? { anchorCol } : {}),
        ...(colSpan !== undefined ? { colSpan } : {}),
        ...(rowSpan !== undefined ? { rowSpan } : {}),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(r.showLegend !== undefined ? { showLegend: Boolean(r.showLegend) } : {}),
        ...(legendPosition ? { legendPosition } : {}),
        ...(r.showDataLabels !== undefined ? { showDataLabels: Boolean(r.showDataLabels) } : {}),
        ...(r.smooth !== undefined ? { smooth: Boolean(r.smooth) } : {}),
        ...(palette ? { palette } : {}),
        ...(unitSuffix ? { unitSuffix } : {}),
      };
    }

    case 'update_chart': {
      const chartId = str('chartId', 'id');
      const titleMatch = str('titleMatch', 'matchTitle');
      const sheetName = sheetAlias();
      const chartType = r.chartType !== undefined || r.type !== undefined
        ? normalizeChartType(r.chartType ?? r.type)
        : undefined;
      const title = str('title', 'newTitle');
      const subtitle = str('subtitle');
      const rawDataRange = str('dataRange', 'range');
      const dataRange = rawDataRange ? normalizeA1Ref(rawDataRange) : undefined;
      const rawCatRange = str('categoriesRange', 'xRange');
      const categoriesRange = rawCatRange ? normalizeA1Ref(rawCatRange) : undefined;
      const series = normalizeChartSeriesList(r.series);
      const anchorCell = str('anchorCell', 'positionCell', 'cell');
      let anchorRow = num('anchorRow');
      let anchorCol = num('anchorCol');
      if (anchorCell && anchorRow === undefined && anchorCol === undefined) {
        try {
          const p = parseA1Cell(anchorCell);
          anchorRow = p.row;
          anchorCol = p.col;
        } catch {
          // ignore
        }
      }
      const colSpan = num('colSpan');
      const rowSpan = num('rowSpan');
      const x = num('x');
      const y = num('y');
      const w = num('w', 'width');
      const h = num('h', 'height');
      const rawPalette = str('palette', 'theme');
      const palette = rawPalette && VALID_PALETTES.has(rawPalette as SheetChartPalette)
        ? (rawPalette as SheetChartPalette)
        : undefined;
      const rawLegendPos = str('legendPosition', 'legendPos');
      const legendPosition =
        rawLegendPos === 'top' || rawLegendPos === 'bottom' || rawLegendPos === 'right'
          ? rawLegendPos
          : undefined;
      const unitSuffix = str('unitSuffix', 'unit');
      return {
        op: 'update_chart',
        ...(chartId ? { chartId } : {}),
        ...(titleMatch ? { titleMatch } : {}),
        ...(sheetName ? { sheetName } : {}),
        ...(chartType ? { chartType } : {}),
        ...(title ? { title } : {}),
        ...(subtitle ? { subtitle } : {}),
        ...(dataRange ? { dataRange } : {}),
        ...(categoriesRange ? { categoriesRange } : {}),
        ...(series ? { series } : {}),
        ...(anchorCell ? { anchorCell: normalizeA1Ref(anchorCell) } : {}),
        ...(anchorRow !== undefined ? { anchorRow } : {}),
        ...(anchorCol !== undefined ? { anchorCol } : {}),
        ...(colSpan !== undefined ? { colSpan } : {}),
        ...(rowSpan !== undefined ? { rowSpan } : {}),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(r.showLegend !== undefined ? { showLegend: Boolean(r.showLegend) } : {}),
        ...(legendPosition ? { legendPosition } : {}),
        ...(r.showDataLabels !== undefined ? { showDataLabels: Boolean(r.showDataLabels) } : {}),
        ...(r.smooth !== undefined ? { smooth: Boolean(r.smooth) } : {}),
        ...(palette ? { palette } : {}),
        ...(unitSuffix ? { unitSuffix } : {}),
      };
    }

    case 'delete_chart': {
      const chartId = str('chartId', 'id');
      const titleMatch = str('titleMatch', 'title', 'matchTitle');
      const sheetName = sheetAlias();
      if (!chartId && !titleMatch) {
        throw new Error('delete_chart 需要提供 "chartId" 或 "titleMatch"');
      }
      return {
        op: 'delete_chart',
        ...(chartId ? { chartId } : {}),
        ...(titleMatch ? { titleMatch } : {}),
        ...(sheetName ? { sheetName } : {}),
      };
    }

    case 'auto_fit': {
      const sheetName = sheetAlias();
      const rawRange = str('range');
      return {
        op: 'auto_fit',
        ...(sheetName ? { sheetName } : {}),
        ...(rawRange ? { range: normalizeA1Ref(rawRange) } : {}),
        ...(r.columns !== undefined ? { columns: Boolean(r.columns) } : {}),
        ...(r.rows !== undefined ? { rows: Boolean(r.rows) } : {}),
      };
    }

    case 'set_filter': {
      const sheetName = sheetAlias();
      const rawRange = str('range', 'targetRange');
      const range = rawRange ? normalizeA1Ref(rawRange) : undefined;
      const clear = Boolean(r.clear) || !range;
      return {
        op: 'set_filter',
        ...(sheetName ? { sheetName } : {}),
        ...(range ? { range } : {}),
        clear,
      };
    }

    case 'add_conditional_format': {
      const sheetName = sheetAlias();
      const range = str('range', 'targetRange');
      if (!range) throw new Error('add_conditional_format 缺少 "range"（如 "B5:E25"）');
      const rawType = String(r.ruleType ?? (typeIsOp ? undefined : r.type) ?? 'dataBar').trim();
      const validTypes = new Set([
        'dataBar',
        'colorScale',
        'greaterThan',
        'lessThan',
        'between',
        'equal',
        'textContains',
        'negative',
      ]);
      const ruleType = (validTypes.has(rawType) ? rawType : 'dataBar') as
        | 'dataBar'
        | 'colorScale'
        | 'greaterThan'
        | 'lessThan'
        | 'between'
        | 'equal'
        | 'textContains'
        | 'negative';
      const valRaw = r.value;
      const value =
        typeof valRaw === 'number' || typeof valRaw === 'string' ? valRaw : undefined;
      const value2 = num('value2', 'maxValue');
      return {
        op: 'add_conditional_format',
        ...(sheetName ? { sheetName } : {}),
        range: normalizeA1Ref(range),
        ruleType,
        ...(value !== undefined ? { value } : {}),
        ...(value2 !== undefined ? { value2 } : {}),
        ...(str('bgColor', 'backgroundColor') ? { bgColor: str('bgColor', 'backgroundColor') } : {}),
        ...(str('textColor', 'color') ? { textColor: str('textColor', 'color') } : {}),
        ...(str('positiveColor') ? { positiveColor: str('positiveColor') } : {}),
        ...(str('negativeColor') ? { negativeColor: str('negativeColor') } : {}),
        ...(str('minColor') ? { minColor: str('minColor') } : {}),
        ...(str('midColor') ? { midColor: str('midColor') } : {}),
        ...(str('maxColor') ? { maxColor: str('maxColor') } : {}),
      };
    }

    case 'set_cell_note': {
      const sheetName = sheetAlias();
      const cell = str('cell', 'ref', 'startCell');
      if (!cell) throw new Error('set_cell_note 缺少单元格坐标 "cell"（如 "D30"）');
      const note = typeof r.note === 'string' ? r.note : typeof r.comment === 'string' ? r.comment : typeof r.text === 'string' ? r.text : '';
      return {
        op: 'set_cell_note',
        ...(sheetName ? { sheetName } : {}),
        cell: normalizeA1Ref(cell),
        note,
      };
    }

    case 'create_styled_table': {
      const sheetName = sheetAlias();
      const rawStart = str('startCell', 'cell', 'range');
      const startCell = rawStart ? formatA1Cell(parseA1Range(rawStart).startRow, parseA1Range(rawStart).startCol) : undefined;
      const rawHeaders = r.headers ?? r.columns;
      const headers = Array.isArray(rawHeaders) ? rawHeaders.map((h) => String(h ?? '')) : [];
      if (headers.length === 0) {
        throw new Error('create_styled_table 缺少非空表头数组 "headers"');
      }
      const rawRows = r.rows ?? r.data ?? r.values;
      const rows = Array.isArray(rawRows)
        ? rawRows
            .filter((row): row is unknown[] => Array.isArray(row))
            .map((row) => row.map((v) => (v === undefined ? null : (v as string | number | boolean | null))))
        : [];
      const rawTheme = str('theme');
      const theme =
        rawTheme === 'emerald' || rawTheme === 'slate' || rawTheme === 'business'
          ? rawTheme
          : undefined;
      const numberFormats =
        r.numberFormats && typeof r.numberFormats === 'object' && !Array.isArray(r.numberFormats)
          ? Object.fromEntries(
              Object.entries(r.numberFormats as Record<string, unknown>)
                .filter(([, v]) => typeof v === 'string' && v.trim())
                .map(([k, v]) => [k, String(v).trim()]),
            )
          : undefined;
      return {
        op: 'create_styled_table',
        ...(sheetName ? { sheetName } : {}),
        ...(startCell ? { startCell } : {}),
        headers,
        rows,
        ...(r.totalRow !== undefined ? { totalRow: Boolean(r.totalRow) } : {}),
        ...(str('totalLabel') ? { totalLabel: str('totalLabel') } : {}),
        ...(numberFormats && Object.keys(numberFormats).length > 0 ? { numberFormats } : {}),
        ...(theme ? { theme } : {}),
        ...(r.freezeHeader !== undefined ? { freezeHeader: Boolean(r.freezeHeader) } : {}),
        ...(r.autoFit !== undefined ? { autoFit: Boolean(r.autoFit) } : {}),
      };
    }

    case 'add_total_row': {
      const sheetName = sheetAlias();
      const label = str('label', 'totalLabel', 'title');
      const startRow = num('startRow');
      const endRow = num('endRow');
      return {
        op: 'add_total_row',
        ...(sheetName ? { sheetName } : {}),
        ...(label ? { label } : {}),
        ...(startRow !== undefined ? { startRow } : {}),
        ...(endRow !== undefined ? { endRow } : {}),
      };
    }

    case 'add_calculated_column': {
      const sheetName = sheetAlias();
      const header = str('header', 'title', 'name', 'columnName');
      const formula = str('formula', 'expression');
      if (!header || !formula) {
        throw new Error('add_calculated_column 需要 "header"（列名）和 "formula"（首行公式，如 "=C2*D2"）');
      }
      const rawCol = str('col', 'column', 'targetCol');
      const startRow = num('startRow');
      const endRow = num('endRow');
      const numberFormat = str('numberFormat', 'numFmt', 'format');
      return {
        op: 'add_calculated_column',
        ...(sheetName ? { sheetName } : {}),
        header,
        formula,
        ...(rawCol ? { col: normalizeA1Ref(rawCol) } : {}),
        ...(startRow !== undefined ? { startRow } : {}),
        ...(endRow !== undefined ? { endRow } : {}),
        ...(numberFormat ? { numberFormat } : {}),
      };
    }

    default:
      throw new Error(`不支持的表格操作 op="${rawOpName}"`);
  }
}

function executeSheetOpsInternal(
  targetDoc: Y.Doc,
  rawOperations: SheetToolOperation[],
  origin: string,
): Omit<SheetBatchApplyResult, 'dryRun'> {
  if (!Array.isArray(rawOperations) || rawOperations.length === 0) {
    throw new Error('operations must be a non-empty array');
  }
  if (rawOperations.length > MAX_OPS_PER_BATCH) {
    throw new Error(`Maximum ${MAX_OPS_PER_BATCH} operations per batch`);
  }
  const operations = rawOperations.map((item) => normalizeSheetOperation(item));

  const model = new UniverYjsModel(targetDoc);
  const summaryLines: string[] = [];
  const affectedRanges: string[] = [];
  const cellDiffs: SheetCellDiffItem[] = [];
  const warnings: string[] = [];
  let affectedCellCount = 0;
  let isHighRisk = false;

  const recordDiff = (sheetName: string, row: number, col: number, before: SheetCellData | undefined, after: SheetCellData | null) => {
    affectedCellCount++;
    if (affectedCellCount > MAX_CELLS_PER_BATCH) {
      throw new Error(`单次批量写入超过最大安全上限 ${MAX_CELLS_PER_BATCH} 单元格，请分批执行`);
    }
    if (cellDiffs.length < 40) {
      cellDiffs.push({
        sheetName,
        ref: formatA1Cell(row, col),
        before: formatCellCompact(before),
        after: formatCellCompact(after ?? undefined),
      });
    }
  };

  targetDoc.transact(() => {
    for (const op of operations) {
      const wb = model.toWorkbookSnapshot();

      switch (op.op) {
        case 'write_range': {
          const parsedStart = parseA1Cell(op.startCell);
          const sheet = resolveSheetFromSnapshot(wb, parsedStart.sheetName ?? op.sheetName);
          if (!Array.isArray(op.values) || op.values.length === 0) {
            throw new Error('write_range values must be a non-empty 2D array');
          }
          const updates: Array<{ row: number; col: number; cell: SheetCellData | null }> = [];
          let maxCols = 0;
          for (let rOff = 0; rOff < op.values.length; rOff++) {
            const rowArr = op.values[rOff];
            if (!Array.isArray(rowArr)) continue;
            if (rowArr.length > maxCols) maxCols = rowArr.length;
            for (let cOff = 0; cOff < rowArr.length; cOff++) {
              const raw = rowArr[cOff];
              const r = parsedStart.row + rOff;
              const c = parsedStart.col + cOff;
              const prev = sheet.cellData[r]?.[c];
              let next: SheetCellData | null;
              if (raw === null || raw === undefined || raw === '') {
                next = prev?.s ? { s: prev.s } : null;
              } else if (typeof raw === 'string' && (raw.trim().startsWith('=') || raw.trim().startsWith('＝'))) {
                const knownSheetNames = wb.sheetOrder
                  .map((id) => wb.sheets[id]?.name)
                  .filter((n): n is string => Boolean(n));
                const formula = normalizeExcelFormula(raw.trim(), knownSheetNames);
                const err = validateFormulaSyntaxBasic(formula);
                if (err) throw new Error(err);
                next = {
                  ...(prev?.s ? { s: prev.s } : {}),
                  f: formula,
                };
              } else {
                next = {
                  ...(prev?.s ? { s: prev.s } : {}),
                  v: raw,
                  t: typeof raw === 'number' ? 2 : typeof raw === 'boolean' ? 3 : 1,
                };
              }
              updates.push({ row: r, col: c, cell: next });
              recordDiff(sheet.name, r, c, prev, next);
            }
          }
          model.setRangeCells(sheet.id, updates, origin);
          const endRow = parsedStart.row + op.values.length - 1;
          const endCol = parsedStart.col + Math.max(0, maxCols - 1);
          const rangeStr = `${sheet.name}!${formatA1Range(parsedStart.row, parsedStart.col, endRow, endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`写入 ${rangeStr}（共 ${updates.length} 格）`);
          break;
        }

        case 'fill_formula': {
          const src = parseA1Cell(op.sourceCell);
          const target = parseA1Range(op.targetRange);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? src.sheetName ?? op.sheetName);
          const existingFormula = sheet.cellData[src.row]?.[src.col]?.f;
          const knownSheetNames = wb.sheetOrder
            .map((id) => wb.sheets[id]?.name)
            .filter((n): n is string => Boolean(n));
          const baseFormula = normalizeExcelFormula(
            (op.formula?.trim() || existingFormula?.trim() || '').trim(),
            knownSheetNames,
          );
          if (!baseFormula.startsWith('=')) {
            throw new Error(`fill_formula 源单元格 ${op.sourceCell} 未包含有效公式`);
          }
          const syntaxErr = validateFormulaSyntaxBasic(baseFormula);
          if (syntaxErr) throw new Error(syntaxErr);

          const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
          for (let r = target.startRow; r <= target.endRow; r++) {
            for (let c = target.startCol; c <= target.endCol; c++) {
              const shifted = shiftFormulaReferences(baseFormula, r - src.row, c - src.col);
              const prev = sheet.cellData[r]?.[c];
              const next: SheetCellData = {
                ...(prev?.s ? { s: prev.s } : {}),
                f: shifted,
              };
              updates.push({ row: r, col: c, cell: next });
              recordDiff(sheet.name, r, c, prev, next);
            }
          }
          model.setRangeCells(sheet.id, updates, origin);
          const rangeStr = `${sheet.name}!${formatA1Range(target.startRow, target.startCol, target.endRow, target.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`沿 ${rangeStr} 自动填充公式 ${baseFormula}（共 ${updates.length} 格）`);
          break;
        }

        case 'clear_range': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          const updates: Array<{ row: number; col: number; cell: SheetCellData | null }> = [];
          for (let r = target.startRow; r <= target.endRow; r++) {
            for (let c = target.startCol; c <= target.endCol; c++) {
              const prev = sheet.cellData[r]?.[c];
              if (!prev) continue;
              const next = !op.clearStyles && prev.s ? { s: prev.s } : null;
              updates.push({ row: r, col: c, cell: next });
              recordDiff(sheet.name, r, c, prev, next);
            }
          }
          if (updates.length > 0) {
            model.setRangeCells(sheet.id, updates, origin);
            isHighRisk = true;
          }
          const rangeStr = `${sheet.name}!${formatA1Range(target.startRow, target.startCol, target.endRow, target.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`清空区域 ${rangeStr}（清除 ${updates.length} 个非空单元格）`);
          break;
        }

        case 'format_range': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          const styleDict = wb.styles ?? {};
          const newStyles: Record<string, Record<string, unknown>> = {};
          const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];

          for (let r = target.startRow; r <= target.endRow; r++) {
            for (let c = target.startCol; c <= target.endCol; c++) {
              const prev = sheet.cellData[r]?.[c];
              const existingStyle =
                typeof prev?.s === 'string'
                  ? styleDict[prev.s]
                  : prev?.s && typeof prev.s === 'object'
                    ? (prev.s as Record<string, unknown>)
                    : undefined;
              const compiled = compileStylePatchToUniver(existingStyle, op.style);
              const styleId = hashStyleObj(compiled);
              newStyles[styleId] = compiled;
              const next: SheetCellData = { ...(prev ?? {}), s: styleId };
              updates.push({ row: r, col: c, cell: next });
              affectedCellCount++;
              if (affectedCellCount > MAX_CELLS_PER_BATCH) {
                throw new Error(`样式修改超过最大安全上限 ${MAX_CELLS_PER_BATCH} 单元格`);
              }
            }
          }
          model.upsertStyles(newStyles, origin);
          model.setRangeCells(sheet.id, updates, origin);
          // When AI enables wrapText on populated cells, automatically bump row heights so wrapped text never clips!
          if (op.style.wrapText === true) {
            const refreshedWb = model.toWorkbookSnapshot();
            const refreshedSheet = refreshedWb.sheets[sheet.id];
            if (refreshedSheet) {
              const fit = computeSheetAutoFit(refreshedSheet, refreshedWb.styles, {
                range: target,
                columns: false,
                rows: true,
              });
              if (fit.rowUpdates.length > 0) {
                model.setRowData(sheet.id, fit.rowUpdates, origin);
              }
            }
          }
          const rangeStr = `${sheet.name}!${formatA1Range(target.startRow, target.startCol, target.endRow, target.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`美化样式 ${rangeStr}（共 ${updates.length} 格）`);
          break;
        }

        case 'insert_rows': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const idx = Math.max(0, Math.floor(op.atRow) - 1);
          const count = Math.max(1, Math.min(200, Math.floor(op.count)));
          model.insertRows(sheet.id, idx, count, origin);
          summaryLines.push(`在「${sheet.name}」第 ${idx + 1} 行处插入 ${count} 行`);
          break;
        }

        case 'delete_rows': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const idx = Math.max(0, Math.floor(op.atRow) - 1);
          const count = Math.max(1, Math.min(500, Math.floor(op.count)));
          model.deleteRows(sheet.id, idx, count, origin);
          if (count >= 5) isHighRisk = true;
          summaryLines.push(`删除「${sheet.name}」第 ${idx + 1} 行起共 ${count} 行`);
          break;
        }

        case 'insert_cols': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const idx = colLettersToIndex(op.atCol);
          const count = Math.max(1, Math.min(50, Math.floor(op.count)));
          model.insertColumns(sheet.id, idx, count, origin);
          summaryLines.push(`在「${sheet.name}」第 ${colIndexToLetters(idx)} 列处插入 ${count} 列`);
          break;
        }

        case 'delete_cols': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const idx = colLettersToIndex(op.atCol);
          const count = Math.max(1, Math.min(50, Math.floor(op.count)));
          model.deleteColumns(sheet.id, idx, count, origin);
          isHighRisk = true;
          summaryLines.push(`删除「${sheet.name}」第 ${colIndexToLetters(idx)} 列起共 ${count} 列`);
          break;
        }

        case 'merge_cells': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          model.addMerges(
            sheet.id,
            [
              {
                startRow: target.startRow,
                endRow: target.endRow,
                startColumn: target.startCol,
                endColumn: target.endCol,
              },
            ],
            origin,
          );
          const rangeStr = `${sheet.name}!${formatA1Range(target.startRow, target.startCol, target.endRow, target.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`合并单元格 ${rangeStr}`);
          break;
        }

        case 'unmerge_cells': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          model.removeMerges(
            sheet.id,
            [
              {
                startRow: target.startRow,
                endRow: target.endRow,
                startColumn: target.startCol,
                endColumn: target.endCol,
              },
            ],
            origin,
          );
          const rangeStr = `${sheet.name}!${formatA1Range(target.startRow, target.startCol, target.endRow, target.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`取消合并 ${rangeStr}`);
          break;
        }

        case 'set_column_width': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          const width = Math.max(30, Math.min(800, Math.round(op.width)));
          const colUpdates: Array<{ col: number; data: { w: number } }> = [];
          for (let c = target.startCol; c <= target.endCol; c++) {
            colUpdates.push({ col: c, data: { w: width } });
          }
          model.setColumnData(sheet.id, colUpdates, origin);
          summaryLines.push(
            `设置「${sheet.name}」${colIndexToLetters(target.startCol)}:${colIndexToLetters(target.endCol)} 列宽为 ${width}px`,
          );
          break;
        }

        case 'set_row_height': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const sr = Math.max(0, Math.floor(op.startRow) - 1);
          const er = Math.max(sr, Math.floor(op.endRow ?? op.startRow) - 1);
          const height = Math.max(14, Math.min(400, Math.round(op.height)));
          const rowUpdates: Array<{ row: number; data: { h: number } }> = [];
          for (let r = sr; r <= Math.min(er, sr + 300); r++) {
            rowUpdates.push({ row: r, data: { h: height } });
          }
          model.setRowData(sheet.id, rowUpdates, origin);
          summaryLines.push(`设置「${sheet.name}」第 ${sr + 1}-${er + 1} 行高为 ${height}px`);
          break;
        }

        case 'set_freeze': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const rows = Math.max(0, Math.min(50, Math.floor(op.rows)));
          const cols = Math.max(0, Math.min(20, Math.floor(op.cols)));
          model.setFreeze(
            sheet.id,
            rows === 0 && cols === 0
              ? null
              : { xSplit: cols, ySplit: rows, startRow: rows, startColumn: cols },
            origin,
          );
          summaryLines.push(
            rows === 0 && cols === 0
              ? `取消「${sheet.name}」冻结窗格`
              : `冻结「${sheet.name}」前 ${rows} 行、前 ${cols} 列`,
          );
          break;
        }

        case 'create_sheet': {
          const name = op.name.trim().slice(0, 31);
          if (!name) throw new Error('工作表名称不能为空');
          const dup = wb.sheetOrder
            .map((id) => wb.sheets[id])
            .find((s) => s && s.name.toLowerCase() === name.toLowerCase());
          if (dup) {
            throw new Error(`工作表「${name}」已存在，请直接向其写入数据或使用其他名称`);
          }
          model.insertSheet({ name, index: op.index }, origin);
          summaryLines.push(`新建工作表「${name}」`);
          break;
        }

        case 'rename_sheet': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName || undefined);
          const nextName = op.newName.trim().slice(0, 31);
          if (!nextName) throw new Error('新工作表名称不能为空');
          if (sheet.name === nextName) {
            throw new Error(
              `工作表名称已经是「${nextName}」（无效空操作）。如果要重命名整个表格的文件标题（左侧列表/顶栏标题），请改用 workspaceActions: [{ "action": "rename_document", "title": "..." }]`,
            );
          }
          const dup = wb.sheetOrder
            .map((id) => wb.sheets[id])
            .find((s) => s && s.id !== sheet.id && s.name.toLowerCase() === nextName.toLowerCase());
          if (dup) {
            throw new Error(`已存在同名工作表「${nextName}」，不能重复命名`);
          }
          model.renameSheet(sheet.id, nextName, origin);
          summaryLines.push(`重命名工作表「${sheet.name}」→「${nextName}」`);
          break;
        }

        case 'delete_sheet': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          if (wb.sheetOrder.length <= 1) {
            throw new Error('工作簿至少需要保留 1 个工作表，不能删除最后一个工作表');
          }
          model.removeSheet(sheet.id, origin);
          isHighRisk = true;
          summaryLines.push(`删除工作表「${sheet.name}」`);
          break;
        }

        case 'sort_range': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          const sortCol = colLettersToIndex(op.sortByCol);
          if (sortCol < target.startCol || sortCol > target.endCol) {
            throw new Error(`排序列 ${op.sortByCol} 不在范围 ${op.range} 内`);
          }
          const dataStartRow = op.hasHeader ? target.startRow + 1 : target.startRow;
          const rowsBucket: Array<{ origRow: number; cells: Array<SheetCellData | null>; sortVal: string | number | boolean | null }> = [];
          for (let r = dataStartRow; r <= target.endRow; r++) {
            const rowCells: Array<SheetCellData | null> = [];
            let hasAny = false;
            for (let c = target.startCol; c <= target.endCol; c++) {
              const cell = sheet.cellData[r]?.[c] ?? null;
              if (cell) hasAny = true;
              rowCells.push(cell);
            }
            if (!hasAny) continue;
            rowsBucket.push({
              origRow: r,
              cells: rowCells,
              sortVal: extractCellDisplayValue(sheet.cellData[r]?.[sortCol]),
            });
          }
          const dir = op.order === 'desc' ? -1 : 1;
          rowsBucket.sort((a, b) => {
            if (a.sortVal === null && b.sortVal === null) return 0;
            if (a.sortVal === null) return 1;
            if (b.sortVal === null) return -1;
            if (typeof a.sortVal === 'number' && typeof b.sortVal === 'number') {
              return (a.sortVal - b.sortVal) * dir;
            }
            return String(a.sortVal).localeCompare(String(b.sortVal), 'zh-CN') * dir;
          });
          const updates: Array<{ row: number; col: number; cell: SheetCellData | null }> = [];
          for (let i = 0; i < rowsBucket.length; i++) {
            const destRow = dataStartRow + i;
            const bucket = rowsBucket[i];
            for (let cOff = 0; cOff < bucket.cells.length; cOff++) {
              const col = target.startCol + cOff;
              const prev = sheet.cellData[destRow]?.[col];
              const next = bucket.cells[cOff];
              updates.push({ row: destRow, col, cell: next });
              recordDiff(sheet.name, destRow, col, prev, next);
            }
          }
          model.setRangeCells(sheet.id, updates, origin);
          const rangeStr = `${sheet.name}!${formatA1Range(dataStartRow, target.startCol, target.endRow, target.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(
            `按 ${op.sortByCol} 列${op.order === 'desc' ? '降序' : '升序'}排列 ${rangeStr}（共 ${rowsBucket.length} 行）`,
          );
          break;
        }

        case 'deduplicate_rows': {
          const target = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, target.sheetName ?? op.sheetName);
          const dataStartRow = op.hasHeader ? target.startRow + 1 : target.startRow;
          const keyColIndices =
            op.keyCols && op.keyCols.length > 0
              ? op.keyCols.map((k) => colLettersToIndex(k))
              : Array.from({ length: target.endCol - target.startCol + 1 }, (_, i) => target.startCol + i);

          const seen = new Set<string>();
          const keptRows: Array<Array<SheetCellData | null>> = [];
          let removedCount = 0;
          for (let r = dataStartRow; r <= target.endRow; r++) {
            const rowCells: Array<SheetCellData | null> = [];
            let hasAny = false;
            for (let c = target.startCol; c <= target.endCol; c++) {
              const cell = sheet.cellData[r]?.[c] ?? null;
              if (cell) hasAny = true;
              rowCells.push(cell);
            }
            if (!hasAny) continue;
            const keySig = keyColIndices
              .map((kc) => String(extractCellDisplayValue(sheet.cellData[r]?.[kc]) ?? ''))
              .join('\u0001');
            if (seen.has(keySig)) {
              removedCount++;
            } else {
              seen.add(keySig);
              keptRows.push(rowCells);
            }
          }
          if (removedCount > 0) {
            const updates: Array<{ row: number; col: number; cell: SheetCellData | null }> = [];
            for (let r = dataStartRow; r <= target.endRow; r++) {
              const kept = keptRows[r - dataStartRow];
              for (let c = target.startCol; c <= target.endCol; c++) {
                const prev = sheet.cellData[r]?.[c];
                const next = kept ? kept[c - target.startCol] : null;
                updates.push({ row: r, col: c, cell: next });
                recordDiff(sheet.name, r, c, prev, next);
              }
            }
            model.setRangeCells(sheet.id, updates, origin);
            isHighRisk = true;
          }
          summaryLines.push(`去重「${sheet.name}」${op.range}：移除 ${removedCount} 条重复行，保留 ${keptRows.length} 行`);
          break;
        }

        case 'create_summary_sheet': {
          const srcSheet = resolveSheetFromSnapshot(wb, op.sourceSheetName);
          const bounds = getSheetBounds(srcSheet);
          const headerRow = Math.max(0, (op.headerRow ?? 1) - 1);
          const groupCol = colLettersToIndex(op.groupByCol);
          const valCols = op.valueCols.map((c) => colLettersToIndex(c));
          const agg = op.aggregation ?? 'SUM';
          if (valCols.length === 0) {
            throw new Error('create_summary_sheet requires at least one valueCol');
          }

          // Collect distinct non-empty category labels deterministically
          const categories: string[] = [];
          const seenCat = new Set<string>();
          for (let r = headerRow + 1; r < bounds.usedRows; r++) {
            const raw = extractCellDisplayValue(srcSheet.cellData[r]?.[groupCol]);
            if (raw === null) continue;
            const str = String(raw).trim();
            if (!str || str === '合计' || str === '总计') continue;
            if (!seenCat.has(str)) {
              seenCat.add(str);
              categories.push(str);
            }
          }
          if (categories.length === 0) {
            throw new Error(`源表「${srcSheet.name}」的 ${op.groupByCol} 列未找到可分组数据`);
          }

          const targetName = op.targetSheetName.trim().slice(0, 31) || '智能汇总';
          const existingTarget = wb.sheetOrder
            .map((id) => wb.sheets[id])
            .find((s) => s && s.name === targetName);
          const targetSheetId = existingTarget
            ? existingTarget.id
            : model.insertSheet({ name: targetName }, origin);

          const quotedSrc = `'${srcSheet.name.replace(/'/g, "''")}'`;
          const dataStart1 = headerRow + 2;
          const dataEnd1 = Math.max(dataStart1, bounds.usedRows);
          const groupColL = colIndexToLetters(groupCol);

          const headerStyleId = hashStyleObj({
            bl: 1,
            bg: { rgb: '#EFF6FF' },
            cl: { rgb: '#1E3A8A' },
            ht: 2,
          });
          const totalStyleId = hashStyleObj({
            bl: 1,
            bg: { rgb: '#F8FAFC' },
          });
          model.upsertStyles(
            {
              [headerStyleId]: { bl: 1, bg: { rgb: '#EFF6FF' }, cl: { rgb: '#1E3A8A' }, ht: 2 },
              [totalStyleId]: { bl: 1, bg: { rgb: '#F8FAFC' } },
            },
            origin,
          );

          const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
          const groupHeader = String(extractCellDisplayValue(srcSheet.cellData[headerRow]?.[groupCol]) ?? op.groupByCol);
          updates.push({ row: 0, col: 0, cell: { v: groupHeader, t: 1, s: headerStyleId } });
          updates.push({ row: 0, col: 1, cell: { v: '记录数', t: 1, s: headerStyleId } });
          valCols.forEach((vc, idx) => {
            const h = String(extractCellDisplayValue(srcSheet.cellData[headerRow]?.[vc]) ?? colIndexToLetters(vc));
            updates.push({
              row: 0,
              col: 2 + idx,
              cell: { v: `${h} (${agg})`, t: 1, s: headerStyleId },
            });
          });

          categories.forEach((cat, rIdx) => {
            const row = rIdx + 1;
            const row1 = row + 1;
            updates.push({ row, col: 0, cell: { v: cat, t: 1 } });
            updates.push({
              row,
              col: 1,
              cell: {
                f: `=COUNTIF(${quotedSrc}!$${groupColL}$${dataStart1}:$${groupColL}$${dataEnd1}, A${row1})`,
              },
            });
            valCols.forEach((vc, idx) => {
              const vcL = colIndexToLetters(vc);
              const fn = agg === 'AVERAGE' ? 'AVERAGEIF' : agg === 'COUNT' ? 'COUNTIF' : 'SUMIF';
              const formula =
                fn === 'COUNTIF'
                  ? `=COUNTIF(${quotedSrc}!$${groupColL}$${dataStart1}:$${groupColL}$${dataEnd1}, A${row1})`
                  : `=${fn}(${quotedSrc}!$${groupColL}$${dataStart1}:$${groupColL}$${dataEnd1}, A${row1}, ${quotedSrc}!$${vcL}$${dataStart1}:$${vcL}$${dataEnd1})`;
              updates.push({ row, col: 2 + idx, cell: { f: formula } });
            });
          });

          const totalRow = categories.length + 1;
          updates.push({ row: totalRow, col: 0, cell: { v: '总计', t: 1, s: totalStyleId } });
          updates.push({
            row: totalRow,
            col: 1,
            cell: { f: `=SUM(B2:B${totalRow})`, s: totalStyleId },
          });
          valCols.forEach((_, idx) => {
            const colL = colIndexToLetters(2 + idx);
            const totalFn = agg === 'AVERAGE' ? 'AVERAGE' : 'SUM';
            updates.push({
              row: totalRow,
              col: 2 + idx,
              cell: { f: `=${totalFn}(${colL}2:${colL}${totalRow})`, s: totalStyleId },
            });
          });

          model.setRangeCells(targetSheetId, updates, origin);
          model.setFreeze(targetSheetId, { xSplit: 0, ySplit: 1, startRow: 1, startColumn: 0 }, origin);
          affectedCellCount += updates.length;
          const summaryRange = `${targetName}!A1:${colIndexToLetters(1 + valCols.length)}${totalRow + 1}`;
          affectedRanges.push(summaryRange);
          summaryLines.push(
            `基于「${srcSheet.name}」按 ${groupHeader} 分组生成动态公式汇总表「${targetName}」（${categories.length} 个分组，全部使用活公式）`,
          );
          break;
        }

        case 'add_chart': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const countPopulatedInRange = (rangeStr: string, requirePopulated: boolean) => {
            const parsed = parseA1Range(rangeStr);
            const targetSheet = resolveSheetFromSnapshot(wb, parsed.sheetName ?? sheet.name);
            if (!requirePopulated) return;
            let populated = 0;
            for (let r = parsed.startRow; r <= parsed.endRow; r++) {
              const rowObj = targetSheet.cellData[r];
              if (!rowObj) continue;
              for (let c = parsed.startCol; c <= parsed.endCol; c++) {
                const cell = rowObj[c];
                if (!cell) continue;
                if (extractCellDisplayValue(cell) !== null || (typeof cell.f === 'string' && cell.f.trim())) {
                  populated++;
                  break;
                }
              }
              if (populated > 0) break;
            }
            if (populated === 0) {
              throw new Error(
                `add_chart 数据范围「${rangeStr}」在工作表「${targetSheet.name}」中完全为空，请先写入有效数据或核对坐标范围`,
              );
            }
          };
          // Validate A1 ranges, sheet existence, and non-empty data cells so broken charts are caught at dry-run
          if (op.dataRange) countPopulatedInRange(op.dataRange, true);
          if (op.categoriesRange) countPopulatedInRange(op.categoriesRange, false);
          if (op.series) {
            for (const s of op.series) countPopulatedInRange(s.valuesRange, true);
          }
          const existingOnSheet = (wb.charts ?? []).filter((c) => c.sheetId === sheet.id);
          const smart = computeSmartChartAnchor(sheet, existingOnSheet, {
            anchorRow: op.anchorRow,
            anchorCol: op.anchorCol,
            colSpan: op.colSpan,
            rowSpan: op.rowSpan,
          });
          const defaultW = op.w ? Math.max(280, Math.min(960, Math.round(op.w))) : smart.w;
          const defaultH = op.h ? Math.max(220, Math.min(680, Math.round(op.h))) : smart.h;

          const created = model.upsertChart(
            {
              sheetId: sheet.id,
              chartType: op.chartType,
              title: op.title,
              ...(op.subtitle ? { subtitle: op.subtitle } : {}),
              ...(op.dataRange ? { dataRange: op.dataRange } : {}),
              ...(op.categoriesRange ? { categoriesRange: op.categoriesRange } : {}),
              ...(op.series ? { series: op.series } : {}),
              anchorRow: smart.anchorRow,
              anchorCol: smart.anchorCol,
              colSpan: smart.colSpan,
              rowSpan: smart.rowSpan,
              x: op.x !== undefined ? Math.max(16, Math.round(op.x)) : smart.anchorCol * 116,
              y: op.y !== undefined ? Math.max(16, Math.round(op.y)) : smart.anchorRow * 26,
              w: defaultW,
              h: defaultH,
              showLegend: op.showLegend !== false,
              legendPosition: op.legendPosition ?? 'bottom',
              showDataLabels: op.showDataLabels ?? false,
              smooth: op.smooth ?? (op.chartType === 'line' || op.chartType === 'area'),
              palette: op.palette ?? 'business',
              ...(op.unitSuffix ? { unitSuffix: op.unitSuffix } : {}),
            },
            origin,
          );
          const chartTypeLabels: Record<SheetChartType, string> = {
            column: '柱状图',
            stacked_column: '堆叠柱状图',
            bar: '条形图',
            line: '折线图',
            area: '面积图',
            pie: '饼图',
            doughnut: '环形图',
            combo: '柱折组合图',
            scatter: '散点图',
          };
          const anchorLabel = formatA1Cell(smart.anchorRow, smart.anchorCol);
          summaryLines.push(
            `在「${sheet.name}」单元格 ${anchorLabel} 区域嵌入${chartTypeLabels[created.chartType]}「${created.title}」（数据源 ${created.dataRange ?? created.series?.map((s) => s.valuesRange).join(', ')}）`,
          );
          break;
        }

        case 'update_chart': {
          const allCharts = wb.charts ?? [];
          const sheet = op.sheetName ? resolveSheetFromSnapshot(wb, op.sheetName) : undefined;
          const candidates = sheet ? allCharts.filter((c) => c.sheetId === sheet.id) : allCharts;
          const target =
            (op.chartId ? candidates.find((c) => c.id === op.chartId) : undefined) ??
            (op.titleMatch
              ? candidates.find((c) => c.title.toLowerCase().includes(op.titleMatch!.toLowerCase()))
              : undefined) ??
            (candidates.length === 1 ? candidates[0] : undefined);
          if (!target) {
            throw new Error(`未找到可更新的图表（chartId=${op.chartId ?? ''} titleMatch=${op.titleMatch ?? ''}）`);
          }
          if (op.dataRange) parseA1Range(op.dataRange);
          if (op.categoriesRange) parseA1Range(op.categoriesRange);
          if (op.series) {
            for (const s of op.series) parseA1Range(s.valuesRange);
          }
          const updated: SheetChartConfig = {
            ...target,
            ...(op.chartType ? { chartType: op.chartType } : {}),
            ...(op.title ? { title: op.title } : {}),
            ...(op.subtitle !== undefined ? { subtitle: op.subtitle } : {}),
            ...(op.dataRange !== undefined ? { dataRange: op.dataRange } : {}),
            ...(op.categoriesRange !== undefined ? { categoriesRange: op.categoriesRange } : {}),
            ...(op.series !== undefined ? { series: op.series } : {}),
            ...(op.anchorRow !== undefined ? { anchorRow: Math.max(0, Math.floor(op.anchorRow)) } : {}),
            ...(op.anchorCol !== undefined ? { anchorCol: Math.max(0, Math.floor(op.anchorCol)) } : {}),
            ...(op.colSpan !== undefined ? { colSpan: Math.max(3, Math.min(12, Math.round(op.colSpan))) } : {}),
            ...(op.rowSpan !== undefined ? { rowSpan: Math.max(8, Math.min(26, Math.round(op.rowSpan))) } : {}),
            ...(op.x !== undefined ? { x: Math.max(0, Math.round(op.x)) } : {}),
            ...(op.y !== undefined ? { y: Math.max(0, Math.round(op.y)) } : {}),
            ...(op.w !== undefined ? { w: Math.max(260, Math.min(1000, Math.round(op.w))) } : {}),
            ...(op.h !== undefined ? { h: Math.max(200, Math.min(720, Math.round(op.h))) } : {}),
            ...(op.showLegend !== undefined ? { showLegend: op.showLegend } : {}),
            ...(op.legendPosition ? { legendPosition: op.legendPosition } : {}),
            ...(op.showDataLabels !== undefined ? { showDataLabels: op.showDataLabels } : {}),
            ...(op.smooth !== undefined ? { smooth: op.smooth } : {}),
            ...(op.palette ? { palette: op.palette } : {}),
            ...(op.unitSuffix !== undefined ? { unitSuffix: op.unitSuffix } : {}),
          };
          model.upsertChart(updated, origin);
          summaryLines.push(`更新图表「${updated.title}」配置`);
          break;
        }

        case 'delete_chart': {
          const allCharts = wb.charts ?? [];
          const sheet = op.sheetName ? resolveSheetFromSnapshot(wb, op.sheetName) : undefined;
          const candidates = sheet ? allCharts.filter((c) => c.sheetId === sheet.id) : allCharts;
          const target =
            (op.chartId ? candidates.find((c) => c.id === op.chartId) : undefined) ??
            (op.titleMatch
              ? candidates.find((c) => c.title.toLowerCase().includes(op.titleMatch!.toLowerCase()))
              : undefined);
          if (!target) {
            throw new Error(`未找到要删除的图表（chartId=${op.chartId ?? ''} titleMatch=${op.titleMatch ?? ''}）`);
          }
          model.deleteChart(target.id, origin);
          summaryLines.push(`删除图表「${target.title}」`);
          break;
        }

        case 'auto_fit': {
          const parsedRange = op.range ? parseA1Range(op.range) : undefined;
          const sheet = resolveSheetFromSnapshot(wb, parsedRange?.sheetName ?? op.sheetName);
          const fit = computeSheetAutoFit(sheet, wb.styles, {
            range: parsedRange,
            columns: op.columns,
            rows: op.rows,
          });
          if (fit.colUpdates.length > 0) model.setColumnData(sheet.id, fit.colUpdates, origin);
          if (fit.rowUpdates.length > 0) model.setRowData(sheet.id, fit.rowUpdates, origin);
          summaryLines.push(
            `自适应调整「${sheet.name}」列宽（${fit.colUpdates.length} 列）与行高（${fit.rowUpdates.length} 行）`,
          );
          break;
        }

        case 'set_filter': {
          const parsedRange = op.range ? parseA1Range(op.range) : undefined;
          const sheet = resolveSheetFromSnapshot(wb, parsedRange?.sheetName ?? op.sheetName);
          if (op.clear || !parsedRange) {
            model.upsertPluginResource(
              'SHEET_FILTER_PLUGIN',
              (cur) => {
                const next = { ...cur };
                delete next[sheet.id];
                return next;
              },
              origin,
            );
            summaryLines.push(`清除「${sheet.name}」自动筛选`);
          } else {
            const ref = {
              startRow: parsedRange.startRow,
              endRow: parsedRange.endRow,
              startColumn: parsedRange.startCol,
              endColumn: parsedRange.endCol,
            };
            model.upsertPluginResource(
              'SHEET_FILTER_PLUGIN',
              (cur) => ({
                ...cur,
                [sheet.id]: { ref, filterColumns: [], cachedFilteredOut: [] },
              }),
              origin,
            );
            const rangeStr = `${sheet.name}!${formatA1Range(ref.startRow, ref.startColumn, ref.endRow, ref.endColumn)}`;
            affectedRanges.push(rangeStr);
            summaryLines.push(`为 ${rangeStr} 启用表头自动筛选`);
          }
          break;
        }

        case 'add_conditional_format': {
          const parsedRange = parseA1Range(op.range);
          const sheet = resolveSheetFromSnapshot(wb, parsedRange.sheetName ?? op.sheetName);
          const cfId = `cf_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
          const ranges = [
            {
              startRow: parsedRange.startRow,
              endRow: parsedRange.endRow,
              startColumn: parsedRange.startCol,
              endColumn: parsedRange.endCol,
            },
          ];
          let rule: Record<string, unknown>;
          if (op.ruleType === 'dataBar') {
            rule = {
              type: 'dataBar',
              isShowValue: true,
              config: {
                min: { type: 'min' },
                max: { type: 'max' },
                isGradient: true,
                positiveColor: normalizeHexColor(op.positiveColor) ?? '#3B82F6',
                nativeColor: normalizeHexColor(op.negativeColor) ?? '#EF4444',
              },
            };
          } else if (op.ruleType === 'colorScale') {
            rule = {
              type: 'colorScale',
              config: [
                { index: 0, color: normalizeHexColor(op.minColor) ?? '#FEE2E2', value: { type: 'min' } },
                { index: 1, color: normalizeHexColor(op.midColor) ?? '#FEF9C3', value: { type: 'percentile', value: 50 } },
                { index: 2, color: normalizeHexColor(op.maxColor) ?? '#DCFCE7', value: { type: 'max' } },
              ],
            };
          } else {
            const operator =
              op.ruleType === 'negative'
                ? 'lessThan'
                : op.ruleType === 'textContains'
                  ? 'containsText'
                  : op.ruleType;
            const subType = op.ruleType === 'textContains' ? 'text' : 'number';
            const val =
              op.ruleType === 'negative'
                ? 0
                : op.ruleType === 'between'
                  ? [Number(op.value ?? 0), Number(op.value2 ?? 100)]
                  : op.value ?? 0;
            rule = {
              type: 'highlightCell',
              subType,
              operator,
              value: val,
              style: {
                bg: { rgb: normalizeHexColor(op.bgColor) ?? (op.ruleType === 'negative' ? '#FEE2E2' : '#FEF3C7') },
                cl: { rgb: normalizeHexColor(op.textColor) ?? (op.ruleType === 'negative' ? '#B91C1C' : '#92400E') },
                bl: 1,
              },
            };
          }
          model.upsertPluginResource(
            'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
            (cur) => {
              const existing = Array.isArray(cur[sheet.id]) ? [...cur[sheet.id]] : [];
              existing.push({ cfId, ranges, rule, stopIfTrue: false });
              return { ...cur, [sheet.id]: existing };
            },
            origin,
          );
          const rangeStr = `${sheet.name}!${formatA1Range(parsedRange.startRow, parsedRange.startCol, parsedRange.endRow, parsedRange.endCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`为 ${rangeStr} 添加条件格式（${op.ruleType}）`);
          break;
        }

        case 'set_cell_note': {
          const parsedCell = parseA1Cell(op.cell);
          const sheet = resolveSheetFromSnapshot(wb, parsedCell.sheetName ?? op.sheetName);
          const noteText = op.note.trim();
          model.upsertPluginResource(
            'SHEET_NOTE_PLUGIN',
            (cur) => {
              const sheetNotes: Record<string, Record<string, unknown>> =
                cur[sheet.id] && typeof cur[sheet.id] === 'object' ? { ...cur[sheet.id] } : {};
              const rKey = String(parsedCell.row);
              const cKey = String(parsedCell.col);
              const rowNotes = sheetNotes[rKey] && typeof sheetNotes[rKey] === 'object' ? { ...sheetNotes[rKey] } : {};
              if (!noteText) {
                delete rowNotes[cKey];
              } else {
                rowNotes[cKey] = { note: noteText, width: 220, height: 96, show: false };
              }
              sheetNotes[rKey] = rowNotes;
              return { ...cur, [sheet.id]: sheetNotes };
            },
            origin,
          );
          const refStr = `${sheet.name}!${formatA1Cell(parsedCell.row, parsedCell.col)}`;
          summaryLines.push(noteText ? `为 ${refStr} 添加单元格批注` : `清除 ${refStr} 单元格批注`);
          break;
        }

        case 'create_styled_table': {
          const parsedStart = op.startCell ? parseA1Cell(op.startCell) : { row: 0, col: 0, sheetName: undefined };
          const sheet = resolveSheetFromSnapshot(wb, parsedStart.sheetName ?? op.sheetName);
          if (!Array.isArray(op.headers) || op.headers.length === 0) {
            throw new Error('create_styled_table 需要非空 headers');
          }
          const themeMap = {
            business: {
              headerBg: '#1E3A8A',
              headerText: '#FFFFFF',
              stripeBg: '#F8FAFC',
              totalBg: '#EFF6FF',
              totalText: '#1E3A8A',
              border: '#CBD5E1',
            },
            emerald: {
              headerBg: '#065F46',
              headerText: '#FFFFFF',
              stripeBg: '#F0FDF4',
              totalBg: '#ECFDF5',
              totalText: '#065F46',
              border: '#A7F3D0',
            },
            slate: {
              headerBg: '#1E293B',
              headerText: '#FFFFFF',
              stripeBg: '#F8FAFC',
              totalBg: '#F1F5F9',
              totalText: '#0F172A',
              border: '#CBD5E1',
            },
          } as const;
          const theme = themeMap[op.theme ?? 'business'];
          const knownSheetNames = wb.sheetOrder
            .map((id) => wb.sheets[id]?.name)
            .filter((n): n is string => Boolean(n));
          const colCount = Math.max(op.headers.length, ...op.rows.map((row) => (Array.isArray(row) ? row.length : 0)));
          const newStyles: Record<string, Record<string, unknown>> = {};
          const registerStyle = (patch: SheetCellStylePatch): string => {
            const compiled = compileStylePatchToUniver(undefined, patch);
            const id = hashStyleObj(compiled);
            newStyles[id] = compiled;
            return id;
          };

          const headerStyleId = registerStyle({
            bold: true,
            bgColor: theme.headerBg,
            textColor: theme.headerText,
            align: 'center',
            verticalAlign: 'middle',
            border: 'thin',
            borderColor: theme.border,
          });

          const resolveColNumFmt = (cOff: number): string | undefined => {
            if (!op.numberFormats) return undefined;
            const colLetter = colIndexToLetters(parsedStart.col + cOff);
            const headerLabel = op.headers[cOff] ?? '';
            return (
              op.numberFormats[colLetter] ??
              op.numberFormats[colLetter.toLowerCase()] ??
              (headerLabel ? op.numberFormats[headerLabel] : undefined)
            );
          };

          const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
          const colNumericCounts = new Array<number>(colCount).fill(0);
          const colTextCounts = new Array<number>(colCount).fill(0);

          for (let cOff = 0; cOff < colCount; cOff++) {
            const r = parsedStart.row;
            const c = parsedStart.col + cOff;
            const prev = sheet.cellData[r]?.[c];
            const next: SheetCellData = { v: op.headers[cOff] ?? `列 ${cOff + 1}`, t: 1, s: headerStyleId };
            updates.push({ row: r, col: c, cell: next });
            recordDiff(sheet.name, r, c, prev, next);
          }

          for (let rOff = 0; rOff < op.rows.length; rOff++) {
            const rowArr = Array.isArray(op.rows[rOff]) ? op.rows[rOff] : [];
            const r = parsedStart.row + 1 + rOff;
            const isStripe = rOff % 2 === 1;
            for (let cOff = 0; cOff < colCount; cOff++) {
              const c = parsedStart.col + cOff;
              const raw = rowArr[cOff];
              const prev = sheet.cellData[r]?.[c];
              const numFmt = resolveColNumFmt(cOff);
              const isFormula = typeof raw === 'string' && (raw.trim().startsWith('=') || raw.trim().startsWith('＝'));
              const isNum = typeof raw === 'number' && Number.isFinite(raw);
              if (isNum || isFormula) colNumericCounts[cOff]++;
              else if (raw !== null && raw !== undefined && String(raw).trim() !== '') colTextCounts[cOff]++;

              const cellStyleId = registerStyle({
                ...(isStripe ? { bgColor: theme.stripeBg } : {}),
                align: cOff === 0 ? 'left' : isNum || isFormula ? 'right' : 'left',
                verticalAlign: 'middle',
                border: 'thin',
                borderColor: theme.border,
                ...(numFmt ? { numberFormat: numFmt } : {}),
              });

              let next: SheetCellData;
              if (raw === null || raw === undefined || raw === '') {
                next = { s: cellStyleId };
              } else if (isFormula) {
                const formula = normalizeExcelFormula(raw.trim(), knownSheetNames);
                const err = validateFormulaSyntaxBasic(formula);
                if (err) throw new Error(err);
                next = { f: formula, s: cellStyleId };
              } else {
                next = {
                  v: raw,
                  t: typeof raw === 'number' ? 2 : typeof raw === 'boolean' ? 3 : 1,
                  s: cellStyleId,
                };
              }
              updates.push({ row: r, col: c, cell: next });
              recordDiff(sheet.name, r, c, prev, next);
            }
          }

          let lastRow = parsedStart.row + op.rows.length;
          if (op.totalRow && op.rows.length > 0) {
            const totalR = parsedStart.row + 1 + op.rows.length;
            lastRow = totalR;
            const dataStart1 = parsedStart.row + 2;
            const dataEnd1 = parsedStart.row + 1 + op.rows.length;
            for (let cOff = 0; cOff < colCount; cOff++) {
              const c = parsedStart.col + cOff;
              const prev = sheet.cellData[totalR]?.[c];
              const numFmt = resolveColNumFmt(cOff);
              const totalStyleId = registerStyle({
                bold: true,
                bgColor: theme.totalBg,
                textColor: theme.totalText,
                align: cOff === 0 ? 'left' : 'right',
                verticalAlign: 'middle',
                border: 'thin',
                borderColor: theme.border,
                ...(numFmt ? { numberFormat: numFmt } : {}),
              });
              let next: SheetCellData;
              if (cOff === 0) {
                next = { v: op.totalLabel?.trim() || '合计', t: 1, s: totalStyleId };
              } else if (colNumericCounts[cOff] > 0 && colNumericCounts[cOff] >= colTextCounts[cOff]) {
                const colL = colIndexToLetters(c);
                next = { f: `=SUM(${colL}${dataStart1}:${colL}${dataEnd1})`, s: totalStyleId };
              } else {
                next = { s: totalStyleId };
              }
              updates.push({ row: totalR, col: c, cell: next });
              recordDiff(sheet.name, totalR, c, prev, next);
            }
          }

          model.upsertStyles(newStyles, origin);
          model.setRangeCells(sheet.id, updates, origin);
          model.setRowData(sheet.id, [{ row: parsedStart.row, data: { h: 30 } }], origin);
          if (op.freezeHeader !== false && parsedStart.row <= 5) {
            model.setFreeze(
              sheet.id,
              { xSplit: 0, ySplit: parsedStart.row + 1, startRow: parsedStart.row + 1, startColumn: 0 },
              origin,
            );
          }
          if (op.autoFit !== false) {
            const refreshedWb = model.toWorkbookSnapshot();
            const refreshedSheet = refreshedWb.sheets[sheet.id];
            if (refreshedSheet) {
              const fit = computeSheetAutoFit(refreshedSheet, refreshedWb.styles, {
                range: {
                  startRow: parsedStart.row,
                  startCol: parsedStart.col,
                  endRow: lastRow,
                  endCol: parsedStart.col + colCount - 1,
                },
                columns: true,
                rows: true,
              });
              if (fit.colUpdates.length > 0) model.setColumnData(sheet.id, fit.colUpdates, origin);
              if (fit.rowUpdates.length > 0) model.setRowData(sheet.id, fit.rowUpdates, origin);
            }
          }
          const rangeStr = `${sheet.name}!${formatA1Range(parsedStart.row, parsedStart.col, lastRow, parsedStart.col + colCount - 1)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(
            `一键生成格式化数据表 ${rangeStr}（${op.rows.length} 行数据${op.totalRow ? ' + 动态合计行' : ''}，主题 ${op.theme ?? 'business'}）`,
          );
          break;
        }

        case 'add_total_row': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const bounds = getSheetBounds(sheet);
          if (bounds.usedRows < 2 || bounds.usedCols < 1) {
            throw new Error(`工作表「${sheet.name}」数据不足，无法添加合计行`);
          }
          let detectedHeaderRow = 0;
          for (let r = 0; r < Math.min(5, bounds.usedRows); r++) {
            const rowCells = sheet.cellData[r];
            if (!rowCells) continue;
            const nonEmpty = Object.values(rowCells).filter((c) => extractCellDisplayValue(c) !== null).length;
            if (nonEmpty >= 2) {
              detectedHeaderRow = r;
              break;
            }
          }
          const startRow1 = op.startRow ? Math.max(1, Math.floor(op.startRow)) : detectedHeaderRow + 2;
          const endRow1 = op.endRow ? Math.max(startRow1, Math.floor(op.endRow)) : Math.max(startRow1, bounds.usedRows);
          const targetRow = endRow1; // 0-based row right below endRow1

          let firstCol = bounds.usedCols;
          let lastCol = -1;
          for (let r = startRow1 - 1; r <= endRow1 - 1; r++) {
            const rowObj = sheet.cellData[r];
            if (!rowObj) continue;
            for (const cKey of Object.keys(rowObj)) {
              const c = Number(cKey);
              if (!Number.isInteger(c) || c < 0) continue;
              const cell = rowObj[c];
              if (extractCellDisplayValue(cell) !== null || (typeof cell.f === 'string' && cell.f.trim())) {
                if (c < firstCol) firstCol = c;
                if (c > lastCol) lastCol = c;
              }
            }
          }
          if (lastCol < firstCol) {
            throw new Error(`工作表「${sheet.name}」第 ${startRow1}-${endRow1} 行范围内没有有效数据`);
          }

          const styleDict = wb.styles ?? {};
          const newStyles: Record<string, Record<string, unknown>> = {};
          const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
          const label = op.label?.trim() || '合计';
          let sumColsAdded = 0;

          for (let c = firstCol; c <= lastCol; c++) {
            let numOrFormula = 0;
            let plainText = 0;
            let sampleNumFmt: string | undefined;
            for (let r = startRow1 - 1; r <= endRow1 - 1; r++) {
              const cell = sheet.cellData[r]?.[c];
              if (!cell) continue;
              if (typeof cell.s === 'string' && !sampleNumFmt) {
                const st = styleDict[cell.s] as { n?: { pattern?: string } } | undefined;
                if (st?.n?.pattern) sampleNumFmt = st.n.pattern;
              }
              const val = extractCellDisplayValue(cell);
              const hasF = typeof cell.f === 'string' && cell.f.trim().length > 0;
              if (typeof val === 'number' || hasF) numOrFormula++;
              else if (val !== null && String(val).trim() !== '') plainText++;
            }

            const compiled = compileStylePatchToUniver(undefined, {
              bold: true,
              bgColor: '#EFF6FF',
              textColor: '#1E3A8A',
              align: c === firstCol ? 'left' : 'right',
              verticalAlign: 'middle',
              border: 'thin',
              borderColor: '#CBD5E1',
              ...(sampleNumFmt ? { numberFormat: sampleNumFmt } : {}),
            });
            const styleId = hashStyleObj(compiled);
            newStyles[styleId] = compiled;
            const prev = sheet.cellData[targetRow]?.[c];

            let next: SheetCellData;
            if (c === firstCol) {
              next = { v: label, t: 1, s: styleId };
            } else if (numOrFormula > 0 && numOrFormula >= plainText) {
              const colL = colIndexToLetters(c);
              next = { f: `=SUM(${colL}${startRow1}:${colL}${endRow1})`, s: styleId };
              sumColsAdded++;
            } else {
              next = { s: styleId };
            }
            updates.push({ row: targetRow, col: c, cell: next });
            recordDiff(sheet.name, targetRow, c, prev, next);
          }

          model.upsertStyles(newStyles, origin);
          model.setRangeCells(sheet.id, updates, origin);
          const rangeStr = `${sheet.name}!${formatA1Range(targetRow, firstCol, targetRow, lastCol)}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(`在 ${rangeStr} 自动添加「${label}」动态汇总行（${sumColsAdded} 列 SUM 活公式）`);
          break;
        }

        case 'add_calculated_column': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const bounds = getSheetBounds(sheet);
          let headerRow = 0;
          if (op.startRow !== undefined) {
            headerRow = Math.max(0, Math.floor(op.startRow) - 2);
          } else {
            for (let r = 0; r < Math.min(5, bounds.usedRows); r++) {
              const rowCells = sheet.cellData[r];
              if (!rowCells) continue;
              const nonEmpty = Object.values(rowCells).filter((c) => extractCellDisplayValue(c) !== null).length;
              if (nonEmpty >= 2) {
                headerRow = r;
                break;
              }
            }
          }
          const dataStart1 = op.startRow ? Math.max(1, Math.floor(op.startRow)) : headerRow + 2;
          const dataEnd1 = op.endRow ? Math.max(dataStart1, Math.floor(op.endRow)) : Math.max(dataStart1, bounds.usedRows);
          const targetCol = op.col ? colLettersToIndex(op.col) : Math.max(0, bounds.usedCols);
          const knownSheetNames = wb.sheetOrder
            .map((id) => wb.sheets[id]?.name)
            .filter((n): n is string => Boolean(n));
          const baseFormula = normalizeExcelFormula(op.formula.trim(), knownSheetNames);
          if (!baseFormula.startsWith('=')) {
            throw new Error(`add_calculated_column 公式必须以 "=" 开头: "${op.formula}"`);
          }
          const syntaxErr = validateFormulaSyntaxBasic(baseFormula);
          if (syntaxErr) throw new Error(syntaxErr);

          const styleDict = wb.styles ?? {};
          const newStyles: Record<string, Record<string, unknown>> = {};
          const adjHeaderCell = targetCol > 0 ? sheet.cellData[headerRow]?.[targetCol - 1] : undefined;
          let headerStyleId: string;
          if (typeof adjHeaderCell?.s === 'string' && styleDict[adjHeaderCell.s]) {
            headerStyleId = adjHeaderCell.s;
          } else {
            const compiled = compileStylePatchToUniver(undefined, {
              bold: true,
              bgColor: '#EFF6FF',
              textColor: '#1E3A8A',
              align: 'center',
              verticalAlign: 'middle',
              border: 'thin',
              borderColor: '#CBD5E1',
            });
            headerStyleId = hashStyleObj(compiled);
            newStyles[headerStyleId] = compiled;
          }

          let dataStyleId: string | undefined;
          if (op.numberFormat) {
            const compiled = compileStylePatchToUniver(undefined, {
              align: 'right',
              numberFormat: op.numberFormat,
              border: 'thin',
              borderColor: '#CBD5E1',
            });
            dataStyleId = hashStyleObj(compiled);
            newStyles[dataStyleId] = compiled;
          }

          const updates: Array<{ row: number; col: number; cell: SheetCellData }> = [];
          const prevHeader = sheet.cellData[headerRow]?.[targetCol];
          const nextHeader: SheetCellData = { v: op.header.trim(), t: 1, s: headerStyleId };
          updates.push({ row: headerRow, col: targetCol, cell: nextHeader });
          recordDiff(sheet.name, headerRow, targetCol, prevHeader, nextHeader);

          for (let r1 = dataStart1; r1 <= dataEnd1; r1++) {
            const r = r1 - 1;
            const shifted = shiftFormulaReferences(baseFormula, r1 - dataStart1, 0);
            const prev = sheet.cellData[r]?.[targetCol];
            const styleToUse = dataStyleId ?? (typeof prev?.s === 'string' ? prev.s : undefined);
            const next: SheetCellData = {
              ...(styleToUse ? { s: styleToUse } : {}),
              f: shifted,
            };
            updates.push({ row: r, col: targetCol, cell: next });
            recordDiff(sheet.name, r, targetCol, prev, next);
          }

          if (Object.keys(newStyles).length > 0) model.upsertStyles(newStyles, origin);
          model.setRangeCells(sheet.id, updates, origin);

          const refreshedWb = model.toWorkbookSnapshot();
          const refreshedSheet = refreshedWb.sheets[sheet.id];
          if (refreshedSheet) {
            const fit = computeSheetAutoFit(refreshedSheet, refreshedWb.styles, {
              range: { startRow: headerRow, startCol: targetCol, endRow: dataEnd1 - 1, endCol: targetCol },
              columns: true,
              rows: false,
            });
            if (fit.colUpdates.length > 0) model.setColumnData(sheet.id, fit.colUpdates, origin);
          }

          const colL = colIndexToLetters(targetCol);
          const rangeStr = `${sheet.name}!${colL}${headerRow + 1}:${colL}${dataEnd1}`;
          affectedRanges.push(rangeStr);
          summaryLines.push(
            `新增计算列「${op.header.trim()}」（${rangeStr}，首行公式 ${baseFormula}）`,
          );
          break;
        }

        default: {
          throw new Error(`Unsupported sheet operation: ${String((op as Record<string, unknown>).op)}`);
        }
      }
    }
  }, origin);

  // Static Formula & Data Integrity Guardrails
  const postWb = model.toWorkbookSnapshot();
  const sheetByNameLower = new Map<string, SheetSnapshotView>();
  const allSheetNames: string[] = [];
  for (const sid of postWb.sheetOrder) {
    const sh = postWb.sheets[sid];
    if (sh) {
      sheetByNameLower.set(sh.name.toLowerCase(), sh);
      allSheetNames.push(sh.name);
    }
  }

  const stripDoubleQuotedLiterals = (formula: string): string => {
    let out = '';
    let inQ = false;
    for (let i = 0; i < formula.length; i++) {
      const ch = formula[i];
      if (ch === '"') {
        if (inQ && formula[i + 1] === '"') {
          i++;
          continue;
        }
        inQ = !inQ;
        out += ' ';
        continue;
      }
      out += inQ ? ' ' : ch;
    }
    return out;
  };

  const missingSheetHits: string[] = [];
  const circularHits: string[] = [];
  const divZeroHits: string[] = [];
  const staticTotalHits: string[] = [];

  for (const sid of postWb.sheetOrder) {
    const sh = postWb.sheets[sid];
    if (!sh) continue;
    const stringFallbackRefs = new Set<string>();
    const formulas: Array<{ r: number; c: number; ref: string; formula: string }> = [];
    for (const [rKey, cols] of Object.entries(sh.cellData)) {
      const r = Number(rKey);
      if (!Number.isInteger(r) || r < 0) continue;
      for (const [cKey, cell] of Object.entries(cols)) {
        const c = Number(cKey);
        if (!Number.isInteger(c) || c < 0) continue;
        if (typeof cell.f !== 'string' || !cell.f.trim()) continue;
        const ref = formatA1Cell(r, c);
        const f = cell.f.trim();
        formulas.push({ r, c, ref, formula: f });
        if (/(?:IFERROR|IFNA|IF)\s*\([^)]*,\s*"[^"]*"\s*\)/i.test(f)) {
          stringFallbackRefs.add(ref);
        }
      }
    }

    // 1. Existing `#VALUE!` trap guard
    if (stringFallbackRefs.size > 0) {
      const riskyDownstream: string[] = [];
      for (const { ref, formula } of formulas) {
        if (!/[+\-*/]/.test(formula)) continue;
        if (/\b(?:N|VALUE|ISNUMBER|SUM)\s*\(/i.test(formula)) continue;
        for (const strRef of stringFallbackRefs) {
          const refRe = new RegExp(`(?<![A-Z0-9_!])${strRef}(?![0-9])`, 'i');
          if (refRe.test(formula)) {
            riskyDownstream.push(`${sh.name}!${ref} (${formula}) 引用了可能返回文本的 ${strRef}`);
            break;
          }
        }
      }
      if (riskyDownstream.length > 0) {
        warnings.push(
          `公式 #VALUE! 风险预警：${riskyDownstream.slice(0, 3).join('；')}。请将 IFERROR/IF 的数值兜底改为 0（用数字格式 0.00%;-0.00%;"-" 显示短横线），或对运算单元格使用 N(...) 包裹，避免出现 #VALUE! 错误！`,
        );
      }
    }

    for (const { r, c, ref, formula } of formulas) {
      const stripped = stripDoubleQuotedLiterals(formula);

      // 2. Missing cross-sheet target (#REF!)
      if (stripped.includes('!')) {
        const sheetRefRe = /(?:'((?:[^']|'')+)'|(?<![A-Za-z0-9_'!])([A-Za-z0-9_\u4e00-\u9fff]+))!/g;
        let sm: RegExpExecArray | null;
        while ((sm = sheetRefRe.exec(stripped)) !== null) {
          const targetSheetName = (sm[1] ? sm[1].replace(/''/g, "'") : sm[2] ?? '').trim();
          if (targetSheetName && !sheetByNameLower.has(targetSheetName.toLowerCase())) {
            if (missingSheetHits.length < 5) {
              missingSheetHits.push(`${sh.name}!${ref} 引用了不存在的工作表「${targetSheetName}」`);
            }
          }
        }
      }

      // 3. Circular self-reference (range or single-cell on same sheet)
      let isCircular = false;
      const rangeTokenRe =
        /(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u4e00-\u9fff]+))!)?(\$?[A-Za-z]{1,3}\$?\d+\s*:\s*\$?[A-Za-z]{1,3}\$?\d+)/g;
      let rm: RegExpExecArray | null;
      while ((rm = rangeTokenRe.exec(stripped)) !== null) {
        const refSheet = rm[1] ? rm[1].replace(/''/g, "'") : rm[2];
        if (refSheet && refSheet.toLowerCase() !== sh.name.toLowerCase()) continue;
        try {
          const pr = parseA1Range(rm[3]);
          if (r >= pr.startRow && r <= pr.endRow && c >= pr.startCol && c <= pr.endCol) {
            isCircular = true;
            break;
          }
        } catch {
          // ignore unparseable range
        }
      }
      if (!isCircular) {
        const cellTokenRe =
          /(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_\-\u4e00-\u9fff]+))!|(?<![A-Za-z0-9_:.$!]))(\$?[A-Za-z]{1,3}\$?\d+)(?![A-Za-z0-9_(:!])/g;
        let cm: RegExpExecArray | null;
        while ((cm = cellTokenRe.exec(stripped)) !== null) {
          const refSheet = cm[1] ? cm[1].replace(/''/g, "'") : cm[2];
          if (refSheet && refSheet.toLowerCase() !== sh.name.toLowerCase()) continue;
          try {
            const pc = parseA1Cell(cm[3]);
            if (pc.row === r && pc.col === c) {
              isCircular = true;
              break;
            }
          } catch {
            // ignore
          }
        }
      }
      if (isCircular && circularHits.length < 5) {
        circularHits.push(`${sh.name}!${ref} (${formula}) 引用了自身`);
      }

      // 4. Unprotected #DIV/0! (direct division by a zero/empty cell without IFERROR/IF)
      if (stripped.includes('/') && !/\b(?:IFERROR|IFNA|IF)\s*\(/i.test(stripped)) {
        const divRefRe =
          /\/\s*(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u4e00-\u9fff]+))!)?(\$?[A-Za-z]{1,3}\$?\d+)(?![A-Za-z0-9_(:])/g;
        let dm: RegExpExecArray | null;
        while ((dm = divRefRe.exec(stripped)) !== null) {
          const refSheetName = dm[1] ? dm[1].replace(/''/g, "'") : dm[2];
          const targetSh = refSheetName ? sheetByNameLower.get(refSheetName.toLowerCase()) : sh;
          if (!targetSh) continue;
          try {
            const pc = parseA1Cell(dm[3]);
            const denomCell = targetSh.cellData[pc.row]?.[pc.col];
            const denomHasFormula = typeof denomCell?.f === 'string' && denomCell.f.trim().length > 0;
            const denomVal = extractCellDisplayValue(denomCell);
            if (!denomHasFormula && (denomVal === 0 || denomVal === null || denomVal === '')) {
              if (divZeroHits.length < 5) {
                divZeroHits.push(
                  `${sh.name}!${ref} (${formula}) 直接除以值为 0 或空的 ${refSheetName ? `${refSheetName}!` : ''}${dm[3]}`,
                );
              }
              break;
            }
          } catch {
            // ignore
          }
        }
      }
    }

    // 5. Hardcoded static totals in "合计"/"总计"/"小计"/"Total" rows when >= 2 numbers sit above
    const totalRowRe = /^(?:合计|总计|小计|汇总|total|grand\s*total|subtotal)(?:[:：].*)?$/i;
    for (const [rKey, cols] of Object.entries(sh.cellData)) {
      const r = Number(rKey);
      if (!Number.isInteger(r) || r < 2) continue;
      let labelCol = -1;
      let rowLabel = '';
      for (const [cKey, cell] of Object.entries(cols)) {
        const c = Number(cKey);
        const v = extractCellDisplayValue(cell);
        if (typeof v === 'string' && v.trim().length <= 16 && totalRowRe.test(v.trim())) {
          if (labelCol < 0 || c < labelCol) {
            labelCol = c;
            rowLabel = v.trim();
          }
        }
      }
      if (labelCol < 0) continue;
      for (const [cKey, cell] of Object.entries(cols)) {
        const c = Number(cKey);
        if (c <= labelCol) continue;
        if (typeof cell.f === 'string' && cell.f.trim()) continue;
        if (typeof cell.v !== 'number' || !Number.isFinite(cell.v)) continue;
        let numericAbove = 0;
        for (let rr = 0; rr < r; rr++) {
          const above = sh.cellData[rr]?.[c];
          if (!above) continue;
          const av = extractCellDisplayValue(above);
          if (typeof av === 'number' || (typeof above.f === 'string' && above.f.trim())) {
            numericAbove++;
          }
        }
        if (numericAbove >= 2 && staticTotalHits.length < 5) {
          staticTotalHits.push(`${sh.name}!${formatA1Cell(r, c)}（${rowLabel}行静态数字 ${cell.v}）`);
        }
      }
    }
  }

  if (missingSheetHits.length > 0) {
    warnings.push(
      `公式 #REF! 跨表引用错误预警：${missingSheetHits.join('；')}（当前可用工作表：${allSheetNames.join('、')}）。请先创建目标工作表或修正工作表名称！`,
    );
  }
  if (circularHits.length > 0) {
    warnings.push(
      `公式循环引用预警：${circularHits.join('；')}。请排除自身单元格坐标，避免循环计算错误！`,
    );
  }
  if (divZeroHits.length > 0) {
    warnings.push(
      `公式 #DIV/0! 风险预警：${divZeroHits.join('；')}。建议用 =IFERROR(..., 0) 包裹除法表达式！`,
    );
  }
  if (staticTotalHits.length > 0) {
    warnings.push(
      `静态汇总值预警：${staticTotalHits.join('；')} 上方已有多个数值行，建议改用活公式 =SUM(...) 以自动联动更新！`,
    );
  }

  if (affectedCellCount >= 30) {
    isHighRisk = true;
    warnings.push(`本次操作影响 ${affectedCellCount} 个单元格，建议保留自动备份快照以便随时回滚。`);
  }

  return {
    operationsApplied: operations.length,
    affectedCellCount,
    affectedRanges: Array.from(new Set(affectedRanges)),
    summaryLines,
    cellDiffs,
    isHighRisk,
    warnings,
  };
}

/**
 * Executes structured spreadsheet operations against a Y.Doc.
 * When dryRun=true, simulates inside an isolated clone and returns exact cell diffs without mutating ydoc.
 */
export function applySheetOperations(
  ydoc: Y.Doc,
  operations: SheetToolOperation[],
  opts?: { dryRun?: boolean; origin?: string },
): SheetBatchApplyResult {
  const dryRun = Boolean(opts?.dryRun);
  const origin = opts?.origin ?? 'ai-sheet-agent';

  if (dryRun) {
    const clone = new Y.Doc();
    try {
      const state = Y.encodeStateAsUpdateV2(ydoc);
      if (state.byteLength > 0) {
        Y.applyUpdateV2(clone, state);
      }
      const res = executeSheetOpsInternal(clone, operations, origin);
      return { dryRun: true, ...res };
    } finally {
      clone.destroy();
    }
  }

  const res = executeSheetOpsInternal(ydoc, operations, origin);
  return { dryRun: false, ...res };
}

// ============================================================================
// Word / Slide / PDF Structured CRDT Mutation Helpers (For MCP & AI Agents)
// ============================================================================

function appendInlineMarkdownToXmlText(xmlText: Y.XmlText, line: string): void {
  // Lightweight safe inline parser for ***bold+italic***, **bold**, *italic*, ~~strike~~, `code`, [label](href)
  // Track offset manually so unattached Y.XmlText never triggers Yjs "Add Yjs type to a document before reading data" warnings.
  const clearAllMarks = { bold: null, italic: null, strike: null, code: null, link: null };
  const tokenRe = /(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*|~~[^~]+~~|`[^`]+`|\[[^\]]+\]\([^)]+\))/g;
  let lastIdx = 0;
  let cursor = 0;
  let prevHadMarks = false;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(line)) !== null) {
    if (m.index > lastIdx) {
      const plain = line.slice(lastIdx, m.index);
      xmlText.insert(cursor, plain, prevHadMarks ? clearAllMarks : undefined);
      cursor += plain.length;
      prevHadMarks = false;
    }
    const tok = m[0];
    if (tok.startsWith('***') && tok.endsWith('***') && tok.length > 6) {
      const body = tok.slice(3, -3);
      xmlText.insert(cursor, body, { bold: {}, italic: {}, strike: null, code: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else if (tok.startsWith('**') && tok.endsWith('**')) {
      const body = tok.slice(2, -2);
      xmlText.insert(cursor, body, { bold: {}, italic: null, strike: null, code: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else if (tok.startsWith('*') && tok.endsWith('*')) {
      const body = tok.slice(1, -1);
      xmlText.insert(cursor, body, { italic: {}, bold: null, strike: null, code: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else if (tok.startsWith('~~') && tok.endsWith('~~')) {
      const body = tok.slice(2, -2);
      xmlText.insert(cursor, body, { strike: {}, bold: null, italic: null, code: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else if (tok.startsWith('`') && tok.endsWith('`')) {
      const body = tok.slice(1, -1);
      xmlText.insert(cursor, body, { code: {}, bold: null, italic: null, strike: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else {
      const lm = tok.match(/^\[([^\]]+)\]\(([^)]+)\)$/);
      if (lm) {
        xmlText.insert(cursor, lm[1], {
          link: { href: lm[2].trim(), target: '_blank' },
          bold: null,
          italic: null,
          strike: null,
          code: null,
        });
        cursor += lm[1].length;
        prevHadMarks = true;
      }
    }
    lastIdx = m.index + tok.length;
  }
  if (lastIdx < line.length) {
    const tail = line.slice(lastIdx);
    xmlText.insert(cursor, tail, prevHadMarks ? clearAllMarks : undefined);
  }
}

function splitGfmPipeRow(line: string): string[] {
  const cleaned = line.trim().replace(/^\|/, '').replace(/\|$/, '');
  const cells: string[] = [];
  let cur = '';
  for (let idx = 0; idx < cleaned.length; idx++) {
    if (cleaned[idx] === '\\' && cleaned[idx + 1] === '|') {
      cur += '|';
      idx++;
    } else if (cleaned[idx] === '|') {
      cells.push(cur.trim());
      cur = '';
    } else {
      cur += cleaned[idx];
    }
  }
  cells.push(cur.trim());
  return cells;
}

function isGfmTableSeparatorRow(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed.includes('-')) return false;
  return (
    /^\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)+\|?$/.test(trimmed) ||
    /^\|\s*:?-+:?\s*\|$/.test(trimmed)
  );
}

function normalizeCalloutTone(raw: unknown): 'info' | 'warning' | 'success' | 'danger' {
  const s = String(raw ?? 'info').trim().toLowerCase();
  if (s === 'warning' || s === 'warn' || s === 'caution' || s === 'important') return 'warning';
  if (s === 'success' || s === 'ok' || s === 'done' || s === 'check') return 'success';
  if (s === 'danger' || s === 'error' || s === 'alert' || s === 'critical') return 'danger';
  return 'info';
}

export function buildProseMirrorNodesFromMarkdown(markdown: string): Y.XmlElement[] {
  const lines = markdown.replace(/\r\n/g, '\n').split('\n');
  const nodes: Y.XmlElement[] = [];
  let i = 0;

  while (i < lines.length) {
    const raw = lines[i];
    const trimmed = raw.trim();
    if (!trimmed) {
      i++;
      continue;
    }
    // Fenced code block (```lang ... ``` or ~~~lang ... ~~~)
    const fenceMatch = trimmed.match(/^(`{3,}|~{3,})\s*([A-Za-z0-9_+#.-]*)\s*$/);
    if (fenceMatch) {
      const fenceChar = fenceMatch[1][0];
      const fenceLen = fenceMatch[1].length;
      const lang = fenceMatch[2]?.trim();
      const closeRe = new RegExp(`^${fenceChar}{${fenceLen},}\\s*$`);
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !closeRe.test(lines[i].trim())) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      const cb = new Y.XmlElement('codeBlock');
      if (lang) cb.setAttribute('language', lang);
      cb.insert(0, [new Y.XmlText(codeLines.join('\n'))]);
      nodes.push(cb);
      continue;
    }
    // Heading
    const hm = trimmed.match(/^(#{1,6})\s+(.+)$/);
    if (hm) {
      const el = new Y.XmlElement('heading');
      el.setAttribute('level', hm[1].length as unknown as string);
      const xt = new Y.XmlText();
      appendInlineMarkdownToXmlText(xt, hm[2].trim());
      el.insert(0, [xt]);
      nodes.push(el);
      i++;
      continue;
    }
    // Horizontal rule
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      nodes.push(new Y.XmlElement('horizontalRule'));
      i++;
      continue;
    }
    // GFM pipe table
    if (trimmed.includes('|') && i + 1 < lines.length && isGfmTableSeparatorRow(lines[i + 1])) {
      const headers = splitGfmPipeRow(lines[i]);
      i += 2;
      const bodyRows: string[][] = [];
      while (i < lines.length && lines[i].trim() && lines[i].includes('|')) {
        bodyRows.push(splitGfmPipeRow(lines[i]));
        i++;
      }
      nodes.push(buildProseMirrorTableNode(headers, bodyRows));
      continue;
    }
    // Task list (- [ ] / - [x]) — must precede generic bullet list
    if (/^[-*+]\s+\[([ xX])\]\s*/.test(trimmed)) {
      const list = new Y.XmlElement('taskList');
      const items: Y.XmlElement[] = [];
      while (i < lines.length) {
        const tm = lines[i].match(/^\s*[-*+]\s+\[([ xX])\]\s*(.*)$/);
        if (!tm) break;
        const checked = tm[1].toLowerCase() === 'x';
        const text = tm[2].trim();
        const ti = new Y.XmlElement('taskItem');
        ti.setAttribute('checked', checked as unknown as string);
        const p = new Y.XmlElement('paragraph');
        const xt = new Y.XmlText();
        appendInlineMarkdownToXmlText(xt, text);
        p.insert(0, [xt]);
        ti.insert(0, [p]);
        items.push(ti);
        i++;
      }
      list.insert(0, items);
      nodes.push(list);
      continue;
    }
    // Bullet list
    if (/^[-*+]\s+/.test(trimmed)) {
      const list = new Y.XmlElement('bulletList');
      const items: Y.XmlElement[] = [];
      while (
        i < lines.length &&
        /^\s*[-*+]\s+/.test(lines[i]) &&
        !/^\s*[-*+]\s+\[([ xX])\]\s*/.test(lines[i])
      ) {
        const text = lines[i].replace(/^\s*[-*+]\s+/, '').trim();
        const li = new Y.XmlElement('listItem');
        const p = new Y.XmlElement('paragraph');
        const xt = new Y.XmlText();
        appendInlineMarkdownToXmlText(xt, text);
        p.insert(0, [xt]);
        li.insert(0, [p]);
        items.push(li);
        i++;
      }
      list.insert(0, items);
      nodes.push(list);
      continue;
    }
    // Ordered list
    if (/^\d+\.\s+/.test(trimmed)) {
      const list = new Y.XmlElement('orderedList');
      const items: Y.XmlElement[] = [];
      while (i < lines.length && /^\s*\d+\.\s+/.test(lines[i])) {
        const text = lines[i].replace(/^\s*\d+\.\s+/, '').trim();
        const li = new Y.XmlElement('listItem');
        const p = new Y.XmlElement('paragraph');
        const xt = new Y.XmlText();
        appendInlineMarkdownToXmlText(xt, text);
        p.insert(0, [xt]);
        li.insert(0, [p]);
        items.push(li);
        i++;
      }
      list.insert(0, items);
      nodes.push(list);
      continue;
    }
    // GitHub / Admonition Callout OR multi-line merged Blockquote
    if (/^>\s?/.test(trimmed)) {
      const quoteLines: string[] = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        quoteLines.push(lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      const firstLine = (quoteLines[0] ?? '').trim();
      const admonitionMatch = firstLine.match(
        /^\[!(INFO|NOTE|TIP|WARNING|WARN|CAUTION|IMPORTANT|SUCCESS|DANGER|ERROR|ALERT)\]\s*(.*)$/i,
      );
      if (admonitionMatch) {
        const tone = normalizeCalloutTone(admonitionMatch[1]);
        const titleTail = admonitionMatch[2]?.trim();
        const callout = new Y.XmlElement('callout');
        callout.setAttribute('tone', tone);
        const innerChildren: Y.XmlElement[] = [];
        if (titleTail) {
          const titleP = new Y.XmlElement('paragraph');
          const xt = new Y.XmlText();
          appendInlineMarkdownToXmlText(xt, `**${titleTail}**`);
          titleP.insert(0, [xt]);
          innerChildren.push(titleP);
        }
        const restMarkdown = quoteLines.slice(1).join('\n').trim();
        if (restMarkdown) {
          innerChildren.push(...buildProseMirrorNodesFromMarkdown(restMarkdown));
        }
        if (innerChildren.length === 0) {
          innerChildren.push(new Y.XmlElement('paragraph'));
        }
        callout.insert(0, innerChildren);
        nodes.push(callout);
        continue;
      }

      // Regular multi-line blockquote merged into one `blockquote` element
      const bq = new Y.XmlElement('blockquote');
      const bqParagraphs: Y.XmlElement[] = [];
      for (const ql of quoteLines) {
        const cleaned = ql.trim();
        if (!cleaned) continue;
        const p = new Y.XmlElement('paragraph');
        const xt = new Y.XmlText();
        appendInlineMarkdownToXmlText(xt, cleaned);
        p.insert(0, [xt]);
        bqParagraphs.push(p);
      }
      if (bqParagraphs.length === 0) {
        bqParagraphs.push(new Y.XmlElement('paragraph'));
      }
      bq.insert(0, bqParagraphs);
      nodes.push(bq);
      continue;
    }
    // Paragraph
    const p = new Y.XmlElement('paragraph');
    const xt = new Y.XmlText();
    appendInlineMarkdownToXmlText(xt, trimmed);
    p.insert(0, [xt]);
    nodes.push(p);
    i++;
  }
  return nodes;
}

interface WordTextDelta {
  insert: unknown;
  attributes?: Record<string, unknown>;
}

/** XmlText.toString() serializes marks and their attributes as XML, not visible text. */
export function readWordXmlText(node: Y.XmlText): string {
  const delta: WordTextDelta[] = node.toDelta();
  return delta.map(({ insert }) => typeof insert === 'string' ? insert : '\uFFFC').join('');
}

function readWordBlockText(block: Y.XmlElement): string {
  return block.toArray().map((child) => {
    if (child instanceof Y.XmlText) return readWordXmlText(child);
    return child instanceof Y.XmlElement && child.nodeName === 'hardBreak' ? '\n' : '\uFFFC';
  }).join('');
}

export function applyWordMarkdownEdit(
  ydoc: Y.Doc,
  opts: {
    mode: 'append' | 'prepend' | 'insert_after_heading' | 'replace_all';
    markdown: string;
    headingMatch?: string;
    origin?: string;
  },
): { blocksInserted: number; mode: string; matchedHeading?: string } {
  const origin = opts.origin ?? 'mcp-agent';
  const nodes = buildProseMirrorNodesFromMarkdown(opts.markdown);
  if (nodes.length === 0) {
    throw new Error('Markdown content produced no document blocks');
  }
  let matchedHeading: string | undefined;

  ydoc.transact(() => {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    if (opts.mode === 'replace_all') {
      if (frag.length > 0) frag.delete(0, frag.length);
      frag.insert(0, nodes);
      return;
    }
    if (opts.mode === 'prepend') {
      frag.insert(0, nodes);
      return;
    }
    if (opts.mode === 'insert_after_heading' && opts.headingMatch?.trim()) {
      const needle = opts.headingMatch.trim().replace(/^#+\s*/, '').trim().toLowerCase();
      let insertAt = frag.length;
      for (let i = 0; i < frag.length; i++) {
        const child = frag.get(i);
        if (child instanceof Y.XmlElement && child.nodeName === 'heading') {
          const headingText = readWordBlockText(child);
          if (headingText.toLowerCase().includes(needle)) {
            matchedHeading = headingText.trim();
            insertAt = i + 1;
            break;
          }
        }
      }
      frag.insert(insertAt, nodes);
      return;
    }
    frag.insert(frag.length, nodes);
  }, origin);

  return {
    blocksInserted: nodes.length,
    mode: opts.mode,
    ...(matchedHeading ? { matchedHeading } : {}),
  };
}

function isDarkHexColor(color: string | undefined): boolean {
  if (!color) return false;
  const clean = color.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) < 128;
}

export function applySlideToolEdit(
  ydoc: Y.Doc,
  opts: {
    action: 'add_slide' | 'add_text' | 'update_notes';
    slideIndex?: number; // 1-based
    title?: string;
    subtitle?: string;
    bodyText?: string;
    notes?: string;
    background?: string;
    backgroundGradient?: string;
    layout?: 'blank' | 'title_only' | 'title_body';
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    origin?: string;
  },
): { slideId: string; slideCount: number; summary: string } {
  const model = new SlidesYjsModel(ydoc);
  const origin = opts.origin ?? 'mcp-agent';

  if (opts.action === 'add_slide') {
    const background = opts.background?.trim() || '#FFFFFF';
    const darkBg = isDarkHexColor(background);
    const titleColor = darkBg ? '#F8FAFC' : '#0F172A';
    const subColor = darkBg ? '#CBD5E1' : '#64748B';
    const bodyColor = darkBg ? '#E2E8F0' : '#334155';

    const elements: SlideElementData[] = [];
    const ts = Date.now().toString(36);
    if (opts.layout !== 'blank' && opts.title?.trim()) {
      elements.push({
        id: `el_${ts}_${Math.random().toString(36).slice(2, 5)}_t`,
        type: 'title',
        x: 40,
        y: 24,
        w: 880,
        h: 46,
        content: opts.title.trim(),
        fontSize: 26,
        bold: true,
        textColor: titleColor,
        autoFit: 'normal',
      });
    }
    if (opts.layout !== 'blank' && opts.subtitle?.trim()) {
      elements.push({
        id: `el_${ts}_${Math.random().toString(36).slice(2, 5)}_s`,
        type: 'text',
        x: 40,
        y: 70,
        w: 880,
        h: 24,
        content: opts.subtitle.trim(),
        fontSize: 13,
        textColor: subColor,
        autoFit: 'normal',
      });
    }
    if (opts.layout !== 'blank' && opts.layout !== 'title_only' && opts.bodyText?.trim()) {
      const bodyTop = opts.subtitle?.trim() ? 104 : 84;
      elements.push({
        id: `el_${ts}_${Math.random().toString(36).slice(2, 5)}_b`,
        type: 'text',
        x: 40,
        y: bodyTop,
        w: 880,
        h: 516 - bodyTop,
        content: opts.bodyText.trim(),
        fontSize: 16,
        textColor: bodyColor,
        autoFit: 'normal',
      });
    }
    const created = model.addSlide(
      {
        title: opts.title?.trim() || '新建幻灯片',
        background,
        ...(opts.backgroundGradient ? { backgroundGradient: opts.backgroundGradient } : {}),
        slideWidth: 960,
        slideHeight: 540,
        notes: opts.notes?.trim() ?? '',
        elements,
      },
      undefined,
      origin,
    );
    const pages = model.listSlides();
    return {
      slideId: created.id,
      slideCount: pages.length,
      summary: `新增第 ${pages.length} 页幻灯片「${created.title}」`,
    };
  }

  const pages = model.listSlides();
  const idx = Math.max(0, Math.min(pages.length - 1, (opts.slideIndex ?? 1) - 1));
  const target = pages[idx];
  if (!target) {
    throw new Error('演示文稿中暂无幻灯片');
  }

  if (opts.action === 'update_notes') {
    model.updateSlide(target.id, { notes: opts.notes ?? '' }, origin);
    return {
      slideId: target.id,
      slideCount: pages.length,
      summary: `更新第 ${idx + 1} 页演讲者备注`,
    };
  }

  const el: Omit<SlideElementData, 'id'> = {
    type: 'text',
    x: opts.x ?? 72,
    y: opts.y ?? 160,
    w: opts.width ?? 760,
    h: opts.height ?? 140,
    content: opts.bodyText?.trim() || opts.title?.trim() || '',
    fontSize: 18,
    textColor: '#1E293B',
  };
  if (!el.content) throw new Error('文本元素内容不能为空');
  model.addElement(target.id, el, origin);
  return {
    slideId: target.id,
    slideCount: pages.length,
    summary: `向第 ${idx + 1} 页添加文本框元素`,
  };
}

export type PdfToolAnnotationKind =
  | 'highlight'
  | 'note'
  | 'underline'
  | 'strikeout'
  | 'rect'
  | 'stamp';

export function applyPdfToolAnnotation(
  ydoc: Y.Doc,
  opts: {
    kind: PdfToolAnnotationKind | 'freetext';
    page: number; // 1-based
    x: number; // normalized 0..1
    y: number; // normalized 0..1
    width?: number;
    height?: number;
    text?: string;
    textQuote?: string | { exact: string; prefix?: string; suffix?: string };
    color?: string;
    opacity?: number;
    strokeWidth?: number;
    authorId: string;
    authorName: string;
    origin?: string;
  },
): { annotationId: string; summary: string } {
  const model = new PdfYjsModel(ydoc);
  const page = Math.max(1, Math.floor(opts.page));
  const x = Math.max(0, Math.min(0.95, opts.x));
  const y = Math.max(0, Math.min(0.95, opts.y));
  const normKind: PdfToolAnnotationKind = opts.kind === 'freetext' ? 'note' : opts.kind;

  const typeMap: Record<PdfToolAnnotationKind, PdfAnnotationType> = {
    note: 'freetext',
    highlight: 'highlight',
    underline: 'underline',
    strikeout: 'strikeout',
    rect: 'rect',
    stamp: 'stamp',
  };
  const defaultColorMap: Record<PdfToolAnnotationKind, string> = {
    note: '#FEF08A',
    highlight: '#FDE047',
    underline: '#2563EB',
    strikeout: '#DC2626',
    rect: '#EF4444',
    stamp: '#DC2626',
  };
  const defaultOpacityMap: Record<PdfToolAnnotationKind, number> = {
    note: 0.92,
    highlight: 0.38,
    underline: 0.9,
    strikeout: 0.9,
    rect: 0.85,
    stamp: 0.9,
  };
  const defaultSizeMap: Record<PdfToolAnnotationKind, { w: number; h: number }> = {
    note: { w: 0.22, h: 0.08 },
    highlight: { w: 0.35, h: 0.03 },
    underline: { w: 0.35, h: 0.025 },
    strikeout: { w: 0.35, h: 0.025 },
    rect: { w: 0.3, h: 0.12 },
    stamp: { w: 0.18, h: 0.06 },
  };
  const labelMap: Record<PdfToolAnnotationKind, string> = {
    note: '审阅便利贴',
    highlight: '高亮',
    underline: '下划线',
    strikeout: '删除线',
    rect: '矩形框',
    stamp: '审阅印章',
  };

  const color = normalizeHexColor(opts.color) ?? opts.color?.trim() ?? defaultColorMap[normKind];
  const opacity =
    opts.opacity !== undefined && Number.isFinite(opts.opacity)
      ? Math.max(0.05, Math.min(1, opts.opacity))
      : defaultOpacityMap[normKind];
  const strokeWidth =
    opts.strokeWidth !== undefined && Number.isFinite(opts.strokeWidth)
      ? Math.max(0.5, Math.min(12, opts.strokeWidth))
      : normKind === 'rect' || normKind === 'stamp'
        ? 2
        : undefined;
  const defSize = defaultSizeMap[normKind];
  const textQuoteObj =
    typeof opts.textQuote === 'string' && opts.textQuote.trim()
      ? { exact: opts.textQuote.trim(), prefix: '', suffix: '' }
      : opts.textQuote && typeof opts.textQuote === 'object' && typeof opts.textQuote.exact === 'string' && opts.textQuote.exact.trim()
        ? {
            exact: opts.textQuote.exact.trim(),
            prefix: opts.textQuote.prefix ?? '',
            suffix: opts.textQuote.suffix ?? '',
          }
        : undefined;

  const now = Date.now();
  const id = `ann_${now.toString(36)}_${Math.random().toString(36).slice(2, 7)}`;

  model.upsertAnnotation(
    {
      id,
      pageNumber: page,
      type: typeMap[normKind],
      rects: [
        {
          x,
          y,
          w: Math.max(0.02, Math.min(1 - x, opts.width ?? defSize.w)),
          h: Math.max(0.012, Math.min(1 - y, opts.height ?? defSize.h)),
        },
      ],
      ...(textQuoteObj ? { textQuote: textQuoteObj } : {}),
      style: {
        color,
        opacity,
        ...(strokeWidth !== undefined ? { strokeWidth } : {}),
      },
      content: opts.text?.trim()
        ? `[${opts.authorName}] ${opts.text.trim()}`
        : undefined,
      authorId: opts.authorId,
      createdAt: now,
      updatedAt: now,
    },
    opts.origin ?? 'mcp-agent',
  );
  return {
    annotationId: id,
    summary: `在第 ${page} 页添加 PDF ${labelMap[normKind]}`,
  };
}


// ============================================================================
// Unified Multi-Suite Batch Operations (Word / Slide / PDF + Workspace Actions)
// ============================================================================

export type WorkspaceToolAction =
  | { action: 'rename_document'; title: string }
  | { action: 'move_document'; parentFolderId: string | null; orgName?: string }
  | {
      action: 'create_document';
      docType: 'doc' | 'sheet' | 'slide' | 'pdf';
      title: string;
      templateId?: string;
      parentFolderId?: string | null;
    }
  | { action: 'create_snapshot'; label: string; description?: string };

export type WordToolOperation =
  | { op: 'append_markdown'; markdown: string }
  | { op: 'prepend_markdown'; markdown: string }
  | { op: 'insert_after_heading'; headingMatch: string; markdown: string }
  | { op: 'replace_all_markdown'; markdown: string }
  | { op: 'find_replace'; find: string; replace: string; replaceAll?: boolean }
  | {
      op: 'insert_table';
      headers: string[];
      rows: string[][];
      afterHeading?: string;
      headerBgColor?: string;
      stripeBgColor?: string;
      colWidths?: number[];
    }
  | {
      op: 'insert_callout';
      tone?: 'info' | 'warning' | 'success' | 'danger';
      title?: string;
      text?: string;
      markdown?: string;
      afterHeading?: string;
    }
  | {
      op: 'insert_list';
      style?: 'bullet' | 'ordered' | 'task';
      items: Array<string | { text: string; checked?: boolean }>;
      afterHeading?: string;
    }
  | { op: 'insert_page_break'; afterHeading?: string }
  | { op: 'insert_heading'; level?: number; text: string; afterHeading?: string }
  | {
      op: 'insert_paragraph';
      text?: string;
      markdown?: string;
      align?: 'left' | 'center' | 'right' | 'justify';
      afterHeading?: string;
    }
  | { op: 'replace_section'; headingMatch: string; markdown: string; keepHeading?: boolean }
  | { op: 'generate_toc' }
  | { op: 'cleanup_empty_lines' };

export interface SlideCompositePanelSpec {
  kind?: 'chart' | 'table' | 'cards' | 'bullets';
  title?: string;
  chartType?: SlideChartData['chartType'];
  categories?: string[];
  series?: Array<{ name: string; values: number[]; color?: string }>;
  headers?: string[];
  rows?: string[][];
  items?: string[];
}

export type SlideToolOperation =
  | {
      op: 'add_slide';
      title?: string;
      subtitle?: string;
      bodyText?: string;
      notes?: string;
      background?: string;
      backgroundGradient?: string;
      layout?: 'blank' | 'title_only' | 'title_body';
    }
  | {
      op: 'update_slide';
      slideIndex: number; // 1-based
      title?: string;
      notes?: string;
      background?: string;
      backgroundGradient?: string;
    }
  | {
      op: 'add_element';
      slideIndex?: number; // 1-based; defaults to last slide when omitted
      elementType?: 'title' | 'text' | 'card';
      content: string;
      paragraphs?: SlideParagraph[];
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      bgColor?: string;
      bgGradient?: string;
      borderColor?: string;
      borderWidth?: number;
      borderRadius?: number;
      textColor?: string;
      fontSize?: number;
      bold?: boolean;
      italic?: boolean;
      align?: 'left' | 'center' | 'right' | 'justify';
      valign?: 'top' | 'middle' | 'bottom';
      padding?: [number, number, number, number];
      shadow?: string;
      autoFit?: 'none' | 'normal' | 'shape';
    }
  | {
      op: 'add_chart';
      slideIndex?: number; // 1-based; defaults to last slide when omitted
      chartType: 'bar' | 'col' | 'line' | 'pie' | 'doughnut' | 'area';
      title?: string;
      categories: string[];
      series: Array<{
        name: string;
        values: number[];
        color?: string;
        pointColors?: string[];
      }>;
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      showLegend?: boolean;
      legendPos?: 'b' | 't' | 'l' | 'r' | 'tr';
      showDataLabels?: boolean;
      dataLabelFormat?: string;
      valMin?: number;
      valMax?: number;
      catReverseOrder?: boolean;
      bgColor?: string;
      plotBgColor?: string;
      borderColor?: string;
    }
  | {
      op: 'add_table';
      slideIndex?: number; // 1-based; defaults to last slide when omitted
      headers: string[];
      rows: string[][];
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      headerBgColor?: string;
      headerTextColor?: string;
      stripeBgColor?: string;
      borderColor?: string;
      textColor?: string;
      fontSize?: number;
      colWidths?: number[];
    }
  | {
      op: 'add_shape';
      slideIndex?: number; // 1-based; defaults to last slide when omitted
      presetGeom?: string;
      shapeKind?: SlideShapeKind;
      adjustValues?: Record<string, number>;
      content?: string;
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      bgColor?: string;
      bgGradient?: string;
      borderColor?: string;
      borderWidth?: number;
      borderDash?: 'solid' | 'dashed' | 'dotted';
      borderRadius?: number;
      textColor?: string;
      fontSize?: number;
      bold?: boolean;
      align?: 'left' | 'center' | 'right' | 'justify';
      valign?: 'top' | 'middle' | 'bottom';
      rotation?: number;
      opacity?: number;
      shadow?: string;
    }
  | {
      op: 'add_line';
      slideIndex?: number; // 1-based; defaults to last slide when omitted
      presetGeom?: string;
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      color?: string;
      strokeWidth?: number;
      dash?: 'solid' | 'dashed' | 'dotted';
      startArrow?: boolean;
      endArrow?: boolean;
    }
  | {
      op: 'update_element';
      slideIndex: number; // 1-based
      elementId: string;
      content?: string;
      paragraphs?: SlideParagraph[];
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      bgColor?: string;
      bgGradient?: string;
      borderColor?: string;
      textColor?: string;
      fontSize?: number;
      bold?: boolean;
      italic?: boolean;
      align?: 'left' | 'center' | 'right' | 'justify';
      valign?: 'top' | 'middle' | 'bottom';
    }
  | {
      op: 'delete_element';
      slideIndex: number; // 1-based
      elementId: string;
    }
  | { op: 'duplicate_slide'; slideIndex: number }
  | { op: 'delete_slide'; slideIndex: number }
  | {
      op: 'build_cover_slide';
      title: string;
      subtitle?: string;
      presenter?: string;
      date?: string;
      theme?: 'light' | 'dark' | 'executive';
      notes?: string;
    }
  | {
      op: 'build_dashboard_slide';
      title: string;
      subtitle?: string;
      theme?: 'light' | 'dark' | 'executive';
      kpis?: Array<{
        label: string;
        value: string;
        delta?: string;
        tone?: 'blue' | 'green' | 'amber' | 'purple' | 'red';
      }>;
      left?: SlideCompositePanelSpec;
      right?: SlideCompositePanelSpec;
      footer?: string;
      notes?: string;
    }
  | {
      op: 'build_comparison_slide';
      title: string;
      subtitle?: string;
      theme?: 'light' | 'dark' | 'executive';
      columns: Array<{
        title: string;
        badge?: string;
        points: string[];
        highlight?: boolean;
      }>;
      conclusion?: string;
      notes?: string;
    }
  | {
      op: 'build_timeline_slide';
      title: string;
      subtitle?: string;
      theme?: 'light' | 'dark' | 'executive';
      steps: Array<{
        phase: string;
        title: string;
        detail: string;
        metric?: string;
      }>;
      footer?: string;
      notes?: string;
    }
  | {
      op: 'build_two_column_slide';
      title: string;
      subtitle?: string;
      theme?: 'light' | 'dark' | 'executive';
      left: SlideCompositePanelSpec;
      right: SlideCompositePanelSpec;
      footer?: string;
      notes?: string;
    };

export interface PdfToolOperationBase {
  page: number;
  x: number;
  y: number;
  width?: number;
  height?: number;
  text?: string;
  textQuote?: string | { exact: string; prefix?: string; suffix?: string };
  color?: string;
  opacity?: number;
  strokeWidth?: number;
}

export type PdfToolOperation =
  | (PdfToolOperationBase & { op: 'add_note'; text: string })
  | (PdfToolOperationBase & { op: 'add_highlight' })
  | (PdfToolOperationBase & { op: 'add_underline' })
  | (PdfToolOperationBase & { op: 'add_strikeout' })
  | (PdfToolOperationBase & { op: 'add_rect' })
  | (PdfToolOperationBase & { op: 'add_stamp' });

export interface SuiteBatchResult {
  dryRun: boolean;
  operationsApplied: number;
  summaryLines: string[];
  isHighRisk: boolean;
  warnings?: string[];
  layoutIssues?: string[];
}

export interface OfficeOperationBatch {
  sheetOps: SheetToolOperation[];
  wordOps: WordToolOperation[];
  slideOps: SlideToolOperation[];
  pdfOps: PdfToolOperation[];
}

/** Replays an arbitrary Y.Doc mutation inside an isolated clone. */
export function preflightYDocMutation(ydoc: Y.Doc, mutation: (targetDoc: Y.Doc) => void): void {
  const clone = new Y.Doc();
  try {
    const state = Y.encodeStateAsUpdateV2(ydoc);
    if (state.byteLength > 0) Y.applyUpdateV2(clone, state);
    mutation(clone);
  } finally {
    clone.destroy();
  }
}

/**
 * Replays a complete multi-suite CRDT batch inside one isolated Y.Doc.
 * This catches cross-suite ordering failures before the live document is mutated.
 */
export function preflightOfficeOperations(
  ydoc: Y.Doc,
  batch: OfficeOperationBatch,
  pdfAuthor: { authorId: string; authorName: string },
  origin = 'ai-office-preflight',
): void {
  preflightYDocMutation(ydoc, (clone) => {
    if (batch.sheetOps.length > 0) {
      applySheetOperations(clone, batch.sheetOps, { origin });
    }
    if (batch.wordOps.length > 0) {
      executeWordOpsInternal(clone, batch.wordOps, origin);
    }
    if (batch.slideOps.length > 0) {
      applySlideOperations(clone, batch.slideOps, { origin });
    }
    if (batch.pdfOps.length > 0) {
      applyPdfOperations(clone, batch.pdfOps, {
        authorId: pdfAuthor.authorId,
        authorName: pdfAuthor.authorName,
        origin,
      });
    }
  });
}

function stripLeadingMarkdownHashes(raw: string): string {
  return raw.trim().replace(/^#+\s*/, '').trim();
}

const WORD_OP_ALIASES: Record<string, WordToolOperation['op']> = {
  append_markdown: 'append_markdown',
  append: 'append_markdown',
  add_markdown: 'append_markdown',
  prepend_markdown: 'prepend_markdown',
  prepend: 'prepend_markdown',
  insert_after_heading: 'insert_after_heading',
  after_heading: 'insert_after_heading',
  insert_under_heading: 'insert_after_heading',
  replace_all_markdown: 'replace_all_markdown',
  replace_all: 'replace_all_markdown',
  replace_markdown: 'replace_all_markdown',
  overwrite_markdown: 'replace_all_markdown',
  set_markdown: 'replace_all_markdown',
  find_replace: 'find_replace',
  find_and_replace: 'find_replace',
  replace_text: 'find_replace',
  replace: 'find_replace',
  replace_all_text: 'find_replace',
  insert_table: 'insert_table',
  add_table: 'insert_table',
  create_table: 'insert_table',
  insert_callout: 'insert_callout',
  add_callout: 'insert_callout',
  callout: 'insert_callout',
  add_admonition: 'insert_callout',
  insert_list: 'insert_list',
  add_list: 'insert_list',
  create_list: 'insert_list',
  insert_page_break: 'insert_page_break',
  page_break: 'insert_page_break',
  add_page_break: 'insert_page_break',
  insert_heading: 'insert_heading',
  add_heading: 'insert_heading',
  insert_paragraph: 'insert_paragraph',
  add_paragraph: 'insert_paragraph',
  add_text: 'insert_paragraph',
  insert_text: 'insert_paragraph',
  append_text: 'insert_paragraph',
  replace_section: 'replace_section',
  update_section: 'replace_section',
  rewrite_section: 'replace_section',
  generate_toc: 'generate_toc',
  insert_toc: 'generate_toc',
  add_toc: 'generate_toc',
  toc: 'generate_toc',
  cleanup_empty_lines: 'cleanup_empty_lines',
  clean_empty_lines: 'cleanup_empty_lines',
  remove_empty_lines: 'cleanup_empty_lines',
};

/**
 * Normalizes weak-model Word operation aliases and field aliases into canonical WordToolOperation shapes.
 */
export function normalizeWordOperation(raw: unknown): WordToolOperation {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    throw new Error('Word 操作项必须是 JSON 对象，且包含 "op" 字段');
  }
  const obj = raw as Record<string, unknown>;
  const rawOpName = String(obj.op ?? obj.action ?? obj.type ?? '').trim();
  if (!rawOpName) throw new Error('Word 操作缺少必需字段 "op"');
  const rawLower = rawOpName.toLowerCase();

  const str = (...keys: string[]): string | undefined => {
    for (const k of keys) {
      const v = obj[k];
      if (typeof v === 'string' && v.trim()) return v.trim();
    }
    return undefined;
  };
  const strAllowEmpty = (...keys: string[]): string | undefined => {
    for (const k of keys) {
      const v = obj[k];
      if (typeof v === 'string') return v;
    }
    return undefined;
  };

  const headingAliasRaw = str('headingMatch', 'heading', 'section', 'targetHeading', 'afterHeading');
  const headingClean = headingAliasRaw ? stripLeadingMarkdownHashes(headingAliasRaw) : undefined;
  const markdownAlias = str('markdown', 'content', 'text', 'body');

  let op: WordToolOperation['op'] | string;
  if (rawLower === 'write_markdown' || rawLower === 'insert_markdown') {
    const mode = String(obj.mode ?? '').trim().toLowerCase();
    if (mode === 'replace_all') op = 'replace_all_markdown';
    else if (mode === 'prepend') op = 'prepend_markdown';
    else if (headingClean) op = 'insert_after_heading';
    else op = 'append_markdown';
  } else {
    op = WORD_OP_ALIASES[rawLower] ?? rawOpName;
  }

  switch (op) {
    case 'append_markdown':
    case 'prepend_markdown':
    case 'replace_all_markdown': {
      if (!markdownAlias) {
        throw new Error(`${op} 缺少非空内容字段 "markdown"`);
      }
      return { op, markdown: markdownAlias };
    }
    case 'insert_after_heading': {
      if (!headingClean) {
        throw new Error('insert_after_heading 缺少目标标题 "headingMatch"');
      }
      if (!markdownAlias) {
        throw new Error('insert_after_heading 缺少非空内容 "markdown"');
      }
      return { op: 'insert_after_heading', headingMatch: headingClean, markdown: markdownAlias };
    }
    case 'replace_section': {
      if (!headingClean) {
        throw new Error('replace_section 缺少目标章节标题 "headingMatch"');
      }
      if (!markdownAlias) {
        throw new Error('replace_section 缺少替换内容 "markdown"');
      }
      return {
        op: 'replace_section',
        headingMatch: headingClean,
        markdown: markdownAlias,
        ...(obj.keepHeading !== undefined ? { keepHeading: Boolean(obj.keepHeading) } : {}),
      };
    }
    case 'find_replace': {
      const find = strAllowEmpty('find', 'search', 'oldText', 'target', 'from');
      const replace = strAllowEmpty('replace', 'newText', 'replacement', 'with', 'to');
      if (!find) {
        throw new Error('find_replace 缺少查找文本 "find"');
      }
      if (replace === undefined) {
        throw new Error('find_replace 必须提供替换文本 "replace"，删除时请显式传入空字符串');
      }
      if (/[\uD800-\uDFFF]/u.test(find) || /[\uD800-\uDFFF]/u.test(replace)) {
        throw new Error('find_replace 文本中存在不完整的 Unicode 字符');
      }
      const replaceAll = rawLower === 'replace_all_text' ? true : obj.replaceAll;
      if (replaceAll !== undefined && typeof replaceAll !== 'boolean' &&
          replaceAll !== 'true' && replaceAll !== 'false') {
        throw new Error('find_replace 的 replaceAll 必须为布尔值');
      }
      return {
        op: 'find_replace',
        find,
        replace,
        ...(replaceAll !== undefined ? { replaceAll: replaceAll === true || replaceAll === 'true' } : {}),
      };
    }
    case 'insert_table': {
      const rawHeaders = obj.headers ?? obj.columns;
      const headers = Array.isArray(rawHeaders) ? rawHeaders.map((h) => String(h ?? '')) : [];
      const rawRows = obj.rows ?? obj.data;
      const rows: string[][] = Array.isArray(rawRows)
        ? rawRows
            .map((row) => {
              if (Array.isArray(row)) return row.map((v) => String(v ?? ''));
              if (row && typeof row === 'object' && headers.length > 0) {
                const rec = row as Record<string, unknown>;
                return headers.map((h) => String(rec[h] ?? ''));
              }
              return null;
            })
            .filter((r): r is string[] => r !== null)
        : [];
      if (headers.length === 0 && rows.length === 0) {
        throw new Error('insert_table 需要非空 headers 或 rows');
      }
      const headerBgColor = str('headerBgColor', 'headerBg');
      const stripeBgColor = str('stripeBgColor', 'stripeBg');
      const colWidths = Array.isArray(obj.colWidths)
        ? obj.colWidths.map((n) => Math.max(40, Number(n) || 120))
        : undefined;
      return {
        op: 'insert_table',
        headers,
        rows,
        ...(headingClean ? { afterHeading: headingClean } : {}),
        ...(headerBgColor ? { headerBgColor } : {}),
        ...(stripeBgColor ? { stripeBgColor } : {}),
        ...(colWidths && colWidths.length > 0 ? { colWidths } : {}),
      };
    }
    case 'insert_callout': {
      const tone = normalizeCalloutTone(obj.tone ?? obj.variant ?? obj.level ?? 'info');
      const title = str('title');
      const text = str('text');
      const markdown = str('markdown', 'content', 'body');
      if (!title && !text && !markdown) {
        throw new Error('insert_callout 需要提供 "text"、"markdown" 或 "title"');
      }
      return {
        op: 'insert_callout',
        tone,
        ...(title ? { title } : {}),
        ...(text ? { text } : {}),
        ...(markdown ? { markdown } : {}),
        ...(headingClean ? { afterHeading: headingClean } : {}),
      };
    }
    case 'insert_list': {
      const rawStyle = String(obj.style ?? obj.listType ?? obj.kind ?? 'bullet').trim().toLowerCase();
      const style: 'bullet' | 'ordered' | 'task' =
        rawStyle === 'ordered' || rawStyle === 'numbered' || rawStyle === 'ol'
          ? 'ordered'
          : rawStyle === 'task' || rawStyle === 'todo' || rawStyle === 'checklist' || rawStyle === 'checkbox'
            ? 'task'
            : 'bullet';
      const rawItems = obj.items ?? obj.list ?? obj.entries;
      if (!Array.isArray(rawItems) || rawItems.length === 0) {
        throw new Error('insert_list 需要非空数组 "items"');
      }
      const items: Array<string | { text: string; checked?: boolean }> = [];
      for (const it of rawItems) {
        if (typeof it === 'string' && it.trim()) {
          items.push(it.trim());
        } else if (it && typeof it === 'object' && !Array.isArray(it)) {
          const rec = it as Record<string, unknown>;
          const t = String(rec.text ?? rec.label ?? rec.content ?? rec.title ?? '').trim();
          if (t) {
            items.push({
              text: t,
              ...(rec.checked !== undefined || rec.done !== undefined
                ? { checked: Boolean(rec.checked ?? rec.done) }
                : {}),
            });
          }
        }
      }
      if (items.length === 0) {
        throw new Error('insert_list 的 items 至少需要包含一条非空内容');
      }
      return {
        op: 'insert_list',
        style,
        items,
        ...(headingClean ? { afterHeading: headingClean } : {}),
      };
    }
    case 'insert_page_break':
      return {
        op: 'insert_page_break',
        ...(headingClean ? { afterHeading: headingClean } : {}),
      };
    case 'insert_heading': {
      const rawText = str('text', 'title', 'content', 'markdown', 'heading');
      if (!rawText) throw new Error('insert_heading 缺少标题文本 "text"');
      const hashMatch = rawText.match(/^(#{1,6})\s+(.+)$/);
      const explicitLevel =
        typeof obj.level === 'number' && Number.isFinite(obj.level)
          ? obj.level
          : typeof obj.level === 'string' && Number.isFinite(Number(obj.level))
            ? Number(obj.level)
            : undefined;
      const level = Math.max(1, Math.min(6, Math.round(explicitLevel ?? (hashMatch ? hashMatch[1].length : 2))));
      const text = hashMatch ? hashMatch[2].trim() : stripLeadingMarkdownHashes(rawText);
      const afterRaw = str('afterHeading', 'headingMatch', 'section', 'targetHeading');
      const afterHeading = afterRaw ? stripLeadingMarkdownHashes(afterRaw) : undefined;
      return {
        op: 'insert_heading',
        level,
        text,
        ...(afterHeading ? { afterHeading } : {}),
      };
    }
    case 'insert_paragraph': {
      const text = str('text');
      const markdown = str('markdown', 'content', 'body');
      if (!text && !markdown) {
        throw new Error('insert_paragraph 缺少段落内容 "text" 或 "markdown"');
      }
      const rawAlign = String(obj.align ?? obj.textAlign ?? '').trim().toLowerCase();
      const align =
        rawAlign === 'left' || rawAlign === 'center' || rawAlign === 'right' || rawAlign === 'justify'
          ? rawAlign
          : undefined;
      return {
        op: 'insert_paragraph',
        ...(text ? { text } : {}),
        ...(markdown ? { markdown } : {}),
        ...(align ? { align } : {}),
        ...(headingClean ? { afterHeading: headingClean } : {}),
      };
    }
    case 'generate_toc':
      return { op: 'generate_toc' };
    case 'cleanup_empty_lines':
      return { op: 'cleanup_empty_lines' };
    default:
      throw new Error(`不支持的 Word 操作 op="${rawOpName}"`);
  }
}

function buildProseMirrorTableNode(
  headers: string[],
  rows: string[][],
  opts?: { headerBgColor?: string; stripeBgColor?: string; colWidths?: number[] },
): Y.XmlElement {
  const table = new Y.XmlElement('table');
  const allRows: Array<{ cells: string[]; isHeader: boolean; bodyIdx: number }> = [];
  if (headers.length > 0) allRows.push({ cells: headers, isHeader: true, bodyIdx: -1 });
  let bodyIdx = 0;
  for (const r of rows) {
    if (Array.isArray(r)) {
      allRows.push({ cells: r.map((v) => String(v ?? '')), isHeader: false, bodyIdx });
      bodyIdx++;
    }
  }
  const colCount = Math.max(1, ...allRows.map((r) => r.cells.length));
  const headerBg = normalizeHexColor(opts?.headerBgColor);
  const stripeBg = normalizeHexColor(opts?.stripeBgColor);
  const rowNodes = allRows.map(({ cells, isHeader, bodyIdx: bIdx }) => {
    const tr = new Y.XmlElement('tableRow');
    const cellNodes: Y.XmlElement[] = [];
    for (let c = 0; c < colCount; c++) {
      const cellEl = new Y.XmlElement(isHeader ? 'tableHeader' : 'tableCell');
      if (isHeader && headerBg) {
        cellEl.setAttribute('backgroundColor', headerBg);
      } else if (!isHeader && stripeBg && bIdx % 2 === 1) {
        cellEl.setAttribute('backgroundColor', stripeBg);
      }
      const cw = opts?.colWidths?.[c];
      if (typeof cw === 'number' && Number.isFinite(cw) && cw > 0) {
        cellEl.setAttribute('colwidth', [Math.round(cw)] as unknown as string);
      }
      const p = new Y.XmlElement('paragraph');
      const xt = new Y.XmlText();
      appendInlineMarkdownToXmlText(xt, String(cells[c] ?? ''));
      p.insert(0, [xt]);
      cellEl.insert(0, [p]);
      cellNodes.push(cellEl);
    }
    tr.insert(0, cellNodes);
    return tr;
  });
  table.insert(0, rowNodes);
  return table;
}

function listFragmentHeadings(frag: Y.XmlFragment): Array<{ index: number; level: number; text: string }> {
  const out: Array<{ index: number; level: number; text: string }> = [];
  for (let i = 0; i < frag.length; i++) {
    const node = frag.get(i);
    if (node instanceof Y.XmlElement && node.nodeName === 'heading') {
      const collected = readWordBlockText(node);
      if (collected.trim()) {
        out.push({
          index: i,
          level: Number(node.getAttribute('level') ?? 1) || 1,
          text: collected.trim(),
        });
      }
    }
  }
  return out;
}

function findMatchingHeading(
  frag: Y.XmlFragment,
  headingMatch: string,
): { match?: { index: number; level: number; text: string }; available: string[] } {
  const headings = listFragmentHeadings(frag);
  const needle = stripLeadingMarkdownHashes(headingMatch).toLowerCase();
  const exact = headings.find((h) => h.text.toLowerCase() === needle);
  const partial = exact ?? headings.find((h) => h.text.toLowerCase().includes(needle));
  return {
    match: partial,
    available: headings.map((h) => h.text),
  };
}

interface WordRun {
  node: Y.XmlText;
  offset: number;
  start: number;
  end: number;
  attributes?: Record<string, unknown>;
}

// Offsets inside Y.Text and string.indexOf both count UTF-16 code units.
// Only adjacent text in one container is searchable as a unit. Inline images,
// hard breaks and embedded objects must not silently disappear between runs.
function* wordTextGroups(container: Y.XmlFragment): Generator<{ text: string; runs: WordRun[] }> {
  let text = '';
  let runs: WordRun[] = [];
  for (const node of container.toArray()) {
    if (!(node instanceof Y.XmlText)) {
      if (runs.length) yield { text, runs };
      text = '';
      runs = [];
      if (node instanceof Y.XmlElement) yield* wordTextGroups(node);
      continue;
    }
    let offset = 0;
    const delta: WordTextDelta[] = node.toDelta();
    for (const { insert, attributes } of delta) {
      if (typeof insert !== 'string') {
        if (runs.length) yield { text, runs };
        text = '';
        runs = [];
        offset++; // A Y.Text embed occupies exactly one index.
      } else if (insert.length) {
        runs.push({ node, offset, start: text.length, end: text.length + insert.length, attributes });
        text += insert;
        offset += insert.length;
      }
    }
  }
  if (runs.length) yield { text, runs };
}

type WordTextEdit =
  | { retain: number }
  | { delete: number }
  | { insert: string; attributes: Record<string, unknown> };

function replaceWordText(frag: Y.XmlFragment, needle: string, replacement: string, replaceAll: boolean): number {
  // Search original text in document order before writing. Each node gets a
  // single delta, so changing lengths or matching the replacement cannot shift
  // later hits. The replacement inherits the first matched character's marks.
  const edits = new Map<Y.XmlText, { cursor: number; delta: WordTextEdit[] }>();
  let count = 0;
  for (const { text, runs } of wordTextGroups(frag)) {
    let runIndex = 0;
    let start = text.indexOf(needle);
    while (start !== -1) {
      const end = start + needle.length;
      count++;
      if (needle !== replacement) {
        while (runs[runIndex].end <= start) runIndex++;
        for (let i = runIndex; i < runs.length && runs[i].start < end; i++) {
          const run = runs[i];
          const from = Math.max(run.start, start);
          const offset = run.offset + from - run.start;
          const length = Math.min(run.end, end) - from;
          let edit = edits.get(run.node);
          if (!edit) {
            edit = { cursor: 0, delta: [] };
            edits.set(run.node, edit);
          }
          if (offset > edit.cursor) edit.delta.push({ retain: offset - edit.cursor });
          if (from === start && replacement) {
            edit.delta.push({ insert: replacement, attributes: { ...run.attributes } });
          }
          edit.delta.push({ delete: length });
          edit.cursor = offset + length;
        }
      }
      if (!replaceAll) break;
      start = text.indexOf(needle, end);
    }
    if (!replaceAll && count) break;
  }
  for (const [node, { delta }] of edits) node.applyDelta(delta);
  return count;
}

function insertNodesAtOptionalHeading(
  frag: Y.XmlFragment,
  nodes: Y.XmlElement[],
  afterHeading: string | undefined,
  warnings: string[],
): { matchedHeading?: string } {
  if (!afterHeading?.trim()) {
    frag.insert(frag.length, nodes);
    return {};
  }
  const { match, available } = findMatchingHeading(frag, afterHeading);
  if (match) {
    frag.insert(match.index + 1, nodes);
    return { matchedHeading: match.text };
  }
  frag.insert(frag.length, nodes);
  const availHint = available.length > 0 ? `当前可用标题：${available.join('、')}` : '当前文档暂无标题';
  warnings.push(`未找到匹配标题「${afterHeading}」（${availHint}），已自动追加到文档末尾。`);
  return {};
}

function executeWordOpsInternal(
  ydoc: Y.Doc,
  rawOperations: WordToolOperation[],
  origin: string,
): Omit<SuiteBatchResult, 'dryRun'> {
  if (!Array.isArray(rawOperations) || rawOperations.length === 0) {
    throw new Error('wordOperations 必须为非空数组');
  }
  const operations = rawOperations.map((item) => normalizeWordOperation(item));
  const summaryLines: string[] = [];
  const warnings: string[] = [];
  let isHighRisk = false;

  ydoc.transact(() => {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    for (const op of operations) {
      switch (op.op) {
        case 'append_markdown': {
          const res = applyWordMarkdownEdit(ydoc, { mode: 'append', markdown: String(op.markdown ?? ''), origin });
          summaryLines.push(`在文档末尾追加 ${res.blocksInserted} 个内容块`);
          break;
        }
        case 'prepend_markdown': {
          const res = applyWordMarkdownEdit(ydoc, { mode: 'prepend', markdown: String(op.markdown ?? ''), origin });
          summaryLines.push(`在文档开头插入 ${res.blocksInserted} 个内容块`);
          break;
        }
        case 'insert_after_heading': {
          const nodes = buildProseMirrorNodesFromMarkdown(String(op.markdown ?? ''));
          if (nodes.length === 0) throw new Error('Markdown content produced no document blocks');
          const { matchedHeading } = insertNodesAtOptionalHeading(frag, nodes, op.headingMatch, warnings);
          summaryLines.push(
            matchedHeading
              ? `在章节「${matchedHeading}」后插入 ${nodes.length} 个内容块`
              : `未匹配标题「${op.headingMatch}」，已在文档末尾追加 ${nodes.length} 个内容块`,
          );
          break;
        }
        case 'replace_section': {
          const { match, available } = findMatchingHeading(frag, op.headingMatch);
          if (!match) {
            const availHint =
              available.length > 0 ? `当前可用标题：${available.join('、')}` : '当前文档暂无标题';
            throw new Error(`未找到匹配章节标题「${op.headingMatch}」（${availHint}）`);
          }
          const nodes = buildProseMirrorNodesFromMarkdown(String(op.markdown ?? ''));
          if (nodes.length === 0) {
            throw new Error('replace_section 的 markdown 未生成任何有效内容块');
          }
          let endIdx = frag.length;
          for (let i = match.index + 1; i < frag.length; i++) {
            const node = frag.get(i);
            if (node instanceof Y.XmlElement && node.nodeName === 'heading') {
              const lvl = Number(node.getAttribute('level') ?? 1) || 1;
              if (lvl <= match.level) {
                endIdx = i;
                break;
              }
            }
          }
          const firstIsSameOrHigherHeading =
            nodes[0]?.nodeName === 'heading' && (Number(nodes[0].getAttribute('level') ?? 1) || 1) <= match.level;
          const keepHeading =
            op.keepHeading !== undefined ? op.keepHeading : !firstIsSameOrHigherHeading;
          const deleteStart = keepHeading ? match.index + 1 : match.index;
          const deleteCount = Math.max(0, endIdx - deleteStart);
          if (deleteCount > 0) frag.delete(deleteStart, deleteCount);
          frag.insert(deleteStart, nodes);
          if (deleteCount >= 5) isHighRisk = true;
          summaryLines.push(
            `重写章节「${match.text}」（删除 ${deleteCount} 块，写入 ${nodes.length} 块）`,
          );
          break;
        }
        case 'replace_all_markdown': {
          const res = applyWordMarkdownEdit(ydoc, { mode: 'replace_all', markdown: String(op.markdown ?? ''), origin });
          isHighRisk = true;
          summaryLines.push(`重写全文并写入 ${res.blocksInserted} 个内容块`);
          break;
        }
        case 'find_replace': {
          const { find: needle, replace: replacement } = op;
          const count = replaceWordText(frag, needle, replacement, op.replaceAll !== false);
          if (count === 0) {
            throw new Error(`未在当前 Word 文档中找到文本「${needle}」`);
          }
          summaryLines.push(`替换「${needle}」→「${replacement}」（共 ${count} 处）`);
          break;
        }
        case 'insert_table': {
          const headers = Array.isArray(op.headers) ? op.headers.map(String) : [];
          const rows = Array.isArray(op.rows) ? op.rows : [];
          if (headers.length === 0 && rows.length === 0) {
            throw new Error('insert_table 需要非空 headers 或 rows');
          }
          const tbl = buildProseMirrorTableNode(headers, rows, {
            headerBgColor: op.headerBgColor,
            stripeBgColor: op.stripeBgColor,
            colWidths: op.colWidths,
          });
          insertNodesAtOptionalHeading(frag, [tbl], op.afterHeading, warnings);
          summaryLines.push(`插入 ${rows.length + (headers.length > 0 ? 1 : 0)} 行原生 Word 表格`);
          break;
        }
        case 'insert_callout': {
          const tone = normalizeCalloutTone(op.tone);
          const callout = new Y.XmlElement('callout');
          callout.setAttribute('tone', tone);
          const children: Y.XmlElement[] = [];
          if (op.title?.trim()) {
            const p = new Y.XmlElement('paragraph');
            const xt = new Y.XmlText();
            appendInlineMarkdownToXmlText(xt, `**${op.title.trim()}**`);
            p.insert(0, [xt]);
            children.push(p);
          }
          if (op.markdown?.trim()) {
            children.push(...buildProseMirrorNodesFromMarkdown(op.markdown));
          } else if (op.text?.trim()) {
            for (const line of op.text.replace(/\r\n/g, '\n').split('\n')) {
              if (!line.trim()) continue;
              const p = new Y.XmlElement('paragraph');
              const xt = new Y.XmlText();
              appendInlineMarkdownToXmlText(xt, line.trim());
              p.insert(0, [xt]);
              children.push(p);
            }
          }
          if (children.length === 0) children.push(new Y.XmlElement('paragraph'));
          callout.insert(0, children);
          insertNodesAtOptionalHeading(frag, [callout], op.afterHeading, warnings);
          summaryLines.push(`插入 ${tone} 高亮提示块（Callout）`);
          break;
        }
        case 'insert_list': {
          const style = op.style ?? 'bullet';
          const listNodeName =
            style === 'ordered' ? 'orderedList' : style === 'task' ? 'taskList' : 'bulletList';
          const itemNodeName = style === 'task' ? 'taskItem' : 'listItem';
          const list = new Y.XmlElement(listNodeName);
          const itemEls = op.items.map((item) => {
            const text = typeof item === 'string' ? item : item.text;
            const checked = typeof item === 'string' ? false : Boolean(item.checked);
            const li = new Y.XmlElement(itemNodeName);
            if (style === 'task') {
              li.setAttribute('checked', checked as unknown as string);
            }
            const p = new Y.XmlElement('paragraph');
            const xt = new Y.XmlText();
            appendInlineMarkdownToXmlText(xt, text);
            p.insert(0, [xt]);
            li.insert(0, [p]);
            return li;
          });
          list.insert(0, itemEls);
          insertNodesAtOptionalHeading(frag, [list], op.afterHeading, warnings);
          summaryLines.push(
            `插入 ${itemEls.length} 项${style === 'ordered' ? '有序列表' : style === 'task' ? '任务清单' : '无序列表'}`,
          );
          break;
        }
        case 'insert_page_break': {
          const pb = new Y.XmlElement('pageBreak');
          insertNodesAtOptionalHeading(frag, [pb], op.afterHeading, warnings);
          summaryLines.push('插入分页符');
          break;
        }
        case 'insert_heading': {
          const level = Math.max(1, Math.min(6, Math.round(op.level ?? 2)));
          const el = new Y.XmlElement('heading');
          el.setAttribute('level', level as unknown as string);
          const xt = new Y.XmlText();
          appendInlineMarkdownToXmlText(xt, op.text.trim());
          el.insert(0, [xt]);
          insertNodesAtOptionalHeading(frag, [el], op.afterHeading, warnings);
          summaryLines.push(`插入 H${level} 标题「${op.text.trim()}」`);
          break;
        }
        case 'insert_paragraph': {
          const blocks: Y.XmlElement[] = [];
          if (op.markdown?.trim()) {
            blocks.push(...buildProseMirrorNodesFromMarkdown(op.markdown));
            if (op.align) {
              for (const b of blocks) {
                if (b.nodeName === 'paragraph' || b.nodeName === 'heading') {
                  b.setAttribute('textAlign', op.align);
                }
              }
            }
          } else if (op.text?.trim()) {
            const p = new Y.XmlElement('paragraph');
            if (op.align) p.setAttribute('textAlign', op.align);
            const xt = new Y.XmlText();
            appendInlineMarkdownToXmlText(xt, op.text.trim());
            p.insert(0, [xt]);
            blocks.push(p);
          }
          if (blocks.length === 0) throw new Error('insert_paragraph 未生成任何有效段落');
          insertNodesAtOptionalHeading(frag, blocks, op.afterHeading, warnings);
          summaryLines.push(`插入 ${blocks.length} 个正文段落`);
          break;
        }
        case 'generate_toc': {
          const headings = listFragmentHeadings(frag);
          if (headings.length === 0) throw new Error('文档中暂无标题，无法生成目录');
          const tocHeading = new Y.XmlElement('heading');
          tocHeading.setAttribute('level', 2 as unknown as string);
          tocHeading.insert(0, [new Y.XmlText('目录导航')]);
          const list = new Y.XmlElement('bulletList');
          list.insert(
            0,
            headings.map((h) => {
              const li = new Y.XmlElement('listItem');
              const p = new Y.XmlElement('paragraph');
              p.insert(0, [new Y.XmlText(`${h.level > 1 ? '　'.repeat(h.level - 1) : ''}${h.text}`)]);
              li.insert(0, [p]);
              return li;
            }),
          );
          frag.insert(0, [tocHeading, list, new Y.XmlElement('horizontalRule')]);
          summaryLines.push(`在文档顶部生成 ${headings.length} 条章节目录`);
          break;
        }
        case 'cleanup_empty_lines': {
          const removable: number[] = [];
          let consecutive = 0;
          for (let i = 0; i < frag.length; i++) {
            const node = frag.get(i);
            if (node instanceof Y.XmlElement && node.nodeName === 'paragraph') {
              // An inline image or break is content even when no text is present.
              if (node.toArray().every((ch) => ch instanceof Y.XmlText && !readWordXmlText(ch).trim())) {
                consecutive++;
                if (consecutive > 1) removable.push(i);
              } else {
                consecutive = 0;
              }
            } else {
              consecutive = 0;
            }
          }
          for (let i = removable.length - 1; i >= 0; i--) {
            frag.delete(removable[i], 1);
          }
          summaryLines.push(`清理 ${removable.length} 处多余连续空行`);
          break;
        }
        default:
          throw new Error(`不支持的 Word 操作 op="${String((op as Record<string, unknown>).op)}"`);
      }
    }
  }, origin);

  return {
    operationsApplied: operations.length,
    summaryLines,
    isHighRisk,
    ...(warnings.length > 0 ? { warnings } : {}),
  };
}

export function applyWordOperations(
  ydoc: Y.Doc,
  operations: WordToolOperation[],
  opts?: { dryRun?: boolean; origin?: string },
): SuiteBatchResult {
  const dryRun = Boolean(opts?.dryRun);
  const origin = opts?.origin ?? 'ai-agent';
  // A Yjs transaction groups updates for undo but does not roll back on an
  // exception. Validate dependent operations together before the first write.
  if (dryRun || (Array.isArray(operations) && operations.length > 1)) {
    const clone = new Y.Doc();
    try {
      const st = Y.encodeStateAsUpdateV2(ydoc);
      if (st.byteLength > 0) Y.applyUpdateV2(clone, st);
      const preview = executeWordOpsInternal(clone, operations, origin);
      if (dryRun) return { dryRun: true, ...preview };
    } finally {
      clone.destroy();
    }
  }
  return { dryRun: false, ...executeWordOpsInternal(ydoc, operations, origin) };
}

const SLIDE_CHART_PALETTE = ['#2563EB', '#059669', '#EA580C', '#7C3AED', '#0891B2', '#D97706', '#DC2626'];

function normalizeChartTypeAlias(raw: unknown): SlideChartData['chartType'] {
  const s = String(raw ?? 'col').trim().toLowerCase();
  if (
    s === 'column' ||
    s === 'col' ||
    s === 'stacked_column' ||
    s === 'combo' ||
    s === '柱状图' ||
    s === '柱形图' ||
    s === '簇状柱形图' ||
    s === '堆叠柱状图'
  ) {
    return 'col';
  }
  if (s === 'bar' || s === 'horizontal_bar' || s === 'hbar' || s === '条形图' || s === '横向柱状图') {
    return 'bar';
  }
  if (s === 'line' || s === '折线图' || s === '趋势图' || s === '曲线图') return 'line';
  if (s === 'area' || s === '面积图' || s === '堆叠面积图') return 'area';
  if (s === 'pie' || s === '饼图' || s === '占比图') return 'pie';
  if (s === 'doughnut' || s === 'donut' || s === 'ring' || s === '环形图' || s === '圆环图') {
    return 'doughnut';
  }
  return 'col';
}

function parseSlideNumericValue(v: unknown): number | undefined {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v !== 'string') return undefined;
  let cleaned = '';
  for (let i = 0; i < v.length; i++) {
    const code = v.charCodeAt(i);
    if (
      (code >= 0xff10 && code <= 0xff19) ||
      code === 0xff0b ||
      code === 0xff0d ||
      code === 0xff0e ||
      code === 0xff0c ||
      code === 0xff05
    ) {
      cleaned += String.fromCharCode(code - 0xfee0);
    } else {
      cleaned += v[i];
    }
  }
  cleaned = cleaned
    .trim()
    .replace(/^(?:USD|CNY|RMB|HKD|EUR|GBP|JPY)\s*/i, '')
    .replace(/^[¥￥$€£]\s*/, '')
    .replace(/,/g, '')
    .replace(/%$/, '')
    .trim();
  if (!cleaned) return undefined;
  const direct = Number(cleaned);
  if (Number.isFinite(direct)) return direct;
  const m = cleaned.match(/^([+-]?\d+(?:\.\d+)?)/);
  if (m) {
    const parsed = Number(m[1]);
    if (Number.isFinite(parsed)) return parsed;
  }
  return undefined;
}

function asFiniteOpt(v: unknown): number | undefined {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'string' && v.trim() !== '') {
    const n = Number(v);
    if (Number.isFinite(n)) return n;
  }
  return undefined;
}

const SLIDE_OP_ALIASES: Record<string, SlideToolOperation['op']> = {
  add_slide: 'add_slide',
  create_slide: 'add_slide',
  new_slide: 'add_slide',
  insert_slide: 'add_slide',
  update_slide: 'update_slide',
  edit_slide: 'update_slide',
  update_notes: 'update_slide',
  set_notes: 'update_slide',
  add_element: 'add_element',
  insert_element: 'add_element',
  add_text: 'add_element',
  insert_text: 'add_element',
  add_card: 'add_element',
  add_kpi: 'add_element',
  add_title: 'add_element',
  add_chart: 'add_chart',
  insert_chart: 'add_chart',
  create_chart: 'add_chart',
  add_table: 'add_table',
  insert_table: 'add_table',
  create_table: 'add_table',
  add_shape: 'add_shape',
  insert_shape: 'add_shape',
  create_shape: 'add_shape',
  add_line: 'add_line',
  insert_line: 'add_line',
  add_divider: 'add_line',
  add_arrow: 'add_line',
  update_element: 'update_element',
  edit_element: 'update_element',
  move_element: 'update_element',
  modify_element: 'update_element',
  delete_element: 'delete_element',
  remove_element: 'delete_element',
  duplicate_slide: 'duplicate_slide',
  delete_slide: 'delete_slide',
  build_cover_slide: 'build_cover_slide',
  cover_slide: 'build_cover_slide',
  build_dashboard_slide: 'build_dashboard_slide',
  dashboard_slide: 'build_dashboard_slide',
  build_comparison_slide: 'build_comparison_slide',
  comparison_slide: 'build_comparison_slide',
  build_timeline_slide: 'build_timeline_slide',
  timeline_slide: 'build_timeline_slide',
  build_two_column_slide: 'build_two_column_slide',
  two_column_slide: 'build_two_column_slide',
};

function normalizeSlideTheme(raw: unknown): 'light' | 'dark' | 'executive' | undefined {
  const s = String(raw ?? '').trim().toLowerCase();
  if (s === 'light' || s === 'dark' || s === 'executive') return s;
  return undefined;
}

function normalizeCompositePanelSpec(raw: unknown): SlideCompositePanelSpec | undefined {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined;
  const p = raw as Record<string, unknown>;
  const rawSeries = Array.isArray(p.series) ? p.series : [];
  const series = rawSeries
    .filter((s): s is Record<string, unknown> => Boolean(s && typeof s === 'object'))
    .map((s, idx) => ({
      name: String(s.name ?? `系列 ${idx + 1}`),
      values: (Array.isArray(s.values) ? s.values : Array.isArray(s.data) ? s.data : []).map((v) => {
        const parsed = parseSlideNumericValue(v);
        return parsed !== undefined ? parsed : 0;
      }),
      ...(typeof s.color === 'string' && normalizeHexColor(s.color) ? { color: normalizeHexColor(s.color) } : {}),
    }));
  const rawCats = Array.isArray(p.categories) ? p.categories : Array.isArray(p.labels) ? p.labels : [];
  const categories = rawCats.map((c) => String(c));
  const headers = Array.isArray(p.headers)
    ? p.headers.map((h) => String(h ?? ''))
    : Array.isArray(p.columns)
      ? p.columns.map((h) => String(h ?? ''))
      : [];
  const rawRows = Array.isArray(p.rows) ? p.rows : Array.isArray(p.data) ? p.data : [];
  const rows = rawRows
    .filter((row): row is unknown[] => Array.isArray(row))
    .map((row) => row.map((cell) => String(cell ?? '')));
  const rawItems = Array.isArray(p.items)
    ? p.items
    : Array.isArray(p.points)
      ? p.points
      : Array.isArray(p.bullets)
        ? p.bullets
        : [];
  const items = rawItems.map((it) => String(it ?? '').trim()).filter(Boolean);

  const rawKind = String(p.kind ?? '').trim().toLowerCase();
  const kind: SlideCompositePanelSpec['kind'] =
    rawKind === 'chart' || rawKind === 'table' || rawKind === 'cards' || rawKind === 'bullets'
      ? rawKind
      : series.length > 0
        ? 'chart'
        : headers.length > 0 || rows.length > 0
          ? 'table'
          : 'bullets';

  return {
    kind,
    ...(typeof p.title === 'string' && p.title.trim() ? { title: p.title.trim() } : {}),
    ...(p.chartType !== undefined || p.type !== undefined
      ? { chartType: normalizeChartTypeAlias(p.chartType ?? p.type) }
      : {}),
    ...(categories.length > 0 ? { categories } : {}),
    ...(series.length > 0 ? { series } : {}),
    ...(headers.length > 0 ? { headers } : {}),
    ...(rows.length > 0 ? { rows } : {}),
    ...(items.length > 0 ? { items } : {}),
  };
}

/**
 * Tolerantly normalizes LLM-generated SlideToolOperation payloads (handling common aliases
 * like width/height, column->col, donut->doughnut, Chinese chart types, formatted numeric strings,
 * labels->categories, text->content, and op aliases).
 */
export function normalizeSlideOperation(raw: unknown): SlideToolOperation {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    throw new Error('PPT 操作项必须为 JSON 对象');
  }
  const obj = raw as Record<string, unknown>;
  const rawOpName = String(obj.op ?? obj.action ?? '').trim();
  const rawLower = rawOpName.toLowerCase();
  const op = SLIDE_OP_ALIASES[rawLower] ?? rawOpName;
  const w = asFiniteOpt(obj.w ?? obj.width);
  const h = asFiniteOpt(obj.h ?? obj.height);
  const x = asFiniteOpt(obj.x ?? obj.left);
  const y = asFiniteOpt(obj.y ?? obj.top);
  const slideIndex = asFiniteOpt(obj.slideIndex ?? obj.page ?? obj.slide);

  switch (op) {
    case 'add_slide':
      return {
        op: 'add_slide',
        ...(typeof obj.title === 'string' ? { title: obj.title } : {}),
        ...(typeof obj.subtitle === 'string' ? { subtitle: obj.subtitle } : {}),
        ...(typeof (obj.bodyText ?? obj.body) === 'string'
          ? { bodyText: String(obj.bodyText ?? obj.body) }
          : {}),
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
        ...(typeof (obj.background ?? obj.bgColor) === 'string'
          ? { background: normalizeHexColor(String(obj.background ?? obj.bgColor)) ?? String(obj.background ?? obj.bgColor) }
          : {}),
        ...(typeof obj.backgroundGradient === 'string' ? { backgroundGradient: obj.backgroundGradient } : {}),
        ...(obj.layout === 'blank' || obj.layout === 'title_only' || obj.layout === 'title_body'
          ? { layout: obj.layout }
          : {}),
      };
    case 'update_slide':
      return {
        op: 'update_slide',
        slideIndex: slideIndex ?? 1,
        ...(typeof obj.title === 'string' ? { title: obj.title } : {}),
        ...(typeof (obj.notes ?? obj.speakerNotes) === 'string'
          ? { notes: String(obj.notes ?? obj.speakerNotes) }
          : {}),
        ...(typeof (obj.background ?? obj.bgColor) === 'string'
          ? { background: normalizeHexColor(String(obj.background ?? obj.bgColor)) ?? String(obj.background ?? obj.bgColor) }
          : {}),
        ...(typeof obj.backgroundGradient === 'string' ? { backgroundGradient: obj.backgroundGradient } : {}),
      };
    case 'add_element': {
      const inferredFromOp =
        rawLower === 'add_card' || rawLower === 'add_kpi'
          ? 'card'
          : rawLower === 'add_title'
            ? 'title'
            : 'text';
      const rawType = String(obj.elementType ?? obj.type ?? inferredFromOp).trim().toLowerCase();
      const elementType: 'title' | 'text' | 'card' =
        rawType === 'title' || rawType === 'card' ? rawType : rawType === 'kpi' ? 'card' : 'text';
      const rawContent =
        obj.content ??
        obj.text ??
        (typeof obj.label === 'string' && obj.value !== undefined
          ? `${obj.label}\n${String(obj.value)}${typeof obj.delta === 'string' ? `\n${obj.delta}` : ''}`
          : obj.title);
      return {
        op: 'add_element',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        elementType,
        content: String(rawContent ?? ''),
        ...(Array.isArray(obj.paragraphs) ? { paragraphs: obj.paragraphs as SlideParagraph[] } : {}),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(typeof (obj.bgColor ?? obj.backgroundColor) === 'string'
          ? {
              bgColor:
                normalizeHexColor(String(obj.bgColor ?? obj.backgroundColor)) ??
                String(obj.bgColor ?? obj.backgroundColor),
            }
          : {}),
        ...(typeof obj.bgGradient === 'string' ? { bgGradient: obj.bgGradient } : {}),
        ...(typeof obj.borderColor === 'string'
          ? { borderColor: normalizeHexColor(obj.borderColor) ?? obj.borderColor }
          : {}),
        ...(asFiniteOpt(obj.borderWidth) !== undefined ? { borderWidth: asFiniteOpt(obj.borderWidth) } : {}),
        ...(asFiniteOpt(obj.borderRadius) !== undefined ? { borderRadius: asFiniteOpt(obj.borderRadius) } : {}),
        ...(typeof (obj.textColor ?? obj.color) === 'string'
          ? {
              textColor:
                normalizeHexColor(String(obj.textColor ?? obj.color)) ??
                String(obj.textColor ?? obj.color),
            }
          : {}),
        ...(asFiniteOpt(obj.fontSize) !== undefined ? { fontSize: asFiniteOpt(obj.fontSize) } : {}),
        ...(typeof obj.bold === 'boolean' ? { bold: obj.bold } : {}),
        ...(typeof obj.italic === 'boolean' ? { italic: obj.italic } : {}),
        ...(obj.align === 'left' || obj.align === 'center' || obj.align === 'right' || obj.align === 'justify'
          ? { align: obj.align }
          : {}),
        ...(obj.valign === 'top' || obj.valign === 'middle' || obj.valign === 'bottom'
          ? { valign: obj.valign }
          : {}),
        ...(Array.isArray(obj.padding) && obj.padding.length === 4
          ? { padding: obj.padding.map((n) => Number(n) || 0) as [number, number, number, number] }
          : {}),
        ...(typeof obj.shadow === 'string' ? { shadow: obj.shadow } : {}),
        ...(obj.autoFit === 'none' || obj.autoFit === 'normal' || obj.autoFit === 'shape'
          ? { autoFit: obj.autoFit }
          : {}),
      };
    }
    case 'add_chart': {
      const rawCats = Array.isArray(obj.categories)
        ? obj.categories
        : Array.isArray(obj.labels)
          ? obj.labels
          : [];
      const rawSeries = Array.isArray(obj.series) ? obj.series : [];
      const series = rawSeries
        .filter((s): s is Record<string, unknown> => Boolean(s && typeof s === 'object'))
        .map((s, idx) => ({
          name: String(s.name ?? `系列 ${idx + 1}`),
          values: (Array.isArray(s.values) ? s.values : Array.isArray(s.data) ? s.data : []).map((v) => {
            const parsed = parseSlideNumericValue(v);
            return parsed !== undefined ? parsed : 0;
          }),
          ...(typeof s.color === 'string' ? { color: normalizeHexColor(s.color) ?? s.color } : {}),
          ...(Array.isArray(s.pointColors)
            ? { pointColors: s.pointColors.map((c) => normalizeHexColor(String(c)) ?? String(c)) }
            : {}),
        }));
      return {
        op: 'add_chart',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        chartType: normalizeChartTypeAlias(obj.chartType ?? obj.type ?? obj.kind),
        ...(typeof obj.title === 'string' ? { title: obj.title } : {}),
        categories: rawCats.map((c) => String(c)),
        series,
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(typeof obj.showLegend === 'boolean' ? { showLegend: obj.showLegend } : {}),
        ...(obj.legendPos === 'b' || obj.legendPos === 't' || obj.legendPos === 'l' || obj.legendPos === 'r' || obj.legendPos === 'tr'
          ? { legendPos: obj.legendPos }
          : {}),
        ...(typeof obj.showDataLabels === 'boolean' ? { showDataLabels: obj.showDataLabels } : {}),
        ...(typeof obj.dataLabelFormat === 'string' ? { dataLabelFormat: obj.dataLabelFormat } : {}),
        ...(asFiniteOpt(obj.valMin) !== undefined ? { valMin: asFiniteOpt(obj.valMin) } : {}),
        ...(asFiniteOpt(obj.valMax) !== undefined ? { valMax: asFiniteOpt(obj.valMax) } : {}),
        ...(typeof obj.catReverseOrder === 'boolean' ? { catReverseOrder: obj.catReverseOrder } : {}),
        ...(typeof (obj.bgColor ?? obj.backgroundColor) === 'string'
          ? { bgColor: normalizeHexColor(String(obj.bgColor ?? obj.backgroundColor)) ?? String(obj.bgColor ?? obj.backgroundColor) }
          : {}),
        ...(typeof obj.plotBgColor === 'string' ? { plotBgColor: obj.plotBgColor } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: normalizeHexColor(obj.borderColor) ?? obj.borderColor } : {}),
      };
    }
    case 'add_table': {
      const headers = Array.isArray(obj.headers)
        ? obj.headers.map((c) => String(c))
        : Array.isArray(obj.columns)
          ? obj.columns.map((c) => String(c))
          : [];
      const rawRows = Array.isArray(obj.rows)
        ? obj.rows
        : Array.isArray(obj.data)
          ? obj.data
          : [];
      const rows = rawRows
        .filter((r): r is unknown[] => Array.isArray(r))
        .map((r) => r.map((cell) => String(cell ?? '')));
      return {
        op: 'add_table',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        headers,
        rows,
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(typeof obj.headerBgColor === 'string' ? { headerBgColor: normalizeHexColor(obj.headerBgColor) ?? obj.headerBgColor } : {}),
        ...(typeof obj.headerTextColor === 'string' ? { headerTextColor: normalizeHexColor(obj.headerTextColor) ?? obj.headerTextColor } : {}),
        ...(typeof obj.stripeBgColor === 'string' ? { stripeBgColor: normalizeHexColor(obj.stripeBgColor) ?? obj.stripeBgColor } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: normalizeHexColor(obj.borderColor) ?? obj.borderColor } : {}),
        ...(typeof obj.textColor === 'string' ? { textColor: normalizeHexColor(obj.textColor) ?? obj.textColor } : {}),
        ...(asFiniteOpt(obj.fontSize) !== undefined ? { fontSize: asFiniteOpt(obj.fontSize) } : {}),
        ...(Array.isArray(obj.colWidths)
          ? { colWidths: obj.colWidths.map((n) => Math.max(24, Number(n) || 80)) }
          : {}),
      };
    }
    case 'add_shape':
      return {
        op: 'add_shape',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        ...(typeof (obj.presetGeom ?? obj.shape ?? obj.preset) === 'string'
          ? { presetGeom: String(obj.presetGeom ?? obj.shape ?? obj.preset) }
          : {}),
        ...(typeof obj.shapeKind === 'string' ? { shapeKind: obj.shapeKind as SlideShapeKind } : {}),
        ...(obj.adjustValues && typeof obj.adjustValues === 'object' && !Array.isArray(obj.adjustValues)
          ? { adjustValues: obj.adjustValues as Record<string, number> }
          : {}),
        ...(typeof (obj.content ?? obj.text) === 'string'
          ? { content: String(obj.content ?? obj.text) }
          : {}),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(typeof (obj.bgColor ?? obj.backgroundColor ?? obj.fill) === 'string'
          ? {
              bgColor:
                normalizeHexColor(String(obj.bgColor ?? obj.backgroundColor ?? obj.fill)) ??
                String(obj.bgColor ?? obj.backgroundColor ?? obj.fill),
            }
          : {}),
        ...(typeof obj.bgGradient === 'string' ? { bgGradient: obj.bgGradient } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: normalizeHexColor(obj.borderColor) ?? obj.borderColor } : {}),
        ...(asFiniteOpt(obj.borderWidth) !== undefined ? { borderWidth: asFiniteOpt(obj.borderWidth) } : {}),
        ...(obj.borderDash === 'solid' || obj.borderDash === 'dashed' || obj.borderDash === 'dotted'
          ? { borderDash: obj.borderDash }
          : {}),
        ...(asFiniteOpt(obj.borderRadius) !== undefined ? { borderRadius: asFiniteOpt(obj.borderRadius) } : {}),
        ...(typeof (obj.textColor ?? obj.color) === 'string'
          ? {
              textColor:
                normalizeHexColor(String(obj.textColor ?? obj.color)) ??
                String(obj.textColor ?? obj.color),
            }
          : {}),
        ...(asFiniteOpt(obj.fontSize) !== undefined ? { fontSize: asFiniteOpt(obj.fontSize) } : {}),
        ...(typeof obj.bold === 'boolean' ? { bold: obj.bold } : {}),
        ...(obj.align === 'left' || obj.align === 'center' || obj.align === 'right' || obj.align === 'justify'
          ? { align: obj.align }
          : {}),
        ...(obj.valign === 'top' || obj.valign === 'middle' || obj.valign === 'bottom'
          ? { valign: obj.valign }
          : {}),
        ...(asFiniteOpt(obj.rotation) !== undefined ? { rotation: asFiniteOpt(obj.rotation) } : {}),
        ...(asFiniteOpt(obj.opacity) !== undefined ? { opacity: asFiniteOpt(obj.opacity) } : {}),
        ...(typeof obj.shadow === 'string' ? { shadow: obj.shadow } : {}),
      };
    case 'add_line':
      return {
        op: 'add_line',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        ...(typeof (obj.presetGeom ?? obj.preset) === 'string'
          ? { presetGeom: String(obj.presetGeom ?? obj.preset) }
          : {}),
        x: x ?? 40,
        y: y ?? 90,
        w: w ?? 880,
        h: h ?? 2,
        ...(typeof (obj.color ?? obj.borderColor) === 'string'
          ? { color: normalizeHexColor(String(obj.color ?? obj.borderColor)) ?? String(obj.color ?? obj.borderColor) }
          : {}),
        ...(asFiniteOpt(obj.strokeWidth ?? obj.borderWidth) !== undefined
          ? { strokeWidth: asFiniteOpt(obj.strokeWidth ?? obj.borderWidth) }
          : {}),
        ...(obj.dash === 'solid' || obj.dash === 'dashed' || obj.dash === 'dotted'
          ? { dash: obj.dash }
          : {}),
        ...(typeof obj.startArrow === 'boolean' ? { startArrow: obj.startArrow } : {}),
        ...(typeof obj.endArrow === 'boolean'
          ? { endArrow: obj.endArrow }
          : rawLower === 'add_arrow'
            ? { endArrow: true }
            : {}),
      };
    case 'update_element':
      return {
        op: 'update_element',
        slideIndex: slideIndex ?? 1,
        elementId: String(obj.elementId ?? obj.id ?? '').trim(),
        ...(typeof (obj.content ?? obj.text) === 'string'
          ? { content: String(obj.content ?? obj.text) }
          : {}),
        ...(Array.isArray(obj.paragraphs) ? { paragraphs: obj.paragraphs as SlideParagraph[] } : {}),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(typeof (obj.bgColor ?? obj.backgroundColor) === 'string'
          ? { bgColor: normalizeHexColor(String(obj.bgColor ?? obj.backgroundColor)) ?? String(obj.bgColor ?? obj.backgroundColor) }
          : {}),
        ...(typeof obj.bgGradient === 'string' ? { bgGradient: obj.bgGradient } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: normalizeHexColor(obj.borderColor) ?? obj.borderColor } : {}),
        ...(typeof (obj.textColor ?? obj.color) === 'string'
          ? { textColor: normalizeHexColor(String(obj.textColor ?? obj.color)) ?? String(obj.textColor ?? obj.color) }
          : {}),
        ...(asFiniteOpt(obj.fontSize) !== undefined ? { fontSize: asFiniteOpt(obj.fontSize) } : {}),
        ...(typeof obj.bold === 'boolean' ? { bold: obj.bold } : {}),
        ...(typeof obj.italic === 'boolean' ? { italic: obj.italic } : {}),
        ...(obj.align === 'left' || obj.align === 'center' || obj.align === 'right' || obj.align === 'justify'
          ? { align: obj.align }
          : {}),
        ...(obj.valign === 'top' || obj.valign === 'middle' || obj.valign === 'bottom'
          ? { valign: obj.valign }
          : {}),
      };
    case 'delete_element':
      return {
        op: 'delete_element',
        slideIndex: slideIndex ?? 1,
        elementId: String(obj.elementId ?? obj.id ?? '').trim(),
      };
    case 'duplicate_slide':
      return { op: 'duplicate_slide', slideIndex: slideIndex ?? 1 };
    case 'delete_slide':
      return { op: 'delete_slide', slideIndex: slideIndex ?? 1 };
    case 'build_cover_slide': {
      const title = String(obj.title ?? '').trim();
      if (!title) throw new Error('build_cover_slide 缺少封面主标题 "title"');
      const theme = normalizeSlideTheme(obj.theme);
      return {
        op: 'build_cover_slide',
        title,
        ...(typeof obj.subtitle === 'string' && obj.subtitle.trim() ? { subtitle: obj.subtitle.trim() } : {}),
        ...(typeof (obj.presenter ?? obj.author) === 'string' && String(obj.presenter ?? obj.author).trim()
          ? { presenter: String(obj.presenter ?? obj.author).trim() }
          : {}),
        ...(typeof obj.date === 'string' && obj.date.trim() ? { date: obj.date.trim() } : {}),
        ...(theme ? { theme } : {}),
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
      };
    }
    case 'build_dashboard_slide': {
      const title = String(obj.title ?? '').trim();
      if (!title) throw new Error('build_dashboard_slide 缺少标题 "title"');
      const theme = normalizeSlideTheme(obj.theme);
      const rawKpis = Array.isArray(obj.kpis) ? obj.kpis : [];
      const kpis = rawKpis
        .filter((k): k is Record<string, unknown> => Boolean(k && typeof k === 'object'))
        .map((k) => {
          const rawTone = String(k.tone ?? '').trim().toLowerCase();
          const tone: 'blue' | 'green' | 'amber' | 'purple' | 'red' | undefined =
            rawTone === 'blue' ||
            rawTone === 'green' ||
            rawTone === 'amber' ||
            rawTone === 'purple' ||
            rawTone === 'red'
              ? rawTone
              : undefined;
          return {
            label: String(k.label ?? k.title ?? '').trim() || '指标',
            value: String(k.value ?? '').trim() || '-',
            ...(typeof k.delta === 'string' && k.delta.trim() ? { delta: k.delta.trim() } : {}),
            ...(tone ? { tone } : {}),
          };
        });
      const left = normalizeCompositePanelSpec(obj.left);
      const right = normalizeCompositePanelSpec(obj.right);
      return {
        op: 'build_dashboard_slide',
        title,
        ...(typeof obj.subtitle === 'string' && obj.subtitle.trim() ? { subtitle: obj.subtitle.trim() } : {}),
        ...(theme ? { theme } : {}),
        ...(kpis.length > 0 ? { kpis } : {}),
        ...(left ? { left } : {}),
        ...(right ? { right } : {}),
        ...(typeof obj.footer === 'string' && obj.footer.trim() ? { footer: obj.footer.trim() } : {}),
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
      };
    }
    case 'build_comparison_slide': {
      const title = String(obj.title ?? '').trim();
      if (!title) throw new Error('build_comparison_slide 缺少标题 "title"');
      const rawCols = Array.isArray(obj.columns) ? obj.columns : [];
      const columns = rawCols
        .filter((c): c is Record<string, unknown> => Boolean(c && typeof c === 'object'))
        .map((c, idx) => ({
          title: String(c.title ?? c.name ?? `方案 ${idx + 1}`).trim(),
          ...(typeof c.badge === 'string' && c.badge.trim() ? { badge: c.badge.trim() } : {}),
          points: (Array.isArray(c.points) ? c.points : Array.isArray(c.items) ? c.items : [])
            .map((p) => String(p ?? '').trim())
            .filter(Boolean),
          ...(typeof c.highlight === 'boolean' ? { highlight: c.highlight } : {}),
        }));
      if (columns.length === 0) throw new Error('build_comparison_slide 需要非空 columns 数组');
      const theme = normalizeSlideTheme(obj.theme);
      return {
        op: 'build_comparison_slide',
        title,
        ...(typeof obj.subtitle === 'string' && obj.subtitle.trim() ? { subtitle: obj.subtitle.trim() } : {}),
        ...(theme ? { theme } : {}),
        columns,
        ...(typeof obj.conclusion === 'string' && obj.conclusion.trim() ? { conclusion: obj.conclusion.trim() } : {}),
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
      };
    }
    case 'build_timeline_slide': {
      const title = String(obj.title ?? '').trim();
      if (!title) throw new Error('build_timeline_slide 缺少标题 "title"');
      const rawSteps = Array.isArray(obj.steps) ? obj.steps : [];
      const steps = rawSteps
        .filter((s): s is Record<string, unknown> => Boolean(s && typeof s === 'object'))
        .map((s, idx) => ({
          phase: String(s.phase ?? `阶段 ${idx + 1}`).trim(),
          title: String(s.title ?? s.name ?? `节点 ${idx + 1}`).trim(),
          detail: String(s.detail ?? s.description ?? s.text ?? '').trim(),
          ...(typeof s.metric === 'string' && s.metric.trim() ? { metric: s.metric.trim() } : {}),
        }));
      if (steps.length === 0) throw new Error('build_timeline_slide 需要非空 steps 数组');
      const theme = normalizeSlideTheme(obj.theme);
      return {
        op: 'build_timeline_slide',
        title,
        ...(typeof obj.subtitle === 'string' && obj.subtitle.trim() ? { subtitle: obj.subtitle.trim() } : {}),
        ...(theme ? { theme } : {}),
        steps,
        ...(typeof obj.footer === 'string' && obj.footer.trim() ? { footer: obj.footer.trim() } : {}),
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
      };
    }
    case 'build_two_column_slide': {
      const title = String(obj.title ?? '').trim();
      if (!title) throw new Error('build_two_column_slide 缺少标题 "title"');
      const left = normalizeCompositePanelSpec(obj.left);
      const right = normalizeCompositePanelSpec(obj.right);
      if (!left || !right) throw new Error('build_two_column_slide 需要同时提供 left 与 right 面板');
      const theme = normalizeSlideTheme(obj.theme);
      return {
        op: 'build_two_column_slide',
        title,
        ...(typeof obj.subtitle === 'string' && obj.subtitle.trim() ? { subtitle: obj.subtitle.trim() } : {}),
        ...(theme ? { theme } : {}),
        left,
        right,
        ...(typeof obj.footer === 'string' && obj.footer.trim() ? { footer: obj.footer.trim() } : {}),
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
      };
    }
    default:
      throw new Error(
        `不支持的 PPT 操作 op="${rawOpName}"，可用操作：add_slide / update_slide / add_element / add_chart / add_table / add_shape / add_line / update_element / delete_element / duplicate_slide / delete_slide / build_cover_slide / build_dashboard_slide / build_comparison_slide / build_timeline_slide / build_two_column_slide`,
      );
  }
}

/**
 * Batch-normalizes Slide operations and detects 0-based `slideIndex` across the batch,
 * automatically shifting all explicit slide indices by +1 into canonical 1-based indexing.
 */
export function normalizeSlideOperationsBatch(rawOps: unknown[]): {
  operations: SlideToolOperation[];
  warnings: string[];
} {
  if (!Array.isArray(rawOps)) {
    throw new Error('slideOperations 必须为数组');
  }
  const warnings: string[] = [];
  const operations = rawOps.map((item) => normalizeSlideOperation(item));
  const hasZeroSlideIndex = operations.some(
    (op) => 'slideIndex' in op && typeof op.slideIndex === 'number' && op.slideIndex === 0,
  );
  if (hasZeroSlideIndex) {
    warnings.push('检测到 0-based slideIndex（slideIndex=0），已自动将批次中所有页码平移 +1 为 1-based');
    for (const op of operations) {
      if ('slideIndex' in op && typeof op.slideIndex === 'number' && op.slideIndex >= 0) {
        (op as { slideIndex?: number }).slideIndex = op.slideIndex + 1;
      }
    }
  }
  return { operations, warnings };
}

function elementBriefLabel(el: SlideElementData): string {
  if (el.type === 'chart') return `图表「${el.chart?.title || el.content || el.chart?.chartType || 'chart'}」`;
  if (el.type === 'table') return `表格(${el.table?.rows.length ?? 0}行)`;
  const text = (el.content || '').replace(/\s+/g, ' ').trim();
  if (text) return `「${text.slice(0, 18)}${text.length > 18 ? '…' : ''}」`;
  return `${el.type}(${el.presetGeom ?? el.shapeKind ?? el.id})`;
}

function perceivedHexLuminance(color: string | undefined): number | null {
  const hex = normalizeHexColor(color);
  if (!hex) return null;
  const clean = hex.slice(1);
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b;
}

function weightedTextLength(text: string): number {
  let units = 0;
  for (const ch of text) {
    if (ch === '\n' || ch === '\r') continue;
    units += ch.charCodeAt(0) > 255 ? 1.65 : 1.0;
  }
  return units;
}

/**
 * Deterministic layout quality audit for AI/MCP-authored slides.
 * Detects out-of-bounds overflow, unintended content-element collisions, tiny unreadable boxes,
 * matching dark-on-dark/light-on-light contrast, and extreme text-density overflow.
 */
export function auditSlideLayout(
  page: SlidePageData,
  slideNumber: number,
): { issues: string[]; warnings: string[] } {
  const slideW = page.slideWidth ?? 960;
  const slideH = page.slideHeight ?? 540;
  const issues: string[] = [];
  const warnings: string[] = [];
  const visible = page.elements.filter((e) => !e.fromMaster);

  for (const el of visible) {
    const right = el.x + el.w;
    const bottom = el.y + el.h;
    if (el.x < -4 || el.y < -4 || right > slideW + 4 || bottom > slideH + 4) {
      issues.push(
        `版面越界：第 ${slideNumber} 页元素${elementBriefLabel(el)}坐标 (x=${Math.round(el.x)}, y=${Math.round(el.y)}, w=${Math.round(el.w)}, h=${Math.round(el.h)}) 超出画布 ${slideW}×${slideH}，请调整坐标使 x+w≤${slideW - 20} 且 y+h≤${slideH - 16}。`,
      );
    }

    const isDecorativeShape = el.type === 'shape' && !el.content.trim();
    if (el.type !== 'line' && !isDecorativeShape) {
      // Tiny unreadable box check
      if (el.w < 36 || el.h < 16) {
        issues.push(
          `元素过小：第 ${slideNumber} 页${elementBriefLabel(el)}尺寸 (w=${Math.round(el.w)}, h=${Math.round(el.h)}) 小于最小可读尺寸 36×16，请放大容器尺寸。`,
        );
      }

      // Text contrast & text-density checks for text-bearing boxes
      if (
        (el.type === 'title' || el.type === 'text' || el.type === 'card' || el.type === 'shape') &&
        el.content.trim().length > 0
      ) {
        const effectiveBg = el.bgColor || page.background;
        const bgLum = perceivedHexLuminance(effectiveBg);
        const fgLum = perceivedHexLuminance(el.textColor);
        if (bgLum !== null && fgLum !== null && !el.bgGradient) {
          const bothDark = bgLum < 95 && fgLum < 115;
          const bothLight = bgLum > 180 && fgLum > 165;
          const lowDiff = Math.abs(bgLum - fgLum) < 42;
          if (bothDark || bothLight || lowDiff) {
            issues.push(
              `对比度不足：第 ${slideNumber} 页${elementBriefLabel(el)}前景色 ${el.textColor} 与背景色 ${effectiveBg} 过近（深底深字或浅底浅字），请提高文字与背景对比度。`,
            );
          }
        }

        // Extreme text-density overflow (chars / capacity > 2.2)
        const fs = Math.max(9, el.fontSize ?? 14);
        const usableW = Math.max(20, el.w - 16);
        const usableH = Math.max(14, el.h - 10);
        const charsPerLine = Math.max(1, Math.floor(usableW / (fs * 0.62)));
        const maxLines = Math.max(1, Math.floor(usableH / (fs * 1.35)));
        const capacity = Math.max(1, charsPerLine * maxLines);
        const lines = el.content.trim().split(/\r?\n/);
        let effectiveUnits = 0;
        for (const ln of lines) {
          effectiveUnits += Math.max(charsPerLine * 0.4, weightedTextLength(ln));
        }
        const densityRatio = effectiveUnits / capacity;
        if (densityRatio > 2.2) {
          warnings.push(
            `文字密度过高：第 ${slideNumber} 页${elementBriefLabel(el)}内容量约为容器容量的 ${densityRatio.toFixed(1)} 倍（>2.2），可能发生文字裁切，建议精简文案、增大框高或调小字号。`,
          );
        }
      }
    }
  }

  // Content-bearing boxes that must not seriously collide with one another
  const contentBoxes = visible.filter((e) => {
    if (e.type === 'line') return false;
    if (Math.min(e.w, e.h) <= 10) return false;
    if (e.type === 'shape' && !e.content.trim()) return false;
    return true;
  });

  for (let i = 0; i < contentBoxes.length; i++) {
    const a = contentBoxes[i];
    const areaA = Math.max(1, a.w * a.h);
    for (let j = i + 1; j < contentBoxes.length; j++) {
      const b = contentBoxes[j];
      const areaB = Math.max(1, b.w * b.h);
      const interW = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
      const interH = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
      if (interW <= 8 || interH <= 8) continue;
      const interArea = interW * interH;
      const overlapRatio = interArea / Math.min(areaA, areaB);
      if (overlapRatio >= 0.15) {
        const bodyHint =
          (a.id.endsWith('_b') || b.id.endsWith('_b'))
            ? '（提示：检测到 add_slide 的 bodyText 占用了主区域，若需自定义卡片/图表/表格多区看板，请去掉 add_slide 的 bodyText，改用 title + 可选 subtitle！）'
            : '';
        issues.push(
          `版面重叠：第 ${slideNumber} 页${elementBriefLabel(a)}(x=${Math.round(a.x)},y=${Math.round(a.y)},w=${Math.round(a.w)},h=${Math.round(a.h)}) 与 ${elementBriefLabel(b)}(x=${Math.round(b.x)},y=${Math.round(b.y)},w=${Math.round(b.w)},h=${Math.round(b.h)}) 严重重叠（覆盖 ${Math.round(overlapRatio * 100)}%）${bodyHint}`,
        );
      }
    }
  }

  return { issues, warnings };
}

function resolveSlideTarget(
  model: SlidesYjsModel,
  slideIndex: number | undefined,
): { target: SlidePageData; idx: number } {
  const pages = model.listSlides();
  if (pages.length === 0) throw new Error('演示文稿中暂无幻灯片');
  const rawIdx =
    slideIndex === undefined || slideIndex < 0
      ? pages.length - 1
      : Math.max(0, Math.min(pages.length - 1, Math.floor(slideIndex) - 1));
  const target = pages[rawIdx];
  if (!target) throw new Error(`第 ${slideIndex} 页幻灯片不存在`);
  return { target, idx: rawIdx };
}

function buildStyledSlideTable(
  op: {
    headers: string[];
    rows: string[][];
    w: number;
    h: number;
    headerBgColor?: string;
    headerTextColor?: string;
    stripeBgColor?: string;
    rowBgColor?: string;
    borderColor?: string;
    textColor?: string;
    fontSize?: number;
    colWidths?: number[];
  },
): SlideTableData {
  const colCount = Math.max(
    op.headers.length,
    ...op.rows.map((r) => r.length),
    1,
  );
  const headers = Array.from({ length: colCount }, (_, i) => op.headers[i] ?? `列 ${i + 1}`);
  const headerBg = op.headerBgColor ?? '#1E3A8A';
  const headerText = op.headerTextColor ?? (isDarkHexColor(headerBg) ? '#FFFFFF' : '#0F172A');
  const stripeBg = op.stripeBgColor ?? '#F8FAFC';
  const rowBg = op.rowBgColor ?? '#FFFFFF';
  const borderColor = op.borderColor ?? '#CBD5E1';
  const bodyTextColor = op.textColor ?? (isDarkHexColor(rowBg) ? '#F1F5F9' : '#1E293B');
  const fontSize = op.fontSize ?? 11.5;

  const totalRows = 1 + op.rows.length;
  const headerH = Math.max(24, Math.min(36, Math.round((op.h / Math.max(totalRows, 1)) * 1.15)));
  const bodyH = op.rows.length > 0
    ? Math.max(20, Math.round((Math.max(24, op.h - headerH) / op.rows.length) * 10) / 10)
    : 28;

  const colWidths =
    op.colWidths && op.colWidths.length === colCount
      ? op.colWidths
      : Array.from({ length: colCount }, () => Math.round((op.w / colCount) * 10) / 10);

  const rowHeights = [headerH, ...op.rows.map(() => bodyH)];

  const headerRow: SlideTableCell[] = headers.map((text, cIdx) => ({
    text,
    paragraphs: [
      {
        align: cIdx === 0 ? 'left' : 'right',
        runs: [{ text, bold: true, color: headerText, fontSize }],
      },
    ],
    bgColor: headerBg,
    borderColor,
    valign: 'middle',
    padding: [4, 7, 4, 7],
  }));

  const dataRows: SlideTableCell[][] = op.rows.map((row, rIdx) =>
    Array.from({ length: colCount }, (_, cIdx) => {
      const text = String(row[cIdx] ?? '');
      const isNumericLike = /^[+-]?[\d,]+(?:\.\d+)?[%万亿kKmM]?$/.test(text.trim());
      return {
        text,
        paragraphs: [
          {
            align: cIdx === 0 ? 'left' : isNumericLike ? 'right' : 'left',
            runs: [
              {
                text,
                bold: cIdx === 0,
                color: bodyTextColor,
                fontSize: Math.max(9.5, fontSize - 0.5),
              },
            ],
          },
        ],
        bgColor: rIdx % 2 === 1 ? stripeBg : rowBg,
        borderColor,
        valign: 'middle',
        padding: [4, 7, 4, 7],
      };
    }),
  );

  return {
    colWidths,
    rowHeights,
    rows: [headerRow, ...dataRows],
  };
}

interface SlideThemePalette {
  bg: string;
  bgGradient?: string;
  isDark: boolean;
  title: string;
  subtitle: string;
  text: string;
  muted: string;
  accent: string;
  accentSoft: string;
  accentBorder: string;
  accentText: string;
  cardBg: string;
  cardBorder: string;
  cardHeaderBg: string;
  cardHeaderText: string;
  divider: string;
  tableHeaderBg: string;
  tableHeaderText: string;
  tableRowBg: string;
  tableStripeBg: string;
  tableBorder: string;
  tableText: string;
  chartBg: string;
  highlightBg: string;
  highlightBorder: string;
}

function getSlideThemePalette(theme: 'light' | 'dark' | 'executive' = 'light'): SlideThemePalette {
  if (theme === 'dark') {
    return {
      bg: '#0F172A',
      bgGradient: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)',
      isDark: true,
      title: '#F8FAFC',
      subtitle: '#CBD5E1',
      text: '#E2E8F0',
      muted: '#94A3B8',
      accent: '#3B82F6',
      accentSoft: '#1E3A5F',
      accentBorder: '#3B82F6',
      accentText: '#E0F2FE',
      cardBg: '#1E293B',
      cardBorder: '#334155',
      cardHeaderBg: '#334155',
      cardHeaderText: '#F8FAFC',
      divider: '#334155',
      tableHeaderBg: '#1D4ED8',
      tableHeaderText: '#FFFFFF',
      tableRowBg: '#0F172A',
      tableStripeBg: '#1E293B',
      tableBorder: '#334155',
      tableText: '#F1F5F9',
      chartBg: '#1E293B',
      highlightBg: '#172554',
      highlightBorder: '#60A5FA',
    };
  }
  if (theme === 'executive') {
    return {
      bg: '#F8FAFC',
      isDark: false,
      title: '#0F172A',
      subtitle: '#475569',
      text: '#1E293B',
      muted: '#64748B',
      accent: '#1E3A8A',
      accentSoft: '#EEF2FF',
      accentBorder: '#93C5FD',
      accentText: '#1E3A8A',
      cardBg: '#FFFFFF',
      cardBorder: '#CBD5E1',
      cardHeaderBg: '#E2E8F0',
      cardHeaderText: '#0F172A',
      divider: '#CBD5E1',
      tableHeaderBg: '#0F172A',
      tableHeaderText: '#FFFFFF',
      tableRowBg: '#FFFFFF',
      tableStripeBg: '#F1F5F9',
      tableBorder: '#CBD5E1',
      tableText: '#0F172A',
      chartBg: '#FFFFFF',
      highlightBg: '#EFF6FF',
      highlightBorder: '#1E3A8A',
    };
  }
  return {
    bg: '#FFFFFF',
    isDark: false,
    title: '#0F172A',
    subtitle: '#475569',
    text: '#1E293B',
    muted: '#64748B',
    accent: '#2563EB',
    accentSoft: '#EFF6FF',
    accentBorder: '#BFDBFE',
    accentText: '#1E3A8A',
    cardBg: '#F8FAFC',
    cardBorder: '#CBD5E1',
    cardHeaderBg: '#E2E8F0',
    cardHeaderText: '#0F172A',
    divider: '#E2E8F0',
    tableHeaderBg: '#1E3A8A',
    tableHeaderText: '#FFFFFF',
    tableRowBg: '#FFFFFF',
    tableStripeBg: '#F8FAFC',
    tableBorder: '#CBD5E1',
    tableText: '#1E293B',
    chartBg: '#FFFFFF',
    highlightBg: '#EFF6FF',
    highlightBorder: '#2563EB',
  };
}

function getKpiToneColors(
  tone: 'blue' | 'green' | 'amber' | 'purple' | 'red' | undefined,
  isDark: boolean,
): { bg: string; border: string; text: string } {
  const key = tone ?? 'blue';
  if (isDark) {
    const darkMap = {
      blue: { bg: '#172554', border: '#3B82F6', text: '#E0F2FE' },
      green: { bg: '#064E3B', border: '#10B981', text: '#D1FAE5' },
      amber: { bg: '#451A03', border: '#F59E0B', text: '#FEF3C7' },
      purple: { bg: '#2E1065', border: '#A855F7', text: '#F3E8FF' },
      red: { bg: '#450A0A', border: '#EF4444', text: '#FEE2E2' },
    };
    return darkMap[key];
  }
  const lightMap = {
    blue: { bg: '#EFF6FF', border: '#BFDBFE', text: '#1E3A8A' },
    green: { bg: '#ECFDF5', border: '#A7F3D0', text: '#065F46' },
    amber: { bg: '#FFFBEB', border: '#FDE68A', text: '#92400E' },
    purple: { bg: '#F5F3FF', border: '#DDD6FE', text: '#5B21B6' },
    red: { bg: '#FEF2F2', border: '#FECACA', text: '#991B1B' },
  };
  return lightMap[key];
}

let compositeElSeq = 0;
function makeCompositeElId(suffix: string): string {
  compositeElSeq = (compositeElSeq + 1) % 100_000;
  return `el_${Date.now().toString(36)}_${compositeElSeq.toString(36)}_${suffix}`;
}

function buildCompositeHeaderElements(
  title: string,
  subtitle: string | undefined,
  palette: SlideThemePalette,
): SlideElementData[] {
  const els: SlideElementData[] = [
    {
      id: makeCompositeElId('t'),
      type: 'title',
      x: 40,
      y: 20,
      w: 880,
      h: 42,
      content: title,
      fontSize: 24,
      bold: true,
      textColor: palette.title,
      autoFit: 'normal',
    },
  ];
  if (subtitle) {
    els.push({
      id: makeCompositeElId('s'),
      type: 'text',
      x: 40,
      y: 64,
      w: 880,
      h: 22,
      content: subtitle,
      fontSize: 12,
      textColor: palette.subtitle,
      autoFit: 'normal',
    });
  }
  els.push({
    id: makeCompositeElId('div'),
    type: 'line',
    shapeKind: 'line',
    x: 40,
    y: subtitle ? 90 : 68,
    w: 880,
    h: 2,
    content: '',
    borderColor: palette.divider,
    borderWidth: 1.5,
    borderDash: 'solid',
  });
  return els;
}

function buildCompositePanelElements(
  panel: SlideCompositePanelSpec,
  rect: { x: number; y: number; w: number; h: number },
  palette: SlideThemePalette,
): SlideElementData[] {
  const kind =
    panel.kind ??
    (panel.series && panel.series.length > 0
      ? 'chart'
      : (panel.headers?.length || panel.rows?.length)
        ? 'table'
        : 'bullets');

  if (kind === 'chart' && panel.series && panel.series.length > 0 && panel.series.some((s) => s.values.length > 0)) {
    const chartType = panel.chartType ?? 'col';
    const maxLen = Math.max(...panel.series.map((s) => s.values.length));
    const categories =
      panel.categories && panel.categories.length > 0
        ? panel.categories
        : Array.from({ length: maxLen }, (_, i) => `项目 ${i + 1}`);
    const styledSeries: SlideChartSeries[] = panel.series.map((s, sIdx) => ({
      name: s.name || `系列 ${sIdx + 1}`,
      values: s.values,
      color: s.color ?? SLIDE_CHART_PALETTE[sIdx % SLIDE_CHART_PALETTE.length],
      ...(chartType === 'pie' || chartType === 'doughnut'
        ? { pointColors: categories.map((_, cIdx) => SLIDE_CHART_PALETTE[cIdx % SLIDE_CHART_PALETTE.length]) }
        : {}),
    }));
    const darkChart = isDarkHexColor(palette.chartBg);
    const chartData: SlideChartData = {
      chartType,
      title: panel.title,
      categories,
      series: styledSeries,
      showLegend: styledSeries.length > 1 || chartType === 'pie' || chartType === 'doughnut',
      legendPos: chartType === 'pie' || chartType === 'doughnut' ? 'r' : 'b',
      showDataLabels: true,
      bgColor: palette.chartBg,
      borderColor: palette.cardBorder,
      titleColor: darkChart ? '#F8FAFC' : '#0F172A',
      catLabelColor: darkChart ? '#CBD5E1' : '#334155',
      valLabelColor: darkChart ? '#94A3B8' : '#64748B',
      dataLabelColor: darkChart ? '#F8FAFC' : '#1E293B',
      axisColor: darkChart ? '#475569' : '#CBD5E1',
      gridColor: darkChart ? '#334155' : '#E2E8F0',
    };
    return [
      {
        id: makeCompositeElId('ch'),
        type: 'chart',
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: rect.h,
        content: panel.title || styledSeries.map((s) => s.name).join(' / '),
        chart: chartData,
        bgColor: palette.chartBg,
        borderColor: palette.cardBorder,
      },
    ];
  }

  if (kind === 'table' && ((panel.headers && panel.headers.length > 0) || (panel.rows && panel.rows.length > 0))) {
    const out: SlideElementData[] = [];
    let tableY = rect.y;
    let tableH = rect.h;
    if (panel.title) {
      out.push({
        id: makeCompositeElId('th'),
        type: 'text',
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: 24,
        content: panel.title,
        fontSize: 13,
        bold: true,
        textColor: palette.title,
        autoFit: 'normal',
      });
      tableY += 28;
      tableH = Math.max(64, rect.h - 28);
    }
    const table = buildStyledSlideTable({
      headers: panel.headers ?? [],
      rows: panel.rows ?? [],
      w: rect.w,
      h: tableH,
      headerBgColor: palette.tableHeaderBg,
      headerTextColor: palette.tableHeaderText,
      rowBgColor: palette.tableRowBg,
      stripeBgColor: palette.tableStripeBg,
      borderColor: palette.tableBorder,
      textColor: palette.tableText,
      fontSize: 11,
    });
    out.push({
      id: makeCompositeElId('tb'),
      type: 'table',
      x: rect.x,
      y: tableY,
      w: rect.w,
      h: tableH,
      content: table.rows.map((r) => r.map((c) => c.text).join(' | ')).join('\n'),
      table,
    });
    return out;
  }

  if (kind === 'cards' && panel.items && panel.items.length > 0) {
    const out: SlideElementData[] = [];
    let topY = rect.y;
    let availH = rect.h;
    if (panel.title) {
      out.push({
        id: makeCompositeElId('ct'),
        type: 'text',
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: 24,
        content: panel.title,
        fontSize: 13,
        bold: true,
        textColor: palette.title,
        autoFit: 'normal',
      });
      topY += 28;
      availH = Math.max(60, rect.h - 28);
    }
    const items = panel.items.slice(0, 4);
    const gap = 10;
    const itemH = Math.max(36, Math.floor((availH - gap * (items.length - 1)) / items.length));
    items.forEach((item, i) => {
      out.push({
        id: makeCompositeElId(`sc${i}`),
        type: 'card',
        x: rect.x,
        y: topY + i * (itemH + gap),
        w: rect.w,
        h: itemH,
        content: item,
        bgColor: palette.cardBg,
        borderColor: palette.cardBorder,
        borderWidth: 1,
        borderRadius: 8,
        textColor: palette.text,
        fontSize: 12.5,
        align: 'left',
        valign: 'middle',
        padding: [6, 12, 6, 12],
        autoFit: 'normal',
      });
    });
    return out;
  }

  // Default: bullets card
  const lines: string[] = [];
  if (panel.title) lines.push(panel.title);
  if (panel.items && panel.items.length > 0) {
    for (const it of panel.items) {
      lines.push(it.startsWith('•') || it.startsWith('-') ? it : `• ${it}`);
    }
  }
  const content = lines.join('\n') || panel.title || '核心要点';
  return [
    {
      id: makeCompositeElId('bl'),
      type: 'card',
      x: rect.x,
      y: rect.y,
      w: rect.w,
      h: rect.h,
      content,
      bgColor: palette.cardBg,
      borderColor: palette.cardBorder,
      borderWidth: 1,
      borderRadius: 10,
      textColor: palette.text,
      fontSize: 13,
      align: 'left',
      valign: 'top',
      padding: [12, 14, 12, 14],
      autoFit: 'normal',
    },
  ];
}

function rectsOverlapPx(
  a: { x: number; y: number; w: number; h: number },
  b: { x: number; y: number; w: number; h: number },
  pad = 4,
): boolean {
  const interW = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
  const interH = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  return interW > -pad && interH > -pad;
}

function allocateAutoSlideSlot(
  page: SlidePageData,
  kind: 'title' | 'text' | 'card' | 'chart' | 'table' | 'shape',
  reqW?: number,
  reqH?: number,
  ignoreBodyId?: string,
): { x: number; y: number; w: number; h: number } {
  const existing = page.elements.filter((e) => {
    if (e.fromMaster || e.type === 'line') return false;
    if (ignoreBodyId && e.id === ignoreBodyId) return false;
    if (e.type === 'shape' && !e.content.trim()) return false;
    return true;
  });

  if (kind === 'title') {
    return { x: 40, y: 24, w: reqW ?? 880, h: reqH ?? 46 };
  }

  let candidates: Array<{ x: number; y: number; w: number; h: number }>;
  if (kind === 'card' || kind === 'shape') {
    candidates = [
      { x: 40, y: 104, w: 208, h: 84 },
      { x: 264, y: 104, w: 208, h: 84 },
      { x: 488, y: 104, w: 208, h: 84 },
      { x: 712, y: 104, w: 208, h: 84 },
      { x: 40, y: 204, w: 432, h: 140 },
      { x: 488, y: 204, w: 432, h: 140 },
      { x: 40, y: 360, w: 432, h: 140 },
      { x: 488, y: 360, w: 432, h: 140 },
    ];
  } else if (kind === 'chart' || kind === 'table') {
    candidates = [
      { x: 40, y: 204, w: 432, h: 280 },
      { x: 488, y: 204, w: 432, h: 280 },
      { x: 40, y: 104, w: 432, h: 192 },
      { x: 488, y: 104, w: 432, h: 192 },
      { x: 40, y: 312, w: 432, h: 192 },
      { x: 488, y: 312, w: 432, h: 192 },
    ];
  } else {
    candidates = [
      { x: 40, y: 104, w: 880, h: 92 },
      { x: 40, y: 208, w: 880, h: 92 },
      { x: 40, y: 312, w: 880, h: 92 },
      { x: 40, y: 416, w: 880, h: 88 },
      { x: 40, y: 204, w: 432, h: 136 },
      { x: 488, y: 204, w: 432, h: 136 },
    ];
  }

  for (const slot of candidates) {
    const w = reqW !== undefined ? Math.min(reqW, slot.w) : slot.w;
    const h = reqH !== undefined ? Math.min(reqH, slot.h) : slot.h;
    const box = { x: slot.x, y: slot.y, w, h };
    if (!existing.some((el) => rectsOverlapPx(box, el, 2))) {
      return box;
    }
  }
  const fallback = candidates[candidates.length - 1];
  return {
    x: fallback.x,
    y: fallback.y,
    w: reqW ?? fallback.w,
    h: reqH ?? fallback.h,
  };
}

function clampSmallSlideOvershoot(
  rect: { x: number; y: number; w: number; h: number },
  slideW: number,
  slideH: number,
  label: string,
  warnings: string[],
): { x: number; y: number; w: number; h: number } {
  // Never silently hide elements starting completely outside the slide canvas
  if (rect.x >= slideW || rect.y >= slideH || rect.x + rect.w <= 0 || rect.y + rect.h <= 0) {
    return rect;
  }
  const overLeft = rect.x < 0 ? -rect.x : 0;
  const overTop = rect.y < 0 ? -rect.y : 0;
  const overRight = rect.x + rect.w > slideW ? rect.x + rect.w - slideW : 0;
  const overBottom = rect.y + rect.h > slideH ? rect.y + rect.h - slideH : 0;
  const maxOver = Math.max(overLeft, overTop, overRight, overBottom);
  if (maxOver === 0 || maxOver > 48) {
    return rect;
  }
  const marginX = 24;
  const marginY = 16;
  const maxW = slideW - marginX * 2;
  const maxH = slideH - marginY * 2;
  const w = Math.min(rect.w, maxW);
  const h = Math.min(rect.h, maxH);
  let x = Math.max(marginX, rect.x);
  let y = Math.max(marginY, rect.y);
  if (x + w > slideW - marginX) x = Math.max(marginX, slideW - marginX - w);
  if (y + h > slideH - marginY) y = Math.max(marginY, slideH - marginY - h);
  warnings.push(
    `画布自愈：元素${label}轻微越界（${Math.round(maxOver)}px ≤ 48px），已自动钳制至安全画布区 [${marginX}..${slideW - marginX}] × [${marginY}..${slideH - marginY}]。`,
  );
  return { x, y, w, h };
}

/**
 * Keep paragraph and first-run presentation style when update_element receives
 * plain text without an explicit rich-text payload. Links remain range-local.
 */
function paragraphsForSlideContent(
  content: string,
  original: SlideParagraph[] | undefined,
): SlideParagraph[] | undefined {
  if (!original || original.length === 0) return undefined;
  const lines = content.split(/\r\n|\r|\n/);
  const firstParagraph = original[0];
  const firstRun = firstParagraph.runs[0] ?? { text: '' };
  const paragraphText = (paragraph: SlideParagraph): string =>
    paragraph.runs.map((run) => run.text).join('');

  return lines.map((line, index) => {
    const template = original[index] ?? firstParagraph;
    if (line === paragraphText(template)) {
      return {
        ...template,
        runs: template.runs.map((run) => ({ ...run })),
      };
    }
    const { text: _text, href: _href, slideJumpIndex: _slideJumpIndex, ...style } =
      template.runs[0] ?? firstRun;
    return {
      ...template,
      runs: [{ ...style, text: line }],
    };
  });
}

function executeSlideOpsInternal(
  ydoc: Y.Doc,
  rawOperations: SlideToolOperation[],
  origin: string,
): Omit<SuiteBatchResult, 'dryRun'> {
  if (!Array.isArray(rawOperations) || rawOperations.length === 0) {
    throw new Error('slideOperations 必须为非空数组');
  }
  const { operations, warnings: batchWarnings } = normalizeSlideOperationsBatch(rawOperations);
  const model = new SlidesYjsModel(ydoc);
  const summaryLines: string[] = [];
  const warnings: string[] = [...batchWarnings];
  const touchedSlideIds = new Set<string>();
  const freshSlideBodyMeta = new Map<
    string,
    { bodyElId: string; hasSubtitle: boolean; isMultiLineBullets: boolean }
  >();
  const slideWidgetStats = new Map<
    string,
    { charts: number; tables: number; cards: number; shapes: number }
  >();
  const bumpWidget = (slideId: string, key: 'charts' | 'tables' | 'cards' | 'shapes') => {
    const cur = slideWidgetStats.get(slideId) ?? { charts: 0, tables: 0, cards: 0, shapes: 0 };
    cur[key]++;
    slideWidgetStats.set(slideId, cur);
  };
  let isHighRisk = false;

  ydoc.transact(() => {
    for (const op of operations) {
      switch (op.op) {
        case 'add_slide': {
          const res = applySlideToolEdit(ydoc, {
            action: 'add_slide',
            title: op.title,
            subtitle: op.subtitle,
            bodyText: op.bodyText,
            notes: op.notes,
            background: op.background,
            backgroundGradient: op.backgroundGradient,
            layout: op.layout,
            origin,
          });
          touchedSlideIds.add(res.slideId);
          if (op.bodyText?.trim()) {
            const createdPage = model.listSlides().find((s) => s.id === res.slideId);
            const bodyEl = createdPage?.elements.find((e) => e.id.endsWith('_b'));
            if (bodyEl) {
              const lines = op.bodyText.trim().split(/\r?\n/).filter((l) => l.trim().length > 0);
              freshSlideBodyMeta.set(res.slideId, {
                bodyElId: bodyEl.id,
                hasSubtitle: Boolean(op.subtitle?.trim()),
                isMultiLineBullets: lines.length >= 2,
              });
            }
          }
          summaryLines.push(res.summary);
          break;
        }
        case 'update_slide': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          const patch: Record<string, unknown> = {};
          if (op.title !== undefined) patch.title = op.title;
          if (op.notes !== undefined) patch.notes = op.notes;
          if (op.background !== undefined) patch.background = op.background;
          if (op.backgroundGradient !== undefined) patch.backgroundGradient = op.backgroundGradient;
          model.updateSlide(target.id, patch, origin);
          summaryLines.push(`更新第 ${idx + 1} 页属性（${Object.keys(patch).join('/')}）`);
          break;
        }
        case 'add_element': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          const content = String(op.content ?? '').trim();
          if (!content) throw new Error('add_element 缺少内容 "content"');
          const elType = op.elementType === 'title' || op.elementType === 'card' ? op.elementType : 'text';
          const bgColor = elType === 'card' ? (op.bgColor ?? '#EFF6FF') : op.bgColor;
          const darkCard = isDarkHexColor(bgColor ?? target.background);
          const slideW = target.slideWidth ?? 960;
          const slideH = target.slideHeight ?? 540;
          const ignoreBodyId = freshSlideBodyMeta.get(target.id)?.bodyElId;
          let box: { x: number; y: number; w: number; h: number };
          if (op.x === undefined && op.y === undefined) {
            box = allocateAutoSlideSlot(target, elType, op.w, op.h, ignoreBodyId);
          } else {
            box = clampSmallSlideOvershoot(
              {
                x: op.x ?? 40,
                y: op.y ?? (elType === 'title' ? 24 : 260),
                w: op.w ?? (elType === 'card' ? 208 : 880),
                h: op.h ?? (elType === 'title' ? 48 : elType === 'card' ? 96 : 140),
              },
              slideW,
              slideH,
              `「${content.slice(0, 14)}」`,
              warnings,
            );
          }
          model.addElement(
            target.id,
            {
              type: elType,
              x: box.x,
              y: box.y,
              w: box.w,
              h: box.h,
              content,
              ...(op.paragraphs ? { paragraphs: op.paragraphs } : {}),
              fontSize: op.fontSize ?? (elType === 'title' ? 26 : 15),
              bold: op.bold ?? (elType === 'title'),
              ...(op.italic ? { italic: true } : {}),
              ...(op.align ? { align: op.align } : {}),
              ...(op.valign ? { valign: op.valign } : {}),
              ...(op.padding ? { padding: op.padding } : {}),
              ...(op.shadow ? { shadow: op.shadow } : {}),
              autoFit: op.autoFit ?? 'normal',
              textColor: op.textColor ?? (darkCard ? '#F8FAFC' : elType === 'card' ? '#1E3A8A' : '#1E293B'),
              ...(elType === 'card'
                ? {
                    bgColor,
                    ...(op.bgGradient ? { bgGradient: op.bgGradient } : {}),
                    borderColor: op.borderColor ?? '#BFDBFE',
                    borderWidth: op.borderWidth ?? 1,
                    borderRadius: op.borderRadius ?? 10,
                  }
                : {
                    ...(bgColor ? { bgColor } : {}),
                    ...(op.bgGradient ? { bgGradient: op.bgGradient } : {}),
                    ...(op.borderColor ? { borderColor: op.borderColor } : {}),
                    ...(op.borderWidth !== undefined ? { borderWidth: op.borderWidth } : {}),
                    ...(op.borderRadius !== undefined ? { borderRadius: op.borderRadius } : {}),
                  }),
            },
            origin,
          );
          if (elType === 'card') bumpWidget(target.id, 'cards');
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页添加${elType === 'card' ? '高亮卡片' : elType === 'title' ? '标题' : '文本'}元素`);
          break;
        }
        case 'add_chart': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          if (!Array.isArray(op.series) || op.series.length === 0) {
            throw new Error('add_chart 必须提供至少一个 series 数据系列');
          }
          if (op.series.every((s) => !s.values || s.values.length === 0)) {
            throw new Error('add_chart 的 series[].values 不能为空');
          }
          const slideW = target.slideWidth ?? 960;
          const slideH = target.slideHeight ?? 540;
          const ignoreBodyId = freshSlideBodyMeta.get(target.id)?.bodyElId;
          let box: { x: number; y: number; w: number; h: number };
          if (op.x === undefined && op.y === undefined) {
            box = allocateAutoSlideSlot(target, 'chart', op.w, op.h, ignoreBodyId);
          } else {
            box = clampSmallSlideOvershoot(
              {
                x: op.x ?? 40,
                y: op.y ?? 204,
                w: Math.max(140, op.w ?? 432),
                h: Math.max(100, op.h ?? 280),
              },
              slideW,
              slideH,
              `图表「${op.title || op.chartType}」`,
              warnings,
            );
          }
          const maxLen = Math.max(...op.series.map((s) => s.values.length));
          const categories =
            op.categories.length > 0
              ? op.categories
              : Array.from({ length: maxLen }, (_, i) => `项目 ${i + 1}`);
          const styledSeries: SlideChartSeries[] = op.series.map((s, sIdx) => ({
            name: s.name || `系列 ${sIdx + 1}`,
            values: s.values,
            color: s.color ?? SLIDE_CHART_PALETTE[sIdx % SLIDE_CHART_PALETTE.length],
            ...(s.pointColors
              ? { pointColors: s.pointColors }
              : op.chartType === 'pie' || op.chartType === 'doughnut'
                ? { pointColors: categories.map((_, cIdx) => SLIDE_CHART_PALETTE[cIdx % SLIDE_CHART_PALETTE.length]) }
                : {}),
          }));
          const darkSlide = isDarkHexColor(op.bgColor ?? target.background);
          const chartBg = op.bgColor ?? (darkSlide ? '#1E293B' : '#FFFFFF');
          const darkChart = isDarkHexColor(chartBg);
          const chartData: SlideChartData = {
            chartType: op.chartType,
            title: op.title,
            categories,
            series: styledSeries,
            showLegend: op.showLegend ?? (styledSeries.length > 1 || op.chartType === 'pie' || op.chartType === 'doughnut'),
            legendPos: op.legendPos ?? (op.chartType === 'pie' || op.chartType === 'doughnut' ? 'r' : 'b'),
            showDataLabels: op.showDataLabels ?? true,
            dataLabelFormat: op.dataLabelFormat,
            valMin: op.valMin,
            valMax: op.valMax,
            catReverseOrder: op.catReverseOrder,
            bgColor: chartBg,
            plotBgColor: op.plotBgColor,
            borderColor: op.borderColor ?? (darkChart ? '#334155' : '#E2E8F0'),
            titleColor: darkChart ? '#F8FAFC' : '#0F172A',
            catLabelColor: darkChart ? '#CBD5E1' : '#334155',
            valLabelColor: darkChart ? '#94A3B8' : '#64748B',
            dataLabelColor: darkChart ? '#F8FAFC' : '#1E293B',
            axisColor: darkChart ? '#475569' : '#CBD5E1',
            gridColor: darkChart ? '#334155' : '#E2E8F0',
          };
          model.addElement(
            target.id,
            {
              type: 'chart',
              x: box.x,
              y: box.y,
              w: Math.max(140, box.w),
              h: Math.max(100, box.h),
              content: op.title || styledSeries.map((s) => s.name).join(' / '),
              chart: chartData,
              bgColor: chartBg,
              borderColor: chartData.borderColor,
            },
            origin,
          );
          bumpWidget(target.id, 'charts');
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页插入原生图表「${op.title || op.chartType}」(${op.chartType})`);
          break;
        }
        case 'add_table': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          if (op.headers.length === 0 && op.rows.length === 0) {
            throw new Error('add_table 必须提供 headers 或 rows');
          }
          const slideW = target.slideWidth ?? 960;
          const slideH = target.slideHeight ?? 540;
          const ignoreBodyId = freshSlideBodyMeta.get(target.id)?.bodyElId;
          let box: { x: number; y: number; w: number; h: number };
          if (op.x === undefined && op.y === undefined) {
            box = allocateAutoSlideSlot(target, 'table', op.w, op.h, ignoreBodyId);
          } else {
            box = clampSmallSlideOvershoot(
              {
                x: op.x ?? 40,
                y: op.y ?? 204,
                w: Math.max(160, op.w ?? 880),
                h: Math.max(64, op.h ?? 240),
              },
              slideW,
              slideH,
              '表格',
              warnings,
            );
          }
          const table = buildStyledSlideTable({ ...op, w: box.w, h: box.h });
          model.addElement(
            target.id,
            {
              type: 'table',
              x: box.x,
              y: box.y,
              w: Math.max(160, box.w),
              h: Math.max(64, box.h),
              content: table.rows.map((r) => r.map((c) => c.text).join(' | ')).join('\n'),
              table,
            },
            origin,
          );
          bumpWidget(target.id, 'tables');
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页插入原生表格（${table.rows.length} 行 × ${table.colWidths.length} 列）`);
          break;
        }
        case 'add_shape': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          const presetGeom = op.presetGeom && isKnownPresetGeometry(op.presetGeom) ? op.presetGeom : undefined;
          const bgColor = op.bgColor ?? '#2563EB';
          const text = (op.content ?? '').trim();
          const slideW = target.slideWidth ?? 960;
          const slideH = target.slideHeight ?? 540;
          const ignoreBodyId = freshSlideBodyMeta.get(target.id)?.bodyElId;
          let box: { x: number; y: number; w: number; h: number };
          if (op.x === undefined && op.y === undefined) {
            box = allocateAutoSlideSlot(target, 'shape', op.w ?? 180, op.h ?? 64, ignoreBodyId);
          } else {
            box = clampSmallSlideOvershoot(
              {
                x: op.x ?? 40,
                y: op.y ?? 110,
                w: Math.max(4, op.w ?? 180),
                h: Math.max(4, op.h ?? 60),
              },
              slideW,
              slideH,
              `图形(${presetGeom ?? op.shapeKind ?? 'rect'})`,
              warnings,
            );
          }
          model.addElement(
            target.id,
            {
              type: text ? 'card' : 'shape',
              x: box.x,
              y: box.y,
              w: Math.max(4, box.w),
              h: Math.max(4, box.h),
              content: text,
              shapeKind: op.shapeKind ?? (presetGeom === 'ellipse' ? 'ellipse' : presetGeom === 'roundRect' ? 'roundRect' : 'rect'),
              ...(presetGeom ? { presetGeom } : {}),
              ...(op.adjustValues ? { adjustValues: op.adjustValues } : {}),
              bgColor,
              ...(op.bgGradient ? { bgGradient: op.bgGradient } : {}),
              ...(op.borderColor ? { borderColor: op.borderColor } : {}),
              ...(op.borderWidth !== undefined ? { borderWidth: op.borderWidth } : {}),
              ...(op.borderDash ? { borderDash: op.borderDash } : {}),
              ...(op.borderRadius !== undefined
                ? { borderRadius: op.borderRadius }
                : presetGeom === 'roundRect'
                  ? { borderRadius: Math.round(Math.min(box.w, box.h) * 0.16) }
                  : {}),
              textColor: op.textColor ?? (isDarkHexColor(bgColor) ? '#FFFFFF' : '#0F172A'),
              fontSize: op.fontSize ?? 13,
              bold: op.bold ?? Boolean(text),
              align: op.align ?? 'center',
              valign: op.valign ?? 'middle',
              autoFit: text ? 'normal' : undefined,
              ...(op.rotation !== undefined ? { rotation: op.rotation } : {}),
              ...(op.opacity !== undefined ? { opacity: op.opacity } : {}),
              ...(op.shadow ? { shadow: op.shadow } : {}),
            },
            origin,
          );
          if (text) bumpWidget(target.id, 'shapes');
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页添加矢量图形（${presetGeom ?? op.shapeKind ?? 'rect'}）`);
          break;
        }
        case 'add_line': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          const presetGeom = op.presetGeom && isKnownPresetGeometry(op.presetGeom) ? op.presetGeom : undefined;
          model.addElement(
            target.id,
            {
              type: 'line',
              shapeKind: 'line',
              ...(presetGeom ? { presetGeom } : {}),
              x: op.x ?? 40,
              y: op.y ?? 90,
              w: Math.max(1, op.w ?? 880),
              h: Math.max(1, op.h ?? 2),
              content: '',
              borderColor: op.color ?? '#94A3B8',
              borderWidth: op.strokeWidth ?? 1.5,
              borderDash: op.dash ?? 'solid',
              lineStartArrow: op.startArrow || undefined,
              lineEndArrow: op.endArrow || undefined,
            },
            origin,
          );
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页添加连接线/分隔线`);
          break;
        }
        case 'update_element': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          if (!op.elementId) throw new Error('update_element 缺少 elementId');
          const exists = target.elements.find((e) => e.id === op.elementId);
          if (!exists) throw new Error(`第 ${idx + 1} 页未找到元素 elementId="${op.elementId}"`);
          const patch: Partial<SlideElementData> = {};
          if (op.content !== undefined) {
            const content = op.content.replace(/\r\n?/g, '\n');
            patch.content = content;
            if (op.paragraphs === undefined) {
              const paragraphs = paragraphsForSlideContent(content, exists.paragraphs);
              if (paragraphs !== undefined) patch.paragraphs = paragraphs;
            }
          }
          if (op.paragraphs !== undefined) patch.paragraphs = op.paragraphs;
          if (op.x !== undefined) patch.x = op.x;
          if (op.y !== undefined) patch.y = op.y;
          if (op.w !== undefined) patch.w = op.w;
          if (op.h !== undefined) patch.h = op.h;
          if (op.bgColor !== undefined) patch.bgColor = op.bgColor;
          if (op.bgGradient !== undefined) patch.bgGradient = op.bgGradient;
          if (op.borderColor !== undefined) patch.borderColor = op.borderColor;
          if (op.textColor !== undefined) patch.textColor = op.textColor;
          if (op.fontSize !== undefined) patch.fontSize = op.fontSize;
          if (op.bold !== undefined) patch.bold = op.bold;
          if (op.italic !== undefined) patch.italic = op.italic;
          if (op.align !== undefined) patch.align = op.align;
          if (op.valign !== undefined) patch.valign = op.valign;
          model.updateElement(target.id, op.elementId, patch, origin);
          touchedSlideIds.add(target.id);
          summaryLines.push(`更新第 ${idx + 1} 页元素 ${op.elementId}`);
          break;
        }
        case 'delete_element': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          if (!op.elementId) throw new Error('delete_element 缺少 elementId');
          const exists = target.elements.find((e) => e.id === op.elementId);
          if (!exists) throw new Error(`第 ${idx + 1} 页未找到元素 elementId="${op.elementId}"`);
          model.deleteElement(target.id, op.elementId, origin);
          touchedSlideIds.add(target.id);
          summaryLines.push(`删除第 ${idx + 1} 页元素 ${op.elementId}`);
          break;
        }
        case 'duplicate_slide': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          model.duplicateSlide(target.id, origin);
          summaryLines.push(`复制第 ${idx + 1} 页幻灯片`);
          break;
        }
        case 'delete_slide': {
          const pages = model.listSlides();
          if (pages.length <= 1) throw new Error('演示文稿至少保留 1 页幻灯片');
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          model.deleteSlide(target.id, origin);
          isHighRisk = true;
          summaryLines.push(`删除第 ${idx + 1} 页幻灯片「${target.title}」`);
          break;
        }
        case 'build_cover_slide': {
          const themeKey = op.theme ?? 'executive';
          const isExecCover = themeKey === 'executive';
          const palette = getSlideThemePalette(isExecCover ? 'dark' : themeKey);
          const accentBarColor = isExecCover ? '#D97706' : palette.accent;
          const elements: SlideElementData[] = [
            {
              id: makeCompositeElId('bar'),
              type: 'shape',
              shapeKind: 'rect',
              x: 64,
              y: 128,
              w: 96,
              h: 6,
              content: '',
              bgColor: accentBarColor,
            },
            {
              id: makeCompositeElId('title'),
              type: 'title',
              x: 64,
              y: 152,
              w: 832,
              h: 108,
              content: op.title,
              fontSize: 38,
              bold: true,
              textColor: palette.title,
              align: 'left',
              valign: 'bottom',
              autoFit: 'normal',
            },
          ];
          if (op.subtitle) {
            elements.push({
              id: makeCompositeElId('sub'),
              type: 'text',
              x: 64,
              y: 274,
              w: 800,
              h: 56,
              content: op.subtitle,
              fontSize: 18,
              textColor: palette.subtitle,
              align: 'left',
              valign: 'top',
              autoFit: 'normal',
            });
          }
          elements.push({
            id: makeCompositeElId('rule'),
            type: 'line',
            shapeKind: 'line',
            x: 64,
            y: 368,
            w: 832,
            h: 2,
            content: '',
            borderColor: palette.divider,
            borderWidth: 1.5,
          });
          const metaLine = [op.presenter, op.date].filter(Boolean).join('  ·  ');
          if (metaLine) {
            elements.push({
              id: makeCompositeElId('meta'),
              type: 'text',
              x: 64,
              y: 392,
              w: 832,
              h: 36,
              content: metaLine,
              fontSize: 14,
              textColor: palette.muted,
              align: 'left',
              valign: 'middle',
              autoFit: 'normal',
            });
          }
          const created = model.addSlide(
            {
              title: op.title,
              background: palette.bg,
              ...(palette.bgGradient ? { backgroundGradient: palette.bgGradient } : {}),
              slideWidth: 960,
              slideHeight: 540,
              notes: op.notes ?? '',
              elements,
            },
            undefined,
            origin,
          );
          touchedSlideIds.add(created.id);
          summaryLines.push(`一键生成封面页「${op.title}」（${themeKey} 主题）`);
          break;
        }
        case 'build_dashboard_slide': {
          const palette = getSlideThemePalette(op.theme ?? 'light');
          const elements: SlideElementData[] = buildCompositeHeaderElements(op.title, op.subtitle, palette);
          const kpis = (op.kpis ?? []).slice(0, 5);
          const hasKpis = kpis.length > 0;
          if (hasKpis) {
            const gap = 16;
            const kpiW = Math.floor((880 - gap * (kpis.length - 1)) / kpis.length);
            kpis.forEach((kpi, kIdx) => {
              const colors = getKpiToneColors(kpi.tone, palette.isDark);
              const content = [kpi.label, kpi.value, kpi.delta].filter(Boolean).join('\n');
              elements.push({
                id: makeCompositeElId(`kpi${kIdx}`),
                type: 'card',
                x: 40 + kIdx * (kpiW + gap),
                y: 100,
                w: kpiW,
                h: 82,
                content,
                bgColor: colors.bg,
                borderColor: colors.border,
                borderWidth: 1.5,
                borderRadius: 10,
                textColor: colors.text,
                fontSize: 13,
                bold: true,
                align: 'left',
                valign: 'middle',
                padding: [8, 12, 8, 12],
                autoFit: 'normal',
              });
            });
          }
          const bodyTop = hasKpis ? 196 : 102;
          const bodyBottom = op.footer ? 490 : 516;
          const bodyH = bodyBottom - bodyTop;
          if (op.left && op.right) {
            elements.push(
              ...buildCompositePanelElements(op.left, { x: 40, y: bodyTop, w: 432, h: bodyH }, palette),
              ...buildCompositePanelElements(op.right, { x: 488, y: bodyTop, w: 432, h: bodyH }, palette),
            );
          } else if (op.left) {
            elements.push(
              ...buildCompositePanelElements(op.left, { x: 40, y: bodyTop, w: 880, h: bodyH }, palette),
            );
          } else if (op.right) {
            elements.push(
              ...buildCompositePanelElements(op.right, { x: 40, y: bodyTop, w: 880, h: bodyH }, palette),
            );
          }
          if (op.footer) {
            elements.push({
              id: makeCompositeElId('ft'),
              type: 'text',
              x: 40,
              y: 498,
              w: 880,
              h: 22,
              content: op.footer,
              fontSize: 11,
              textColor: palette.muted,
              align: 'left',
              valign: 'middle',
              autoFit: 'normal',
            });
          }
          const created = model.addSlide(
            {
              title: op.title,
              background: palette.bg,
              ...(palette.bgGradient ? { backgroundGradient: palette.bgGradient } : {}),
              slideWidth: 960,
              slideHeight: 540,
              notes: op.notes ?? '',
              elements,
            },
            undefined,
            origin,
          );
          touchedSlideIds.add(created.id);
          summaryLines.push(`一键生成数据看板页「${op.title}」（${kpis.length} 张 KPI 卡）`);
          break;
        }
        case 'build_comparison_slide': {
          const palette = getSlideThemePalette(op.theme ?? 'light');
          const elements: SlideElementData[] = buildCompositeHeaderElements(op.title, op.subtitle, palette);
          const cols = op.columns.slice(0, 4);
          const gap = 16;
          const colW = Math.floor((880 - gap * (cols.length - 1)) / cols.length);
          const colTop = 104;
          const colBottom = op.conclusion ? 446 : 514;
          const colH = colBottom - colTop;
          cols.forEach((col, idx) => {
            const cx = 40 + idx * (colW + gap);
            const isHi = Boolean(col.highlight);
            const hdrBg = isHi ? palette.accent : palette.cardHeaderBg;
            const hdrText = isHi ? '#FFFFFF' : palette.cardHeaderText;
            elements.push({
              id: makeCompositeElId(`ch${idx}`),
              type: 'card',
              x: cx,
              y: colTop,
              w: colW,
              h: 46,
              content: col.badge ? `${col.title}  [${col.badge}]` : col.title,
              bgColor: hdrBg,
              borderColor: isHi ? palette.accent : palette.cardBorder,
              borderWidth: 1,
              borderRadius: 8,
              textColor: hdrText,
              fontSize: 14,
              bold: true,
              align: 'center',
              valign: 'middle',
              autoFit: 'normal',
            });
            elements.push({
              id: makeCompositeElId(`cb${idx}`),
              type: 'card',
              x: cx,
              y: colTop + 54,
              w: colW,
              h: colH - 54,
              content:
                col.points.map((pt) => (pt.startsWith('•') ? pt : `• ${pt}`)).join('\n') || '• 暂无要点',
              bgColor: isHi ? palette.highlightBg : palette.cardBg,
              borderColor: isHi ? palette.highlightBorder : palette.cardBorder,
              borderWidth: isHi ? 2 : 1,
              borderRadius: 8,
              textColor: palette.text,
              fontSize: 13,
              align: 'left',
              valign: 'top',
              padding: [12, 14, 12, 14],
              autoFit: 'normal',
            });
          });
          if (op.conclusion) {
            elements.push({
              id: makeCompositeElId('conc'),
              type: 'card',
              x: 40,
              y: 458,
              w: 880,
              h: 58,
              content: op.conclusion,
              bgColor: palette.accentSoft,
              borderColor: palette.accentBorder,
              borderWidth: 1.5,
              borderRadius: 8,
              textColor: palette.accentText,
              fontSize: 13,
              bold: true,
              align: 'left',
              valign: 'middle',
              padding: [8, 14, 8, 14],
              autoFit: 'normal',
            });
          }
          const created = model.addSlide(
            {
              title: op.title,
              background: palette.bg,
              ...(palette.bgGradient ? { backgroundGradient: palette.bgGradient } : {}),
              slideWidth: 960,
              slideHeight: 540,
              notes: op.notes ?? '',
              elements,
            },
            undefined,
            origin,
          );
          touchedSlideIds.add(created.id);
          summaryLines.push(`一键生成多列对比页「${op.title}」（${cols.length} 列）`);
          break;
        }
        case 'build_timeline_slide': {
          const palette = getSlideThemePalette(op.theme ?? 'light');
          const elements: SlideElementData[] = buildCompositeHeaderElements(op.title, op.subtitle, palette);
          const steps = op.steps.slice(0, 6);
          const gap = 28;
          const stepW = Math.floor((880 - gap * (steps.length - 1)) / steps.length);
          const hasAnyMetric = steps.some((s) => Boolean(s.metric));
          const detailH = hasAnyMetric ? 228 : op.footer ? 296 : 316;
          steps.forEach((step, idx) => {
            const sx = 40 + idx * (stepW + gap);
            const stepColor = SLIDE_CHART_PALETTE[idx % SLIDE_CHART_PALETTE.length];
            elements.push({
              id: makeCompositeElId(`chev${idx}`),
              type: 'card',
              shapeKind: 'chevron',
              presetGeom: 'chevron',
              x: sx,
              y: 112,
              w: stepW,
              h: 52,
              content: step.phase,
              bgColor: stepColor,
              textColor: '#FFFFFF',
              fontSize: 13,
              bold: true,
              align: 'center',
              valign: 'middle',
              autoFit: 'normal',
            });
            if (idx < steps.length - 1) {
              elements.push({
                id: makeCompositeElId(`arr${idx}`),
                type: 'line',
                shapeKind: 'line',
                x: sx + stepW + 4,
                y: 137,
                w: gap - 8,
                h: 2,
                content: '',
                borderColor: stepColor,
                borderWidth: 2,
                lineEndArrow: true,
              });
            }
            elements.push({
              id: makeCompositeElId(`det${idx}`),
              type: 'card',
              shapeKind: 'roundRect',
              presetGeom: 'roundRect',
              x: sx,
              y: 180,
              w: stepW,
              h: detailH,
              content: step.detail ? `${step.title}\n\n${step.detail}` : step.title,
              bgColor: palette.cardBg,
              borderColor: stepColor,
              borderWidth: 1.5,
              borderRadius: 10,
              textColor: palette.text,
              fontSize: 12.5,
              align: 'left',
              valign: 'top',
              padding: [12, 12, 12, 12],
              autoFit: 'normal',
            });
            if (step.metric) {
              elements.push({
                id: makeCompositeElId(`met${idx}`),
                type: 'card',
                shapeKind: 'roundRect',
                presetGeom: 'roundRect',
                x: sx,
                y: 420,
                w: stepW,
                h: 52,
                content: step.metric,
                bgColor: palette.accentSoft,
                borderColor: palette.accentBorder,
                borderWidth: 1,
                borderRadius: 8,
                textColor: palette.accentText,
                fontSize: 12.5,
                bold: true,
                align: 'center',
                valign: 'middle',
                autoFit: 'normal',
              });
            }
          });
          if (op.footer) {
            elements.push({
              id: makeCompositeElId('ft'),
              type: 'text',
              x: 40,
              y: 492,
              w: 880,
              h: 26,
              content: op.footer,
              fontSize: 11,
              textColor: palette.muted,
              align: 'left',
              valign: 'middle',
              autoFit: 'normal',
            });
          }
          const created = model.addSlide(
            {
              title: op.title,
              background: palette.bg,
              ...(palette.bgGradient ? { backgroundGradient: palette.bgGradient } : {}),
              slideWidth: 960,
              slideHeight: 540,
              notes: op.notes ?? '',
              elements,
            },
            undefined,
            origin,
          );
          touchedSlideIds.add(created.id);
          summaryLines.push(`一键生成流程时间轴页「${op.title}」（${steps.length} 个阶段）`);
          break;
        }
        case 'build_two_column_slide': {
          const palette = getSlideThemePalette(op.theme ?? 'light');
          const elements: SlideElementData[] = buildCompositeHeaderElements(op.title, op.subtitle, palette);
          const bodyTop = 104;
          const bodyH = op.footer ? 380 : 408;
          elements.push(
            ...buildCompositePanelElements(op.left, { x: 40, y: bodyTop, w: 432, h: bodyH }, palette),
            ...buildCompositePanelElements(op.right, { x: 488, y: bodyTop, w: 432, h: bodyH }, palette),
          );
          if (op.footer) {
            elements.push({
              id: makeCompositeElId('ft'),
              type: 'text',
              x: 40,
              y: 496,
              w: 880,
              h: 24,
              content: op.footer,
              fontSize: 11,
              textColor: palette.muted,
              align: 'left',
              valign: 'middle',
              autoFit: 'normal',
            });
          }
          const created = model.addSlide(
            {
              title: op.title,
              background: palette.bg,
              ...(palette.bgGradient ? { backgroundGradient: palette.bgGradient } : {}),
              slideWidth: 960,
              slideHeight: 540,
              notes: op.notes ?? '',
              elements,
            },
            undefined,
            origin,
          );
          touchedSlideIds.add(created.id);
          summaryLines.push(`一键生成左右双栏页「${op.title}」`);
          break;
        }
        default:
          throw new Error(`不支持的 PPT 操作 op="${String((op as Record<string, unknown>).op)}"`);
      }
    }

    // Safe-Canvas Auto-Healing: promote or remove colliding add_slide bodyText placeholder
    // when later ops in the same batch populate the slide with custom widgets (charts/tables/cards).
    const pagesAfterOps = model.listSlides();
    pagesAfterOps.forEach((page, pageIdx) => {
      const meta = freshSlideBodyMeta.get(page.id);
      if (!meta) return;
      const bodyEl = page.elements.find((e) => e.id === meta.bodyElId);
      if (!bodyEl) return;
      const stats = slideWidgetStats.get(page.id) ?? { charts: 0, tables: 0, cards: 0, shapes: 0 };
      const customWidgets = page.elements.filter(
        (e) =>
          e.id !== bodyEl.id &&
          !e.fromMaster &&
          (e.type === 'chart' || e.type === 'table' || e.type === 'card' || (e.type === 'shape' && e.content.trim())),
      );
      const collides = customWidgets.some((w) => {
        const interW = Math.min(bodyEl.x + bodyEl.w, w.x + w.w) - Math.max(bodyEl.x, w.x);
        const interH = Math.min(bodyEl.y + bodyEl.h, w.y + w.h) - Math.max(bodyEl.y, w.y);
        if (interW <= 8 || interH <= 8) return false;
        const ratio = (interW * interH) / Math.max(1, Math.min(bodyEl.w * bodyEl.h, w.w * w.h));
        return ratio >= 0.15;
      });
      if (!collides) return;
      const isMultiWidget = stats.charts > 0 || stats.tables > 0 || stats.cards + stats.shapes >= 2;
      const isCompactSingleLine = !meta.isMultiLineBullets && bodyEl.content.trim().length <= 100;
      if (!isMultiWidget && !isCompactSingleLine) return;

      const subSlotBusy =
        meta.hasSubtitle ||
        page.elements.some(
          (e) =>
            e.id !== bodyEl.id &&
            !e.id.endsWith('_t') &&
            !e.fromMaster &&
            e.type !== 'line' &&
            e.y < 100 &&
            e.y + e.h > 68,
        );
      if (!subSlotBusy) {
        const compactText = bodyEl.content
          .split(/\r?\n/)
          .map((l) => l.replace(/^[•\-*]\s*/, '').trim())
          .filter(Boolean)
          .join(' · ')
          .slice(0, 100);
        model.updateElement(
          page.id,
          bodyEl.id,
          {
            x: 40,
            y: 70,
            w: 880,
            h: 24,
            fontSize: 13,
            content: compactText || bodyEl.content.trim(),
            textColor: isDarkHexColor(page.background) ? '#CBD5E1' : '#64748B',
          },
          origin,
        );
        warnings.push(
          `画布自愈：第 ${pageIdx + 1} 页 add_slide 的 bodyText 与自定义组件重叠，已自动收拢为紧凑副标题（y=70, h=24）。`,
        );
      } else {
        model.deleteElement(page.id, bodyEl.id, origin);
        warnings.push(
          `画布自愈：第 ${pageIdx + 1} 页 add_slide 的 bodyText 与自定义组件重叠，已自动移除冲突占位框。`,
        );
      }
    });
  }, origin);

  const layoutIssues: string[] = [];
  const finalPages = model.listSlides();
  finalPages.forEach((page, i) => {
    if (!touchedSlideIds.has(page.id)) return;
    const audit = auditSlideLayout(page, i + 1);
    layoutIssues.push(...audit.issues);
    warnings.push(...audit.warnings);
  });

  return { operationsApplied: operations.length, summaryLines, isHighRisk, warnings, layoutIssues };
}

export function applySlideOperations(
  ydoc: Y.Doc,
  operations: SlideToolOperation[],
  opts?: { dryRun?: boolean; origin?: string },
): SuiteBatchResult {
  const dryRun = Boolean(opts?.dryRun);
  const origin = opts?.origin ?? 'ai-agent';
  if (dryRun) {
    const clone = new Y.Doc();
    try {
      const st = Y.encodeStateAsUpdateV2(ydoc);
      if (st.byteLength > 0) Y.applyUpdateV2(clone, st);
      return { dryRun: true, ...executeSlideOpsInternal(clone, operations, origin) };
    } finally {
      clone.destroy();
    }
  }
  return { dryRun: false, ...executeSlideOpsInternal(ydoc, operations, origin) };
}

// ============================================================================
// PDF Operation Normalization, Smart Coordinate Scaling & Batch Execution
// ============================================================================

const PDF_OP_ALIASES: Record<string, PdfToolOperation['op']> = {
  add_note: 'add_note',
  note: 'add_note',
  sticky_note: 'add_note',
  add_sticky_note: 'add_note',
  freetext: 'add_note',
  comment: 'add_note',
  add_comment: 'add_note',
  add_highlight: 'add_highlight',
  highlight: 'add_highlight',
  add_underline: 'add_underline',
  underline: 'add_underline',
  add_strikeout: 'add_strikeout',
  strikeout: 'add_strikeout',
  strikethrough: 'add_strikeout',
  add_strikethrough: 'add_strikeout',
  add_rect: 'add_rect',
  rect: 'add_rect',
  rectangle: 'add_rect',
  box: 'add_rect',
  add_rectangle: 'add_rect',
  add_box: 'add_rect',
  add_stamp: 'add_stamp',
  stamp: 'add_stamp',
};

function parsePdfCoordRaw(v: unknown): { value?: number; fromPercentString: boolean } {
  if (typeof v === 'number' && Number.isFinite(v)) {
    return { value: v, fromPercentString: false };
  }
  if (typeof v === 'string') {
    const s = v.trim();
    if (!s) return { fromPercentString: false };
    if (s.endsWith('%')) {
      const n = Number(s.slice(0, -1).trim());
      if (Number.isFinite(n)) return { value: n / 100, fromPercentString: true };
    }
    const n = Number(s);
    if (Number.isFinite(n)) return { value: n, fromPercentString: false };
  }
  return { fromPercentString: false };
}

function roundPdfCoord(n: number): number {
  return Math.round(n * 10_000) / 10_000;
}

function normalizePdfOpInternal(
  raw: unknown,
  opts?: { allowZeroPage?: boolean },
): { op: PdfToolOperation; rawPage?: number; warnings: string[] } {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    throw new Error('PDF 操作项必须是 JSON 对象');
  }
  const obj = raw as Record<string, unknown>;
  const rawOpName = String(obj.op ?? obj.action ?? obj.type ?? obj.kind ?? '').trim();
  if (!rawOpName) throw new Error('PDF 操作缺少必需字段 "op"');
  const op = PDF_OP_ALIASES[rawOpName.toLowerCase()];
  if (!op) {
    throw new Error(
      `不支持的 PDF 操作 op="${rawOpName}"，可用操作：add_note / add_highlight / add_underline / add_strikeout / add_rect / add_stamp`,
    );
  }

  const warnings: string[] = [];
  const rawPageNum = asFiniteOpt(obj.page ?? obj.pageNumber ?? obj.pageIndex ?? obj.pageNum ?? obj.p);
  const page =
    rawPageNum !== undefined
      ? opts?.allowZeroPage
        ? Math.floor(rawPageNum)
        : Math.max(1, Math.floor(rawPageNum))
      : 1;

  const nestedRect =
    obj.rect && typeof obj.rect === 'object' && !Array.isArray(obj.rect)
      ? (obj.rect as Record<string, unknown>)
      : undefined;

  const rx = parsePdfCoordRaw(obj.x ?? obj.left ?? nestedRect?.x ?? nestedRect?.left);
  const ry = parsePdfCoordRaw(obj.y ?? obj.top ?? nestedRect?.y ?? nestedRect?.top);
  const rw = parsePdfCoordRaw(obj.width ?? obj.w ?? nestedRect?.width ?? nestedRect?.w);
  const rh = parsePdfCoordRaw(obj.height ?? obj.h ?? nestedRect?.height ?? nestedRect?.h);

  const unscaledVals = [rx, ry, rw, rh]
    .filter((c) => c.value !== undefined && !c.fromPercentString)
    .map((c) => c.value as number);
  const maxVal = unscaledVals.length > 0 ? Math.max(...unscaledVals) : 0;

  let xScale = 1;
  let yScale = 1;
  if (maxVal > 100) {
    xScale = 595;
    yScale = 842;
    warnings.push(
      `PDF 坐标疑似为像素/点值（最大值 ${Math.round(maxVal)}），已按 A4 (595×842pt) 自动归一化到 0..1`,
    );
  } else if (maxVal > 1) {
    xScale = 100;
    yScale = 100;
    warnings.push(
      `PDF 坐标疑似为 0..100 百分比数值（最大值 ${maxVal}），已自动除以 100 归一化到 0..1`,
    );
  }

  const resolveCoord = (parsed: { value?: number; fromPercentString: boolean }, scale: number): number | undefined => {
    if (parsed.value === undefined) return undefined;
    return parsed.fromPercentString ? parsed.value : parsed.value / scale;
  };

  let x = resolveCoord(rx, xScale);
  let y = resolveCoord(ry, yScale);
  let width = resolveCoord(rw, xScale);
  let height = resolveCoord(rh, yScale);

  if (x === undefined || !Number.isFinite(x)) x = 0.08;
  if (y === undefined || !Number.isFinite(y)) y = 0.12;
  x = roundPdfCoord(Math.max(0, Math.min(0.95, x)));
  y = roundPdfCoord(Math.max(0, Math.min(0.95, y)));
  if (width !== undefined && Number.isFinite(width)) {
    width = roundPdfCoord(Math.max(0.02, Math.min(1 - x, width)));
  } else {
    width = undefined;
  }
  if (height !== undefined && Number.isFinite(height)) {
    height = roundPdfCoord(Math.max(0.012, Math.min(1 - y, height)));
  } else {
    height = undefined;
  }

  const rawText = obj.text ?? obj.content ?? obj.comment ?? obj.note ?? obj.label;
  const text = typeof rawText === 'string' && rawText.trim() ? rawText.trim() : undefined;
  const rawQuote = obj.textQuote ?? obj.quote ?? obj.selectedText;
  let textQuote: PdfToolOperationBase['textQuote'];
  if (typeof rawQuote === 'string' && rawQuote.trim()) {
    textQuote = rawQuote.trim();
  } else if (rawQuote && typeof rawQuote === 'object' && !Array.isArray(rawQuote)) {
    const q = rawQuote as Record<string, unknown>;
    if (typeof q.exact === 'string' && q.exact.trim()) {
      textQuote = {
        exact: q.exact.trim(),
        ...(typeof q.prefix === 'string' ? { prefix: q.prefix } : {}),
        ...(typeof q.suffix === 'string' ? { suffix: q.suffix } : {}),
      };
    }
  }

  const rawColor = typeof obj.color === 'string' && obj.color.trim() ? obj.color.trim() : undefined;
  const color = rawColor ? (normalizeHexColor(rawColor) ?? rawColor) : undefined;
  const parsedOpacity = parsePdfCoordRaw(obj.opacity);
  const opacity =
    parsedOpacity.value !== undefined
      ? Math.max(0.05, Math.min(1, parsedOpacity.value > 1 ? parsedOpacity.value / 100 : parsedOpacity.value))
      : undefined;
  const strokeWidth = asFiniteOpt(obj.strokeWidth ?? obj.lineWidth);

  if (op === 'add_note') {
    const noteText =
      text ??
      (typeof textQuote === 'string' ? textQuote : textQuote?.exact) ??
      '';
    if (!noteText) {
      throw new Error('add_note 缺少批注文本 "text"');
    }
    return {
      rawPage: rawPageNum !== undefined ? Math.floor(rawPageNum) : undefined,
      warnings,
      op: {
        op: 'add_note',
        page,
        x,
        y,
        ...(width !== undefined ? { width } : {}),
        ...(height !== undefined ? { height } : {}),
        text: noteText,
        ...(textQuote ? { textQuote } : {}),
        ...(color ? { color } : {}),
        ...(opacity !== undefined ? { opacity } : {}),
        ...(strokeWidth !== undefined ? { strokeWidth } : {}),
      },
    };
  }

  return {
    rawPage: rawPageNum !== undefined ? Math.floor(rawPageNum) : undefined,
    warnings,
    op: {
      op,
      page,
      x,
      y,
      ...(width !== undefined ? { width } : {}),
      ...(height !== undefined ? { height } : {}),
      ...(text ? { text } : {}),
      ...(textQuote ? { textQuote } : {}),
      ...(color ? { color } : {}),
      ...(opacity !== undefined ? { opacity } : {}),
      ...(strokeWidth !== undefined ? { strokeWidth } : {}),
    },
  };
}

/**
 * Normalizes a single PDF annotation operation (handling op aliases, field aliases,
 * and automatic 0..1 / percent / A4-point coordinate normalization).
 */
export function normalizePdfOperation(raw: unknown): PdfToolOperation {
  return normalizePdfOpInternal(raw, { allowZeroPage: false }).op;
}

/**
 * Batch-normalizes PDF annotation operations with:
 * - 0-based page detection (shifts entire batch +1 when any op uses page=0)
 * - Smart coordinate scale detection (0..1, %, 0..100, A4 pt 595x842)
 * - Automatic vertical stagger (+0.085) when multiple annotations collide on the same (page, x, y)
 */
export function normalizePdfOperationsBatch(rawOps: unknown[]): {
  operations: PdfToolOperation[];
  warnings: string[];
} {
  if (!Array.isArray(rawOps)) {
    throw new Error('pdfOperations 必须为数组');
  }
  const warningSet = new Set<string>();
  const parsed = rawOps.map((item) => normalizePdfOpInternal(item, { allowZeroPage: true }));
  const hasZeroPage = parsed.some((p) => p.rawPage === 0);
  if (hasZeroPage) {
    warningSet.add('检测到 0-based PDF 页码（page=0），已自动将批次中所有页码平移 +1 为 1-based');
  }

  const occupiedByPage = new Map<number, Array<{ x: number; y: number }>>();
  const operations: PdfToolOperation[] = [];
  let staggeredCount = 0;

  for (const item of parsed) {
    for (const w of item.warnings) warningSet.add(w);
    const nextOp: PdfToolOperation = { ...item.op };
    if (hasZeroPage && item.rawPage !== undefined && item.rawPage >= 0) {
      nextOp.page = item.rawPage + 1;
    } else {
      nextOp.page = Math.max(1, nextOp.page);
    }

    const placed = occupiedByPage.get(nextOp.page) ?? [];
    let guard = 0;
    while (
      placed.some((pt) => Math.abs(pt.x - nextOp.x) < 0.015 && Math.abs(pt.y - nextOp.y) < 0.015) &&
      guard < 20
    ) {
      let nextY = roundPdfCoord(nextOp.y + 0.085);
      if (nextY > 0.88) {
        nextY = 0.12;
        nextOp.x = roundPdfCoord(Math.min(0.75, nextOp.x + 0.24));
      }
      nextOp.y = Math.min(0.92, nextY);
      staggeredCount++;
      guard++;
    }
    placed.push({ x: nextOp.x, y: nextOp.y });
    occupiedByPage.set(nextOp.page, placed);
    operations.push(nextOp);
  }

  if (staggeredCount > 0) {
    warningSet.add('检测到多条 PDF 批注重叠在同一坐标，已自动沿纵轴错峰排布（+0.085）以避免遮挡');
  }

  return {
    operations,
    warnings: Array.from(warningSet),
  };
}

export function applyPdfOperations(
  ydoc: Y.Doc,
  rawOperations: PdfToolOperation[],
  opts: { authorId: string; authorName: string; dryRun?: boolean; origin?: string },
): SuiteBatchResult {
  if (!Array.isArray(rawOperations) || rawOperations.length === 0) {
    throw new Error('pdfOperations 必须为非空数组');
  }
  const { operations, warnings } = normalizePdfOperationsBatch(rawOperations);
  const opToKind: Record<PdfToolOperation['op'], PdfToolAnnotationKind> = {
    add_note: 'note',
    add_highlight: 'highlight',
    add_underline: 'underline',
    add_strikeout: 'strikeout',
    add_rect: 'rect',
    add_stamp: 'stamp',
  };

  const run = (targetDoc: Y.Doc) => {
    const summaryLines: string[] = [];
    targetDoc.transact(() => {
      for (const op of operations) {
        const res = applyPdfToolAnnotation(targetDoc, {
          kind: opToKind[op.op],
          page: op.page,
          x: op.x,
          y: op.y,
          width: op.width,
          height: op.height,
          text: op.text,
          textQuote: op.textQuote,
          color: op.color,
          opacity: op.opacity,
          strokeWidth: op.strokeWidth,
          authorId: opts.authorId,
          authorName: opts.authorName,
          origin: opts.origin ?? 'ai-agent',
        });
        summaryLines.push(res.summary);
      }
    }, opts.origin ?? 'ai-agent');
    return {
      operationsApplied: operations.length,
      summaryLines,
      isHighRisk: false,
      ...(warnings.length > 0 ? { warnings } : {}),
    };
  };

  if (opts.dryRun) {
    const clone = new Y.Doc();
    try {
      const st = Y.encodeStateAsUpdateV2(ydoc);
      if (st.byteLength > 0) Y.applyUpdateV2(clone, st);
      return { dryRun: true, ...run(clone) };
    } finally {
      clone.destroy();
    }
  }
  return { dryRun: false, ...run(ydoc) };
}
