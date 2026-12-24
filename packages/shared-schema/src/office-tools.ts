import * as Y from 'yjs';
import {
  type SheetCellData,
  type SlideElementData,
  YDOC_ROOTS,
} from './types.js';
import {
  type SheetSnapshotView,
  UniverYjsModel,
  type WorkbookSnapshotView,
} from './univer-bridge.js';
import { SlidesYjsModel } from './slide-bridge.js';
import { PdfYjsModel } from './pdf-bridge.js';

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

export function colLettersToIndex(letters: string): number {
  const clean = letters.trim().toUpperCase();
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
  const trimmed = ref.trim();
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
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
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
    // Avoid matching mid-identifier (e.g. "LOG10" or "SUMIF" or "Sheet1")
    const prev = i > 0 ? formula[i - 1] : '';
    const isBoundary = !/[A-Za-z0-9_.]/.test(prev);
    if (isBoundary) {
      const sub = formula.slice(i);
      const m = sub.match(/^(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/);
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

function normalizeHexColor(raw?: string): string | undefined {
  if (!raw || typeof raw !== 'string') return undefined;
  const clean = raw.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  return undefined;
}

function compileStylePatchToUniver(
  existing: Record<string, unknown> | undefined,
  patch: SheetCellStylePatch,
): Record<string, unknown> {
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

const MAX_CELLS_PER_BATCH = 5_000;

function executeSheetOpsInternal(
  targetDoc: Y.Doc,
  operations: SheetToolOperation[],
  origin: string,
): Omit<SheetBatchApplyResult, 'dryRun'> {
  if (!Array.isArray(operations) || operations.length === 0) {
    throw new Error('operations must be a non-empty array');
  }
  if (operations.length > 50) {
    throw new Error('Maximum 50 operations per batch');
  }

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
              } else if (typeof raw === 'string' && raw.trim().startsWith('=')) {
                const formula = raw.trim();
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
          const baseFormula = (op.formula?.trim() || existingFormula?.trim() || '').trim();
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
          model.insertSheet({ name, index: op.index }, origin);
          summaryLines.push(`新建工作表「${name}」`);
          break;
        }

        case 'rename_sheet': {
          const sheet = resolveSheetFromSnapshot(wb, op.sheetName);
          const nextName = op.newName.trim().slice(0, 31);
          if (!nextName) throw new Error('新工作表名称不能为空');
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

        default: {
          throw new Error(`Unsupported sheet operation: ${String((op as Record<string, unknown>).op)}`);
        }
      }
    }
  }, origin);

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
  // Lightweight safe inline parser for **bold**, *italic*, `code`, [label](href)
  // Track offset manually so unattached Y.XmlText never triggers Yjs "Add Yjs type to a document before reading data" warnings.
  const tokenRe = /(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`|\[[^\]]+\]\([^)]+\))/g;
  let lastIdx = 0;
  let cursor = 0;
  let prevHadMarks = false;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(line)) !== null) {
    if (m.index > lastIdx) {
      const plain = line.slice(lastIdx, m.index);
      xmlText.insert(
        cursor,
        plain,
        prevHadMarks ? { bold: null, italic: null, code: null, link: null } : undefined,
      );
      cursor += plain.length;
      prevHadMarks = false;
    }
    const tok = m[0];
    if (tok.startsWith('**') && tok.endsWith('**')) {
      const body = tok.slice(2, -2);
      xmlText.insert(cursor, body, { bold: {}, italic: null, code: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else if (tok.startsWith('*') && tok.endsWith('*')) {
      const body = tok.slice(1, -1);
      xmlText.insert(cursor, body, { italic: {}, bold: null, code: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else if (tok.startsWith('`') && tok.endsWith('`')) {
      const body = tok.slice(1, -1);
      xmlText.insert(cursor, body, { code: {}, bold: null, italic: null, link: null });
      cursor += body.length;
      prevHadMarks = true;
    } else {
      const lm = tok.match(/^\[([^\]]+)\]\(([^)]+)\)$/);
      if (lm) {
        xmlText.insert(cursor, lm[1], {
          link: { href: lm[2].trim(), target: '_blank' },
          bold: null,
          italic: null,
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
    xmlText.insert(
      cursor,
      tail,
      prevHadMarks ? { bold: null, italic: null, code: null, link: null } : undefined,
    );
  }
}

function buildProseMirrorNodesFromMarkdown(markdown: string): Y.XmlElement[] {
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
    // Bullet list
    if (/^[-*+]\s+/.test(trimmed)) {
      const list = new Y.XmlElement('bulletList');
      const items: Y.XmlElement[] = [];
      while (i < lines.length && /^\s*[-*+]\s+/.test(lines[i])) {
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
    // Blockquote
    if (trimmed.startsWith('> ')) {
      const bq = new Y.XmlElement('blockquote');
      const p = new Y.XmlElement('paragraph');
      const xt = new Y.XmlText();
      appendInlineMarkdownToXmlText(xt, trimmed.slice(2).trim());
      p.insert(0, [xt]);
      bq.insert(0, [p]);
      nodes.push(bq);
      i++;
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
      const needle = opts.headingMatch.trim().toLowerCase();
      let insertAt = frag.length;
      for (let i = 0; i < frag.length; i++) {
        const child = frag.get(i);
        if (child instanceof Y.XmlElement && child.nodeName === 'heading') {
          let headingText = '';
          for (let j = 0; j < child.length; j++) {
            const sub = child.get(j);
            if (sub instanceof Y.XmlText) headingText += sub.toString();
          }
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

export function applySlideToolEdit(
  ydoc: Y.Doc,
  opts: {
    action: 'add_slide' | 'add_text' | 'update_notes';
    slideIndex?: number; // 1-based
    title?: string;
    bodyText?: string;
    notes?: string;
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
    const elements: SlideElementData[] = [];
    if (opts.title?.trim()) {
      elements.push({
        id: `el_${Date.now().toString(36)}_t`,
        type: 'title',
        x: 64,
        y: 48,
        w: 832,
        h: 72,
        content: opts.title.trim(),
        fontSize: 32,
        bold: true,
        textColor: '#0F172A',
      });
    }
    if (opts.bodyText?.trim()) {
      elements.push({
        id: `el_${Date.now().toString(36)}_b`,
        type: 'text',
        x: 64,
        y: 140,
        w: 832,
        h: 320,
        content: opts.bodyText.trim(),
        fontSize: 18,
        textColor: '#334155',
      });
    }
    const created = model.addSlide(
      {
        title: opts.title?.trim() || '新建幻灯片',
        background: '#FFFFFF',
        notes: opts.notes?.trim() ?? '',
        ...(elements.length > 0 ? { elements } : {}),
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

export function applyPdfToolAnnotation(
  ydoc: Y.Doc,
  opts: {
    kind: 'highlight' | 'note';
    page: number; // 1-based
    x: number; // normalized 0..1
    y: number; // normalized 0..1
    width?: number;
    height?: number;
    text?: string;
    color?: string;
    authorId: string;
    authorName: string;
    origin?: string;
  },
): { annotationId: string; summary: string } {
  const model = new PdfYjsModel(ydoc);
  const page = Math.max(1, Math.floor(opts.page));
  const x = Math.max(0, Math.min(0.95, opts.x));
  const y = Math.max(0, Math.min(0.95, opts.y));
  const color = opts.color?.trim() || (opts.kind === 'highlight' ? '#FDE047' : '#FEF08A');
  const now = Date.now();
  const id = `ann_${now.toString(36)}_${Math.random().toString(36).slice(2, 7)}`;

  model.upsertAnnotation(
    {
      id,
      pageNumber: page,
      type: opts.kind === 'highlight' ? 'highlight' : 'freetext',
      rects: [
        {
          x,
          y,
          w: Math.max(0.05, Math.min(1 - x, opts.width ?? (opts.kind === 'highlight' ? 0.35 : 0.22))),
          h: Math.max(0.015, Math.min(1 - y, opts.height ?? (opts.kind === 'highlight' ? 0.03 : 0.08))),
        },
      ],
      style: {
        color,
        opacity: opts.kind === 'highlight' ? 0.38 : 0.92,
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
    summary: `在第 ${page} 页添加 PDF ${opts.kind === 'highlight' ? '高亮' : '审阅便利贴'}`,
  };
}
