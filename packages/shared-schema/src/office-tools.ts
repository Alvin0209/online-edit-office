import * as Y from 'yjs';
import {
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

/**
 * Automatically wraps unquoted sheet names containing CJK or spaces before `!` in single quotes
 * (e.g. `=利润表!C4` -> `='利润表'!C4`) so Univer's formula engine never throws `#NAME?`.
 */
export function sanitizeExcelFormulaSheetRefs(formula: string, knownSheetNames: string[]): string {
  if (!formula.startsWith('=') || !formula.includes('!')) return formula;
  let out = formula;
  // Sort longest names first so partial matches don't collide
  const sorted = [...knownSheetNames]
    .filter((n) => n && (/[^A-Za-z0-9_]/.test(n) || /^\d/.test(n)))
    .sort((a, b) => b.length - a.length);
  for (const name of sorted) {
    const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    // Match `name!` not already preceded by a single quote
    const re = new RegExp(`(?<![A-Za-z0-9_'])${escaped}!`, 'g');
    const quoted = `'${name.replace(/'/g, "''")}'!`;
    out = out.replace(re, quoted);
  }
  return out;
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

/**
 * Normalizes common LLM field aliases into canonical SheetToolOperation shapes
 * and emits crystal-clear actionable errors when required parameters are missing.
 */
export function normalizeSheetOperation(rawOp: unknown): SheetToolOperation {
  if (!rawOp || typeof rawOp !== 'object' || Array.isArray(rawOp)) {
    throw new Error('操作项必须是 JSON 对象，且包含 "op" 字段');
  }
  const r = rawOp as Record<string, unknown>;
  const op = typeof r.op === 'string' ? r.op.trim() : '';
  if (!op) throw new Error('缺少必需字段 "op"');

  const str = (...keys: string[]): string | undefined => {
    for (const k of keys) {
      const v = r[k];
      if (typeof v === 'string' && v.trim()) return v.trim();
    }
    return undefined;
  };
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
      const rawRef = str('startCell', 'cell', 'range', 'targetRange');
      if (!rawRef) {
        throw new Error('write_range 缺少 "startCell"（例如 "A1"）');
      }
      // If LLM passed a range like "A1:C4" or "'Sheet1'!A1:C4", extract top-left cell
      const parsed = parseA1Range(rawRef);
      const startCell = formatA1Cell(parsed.startRow, parsed.startCol);
      const sheetName = parsed.sheetName ?? str('sheetName', 'sheet');
      const rawValues = r.values ?? r.rows ?? r.data;
      if (!Array.isArray(rawValues) || rawValues.length === 0) {
        throw new Error('write_range 缺少非空二维数组 "values"（例如 [["标题", "金额"], ["收入", 100]]）');
      }
      const values = Array.isArray(rawValues[0])
        ? (rawValues as Array<Array<string | number | boolean | null>>)
        : [rawValues as Array<string | number | boolean | null>];
      return { op: 'write_range', ...(sheetName ? { sheetName } : {}), startCell, values };
    }

    case 'fill_formula': {
      const sourceCell = str('sourceCell', 'startCell', 'cell');
      const targetRange = str('targetRange', 'range');
      if (!sourceCell || !targetRange) {
        throw new Error('fill_formula 需要 "sourceCell"（如 "E2"）和 "targetRange"（如 "E2:E20"）');
      }
      const formula = str('formula');
      const sheetName = str('sheetName', 'sheet');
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
      const sheetName = str('sheetName', 'sheet');
      return {
        op: 'clear_range',
        ...(sheetName ? { sheetName } : {}),
        range,
        ...(r.clearStyles !== undefined ? { clearStyles: Boolean(r.clearStyles) } : {}),
      };
    }

    case 'format_range': {
      const range = str('range', 'cell', 'targetRange');
      if (!range) throw new Error('format_range 缺少 "range"（如 "A1:E1"）');
      const style = (r.style && typeof r.style === 'object' ? r.style : {}) as SheetCellStylePatch;
      const sheetName = str('sheetName', 'sheet');
      return { op: 'format_range', ...(sheetName ? { sheetName } : {}), range, style };
    }

    case 'insert_rows':
    case 'delete_rows': {
      const atRow = num('atRow', 'row', 'startRow', 'index');
      if (atRow === undefined || atRow < 1) {
        throw new Error(`${op} 缺少 1-based 行号 "atRow"（如 5）`);
      }
      const count = num('count') ?? 1;
      const sheetName = str('sheetName', 'sheet');
      return { op, ...(sheetName ? { sheetName } : {}), atRow, count };
    }

    case 'insert_cols':
    case 'delete_cols': {
      const atCol = str('atCol', 'col', 'column');
      if (!atCol) throw new Error(`${op} 缺少列字母 "atCol"（如 "C"）`);
      const count = num('count') ?? 1;
      const sheetName = str('sheetName', 'sheet');
      return { op, ...(sheetName ? { sheetName } : {}), atCol, count };
    }

    case 'merge_cells':
    case 'unmerge_cells': {
      const range = str('range', 'cells', 'targetRange');
      if (!range) throw new Error(`${op} 缺少 "range"（如 "A1:E1"）`);
      const sheetName = str('sheetName', 'sheet');
      return { op, ...(sheetName ? { sheetName } : {}), range };
    }

    case 'set_column_width': {
      const range = str('range', 'col', 'column', 'columns');
      const width = num('width', 'w');
      if (!range || width === undefined) {
        throw new Error('set_column_width 需要 "range"（如 "A:E"）和 "width"（如 160）');
      }
      const sheetName = str('sheetName', 'sheet');
      return { op: 'set_column_width', ...(sheetName ? { sheetName } : {}), range, width };
    }

    case 'set_row_height': {
      const startRow = num('startRow', 'row', 'atRow');
      const endRow = num('endRow');
      const height = num('height', 'h');
      if (startRow === undefined || height === undefined) {
        throw new Error('set_row_height 需要 "startRow"（1-based）和 "height"（如 32）');
      }
      const sheetName = str('sheetName', 'sheet');
      return {
        op: 'set_row_height',
        ...(sheetName ? { sheetName } : {}),
        startRow,
        ...(endRow !== undefined ? { endRow } : {}),
        height,
      };
    }

    case 'set_freeze': {
      const sheetName = str('sheetName', 'sheet');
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
      const name = str('name', 'sheetName', 'title', 'newName');
      if (!name) throw new Error('create_sheet 缺少工作表名 "name"（例如 "财务摘要"）');
      const index = num('index');
      return { op: 'create_sheet', name, ...(index !== undefined ? { index } : {}) };
    }

    case 'rename_sheet': {
      const sheetName = str('sheetName', 'oldName', 'fromName', 'sheet') ?? '';
      const newName = str('newName', 'name', 'toName', 'title');
      if (!newName) {
        throw new Error('rename_sheet 缺少新工作表名 "newName"（例如 "利润表2026"）');
      }
      return { op: 'rename_sheet', sheetName, newName };
    }

    case 'delete_sheet': {
      const sheetName = str('sheetName', 'name', 'sheet');
      if (!sheetName) throw new Error('delete_sheet 缺少 "sheetName"');
      return { op: 'delete_sheet', sheetName };
    }

    case 'sort_range': {
      const range = str('range', 'targetRange');
      const sortByCol = str('sortByCol', 'column', 'col');
      if (!range || !sortByCol) {
        throw new Error('sort_range 需要 "range"（如 "A1:E20"）和 "sortByCol"（如 "C"）');
      }
      const sheetName = str('sheetName', 'sheet');
      const order = r.order === 'desc' ? 'desc' : 'asc';
      return {
        op: 'sort_range',
        ...(sheetName ? { sheetName } : {}),
        range,
        sortByCol,
        order,
        hasHeader: r.hasHeader !== false,
      };
    }

    case 'deduplicate_rows': {
      const range = str('range', 'targetRange');
      if (!range) throw new Error('deduplicate_rows 需要 "range"（如 "A1:E20"）');
      const sheetName = str('sheetName', 'sheet');
      const keyCols = Array.isArray(r.keyCols)
        ? r.keyCols.filter((k): k is string => typeof k === 'string' && k.trim().length > 0)
        : undefined;
      return {
        op: 'deduplicate_rows',
        ...(sheetName ? { sheetName } : {}),
        range,
        ...(keyCols && keyCols.length > 0 ? { keyCols } : {}),
        hasHeader: r.hasHeader !== false,
      };
    }

    case 'create_summary_sheet': {
      const sourceSheetName = str('sourceSheetName', 'sheetName', 'sourceSheet');
      const targetSheetName = str('targetSheetName', 'name', 'targetSheet') ?? '智能汇总';
      const groupByCol = str('groupByCol', 'groupCol', 'groupBy');
      const rawValCols = r.valueCols ?? r.sumCols ?? r.metricsCols;
      const valueCols = Array.isArray(rawValCols)
        ? rawValCols.filter((c): c is string => typeof c === 'string' && c.trim().length > 0)
        : typeof rawValCols === 'string' && rawValCols.trim()
          ? [rawValCols.trim()]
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
        groupByCol,
        valueCols,
        aggregation: agg,
        ...(headerRow !== undefined ? { headerRow } : {}),
      };
    }

    case 'add_chart': {
      const sheetName = str('sheetName', 'sheet');
      const chartType = normalizeChartType(r.chartType ?? r.type ?? r.kind);
      const title = str('title', 'name', 'chartTitle') ?? '数据图表';
      const subtitle = str('subtitle');
      const dataRange = str('dataRange', 'range', 'sourceRange');
      const categoriesRange = str('categoriesRange', 'xRange', 'labelsRange', 'categories');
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
        ...(anchorCell ? { anchorCell } : {}),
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
      const sheetName = str('sheetName', 'sheet');
      const chartType = r.chartType !== undefined || r.type !== undefined
        ? normalizeChartType(r.chartType ?? r.type)
        : undefined;
      const title = str('title', 'newTitle');
      const subtitle = str('subtitle');
      const dataRange = str('dataRange', 'range');
      const categoriesRange = str('categoriesRange', 'xRange');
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
        ...(anchorCell ? { anchorCell } : {}),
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
      const sheetName = str('sheetName', 'sheet');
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
      const sheetName = str('sheetName', 'sheet');
      const range = str('range');
      return {
        op: 'auto_fit',
        ...(sheetName ? { sheetName } : {}),
        ...(range ? { range } : {}),
        ...(r.columns !== undefined ? { columns: Boolean(r.columns) } : {}),
        ...(r.rows !== undefined ? { rows: Boolean(r.rows) } : {}),
      };
    }

    case 'set_filter': {
      const sheetName = str('sheetName', 'sheet');
      const range = str('range', 'targetRange');
      const clear = Boolean(r.clear) || !range;
      return {
        op: 'set_filter',
        ...(sheetName ? { sheetName } : {}),
        ...(range ? { range } : {}),
        clear,
      };
    }

    case 'add_conditional_format': {
      const sheetName = str('sheetName', 'sheet');
      const range = str('range', 'targetRange');
      if (!range) throw new Error('add_conditional_format 缺少 "range"（如 "B5:E25"）');
      const rawType = String(r.ruleType ?? r.type ?? 'dataBar').trim();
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
        range,
        ruleType,
        ...(value !== undefined ? { value } : {}),
        ...(value2 !== undefined ? { value2 } : {}),
        ...(str('bgColor') ? { bgColor: str('bgColor') } : {}),
        ...(str('textColor') ? { textColor: str('textColor') } : {}),
        ...(str('positiveColor') ? { positiveColor: str('positiveColor') } : {}),
        ...(str('negativeColor') ? { negativeColor: str('negativeColor') } : {}),
        ...(str('minColor') ? { minColor: str('minColor') } : {}),
        ...(str('midColor') ? { midColor: str('midColor') } : {}),
        ...(str('maxColor') ? { maxColor: str('maxColor') } : {}),
      };
    }

    case 'set_cell_note': {
      const sheetName = str('sheetName', 'sheet');
      const cell = str('cell', 'ref', 'startCell');
      if (!cell) throw new Error('set_cell_note 缺少单元格坐标 "cell"（如 "D30"）');
      const note = typeof r.note === 'string' ? r.note : typeof r.comment === 'string' ? r.comment : '';
      return {
        op: 'set_cell_note',
        ...(sheetName ? { sheetName } : {}),
        cell,
        note,
      };
    }

    default:
      throw new Error(`不支持的表格操作 op="${op}"`);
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
              } else if (typeof raw === 'string' && raw.trim().startsWith('=')) {
                const knownSheetNames = wb.sheetOrder
                  .map((id) => wb.sheets[id]?.name)
                  .filter((n): n is string => Boolean(n));
                const formula = sanitizeExcelFormulaSheetRefs(raw.trim(), knownSheetNames);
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
          const baseFormula = sanitizeExcelFormulaSheetRefs(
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
          // Validate A1 ranges so broken chart references are caught at dry-run
          if (op.dataRange) parseA1Range(op.dataRange);
          if (op.categoriesRange) parseA1Range(op.categoriesRange);
          if (op.series) {
            for (const s of op.series) parseA1Range(s.valuesRange);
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

        default: {
          throw new Error(`Unsupported sheet operation: ${String((op as Record<string, unknown>).op)}`);
        }
      }
    }
  }, origin);

  // Static Formula Pitfall Guard: detect `#VALUE!` trap where a formula returns a string placeholder
  // like `IFERROR(..., "-")` and a downstream formula performs arithmetic on that cell!
  const postWb = model.toWorkbookSnapshot();
  for (const sid of postWb.sheetOrder) {
    const sh = postWb.sheets[sid];
    if (!sh) continue;
    const stringFallbackRefs = new Set<string>();
    const formulas: Array<{ ref: string; formula: string }> = [];
    for (const [rKey, cols] of Object.entries(sh.cellData)) {
      const r = Number(rKey);
      for (const [cKey, cell] of Object.entries(cols)) {
        if (typeof cell.f !== 'string' || !cell.f.trim()) continue;
        const ref = formatA1Cell(r, Number(cKey));
        const f = cell.f.trim();
        formulas.push({ ref, formula: f });
        if (/(?:IFERROR|IFNA|IF)\s*\([^)]*,\s*"[^"]*"\s*\)/i.test(f)) {
          stringFallbackRefs.add(ref);
        }
      }
    }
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
  | { op: 'insert_table'; headers: string[]; rows: string[][] }
  | { op: 'generate_toc' }
  | { op: 'cleanup_empty_lines' };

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
      x: number;
      y: number;
      w: number;
      h: number;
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
      x: number;
      y: number;
      w: number;
      h: number;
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
      x: number;
      y: number;
      w: number;
      h: number;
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
      x: number;
      y: number;
      w: number;
      h: number;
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
  | { op: 'delete_slide'; slideIndex: number };

export type PdfToolOperation =
  | {
      op: 'add_note';
      page: number;
      x: number;
      y: number;
      text: string;
      color?: string;
    }
  | {
      op: 'add_highlight';
      page: number;
      x: number;
      y: number;
      width?: number;
      height?: number;
      text?: string;
      color?: string;
    };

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
      applyWordOperations(clone, batch.wordOps, { origin });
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

function buildProseMirrorTableNode(headers: string[], rows: string[][]): Y.XmlElement {
  const table = new Y.XmlElement('table');
  const allRows: Array<{ cells: string[]; isHeader: boolean }> = [];
  if (headers.length > 0) allRows.push({ cells: headers, isHeader: true });
  for (const r of rows) {
    if (Array.isArray(r)) allRows.push({ cells: r.map((v) => String(v ?? '')), isHeader: false });
  }
  const colCount = Math.max(1, ...allRows.map((r) => r.cells.length));
  const rowNodes = allRows.map(({ cells, isHeader }) => {
    const tr = new Y.XmlElement('tableRow');
    const cellNodes: Y.XmlElement[] = [];
    for (let c = 0; c < colCount; c++) {
      const cellEl = new Y.XmlElement(isHeader ? 'tableHeader' : 'tableCell');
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

function walkXmlTextNodes(node: Y.XmlFragment | Y.XmlElement, visitor: (xt: Y.XmlText) => void): void {
  for (let i = 0; i < node.length; i++) {
    const child = node.get(i);
    if (child instanceof Y.XmlText) visitor(child);
    else if (child instanceof Y.XmlElement) walkXmlTextNodes(child, visitor);
  }
}

function executeWordOpsInternal(
  ydoc: Y.Doc,
  operations: WordToolOperation[],
  origin: string,
): Omit<SuiteBatchResult, 'dryRun'> {
  if (!Array.isArray(operations) || operations.length === 0) {
    throw new Error('wordOperations 必须为非空数组');
  }
  const summaryLines: string[] = [];
  let isHighRisk = false;

  ydoc.transact(() => {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    for (const op of operations) {
      if (!op || typeof op !== 'object') throw new Error('无效的 Word 操作对象');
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
          const res = applyWordMarkdownEdit(ydoc, {
            mode: 'insert_after_heading',
            headingMatch: String(op.headingMatch ?? ''),
            markdown: String(op.markdown ?? ''),
            origin,
          });
          summaryLines.push(
            `在章节「${res.matchedHeading ?? op.headingMatch}」后插入 ${res.blocksInserted} 个内容块`,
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
          const needle = String(op.find ?? '');
          const replacement = String(op.replace ?? '');
          if (!needle) throw new Error('find_replace 缺少查找文本 "find"');
          let count = 0;
          const replaceAll = op.replaceAll !== false;
          walkXmlTextNodes(frag, (xt) => {
            if (!replaceAll && count > 0) return;
            const current = xt.toString();
            let searchFrom = 0;
            let offsetDelta = 0;
            while (true) {
              const idx = current.indexOf(needle, searchFrom);
              if (idx < 0) break;
              xt.delete(idx + offsetDelta, needle.length);
              if (replacement) xt.insert(idx + offsetDelta, replacement);
              offsetDelta += replacement.length - needle.length;
              searchFrom = idx + needle.length;
              count++;
              if (!replaceAll) break;
            }
          });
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
          const tbl = buildProseMirrorTableNode(headers, rows);
          frag.insert(frag.length, [tbl]);
          summaryLines.push(`插入 ${rows.length + (headers.length > 0 ? 1 : 0)} 行原生 Word 表格`);
          break;
        }
        case 'generate_toc': {
          const headings: Array<{ level: number; text: string }> = [];
          for (let i = 0; i < frag.length; i++) {
            const node = frag.get(i);
            if (node instanceof Y.XmlElement && node.nodeName === 'heading') {
              let collected = '';
              for (let j = 0; j < node.length; j++) {
                const ch = node.get(j);
                if (ch instanceof Y.XmlText) collected += ch.toString();
              }
              if (collected.trim()) {
                headings.push({ level: Number(node.getAttribute('level') ?? 1) || 1, text: collected.trim() });
              }
            }
          }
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
              let txt = '';
              for (let j = 0; j < node.length; j++) {
                const ch = node.get(j);
                if (ch instanceof Y.XmlText) txt += ch.toString();
              }
              if (!txt.trim()) {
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

  return { operationsApplied: operations.length, summaryLines, isHighRisk };
}

export function applyWordOperations(
  ydoc: Y.Doc,
  operations: WordToolOperation[],
  opts?: { dryRun?: boolean; origin?: string },
): SuiteBatchResult {
  const dryRun = Boolean(opts?.dryRun);
  const origin = opts?.origin ?? 'ai-agent';
  if (dryRun) {
    const clone = new Y.Doc();
    try {
      const st = Y.encodeStateAsUpdateV2(ydoc);
      if (st.byteLength > 0) Y.applyUpdateV2(clone, st);
      return { dryRun: true, ...executeWordOpsInternal(clone, operations, origin) };
    } finally {
      clone.destroy();
    }
  }
  return { dryRun: false, ...executeWordOpsInternal(ydoc, operations, origin) };
}

const SLIDE_CHART_PALETTE = ['#2563EB', '#059669', '#EA580C', '#7C3AED', '#0891B2', '#D97706', '#DC2626'];

function normalizeChartTypeAlias(raw: unknown): SlideChartData['chartType'] {
  const s = String(raw ?? 'col').trim().toLowerCase();
  if (s === 'column' || s === 'col' || s === 'stacked_column' || s === 'combo') return 'col';
  if (s === 'bar' || s === 'horizontal_bar') return 'bar';
  if (s === 'line') return 'line';
  if (s === 'area') return 'area';
  if (s === 'pie') return 'pie';
  if (s === 'doughnut' || s === 'donut') return 'doughnut';
  return 'col';
}

function asFiniteOpt(v: unknown): number | undefined {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'string' && v.trim() !== '') {
    const n = Number(v);
    if (Number.isFinite(n)) return n;
  }
  return undefined;
}

/**
 * Tolerantly normalizes LLM-generated SlideToolOperation payloads (handling common aliases
 * like width/height, column->col, donut->doughnut, labels->categories, text->content).
 */
export function normalizeSlideOperation(raw: unknown): SlideToolOperation {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    throw new Error('PPT 操作项必须为 JSON 对象');
  }
  const obj = raw as Record<string, unknown>;
  const op = String(obj.op ?? obj.action ?? '').trim();
  const w = asFiniteOpt(obj.w ?? obj.width);
  const h = asFiniteOpt(obj.h ?? obj.height);
  const x = asFiniteOpt(obj.x);
  const y = asFiniteOpt(obj.y);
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
          ? { background: String(obj.background ?? obj.bgColor) }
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
        ...(typeof obj.notes === 'string' ? { notes: obj.notes } : {}),
        ...(typeof (obj.background ?? obj.bgColor) === 'string'
          ? { background: String(obj.background ?? obj.bgColor) }
          : {}),
        ...(typeof obj.backgroundGradient === 'string' ? { backgroundGradient: obj.backgroundGradient } : {}),
      };
    case 'add_element': {
      const rawType = String(obj.elementType ?? obj.type ?? 'text').trim();
      const elementType: 'title' | 'text' | 'card' =
        rawType === 'title' || rawType === 'card' ? rawType : 'text';
      return {
        op: 'add_element',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        elementType,
        content: String(obj.content ?? obj.text ?? ''),
        ...(Array.isArray(obj.paragraphs) ? { paragraphs: obj.paragraphs as SlideParagraph[] } : {}),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(w !== undefined ? { w } : {}),
        ...(h !== undefined ? { h } : {}),
        ...(typeof (obj.bgColor ?? obj.backgroundColor) === 'string'
          ? { bgColor: String(obj.bgColor ?? obj.backgroundColor) }
          : {}),
        ...(typeof obj.bgGradient === 'string' ? { bgGradient: obj.bgGradient } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: obj.borderColor } : {}),
        ...(asFiniteOpt(obj.borderWidth) !== undefined ? { borderWidth: asFiniteOpt(obj.borderWidth) } : {}),
        ...(asFiniteOpt(obj.borderRadius) !== undefined ? { borderRadius: asFiniteOpt(obj.borderRadius) } : {}),
        ...(typeof (obj.textColor ?? obj.color) === 'string'
          ? { textColor: String(obj.textColor ?? obj.color) }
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
            const n = Number(v);
            return Number.isFinite(n) ? n : 0;
          }),
          ...(typeof s.color === 'string' ? { color: s.color } : {}),
          ...(Array.isArray(s.pointColors)
            ? { pointColors: s.pointColors.map((c) => String(c)) }
            : {}),
        }));
      return {
        op: 'add_chart',
        ...(slideIndex !== undefined ? { slideIndex } : {}),
        chartType: normalizeChartTypeAlias(obj.chartType ?? obj.type),
        ...(typeof obj.title === 'string' ? { title: obj.title } : {}),
        categories: rawCats.map((c) => String(c)),
        series,
        x: x ?? 40,
        y: y ?? 220,
        w: w ?? 430,
        h: h ?? 260,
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
          ? { bgColor: String(obj.bgColor ?? obj.backgroundColor) }
          : {}),
        ...(typeof obj.plotBgColor === 'string' ? { plotBgColor: obj.plotBgColor } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: obj.borderColor } : {}),
      };
    }
    case 'add_table': {
      const headers = Array.isArray(obj.headers) ? obj.headers.map((c) => String(c)) : [];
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
        x: x ?? 40,
        y: y ?? 220,
        w: w ?? 880,
        h: h ?? 240,
        ...(typeof obj.headerBgColor === 'string' ? { headerBgColor: obj.headerBgColor } : {}),
        ...(typeof obj.headerTextColor === 'string' ? { headerTextColor: obj.headerTextColor } : {}),
        ...(typeof obj.stripeBgColor === 'string' ? { stripeBgColor: obj.stripeBgColor } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: obj.borderColor } : {}),
        ...(typeof obj.textColor === 'string' ? { textColor: obj.textColor } : {}),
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
        x: x ?? 40,
        y: y ?? 110,
        w: w ?? 180,
        h: h ?? 60,
        ...(typeof (obj.bgColor ?? obj.backgroundColor ?? obj.fill) === 'string'
          ? { bgColor: String(obj.bgColor ?? obj.backgroundColor ?? obj.fill) }
          : {}),
        ...(typeof obj.bgGradient === 'string' ? { bgGradient: obj.bgGradient } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: obj.borderColor } : {}),
        ...(asFiniteOpt(obj.borderWidth) !== undefined ? { borderWidth: asFiniteOpt(obj.borderWidth) } : {}),
        ...(obj.borderDash === 'solid' || obj.borderDash === 'dashed' || obj.borderDash === 'dotted'
          ? { borderDash: obj.borderDash }
          : {}),
        ...(asFiniteOpt(obj.borderRadius) !== undefined ? { borderRadius: asFiniteOpt(obj.borderRadius) } : {}),
        ...(typeof (obj.textColor ?? obj.color) === 'string'
          ? { textColor: String(obj.textColor ?? obj.color) }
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
          ? { color: String(obj.color ?? obj.borderColor) }
          : {}),
        ...(asFiniteOpt(obj.strokeWidth ?? obj.borderWidth) !== undefined
          ? { strokeWidth: asFiniteOpt(obj.strokeWidth ?? obj.borderWidth) }
          : {}),
        ...(obj.dash === 'solid' || obj.dash === 'dashed' || obj.dash === 'dotted'
          ? { dash: obj.dash }
          : {}),
        ...(typeof obj.startArrow === 'boolean' ? { startArrow: obj.startArrow } : {}),
        ...(typeof obj.endArrow === 'boolean' ? { endArrow: obj.endArrow } : {}),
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
          ? { bgColor: String(obj.bgColor ?? obj.backgroundColor) }
          : {}),
        ...(typeof obj.bgGradient === 'string' ? { bgGradient: obj.bgGradient } : {}),
        ...(typeof obj.borderColor === 'string' ? { borderColor: obj.borderColor } : {}),
        ...(typeof (obj.textColor ?? obj.color) === 'string'
          ? { textColor: String(obj.textColor ?? obj.color) }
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
    default:
      throw new Error(
        `不支持的 PPT 操作 op="${op}"，可用操作：add_slide / update_slide / add_element / add_chart / add_table / add_shape / add_line / update_element / delete_element / duplicate_slide / delete_slide`,
      );
  }
}

function elementBriefLabel(el: SlideElementData): string {
  if (el.type === 'chart') return `图表「${el.chart?.title || el.content || el.chart?.chartType || 'chart'}」`;
  if (el.type === 'table') return `表格(${el.table?.rows.length ?? 0}行)`;
  const text = (el.content || '').replace(/\s+/g, ' ').trim();
  if (text) return `「${text.slice(0, 18)}${text.length > 18 ? '…' : ''}」`;
  return `${el.type}(${el.presetGeom ?? el.shapeKind ?? el.id})`;
}

/**
 * Deterministic layout quality audit for AI/MCP-authored slides.
 * Detects out-of-bounds overflow and unintended content-element collisions so the agent
 * can self-correct coordinates before presenting a broken slide to the user.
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

function buildStyledSlideTable(op: Extract<SlideToolOperation, { op: 'add_table' }>): SlideTableData {
  const colCount = Math.max(
    op.headers.length,
    ...op.rows.map((r) => r.length),
    1,
  );
  const headers = Array.from({ length: colCount }, (_, i) => op.headers[i] ?? `列 ${i + 1}`);
  const headerBg = op.headerBgColor ?? '#1E3A8A';
  const headerText = op.headerTextColor ?? (isDarkHexColor(headerBg) ? '#FFFFFF' : '#0F172A');
  const stripeBg = op.stripeBgColor ?? '#F8FAFC';
  const borderColor = op.borderColor ?? '#CBD5E1';
  const bodyTextColor = op.textColor ?? '#1E293B';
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
        bgColor: rIdx % 2 === 1 ? stripeBg : '#FFFFFF',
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

function executeSlideOpsInternal(
  ydoc: Y.Doc,
  rawOperations: SlideToolOperation[],
  origin: string,
): Omit<SuiteBatchResult, 'dryRun'> {
  if (!Array.isArray(rawOperations) || rawOperations.length === 0) {
    throw new Error('slideOperations 必须为非空数组');
  }
  const operations = rawOperations.map((item) => normalizeSlideOperation(item));
  const model = new SlidesYjsModel(ydoc);
  const summaryLines: string[] = [];
  const touchedSlideIds = new Set<string>();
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
          model.addElement(
            target.id,
            {
              type: elType,
              x: op.x ?? 40,
              y: op.y ?? (elType === 'title' ? 24 : 260),
              w: op.w ?? 880,
              h: op.h ?? (elType === 'title' ? 48 : 140),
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
              x: op.x,
              y: op.y,
              w: Math.max(140, op.w),
              h: Math.max(100, op.h),
              content: op.title || styledSeries.map((s) => s.name).join(' / '),
              chart: chartData,
              bgColor: chartBg,
              borderColor: chartData.borderColor,
            },
            origin,
          );
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页插入原生图表「${op.title || op.chartType}」(${op.chartType})`);
          break;
        }
        case 'add_table': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          if (op.headers.length === 0 && op.rows.length === 0) {
            throw new Error('add_table 必须提供 headers 或 rows');
          }
          const table = buildStyledSlideTable(op);
          model.addElement(
            target.id,
            {
              type: 'table',
              x: op.x,
              y: op.y,
              w: Math.max(160, op.w),
              h: Math.max(64, op.h),
              content: table.rows.map((r) => r.map((c) => c.text).join(' | ')).join('\n'),
              table,
            },
            origin,
          );
          touchedSlideIds.add(target.id);
          summaryLines.push(`向第 ${idx + 1} 页插入原生表格（${table.rows.length} 行 × ${table.colWidths.length} 列）`);
          break;
        }
        case 'add_shape': {
          const { target, idx } = resolveSlideTarget(model, op.slideIndex);
          const presetGeom = op.presetGeom && isKnownPresetGeometry(op.presetGeom) ? op.presetGeom : undefined;
          const bgColor = op.bgColor ?? '#2563EB';
          const text = (op.content ?? '').trim();
          model.addElement(
            target.id,
            {
              type: text ? 'card' : 'shape',
              x: op.x,
              y: op.y,
              w: Math.max(4, op.w),
              h: Math.max(4, op.h),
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
                  ? { borderRadius: Math.round(Math.min(op.w, op.h) * 0.16) }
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
              x: op.x,
              y: op.y,
              w: Math.max(1, op.w),
              h: Math.max(1, op.h),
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
          if (op.content !== undefined) patch.content = op.content;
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
        default:
          throw new Error(`不支持的 PPT 操作 op="${String((op as Record<string, unknown>).op)}"`);
      }
    }
  }, origin);

  const warnings: string[] = [];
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

export function applyPdfOperations(
  ydoc: Y.Doc,
  operations: PdfToolOperation[],
  opts: { authorId: string; authorName: string; dryRun?: boolean; origin?: string },
): SuiteBatchResult {
  if (!Array.isArray(operations) || operations.length === 0) {
    throw new Error('pdfOperations 必须为非空数组');
  }
  const run = (targetDoc: Y.Doc) => {
    const summaryLines: string[] = [];
    targetDoc.transact(() => {
      for (const op of operations) {
        const res = applyPdfToolAnnotation(targetDoc, {
          kind: op.op === 'add_highlight' ? 'highlight' : 'note',
          page: Number(op.page ?? 1) || 1,
          x: Number(op.x ?? 0.1),
          y: Number(op.y ?? 0.15),
          width: op.op === 'add_highlight' ? op.width : undefined,
          height: op.op === 'add_highlight' ? op.height : undefined,
          text: op.text,
          color: op.color,
          authorId: opts.authorId,
          authorName: opts.authorName,
          origin: opts.origin ?? 'ai-agent',
        });
        summaryLines.push(res.summary);
      }
    }, opts.origin ?? 'ai-agent');
    return { operationsApplied: operations.length, summaryLines, isHighRisk: false };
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
