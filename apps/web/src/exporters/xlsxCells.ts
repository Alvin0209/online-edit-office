import type { MergeRegion, SheetCellData, SheetSnapshotView, WorkbookSnapshotView } from '@online-office/shared-schema';
import type { ICellData, Worksheet as UniverWorksheet } from '@univerjs/core';
import type { CellErrorValue, CellFormulaValue, Worksheet } from 'exceljs';

type CellReading = Pick<ICellData, 'v' | 't' | 'f'>;
type Reading = CellReading | null | undefined | void;
type LiveSheet = Partial<Pick<UniverWorksheet, 'getCellWithFilteredInterceptors' | 'getCellRaw' | 'getMergeData'>>;

interface LiveWorkbook {
  getSheetBySheetId?(id: string): { getSheet?(): LiveSheet | undefined } | null | undefined;
}

/** Match Univer's getValue() rather than getDisplayValue(), including array results. */
export function readUnformattedCell(sheet: LiveSheet | undefined, row: number, col: number): Reading {
  return sheet?.getCellWithFilteredInterceptors?.(row, col, 'xlsx.effective-value',
    (item) => !('displayOnly' in item && item.displayOnly))
    ?? sheet?.getCellRaw?.(row, col);
}

function cacheValue(cell: CellReading): SheetCellData['v'] {
  const { v, t } = cell;
  if (v == null || (typeof v === 'number' && !Number.isFinite(v))) return undefined;
  // Univer represents booleans as 0/1 and can store a numeric value as a string.
  if (t === 3 && (v === 1 || v === 0)) return Boolean(v);
  if (t === 2 && typeof v === 'string' && v.trim() && Number.isFinite(Number(v))) return Number(v);
  return v;
}

/** Keep the formula even when there is no result. Excel will recalculate on open. */
export function excelFormulaValue(cell: SheetCellData): CellFormulaValue {
  if (!cell.f) throw new Error('无法导出空公式');
  const formula = cell.f.replace(/^=/, '');
  const result = cacheValue(cell);
  if (result == null) return { formula };
  if (typeof result === 'string' && /^#(?:N\/A|REF!|NAME\?|DIV\/0!|NULL!|VALUE!|NUM!)$/.test(result)
    && !formula.includes('"' + result + '"')) {
    return { formula, result: { error: result as CellErrorValue['error'] } };
  }
  return { formula, result };
}

function validMerge(range: MergeRegion, sheet: SheetSnapshotView): boolean {
  const { startRow, startColumn, endRow, endColumn } = range;
  return [startRow, startColumn, endRow, endColumn].every(Number.isInteger)
    && startRow >= 0 && startColumn >= 0 && startRow <= endRow && startColumn <= endColumn
    && endRow < Math.min(sheet.rowCount, 1_048_576) && endColumn < Math.min(sheet.columnCount, 16_384)
    && (startRow !== endRow || startColumn !== endColumn);
}

// Live-only merges can be newer than the synchronized snapshot. Never use them to
// merge over independent content, e.g. after a concurrent unmerge and edit.
function canRestoreLiveMerge(range: MergeRegion, sheet: SheetSnapshotView): boolean {
  if (!validMerge(range, sheet)) return false;
  const { startRow, startColumn, endRow, endColumn } = range;
  const anchor = sheet.cellData[startRow]?.[startColumn];
  if (!anchor) return false;
  for (let r = startRow; r <= endRow; r++) {
    const row = sheet.cellData[r];
    if (!row) continue;
    for (let c = startColumn; c <= endColumn; c++) {
      const cell = row[c];
      if (!cell || (r === startRow && c === startColumn)) continue;
      if (cell.f || cell.si || cell.p || (cell.v != null && cell.v !== '' && cell.v !== anchor.v)) return false;
    }
  }
  return true;
}

/** Capture once before any asynchronous image downloads. Never mutate Y.Doc cell objects. */
export function prepareXlsxSnapshot(snapshot: WorkbookSnapshotView, live?: LiveWorkbook): WorkbookSnapshotView {
  const sheets = { ...snapshot.sheets };
  for (const id of snapshot.sheetOrder) {
    const sheet = sheets[id];
    if (!sheet) continue;
    const source = live?.getSheetBySheetId?.(id)?.getSheet?.();
    const cellData = { ...sheet.cellData };
    for (const rowKey in cellData) {
      const rowIndex = Number(rowKey);
      const row = cellData[rowIndex];
      for (const colKey in row) {
        const colIndex = Number(colKey);
        const cell = row[colIndex];
        if (!cell.f) continue;
        const current = readUnformattedCell(source, rowIndex, colIndex);
        // A remote edit may still be pending in the editor. Do not assign a
        // result from a different formula to the one in the export snapshot.
        const usable = current?.f === cell.f && current.v != null;
        const value = cacheValue(usable ? current : cell);
        const valueType = usable ? current.t ?? undefined : cell.t;
        if (value === cell.v && valueType === cell.t) continue;
        if (cellData[rowIndex] === row) cellData[rowIndex] = { ...row };
        cellData[rowIndex][colIndex] = { ...cell, v: value, t: valueType };
      }
    }
    const key = (range: MergeRegion) => [range.startRow, range.startColumn, range.endRow, range.endColumn].join(':');
    const existing = new Set(sheet.mergeData.map(key));
    const extra = (source?.getMergeData?.() ?? []).filter(range =>
      !existing.has(key(range)) && canRestoreLiveMerge(range, sheet));
    const mergeData = extra.length ? [...sheet.mergeData, ...extra] : sheet.mergeData;
    sheets[id] = { ...sheet, cellData, mergeData };
  }
  return { ...snapshot, sheets };
}

/** Keep each edge cell's own border, fill and alignment when linking it to the master. */
export function applyWorksheetMerges(ws: Worksheet, sheet: SheetSnapshotView): void {
  for (const range of sheet.mergeData) {
    if (!validMerge(range, sheet)) continue;
    try {
      ws.mergeCellsWithoutStyle(range.startRow + 1, range.startColumn + 1, range.endRow + 1, range.endColumn + 1);
    } catch (error) {
      // Concurrent merges can overlap. ExcelJS already applied the earlier one.
      if (!(error instanceof Error && error.message.includes('already merged'))) throw error;
    }
  }
}
