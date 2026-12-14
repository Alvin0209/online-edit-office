import * as Y from 'yjs';
import { type SheetCellData, YDOC_ROOTS } from './types.js';

export interface MergeRegion {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
}

export interface SheetFreezeConfig {
  xSplit: number;
  ySplit: number;
  startRow: number;
  startColumn: number;
}

export interface SheetSnapshotView {
  id: string;
  name: string;
  rowCount: number;
  columnCount: number;
  cellData: Record<number, Record<number, SheetCellData>>;
  mergeData: MergeRegion[];
  columnData?: Record<number, { w: number }>;
  rowData?: Record<number, { h: number }>;
  freeze?: SheetFreezeConfig;
}

export interface WorkbookSnapshotView {
  id: string;
  name: string;
  sheetOrder: string[];
  sheets: Record<string, SheetSnapshotView>;
  styles?: Record<string, Record<string, unknown>>;
}

let idCounter = 0;
function makeStableId(prefix: 'r' | 'c' | 'm'): string {
  idCounter = (idCounter + 1) % 1_000_000;
  const ts = Date.now().toString(36);
  const rand = Math.random().toString(36).slice(2, 7);
  return `${prefix}_${ts}_${rand}_${idCounter.toString(36)}`;
}

/**
 * Pure CRDT model for Univer spreadsheets using stable logical row/column IDs.
 * Concurrent row/column insertions shift visual indices without ever corrupting
 * cell keys ("rowId:colId"), solving index-drift conflicts cleanly.
 */
export class UniverYjsModel {
  constructor(private readonly doc: Y.Doc) {}

  private getWorkbookMap(): Y.Map<unknown> {
    return this.doc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
  }

  getSheetMap(sheetId: string): Y.Map<unknown> {
    const sheets = this.getWorkbookMap().get('sheets') as Y.Map<Y.Map<unknown>>;
    const sheet = sheets?.get(sheetId);
    if (!sheet) {
      throw new Error(`Sheet not found: ${sheetId}`);
    }
    return sheet;
  }

  /**
   * Lazily allocates stable row/col IDs up to the target index inside the current transaction.
   */
  private ensureExtent(
    sheet: Y.Map<unknown>,
    rowIdx: number,
    colIdx: number,
  ): { rowId: string; colId: string } {
    const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
    const colOrder = sheet.get('colOrder') as Y.Array<string>;

    if (rowIdx >= rowOrder.length) {
      const missing = rowIdx - rowOrder.length + 1;
      const newRowIds = Array.from({ length: missing }, () => makeStableId('r'));
      rowOrder.push(newRowIds);
    }
    if (colIdx >= colOrder.length) {
      const missing = colIdx - colOrder.length + 1;
      const newColIds = Array.from({ length: missing }, () => makeStableId('c'));
      colOrder.push(newColIds);
    }

    return {
      rowId: rowOrder.get(rowIdx),
      colId: colOrder.get(colIdx),
    };
  }

  setCell(
    sheetId: string,
    rowIdx: number,
    colIdx: number,
    cell: SheetCellData | null,
    origin = 'local-univer',
  ): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const { rowId, colId } = this.ensureExtent(sheet, rowIdx, colIdx);
      const cells = sheet.get('cells') as Y.Map<SheetCellData>;
      const key = `${rowId}:${colId}`;
      if (cell === null || (cell.v === undefined && cell.f === undefined && cell.s === undefined)) {
        cells.delete(key);
      } else {
        cells.set(key, cell);
      }
    }, origin);
  }

  /**
   * Batch cell updates in a single Yjs transaction (essential for fast multi-cell paste).
   */
  setRangeCells(
    sheetId: string,
    updates: Array<{ row: number; col: number; cell: SheetCellData | null }>,
    origin = 'local-univer',
  ): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const cells = sheet.get('cells') as Y.Map<SheetCellData>;
      for (const item of updates) {
        const { rowId, colId } = this.ensureExtent(sheet, item.row, item.col);
        const key = `${rowId}:${colId}`;
        if (item.cell === null) {
          cells.delete(key);
        } else {
          cells.set(key, item.cell);
        }
      }
    }, origin);
  }

  insertRows(sheetId: string, index: number, count: number, origin = 'local-univer'): string[] {
    const inserted: string[] = [];
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
      if (index > rowOrder.length) {
        this.ensureExtent(sheet, index - 1, 0);
      }
      for (let i = 0; i < count; i++) {
        inserted.push(makeStableId('r'));
      }
      rowOrder.insert(index, inserted);
    }, origin);
    return inserted;
  }

  deleteRows(sheetId: string, index: number, count: number, origin = 'local-univer'): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
      const actualCount = Math.min(count, Math.max(0, rowOrder.length - index));
      if (actualCount <= 0) return;
      const removedIds = new Set<string>();
      for (let i = 0; i < actualCount; i++) {
        removedIds.add(rowOrder.get(index + i));
      }
      rowOrder.delete(index, actualCount);

      // Clean sparse cells belonging to removed rows
      const cells = sheet.get('cells') as Y.Map<SheetCellData>;
      for (const key of Array.from(cells.keys()) as string[]) {
        const rowId = key.split(':')[0];
        if (removedIds.has(rowId)) {
          cells.delete(key);
        }
      }
    }, origin);
  }

  insertColumns(sheetId: string, index: number, count: number, origin = 'local-univer'): string[] {
    const inserted: string[] = [];
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      if (index > colOrder.length) {
        this.ensureExtent(sheet, 0, index - 1);
      }
      for (let i = 0; i < count; i++) {
        inserted.push(makeStableId('c'));
      }
      colOrder.insert(index, inserted);
    }, origin);
    return inserted;
  }

  /**
   * Projects the stable-ID CRDT model into a Univer-compatible IWorkbookData snapshot.
   */
  toWorkbookSnapshot(): WorkbookSnapshotView {
    const wb = this.getWorkbookMap();
    const rawOrder = (wb.get('sheetOrder') as Y.Array<string> | undefined)?.toArray() ?? [];
    const sheetOrder = Array.from(new Set(rawOrder));
    const sheetsMap = wb.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
    const sheets: Record<string, SheetSnapshotView> = {};

    for (const sheetId of sheetOrder) {
      const sheet = sheetsMap?.get(sheetId);
      if (!sheet) continue;

      const meta = sheet.get('meta') as Y.Map<unknown> | undefined;
      const rowOrder = (sheet.get('rowOrder') as Y.Array<string>).toArray();
      const colOrder = (sheet.get('colOrder') as Y.Array<string>).toArray();
      const rowIdxMap = new Map(rowOrder.map((id, idx) => [id, idx]));
      const colIdxMap = new Map(colOrder.map((id, idx) => [id, idx]));

      const cellData: Record<number, Record<number, SheetCellData>> = {};
      const cells = sheet.get('cells') as Y.Map<SheetCellData>;
      cells.forEach((cell: SheetCellData, key: string) => {
        const [rId, cId] = key.split(':');
        const r = rowIdxMap.get(rId);
        const c = colIdxMap.get(cId);
        if (r === undefined || c === undefined) return;
        if (!cellData[r]) cellData[r] = {};
        cellData[r][c] = cell;
      });

      const mergeData: MergeRegion[] = [];
      const merges = sheet.get('mergeData') as Y.Map<Record<string, string>> | undefined;
      merges?.forEach((m: Record<string, string>) => {
        const sr = rowIdxMap.get(m.startRowId);
        const er = rowIdxMap.get(m.endRowId);
        const sc = colIdxMap.get(m.startColId);
        const ec = colIdxMap.get(m.endColId);
        if (sr !== undefined && er !== undefined && sc !== undefined && ec !== undefined) {
          mergeData.push({
            startRow: Math.min(sr, er),
            endRow: Math.max(sr, er),
            startColumn: Math.min(sc, ec),
            endColumn: Math.max(sc, ec),
          });
        }
      });

      const rawColData = meta?.get('columnData');
      const columnData =
        rawColData instanceof Y.AbstractType
          ? (rawColData.toJSON() as Record<number, { w: number }>)
          : (rawColData as Record<number, { w: number }> | undefined);
      const rawRowData = meta?.get('rowData');
      const rowData =
        rawRowData instanceof Y.AbstractType
          ? (rawRowData.toJSON() as Record<number, { h: number }>)
          : (rawRowData as Record<number, { h: number }> | undefined);
      const rawFreeze = meta?.get('freeze');
      const freeze =
        rawFreeze instanceof Y.AbstractType
          ? (rawFreeze.toJSON() as SheetFreezeConfig)
          : (rawFreeze as SheetFreezeConfig | undefined);

      sheets[sheetId] = {
        id: sheetId,
        name: String(meta?.get('name') ?? sheetId),
        rowCount: Math.max(100, rowOrder.length + 20),
        columnCount: Math.max(26, colOrder.length + 10),
        cellData,
        mergeData,
        columnData,
        rowData,
        freeze,
      };
    }

    const rawStyles = wb.get('styles');
    const styles =
      rawStyles instanceof Y.AbstractType
        ? (rawStyles.toJSON() as Record<string, Record<string, unknown>>)
        : (rawStyles as Record<string, Record<string, unknown>> | undefined);

    return {
      id: String(wb.get('id') ?? ''),
      name: String(wb.get('name') ?? 'Untitled'),
      sheetOrder,
      sheets,
      styles,
    };
  }
}
