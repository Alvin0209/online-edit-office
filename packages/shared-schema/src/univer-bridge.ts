import * as Y from 'yjs';
import { type SheetCellData, type SheetChartConfig, YDOC_ROOTS } from './types.js';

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

export interface SheetColumnData {
  w?: number;
  hd?: number;
  s?: string;
}

export interface SheetRowData {
  h?: number;
  ia?: number;
  ah?: number;
  hd?: number;
  s?: string;
}

export interface SheetSnapshotView {
  id: string;
  name: string;
  rowCount: number;
  columnCount: number;
  cellData: Record<number, Record<number, SheetCellData>>;
  mergeData: MergeRegion[];
  columnData?: Record<number, SheetColumnData>;
  rowData?: Record<number, SheetRowData>;
  freeze?: SheetFreezeConfig;
  defaultColumnWidth?: number;
  defaultRowHeight?: number;
  showGridlines?: number;
  gridlinesColor?: string;
  tabColor?: string;
  hidden?: number;
  zoomRatio?: number;
  rightToLeft?: number;
  defaultStyle?: string | Record<string, unknown>;
  rowHeader?: { width: number; hidden?: number };
  columnHeader?: { height: number; hidden?: number };
  backgroundImage?: Record<string, unknown>;
  /** Preserved Excel print/layout metadata used by the native XLSX exporter. */
  printOptions?: Record<string, unknown>;
  pageMargins?: Record<string, unknown>;
  pageSetup?: Record<string, unknown>;
  headerFooter?: Record<string, unknown>;
}

export interface WorkbookResourceEntry {
  name: string;
  data: string;
}

export interface WorkbookSnapshotView {
  id: string;
  name: string;
  sheetOrder: string[];
  sheets: Record<string, SheetSnapshotView>;
  styles?: Record<string, Record<string, unknown>>;
  dateSystem?: string;
  activeSheetId?: string;
  defaultStyle?: string | Record<string, unknown>;
  resources?: WorkbookResourceEntry[];
  charts?: SheetChartConfig[];
}

let idCounter = 0;
function makeStableId(prefix: 'r' | 'c' | 'm' | 'sh' | 'ch'): string {
  idCounter = (idCounter + 1) % 1_000_000;
  const ts = Date.now().toString(36);
  const rand = Math.random().toString(36).slice(2, 7);
  return `${prefix}_${ts}_${rand}_${idCounter.toString(36)}`;
}

function isEmptyCell(cell: SheetCellData | null | undefined): boolean {
  if (!cell) return true;
  return (
    (cell.v === undefined || cell.v === null) &&
    cell.f === undefined &&
    cell.si === undefined &&
    cell.s === undefined &&
    cell.p === undefined &&
    cell.custom === undefined
  );
}

/**
 * Pure CRDT model for Univer spreadsheets using stable logical row/column IDs.
 * Concurrent row/column insertions shift visual indices without ever corrupting
 * cell keys ("rowId:colId"), row/column dimensions, or merge anchors.
 */
export class UniverYjsModel {
  constructor(private readonly doc: Y.Doc) {}

  private getWorkbookMap(): Y.Map<unknown> {
    return this.doc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
  }

  hasSheet(sheetId: string): boolean {
    const sheets = this.getWorkbookMap().get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
    return Boolean(sheets?.has(sheetId));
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

  private ensureLogicalMetaMap(
    sheet: Y.Map<unknown>,
    field: 'rowMeta' | 'colMeta',
  ): Y.Map<Record<string, unknown>> {
    let map = sheet.get(field) as Y.Map<Record<string, unknown>> | undefined;
    if (!(map instanceof Y.Map)) {
      map = new Y.Map<Record<string, unknown>>();
      sheet.set(field, map);
    }
    return map;
  }

  /**
   * Upserts style definitions into the shared workbook styles dictionary.
   */
  upsertStyles(
    stylesPatch: Record<string, Record<string, unknown>>,
    origin = 'local-univer',
  ): void {
    const entries = Object.entries(stylesPatch);
    if (entries.length === 0) return;
    this.doc.transact(() => {
      const wb = this.getWorkbookMap();
      const raw = wb.get('styles');
      const existing: Record<string, Record<string, unknown>> =
        raw instanceof Y.Map
          ? (raw.toJSON() as Record<string, Record<string, unknown>>)
          : raw && typeof raw === 'object'
            ? { ...(raw as Record<string, Record<string, unknown>>) }
            : {};
      let changed = false;
      for (const [id, style] of entries) {
        const prevStr = existing[id] ? JSON.stringify(existing[id]) : null;
        const nextStr = JSON.stringify(style);
        if (prevStr !== nextStr) {
          existing[id] = style;
          changed = true;
        }
      }
      if (changed) {
        wb.set('styles', existing);
      }
    }, origin);
  }

  setResources(resources: WorkbookResourceEntry[], origin = 'local-univer'): void {
    this.doc.transact(() => {
      this.getWorkbookMap().set('resources', resources);
    }, origin);
  }

  /**
   * Merges a sheet-scoped Univer plugin resource JSON entry (e.g. SHEET_FILTER_PLUGIN,
   * SHEET_CONDITIONAL_FORMATTING_PLUGIN, SHEET_NOTE_PLUGIN) inside `workbook.resources`.
   */
  upsertPluginResource(
    pluginName: string,
    updater: (current: Record<string, any>) => Record<string, any>,
    origin = 'local-univer',
  ): void {
    this.doc.transact(() => {
      const wb = this.getWorkbookMap();
      const raw = wb.get('resources');
      const existingList: WorkbookResourceEntry[] =
        raw instanceof Y.AbstractType
          ? (raw.toJSON() as WorkbookResourceEntry[])
          : Array.isArray(raw)
            ? [...(raw as WorkbookResourceEntry[])]
            : [];
      const idx = existingList.findIndex((r) => r && r.name === pluginName);
      let currentObj: Record<string, any> = {};
      if (idx >= 0 && typeof existingList[idx].data === 'string') {
        try {
          const parsed = JSON.parse(existingList[idx].data);
          if (parsed && typeof parsed === 'object') currentObj = parsed as Record<string, any>;
        } catch {
          currentObj = {};
        }
      }
      const nextObj = updater(currentObj);
      const nextEntry: WorkbookResourceEntry = { name: pluginName, data: JSON.stringify(nextObj) };
      if (idx >= 0) {
        existingList[idx] = nextEntry;
      } else {
        existingList.push(nextEntry);
      }
      wb.set('resources', existingList);
    }, origin);
  }

  private ensureChartsMap(): Y.Map<SheetChartConfig> {
    const wb = this.getWorkbookMap();
    let charts = wb.get('charts') as Y.Map<SheetChartConfig> | undefined;
    if (!(charts instanceof Y.Map)) {
      charts = new Y.Map<SheetChartConfig>();
      wb.set('charts', charts);
    }
    return charts;
  }

  listCharts(sheetId?: string): SheetChartConfig[] {
    const wb = this.getWorkbookMap();
    const raw = wb.get('charts');
    const items: SheetChartConfig[] = [];
    if (raw instanceof Y.Map) {
      raw.forEach((val: unknown) => {
        if (val && typeof val === 'object') {
          items.push(val as SheetChartConfig);
        }
      });
    } else if (raw && typeof raw === 'object') {
      for (const val of Object.values(raw as Record<string, unknown>)) {
        if (val && typeof val === 'object') items.push(val as SheetChartConfig);
      }
    }
    return sheetId ? items.filter((c) => c.sheetId === sheetId) : items;
  }

  upsertChart(
    chart: Omit<SheetChartConfig, 'id'> & { id?: string },
    origin = 'local-univer',
  ): SheetChartConfig {
    const id = chart.id && chart.id.trim() ? chart.id.trim() : makeStableId('ch');
    const stored: SheetChartConfig = { ...chart, id };
    this.doc.transact(() => {
      const charts = this.ensureChartsMap();
      charts.set(id, stored);
    }, origin);
    return stored;
  }

  deleteChart(chartId: string, origin = 'local-univer'): boolean {
    let removed = false;
    this.doc.transact(() => {
      const wb = this.getWorkbookMap();
      const charts = wb.get('charts');
      if (charts instanceof Y.Map && charts.has(chartId)) {
        charts.delete(chartId);
        removed = true;
      }
    }, origin);
    return removed;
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
      if (isEmptyCell(cell)) {
        cells.delete(key);
      } else {
        cells.set(key, cell!);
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
        if (isEmptyCell(item.cell)) {
          cells.delete(key);
        } else {
          cells.set(key, item.cell!);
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

      const cells = sheet.get('cells') as Y.Map<SheetCellData>;
      for (const key of Array.from(cells.keys()) as string[]) {
        const rowId = key.split(':')[0];
        if (removedIds.has(rowId)) {
          cells.delete(key);
        }
      }

      const rowMeta = sheet.get('rowMeta') as Y.Map<unknown> | undefined;
      if (rowMeta instanceof Y.Map) {
        for (const rid of removedIds) rowMeta.delete(rid);
      }

      const merges = sheet.get('mergeData') as Y.Map<Record<string, string>> | undefined;
      merges?.forEach((merge, key) => {
        if (removedIds.has(merge.startRowId) || removedIds.has(merge.endRowId)) {
          merges.delete(key);
        }
      });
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

  deleteColumns(sheetId: string, index: number, count: number, origin = 'local-univer'): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      const actualCount = Math.min(count, Math.max(0, colOrder.length - index));
      if (actualCount <= 0) return;
      const removedIds = new Set<string>();
      for (let i = 0; i < actualCount; i++) {
        removedIds.add(colOrder.get(index + i));
      }
      colOrder.delete(index, actualCount);

      const cells = sheet.get('cells') as Y.Map<SheetCellData>;
      for (const key of Array.from(cells.keys()) as string[]) {
        const colId = key.split(':')[1];
        if (removedIds.has(colId)) cells.delete(key);
      }

      const colMeta = sheet.get('colMeta') as Y.Map<unknown> | undefined;
      if (colMeta instanceof Y.Map) {
        for (const cid of removedIds) colMeta.delete(cid);
      }

      const merges = sheet.get('mergeData') as Y.Map<Record<string, string>> | undefined;
      merges?.forEach((merge, key) => {
        if (removedIds.has(merge.startColId) || removedIds.has(merge.endColId)) {
          merges.delete(key);
        }
      });
    }, origin);
  }

  addMerges(sheetId: string, ranges: MergeRegion[], origin = 'local-univer'): void {
    if (ranges.length === 0) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      let merges = sheet.get('mergeData') as Y.Map<Record<string, string>> | undefined;
      if (!(merges instanceof Y.Map)) {
        merges = new Y.Map<Record<string, string>>();
        sheet.set('mergeData', merges);
      }
      for (const r of ranges) {
        const sr = Math.min(r.startRow, r.endRow);
        const er = Math.max(r.startRow, r.endRow);
        const sc = Math.min(r.startColumn, r.endColumn);
        const ec = Math.max(r.startColumn, r.endColumn);
        const start = this.ensureExtent(sheet, sr, sc);
        const end = this.ensureExtent(sheet, er, ec);
        // Remove any duplicate with identical anchors
        merges.forEach((existing, key) => {
          if (
            existing.startRowId === start.rowId &&
            existing.endRowId === end.rowId &&
            existing.startColId === start.colId &&
            existing.endColId === end.colId
          ) {
            merges!.delete(key);
          }
        });
        merges.set(makeStableId('m'), {
          startRowId: start.rowId,
          endRowId: end.rowId,
          startColId: start.colId,
          endColId: end.colId,
        });
      }
    }, origin);
  }

  removeMerges(sheetId: string, ranges: MergeRegion[], origin = 'local-univer'): void {
    if (ranges.length === 0) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const merges = sheet.get('mergeData') as Y.Map<Record<string, string>> | undefined;
      if (!(merges instanceof Y.Map)) return;
      const rowOrder = (sheet.get('rowOrder') as Y.Array<string>).toArray();
      const colOrder = (sheet.get('colOrder') as Y.Array<string>).toArray();
      const rowIdxMap = new Map(rowOrder.map((id, idx) => [id, idx]));
      const colIdxMap = new Map(colOrder.map((id, idx) => [id, idx]));

      merges.forEach((m, key) => {
        const sr = rowIdxMap.get(m.startRowId);
        const er = rowIdxMap.get(m.endRowId);
        const sc = colIdxMap.get(m.startColId);
        const ec = colIdxMap.get(m.endColId);
        if (sr === undefined || er === undefined || sc === undefined || ec === undefined) return;
        const mSr = Math.min(sr, er);
        const mEr = Math.max(sr, er);
        const mSc = Math.min(sc, ec);
        const mEc = Math.max(sc, ec);
        const overlaps = ranges.some((r) => {
          const rSr = Math.min(r.startRow, r.endRow);
          const rEr = Math.max(r.startRow, r.endRow);
          const rSc = Math.min(r.startColumn, r.endColumn);
          const rEc = Math.max(r.startColumn, r.endColumn);
          return mSr <= rEr && mEr >= rSr && mSc <= rEc && mEc >= rSc;
        });
        if (overlaps) {
          merges.delete(key);
        }
      });
    }, origin);
  }

  setColumnData(
    sheetId: string,
    updates: Array<{ col: number; data: SheetColumnData }>,
    origin = 'local-univer',
  ): void {
    if (updates.length === 0) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const colMeta = this.ensureLogicalMetaMap(sheet, 'colMeta');
      for (const { col, data } of updates) {
        if (col < 0) continue;
        const { colId } = this.ensureExtent(sheet, 0, col);
        const prev = (colMeta.get(colId) as SheetColumnData | undefined) ?? {};
        colMeta.set(colId, { ...prev, ...data });
      }
    }, origin);
  }

  setRowData(
    sheetId: string,
    updates: Array<{ row: number; data: SheetRowData }>,
    origin = 'local-univer',
  ): void {
    if (updates.length === 0) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const rowMeta = this.ensureLogicalMetaMap(sheet, 'rowMeta');
      for (const { row, data } of updates) {
        if (row < 0) continue;
        const { rowId } = this.ensureExtent(sheet, row, 0);
        const prev = (rowMeta.get(rowId) as SheetRowData | undefined) ?? {};
        rowMeta.set(rowId, { ...prev, ...data });
      }
    }, origin);
  }

  setFreeze(sheetId: string, freeze: SheetFreezeConfig | null, origin = 'local-univer'): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const meta = sheet.get('meta') as Y.Map<unknown>;
      if (freeze) meta.set('freeze', freeze);
      else meta.delete('freeze');
    }, origin);
  }

  updateSheetMeta(
    sheetId: string,
    patch: Record<string, unknown>,
    origin = 'local-univer',
  ): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const meta = sheet.get('meta') as Y.Map<unknown>;
      for (const [key, val] of Object.entries(patch)) {
        if (val === undefined || val === null) meta.delete(key);
        else meta.set(key, val);
      }
    }, origin);
  }

  insertSheet(
    params: { id?: string; name: string; index?: number },
    origin = 'local-univer',
  ): string {
    const sheetId = params.id || makeStableId('sh');
    this.doc.transact(() => {
      const wb = this.getWorkbookMap();
      let sheets = wb.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
      if (!(sheets instanceof Y.Map)) {
        sheets = new Y.Map<Y.Map<unknown>>();
        wb.set('sheets', sheets);
      }
      let sheetOrder = wb.get('sheetOrder') as Y.Array<string> | undefined;
      if (!(sheetOrder instanceof Y.Array)) {
        sheetOrder = new Y.Array<string>();
        wb.set('sheetOrder', sheetOrder);
      }
      if (!sheets.has(sheetId)) {
        const sheet = new Y.Map<unknown>();
        const meta = new Y.Map<unknown>();
        meta.set('name', params.name || sheetId);
        meta.set('defaultRowHeight', 26);
        meta.set('defaultColumnWidth', 120);
        sheet.set('meta', meta);
        sheet.set('rowOrder', new Y.Array<string>());
        sheet.set('colOrder', new Y.Array<string>());
        sheet.set('rowMeta', new Y.Map());
        sheet.set('colMeta', new Y.Map());
        sheet.set('cells', new Y.Map());
        sheet.set('mergeData', new Y.Map());
        sheets.set(sheetId, sheet);
      }
      const existingOrder = sheetOrder.toArray();
      if (!existingOrder.includes(sheetId)) {
        const idx =
          params.index !== undefined
            ? Math.max(0, Math.min(sheetOrder.length, params.index))
            : sheetOrder.length;
        sheetOrder.insert(idx, [sheetId]);
      }
    }, origin);
    return sheetId;
  }

  removeSheet(sheetId: string, origin = 'local-univer'): void {
    this.doc.transact(() => {
      const wb = this.getWorkbookMap();
      const sheetOrder = wb.get('sheetOrder') as Y.Array<string> | undefined;
      const sheets = wb.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
      if (sheetOrder instanceof Y.Array) {
        const arr = sheetOrder.toArray();
        if (arr.length <= 1) return; // Always keep at least one sheet
        const idx = arr.indexOf(sheetId);
        if (idx >= 0) sheetOrder.delete(idx, 1);
      }
      sheets?.delete(sheetId);
      const charts = wb.get('charts');
      if (charts instanceof Y.Map) {
        for (const [cid, cVal] of Array.from(charts.entries()) as Array<[string, SheetChartConfig]>) {
          if (cVal && cVal.sheetId === sheetId) {
            charts.delete(cid);
          }
        }
      }
    }, origin);
  }

  renameSheet(sheetId: string, name: string, origin = 'local-univer'): void {
    this.updateSheetMeta(sheetId, { name }, origin);
  }

  reorderSheet(sheetId: string, toIndex: number, origin = 'local-univer'): void {
    this.doc.transact(() => {
      const wb = this.getWorkbookMap();
      const sheetOrder = wb.get('sheetOrder') as Y.Array<string> | undefined;
      if (!(sheetOrder instanceof Y.Array)) return;
      const arr = sheetOrder.toArray();
      const fromIndex = arr.indexOf(sheetId);
      if (fromIndex < 0) return;
      const clampedTo = Math.max(0, Math.min(arr.length - 1, toIndex));
      if (fromIndex === clampedTo) return;
      sheetOrder.delete(fromIndex, 1);
      sheetOrder.insert(clampedTo, [sheetId]);
    }, origin);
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

      const unwrap = <T,>(v: unknown): T | undefined =>
        v instanceof Y.AbstractType ? (v.toJSON() as T) : (v as T | undefined);
      const legacyColData = unwrap<Record<number, SheetColumnData>>(meta?.get('columnData'));
      const legacyRowData = unwrap<Record<number, SheetRowData>>(meta?.get('rowData'));

      // Overlay logical-ID colMeta/rowMeta onto legacy index-based meta for drift-free edits
      const colMeta = sheet.get('colMeta') as Y.Map<SheetColumnData> | undefined;
      const mergedColData: Record<number, SheetColumnData> = legacyColData ? { ...legacyColData } : {};
      if (colMeta instanceof Y.Map) {
        colMeta.forEach((val, colId) => {
          const idx = colIdxMap.get(colId);
          if (idx !== undefined && val && typeof val === 'object') {
            mergedColData[idx] = { ...(mergedColData[idx] ?? {}), ...val };
          }
        });
      }
      const columnData = Object.keys(mergedColData).length > 0 ? mergedColData : undefined;

      const rowMeta = sheet.get('rowMeta') as Y.Map<SheetRowData> | undefined;
      const mergedRowData: Record<number, SheetRowData> = legacyRowData ? { ...legacyRowData } : {};
      if (rowMeta instanceof Y.Map) {
        rowMeta.forEach((val, rowId) => {
          const idx = rowIdxMap.get(rowId);
          if (idx !== undefined && val && typeof val === 'object') {
            mergedRowData[idx] = { ...(mergedRowData[idx] ?? {}), ...val };
          }
        });
      }
      const rowData = Object.keys(mergedRowData).length > 0 ? mergedRowData : undefined;

      const freeze = unwrap<SheetFreezeConfig>(meta?.get('freeze'));
      const defaultColumnWidth = unwrap<number>(meta?.get('defaultColumnWidth'));
      const defaultRowHeight = unwrap<number>(meta?.get('defaultRowHeight'));
      const showGridlines = unwrap<number>(meta?.get('showGridlines'));
      const gridlinesColor = unwrap<string>(meta?.get('gridlinesColor'));
      const tabColor = unwrap<string>(meta?.get('tabColor'));
      const hidden = unwrap<number>(meta?.get('hidden'));
      const zoomRatio = unwrap<number>(meta?.get('zoomRatio'));
      const rightToLeft = unwrap<number>(meta?.get('rightToLeft'));
      const defaultStyle = unwrap<string | Record<string, unknown>>(meta?.get('defaultStyle'));
      const rowHeader = unwrap<{ width: number; hidden?: number }>(meta?.get('rowHeader'));
      const columnHeader = unwrap<{ height: number; hidden?: number }>(meta?.get('columnHeader'));
      const backgroundImage = unwrap<Record<string, unknown>>(meta?.get('backgroundImage'));
      const printOptions = unwrap<Record<string, unknown>>(meta?.get('printOptions'));
      const pageMargins = unwrap<Record<string, unknown>>(meta?.get('pageMargins'));
      const pageSetup = unwrap<Record<string, unknown>>(meta?.get('pageSetup'));
      const headerFooter = unwrap<Record<string, unknown>>(meta?.get('headerFooter'));

      sheets[sheetId] = {
        id: sheetId,
        name: String(meta?.get('name') ?? sheetId),
        rowCount: Math.max(100, rowOrder.length + 20),
        columnCount: Math.max(26, colOrder.length + 10),
        cellData,
        mergeData,
        ...(columnData ? { columnData } : {}),
        ...(rowData ? { rowData } : {}),
        ...(freeze ? { freeze } : {}),
        ...(defaultColumnWidth !== undefined ? { defaultColumnWidth } : {}),
        ...(defaultRowHeight !== undefined ? { defaultRowHeight } : {}),
        ...(showGridlines !== undefined ? { showGridlines } : {}),
        ...(gridlinesColor ? { gridlinesColor } : {}),
        ...(tabColor ? { tabColor } : {}),
        ...(hidden !== undefined ? { hidden } : {}),
        ...(zoomRatio !== undefined ? { zoomRatio } : {}),
        ...(rightToLeft !== undefined ? { rightToLeft } : {}),
        ...(defaultStyle !== undefined ? { defaultStyle } : {}),
        ...(rowHeader ? { rowHeader } : {}),
        ...(columnHeader ? { columnHeader } : {}),
        ...(backgroundImage ? { backgroundImage } : {}),
        ...(printOptions ? { printOptions } : {}),
        ...(pageMargins ? { pageMargins } : {}),
        ...(pageSetup ? { pageSetup } : {}),
        ...(headerFooter ? { headerFooter } : {}),
      };
    }

    const unwrapWb = <T,>(v: unknown): T | undefined =>
      v instanceof Y.AbstractType ? (v.toJSON() as T) : (v as T | undefined);
    const styles = unwrapWb<Record<string, Record<string, unknown>>>(wb.get('styles'));
    const resources = unwrapWb<WorkbookResourceEntry[]>(wb.get('resources'));
    const dateSystem = unwrapWb<string>(wb.get('dateSystem'));
    const activeSheetId = unwrapWb<string>(wb.get('activeSheetId'));
    const defaultStyle = unwrapWb<string | Record<string, unknown>>(wb.get('defaultStyle'));
    const charts = this.listCharts();

    return {
      id: String(wb.get('id') ?? ''),
      name: String(wb.get('name') ?? 'Untitled'),
      sheetOrder,
      sheets,
      ...(styles ? { styles } : {}),
      ...(resources ? { resources } : {}),
      ...(dateSystem !== undefined ? { dateSystem } : {}),
      ...(activeSheetId ? { activeSheetId } : {}),
      ...(defaultStyle !== undefined ? { defaultStyle } : {}),
      ...(charts.length > 0 ? { charts } : {}),
    };
  }
}
