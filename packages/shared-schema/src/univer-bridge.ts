import * as Y from 'yjs';
import {
  type SheetCellData,
  type SheetChartConfig,
  type SheetDefinedName,
  YDOC_ROOTS,
} from './types.js';

export const DEFINED_NAME_PLUGIN_KEY = 'SHEET_DEFINED_NAME_PLUGIN';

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

export interface SheetMetaView {
  id: string;
  name: string;
  rowCount: number;
  columnCount: number;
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
  printOptions?: Record<string, unknown>;
  pageMargins?: Record<string, unknown>;
  pageSetup?: Record<string, unknown>;
  headerFooter?: Record<string, unknown>;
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
  definedNames?: SheetDefinedName[];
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

function unwrapYValue<T>(v: unknown): T | undefined {
  return v instanceof Y.AbstractType ? (v.toJSON() as T) : (v as T | undefined);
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

  /** O(S) lightweight sheet order lookup without projecting any cells. */
  getSheetOrder(): string[] {
    const wb = this.getWorkbookMap();
    const rawOrder = (wb.get('sheetOrder') as Y.Array<string> | undefined)?.toArray() ?? [];
    return Array.from(new Set(rawOrder));
  }

  /** O(1) active sheet lookup with safe fallback to first sheet. */
  getActiveSheetId(): string | undefined {
    const wb = this.getWorkbookMap();
    const active = unwrapYValue<string>(wb.get('activeSheetId'));
    const sheets = wb.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
    if (typeof active === 'string' && active && (!sheets || sheets.has(active))) {
      return active;
    }
    return this.getSheetOrder()[0];
  }

  /** O(1) worksheet display name lookup without projecting any cells. */
  getSheetName(sheetId: string): string {
    const sheets = this.getWorkbookMap().get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
    const sheet = sheets?.get(sheetId);
    const meta = sheet?.get('meta') as Y.Map<unknown> | undefined;
    const rawName = meta?.get('name');
    return rawName !== undefined && rawName !== null ? String(rawName) : sheetId;
  }

  /** O(1) worksheet metadata lookup (freeze, tabColor, gridlines, pageSetup, extents) without reading cells. */
  getSheetMeta(sheetId: string): SheetMetaView | undefined {
    const sheets = this.getWorkbookMap().get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
    const sheet = sheets?.get(sheetId);
    if (!sheet) return undefined;
    const meta = sheet.get('meta') as Y.Map<unknown> | undefined;
    const rowOrder = sheet.get('rowOrder') as Y.Array<string> | undefined;
    const colOrder = sheet.get('colOrder') as Y.Array<string> | undefined;
    const rowLen = rowOrder?.length ?? 0;
    const colLen = colOrder?.length ?? 0;

    const freeze = unwrapYValue<SheetFreezeConfig>(meta?.get('freeze'));
    const defaultColumnWidth = unwrapYValue<number>(meta?.get('defaultColumnWidth'));
    const defaultRowHeight = unwrapYValue<number>(meta?.get('defaultRowHeight'));
    const showGridlines = unwrapYValue<number>(meta?.get('showGridlines'));
    const gridlinesColor = unwrapYValue<string>(meta?.get('gridlinesColor'));
    const tabColor = unwrapYValue<string>(meta?.get('tabColor'));
    const hidden = unwrapYValue<number>(meta?.get('hidden'));
    const zoomRatio = unwrapYValue<number>(meta?.get('zoomRatio'));
    const rightToLeft = unwrapYValue<number>(meta?.get('rightToLeft'));
    const defaultStyle = unwrapYValue<string | Record<string, unknown>>(meta?.get('defaultStyle'));
    const rowHeader = unwrapYValue<{ width: number; hidden?: number }>(meta?.get('rowHeader'));
    const columnHeader = unwrapYValue<{ height: number; hidden?: number }>(meta?.get('columnHeader'));
    const backgroundImage = unwrapYValue<Record<string, unknown>>(meta?.get('backgroundImage'));
    const printOptions = unwrapYValue<Record<string, unknown>>(meta?.get('printOptions'));
    const pageMargins = unwrapYValue<Record<string, unknown>>(meta?.get('pageMargins'));
    const pageSetup = unwrapYValue<Record<string, unknown>>(meta?.get('pageSetup'));
    const headerFooter = unwrapYValue<Record<string, unknown>>(meta?.get('headerFooter'));

    return {
      id: sheetId,
      name: String(meta?.get('name') ?? sheetId),
      rowCount: Math.max(100, rowLen + 20),
      columnCount: Math.max(26, colLen + 10),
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

  /** O(1) chart presence check (optionally filtered to a specific sheet). */
  hasCharts(sheetId?: string): boolean {
    const raw = this.getWorkbookMap().get('charts');
    if (!raw) return false;
    if (raw instanceof Y.Map) {
      if (!sheetId) return raw.size > 0;
      let found = false;
      raw.forEach((val: unknown) => {
        if (!found && val && typeof val === 'object' && (val as SheetChartConfig).sheetId === sheetId) {
          found = true;
        }
      });
      return found;
    }
    if (typeof raw === 'object') {
      const values = Object.values(raw as Record<string, unknown>);
      if (!sheetId) return values.length > 0;
      return values.some((val) => Boolean(val && typeof val === 'object' && (val as SheetChartConfig).sheetId === sheetId));
    }
    return false;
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

  private ensureAxisLength(
    order: Y.Array<string>,
    requiredLength: number,
    prefix: 'r' | 'c',
  ): void {
    if (requiredLength > order.length) {
      const missing = requiredLength - order.length;
      const added = Array.from({ length: missing }, () => makeStableId(prefix));
      order.push(added);
    }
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

  private ensureStylesMap(): Y.Map<Record<string, unknown>> {
    const wb = this.getWorkbookMap();
    const raw = wb.get('styles');
    if (raw instanceof Y.Map) {
      return raw as Y.Map<Record<string, unknown>>;
    }
    const stylesMap = new Y.Map<Record<string, unknown>>();
    if (raw && typeof raw === 'object') {
      for (const [id, style] of Object.entries(raw as Record<string, Record<string, unknown>>)) {
        if (style && typeof style === 'object') {
          stylesMap.set(id, style);
        }
      }
    }
    wb.set('styles', stylesMap);
    return stylesMap;
  }

  /** O(1) single style definition lookup (supports both nested Y.Map and legacy plain object). */
  getStyle(styleId: string): Record<string, unknown> | undefined {
    const raw = this.getWorkbookMap().get('styles');
    if (!raw) return undefined;
    if (raw instanceof Y.Map) {
      const val = raw.get(styleId);
      return unwrapYValue<Record<string, unknown>>(val);
    }
    if (typeof raw === 'object') {
      return (raw as Record<string, Record<string, unknown>>)[styleId];
    }
    return undefined;
  }

  /** Reads the full styles dictionary without projecting sheets/cells. */
  getStyles(): Record<string, Record<string, unknown>> | undefined {
    const raw = this.getWorkbookMap().get('styles');
    if (!raw) return undefined;
    if (raw instanceof Y.Map) {
      return raw.toJSON() as Record<string, Record<string, unknown>>;
    }
    if (typeof raw === 'object') {
      return { ...(raw as Record<string, Record<string, unknown>>) };
    }
    return undefined;
  }

  /**
   * Incrementally upserts style definitions into a nested Y.Map so formatting edits
   * emit O(changed styles) CRDT deltas instead of rewriting the full styles dictionary.
   */
  upsertStyles(
    stylesPatch: Record<string, Record<string, unknown>>,
    origin = 'local-univer',
  ): void {
    const entries = Object.entries(stylesPatch);
    if (entries.length === 0) return;
    this.doc.transact(() => {
      const stylesMap = this.ensureStylesMap();
      for (const [id, style] of entries) {
        if (!style || typeof style !== 'object') continue;
        const prev = stylesMap.get(id);
        if (prev === undefined) {
          stylesMap.set(id, style);
        } else {
          const prevStr = JSON.stringify(prev);
          const nextStr = JSON.stringify(style);
          if (prevStr !== nextStr) {
            stylesMap.set(id, style);
          }
        }
      }
    }, origin);
  }

  private readLegacyResourcesList(): WorkbookResourceEntry[] {
    const raw = this.getWorkbookMap().get('resources');
    if (raw instanceof Y.AbstractType) {
      const json = raw.toJSON();
      return Array.isArray(json) ? (json as WorkbookResourceEntry[]) : [];
    }
    return Array.isArray(raw) ? (raw as WorkbookResourceEntry[]) : [];
  }

  private ensurePluginResourcesMap(): Y.Map<string> {
    const wb = this.getWorkbookMap();
    const raw = wb.get('pluginResources');
    if (raw instanceof Y.Map) {
      // Absorb any legacy resources written concurrently by an older peer
      const legacyRaw = wb.get('resources');
      if (legacyRaw !== undefined) {
        const legacy = this.readLegacyResourcesList();
        for (const entry of legacy) {
          if (entry && typeof entry.name === 'string' && typeof entry.data === 'string' && !raw.has(entry.name)) {
            raw.set(entry.name, entry.data);
          }
        }
        wb.delete('resources');
      }
      return raw as Y.Map<string>;
    }
    const resMap = new Y.Map<string>();
    const legacy = this.readLegacyResourcesList();
    for (const entry of legacy) {
      if (entry && typeof entry.name === 'string' && typeof entry.data === 'string') {
        resMap.set(entry.name, entry.data);
      }
    }
    wb.set('pluginResources', resMap);
    if (wb.has('resources')) {
      wb.delete('resources');
    }
    return resMap;
  }

  private readAllResources(): WorkbookResourceEntry[] | undefined {
    const wb = this.getWorkbookMap();
    const rawMap = wb.get('pluginResources');
    const hasLegacy = wb.has('resources');
    if (!(rawMap instanceof Y.Map) && !hasLegacy) return undefined;

    const merged = new Map<string, string>();
    if (hasLegacy) {
      for (const entry of this.readLegacyResourcesList()) {
        if (entry && typeof entry.name === 'string' && typeof entry.data === 'string') {
          merged.set(entry.name, entry.data);
        }
      }
    }
    if (rawMap instanceof Y.Map) {
      rawMap.forEach((data: unknown, name: string) => {
        if (typeof data === 'string') {
          merged.set(name, data);
        }
      });
    }
    const out: WorkbookResourceEntry[] = [];
    merged.forEach((data, name) => out.push({ name, data }));
    return out;
  }

  /** O(1) lookup of a single Univer plugin resource JSON payload without reading cells or other plugins. */
  getPluginResource<T = Record<string, any>>(pluginName: string): T | undefined {
    const wb = this.getWorkbookMap();
    const rawMap = wb.get('pluginResources');
    let rawData: string | undefined;
    if (rawMap instanceof Y.Map) {
      const val = rawMap.get(pluginName);
      if (typeof val === 'string') rawData = val;
    }
    if (rawData === undefined && wb.has('resources')) {
      const legacy = this.readLegacyResourcesList();
      const hit = legacy.find((r) => r && r.name === pluginName);
      if (hit && typeof hit.data === 'string') rawData = hit.data;
    }
    if (rawData === undefined) return undefined;
    try {
      return JSON.parse(rawData) as T;
    } catch {
      return undefined;
    }
  }

  setResources(resources: WorkbookResourceEntry[], origin = 'local-univer'): void {
    this.doc.transact(() => {
      const resMap = this.ensurePluginResourcesMap();
      const nextNames = new Set<string>();
      for (const entry of resources) {
        if (!entry || typeof entry.name !== 'string' || typeof entry.data !== 'string') continue;
        nextNames.add(entry.name);
        if (resMap.get(entry.name) !== entry.data) {
          resMap.set(entry.name, entry.data);
        }
      }
      for (const existingName of Array.from(resMap.keys())) {
        if (!nextNames.has(existingName)) {
          resMap.delete(existingName);
        }
      }
    }, origin);
  }

  /**
   * Incrementally merges a sheet-scoped Univer plugin resource JSON entry (e.g. SHEET_FILTER_PLUGIN,
   * SHEET_CONDITIONAL_FORMATTING_PLUGIN, SHEET_NOTE_PLUGIN) inside `workbook.pluginResources` Y.Map.
   */
  upsertPluginResource(
    pluginName: string,
    updater: (current: Record<string, any>) => Record<string, any>,
    origin = 'local-univer',
  ): void {
    this.doc.transact(() => {
      const resMap = this.ensurePluginResourcesMap();
      const prevData = resMap.get(pluginName);
      let currentObj: Record<string, any> = {};
      if (typeof prevData === 'string') {
        try {
          const parsed = JSON.parse(prevData);
          if (parsed && typeof parsed === 'object') currentObj = parsed as Record<string, any>;
        } catch {
          currentObj = {};
        }
      }
      const nextObj = updater(currentObj);
      const nextData = JSON.stringify(nextObj);
      if (nextData !== prevData) {
        resMap.set(pluginName, nextData);
      }
    }, origin);
  }

  /** O(1) read of workbook/sheet Defined Names stored in SHEET_DEFINED_NAME_PLUGIN. */
  listDefinedNames(): SheetDefinedName[] {
    const raw = this.getPluginResource<Record<string, SheetDefinedName>>(DEFINED_NAME_PLUGIN_KEY);
    if (!raw || typeof raw !== 'object') return [];
    const out: SheetDefinedName[] = [];
    for (const [key, val] of Object.entries(raw)) {
      if (!val || typeof val !== 'object') continue;
      if (typeof val.name !== 'string' || typeof val.formulaOrRefString !== 'string') continue;
      out.push({
        id: typeof val.id === 'string' && val.id ? val.id : key,
        name: val.name,
        formulaOrRefString: val.formulaOrRefString,
        ...(val.comment !== undefined ? { comment: val.comment } : {}),
        ...(val.localSheetId !== undefined ? { localSheetId: val.localSheetId } : {}),
        ...(val.hidden !== undefined ? { hidden: val.hidden } : {}),
      });
    }
    return out;
  }

  /** Replaces workbook/sheet Defined Names in SHEET_DEFINED_NAME_PLUGIN inside pluginResources Y.Map. */
  setDefinedNames(names: SheetDefinedName[], origin = 'local-univer'): void {
    const record: Record<string, SheetDefinedName> = {};
    for (let i = 0; i < names.length; i++) {
      const item = names[i];
      if (!item || !item.name || !item.formulaOrRefString) continue;
      const id = item.id && item.id.trim() ? item.id.trim() : `dn_${i + 1}`;
      record[id] = {
        id,
        name: item.name,
        formulaOrRefString: item.formulaOrRefString,
        ...(item.comment !== undefined ? { comment: item.comment } : {}),
        ...(item.localSheetId !== undefined ? { localSheetId: item.localSheetId } : {}),
        ...(item.hidden !== undefined ? { hidden: item.hidden } : {}),
      };
    }
    this.upsertPluginResource(DEFINED_NAME_PLUGIN_KEY, () => record, origin);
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
   * Batch cell updates in a single Yjs transaction in O(N + K) time (single extent growth + single axis array snapshot).
   */
  setRangeCells(
    sheetId: string,
    updates: Array<{ row: number; col: number; cell: SheetCellData | null }>,
    origin = 'local-univer',
  ): void {
    if (updates.length === 0) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      let maxRow = -1;
      let maxCol = -1;
      for (let i = 0; i < updates.length; i++) {
        const item = updates[i];
        if (item.row > maxRow) maxRow = item.row;
        if (item.col > maxCol) maxCol = item.col;
      }
      if (maxRow < 0 || maxCol < 0) return;
      this.ensureAxisLength(rowOrder, maxRow + 1, 'r');
      this.ensureAxisLength(colOrder, maxCol + 1, 'c');

      const rowIds = rowOrder.toArray();
      const colIds = colOrder.toArray();
      const cells = sheet.get('cells') as Y.Map<SheetCellData>;

      for (let i = 0; i < updates.length; i++) {
        const item = updates[i];
        if (item.row < 0 || item.col < 0) continue;
        const rowId = rowIds[item.row];
        const colId = colIds[item.col];
        if (!rowId || !colId) continue;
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
      const oldOrder = rowOrder.toArray();
      const oldIdxMap = new Map<string, number>();
      oldOrder.forEach((id, i) => oldIdxMap.set(id, i));

      const removedIds = new Set<string>();
      for (let i = 0; i < actualCount; i++) {
        removedIds.add(oldOrder[index + i]);
      }
      rowOrder.delete(index, actualCount);
      const newOrder = rowOrder.toArray();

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
      if (merges) {
        const delStart = index;
        const delEnd = index + actualCount - 1;
        merges.forEach((merge, key) => {
          const sr = oldIdxMap.get(merge.startRowId);
          const er = oldIdxMap.get(merge.endRowId);
          if (sr === undefined || er === undefined) {
            merges.delete(key);
            return;
          }
          const minR = Math.min(sr, er);
          const maxR = Math.max(sr, er);
          if (maxR < delStart || minR > delEnd) return;
          if (minR >= delStart && maxR <= delEnd) {
            merges.delete(key);
            return;
          }
          // Shrink overlapping multi-row merge cleanly instead of deleting the entire merge
          const newStartIdx = minR >= delStart ? delStart : minR;
          const removedOverlap = Math.min(maxR, delEnd) - Math.max(minR, delStart) + 1;
          const newSpan = maxR - minR + 1 - removedOverlap;
          const newEndIdx = newStartIdx + newSpan - 1;
          const nextStartId = newOrder[newStartIdx];
          const nextEndId = newOrder[newEndIdx];
          if (!nextStartId || !nextEndId || (nextStartId === nextEndId && merge.startColId === merge.endColId)) {
            merges.delete(key);
          } else {
            merges.set(key, { ...merge, startRowId: nextStartId, endRowId: nextEndId });
          }
        });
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

  deleteColumns(sheetId: string, index: number, count: number, origin = 'local-univer'): void {
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      const actualCount = Math.min(count, Math.max(0, colOrder.length - index));
      if (actualCount <= 0) return;
      const oldOrder = colOrder.toArray();
      const oldIdxMap = new Map<string, number>();
      oldOrder.forEach((id, i) => oldIdxMap.set(id, i));

      const removedIds = new Set<string>();
      for (let i = 0; i < actualCount; i++) {
        removedIds.add(oldOrder[index + i]);
      }
      colOrder.delete(index, actualCount);
      const newOrder = colOrder.toArray();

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
      if (merges) {
        const delStart = index;
        const delEnd = index + actualCount - 1;
        merges.forEach((merge, key) => {
          const sc = oldIdxMap.get(merge.startColId);
          const ec = oldIdxMap.get(merge.endColId);
          if (sc === undefined || ec === undefined) {
            merges.delete(key);
            return;
          }
          const minC = Math.min(sc, ec);
          const maxC = Math.max(sc, ec);
          if (maxC < delStart || minC > delEnd) return;
          if (minC >= delStart && maxC <= delEnd) {
            merges.delete(key);
            return;
          }
          // Shrink overlapping multi-column merge cleanly instead of deleting the entire merge
          const newStartIdx = minC >= delStart ? delStart : minC;
          const removedOverlap = Math.min(maxC, delEnd) - Math.max(minC, delStart) + 1;
          const newSpan = maxC - minC + 1 - removedOverlap;
          const newEndIdx = newStartIdx + newSpan - 1;
          const nextStartId = newOrder[newStartIdx];
          const nextEndId = newOrder[newEndIdx];
          if (!nextStartId || !nextEndId || (nextStartId === nextEndId && merge.startRowId === merge.endRowId)) {
            merges.delete(key);
          } else {
            merges.set(key, { ...merge, startColId: nextStartId, endColId: nextEndId });
          }
        });
      }
    }, origin);
  }

  /**
   * Moves `count` contiguous rows starting at `fromRow` to pre-move destination `toRow`
   * (matching Univer MoveRowsMutation semantics). Because cells, rowMeta, and merges are keyed
   * by stable logical row IDs, splicing `rowOrder` relocates all data with zero drift.
   */
  moveRows(
    sheetId: string,
    fromRow: number,
    count: number,
    toRow: number,
    origin = 'local-univer',
  ): void {
    if (count <= 0 || fromRow < 0 || toRow < 0) return;
    if (toRow >= fromRow && toRow <= fromRow + count) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
      const requiredLen = Math.max(fromRow + count, toRow);
      this.ensureAxisLength(rowOrder, requiredLen, 'r');
      const arr = rowOrder.toArray();
      const moved = arr.slice(fromRow, fromRow + count);
      if (moved.length === 0) return;
      rowOrder.delete(fromRow, moved.length);
      const insertIdx = toRow > fromRow ? Math.max(0, Math.min(rowOrder.length, toRow - moved.length)) : Math.max(0, Math.min(rowOrder.length, toRow));
      rowOrder.insert(insertIdx, moved);
    }, origin);
  }

  /**
   * Moves `count` contiguous columns starting at `fromCol` to pre-move destination `toCol`
   * (matching Univer MoveColsMutation semantics).
   */
  moveColumns(
    sheetId: string,
    fromCol: number,
    count: number,
    toCol: number,
    origin = 'local-univer',
  ): void {
    if (count <= 0 || fromCol < 0 || toCol < 0) return;
    if (toCol >= fromCol && toCol <= fromCol + count) return;
    this.doc.transact(() => {
      const sheet = this.getSheetMap(sheetId);
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      const requiredLen = Math.max(fromCol + count, toCol);
      this.ensureAxisLength(colOrder, requiredLen, 'c');
      const arr = colOrder.toArray();
      const moved = arr.slice(fromCol, fromCol + count);
      if (moved.length === 0) return;
      colOrder.delete(fromCol, moved.length);
      const insertIdx = toCol > fromCol ? Math.max(0, Math.min(colOrder.length, toCol - moved.length)) : Math.max(0, Math.min(colOrder.length, toCol));
      colOrder.insert(insertIdx, moved);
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
      const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      let maxRow = 0;
      let maxCol = 0;
      for (const r of ranges) {
        maxRow = Math.max(maxRow, r.startRow, r.endRow);
        maxCol = Math.max(maxCol, r.startColumn, r.endColumn);
      }
      this.ensureAxisLength(rowOrder, maxRow + 1, 'r');
      this.ensureAxisLength(colOrder, maxCol + 1, 'c');
      const rowIds = rowOrder.toArray();
      const colIds = colOrder.toArray();

      for (const r of ranges) {
        const sr = Math.min(r.startRow, r.endRow);
        const er = Math.max(r.startRow, r.endRow);
        const sc = Math.min(r.startColumn, r.endColumn);
        const ec = Math.max(r.startColumn, r.endColumn);
        const startRowId = rowIds[sr];
        const endRowId = rowIds[er];
        const startColId = colIds[sc];
        const endColId = colIds[ec];
        if (!startRowId || !endRowId || !startColId || !endColId) continue;
        // Remove any duplicate with identical anchors
        merges.forEach((existing, key) => {
          if (
            existing.startRowId === startRowId &&
            existing.endRowId === endRowId &&
            existing.startColId === startColId &&
            existing.endColId === endColId
          ) {
            merges!.delete(key);
          }
        });
        merges.set(makeStableId('m'), {
          startRowId,
          endRowId,
          startColId,
          endColId,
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
      const colOrder = sheet.get('colOrder') as Y.Array<string>;
      let maxCol = -1;
      for (const { col } of updates) {
        if (col > maxCol) maxCol = col;
      }
      if (maxCol < 0) return;
      this.ensureAxisLength(colOrder, maxCol + 1, 'c');
      const colIds = colOrder.toArray();
      for (const { col, data } of updates) {
        if (col < 0) continue;
        const colId = colIds[col];
        if (!colId) continue;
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
      const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
      let maxRow = -1;
      for (const { row } of updates) {
        if (row > maxRow) maxRow = row;
      }
      if (maxRow < 0) return;
      this.ensureAxisLength(rowOrder, maxRow + 1, 'r');
      const rowIds = rowOrder.toArray();
      for (const { row, data } of updates) {
        if (row < 0) continue;
        const rowId = rowIds[row];
        if (!rowId) continue;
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

    const styles = this.getStyles();
    const resources = this.readAllResources();
    const dateSystem = unwrapYValue<string>(wb.get('dateSystem'));
    const activeSheetId = unwrapYValue<string>(wb.get('activeSheetId'));
    const defaultStyle = unwrapYValue<string | Record<string, unknown>>(wb.get('defaultStyle'));
    const charts = this.listCharts();
    const definedNames = this.listDefinedNames();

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
      ...(definedNames.length > 0 ? { definedNames } : {}),
    };
  }
}
