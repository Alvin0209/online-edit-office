import { memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
import { numfmt } from '@univerjs/core';
import { createUniver, defaultTheme, LocaleType, mergeLocales } from '@univerjs/presets';
import { CalculationMode, UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';
import '@univerjs/preset-sheets-core/lib/index.css';
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing';
import UniverPresetSheetsDrawingZhCN from '@univerjs/preset-sheets-drawing/locales/zh-CN';
import '@univerjs/preset-sheets-drawing/lib/index.css';
import { UniverSheetsHyperLinkPreset } from '@univerjs/preset-sheets-hyper-link';
import UniverPresetSheetsHyperLinkZhCN from '@univerjs/preset-sheets-hyper-link/locales/zh-CN';
import '@univerjs/preset-sheets-hyper-link/lib/index.css';
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting';
import UniverPresetSheetsConditionalFormattingZhCN from '@univerjs/preset-sheets-conditional-formatting/locales/zh-CN';
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css';
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter';
import UniverPresetSheetsFilterZhCN from '@univerjs/preset-sheets-filter/locales/zh-CN';
import '@univerjs/preset-sheets-filter/lib/index.css';
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note';
import UniverPresetSheetsNoteZhCN from '@univerjs/preset-sheets-note/locales/zh-CN';
import '@univerjs/preset-sheets-note/lib/index.css';
import {
  type DocRole,
  type MergeRegion,
  type SheetCellData,
  type SheetChartConfig,
  type SheetColumnData,
  type SheetFreezeConfig,
  type SheetRowData,
  type SheetSnapshotView,
  UniverYjsModel,
  type WorkbookSnapshotView,
  YDOC_ROOTS,
  computeSheetAutoFit,
  computeSmartChartAnchor,
  formatA1Cell,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlertTriangle,
  BarChart3,
  ChevronDown,
  Download,
  Eye,
  EyeOff,
  Filter,
  LayoutTemplate,
  Maximize2,
  Pin,
  Printer,
  RefreshCw,
  ShieldAlert,
  Upload,
} from 'lucide-react';
import { api } from '../api';
import { prepareXlsxSnapshot, readUnformattedCell } from '../exporters/xlsxCells';
import { UPLOAD_CONFIG_BY_TYPE, fileToBase64, stripExtension, validateUploadFile } from '../fileUploadUtils';
import type { PrintDocumentSource } from '../print/printEngine';
import {
  type LiveCellReader,
  SheetChartHostBridge,
  SheetChartSvg,
  createUniverEmbeddedChartComponent,
  renderSheetChartToPngBase64,
  resolveChartDataset,
} from './SheetChartEngine';
import { ChartBuilderModal } from './ChartBuilderModal';

interface PeerCellCursor {
  clientId: number;
  name: string;
  color: string;
  sheetId: string;
  row: number;
  col: number;
  ref: string;
}

interface UniverSheetPaneProps {
  ydoc: Y.Doc;
  provider?: HocuspocusProvider;
  docId?: string;
  docTitle: string;
  role: DocRole;
  canEdit: boolean;
  userId?: string;
  userName?: string;
  userColor?: string;
  dataReady: boolean;
  onOpenTemplates?: () => void;
  onSheetReplaced?: (msg: string) => void;
  onSelectionChange?: (sel: { sheetId: string; sheetName: string; rangeA1: string }) => void;
  onRegisterPrintProvider?: (fn: (() => PrintDocumentSource | null) | null) => void;
  onOpenPrintPreview?: (source: PrintDocumentSource) => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
  isActiveView?: boolean;
}

const EMPTY_WORKBOOK_STUB: WorkbookSnapshotView = {
  id: '',
  name: '',
  sheetOrder: [],
  sheets: {},
};

const OFFICE_CUSTOM_FONTS = [
  { value: 'Microsoft YaHei', label: '微软雅黑' },
  { value: 'SimSun', label: '宋体' },
  { value: 'SimHei', label: '黑体' },
  { value: 'KaiTi', label: '楷体' },
  { value: 'FangSong', label: '仿宋' },
  { value: 'DengXian', label: '等线' },
  { value: 'PingFang SC', label: 'PingFang SC' },
  { value: 'Calibri', label: 'Calibri' },
  { value: 'Arial', label: 'Arial' },
  { value: 'JetBrains Mono', label: 'JetBrains Mono' },
];

function colIndexToLetters(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

const TRACKED_MUTATIONS = new Set([
  'sheet.mutation.set-range-values',
  'sheet.mutation.set.numfmt',
  'sheet.mutation.remove.numfmt',
  'sheet.mutation.insert-row',
  'sheet.mutation.remove-rows',
  'sheet.mutation.remove-row',
  'sheet.mutation.insert-col',
  'sheet.mutation.remove-col',
  'sheet.mutation.remove-cols',
  'sheet.mutation.add-worksheet-merge',
  'sheet.mutation.remove-worksheet-merge',
  'sheet.mutation.set-worksheet-col-width',
  'sheet.mutation.set-col-hidden',
  'sheet.mutation.set-col-visible',
  'sheet.mutation.set-col-data',
  'sheet.mutation.set-worksheet-row-height',
  'sheet.mutation.set-worksheet-row-auto-height',
  'sheet.mutation.set-worksheet-row-is-auto-height',
  'sheet.mutation.set-row-hidden',
  'sheet.mutation.set-row-visible',
  'sheet.mutation.set-row-data',
  'sheet.mutation.set-frozen',
  'sheet.mutation.insert-sheet',
  'sheet.mutation.remove-sheet',
  'sheet.mutation.set-worksheet-name',
  'sheet.mutation.set-worksheet-order',
  'sheet.mutation.set-worksheet-hidden',
  'sheet.mutation.set-tab-color',
  'sheet.mutation.toggle-gridlines',
  'sheet.mutation.set-gridlines-color',
  'sheet.mutation.move-range',
  'sheet.mutation.reorder-range',
  'sheet.mutation.move-rows',
  'sheet.mutation.move-columns',
  // Conditional Formatting
  'sheet.mutation.add-conditional-rule',
  'sheet.mutation.set-conditional-rule',
  'sheet.mutation.delete-conditional-rule',
  'sheet.mutation.move-conditional-rule',
  'sheet.command.clear-range-conditional-rule',
  'sheet.command.clear-worksheet-conditional-rule',
  // AutoFilter
  'sheet.mutation.set-filter-range',
  'sheet.mutation.set-filter-criteria',
  'sheet.mutation.remove-filter',
  // Cell Notes
  'sheet.mutation.update-note',
  'sheet.mutation.remove-note',
  'sheet.mutation.update-note-position',
  // Hyperlinks
  'sheets.mutation.add-hyper-link',
  'sheets.mutation.update-hyper-link',
  'sheets.mutation.remove-hyper-link',
  'sheets.mutation.update-hyper-link-ref',
  'sheets.mutation.update-rich-hyper-link',
  // Background image
  'sheet.mutation.set-worksheet-background-image',
]);

const CF_MUTATIONS = new Set([
  'sheet.mutation.add-conditional-rule',
  'sheet.mutation.set-conditional-rule',
  'sheet.mutation.delete-conditional-rule',
  'sheet.mutation.move-conditional-rule',
  'sheet.command.clear-range-conditional-rule',
  'sheet.command.clear-worksheet-conditional-rule',
]);

const FILTER_MUTATIONS = new Set([
  'sheet.mutation.set-filter-range',
  'sheet.mutation.set-filter-criteria',
  'sheet.mutation.remove-filter',
]);

const NOTE_MUTATIONS = new Set([
  'sheet.mutation.update-note',
  'sheet.mutation.remove-note',
  'sheet.mutation.update-note-position',
]);

const HYPERLINK_MUTATIONS = new Set([
  'sheets.mutation.add-hyper-link',
  'sheets.mutation.update-hyper-link',
  'sheets.mutation.remove-hyper-link',
  'sheets.mutation.update-hyper-link-ref',
  'sheets.mutation.update-rich-hyper-link',
]);

function hashStyleKey(styleObj: Record<string, unknown>): string {
  const str = JSON.stringify(styleObj);
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `su_${(h >>> 0).toString(36)}`;
}

function cellSignature(cell: SheetCellData | null | undefined): string {
  if (!cell) return '';
  if (cell.f) return `f:${cell.f}|v:${cell.v ?? ''}|s:${cell.s ?? ''}|t:${cell.t ?? ''}`;
  if (cell.p) return `p:${JSON.stringify(cell.p)}|v:${cell.v ?? ''}|s:${cell.s ?? ''}`;
  return `v:${cell.v === undefined || cell.v === null ? '' : String(cell.v)}|t:${cell.t ?? ''}|s:${cell.s ?? ''}`;
}

function isTypingOutsideSheet(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  if (target.closest('.univer-canvas-host')) {
    return target.tagName === 'TEXTAREA' || target.tagName === 'INPUT' || target.isContentEditable;
  }
  return target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable;
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatCellDisplayWithNumfmt(
  rawVal: unknown,
  style: Record<string, any> | undefined,
  dateSystem?: string,
  cellType?: number,
): string {
  if (rawVal === null || rawVal === undefined) return '';
  if (cellType === 3) {
    return rawVal === 1 || rawVal === true || String(rawVal).toUpperCase() === 'TRUE' ? 'TRUE' : 'FALSE';
  }
  const pattern = typeof style?.n?.pattern === 'string' ? style.n.pattern : '';
  if (typeof rawVal === 'number' && Number.isFinite(rawVal) && pattern && pattern !== 'General' && pattern !== '@') {
    try {
      const opts: Record<string, unknown> = { locale: 'zh-CN', skipChar: ' ', fillChar: false };
      if (dateSystem === 'date1904') opts.dateSystem = 'date1904';
      return numfmt.format(pattern, rawVal, opts as any);
    } catch {
      return String(rawVal);
    }
  }
  return String(rawVal);
}

function readIsDocumentDark(): boolean {
  return typeof document !== 'undefined' && document.documentElement.getAttribute('data-theme') === 'dark';
}

function spawnFormulaWorker(): Worker | null {
  try {
    return new Worker(new URL('../workers/univer.worker.ts', import.meta.url), { type: 'module' });
  } catch (err) {
    console.warn('[univer] Web Worker init fallback to main thread:', err);
    return null;
  }
}

/**
 * High-performance Univer OSS (Apache-2.0) Canvas Spreadsheet:
 *  - Eagerly pre-warms formula Web Worker while Yjs sync is in flight
 *  - O(1) bridge accessors, incremental Y.Map styles/resources, and zero per-click snapshot storms
 *  - Per-sheet cell caches, incremental formula-coord error scanning, and decoupled FloatDom chart layout
 *  - Native dark mode sync, Ribbon Undo/Redo routing to Y.UndoManager, full CF/Filter/Note/Hyperlink/Drawing persistence
 *  - Formatted numfmt AutoFit, Freeze dropdown, clean Print/PDF preview, and lazy ExcelJS native chart exporter
 */
function UniverSheetPaneImpl({
  ydoc,
  provider,
  docId,
  docTitle,
  role,
  canEdit,
  userId,
  userName,
  userColor,
  dataReady,
  onOpenTemplates,
  onSheetReplaced,
  onSelectionChange,
  onRegisterPrintProvider,
  onOpenPrintPreview,
  onNotify,
  isActiveView = true,
}: UniverSheetPaneProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const univerApiRef = useRef<any>(null);
  const flushOutboundRef = useRef<(() => void) | null>(null);
  const sheetFileInputRef = useRef<HTMLInputElement | null>(null);
  const freezeBtnRef = useRef<HTMLButtonElement | null>(null);
  const prewarmedWorkerRef = useRef<Worker | null>(null);
  const unitIdRef = useRef<string>('wb_1');
  const canEditRef = useRef(canEdit);
  const docTitleRef = useRef(docTitle);
  const chartModalOpenRef = useRef(false);
  const activeSheetIdRef = useRef<string>('sheet_01');
  const isActiveViewRef = useRef<boolean>(isActiveView);
  isActiveViewRef.current = isActiveView;
  const selectionCoordsRef = useRef<{ row: number; col: number }>({ row: 0, col: 0 });
  const mountedFloatDomsRef = useRef<
    Map<string, { sheetId: string; anchorSig: string; dispose: () => void }>
  >(new Map());
  const chartBridgeRef = useRef<SheetChartHostBridge | null>(null);
  if (!chartBridgeRef.current) {
    chartBridgeRef.current = new SheetChartHostBridge({
      wb: EMPTY_WORKBOOK_STUB,
      canEdit,
      version: 0,
      onUpdateChart: () => {},
      onEditChart: () => {},
      onDeleteChart: () => {},
    });
  }

  const [ready, setReady] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [printing, setPrinting] = useState(false);
  const [importingSheet, setImportingSheet] = useState(false);
  const [workerError, setWorkerError] = useState<string | null>(null);
  const [mountNonce, setMountNonce] = useState(0);
  const [peerCursors, setPeerCursors] = useState<PeerCellCursor[]>([]);
  const [activeSheetId, setActiveSheetId] = useState<string>(() => {
    try {
      return new UniverYjsModel(ydoc).getActiveSheetId() || 'sheet_01';
    } catch {
      return 'sheet_01';
    }
  });
  const [selectionRangeA1, setSelectionRangeA1] = useState<string>('A1');
  const [wbSnapVersion, setWbSnapVersion] = useState(0);
  const [chartLayoutVersion, setChartLayoutVersion] = useState(0);
  const [chromeVersion, setChromeVersion] = useState(0);
  const [chartsVisible, setChartsVisible] = useState(true);
  const [chartModalOpen, setChartModalOpen] = useState(false);
  const [editingChart, setEditingChart] = useState<SheetChartConfig | null>(null);
  const [freezeMenuPos, setFreezeMenuPos] = useState<{ left: number; top: number } | null>(null);
  const [formulaErrors, setFormulaErrors] = useState<
    Array<{ sheetId: string; sheetName: string; row: number; col: number; value: string }>
  >([]);
  const [bootUnlocked, setBootUnlocked] = useState(
    () => dataReady || ydoc.getMap(YDOC_ROOTS.WORKBOOK).has('sheets'),
  );

  canEditRef.current = canEdit;
  docTitleRef.current = docTitle;
  chartModalOpenRef.current = chartModalOpen;

  // Eagerly instantiate formula Web Worker on mount while Yjs sync is still in flight
  useEffect(() => {
    if (!prewarmedWorkerRef.current) {
      prewarmedWorkerRef.current = spawnFormulaWorker();
    }
    return () => {
      if (prewarmedWorkerRef.current) {
        try {
          prewarmedWorkerRef.current.terminate();
        } catch {
          // ignore
        }
        prewarmedWorkerRef.current = null;
      }
    };
  }, []);

  useEffect(() => {
    if (bootUnlocked) return;
    if (dataReady || ydoc.getMap(YDOC_ROOTS.WORKBOOK).has('sheets')) {
      setBootUnlocked(true);
    }
  }, [dataReady, ydoc, bootUnlocked]);

  // Close Freeze dropdown on outside click or Escape
  useEffect(() => {
    if (!freezeMenuPos) return;
    const onPointerDown = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('.excel-freeze-menu') || target?.closest('[data-freeze-trigger="true"]')) return;
      setFreezeMenuPos(null);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setFreezeMenuPos(null);
    };
    window.addEventListener('mousedown', onPointerDown);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('mousedown', onPointerDown);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [freezeMenuPos]);

  useEffect(() => {
    const awareness = provider?.awareness;
    if (!awareness) return;
    const syncCursors = () => {
      const list: PeerCellCursor[] = [];
      const selfId = awareness.clientID;
      awareness.getStates().forEach((st: any, cid: number) => {
        if (cid === selfId) return;
        const sc = st?.sheetCursor;
        const u = st?.user;
        if (sc && typeof sc.ref === 'string') {
          list.push({
            clientId: cid,
            name: u?.name ?? '协作者',
            color: u?.color ?? '#2563EB',
            sheetId: sc.sheetId ?? 'sheet_01',
            row: Number(sc.row ?? 0),
            col: Number(sc.col ?? 0),
            ref: sc.ref,
          });
        }
      });
      setPeerCursors(list);
    };
    syncCursors();
    awareness.on('change', syncCursors);
    return () => {
      awareness.off('change', syncCursors);
      awareness.setLocalStateField('sheetCursor', null);
    };
  }, [provider]);

  useEffect(() => {
    if (!bootUnlocked) return;
    const hostEl = containerRef.current;
    if (!hostEl) return;

    // Mount each Univer instance in a dedicated isolated child <div> so deferred dispose()
    // never collides with a freshly created instance during fast sheet switching or worker reloads.
    const container = document.createElement('div');
    container.style.width = '100%';
    container.style.height = '100%';
    hostEl.appendChild(container);

    let disposed = false;
    setWorkerError(null);
    setFormulaErrors([]);
    const model = new UniverYjsModel(ydoc);
    const workbookRoot = ydoc.getMap(YDOC_ROOTS.WORKBOOK);
    const undoManager = new Y.UndoManager(workbookRoot, {
      trackedOrigins: new Set(['local-univer', 'local-smart-transform', 'local-univer-programmatic']),
      captureTimeout: 400,
    });
    undoManagerRef.current = undoManager;

    // Per-sheet applied cell signature cache: sheetId -> Map<"r:c", sig>
    const appliedCells = new Map<string, Map<string, string>>();
    const getSheetAppliedMap = (sid: string): Map<string, string> => {
      let map = appliedCells.get(sid);
      if (!map) {
        map = new Map<string, string>();
        appliedCells.set(sid, map);
      }
      return map;
    };

    // Incremental formula coordinate registry: sheetId -> Set<"r:c">
    const formulaCellCoords = new Map<string, Set<string>>();
    const trackFormulaCoord = (sid: string, r: number, c: number, hasFormula: boolean) => {
      const key = `${r}:${c}`;
      let set = formulaCellCoords.get(sid);
      if (hasFormula) {
        if (!set) {
          set = new Set<string>();
          formulaCellCoords.set(sid, set);
        }
        set.add(key);
      } else if (set) {
        set.delete(key);
      }
    };

    // Already-synced style IDs to skip redundant deep-cloning & style upserts
    const knownSyncedStyles = new Set<string>();

    let isRemoteSyncing = false;

    const sheetRowIndexCache = new Map<string, Map<string, number>>();
    const sheetColIndexCache = new Map<string, Map<string, number>>();

    const rebuildSheetAxisCache = (sid: string) => {
      const sheets = workbookRoot.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
      const sheet = sheets?.get(sid);
      if (!sheet) return;
      const rMap = new Map<string, number>();
      const cMap = new Map<string, number>();
      const rArr = (sheet.get('rowOrder') as Y.Array<string> | undefined)?.toArray() ?? [];
      const cArr = (sheet.get('colOrder') as Y.Array<string> | undefined)?.toArray() ?? [];
      for (let i = 0; i < rArr.length; i++) rMap.set(rArr[i], i);
      for (let i = 0; i < cArr.length; i++) cMap.set(cArr[i], i);
      sheetRowIndexCache.set(sid, rMap);
      sheetColIndexCache.set(sid, cMap);
    };

    const rebuildAllAxisCaches = () => {
      sheetRowIndexCache.clear();
      sheetColIndexCache.clear();
      for (const sid of model.getSheetOrder()) rebuildSheetAxisCache(sid);
    };
    rebuildAllAxisCaches();

    const rebuildFormulaCoordsForSheet = (sid: string) => {
      const sheets = workbookRoot.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
      const sheet = sheets?.get(sid);
      if (!sheet) {
        formulaCellCoords.delete(sid);
        return;
      }
      if (!sheetRowIndexCache.has(sid) || !sheetColIndexCache.has(sid)) {
        rebuildSheetAxisCache(sid);
      }
      const rMap = sheetRowIndexCache.get(sid)!;
      const cMap = sheetColIndexCache.get(sid)!;
      const cells = sheet.get('cells') as Y.Map<SheetCellData> | undefined;
      const nextSet = new Set<string>();
      cells?.forEach((cell, rawKey) => {
        if (!cell?.f) return;
        const sep = rawKey.indexOf(':');
        if (sep < 0) return;
        const r = rMap.get(rawKey.slice(0, sep));
        const c = cMap.get(rawKey.slice(sep + 1));
        if (r !== undefined && c !== undefined) {
          nextSet.add(`${r}:${c}`);
        }
      });
      if (nextSet.size > 0) formulaCellCoords.set(sid, nextSet);
      else formulaCellCoords.delete(sid);
    };

    // 1. Consume eager pre-warmed Web Worker (or spawn fresh after crash recovery)
    let formulaWorker: Worker | undefined;
    if (prewarmedWorkerRef.current) {
      formulaWorker = prewarmedWorkerRef.current;
      prewarmedWorkerRef.current = null;
    } else {
      formulaWorker = spawnFormulaWorker() ?? undefined;
    }
    if (formulaWorker) {
      formulaWorker.addEventListener('error', (ev) => {
        if (disposed) return;
        setWorkerError(ev.message || '公式计算线程异常中断');
      });
      formulaWorker.addEventListener('messageerror', () => {
        if (disposed) return;
        setWorkerError('公式引擎通信序列化失败');
      });
      formulaWorker.addEventListener('message', (ev) => {
        if (disposed) return;
        if (ev.data?.type === 'ONLINE_OFFICE_WORKER_ERROR') {
          setWorkerError(String(ev.data.message || '公式计算引擎异常'));
        }
      });
    }

    const isEditable = canEditRef.current;
    const { univer, univerAPI } = createUniver({
      locale: LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: mergeLocales(
          UniverPresetSheetsCoreZhCN,
          UniverPresetSheetsDrawingZhCN,
          UniverPresetSheetsHyperLinkZhCN,
          UniverPresetSheetsConditionalFormattingZhCN,
          UniverPresetSheetsFilterZhCN,
          UniverPresetSheetsNoteZhCN,
        ),
      },
      theme: defaultTheme,
      presets: [
        UniverSheetsCorePreset({
          container,
          workerURL: formulaWorker,
          header: isEditable,
          toolbar: isEditable,
          contextMenu: isEditable,
          formulaBar: true,
          customFontFamily: OFFICE_CUSTOM_FONTS,
          footer: {
            sheetBar: true,
            statisticBar: true,
            menus: isEditable,
            zoomSlider: true,
            addSheetButtonConfig: { show: isEditable },
          },
          formula: {
            initialFormulaComputing: CalculationMode.WHEN_EMPTY,
          },
          sheets: {
            selectionAnimation: false,
            isRowStylePrecedeColumnStyle: true,
            autoHeightForMergedCells: true,
            disableForceStringMark: true,
          },
        }),
        UniverSheetsDrawingPreset(),
        UniverSheetsHyperLinkPreset(),
        UniverSheetsConditionalFormattingPreset(),
        UniverSheetsFilterPreset(),
        UniverSheetsNotePreset(),
      ],
    });

    // Native Dark Mode synchronization with <html data-theme>
    const syncUniverDarkMode = () => {
      if (disposed) return;
      try {
        univerAPI.toggleDarkMode?.(readIsDocumentDark());
      } catch {
        // ignore if dark mode API unavailable
      }
    };
    syncUniverDarkMode();
    const themeObserver =
      typeof MutationObserver !== 'undefined'
        ? new MutationObserver(syncUniverDarkMode)
        : null;
    themeObserver?.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ['data-theme'],
    });

    let initialActiveSheetId: string | undefined;
    const appliedFilterSignatures = new Map<string, string>();
    const appliedCfSignatures = new Map<string, string>();
    const appliedNoteSignatures = new Map<string, string>();

    const buildInitialWorkbookData = () => {
      const snap = model.toWorkbookSnapshot();
      const targetUnitId = snap.id || 'wb_1';
      initialActiveSheetId = snap.activeSheetId;
      if (snap.styles) {
        for (const styleId of Object.keys(snap.styles)) {
          knownSyncedStyles.add(styleId);
        }
      }
      const sheetsObj: Record<string, any> = {};
      for (const sid of snap.sheetOrder) {
        const s = snap.sheets[sid];
        if (!s) continue;
        sheetsObj[sid] = {
          id: s.id,
          name: s.name,
          rowCount: Math.max(120, s.rowCount),
          columnCount: Math.max(26, s.columnCount),
          defaultColumnWidth: s.defaultColumnWidth ?? 116,
          defaultRowHeight: s.defaultRowHeight ?? 26,
          cellData: s.cellData,
          mergeData: s.mergeData,
          ...(s.columnData ? { columnData: s.columnData } : {}),
          ...(s.rowData ? { rowData: s.rowData } : {}),
          ...(s.freeze ? { freeze: s.freeze } : {}),
          ...(s.showGridlines !== undefined ? { showGridlines: s.showGridlines } : {}),
          ...(s.gridlinesColor ? { gridlinesColor: s.gridlinesColor } : {}),
          ...(s.tabColor ? { tabColor: s.tabColor } : {}),
          ...(s.hidden !== undefined ? { hidden: s.hidden } : {}),
          ...(s.zoomRatio !== undefined ? { zoomRatio: s.zoomRatio } : {}),
          ...(s.rightToLeft !== undefined ? { rightToLeft: s.rightToLeft } : {}),
          ...(s.defaultStyle !== undefined ? { defaultStyle: s.defaultStyle } : {}),
          ...(s.rowHeader ? { rowHeader: s.rowHeader } : {}),
          ...(s.columnHeader ? { columnHeader: s.columnHeader } : {}),
          ...(s.backgroundImage ? { backgroundImage: s.backgroundImage } : {}),
        };
        const sheetCache = getSheetAppliedMap(sid);
        for (const [rStr, cols] of Object.entries(s.cellData)) {
          const rNum = Number(rStr);
          for (const [cStr, cell] of Object.entries(cols)) {
            sheetCache.set(`${rStr}:${cStr}`, cellSignature(cell));
            if (cell.f) {
              trackFormulaCoord(sid, rNum, Number(cStr), true);
            }
          }
        }
      }
      if (Object.keys(sheetsObj).length === 0) {
        sheetsObj.sheet_01 = {
          id: 'sheet_01',
          name: '工作表1',
          rowCount: 200,
          columnCount: 26,
          cellData: {},
        };
      }
      const normalizedResources = snap.resources?.map((res) => {
        if (res.name === 'SHEET_FILTER_PLUGIN') {
          try {
            const parsed = JSON.parse(res.data) as Record<string, any>;
            for (const [sid, val] of Object.entries(parsed)) {
              appliedFilterSignatures.set(sid, JSON.stringify(val?.ref ?? null));
            }
          } catch {
            // ignore
          }
        } else if (res.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN') {
          try {
            const parsed = JSON.parse(res.data) as Record<string, any>;
            for (const [sid, val] of Object.entries(parsed)) {
              appliedCfSignatures.set(sid, JSON.stringify(val ?? []));
            }
          } catch {
            // ignore
          }
        } else if (res.name === 'SHEET_NOTE_PLUGIN') {
          try {
            const parsed = JSON.parse(res.data) as Record<string, any>;
            for (const [sid, val] of Object.entries(parsed)) {
              appliedNoteSignatures.set(sid, JSON.stringify(val ?? {}));
            }
          } catch {
            // ignore
          }
        }
        if (res.name !== 'SHEET_DRAWING_PLUGIN') return res;
        try {
          const parsed = JSON.parse(res.data) as Record<string, { data?: Record<string, { unitId?: string }> }>;
          for (const sheetEntry of Object.values(parsed)) {
            if (!sheetEntry?.data) continue;
            for (const drawing of Object.values(sheetEntry.data)) {
              drawing.unitId = targetUnitId;
              (drawing as Record<string, unknown>).allowTransform = isEditable;
            }
          }
          return { name: res.name, data: JSON.stringify(parsed) };
        } catch {
          return res;
        }
      });
      return {
        id: targetUnitId,
        name: docTitleRef.current,
        locale: LocaleType.ZH_CN,
        sheetOrder: Object.keys(sheetsObj),
        sheets: sheetsObj,
        ...(snap.dateSystem ? { dateSystem: snap.dateSystem as any } : {}),
        ...(snap.defaultStyle !== undefined ? { defaultStyle: snap.defaultStyle } : {}),
        ...(snap.styles ? { styles: snap.styles } : {}),
        ...(normalizedResources && normalizedResources.length > 0 ? { resources: normalizedResources } : {}),
      };
    };

    const workbook = univerAPI.createWorkbook(buildInitialWorkbookData());
    const unitId = workbook?.getId?.() ?? 'wb_1';
    if (initialActiveSheetId) {
      try {
        workbook?.setActiveSheet?.(initialActiveSheetId);
      } catch {
        // ignore hidden sheet
      }
    }
    const resolvedActiveSid =
      workbook?.getActiveSheet?.()?.getSheetId?.() ??
      initialActiveSheetId ??
      model.getSheetOrder()[0] ??
      'sheet_01';

    // Register our reactive embedded chart component natively inside Univer's FloatDom canvas engine
    try {
      const EmbeddedChartComp = createUniverEmbeddedChartComponent(chartBridgeRef.current!);
      (univerAPI as any).registerComponent?.('OnlineOfficeSheetChart', EmbeddedChartComp);
    } catch (regErr) {
      console.warn('[univer-chart] registerComponent warning:', regErr);
    }
    setActiveSheetId(resolvedActiveSid);
    univerApiRef.current = univerAPI;
    unitIdRef.current = unitId;
    setReady(true);
    setChromeVersion((v) => v + 1);
    if (model.hasCharts() || chartModalOpenRef.current) {
      setWbSnapVersion((v) => v + 1);
      setChartLayoutVersion((v) => v + 1);
    }

    // 2. Coalesced Outbound Queue: Local Univer Edits -> Y.Doc
    const pendingCellQueue = new Map<
      string,
      Map<string, { row: number; col: number; cell: SheetCellData | null }>
    >();
    const pendingStyles = new Map<string, Record<string, unknown>>();
    let outboundTimer: ReturnType<typeof setTimeout> | null = null;

    const flushOutboundQueue = () => {
      if (outboundTimer) {
        clearTimeout(outboundTimer);
        outboundTimer = null;
      }
      if (pendingStyles.size > 0) {
        const patch: Record<string, Record<string, unknown>> = {};
        pendingStyles.forEach((v, k) => {
          patch[k] = v;
        });
        pendingStyles.clear();
        try {
          model.upsertStyles(patch, 'local-univer');
          for (const k of Object.keys(patch)) knownSyncedStyles.add(k);
        } catch (err) {
          console.warn('[univer-bridge] style upsert skipped:', err);
        }
      }
      if (pendingCellQueue.size === 0) return;

      for (const [sheetId, cellMap] of pendingCellQueue.entries()) {
        const updates = Array.from(cellMap.values());
        if (updates.length > 0 && model.hasSheet(sheetId)) {
          try {
            model.setRangeCells(sheetId, updates, 'local-univer');
          } catch (err) {
            console.warn('[univer-bridge] outbound batch skipped:', err);
          }
        }
      }
      pendingCellQueue.clear();
      if (!disposed && (chartModalOpenRef.current || model.hasCharts())) {
        setWbSnapVersion((v) => v + 1);
      }
    };
    flushOutboundRef.current = flushOutboundQueue;

    const scheduleOutboundFlush = () => {
      if (outboundTimer) return;
      outboundTimer = setTimeout(flushOutboundQueue, 32);
    };

    const getCoreWorkbook = () => univerAPI.getActiveWorkbook?.()?.getWorkbook?.();
    const getCoreWorksheet = (sid: string) =>
      univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(sid)?.getSheet?.();

    const extractCanonicalCell = (
      rawWs: any,
      wbCore: any,
      row: number,
      col: number,
      fallback: any,
    ): SheetCellData | null => {
      const liveCell = rawWs?.getCellRaw?.(row, col) ?? fallback;
      if (!liveCell) return null;
      const cleaned: SheetCellData = {};
      if (liveCell.f !== undefined && liveCell.f !== null && liveCell.f !== '') {
        cleaned.f = String(liveCell.f);
        if (liveCell.v !== undefined && liveCell.v !== null) cleaned.v = liveCell.v;
      } else if (liveCell.v !== undefined && liveCell.v !== null) {
        cleaned.v = liveCell.v;
      }
      if (typeof liveCell.si === 'string' && liveCell.si) cleaned.si = liveCell.si;
      if (typeof liveCell.t === 'number') cleaned.t = liveCell.t;
      if (liveCell.p && typeof liveCell.p === 'object') {
        try {
          cleaned.p = structuredClone(liveCell.p);
        } catch {
          cleaned.p = JSON.parse(JSON.stringify(liveCell.p));
        }
      }
      if (liveCell.custom && typeof liveCell.custom === 'object') {
        cleaned.custom = JSON.parse(JSON.stringify(liveCell.custom));
      }

      if (typeof liveCell.s === 'string' && liveCell.s) {
        cleaned.s = liveCell.s;
        // Skip redundant deep-cloning when styleId is already synced in Y.Doc
        if (!knownSyncedStyles.has(liveCell.s) && !pendingStyles.has(liveCell.s)) {
          const styleDef = wbCore?.getStyles?.()?.get?.(liveCell.s);
          if (styleDef && typeof styleDef === 'object') {
            pendingStyles.set(liveCell.s, JSON.parse(JSON.stringify(styleDef)));
          }
        }
      } else if (liveCell.s && typeof liveCell.s === 'object' && Object.keys(liveCell.s).length > 0) {
        const plainStyle = JSON.parse(JSON.stringify(liveCell.s)) as Record<string, unknown>;
        const sid = hashStyleKey(plainStyle);
        cleaned.s = sid;
        if (!knownSyncedStyles.has(sid) && !pendingStyles.has(sid)) {
          pendingStyles.set(sid, plainStyle);
        }
      }

      const empty =
        cleaned.v === undefined &&
        cleaned.f === undefined &&
        cleaned.si === undefined &&
        cleaned.s === undefined &&
        cleaned.p === undefined &&
        cleaned.custom === undefined;
      return empty ? null : cleaned;
    };

    /**
     * Sparse range snapshot from live Univer worksheet — removes any 500x100 truncation cap
     * by iterating only populated matrix entries plus previously-applied keys in the target rectangle.
     */
    const queueRangeSnapshotFromLive = (sheetId: string, range: MergeRegion) => {
      const rawWs = getCoreWorksheet(sheetId);
      const wbCore = getCoreWorkbook();
      if (!rawWs) return;
      let sheetQueue = pendingCellQueue.get(sheetId);
      if (!sheetQueue) {
        sheetQueue = new Map();
        pendingCellQueue.set(sheetId, sheetQueue);
      }
      const sheetCache = getSheetAppliedMap(sheetId);
      const sr = Math.max(0, Math.min(range.startRow, range.endRow));
      const er = Math.max(range.startRow, range.endRow);
      const sc = Math.max(0, Math.min(range.startColumn, range.endColumn));
      const ec = Math.max(range.startColumn, range.endColumn);

      const visited = new Set<string>();
      const inspectCoord = (r: number, c: number) => {
        const coordKey = `${r}:${c}`;
        if (visited.has(coordKey)) return;
        visited.add(coordKey);
        const canonical = extractCanonicalCell(rawWs, wbCore, r, c, null);
        trackFormulaCoord(sheetId, r, c, Boolean(canonical?.f));
        const sig = cellSignature(canonical);
        if (sheetCache.get(coordKey) !== sig) {
          if (!canonical) sheetCache.delete(coordKey);
          else sheetCache.set(coordKey, sig);
          sheetQueue!.set(coordKey, { row: r, col: c, cell: canonical });
        }
      };

      const cellMatrix = rawWs.getCellMatrix?.();
      if (cellMatrix && typeof cellMatrix.forValue === 'function') {
        cellMatrix.forValue((r: number, c: number) => {
          if (r >= sr && r <= er && c >= sc && c <= ec) {
            inspectCoord(r, c);
          }
        });
        // Check previously-populated cells inside the target range that may have been cleared
        for (const coordKey of Array.from(sheetCache.keys())) {
          if (visited.has(coordKey)) continue;
          const sep = coordKey.indexOf(':');
          if (sep < 0) continue;
          const r = Number(coordKey.slice(0, sep));
          const c = Number(coordKey.slice(sep + 1));
          if (r >= sr && r <= er && c >= sc && c <= ec) {
            inspectCoord(r, c);
          }
        }
      } else {
        // Fallback if sparse matrix iterator unavailable
        const safeEr = Math.min(sr + 2000, er);
        const safeEc = Math.min(sc + 200, ec);
        for (let r = sr; r <= safeEr; r++) {
          for (let c = sc; c <= safeEc; c++) {
            inspectCoord(r, c);
          }
        }
      }

      if (sheetQueue.size > 0 || pendingStyles.size > 0) {
        scheduleOutboundFlush();
      }
    };

    // Ribbon Plugin Resource Persistence Helpers (CF, AutoFilter, Notes, Hyperlinks, Drawings)
    const persistSheetCf = (sheetId: string) => {
      try {
        const fSheet = univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId);
        if (!fSheet || typeof fSheet.getConditionalFormattingRules !== 'function') return;
        const rules = fSheet.getConditionalFormattingRules() ?? [];
        const cloned = JSON.parse(JSON.stringify(rules));
        appliedCfSignatures.set(sheetId, JSON.stringify(cloned));
        model.upsertPluginResource(
          'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
          (cur) => {
            const next = { ...cur };
            if (Array.isArray(cloned) && cloned.length > 0) next[sheetId] = cloned;
            else delete next[sheetId];
            return next;
          },
          'local-univer',
        );
      } catch {
        // ignore CF serialization error
      }
    };

    const persistSheetFilter = (sheetId: string) => {
      try {
        const fSheet = univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId);
        if (!fSheet || typeof fSheet.getFilter !== 'function') return;
        const filter = fSheet.getFilter();
        if (!filter) {
          appliedFilterSignatures.set(sheetId, 'null');
          model.upsertPluginResource(
            'SHEET_FILTER_PLUGIN',
            (cur) => {
              const next = { ...cur };
              delete next[sheetId];
              return next;
            },
            'local-univer',
          );
        } else {
          const rg = filter.getRange?.()?.getRange?.();
          if (rg) {
            const ref = {
              startRow: Number(rg.startRow),
              endRow: Number(rg.endRow),
              startColumn: Number(rg.startColumn),
              endColumn: Number(rg.endColumn),
            };
            const filterColumns: Array<Record<string, unknown>> = [];
            for (let c = ref.startColumn; c <= ref.endColumn; c++) {
              const crit = filter.getColumnFilterCriteria?.(c);
              if (crit) filterColumns.push(JSON.parse(JSON.stringify(crit)));
            }
            const cachedFilteredOut = Array.isArray(filter.getFilteredOutRows?.())
              ? filter.getFilteredOutRows()
              : [];
            appliedFilterSignatures.set(sheetId, JSON.stringify(ref));
            model.upsertPluginResource(
              'SHEET_FILTER_PLUGIN',
              (cur) => ({ ...cur, [sheetId]: { ref, filterColumns, cachedFilteredOut } }),
              'local-univer',
            );
          }
        }
        if (!disposed) setChromeVersion((v) => v + 1);
      } catch {
        // ignore filter serialization error
      }
    };

    const persistSheetNotes = (sheetId: string) => {
      try {
        const fSheet = univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId);
        if (!fSheet || typeof fSheet.getNotes !== 'function') return;
        const notes = fSheet.getNotes() ?? [];
        const sheetNotesObj: Record<number, Record<number, unknown>> = {};
        for (const n of notes) {
          if (!n || typeof n.row !== 'number' || typeof n.col !== 'number' || !n.note) continue;
          if (!sheetNotesObj[n.row]) sheetNotesObj[n.row] = {};
          sheetNotesObj[n.row][n.col] = {
            id: n.id || `nt_${sheetId}_${n.row}_${n.col}`,
            row: n.row,
            col: n.col,
            width: n.width ?? 220,
            height: n.height ?? 96,
            note: n.note,
            show: Boolean(n.show),
          };
        }
        appliedNoteSignatures.set(sheetId, JSON.stringify(sheetNotesObj));
        model.upsertPluginResource(
          'SHEET_NOTE_PLUGIN',
          (cur) => {
            const next = { ...cur };
            if (Object.keys(sheetNotesObj).length > 0) next[sheetId] = sheetNotesObj;
            else delete next[sheetId];
            return next;
          },
          'local-univer',
        );
      } catch {
        // ignore note serialization error
      }
    };

    const persistSheetHyperlink = (cmdId: string, sheetId: string, params: any) => {
      try {
        // 1. Capture rich-text cell hyperlink changes directly in Y.Doc cells
        const row =
          typeof params?.row === 'number'
            ? params.row
            : typeof params?.link?.row === 'number'
              ? params.link.row
              : undefined;
        const col =
          typeof params?.col === 'number'
            ? params.col
            : typeof params?.column === 'number'
              ? params.column
              : typeof params?.link?.column === 'number'
                ? params.link.column
                : undefined;
        if (row !== undefined && col !== undefined) {
          queueRangeSnapshotFromLive(sheetId, {
            startRow: row,
            endRow: row,
            startColumn: col,
            endColumn: col,
          });
        }

        // 2. Mirror structured hyperlink registry into SHEET_HYPER_LINK_PLUGIN
        model.upsertPluginResource(
          'SHEET_HYPER_LINK_PLUGIN',
          (cur) => {
            const list: any[] = Array.isArray(cur[sheetId]) ? [...cur[sheetId]] : [];
            if (cmdId === 'sheets.mutation.add-hyper-link' && params?.link?.id) {
              const filtered = list.filter((x) => x?.id !== params.link.id);
              filtered.push(JSON.parse(JSON.stringify(params.link)));
              return { ...cur, [sheetId]: filtered };
            }
            if (cmdId === 'sheets.mutation.update-hyper-link' && params?.id) {
              const nextList = list.map((x) =>
                x?.id === params.id ? { ...x, payload: params.payload?.payload ?? x.payload, display: params.payload?.display ?? x.display } : x,
              );
              return { ...cur, [sheetId]: nextList };
            }
            if (cmdId === 'sheets.mutation.update-hyper-link-ref' && params?.id) {
              const nextList = list.map((x) =>
                x?.id === params.id ? { ...x, row: params.row, column: params.column } : x,
              );
              return { ...cur, [sheetId]: nextList };
            }
            if (cmdId === 'sheets.mutation.remove-hyper-link' && params?.id) {
              const nextList = list.filter((x) => x?.id !== params.id);
              const next = { ...cur };
              if (nextList.length > 0) next[sheetId] = nextList;
              else delete next[sheetId];
              return next;
            }
            return cur;
          },
          'local-univer',
        );
      } catch {
        // ignore hyperlink sync error
      }
    };

    const persistSheetNonChartDrawings = (sheetId: string) => {
      try {
        const fSheet = univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId);
        if (!fSheet || typeof fSheet.getImages !== 'function') return;
        const chartIds = new Set(model.listCharts().map((c) => c.id));
        const images = fSheet.getImages() ?? [];
        const data: Record<string, unknown> = {};
        const order: string[] = [];
        for (const img of images) {
          const rawImg = (img as any)?._image ?? (img as any)?.toBuilder?.()?._image;
          const drawingId = rawImg?.drawingId ?? img?.getId?.();
          if (!drawingId || chartIds.has(drawingId) || mountedFloatDomsRef.current.has(drawingId)) continue;
          if (rawImg && rawImg.drawingType !== undefined && rawImg.drawingType !== 0) continue;
          if (!rawImg || typeof rawImg.source !== 'string') continue;
          data[drawingId] = JSON.parse(JSON.stringify(rawImg));
          order.push(drawingId);
        }
        model.upsertPluginResource(
          'SHEET_DRAWING_PLUGIN',
          (cur) => {
            const next = { ...cur };
            if (order.length > 0) next[sheetId] = { data, order };
            else delete next[sheetId];
            return next;
          },
          'local-univer',
        );
      } catch {
        // ignore drawing sync error
      }
    };

    // Incremental formula error scan — scans ONLY formulaCellCoords directly via getCoreWorksheet (zero toWorkbookSnapshot!)
    const FORMULA_ERR_RE = /^#(REF!|NAME\?|VALUE!|DIV\/0!|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i;
    let formulaScanTimer: ReturnType<typeof setTimeout> | null = null;

    const scanLiveFormulaErrors = () => {
      if (disposed) return;
      try {
        const found: typeof formulaErrors = [];
        for (const [sid, coords] of formulaCellCoords.entries()) {
          if (coords.size === 0 || !model.hasSheet(sid)) continue;
          const liveWs = getCoreWorksheet(sid);
          if (!liveWs) continue;
          const sheetName = model.getSheetName(sid);
          for (const coordKey of coords) {
            const sep = coordKey.indexOf(':');
            if (sep < 0) continue;
            const r = Number(coordKey.slice(0, sep));
            const c = Number(coordKey.slice(sep + 1));
            const liveVal = readUnformattedCell(liveWs, r, c)?.v;
            if (typeof liveVal === 'string' && FORMULA_ERR_RE.test(liveVal.trim())) {
              found.push({
                sheetId: sid,
                sheetName,
                row: r,
                col: c,
                value: liveVal.trim(),
              });
              if (found.length >= 40) break;
            }
          }
          if (found.length >= 40) break;
        }
        setFormulaErrors(found);
      } catch {
        // ignore transient errors during sheet disposal
      }
    };

    const scheduleFormulaRefreshAndScan = () => {
      if (formulaScanTimer) clearTimeout(formulaScanTimer);
      formulaScanTimer = setTimeout(() => {
        formulaScanTimer = null;
        if (disposed) return;
        if (chartModalOpenRef.current || model.hasCharts()) {
          setWbSnapVersion((v) => v + 1);
        }
        scanLiveFormulaErrors();
      }, 500);
    };

    // Initial scan once formula engine warms up
    scheduleFormulaRefreshAndScan();

    // Intercept Univer Ribbon Undo/Redo commands and route cleanly to Y.UndoManager
    const beforeCmdDisposable = univerAPI.addEvent(
      univerAPI.Event.BeforeCommandExecute,
      (event: any) => {
        if (disposed || !canEditRef.current) return;
        const id = event?.id;
        if (id === 'univer.command.undo') {
          event.cancel = true;
          flushOutboundQueue();
          undoManagerRef.current?.undo();
        } else if (id === 'univer.command.redo') {
          event.cancel = true;
          flushOutboundQueue();
          undoManagerRef.current?.redo();
        }
      },
    );

    const cmdDisposable = univerAPI.addEvent(
      univerAPI.Event.CommandExecuted,
      (command: any) => {
        if (disposed) return;
        const cmdId = command?.id;
        if (typeof cmdId !== 'string') return;

        if (cmdId === 'sheet.operation.set-worksheet-active') {
          const nextSid = String(command?.params?.subUnitId ?? '');
          if (nextSid) {
            setActiveSheetId(nextSid);
            setChromeVersion((v) => v + 1);
            if (onSelectionChange) {
              onSelectionChange({
                sheetId: nextSid,
                sheetName: model.getSheetName(nextSid),
                rangeA1: 'A1',
              });
            }
          }
          return;
        }

        if (
          cmdId === 'formula.mutation.set-formula-calculation-result' ||
          cmdId === 'formula.mutation.set-formula-calculation-notification'
        ) {
          scheduleFormulaRefreshAndScan();
          return;
        }

        // Persist user's native Excel canvas drag / resize / insert / Delete-key of embedded charts & non-chart images!
        if (
          (cmdId === 'sheet.command.insert-sheet-image' ||
            cmdId === 'sheet.command.set-sheet-image' ||
            cmdId === 'sheet.mutation.set-drawing-apply') &&
          canEditRef.current &&
          !isRemoteSyncing
        ) {
          try {
            const rawDrawings: any[] = Array.isArray(command?.params?.drawings)
              ? command.params.drawings
              : Array.isArray(command?.params?.objects)
                ? command.params.objects
                : [];
            const allCharts = model.listCharts();
            const chartById = new Map(allCharts.map((c) => [c.id, c]));
            let touchedNonChartSheetId: string | null = null;

            for (const d of rawDrawings) {
              const did = d?.drawingId;
              if (!did) continue;
              const existing = chartById.get(did);
              if (!existing) {
                if (d?.drawingType === 0 || (!mountedFloatDomsRef.current.has(did) && typeof d?.source === 'string')) {
                  touchedNonChartSheetId = String(d?.subUnitId ?? command?.params?.subUnitId ?? activeSheetId);
                }
                continue;
              }
              const st = d.sheetTransform ?? d.axisAlignSheetTransform;
              const tr = d.transform;
              if (st?.from && st?.to) {
                const nextAnchorRow = Math.max(0, Math.floor(Number(st.from.row ?? existing.anchorRow ?? 1)));
                const nextAnchorCol = Math.max(0, Math.floor(Number(st.from.column ?? existing.anchorCol ?? 6)));
                const nextRowOffset = Math.max(0, Math.round(Number(st.from.rowOffset ?? 0)));
                const nextColOffset = Math.max(0, Math.round(Number(st.from.columnOffset ?? 0)));
                const nextRowSpan = Math.max(
                  6,
                  Math.min(30, Math.floor(Number(st.to.row ?? nextAnchorRow + 12)) - nextAnchorRow + 1),
                );
                const nextColSpan = Math.max(
                  3,
                  Math.min(16, Math.floor(Number(st.to.column ?? nextAnchorCol + 4)) - nextAnchorCol + 1),
                );
                const nextW = tr?.width ? Math.max(240, Math.round(Number(tr.width))) : existing.w;
                const nextH = tr?.height ? Math.max(180, Math.round(Number(tr.height))) : existing.h;
                const nextX = tr?.left !== undefined ? Math.max(0, Math.round(Number(tr.left))) : existing.x;
                const nextY = tr?.top !== undefined ? Math.max(0, Math.round(Number(tr.top))) : existing.y;
                const changed =
                  nextAnchorRow !== existing.anchorRow ||
                  nextAnchorCol !== existing.anchorCol ||
                  nextRowOffset !== (existing.anchorRowOffset ?? 0) ||
                  nextColOffset !== (existing.anchorColOffset ?? 0) ||
                  nextRowSpan !== existing.rowSpan ||
                  nextColSpan !== existing.colSpan ||
                  Math.abs(nextW - existing.w) > 1 ||
                  Math.abs(nextH - existing.h) > 1 ||
                  Math.abs(nextX - existing.x) > 1 ||
                  Math.abs(nextY - existing.y) > 1;
                if (changed) {
                  const mounted = mountedFloatDomsRef.current.get(did);
                  if (mounted) {
                    mounted.anchorSig = `${nextAnchorRow}:${nextAnchorCol}:${nextRowOffset}:${nextColOffset}:${nextColSpan}:${nextRowSpan}:${nextW}:${nextH}:${canEditRef.current}`;
                  }
                  model.upsertChart(
                    {
                      ...existing,
                      anchorRow: nextAnchorRow,
                      anchorCol: nextAnchorCol,
                      anchorRowOffset: nextRowOffset,
                      anchorColOffset: nextColOffset,
                      colSpan: nextColSpan,
                      rowSpan: nextRowSpan,
                      customSized: true,
                      x: nextX,
                      y: nextY,
                      w: nextW,
                      h: nextH,
                    },
                    'local-univer',
                  );
                }
              }
            }
            if (touchedNonChartSheetId && model.hasSheet(touchedNonChartSheetId)) {
              persistSheetNonChartDrawings(touchedNonChartSheetId);
            }
          } catch {
            // ignore drawing parse error
          }
          return;
        }

        if (
          cmdId === 'sheet.command.remove-sheet-image' &&
          canEditRef.current &&
          !isRemoteSyncing
        ) {
          try {
            const rawDrawings: any[] = Array.isArray(command?.params?.drawings) ? command.params.drawings : [];
            const chartIds = new Set(model.listCharts().map((c) => c.id));
            let removedChart = false;
            let touchedNonChartSid: string | null = null;
            for (const d of rawDrawings) {
              const did = d?.drawingId;
              if (did && chartIds.has(did)) {
                mountedFloatDomsRef.current.delete(did);
                model.deleteChart(did, 'local-smart-transform');
                removedChart = true;
              } else if (did && !mountedFloatDomsRef.current.has(did)) {
                touchedNonChartSid = String(d?.subUnitId ?? command?.params?.subUnitId ?? activeSheetId);
              }
            }
            if (removedChart) {
              setWbSnapVersion((v) => v + 1);
              setChartLayoutVersion((v) => v + 1);
            }
            if (touchedNonChartSid && model.hasSheet(touchedNonChartSid)) {
              persistSheetNonChartDrawings(touchedNonChartSid);
            }
          } catch {
            // ignore
          }
          return;
        }

        if (cmdId === 'sheet.operation.set-selections') {
          const sel = command?.params?.selections?.[0]?.range;
          if (sel && typeof sel.startRow === 'number' && typeof sel.startColumn === 'number') {
            selectionCoordsRef.current = { row: sel.startRow, col: sel.startColumn };
            const startRef = `${colIndexToLetters(sel.startColumn)}${sel.startRow + 1}`;
            const endRow = typeof sel.endRow === 'number' ? sel.endRow : sel.startRow;
            const endCol = typeof sel.endColumn === 'number' ? sel.endColumn : sel.startColumn;
            const rangeA1 =
              endRow === sel.startRow && endCol === sel.startColumn
                ? startRef
                : `${startRef}:${colIndexToLetters(endCol)}${endRow + 1}`;
            const sheetId = String(command?.params?.subUnitId ?? 'sheet_01');
            setActiveSheetId(sheetId);
            setSelectionRangeA1(rangeA1);
            if (provider?.awareness) {
              provider.awareness.setLocalStateField('sheetCursor', {
                sheetId,
                row: sel.startRow,
                col: sel.startColumn,
                ref: startRef,
                userName,
                userColor,
              });
            }
            if (onSelectionChange) {
              onSelectionChange({
                sheetId,
                sheetName: model.getSheetName(sheetId),
                rangeA1,
              });
            }
          }
          return;
        }

        if (isRemoteSyncing || !canEditRef.current) return;
        if (!TRACKED_MUTATIONS.has(cmdId)) return;

        const params = command.params;
        if (!params) return;

        // Ignore formula calculation cache write-backs so formulas never cause sync echo loops
        if (
          params.sourceFormulaData ||
          (typeof params.trigger === 'string' && params.trigger.startsWith('formula.'))
        ) {
          return;
        }

        const sheetId: string = params.subUnitId ?? params.sheetId ?? activeSheetIdRef.current ?? 'sheet_01';

        if (cmdId === 'sheet.mutation.set-range-values' && params.cellValue) {
          if (!model.hasSheet(sheetId)) return;
          const rawWs = getCoreWorksheet(sheetId);
          const wbCore = getCoreWorkbook();
          let sheetQueue = pendingCellQueue.get(sheetId);
          if (!sheetQueue) {
            sheetQueue = new Map();
            pendingCellQueue.set(sheetId, sheetQueue);
          }
          const sheetCache = getSheetAppliedMap(sheetId);

          const cellValue = params.cellValue as Record<string, Record<string, any>>;
          for (const rKey in cellValue) {
            const cols = cellValue[rKey];
            const row = Number(rKey);
            if (!cols || Number.isNaN(row)) continue;

            for (const cKey in cols) {
              const rawCell = cols[cKey];
              const col = Number(cKey);
              if (Number.isNaN(col)) continue;

              const coordKey = `${row}:${col}`;
              const canonical = extractCanonicalCell(rawWs, wbCore, row, col, rawCell);
              trackFormulaCoord(sheetId, row, col, Boolean(canonical?.f));
              if (!canonical) {
                if (sheetCache.has(coordKey)) {
                  sheetCache.delete(coordKey);
                  sheetQueue.set(coordKey, { row, col, cell: null });
                }
              } else {
                const sig = cellSignature(canonical);
                if (sheetCache.get(coordKey) !== sig) {
                  sheetCache.set(coordKey, sig);
                  sheetQueue.set(coordKey, { row, col, cell: canonical });
                }
              }
            }
          }

          if (sheetQueue.size > 0 || pendingStyles.size > 0) {
            scheduleOutboundFlush();
          }
        } else if (
          cmdId === 'sheet.mutation.set.numfmt' ||
          cmdId === 'sheet.mutation.remove.numfmt'
        ) {
          // Persist toolbar number-format mutations (¥, %, dates, decimals, @) which bypass set-range-values!
          if (!model.hasSheet(sheetId)) return;
          const rawWs = getCoreWorksheet(sheetId);
          const wbCore = getCoreWorkbook();
          const numfmtRanges: MergeRegion[] = [];
          if (Array.isArray(params.ranges)) {
            numfmtRanges.push(...(params.ranges as MergeRegion[]));
          }
          if (params.values && typeof params.values === 'object') {
            for (const entry of Object.values(params.values as Record<string, { ranges?: MergeRegion[] }>)) {
              if (Array.isArray(entry?.ranges)) numfmtRanges.push(...entry.ranges);
            }
          }
          let sheetQueue = pendingCellQueue.get(sheetId);
          if (!sheetQueue) {
            sheetQueue = new Map();
            pendingCellQueue.set(sheetId, sheetQueue);
          }
          const sheetCache = getSheetAppliedMap(sheetId);
          let count = 0;
          for (const rg of numfmtRanges) {
            const maxR = Math.min(rg.endRow, rg.startRow + 2000);
            const maxC = Math.min(rg.endColumn, rg.startColumn + 200);
            for (let row = rg.startRow; row <= maxR; row++) {
              for (let col = rg.startColumn; col <= maxC; col++) {
                if (++count > 20_000) break;
                const rawCell = rawWs?.getCellRaw?.(row, col);
                const canonical = extractCanonicalCell(rawWs, wbCore, row, col, rawCell);
                if (!canonical) continue;
                const coordKey = `${row}:${col}`;
                const sig = cellSignature(canonical);
                if (sheetCache.get(coordKey) !== sig) {
                  sheetCache.set(coordKey, sig);
                  sheetQueue.set(coordKey, { row, col, cell: canonical });
                }
              }
            }
          }
          if (sheetQueue.size > 0 || pendingStyles.size > 0) {
            scheduleOutboundFlush();
          }
        } else if (cmdId === 'sheet.mutation.insert-row' && params.range) {
          flushOutboundQueue();
          const count = params.range.endRow - params.range.startRow + 1;
          model.insertRows(sheetId, params.range.startRow, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.delete(sheetId);
          rebuildFormulaCoordsForSheet(sheetId);
        } else if (
          (cmdId === 'sheet.mutation.remove-rows' || cmdId === 'sheet.mutation.remove-row') &&
          params.range
        ) {
          flushOutboundQueue();
          const count = params.range.endRow - params.range.startRow + 1;
          model.deleteRows(sheetId, params.range.startRow, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.delete(sheetId);
          rebuildFormulaCoordsForSheet(sheetId);
        } else if (cmdId === 'sheet.mutation.insert-col' && params.range) {
          flushOutboundQueue();
          const count = params.range.endColumn - params.range.startColumn + 1;
          model.insertColumns(sheetId, params.range.startColumn, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.delete(sheetId);
          rebuildFormulaCoordsForSheet(sheetId);
        } else if (
          (cmdId === 'sheet.mutation.remove-col' || cmdId === 'sheet.mutation.remove-cols') &&
          params.range
        ) {
          flushOutboundQueue();
          const count = params.range.endColumn - params.range.startColumn + 1;
          model.deleteColumns(sheetId, params.range.startColumn, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.delete(sheetId);
          rebuildFormulaCoordsForSheet(sheetId);
        } else if (cmdId === 'sheet.mutation.move-rows' && params.sourceRange && params.targetRange) {
          if (model.hasSheet(sheetId)) {
            flushOutboundQueue();
            const count = params.sourceRange.endRow - params.sourceRange.startRow + 1;
            model.moveRows(sheetId, params.sourceRange.startRow, count, params.targetRange.startRow, 'local-univer');
            rebuildSheetAxisCache(sheetId);
            appliedCells.delete(sheetId);
            rebuildFormulaCoordsForSheet(sheetId);
          }
        } else if (cmdId === 'sheet.mutation.move-columns' && params.sourceRange && params.targetRange) {
          if (model.hasSheet(sheetId)) {
            flushOutboundQueue();
            const count = params.sourceRange.endColumn - params.sourceRange.startColumn + 1;
            model.moveColumns(sheetId, params.sourceRange.startColumn, count, params.targetRange.startColumn, 'local-univer');
            rebuildSheetAxisCache(sheetId);
            appliedCells.delete(sheetId);
            rebuildFormulaCoordsForSheet(sheetId);
          }
        } else if (cmdId === 'sheet.mutation.add-worksheet-merge' && Array.isArray(params.ranges)) {
          flushOutboundQueue();
          model.addMerges(sheetId, params.ranges as MergeRegion[], 'local-univer');
        } else if (cmdId === 'sheet.mutation.remove-worksheet-merge' && Array.isArray(params.ranges)) {
          flushOutboundQueue();
          model.removeMerges(sheetId, params.ranges as MergeRegion[], 'local-univer');
        } else if (
          cmdId === 'sheet.mutation.set-worksheet-col-width' ||
          cmdId === 'sheet.mutation.set-col-hidden' ||
          cmdId === 'sheet.mutation.set-col-visible' ||
          cmdId === 'sheet.mutation.set-col-data'
        ) {
          const rawWs = getCoreWorksheet(sheetId);
          const colMgr = rawWs?.getColumnManager?.();
          const colIndices = new Set<number>();
          const ranges: MergeRegion[] = Array.isArray(params.ranges)
            ? params.ranges
            : params.range
              ? [params.range]
              : [];
          for (const r of ranges) {
            for (let c = r.startColumn; c <= r.endColumn; c++) colIndices.add(c);
          }
          if (params.columnData && typeof params.columnData === 'object') {
            for (const k of Object.keys(params.columnData)) {
              const n = Number(k);
              if (Number.isInteger(n) && n >= 0) colIndices.add(n);
            }
          }
          const updates: Array<{ col: number; data: SheetColumnData }> = [];
          for (const c of colIndices) {
            const info = colMgr?.getColumn?.(c);
            if (info) {
              updates.push({
                col: c,
                data: {
                  ...(info.w !== undefined ? { w: info.w } : {}),
                  ...(info.hd !== undefined ? { hd: info.hd } : {}),
                },
              });
            }
          }
          if (updates.length > 0 && model.hasSheet(sheetId)) {
            model.setColumnData(sheetId, updates, 'local-univer');
          }
        } else if (
          cmdId === 'sheet.mutation.set-worksheet-row-height' ||
          cmdId === 'sheet.mutation.set-worksheet-row-auto-height' ||
          cmdId === 'sheet.mutation.set-worksheet-row-is-auto-height' ||
          cmdId === 'sheet.mutation.set-row-hidden' ||
          cmdId === 'sheet.mutation.set-row-visible' ||
          cmdId === 'sheet.mutation.set-row-data'
        ) {
          const rawWs = getCoreWorksheet(sheetId);
          const rowMgr = rawWs?.getRowManager?.();
          const rowIndices = new Set<number>();
          const ranges: MergeRegion[] = Array.isArray(params.ranges)
            ? params.ranges
            : params.range
              ? [params.range]
              : [];
          for (const r of ranges) {
            for (let rowIdx = r.startRow; rowIdx <= r.endRow; rowIdx++) rowIndices.add(rowIdx);
          }
          if (Array.isArray(params.rowsAutoHeightInfo)) {
            for (const item of params.rowsAutoHeightInfo) {
              if (Number.isInteger(item?.row) && item.row >= 0) rowIndices.add(item.row);
            }
          }
          if (params.rowData && typeof params.rowData === 'object') {
            for (const k of Object.keys(params.rowData)) {
              const n = Number(k);
              if (Number.isInteger(n) && n >= 0) rowIndices.add(n);
            }
          }
          const updates: Array<{ row: number; data: SheetRowData }> = [];
          for (const rowIdx of rowIndices) {
            const info = rowMgr?.getRow?.(rowIdx);
            if (info) {
              updates.push({
                row: rowIdx,
                data: {
                  ...(info.h !== undefined ? { h: info.h } : {}),
                  ...(info.ah !== undefined ? { ah: info.ah } : {}),
                  ...(info.ia !== undefined ? { ia: info.ia } : {}),
                  ...(info.hd !== undefined ? { hd: info.hd } : {}),
                },
              });
            }
          }
          if (updates.length > 0 && model.hasSheet(sheetId)) {
            model.setRowData(sheetId, updates, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.set-frozen') {
          if (model.hasSheet(sheetId)) {
            const xSplit = Number(params.xSplit ?? 0);
            const ySplit = Number(params.ySplit ?? 0);
            model.setFreeze(
              sheetId,
              xSplit > 0 || ySplit > 0
                ? {
                    xSplit,
                    ySplit,
                    startRow: Number(params.startRow ?? ySplit),
                    startColumn: Number(params.startColumn ?? xSplit),
                  }
                : null,
              'local-univer',
            );
            setChromeVersion((v) => v + 1);
          }
        } else if (cmdId === 'sheet.mutation.insert-sheet' && params.sheet) {
          flushOutboundQueue();
          const newId = String(params.sheet.id || params.subUnitId || '');
          const newName = String(params.sheet.name || '新工作表');
          const idx = typeof params.index === 'number' ? params.index : undefined;
          if (newId) {
            model.insertSheet({ id: newId, name: newName, index: idx }, 'local-univer');
            rebuildSheetAxisCache(newId);
          }
        } else if (cmdId === 'sheet.mutation.remove-sheet') {
          flushOutboundQueue();
          const targetId = String(params.subUnitId ?? '');
          if (targetId && model.hasSheet(targetId)) {
            model.removeSheet(targetId, 'local-univer');
            appliedCells.delete(targetId);
            formulaCellCoords.delete(targetId);
            rebuildAllAxisCaches();
          }
        } else if (cmdId === 'sheet.mutation.set-worksheet-name' && typeof params.name === 'string') {
          if (model.hasSheet(sheetId)) {
            model.renameSheet(sheetId, params.name, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.set-worksheet-order' && typeof params.toOrder === 'number') {
          if (model.hasSheet(sheetId)) {
            model.reorderSheet(sheetId, params.toOrder, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.set-worksheet-hidden') {
          if (model.hasSheet(sheetId)) {
            model.updateSheetMeta(sheetId, { hidden: Number(params.hidden ?? 0) }, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.set-tab-color') {
          if (model.hasSheet(sheetId)) {
            model.updateSheetMeta(sheetId, { tabColor: params.color || null }, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.toggle-gridlines') {
          if (model.hasSheet(sheetId)) {
            const rawWs = getCoreWorksheet(sheetId);
            const show = rawWs?.getConfig?.()?.showGridlines === 0 ? 0 : 1;
            model.updateSheetMeta(sheetId, { showGridlines: show }, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.set-gridlines-color') {
          if (model.hasSheet(sheetId)) {
            model.updateSheetMeta(sheetId, { gridlinesColor: params.color || null }, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.set-worksheet-background-image') {
          if (model.hasSheet(sheetId)) {
            const fSheet = univerAPI.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId);
            const bg = fSheet?.getBackgroundImage?.() ?? null;
            model.updateSheetMeta(sheetId, { backgroundImage: bg }, 'local-univer');
          }
        } else if (cmdId === 'sheet.mutation.move-range') {
          if (params.fromRange) queueRangeSnapshotFromLive(params.fromSubUnitId ?? sheetId, params.fromRange);
          if (params.toRange) queueRangeSnapshotFromLive(params.toSubUnitId ?? sheetId, params.toRange);
        } else if (cmdId === 'sheet.mutation.reorder-range' && params.range) {
          queueRangeSnapshotFromLive(sheetId, params.range);
        } else if (CF_MUTATIONS.has(cmdId)) {
          if (model.hasSheet(sheetId)) persistSheetCf(sheetId);
        } else if (FILTER_MUTATIONS.has(cmdId)) {
          if (model.hasSheet(sheetId)) persistSheetFilter(sheetId);
        } else if (NOTE_MUTATIONS.has(cmdId)) {
          if (model.hasSheet(sheetId)) persistSheetNotes(sheetId);
        } else if (HYPERLINK_MUTATIONS.has(cmdId)) {
          if (model.hasSheet(sheetId)) persistSheetHyperlink(cmdId, sheetId, params);
        }
      },
    );

    // 3. True O(Δ) Incremental Remote Replay inside requestAnimationFrame
    let rafId: number | null = null;
    const pendingRemoteKeys = new Map<string, Set<string>>();
    const pendingRemoteStyleIds = new Set<string>();
    const pendingRemotePlugins = new Set<string>();
    const pendingRemoteMetaSheets = new Set<string>();
    let pendingStylesSyncAll = false;
    let pendingChartsSync = false;
    let needsFullStructuralSync = false;
    let pendingLocalAiTrigger = false;

    const syncStylesIntoUniver = (
      styles?: Record<string, Record<string, unknown>>,
      onlyStyleIds?: Set<string>,
    ) => {
      if (!styles) return;
      const wbCore = getCoreWorkbook();
      const stylesInst = wbCore?.getStyles?.() as
        | {
            get?: (id: string) => unknown;
            addCustomStyle?: (id: string, data: Record<string, unknown>) => void;
          }
        | undefined;
      if (!stylesInst) return;
      const entries = onlyStyleIds && onlyStyleIds.size > 0
        ? Array.from(onlyStyleIds).map((id) => [id, styles[id]] as const)
        : Object.entries(styles);
      for (const [sid, def] of entries) {
        if (!def || typeof def !== 'object') continue;
        knownSyncedStyles.add(sid);
        if (!stylesInst.get?.(sid) && typeof stylesInst.addCustomStyle === 'function') {
          stylesInst.addCustomStyle(sid, def);
        }
      }
    };

    const formatCellForUniverMutation = (cell: SheetCellData) => {
      const out: Record<string, unknown> = {};
      if (cell.f) {
        out.f = cell.f;
        out.v = cell.v !== undefined ? cell.v : null;
      } else {
        out.v = cell.v ?? null;
        out.f = null;
      }
      if (cell.s !== undefined) out.s = cell.s;
      if (cell.t !== undefined) out.t = cell.t;
      if (cell.p !== undefined) out.p = cell.p;
      return out;
    };

    const replayCfRulesOnSheet = (fSheet: any, sid: string, cfRules: any[] | undefined) => {
      const normalized = Array.isArray(cfRules) ? cfRules : [];
      const nextCfSig = JSON.stringify(normalized);
      if (appliedCfSignatures.get(sid) === nextCfSig) return;
      appliedCfSignatures.set(sid, nextCfSig);
      try {
        fSheet.clearConditionalFormatRules?.();
        if (normalized.length === 0) return;
        for (const item of normalized) {
          const ranges = Array.isArray(item?.ranges) ? item.ranges : [];
          const rule = item?.rule;
          if (!rule || ranges.length === 0 || typeof fSheet.newConditionalFormattingRule !== 'function') continue;
          const builder = fSheet.newConditionalFormattingRule() as any;
          const gridRanges = ranges
            .map((rg: any) =>
              fSheet
                .getRange(
                  Number(rg.startRow),
                  Number(rg.startColumn),
                  Math.max(1, Number(rg.endRow) - Number(rg.startRow) + 1),
                  Math.max(1, Number(rg.endColumn) - Number(rg.startColumn) + 1),
                )
                ?.getRange?.(),
            )
            .filter(Boolean);
          if (gridRanges.length === 0) continue;
          builder.setRanges?.(gridRanges);

          if (rule.type === 'dataBar') {
            builder.setDataBar?.({
              min: rule.config?.min ?? { type: 'min' },
              max: rule.config?.max ?? { type: 'max' },
              isGradient: rule.config?.isGradient !== false,
              isShowValue: rule.isShowValue !== false,
              positiveColor: rule.config?.positiveColor ?? '#3B82F6',
              nativeColor: rule.config?.nativeColor ?? '#EF4444',
            });
          } else if (rule.type === 'colorScale' && Array.isArray(rule.config)) {
            builder.setColorScale?.(rule.config);
          } else if (rule.type === 'iconSet' && Array.isArray(rule.config)) {
            builder.setIconSet?.({
              isShowValue: rule.isShowValue !== false,
              iconConfigs: rule.config,
            });
          } else if (rule.type === 'highlightCell') {
            const sub = rule.subType;
            if (sub === 'formula') {
              builder.whenFormulaSatisfied?.(String(rule.value ?? ''));
            } else if (sub === 'rank') {
              builder.setRank?.({
                isBottom: Boolean(rule.isBottom),
                isPercent: Boolean(rule.isPercent),
                value: Number(rule.value ?? 10),
              });
            } else if (sub === 'average') {
              builder.setAverage?.(rule.operator ?? 'greaterThan');
            } else if (sub === 'duplicateValues') {
              builder.setDuplicateValues?.();
            } else if (sub === 'uniqueValues') {
              builder.setUniqueValues?.();
            } else if (sub === 'text') {
              const op = rule.operator;
              if (op === 'notContainsText') builder.whenTextDoesNotContain?.(String(rule.value ?? ''));
              else if (op === 'beginsWith') builder.whenTextStartsWith?.(String(rule.value ?? ''));
              else if (op === 'endsWith') builder.whenTextEndsWith?.(String(rule.value ?? ''));
              else if (op === 'equal') builder.whenTextEqualTo?.(String(rule.value ?? ''));
              else if (op === 'containsBlanks') builder.whenCellEmpty?.();
              else if (op === 'notContainsBlanks') builder.whenCellNotEmpty?.();
              else builder.whenTextContains?.(String(rule.value ?? ''));
            } else {
              const op = rule.operator;
              if (op === 'greaterThan') {
                builder.whenNumberGreaterThan?.(Number(rule.value ?? 0));
              } else if (op === 'greaterThanOrEqual') {
                builder.whenNumberGreaterThanOrEqualTo?.(Number(rule.value ?? 0));
              } else if (op === 'lessThan') {
                builder.whenNumberLessThan?.(Number(rule.value ?? 0));
              } else if (op === 'lessThanOrEqual') {
                builder.whenNumberLessThanOrEqualTo?.(Number(rule.value ?? 0));
              } else if (op === 'notEqual') {
                builder.whenNumberNotEqualTo?.(Number(rule.value ?? 0));
              } else if (op === 'between' && Array.isArray(rule.value)) {
                builder.whenNumberBetween?.(Number(rule.value[0] ?? 0), Number(rule.value[1] ?? 100));
              } else if (op === 'notBetween' && Array.isArray(rule.value)) {
                builder.whenNumberNotBetween?.(Number(rule.value[0] ?? 0), Number(rule.value[1] ?? 100));
              } else {
                builder.whenNumberEqualTo?.(Number(rule.value ?? 0));
              }
            }
            if (rule.style?.bg?.rgb) builder.setBackground?.(rule.style.bg.rgb);
            if (rule.style?.cl?.rgb) builder.setFontColor?.(rule.style.cl.rgb);
            if (rule.style?.bl !== undefined) builder.setBold?.(Boolean(rule.style.bl));
            if (rule.style?.it !== undefined) builder.setItalic?.(Boolean(rule.style.it));
            if (rule.style?.ul !== undefined) builder.setUnderline?.(Boolean(rule.style.ul?.s ?? rule.style.ul));
            if (rule.style?.st !== undefined) builder.setStrikethrough?.(Boolean(rule.style.st?.s ?? rule.style.st));
          }
          const built = builder.build?.();
          if (built) {
            if (item.stopIfTrue) built.stopIfTrue = true;
            fSheet.addConditionalFormattingRule?.(built);
          }
        }
      } catch {
        // ignore CF replay race
      }
    };

    const replayPluginResourcesForSheets = (
      sheetIds: string[],
      pluginFilter?: Set<string>,
    ) => {
      const activeWb = univerAPI.getActiveWorkbook?.();
      if (!activeWb) return;
      const runAll = !pluginFilter || pluginFilter.has('__all__');
      const filterRes = runAll || pluginFilter.has('SHEET_FILTER_PLUGIN')
        ? (model.getPluginResource<Record<string, any>>('SHEET_FILTER_PLUGIN') ?? {})
        : null;
      const cfRes = runAll || pluginFilter.has('SHEET_CONDITIONAL_FORMATTING_PLUGIN')
        ? (model.getPluginResource<Record<string, any>>('SHEET_CONDITIONAL_FORMATTING_PLUGIN') ?? {})
        : null;
      const noteRes = runAll || pluginFilter.has('SHEET_NOTE_PLUGIN')
        ? (model.getPluginResource<Record<string, any>>('SHEET_NOTE_PLUGIN') ?? {})
        : null;

      for (const sid of sheetIds) {
        const fSheet = activeWb.getSheetBySheetId?.(sid);
        if (!fSheet) continue;

        if (filterRes) {
          const nextFilterSig = JSON.stringify(filterRes[sid] ?? null);
          if (appliedFilterSignatures.get(sid) !== nextFilterSig) {
            appliedFilterSignatures.set(sid, nextFilterSig);
            try {
              const existingFilter = fSheet.getFilter?.();
              if (existingFilter) existingFilter.remove?.();
              const ref = filterRes[sid]?.ref;
              if (ref && typeof fSheet.getRange === 'function') {
                const rCount = Math.max(1, Number(ref.endRow) - Number(ref.startRow) + 1);
                const cCount = Math.max(1, Number(ref.endColumn) - Number(ref.startColumn) + 1);
                const createdFilter = fSheet
                  .getRange(Number(ref.startRow), Number(ref.startColumn), rCount, cCount)
                  ?.createFilter?.();
                const cols = filterRes[sid]?.filterColumns;
                if (createdFilter && Array.isArray(cols) && typeof createdFilter.setColumnFilterCriteria === 'function') {
                  for (const fc of cols) {
                    if (typeof fc?.colId === 'number') {
                      createdFilter.setColumnFilterCriteria(fc.colId, fc);
                    }
                  }
                }
              }
            } catch {
              // ignore filter replay race
            }
          }
        }

        if (cfRes) {
          replayCfRulesOnSheet(fSheet, sid, cfRes[sid]);
        }

        if (noteRes) {
          const nextNoteObj = noteRes[sid] && typeof noteRes[sid] === 'object' ? noteRes[sid] : {};
          const nextNoteSig = JSON.stringify(nextNoteObj);
          if (appliedNoteSignatures.get(sid) !== nextNoteSig) {
            appliedNoteSignatures.set(sid, nextNoteSig);
            try {
              const nextCoords = new Set<string>();
              for (const [rKey, cols] of Object.entries(nextNoteObj)) {
                for (const [cKey, nObj] of Object.entries(cols as Record<string, any>)) {
                  if (typeof nObj?.note === 'string' && nObj.note) {
                    nextCoords.add(`${rKey}:${cKey}`);
                    fSheet.getRange?.(Number(rKey), Number(cKey), 1, 1)?.createOrUpdateNote?.({
                      note: nObj.note,
                      width: nObj.width ?? 220,
                      height: nObj.height ?? 96,
                      show: false,
                    });
                  }
                }
              }
              // Remove notes deleted by peer/undo
              const existingNotes = typeof fSheet.getNotes === 'function' ? (fSheet.getNotes() ?? []) : [];
              for (const ex of existingNotes) {
                if (typeof ex?.row === 'number' && typeof ex?.col === 'number' && !nextCoords.has(`${ex.row}:${ex.col}`)) {
                  fSheet.getRange?.(ex.row, ex.col, 1, 1)?.deleteNote?.();
                }
              }
            } catch {
              // ignore note replay race
            }
          }
        }
      }
      if (filterRes && !disposed) setChromeVersion((v) => v + 1);
    };

    const replaySheetMetaOnly = async (sheetIds: string[]) => {
      const activeWb = univerAPI.getActiveWorkbook?.();
      for (const sid of sheetIds) {
        if (disposed) break;
        const metaView = model.getSheetMeta(sid);
        if (!metaView) continue;
        const fSheet = activeWb?.getSheetBySheetId?.(sid);
        const rawWs = getCoreWorksheet(sid);
        if (fSheet) {
          const currentName =
            typeof fSheet.getSheetName === 'function' ? fSheet.getSheetName() : rawWs?.getName?.();
          if (currentName && currentName !== metaView.name) {
            try {
              await univerAPI.executeCommand('sheet.mutation.set-worksheet-name', {
                unitId,
                subUnitId: sid,
                name: metaView.name,
              });
            } catch {
              // ignore
            }
          }
        }
        if (rawWs) {
          const curFreeze = rawWs.getFreeze?.() ?? { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 };
          const nextFreeze = metaView.freeze ?? { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 };
          if (
            curFreeze.xSplit !== nextFreeze.xSplit ||
            curFreeze.ySplit !== nextFreeze.ySplit ||
            curFreeze.startRow !== nextFreeze.startRow ||
            curFreeze.startColumn !== nextFreeze.startColumn
          ) {
            try {
              await univerAPI.executeCommand('sheet.mutation.set-frozen', {
                unitId,
                subUnitId: sid,
                xSplit: nextFreeze.xSplit,
                ySplit: nextFreeze.ySplit,
                startRow: nextFreeze.startRow,
                startColumn: nextFreeze.startColumn,
              });
            } catch {
              // ignore
            }
          }
        }
      }
      if (!disposed) setChromeVersion((v) => v + 1);
    };

    const applyRemoteDeltaToUniver = async () => {
      rafId = null;
      if (disposed) return;

      const doFullSync = needsFullStructuralSync;
      needsFullStructuralSync = false;
      const wasLocalAi = pendingLocalAiTrigger;
      pendingLocalAiTrigger = false;
      const doChartsSync = pendingChartsSync;
      pendingChartsSync = false;
      const doStylesAll = pendingStylesSyncAll;
      pendingStylesSyncAll = false;
      const styleIdsBatch = new Set(pendingRemoteStyleIds);
      pendingRemoteStyleIds.clear();
      const pluginsBatch = new Set(pendingRemotePlugins);
      pendingRemotePlugins.clear();
      const metaSheetsBatch = Array.from(pendingRemoteMetaSheets);
      pendingRemoteMetaSheets.clear();

      const batchKeys = new Map<string, string[]>();
      pendingRemoteKeys.forEach((set, sid) => {
        if (set.size > 0) batchKeys.set(sid, Array.from(set));
      });
      pendingRemoteKeys.clear();

      isRemoteSyncing = true;
      try {
        // 1. Incremental styles sync (O(changed styles) instead of full workbook projection!)
        if (doStylesAll || styleIdsBatch.size > 0 || batchKeys.size > 0) {
          if (styleIdsBatch.size > 0 && !doStylesAll) {
            const partialStyles: Record<string, Record<string, unknown>> = {};
            for (const sid of styleIdsBatch) {
              const st = model.getStyle(sid);
              if (st) partialStyles[sid] = st;
            }
            syncStylesIntoUniver(partialStyles, styleIdsBatch);
          } else {
            syncStylesIntoUniver(model.getStyles());
          }
        }

        // Fast granular path (zero toWorkbookSnapshot()!)
        if (!doFullSync) {
          let touchedCells = false;
          if (batchKeys.size > 0) {
            const sheets = workbookRoot.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
            for (const [sid, keys] of batchKeys.entries()) {
              if (disposed) break;
              const sheet = sheets?.get(sid);
              if (!sheet) continue;
              const cellsMap = sheet.get('cells') as Y.Map<SheetCellData> | undefined;
              if (!cellsMap) continue;
              if (!sheetRowIndexCache.has(sid) || !sheetColIndexCache.has(sid)) {
                rebuildSheetAxisCache(sid);
              }
              const rMap = sheetRowIndexCache.get(sid)!;
              const cMap = sheetColIndexCache.get(sid)!;
              const sheetCache = getSheetAppliedMap(sid);

              const deltaMatrix: Record<number, Record<number, any>> = {};
              let changeCount = 0;

              for (const rawKey of keys) {
                const sep = rawKey.indexOf(':');
                if (sep < 0) continue;
                const rId = rawKey.slice(0, sep);
                const cId = rawKey.slice(sep + 1);
                let r = rMap.get(rId);
                let c = cMap.get(cId);
                if (r === undefined || c === undefined) {
                  rebuildSheetAxisCache(sid);
                  r = sheetRowIndexCache.get(sid)?.get(rId);
                  c = sheetColIndexCache.get(sid)?.get(cId);
                }
                if (r === undefined || c === undefined) continue;

                const cell = cellsMap.get(rawKey);
                trackFormulaCoord(sid, r, c, Boolean(cell?.f));
                const coordKey = `${r}:${c}`;
                const sig = cellSignature(cell);
                if (sheetCache.get(coordKey) !== sig) {
                  if (!cell) {
                    sheetCache.delete(coordKey);
                    if (!deltaMatrix[r]) deltaMatrix[r] = {};
                    deltaMatrix[r][c] = null;
                  } else {
                    sheetCache.set(coordKey, sig);
                    if (!deltaMatrix[r]) deltaMatrix[r] = {};
                    deltaMatrix[r][c] = formatCellForUniverMutation(cell);
                  }
                  changeCount++;
                }
              }

              if (changeCount > 0 && !disposed) {
                touchedCells = true;
                // Univer automatically invalidates & recalculates dirty dependents — no forceCalculation storm!
                await univerAPI.executeCommand('sheet.mutation.set-range-values', {
                  unitId,
                  subUnitId: sid,
                  cellValue: deltaMatrix,
                });
              }
            }
          }

          if (metaSheetsBatch.length > 0 && !disposed) {
            await replaySheetMetaOnly(metaSheetsBatch);
          }

          if (pluginsBatch.size > 0 && !disposed) {
            replayPluginResourcesForSheets(model.getSheetOrder(), pluginsBatch);
          }

          if (doChartsSync && !disposed) {
            setChartLayoutVersion((v) => v + 1);
            setWbSnapVersion((v) => v + 1);
          } else if (touchedCells && !disposed) {
            if (chartModalOpenRef.current || model.hasCharts()) {
              setWbSnapVersion((v) => v + 1);
            }
            scheduleFormulaRefreshAndScan();
          }
          return;
        }

        // Structural fallback (row/col insert/delete/move, merges, dimensions, sheet add/remove, or Undo/Redo)
        rebuildAllAxisCaches();
        const snap = model.toWorkbookSnapshot();
        syncStylesIntoUniver(snap.styles);

        const activeWb = univerAPI.getActiveWorkbook?.();
        const prevActiveSid: string | undefined = activeWb?.getActiveSheet?.()?.getSheetId?.();
        const remoteSheetSet = new Set(snap.sheetOrder);
        const newlyInsertedSids: string[] = [];

        // 1. Insert any newly added sheets via FWorkbook.insertSheet
        for (const sid of snap.sheetOrder) {
          if (disposed) break;
          const sheetView = snap.sheets[sid];
          if (!sheetView) continue;

          const existingSheet = activeWb?.getSheetBySheetId?.(sid);
          if (activeWb && !existingSheet) {
            try {
              const targetIdx = snap.sheetOrder.indexOf(sid);
              if (typeof activeWb.insertSheet === 'function') {
                activeWb.insertSheet(sheetView.name, {
                  index: targetIdx,
                  sheet: {
                    id: sid,
                    name: sheetView.name,
                    rowCount: Math.max(120, sheetView.rowCount),
                    columnCount: Math.max(26, sheetView.columnCount),
                    defaultColumnWidth: sheetView.defaultColumnWidth ?? 116,
                    defaultRowHeight: sheetView.defaultRowHeight ?? 26,
                    mergeData: [],
                    cellData: {},
                  },
                });
              } else {
                await univerAPI.executeCommand('sheet.command.insert-sheet', {
                  unitId,
                  index: targetIdx,
                  sheet: {
                    id: sid,
                    name: sheetView.name,
                    rowCount: Math.max(120, sheetView.rowCount),
                    columnCount: Math.max(26, sheetView.columnCount),
                    defaultColumnWidth: sheetView.defaultColumnWidth ?? 116,
                    defaultRowHeight: sheetView.defaultRowHeight ?? 26,
                    mergeData: [],
                    cellData: {},
                  },
                });
              }
              newlyInsertedSids.push(sid);
            } catch (insErr) {
              console.warn('[univer-bridge] insertSheet replay warning:', insErr);
            }
          } else if (existingSheet) {
            const currentName =
              typeof existingSheet.getSheetName === 'function'
                ? existingSheet.getSheetName()
                : getCoreWorksheet(sid)?.getName?.();
            if (currentName && currentName !== sheetView.name) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-worksheet-name', {
                  unitId,
                  subUnitId: sid,
                  name: sheetView.name,
                });
              } catch {
                // ignore rename race
              }
            }
          }

          // 2. Sync freeze panes
          const rawWs = getCoreWorksheet(sid);
          if (rawWs) {
            const curFreeze = rawWs.getFreeze?.() ?? { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 };
            const nextFreeze = sheetView.freeze ?? { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 };
            if (
              curFreeze.xSplit !== nextFreeze.xSplit ||
              curFreeze.ySplit !== nextFreeze.ySplit ||
              curFreeze.startRow !== nextFreeze.startRow ||
              curFreeze.startColumn !== nextFreeze.startColumn
            ) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-frozen', {
                  unitId,
                  subUnitId: sid,
                  xSplit: nextFreeze.xSplit,
                  ySplit: nextFreeze.ySplit,
                  startRow: nextFreeze.startRow,
                  startColumn: nextFreeze.startColumn,
                });
              } catch {
                // ignore freeze replay error
              }
            }
          }

          // 3. Sync merged regions
          if (rawWs) {
            const curMerges: MergeRegion[] = Array.isArray(rawWs.getMergeData?.())
              ? (rawWs.getMergeData() as MergeRegion[])
              : [];
            const mergeKey = (m: MergeRegion) =>
              `${m.startRow}:${m.startColumn}:${m.endRow}:${m.endColumn}`;
            const curKeys = new Set(curMerges.map(mergeKey));
            const nextKeys = new Set(sheetView.mergeData.map(mergeKey));
            const toRemove = curMerges.filter((m) => !nextKeys.has(mergeKey(m)));
            const toAdd = sheetView.mergeData.filter((m) => !curKeys.has(mergeKey(m)));
            if (toRemove.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.remove-worksheet-merge', {
                  unitId,
                  subUnitId: sid,
                  ranges: toRemove,
                });
              } catch {
                // ignore
              }
            }
            if (toAdd.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.add-worksheet-merge', {
                  unitId,
                  subUnitId: sid,
                  ranges: toAdd,
                });
              } catch {
                // ignore
              }
            }
          }

          // 4. Sync column widths, row heights, and hidden rows/columns
          if (sheetView.columnData) {
            const colWidthMap: Record<number, number> = {};
            const colRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            const hideColRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            const showColRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            for (const [cStr, cMeta] of Object.entries(sheetView.columnData)) {
              const cIdx = Number(cStr);
              if (!Number.isInteger(cIdx)) continue;
              if (typeof cMeta?.w === 'number' && cMeta.w > 0) {
                colWidthMap[cIdx] = cMeta.w;
                colRanges.push({ startRow: 0, endRow: 0, startColumn: cIdx, endColumn: cIdx });
              }
              if (cMeta?.hd === 1) {
                hideColRanges.push({ startRow: 0, endRow: 0, startColumn: cIdx, endColumn: cIdx });
              } else if (cMeta?.hd === 0) {
                showColRanges.push({ startRow: 0, endRow: 0, startColumn: cIdx, endColumn: cIdx });
              }
            }
            if (colRanges.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-worksheet-col-width', {
                  unitId,
                  subUnitId: sid,
                  ranges: colRanges,
                  colWidth: colWidthMap,
                });
              } catch {
                // ignore
              }
            }
            if (hideColRanges.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-col-hidden', {
                  unitId,
                  subUnitId: sid,
                  ranges: hideColRanges,
                });
              } catch {
                // ignore
              }
            }
            if (showColRanges.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-col-visible', {
                  unitId,
                  subUnitId: sid,
                  ranges: showColRanges,
                });
              } catch {
                // ignore
              }
            }
          }
          if (sheetView.rowData) {
            const rowHeightMap: Record<number, number> = {};
            const rowRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            const hideRowRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            const showRowRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            for (const [rStr, rMeta] of Object.entries(sheetView.rowData)) {
              const rIdx = Number(rStr);
              if (!Number.isInteger(rIdx)) continue;
              if (typeof rMeta?.h === 'number' && rMeta.h > 0) {
                rowHeightMap[rIdx] = rMeta.h;
                rowRanges.push({ startRow: rIdx, endRow: rIdx, startColumn: 0, endColumn: 0 });
              }
              if (rMeta?.hd === 1) {
                hideRowRanges.push({ startRow: rIdx, endRow: rIdx, startColumn: 0, endColumn: 0 });
              } else if (rMeta?.hd === 0) {
                showRowRanges.push({ startRow: rIdx, endRow: rIdx, startColumn: 0, endColumn: 0 });
              }
            }
            if (rowRanges.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-worksheet-row-height', {
                  unitId,
                  subUnitId: sid,
                  ranges: rowRanges,
                  rowHeight: rowHeightMap,
                });
              } catch {
                // ignore
              }
            }
            if (hideRowRanges.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-row-hidden', {
                  unitId,
                  subUnitId: sid,
                  ranges: hideRowRanges,
                });
              } catch {
                // ignore
              }
            }
            if (showRowRanges.length > 0) {
              try {
                await univerAPI.executeCommand('sheet.mutation.set-row-visible', {
                  unitId,
                  subUnitId: sid,
                  ranges: showRowRanges,
                });
              } catch {
                // ignore
              }
            }
          }

          // 5. Sync cell values, formulas & styles (per-sheet applied cache!)
          const deltaMatrix: Record<number, Record<number, any>> = {};
          let changeCount = 0;
          const sheetCache = getSheetAppliedMap(sid);
          const nextSeenKeys = new Set<string>();
          const nextFormulas = new Set<string>();

          for (const rKey in sheetView.cellData) {
            const r = Number(rKey);
            const cols = sheetView.cellData[r];
            for (const cKey in cols) {
              const c = Number(cKey);
              const cell = cols[c];
              const coordKey = `${r}:${c}`;
              nextSeenKeys.add(coordKey);
              if (cell.f) nextFormulas.add(coordKey);

              const sig = cellSignature(cell);
              if (sheetCache.get(coordKey) !== sig) {
                sheetCache.set(coordKey, sig);
                if (!deltaMatrix[r]) deltaMatrix[r] = {};
                deltaMatrix[r][c] = formatCellForUniverMutation(cell);
                changeCount++;
              }
            }
          }
          if (nextFormulas.size > 0) formulaCellCoords.set(sid, nextFormulas);
          else formulaCellCoords.delete(sid);

          for (const coordKey of Array.from(sheetCache.keys())) {
            if (!nextSeenKeys.has(coordKey)) {
              sheetCache.delete(coordKey);
              const sep = coordKey.indexOf(':');
              const r = Number(coordKey.slice(0, sep));
              const c = Number(coordKey.slice(sep + 1));
              if (!deltaMatrix[r]) deltaMatrix[r] = {};
              deltaMatrix[r][c] = null;
              changeCount++;
            }
          }

          if (changeCount > 0 && !disposed) {
            await univerAPI.executeCommand('sheet.mutation.set-range-values', {
              unitId,
              subUnitId: sid,
              cellValue: deltaMatrix,
            });
          }
        }

        // 5b. Live replay AutoFilter, Conditional Formatting & Cell Notes
        replayPluginResourcesForSheets(snap.sheetOrder);

        // 6. Remove deleted sheets from local Univer instance
        if (activeWb && typeof activeWb.getSheets === 'function' && snap.sheetOrder.length > 0) {
          const localSheets = activeWb.getSheets() as Array<{ getSheetId?: () => string }>;
          for (const ls of localSheets) {
            const lsid = ls.getSheetId?.();
            if (lsid && !remoteSheetSet.has(lsid)) {
              appliedCells.delete(lsid);
              formulaCellCoords.delete(lsid);
              try {
                await univerAPI.executeCommand('sheet.mutation.remove-sheet', {
                  unitId,
                  subUnitId: lsid,
                });
              } catch {
                // ignore
              }
            }
          }
        }

        // 7. Activate newly AI-created sheet immediately
        if (activeWb && newlyInsertedSids.length > 0) {
          const targetSid = wasLocalAi
            ? newlyInsertedSids[newlyInsertedSids.length - 1]
            : prevActiveSid && remoteSheetSet.has(prevActiveSid)
              ? prevActiveSid
              : newlyInsertedSids[newlyInsertedSids.length - 1];
          try {
            activeWb.setActiveSheet?.(targetSid);
            setActiveSheetId(targetSid);
            if (onSelectionChange && snap.sheets[targetSid]) {
              onSelectionChange({
                sheetId: targetSid,
                sheetName: snap.sheets[targetSid].name,
                rangeA1: 'A1',
              });
            }
          } catch {
            // ignore activation race
          }
        } else if (activeWb && prevActiveSid && !remoteSheetSet.has(prevActiveSid) && snap.sheetOrder[0]) {
          try {
            activeWb.setActiveSheet?.(snap.sheetOrder[0]);
            setActiveSheetId(snap.sheetOrder[0]);
          } catch {
            // ignore
          }
        }

        // 8. Trigger formula recalculation only when new sheets were inserted structurally
        if (newlyInsertedSids.length > 0 && !disposed) {
          try {
            await univerAPI.executeCommand(
              'formula.mutation.set-trigger-formula-calculation-start',
              { commands: [], forceCalculation: true },
              { onlyLocal: true },
            );
          } catch {
            // ignore
          }
        }

        if (!disposed) {
          setChromeVersion((v) => v + 1);
          if (doChartsSync || wasLocalAi) {
            setChartLayoutVersion((v) => v + 1);
          }
          if (chartModalOpenRef.current || model.hasCharts()) {
            setWbSnapVersion((v) => v + 1);
          }
          scheduleFormulaRefreshAndScan();
        }
      } catch (err) {
        if (!disposed) {
          console.warn('[univer-bridge] remote delta replay warning:', err);
        }
      } finally {
        isRemoteSyncing = false;
      }
    };

    const handleDeepChange = (events: Y.YEvent<any>[], tx: Y.Transaction) => {
      if (disposed || tx.origin === 'local-univer') return;
      if (tx.origin === 'local-smart-transform') {
        pendingLocalAiTrigger = true;
      }
      for (const ev of events) {
        // 1. Cell-level delta: workbook.sheets.<sid>.cells
        if (
          ev instanceof Y.YMapEvent &&
          ev.path.length === 3 &&
          ev.path[0] === 'sheets' &&
          ev.path[2] === 'cells'
        ) {
          const sid = String(ev.path[1]);
          let set = pendingRemoteKeys.get(sid);
          if (!set) {
            set = new Set<string>();
            pendingRemoteKeys.set(sid, set);
          }
          ev.changes.keys.forEach((_change, key) => set!.add(key));
          continue;
        }

        // 2. Nested incremental styles Y.Map: workbook.styles
        if (ev instanceof Y.YMapEvent && ev.path.length === 1 && ev.path[0] === 'styles') {
          ev.changes.keys.forEach((_change, key) => pendingRemoteStyleIds.add(key));
          continue;
        }

        // 3. Nested incremental charts Y.Map: workbook.charts
        if (ev instanceof Y.YMapEvent && ev.path.length === 1 && ev.path[0] === 'charts') {
          pendingChartsSync = true;
          continue;
        }

        // 4. Nested incremental pluginResources Y.Map: workbook.pluginResources
        if (ev instanceof Y.YMapEvent && ev.path.length === 1 && ev.path[0] === 'pluginResources') {
          ev.changes.keys.forEach((_change, key) => pendingRemotePlugins.add(key));
          continue;
        }

        // 5. Sheet-level meta updates (freeze, name, tabColor, gridlines): workbook.sheets.<sid>.meta
        if (
          ev instanceof Y.YMapEvent &&
          ev.path.length === 3 &&
          ev.path[0] === 'sheets' &&
          ev.path[2] === 'meta'
        ) {
          const sid = String(ev.path[1]);
          let hasStructuralMeta = false;
          ev.changes.keys.forEach((_change, key) => {
            if (key === 'columnData' || key === 'rowData') hasStructuralMeta = true;
          });
          if (hasStructuralMeta) needsFullStructuralSync = true;
          else pendingRemoteMetaSheets.add(sid);
          continue;
        }

        // 6. Top-level workbook map keys (styles/charts/pluginResources/resources without forcing structural sync!)
        if (ev instanceof Y.YMapEvent && ev.path.length === 0) {
          let hasStructuralRootKey = false;
          ev.changes.keys.forEach((_change, key) => {
            if (key === 'styles') pendingStylesSyncAll = true;
            else if (key === 'charts') pendingChartsSync = true;
            else if (key === 'pluginResources' || key === 'resources') pendingRemotePlugins.add('__all__');
            else if (key === 'activeSheetId' || key === 'name' || key === 'locale') {
              // non-structural metadata
            } else {
              hasStructuralRootKey = true;
            }
          });
          if (hasStructuralRootKey) needsFullStructuralSync = true;
          continue;
        }

        // 7. Everything else (rowOrder, colOrder, rowMeta, colMeta, mergeData, sheetOrder, sheets)
        needsFullStructuralSync = true;
      }

      if (rafId === null) {
        rafId = requestAnimationFrame(() => {
          void applyRemoteDeltaToUniver();
        });
      }
    };

    workbookRoot.observeDeep(handleDeepChange);

    // Bridge live Univer evaluated formula values & errors to SmartTransformDrawer before calling AI
    const onCollectLiveEval = (ev: Event) => {
      const detail = (ev as CustomEvent<{
        evaluatedCells?: Array<{ sheetId: string; row: number; col: number; v: string | number | boolean }>;
        formulaErrors?: Array<{ sheetName: string; ref: string; value: string; formula?: string }>;
      }>).detail;
      if (!detail || disposed) return;
      flushOutboundQueue();
      const evaluatedCells: Array<{ sheetId: string; row: number; col: number; v: string | number | boolean }> = [];
      const errs: Array<{ sheetName: string; ref: string; value: string; formula?: string }> = [];
      for (const [sid, coords] of formulaCellCoords.entries()) {
        if (coords.size === 0 || !model.hasSheet(sid)) continue;
        const liveWs = getCoreWorksheet(sid);
        if (!liveWs) continue;
        const sheetName = model.getSheetName(sid);
        for (const coordKey of coords) {
          const sep = coordKey.indexOf(':');
          if (sep < 0) continue;
          const r = Number(coordKey.slice(0, sep));
          const c = Number(coordKey.slice(sep + 1));
          const liveCell = readUnformattedCell(liveWs, r, c);
          const liveVal = liveCell?.v;
          if (typeof liveVal === 'number' || typeof liveVal === 'string' || typeof liveVal === 'boolean') {
            evaluatedCells.push({ sheetId: sid, row: r, col: c, v: liveVal });
            if (typeof liveVal === 'string' && FORMULA_ERR_RE.test(liveVal.trim())) {
              const rawFormula = liveWs.getCellRaw?.(r, c)?.f;
              errs.push({
                sheetName,
                ref: formatA1Cell(r, c),
                value: liveVal.trim(),
                ...(typeof rawFormula === 'string' ? { formula: rawFormula } : {}),
              });
            }
          }
        }
      }
      detail.evaluatedCells = evaluatedCells;
      detail.formulaErrors = errs;
    };

    const onBeforeUnload = () => flushOutboundQueue();
    const onGlobalFlush = () => flushOutboundQueue();
    window.addEventListener('beforeunload', onBeforeUnload);
    window.addEventListener('office:flush-pending', onGlobalFlush);
    window.addEventListener('office:collect-sheet-live-eval', onCollectLiveEval);

    return () => {
      disposed = true;
      themeObserver?.disconnect();
      for (const entry of mountedFloatDomsRef.current.values()) {
        try {
          entry.dispose();
        } catch {
          // ignore
        }
      }
      mountedFloatDomsRef.current.clear();
      univerApiRef.current = null;
      flushOutboundRef.current = null;
      if (formulaScanTimer) clearTimeout(formulaScanTimer);
      window.removeEventListener('beforeunload', onBeforeUnload);
      window.removeEventListener('office:flush-pending', onGlobalFlush);
      window.removeEventListener('office:collect-sheet-live-eval', onCollectLiveEval);
      flushOutboundQueue();
      if (rafId !== null) cancelAnimationFrame(rafId);
      workbookRoot.unobserveDeep(handleDeepChange);
      beforeCmdDisposable?.dispose?.();
      cmdDisposable?.dispose?.();
      undoManager.destroy();
      const workerToStop = formulaWorker;
      const univerToDispose = univer;
      const mountedContainer = container;
      if (mountedContainer.parentNode) {
        mountedContainer.parentNode.removeChild(mountedContainer);
      }
      if (typeof document !== 'undefined') {
        document.documentElement.classList.remove('univer-dark');
      }
      window.setTimeout(() => {
        try {
          univerToDispose.dispose();
        } catch {
          // ignore dispose cleanup noise
        }
      }, 0);
      if (workerToStop) {
        window.setTimeout(() => {
          try {
            workerToStop.terminate();
          } catch {
            // ignore
          }
        }, 120);
      }
      setReady(false);
    };
  }, [ydoc, bootUnlocked, mountNonce]);

  // Keep activeSheetIdRef synced for command listeners inside main effect
  useEffect(() => {
    activeSheetIdRef.current = activeSheetId;
  }, [activeSheetId]);

  // O(1) active sheet resolution & lightweight toolbar chrome state (zero toWorkbookSnapshot!)
  const effectiveActiveSheetId = useMemo(() => {
    const model = new UniverYjsModel(ydoc);
    if (model.hasSheet(activeSheetId)) return activeSheetId;
    return model.getSheetOrder()[0] ?? 'sheet_01';
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ydoc, activeSheetId, chromeVersion]);

  const activeSheetCharts = useMemo(
    () => new UniverYjsModel(ydoc).listCharts(effectiveActiveSheetId),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [ydoc, effectiveActiveSheetId, chartLayoutVersion],
  );

  const activeFreeze = useMemo(() => {
    const meta = new UniverYjsModel(ydoc).getSheetMeta(effectiveActiveSheetId);
    return meta?.freeze ?? null;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ydoc, effectiveActiveSheetId, chromeVersion]);

  const isFrozen = Boolean(activeFreeze && (activeFreeze.xSplit > 0 || activeFreeze.ySplit > 0));

  const hasActiveFilter = useMemo(() => {
    const filterRes = new UniverYjsModel(ydoc).getPluginResource<Record<string, any>>('SHEET_FILTER_PLUGIN');
    return Boolean(filterRes?.[effectiveActiveSheetId]?.ref);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ydoc, effectiveActiveSheetId, chromeVersion]);

  // Materialize liveWbSnapshot LAZILY only when chart modal is open OR active sheet has charts
  const needsLiveSnapshot = chartModalOpen || activeSheetCharts.length > 0;
  const liveWbSnapshot = useMemo(() => {
    if (!needsLiveSnapshot) return EMPTY_WORKBOOK_STUB;
    return new UniverYjsModel(ydoc).toWorkbookSnapshot();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ydoc, wbSnapVersion, needsLiveSnapshot]);

  const liveCellReader = useCallback<LiveCellReader>((sheetId, row, col) => {
    const rawWs = univerApiRef.current?.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId)?.getSheet?.();
    return readUnformattedCell(rawWs, row, col)?.v;
  }, []);

  const handleSaveChart = useCallback(
    (chartDraft: Omit<SheetChartConfig, 'id'> & { id?: string }) => {
      if (!canEdit) return;
      flushOutboundRef.current?.();
      const model = new UniverYjsModel(ydoc);
      const saved = model.upsertChart(chartDraft, 'local-smart-transform');
      setChartsVisible(true);
      setChartLayoutVersion((v) => v + 1);
      setWbSnapVersion((v) => v + 1);
      onNotify?.(`已${chartDraft.id ? '更新' : '插入'}图表「${saved.title}」（实时联动公式，支持 Ctrl+Z 撤销）`, 'success');
    },
    [canEdit, ydoc, onNotify],
  );

  const handleDeleteChart = useCallback(
    (chartId: string) => {
      if (!canEdit) return;
      const model = new UniverYjsModel(ydoc);
      if (model.deleteChart(chartId, 'local-smart-transform')) {
        setChartLayoutVersion((v) => v + 1);
        setWbSnapVersion((v) => v + 1);
        onNotify?.('已删除图表（可按 Ctrl+Z 撤销）', 'info');
      }
    },
    [canEdit, ydoc, onNotify],
  );

  const handleOpenEditChart = useCallback((ch: SheetChartConfig) => {
    setEditingChart(ch);
    setChartModalOpen(true);
  }, []);

  // Keep reactive bridge in sync so Univer-mounted embedded charts refresh smoothly in place
  useEffect(() => {
    if (!needsLiveSnapshot) return;
    chartBridgeRef.current?.publish({
      wb: liveWbSnapshot,
      liveReader: liveCellReader,
      canEdit,
      version: wbSnapVersion,
      onUpdateChart: handleSaveChart,
      onEditChart: handleOpenEditChart,
      onDeleteChart: handleDeleteChart,
    });
  }, [
    needsLiveSnapshot,
    liveWbSnapshot,
    liveCellReader,
    canEdit,
    wbSnapVersion,
    handleSaveChart,
    handleOpenEditChart,
    handleDeleteChart,
  ]);

  // Mount / sync charts NATIVELY inside Univer's worksheet canvas grid — decoupled onto chartLayoutVersion!
  useEffect(() => {
    if (!ready) return;
    const apiInst = univerApiRef.current;
    if (!apiInst) return;

    const raf = requestAnimationFrame(() => {
      const mounted = mountedFloatDomsRef.current;
      const wbApi = apiInst.getActiveWorkbook?.();
      const fSheet = wbApi?.getSheetBySheetId?.(effectiveActiveSheetId);
      const model = new UniverYjsModel(ydoc);
      const sheetCharts = model.listCharts(effectiveActiveSheetId);

      if (!chartsVisible || !fSheet || sheetCharts.length === 0) {
        for (const [id, entry] of Array.from(mounted.entries())) {
          try {
            entry.dispose();
          } catch {
            // ignore
          }
          mounted.delete(id);
        }
        return;
      }

      // Only project sheet snapshot if a chart is missing explicit cell anchor coordinates
      let activeSheetSnap: SheetSnapshotView | undefined;
      const needsSmartAnchor = sheetCharts.some(
        (ch) => ch.anchorRow === undefined || ch.anchorCol === undefined,
      );
      if (needsSmartAnchor) {
        activeSheetSnap = model.toWorkbookSnapshot().sheets[effectiveActiveSheetId];
      }

      const desiredMap = new Map<
        string,
        { chart: SheetChartConfig; anchorRow: number; anchorCol: number; colSpan: number; rowSpan: number; anchorSig: string }
      >();
      const placedSoFar: SheetChartConfig[] = [];

      for (const ch of sheetCharts) {
        let anchorRow = ch.anchorRow;
        let anchorCol = ch.anchorCol;
        let colSpan = ch.colSpan ?? 5;
        let rowSpan = ch.rowSpan ?? 13;
        if (anchorRow === undefined || anchorCol === undefined) {
          const smart = activeSheetSnap
            ? computeSmartChartAnchor(activeSheetSnap, placedSoFar)
            : { anchorRow: 1 + placedSoFar.length * 14, anchorCol: 6, colSpan: 5, rowSpan: 13 };
          anchorRow = smart.anchorRow;
          anchorCol = smart.anchorCol;
          colSpan = smart.colSpan;
          rowSpan = smart.rowSpan;
        }
        placedSoFar.push({ ...ch, anchorRow, anchorCol, colSpan, rowSpan });
        const rowOff = ch.anchorRowOffset ?? 0;
        const colOff = ch.anchorColOffset ?? 0;
        const anchorSig = `${anchorRow}:${anchorCol}:${rowOff}:${colOff}:${colSpan}:${rowSpan}:${ch.w}:${ch.h}:${canEdit}`;
        desiredMap.set(ch.id, { chart: ch, anchorRow, anchorCol, colSpan, rowSpan, anchorSig });
      }

      // Remove charts no longer on this sheet or whose cell anchor changed
      for (const [id, entry] of Array.from(mounted.entries())) {
        const wanted = desiredMap.get(id);
        if (!wanted || entry.sheetId !== effectiveActiveSheetId || entry.anchorSig !== wanted.anchorSig) {
          try {
            entry.dispose();
          } catch {
            // ignore
          }
          mounted.delete(id);
        }
      }

      // Mount newly added or re-anchored charts directly via addFloatDomToPosition
      for (const [id, item] of desiredMap.entries()) {
        if (mounted.has(id)) continue;
        try {
          const rawSheet = fSheet.getSheet?.();
          const maxRows = typeof rawSheet?.getRowCount === 'function' ? rawSheet.getRowCount() : 120;
          const maxCols = typeof rawSheet?.getColumnCount === 'function' ? rawSheet.getColumnCount() : 26;
          const safeRow = Math.min(Math.max(0, item.anchorRow), Math.max(0, maxRows - item.rowSpan - 1));
          const safeCol = Math.min(Math.max(0, item.anchorCol), Math.max(0, maxCols - item.colSpan - 1));

          let initPosition: { startX: number; startY: number; endX: number; endY: number } | null = null;
          try {
            const topLeft = fSheet.getRange?.(safeRow, safeCol, 1, 1)?.getCell?.();
            if (topLeft && Number.isFinite(topLeft.startX) && Number.isFinite(topLeft.startY)) {
              const startX = topLeft.startX + (item.chart.anchorColOffset ?? 0);
              const startY = topLeft.startY + (item.chart.anchorRowOffset ?? 0);
              if (item.chart.customSized && item.chart.w >= 240 && item.chart.h >= 180) {
                initPosition = {
                  startX,
                  startY,
                  endX: startX + item.chart.w,
                  endY: startY + item.chart.h,
                };
              } else {
                const botRight = fSheet.getRange?.(
                  safeRow + item.rowSpan - 1,
                  safeCol + item.colSpan - 1,
                  1,
                  1,
                )?.getCell?.();
                if (
                  botRight &&
                  Number.isFinite(botRight.endX) &&
                  Number.isFinite(botRight.endY) &&
                  botRight.endX > startX + 120 &&
                  botRight.endY > startY + 120
                ) {
                  initPosition = {
                    startX,
                    startY,
                    endX: botRight.endX,
                    endY: botRight.endY,
                  };
                }
              }
            }
          } catch {
            // fallback below if getCell isn't ready yet
          }

          if (!initPosition) {
            const estX = 46 + safeCol * 116;
            const estY = 20 + safeRow * 26;
            initPosition = {
              startX: estX,
              startY: estY,
              endX: estX + Math.max(360, item.chart.w || item.colSpan * 100),
              endY: estY + Math.max(240, item.chart.h || item.rowSpan * 25),
            };
          }

          const disposable =
            typeof fSheet.addFloatDomToPosition === 'function'
              ? fSheet.addFloatDomToPosition(
                  {
                    componentKey: 'OnlineOfficeSheetChart',
                    allowTransform: canEdit,
                    initPosition,
                    data: { chartId: id },
                  },
                  id,
                )
              : null;
          if (disposable && typeof disposable.dispose === 'function') {
            mounted.set(id, {
              sheetId: effectiveActiveSheetId,
              anchorSig: item.anchorSig,
              dispose: disposable.dispose,
            });
          }
        } catch (err) {
          console.warn('[univer-chart] mount embedded chart warning:', err);
        }
      }
    });

    return () => cancelAnimationFrame(raf);
  }, [ready, effectiveActiveSheetId, chartsVisible, canEdit, chartLayoutVersion, ydoc]);

  // Formatted AutoFit using numfmt display strings & live evaluated formula results
  const handleAutoFitActiveSheet = () => {
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sh = snap.sheets[effectiveActiveSheetId];
    if (!sh) return;
    const rawWs = univerApiRef.current?.getActiveWorkbook?.()?.getSheetBySheetId?.(sh.id)?.getSheet?.();
    const stylesDict = snap.styles;
    const projectedCellData: Record<number, Record<number, SheetCellData>> = {};
    for (const [rStr, cols] of Object.entries(sh.cellData)) {
      const r = Number(rStr);
      const rowOut: Record<number, SheetCellData> = {};
      for (const [cStr, cell] of Object.entries(cols)) {
        const c = Number(cStr);
        const liveVal = cell.f ? (readUnformattedCell(rawWs, r, c)?.v ?? cell.v) : cell.v;
        const style = typeof cell.s === 'string' ? stylesDict?.[cell.s] : undefined;
        const formatted =
          liveVal !== undefined && liveVal !== null && (typeof liveVal === 'number' || cell.t === 3)
            ? formatCellDisplayWithNumfmt(liveVal, style, snap.dateSystem, cell.t)
            : undefined;
        if (formatted !== undefined && formatted !== String(liveVal)) {
          rowOut[c] = { ...cell, v: formatted };
        } else if (cell.f && liveVal !== undefined && liveVal !== null) {
          rowOut[c] = { ...cell, v: liveVal as SheetCellData['v'] };
        } else {
          rowOut[c] = cell;
        }
      }
      projectedCellData[r] = rowOut;
    }
    const fit = computeSheetAutoFit(
      { ...sh, cellData: projectedCellData },
      stylesDict,
      { columns: true, rows: true },
    );
    ydoc.transact(() => {
      if (fit.colUpdates.length > 0) model.setColumnData(sh.id, fit.colUpdates, 'local-smart-transform');
      if (fit.rowUpdates.length > 0) model.setRowData(sh.id, fit.rowUpdates, 'local-smart-transform');
    }, 'local-smart-transform');
    onNotify?.(`已按格式化显示宽度自适应优化「${sh.name}」列宽（${fit.colUpdates.length} 列）与行高（${fit.rowUpdates.length} 行）`, 'success');
  };

  const handleApplyFreeze = (cfg: SheetFreezeConfig | null, label: string) => {
    setFreezeMenuPos(null);
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    if (!model.hasSheet(effectiveActiveSheetId)) return;
    const sheetName = model.getSheetName(effectiveActiveSheetId);
    model.setFreeze(effectiveActiveSheetId, cfg, 'local-smart-transform');
    setChromeVersion((v) => v + 1);
    onNotify?.(cfg ? `已为「${sheetName}」设置${label}` : `已取消「${sheetName}」冻结窗格`, 'info');
  };

  const handleToggleAutoFilter = () => {
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    if (!model.hasSheet(effectiveActiveSheetId)) return;
    const sheetName = model.getSheetName(effectiveActiveSheetId);
    const existingFilter = model.getPluginResource<Record<string, any>>('SHEET_FILTER_PLUGIN');
    if (existingFilter?.[effectiveActiveSheetId]?.ref) {
      model.upsertPluginResource(
        'SHEET_FILTER_PLUGIN',
        (cur) => {
          const next = { ...cur };
          delete next[effectiveActiveSheetId];
          return next;
        },
        'local-smart-transform',
      );
      setChromeVersion((v) => v + 1);
      onNotify?.(`已关闭「${sheetName}」自动筛选`, 'info');
      return;
    }

    // Derive populated bounds directly from live Univer cellMatrix (O(populated), zero full Y.Doc projection)
    const rawWs = univerApiRef.current?.getActiveWorkbook?.()?.getSheetBySheetId?.(effectiveActiveSheetId)?.getSheet?.();
    let startRow = Number.POSITIVE_INFINITY;
    let endRow = -1;
    let maxCol = 0;
    const matrix = rawWs?.getCellMatrix?.();
    if (matrix && typeof matrix.forValue === 'function') {
      matrix.forValue((r: number, c: number, cell: any) => {
        if (!cell || (cell.v == null && !cell.f && !cell.p)) return;
        if (r < startRow) startRow = r;
        if (r > endRow) endRow = r;
        if (c > maxCol) maxCol = c;
      });
    } else {
      const sh = model.toWorkbookSnapshot().sheets[effectiveActiveSheetId];
      const rows = sh ? Object.keys(sh.cellData).map(Number).filter(Number.isFinite) : [];
      if (rows.length > 0) {
        startRow = Math.min(...rows);
        endRow = Math.max(...rows);
        for (const r of rows) {
          for (const c of Object.keys(sh.cellData[r] ?? {}).map(Number)) {
            if (Number.isFinite(c) && c > maxCol) maxCol = c;
          }
        }
      }
    }
    if (endRow < 0 || !Number.isFinite(startRow)) {
      onNotify?.('当前工作表暂无数据，无法启用自动筛选', 'warning');
      return;
    }
    const ref = { startRow, endRow, startColumn: 0, endColumn: maxCol };
    model.upsertPluginResource(
      'SHEET_FILTER_PLUGIN',
      (cur) => ({ ...cur, [effectiveActiveSheetId]: { ref, filterColumns: [], cachedFilteredOut: [] } }),
      'local-smart-transform',
    );
    setChromeVersion((v) => v + 1);
    onNotify?.(`已为「${sheetName}」数据区启用表头自动筛选`, 'success');
  };

  const collectSheetPrintSource = useCallback((): PrintDocumentSource | null => {
    try {
      flushOutboundRef.current?.();
      const model = new UniverYjsModel(ydoc);
      const snap = prepareXlsxSnapshot(
        model.toWorkbookSnapshot(),
        univerApiRef.current?.getActiveWorkbook?.(),
      );
      const targetSheetId =
        snap.sheets[effectiveActiveSheetId] ? effectiveActiveSheetId : (snap.sheetOrder[0] ?? '');
      if (!targetSheetId || !snap.sheets[targetSheetId]) return null;
      return {
        docType: 'sheet',
        docTitle: docTitleRef.current,
        snapshot: snap,
        activeSheetId: targetSheetId,
      };
    } catch {
      return null;
    }
  }, [ydoc, effectiveActiveSheetId]);

  useEffect(() => {
    if (!onRegisterPrintProvider) return;
    onRegisterPrintProvider(collectSheetPrintSource);
    return () => onRegisterPrintProvider(null);
  }, [onRegisterPrintProvider, collectSheetPrintSource]);

  // Clean paginated HTML table + embedded SVG charts Print / PDF Preview respecting pageSetup
  const handlePrintSheet = async () => {
    if (onOpenPrintPreview) {
      const src = collectSheetPrintSource();
      if (src) {
        onOpenPrintPreview(src);
        return;
      }
    }
    setPrinting(true);
    try {
      flushOutboundRef.current?.();
      const model = new UniverYjsModel(ydoc);
      const snap = prepareXlsxSnapshot(
        model.toWorkbookSnapshot(),
        univerApiRef.current?.getActiveWorkbook?.(),
      );
      const sh = snap.sheets[effectiveActiveSheetId];
      if (!sh) return;

      const stylesDict = snap.styles ?? {};
      const rowIndices = Object.keys(sh.cellData).map(Number).filter(Number.isFinite);
      const maxR = rowIndices.length > 0 ? Math.min(2000, Math.max(...rowIndices)) : 0;
      let maxC = 0;
      for (const r of rowIndices) {
        for (const c of Object.keys(sh.cellData[r] ?? {}).map(Number)) {
          if (Number.isFinite(c) && c > maxC) maxC = c;
        }
      }
      for (const m of sh.mergeData) {
        if (m.endRow <= 2000 && m.endRow > maxR) {
          // keep bounded
        }
        if (m.endColumn > maxC) maxC = Math.min(60, m.endColumn);
      }

      // Build merge anchor lookup & covered cells skip set
      const mergeSpan = new Map<string, { rs: number; cs: number }>();
      const covered = new Set<string>();
      for (const m of sh.mergeData) {
        const rs = m.endRow - m.startRow + 1;
        const cs = m.endColumn - m.startColumn + 1;
        mergeSpan.set(`${m.startRow}:${m.startColumn}`, { rs, cs });
        for (let r = m.startRow; r <= m.endRow; r++) {
          for (let c = m.startColumn; c <= m.endColumn; c++) {
            if (r === m.startRow && c === m.startColumn) continue;
            covered.add(`${r}:${c}`);
          }
        }
      }

      const showGrid = sh.showGridlines !== 0;
      const orientation = String(sh.pageSetup?.orientation ?? (maxC >= 7 ? 'landscape' : 'portrait'));
      const headerRows = Math.min(maxR + 1, sh.freeze?.ySplit ?? 0);

      const renderRowHtml = (r: number, isHeader: boolean) => {
        if (sh.rowData?.[r]?.hd === 1) return '';
        const h = sh.rowData?.[r]?.h;
        let tds = '';
        for (let c = 0; c <= maxC; c++) {
          if (sh.columnData?.[c]?.hd === 1) continue;
          const key = `${r}:${c}`;
          if (covered.has(key)) continue;
          const span = mergeSpan.get(key);
          const cell = sh.cellData[r]?.[c];
          const st = typeof cell?.s === 'string' ? stylesDict[cell.s] : undefined;
          let text = '';
          if (cell?.p && typeof (cell.p as any)?.body?.dataStream === 'string') {
            text = String((cell.p as any).body.dataStream).replace(/\r\n?$/, '').replace(/\r/g, '\n');
          } else if (cell?.v !== undefined && cell?.v !== null) {
            text = formatCellDisplayWithNumfmt(cell.v, st, snap.dateSystem, cell.t);
          }
          const css: string[] = [];
          if (st?.bg && (st.bg as any).rgb) css.push(`background:${escapeHtml(String((st.bg as any).rgb))}`);
          if (st?.cl && (st.cl as any).rgb) css.push(`color:${escapeHtml(String((st.cl as any).rgb))}`);
          if (st?.bl) css.push('font-weight:700');
          if (st?.it) css.push('font-style:italic');
          if (st?.fs) css.push(`font-size:${Math.max(8, Math.min(28, Number(st.fs)))}pt`);
          if (st?.ht === 2) css.push('text-align:center');
          else if (st?.ht === 3 || (st?.ht === undefined && typeof cell?.v === 'number')) css.push('text-align:right');
          if (st?.tb === 3) css.push('white-space:pre-wrap;word-break:break-word');
          const tag = isHeader ? 'th' : 'td';
          const attrs = [
            span && span.rs > 1 ? `rowspan="${span.rs}"` : '',
            span && span.cs > 1 ? `colspan="${span.cs}"` : '',
            css.length > 0 ? `style="${css.join(';')}"` : '',
          ]
            .filter(Boolean)
            .join(' ');
          tds += `<${tag}${attrs ? ' ' + attrs : ''}>${escapeHtml(text).replace(/\n/g, '<br/>')}</${tag}>`;
        }
        return `<tr${h ? ` style="height:${Math.round(h)}px"` : ''}>${tds}</tr>`;
      };

      const theadRows: string[] = [];
      const tbodyRows: string[] = [];
      for (let r = 0; r <= maxR; r++) {
        const html = renderRowHtml(r, r < headerRows);
        if (!html) continue;
        if (r < headerRows) theadRows.push(html);
        else tbodyRows.push(html);
      }

      // Render embedded charts as crisp light-themed vector SVGs for print
      const sheetCharts = (snap.charts ?? []).filter((ch) => ch.sheetId === sh.id);
      let chartsHtml = '';
      if (sheetCharts.length > 0) {
        const { renderToStaticMarkup } = await import('react-dom/server');
        const chartBlocks = sheetCharts.map((ch) => {
          const ds = resolveChartDataset(snap, ch, liveCellReader);
          const cw = Math.max(420, Math.min(720, Math.round(ch.w || 520)));
          const chH = Math.max(260, Math.min(440, Math.round(ch.h || 320)));
          const markup = renderToStaticMarkup(
            <SheetChartSvg chart={ch} dataset={ds} width={cw} height={chH} interactive={false} theme="light" />,
          );
          const svgMatch = markup.match(/<svg[\s\S]*<\/svg>/);
          return svgMatch ? `<div class="print-chart-box">${svgMatch[0]}</div>` : '';
        });
        chartsHtml = `<div class="print-charts-grid">${chartBlocks.join('')}</div>`;
      }

      const headerTitle = String(sh.headerFooter?.oddHeader ?? `${docTitleRef.current} · ${sh.name}`);
      const printHtml = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(docTitleRef.current)} - ${escapeHtml(sh.name)}</title>
<style>
  @page { size: A4 ${orientation === 'landscape' ? 'landscape' : 'portrait'}; margin: 12mm; }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: "Microsoft YaHei","PingFang SC",Calibri,Arial,sans-serif; color: #0f172a; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  .print-doc-header { display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 8px; padding-bottom: 6px; border-bottom: 1.5px solid #cbd5e1; font-size: 11px; color: #475569; }
  .print-doc-header strong { font-size: 13px; color: #0f172a; }
  table { border-collapse: collapse; width: 100%; font-size: 9.5pt; font-variant-numeric: tabular-nums; }
  thead { display: table-header-group; }
  tr { page-break-inside: avoid; }
  th, td { padding: 4px 6px; vertical-align: middle; border: ${showGrid ? '1px solid #cbd5e1' : '1px solid transparent'}; white-space: nowrap; }
  .print-charts-grid { margin-top: 16px; display: flex; flex-wrap: wrap; gap: 12px; page-break-before: auto; }
  .print-chart-box { break-inside: avoid; border: 1px solid #e2e8f0; border-radius: 6px; padding: 6px; background: #fff; }
</style>
</head>
<body>
  <div class="print-doc-header">
    <strong>${escapeHtml(headerTitle)}</strong>
    <span>${escapeHtml(new Date().toLocaleDateString('zh-CN'))}</span>
  </div>
  <table>
    ${theadRows.length > 0 ? `<thead>${theadRows.join('')}</thead>` : ''}
    <tbody>${tbodyRows.join('')}</tbody>
  </table>
  ${chartsHtml}
</body>
</html>`;

      const iframe = document.createElement('iframe');
      iframe.style.position = 'fixed';
      iframe.style.right = '0';
      iframe.style.bottom = '0';
      iframe.style.width = '0';
      iframe.style.height = '0';
      iframe.style.border = '0';
      document.body.appendChild(iframe);
      const doc = iframe.contentWindow?.document;
      if (doc && iframe.contentWindow) {
        doc.open();
        doc.write(printHtml);
        doc.close();
        const cleanup = () => {
          window.setTimeout(() => {
            try {
              iframe.remove();
            } catch {
              // ignore
            }
          }, 500);
        };
        iframe.contentWindow.addEventListener('afterprint', cleanup, { once: true });
        window.setTimeout(() => {
          try {
            iframe.contentWindow?.focus();
            iframe.contentWindow?.print();
          } finally {
            window.setTimeout(cleanup, 15_000);
          }
        }, 120);
      } else {
        iframe.remove();
      }
    } catch (err) {
      onNotify?.(`打印预览失败：${(err as Error).message}`, 'error');
    } finally {
      setPrinting(false);
    }
  };

  const handleReplaceSheetFile = async (file: File) => {
    if (!canEdit || !docId || !userId) return;
    const check = validateUploadFile(file, 'sheet');
    if (!check.ok) {
      onNotify?.(check.error || '文件校验未通过', 'warning');
      return;
    }
    setImportingSheet(true);
    try {
      const fileBase64 = await fileToBase64(file);
      const res = await api.replaceSheetFile(userId, docId, {
        fileName: file.name,
        fileBase64,
        title: stripExtension(file.name),
      });
      const warnSuffix =
        res.importWarnings && res.importWarnings.length > 0
          ? `（含 ${res.importWarnings.length} 项格式兼容提示）`
          : '';
      onSheetReplaced?.(
        `已高保真重新导入 Excel（${res.importSummary}）${warnSuffix}，已升级至第 ${res.versionNo} 版`,
      );
    } catch (err) {
      onNotify?.(`重新导入 Excel 失败：${(err as Error).message}`, 'error');
    } finally {
      setImportingSheet(false);
    }
  };

  const handleJumpToCell = (cursor: Pick<PeerCellCursor, 'sheetId' | 'row' | 'col'>) => {
    try {
      const apiInst = univerApiRef.current;
      if (!apiInst) return;
      const wb = apiInst.getActiveWorkbook?.();
      const targetSheet = wb?.getSheetBySheetId?.(cursor.sheetId);
      if (!targetSheet) return;
      wb.setActiveSheet(cursor.sheetId);
      targetSheet.setActiveRange(targetSheet.getRange(cursor.row, cursor.col));
      targetSheet.scrollToCell?.(cursor.row, cursor.col);
    } catch {
      // ignore selection jump error
    }
  };

  const handleExportXlsx = async () => {
    setExporting(true);
    try {
      const apiInst = univerApiRef.current;
      const title = docTitleRef.current;
      const formula = apiInst?.getFormula?.();
      const [exporter, calculated] = await Promise.all([
        import('../exporters/xlsxExporter'),
        formula?.onCalculationResultApplied?.(3000).then(() => true, () => false) ?? true,
      ]);
      if (apiInst !== univerApiRef.current) return;
      flushOutboundRef.current?.();
      const model = new UniverYjsModel(ydoc);
      const snap = prepareXlsxSnapshot(model.toWorkbookSnapshot(), apiInst?.getActiveWorkbook?.());
      const { buffer, nativeCount, fallbackCount, skippedCount } = await exporter.exportXlsx(snap, {
        renderFallback: (chart) => renderSheetChartToPngBase64(snap, chart),
      });
      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${title}.xlsx`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      const detail = [
        nativeCount && `${nativeCount} 张可编辑图表`,
        fallbackCount && `${fallbackCount} 张仅保留图片，请检查数据源`,
        skippedCount && `${skippedCount} 张未导出，请检查数据源`,
        !calculated && '公式计算超时，打开文件后将重新计算',
      ]
        .filter(Boolean)
        .join('，');
      onNotify?.(
        `已导出「${title}.xlsx」${detail}`,
        fallbackCount || skippedCount || !calculated ? 'warning' : 'success',
      );
    } catch (err) {
      onNotify?.(`导出 Excel 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  // Route Ctrl+Z / Ctrl+Y to Y.UndoManager (so multi-user undo never undoes a peer's edits) + Ctrl+Shift+E export
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!isActiveViewRef.current) return;
      if (document.querySelector('.modal-backdrop')) return;
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) return;
      const key = e.key.toLowerCase();

      if (e.shiftKey && key === 'e') {
        if (document.querySelector('.preview-shell.no-download')) return;
        e.preventDefault();
        void handleExportXlsx();
        return;
      }

      if (!canEditRef.current || isTypingOutsideSheet(e.target)) return;

      // Do not hijack Ctrl+Z/Ctrl+Y while user is actively typing inside Univer's Canvas cell/formula editor
      const host = containerRef.current;
      if (host?.querySelector('[data-u-comp="cell-editor"]:not([style*="display: none"]), .univer-editor-visible')) {
        return;
      }
      try {
        const activeWb = univerApiRef.current?.getActiveWorkbook?.();
        if (activeWb?.isCellEditing?.() === true) return;
      } catch {
        // ignore if helper unavailable
      }

      if (key === 'z' && !e.shiftKey) {
        e.preventDefault();
        e.stopPropagation();
        flushOutboundRef.current?.();
        undoManagerRef.current?.undo();
      } else if (key === 'y' || (key === 'z' && e.shiftKey)) {
        e.preventDefault();
        e.stopPropagation();
        flushOutboundRef.current?.();
        undoManagerRef.current?.redo();
      }
    };
    window.addEventListener('keydown', onKeyDown, { capture: true });
    return () => window.removeEventListener('keydown', onKeyDown, { capture: true });
  }, [ydoc]);

  const freezeLabel = !isFrozen
    ? '冻结窗格'
    : activeFreeze?.ySplit === 1 && activeFreeze.xSplit === 0
      ? '已冻首行'
      : activeFreeze?.xSplit === 1 && activeFreeze.ySplit === 0
        ? '已冻首列'
        : `已冻结 ${activeFreeze?.ySplit ?? 0}行${activeFreeze?.xSplit ?? 0}列`;

  const toggleFreezeDropdown = () => {
    if (freezeMenuPos) {
      setFreezeMenuPos(null);
      return;
    }
    const rect = freezeBtnRef.current?.getBoundingClientRect();
    if (rect) {
      const clampedLeft = Math.max(8, Math.min(rect.left, window.innerWidth - 208));
      setFreezeMenuPos({ left: clampedLeft, top: rect.bottom + 4 });
    }
  };

  return (
    <div className="engine-pane">
      <div className={`editor-toolbar excel-action-strip${!canEdit ? ' sheet-preview-readonly-bar' : ''}`}>
        {canEdit && (
          <>
            <button
              className="btn btn-ghost btn-sm"
              onClick={() => {
                setEditingChart(null);
                setChartModalOpen(true);
              }}
              title="插入柱状图 / 折线图 / 饼图 / 环形图 / 柱折组合图 / 散点图（实时联动公式）"
            >
              <BarChart3 size={14} /> 插入图表{activeSheetCharts.length > 0 ? ` (${activeSheetCharts.length})` : ''}
            </button>
            {activeSheetCharts.length > 0 && (
              <button
                className={`btn btn-ghost btn-sm${chartsVisible ? ' active-chip' : ''}`}
                onClick={() => setChartsVisible((v) => !v)}
                title={chartsVisible ? '暂时隐藏图表浮层方便编辑底层单元格' : '显示当前工作表的全部图表'}
              >
                {chartsVisible ? <Eye size={14} /> : <EyeOff size={14} />}
                {chartsVisible ? '显隐图表' : `显示图表(${activeSheetCharts.length})`}
              </button>
            )}
            <div className="toolbar-divider" />
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleAutoFitActiveSheet}
              title="一键按格式化显示宽度与中英文内容自适应调整当前表列宽与行高（支持 Ctrl+Z）"
            >
              <Maximize2 size={14} /> 自适应宽/高
            </button>
            <button
              ref={freezeBtnRef}
              type="button"
              data-freeze-trigger="true"
              className={`btn btn-ghost btn-sm${isFrozen ? ' active-chip' : ''}`}
              onClick={toggleFreezeDropdown}
              title="冻结首行 / 首列 / 至当前选区，或取消冻结"
            >
              <Pin size={14} /> {freezeLabel} <ChevronDown size={12} />
            </button>
            <button
              className={`btn btn-ghost btn-sm${hasActiveFilter ? ' active-chip' : ''}`}
              onClick={handleToggleAutoFilter}
              title={hasActiveFilter ? '点击关闭当前工作表自动筛选' : '为当前数据区开启表头自动筛选'}
            >
              <Filter size={14} /> {hasActiveFilter ? '筛选已开启' : '自动筛选'}
            </button>
          </>
        )}
        {!canEdit && activeSheetCharts.length > 0 && (
          <button
            className={`btn btn-ghost btn-sm${chartsVisible ? ' active-chip' : ''}`}
            onClick={() => setChartsVisible((v) => !v)}
          >
            {chartsVisible ? <Eye size={14} /> : <EyeOff size={14} />}
            {chartsVisible ? `图表 (${activeSheetCharts.length})` : `显示图表 (${activeSheetCharts.length})`}
          </button>
        )}
        {onOpenTemplates && (
          <button
            className="btn btn-ghost btn-sm"
            onClick={onOpenTemplates}
            title="浏览 10 套开源企业级带公式 Excel 模板"
          >
            <LayoutTemplate size={14} /> 模板库
          </button>
        )}
        {formulaErrors.length > 0 ? (
          <button
            type="button"
            className="sheet-formula-error-chip"
            onClick={() => {
              const index = formulaErrors.findIndex(
                (error) =>
                  error.sheetId === activeSheetId && formatA1Cell(error.row, error.col) === selectionRangeA1,
              );
              const next = formulaErrors[(index + 1) % formulaErrors.length];
              handleJumpToCell(next);
              onNotify?.(`${next.sheetName}!${formatA1Cell(next.row, next.col)} · ${next.value}`, 'warning');
            }}
            title="定位下一处公式错误。可在右下角的 AI 助手中检查公式"
          >
            <ShieldAlert size={13} />
            {formulaErrors.length === 40 ? '40+' : formulaErrors.length} 处公式错误 · 定位
          </button>
        ) : (
          <span className={`sheet-status-chip ${ready ? 'ready' : ''}`}>
            <span className="sheet-status-dot" />
            {ready ? '公式引擎与协同已就绪' : '正在初始化表格引擎…'}
          </span>
        )}

        {peerCursors.length > 0 && (
          <div className="sheet-peer-cursors" title="点击跳转到协作者当前编辑的单元格">
            {peerCursors.slice(0, 4).map((pc) => (
              <button
                key={pc.clientId}
                type="button"
                className="sheet-peer-chip"
                style={{ borderColor: pc.color }}
                onClick={() => handleJumpToCell(pc)}
              >
                <span className="dot" style={{ background: pc.color }} />
                <span>{pc.name.replace(/（.*?）/, '')}</span>
                <strong>{pc.ref}</strong>
              </button>
            ))}
          </div>
        )}

        <div className="toolbar-right-group">
          {!canEdit && (
            <span className="readonly-chip">
              {role === 'commenter'
                ? '评论者模式：表格只读，可在右侧发表评论'
                : '只读预览模式（服务端已强制只读保护）'}
            </span>
          )}
          <button
            className="btn btn-ghost btn-sm"
            disabled={printing}
            onClick={() => void handlePrintSheet()}
            title="打印或另存为分页 PDF（保留表头重复、页面设置与矢量图表）"
          >
            <Printer size={14} /> {printing ? '准备打印...' : '打印 / PDF'}
          </button>
          {canEdit && docId && userId && (
            <>
              <input
                ref={sheetFileInputRef}
                type="file"
                accept={UPLOAD_CONFIG_BY_TYPE.sheet.accept}
                style={{ display: 'none' }}
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) void handleReplaceSheetFile(f);
                  e.target.value = '';
                }}
              />
              <button
                className="btn btn-ghost btn-sm"
                disabled={importingSheet}
                onClick={() => sheetFileInputRef.current?.click()}
                title="上传本地 .xlsx / .csv 高保真重新导入替换当前工作簿"
              >
                <Upload size={14} /> {importingSheet ? '解析中...' : '重新导入'}
              </button>
            </>
          )}
          <button
            className="btn btn-ghost btn-sm"
            disabled={exporting}
            onClick={handleExportXlsx}
            title="导出标准 Excel (.xlsx) 文件（Ctrl+Shift+E）"
          >
            <Download size={14} /> {exporting ? '正在导出...' : '导出 Excel'}
          </button>
        </div>
      </div>

      {freezeMenuPos && (
        <div
          className="excel-freeze-menu"
          role="menu"
          style={{ left: freezeMenuPos.left, top: freezeMenuPos.top }}
        >
          <button
            type="button"
            role="menuitem"
            className={`excel-freeze-item${activeFreeze?.ySplit === 1 && activeFreeze.xSplit === 0 ? ' active' : ''}`}
            onClick={() =>
              handleApplyFreeze({ xSplit: 0, ySplit: 1, startRow: 1, startColumn: 0 }, '冻结首行')
            }
          >
            <span>冻结首行</span>
            <span className="excel-freeze-item-hint">第 1 行</span>
          </button>
          <button
            type="button"
            role="menuitem"
            className={`excel-freeze-item${activeFreeze?.xSplit === 1 && activeFreeze.ySplit === 0 ? ' active' : ''}`}
            onClick={() =>
              handleApplyFreeze({ xSplit: 1, ySplit: 0, startRow: 0, startColumn: 1 }, '冻结首列')
            }
          >
            <span>冻结首列</span>
            <span className="excel-freeze-item-hint">A 列</span>
          </button>
          <button
            type="button"
            role="menuitem"
            className="excel-freeze-item"
            onClick={() => {
              const { row, col } = selectionCoordsRef.current;
              const cfg =
                row === 0 && col === 0
                  ? { xSplit: 0, ySplit: 1, startRow: 1, startColumn: 0 }
                  : { xSplit: col, ySplit: row, startRow: row, startColumn: col };
              handleApplyFreeze(cfg, `冻结至 ${selectionRangeA1.split(':')[0]}`);
            }}
          >
            <span>冻结至当前选区</span>
            <span className="excel-freeze-item-hint">{selectionRangeA1.split(':')[0]}</span>
          </button>
          <div className="excel-freeze-sep" />
          <button
            type="button"
            role="menuitem"
            className="excel-freeze-item"
            disabled={!isFrozen}
            onClick={() => handleApplyFreeze(null, '取消冻结')}
          >
            <span>取消冻结</span>
          </button>
        </div>
      )}

      {workerError && (
        <div className="import-warning-banner" role="alert">
          <AlertTriangle size={15} />
          <span>公式后台线程异常：{workerError}（单元格编辑仍安全保存在 CRDT 中）</span>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => setMountNonce((n) => n + 1)}
          >
            <RefreshCw size={13} /> 重新加载公式引擎
          </button>
        </div>
      )}

      <div className="univer-stage-wrapper">
        <div className="univer-canvas-host" ref={containerRef} />
      </div>

      {chartModalOpen && (
        <ChartBuilderModal
          wb={liveWbSnapshot}
          activeSheetId={effectiveActiveSheetId}
          defaultRangeA1={selectionRangeA1}
          editingChart={editingChart}
          liveReader={liveCellReader}
          onSave={handleSaveChart}
          onClose={() => {
            setChartModalOpen(false);
            setEditingChart(null);
          }}
        />
      )}
    </div>
  );
}

export const UniverSheetPane = memo(UniverSheetPaneImpl);
