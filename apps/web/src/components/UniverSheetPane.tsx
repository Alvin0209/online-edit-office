import { memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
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
  type SheetRowData,
  UniverYjsModel,
  YDOC_ROOTS,
  computeSheetAutoFit,
  computeSmartChartAnchor,
  formatA1Cell,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlertTriangle,
  BarChart3,
  Download,
  Eye,
  EyeOff,
  Filter,
  LayoutTemplate,
  Maximize2,
  Pin,
  Plus,
  Redo2,
  RefreshCw,
  ShieldAlert,
  Sparkles,
  Undo2,
  Upload,
} from 'lucide-react';
import { api } from '../api';
import { fileToBase64, stripExtension } from '../fileUploadUtils';
import {
  type LiveCellReader,
  SheetChartHostBridge,
  createUniverEmbeddedChartComponent,
  renderSheetChartToPngBase64,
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
  onOpenSmartTransform?: () => void;
  onAskAiWithPrompt?: (prompt: string) => void;
  onSelectionChange?: (sel: { sheetId: string; sheetName: string; rangeA1: string }) => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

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

type ExcelColorValue = { argb: string };

function toExcelArgb(value: unknown): string | undefined {
  const raw = typeof value === 'string' ? value : (value as { rgb?: unknown } | undefined)?.rgb;
  if (typeof raw !== 'string') return undefined;
  const clean = raw.trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{8}$/.test(clean)) return clean;
  if (/^[0-9A-F]{6}$/.test(clean)) return `FF${clean}`;
  return undefined;
}

function toExcelColor(value: unknown): ExcelColorValue | undefined {
  const argb = toExcelArgb(value);
  return argb ? { argb } : undefined;
}

function univerStyleToExcel(style: Record<string, any> | undefined): Record<string, any> {
  if (!style) return {};
  const out: Record<string, any> = {};
  if (style.ff || style.fs || style.bl || style.it || style.st || style.ul || style.cl || style.va) {
    const font: Record<string, any> = {};
    if (style.ff) font.name = style.ff;
    if (style.fs !== undefined) font.size = Number(style.fs);
    if (style.bl !== undefined) font.bold = Boolean(style.bl);
    if (style.it !== undefined) font.italic = Boolean(style.it);
    if (style.st !== undefined) font.strike = Boolean(style.st?.s ?? style.st);
    if (style.ul !== undefined) {
      const underline = Number(style.ul?.t ?? 1) === 2 ? 'double' : 'single';
      font.underline = style.ul?.s === 0 ? false : underline;
    }
    if (style.va === 2) font.vertAlign = 'subscript';
    if (style.va === 3) font.vertAlign = 'superscript';
    const color = toExcelColor(style.cl);
    if (color) font.color = color;
    out.font = font;
  }
  if (style.bg) {
    const color = toExcelColor(style.bg);
    if (color) out.fill = { type: 'pattern', pattern: 'solid', fgColor: color };
  }
  if (style.bd) {
    const border: Record<string, any> = {};
    const sideName: Record<string, string> = { t: 'top', r: 'right', b: 'bottom', l: 'left' };
    const borderName: Record<number, string> = {
      1: 'thin', 2: 'hair', 3: 'dotted', 4: 'dashed', 5: 'dashDot', 6: 'dashDotDot',
      7: 'double', 8: 'medium', 9: 'mediumDashed', 10: 'mediumDashDot', 11: 'mediumDashDotDot',
      12: 'slantDashDot', 13: 'thick',
    };
    for (const [key, name] of Object.entries(sideName)) {
      const side = style.bd[key];
      if (!side || Number(side.s) === 0) continue;
      border[name] = {
        style: borderName[Number(side.s)] ?? 'thin',
        ...(toExcelColor(side.cl) ? { color: toExcelColor(side.cl) } : {}),
      };
    }
    const diagDown = style.bd.tl_br;
    const diagUp = style.bd.bl_tr;
    if ((diagDown && Number(diagDown.s) !== 0) || (diagUp && Number(diagUp.s) !== 0)) {
      const activeDiag = diagDown && Number(diagDown.s) !== 0 ? diagDown : diagUp;
      border.diagonal = {
        down: Boolean(diagDown && Number(diagDown.s) !== 0),
        up: Boolean(diagUp && Number(diagUp.s) !== 0),
        style: borderName[Number(activeDiag.s)] ?? 'thin',
        ...(toExcelColor(activeDiag.cl) ? { color: toExcelColor(activeDiag.cl) } : {}),
      };
    }
    if (Object.keys(border).length > 0) out.border = border;
  }
  if (style.ht || style.vt || style.tb || style.stf || style.tr || style.pd) {
    const alignment: Record<string, any> = {};
    const horizontal: Record<number, string> = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 6: 'distributed' };
    const vertical: Record<number, string> = { 1: 'top', 2: 'middle', 3: 'bottom' };
    if (horizontal[Number(style.ht)]) alignment.horizontal = horizontal[Number(style.ht)];
    if (vertical[Number(style.vt)]) alignment.vertical = vertical[Number(style.vt)];
    if (style.tb === 3) alignment.wrapText = true;
    if (style.stf === 1) alignment.shrinkToFit = true;
    if (style.tr?.v === 1) alignment.textRotation = 'vertical';
    else if (style.tr?.a !== undefined) alignment.textRotation = Number(style.tr.a);
    if (style.pd?.l !== undefined) alignment.indent = Math.max(0, Math.round(Number(style.pd.l) / 12));
    if (Object.keys(alignment).length > 0) out.alignment = alignment;
  }
  if (style.n?.pattern) out.numFmt = style.n.pattern;
  return out;
}

function excelColumnRef(index: number): string {
  return colIndexToLetters(index);
}

function excelRangeRef(range: any): string {
  return `${excelColumnRef(Number(range.startColumn))}${Number(range.startRow) + 1}:${excelColumnRef(Number(range.endColumn))}${Number(range.endRow) + 1}`;
}

/**
 * Converts Univer rich-text `cell.p` into a clean ExcelJS cell value:
 *  - Plain string (NOT `{ text: ... }` JSON object) when no textRuns & no hyperlink
 *  - `{ text, hyperlink }` when a hyperlink is present
 *  - `{ richText: [...] }` preserving ALL unstyled gaps between textRuns!
 */
function richCellValue(cell: SheetCellData): any | undefined {
  const doc = cell.p as any;
  const body = doc?.body;
  const stream = typeof body?.dataStream === 'string' ? body.dataStream : '';
  const plain = stream.replace(/\r\n?$/, '').replace(/\r/g, '\n');
  if (!plain) return undefined;

  const textRuns = Array.isArray(body?.textRuns)
    ? [...body.textRuns].sort((a, b) => Number(a?.st ?? 0) - Number(b?.st ?? 0))
    : [];
  const ranges = Array.isArray(body?.customRanges) ? body.customRanges : [];
  const hyperlink = ranges.find((range: any) => range?.properties?.url)?.properties?.url as
    | string
    | undefined;

  if (textRuns.length === 0) {
    return hyperlink ? { text: plain, hyperlink } : plain;
  }

  const richText: Array<Record<string, any>> = [];
  let cursor = 0;
  for (const run of textRuns) {
    const start = Math.max(cursor, Math.min(plain.length, Number(run.st ?? 0)));
    const end = Math.max(start, Math.min(plain.length, Number(run.ed ?? start)));
    if (start > cursor) {
      richText.push({ text: plain.slice(cursor, start) });
    }
    if (end > start) {
      const ts = run.ts ?? {};
      const font = univerStyleToExcel(ts).font ?? {};
      richText.push({
        text: plain.slice(start, end),
        ...(Object.keys(font).length > 0 ? { font } : {}),
      });
      cursor = end;
    }
  }
  if (cursor < plain.length) {
    richText.push({ text: plain.slice(cursor) });
  }
  if (richText.length === 0) return hyperlink ? { text: plain, hyperlink } : plain;
  if (hyperlink && richText.length === 1 && !richText[0].font) {
    return { text: plain, hyperlink };
  }
  return { richText };
}

function coerceExportCellScalar(cell: SheetCellData): string | number | boolean | null {
  if (cell.t === 3) {
    return cell.v === true || cell.v === 1 || cell.v === 'TRUE' || cell.v === 'true';
  }
  if (typeof cell.v === 'boolean' || typeof cell.v === 'number' || typeof cell.v === 'string') {
    return cell.v;
  }
  return null;
}

function applyConditionalFormattingResource(ws: any, resource: any): void {
  if (!resource || typeof ws.addConditionalFormatting !== 'function') return;
  for (const item of Array.isArray(resource) ? resource : []) {
    const ranges = Array.isArray(item?.ranges) ? item.ranges : [];
    const ref = ranges.map(excelRangeRef).join(' ');
    const rule = item?.rule;
    if (!ref || !rule) continue;
    const style = univerStyleToExcel(rule.style);
    let mapped: any;
    if (rule.type === 'colorScale') {
      const cfg = Array.isArray(rule.config) ? rule.config : [];
      if (cfg.length >= 2) {
        mapped = {
          type: 'colorScale',
          cfvo: cfg.map((entry: any) => ({
            type: entry.value?.type ?? 'num',
            ...(entry.value?.value !== undefined ? { value: entry.value.value } : {}),
          })),
          color: cfg.map((entry: any) => toExcelColor(entry.color) ?? { argb: 'FFFFFFFF' }),
        };
      }
    } else if (rule.type === 'dataBar') {
      const minCfg = rule.config?.min;
      const maxCfg = rule.config?.max;
      const toCfvo = (v: any, fallbackType: 'min' | 'max') => {
        if (!v || !v.type) return { type: fallbackType };
        const t = v.type === 'min' || v.type === 'max' || v.type === 'num' || v.type === 'percent' || v.type === 'percentile' || v.type === 'formula'
          ? v.type
          : fallbackType;
        return t === 'min' || t === 'max'
          ? { type: t }
          : { type: t, ...(v.value !== undefined ? { value: v.value } : {}) };
      };
      mapped = {
        type: 'dataBar',
        showValue: rule.isShowValue !== false,
        gradient: rule.config?.isGradient !== false,
        cfvo: [toCfvo(minCfg, 'min'), toCfvo(maxCfg, 'max')],
        ...(toExcelColor(rule.config?.positiveColor) ? { color: toExcelColor(rule.config?.positiveColor) } : {}),
      };
    } else if (rule.type === 'highlightCell') {
      const sub = rule.subType;
      if (sub === 'number') mapped = { type: 'cellIs', operator: rule.operator, formulae: Array.isArray(rule.value) ? rule.value : [rule.value] };
      else if (sub === 'formula') mapped = { type: 'expression', formulae: [String(rule.value ?? '')] };
      else if (sub === 'text') mapped = { type: 'containsText', operator: rule.operator === 'notContainsText' ? 'notContains' : 'containsText', text: String(rule.value ?? '') };
    }
    if (!mapped) continue;
    if (Object.keys(style).length > 0) mapped.style = style;
    ws.addConditionalFormatting({ ref, rules: [{ priority: Number(item.priority ?? 1), stopIfTrue: Boolean(item.stopIfTrue), ...mapped }] });
  }
}

async function fetchImageAsBase64ForExcel(
  source: string,
): Promise<{ base64: string; extension: 'png' | 'jpeg' | 'gif' } | null> {
  if (!source) return null;
  try {
    if (source.startsWith('data:')) {
      const m = source.match(/^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i);
      if (!m) return null;
      const ext = m[1].toLowerCase() === 'jpg' ? 'jpeg' : (m[1].toLowerCase() as 'png' | 'jpeg' | 'gif');
      return { base64: m[2], extension: ext };
    }
    const res = await fetch(source);
    if (!res.ok) return null;
    const ct = (res.headers.get('content-type') || 'image/png').toLowerCase();
    const ext: 'png' | 'jpeg' | 'gif' = ct.includes('jpeg') || ct.includes('jpg') ? 'jpeg' : ct.includes('gif') ? 'gif' : 'png';
    const bytes = new Uint8Array(await res.arrayBuffer());
    let bin = '';
    const chunk = 8192;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return { base64: btoa(bin), extension: ext };
  } catch {
    return null;
  }
}

function isTypingOutsideSheet(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  if (target.closest('.univer-canvas-host')) {
    // Allow Univer's inline cell formula editor to use native browser undo while editing a cell
    return target.tagName === 'TEXTAREA' || target.tagName === 'INPUT' || target.isContentEditable;
  }
  return target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable;
}

/**
 * High-performance Univer OSS (Apache-2.0) Canvas Spreadsheet:
 *  - Offloads formula & filter computation to a dedicated Web Worker with crash recovery
 *  - Captures complete cell values, formulas, styles, merges, row/col dimensions, freeze & sheets
 *  - Never wipes cell values/formulas when applying formatting (reads post-mutation getCellRaw)
 *  - Routes Ctrl+Z / Ctrl+Y cleanly to Y.UndoManager for safe multi-user undo
 *  - Full-fidelity lazy ExcelJS exporter preserving cached formula results, rich text, booleans & images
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
  onOpenSmartTransform,
  onAskAiWithPrompt,
  onSelectionChange,
  onNotify,
}: UniverSheetPaneProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const univerApiRef = useRef<any>(null);
  const flushOutboundRef = useRef<(() => void) | null>(null);
  const sheetFileInputRef = useRef<HTMLInputElement | null>(null);
  const unitIdRef = useRef<string>('wb_1');
  const canEditRef = useRef(canEdit);
  const docTitleRef = useRef(docTitle);
  const mountedFloatDomsRef = useRef<
    Map<string, { sheetId: string; anchorSig: string; dispose: () => void }>
  >(new Map());
  const chartBridgeRef = useRef<SheetChartHostBridge | null>(null);
  if (!chartBridgeRef.current) {
    chartBridgeRef.current = new SheetChartHostBridge({
      wb: new UniverYjsModel(ydoc).toWorkbookSnapshot(),
      canEdit,
      version: 0,
      onUpdateChart: () => {},
      onEditChart: () => {},
      onDeleteChart: () => {},
    });
  }
  const [ready, setReady] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [importingSheet, setImportingSheet] = useState(false);
  const [workerError, setWorkerError] = useState<string | null>(null);
  const [mountNonce, setMountNonce] = useState(0);
  const [peerCursors, setPeerCursors] = useState<PeerCellCursor[]>([]);
  const [activeSheetId, setActiveSheetId] = useState<string>(() => {
    try {
      const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      return snap.activeSheetId || snap.sheetOrder[0] || 'sheet_01';
    } catch {
      return 'sheet_01';
    }
  });
  const [selectionRangeA1, setSelectionRangeA1] = useState<string>('A1');
  const [wbSnapVersion, setWbSnapVersion] = useState(0);
  const [chartsVisible, setChartsVisible] = useState(true);
  const [chartModalOpen, setChartModalOpen] = useState(false);
  const [editingChart, setEditingChart] = useState<SheetChartConfig | null>(null);
  const [formulaErrors, setFormulaErrors] = useState<
    Array<{ sheetId: string; sheetName: string; ref: string; value: string; formula?: string }>
  >([]);
  const [bootUnlocked, setBootUnlocked] = useState(
    () => dataReady || ydoc.getMap(YDOC_ROOTS.WORKBOOK).has('sheets'),
  );

  canEditRef.current = canEdit;
  docTitleRef.current = docTitle;

  useEffect(() => {
    if (bootUnlocked) return;
    if (dataReady || ydoc.getMap(YDOC_ROOTS.WORKBOOK).has('sheets')) {
      setBootUnlocked(true);
    }
  }, [dataReady, ydoc, bootUnlocked]);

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
    const container = containerRef.current;
    if (!container) return;

    let disposed = false;
    setWorkerError(null);
    const model = new UniverYjsModel(ydoc);
    const workbookRoot = ydoc.getMap(YDOC_ROOTS.WORKBOOK);
    const undoManager = new Y.UndoManager(workbookRoot, {
      trackedOrigins: new Set(['local-univer', 'local-smart-transform', 'local-univer-programmatic']),
      captureTimeout: 400,
    });
    undoManagerRef.current = undoManager;

    const appliedCells = new Map<string, string>();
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
      const order = (workbookRoot.get('sheetOrder') as Y.Array<string> | undefined)?.toArray() ?? [];
      for (const sid of order) rebuildSheetAxisCache(sid);
    };
    rebuildAllAxisCaches();

    // 1. Spawn dedicated Formula Engine Web Worker with error listeners
    let formulaWorker: Worker | undefined;
    try {
      formulaWorker = new Worker(
        new URL('../workers/univer.worker.ts', import.meta.url),
        { type: 'module' },
      );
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
    } catch (err) {
      console.warn('[univer] Web Worker init fallback to main thread:', err);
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

    let initialActiveSheetId: string | undefined;
    const buildInitialWorkbookData = () => {
      const snap = model.toWorkbookSnapshot();
      const targetUnitId = snap.id || 'wb_1';
      initialActiveSheetId = snap.activeSheetId;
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
        for (const [rStr, cols] of Object.entries(s.cellData)) {
          for (const [cStr, cell] of Object.entries(cols)) {
            appliedCells.set(`${sid}:${rStr}:${cStr}`, cellSignature(cell));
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
      model.toWorkbookSnapshot().sheetOrder[0] ??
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
    setWbSnapVersion((v) => v + 1);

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
      if (!disposed) {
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
        const styleDef = wbCore?.getStyles?.()?.get?.(liveCell.s);
        if (styleDef && typeof styleDef === 'object') {
          pendingStyles.set(liveCell.s, JSON.parse(JSON.stringify(styleDef)));
        }
      } else if (liveCell.s && typeof liveCell.s === 'object' && Object.keys(liveCell.s).length > 0) {
        const plainStyle = JSON.parse(JSON.stringify(liveCell.s)) as Record<string, unknown>;
        const sid = hashStyleKey(plainStyle);
        cleaned.s = sid;
        pendingStyles.set(sid, plainStyle);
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

    const queueRangeSnapshotFromLive = (sheetId: string, range: MergeRegion) => {
      const rawWs = getCoreWorksheet(sheetId);
      const wbCore = getCoreWorkbook();
      if (!rawWs) return;
      let sheetQueue = pendingCellQueue.get(sheetId);
      if (!sheetQueue) {
        sheetQueue = new Map();
        pendingCellQueue.set(sheetId, sheetQueue);
      }
      const sr = Math.max(0, Math.min(range.startRow, range.endRow));
      const er = Math.min(sr + 500, Math.max(range.startRow, range.endRow));
      const sc = Math.max(0, Math.min(range.startColumn, range.endColumn));
      const ec = Math.min(sc + 100, Math.max(range.startColumn, range.endColumn));
      for (let r = sr; r <= er; r++) {
        for (let c = sc; c <= ec; c++) {
          const cellKey = `${sheetId}:${r}:${c}`;
          const canonical = extractCanonicalCell(rawWs, wbCore, r, c, null);
          const sig = cellSignature(canonical);
          if (appliedCells.get(cellKey) !== sig) {
            if (!canonical) appliedCells.delete(cellKey);
            else appliedCells.set(cellKey, sig);
            sheetQueue.set(`${r}:${c}`, { row: r, col: c, cell: canonical });
          }
        }
      }
      if (sheetQueue.size > 0 || pendingStyles.size > 0) {
        scheduleOutboundFlush();
      }
    };

    const FORMULA_ERR_RE = /^#(REF!|NAME\?|VALUE!|DIV\/0!|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i;
    let formulaScanTimer: ReturnType<typeof setTimeout> | null = null;

    const scanLiveFormulaErrors = () => {
      if (disposed) return;
      try {
        const snap = model.toWorkbookSnapshot();
        const found: Array<{ sheetId: string; sheetName: string; ref: string; value: string; formula?: string }> = [];
        for (const sid of snap.sheetOrder) {
          const sh = snap.sheets[sid];
          if (!sh) continue;
          const liveWs = getCoreWorksheet(sid);
          for (const [rKey, cols] of Object.entries(sh.cellData)) {
            const r = Number(rKey);
            for (const [cKey, cell] of Object.entries(cols)) {
              const c = Number(cKey);
              const liveVal = liveWs?.getCell?.(r, c)?.v ?? cell.v;
              if (typeof liveVal === 'string' && FORMULA_ERR_RE.test(liveVal.trim())) {
                found.push({
                  sheetId: sid,
                  sheetName: sh.name,
                  ref: formatA1Cell(r, c),
                  value: liveVal.trim(),
                  ...(cell.f ? { formula: cell.f } : {}),
                });
                if (found.length >= 40) break;
              }
            }
            if (found.length >= 40) break;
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
        setWbSnapVersion((v) => v + 1);
        scanLiveFormulaErrors();
      }, 220);
    };

    // Initial scan once formula engine warms up
    scheduleFormulaRefreshAndScan();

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
            if (onSelectionChange) {
              const snap = model.toWorkbookSnapshot();
              const sheetName = snap.sheets[nextSid]?.name ?? nextSid;
              onSelectionChange({ sheetId: nextSid, sheetName, rangeA1: 'A1' });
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

        // Persist user's native Excel canvas drag / resize / Delete-key of embedded charts back to Y.Doc!
        if (
          (cmdId === 'sheet.command.set-sheet-image' ||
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
            if (rawDrawings.length > 0) {
              const allCharts = model.listCharts();
              for (const d of rawDrawings) {
                const did = d?.drawingId;
                if (!did) continue;
                const existing = allCharts.find((c) => c.id === did);
                if (!existing) continue;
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
            }
          } catch {
            // ignore non-chart drawing updates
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
            const allCharts = model.listCharts();
            let removedAny = false;
            for (const d of rawDrawings) {
              const did = d?.drawingId;
              if (did && allCharts.some((c) => c.id === did)) {
                mountedFloatDomsRef.current.delete(did);
                model.deleteChart(did, 'local-smart-transform');
                removedAny = true;
              }
            }
            if (removedAny) setWbSnapVersion((v) => v + 1);
          } catch {
            // ignore
          }
          return;
        }

        if (cmdId === 'sheet.operation.set-selections') {
          const sel = command?.params?.selections?.[0]?.range;
          if (sel && typeof sel.startRow === 'number' && typeof sel.startColumn === 'number') {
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
              const snap = model.toWorkbookSnapshot();
              const sheetName = snap.sheets[sheetId]?.name ?? sheetId;
              onSelectionChange({ sheetId, sheetName, rangeA1 });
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

        const sheetId: string = params.subUnitId ?? 'sheet_01';

        if (cmdId === 'sheet.mutation.set-range-values' && params.cellValue) {
          if (!model.hasSheet(sheetId)) return;
          const rawWs = getCoreWorksheet(sheetId);
          const wbCore = getCoreWorkbook();
          let sheetQueue = pendingCellQueue.get(sheetId);
          if (!sheetQueue) {
            sheetQueue = new Map();
            pendingCellQueue.set(sheetId, sheetQueue);
          }

          const cellValue = params.cellValue as Record<string, Record<string, any>>;
          for (const rKey in cellValue) {
            const cols = cellValue[rKey];
            const row = Number(rKey);
            if (!cols || Number.isNaN(row)) continue;

            for (const cKey in cols) {
              const rawCell = cols[cKey];
              const col = Number(cKey);
              if (Number.isNaN(col)) continue;

              const cellKey = `${sheetId}:${row}:${col}`;
              // CRITICAL P0 FIX: Always read post-mutation authoritative cell from Univer
              // so partial style mutations ({ s: { bl: 1 } }) NEVER wipe existing values/formulas!
              const canonical = extractCanonicalCell(rawWs, wbCore, row, col, rawCell);
              if (!canonical) {
                if (appliedCells.has(cellKey)) {
                  appliedCells.delete(cellKey);
                  sheetQueue.set(`${row}:${col}`, { row, col, cell: null });
                }
              } else {
                const sig = cellSignature(canonical);
                if (appliedCells.get(cellKey) !== sig) {
                  appliedCells.set(cellKey, sig);
                  sheetQueue.set(`${row}:${col}`, { row, col, cell: canonical });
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
          appliedCells.clear();
        } else if (
          (cmdId === 'sheet.mutation.remove-rows' || cmdId === 'sheet.mutation.remove-row') &&
          params.range
        ) {
          flushOutboundQueue();
          const count = params.range.endRow - params.range.startRow + 1;
          model.deleteRows(sheetId, params.range.startRow, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.clear();
        } else if (cmdId === 'sheet.mutation.insert-col' && params.range) {
          flushOutboundQueue();
          const count = params.range.endColumn - params.range.startColumn + 1;
          model.insertColumns(sheetId, params.range.startColumn, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.clear();
        } else if (
          (cmdId === 'sheet.mutation.remove-col' || cmdId === 'sheet.mutation.remove-cols') &&
          params.range
        ) {
          flushOutboundQueue();
          const count = params.range.endColumn - params.range.startColumn + 1;
          model.deleteColumns(sheetId, params.range.startColumn, count, 'local-univer');
          rebuildSheetAxisCache(sheetId);
          appliedCells.clear();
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
          const ranges: MergeRegion[] = Array.isArray(params.ranges)
            ? params.ranges
            : params.range
              ? [params.range]
              : [];
          const updates: Array<{ col: number; data: SheetColumnData }> = [];
          for (const r of ranges) {
            for (let c = r.startColumn; c <= r.endColumn; c++) {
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
          const ranges: MergeRegion[] = Array.isArray(params.ranges)
            ? params.ranges
            : params.range
              ? [params.range]
              : [];
          const updates: Array<{ row: number; data: SheetRowData }> = [];
          for (const r of ranges) {
            for (let rowIdx = r.startRow; rowIdx <= r.endRow; rowIdx++) {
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
        } else if (cmdId === 'sheet.mutation.move-range') {
          if (params.fromRange) queueRangeSnapshotFromLive(params.fromSubUnitId ?? sheetId, params.fromRange);
          if (params.toRange) queueRangeSnapshotFromLive(params.toSubUnitId ?? sheetId, params.toRange);
        } else if (cmdId === 'sheet.mutation.reorder-range' && params.range) {
          queueRangeSnapshotFromLive(sheetId, params.range);
        }
      },
    );

    // 3. True O(Δ) Incremental Remote Replay inside requestAnimationFrame
    let rafId: number | null = null;
    const pendingRemoteKeys = new Map<string, Set<string>>();
    let needsFullStructuralSync = false;
    let pendingLocalAiTrigger = false;
    const appliedFilterSignatures = new Map<string, string>();
    const appliedCfSignatures = new Map<string, string>();
    const appliedNoteSignatures = new Map<string, string>();

    const syncStylesIntoUniver = (styles?: Record<string, Record<string, unknown>>) => {
      if (!styles) return;
      const wbCore = getCoreWorkbook();
      const stylesInst = wbCore?.getStyles?.() as
        | {
            get?: (id: string) => unknown;
            addCustomStyle?: (id: string, data: Record<string, unknown>) => void;
          }
        | undefined;
      if (!stylesInst) return;
      for (const [sid, def] of Object.entries(styles)) {
        if (!def || typeof def !== 'object') continue;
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

    const applyRemoteDeltaToUniver = async () => {
      rafId = null;
      if (disposed) return;

      const doFullSync = needsFullStructuralSync;
      needsFullStructuralSync = false;
      const wasLocalAi = pendingLocalAiTrigger;
      pendingLocalAiTrigger = false;
      const batchKeys = new Map<string, string[]>();
      pendingRemoteKeys.forEach((set, sid) => {
        if (set.size > 0) batchKeys.set(sid, Array.from(set));
      });
      pendingRemoteKeys.clear();

      isRemoteSyncing = true;
      let wroteAnyFormula = false;
      try {
        const snapForStyles = workbookRoot.get('styles');
        if (snapForStyles && typeof snapForStyles === 'object') {
          syncStylesIntoUniver(
            snapForStyles instanceof Y.AbstractType
              ? (snapForStyles.toJSON() as Record<string, Record<string, unknown>>)
              : (snapForStyles as Record<string, Record<string, unknown>>),
          );
        }

        if (!doFullSync && batchKeys.size > 0) {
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
              const appKey = `${sid}:${r}:${c}`;
              const sig = cellSignature(cell);
              if (appliedCells.get(appKey) !== sig) {
                if (!cell) {
                  appliedCells.delete(appKey);
                  if (!deltaMatrix[r]) deltaMatrix[r] = {};
                  deltaMatrix[r][c] = null;
                } else {
                  appliedCells.set(appKey, sig);
                  if (!deltaMatrix[r]) deltaMatrix[r] = {};
                  deltaMatrix[r][c] = formatCellForUniverMutation(cell);
                  if (cell.f) wroteAnyFormula = true;
                }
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
          if (wroteAnyFormula && !disposed) {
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
            setWbSnapVersion((v) => v + 1);
            scheduleFormulaRefreshAndScan();
          }
          return;
        }

        // Structural fallback (row/col insert/delete, merges, styles, sheet list, charts, resources, or Undo/Redo)
        rebuildAllAxisCaches();
        const snap = model.toWorkbookSnapshot();
        syncStylesIntoUniver(snap.styles);

        const activeWb = univerAPI.getActiveWorkbook?.();
        const prevActiveSid: string | undefined = activeWb?.getActiveSheet?.()?.getSheetId?.();
        const remoteSheetSet = new Set(snap.sheetOrder);
        const newlyInsertedSids: string[] = [];

        // Parse sheet-scoped plugin resources for live replay (AutoFilter / CF / Notes)
        const resourceMap = new Map<string, Record<string, any>>();
        for (const res of snap.resources ?? []) {
          try {
            const parsed = JSON.parse(res.data);
            if (parsed && typeof parsed === 'object') resourceMap.set(res.name, parsed);
          } catch {
            // ignore malformed plugin payload
          }
        }
        const filterRes = resourceMap.get('SHEET_FILTER_PLUGIN') ?? {};
        const cfRes = resourceMap.get('SHEET_CONDITIONAL_FORMATTING_PLUGIN') ?? {};
        const noteRes = resourceMap.get('SHEET_NOTE_PLUGIN') ?? {};

        // 1. Insert any newly added sheets via FWorkbook.insertSheet (runs mergeWorksheetSnapshotWithDefault + SheetBar refresh!)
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
          if (rawWs && sheetView.freeze !== undefined) {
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

          // 4. Sync column widths and row heights
          if (sheetView.columnData) {
            const colWidthMap: Record<number, number> = {};
            const colRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            for (const [cStr, cMeta] of Object.entries(sheetView.columnData)) {
              const cIdx = Number(cStr);
              if (Number.isInteger(cIdx) && typeof cMeta?.w === 'number' && cMeta.w > 0) {
                colWidthMap[cIdx] = cMeta.w;
                colRanges.push({ startRow: 0, endRow: 0, startColumn: cIdx, endColumn: cIdx });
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
          }
          if (sheetView.rowData) {
            const rowHeightMap: Record<number, number> = {};
            const rowRanges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = [];
            for (const [rStr, rMeta] of Object.entries(sheetView.rowData)) {
              const rIdx = Number(rStr);
              if (Number.isInteger(rIdx) && typeof rMeta?.h === 'number' && rMeta.h > 0) {
                rowHeightMap[rIdx] = rMeta.h;
                rowRanges.push({ startRow: rIdx, endRow: rIdx, startColumn: 0, endColumn: 0 });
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
          }

          // 5. Sync cell values, formulas & styles
          const deltaMatrix: Record<number, Record<number, any>> = {};
          let changeCount = 0;
          const nextSeenKeys = new Set<string>();

          for (const rKey in sheetView.cellData) {
            const r = Number(rKey);
            const cols = sheetView.cellData[r];
            for (const cKey in cols) {
              const c = Number(cKey);
              const cell = cols[c];
              const key = `${sid}:${r}:${c}`;
              nextSeenKeys.add(key);

              const sig = cellSignature(cell);
              if (appliedCells.get(key) !== sig) {
                appliedCells.set(key, sig);
                if (!deltaMatrix[r]) deltaMatrix[r] = {};
                deltaMatrix[r][c] = formatCellForUniverMutation(cell);
                if (cell.f) wroteAnyFormula = true;
                changeCount++;
              }
            }
          }

          const prefix = `${sid}:`;
          for (const key of Array.from(appliedCells.keys())) {
            if (key.startsWith(prefix) && !nextSeenKeys.has(key)) {
              appliedCells.delete(key);
              const [, rStr, cStr] = key.split(':');
              const r = Number(rStr);
              const c = Number(cStr);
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

          // 5b. Live replay AutoFilter, Conditional Formatting & Cell Notes via Univer Facade
          const fSheet = activeWb?.getSheetBySheetId?.(sid);
          if (fSheet) {
            const nextFilterSig = JSON.stringify(filterRes[sid]?.ref ?? null);
            if (appliedFilterSignatures.get(sid) !== nextFilterSig) {
              appliedFilterSignatures.set(sid, nextFilterSig);
              try {
                const existingFilter = fSheet.getFilter?.();
                if (existingFilter) existingFilter.remove?.();
                const ref = filterRes[sid]?.ref;
                if (ref && typeof fSheet.getRange === 'function') {
                  const rCount = Math.max(1, Number(ref.endRow) - Number(ref.startRow) + 1);
                  const cCount = Math.max(1, Number(ref.endColumn) - Number(ref.startColumn) + 1);
                  fSheet.getRange(Number(ref.startRow), Number(ref.startColumn), rCount, cCount)?.createFilter?.();
                }
              } catch {
                // ignore filter replay race
              }
            }

            const nextCfSig = JSON.stringify(cfRes[sid] ?? []);
            if (appliedCfSignatures.get(sid) !== nextCfSig && Array.isArray(cfRes[sid]) && cfRes[sid].length > 0) {
              appliedCfSignatures.set(sid, nextCfSig);
              try {
                fSheet.clearConditionalFormatRules?.();
                for (const item of cfRes[sid]) {
                  const ranges = Array.isArray(item?.ranges) ? item.ranges : [];
                  const rule = item?.rule;
                  if (!rule || ranges.length === 0 || typeof fSheet.newConditionalFormattingRule !== 'function') continue;
                  const builder = fSheet.newConditionalFormattingRule() as any;
                  const gridRanges = ranges.map((rg: any) =>
                    fSheet.getRange(
                      Number(rg.startRow),
                      Number(rg.startColumn),
                      Math.max(1, Number(rg.endRow) - Number(rg.startRow) + 1),
                      Math.max(1, Number(rg.endColumn) - Number(rg.startColumn) + 1),
                    )?.getRange?.(),
                  ).filter(Boolean);
                  if (gridRanges.length === 0) continue;
                  builder.setRanges?.(gridRanges);
                  if (rule.type === 'dataBar') {
                    builder.setDataBar?.({
                      min: rule.config?.min ?? { type: 'min' },
                      max: rule.config?.max ?? { type: 'max' },
                      isGradient: true,
                      positiveColor: rule.config?.positiveColor ?? '#3B82F6',
                      nativeColor: rule.config?.nativeColor ?? '#EF4444',
                    });
                  } else if (rule.type === 'colorScale' && Array.isArray(rule.config)) {
                    builder.setColorScale?.(rule.config);
                  } else if (rule.type === 'highlightCell') {
                    if (rule.subType === 'text') {
                      builder.whenTextContains?.(String(rule.value ?? ''));
                    } else if (rule.operator === 'greaterThan') {
                      builder.whenNumberGreaterThan?.(Number(rule.value ?? 0));
                    } else if (rule.operator === 'lessThan') {
                      builder.whenNumberLessThan?.(Number(rule.value ?? 0));
                    } else if (rule.operator === 'between' && Array.isArray(rule.value)) {
                      builder.whenNumberBetween?.(Number(rule.value[0] ?? 0), Number(rule.value[1] ?? 100));
                    } else {
                      builder.whenNumberEqualTo?.(Number(rule.value ?? 0));
                    }
                    if (rule.style?.bg?.rgb) builder.setBackground?.(rule.style.bg.rgb);
                    if (rule.style?.cl?.rgb) builder.setFontColor?.(rule.style.cl.rgb);
                    if (rule.style?.bl) builder.setBold?.(true);
                  }
                  const built = builder.build?.();
                  if (built) fSheet.addConditionalFormattingRule?.(built);
                }
              } catch {
                // ignore CF replay race
              }
            }

            const nextNoteSig = JSON.stringify(noteRes[sid] ?? {});
            if (appliedNoteSignatures.get(sid) !== nextNoteSig && noteRes[sid] && typeof noteRes[sid] === 'object') {
              appliedNoteSignatures.set(sid, nextNoteSig);
              try {
                for (const [rKey, cols] of Object.entries(noteRes[sid])) {
                  for (const [cKey, nObj] of Object.entries(cols as Record<string, any>)) {
                    if (typeof nObj?.note === 'string' && nObj.note) {
                      fSheet.getRange?.(Number(rKey), Number(cKey), 1, 1)?.createOrUpdateNote?.({
                        note: nObj.note,
                        width: nObj.width ?? 220,
                        height: nObj.height ?? 96,
                        show: false,
                      });
                    }
                  }
                }
              } catch {
                // ignore note replay race
              }
            }
          }
        }

        // 6. Remove deleted sheets from local Univer instance
        if (activeWb && typeof activeWb.getSheets === 'function' && snap.sheetOrder.length > 0) {
          const localSheets = activeWb.getSheets() as Array<{ getSheetId?: () => string }>;
          for (const ls of localSheets) {
            const lsid = ls.getSheetId?.();
            if (lsid && !remoteSheetSet.has(lsid)) {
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

        // 7. Activate newly AI-created sheet immediately so user sees the new tab & data without switching files!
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

        // 8. Force immediate formula recalculation when AI/remote inserted sheets or wrote formulas
        if ((wroteAnyFormula || newlyInsertedSids.length > 0) && !disposed) {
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
          setWbSnapVersion((v) => v + 1);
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
        } else {
          needsFullStructuralSync = true;
        }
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
      const snap = model.toWorkbookSnapshot();
      const evaluatedCells: Array<{ sheetId: string; row: number; col: number; v: string | number | boolean }> = [];
      const errs: Array<{ sheetName: string; ref: string; value: string; formula?: string }> = [];
      for (const sid of snap.sheetOrder) {
        const sh = snap.sheets[sid];
        if (!sh) continue;
        const liveWs = getCoreWorksheet(sid);
        if (!liveWs) continue;
        for (const [rKey, cols] of Object.entries(sh.cellData)) {
          const r = Number(rKey);
          for (const [cKey, cell] of Object.entries(cols)) {
            if (!cell.f) continue;
            const c = Number(cKey);
            const liveVal = liveWs.getCell?.(r, c)?.v;
            if (typeof liveVal === 'number' || typeof liveVal === 'string' || typeof liveVal === 'boolean') {
              evaluatedCells.push({ sheetId: sid, row: r, col: c, v: liveVal });
              if (typeof liveVal === 'string' && FORMULA_ERR_RE.test(liveVal.trim())) {
                errs.push({ sheetName: sh.name, ref: formatA1Cell(r, c), value: liveVal.trim(), formula: cell.f });
              }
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
      cmdDisposable?.dispose?.();
      undoManager.destroy();
      const workerToStop = formulaWorker;
      const univerToDispose = univer;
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
          } catch {}
        }, 120);
      }
      setReady(false);
    };
  }, [ydoc, bootUnlocked, mountNonce]);

  const liveWbSnapshot = useMemo(
    () => new UniverYjsModel(ydoc).toWorkbookSnapshot(),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [ydoc, wbSnapVersion],
  );

  const liveCellReader = useCallback<LiveCellReader>((sheetId, row, col) => {
    const rawWs = univerApiRef.current?.getActiveWorkbook?.()?.getSheetBySheetId?.(sheetId)?.getSheet?.();
    return rawWs?.getCell?.(row, col)?.v;
  }, []);

  const effectiveActiveSheetId =
    liveWbSnapshot.sheets[activeSheetId] ? activeSheetId : liveWbSnapshot.sheetOrder[0] ?? 'sheet_01';

  const activeSheetCharts = useMemo(
    () => (liveWbSnapshot.charts ?? []).filter((ch) => ch.sheetId === effectiveActiveSheetId),
    [liveWbSnapshot, effectiveActiveSheetId],
  );

  const handleSaveChart = useCallback(
    (chartDraft: Omit<SheetChartConfig, 'id'> & { id?: string }) => {
      if (!canEdit) return;
      flushOutboundRef.current?.();
      const model = new UniverYjsModel(ydoc);
      const saved = model.upsertChart(chartDraft, 'local-smart-transform');
      setChartsVisible(true);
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
    liveWbSnapshot,
    liveCellReader,
    canEdit,
    wbSnapVersion,
    handleSaveChart,
    handleOpenEditChart,
    handleDeleteChart,
  ]);

  // Mount / sync charts NATIVELY inside Univer's worksheet canvas grid (scrolls, zooms, clips under frozen headers 1:1!)
  useEffect(() => {
    if (!ready) return;
    const apiInst = univerApiRef.current;
    if (!apiInst) return;

    const raf = requestAnimationFrame(() => {
      const mounted = mountedFloatDomsRef.current;
      const wbApi = apiInst.getActiveWorkbook?.();
      const fSheet = wbApi?.getSheetBySheetId?.(effectiveActiveSheetId);

      if (!chartsVisible || !fSheet || activeSheetCharts.length === 0) {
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

      const activeSheetSnap = liveWbSnapshot.sheets[effectiveActiveSheetId];
      const desiredMap = new Map<
        string,
        { chart: SheetChartConfig; anchorRow: number; anchorCol: number; colSpan: number; rowSpan: number; anchorSig: string }
      >();
      const placedSoFar: SheetChartConfig[] = [];

      for (const ch of activeSheetCharts) {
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

      // Mount newly added or re-anchored charts directly via addFloatDomToPosition (InsertSheetDrawingCommand)
      // so charts get FULL native Univer drag-to-move, 8-handle resize, blue selection frame, 1:1 scroll & zoom!
      for (const [id, item] of desiredMap.entries()) {
        if (mounted.has(id)) continue;
        try {
          const rawSheet = fSheet.getSheet?.();
          const maxRows = typeof rawSheet?.getRowCount === 'function' ? rawSheet.getRowCount() : 120;
          const maxCols = typeof rawSheet?.getColumnCount === 'function' ? rawSheet.getColumnCount() : 26;
          const safeRow = Math.min(Math.max(0, item.anchorRow), Math.max(0, maxRows - item.rowSpan - 1));
          const safeCol = Math.min(Math.max(0, item.anchorCol), Math.max(0, maxCols - item.colSpan - 1));

          // Compute exact sheet-space pixel rect from cell grid coordinates (+ exact sub-cell offset & resized dimensions)!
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
  }, [ready, effectiveActiveSheetId, activeSheetCharts, chartsVisible, canEdit, liveWbSnapshot]);

  const handleAutoFitActiveSheet = () => {
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sh = snap.sheets[effectiveActiveSheetId];
    if (!sh) return;
    const fit = computeSheetAutoFit(sh, snap.styles, { columns: true, rows: true });
    ydoc.transact(() => {
      if (fit.colUpdates.length > 0) model.setColumnData(sh.id, fit.colUpdates, 'local-smart-transform');
      if (fit.rowUpdates.length > 0) model.setRowData(sh.id, fit.rowUpdates, 'local-smart-transform');
    }, 'local-smart-transform');
    onNotify?.(`已自适应优化「${sh.name}」列宽（${fit.colUpdates.length} 列）与行高（${fit.rowUpdates.length} 行）`, 'success');
  };

  const handleToggleFreezeHeader = () => {
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sh = snap.sheets[effectiveActiveSheetId];
    if (!sh) return;
    const currentlyFrozen = Boolean(sh.freeze && (sh.freeze.ySplit > 0 || sh.freeze.xSplit > 0));
    model.setFreeze(
      sh.id,
      currentlyFrozen ? null : { xSplit: 0, ySplit: 1, startRow: 1, startColumn: 0 },
      'local-smart-transform',
    );
    onNotify?.(currentlyFrozen ? `已取消「${sh.name}」冻结窗格` : `已冻结「${sh.name}」首行表头`, 'info');
  };

  const handleToggleAutoFilter = () => {
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sh = snap.sheets[effectiveActiveSheetId];
    if (!sh) return;
    const filterEntry = (snap.resources ?? []).find((r) => r.name === 'SHEET_FILTER_PLUGIN');
    let parsed: Record<string, any> = {};
    if (filterEntry) {
      try {
        parsed = JSON.parse(filterEntry.data);
      } catch {
        parsed = {};
      }
    }
    if (parsed[sh.id]?.ref) {
      model.upsertPluginResource(
        'SHEET_FILTER_PLUGIN',
        (cur) => {
          const next = { ...cur };
          delete next[sh.id];
          return next;
        },
        'local-smart-transform',
      );
      onNotify?.(`已关闭「${sh.name}」自动筛选`, 'info');
      return;
    }
    const rows = Object.keys(sh.cellData).map(Number).filter(Number.isFinite);
    if (rows.length === 0) {
      onNotify?.('当前工作表暂无数据，无法启用自动筛选', 'warning');
      return;
    }
    const startRow = Math.min(...rows);
    const endRow = Math.max(...rows);
    let maxCol = 0;
    for (const r of rows) {
      for (const c of Object.keys(sh.cellData[r] ?? {}).map(Number)) {
        if (Number.isFinite(c) && c > maxCol) maxCol = c;
      }
    }
    const ref = { startRow, endRow, startColumn: 0, endColumn: maxCol };
    model.upsertPluginResource(
      'SHEET_FILTER_PLUGIN',
      (cur) => ({ ...cur, [sh.id]: { ref, filterColumns: [], cachedFilteredOut: [] } }),
      'local-smart-transform',
    );
    onNotify?.(`已为「${sh.name}」数据区启用表头自动筛选`, 'success');
  };

  const handleInsertSampleRow = () => {
    if (!canEdit) return;
    flushOutboundRef.current?.();
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const targetSheetId = snap.sheets[effectiveActiveSheetId] ? effectiveActiveSheetId : snap.sheetOrder[0] ?? 'sheet_01';
    const sheet = snap.sheets[targetSheetId];
    const existingRows = sheet ? Object.keys(sheet.cellData).map(Number) : [];
    const nextRow = existingRows.length > 0 ? Math.max(...existingRows) + 1 : 0;
    model.setRangeCells(
      targetSheetId,
      [
        { row: nextRow, col: 0, cell: { v: `新增业务项 ${nextRow}` } },
        { row: nextRow, col: 1, cell: { v: 50000 } },
        { row: nextRow, col: 2, cell: { v: 65000 } },
        { row: nextRow, col: 3, cell: { f: `=SUM(B${nextRow + 1}:C${nextRow + 1})` } },
      ],
      'local-univer-programmatic',
    );
  };

  const handleReplaceSheetFile = async (file: File) => {
    if (!canEdit || !docId || !userId) return;
    setImportingSheet(true);
    try {
      const fileBase64 = await fileToBase64(file);
      const res = await api.replaceSheetFile(userId, docId, {
        fileName: file.name,
        fileBase64,
        title: stripExtension(file.name),
      });
      onSheetReplaced?.(`已高保真重新导入 Excel（${res.importSummary}），已升级至第 ${res.versionNo} 版`);
    } catch (err) {
      onNotify?.(`重新导入 Excel 失败：${(err as Error).message}`, 'error');
    } finally {
      setImportingSheet(false);
    }
  };

  const handleJumpToPeerCell = (cursor: PeerCellCursor) => {
    try {
      const apiInst = univerApiRef.current;
      if (!apiInst) return;
      const wb = apiInst.getActiveWorkbook?.();
      const targetSheet = wb?.getSheetBySheetId?.(cursor.sheetId) ?? wb?.getActiveSheet?.();
      if (targetSheet?.activate) targetSheet.activate();
      const range = targetSheet?.getRange?.(cursor.row, cursor.col, 1, 1);
      range?.activate?.();
    } catch {
      // ignore selection jump error
    }
  };

  const handleExportXlsx = async () => {
    setExporting(true);
    try {
      // Synchronously flush any pending 32ms outbound batch before reading snapshot
      flushOutboundRef.current?.();

      const ExcelJS = (await import('exceljs')).default;
      const model = new UniverYjsModel(ydoc);
      const snap = model.toWorkbookSnapshot();
      const liveWb = univerApiRef.current?.getActiveWorkbook?.();
      const wb = new ExcelJS.Workbook();
      if (snap.dateSystem === 'date1904') wb.properties.date1904 = true;
      const activeIndex = snap.activeSheetId ? snap.sheetOrder.indexOf(snap.activeSheetId) : 0;
      if (activeIndex >= 0) (wb as any).views = [{ activeTab: activeIndex }];

      const resources = new Map<string, any>();
      for (const resource of snap.resources ?? []) {
        try {
          resources.set(resource.name, JSON.parse(resource.data));
        } catch {
          // ignore malformed plugin payload
        }
      }
      const tableResources = resources.get('SHEET_TABLE_PLUGIN') ?? {};
      const filterResources = resources.get('SHEET_FILTER_PLUGIN') ?? {};
      const noteResources = resources.get('SHEET_NOTE_PLUGIN') ?? {};
      const cfResources = resources.get('SHEET_CONDITIONAL_FORMATTING_PLUGIN') ?? {};
      const drawingResources = resources.get('SHEET_DRAWING_PLUGIN') ?? {};

      // Cache converted ExcelJS styles per styleId for O(1) reuse across large sheets
      const styles = snap.styles ?? {};
      const excelStyleCache = new Map<string, Record<string, any>>();
      const getCachedExcelStyle = (styleId?: string): Record<string, any> | undefined => {
        if (!styleId || !styles[styleId]) return undefined;
        let cached = excelStyleCache.get(styleId);
        if (!cached) {
          cached = univerStyleToExcel(styles[styleId]);
          excelStyleCache.set(styleId, cached);
        }
        return cached;
      };

      for (const sid of snap.sheetOrder) {
        const sheetView = snap.sheets[sid];
        if (!sheetView) continue;
        const liveWs = liveWb?.getSheetBySheetId?.(sid)?.getSheet?.();
        const ws = wb.addWorksheet(sheetView.name || '工作表');
        if (sheetView.hidden === 1) ws.state = 'hidden';
        else if (sheetView.hidden === 2) ws.state = 'veryHidden';
        ws.properties.showGridLines = sheetView.showGridlines !== 0;
        if (sheetView.tabColor) ws.properties.tabColor = { argb: toExcelArgb(sheetView.tabColor) ?? 'FFFFFFFF' };
        if (sheetView.defaultRowHeight !== undefined) ws.properties.defaultRowHeight = Number(sheetView.defaultRowHeight) * 0.75;
        if (sheetView.defaultColumnWidth !== undefined) ws.properties.defaultColWidth = Number(sheetView.defaultColumnWidth) / 7;

        const sheetViewConfig: Record<string, any> = {
          rightToLeft: sheetView.rightToLeft === 1,
          showGridLines: sheetView.showGridlines !== 0,
          showRowColHeaders: !(sheetView.rowHeader?.hidden === 1 || sheetView.columnHeader?.hidden === 1),
          ...(sheetView.zoomRatio !== undefined ? { zoomScale: Math.round(Number(sheetView.zoomRatio) * 100) } : {}),
        };
        if (sheetView.freeze && (sheetView.freeze.xSplit > 0 || sheetView.freeze.ySplit > 0)) {
          Object.assign(sheetViewConfig, {
            state: 'frozen',
            xSplit: sheetView.freeze.xSplit,
            ySplit: sheetView.freeze.ySplit,
            topLeftCell: `${excelColumnRef(sheetView.freeze.startColumn)}${sheetView.freeze.startRow + 1}`,
          });
        }
        (ws as any).views = [sheetViewConfig];

        for (const [rStr, cols] of Object.entries(sheetView.cellData)) {
          const rIdx = Number(rStr);
          const r = rIdx + 1;
          for (const [cStr, cell] of Object.entries(cols)) {
            const cIdx = Number(cStr);
            const c = cIdx + 1;
            const target = ws.getCell(r, c);
            if (cell.f) {
              // Read live evaluated cached result from Univer formula engine when available,
              // preserving raw numeric values rather than formatted currency/percentage strings!
              const rawLive = liveWs?.getCell?.(rIdx, cIdx)?.v;
              const liveUsable =
                rawLive !== undefined &&
                rawLive !== null &&
                !(typeof cell.v === 'number' && typeof rawLive === 'string');
              const resultVal = liveUsable
                ? rawLive
                : cell.v !== undefined && cell.v !== null
                  ? cell.v
                  : undefined;
              target.value = {
                formula: cell.f.replace(/^=/, ''),
                ...(resultVal !== undefined ? { result: resultVal } : {}),
              } as any;
            } else if (cell.p) {
              const rich = richCellValue(cell);
              if (rich !== undefined) target.value = rich;
              else {
                const scalar = coerceExportCellScalar(cell);
                if (scalar !== null) target.value = scalar as any;
              }
            } else {
              const scalar = coerceExportCellScalar(cell);
              if (scalar !== null) target.value = scalar as any;
            }
            const excelStyle = getCachedExcelStyle(cell.s);
            if (excelStyle) Object.assign(target, excelStyle);
          }
        }

        for (const [cStr, column] of Object.entries(sheetView.columnData ?? {})) {
          const target = ws.getColumn(Number(cStr) + 1);
          if (column.w !== undefined) target.width = Math.max(0, Number(column.w) / 7);
          if (column.hd !== undefined) target.hidden = column.hd === 1;
        }
        for (const [rStr, row] of Object.entries(sheetView.rowData ?? {})) {
          const target = ws.getRow(Number(rStr) + 1);
          if (row.h !== undefined) target.height = Math.max(2, Number(row.h) * 0.75);
          if (row.hd !== undefined) target.hidden = row.hd === 1;
          const rowExcelStyle = getCachedExcelStyle(row.s);
          if (rowExcelStyle) Object.assign(target, { style: rowExcelStyle });
        }
        for (const merge of sheetView.mergeData ?? []) {
          try {
            ws.mergeCells(merge.startRow + 1, merge.startColumn + 1, merge.endRow + 1, merge.endColumn + 1);
          } catch {
            // ignore overlapping merge artifact
          }
        }

        // Export embedded images from SHEET_DRAWING_PLUGIN!
        const sheetDrawings = drawingResources[sid]?.data;
        if (sheetDrawings && typeof sheetDrawings === 'object') {
          for (const drawing of Object.values<any>(sheetDrawings)) {
            const src = drawing?.source;
            if (typeof src !== 'string' || !src) continue;
            const imgData = await fetchImageAsBase64ForExcel(src);
            if (!imgData) continue;
            try {
              const imgId = wb.addImage({
                base64: imgData.base64,
                extension: imgData.extension,
              });
              const st = drawing?.sheetTransform;
              if (st?.from && st?.to) {
                ws.addImage(imgId, {
                  tl: { col: Number(st.from.column ?? 0), row: Number(st.from.row ?? 0) },
                  br: { col: Number(st.to.column ?? 4), row: Number(st.to.row ?? 8) },
                } as any);
              } else {
                const t = drawing?.transform;
                ws.addImage(imgId, {
                  tl: { col: Number(st?.from?.column ?? 0), row: Number(st?.from?.row ?? 0) },
                  ext: { width: Number(t?.width ?? 320), height: Number(t?.height ?? 200) },
                } as any);
              }
            } catch {
              // ignore non-critical image anchor failure
            }
          }
        }

        // Export interactive Sheet Charts as crisp 2x Retina PNG images anchored at exact Excel cells!
        const sheetCharts = (snap.charts ?? []).filter((ch) => ch.sheetId === sid);
        if (sheetCharts.length > 0) {
          const placedExport: SheetChartConfig[] = [];
          for (let ci = 0; ci < sheetCharts.length; ci++) {
            const ch = sheetCharts[ci];
            const base64 = await renderSheetChartToPngBase64(snap, ch, liveCellReader);
            if (!base64) continue;
            try {
              const imgId = wb.addImage({ base64, extension: 'png' });
              const fallbackAnchor = computeSmartChartAnchor(sheetView, placedExport);
              const colAnchor = ch.anchorCol ?? fallbackAnchor.anchorCol;
              const rowAnchor = ch.anchorRow ?? fallbackAnchor.anchorRow;
              placedExport.push({ ...ch, anchorCol: colAnchor, anchorRow: rowAnchor });
              ws.addImage(imgId, {
                tl: { col: colAnchor, row: rowAnchor },
                ext: { width: Math.max(360, ch.w || 500), height: Math.max(240, ch.h || 325) },
              } as any);
            } catch {
              // ignore non-critical chart embed failure
            }
          }
        }

        const filter = filterResources[sid]?.ref;
        if (filter) ws.autoFilter = excelRangeRef(filter);

        const notes = noteResources[sid];
        if (notes) {
          for (const [rStr, cols] of Object.entries(notes)) {
            for (const [cStr, note] of Object.entries(cols as Record<string, any>)) {
              if ((note as any)?.note) ws.getCell(Number(rStr) + 1, Number(cStr) + 1).note = (note as any).note;
            }
          }
        }

        const tables = Array.isArray(tableResources[sid]) ? tableResources[sid] : [];
        for (const table of tables) {
          const ref = table?.ref;
          const tableName = String(table?.name ?? '').replace(/[^A-Za-z0-9_]/g, '_');
          if (!ref || !tableName) continue;
          try {
            const startCol = Number(ref.startColumn);
            const endCol = Number(ref.endColumn);
            const totalsRowIdx = Number(ref.endRow);
            const columns = Array.isArray(table.columns) && table.columns.length > 0
              ? table.columns.map((column: any, index: number) => {
                  const colDef: Record<string, any> = { name: String(column?.name || `Column${index + 1}`) };
                  if (table.totalsRow === true) {
                    const tCell = sheetView.cellData[totalsRowIdx]?.[startCol + index];
                    if (tCell?.f) {
                      colDef.totalsRowFunction = 'custom';
                      colDef.totalsRowFormula = tCell.f.replace(/^=/, '');
                    } else if (tCell?.v !== undefined && tCell?.v !== null && String(tCell.v).trim() !== '') {
                      colDef.totalsRowLabel = String(tCell.v);
                    }
                  }
                  return colDef;
                })
              : undefined;
            const tableRows: any[][] = [];
            const bodyStart = Number(ref.startRow) + (table.headerRow !== false ? 1 : 0);
            const bodyEnd = Number(ref.endRow) - (table.totalsRow === true ? 1 : 0);
            for (let rowIndex = bodyStart; rowIndex <= bodyEnd; rowIndex++) {
              const row: any[] = [];
              for (let colIndex = startCol; colIndex <= endCol; colIndex++) {
                const cell = sheetView.cellData[rowIndex]?.[colIndex];
                if (cell?.f) {
                  const rawLive = liveWs?.getCell?.(rowIndex, colIndex)?.v;
                  const liveUsable =
                    rawLive !== undefined &&
                    rawLive !== null &&
                    !(typeof cell.v === 'number' && typeof rawLive === 'string');
                  const resultVal = liveUsable
                    ? rawLive
                    : cell.v !== undefined && cell.v !== null
                      ? cell.v
                      : undefined;
                  row.push({
                    formula: cell.f.replace(/^=/, ''),
                    ...(resultVal !== undefined ? { result: resultVal } : {}),
                  });
                } else if (cell?.p) {
                  row.push(richCellValue(cell) ?? cell.v ?? null);
                } else {
                  row.push(cell?.v ?? null);
                }
              }
              tableRows.push(row);
            }
            (ws as any).addTable({
              name: tableName,
              ref: excelRangeRef(ref),
              headerRow: table.headerRow !== false,
              totalsRow: table.totalsRow === true,
              ...(columns ? { columns } : {}),
              rows: tableRows,
              style: {
                theme: typeof table.styleName === 'string' && table.styleName.startsWith('TableStyle') ? table.styleName : 'TableStyleMedium2',
                showFirstColumn: Boolean(table.showFirstColumn),
                showLastColumn: Boolean(table.showLastColumn),
                showRowStripes: table.showRowStripes !== false,
                showColumnStripes: Boolean(table.showColumnStripes),
              },
            });
            // Re-apply exact cached formula values & styles on the totals row after ExcelJS addTable()
            // so SUBTOTAL(109, ...) formulas & cached values are never wiped to null!
            if (table.totalsRow === true) {
              for (let colIndex = startCol; colIndex <= endCol; colIndex++) {
                const tCell = sheetView.cellData[totalsRowIdx]?.[colIndex];
                if (!tCell) continue;
                const target = ws.getCell(totalsRowIdx + 1, colIndex + 1);
                if (tCell.f) {
                  const rawLive = liveWs?.getCell?.(totalsRowIdx, colIndex)?.v;
                  const liveUsable =
                    rawLive !== undefined &&
                    rawLive !== null &&
                    !(typeof tCell.v === 'number' && typeof rawLive === 'string');
                  const resultVal = liveUsable
                    ? rawLive
                    : tCell.v !== undefined && tCell.v !== null
                      ? tCell.v
                      : undefined;
                  target.value = {
                    formula: tCell.f.replace(/^=/, ''),
                    ...(resultVal !== undefined ? { result: resultVal } : {}),
                  } as any;
                }
                const excelStyle = getCachedExcelStyle(tCell.s);
                if (excelStyle) Object.assign(target, excelStyle);
              }
            }
          } catch {
            // Invalid table metadata should not abort workbook export
          }
        }
        applyConditionalFormattingResource(ws, cfResources[sid]);

        const coercePageAttr = (key: string, value: unknown): unknown => {
          if (typeof value !== 'string') return value;
          const numericKeys = new Set([
            'paperSize', 'scale', 'firstPageNumber', 'fitToWidth', 'fitToHeight', 'horizontalDpi', 'verticalDpi', 'copies',
          ]);
          const boolKeys = new Set([
            'blackAndWhite', 'draft', 'useFirstPageNumber', 'gridLines', 'headings', 'horizontalCentered', 'verticalCentered', 'fitToPage',
          ]);
          if (numericKeys.has(key)) {
            const n = Number(value);
            return Number.isFinite(n) ? n : value;
          }
          if (boolKeys.has(key)) {
            return value === '1' || value.toLowerCase() === 'true';
          }
          return value;
        };
        const mergedPageSetup: Record<string, unknown> = { ...(ws.pageSetup as Record<string, unknown>) };
        if (sheetView.pageSetup) {
          for (const [k, v] of Object.entries(sheetView.pageSetup)) {
            mergedPageSetup[k] = coercePageAttr(k, v);
          }
        }
        if (sheetView.printOptions) {
          for (const [k, v] of Object.entries(sheetView.printOptions)) {
            mergedPageSetup[k] = coercePageAttr(k, v);
          }
        }
        if (sheetView.pageMargins) {
          mergedPageSetup.margins = Object.fromEntries(
            Object.entries(sheetView.pageMargins).map(([key, value]) => [key, Number(value)]),
          );
        }
        if (sheetView.pageSetup || sheetView.printOptions || sheetView.pageMargins) {
          ws.pageSetup = mergedPageSetup as any;
        }
        if (sheetView.headerFooter) ws.headerFooter = { ...sheetView.headerFooter } as any;
      }

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}.xlsx`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.(`已导出标准 Excel 文件「${docTitleRef.current}.xlsx」`, 'success');
    } catch (err) {
      onNotify?.(`导出 Excel 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  // Route Ctrl+Z / Ctrl+Y to Y.UndoManager (so multi-user undo never undoes a peer's edits) + Ctrl+Shift+E export
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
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

  return (
    <div className="engine-pane">
      <div className={`editor-toolbar${!canEdit ? ' sheet-preview-readonly-bar' : ''}`}>
        {canEdit && (
          <>
            <div className="toolbar-group">
              <button
                className="tool-btn"
                onClick={() => {
                  flushOutboundRef.current?.();
                  undoManagerRef.current?.undo();
                }}
                title="个人独立撤销（Ctrl+Z）"
              >
                <Undo2 size={16} />
              </button>
              <button
                className="tool-btn"
                onClick={() => {
                  flushOutboundRef.current?.();
                  undoManagerRef.current?.redo();
                }}
                title="个人独立重做（Ctrl+Y）"
              >
                <Redo2 size={16} />
              </button>
            </div>
            <div className="toolbar-divider" />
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
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleAutoFitActiveSheet}
              title="一键按中英文内容自适应调整当前表列宽与换行行高（支持 Ctrl+Z）"
            >
              <Maximize2 size={14} /> 自适应宽/高
            </button>
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleToggleFreezeHeader}
              title="一键冻结 / 取消冻结首行表头"
            >
              <Pin size={14} /> 冻结首行
            </button>
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleToggleAutoFilter}
              title="为当前数据区开启 / 关闭表头自动筛选"
            >
              <Filter size={14} /> 自动筛选
            </button>
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleInsertSampleRow}
              title="快速追加一行带 SUM 活公式的示例数据"
            >
              <Plus size={14} /> 追加行
            </button>
            {onOpenSmartTransform && (
              <button
                className="btn btn-ghost btn-sm"
                onClick={onOpenSmartTransform}
                title="智能分析、自动建表/写活公式/画图表或一键诊断公式错误"
              >
                <Sparkles size={14} /> AI 助手
              </button>
            )}
          </>
        )}
        {!canEdit && activeSheetCharts.length > 0 && (
          <button
            className="btn btn-ghost btn-sm"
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
              const sample = formulaErrors
                .slice(0, 6)
                .map((e) => `${e.sheetName}!${e.ref}=${e.value}${e.formula ? `(${e.formula})` : ''}`)
                .join('，');
              const prompt = `检测到当前工作簿存在 ${formulaErrors.length} 处公式错误（例如：${sample}）。请检查根因（特别排查 IFERROR 返回文本 "-" 参与减法导致 #VALUE! 或除零/引用错误），并将所有错误公式修复为规范的数值活公式与数字格式。`;
              if (onAskAiWithPrompt) onAskAiWithPrompt(prompt);
              else onOpenSmartTransform?.();
            }}
            title="点击让 AI 自动诊断并一键修复公式错误"
          >
            <ShieldAlert size={13} />
            发现 {formulaErrors.length} 处公式错误 · AI 一键修复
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
                onClick={() => handleJumpToPeerCell(pc)}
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
          {canEdit && docId && userId && (
            <>
              <input
                ref={sheetFileInputRef}
                type="file"
                accept=".xlsx,.xlsm,.csv,.tsv"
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
