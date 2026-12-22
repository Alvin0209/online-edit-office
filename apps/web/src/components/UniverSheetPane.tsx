import { memo, useEffect, useRef, useState } from 'react';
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
  type SheetCellData,
  UniverYjsModel,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import { Download, LayoutTemplate, Plus, Redo2, Undo2 } from 'lucide-react';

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
  docTitle: string;
  role: DocRole;
  canEdit: boolean;
  userName?: string;
  userColor?: string;
  dataReady: boolean;
  onOpenTemplates?: () => void;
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
  'sheet.mutation.remove-row',
  'sheet.mutation.insert-col',
  'sheet.mutation.remove-col',
]);

function cellSignature(cell: SheetCellData | null | undefined): string {
  if (!cell) return '';
  if (cell.f) return `f:${cell.f}|s:${cell.s ?? ''}`;
  if (cell.p) return `p:${String((cell.p as { id?: string }).id ?? '')}|v:${cell.v ?? ''}|s:${cell.s ?? ''}`;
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

function richCellValue(cell: SheetCellData): any | undefined {
  const doc = cell.p as any;
  const body = doc?.body;
  const stream = typeof body?.dataStream === 'string' ? body.dataStream : '';
  const plain = stream.replace(/\r\n?$/, '').replace(/\r/g, '\n');
  if (!plain) return undefined;
  const textRuns = Array.isArray(body?.textRuns) ? body.textRuns : [];
  const ranges = Array.isArray(body?.customRanges) ? body.customRanges : [];
  const hyperlink = ranges.find((range: any) => range?.properties?.url)?.properties?.url as string | undefined;
  if (textRuns.length === 0) {
    return hyperlink ? { text: plain, hyperlink } : { text: plain };
  }
  const richText: Array<Record<string, any>> = [];
  for (const run of textRuns) {
    const start = Math.max(0, Number(run.st ?? 0));
    const end = Math.min(plain.length, Number(run.ed ?? start));
    if (end <= start) continue;
    const ts = run.ts ?? {};
    const font = univerStyleToExcel(ts).font ?? {};
    richText.push({ text: plain.slice(start, end), ...(Object.keys(font).length > 0 ? { font } : {}), ...(hyperlink ? { hyperlink } : {}) });
  }
  if (richText.length === 0) return hyperlink ? { text: plain, hyperlink } : { text: plain };
  return { richText };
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
      mapped = {
        type: 'colorScale',
        cfvo: (rule.config ?? []).map((entry: any) => ({ type: entry.value?.type ?? 'num', value: entry.value?.value })),
        color: (rule.config ?? []).map((entry: any) => toExcelColor(entry.color) ?? { argb: 'FFFFFFFF' }),
      };
    } else if (rule.type === 'dataBar') {
      mapped = { type: 'dataBar', showValue: rule.isShowValue !== false, gradient: rule.config?.isGradient !== false };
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

/**
 * High-performance Univer OSS (Apache-2.0) Canvas Spreadsheet:
 *  - Offloads 100% of formula computation to a dedicated Web Worker (univer.worker.ts)
 *  - Single-mount lifecycle (never tears down on sync/awareness/title updates)
 *  - O(1) command filtering + 32ms deferred coalesced CRDT writes (never blocks 60FPS paint)
 *  - Diff-only single-batch atomic SetRangeValuesMutation replay in requestAnimationFrame
 *  - Lazy-loads ExcelJS only when user clicks Export (saves ~1.5MB on sheet open)
 */
function UniverSheetPaneImpl({
  ydoc,
  provider,
  docTitle,
  role,
  canEdit,
  userName,
  userColor,
  dataReady,
  onOpenTemplates,
}: UniverSheetPaneProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const univerApiRef = useRef<any>(null);
  const unitIdRef = useRef<string>('wb_1');
  const canEditRef = useRef(canEdit);
  const docTitleRef = useRef(docTitle);
  const [ready, setReady] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [peerCursors, setPeerCursors] = useState<PeerCellCursor[]>([]);
  // Mount Univer ONCE as soon as initial Yjs data is present (either from IndexedDB or first WS sync),
  // avoiding a costly post-mount 50,000-cell SetRangeValuesMutation replay!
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

  // Track remote collaborators' active cell positions via Hocuspocus awareness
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
    const model = new UniverYjsModel(ydoc);
    const workbookRoot = ydoc.getMap(YDOC_ROOTS.WORKBOOK);
    const undoManager = new Y.UndoManager(workbookRoot, {
      trackedOrigins: new Set(['local-univer']),
    });
    undoManagerRef.current = undoManager;

    // Mirror of cell state currently painted in Univer ("sheetId:r:c" -> signature)
    const appliedCells = new Map<string, string>();
    let isRemoteSyncing = false;

    // Cached logical rowId/colId -> visual index maps for O(Δ) remote incremental replay!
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

    // 1. Spawn dedicated Formula Engine Web Worker (keeps UI thread locked at 60FPS)
    let formulaWorker: Worker | undefined;
    try {
      formulaWorker = new Worker(
        new URL('../workers/univer.worker.ts', import.meta.url),
        { type: 'module' },
      );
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
            // Honor Excel's exact pre-calculated cached values on open; compute empty/edited formulas dynamically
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
      // Keep drawing resource unitId synchronized with the instantiated workbook id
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
        // Ignore if active sheet is hidden or unavailable
      }
    }
    univerApiRef.current = univerAPI;
    unitIdRef.current = unitId;
    setReady(true);

    // 2. Coalesced Outbound Queue: Local Univer Edits -> Y.Doc (non-blocking 32ms batch)
    const pendingCellQueue = new Map<
      string,
      Map<string, { row: number; col: number; cell: SheetCellData | null }>
    >();
    let outboundTimer: ReturnType<typeof setTimeout> | null = null;

    const flushOutboundQueue = () => {
      if (outboundTimer) {
        clearTimeout(outboundTimer);
        outboundTimer = null;
      }
      if (pendingCellQueue.size === 0) return;

      for (const [sheetId, cellMap] of pendingCellQueue.entries()) {
        const updates = Array.from(cellMap.values());
        if (updates.length > 0) {
          try {
            model.setRangeCells(sheetId, updates, 'local-univer');
          } catch (err) {
            console.warn('[univer-bridge] outbound batch skipped:', err);
          }
        }
      }
      pendingCellQueue.clear();
    };

    const scheduleOutboundFlush = () => {
      if (outboundTimer) return;
      outboundTimer = setTimeout(flushOutboundQueue, 32);
    };

    const cmdDisposable = univerAPI.addEvent(
      univerAPI.Event.CommandExecuted,
      (command: any) => {
        if (disposed) return;
        const cmdId = command?.id;
        if (typeof cmdId !== 'string') return;

        // Broadcast active cell selection to remote collaborators via awareness
        if (cmdId === 'sheet.operation.set-selections' && provider?.awareness) {
          const sel = command?.params?.selections?.[0]?.range;
          if (sel && typeof sel.startRow === 'number' && typeof sel.startColumn === 'number') {
            const ref = `${colIndexToLetters(sel.startColumn)}${sel.startRow + 1}`;
            provider.awareness.setLocalStateField('sheetCursor', {
              sheetId: command?.params?.subUnitId ?? 'sheet_01',
              row: sel.startRow,
              col: sel.startColumn,
              ref,
              userName,
              userColor,
            });
          }
          return;
        }

        // Ultra-fast O(1) early exit for 99% of mouse/scroll/selection commands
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
              if (
                rawCell === null ||
                (rawCell.v === undefined && rawCell.f === undefined && rawCell.s === undefined)
              ) {
                if (appliedCells.has(cellKey)) {
                  appliedCells.delete(cellKey);
                  sheetQueue.set(`${row}:${col}`, { row, col, cell: null });
                }
              } else {
                const cleaned: SheetCellData = {};
                if (rawCell.f !== undefined && rawCell.f !== null && rawCell.f !== '') {
                  cleaned.f = rawCell.f;
                } else if (rawCell.v !== undefined) {
                  cleaned.v = rawCell.v;
                }
                if (typeof rawCell.s === 'string') cleaned.s = rawCell.s;
                if (typeof rawCell.t === 'number') cleaned.t = rawCell.t;

                const sig = cellSignature(cleaned);
                if (appliedCells.get(cellKey) !== sig) {
                  appliedCells.set(cellKey, sig);
                  sheetQueue.set(`${row}:${col}`, { row, col, cell: cleaned });
                }
              }
            }
          }

          if (sheetQueue.size > 0) {
            scheduleOutboundFlush();
          }
        } else if (cmdId === 'sheet.mutation.insert-row' && params.range) {
          flushOutboundQueue();
          const count = params.range.endRow - params.range.startRow + 1;
          model.insertRows(sheetId, params.range.startRow, count, 'local-univer');
          appliedCells.clear();
        } else if (cmdId === 'sheet.mutation.remove-row' && params.range) {
          flushOutboundQueue();
          const count = params.range.endRow - params.range.startRow + 1;
          model.deleteRows(sheetId, params.range.startRow, count, 'local-univer');
          appliedCells.clear();
        } else if (cmdId === 'sheet.mutation.insert-col' && params.range) {
          flushOutboundQueue();
          const count = params.range.endColumn - params.range.startColumn + 1;
          model.insertColumns(sheetId, params.range.startColumn, count, 'local-univer');
          appliedCells.clear();
        } else if (cmdId === 'sheet.mutation.remove-col' && params.range) {
          flushOutboundQueue();
          const count = params.range.endColumn - params.range.startColumn + 1;
          model.deleteColumns(sheetId, params.range.startColumn, count, 'local-univer');
          appliedCells.clear();
        }
      },
    );

    // 3. True O(Δ) Incremental Remote Replay inside requestAnimationFrame
    //    Only touches exact modified Y.Map cell keys — avoids scanning 50,000 cells on every remote edit!
    let rafId: number | null = null;
    const pendingRemoteKeys = new Map<string, Set<string>>();
    let needsFullStructuralSync = false;

    const applyRemoteDeltaToUniver = async () => {
      rafId = null;
      if (disposed) return;

      const doFullSync = needsFullStructuralSync;
      needsFullStructuralSync = false;
      const batchKeys = new Map<string, string[]>();
      pendingRemoteKeys.forEach((set, sid) => {
        if (set.size > 0) batchKeys.set(sid, Array.from(set));
      });
      pendingRemoteKeys.clear();

      isRemoteSyncing = true;
      try {
        if (!doFullSync && batchKeys.size > 0) {
          // Fast O(Δ) path: resolve ONLY changed cell keys via cached axis index maps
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
                  deltaMatrix[r][c] = cell.f
                    ? { f: cell.f, ...(cell.v !== undefined ? { v: cell.v } : {}), s: cell.s }
                    : { v: cell.v ?? null, f: null, s: cell.s, t: cell.t };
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
          return;
        }

        // Structural fallback (row/col insert/delete or sheet list change)
        rebuildAllAxisCaches();
        const snap = model.toWorkbookSnapshot();
        for (const sid of snap.sheetOrder) {
          if (disposed) break;
          const sheetView = snap.sheets[sid];
          if (!sheetView) continue;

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
                deltaMatrix[r][c] = cell.f
                  ? { f: cell.f, ...(cell.v !== undefined ? { v: cell.v } : {}), s: cell.s }
                  : { v: cell.v ?? null, f: null, s: cell.s, t: cell.t };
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
      for (const ev of events) {
        // Path shape for cell map edits: ['sheets', sheetId, 'cells']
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

    // Flush pending edits on tab close OR global Ctrl+S save signal
    const onBeforeUnload = () => flushOutboundQueue();
    const onGlobalFlush = () => flushOutboundQueue();
    window.addEventListener('beforeunload', onBeforeUnload);
    window.addEventListener('office:flush-pending', onGlobalFlush);

    return () => {
      disposed = true;
      univerApiRef.current = null;
      window.removeEventListener('beforeunload', onBeforeUnload);
      window.removeEventListener('office:flush-pending', onGlobalFlush);
      flushOutboundQueue();
      if (rafId !== null) cancelAnimationFrame(rafId);
      workbookRoot.unobserveDeep(handleDeepChange);
      cmdDisposable?.dispose?.();
      undoManager.destroy();
      const workerToStop = formulaWorker;
      const univerToDispose = univer;
      // Defer Univer internal React root unmount out of React 19's active commit phase
      // to eliminate "Attempted to synchronously unmount a root while React was already rendering".
      window.setTimeout(() => {
        try {
          univerToDispose.dispose();
        } catch {
          // ignore dispose cleanup noise
        }
      }, 0);
      // Allow any in-flight RPC promise to settle before terminating the worker
      if (workerToStop) {
        window.setTimeout(() => {
          try {
            workerToStop.terminate();
          } catch {}
        }, 120);
      }
      setReady(false);
    };
  }, [ydoc, bootUnlocked]);

  const handleInsertSampleRow = () => {
    if (!canEdit) return;
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const targetSheetId = snap.sheetOrder[0] ?? 'sheet_01';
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
      'system-insert',
    );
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
      // Dynamically load ExcelJS (~1.5MB) ONLY when user actually clicks Export!
      const ExcelJS = (await import('exceljs')).default;
      const model = new UniverYjsModel(ydoc);
      const snap = model.toWorkbookSnapshot();
      const wb = new ExcelJS.Workbook();
      if (snap.dateSystem === 'date1904') wb.properties.date1904 = true;
      const activeIndex = snap.activeSheetId ? snap.sheetOrder.indexOf(snap.activeSheetId) : 0;
      if (activeIndex >= 0) (wb as any).views = [{ activeTab: activeIndex }];
      const resources = new Map<string, any>();
      for (const resource of snap.resources ?? []) {
        try {
          resources.set(resource.name, JSON.parse(resource.data));
        } catch {
          // Ignore a plugin payload that is not JSON. The document remains
          // editable and the core cell model can still be exported.
        }
      }
      const tableResources = resources.get('SHEET_TABLE_PLUGIN') ?? {};
      const filterResources = resources.get('SHEET_FILTER_PLUGIN') ?? {};
      const noteResources = resources.get('SHEET_NOTE_PLUGIN') ?? {};
      const cfResources = resources.get('SHEET_CONDITIONAL_FORMATTING_PLUGIN') ?? {};

      for (const sid of snap.sheetOrder) {
        const sheetView = snap.sheets[sid];
        if (!sheetView) continue;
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

        const styles = snap.styles ?? {};
        for (const [rStr, cols] of Object.entries(sheetView.cellData)) {
          const r = Number(rStr) + 1;
          for (const [cStr, cell] of Object.entries(cols)) {
            const c = Number(cStr) + 1;
            const target = ws.getCell(r, c);
            if (cell.f) {
              target.value = {
                formula: cell.f.replace(/^=/, ''),
                ...(cell.v !== undefined && cell.v !== null ? { result: cell.v } : {}),
              } as any;
            } else if (cell.p) {
              const rich = richCellValue(cell);
              if (rich) target.value = rich;
              else if (cell.v !== undefined && cell.v !== null) target.value = cell.v as any;
            } else if (cell.v !== undefined && cell.v !== null) {
              target.value = cell.v as any;
            }
            const style = cell.s ? styles[cell.s] : undefined;
            Object.assign(target, univerStyleToExcel(style));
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
          if (row.s && styles[row.s]) Object.assign(target, { style: univerStyleToExcel(styles[row.s]) });
        }
        for (const merge of sheetView.mergeData ?? []) {
          ws.mergeCells(merge.startRow + 1, merge.startColumn + 1, merge.endRow + 1, merge.endColumn + 1);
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
            const columns = Array.isArray(table.columns) && table.columns.length > 0
              ? table.columns.map((column: any, index: number) => ({ name: String(column?.name || `Column${index + 1}`) }))
              : undefined;
            const tableRows: any[][] = [];
            const bodyStart = Number(ref.startRow) + (table.headerRow !== false ? 1 : 0);
            const bodyEnd = Number(ref.endRow) - (table.totalsRow === true ? 1 : 0);
            for (let rowIndex = bodyStart; rowIndex <= bodyEnd; rowIndex++) {
              const row: any[] = [];
              for (let colIndex = Number(ref.startColumn); colIndex <= Number(ref.endColumn); colIndex++) {
                const cell = sheetView.cellData[rowIndex]?.[colIndex];
                row.push(cell?.f ? { formula: cell.f.replace(/^=/, ''), ...(cell.v !== undefined ? { result: cell.v } : {}) } : cell?.p ? (richCellValue(cell) ?? cell.v ?? null) : cell?.v ?? null);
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
          } catch {
            // Invalid or duplicate table names should not prevent a workbook
            // export. The cell values and styles have already been preserved.
          }
        }
        applyConditionalFormattingResource(ws, cfResources[sid]);

        const coercePageAttr = (key: string, value: unknown): unknown => {
          if (typeof value !== 'string') return value;
          const numericKeys = new Set([
            'paperSize',
            'scale',
            'firstPageNumber',
            'fitToWidth',
            'fitToHeight',
            'horizontalDpi',
            'verticalDpi',
            'copies',
          ]);
          const boolKeys = new Set([
            'blackAndWhite',
            'draft',
            'useFirstPageNumber',
            'gridLines',
            'headings',
            'horizontalCentered',
            'verticalCentered',
            'fitToPage',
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
        const pageSetup = sheetView.pageSetup;
        if (pageSetup) {
          for (const [k, v] of Object.entries(pageSetup)) {
            mergedPageSetup[k] = coercePageAttr(k, v);
          }
        }
        const printOptions = sheetView.printOptions;
        if (printOptions) {
          for (const [k, v] of Object.entries(printOptions)) {
            mergedPageSetup[k] = coercePageAttr(k, v);
          }
        }
        const pageMargins = sheetView.pageMargins;
        if (pageMargins) {
          mergedPageSetup.margins = Object.fromEntries(
            Object.entries(pageMargins).map(([key, value]) => [key, Number(value)]),
          );
        }
        if (pageSetup || printOptions || pageMargins) {
          ws.pageSetup = mergedPageSetup as any;
        }
        const headerFooter = sheetView.headerFooter;
        if (headerFooter) ws.headerFooter = { ...headerFooter } as any;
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
      URL.revokeObjectURL(url);
    } finally {
      setExporting(false);
    }
  };

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'e') {
        if (document.querySelector('.preview-shell.no-download')) return;
        e.preventDefault();
        void handleExportXlsx();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [ydoc]);

  return (
    <div className="engine-pane">
      <div className={`editor-toolbar${!canEdit ? ' sheet-preview-readonly-bar' : ''}`}>
        {canEdit && (
          <>
            <div className="toolbar-group">
              <button
                className="tool-btn"
                onClick={() => undoManagerRef.current?.undo()}
                title="个人独立撤销"
              >
                <Undo2 size={16} />
              </button>
              <button
                className="tool-btn"
                onClick={() => undoManagerRef.current?.redo()}
                title="个人独立重做"
              >
                <Redo2 size={16} />
              </button>
            </div>
            <div className="toolbar-divider" />
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleInsertSampleRow}
            >
              <Plus size={14} /> 追加公式行
            </button>
          </>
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
        <span className={`sheet-status-chip ${ready ? 'ready' : ''}`}>
          <span className="sheet-status-dot" />
          {ready ? '公式引擎与实时协同已就绪' : '正在初始化表格引擎…'}
        </span>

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
          <button
            className="btn btn-ghost btn-sm"
            disabled={exporting}
            onClick={handleExportXlsx}
            title="导出标准 Excel (.xlsx) 文件"
          >
            <Download size={14} /> {exporting ? '正在导出...' : '导出 Excel'}
          </button>
        </div>
      </div>

      <div className="univer-canvas-host" ref={containerRef} />
    </div>
  );
}

export const UniverSheetPane = memo(UniverSheetPaneImpl);
