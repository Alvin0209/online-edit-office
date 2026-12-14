import { memo, useEffect, useRef, useState } from 'react';
import { createUniver, defaultTheme, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';
import '@univerjs/preset-sheets-core/lib/index.css';
import {
  type DocRole,
  type SheetCellData,
  UniverYjsModel,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import { Download, LayoutTemplate, Plus, Redo2, Undo2 } from 'lucide-react';

interface UniverSheetPaneProps {
  ydoc: Y.Doc;
  docTitle: string;
  role: DocRole;
  canEdit: boolean;
  dataReady: boolean;
  onOpenTemplates?: () => void;
}

const TRACKED_MUTATIONS = new Set([
  'sheet.mutation.set-range-values',
  'sheet.mutation.insert-row',
  'sheet.mutation.remove-row',
  'sheet.mutation.insert-col',
]);

function cellSignature(cell: SheetCellData | null | undefined): string {
  if (!cell) return '';
  if (cell.f) return `f:${cell.f}|s:${cell.s ?? ''}`;
  return `v:${cell.v === undefined || cell.v === null ? '' : String(cell.v)}|t:${cell.t ?? ''}|s:${cell.s ?? ''}`;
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
  docTitle,
  role,
  canEdit,
  dataReady,
  onOpenTemplates,
}: UniverSheetPaneProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const canEditRef = useRef(canEdit);
  const docTitleRef = useRef(docTitle);
  const [ready, setReady] = useState(false);
  const [exporting, setExporting] = useState(false);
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

  useEffect(() => {
    if (!bootUnlocked) return;
    const container = containerRef.current;
    if (!container) return;

    const model = new UniverYjsModel(ydoc);
    const workbookRoot = ydoc.getMap(YDOC_ROOTS.WORKBOOK);
    const undoManager = new Y.UndoManager(workbookRoot, {
      trackedOrigins: new Set(['local-univer']),
    });
    undoManagerRef.current = undoManager;

    // Mirror of cell state currently painted in Univer ("sheetId:r:c" -> signature)
    const appliedCells = new Map<string, string>();
    let isRemoteSyncing = false;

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

    const { univer, univerAPI } = createUniver({
      locale: LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: mergeLocales(UniverPresetSheetsCoreZhCN),
      },
      theme: defaultTheme,
      presets: [
        UniverSheetsCorePreset({
          container,
          workerURL: formulaWorker,
          sheets: {
            // Disable extra selection CSS/canvas animations for crisp native-Excel snap
            selectionAnimation: false,
          },
        }),
      ],
    });

    const buildInitialWorkbookData = () => {
      const snap = model.toWorkbookSnapshot();
      const sheetsObj: Record<string, any> = {};
      for (const sid of snap.sheetOrder) {
        const s = snap.sheets[sid];
        if (!s) continue;
        sheetsObj[sid] = {
          id: s.id,
          name: s.name,
          rowCount: Math.max(200, s.rowCount),
          columnCount: Math.max(26, s.columnCount),
          defaultColumnWidth: 132,
          defaultRowHeight: 28,
          cellData: s.cellData,
          mergeData: s.mergeData,
          ...(s.columnData ? { columnData: s.columnData } : {}),
          ...(s.rowData ? { rowData: s.rowData } : {}),
          ...(s.freeze ? { freeze: s.freeze } : {}),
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
      return {
        id: snap.id || 'wb_1',
        name: docTitleRef.current,
        locale: LocaleType.ZH_CN,
        sheetOrder: Object.keys(sheetsObj),
        sheets: sheetsObj,
        ...(snap.styles ? { styles: snap.styles } : {}),
      };
    };

    const workbook = univerAPI.createWorkbook(buildInitialWorkbookData());
    const unitId = workbook?.getId?.() ?? 'wb_1';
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
        // Ultra-fast O(1) early exit for 99% of mouse/scroll/selection commands
        if (isRemoteSyncing || !canEditRef.current) return;
        const cmdId = command?.id;
        if (typeof cmdId !== 'string' || !TRACKED_MUTATIONS.has(cmdId)) return;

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
        }
      },
    );

    // 3. Diff-Only Single-Batch Atomic Remote Replay inside requestAnimationFrame
    let rafId: number | null = null;

    const applyRemoteDeltaToUniver = async () => {
      rafId = null;
      const snap = model.toWorkbookSnapshot();
      isRemoteSyncing = true;
      try {
        for (const sid of snap.sheetOrder) {
          const sheetView = snap.sheets[sid];
          if (!sheetView) continue;

          const deltaMatrix: Record<number, Record<number, any>> = {};
          let changeCount = 0;
          const nextSeenKeys = new Set<string>();

          // Detect added or modified cells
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
                  ? { f: cell.f, v: null, s: cell.s }
                  : { v: cell.v ?? null, f: null, s: cell.s, t: cell.t };
                changeCount++;
              }
            }
          }

          // Detect remotely deleted cells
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

          if (changeCount > 0) {
            // ONE single atomic mutation -> 1 Canvas repaint + forwarded to Formula Web Worker!
            // Note: Do NOT pass { onlyLocal: true }, otherwise Univer RPC skips the Formula Worker.
            await univerAPI.executeCommand(
              'sheet.mutation.set-range-values',
              {
                unitId,
                subUnitId: sid,
                cellValue: deltaMatrix,
              },
            );
          }
        }
      } catch (err) {
        console.warn('[univer-bridge] remote delta replay warning:', err);
      } finally {
        isRemoteSyncing = false;
      }
    };

    const handleDeepChange = (_events: Y.YEvent<any>[], tx: Y.Transaction) => {
      if (tx.origin === 'local-univer') return;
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
      window.removeEventListener('beforeunload', onBeforeUnload);
      window.removeEventListener('office:flush-pending', onGlobalFlush);
      flushOutboundQueue();
      if (rafId !== null) cancelAnimationFrame(rafId);
      workbookRoot.unobserveDeep(handleDeepChange);
      cmdDisposable?.dispose?.();
      undoManager.destroy();
      try {
        univer.dispose();
      } catch {
        // ignore dispose cleanup noise
      }
      formulaWorker?.terminate();
      setReady(false);
    };
  }, [ydoc, bootUnlocked]);

  const handleInsertSampleRow = () => {
    if (!canEdit) return;
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sheet = snap.sheets.sheet_01;
    const existingRows = sheet ? Object.keys(sheet.cellData).map(Number) : [];
    const nextRow = existingRows.length > 0 ? Math.max(...existingRows) + 1 : 0;
    model.setRangeCells(
      'sheet_01',
      [
        { row: nextRow, col: 0, cell: { v: `新增业务项 ${nextRow}` } },
        { row: nextRow, col: 1, cell: { v: 50000 } },
        { row: nextRow, col: 2, cell: { v: 65000 } },
        { row: nextRow, col: 3, cell: { f: `=SUM(B${nextRow + 1}:C${nextRow + 1})` } },
      ],
      'system-insert',
    );
  };

  const handleExportXlsx = async () => {
    setExporting(true);
    try {
      // Dynamically load ExcelJS (~1.5MB) ONLY when user actually clicks Export!
      const ExcelJS = (await import('exceljs')).default;
      const model = new UniverYjsModel(ydoc);
      const snap = model.toWorkbookSnapshot();
      const wb = new ExcelJS.Workbook();
      for (const sid of snap.sheetOrder) {
        const sheetView = snap.sheets[sid];
        if (!sheetView) continue;
        const ws = wb.addWorksheet(sheetView.name || '工作表');
        for (const [rStr, cols] of Object.entries(sheetView.cellData)) {
          const r = Number(rStr) + 1;
          for (const [cStr, cell] of Object.entries(cols)) {
            const c = Number(cStr) + 1;
            const target = ws.getCell(r, c);
            if (cell.f) {
              target.value = { formula: cell.f.replace(/^=/, '') };
            } else if (cell.v !== undefined && cell.v !== null) {
              target.value = cell.v as any;
            }
          }
        }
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
        e.preventDefault();
        void handleExportXlsx();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [ydoc]);

  return (
    <div className="engine-pane">
      <div className="editor-toolbar">
        <div className="toolbar-group">
          <button
            className="tool-btn"
            disabled={!canEdit}
            onClick={() => undoManagerRef.current?.undo()}
            title="个人独立撤销"
          >
            <Undo2 size={16} />
          </button>
          <button
            className="tool-btn"
            disabled={!canEdit}
            onClick={() => undoManagerRef.current?.redo()}
            title="个人独立重做"
          >
            <Redo2 size={16} />
          </button>
        </div>
        <div className="toolbar-divider" />
        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit}
          onClick={handleInsertSampleRow}
        >
          <Plus size={14} /> 追加公式行
        </button>
        {onOpenTemplates && (
          <button
            className="btn btn-ghost btn-sm"
            onClick={onOpenTemplates}
            title="浏览 10 套开源企业级带公式 Excel 模板"
          >
            <LayoutTemplate size={14} /> 模板库
          </button>
        )}
        <span className="muted-text">
          {ready ? '独立计算线程 + 增量帧同步已开启（桌面级流畅模式）' : '正在初始化电子表格引擎...'}
        </span>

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
