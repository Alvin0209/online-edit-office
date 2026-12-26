import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  DEFINED_NAME_PLUGIN_KEY,
  UniverYjsModel,
  YDOC_ROOTS,
  initializeUnifiedYDoc,
} from '../index.js';

describe('UniverYjsModel O(1) Accessors, Incremental Y.Map Storage & Batch Performance', () => {
  it('supports O(1) sheet metadata/chart accessors and incremental Y.Map styles/pluginResources with legacy compatibility', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'doc-perf-1', docType: 'sheet', title: 'Perf Book' });
    const model = new UniverYjsModel(ydoc);
    const sheetId = model.getActiveSheetId()!;
    expect(sheetId).toBeTruthy();
    expect(model.getSheetOrder()).toEqual([sheetId]);
    expect(model.getSheetName(sheetId)).toBeTruthy();
    expect(model.hasCharts()).toBe(false);

    // Incremental Y.Map styles
    model.upsertStyles({ s1: { bl: 1, fs: 12 }, s2: { bg: { rgb: '#EFF6FF' } } });
    const wbMap = ydoc.getMap(YDOC_ROOTS.WORKBOOK);
    expect(wbMap.get('styles')).toBeInstanceOf(Y.Map);
    expect(model.getStyle('s1')).toEqual({ bl: 1, fs: 12 });
    expect(model.getStyles()).toEqual({ s1: { bl: 1, fs: 12 }, s2: { bg: { rgb: '#EFF6FF' } } });

    // Legacy plain-object resources migration into pluginResources Y.Map
    wbMap.set('resources', [{ name: 'SHEET_FILTER_PLUGIN', data: JSON.stringify({ [sheetId]: { ref: { startRow: 0 } } }) }]);
    expect(model.getPluginResource('SHEET_FILTER_PLUGIN')).toEqual({ [sheetId]: { ref: { startRow: 0 } } });
    model.upsertPluginResource('SHEET_NOTE_PLUGIN', () => ({ [sheetId]: { n1: { note: 'hi' } } }));
    expect(wbMap.get('pluginResources')).toBeInstanceOf(Y.Map);
    expect(model.getPluginResource('SHEET_FILTER_PLUGIN')).toEqual({ [sheetId]: { ref: { startRow: 0 } } });
    expect(model.getPluginResource('SHEET_NOTE_PLUGIN')).toEqual({ [sheetId]: { n1: { note: 'hi' } } });

    // Defined names O(1) round-trip
    model.setDefinedNames([
      { id: 'dn1', name: 'TAX_RATE', formulaOrRefString: '=0.13', comment: 'VAT' },
    ]);
    expect(model.listDefinedNames()).toEqual([
      { id: 'dn1', name: 'TAX_RATE', formulaOrRefString: '=0.13', comment: 'VAT' },
    ]);
    expect(model.getPluginResource(DEFINED_NAME_PLUGIN_KEY)).toBeDefined();

    // Chart O(1) check
    model.upsertChart({
      sheetId,
      chartType: 'column',
      title: 'Revenue',
      dataRange: 'A1:B5',
      x: 40,
      y: 40,
      w: 420,
      h: 260,
    });
    expect(model.hasCharts()).toBe(true);
    expect(model.hasCharts(sheetId)).toBe(true);
    expect(model.hasCharts('non-existent')).toBe(false);
    expect(model.getSheetMeta(sheetId)?.id).toBe(sheetId);
  });

  it('batches 10,000 cell writes in O(N+K) time and moves rows/columns without data loss', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'doc-batch-1', docType: 'sheet', title: 'Batch Book' });
    const model = new UniverYjsModel(ydoc);
    const sheetId = model.getActiveSheetId()!;

    const updates = [];
    for (let r = 0; r < 1000; r++) {
      for (let c = 0; c < 10; c++) {
        updates.push({ row: r, col: c, cell: { v: r * 10 + c, t: 2 } });
      }
    }
    const t0 = performance.now();
    model.setRangeCells(sheetId, updates);
    const elapsedMs = performance.now() - t0;
    expect(elapsedMs).toBeLessThan(3000);

    // Move row 0 to before row 3 -> original row 0 becomes row 2
    model.moveRows(sheetId, 0, 1, 3);
    // Move col 0 to before col 3 -> original col 0 becomes col 2
    model.moveColumns(sheetId, 0, 1, 3);

    const snap = model.toWorkbookSnapshot();
    const cells = snap.sheets[sheetId].cellData;
    expect(cells[2][2]?.v).toBe(0); // original (0,0) moved to (2,2)
    expect(cells[0][0]?.v).toBe(11); // original (1,1) shifted to (0,0)
  });
});
