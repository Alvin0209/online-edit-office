import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { initializeUnifiedYDoc, UniverYjsModel } from '@online-office/shared-schema';
import { applyWorksheetMerges, excelFormulaValue, prepareXlsxSnapshot } from '../../../web/src/exporters/xlsxCells.js';
import { populateSheetYDocFromXlsxHighFidelity } from '../xlsx-importer.js';

const titleRange = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 4 };
const formula = '=C19+C20-C21';

function profitSheet() {
  const doc = new Y.Doc();
  initializeUnifiedYDoc(doc, { docId: 'test-xlsx-profit', docType: 'sheet', title: '利润表' });
  const model = new UniverYjsModel(doc);
  // Discard the initial quarterly budget before constructing this isolated profit sheet.
  const initial = model.toWorkbookSnapshot().sheets.sheet_01.cellData;
  model.setRangeCells('sheet_01', Object.entries(initial).flatMap(([r, row]) =>
    Object.keys(row).map(c => ({ row: Number(r), col: Number(c), cell: null }))));
  model.setRangeCells('sheet_01', [
    { row: 0, col: 0, cell: { v: '利润表' } },
    { row: 0, col: 1, cell: { v: '利润表' } },
    { row: 18, col: 2, cell: { v: 680000 } },
    { row: 19, col: 2, cell: { v: 420000 } },
    { row: 20, col: 2, cell: { v: 5600000 } },
    { row: 21, col: 2, cell: { f: formula, v: 2100000, t: 2 } },
  ]);
  return model;
}

describe('XLSX formula results and merged cells', () => {
  it('shares one unformatted value with the chart snapshot and the actual XLSX, leaving Y.Doc untouched', async () => {
    const model = profitSheet();
    model.addMerges('sheet_01', [titleRange]);
    const source = model.toWorkbookSnapshot();
    const live = { f: formula, v: -4500000, t: 2 };
    const snapshot = prepareXlsxSnapshot(source, {
      getSheetBySheetId: () => ({
        getSheet: () => ({
          getCellWithFilteredInterceptors: (row, col, _key, filter) => {
            expect([row, col]).toEqual([21, 2]);
            expect(filter({})).toBe(true);
            if (filter({ displayOnly: true })) return { f: formula, v: '(4,500,000.00)', t: 2 };
            return live;
          },
        }),
      }),
    });
    live.v = 123;
    const sheet = snapshot.sheets.sheet_01;
    expect(sheet.cellData[21][2].v).toBe(-4500000);
    expect(source.sheets.sheet_01.cellData[21][2].v).toBe(2100000);
    expect(model.toWorkbookSnapshot().sheets.sheet_01.cellData[21][2].v).toBe(2100000);

    const wb = new ExcelJS.Workbook();
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.addWorksheet('利润表');
    for (const [r, row] of Object.entries(sheet.cellData)) {
      for (const [c, cell] of Object.entries(row)) {
        ws.getCell(Number(r) + 1, Number(c) + 1).value = cell.f ? excelFormulaValue(cell) : cell.v ?? null;
      }
    }
    ws.getCell('A1').alignment = { horizontal: 'center' };
    ws.getCell('E1').border = { right: { style: 'thick' } };
    applyWorksheetMerges(ws, sheet);
    expect(ws.getCell('E1').border.right?.style).toBe('thick');
    expect(ws.getCell('A1').alignment.horizontal).toBe('center');

    const buffer = Buffer.from(await wb.xlsx.writeBuffer());
    const zip = await JSZip.loadAsync(buffer);
    expect(await zip.file('xl/workbook.xml')!.async('string')).toContain('fullCalcOnLoad="1"');
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('<mergeCell ref="A1:E1"/>');
    expect(xml).toContain('<f>C19+C20-C21</f><v>-4500000</v>');
    const ydoc = new Y.Doc();
    await populateSheetYDocFromXlsxHighFidelity({ ydoc, docId: 'test-reimport', title: '利润表', buffer });
    const readback = new UniverYjsModel(ydoc).toWorkbookSnapshot();
    const output = readback.sheets[readback.sheetOrder[0]];
    expect(output.cellData[21][2]).toMatchObject({ f: formula, v: -4500000 });
    expect(output.mergeData).toEqual([titleRange]);
    expect(output.cellData[0][0].v).toBe('利润表');
    expect(output.cellData[0][1]?.v).toBeUndefined();
  });

  it('ignores results of a concurrently replaced formula', () => {
    const snapshot = prepareXlsxSnapshot(profitSheet().toWorkbookSnapshot(), {
      getSheetBySheetId: () => ({ getSheet: () => ({ getCellRaw: () => ({ f: '=C20', v: 420000 }) }) }),
    });
    expect(snapshot.sheets.sheet_01.cellData[21][2]).toMatchObject({ f: formula, v: 2100000 });
  });

  it('preserves zero, boolean, text and Excel error results without manufacturing values for empty caches', () => {
    expect(excelFormulaValue({ f: '=A1', v: 0 })).toEqual({ formula: 'A1', result: 0 });
    expect(excelFormulaValue({ f: '=A1', v: 0, t: 3 }).result).toBe(false);
    expect(excelFormulaValue({ f: '=A1', v: '123.4', t: 2 }).result).toBe(123.4);
    expect(excelFormulaValue({ f: '=A1', v: '00123', t: 1 }).result).toBe('00123');
    expect(excelFormulaValue({ f: '=1/0', v: '#DIV/0!' }).result).toEqual({ error: '#DIV/0!' });
    expect(excelFormulaValue({ f: '="#N/A"', v: '#N/A' }).result).toBe('#N/A');
    expect(excelFormulaValue({ f: '=A1' })).toEqual({ formula: 'A1' });
    expect(excelFormulaValue({ f: '=A1', v: NaN })).toEqual({ formula: 'A1' });
  });

  it('requires explicit merge metadata and rejects live merges that would overwrite different content', () => {
    const model = profitSheet();
    expect(prepareXlsxSnapshot(model.toWorkbookSnapshot()).sheets.sheet_01.mergeData).toEqual([]);
    const live = { getSheetBySheetId: () => ({ getSheet: () => ({ getMergeData: () => [titleRange] }) }) };
    expect(prepareXlsxSnapshot(model.toWorkbookSnapshot(), live).sheets.sheet_01.mergeData).toEqual([titleRange]);
    const footer = { ...titleRange, startRow: 25, endRow: 25 };
    model.addMerges('sheet_01', [footer]);
    expect(prepareXlsxSnapshot(model.toWorkbookSnapshot(), live).sheets.sheet_01.mergeData).toEqual([footer, titleRange]);
    model.setRangeCells('sheet_01', [{ row: 0, col: 2, cell: { v: '本期金额' } }]);
    expect(prepareXlsxSnapshot(model.toWorkbookSnapshot(), live).sheets.sheet_01.mergeData).toEqual([footer]);
  });
});
