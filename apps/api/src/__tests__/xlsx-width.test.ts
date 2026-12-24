import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { fitNumericColumnWidths } from '../../../web/src/exporters/xlsxColumnWidth.js';
import { exportXlsx } from '../../../web/src/exporters/xlsxExporter.js';
import { nativeChartFixture } from './fixtures/xlsx-native-charts.js';

describe('XLSX numeric widths', () => {
  it('expands formatted amounts and formulas without changing values, precision or the online columns', async () => {
    const { snapshot } = nativeChartFixture();
    snapshot.charts = [];
    const sheet = snapshot.sheets.amounts;
    sheet.columnData = { 1: { w: 60 }, 2: { w: 210 }, 4: { w: 60 } };
    snapshot.styles = { money: { fs: 12, bl: 1, n: { pattern: '#,##0.00;[Red](#,##0.00);"-"' } } };
    sheet.cellData[1][1].s = 'money';
    sheet.cellData[2][2].s = 'money';
    sheet.cellData[3][4] = { f: '=B4', v: -4500000, s: 'money' };
    const out = await exportXlsx(snapshot);
    const restored = new ExcelJS.Workbook();
    await restored.xlsx.load(Buffer.from(out.buffer));
    const ws = restored.worksheets[0];
    expect(ws.getColumn('B').width).toBeGreaterThanOrEqual(18);
    expect(ws.getColumn('C').width).toBe(30);
    expect(ws.getColumn('E').width).toBeGreaterThanOrEqual(18);
    expect(ws.getCell('B2').value).toBe(128000000);
    expect(ws.getCell('E4').value).toMatchObject({ formula: 'B4', result: -4500000 });
    expect(ws.getCell('E4').numFmt).toBe('#,##0.00;[Red](#,##0.00);"-"');
    expect(sheet.columnData[1].w).toBe(60);
  });

  it('accounts for dates, currencies, percentages and missing caches, leaving hidden and merged cells alone', () => {
    const sheet = new ExcelJS.Workbook().addWorksheet('Report');
    for (let col = 1; col <= 9; col++) sheet.getColumn(col).width = 4;
    sheet.addRow([45678, -1.2345, 1250000, { formula: 'B1*C1' }, 123456789, 123456789, null, 'Long title', 123456789]);
    sheet.getCell('A1').numFmt = 'yyyy-mm-dd';
    sheet.getCell('B1').numFmt = '0.00%';
    sheet.getCell('C1').numFmt = '"￥"#,##0.00';
    sheet.getCell('D1').numFmt = '#,##0.00';
    sheet.getColumn(5).hidden = true;
    sheet.mergeCells('F1:G1');
    sheet.getCell('I1').alignment = { shrinkToFit: true };
    fitNumericColumnWidths(sheet);
    expect(sheet.getColumn(1).width).toBeGreaterThanOrEqual(11);
    expect(sheet.getColumn(2).width).toBeGreaterThanOrEqual(9);
    expect(sheet.getColumn(3).width).toBeGreaterThanOrEqual(15);
    expect(sheet.getColumn(4).width).toBeGreaterThanOrEqual(16);
    expect(sheet.getCell('D1').result).toBeUndefined();
    for (let col = 5; col <= 9; col++) expect(sheet.getColumn(col).width).toBe(4);
  });
});
