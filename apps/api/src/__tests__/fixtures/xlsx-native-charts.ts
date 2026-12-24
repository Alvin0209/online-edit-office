import type { SheetChartConfig, SheetChartType, WorkbookSnapshotView } from '@online-office/shared-schema';
import ExcelJS from 'exceljs';

export const amountSheet = "利润 & O'Brien";
export const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X2dIAAAAASUVORK5CYII=';
export const chartTypes: SheetChartType[] = [
  'column', 'stacked_column', 'bar', 'line', 'area', 'pie', 'doughnut', 'combo', 'scatter',
];

export function nativeChartFixture() {
  const book = new ExcelJS.Workbook();
  const snapshot: WorkbookSnapshotView = {
    id: 'financial', name: '利润分析', sheetOrder: ['amounts', 'dashboard'], sheets: {}, charts: [],
  };
  for (const [id, name] of [['amounts', amountSheet], ['dashboard', '看板']]) {
    book.addWorksheet(name);
    snapshot.sheets[id] = { id, name, rowCount: 200, columnCount: 30, mergeData: [], cellData: {} };
  }

  const sheet = book.getWorksheet(amountSheet)!;
  const rows = [
    ['项目', '本期', '上期', '月份'],
    ['收入 & 其他', 128000000, 115000000, 1],
    ['支出 <含税>', 132500000, 100000000, 2],
    ['利润', -4500000, 15000000, 3],
  ];
  rows.forEach((row, index) => {
    sheet.addRow(row);
    snapshot.sheets.amounts.cellData[index] = Object.fromEntries(row.map((v, col) => [col, { v }]));
  });
  sheet.getCell('B4').value = { formula: 'B2-B3', result: -4500000 };
  snapshot.sheets.amounts.cellData[3][1].f = '=B2-B3';
  sheet.getCell('A2').note = '保留批注';
  const logo = book.addImage({ base64: png, extension: 'png' });
  book.getWorksheet('看板')!.addImage(logo, 'A1:C3');

  const charts: SheetChartConfig[] = chartTypes.map((chartType, i) => ({
    id: `chart${i}`, sheetId: 'amounts', chartType, title: `<利润> & ${chartType}`,
    x: 0, y: 0, w: 480, h: 300, anchorRow: i * 18, anchorCol: 5, anchorColOffset: 4,
    dataRange: 'A1:C4', showLegend: true, showDataLabels: true,
    ...(chartType === 'scatter' && {
      categoriesRange: 'D2:D4', series: [{ name: '本期', valuesRange: 'B2:B4' }],
    }),
  }));
  const ref = "'利润 & O''Brien'!";
  charts.push({
    ...charts[0], id: 'cross-sheet', sheetId: 'dashboard', title: '跨工作表', dataRange: undefined,
    categoriesRange: ref + 'A2:A4',
    series: [{ name: '本期', valuesRange: ref + 'B2:B4', color: '#16A34A' }],
  });
  snapshot.charts = charts;
  return { book, snapshot, charts };
}
