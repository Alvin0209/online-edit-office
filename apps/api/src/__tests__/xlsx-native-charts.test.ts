import { describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { nativeChartFixture, png } from './fixtures/xlsx-native-charts.js';
import { writeXlsxWithCharts } from '../../../web/src/exporters/xlsxCharts.js';
import { exportXlsx } from '../../../web/src/exporters/xlsxExporter.js';
import { prepareXlsxSnapshot } from '../../../web/src/exporters/xlsxCells.js';

const xml = (zip: JSZip, name: string) => zip.file(name)!.async('string');
const chart = (zip: JSZip, i: number) => xml(zip, `xl/charts/chart${i}.xml`);

describe('Linked Excel charts', () => {
  it('writes nine native chart types plus a cross-sheet chart, retaining notes and an existing picture', async () => {
    const { book, snapshot } = nativeChartFixture();
    book.worksheets[0].getCell('B2').font = { name: '宋体', bold: true, size: 12, color: { argb: 'FF2563EB' } };
    const renderFallback = vi.fn();
    const result = await writeXlsxWithCharts(book, snapshot, { renderFallback });
    expect(result).toMatchObject({ nativeCount: 10, fallbackCount: 0, skippedCount: 0 });
    expect(renderFallback).not.toHaveBeenCalled();
    const zip = await JSZip.loadAsync(result.buffer);
    for (const part of zip.file(/\.(?:xml|rels)$/)) {
      new SaxesParser({ xmlns: true }).write(await part.async('string')).close();
    }
    const types = await xml(zip, '[Content_Types].xml');
    expect(await xml(zip, 'xl/styles.xml')).toContain('<font><b/><sz val="12"/><color rgb="FF2563EB"/><name val="宋体"/></font>');
    expect(types.match(/drawingml\.chart\+xml/g)).toHaveLength(10);
    expect(types.match(/officedocument\.drawing\+xml/g)).toHaveLength(2);
    expect(zip.file(/^xl\/media\/.+/)).toHaveLength(1);
    expect(await zip.file('xl/media/image1.png')!.async('base64')).toBe(png);
    expect(await xml(zip, 'xl/comments1.xml')).toContain('保留批注');
    const first = await xml(zip, 'xl/worksheets/sheet1.xml');
    expect(first).toMatch(/<drawing r:id="rId3"\/><legacyDrawing/);
    expect(await xml(zip, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain('Target="../drawings/drawing2.xml"');
    const drawing = await xml(zip, 'xl/drawings/drawing2.xml');
    expect(drawing.match(/<xdr:graphicFrame /g)).toHaveLength(9);
    expect(drawing).toContain('<xdr:colOff>38100</xdr:colOff>');
    expect(drawing).toContain('<xdr:ext cx="4572000" cy="2857500"/>');
    expect(drawing).not.toContain('<xdr:pic>');
    const mixed = await xml(zip, 'xl/drawings/drawing1.xml');
    expect(mixed).toContain('<xdr:pic>');
    expect(mixed).toContain('<xdr:cNvPr id="2" name="Chart 2"/>');
    expect(mixed).toContain('r:id="rId2"');
    const rels = await xml(zip, 'xl/drawings/_rels/drawing1.xml.rels');
    expect(rels).toContain('Target="../media/image1.png"');
    expect(rels).toContain('Target="../charts/chart10.xml"');
    const expected = ['barChart', 'barChart', 'barChart', 'lineChart', 'areaChart', 'pieChart', 'doughnutChart', 'lineChart', 'scatterChart'];
    for (const [i, tag] of expected.entries()) {
      const part = await chart(zip, i + 1);
      expect(part).toContain('<c:chart>');
      expect(part).toContain(`<c:${tag}>`);
      expect(part).toContain('!$B$2:$B$4');
      expect(part).toContain('<c:pt idx="2"><c:v>-4500000</c:v>');
    }
    expect(await chart(zip, 1)).toContain('!$C$2:$C$4');
    expect(await chart(zip, 1)).toContain('&lt;利润&gt; &amp; column');
    expect(await chart(zip, 2)).toContain('<c:overlap val="100"/>');
    expect(await chart(zip, 3)).toContain('<c:barDir val="bar"/>');
    expect(await chart(zip, 6)).toContain('<c:showPercent val="1"/>');
    expect(await chart(zip, 7)).toContain('<c:holeSize val="56"/>');
    expect(await chart(zip, 8)).toMatch(/<c:barChart>.*<c:lineChart>.*<c:axId val="40"\/>.*<c:axPos val="r"\/>/);
    expect(await chart(zip, 9)).toMatch(/<c:xVal><c:numRef>.*!\$D\$2:\$D\$4.*<c:yVal><c:numRef>/);
    const cross = await chart(zip, 10);
    expect(cross).toContain("<c:f>'利润 &amp; O''Brien'!$A$2:$A$4</c:f>");
    expect(cross).toContain('<a:srgbClr val="16A34A"/>');
  });

  it('uses the current, unformatted result in worksheet and chart and preserves the full range past the preview limit', async () => {
    const { snapshot, charts } = nativeChartFixture();
    const amounts = snapshot.sheets.amounts;
    amounts.cellData[3][1].v = 2100000;
    amounts.cellData[108] = { 0: { v: '末行' }, 1: { v: 12000 } };
    snapshot.charts = [{ ...charts[0], dataRange: 'A1:B109' }];
    const prepared = prepareXlsxSnapshot(snapshot, {
      getSheetBySheetId: () => ({ getSheet: () => ({ getCellRaw: () => ({ f: '=B2-B3', v: -4500000 }) }) }),
    });
    const { buffer, nativeCount } = await exportXlsx(prepared);
    expect(nativeCount).toBe(1);
    const zip = await JSZip.loadAsync(buffer);
    expect(await xml(zip, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
    expect(await xml(zip, 'xl/worksheets/sheet1.xml')).toContain('<f>B2-B3</f><v>-4500000</v>');
    const part = await chart(zip, 1);
    expect(part).toContain('!$B$2:$B$109');
    expect(part).toContain('<c:pt idx="2"><c:v>-4500000</c:v>');
    expect(part).toContain('<c:pt idx="107"><c:v>12000</c:v>');
    expect(part).not.toContain('<c:pt idx="4">');
    expect(await xml(zip, 'xl/worksheets/sheet1.xml')).toContain('<drawing r:id="rId1"/>');
    expect(zip.file(/^xl\/media\/.+/)).toHaveLength(0);
  });

  it('links explicit horizontal series with headers, one-column ranges and wide tables without dropping the first series', async () => {
    const { snapshot, charts } = nativeChartFixture();
    const rows = snapshot.sheets.dashboard.cellData;
    rows[0] = { 0: { v: '月份' }, 1: { v: '一月' }, 2: { v: '二月' } };
    rows[1] = { 0: { v: '成本' }, 1: { v: 0 }, 2: { v: -2 } };
    snapshot.charts = [
      { ...charts[3], sheetId: 'dashboard', categoriesRange: 'A1:C1', series: [{ valuesRange: 'A2:C2' }], smooth: true },
      { ...charts[0], dataRange: 'B1:B4', showLegend: false },
      { ...charts[0], dataRange: 'A1:D2' },
    ];
    const zip = await JSZip.loadAsync((await exportXlsx(snapshot)).buffer);
    const horizontal = await chart(zip, 1);
    expect(horizontal).toContain("'看板'!$B$1:$C$1");
    expect(horizontal).toContain("'看板'!$B$2:$C$2");
    expect(horizontal).toContain('<c:pt idx="0"><c:v>0</c:v>');
    expect(horizontal).toContain('<c:smooth val="1"/>');
    const single = await chart(zip, 2);
    expect(single).not.toContain('<c:legend>');
    expect(single).not.toContain('<c:cat>');
    expect(single).toContain('!$B$2:$B$4');
    const wide = await chart(zip, 3);
    expect(wide.match(/<c:ser>/g)).toHaveLength(3);
    expect(wide).toContain('!$B$2</c:f>');
  });

  it('aligns long categories using actual range lengths and separates grid sizing from manual sizing', async () => {
    const { snapshot, charts } = nativeChartFixture();
    const spec = {
      ...charts[0], colSpan: 6, rowSpan: 14, categoriesRange: 'A2:A231', series: [{ valuesRange: 'B1:B231' }],
    };
    snapshot.charts = [spec, { ...spec, id: 'manual', anchorRow: 16, customSized: true }];
    const zip = await JSZip.loadAsync((await exportXlsx(snapshot)).buffer);
    expect(await chart(zip, 1)).toContain('!$A$2:$A$231');
    expect(await chart(zip, 1)).toContain('!$B$2:$B$231');
    const drawing = await xml(zip, 'xl/drawings/drawing1.xml');
    expect(drawing).toMatch(/<xdr:twoCellAnchor>.*<xdr:to><xdr:col>11<\/xdr:col>.*<xdr:row>14<\/xdr:row>/);
    expect(drawing).toMatch(/<xdr:oneCellAnchor>.*<xdr:ext cx="4572000" cy="2857500"\/>/);
  });

  it('reports broken references explicitly and serializes any fallback image alongside good editable charts', async () => {
    const { snapshot, charts } = nativeChartFixture();
    snapshot.charts = [
      { ...charts[0], dataRange: 'Deleted!A1:B4' },
      charts[0],
      { ...charts[0], dataRange: 'XFE1:XFF4' },
    ];
    const renderer = vi.fn().mockResolvedValueOnce(png).mockResolvedValueOnce(null);
    const out = await exportXlsx(snapshot, { renderFallback: renderer });
    expect(out).toMatchObject({ nativeCount: 1, fallbackCount: 1, skippedCount: 1 });
    const zip = await JSZip.loadAsync(out.buffer);
    expect(zip.file(/^xl\/media\/.+/)).toHaveLength(1);
    expect(zip.file(/^xl\/charts\/.+/)).toHaveLength(1);
    const drawing = await xml(zip, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('<xdr:pic>');
    expect(drawing).toContain('<xdr:graphicFrame ');
  });
});
