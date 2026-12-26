import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import * as Y from 'yjs';
import { UniverYjsModel } from '@online-office/shared-schema';
import { populateSheetYDocFromXlsxHighFidelity } from '../xlsx-importer.js';
import { exportXlsx } from '../../../web/src/exporters/xlsxExporter.js';

function colLetters(colIdx: number): string {
  let n = colIdx + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

describe('Excel Streaming Importer, Native Chart Import & Hyperlink Export Benchmark Suite', () => {
  it('streams 10,000 cells + definedNames + ISO date t="d" + ECMA-376 column padding + native OOXML chart', async () => {
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`,
    );
    zip.file(
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Summary" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>
    <definedName name="TAX_RATE">0.13</definedName>
    <definedName name="SALES_RANGE">Summary!$B$2:$B$5</definedName>
  </definedNames>
</workbook>`,
    );
    zip.file(
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
    );
    zip.file(
      'xl/styles.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
</styleSheet>`,
    );
    zip.file(
      'xl/sharedStrings.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
  <si><t>Quarter</t></si>
  <si><t>Revenue</t></si>
  <si><t>Q1</t></si>
  <si><t>Q2</t></si>
</sst>`,
    );

    const rowsXml: string[] = [];
    rowsXml.push('<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="d"><v>2026-06-15T00:00:00Z</v></c></row>');
    rowsXml.push('<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>1200</v></c></row>');
    rowsXml.push('<row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3"><v>1850</v></c></row>');
    for (let r = 4; r <= 1003; r++) {
      const cells: string[] = [];
      for (let c = 0; c < 10; c++) {
        cells.push(`<c r="${colLetters(c)}${r}" s="0"><v>${r * 10 + c}</v></c>`);
      }
      rowsXml.push(`<row r="${r}">${cells.join('')}</row>`);
    }

    zip.file(
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <cols><col min="1" max="1" width="14" customWidth="1"/></cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <drawing r:id="rIdDraw1"/>
</worksheet>`,
    );
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
    );
    zip.file(
      'xl/drawings/drawing1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic>
    </xdr:graphicFrame>
  </xdr:twoCellAnchor>
</xdr:wsDr>`,
    );
    zip.file(
      'xl/drawings/_rels/drawing1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`,
    );
    zip.file(
      'xl/charts/chart1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Quarterly Revenue</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/><c:grouping val="clustered"/>
        <c:ser>
          <c:tx><c:strRef><c:f>Summary!$B$1</c:f></c:strRef></c:tx>
          <c:cat><c:strRef><c:f>Summary!$A$2:$A$3</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Summary!$B$2:$B$3</c:f></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>`,
    );

    const buffer = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    await populateSheetYDocFromXlsxHighFidelity({
      ydoc,
      docId: 'bench-10k',
      title: 'Bench10k',
      buffer,
    });

    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sid = snap.sheetOrder[0];
    const sheet = snap.sheets[sid];

    // 1. All 10,000+ cells streamed accurately
    expect(sheet.cellData[0][0]?.v).toBe('Quarter');
    expect(sheet.cellData[1002][9]?.v).toBe(10039);

    // 2. ISO date t="d" converted to numeric Excel serial (t=2)
    expect(sheet.cellData[0][2]?.t).toBe(2);
    expect(typeof sheet.cellData[0][2]?.v).toBe('number');
    expect(Number(sheet.cellData[0][2]?.v)).toBeGreaterThan(46000);

    // 3. Column width includes ECMA-376 +5px padding (14 * 7 + 5 = 103)
    expect(sheet.columnData?.[0]?.w).toBeGreaterThanOrEqual(100);

    // 4. Defined names imported
    const dns = model.listDefinedNames();
    expect(dns.some((d) => d.name === 'TAX_RATE')).toBe(true);
    expect(dns.some((d) => d.name === 'SALES_RANGE')).toBe(true);

    // 5. Native OOXML chart imported with anchor & title
    const charts = model.listCharts(sid);
    expect(charts.length).toBe(1);
    expect(charts[0].title).toBe('Quarterly Revenue');
    expect(charts[0].chartType).toBe('column');
    expect(charts[0].anchorCol).toBe(4);
    expect(charts[0].anchorRow).toBe(1);
  });

  it('preserves cell hyperlinks with styled rich-text runs during XLSX export', async () => {
    const result = await exportXlsx({
      id: 'wb-link',
      name: 'Hyperlink Test',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Links',
          rowCount: 10,
          columnCount: 5,
          mergeData: [],
          cellData: {
            0: {
              0: {
                v: 'OpenAI',
                t: 1,
                p: {
                  body: {
                    dataStream: 'OpenAI\r\n',
                    textRuns: [{ st: 0, ed: 6, ts: { cl: { rgb: '#2563EB' }, ul: { s: 1 } } }],
                    customRanges: [
                      {
                        rangeId: 'hl1',
                        rangeType: 0,
                        startIndex: 0,
                        endIndex: 5,
                        properties: { url: 'https://openai.com', tooltip: 'Visit OpenAI' },
                      },
                    ],
                  },
                },
              },
            },
          },
        },
      },
      definedNames: [{ id: 'dn1', name: 'LINK_CELL', formulaOrRefString: 'Links!$A$1' }],
    });

    const outZip = await JSZip.loadAsync(result.buffer);
    const relsXml = await outZip.file('xl/worksheets/_rels/sheet1.xml.rels')?.async('string');
    const sheetXml = await outZip.file('xl/worksheets/sheet1.xml')?.async('string');
    const wbXml = await outZip.file('xl/workbook.xml')?.async('string');

    expect(sheetXml).toContain('<hyperlinks>');
    expect(relsXml).toContain('https://openai.com');
    expect(wbXml).toContain('LINK_CELL');
  });
});
