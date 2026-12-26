import JSZip from 'jszip';
import * as Y from 'yjs';
import { describe, expect, it } from 'vitest';
import {
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';
import { parseDocxHighFidelity } from '../docx-importer.js';
import { detectDocTypeFromFileName, detectOoxmlImportWarnings } from '../file-importer.js';
import {
  extractRawFontFromFntData,
  populateSlideYDocFromPptxHighFidelity,
} from '../pptx-importer.js';
import { populateSheetYDocFromXlsxHighFidelity } from '../xlsx-importer.js';

const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X2dIAAAAASUVORK5CYII=',
  'base64',
);

async function makeRichSyntheticDocx(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/><Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/img1.png"/></Relationships>`,
  );
  zip.file('word/media/img1.png', TINY_PNG);
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <w:body>
        <w:p>
          <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
          <w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>Architecture Report</w:t></w:r>
        </w:p>
        <w:p>
          <w:commentRangeStart w:id="1"/>
          <w:hyperlink r:id="rIdLink"><w:r><w:t>Official Spec</w:t></w:r></w:hyperlink>
          <w:ins w:id="2" w:author="CTO"><w:r><w:t> Updated</w:t></w:r></w:ins>
        </w:p>
        <w:p>
          <w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
        </w:p>
        <w:tbl>
          <w:tr>
            <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Merged Header</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>Left Cell</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>Right Cell</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      </w:body>
    </w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function makeRichSyntheticXlsx(includeMacroAndPivot = false): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Budget" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
  );
  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
      <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1D4ED8"/></patternFill></fill></fills>
      <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
      <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/></cellXfs>
    </styleSheet>`,
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>
      <cols><col min="1" max="2" width="24" customWidth="1"/></cols>
      <sheetData>
        <row r="1"><c r="A1" t="inlineStr" s="1"><is><t>Q4 Revenue Summary</t></is></c></row>
        <row r="2"><c r="A2" t="inlineStr"><is><t>North</t></is></c><c r="B2"><v>1200</v></c></row>
        <row r="3"><c r="A3" t="inlineStr"><is><t>South</t></is></c><c r="B3"><v>2300</v></c></row>
        <row r="4"><c r="A4" t="inlineStr"><is><t>Total</t></is></c><c r="B4"><f>SUM(B2:B3)</f><v>3500</v></c></row>
      </sheetData>
      <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
    </worksheet>`,
  );
  if (includeMacroAndPivot) {
    zip.file('xl/vbaProject.bin', Buffer.from('FAKE_MACRO'));
    zip.file('xl/pivotTables/pivotTable1.xml', '<pivotTableDefinition/>');
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function makeRichSyntheticPptx(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
  );
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`,
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:cSld>
        <p:spTree>
          <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr/>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="914400" y="685800"/><a:ext cx="10363200" cy="1143000"/></a:xfrm></p:spPr>
            <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1" sz="3200"/><a:t>CTO Review Deck</a:t></a:r></a:p></p:txBody>
          </p:sp>
        </p:spTree>
      </p:cSld>
    </p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>`,
  );
  zip.file(
    'ppt/notesSlides/notesSlide1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Remember to demo live rollback</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('Offline OOXML Importers & Compatibility Warnings', () => {
  it('detects document types across modern and macro Office extensions', () => {
    expect(detectDocTypeFromFileName('spec.docx')).toBe('doc');
    expect(detectDocTypeFromFileName('budget.xlsx')).toBe('sheet');
    expect(detectDocTypeFromFileName('macros.xlsm')).toBe('sheet');
    expect(detectDocTypeFromFileName('deck.pptx')).toBe('slide');
    expect(detectDocTypeFromFileName('contract.pdf')).toBe('pdf');
  });

  it('imports synthetic .docx with headings, links, images, merged tables, and surfaces tracked-change warnings', async () => {
    const buffer = await makeRichSyntheticDocx();
    const warnings = await detectOoxmlImportWarnings('.docx', buffer);
    expect(warnings.some((w) => w.code === 'DOCX_TRACK_CHANGES')).toBe(true);

    const ydoc = new Y.Doc();
    const parsed = await parseDocxHighFidelity({ ydoc, buffer });
    expect(parsed.tableCount).toBe(1);
    expect(parsed.imageCount).toBe(1);
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    frag.insert(0, parsed.elements);
    const serialized = frag.toString();
    expect(serialized).toContain('Architecture Report');
    expect(serialized).toContain('Merged Header');
    expect(serialized).toContain('https://example.com');
  });

  it('imports synthetic .xlsx with styles, formulas, merges, frozen panes, and detects VBA/pivot warnings', async () => {
    const buffer = await makeRichSyntheticXlsx(true);
    const warnings = await detectOoxmlImportWarnings('.xlsm', buffer);
    expect(warnings.some((w) => w.code === 'XLSX_VBA_MACROS')).toBe(true);
    expect(warnings.some((w) => w.code === 'XLSX_PIVOT_TABLES')).toBe(true);

    const ydoc = new Y.Doc();
    await populateSheetYDocFromXlsxHighFidelity({
      ydoc,
      docId: 'test-xlsx-1',
      title: 'Budget',
      buffer,
    });
    const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
    const sid = snap.sheetOrder[0];
    const sheet = snap.sheets[sid];
    expect(sheet.name).toBe('Budget');
    expect(sheet.cellData[0]?.[0]?.v).toBe('Q4 Revenue Summary');
    expect(sheet.cellData[3]?.[1]?.f).toBe('=SUM(B2:B3)');
    expect(sheet.cellData[3]?.[1]?.v).toBe(3500);
    expect(sheet.mergeData?.length).toBeGreaterThanOrEqual(1);
    expect(sheet.freeze?.ySplit).toBe(1);
    expect(Object.keys(snap.styles ?? {}).length).toBeGreaterThanOrEqual(1);
  });

  it('imports synthetic .pptx with slide text, layout dimensions, and speaker notes', async () => {
    const buffer = await makeRichSyntheticPptx();
    const ydoc = new Y.Doc();
    ydoc.getMap(YDOC_ROOTS.META).set('docType', 'slide');
    ydoc.getMap(YDOC_ROOTS.META).set('title', 'CTO Review Deck');
    await populateSlideYDocFromPptxHighFidelity({
      ydoc,
      buffer,
    });
    const slides = new SlidesYjsModel(ydoc).listSlides();
    expect(slides).toHaveLength(1);
    expect(slides[0].elements.some((e) => e.content.includes('CTO Review Deck'))).toBe(true);
    expect(slides[0].notes).toContain('Remember to demo live rollback');
    expect(slides[0].sourcePartPath).toBe('ppt/slides/slide1.xml');
    expect(slides[0].sourceOrder).toBe(0);
    expect(slides[0].sourceFingerprint).toMatch(/^[0-9a-f]{8}$/);
    expect(ydoc.getMap(YDOC_ROOTS.META).get('pptxSource')).toMatchObject({
      version: 1,
      slides: [{ partPath: 'ppt/slides/slide1.xml' }],
    });
    expect(extractPlainTextExcerpt(ydoc)).toContain('CTO Review Deck');
  });

  it('keeps unusual slide aspect ratios and preserves DrawingML text controls', async () => {
    const zip = new JSZip();
    zip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="20000000" cy="2000000"/></p:presentation>`,
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`,
    );
    zip.file(
      'ppt/slides/slide1.xml',
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Vertical text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="4000000" cy="1500000"/></a:xfrm><a:solidFill><a:srgbClr val="102030"/></a:solidFill></p:spPr><p:txBody><a:bodyPr vert="vert" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:buChar char="•"/><a:buFont typeface="Arial"/><a:buSzPct val="80000"/></a:pPr><a:r><a:rPr cap="all" smallCap="1" baseline="30000" sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Vertical</a:t></a:r><a:tab/><a:r><a:rPr baseline="-25000" sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Text</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    );

    const ydoc = new Y.Doc();
    await populateSlideYDocFromPptxHighFidelity({ ydoc, buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
    const slides = new SlidesYjsModel(ydoc).listSlides();
    expect(slides[0].slideWidth).toBe(960);
    expect(slides[0].slideHeight).toBe(96);

    const element = slides[0].elements[0];
    expect(element.textOrientation).toBe('vertical-rl');
    expect(element.paragraphs?.[0].runs[0].fontFamily).toContain('Arial');
    expect(element.valign).toBe('middle');
    expect(element.paragraphs?.[0].bullet).toBe('•');
    expect(element.paragraphs?.[0].bulletFontFamily).toContain('Arial');
    expect(element.paragraphs?.[0].bulletFontSize).toBeCloseTo(11.7, 1);
    expect(element.paragraphs?.[0].runs[0].textTransform).toBe('uppercase');
    expect(element.paragraphs?.[0].runs[0].smallCaps).toBe(true);
    expect(element.paragraphs?.[0].runs[0].verticalAlign).toBe('super');
    expect(element.paragraphs?.[0].runs[2].verticalAlign).toBe('sub');
    expect(element.content).toContain('\t');
  });

  it('prevents Yjs mark bleeding and preserves nested tables, OMML math, multi-level lists, and textboxes in .docx', async () => {
    const zip = new JSZip();
    zip.file(
      'word/styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="BreakHeading">
          <w:name w:val="Heading 1"/>
          <w:pPr><w:pageBreakBefore/></w:pPr>
        </w:style>
      </w:styles>`,
    );
    zip.file(
      'word/numbering.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="1">
          <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
          <w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/></w:lvl>
          <w:lvl w:ilvl="2"><w:numFmt w:val="bullet"/></w:lvl>
        </w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
      </w:numbering>`,
    );
    zip.file(
      'word/footnotes.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:footnote w:id="1"><w:p><w:r><w:t>Footnote body text</w:t></w:r></w:p></w:footnote>
      </w:footnotes>`,
    );
    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <w:body>
          <w:p>
            <w:r><w:rPr><w:strike/><w:highlight w:val="yellow"/></w:rPr><w:t>struck</w:t></w:r>
            <w:r><w:t> plain tail</w:t></w:r>
            <w:r><w:footnoteReference w:id="1"/></w:r>
          </w:p>
          <w:p><w:pPr><w:pStyle w:val="BreakHeading"/></w:pPr><w:r><w:t>Section Two</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Level 0</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Level 1</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Level 2</w:t></w:r></w:p>
          <w:p>
            <w:r><w:t>Formula: </w:t></w:r>
            <m:oMath><m:r><m:t>x=</m:t></m:r><m:f><m:num><m:r><m:t>-b</m:t></m:r></m:num><m:den><m:r><m:t>2a</m:t></m:r></m:den></m:f></m:oMath>
          </w:p>
          <w:tbl>
            <w:tr><w:tc>
              <w:p><w:r><w:t>Outer</w:t></w:r></w:p>
              <w:tbl><w:tr><w:tc><w:p><w:r><w:t>InnerCell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            </w:tc></w:tr>
          </w:tbl>
        </w:body>
      </w:document>`,
    );
    const buffer = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    const parsed = await parseDocxHighFidelity({ ydoc, buffer });
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    frag.insert(0, parsed.elements);

    // 1. Mark bleeding prevented on first paragraph's Y.XmlText delta!
    const firstP = frag.get(0) as Y.XmlElement;
    const xmlText = firstP.get(0) as Y.XmlText;
    const delta = xmlText.toDelta();
    expect(delta[0].insert).toBe('struck');
    expect(delta[0].attributes?.strike).toBeDefined();
    expect(delta[1].insert).toBe(' plain tail');
    expect(delta[1].attributes?.strike).toBeUndefined();
    expect(delta[1].attributes?.textStyle).toBeUndefined();

    // 2. Style-inherited pageBreakBefore, nested table, OMML math, multi-level list & footnote
    // Note: Yjs XmlFragment.toString() serializes element names in lowercase (<pagebreak>, <bulletlist>)
    const serialized = frag.toString();
    expect(serialized).toContain('<pagebreak>');
    expect(parsed.tableCount).toBe(2);
    expect(serialized).toContain('InnerCell');
    expect(serialized).toContain('x=(-b) / (2a)');
    expect(serialized).toContain('listStyleType="lower-alpha"');
    expect(serialized).toContain('<bulletlist>');
    expect(serialized).toContain('Footnote body text');
  });

  it('imports .pptx ellipse without 9999px pill radius and parses multiLvlStrCache chart categories', async () => {
    const zip = new JSZip();
    zip.file(
      'ppt/presentation.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
        <p:sldSz cx="9144000" cy="5143500"/>
      </p:presentation>`,
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`,
    );
    zip.file(
      'ppt/slides/slide1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <p:cSld><p:spTree>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="2" name="Oval"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1371600"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="10B981"/></a:solidFill></p:spPr>
          </p:sp>
          <p:graphicFrame>
            <p:nvGraphicFramePr><p:cNvPr id="3" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="4572000" y="914400"/><a:ext cx="3657600" cy="2743200"/></p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic>
          </p:graphicFrame>
        </p:spTree></p:cSld>
      </p:sld>`,
    );
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>`,
    );
    zip.file(
      'ppt/charts/chart1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:lvl><c:pt idx="0"><c:v>Word</c:v></c:pt><c:pt idx="1"><c:v>Excel</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>92</c:v></c:pt><c:pt idx="1"><c:v>96</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser></c:barChart></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart>
      </c:chartSpace>`,
    );
    const buffer = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    await populateSlideYDocFromPptxHighFidelity({ ydoc, buffer });
    const slides = new SlidesYjsModel(ydoc).listSlides();
    const ellipse = slides[0].elements.find((e) => e.shapeKind === 'ellipse');
    const chartEl = slides[0].elements.find((e) => e.type === 'chart');
    expect(ellipse).toBeDefined();
    expect(ellipse?.borderRadius).toBeUndefined();
    expect(chartEl?.chart?.categories).toEqual(['Word', 'Excel']);
    expect(chartEl?.chart?.showLegend).toBe(true);
  });

  it('imports .xlsx <dxf> custom tableStyle solid fill when patternType is omitted', async () => {
    const zip = new JSZip();
    zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
    zip.file('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/></border></borders><cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFF79646"/></patternFill></fill></dxf></dxfs><tableStyles count="1"><tableStyle name="CustomOrange" count="1"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle></tableStyles></styleSheet>`);
    zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Col1</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Val1</t></is></c></row></sheetData><tableParts count="1"><tablePart r:id="rIdT1"/></tableParts></worksheet>`);
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdT1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`);
    zip.file('xl/tables/table1.xml', `<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="Col1"/></tableColumns><tableStyleInfo name="CustomOrange" showRowStripes="1"/></table>`);
    const buffer = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    await populateSheetYDocFromXlsxHighFidelity({ ydoc, docId: 'test-dxf', title: 'DXF', buffer });
    const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
    const sheet = snap.sheets[snap.sheetOrder[0]];
    const styleId = sheet.cellData[1]?.[0]?.s;
    expect(styleId).toBeDefined();
    expect(snap.styles?.[styleId!]?.bg?.rgb).toBe('#F79646');
  });

  it('imports SmartArt cached drawing*.xml fallback shapes, 187 preset geometries, svgBlip, EMF fallback, and embedded fonts', async () => {
    const zip = new JSZip();

    // Minimal valid TTF header wrapped inside an uncompressed W3C EOT container (MagicNumber 0x504C at offset 34)
    const rawTtf = Buffer.alloc(64);
    rawTtf.writeUInt32BE(0x00010000, 0); // sfnt TrueType magic
    const eotHeader = Buffer.alloc(82);
    eotHeader.writeUInt32LE(eotHeader.length + rawTtf.length, 0); // EOTSize
    eotHeader.writeUInt32LE(rawTtf.length, 4); // FontDataSize
    eotHeader.writeUInt32LE(0x00020001, 8); // Version
    eotHeader.writeUInt32LE(0, 12); // Flags: uncompressed, unencrypted
    eotHeader.writeUInt16LE(0x504c, 34); // MagicNumber 0x504C
    const fntData = Buffer.concat([eotHeader, rawTtf]);

    // Verify helper directly on EOT + MTX rejection
    const decoded = extractRawFontFromFntData(fntData);
    expect(decoded?.mimeType).toBe('font/ttf');
    expect(decoded?.buffer.length).toBe(rawTtf.length);
    const mtxHeader = Buffer.from(fntData);
    mtxHeader.writeUInt32LE(0x00000001, 12); // TTEMBED_TTCOMPRESSED
    expect(extractRawFontFromFntData(mtxHeader)).toBeNull();

    zip.file(
      'ppt/presentation.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
        <p:sldSz cx="12192000" cy="6858000"/>
        <p:embeddedFontLst>
          <p:embeddedFont>
            <p:font typeface="CorpBrandSans"/>
            <p:regular r:id="rIdFont1"/>
          </p:embeddedFont>
        </p:embeddedFontLst>
      </p:presentation>`,
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
        <Relationship Id="rIdFont1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.fntdata"/>
      </Relationships>`,
    );
    zip.file('ppt/fonts/font1.fntdata', fntData);
    zip.file('ppt/media/vector.svg', '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><circle cx="5" cy="5" r="4"/></svg>');
    zip.file('ppt/media/legacy.emf', Buffer.from([0x01, 0x00, 0x00, 0x00, 0x20, 0x45, 0x4d, 0x46]));
    zip.file(
      'ppt/media/fallback.png',
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d]),
    );

    zip.file(
      'ppt/slides/slide1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
             xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
             xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
        <p:cSld><p:spTree>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="2" name="Callout"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr>
              <a:xfrm><a:off x="457200" y="457200"/><a:ext cx="2743200" cy="1371600"/></a:xfrm>
              <a:prstGeom prst="wedgeRoundRectCallout"><a:avLst><a:gd name="adj1" fmla="val -15000"/><a:gd name="adj2" fmla="val 70000"/></a:avLst></a:prstGeom>
              <a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill>
            </p:spPr>
            <p:txBody><a:bodyPr><a:normAutofit fontScale="85000"/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr sz="1600"/><a:t>Callout Note</a:t></a:r></a:p></p:txBody>
          </p:sp>
          <p:cxnSp>
            <p:nvCxnSpPr><p:cNvPr id="3" name="Elbow"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
            <p:spPr>
              <a:xfrm><a:off x="3200400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
              <a:prstGeom prst="bentConnector3"><a:avLst><a:gd name="adj1" fmla="val 40000"/></a:avLst></a:prstGeom>
              <a:ln w="19050"><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>
            </p:spPr>
          </p:cxnSp>
          <p:pic>
            <p:nvPicPr><p:cNvPr id="4" name="SvgIcon"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
            <p:blipFill>
              <a:blip r:embed="rIdPng">
                <a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rIdSvg"/></a:ext></a:extLst>
              </a:blip>
            </p:blipFill>
            <p:spPr><a:xfrm><a:off x="5486400" y="457200"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="hexagon"/></p:spPr>
          </p:pic>
          <mc:AlternateContent>
            <mc:Choice Requires="a14">
              <p:pic>
                <p:nvPicPr><p:cNvPr id="5" name="EmfOnly"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                <p:blipFill><a:blip r:embed="rIdEmf"/></p:blipFill>
                <p:spPr><a:xfrm><a:off x="6858000" y="457200"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
              </p:pic>
            </mc:Choice>
            <mc:Fallback>
              <p:pic>
                <p:nvPicPr><p:cNvPr id="6" name="PngFallback"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                <p:blipFill><a:blip r:embed="rIdPng"/></p:blipFill>
                <p:spPr><a:xfrm><a:off x="6858000" y="457200"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
              </p:pic>
            </mc:Fallback>
          </mc:AlternateContent>
          <p:graphicFrame>
            <p:nvGraphicFramePr><p:cNvPr id="7" name="SmartArt"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="914400" y="2743200"/><a:ext cx="9144000" cy="2743200"/></p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="rIdDgmData"/></a:graphicData></a:graphic>
          </p:graphicFrame>
        </p:spTree></p:cSld>
      </p:sld>`,
    );
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/fallback.png"/>
        <Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vector.svg"/>
        <Relationship Id="rIdEmf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/legacy.emf"/>
        <Relationship Id="rIdDgmData" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
        <Relationship Id="rIdDgmDraw" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>
      </Relationships>`,
    );
    zip.file(
      'ppt/diagrams/data1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram">
        <dgm:extLst><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uri="{0000}"><dsp:dataModelExt relId="rIdDgmDraw"/></a:ext></dgm:extLst>
      </dgm:dataModel>`,
    );
    zip.file(
      'ppt/diagrams/drawing1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <dsp:spTree>
          <dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr>
          <dsp:grpSpPr/>
          <dsp:sp modelId="{1}">
            <dsp:nvSpPr><dsp:cNvPr id="11" name="Step 1"/><dsp:cNvSpPr/></dsp:nvSpPr>
            <dsp:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1371600"/></a:xfrm>
              <a:prstGeom prst="chevron"><a:avLst/></a:prstGeom>
              <a:solidFill><a:srgbClr val="2563EB"/></a:solidFill>
            </dsp:spPr>
            <dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr sz="1600"/><a:t>SmartArt Step 1</a:t></a:r></a:p></dsp:txBody>
          </dsp:sp>
          <dsp:sp modelId="{2}">
            <dsp:nvSpPr><dsp:cNvPr id="12" name="Step 2"/><dsp:cNvSpPr/></dsp:nvSpPr>
            <dsp:spPr>
              <a:xfrm><a:off x="3200400" y="0"/><a:ext cx="2743200" cy="1371600"/></a:xfrm>
              <a:prstGeom prst="chevron"><a:avLst/></a:prstGeom>
              <a:solidFill><a:srgbClr val="059669"/></a:solidFill>
            </dsp:spPr>
            <dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr sz="1600"/><a:t>SmartArt Step 2</a:t></a:r></a:p></dsp:txBody>
          </dsp:sp>
        </dsp:spTree>
      </dsp:drawing>`,
    );

    const storedAssets: Array<{ id: string; mimeType: string }> = [];
    const ydoc = new Y.Doc();
    await populateSlideYDocFromPptxHighFidelity({
      ydoc,
      buffer: await zip.generateAsync({ type: 'nodebuffer' }),
      storeMediaAsset: async ({ buffer, mimeType }) => {
        const id = `asset_${storedAssets.length + 1}`;
        storedAssets.push({ id, mimeType });
        return {
          id,
          sha256: id,
          objectKey: id,
          byteSize: buffer.byteLength,
          mimeType,
          url: `/api/assets/${id}`,
        };
      },
    });

    const slides = new SlidesYjsModel(ydoc).listSlides();
    expect(slides).toHaveLength(1);
    const els = slides[0].elements;

    // 1. Preset geometry + adjustValues + normAutofit
    const callout = els.find((e) => e.content.includes('Callout Note'));
    expect(callout?.presetGeom).toBe('wedgeRoundRectCallout');
    expect(callout?.adjustValues).toEqual({ adj1: -15000, adj2: 70000 });
    expect(callout?.autoFit).toBe('normal');
    expect(callout?.fontScale).toBeCloseTo(0.85, 2);

    // 2. Bent connector preserves preset geometry + adjustValues
    const connector = els.find((e) => e.type === 'line');
    expect(connector?.presetGeom).toBe('bentConnector3');
    expect(connector?.adjustValues).toEqual({ adj1: 40000 });

    // 3. svgBlip preferred over PNG + AlternateContent EMF falls back to PNG
    const images = els.filter((e) => e.type === 'image');
    expect(images).toHaveLength(2);
    expect(images[0].presetGeom).toBe('hexagon');
    const svgStored = storedAssets.find((a) => a.id === images[0].imageAssetId);
    expect(svgStored?.mimeType).toBe('image/svg+xml');
    const pngFallbackStored = storedAssets.find((a) => a.id === images[1].imageAssetId);
    expect(pngFallbackStored?.mimeType).toBe('image/png');

    // 4. SmartArt fallback drawing1.xml shapes rendered at graphicFrame offset
    const step1 = els.find((e) => e.content.includes('SmartArt Step 1'));
    const step2 = els.find((e) => e.content.includes('SmartArt Step 2'));
    expect(step1?.presetGeom).toBe('chevron');
    expect(step2?.presetGeom).toBe('chevron');
    expect(step1!.x).toBeGreaterThan(60); // offset by graphicFrame x=914400 EMU (~72px)
    expect(step2!.x).toBeGreaterThan(step1!.x);

    // 5. Embedded font extracted from EOT container and registered in Y.Doc meta
    const embeddedFonts = ydoc.getMap(YDOC_ROOTS.META).get('embeddedFonts') as Array<{
      family: string;
      format: string;
    }>;
    expect(embeddedFonts).toHaveLength(1);
    expect(embeddedFonts[0].family).toBe('CorpBrandSans');
    expect(embeddedFonts[0].format).toBe('truetype');
  });
});
