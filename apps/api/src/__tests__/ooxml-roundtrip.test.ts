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
import { populateSlideYDocFromPptxHighFidelity } from '../pptx-importer.js';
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
    expect(extractPlainTextExcerpt(ydoc)).toContain('CTO Review Deck');
  });
});
