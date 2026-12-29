import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import * as Y from 'yjs';
import {
  type DocPageSetup,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';
import { mergeMarkupRectsToQuadPoints } from '@online-office/shared-schema/pdf-annotations';
import { parseDocxHighFidelity } from '../docx-importer.js';
import {
  detectDocTypeFromFileName,
  detectOoxmlImportWarnings,
  populateYDocFromUploadedFile,
  stripBase64DataUrlPrefix,
} from '../file-importer.js';
import { populateSlideYDocFromPptxHighFidelity } from '../pptx-importer.js';
import { populateSheetYDocFromXlsxHighFidelity } from '../xlsx-importer.js';

const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X2dIAAAAASUVORK5CYII=',
  'base64',
);

function buildOle2Buffer(utf16Marker?: string): Buffer {
  const header = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  const pad = Buffer.alloc(64, 0);
  if (!utf16Marker) return Buffer.concat([header, pad]);
  const marker = Buffer.from(utf16Marker, 'utf16le');
  return Buffer.concat([header, pad, marker, Buffer.alloc(64, 0)]);
}

function walkYXml(node: Y.XmlFragment | Y.XmlElement, visitor: (el: Y.XmlElement) => void): void {
  for (const child of node.toArray()) {
    if (child instanceof Y.XmlElement) {
      visitor(child);
      walkYXml(child, visitor);
    }
  }
}

describe('Upload Security, Magic-Byte Sniffing & Extended Format Matrix', () => {
  it('recognizes macro/template OOXML extensions and rejects legacy formats with actionable guidance', () => {
    expect(detectDocTypeFromFileName('policy.docm')).toBe('doc');
    expect(detectDocTypeFromFileName('template.dotx')).toBe('doc');
    expect(detectDocTypeFromFileName('template.dotm')).toBe('doc');
    expect(detectDocTypeFromFileName('model.xlsm')).toBe('sheet');
    expect(detectDocTypeFromFileName('model.xltx')).toBe('sheet');
    expect(detectDocTypeFromFileName('model.xltm')).toBe('sheet');
    expect(detectDocTypeFromFileName('deck.pptm')).toBe('slide');
    expect(detectDocTypeFromFileName('theme.potx')).toBe('slide');
    expect(detectDocTypeFromFileName('theme.potm')).toBe('slide');

    expect(() => detectDocTypeFromFileName('legacy.doc')).toThrow(/\.docx/);
    expect(() => detectDocTypeFromFileName('legacy.xls')).toThrow(/\.xlsx/);
    expect(() => detectDocTypeFromFileName('legacy.ppt')).toThrow(/\.pptx/);
    expect(stripBase64DataUrlPrefix('data:application/pdf;base64,JVBERi0=')).toBe('JVBERi0=');
  });

  it('rejects 0-byte uploads, OLE2 encrypted Office files, disguised legacy OLE2, RTF, and invalid PDFs', async () => {
    const emptyDoc = new Y.Doc();
    await expect(
      populateYDocFromUploadedFile({
        ydoc: emptyDoc,
        docId: 'd-empty',
        docType: 'doc',
        title: 'Empty',
        fileName: 'empty.docx',
        fileBuffer: Buffer.alloc(0),
      }),
    ).rejects.toThrow(/0 字节/);

    const encDoc = new Y.Doc();
    await expect(
      populateYDocFromUploadedFile({
        ydoc: encDoc,
        docId: 'd-enc',
        docType: 'doc',
        title: 'Encrypted',
        fileName: 'secret.docx',
        fileBuffer: buildOle2Buffer('EncryptedPackage'),
      }),
    ).rejects.toThrow(/密码/);

    const legacyDisguised = new Y.Doc();
    await expect(
      populateYDocFromUploadedFile({
        ydoc: legacyDisguised,
        docId: 'd-ole',
        docType: 'sheet',
        title: 'Disguised XLS',
        fileName: 'renamed.xlsx',
        fileBuffer: buildOle2Buffer('Workbook'),
      }),
    ).rejects.toThrow(/旧版二进制/);

    const rtfDisguised = new Y.Doc();
    await expect(
      populateYDocFromUploadedFile({
        ydoc: rtfDisguised,
        docId: 'd-rtf',
        docType: 'doc',
        title: 'Disguised RTF',
        fileName: 'fake.docx',
        fileBuffer: Buffer.from('{\\rtf1\\ansi Hello World}', 'utf8'),
      }),
    ).rejects.toThrow(/RTF/);

    const badPdf = new Y.Doc();
    await expect(
      populateYDocFromUploadedFile({
        ydoc: badPdf,
        docId: 'd-badpdf',
        docType: 'pdf',
        title: 'Bad PDF',
        fileName: 'broken.pdf',
        fileBuffer: Buffer.from('<html>Not a PDF</html>', 'utf8'),
      }),
    ).rejects.toThrow(/%PDF-/);
  });

  it('automatically recovers HTML-exported-as-.docx files with an honest DOCX_HTML_FALLBACK warning', async () => {
    const htmlBuf = Buffer.from(
      '<!DOCTYPE html><html><body><h1>OA 审批单</h1><p>申请人：张明</p></body></html>',
      'utf8',
    );
    const ydoc = new Y.Doc();
    const res = await populateYDocFromUploadedFile({
      ydoc,
      docId: 'd-oa-html',
      docType: 'doc',
      title: 'OA 审批单',
      fileName: 'oa-export.docx',
      fileBuffer: htmlBuf,
    });
    expect(res.summary).toContain('2');
    expect(res.warnings.some((w) => w.code === 'DOCX_HTML_FALLBACK')).toBe(true);
    const excerpt = extractPlainTextExcerpt(ydoc);
    expect(excerpt).toContain('OA 审批单');
    expect(excerpt).toContain('申请人：张明');
  });

  it('blocks ZIP-bomb OOXML archives exceeding entry ceiling before parsing', async () => {
    const zip = new JSZip();
    for (let i = 0; i < 2520; i++) {
      zip.file(`junk/f${i}.txt`, 'x');
    }
    const bombBuf = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    await expect(
      populateYDocFromUploadedFile({
        ydoc,
        docId: 'd-bomb',
        docType: 'doc',
        title: 'Bomb',
        fileName: 'bomb.docx',
        fileBuffer: bombBuf,
      }),
    ).rejects.toThrow(/超过安全上限|ZIP 炸弹/);
  });
});

describe('Word (.docx/.docm/.md) Adversarial Compatibility Matrix', () => {
  it('handles mc:AlternateContent modern textboxes, fldSimple & fldChar hyperlinks, outlineLvl=9, auto-numbered headings, level-jumping lists, sdt/ins tables, proportional image/table scaling, and single-source header/footer', async () => {
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>`,
    );
    zip.file('docProps/app.xml', `<?xml version="1.0" encoding="UTF-8"?><Properties/>`);
    zip.file(
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    );
    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
        <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/wide.png"/>
      </Relationships>`,
    );
    zip.file('word/media/wide.png', TINY_PNG);
    zip.file('word/vbaProject.bin', Buffer.from('FAKE_WORD_MACRO'));
    zip.file(
      'word/header1.xml',
      `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>页眉单源测试</w:t></w:r></w:p></w:hdr>`,
    );
    zip.file(
      'word/styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="BodyFromH1"><w:name w:val="Body From H1"/><w:basedOn w:val="Heading1"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>
      </w:styles>`,
    );
    zip.file(
      'word/numbering.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="1">
          <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
          <w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl>
          <w:lvl w:ilvl="2"><w:numFmt w:val="bullet"/></w:lvl>
        </w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
      </w:numbering>`,
    );
    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
        xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
        <w:body>
          <!-- Auto-numbered Heading1 must remain heading -->
          <w:p>
            <w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
            <w:r><w:t>第一章 总纲</w:t></w:r>
          </w:p>
          <!-- outlineLvl=9 overrides basedOn Heading1 -> must stay paragraph -->
          <w:p>
            <w:pPr><w:pStyle w:val="BodyFromH1"/></w:pPr>
            <w:r><w:t>正文段落不是标题</w:t></w:r>
          </w:p>
          <!-- Modern Choice textbox inside <w:r><mc:AlternateContent> + Fallback duplicate image must NOT double-upload -->
          <w:p>
            <w:r>
              <mc:AlternateContent>
                <mc:Choice Requires="wps">
                  <w:drawing>
                    <wp:inline>
                      <wp:extent cx="9144000" cy="4572000"/>
                      <a:graphic><a:graphicData>
                        <wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>现代文本框内容</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>
                      </a:graphicData></a:graphic>
                    </wp:inline>
                  </w:drawing>
                </mc:Choice>
                <mc:Fallback>
                  <w:pict><v:shape><v:imagedata r:id="rIdImg"/></v:shape></w:pict>
                </mc:Fallback>
              </mc:AlternateContent>
            </w:r>
          </w:p>
          <!-- fldSimple & multi-run fldChar HYPERLINK + lastRenderedPageBreak (must ignore!) -->
          <w:p>
            <w:fldSimple w:instr="HYPERLINK &quot;https://example.org/simple&quot;"><w:r><w:t>简单链接</w:t></w:r></w:fldSimple>
            <w:r><w:t> 和 </w:t></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText> HYPERLINK "https://example.org/complex" </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>复合域链接</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
            <w:r><w:lastRenderedPageBreak/><w:t>尾部正文</w:t></w:r>
          </w:p>
          <!-- Level-jumping list 0 -> 2 -> 1 must drop ZERO items -->
          <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>顶层项</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>跳级三级项</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>回退二级项</w:t></w:r></w:p>
          <!-- Wide 1000x500 image (2:1 aspect) must scale proportionally to fit paper width -->
          <w:p>
            <w:r><w:drawing><wp:inline><wp:extent cx="9525000" cy="4762500"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
          </w:p>
          <!-- Wide table with w:sdt/w:ins wrappers -->
          <w:tbl>
            <w:tblGrid><w:gridCol w:w="9000"/><w:gridCol w:w="9000"/></w:tblGrid>
            <w:sdt><w:sdtContent>
              <w:tr>
                <w:tc><w:p><w:r><w:t>SDT单元格A</w:t></w:r></w:p></w:tc>
                <w:ins w:id="9" w:author="QA"><w:tc><w:p><w:r><w:t>修订单元格B</w:t></w:r></w:p></w:tc></w:ins>
              </w:tr>
            </w:sdtContent></w:sdt>
          </w:tbl>
          <w:sectPr>
            <w:headerReference w:type="default" r:id="rIdHdr"/>
            <w:pgSz w:w="11906" w:h="16838"/>
            <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
          </w:sectPr>
        </w:body>
      </w:document>`,
    );

    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    let uploadedImageCount = 0;
    const ydoc = new Y.Doc();
    const res = await parseDocxHighFidelity({
      ydoc,
      buffer: buf,
      storeMediaAsset: async ({ buffer, mimeType }) => {
        uploadedImageCount++;
        return {
          id: `asset-${uploadedImageCount}`,
          sha256: 'deadbeef',
          objectKey: `k-${uploadedImageCount}`,
          byteSize: buffer.byteLength,
          mimeType,
          url: `/api/assets/asset-${uploadedImageCount}`,
        };
      },
    });

    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    frag.insert(0, res.elements);

    // 1. Header is in docPageSetup ONLY, NOT duplicated in body paragraphs
    const pageSetup = ydoc.getMap(YDOC_ROOTS.META).get('docPageSetup') as DocPageSetup | undefined;
    expect(pageSetup?.headerText).toBe('页眉单源测试');
    const fullBody = extractPlainTextExcerpt(ydoc);
    expect(fullBody).not.toContain('页眉单源测试');

    // 2. Auto-numbered heading stays heading; outlineLvl=9 stays paragraph
    const headings: string[] = [];
    const paragraphs: string[] = [];
    const pageBreaks: number[] = [];
    const images: Array<{ w: number; h: number }> = [];
    const tableWidths: number[] = [];
    walkYXml(frag, (el) => {
      if (el.nodeName === 'heading') headings.push(el.toString());
      if (el.nodeName === 'paragraph') paragraphs.push(el.toString());
      if (el.nodeName === 'pageBreak') pageBreaks.push(1);
      if (el.nodeName === 'docImage' || el.nodeName === 'image') {
        images.push({
          w: Number(el.getAttribute('width') ?? 0),
          h: Number(el.getAttribute('height') ?? 0),
        });
      }
      if (el.nodeName === 'tableCell' || el.nodeName === 'tableHeader') {
        const cw = el.getAttribute('colwidth') as unknown;
        if (Array.isArray(cw) && typeof cw[0] === 'number') tableWidths.push(cw[0]);
      }
    });
    expect(headings.some((h) => h.includes('第一章 总纲'))).toBe(true);
    expect(headings.some((h) => h.includes('正文段落不是标题'))).toBe(false);
    expect(paragraphs.some((p) => p.includes('正文段落不是标题'))).toBe(true);

    // 3. Modern textbox extracted & Fallback image NOT uploaded twice
    expect(fullBody).toContain('现代文本框内容');
    expect(uploadedImageCount).toBe(1);

    // 4. Both fldSimple and fldChar hyperlinks preserved & lastRenderedPageBreak ignored
    const rawXml = frag.toString();
    expect(rawXml).toContain('https://example.org/simple');
    expect(rawXml).toContain('https://example.org/complex');
    expect(pageBreaks.length).toBe(0);

    // 5. Level-jumping list (0 -> 2 -> 1) zero drops
    expect(fullBody).toContain('顶层项');
    expect(fullBody).toContain('跳级三级项');
    expect(fullBody).toContain('回退二级项');

    // 6. Wide 2:1 image scaled proportionally to fit paper usable width (~602px)
    expect(images.length).toBe(1);
    expect(images[0].w).toBeLessThanOrEqual(610);
    expect(images[0].w / Math.max(1, images[0].h)).toBeCloseTo(2.0, 1);

    // 7. Wide table wrapped in sdt/ins kept cells & scaled widths down to usable width
    expect(fullBody).toContain('SDT单元格A');
    expect(fullBody).toContain('修订单元格B');
    expect(tableWidths.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(610);

    // 8. Macro warning detected for .docm
    const warnings = await detectOoxmlImportWarnings('.docm', buf);
    expect(warnings.some((w) => w.code === 'DOCX_MACROS')).toBe(true);
  });

  it('prevents Yjs mark bleeding across adjacent styled and plain runs in Markdown import', async () => {
    const md = Buffer.from('**加粗前缀**普通后缀', 'utf8');
    const ydoc = new Y.Doc();
    await populateYDocFromUploadedFile({
      ydoc,
      docId: 'd-md-marks',
      docType: 'doc',
      title: 'MD Marks',
      fileName: 'marks.md',
      fileBuffer: md,
    });
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const p = frag.get(0) as Y.XmlElement;
    const xmlText = p.get(0) as Y.XmlText;
    const deltas = xmlText.toDelta() as Array<{ insert: string; attributes?: Record<string, unknown> }>;
    const boldPart = deltas.find((d) => d.insert === '加粗前缀');
    const plainPart = deltas.find((d) => d.insert === '普通后缀');
    expect(boldPart?.attributes?.bold).toBeTruthy();
    expect(plainPart?.attributes?.bold).toBeFalsy();
  });
});

describe('Excel & CSV (.xlsx/.xlsm/.csv) Deep Fidelity, CRDT & Performance Matrix', () => {
  it('preserves 18-digit IDs, leading zeros, sep=;, mid-field inch quotes, multiline cells, and UTF-16LE BOM in CSV import', async () => {
    const csvContent =
      'sep=;\r\n' +
      '姓名;身份证号;工号;规格;备注\r\n' +
      '张明;110101199003071234;001234;24" Monitor;"第一行\n第二行"\r\n' +
      '李华;"007";00099;Normal;123.45\r\n';
    const utf16Buf = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(csvContent, 'utf16le')]);

    const ydoc = new Y.Doc();
    await populateYDocFromUploadedFile({
      ydoc,
      docId: 's-csv-adv',
      docType: 'sheet',
      title: 'CSV Adv',
      fileName: 'employees.csv',
      fileBuffer: utf16Buf,
    });

    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sheet = snap.sheets[snap.sheetOrder[0]];
    expect(sheet.cellData[1][1]?.v).toBe('110101199003071234');
    expect(sheet.cellData[1][2]?.v).toBe('001234');
    expect(sheet.cellData[1][3]?.v).toBe('24" Monitor');
    expect(sheet.cellData[1][4]?.v).toBe('第一行\n第二行');
    expect(sheet.cellData[2][1]?.v).toBe('007');
    expect(sheet.cellData[2][4]?.v).toBe(123.45);
  });

  it('bounds giant <dimension ref="A1:J1048576"/>, fixes Q1!B2 shared formula shift & out-of-order slaves, scrolled frozen panes, CJK numFmt, transparent ARGB, rPh skip, filterColumn & CRDT merge shrink', async () => {
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
    );
    zip.file(
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    );
    zip.file(
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Q1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    );
    zip.file(
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="Worksheets\\Sheet1.XML"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
      </Relationships>`,
    );
    zip.file(
      'xl/styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="2">
          <font><sz val="11"/><name val="Calibri"/></font>
          <font><sz val="11"/><color rgb="00000000"/><name val="Calibri"/></font>
        </fonts>
        <fills count="3">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
          <fill><patternFill patternType="solid"><fgColor rgb="00FFFFFF"/></patternFill></fill>
        </fills>
        <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
        <cellXfs count="3">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          <xf numFmtId="31" fontId="1" fillId="2" borderId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>
          <xf numFmtId="49" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
        </cellXfs>
      </styleSheet>`,
    );
    zip.file(
      'xl/Worksheets/Sheet1.XML',
      `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <dimension ref="A1:J1048576"/>
        <sheetViews>
          <sheetView workbookViewId="0" topLeftCell="A1">
            <pane ySplit="1" topLeftCell="A50" state="frozen"/>
          </sheetView>
        </sheetViews>
        <cols><col min="1" max="1" width="22" customWidth="1"/></cols>
        <sheetData>
          <row r="1" ht="32" customHeight="1">
            <c r="A1" t="inlineStr"><is><t>标题_x000A_换行</t><rPh sb="0" eb="2"><t>ふりがな</t></rPh></is></c>
            <c r="B1" s="1"><v>45658</v></c>
            <c r="C1" s="2" t="inlineStr"><is><t>00123</t></is></c>
          </row>
          <!-- Out-of-order shared formula slave at row 2 BEFORE master at row 3 -->
          <row r="2" ht="24" customHeight="1">
            <c r="A2"><v>10</v></c>
            <c r="B2"><f t="shared" si="0"/><v>20</v></c>
            <c r="C2"><f>_xlfn.SINGLE(A2:A3)</f><v>10</v></c>
            <c r="D2"><f>[1]ExtSheet!A1</f><v>999</v></c>
          </row>
          <row r="3">
            <c r="A3"><v>20</v></c>
            <c r="B3"><f t="shared" ref="B2:B4" si="0">Q1!A3*2</f><v>40</v></c>
          </row>
          <row r="4" hidden="1">
            <c r="A4"><v>30</v></c>
            <c r="B4"><f t="shared" si="0"/><v>60</v></c>
          </row>
        </sheetData>
        <autoFilter ref="A1:D4">
          <filterColumn colId="0"><filters><filter val="10"/></filters></filterColumn>
        </autoFilter>
        <mergeCells count="1"><mergeCell ref="E1:E3"/></mergeCells>
      </worksheet>`,
    );

    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const t0 = Date.now();
    const ydoc = new Y.Doc();
    await populateSheetYDocFromXlsxHighFidelity({ ydoc, buffer: buf });
    const elapsed = Date.now() - t0;

    expect(elapsed).toBeLessThan(1000);
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sheetId = snap.sheetOrder[0];
    const sheet = snap.sheets[sheetId];

    // 1. Bounded rowCount (NOT 1,048,576!)
    expect(sheet.rowCount).toBeLessThan(500);

    // 2. Scrolled frozen pane preserved startRow = 1 (not 49!)
    expect(sheet.freeze.ySplit).toBe(1);
    expect(sheet.freeze.startRow).toBe(1);

    // 3. _x000A_ decoded & <rPh> phonetic ruby skipped
    expect(sheet.cellData[0][0]?.v).toBe('标题\n换行');

    // 4. Transparent ARGB 00000000 / 00FFFFFF ignored; CJK numFmtId=31 and @ (49) preserved
    const b1StyleId = sheet.cellData[0][1]?.s as string | undefined;
    const b1Style = b1StyleId ? snap.styles[b1StyleId] : undefined;
    expect(b1Style?.cl).toBeUndefined();
    expect(b1Style?.bg).toBeUndefined();
    expect(b1Style?.n?.pattern).toContain('年');

    const c1StyleId = sheet.cellData[0][2]?.s as string | undefined;
    const c1Style = c1StyleId ? snap.styles[c1StyleId] : undefined;
    expect(c1Style?.n?.pattern).toBe('@');

    // 5. Out-of-order shared formula resolved & Q1! sheet name NOT shifted to Q2!
    expect(sheet.cellData[1][1]?.f).toBe('=Q1!A2*2');
    expect(sheet.cellData[3][1]?.f).toBe('=Q1!A4*2');

    // 6. _xlfn.SINGLE -> @ and external workbook link locks cached value without broken formula
    expect(sheet.cellData[1][2]?.f).toBe('=@(A2:A3)');
    expect(sheet.cellData[1][3]?.f).toBeUndefined();
    expect(sheet.cellData[1][3]?.v).toBe(999);

    // 7. AutoFilter filterColumn criteria persisted in SHEET_FILTER_PLUGIN
    const filterResource = snap.resources?.find((r) => r.name === 'SHEET_FILTER_PLUGIN');
    expect(filterResource).toBeDefined();
    expect(filterResource?.data).toContain('"10"');

    // 8. CRDT rowMeta survives insertRows & deleteRows shrinks overlapping 3-row merge (0..2 -> 0..1)
    expect(sheet.rowData?.[0]?.h).toBeGreaterThan(25);
    expect(sheet.rowData?.[3]?.hd).toBe(1);
    model.insertRows(sheetId, 0, 1);
    const afterInsert = model.toWorkbookSnapshot().sheets[sheetId];
    expect(afterInsert.rowData?.[1]?.h).toBeGreaterThan(25);
    expect(afterInsert.rowData?.[4]?.hd).toBe(1);
    // Merge moved to 1..3; deleting row 2 shrinks merge to 1..2 instead of deleting it
    model.deleteRows(sheetId, 2, 1);
    const afterDelete = model.toWorkbookSnapshot().sheets[sheetId];
    expect(afterDelete.mergeData.length).toBe(1);
    expect(afterDelete.mergeData[0]).toMatchObject({
      startRow: 1,
      endRow: 2,
      startColumn: 4,
      endColumn: 4,
    });
  });
});

describe('PPTX (.pptx/.pptm) Geometry, Theme, Contrast & Performance Matrix', () => {
  it('fixes extreme grpSp border/padding blowup, clrMapOvr dark slide contrast, bgRef fmtScheme gradient, hidden shapes, Wingdings bullets & case-insensitive ZIP paths', async () => {
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
    );
    zip.file(
      'ppt/presentation.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
        <p:sldSz cx="12192000" cy="6858000"/>
      </p:presentation>`,
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="Slides\\Slide1.XML"/>
      </Relationships>`,
    );
    zip.file(
      'ppt/theme/theme1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="DarkPro">
        <a:themeElements>
          <a:clrScheme name="DarkPro">
            <a:dk1><a:srgbClr val="0F172A"/></a:dk1>
            <a:lt1><a:srgbClr val="F8FAFC"/></a:lt1>
            <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
            <a:lt2><a:srgbClr val="E2E8F0"/></a:lt2>
            <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
          </a:clrScheme>
          <a:fmtScheme name="Fmt">
            <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
            <a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
            <a:bgFillStyleLst>
              <a:gradFill>
                <a:gsLst>
                  <a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>
                  <a:gs pos="100000"><a:srgbClr val="020617"/></a:gs>
                </a:gsLst>
                <a:lin ang="5400000"/>
              </a:gradFill>
            </a:bgFillStyleLst>
          </a:fmtScheme>
        </a:themeElements>
      </a:theme>`,
    );
    zip.file(
      'ppt/slideMasters/slideMaster1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <p:cSld><p:spTree/></p:cSld>
        <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1"/>
        <p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:titleStyle></p:txStyles>
      </p:sldMaster>`,
    );
    zip.file(
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`,
    );
    zip.file(
      'ppt/slideLayouts/slideLayout1.xml',
      `<?xml version="1.0" encoding="UTF-8"?><p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sldLayout>`,
    );
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`,
    );
    zip.file(
      'ppt/Slides/_rels/Slide1.XML.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`,
    );
    zip.file('ppt/vbaProject.bin', Buffer.from('FAKE_PPT_MACRO'));
    zip.file(
      'ppt/Slides/Slide1.XML',
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <p:cSld>
          <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
          <p:spTree>
            <!-- Title inherits tx1 -> after clrMapOvr (tx1=lt1) must become #F8FAFC! -->
            <p:sp>
              <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="600000" y="300000"/><a:ext cx="10000000" cy="900000"/></a:xfrm></p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>深色主题标题</a:t></a:r></a:p></p:txBody>
            </p:sp>
            <!-- Hidden shape must be skipped -->
            <p:sp>
              <p:nvSpPr><p:cNvPr id="3" name="Secret" hidden="1"/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="2000000" cy="500000"/></a:xfrm></p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>隐藏图层不可见</a:t></a:r></a:p></p:txBody>
            </p:sp>
            <!-- Extreme grpSp (ext/chExt = 3000x!) must NOT blow up borderWidth or text padding -->
            <p:grpSp>
              <p:nvGrpSpPr><p:cNvPr id="4" name="Group"/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr>
                <a:xfrm>
                  <a:off x="600000" y="1500000"/><a:ext cx="6000000" cy="3000000"/>
                  <a:chOff x="0" y="0"/><a:chExt cx="2000" cy="1000"/>
                </a:xfrm>
              </p:grpSpPr>
              <p:sp>
                <p:nvSpPr><p:cNvPr id="5" name="Box"/><p:nvPr/></p:nvSpPr>
                <p:spPr>
                  <a:xfrm><a:off x="100" y="100"/><a:ext cx="1800" cy="800"/></a:xfrm>
                  <a:prstGeom prst="roundRect"/>
                  <a:solidFill><a:srgbClr val="1E293B"/></a:solidFill>
                  <a:ln w="25400"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln>
                </p:spPr>
                <p:txBody>
                  <a:bodyPr lIns="91440" rIns="91440" tIns="45720" bIns="45720"/>
                  <a:p>
                    <a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="&#xF0A7;"/></a:pPr>
                    <a:r><a:t>项目符号规范化</a:t></a:r>
                  </a:p>
                  <a:p>
                    <a:pPr lvl="1"><a:buAutoNum type="arabicPeriod" startAt="3"/></a:pPr>
                    <a:r><a:t>起始编号三</a:t></a:r>
                  </a:p>
                </p:txBody>
              </p:sp>
            </p:grpSp>
          </p:spTree>
        </p:cSld>
        <p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1"/></p:clrMapOvr>
      </p:sld>`,
    );

    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    await populateSlideYDocFromPptxHighFidelity({ ydoc, buffer: buf });

    const slides = new SlidesYjsModel(ydoc).listSlides();
    expect(slides.length).toBe(1);
    const page = slides[0];

    // 1. bgRef idx=1001 resolved fmtScheme gradient with overridden bg1 (#0F172A)
    expect(page.backgroundGradient).toContain('#0F172A');
    expect(page.backgroundGradient).toContain('#020617');

    // 2. Hidden shape skipped
    expect(page.elements.some((e) => e.content.includes('隐藏图层不可见'))).toBe(false);

    // 3. Title inherited clrMapOvr tx1=lt1 (#F8FAFC)
    const titleEl = page.elements.find((e) => e.content.includes('深色主题标题'));
    expect(titleEl?.textColor?.toUpperCase()).toBe('#F8FAFC');

    // 4. Extreme 3000x grpSp child keeps sane borderWidth (<= 6px) & padding (<= 16px)
    const grpBox = page.elements.find((e) => e.content.includes('项目符号规范化'));
    expect(grpBox).toBeDefined();
    expect(grpBox?.borderWidth).toBeLessThanOrEqual(6);
    expect(grpBox?.padding?.[3]).toBeLessThanOrEqual(16);

    // 5. Wingdings PUA bullet normalized & startAt=3 respected
    expect(grpBox?.paragraphs?.[0]?.bullet).toBe('▪');
    expect(grpBox?.paragraphs?.[1]?.bullet).toBe('3.');

    // 6. Macro warning detected for .pptm
    const warnings = await detectOoxmlImportWarnings('.pptm', buf);
    expect(warnings.some((w) => w.code === 'PPTX_VBA_MACROS')).toBe(true);
  });

  it('imports a 50-slide presentation rapidly in a single atomic transaction', async () => {
    const zip = new JSZip();
    const sldIds: string[] = [];
    const rels: string[] = [];
    for (let i = 1; i <= 50; i++) {
      sldIds.push(`<p:sldId id="${255 + i}" r:id="rId${i}"/>`);
      rels.push(
        `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i}.xml"/>`,
      );
      zip.file(
        `ppt/slides/slide${i}.xml`,
        `<?xml version="1.0" encoding="UTF-8"?>
        <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:cSld><p:spTree>
            <p:sp>
              <p:nvSpPr><p:cNvPr id="2" name="T"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="500000" y="300000"/><a:ext cx="8000000" cy="800000"/></a:xfrm></p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>第 ${i} 页汇报</a:t></a:r></a:p></p:txBody>
            </p:sp>
          </p:spTree></p:cSld>
        </p:sld>`,
      );
    }
    zip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>${sldIds.join('')}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
    );

    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    let txCount = 0;
    ydoc.on('afterTransaction', () => {
      txCount++;
    });

    const t0 = Date.now();
    await populateSlideYDocFromPptxHighFidelity({ ydoc, buffer: buf });
    const elapsed = Date.now() - t0;

    expect(new SlidesYjsModel(ydoc).listSlides().length).toBe(50);
    expect(txCount).toBe(1);
    expect(elapsed).toBeLessThan(2000);
  });
});

describe('PDF Native Annotation Rotation Geometry', () => {
  it('orients QuadPoints along rotated text baselines for 0 / 90 / 180 / 270 degree pages', () => {
    const rect = { x: 100, y: 200, width: 80, height: 14 };
    const q0 = mergeMarkupRectsToQuadPoints([rect], 0)!;
    const q90 = mergeMarkupRectsToQuadPoints([rect], 90)!;
    const q180 = mergeMarkupRectsToQuadPoints([rect], 180)!;
    const q270 = mergeMarkupRectsToQuadPoints([rect], 270)!;

    expect(q0.quadPoints).toEqual([100, 214, 180, 214, 100, 200, 180, 200]);
    expect(q90.quadPoints).toEqual([100, 200, 100, 214, 180, 200, 180, 214]);
    expect(q180.quadPoints).toEqual([180, 200, 100, 200, 180, 214, 100, 214]);
    expect(q270.quadPoints).toEqual([180, 214, 180, 200, 100, 214, 100, 200]);
  });
});
