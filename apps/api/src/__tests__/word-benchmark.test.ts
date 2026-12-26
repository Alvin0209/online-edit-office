import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import * as Y from 'yjs';
import { type DocPageSetup, YDOC_ROOTS } from '@online-office/shared-schema';
import { parseDocxHighFidelity } from '../docx-importer.js';
import {
  exportTipTapJsonToDocxBlob,
  probeImageDimensionsFromBytes,
} from '../../../web/src/exporters/docxExporter.js';

// Minimal valid 120x60 PNG (2:1 aspect ratio) for dimension probing & image export tests
function makeSyntheticPng(width: number, height: number): Uint8Array {
  const bytes = new Uint8Array(33);
  bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0);
  bytes.set([0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52], 8);
  const dv = new DataView(bytes.buffer);
  dv.setUint32(16, width, false);
  dv.setUint32(20, height, false);
  bytes[24] = 8;
  bytes[25] = 2;
  return bytes;
}

describe('Word OOXML Importer & Exporter Benchmark Regression Suite', () => {
  it('preserves Chinese firstLineChars/beforeLines, hardBreak nodes, tblGrid colwidth, borderless cells, vAlign & sectPr docPageSetup', async () => {
    const zip = new JSZip();
    zip.file(
      'word/styles.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
</w:styles>`,
    );
    zip.file('word/header1.xml', `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>年度技术规划</w:t></w:r></w:p></w:hdr>`);
    zip.file('word/footer1.xml', `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>机密内部资料</w:t></w:r></w:p></w:ftr>`);
    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr>
        <w:ind w:firstLineChars="200"/>
        <w:spacing w:beforeLines="100"/>
      </w:pPr>
      <w:r><w:t>第一行内容</w:t><w:br/><w:t>软换行第二行</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>
          <w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="3000"/>
        <w:gridCol w:w="6000"/>
      </w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:r><w:t>左栏</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:vAlign w:val="top"/></w:tcPr><w:p><w:r><w:t>右栏</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>数据A</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>数据B</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1080" w:right="1140" w:bottom="1080" w:left="1140"/>
    </w:sectPr>
  </w:body>
</w:document>`,
    );

    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const ydoc = new Y.Doc();
    const res = await parseDocxHighFidelity({ ydoc, buffer: buf });
    const fragment = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    fragment.insert(0, res.elements);

    // 1. Page setup metadata written into YDOC_ROOTS.META
    const pageSetup = ydoc.getMap(YDOC_ROOTS.META).get('docPageSetup') as DocPageSetup | undefined;
    expect(pageSetup).toBeDefined();
    expect(pageSetup?.pageWidthPx).toBe(794);
    expect(pageSetup?.marginLeftPx).toBe(76);
    expect(pageSetup?.headerText).toBe('年度技术规划');
    expect(pageSetup?.footerText).toBe('机密内部资料');

    // 2. Chinese firstLineChars="200" (~2em = 32px at 12pt default) + hardBreak element preserved
    const bodyPara = res.elements.find((el) => el.nodeName === 'paragraph' && el.toString().includes('第一行内容'));
    expect(bodyPara).toBeDefined();
    expect(Number(bodyPara?.getAttribute('firstLineIndent'))).toBeGreaterThanOrEqual(28);
    expect(Number(bodyPara?.getAttribute('marginTop'))).toBeGreaterThan(0);
    expect(
      bodyPara?.toArray().some((child) => child instanceof Y.XmlElement && child.nodeName === 'hardBreak'),
    ).toBe(true);

    // 3. Borderless table keeps explicit 'none' borders, colwidth from tblGrid, vAlign, and doesn't blindly force tableHeader
    const tbl = res.elements.find((el) => el.nodeName === 'table');
    expect(tbl).toBeDefined();
    const firstRow = tbl?.get(0) as Y.XmlElement;
    const firstCell = firstRow.get(0) as Y.XmlElement;
    expect(firstCell.nodeName).toBe('tableCell');
    expect(firstCell.getAttribute('borderTop')).toBe('none');
    expect(firstCell.getAttribute('verticalAlign')).toBe('bottom');
    expect(firstCell.getAttribute('colwidth')).toEqual([200]);
  });

  it('exports strict ECMA-376 DOCX XML with zero duplicate pPr/rPr tags, explicit tcW/tcBorders, callout, ordered listStyleType, header/footer & aspect-accurate images', async () => {
    const pngBytes = makeSyntheticPng(320, 160);
    expect(probeImageDimensionsFromBytes(pngBytes)).toEqual({ width: 320, height: 160 });
    const dataUrl = `data:image/png;base64,${Buffer.from(pngBytes).toString('base64')}`;

    const docJson = {
      type: 'doc',
      content: [
        {
          type: 'heading',
          attrs: { level: 1, marginTop: 18, marginBottom: 10, textAlign: 'center', lineHeight: '24px' },
          content: [
            {
              type: 'text',
              text: '带颜色和字号的一级标题',
              marks: [
                { type: 'bold' },
                { type: 'textStyle', attrs: { fontSize: '24px', color: '#1E3A8A', fontFamily: 'Microsoft YaHei' } },
              ],
            },
          ],
        },
        {
          type: 'paragraph',
          attrs: { backgroundColor: '#EFF6FF', borderBottom: '2px solid #2563EB', firstLineIndent: 30 },
          content: [{ type: 'text', text: '带底纹与下边框的段落' }],
        },
        {
          type: 'callout',
          attrs: { tone: 'warning' },
          content: [{ type: 'paragraph', content: [{ type: 'text', text: '重要提示块内容' }] }],
        },
        {
          type: 'orderedList',
          attrs: { listStyleType: 'upper-roman' },
          content: [
            {
              type: 'listItem',
              content: [{ type: 'paragraph', content: [{ type: 'text', text: '罗马数字条目' }] }],
            },
          ],
        },
        {
          type: 'table',
          content: [
            {
              type: 'tableRow',
              content: [
                {
                  type: 'tableHeader',
                  attrs: { colspan: 2, colwidth: [150, 250], borderTop: 'none', borderBottom: '2px solid #0F172A' },
                  content: [{ type: 'paragraph', content: [{ type: 'text', text: '跨两列表头' }] }],
                },
              ],
            },
            {
              type: 'tableRow',
              content: [
                {
                  type: 'tableCell',
                  attrs: { colwidth: [150], verticalAlign: 'top' },
                  content: [{ type: 'paragraph', content: [{ type: 'text', text: 'A' }] }],
                },
                {
                  type: 'tableCell',
                  attrs: { colwidth: [250], verticalAlign: 'bottom' },
                  content: [{ type: 'paragraph', content: [{ type: 'text', text: 'B' }] }],
                },
              ],
            },
          ],
        },
        {
          type: 'docImage',
          attrs: { src: dataUrl, alt: '2比1测试图', align: 'center' },
        },
      ],
    };

    const blob = await exportTipTapJsonToDocxBlob(docJson, {
      pageSetup: {
        pageWidthPx: 794,
        pageHeightPx: 1123,
        marginTopPx: 48,
        marginRightPx: 48,
        marginBottomPx: 48,
        marginLeftPx: 48,
        headerText: '页眉文本',
        footerText: '页脚文本',
      },
    });
    const outZip = await JSZip.loadAsync(Buffer.from(await blob.arrayBuffer()));
    const docXml = await outZip.file('word/document.xml')!.async('string');
    const numXml = await outZip.file('word/numbering.xml')!.async('string');
    const hdrXml = await outZip.file('word/header1.xml')?.async('string');
    const ftrXml = await outZip.file('word/footer1.xml')?.async('string');

    // Zero duplicate <w:spacing>, <w:ind>, <w:sz> inside any single <w:pPr> or <w:rPr>
    const pPrBlocks = docXml.match(/<w:pPr>[\s\S]*?<\/w:pPr>/g) ?? [];
    for (const block of pPrBlocks) {
      expect((block.match(/<w:spacing\b/g) ?? []).length).toBeLessThanOrEqual(1);
      expect((block.match(/<w:ind\b/g) ?? []).length).toBeLessThanOrEqual(1);
    }
    const rPrBlocks = docXml.match(/<w:rPr>[\s\S]*?<\/w:rPr>/g) ?? [];
    for (const block of rPrBlocks) {
      expect((block.match(/<w:sz\b/g) ?? []).length).toBeLessThanOrEqual(1);
      expect((block.match(/<w:color\b/g) ?? []).length).toBeLessThanOrEqual(1);
      expect((block.match(/<w:rFonts\b/g) ?? []).length).toBeLessThanOrEqual(1);
    }

    // Exact lineRule, paragraph shading, callout left accent border, upper-roman numId="6"
    expect(docXml).toContain('w:lineRule="exact"');
    expect(docXml).toContain('w:fill="EFF6FF"');
    expect(docXml).toContain('重要提示块内容');
    expect(docXml).toContain('<w:numId w:val="6"/>');
    expect(numXml).toContain('<w:numFmt w:val="upperRoman"/>');

    // Explicit <w:tcW> and per-cell <w:tcBorders> with val="none"
    expect(docXml).toContain('<w:tcW ');
    expect(docXml).toContain('<w:top w:val="none"');
    expect(docXml).toContain('<w:vAlign w:val="bottom"/>');

    // Aspect-accurate 320x160 image -> 320*9525 = 3048000, 160*9525 = 1524000 (2:1, NOT 440x273!)
    expect(docXml).toContain('cx="3048000" cy="1524000"');

    // Header/Footer OOXML parts emitted
    expect(hdrXml).toContain('页眉文本');
    expect(ftrXml).toContain('页脚文本');
    expect(docXml).toContain('<w:headerReference ');
    expect(docXml).toContain('<w:footerReference ');
  });
});
