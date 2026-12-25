import { describe, expect, it } from 'vitest';
import { PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName } from 'pdf-lib';
import { appendNativePdfAnnotation, countNativePdfAnnotations } from '../pdf-annotations.js';

describe('native PDF annotations', () => {
  it('writes editable highlight, ink and text annotations into /Annots', async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([612, 792]);
    page.drawText('Original searchable text');

    appendNativePdfAnnotation(page, {
      kind: 'highlight',
      id: 'hl-1',
      rect: { x: 72, y: 700, width: 180, height: 18 },
      quadPoints: [72, 718, 252, 718, 72, 700, 252, 700],
      color: { r: 1, g: 0.8, b: 0 },
      opacity: 0.35,
      content: 'selected text',
    });
    appendNativePdfAnnotation(page, {
      kind: 'ink',
      id: 'ink-1',
      rect: { x: 72, y: 650, width: 30, height: 20 },
      paths: [[[72, 650], [86, 670], [102, 650]]],
      strokeWidth: 2,
      color: { r: 0.1, g: 0.2, b: 0.9 },
      opacity: 0.9,
    });
    appendNativePdfAnnotation(page, {
      kind: 'text',
      id: 'note-1',
      rect: { x: 300, y: 680, width: 18, height: 18 },
      color: { r: 1, g: 0.8, b: 0 },
      opacity: 1,
      content: '桌面可编辑批注',
    });

    expect(countNativePdfAnnotations(page)).toBe(3);
    const bytes = await doc.save();
    const reopened = await PDFDocument.load(bytes);
    const reopenedPage = reopened.getPages()[0];
    const annots = reopenedPage.node.lookup(PDFName.of('Annots'));
    expect(annots).toBeDefined();
    expect(countNativePdfAnnotations(reopenedPage)).toBe(3);
    expect(reopenedPage.node.lookup(PDFName.of('Contents'))).toBeDefined();
    expect(annots?.toString()).toMatch(/\[ \d+ 0 R \d+ 0 R \d+ 0 R \]/);
    const firstDict = annots instanceof PDFArray ? annots.lookup(0, PDFDict) : undefined;
    expect(firstDict?.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/Highlight');
    expect(firstDict?.lookup(PDFName.of('Contents'), PDFHexString).decodeText()).toBe('selected text');
  });
});
