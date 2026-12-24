import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  EXCEL_TEMPLATES,
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  canonicalPointToRotated,
  canonicalRectToRotated,
  extractPlainTextExcerpt,
  initializeUnifiedYDoc,
  normalizePdfRotation,
  normalizedPointToPdfPointWithBox,
  normalizedRectToPdfPointsWithBox,
  populateYDocFromExcelTemplate,
  rotatedPointToCanonical,
  rotatedRectToCanonical,
  fingerprintSlidePage,
  readSlidePackageSource,
} from '../index.js';

describe('UniverYjsModel extended structural & formatting operations', () => {
  it('persists styles, merges, row/col dimensions, freeze, and sheet management with zero drift', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'sh-full', docType: 'sheet', title: 'ModelTest' });
    const model = new UniverYjsModel(doc);

    expect(model.hasSheet('sheet_01')).toBe(true);
    expect(model.hasSheet('sheet_missing')).toBe(false);

    model.upsertStyles({ s_bold: { bl: 1, cl: { rgb: '#1D4ED8' } } });
    model.setRangeCells('sheet_01', [
      { row: 0, col: 0, cell: { v: 'Title', s: 's_bold' } },
      { row: 2, col: 1, cell: { v: 42, f: '=20+22' } },
    ]);
    model.addMerges('sheet_01', [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 }]);
    model.setColumnData('sheet_01', [{ col: 1, data: { w: 185 } }]);
    model.setRowData('sheet_01', [{ row: 2, data: { h: 48 } }]);
    model.setFreeze('sheet_01', { xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 });

    // Insert 2 rows at top & 1 col at left -> row 2 becomes row 4, col 1 becomes col 2!
    model.insertRows('sheet_01', 0, 2);
    model.insertColumns('sheet_01', 0, 1);

    const snap = model.toWorkbookSnapshot();
    expect(snap.styles?.s_bold).toEqual({ bl: 1, cl: { rgb: '#1D4ED8' } });
    expect(snap.sheets.sheet_01.cellData[4][2]).toEqual({ v: 42, f: '=20+22' });
    expect(snap.sheets.sheet_01.rowData?.[4]?.h).toBe(48);
    expect(snap.sheets.sheet_01.columnData?.[2]?.w).toBe(185);
    expect(snap.sheets.sheet_01.mergeData).toEqual([
      { startRow: 2, endRow: 2, startColumn: 1, endColumn: 4 },
    ]);
    expect(snap.sheets.sheet_01.freeze).toEqual({
      xSplit: 1,
      ySplit: 1,
      startRow: 1,
      startColumn: 1,
    });

    // Remove merge overlapping (2,1..4)
    model.removeMerges('sheet_01', [{ startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }]);
    expect(model.toWorkbookSnapshot().sheets.sheet_01.mergeData).toHaveLength(0);

    // Sheet lifecycle: insert -> rename -> reorder -> remove
    const s2 = model.insertSheet({ name: 'Summary' });
    model.renameSheet(s2, 'Executive Summary');
    model.reorderSheet(s2, 0);
    let snap2 = model.toWorkbookSnapshot();
    expect(snap2.sheetOrder[0]).toBe(s2);
    expect(snap2.sheets[s2].name).toBe('Executive Summary');

    model.removeSheet(s2);
    snap2 = model.toWorkbookSnapshot();
    expect(snap2.sheetOrder).toEqual(['sheet_01']);

    // Guard: removing the final remaining sheet is a no-op
    model.removeSheet('sheet_01');
    expect(model.toWorkbookSnapshot().sheetOrder).toEqual(['sheet_01']);
  });

  it('cleans up cells properly when setCell receives empty object or null', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'sh-empty', docType: 'sheet', title: 'Empty' });
    const model = new UniverYjsModel(doc);
    model.setCell('sheet_01', 0, 0, { v: 'Hello' });
    expect(model.toWorkbookSnapshot().sheets.sheet_01.cellData[0]?.[0]?.v).toBe('Hello');

    model.setCell('sheet_01', 0, 0, { v: null });
    expect(model.toWorkbookSnapshot().sheets.sheet_01.cellData[0]?.[0]).toBeUndefined();
  });
});

describe('PdfYjsModel rotation & CropBox coordinate transforms', () => {
  it('round-trips points and rects across 0/90/180/270 degree rotations losslessly', () => {
    const pt: [number, number] = [0.25, 0.7];
    const rect = { x: 0.1, y: 0.2, w: 0.3, h: 0.15 };

    for (const deg of [0, 90, 180, 270, 360, -90]) {
      const rotPt = canonicalPointToRotated(pt, deg);
      const backPt = rotatedPointToCanonical(rotPt, deg);
      expect(backPt[0]).toBeCloseTo(pt[0], 5);
      expect(backPt[1]).toBeCloseTo(pt[1], 5);

      const rotRect = canonicalRectToRotated(rect, deg);
      const backRect = rotatedRectToCanonical(rotRect, deg);
      expect(backRect.x).toBeCloseTo(rect.x, 5);
      expect(backRect.y).toBeCloseTo(rect.y, 5);
      expect(backRect.w).toBeCloseTo(rect.w, 5);
      expect(backRect.h).toBeCloseTo(rect.h, 5);
    }

    expect(normalizePdfRotation(-90)).toBe(270);
    expect(normalizePdfRotation(450)).toBe(90);
  });

  it('maps CropBox offsets and intrinsic /Rotate 90 accurately into raw PDF points', () => {
    const cropBox = { x: 20, y: 30, width: 600, height: 800 };
    // Unrotated top-left (0.1, 0.2, w=0.2, h=0.1)
    const r0 = normalizedRectToPdfPointsWithBox({ x: 0.1, y: 0.2, w: 0.2, h: 0.1 }, cropBox, 0);
    expect(r0.x).toBeCloseTo(80, 4);
    expect(r0.y).toBeCloseTo(30 + 800 * 0.7, 4);
    expect(r0.width).toBeCloseTo(120, 4);
    expect(r0.height).toBeCloseTo(80, 4);

    // Intrinsic /Rotate 90: upright point (vx=0.2, vy=0.1) maps to raw (rx=0.1, ry=0.8)
    const p90 = normalizedPointToPdfPointWithBox([0.2, 0.1], cropBox, 90);
    expect(p90[0]).toBeCloseTo(20 + 0.1 * 600, 4);
    expect(p90[1]).toBeCloseTo(30 + (1 - 0.8) * 800, 4);
  });

  it('persists and reads PDF rotation deltas in Y.Doc', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'pdf-rot', docType: 'pdf', title: 'Rotated.pdf' });
    const pdf = new PdfYjsModel(doc);
    expect(pdf.getRotation()).toBe(0);
    pdf.setRotation(90);
    expect(pdf.getRotation()).toBe(90);
    pdf.setRotation(360);
    expect(pdf.getRotation()).toBe(0);
  });
});

describe('extractPlainTextExcerpt & EXCEL_TEMPLATES integrity', () => {
  it('keeps PPTX passthrough identity stable across CRDT projection reads', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'sl-passthrough', docType: 'slide', title: 'Deck' });
    const model = new SlidesYjsModel(doc);
    const page = model.listSlides()[0];
    const fingerprint = fingerprintSlidePage(page);
    model.updateSlide(page.id, {
      sourcePartPath: 'ppt/slides/slide1.xml',
      sourceFingerprint: fingerprint,
    });
    doc.getMap('meta').set('pptxSource', {
      version: 1,
      sha256: 'abc123',
      slides: [{ partPath: 'ppt/slides/slide1.xml', fingerprint }],
    });
    const reloaded = new SlidesYjsModel(doc).listSlides()[0];
    expect(fingerprintSlidePage(reloaded)).toBe(fingerprint);
    expect(readSlidePackageSource(doc)?.slides[0].partPath).toBe('ppt/slides/slide1.xml');
  });

  it('reflects edited slide element overrides in extractPlainTextExcerpt', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'sl-excerpt', docType: 'slide', title: 'Deck' });
    const slides = new SlidesYjsModel(doc);
    const first = slides.listSlides()[0];
    slides.updateElement(first.id, first.elements[0].id, { content: 'Updated Keynote Headline' });
    expect(extractPlainTextExcerpt(doc)).toContain('Updated Keynote Headline');
  });

  it('exports all 10 built-in Excel templates with valid non-empty sheets', () => {
    expect(EXCEL_TEMPLATES.length).toBeGreaterThanOrEqual(10);
    for (const tpl of EXCEL_TEMPLATES) {
      expect(tpl.id).toBeTruthy();
      expect(tpl.name).toBeTruthy();
      const ydoc = new Y.Doc();
      const { summary } = populateYDocFromExcelTemplate({
        ydoc,
        docId: `tpl-${tpl.id}`,
        title: tpl.name,
        templateId: tpl.id,
      });
      expect(summary).toContain(tpl.name);
      const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      expect(snap.sheetOrder.length).toBeGreaterThan(0);
      const firstSheet = snap.sheets[snap.sheetOrder[0]];
      expect(Object.keys(firstSheet.cellData).length).toBeGreaterThan(0);
    }
  });
});
