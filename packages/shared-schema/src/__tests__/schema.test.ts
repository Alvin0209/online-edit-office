import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractAssetManifest,
  extractPlainTextExcerpt,
  initializeUnifiedYDoc,
  normalizedRectToPdfPoints,
  simplifyInkPath,
  validateUpdateForRole,
  viewportRectToNormalized,
} from '../index.js';
import { decodeYDocSnapshot, encodeYDocSnapshotZstd } from '../node.js';

describe('Unified Y.Doc contract & snapshots', () => {
  it('initializes doc/sheet/pdf roots and round-trips Zstd V2 snapshots', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, {
      docId: 'doc-1',
      docType: 'doc',
      title: 'Q4 协同架构设计',
      initialText: '支持 TipTap、Univer 与 PDF.js 实时协同编辑。',
    });

    doc.getMap(YDOC_ROOTS.ASSETS).set('ast_1', {
      assetId: 'ast_1',
      sha256: 'a'.repeat(64),
      mimeType: 'image/png',
      byteSize: 12345,
      refType: 'image',
    });

    expect(extractPlainTextExcerpt(doc)).toContain('Q4 协同架构设计');
    expect(extractPlainTextExcerpt(doc)).toContain('TipTap');
    expect(extractAssetManifest(doc)).toHaveLength(1);

    const snap = encodeYDocSnapshotZstd(doc);
    expect(snap.compressed.byteLength).toBeGreaterThan(0);

    const restored = new Y.Doc();
    Y.applyUpdateV2(restored, decodeYDocSnapshot(snap.compressed, 'yjs-v2-zstd'));
    expect(extractPlainTextExcerpt(restored)).toBe(extractPlainTextExcerpt(doc));
  });
});

describe('Role-based CRDT namespace validation', () => {
  it('blocks commenter from editing prosemirror body while allowing comments', () => {
    const base = new Y.Doc();
    initializeUnifiedYDoc(base, {
      docId: 'doc-2',
      docType: 'doc',
      title: 'Spec',
      initialText: 'Hello',
    });

    // Clone for commenter client
    const client = new Y.Doc();
    Y.applyUpdateV2(client, Y.encodeStateAsUpdateV2(base));

    // 1. Valid comment write
    const sv1 = Y.encodeStateVector(base);
    client.transact(() => {
      const comments = client.getMap(YDOC_ROOTS.COMMENTS);
      comments.set('thread-1', { id: 'thread-1', status: 'open', body: 'LGTM' });
    });
    const commentUpdate = Y.encodeStateAsUpdateV2(client, sv1);
    const commentCheck = validateUpdateForRole(base, commentUpdate, 'commenter', 'doc', 'v2');
    expect(commentCheck.allowed).toBe(true);

    // Apply valid comment to server
    Y.applyUpdateV2(base, commentUpdate);

    // 2. Malicious body tamper by commenter (nested XmlText edit inside prosemirror)
    const sv2 = Y.encodeStateVector(base);
    client.transact(() => {
      const frag = client.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      const para = frag.get(1) as Y.XmlElement;
      const text = para.get(0) as Y.XmlText;
      text.insert(0, 'HACKED ');
    });
    const maliciousUpdate = Y.encodeStateAsUpdateV2(client, sv2);
    const tamperCheck = validateUpdateForRole(base, maliciousUpdate, 'commenter', 'doc', 'v2');
    expect(tamperCheck.allowed).toBe(false);
    expect(tamperCheck.touchedRoots).toContain(YDOC_ROOTS.PROSEMIRROR);

    // 3. Viewer is always denied
    expect(validateUpdateForRole(base, commentUpdate, 'viewer', 'doc', 'v2').allowed).toBe(false);
  });
});

describe('UniverYjsModel stable logical row/col IDs', () => {
  it('converges without cell index drift during concurrent insertRows and setCell', () => {
    const docA = new Y.Doc();
    initializeUnifiedYDoc(docA, { docId: 'sheet-1', docType: 'sheet', title: 'Budget' });
    const modelA = new UniverYjsModel(docA);

    // Populate initial rows 0..4
    modelA.setRangeCells('sheet_01', [
      { row: 0, col: 0, cell: { v: 'Header' } },
      { row: 1, col: 0, cell: { v: 'Row1' } },
      { row: 2, col: 0, cell: { v: 'Row2' } },
      { row: 3, col: 0, cell: { v: 'TargetOriginal' } },
      { row: 4, col: 0, cell: { v: 'Row4' } },
    ]);

    // Sync initial state to User B
    const docB = new Y.Doc();
    Y.applyUpdateV2(docB, Y.encodeStateAsUpdateV2(docA));
    const modelB = new UniverYjsModel(docB);

    // Offline concurrent operations:
    // User A inserts 2 new rows at index 1
    const svA = Y.encodeStateVector(docA);
    modelA.insertRows('sheet_01', 1, 2);
    const updateFromA = Y.encodeStateAsUpdateV2(docA, svA);

    // User B concurrently edits original row 3 (col 0)
    const svB = Y.encodeStateVector(docB);
    modelB.setCell('sheet_01', 3, 0, { v: 'TargetEditedByB' });
    const updateFromB = Y.encodeStateAsUpdateV2(docB, svB);

    // Exchange updates
    Y.applyUpdateV2(docA, updateFromB);
    Y.applyUpdateV2(docB, updateFromA);

    const snapA = modelA.toWorkbookSnapshot();
    const snapB = modelB.toWorkbookSnapshot();

    // Both clients converge identically: TargetEditedByB shifted cleanly from row 3 -> row 5!
    expect(snapA.sheets.sheet_01.cellData[5][0].v).toBe('TargetEditedByB');
    expect(snapB.sheets.sheet_01.cellData[5][0].v).toBe('TargetEditedByB');
    expect(snapA.sheets.sheet_01.cellData[3][0].v).toBe('Row1');
    expect(snapA.sheets.sheet_01.cellData[1]).toBeUndefined();
    expect(snapA.sheets.sheet_01.cellData[2]).toBeUndefined();
  });
});

describe('PdfYjsModel normalized coordinates and ink simplification', () => {
  it('converts viewport rect to normalized and PDF bottom-left coordinates accurately', () => {
    const norm = viewportRectToNormalized({ x: 100, y: 200, w: 200, h: 100 }, 1000, 1000);
    expect(norm).toEqual({ x: 0.1, y: 0.2, w: 0.2, h: 0.1 });

    const pdfPt = normalizedRectToPdfPoints(norm, 600, 800);
    expect(pdfPt.x).toBeCloseTo(60, 4);
    expect(pdfPt.width).toBeCloseTo(120, 4);
    expect(pdfPt.height).toBeCloseTo(80, 4);
    expect(pdfPt.y).toBeCloseTo(560, 4);
  });

  it('reduces ink path points significantly via RDP simplification', () => {
    const raw: Array<[number, number]> = [];
    for (let i = 0; i <= 100; i++) {
      raw.push([i / 100, 0.5 + Math.sin(i / 10) * 0.0002]);
    }
    const simplified = simplifyInkPath(raw, 0.0015);
    expect(simplified.length).toBeLessThan(10);

    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'pdf-1', docType: 'pdf', title: 'Contract.pdf' });
    const pdf = new PdfYjsModel(doc);
    pdf.upsertAnnotation({
      id: 'ann-1',
      pageNumber: 1,
      type: 'ink',
      rects: [{ x: 0.1, y: 0.1, w: 0.5, h: 0.05 }],
      inkPaths: [raw],
      style: { color: '#EF4444', opacity: 0.9, strokeWidth: 2 },
      authorId: 'user-1',
      createdAt: Date.now(),
      updatedAt: Date.now(),
    });

    const saved = pdf.listAnnotations(1);
    expect(saved).toHaveLength(1);
    expect(saved[0].inkPaths![0].length).toBeLessThan(10);
  });
});

describe('SlidesYjsModel collaborative slide deck', () => {
  it('converges concurrent slide edits and blocks commenter tampering', () => {
    const docA = new Y.Doc();
    initializeUnifiedYDoc(docA, { docId: 'slide-1', docType: 'slide', title: '年度技术汇报' });
    const modelA = new SlidesYjsModel(docA);
    expect(modelA.listSlides()).toHaveLength(2);
    expect(extractPlainTextExcerpt(docA)).toContain('年度技术汇报');

    const docB = new Y.Doc();
    Y.applyUpdateV2(docB, Y.encodeStateAsUpdateV2(docA));
    const modelB = new SlidesYjsModel(docB);

    const svB = Y.encodeStateVector(docB);
    modelB.addSlide({ title: '第三页：性能优化' });
    const updateFromB = Y.encodeStateAsUpdateV2(docB, svB);

    // Commenter must not be allowed to modify slides namespace
    expect(validateUpdateForRole(docA, updateFromB, 'commenter', 'slide', 'v2').allowed).toBe(false);
    expect(validateUpdateForRole(docA, updateFromB, 'editor', 'slide', 'v2').allowed).toBe(true);

    Y.applyUpdateV2(docA, updateFromB);
    expect(modelA.listSlides()).toHaveLength(3);
    expect(modelA.listSlides()[2].title).toBe('第三页：性能优化');
  });

  it('merges concurrent edits to two different elements on the SAME slide without LWW loss', () => {
    const docA = new Y.Doc();
    initializeUnifiedYDoc(docA, { docId: 'slide-2', docType: 'slide', title: '同页并发测试' });
    const modelA = new SlidesYjsModel(docA);
    const firstSlide = modelA.listSlides()[0];
    expect(firstSlide.elements.length).toBeGreaterThanOrEqual(2);
    const [el1, el2] = firstSlide.elements;

    const docB = new Y.Doc();
    Y.applyUpdateV2(docB, Y.encodeStateAsUpdateV2(docA));
    const modelB = new SlidesYjsModel(docB);

    // Offline concurrent edits on the EXACT SAME slide:
    // User A edits el1, User B simultaneously edits el2 + adds a brand new card!
    const svA = Y.encodeStateVector(docA);
    modelA.updateElement(firstSlide.id, el1.id, { content: '用户A修改的标题', x: 120 });
    const updA = Y.encodeStateAsUpdateV2(docA, svA);

    const svB = Y.encodeStateVector(docB);
    modelB.updateElement(firstSlide.id, el2.id, { content: '用户B修改的正文', y: 220 });
    const addedByB = modelB.addElement(firstSlide.id, {
      type: 'card',
      x: 500,
      y: 300,
      w: 240,
      h: 90,
      content: '用户B新增卡片',
    });
    const updB = Y.encodeStateAsUpdateV2(docB, svB);

    Y.applyUpdateV2(docA, updB);
    Y.applyUpdateV2(docB, updA);

    const mergedA = modelA.listSlides()[0];
    const mergedB = modelB.listSlides()[0];
    expect(mergedA.elements.find((e) => e.id === el1.id)?.content).toBe('用户A修改的标题');
    expect(mergedA.elements.find((e) => e.id === el2.id)?.content).toBe('用户B修改的正文');
    expect(mergedA.elements.find((e) => e.id === addedByB?.id)?.content).toBe('用户B新增卡片');
    expect(mergedB.elements).toEqual(mergedA.elements);
  });

  it('produces 100% structuredClone-safe workbook snapshots even when styles is a legacy Y.Map', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'sheet-clone', docType: 'sheet', title: 'CloneTest' });
    // Simulate legacy documents whose styles field was stored as Y.Map
    doc.getMap(YDOC_ROOTS.WORKBOOK).set('styles', new Y.Map());
    const model = new UniverYjsModel(doc);
    const snap = model.toWorkbookSnapshot();
    const cloned = structuredClone(snap);
    expect(cloned.sheetOrder).toContain('sheet_01');
    expect(cloned.styles).toEqual({});
  });

  it('removes deleted columns and invalid merge regions from the shared model', () => {
    const doc = new Y.Doc();
    initializeUnifiedYDoc(doc, { docId: 'sheet-delete-col', docType: 'sheet', title: 'Delete column' });
    const model = new UniverYjsModel(doc);
    model.setRangeCells('sheet_01', [
      { row: 0, col: 0, cell: { v: 'A1' } },
      { row: 0, col: 1, cell: { v: 'B1' } },
      { row: 0, col: 2, cell: { v: 'C1' } },
    ]);

    const sheet = model.getSheetMap('sheet_01');
    const rowOrder = sheet.get('rowOrder') as Y.Array<string>;
    const colOrder = sheet.get('colOrder') as Y.Array<string>;
    const merges = sheet.get('mergeData') as Y.Map<Record<string, string>>;
    merges.set('m1', {
      startRowId: rowOrder.get(0),
      endRowId: rowOrder.get(0),
      startColId: colOrder.get(1),
      endColId: colOrder.get(2),
    });

    model.deleteColumns('sheet_01', 1, 1);
    const snapshot = model.toWorkbookSnapshot();
    expect(snapshot.sheets.sheet_01.cellData[0][0].v).toBe('A1');
    expect(snapshot.sheets.sheet_01.cellData[0][1].v).toBe('C1');
    expect(snapshot.sheets.sheet_01.mergeData).toHaveLength(0);
  });
});
