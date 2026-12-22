import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  initializeUnifiedYDoc,
  validateUpdateForRole,
} from '../index.js';

describe('validateUpdateForRole — security hardening & RBAC regression suite', () => {
  it('blocks out-of-order pending-struct smuggling by a commenter (P0 regression)', () => {
    const server = new Y.Doc();
    initializeUnifiedYDoc(server, {
      docId: 'sec-pending-struct',
      docType: 'doc',
      title: 'Confidential',
      initialText: 'Initial body',
    });

    const attacker = new Y.Doc();
    Y.applyUpdateV2(attacker, Y.encodeStateAsUpdateV2(server));

    // Attacker creates step 1 (legitimate comment) and step 2 (malicious prosemirror tamper)
    const sv0 = Y.encodeStateVector(attacker);
    attacker.transact(() => {
      attacker.getMap(YDOC_ROOTS.COMMENTS).set('c1', { id: 'c1', body: 'hi' });
    });
    const sv1 = Y.encodeStateVector(attacker);
    const step1 = Y.encodeStateAsUpdate(attacker, sv0);

    attacker.transact(() => {
      const frag = attacker.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      const para = frag.get(1) as Y.XmlElement;
      const text = para.get(0) as Y.XmlText;
      text.insert(0, 'SMUGGLED ');
    });
    const step2 = Y.encodeStateAsUpdate(attacker, sv1);

    // Send step2 BEFORE step1 (forces pendingStructs in Yjs if applied naively)
    const resStep2 = validateUpdateForRole(server, step2, 'commenter', 'doc', 'v1');
    expect(resStep2.allowed).toBe(false);

    // Same attack over V2 wire encoding
    const step2v2 = Y.encodeStateAsUpdateV2(attacker, sv1);
    const resStep2v2 = validateUpdateForRole(server, step2v2, 'commenter', 'doc', 'v2');
    expect(resStep2v2.allowed).toBe(false);

    // Legitimate step1 alone is allowed
    expect(validateUpdateForRole(server, step1, 'commenter', 'doc', 'v1').allowed).toBe(true);
  });

  it('blocks future-clock DeleteSet (pendingDs) poisoning by a commenter (P0 regression)', () => {
    const server = new Y.Doc();
    initializeUnifiedYDoc(server, {
      docId: 'sec-pending-ds',
      docType: 'doc',
      title: 'Protected',
      initialText: 'Do not delete me',
    });

    const editor = new Y.Doc();
    Y.applyUpdateV2(editor, Y.encodeStateAsUpdateV2(server));

    // Editor inserts text (NOT yet known to server)
    editor.transact(() => {
      const frag = editor.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      const para = frag.get(1) as Y.XmlElement;
      const text = para.get(0) as Y.XmlText;
      text.insert(0, 'Secret sentence. ');
    });

    // Another client receives editor's update and creates a deletion targeting editor's unseen clock
    const attacker = new Y.Doc();
    Y.applyUpdateV2(attacker, Y.encodeStateAsUpdateV2(editor));
    const svBeforeDelete = Y.encodeStateVector(attacker);
    attacker.transact(() => {
      const frag = attacker.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      const para = frag.get(1) as Y.XmlElement;
      const text = para.get(0) as Y.XmlText;
      text.delete(0, 7);
    });
    const deleteOnlyUpdate = Y.encodeStateAsUpdate(attacker, svBeforeDelete);

    // Server has not seen editor's clock yet -> DeleteSet targets unseen clock -> MUST reject!
    const verdict = validateUpdateForRole(server, deleteOnlyUpdate, 'commenter', 'doc', 'v1');
    expect(verdict.allowed).toBe(false);
    expect(verdict.reason).toBeTruthy();
  });

  it('restricts PDF commenter strictly to pdfLayers.annotations & comments (blocks pageRotations/formFields)', () => {
    const server = new Y.Doc();
    initializeUnifiedYDoc(server, {
      docId: 'sec-pdf',
      docType: 'pdf',
      title: 'Contract.pdf',
    });

    const commenter = new Y.Doc();
    Y.applyUpdateV2(commenter, Y.encodeStateAsUpdateV2(server));

    // Allowed: add a PDF annotation
    const sv1 = Y.encodeStateVector(commenter);
    new PdfYjsModel(commenter).upsertAnnotation({
      id: 'ann-ok',
      pageNumber: 1,
      type: 'highlight',
      rects: [{ x: 0.1, y: 0.2, w: 0.3, h: 0.05 }],
      style: { color: '#FACC15', opacity: 0.4 },
      authorId: 'u-commenter',
      createdAt: 1000,
      updatedAt: 1000,
    });
    const annUpd = Y.encodeStateAsUpdate(commenter, sv1);
    expect(validateUpdateForRole(server, annUpd, 'commenter', 'pdf', 'v1').allowed).toBe(true);
    Y.applyUpdate(server, annUpd);

    // Disallowed: mutate pdfLayers.pageRotations
    const sv2 = Y.encodeStateVector(commenter);
    new PdfYjsModel(commenter).setRotation(90, 'global');
    const rotUpd = Y.encodeStateAsUpdate(commenter, sv2);
    expect(validateUpdateForRole(server, rotUpd, 'commenter', 'pdf', 'v1').allowed).toBe(false);

    // Allowed for editor!
    expect(validateUpdateForRole(server, rotUpd, 'editor', 'pdf', 'v1').allowed).toBe(true);

    // Disallowed for commenter: mutate meta
    const sv3 = Y.encodeStateVector(commenter);
    commenter.getMap(YDOC_ROOTS.META).set('title', 'PWNED');
    const metaUpd = Y.encodeStateAsUpdate(commenter, sv3);
    expect(validateUpdateForRole(server, metaUpd, 'commenter', 'pdf', 'v1').allowed).toBe(false);
  });

  it('enforces role boundaries across sheet and slide documents for v1 and v2', () => {
    const sheetServer = new Y.Doc();
    initializeUnifiedYDoc(sheetServer, { docId: 'sec-sheet', docType: 'sheet', title: 'Sheet' });
    const sheetClient = new Y.Doc();
    Y.applyUpdateV2(sheetClient, Y.encodeStateAsUpdateV2(sheetServer));

    const svSheet = Y.encodeStateVector(sheetClient);
    new UniverYjsModel(sheetClient).setCell('sheet_01', 0, 0, { v: 'Tampered' });
    const sheetUpdV1 = Y.encodeStateAsUpdate(sheetClient, svSheet);
    const sheetUpdV2 = Y.encodeStateAsUpdateV2(sheetClient, svSheet);

    expect(validateUpdateForRole(sheetServer, sheetUpdV1, 'viewer', 'sheet', 'v1').allowed).toBe(false);
    expect(validateUpdateForRole(sheetServer, sheetUpdV1, 'commenter', 'sheet', 'v1').allowed).toBe(false);
    expect(validateUpdateForRole(sheetServer, sheetUpdV2, 'commenter', 'sheet', 'v2').allowed).toBe(false);
    expect(validateUpdateForRole(sheetServer, sheetUpdV1, 'editor', 'sheet', 'v1').allowed).toBe(true);
    expect(validateUpdateForRole(sheetServer, sheetUpdV2, 'owner', 'sheet', 'v2').allowed).toBe(true);

    const slideServer = new Y.Doc();
    initializeUnifiedYDoc(slideServer, { docId: 'sec-slide', docType: 'slide', title: 'Deck' });
    const slideClient = new Y.Doc();
    Y.applyUpdateV2(slideClient, Y.encodeStateAsUpdateV2(slideServer));

    const svSlide = Y.encodeStateVector(slideClient);
    new SlidesYjsModel(slideClient).addSlide({ title: 'Rogue Slide' });
    const slideUpdV1 = Y.encodeStateAsUpdate(slideClient, svSlide);

    expect(validateUpdateForRole(slideServer, slideUpdV1, 'viewer', 'slide', 'v1').allowed).toBe(false);
    expect(validateUpdateForRole(slideServer, slideUpdV1, 'commenter', 'slide', 'v1').allowed).toBe(false);
    expect(validateUpdateForRole(slideServer, slideUpdV1, 'editor', 'slide', 'v1').allowed).toBe(true);
  });

  it('rejects malformed update payloads safely for commenters without crashing', () => {
    const server = new Y.Doc();
    initializeUnifiedYDoc(server, { docId: 'sec-bad', docType: 'doc', title: 'Bad' });
    const garbage = new Uint8Array([0xff, 0xfe, 0xfd, 0x01, 0x02]);
    const verdict = validateUpdateForRole(server, garbage, 'commenter', 'doc', 'v1');
    expect(verdict.allowed).toBe(false);
  });
});
