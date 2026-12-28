import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  YDOC_ROOTS,
  applyWordMarkdownEdit,
  applyWordOperations,
  normalizeWordOperation,
  readWordXmlText,
} from '../index.js';

const openDocs: Y.Doc[] = [];
function makeDocument() {
  const doc = new Y.Doc();
  openDocs.push(doc);
  const root = doc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
  const paragraph = new Y.XmlElement('paragraph');
  root.insert(0, [paragraph]);
  return { doc, root, paragraph };
}

afterEach(() => {
  for (const doc of openDocs.splice(0)) doc.destroy();
});

const bold = { bold: {} };
const link = { link: { href: 'https://example.test/private', target: '_blank' } };
const red = { textStyle: { color: '#cc0011', fontSize: '16px' } };

describe('Word visible text and literal replacement', () => {
  it('edits visible text, preserves the matched marks, and never targets XML attributes', () => {
    const { doc, paragraph } = makeDocument();
    const text = new Y.XmlText();
    paragraph.insert(0, [text]);
    text.applyDelta([
      { insert: '前🚀', attributes: bold },
      { insert: '旧版本', attributes: link },
      { insert: ' 与 ' },
      { insert: '旧版本', attributes: red },
      { insert: '末尾' },
    ]);
    const original = text.toDelta();
    for (const find of ['private', '<bold>']) {
      expect(() => applyWordOperations(doc, [{ op: 'find_replace', find, replace: '误改' }])).toThrow(/未在/);
      expect(text.toDelta()).toEqual(original);
    }
    const operation = { op: 'find_replace', find: '旧版本', replace: '新🚀' } as const;
    const preview = applyWordOperations(doc, [operation], { dryRun: true });
    expect(preview.summaryLines[0]).toContain('共 2 处');
    expect(text.toDelta()).toEqual(original);
    const result = applyWordOperations(doc, [operation]);
    expect(result.summaryLines).toEqual(preview.summaryLines);
    expect(readWordXmlText(text)).toBe('前🚀新🚀 与 新🚀末尾');
    expect(text.toDelta()).toEqual([
      { insert: '前🚀', attributes: bold },
      { insert: '新🚀', attributes: link },
      { insert: ' 与 ' },
      { insert: '新🚀', attributes: red },
      { insert: '末尾' },
    ]);
  });

  it.each([false, true])('finds a split match before a single-run match (replaceAll=%s)', (replaceAll) => {
    const { doc, paragraph, root } = makeDocument();
    const left = new Y.XmlText();
    const right = new Y.XmlText();
    paragraph.insert(0, [left, right]);
    left.applyDelta([{ insert: '前缀' }, { insert: '目', attributes: bold }]);
    right.applyDelta([
      { insert: '标', attributes: red },
      { insert: '目标|目', attributes: link },
      { insert: '标尾', attributes: bold },
    ]);
    const before = [left.toDelta(), right.toDelta()];
    const undo = new Y.UndoManager(root, { trackedOrigins: new Set(['local-smart-transform']) });
    try {
      const result = applyWordOperations(doc, [
        { op: 'find_replace', find: '目标', replace: '目标升级', replaceAll },
      ], { origin: 'local-smart-transform' });
      expect(result.summaryLines[0]).toContain(replaceAll ? '共 3 处' : '共 1 处');
      expect(left.toDelta()).toEqual([{ insert: '前缀' }, { insert: '目标升级', attributes: bold }]);
      if (replaceAll) {
        expect(right.toDelta()).toEqual([
          { insert: '目标升级|目标升级', attributes: link },
          { insert: '尾', attributes: bold },
        ]);
      } else {
        expect(right.toDelta()).toEqual([
          { insert: '目标|目', attributes: link },
          { insert: '标尾', attributes: bold },
        ]);
      }
      const after = [left.toDelta(), right.toDelta()];
      expect(undo.undoStack).toHaveLength(1);
      undo.undo();
      expect([left.toDelta(), right.toDelta()]).toEqual(before);
      undo.redo();
      expect([left.toDelta(), right.toDelta()]).toEqual(after);
    } finally {
      undo.destroy();
    }
  });

  it('never spans inline objects or paragraph boundaries, and counts Yjs embeds correctly', () => {
    const { doc, paragraph, root } = makeDocument();
    const embedded = new Y.XmlText('前');
    paragraph.insert(0, [
      new Y.XmlText('硬'), new Y.XmlElement('hardBreak'), new Y.XmlText('换行'),
      new Y.XmlElement('docImage'), embedded,
    ]);
    embedded.insertEmbed(1, { image: 'asset' });
    embedded.insert(2, '后缀');
    const second = new Y.XmlElement('paragraph');
    second.insert(0, [new Y.XmlText('下段')]);
    root.insert(1, [second]);
    for (const find of ['硬换行', '换行前', '前后', '后缀下段']) {
      expect(() => applyWordOperations(doc, [{ op: 'find_replace', find, replace: '' }])).toThrow(/未在/);
    }
    applyWordOperations(doc, [{ op: 'find_replace', find: '后缀', replace: '更长后缀' }]);
    expect(embedded.toDelta()).toEqual([{ insert: '前' }, { insert: { image: 'asset' } }, { insert: '更长后缀' }]);
  });

  it('leaves the original document and undo history intact when a later operation misses', () => {
    const { doc, paragraph, root } = makeDocument();
    paragraph.insert(0, [new Y.XmlText('初始文稿')]);
    const before = Y.encodeStateAsUpdateV2(doc);
    const undo = new Y.UndoManager(root, { trackedOrigins: new Set(['ai-agent']) });
    try {
      expect(() => applyWordOperations(doc, [
        { op: 'find_replace', find: '初始', replace: '改写' },
        { op: 'find_replace', find: '不存在', replace: '无效' },
      ])).toThrow(/不存在/);
      expect(Y.encodeStateAsUpdateV2(doc)).toEqual(before);
      expect(undo.undoStack).toHaveLength(0);
    } finally {
      undo.destroy();
    }
  });

  it('permits explicit deletion only and rejects malformed UTF-16', () => {
    const { doc, paragraph } = makeDocument();
    const text = new Y.XmlText('🚀甲甲甲');
    paragraph.insert(0, [text]);
    expect(() => normalizeWordOperation({ op: 'find_replace', find: '甲' })).toThrow(/replace/);
    expect(() => normalizeWordOperation({ op: 'find_replace', find: '\ud83d', replace: '' })).toThrow();
    expect(() => normalizeWordOperation({ op: 'find_replace', find: '甲', replace: '\ud800' })).toThrow();
    const del = normalizeWordOperation({ op: 'replace_text', oldText: '甲', newText: '', replaceAll: 'false' });
    applyWordOperations(doc, [del]);
    expect(readWordXmlText(text)).toBe('🚀甲甲');
    applyWordOperations(doc, [{ op: 'find_replace', find: '甲', replace: '' }]);
    expect(readWordXmlText(text)).toBe('🚀');
  });

  it('uses visible heading text for section anchors, insertion and generated tables of contents', () => {
    const { doc, root } = makeDocument();
    applyWordMarkdownEdit(doc, { mode: 'replace_all', markdown: '# 总**体**[计划](https://example.test)\n\n尾段' });
    const res = applyWordMarkdownEdit(doc, {
      mode: 'insert_after_heading', headingMatch: '总体计划', markdown: '摘要',
    });
    expect(res.matchedHeading).toBe('总体计划');
    expect(root.get(1)?.toString()).toContain('摘要');
    const result = applyWordOperations(doc, [
      { op: 'replace_section', headingMatch: '总体计划', markdown: '新内容' },
      { op: 'generate_toc' },
    ]);
    expect(result.summaryLines[0]).toContain('总体计划');
    expect(root.get(1)?.toString()).toContain('总体计划');
    expect(root.get(1)?.toString()).not.toContain('https://');
  });
});
