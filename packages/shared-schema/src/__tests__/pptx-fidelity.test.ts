import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  SlidesYjsModel,
  YDOC_ROOTS,
  applyDrawingMlFillShade,
  applySlideOperations,
  areSlideParagraphsEqual,
  composeMetricSlideFontFamily,
  evaluatePresetGeometry,
  isKnownPresetGeometry,
  listPresetGeometryNames,
  readSlideEmbeddedFonts,
  slideElementToTipTapDoc,
  tipTapDocToSlideParagraphs,
  type SlideElementData,
  type SlideParagraph,
} from '../index.js';

describe('PPTX 187-shape DrawingML geometry engine', () => {
  it('evaluates all 187 ECMA-376 preset geometries without NaN or empty paths', () => {
    const names = listPresetGeometryNames();
    expect(names).toHaveLength(187);
    expect(isKnownPresetGeometry('wedgeRoundRectCallout')).toBe(true);
    expect(isKnownPresetGeometry('bentConnector3')).toBe(true);
    expect(isKnownPresetGeometry('nonexistentPreset')).toBe(false);

    for (const name of names) {
      const evaluated = evaluatePresetGeometry(name, 260, 140);
      expect(evaluated, `preset ${name} should evaluate`).not.toBeNull();
      expect(evaluated!.paths.length, `preset ${name} should have paths`).toBeGreaterThan(0);
      for (const path of evaluated!.paths) {
        expect(path.d.length, `preset ${name} path should be non-empty`).toBeGreaterThan(0);
        expect(path.d).not.toMatch(/NaN|Infinity|undefined/);
      }
    }
  });

  it('honors OOXML avLst adjustment overrides and multi-face shading', () => {
    const defaultArrow = evaluatePresetGeometry('rightArrow', 200, 100);
    const customArrow = evaluatePresetGeometry('rightArrow', 200, 100, { adj1: 20000, adj2: 80000 });
    expect(defaultArrow).not.toBeNull();
    expect(customArrow).not.toBeNull();
    expect(customArrow!.paths[0].d).not.toBe(defaultArrow!.paths[0].d);

    const cube = evaluatePresetGeometry('cube', 180, 140);
    expect(cube).not.toBeNull();
    const fillModes = new Set(cube!.paths.map((p) => p.fillMode));
    expect(fillModes.has('darkenLess')).toBe(true);
    expect(fillModes.has('lightenLess')).toBe(true);
    expect(applyDrawingMlFillShade('#2563EB', 'darken')).not.toBe('#2563EB');
    expect(applyDrawingMlFillShade('#2563EB', 'lighten')).not.toBe('#2563EB');
    expect(applyDrawingMlFillShade('#2563EB', 'none')).toBe('none');

    // Full 360-deg ellipse arc must emit at least two SVG A segments so it never collapses
    const ellipse = evaluatePresetGeometry('ellipse', 240, 120);
    expect((ellipse!.paths[0].d.match(/\bA\b/g) ?? []).length).toBeGreaterThanOrEqual(2);

    // Callout produces an inset text rectangle excluding its tail
    const callout = evaluatePresetGeometry('wedgeRoundRectCallout', 240, 140);
    expect(callout?.textRect).toBeDefined();
    expect(callout!.textRect!.right).toBeGreaterThan(callout!.textRect!.left);
  });

  it('builds metric-compatible open-source font fallback stacks', () => {
    const calibri = composeMetricSlideFontFamily('Calibri');
    expect(calibri).toContain('"Calibri"');
    expect(calibri).toContain('"Carlito"');

    const cambria = composeMetricSlideFontFamily('"Cambria", "宋体"');
    expect(cambria).toContain('"Caladea"');
    expect(cambria).toContain('"SimSun"');
    expect(cambria).toContain('"Noto Serif CJK SC"');
  });

  it('reads embeddedFonts metadata from Y.Doc safely', () => {
    const doc = new Y.Doc();
    doc.getMap(YDOC_ROOTS.META).set('embeddedFonts', [
      { family: 'CorpSans', weight: 'normal', style: 'normal', url: '/api/assets/f1', format: 'truetype' },
      { invalid: true },
    ]);
    const fonts = readSlideEmbeddedFonts(doc);
    expect(fonts).toHaveLength(1);
    expect(fonts[0].family).toBe('CorpSans');
  });
});

describe('Slide rich-text TipTap lossless conversion', () => {
  it('preserves multi-paragraph and multi-run styling across TipTap round-trips', () => {
    const element: SlideElementData = {
      id: 'el-rich-1',
      type: 'text',
      x: 40,
      y: 40,
      w: 400,
      h: 160,
      content: '• 核心指标 98%\n二行斜体说明',
      paragraphs: [
        {
          align: 'center',
          bullet: '•',
          bulletColor: '#2563EB',
          bulletFontSize: 16,
          marginLeft: 18,
          indent: -12,
          spaceAfter: 8,
          lineHeight: 1.3,
          runs: [
            { text: '核心指标 ', bold: true, color: '#0F172A', fontSize: 20, fontFamily: 'Calibri' },
            { text: '98%', bold: true, underline: true, color: '#16A34A', fontSize: 24, verticalAlign: 'super' },
          ],
        },
        {
          align: 'left',
          runs: [
            { text: '二行', italic: true, strike: true, color: '#64748B', fontSize: 14, href: 'https://example.com' },
            { text: '斜体说明', italic: true, color: '#64748B', fontSize: 14, smallCaps: true },
          ],
        },
      ],
    };

    const tipTapDoc = slideElementToTipTapDoc(element);
    expect(tipTapDoc.content).toHaveLength(2);

    const restored = tipTapDocToSlideParagraphs(tipTapDoc, element);
    expect(areSlideParagraphsEqual(restored.paragraphs, element.paragraphs)).toBe(true);
    expect(restored.paragraphs[0].bullet).toBe('•');
    expect(restored.paragraphs[0].bulletColor).toBe('#2563EB');
    expect(restored.paragraphs[0].runs[1].color).toBe('#16A34A');
    expect(restored.paragraphs[0].runs[1].verticalAlign).toBe('super');
    expect(restored.paragraphs[1].runs[0].href).toBe('https://example.com');
    expect(restored.paragraphs[1].runs[1].smallCaps).toBe(true);
  });
});

describe('PPT update_element text replacement', () => {
  function fixture(paragraphs?: SlideParagraph[]) {
    const doc = new Y.Doc();
    const model = new SlidesYjsModel(doc);
    const element: SlideElementData = {
      id: 'selected', type: 'text', x: 32, y: 34, w: 440, h: 220,
      content: '旧内容', ...(paragraphs ? { paragraphs } : {}),
    };
    model.addSlide({ elements: [element, { ...element, id: 'other', y: 280 }] });
    const target = { op: 'update_element' as const, slideIndex: 1, elementId: element.id };
    const current = () => model.listSlides()[0].elements[0];
    return { doc, model, target, current };
  }

  it('keeps plain text native and respects explicitly supplied rich runs', () => {
    const { doc, current, target } = fixture();
    try {
      applySlideOperations(doc, [{ ...target, content: '原生\n文本' }]);
      expect(current().content).toBe('原生\n文本');
      expect(current().paragraphs).toBeUndefined();
      const paragraphs = [{ runs: [{ text: '新', bold: true }, { text: '内容', italic: true }] }];
      applySlideOperations(doc, [{ ...target, content: '新内容', paragraphs }]);
      expect(current().paragraphs).toEqual(paragraphs);
    } finally {
      doc.destroy();
    }
  });

  it('updates the rendered text, preserves line styles, and undoes in one transaction', () => {
    const paragraphs: SlideParagraph[] = [
      {
        align: 'center', bullet: '•', indent: -8, spaceAfter: 5,
        runs: [
          { text: '旧', bold: true, color: '#112233', fontSize: 24, href: 'https://example.test/old' },
          { text: '内容', italic: true },
        ],
      },
      { align: 'right', runs: [{ text: '说明', fontFamily: 'Calibri', italic: true }] },
    ];
    const { doc, model, target, current } = fixture(paragraphs);
    const undo = new Y.UndoManager(doc.getMap(YDOC_ROOTS.SLIDES), { trackedOrigins: new Set(['ai-agent']) });
    try {
      const before = current();
      const content = '新内容\n新说明\n\n尾行';
      const op = { ...target, content: content.replace(/\n/g, '\r\n') };
      applySlideOperations(doc, [op], { dryRun: true });
      expect(current()).toEqual(before);
      applySlideOperations(doc, [op]);
      const updated = current();
      expect(updated.content).toBe(content);
      expect(updated.paragraphs).toEqual([
        { ...paragraphs[0], runs: [{ text: '新内容', bold: true, color: '#112233', fontSize: 24 }] },
        { ...paragraphs[1], runs: [{ text: '新说明', fontFamily: 'Calibri', italic: true }] },
        { ...paragraphs[0], runs: [{ text: '', bold: true, color: '#112233', fontSize: 24 }] },
        { ...paragraphs[0], runs: [{ text: '尾行', bold: true, color: '#112233', fontSize: 24 }] },
      ]);
      expect(slideElementToTipTapDoc(updated).content.map((p) =>
        p.content?.map((run) => run.text).join('') ?? '',
      )).toEqual(['新内容', '新说明', '', '尾行']);
      expect(model.listSlides()[0].elements[1].paragraphs).toEqual(paragraphs);
      undo.undo();
      expect(current()).toEqual(before);
      undo.redo();
      expect(current()).toEqual(updated);
    } finally {
      undo.destroy();
      doc.destroy();
    }
  });

  it('keeps unchanged partial links intact without copying links to changed or added lines', () => {
    const paragraphs: SlideParagraph[] = [
      { runs: [{ text: '参考', href: 'https://example.test/ref' }, { text: '文献' }] },
      { runs: [{ text: '跳转', slideJumpIndex: 0 }, { text: '部分' }] },
      { runs: [{ text: '整行', slideJumpIndex: 0 }] },
    ];
    const { doc, current, target } = fixture(paragraphs);
    try {
      applySlideOperations(doc, [{ ...target, content: '参考文献\n修改\n整行更新\n新增' }]);
      expect(current().paragraphs).toEqual([
        paragraphs[0],
        { runs: [{ text: '修改' }] },
        { runs: [{ text: '整行更新' }] },
        { runs: [{ text: '新增' }] },
      ]);
      applySlideOperations(doc, [{ ...target, content: '' }]);
      expect(current().content).toBe('');
      expect(current().paragraphs).toEqual([{ runs: [{ text: '' }] }]);
    } finally {
      doc.destroy();
    }
  });
});
