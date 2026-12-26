import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  SlidesYjsModel,
  YDOC_ROOTS,
  clearPresetGeometryCaches,
  composeMetricSlideFontFamily,
  evaluatePresetGeometry,
  listPresetGeometryNames,
} from '../index.js';

describe('SlidesYjsModel structural sharing & Z-order precision', () => {
  it('preserves strict object identity for untouched slides across element and slide edits', () => {
    const doc = new Y.Doc();
    const model = new SlidesYjsModel(doc);
    for (let i = 0; i < 10; i += 1) {
      model.addSlide({ title: `Slide ${i + 1}` });
    }

    const snap1 = model.listSlides();
    expect(snap1).toHaveLength(10);

    // Edit 1 element on slide 3
    const targetSlide = snap1[3];
    const targetEl = targetSlide.elements[0];
    const siblingEl = targetSlide.elements[1];
    model.updateElement(targetSlide.id, targetEl.id, { x: 180, content: 'Edited Headline' });

    const snap2 = model.listSlides();
    // Edited slide gets a new object reference, while untouched sibling element preserves identity
    expect(snap2[3]).not.toBe(snap1[3]);
    expect(snap2[3].elements[0].x).toBe(180);
    expect(snap2[3].elements[0].content).toBe('Edited Headline');
    expect(snap2[3].elements[1]).toBe(siblingEl);

    // Every untouched slide keeps its EXACT same object reference (memo hit!)
    for (let i = 0; i < 10; i += 1) {
      if (i === 3) continue;
      expect(snap2[i]).toBe(snap1[i]);
    }

    // Add element to slide 7 -> only slide 7 changes reference
    const added = model.addElement(snap2[7].id, {
      type: 'shape',
      shapeKind: 'roundRect',
      presetGeom: 'roundRect',
      x: 100,
      y: 120,
      w: 160,
      h: 90,
      content: 'Badge',
      bgColor: '#2563EB',
    });
    expect(added).not.toBeNull();
    const snap3 = model.listSlides();
    expect(snap3[7]).not.toBe(snap2[7]);
    expect(snap3[7].elements.some((e) => e.id === added!.id)).toBe(true);
    for (let i = 0; i < 10; i += 1) {
      if (i === 7) continue;
      expect(snap3[i]).toBe(snap2[i]);
    }

    // Update slide metadata (notes) on slide 0 -> only slide 0 changes reference
    model.updateSlide(snap3[0].id, { notes: 'Opening talking points' });
    const snap4 = model.listSlides();
    expect(snap4[0]).not.toBe(snap3[0]);
    expect(snap4[0].notes).toBe('Opening talking points');
    for (let i = 1; i < 10; i += 1) {
      expect(snap4[i]).toBe(snap3[i]);
    }
  });

  it('invalidates cache cleanly on Y.UndoManager undo/redo and remote Y.applyUpdate', () => {
    const docA = new Y.Doc();
    const docB = new Y.Doc();
    const modelA = new SlidesYjsModel(docA);
    const modelB = new SlidesYjsModel(docB);

    const um = new Y.UndoManager(docA.getMap(YDOC_ROOTS.SLIDES), {
      trackedOrigins: new Set(['local-slide']),
    });

    const s1 = modelA.addSlide({ title: 'Cover' });
    const s2 = modelA.addSlide({ title: 'Agenda' });
    um.stopCapturing();
    Y.applyUpdate(docB, Y.encodeStateAsUpdate(docA));

    const bBefore = modelB.listSlides();
    const aBefore = modelA.listSlides();

    modelA.updateElement(s1.id, s1.elements[0].id, { content: 'Updated Cover' });
    um.stopCapturing();
    const aEdited = modelA.listSlides();
    expect(aEdited[0].elements[0].content).toBe('Updated Cover');
    expect(aEdited[1]).toBe(aBefore[1]);

    // Sync incremental update to docB -> slide 2 on docB stays identical reference
    Y.applyUpdate(docB, Y.encodeStateAsUpdate(docA, Y.encodeStateVector(docB)));
    const bAfter = modelB.listSlides();
    expect(bAfter[0]).not.toBe(bBefore[0]);
    expect(bAfter[0].elements[0].content).toBe('Updated Cover');
    expect(bAfter[1]).toBe(bBefore[1]);
    expect(bAfter[1].id).toBe(s2.id);

    // Undo and redo on docA invalidate slide 0 cache without stale values while preserving slide 1 ref
    um.undo();
    const aUndone = modelA.listSlides();
    expect(aUndone[0].elements[0].content).toBe('Cover');
    expect(aUndone[1]).toBe(aBefore[1]);

    um.redo();
    const aRedone = modelA.listSlides();
    expect(aRedone[0].elements[0].content).toBe('Updated Cover');
    expect(aRedone[1]).toBe(aBefore[1]);
    um.destroy();
  });

  it('supports 1-step forward/backward and end-to-end front/back Z-order operations', () => {
    const doc = new Y.Doc();
    const model = new SlidesYjsModel(doc);
    const slide = model.addSlide({
      title: 'Layers',
      elements: [
        { id: 'e1', type: 'shape', x: 0, y: 0, w: 50, h: 50, content: '1' },
        { id: 'e2', type: 'shape', x: 10, y: 10, w: 50, h: 50, content: '2' },
        { id: 'e3', type: 'shape', x: 20, y: 20, w: 50, h: 50, content: '3' },
        { id: 'e4', type: 'shape', x: 30, y: 30, w: 50, h: 50, content: '4' },
      ],
    });
    const order = () => model.listSlides()[0].elements.map((e) => e.id);
    expect(order()).toEqual(['e1', 'e2', 'e3', 'e4']);

    // 1-step forward
    model.reorderElementZ(slide.id, 'e1', 'forward');
    expect(order()).toEqual(['e2', 'e1', 'e3', 'e4']);

    // 1-step backward
    model.reorderElementZ(slide.id, 'e4', 'backward');
    expect(order()).toEqual(['e2', 'e1', 'e4', 'e3']);

    // Move to front / back
    model.reorderElementZ(slide.id, 'e2', 'front');
    expect(order()).toEqual(['e1', 'e4', 'e3', 'e2']);

    model.reorderElementZ(slide.id, 'e2', 'back');
    expect(order()).toEqual(['e2', 'e1', 'e4', 'e3']);

    // Boundary no-ops preserve cached slide reference
    const snap = model.listSlides();
    model.reorderElementZ(slide.id, 'e2', 'backward');
    model.reorderElementZ(slide.id, 'e3', 'forward');
    expect(model.listSlides()[0]).toBe(snap[0]);
  });

  it('scales cleanly across large decks with many added elements via O(N_added + N_slides) indexing', () => {
    const doc = new Y.Doc();
    const model = new SlidesYjsModel(doc);
    const slideIds: string[] = [];
    for (let i = 0; i < 60; i += 1) {
      const s = model.addSlide({ title: `Deck Slide ${i + 1}` });
      slideIds.push(s.id);
    }
    for (let i = 0; i < 60; i += 1) {
      for (let j = 0; j < 6; j += 1) {
        model.addElement(slideIds[i], {
          type: 'text',
          x: j * 80,
          y: 200,
          w: 70,
          h: 30,
          content: `S${i}-E${j}`,
        });
      }
    }

    const firstPass = model.listSlides();
    expect(firstPass).toHaveLength(60);
    expect(firstPass[0].elements.length).toBeGreaterThanOrEqual(8);

    const t0 = performance.now();
    for (let r = 0; r < 20; r += 1) {
      const next = model.listSlides();
      expect(next[0]).toBe(firstPass[0]);
      expect(next[59]).toBe(firstPass[59]);
    }
    const elapsedMs = performance.now() - t0;
    expect(elapsedMs).toBeLessThan(500);
  });
});

describe('Preset geometry & font-stack LRU caches', () => {
  it('memoizes evaluatePresetGeometry with 0.1px quantization, adjustValue key normalization, and speedup', () => {
    clearPresetGeometryCaches();

    // 0.1px quantization hits identical cached object reference
    const a = evaluatePresetGeometry('wedgeRoundRectCallout', 240.02, 140.04);
    const b = evaluatePresetGeometry('wedgeRoundRectCallout', 240.04, 140.01);
    expect(a).not.toBeNull();
    expect(b).toBe(a);

    // Distinct adjustValues do NOT collide; reordered keys DO share the same cache entry
    const arrowDefault = evaluatePresetGeometry('rightArrow', 200, 100);
    const arrowAdj1 = evaluatePresetGeometry('rightArrow', 200, 100, { adj1: 20000, adj2: 75000 });
    const arrowAdj2 = evaluatePresetGeometry('rightArrow', 200, 100, { adj2: 75000, adj1: 20000 });
    expect(arrowAdj1).not.toBe(arrowDefault);
    expect(arrowAdj1!.paths[0].d).not.toBe(arrowDefault!.paths[0].d);
    expect(arrowAdj2).toBe(arrowAdj1);

    // Cold vs warm speedup across all 187 ECMA-376 presets
    clearPresetGeometryCaches();
    const names = listPresetGeometryNames();
    const coldStart = performance.now();
    const coldPaths: string[] = [];
    for (const name of names) {
      const res = evaluatePresetGeometry(name, 260, 140);
      coldPaths.push(res?.paths[0]?.d ?? '');
    }
    const coldMs = performance.now() - coldStart;

    const warmStart = performance.now();
    for (let iter = 0; iter < 10; iter += 1) {
      for (let i = 0; i < names.length; i += 1) {
        const res = evaluatePresetGeometry(names[i], 260, 140);
        expect(res?.paths[0]?.d).toBe(coldPaths[i]);
      }
    }
    const warmPerPassMs = (performance.now() - warmStart) / 10;
    expect(warmPerPassMs).toBeLessThan(Math.max(coldMs, 5));

    // Bounded LRU eviction (>1024 entries) never throws and still evaluates accurately
    for (let i = 0; i < 1100; i += 1) {
      const res = evaluatePresetGeometry('hexagon', 100 + i * 0.5, 80);
      expect(res).not.toBeNull();
    }
    const reEval = evaluatePresetGeometry('hexagon', 100, 80);
    expect(reEval?.paths[0]?.d).toBeTruthy();
  });

  it('memoizes composeMetricSlideFontFamily in a bounded 512-entry LRU cache', () => {
    clearPresetGeometryCaches();
    const s1 = composeMetricSlideFontFamily('Calibri');
    const s2 = composeMetricSlideFontFamily('Calibri');
    expect(s1).toBe(s2);
    expect(s1).toContain('"Carlito"');

    // Fill past 512 capacity and ensure bounded eviction stays exact
    for (let i = 0; i < 560; i += 1) {
      const out = composeMetricSlideFontFamily(`CustomBrandFont_${i}`);
      expect(out).toContain(`"CustomBrandFont_${i}"`);
    }
    expect(composeMetricSlideFontFamily('Calibri')).toBe(s1);
    expect(composeMetricSlideFontFamily('')).toBeUndefined();
    expect(composeMetricSlideFontFamily(undefined)).toBeUndefined();
  });
});
