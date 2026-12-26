import zlib from 'node:zlib';
import { describe, expect, it } from 'vitest';
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFNumber,
  PDFRawStream,
  PDFStream,
} from 'pdf-lib';
import {
  appendNativePdfAnnotation,
  computeInkBoundingRect,
  countNativePdfAnnotations,
  hexToRgb01,
  mergeMarkupRectsToQuadPoints,
} from '../pdf-annotations.js';
import { simplifyInkPath } from '../pdf-bridge.js';

function referenceRecursiveRdp(
  points: Array<[number, number]>,
  epsilon: number,
): Array<[number, number]> {
  if (points.length <= 2) return points;
  const [x1, y1] = points[0];
  const [x2, y2] = points[points.length - 1];
  const dx = x2 - x1;
  const dy = y2 - y1;
  const denom = Math.hypot(dx, dy);

  let maxDist = 0;
  let splitIdx = 0;
  for (let i = 1; i < points.length - 1; i++) {
    const [px, py] = points[i];
    const dist =
      denom === 0
        ? Math.hypot(px - x1, py - y1)
        : Math.abs(dy * px - dx * py + x2 * y1 - y2 * x1) / denom;
    if (dist > maxDist) {
      maxDist = dist;
      splitIdx = i;
    }
  }
  if (maxDist > epsilon) {
    const left = referenceRecursiveRdp(points.slice(0, splitIdx + 1), epsilon);
    const right = referenceRecursiveRdp(points.slice(splitIdx), epsilon);
    return [...left.slice(0, -1), ...right];
  }
  return [points[0], points[points.length - 1]];
}

function inflateAppearanceStream(annotDict: PDFDict): {
  stream: PDFRawStream;
  ops: string;
  extGState: PDFDict;
} {
  const ap = annotDict.lookup(PDFName.of('AP'), PDFDict);
  const lookedUp = ap.lookup(PDFName.of('N'), PDFStream);
  expect(lookedUp).toBeInstanceOf(PDFRawStream);
  const normal = lookedUp as PDFRawStream;
  expect(normal.dict.lookup(PDFName.of('Type'), PDFName).asString()).toBe('/XObject');
  expect(normal.dict.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/Form');
  expect(normal.dict.lookup(PDFName.of('FormType'), PDFNumber).asNumber()).toBe(1);

  const bbox = normal.dict.lookup(PDFName.of('BBox'), PDFArray);
  expect(bbox.size()).toBe(4);

  const resources = normal.dict.lookup(PDFName.of('Resources'), PDFDict);
  const extGStateMap = resources.lookup(PDFName.of('ExtGState'), PDFDict);
  const gs0 = extGStateMap.lookup(PDFName.of('GS0'), PDFDict);

  const rawBytes = normal.getContents();
  const filter = normal.dict.lookupMaybe(PDFName.of('Filter'), PDFName)?.asString();
  const decoded =
    filter === '/FlateDecode' ? zlib.inflateSync(rawBytes).toString('latin1') : Buffer.from(rawBytes).toString('latin1');

  return { stream: normal, ops: decoded, extGState: gs0 };
}

describe('PDF /AP Appearance Streams, Markup Types & Coordinate Safety', () => {
  it('embeds spec-compliant /AP Form XObject streams, /Border [0 0 0], and ExtGState blend modes', async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([612, 792]);

    // 1. Multi-line Highlight merged into ONE annotation
    const mergedHighlight = mergeMarkupRectsToQuadPoints([
      { x: 72, y: 700, width: 220, height: 14 },
      { x: 72, y: 682, width: 310, height: 14 },
      { x: 72, y: 664, width: 150, height: 14 },
    ]);
    expect(mergedHighlight).not.toBeNull();
    expect(mergedHighlight!.quadPoints).toHaveLength(24);
    expect(mergedHighlight!.rect).toEqual({ x: 72, y: 664, width: 310, height: 50 });

    appendNativePdfAnnotation(page, {
      kind: 'highlight',
      id: 'hl-merged',
      rect: mergedHighlight!.rect,
      quadPoints: mergedHighlight!.quadPoints,
      color: hexToRgb01('#FACC15'),
      opacity: 0.4,
      content: 'three-line selection',
    });

    // 2. Underline
    const mergedUnderline = mergeMarkupRectsToQuadPoints([
      { x: 72, y: 620, width: 180, height: 14 },
      { x: 72, y: 602, width: 140, height: 14 },
    ])!;
    appendNativePdfAnnotation(page, {
      kind: 'underline',
      id: 'ul-1',
      rect: mergedUnderline.rect,
      quadPoints: mergedUnderline.quadPoints,
      color: hexToRgb01('#2563EB'),
      opacity: 0.95,
    });

    // 3. StrikeOut
    const mergedStrike = mergeMarkupRectsToQuadPoints([
      { x: 72, y: 560, width: 200, height: 14 },
    ])!;
    appendNativePdfAnnotation(page, {
      kind: 'strikeout',
      id: 'so-1',
      rect: mergedStrike.rect,
      quadPoints: mergedStrike.quadPoints,
      color: hexToRgb01('#EF4444'),
      opacity: 0.95,
    });

    // 4. Smooth Bezier Ink
    const inkPaths: Array<Array<[number, number]>> = [
      [
        [100, 400],
        [130, 440],
        [170, 410],
        [210, 450],
      ],
    ];
    const inkRect = computeInkBoundingRect(inkPaths, 3)!;
    appendNativePdfAnnotation(page, {
      kind: 'ink',
      id: 'ink-smooth',
      rect: inkRect,
      paths: inkPaths,
      strokeWidth: 3,
      color: hexToRgb01('#16A34A'),
      opacity: 0.9,
    });

    // 5. Square
    appendNativePdfAnnotation(page, {
      kind: 'square',
      id: 'sq-1',
      rect: { x: 300, y: 400, width: 90, height: 45 },
      strokeWidth: 2,
      color: hexToRgb01('#2563EB'),
      opacity: 0.85,
    });

    expect(countNativePdfAnnotations(page)).toBe(5);

    // Round-trip serialize + reload with pdf-lib
    const savedBytes = await doc.save();
    const reopened = await PDFDocument.load(savedBytes);
    const reopenedPage = reopened.getPages()[0];
    const annots = reopenedPage.node.lookup(PDFName.of('Annots'), PDFArray);
    expect(annots.size()).toBe(5);

    // Check Highlight: merged 24 QuadPoints, /Border [0 0 0], /BM /Multiply, 3 filled quads
    const hlDict = annots.lookup(0, PDFDict);
    expect(hlDict.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/Highlight');
    expect(hlDict.lookup(PDFName.of('QuadPoints'), PDFArray).size()).toBe(24);
    const hlBorder = hlDict.lookup(PDFName.of('Border'), PDFArray);
    expect([
      hlBorder.lookup(0, PDFNumber).asNumber(),
      hlBorder.lookup(1, PDFNumber).asNumber(),
      hlBorder.lookup(2, PDFNumber).asNumber(),
    ]).toEqual([0, 0, 0]);

    const hlAp = inflateAppearanceStream(hlDict);
    expect(hlAp.extGState.lookup(PDFName.of('BM'), PDFName).asString()).toBe('/Multiply');
    expect(hlAp.extGState.lookup(PDFName.of('ca'), PDFNumber).asNumber()).toBeCloseTo(0.4, 4);
    expect(hlAp.ops.match(/ h f/g)?.length).toBe(3);

    // Check Underline: /Subtype /Underline, 16 QuadPoints, 2 stroked lines
    const ulDict = annots.lookup(1, PDFDict);
    expect(ulDict.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/Underline');
    expect(ulDict.lookup(PDFName.of('QuadPoints'), PDFArray).size()).toBe(16);
    const ulAp = inflateAppearanceStream(ulDict);
    expect(ulAp.ops.match(/ l S/g)?.length).toBe(2);

    // Check StrikeOut: /Subtype /StrikeOut, 8 QuadPoints, 1 stroked line
    const soDict = annots.lookup(2, PDFDict);
    expect(soDict.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/StrikeOut');
    expect(soDict.lookup(PDFName.of('QuadPoints'), PDFArray).size()).toBe(8);
    const soAp = inflateAppearanceStream(soDict);
    expect(soAp.ops.match(/ l S/g)?.length).toBe(1);

    // Check Ink: smooth cubic Bezier `c` segments + round caps/joins `1 J 1 j`
    const inkDict = annots.lookup(3, PDFDict);
    expect(inkDict.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/Ink');
    const inkAp = inflateAppearanceStream(inkDict);
    expect(inkAp.ops).toContain('1 J 1 j');
    expect(inkAp.ops).toContain(' c\n');

    // Check Square: `re S`
    const sqDict = annots.lookup(4, PDFDict);
    expect(sqDict.lookup(PDFName.of('Subtype'), PDFName).asString()).toBe('/Square');
    const sqAp = inflateAppearanceStream(sqDict);
    expect(sqAp.ops).toContain(' re S');
  });

  it('produces bit-for-bit identical output to recursive RDP and handles 20,000-point ink strokes without stack overflow', async () => {
    // 1. Exact equivalence across multiple curves & epsilons
    const curve: Array<[number, number]> = [];
    for (let i = 0; i <= 400; i++) {
      const t = i / 400;
      const x = t;
      const y = 0.5 + 0.28 * Math.sin(t * Math.PI * 5) + 0.04 * Math.cos(t * Math.PI * 19);
      curve.push([x, y]);
    }
    for (const eps of [0, 0.0005, 0.0015, 0.01, 0.05]) {
      const iterOut = simplifyInkPath(curve, eps);
      const recOut = referenceRecursiveRdp(curve, eps);
      expect(iterOut).toEqual(recOut);
    }

    // 2. 20,000-point worst-case monotone spiral + zig-zag stress test
    const hugePath: Array<[number, number]> = [];
    for (let i = 0; i < 20_000; i++) {
      const t = i / 19_999;
      const x = t * 500 + (i % 2 === 0 ? 0.0001 : 0);
      const y = 100 + Math.sin(i * 0.01) * 40 + (i % 7 === 0 ? 0.5 : 0);
      hugePath.push([x, y]);
    }

    const simplified = simplifyInkPath(hugePath, 0.5);
    expect(simplified.length).toBeGreaterThan(2);
    expect(simplified.length).toBeLessThan(hugePath.length);
    expect(simplified[0]).toEqual(hugePath[0]);
    expect(simplified[simplified.length - 1]).toEqual(hugePath[hugePath.length - 1]);

    // 3. Iterative computeInkBoundingRect on 20,000 points with strokeWidth padding (zero Math.min spread overflow!)
    const rect = computeInkBoundingRect([hugePath], 4);
    expect(rect).not.toBeNull();
    expect(rect!.x).toBeCloseTo(-4, 2);
    expect(rect!.width).toBeGreaterThan(500);
    expect(rect!.height).toBeGreaterThan(80);

    // Zero-thickness horizontal line still gets positive padded height
    const flatRect = computeInkBoundingRect([[[10, 50], [200, 50]]], 2.5)!;
    expect(flatRect.x).toBeCloseTo(7.5, 4);
    expect(flatRect.y).toBeCloseTo(47.5, 4);
    expect(flatRect.width).toBeCloseTo(195, 4);
    expect(flatRect.height).toBeCloseTo(5, 4);

    // Ensure full PDF export with 20k raw points succeeds without RangeError
    const doc = await PDFDocument.create();
    const page = doc.addPage([612, 792]);
    appendNativePdfAnnotation(page, {
      kind: 'ink',
      id: 'ink-20k',
      rect: rect!,
      paths: [hugePath],
      strokeWidth: 4,
      color: { r: 0.1, g: 0.2, b: 0.8 },
      opacity: 0.9,
    });
    const bytes = await doc.save();
    expect(bytes.byteLength).toBeGreaterThan(1000);
  });

  it('hardens hexToRgb01 against shorthand, alpha-hex, rgb(), whitespace, and malformed inputs', () => {
    expect(hexToRgb01('#FACC15')).toEqual({
      r: 0xfa / 255,
      g: 0xcc / 255,
      b: 0x15 / 255,
    });
    expect(hexToRgb01('  #0f8  ')).toEqual({
      r: 0,
      g: 1,
      b: 0x88 / 255,
    });
    expect(hexToRgb01('336699')).toEqual({
      r: 0x33 / 255,
      g: 0x66 / 255,
      b: 0x99 / 255,
    });
    expect(hexToRgb01('#FF8000CC')).toEqual({
      r: 1,
      g: 0x80 / 255,
      b: 0,
    });
    expect(hexToRgb01('#F08A')).toEqual({
      r: 1,
      g: 0,
      b: 0x88 / 255,
    });
    expect(hexToRgb01('rgb(255, 0, 127.5)')).toEqual({
      r: 1,
      g: 0,
      b: 0.5,
    });
    expect(hexToRgb01('rgba(51, 102, 153, 0.4)')).toEqual({
      r: 0.2,
      g: 0.4,
      b: 0.6,
    });

    const malformed: Array<string | null | undefined> = [
      '',
      '   ',
      '#',
      '#12',
      '#12345',
      '#GGGGGG',
      'not-a-color',
      null,
      undefined,
    ];
    for (const bad of malformed) {
      const rgb = hexToRgb01(bad);
      expect(Number.isFinite(rgb.r)).toBe(true);
      expect(Number.isFinite(rgb.g)).toBe(true);
      expect(Number.isFinite(rgb.b)).toBe(true);
      expect(rgb).toEqual({ r: 0, g: 0, b: 0 });
    }
  });
});
