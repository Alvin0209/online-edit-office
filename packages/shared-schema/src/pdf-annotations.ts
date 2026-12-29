import {
  PDFArray,
  PDFDict,
  PDFHexString,
  PDFName,
  PDFPage,
  PDFRef,
} from 'pdf-lib';

export interface PdfPointRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PdfRgb01 {
  r: number;
  g: number;
  b: number;
}

export interface PdfNativeAnnotationBase {
  rect: PdfPointRect;
  color: PdfRgb01;
  opacity: number;
  id: string;
  author?: string;
  content?: string;
}

export interface PdfNativeHighlightAnnotation extends PdfNativeAnnotationBase {
  kind: 'highlight';
  quadPoints: number[];
}

export interface PdfNativeUnderlineAnnotation extends PdfNativeAnnotationBase {
  kind: 'underline';
  quadPoints: number[];
}

export interface PdfNativeStrikeoutAnnotation extends PdfNativeAnnotationBase {
  kind: 'strikeout';
  quadPoints: number[];
}

export interface PdfNativeInkAnnotation extends PdfNativeAnnotationBase {
  kind: 'ink';
  paths: Array<Array<[number, number]>>;
  strokeWidth: number;
}

export interface PdfNativeTextAnnotation extends PdfNativeAnnotationBase {
  kind: 'text';
}

export interface PdfNativeSquareAnnotation extends PdfNativeAnnotationBase {
  kind: 'square';
  strokeWidth: number;
}

export interface PdfNativeStampAnnotation extends PdfNativeAnnotationBase {
  kind: 'stamp';
  name?: string;
}

export type PdfNativeAnnotation =
  | PdfNativeHighlightAnnotation
  | PdfNativeUnderlineAnnotation
  | PdfNativeStrikeoutAnnotation
  | PdfNativeInkAnnotation
  | PdfNativeTextAnnotation
  | PdfNativeSquareAnnotation
  | PdfNativeStampAnnotation;

function clamp01(value: number): number {
  return Math.max(0, Math.min(1, Number.isFinite(value) ? value : 0));
}

function fmtNum(value: number): string {
  const safe = Number.isFinite(value) ? value : 0;
  const rounded = Math.round(safe * 10000) / 10000;
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

/**
 * Safely parses `#RGB`, `#RGBA`, `#RRGGBB`, `#RRGGBBAA`, or `rgb()/rgba()` strings
 * into finite `[0, 1]` RGB channels, never returning `NaN`.
 */
export function hexToRgb01(input: string | null | undefined): PdfRgb01 {
  if (typeof input !== 'string') return { r: 0, g: 0, b: 0 };
  const trimmed = input.trim();
  if (!trimmed) return { r: 0, g: 0, b: 0 };

  const rgbMatch = trimmed.match(
    /^rgba?\(\s*([0-9.]+)\s*,\s*([0-9.]+)\s*,\s*([0-9.]+)(?:\s*,\s*[0-9.]+)?\s*\)$/i,
  );
  if (rgbMatch) {
    return {
      r: clamp01(Number(rgbMatch[1]) / 255),
      g: clamp01(Number(rgbMatch[2]) / 255),
      b: clamp01(Number(rgbMatch[3]) / 255),
    };
  }

  let clean = trimmed.startsWith('#') ? trimmed.slice(1) : trimmed;
  if (clean.length === 3 || clean.length === 4) {
    clean = clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2];
  } else if (clean.length === 8) {
    clean = clean.slice(0, 6);
  }
  if (clean.length !== 6 || !/^[0-9a-fA-F]{6}$/.test(clean)) {
    return { r: 0, g: 0, b: 0 };
  }
  const n = Number.parseInt(clean, 16);
  return {
    r: clamp01(((n >> 16) & 255) / 255),
    g: clamp01(((n >> 8) & 255) / 255),
    b: clamp01((n & 255) / 255),
  };
}

/**
 * Computes an iterative bounding rectangle for Ink paths with stroke-width padding.
 * Safe for arbitrarily large point counts (no spread argument stack overflow).
 */
export function computeInkBoundingRect(
  paths: Array<Array<[number, number]>>,
  strokeWidth = 2,
): PdfPointRect | null {
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  let count = 0;

  for (let p = 0; p < paths.length; p++) {
    const path = paths[p];
    for (let i = 0; i < path.length; i++) {
      const x = path[i][0];
      const y = path[i][1];
      if (!Number.isFinite(x) || !Number.isFinite(y)) continue;
      if (x < minX) minX = x;
      if (x > maxX) maxX = x;
      if (y < minY) minY = y;
      if (y > maxY) maxY = y;
      count++;
    }
  }

  if (count === 0) return null;
  const pad = Math.max(1, Number.isFinite(strokeWidth) ? Math.abs(strokeWidth) : 2);
  return {
    x: minX - pad,
    y: minY - pad,
    width: Math.max(0, maxX - minX) + pad * 2,
    height: Math.max(0, maxY - minY) + pad * 2,
  };
}

/**
 * Merges multiple line rects of a single Highlight / Underline / StrikeOut markup
 * into one combined `/Rect` and a flat `8 * N` `/QuadPoints` array.
 * Honors intrinsic page `/Rotate` (0 / 90 / 180 / 270) so Underline/StrikeOut
 * render along the rotated text baseline instead of perpendicular across letters.
 */
export function mergeMarkupRectsToQuadPoints(
  rects: PdfPointRect[],
  intrinsicRot = 0,
): { rect: PdfPointRect; quadPoints: number[] } | null {
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  const quadPoints: number[] = [];
  const rot = ((Math.round(intrinsicRot / 90) * 90) % 360 + 360) % 360;

  for (let i = 0; i < rects.length; i++) {
    const r = rects[i];
    if (
      !Number.isFinite(r.x) ||
      !Number.isFinite(r.y) ||
      !Number.isFinite(r.width) ||
      !Number.isFinite(r.height)
    ) {
      continue;
    }
    const w = Math.max(0, r.width);
    const h = Math.max(0, r.height);
    const x1 = r.x;
    const y1 = r.y;
    const x2 = r.x + w;
    const y2 = r.y + h;

    if (x1 < minX) minX = x1;
    if (y1 < minY) minY = y1;
    if (x2 > maxX) maxX = x2;
    if (y2 > maxY) maxY = y2;

    // PDF spec QuadPoints order: visual TopLeft, TopRight, BottomLeft, BottomRight
    if (rot === 90) {
      quadPoints.push(x1, y1, x1, y2, x2, y1, x2, y2);
    } else if (rot === 180) {
      quadPoints.push(x2, y1, x1, y1, x2, y2, x1, y2);
    } else if (rot === 270) {
      quadPoints.push(x2, y2, x2, y1, x1, y2, x1, y1);
    } else {
      quadPoints.push(x1, y2, x2, y2, x1, y1, x2, y1);
    }
  }

  if (quadPoints.length === 0) return null;
  return {
    rect: {
      x: minX,
      y: minY,
      width: Math.max(0, maxX - minX),
      height: Math.max(0, maxY - minY),
    },
    quadPoints,
  };
}

function dateString(): string {
  const now = new Date();
  const pad = (value: number) => String(value).padStart(2, '0');
  return `D:${now.getUTCFullYear()}${pad(now.getUTCMonth() + 1)}${pad(now.getUTCDate())}${pad(now.getUTCHours())}${pad(now.getUTCMinutes())}${pad(now.getUTCSeconds())}Z`;
}

function makeColor(context: PDFPage['doc']['context'], color: PdfRgb01): PDFArray {
  return context.obj([clamp01(color.r), clamp01(color.g), clamp01(color.b)]);
}

function makeRect(context: PDFPage['doc']['context'], rect: PdfPointRect): PDFArray {
  const x1 = Number.isFinite(rect.x) ? rect.x : 0;
  const y1 = Number.isFinite(rect.y) ? rect.y : 0;
  const x2 = x1 + Math.max(0, Number.isFinite(rect.width) ? rect.width : 0);
  const y2 = y1 + Math.max(0, Number.isFinite(rect.height) ? rect.height : 0);
  return context.obj([x1, y1, x2, y2]);
}

function buildInkPathOperators(
  paths: Array<Array<[number, number]>>,
  rx: number,
  ry: number,
): string[] {
  const ops: string[] = [];
  for (let p = 0; p < paths.length; p++) {
    const raw = paths[p];
    const pts: Array<[number, number]> = [];
    for (let i = 0; i < raw.length; i++) {
      const x = raw[i][0];
      const y = raw[i][1];
      if (Number.isFinite(x) && Number.isFinite(y)) {
        pts.push([x - rx, y - ry]);
      }
    }
    if (pts.length === 0) continue;
    if (pts.length === 1) {
      const [x0, y0] = pts[0];
      ops.push(`${fmtNum(x0)} ${fmtNum(y0)} m ${fmtNum(x0)} ${fmtNum(y0)} l S`);
      continue;
    }
    if (pts.length === 2) {
      const [x0, y0] = pts[0];
      const [x1, y1] = pts[1];
      ops.push(`${fmtNum(x0)} ${fmtNum(y0)} m ${fmtNum(x1)} ${fmtNum(y1)} l S`);
      continue;
    }

    // Smooth quadratic-midpoint spline converted identically to PDF cubic Bezier (`c`)
    const segs: string[] = [`${fmtNum(pts[0][0])} ${fmtNum(pts[0][1])} m`];
    let prevX = pts[0][0];
    let prevY = pts[0][1];

    for (let i = 1; i < pts.length - 1; i++) {
      const cx = pts[i][0];
      const cy = pts[i][1];
      const midX = (cx + pts[i + 1][0]) / 2;
      const midY = (cy + pts[i + 1][1]) / 2;
      const c1x = prevX + (2 / 3) * (cx - prevX);
      const c1y = prevY + (2 / 3) * (cy - prevY);
      const c2x = midX + (2 / 3) * (cx - midX);
      const c2y = midY + (2 / 3) * (cy - midY);
      segs.push(
        `${fmtNum(c1x)} ${fmtNum(c1y)} ${fmtNum(c2x)} ${fmtNum(c2y)} ${fmtNum(midX)} ${fmtNum(midY)} c`,
      );
      prevX = midX;
      prevY = midY;
    }

    const last = pts[pts.length - 1];
    segs.push(`${fmtNum(last[0])} ${fmtNum(last[1])} l S`);
    ops.push(segs.join('\n'));
  }
  return ops;
}

function buildMarkupLineOperators(
  quadPoints: number[],
  rx: number,
  ry: number,
  w: number,
  h: number,
  tFromBottom: number,
): string[] {
  const ops: string[] = [];
  for (let i = 0; i + 7 < quadPoints.length; i += 8) {
    const tlx = quadPoints[i] - rx;
    const tly = quadPoints[i + 1] - ry;
    const trx = quadPoints[i + 2] - rx;
    const try_ = quadPoints[i + 3] - ry;
    const blx = quadPoints[i + 4] - rx;
    const bly = quadPoints[i + 5] - ry;
    const brx = quadPoints[i + 6] - rx;
    const bry = quadPoints[i + 7] - ry;

    const qh = Math.hypot(tlx - blx, tly - bly);
    const lw = Math.max(0.75, Math.min(2.5, qh * 0.1));
    const p1x = blx + (tlx - blx) * tFromBottom;
    const p1y = bly + (tly - bly) * tFromBottom;
    const p2x = brx + (trx - brx) * tFromBottom;
    const p2y = bry + (try_ - bry) * tFromBottom;
    ops.push(`${fmtNum(lw)} w ${fmtNum(p1x)} ${fmtNum(p1y)} m ${fmtNum(p2x)} ${fmtNum(p2y)} l S`);
  }
  if (ops.length === 0) {
    const y = h * tFromBottom;
    const lw = Math.max(0.75, Math.min(2.5, h * 0.1));
    ops.push(`${fmtNum(lw)} w 0 ${fmtNum(y)} m ${fmtNum(w)} ${fmtNum(y)} l S`);
  }
  return ops;
}

/**
 * Generates an ISO 32000-1 Form XObject normal appearance stream (`/AP << /N ... >>`)
 * so Acrobat, macOS Preview, Chrome PDFium, Foxit, and PDF.js render annotations identically.
 */
function buildAnnotationAppearanceRef(page: PDFPage, spec: PdfNativeAnnotation): PDFRef {
  const context = page.doc.context;
  const rx = Number.isFinite(spec.rect.x) ? spec.rect.x : 0;
  const ry = Number.isFinite(spec.rect.y) ? spec.rect.y : 0;
  const w = Math.max(0.5, Number.isFinite(spec.rect.width) ? spec.rect.width : 0);
  const h = Math.max(0.5, Number.isFinite(spec.rect.height) ? spec.rect.height : 0);

  const r = fmtNum(clamp01(spec.color.r));
  const g = fmtNum(clamp01(spec.color.g));
  const b = fmtNum(clamp01(spec.color.b));
  const alpha = clamp01(spec.opacity);
  const blendMode = spec.kind === 'highlight' ? 'Multiply' : 'Normal';

  const lines: string[] = ['q', '/GS0 gs'];

  if (spec.kind === 'highlight') {
    lines.push(`${r} ${g} ${b} rg`);
    let emitted = 0;
    for (let i = 0; i + 7 < spec.quadPoints.length; i += 8) {
      const tlx = fmtNum(spec.quadPoints[i] - rx);
      const tly = fmtNum(spec.quadPoints[i + 1] - ry);
      const trx = fmtNum(spec.quadPoints[i + 2] - rx);
      const try_ = fmtNum(spec.quadPoints[i + 3] - ry);
      const blx = fmtNum(spec.quadPoints[i + 4] - rx);
      const bly = fmtNum(spec.quadPoints[i + 5] - ry);
      const brx = fmtNum(spec.quadPoints[i + 6] - rx);
      const bry = fmtNum(spec.quadPoints[i + 7] - ry);
      lines.push(`${tlx} ${tly} m ${trx} ${try_} l ${brx} ${bry} l ${blx} ${bly} l h f`);
      emitted++;
    }
    if (emitted === 0) {
      lines.push(`0 0 ${fmtNum(w)} ${fmtNum(h)} re f`);
    }
  } else if (spec.kind === 'underline') {
    lines.push('1 J', `${r} ${g} ${b} RG`);
    lines.push(...buildMarkupLineOperators(spec.quadPoints, rx, ry, w, h, 0.08));
  } else if (spec.kind === 'strikeout') {
    lines.push('1 J', `${r} ${g} ${b} RG`);
    lines.push(...buildMarkupLineOperators(spec.quadPoints, rx, ry, w, h, 0.46));
  } else if (spec.kind === 'ink') {
    const lw = Math.max(0.5, Number.isFinite(spec.strokeWidth) ? spec.strokeWidth : 2);
    lines.push('1 J 1 j', `${fmtNum(lw)} w`, `${r} ${g} ${b} RG`);
    lines.push(...buildInkPathOperators(spec.paths, rx, ry));
  } else if (spec.kind === 'square') {
    const lw = Math.max(0.5, Number.isFinite(spec.strokeWidth) ? spec.strokeWidth : 1.5);
    const inset = Math.min(lw / 2, Math.min(w, h) / 4);
    const rw = Math.max(0.1, w - inset * 2);
    const rh = Math.max(0.1, h - inset * 2);
    lines.push('0 j', `${fmtNum(lw)} w`, `${r} ${g} ${b} RG`);
    lines.push(`${fmtNum(inset)} ${fmtNum(inset)} ${fmtNum(rw)} ${fmtNum(rh)} re S`);
  } else if (spec.kind === 'stamp') {
    const lw = Math.max(1.2, Math.min(2.5, Math.min(w, h) * 0.08));
    const inset = lw / 2;
    const innerInset = Math.min(inset + lw * 1.4, Math.min(w, h) * 0.25);
    lines.push(`${r} ${g} ${b} RG`, `${fmtNum(lw)} w`);
    lines.push(
      `${fmtNum(inset)} ${fmtNum(inset)} ${fmtNum(Math.max(0.1, w - inset * 2))} ${fmtNum(Math.max(0.1, h - inset * 2))} re S`,
    );
    lines.push(`${fmtNum(Math.max(0.5, lw * 0.5))} w`);
    lines.push(
      `${fmtNum(innerInset)} ${fmtNum(innerInset)} ${fmtNum(Math.max(0.1, w - innerInset * 2))} ${fmtNum(Math.max(0.1, h - innerInset * 2))} re S`,
    );
  } else {
    // Sticky note ('text') vector speech/note icon
    const pad = Math.max(0.8, Math.min(w, h) * 0.08);
    const bw = Math.max(1, w - pad * 2);
    const bh = Math.max(1, h - pad * 2);
    lines.push(
      `${r} ${g} ${b} rg`,
      '0.2 0.2 0.2 RG',
      `${fmtNum(Math.max(0.6, Math.min(1.5, Math.min(w, h) * 0.05)))} w`,
      `${fmtNum(pad)} ${fmtNum(pad)} ${fmtNum(bw)} ${fmtNum(bh)} re B`,
      `${fmtNum(pad + bw * 0.18)} ${fmtNum(pad + bh * 0.65)} m ${fmtNum(pad + bw * 0.82)} ${fmtNum(pad + bh * 0.65)} l S`,
      `${fmtNum(pad + bw * 0.18)} ${fmtNum(pad + bh * 0.38)} m ${fmtNum(pad + bw * 0.65)} ${fmtNum(pad + bh * 0.38)} l S`,
    );
  }

  lines.push('Q');
  const streamContent = lines.join('\n');

  const formXObject = context.flateStream(streamContent, {
    Type: 'XObject',
    Subtype: 'Form',
    FormType: 1,
    BBox: [0, 0, w, h],
    Matrix: [1, 0, 0, 1, 0, 0],
    Resources: {
      ExtGState: {
        GS0: {
          Type: 'ExtGState',
          ca: alpha,
          CA: alpha,
          BM: blendMode,
          AIS: false,
        },
      },
    },
  });

  return context.register(formXObject);
}

function appendToPageAnnots(page: PDFPage, annotation: PDFDict): void {
  const key = PDFName.of('Annots');
  const annots = page.node.lookupMaybe(key, PDFArray) ?? PDFArray.withContext(page.doc.context);
  annots.push(page.doc.context.register(annotation));
  page.node.set(key, annots);
}

function mapSubtype(kind: PdfNativeAnnotation['kind']): string {
  switch (kind) {
    case 'highlight':
      return 'Highlight';
    case 'underline':
      return 'Underline';
    case 'strikeout':
      return 'StrikeOut';
    case 'ink':
      return 'Ink';
    case 'square':
      return 'Square';
    case 'stamp':
      return 'Stamp';
    case 'text':
      return 'Text';
  }
}

/**
 * Adds a standards-based PDF annotation object with an embedded Form XObject `/AP` appearance
 * stream without mutating the page content stream.
 * Keeps annotations selectable/editable in desktop PDF viewers while ensuring consistent rendering.
 */
export function appendNativePdfAnnotation(page: PDFPage, spec: PdfNativeAnnotation): void {
  const context = page.doc.context;
  const apRef = buildAnnotationAppearanceRef(page, spec);

  const dict = context.obj({
    Type: 'Annot',
    Subtype: mapSubtype(spec.kind),
    Rect: makeRect(context, spec.rect),
    Border: [0, 0, 0],
    NM: PDFHexString.fromText(spec.id),
    M: PDFHexString.fromText(dateString()),
    C: makeColor(context, spec.color),
    CA: clamp01(spec.opacity),
    F: 4,
    P: page.ref,
    AP: { N: apRef },
    ...(spec.author ? { T: PDFHexString.fromText(spec.author) } : {}),
    ...(spec.content ? { Contents: PDFHexString.fromText(spec.content) } : {}),
  });

  if (spec.kind === 'highlight' || spec.kind === 'underline' || spec.kind === 'strikeout') {
    dict.set(PDFName.of('QuadPoints'), context.obj(spec.quadPoints));
  } else if (spec.kind === 'ink') {
    dict.set(
      PDFName.of('InkList'),
      context.obj(
        spec.paths.map((path) => path.flatMap(([x, y]) => [x, y])),
      ),
    );
    dict.set(PDFName.of('BS'), context.obj({ W: Math.max(0.1, spec.strokeWidth) }));
  } else if (spec.kind === 'text') {
    dict.set(PDFName.of('Name'), PDFName.of('Comment'));
    dict.set(PDFName.of('Open'), context.obj(false));
  } else if (spec.kind === 'square') {
    dict.set(PDFName.of('BS'), context.obj({ W: Math.max(0.1, spec.strokeWidth) }));
  } else {
    dict.set(PDFName.of('Name'), PDFName.of(spec.name || 'Approved'));
  }

  appendToPageAnnots(page, dict);
}

export function countNativePdfAnnotations(page: PDFPage): number {
  const annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray);
  return annots?.size() ?? 0;
}
