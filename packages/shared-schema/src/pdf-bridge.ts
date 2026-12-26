import * as Y from 'yjs';
import {
  type NormalizedRect,
  type PdfAnnotationData,
  YDOC_ROOTS,
} from './types.js';

/**
 * Converts viewport pixel coordinates to DPI-independent [0, 1] normalized coordinates.
 */
export function viewportRectToNormalized(
  rect: { x: number; y: number; w: number; h: number },
  pageWidthPx: number,
  pageHeightPx: number,
): NormalizedRect {
  const clamp = (n: number) => Math.max(0, Math.min(1, Number(n.toFixed(6))));
  if (!Number.isFinite(pageWidthPx) || pageWidthPx <= 0 || !Number.isFinite(pageHeightPx) || pageHeightPx <= 0) {
    return { x: 0, y: 0, w: 0, h: 0 };
  }
  return {
    x: clamp(rect.x / pageWidthPx),
    y: clamp(rect.y / pageHeightPx),
    w: clamp(rect.w / pageWidthPx),
    h: clamp(rect.h / pageHeightPx),
  };
}

/**
 * Normalizes any rotation angle to {0, 90, 180, 270}.
 */
export function normalizePdfRotation(deg: number): 0 | 90 | 180 | 270 {
  const mod = ((Math.round(deg / 90) * 90) % 360 + 360) % 360;
  return mod as 0 | 90 | 180 | 270;
}

/**
 * Maps a normalized top-left [0, 1] point from a rotated viewport (`deltaDeg` clockwise)
 * back into canonical unrotated (0°) normalized coordinates for rotation-invariant storage.
 */
export function rotatedPointToCanonical(
  pt: [number, number],
  deltaDeg: number,
): [number, number] {
  const rot = normalizePdfRotation(deltaDeg);
  const [vx, vy] = pt;
  if (rot === 90) return [vy, 1 - vx];
  if (rot === 180) return [1 - vx, 1 - vy];
  if (rot === 270) return [1 - vy, vx];
  return [vx, vy];
}

/**
 * Maps a canonical unrotated (0°) normalized point into a rotated viewport (`deltaDeg` clockwise).
 */
export function canonicalPointToRotated(
  pt: [number, number],
  deltaDeg: number,
): [number, number] {
  const rot = normalizePdfRotation(deltaDeg);
  const [cx, cy] = pt;
  if (rot === 90) return [1 - cy, cx];
  if (rot === 180) return [1 - cx, 1 - cy];
  if (rot === 270) return [cy, 1 - cx];
  return [cx, cy];
}

/**
 * Maps a normalized rect from a rotated viewport (`deltaDeg` clockwise) back to canonical 0° space.
 */
export function rotatedRectToCanonical(rect: NormalizedRect, deltaDeg: number): NormalizedRect {
  const rot = normalizePdfRotation(deltaDeg);
  if (rot === 0) return rect;
  const p1 = rotatedPointToCanonical([rect.x, rect.y], rot);
  const p2 = rotatedPointToCanonical([rect.x + rect.w, rect.y + rect.h], rot);
  const x = Math.min(p1[0], p2[0]);
  const y = Math.min(p1[1], p2[1]);
  return {
    x: Number(x.toFixed(6)),
    y: Number(y.toFixed(6)),
    w: Number(Math.abs(p2[0] - p1[0]).toFixed(6)),
    h: Number(Math.abs(p2[1] - p1[1]).toFixed(6)),
  };
}

/**
 * Maps a canonical 0° normalized rect into a rotated viewport (`deltaDeg` clockwise).
 */
export function canonicalRectToRotated(rect: NormalizedRect, deltaDeg: number): NormalizedRect {
  const rot = normalizePdfRotation(deltaDeg);
  if (rot === 0) return rect;
  const p1 = canonicalPointToRotated([rect.x, rect.y], rot);
  const p2 = canonicalPointToRotated([rect.x + rect.w, rect.y + rect.h], rot);
  const x = Math.min(p1[0], p2[0]);
  const y = Math.min(p1[1], p2[1]);
  return {
    x: Number(x.toFixed(6)),
    y: Number(y.toFixed(6)),
    w: Number(Math.abs(p2[0] - p1[0]).toFixed(6)),
    h: Number(Math.abs(p2[1] - p1[1]).toFixed(6)),
  };
}

/**
 * Converts normalized top-left [0, 1] rects into bottom-left PDF Point coordinates for pdf-lib export.
 */
export function normalizedRectToPdfPoints(
  rect: NormalizedRect,
  pdfPageWidthPt: number,
  pdfPageHeightPt: number,
): { x: number; y: number; width: number; height: number } {
  const width = rect.w * pdfPageWidthPt;
  const height = rect.h * pdfPageHeightPt;
  const x = rect.x * pdfPageWidthPt;
  const y = pdfPageHeightPt - (rect.y + rect.h) * pdfPageHeightPt;
  return { x, y, width, height };
}

/**
 * Converts a canonical normalized rect (relative to a page's natural intrinsic upright view)
 * into unrotated PDF page coordinates honoring CropBox offsets and intrinsic `/Rotate`.
 */
export function normalizedRectToPdfPointsWithBox(
  rect: NormalizedRect,
  cropBox: { x: number; y: number; width: number; height: number },
  intrinsicRotationDeg: number,
): { x: number; y: number; width: number; height: number } {
  // Convert upright intrinsic-view rect back into raw unrotated CropBox top-left space
  const rawRect = rotatedRectToCanonical(rect, intrinsicRotationDeg);
  const base = normalizedRectToPdfPoints(rawRect, cropBox.width, cropBox.height);
  return {
    x: cropBox.x + base.x,
    y: cropBox.y + base.y,
    width: base.width,
    height: base.height,
  };
}

/**
 * Converts a canonical normalized point (relative to a page's natural intrinsic upright view)
 * into raw PDF point coordinates honoring CropBox offsets and intrinsic `/Rotate`.
 */
export function normalizedPointToPdfPointWithBox(
  pt: [number, number],
  cropBox: { x: number; y: number; width: number; height: number },
  intrinsicRotationDeg: number,
): [number, number] {
  const [rx, ry] = rotatedPointToCanonical(pt, intrinsicRotationDeg);
  return [cropBox.x + rx * cropBox.width, cropBox.y + (1 - ry) * cropBox.height];
}

function perpendicularDistance(
  point: [number, number],
  lineStart: [number, number],
  lineEnd: [number, number],
): number {
  const [px, py] = point;
  const [x1, y1] = lineStart;
  const [x2, y2] = lineEnd;
  const dx = x2 - x1;
  const dy = y2 - y1;
  if (dx === 0 && dy === 0) {
    return Math.hypot(px - x1, py - y1);
  }
  const num = Math.abs(dy * px - dx * py + x2 * y1 - y2 * x1);
  return num / Math.hypot(dx, dy);
}

/**
 * Iterative stack-based Ramer-Douglas-Peucker polyline thinning for normalized [0..1] freehand ink paths.
 * Produces identical output to recursive RDP with zero recursive slice() allocations and zero stack overflow risk.
 */
export function simplifyInkPath(
  points: Array<[number, number]>,
  epsilon = 0.0015,
): Array<[number, number]> {
  const n = points.length;
  if (n <= 2) return points;

  const eps = Number.isFinite(epsilon) && epsilon >= 0 ? epsilon : 0;
  const keep = new Uint8Array(n);
  keep[0] = 1;
  keep[n - 1] = 1;

  // Flat stack of [startIdx, endIdx] index pairs
  const stack: number[] = [0, n - 1];

  while (stack.length > 0) {
    const end = stack.pop()!;
    const start = stack.pop()!;
    if (end - start <= 1) continue;

    let maxDist = 0;
    let splitIdx = start;
    const pStart = points[start];
    const pEnd = points[end];

    for (let i = start + 1; i < end; i++) {
      const dist = perpendicularDistance(points[i], pStart, pEnd);
      if (dist > maxDist) {
        maxDist = dist;
        splitIdx = i;
      }
    }

    if (maxDist > eps && splitIdx > start && splitIdx < end) {
      keep[splitIdx] = 1;
      stack.push(splitIdx, end);
      stack.push(start, splitIdx);
    }
  }

  const result: Array<[number, number]> = [];
  for (let i = 0; i < n; i++) {
    if (keep[i]) result.push(points[i]);
  }
  return result;
}

/**
 * Collaborative PDF annotation overlay model bound to Y.Doc ("pdfLayers").
 */
export class PdfYjsModel {
  constructor(private readonly doc: Y.Doc) {}

  private getAnnotationsMap(): Y.Map<PdfAnnotationData> {
    const layers = this.doc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
    let annotations = layers.get('annotations') as Y.Map<PdfAnnotationData> | undefined;
    if (!annotations) {
      annotations = new Y.Map<PdfAnnotationData>();
      layers.set('annotations', annotations);
    }
    return annotations;
  }

  private getPageRotationsMap(): Y.Map<number> {
    const layers = this.doc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
    let rotations = layers.get('pageRotations') as Y.Map<number> | undefined;
    if (!rotations) {
      rotations = new Y.Map<number>();
      layers.set('pageRotations', rotations);
    }
    return rotations;
  }

  upsertAnnotation(annotation: PdfAnnotationData, origin = 'local-pdf'): void {
    const normalized: PdfAnnotationData = {
      ...annotation,
      inkPaths: annotation.inkPaths?.map((path) => simplifyInkPath(path)),
    };
    this.doc.transact(() => {
      this.getAnnotationsMap().set(normalized.id, normalized);
    }, origin);
  }

  deleteAnnotation(annotationId: string, origin = 'local-pdf'): void {
    this.doc.transact(() => {
      this.getAnnotationsMap().delete(annotationId);
    }, origin);
  }

  listAnnotations(pageNumber?: number): PdfAnnotationData[] {
    const layers = this.doc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
    const annotations = layers.get('annotations') as Y.Map<PdfAnnotationData> | undefined;
    if (!annotations) return [];
    const list: PdfAnnotationData[] = [];
    annotations.forEach((ann: PdfAnnotationData) => {
      if (pageNumber === undefined || ann.pageNumber === pageNumber) {
        list.push(ann);
      }
    });
    return list.sort((a, b) => a.createdAt - b.createdAt);
  }

  /**
   * Stores user-added rotation delta (0/90/180/270) for all pages (`'global'`) or a specific page.
   */
  setRotation(deltaDeg: number, pageKey = 'global', origin = 'local-pdf'): void {
    const norm = normalizePdfRotation(deltaDeg);
    this.doc.transact(() => {
      const map = this.getPageRotationsMap();
      if (norm === 0) map.delete(pageKey);
      else map.set(pageKey, norm);
    }, origin);
  }

  getRotation(pageKey = 'global'): 0 | 90 | 180 | 270 {
    const layers = this.doc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
    const rotations = layers.get('pageRotations') as Y.Map<number> | undefined;
    if (!(rotations instanceof Y.Map)) return 0;
    const raw = rotations.get(pageKey);
    return typeof raw === 'number' ? normalizePdfRotation(raw) : 0;
  }
}
