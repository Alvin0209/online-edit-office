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
  return {
    x: clamp(rect.x / pageWidthPx),
    y: clamp(rect.y / pageHeightPx),
    w: clamp(rect.w / pageWidthPx),
    h: clamp(rect.h / pageHeightPx),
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
 * Ramer-Douglas-Peucker polyline thinning for normalized [0..1] freehand ink paths.
 * Typically shrinks CRDT payload by 70%+ with negligible visual loss.
 */
export function simplifyInkPath(
  points: Array<[number, number]>,
  epsilon = 0.0015,
): Array<[number, number]> {
  if (points.length <= 2) return points;

  let maxDist = 0;
  let splitIdx = 0;
  const end = points.length - 1;

  for (let i = 1; i < end; i++) {
    const dist = perpendicularDistance(points[i], points[0], points[end]);
    if (dist > maxDist) {
      maxDist = dist;
      splitIdx = i;
    }
  }

  if (maxDist > epsilon) {
    const left = simplifyInkPath(points.slice(0, splitIdx + 1), epsilon);
    const right = simplifyInkPath(points.slice(splitIdx), epsilon);
    return [...left.slice(0, -1), ...right];
  }
  return [points[0], points[end]];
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
}
