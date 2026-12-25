import {
  PDFArray,
  PDFDict,
  PDFHexString,
  PDFName,
  PDFPage,
} from 'pdf-lib';

export interface PdfNativeAnnotationBase {
  rect: { x: number; y: number; width: number; height: number };
  color: { r: number; g: number; b: number };
  opacity: number;
  id: string;
  author?: string;
  content?: string;
}

export interface PdfNativeHighlightAnnotation extends PdfNativeAnnotationBase {
  kind: 'highlight';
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
  | PdfNativeInkAnnotation
  | PdfNativeTextAnnotation
  | PdfNativeSquareAnnotation
  | PdfNativeStampAnnotation;

function clamp01(value: number): number {
  return Math.max(0, Math.min(1, Number.isFinite(value) ? value : 0));
}

function dateString(): string {
  const now = new Date();
  const pad = (value: number) => String(value).padStart(2, '0');
  return `D:${now.getUTCFullYear()}${pad(now.getUTCMonth() + 1)}${pad(now.getUTCDate())}${pad(now.getUTCHours())}${pad(now.getUTCMinutes())}${pad(now.getUTCSeconds())}Z`;
}

function makeColor(context: PDFPage['doc']['context'], color: PdfNativeAnnotationBase['color']): PDFArray {
  return context.obj([clamp01(color.r), clamp01(color.g), clamp01(color.b)]);
}

function makeRect(context: PDFPage['doc']['context'], rect: PdfNativeAnnotationBase['rect']): PDFArray {
  const x2 = rect.x + Math.max(0, rect.width);
  const y2 = rect.y + Math.max(0, rect.height);
  return context.obj([rect.x, rect.y, x2, y2]);
}

function appendToPageAnnots(page: PDFPage, annotation: PDFDict): void {
  const key = PDFName.of('Annots');
  const annots = page.node.lookupMaybe(key, PDFArray) ?? PDFArray.withContext(page.doc.context);
  annots.push(page.doc.context.register(annotation));
  page.node.set(key, annots);
}

/**
 * Adds a standards-based PDF annotation object without changing the page content stream.
 * This keeps annotations selectable/editable in desktop PDF viewers and preserves text layers.
 */
export function appendNativePdfAnnotation(page: PDFPage, spec: PdfNativeAnnotation): void {
  const context = page.doc.context;
  const dict = context.obj({
    Type: 'Annot',
    Subtype:
      spec.kind === 'highlight'
        ? 'Highlight'
        : spec.kind === 'ink'
          ? 'Ink'
          : spec.kind === 'square'
            ? 'Square'
            : spec.kind === 'stamp'
              ? 'Stamp'
              : 'Text',
    Rect: makeRect(context, spec.rect),
    NM: PDFHexString.fromText(spec.id),
    M: PDFHexString.fromText(dateString()),
    C: makeColor(context, spec.color),
    CA: clamp01(spec.opacity),
    F: 4,
    ...(spec.author ? { T: PDFHexString.fromText(spec.author) } : {}),
    ...(spec.content ? { Contents: PDFHexString.fromText(spec.content) } : {}),
  });

  if (spec.kind === 'highlight') {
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
