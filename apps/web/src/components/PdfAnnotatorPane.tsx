import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  type DocRole,
  type PdfAnnotationData,
  type PdfAnnotationType,
  PdfYjsModel,
  YDOC_ROOTS,
  canonicalPointToRotated,
  canonicalRectToRotated,
  normalizePdfRotation,
  normalizedPointToPdfPointWithBox,
  normalizedRectToPdfPointsWithBox,
  rotatedPointToCanonical,
  rotatedRectToCanonical,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlertTriangle,
  BookOpen,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Contrast,
  Download,
  Eraser,
  FileDown,
  FileStack,
  GripVertical,
  Highlighter,
  Lock,
  Maximize2,
  MessageSquare,
  Minimize2,
  MousePointer,
  PanelLeft,
  PenTool,
  Pencil,
  Printer,
  Redo2,
  RotateCcw,
  RotateCw,
  Scan,
  Search,
  Sparkles,
  StickyNote,
  Strikethrough,
  Trash2,
  Underline,
  Undo2,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { api } from '../api';
import { pdfSelectionAnchor, type PdfSelectionAnchor } from '../aiSelection';
import type { PrintDocumentSource } from '../print/printEngine';
import { IS_DEMO_MODE, loadDemoAssetBytes } from '../demo/localDemoBackend';
import { fileToBase64, validateUploadFile } from '../fileUploadUtils';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

// ============================================================================
// Constants & Types
// ============================================================================

interface PdfAnnotatorPaneProps {
  ydoc: Y.Doc;
  docId: string;
  docTitle: string;
  baseAssetId: string | null;
  /** Direct streaming PDF URL override used by standalone /preview?url=... mode */
  pdfUrlOverride?: string | null;
  role: DocRole;
  canAnnotate: boolean;
  canReplaceBase: boolean;
  /** Controls whether Export/Download buttons are rendered (default: true) */
  allowDownload?: boolean;
  /** Controls whether Print button and Ctrl+P printing are allowed (default: true) */
  allowPrint?: boolean;
  userId: string;
  userName: string;
  userColor: string;
  onPdfReplaced: () => void;
  onRegisterPrintProvider?: (fn: (() => PrintDocumentSource | null) | null) => void;
  onOpenPrintPreview?: (source: PrintDocumentSource) => void;
  onOpenAiSelection?: (text: string, anchor: PdfSelectionAnchor) => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
  /** Keep-alive stage visibility flag: when false, global window shortcuts stay inactive. */
  isActiveView?: boolean;
}

type ToolMode = 'select' | 'highlight' | 'ink' | 'note' | 'erase';
type FitMode = 'custom' | 'width' | 'page';
type SidebarTab = 'thumbs' | 'outline' | 'annotations';

interface PdfOutlineItem {
  title: string;
  pageNumber: number;
  level: number;
}

interface PageIntrinsicMetric {
  width: number;
  height: number;
  rotate: number;
}

interface PageTextSpan {
  itemIndex: number;
  start: number;
  end: number;
}

interface PageTextIndex {
  fullText: string;
  spans: PageTextSpan[];
}

interface SearchMatch {
  id: string;
  pageNumber: number;
  start: number;
  end: number;
  snippet: string;
}

interface RawPdfLinkAnnot {
  id: string;
  rect: [number, number, number, number];
  url?: string;
  dest?: string | unknown[];
  title: string;
}

interface PdfLinkOverlay {
  id: string;
  leftPct: number;
  topPct: number;
  widthPct: number;
  heightPct: number;
  url?: string;
  dest?: string | unknown[];
  title: string;
}

interface CssHighlightRegistry {
  set(name: string, highlight: unknown): void;
  delete(name: string): boolean;
}

interface CachedPageBitmap {
  bitmap: ImageBitmap;
  width: number;
  height: number;
  pixels: number;
}

// Hoisted empty arrays preserve referential equality for React.memo(PdfPageView)
const EMPTY_ANNOTATIONS: PdfAnnotationData[] = [];
const EMPTY_SEARCH_MATCHES: SearchMatch[] = [];

const MAX_CANVAS_PIXELS = 16_777_216; // 4096 x 4096 GPU-safe cap
const MAX_CANVAS_DIM = 8192; // Safe per-axis WebGL/2D canvas ceiling across Chromium/Safari
const BITMAP_CACHE_MAX_PAGES = 16;
const BITMAP_CACHE_MAX_PIXELS = 64_000_000;
const MIN_SCALE = 0.35;
const MAX_SCALE = 4.0;
const PAGE_GAP = 18;
const STAGE_PAD_TOP = 24;
const THUMB_MAX_DIM = 136;

const HIGHLIGHT_PRESETS = ['#FACC15', '#4ADE80', '#60A5FA', '#F472B6'];
const INK_COLOR_PRESETS = ['#EF4444', '#2563EB', '#16A34A', '#111827', '#D97706'];
const INK_WIDTH_PRESETS = [
  { label: '细', width: 1.5, dot: 3 },
  { label: '中', width: 2.5, dot: 5 },
  { label: '粗', width: 4.5, dot: 7 },
];

const ANNOTATION_TYPE_LABELS: Record<PdfAnnotationType, string> = {
  highlight: '高亮',
  underline: '下划线',
  strikeout: '删除线',
  ink: '墨迹',
  freetext: '便利贴',
  rect: '矩形框',
  stamp: '印章',
};

const LATIN_ALNUM_END_RE = /[A-Za-z0-9]$/;
const LATIN_ALNUM_START_RE = /^[A-Za-z0-9]/;

// ============================================================================
// Pure Helpers: Bitmap LRU Cache, Priority Render Queue, Curves, Search, Export
// ============================================================================

class PdfBitmapCache {
  private readonly map = new Map<string, CachedPageBitmap>();
  private totalPixels = 0;

  constructor(
    private readonly maxEntries = BITMAP_CACHE_MAX_PAGES,
    private readonly maxPixels = BITMAP_CACHE_MAX_PIXELS,
  ) {}

  get(key: string): CachedPageBitmap | undefined {
    const hit = this.map.get(key);
    if (!hit) return undefined;
    this.map.delete(key);
    this.map.set(key, hit);
    return hit;
  }

  has(key: string): boolean {
    return this.map.has(key);
  }

  set(key: string, entry: CachedPageBitmap): void {
    const prev = this.map.get(key);
    if (prev) {
      this.totalPixels -= prev.pixels;
      try {
        prev.bitmap.close();
      } catch {}
      this.map.delete(key);
    }
    this.map.set(key, entry);
    this.totalPixels += entry.pixels;
    this.evict();
  }

  private evict(): void {
    while (
      this.map.size > 1 &&
      (this.map.size > this.maxEntries || this.totalPixels > this.maxPixels)
    ) {
      const oldestKey = this.map.keys().next().value;
      if (!oldestKey) break;
      const oldest = this.map.get(oldestKey);
      this.map.delete(oldestKey);
      if (oldest) {
        this.totalPixels -= oldest.pixels;
        try {
          oldest.bitmap.close();
        } catch {}
      }
    }
  }

  clear(): void {
    for (const entry of this.map.values()) {
      try {
        entry.bitmap.close();
      } catch {}
    }
    this.map.clear();
    this.totalPixels = 0;
  }
}

class RenderQueue {
  private active = 0;
  private seqCounter = 0;
  private queue: Array<{
    priority: number;
    seq: number;
    signal: AbortSignal;
    run: () => Promise<void>;
    resolve: () => void;
  }> = [];

  constructor(private readonly maxConcurrency: number) {}

  schedule(priority: number, signal: AbortSignal, fn: () => Promise<void>): Promise<void> {
    if (signal.aborted) return Promise.resolve();
    return new Promise<void>((resolve) => {
      this.queue.push({
        priority,
        seq: this.seqCounter++,
        signal,
        run: fn,
        resolve,
      });
      this.pump();
    });
  }

  private pump(): void {
    while (this.active < this.maxConcurrency && this.queue.length > 0) {
      this.queue = this.queue.filter((item) => {
        if (item.signal.aborted) {
          item.resolve();
          return false;
        }
        return true;
      });
      if (this.queue.length === 0) break;

      let bestIdx = 0;
      for (let i = 1; i < this.queue.length; i++) {
        const cur = this.queue[i];
        const best = this.queue[bestIdx];
        if (cur.priority < best.priority || (cur.priority === best.priority && cur.seq < best.seq)) {
          bestIdx = i;
        }
      }
      const next = this.queue.splice(bestIdx, 1)[0];
      if (next.signal.aborted) {
        next.resolve();
        continue;
      }
      this.active++;
      void next
        .run()
        .catch(() => {})
        .finally(() => {
          this.active--;
          next.resolve();
          this.pump();
        });
    }
  }
}

function clampScale(value: number): number {
  return Math.max(MIN_SCALE, Math.min(MAX_SCALE, Number(value.toFixed(3))));
}

function computeHiDpiParams(
  cssW: number,
  cssH: number,
  maxDpr = 3,
): { dpr: number; pixelW: number; pixelH: number } {
  const safeW = Math.max(1, Math.floor(cssW));
  const safeH = Math.max(1, Math.floor(cssH));
  const rawDpr = Math.min(window.devicePixelRatio || 1, maxDpr);
  const area = safeW * safeH;
  const areaLimitedDpr =
    area * rawDpr * rawDpr > MAX_CANVAS_PIXELS
      ? Math.sqrt(MAX_CANVAS_PIXELS / Math.max(1, area))
      : rawDpr;
  const dimLimitedDpr = Math.min(MAX_CANVAS_DIM / safeW, MAX_CANVAS_DIM / safeH);
  // Allow DPR < 1 for gigantic CAD/A0 engineering sheets so canvas allocation never exceeds GPU limits
  const dpr = Math.max(0.15, Number(Math.min(areaLimitedDpr, dimLimitedDpr).toFixed(3)));
  return {
    dpr,
    pixelW: Math.max(1, Math.min(MAX_CANVAS_DIM, Math.floor(safeW * dpr))),
    pixelH: Math.max(1, Math.min(MAX_CANVAS_DIM, Math.floor(safeH * dpr))),
  };
}

function makeBitmapCacheKey(
  pageNumber: number,
  effectiveRot: number,
  scale: number,
  dpr: number,
): string {
  return `${pageNumber}:${effectiveRot}:${Math.round(scale * 1000)}:${Math.round(dpr * 100)}`;
}

function isTyping(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  return target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable;
}

function getCssHighlights(): CssHighlightRegistry | null {
  if (typeof window === 'undefined') return null;
  const g = window as unknown as {
    Highlight?: new (...ranges: Range[]) => unknown;
    CSS?: { highlights?: CssHighlightRegistry };
  };
  if (typeof g.Highlight !== 'function' || !g.CSS?.highlights) return null;
  return g.CSS.highlights;
}

function createCssHighlight(ranges: Range[]): unknown {
  const Ctor = (window as unknown as { Highlight: new (...r: Range[]) => unknown }).Highlight;
  return new Ctor(...ranges);
}

/**
 * CJK-aware text index builder: joins CJK runs seamlessly without artificial spaces
 * while inserting a boundary space between adjacent Latin/numeric words across items.
 */
function buildPageTextIndex(strings: string[]): PageTextIndex {
  let fullText = '';
  const spans: PageTextSpan[] = [];
  for (let i = 0; i < strings.length; i++) {
    const str = strings[i];
    if (!str) continue;
    if (
      fullText.length > 0 &&
      LATIN_ALNUM_END_RE.test(fullText) &&
      LATIN_ALNUM_START_RE.test(str)
    ) {
      fullText += ' ';
    }
    const start = fullText.length;
    fullText += str;
    const end = fullText.length;
    spans.push({ itemIndex: i, start, end });
  }
  return { fullText, spans };
}

function buildRangeForMatch(
  index: PageTextIndex,
  textDivs: HTMLElement[],
  matchStart: number,
  matchEnd: number,
): { range: Range; spans: HTMLElement[] } | null {
  let startSpan: PageTextSpan | null = null;
  let endSpan: PageTextSpan | null = null;
  const touchedSpans: HTMLElement[] = [];

  for (let i = 0; i < index.spans.length; i++) {
    const sp = index.spans[i];
    if (sp.end <= matchStart) continue;
    if (sp.start >= matchEnd) break;
    if (!startSpan) startSpan = sp;
    endSpan = sp;
    const el = textDivs[sp.itemIndex];
    if (el) touchedSpans.push(el);
  }

  if (!startSpan || !endSpan) return null;
  const startEl = textDivs[startSpan.itemIndex];
  const endEl = textDivs[endSpan.itemIndex];
  const startNode = startEl?.firstChild;
  const endNode = endEl?.firstChild;
  if (
    !startNode ||
    !endNode ||
    startNode.nodeType !== Node.TEXT_NODE ||
    endNode.nodeType !== Node.TEXT_NODE
  ) {
    return null;
  }

  const startLen = startNode.textContent?.length ?? 0;
  const endLen = endNode.textContent?.length ?? 0;
  const startOffset = Math.max(0, Math.min(startLen, matchStart - startSpan.start));
  const endOffset = Math.max(0, Math.min(endLen, matchEnd - endSpan.start));
  if (startNode === endNode && endOffset <= startOffset) return null;

  try {
    const range = document.createRange();
    range.setStart(startNode, startOffset);
    range.setEnd(endNode, endOffset);
    return { range, spans: touchedSpans };
  } catch {
    return null;
  }
}

function buildSmoothSvgPath(pts: Array<[number, number]>): string {
  if (pts.length === 0) return '';
  if (pts.length === 1) {
    const [x, y] = pts[0];
    return `M ${x.toFixed(2)} ${y.toFixed(2)} L ${x.toFixed(2)} ${y.toFixed(2)}`;
  }
  if (pts.length === 2) {
    return `M ${pts[0][0].toFixed(2)} ${pts[0][1].toFixed(2)} L ${pts[1][0].toFixed(2)} ${pts[1][1].toFixed(2)}`;
  }
  const segs: string[] = [`M ${pts[0][0].toFixed(2)} ${pts[0][1].toFixed(2)}`];
  for (let i = 1; i < pts.length - 1; i++) {
    const midX = (pts[i][0] + pts[i + 1][0]) / 2;
    const midY = (pts[i][1] + pts[i + 1][1]) / 2;
    segs.push(
      `Q ${pts[i][0].toFixed(2)} ${pts[i][1].toFixed(2)} ${midX.toFixed(2)} ${midY.toFixed(2)}`,
    );
  }
  const last = pts[pts.length - 1];
  segs.push(`L ${last[0].toFixed(2)} ${last[1].toFixed(2)}`);
  return segs.join(' ');
}

function sanitizePdfLinkUrl(raw: unknown): string | undefined {
  if (typeof raw !== 'string') return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol === 'http:' || parsed.protocol === 'https:' || parsed.protocol === 'mailto:') {
      return parsed.toString();
    }
  } catch {}
  return undefined;
}

/**
 * Renders a crisp HiDPI PNG card for CJK/Unicode sticky notes or stamps during Flattened PDF export
 * so Chinese text prints cleanly without bundling multi-megabyte CJK TrueType font binaries.
 */
async function renderStickyNoteCardToPng(
  text: string,
  accentHex: string,
  isStamp = false,
): Promise<{ bytes: Uint8Array; widthPt: number; heightPt: number } | null> {
  const dpiScale = 3;
  const maxWidthPt = isStamp ? 120 : 196;
  const padX = isStamp ? 10 : 10;
  const padY = isStamp ? 7 : 8;
  const fontSize = isStamp ? 12 : 10.5;
  const lineHeight = isStamp ? 15 : 14.5;
  const fontFamily = '"PingFang SC", "Microsoft YaHei", "Noto Sans SC", system-ui, sans-serif';

  const measureCanvas = document.createElement('canvas');
  const mctx = measureCanvas.getContext('2d');
  if (!mctx) return null;
  mctx.font = `${isStamp ? '700' : '500'} ${fontSize}px ${fontFamily}`;

  const contentMaxW = maxWidthPt - padX * 2 - (isStamp ? 0 : 4);
  const lines: string[] = [];
  const paragraphs = (text || (isStamp ? 'APPROVED' : '批注')).split(/\r?\n/);

  for (const para of paragraphs) {
    if (!para) {
      lines.push('');
      continue;
    }
    let current = '';
    for (const ch of Array.from(para)) {
      const candidate = current + ch;
      if (mctx.measureText(candidate).width > contentMaxW && current.length > 0) {
        lines.push(current);
        current = ch;
      } else {
        current = candidate;
      }
    }
    if (current) lines.push(current);
  }
  if (lines.length === 0) lines.push(isStamp ? 'APPROVED' : '批注');

  let longestLineW = 0;
  for (const line of lines) {
    longestLineW = Math.max(longestLineW, mctx.measureText(line).width);
  }
  const widthPt = Math.max(
    isStamp ? 72 : 96,
    Math.min(maxWidthPt, Math.ceil(longestLineW + padX * 2 + (isStamp ? 4 : 8))),
  );
  const heightPt = Math.max(24, Math.ceil(lines.length * lineHeight + padY * 2));

  measureCanvas.width = 0;
  measureCanvas.height = 0;

  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(widthPt * dpiScale);
  canvas.height = Math.ceil(heightPt * dpiScale);
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  ctx.scale(dpiScale, dpiScale);

  const r = 5;
  ctx.beginPath();
  ctx.moveTo(r, 0);
  ctx.lineTo(widthPt - r, 0);
  ctx.quadraticCurveTo(widthPt, 0, widthPt, r);
  ctx.lineTo(widthPt, heightPt - r);
  ctx.quadraticCurveTo(widthPt, heightPt, widthPt - r, heightPt);
  ctx.lineTo(r, heightPt);
  ctx.quadraticCurveTo(0, heightPt, 0, heightPt - r);
  ctx.lineTo(0, r);
  ctx.quadraticCurveTo(0, 0, r, 0);
  ctx.closePath();

  if (isStamp) {
    ctx.fillStyle = 'rgba(255, 255, 255, 0.9)';
    ctx.fill();
    ctx.lineWidth = 1.8;
    ctx.strokeStyle = accentHex || '#DC2626';
    ctx.stroke();
    ctx.strokeStyle = accentHex || '#DC2626';
    ctx.lineWidth = 0.7;
    ctx.strokeRect(3, 3, widthPt - 6, heightPt - 6);
    ctx.fillStyle = accentHex || '#DC2626';
    ctx.font = `700 ${fontSize}px ${fontFamily}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    lines.forEach((line, i) => {
      ctx.fillText(line, widthPt / 2, padY + (i + 0.5) * lineHeight);
    });
  } else {
    ctx.fillStyle = '#FEFCE8';
    ctx.fill();
    ctx.lineWidth = 1;
    ctx.strokeStyle = '#FACC15';
    ctx.stroke();

    // Left colored accent bar
    ctx.fillStyle = accentHex || '#2563EB';
    ctx.fillRect(0.5, 0.5, 4, heightPt - 1);

    ctx.fillStyle = '#1E293B';
    ctx.font = `500 ${fontSize}px ${fontFamily}`;
    ctx.textAlign = 'left';
    ctx.textBaseline = 'top';
    lines.forEach((line, i) => {
      ctx.fillText(line, padX + 3, padY + i * lineHeight);
    });
  }

  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/png'));
  canvas.width = 0;
  canvas.height = 0;
  if (!blob) return null;
  const buf = await blob.arrayBuffer();
  return { bytes: new Uint8Array(buf), widthPt, heightPt };
}

// ============================================================================
// Lazy HiDPI Thumbnail Item (Shared Observer + Concurrency Queue + Unmount Eviction)
// ============================================================================

const PdfThumbItem = memo(function PdfThumbItem({
  pdfProxy,
  pageNumber,
  active,
  annCount,
  rotation,
  metric,
  thumbQueue,
  observeThumb,
  onReportMetric,
  onSelect,
}: {
  pdfProxy: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  active: boolean;
  annCount: number;
  rotation: number;
  metric: PageIntrinsicMetric;
  thumbQueue: RenderQueue;
  observeThumb: (el: Element, cb: (visible: boolean) => void) => () => void;
  onReportMetric: (pageNumber: number, metric: PageIntrinsicMetric) => void;
  onSelect: (p: number) => void;
}) {
  const wrapRef = useRef<HTMLDivElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [visible, setVisible] = useState(pageNumber <= 6);

  // Aspect-exact CSS thumbnail box dimensions (capped height <= 220px for ultra-tall scroll/receipt pages)
  const boxDims = useMemo(() => {
    const rotated = rotation % 180 !== 0;
    const natW = Math.max(1, rotated ? metric.height : metric.width);
    const natH = Math.max(1, rotated ? metric.width : metric.height);
    const ratio = natH / natW;
    if (ratio >= 1) {
      const h = Math.min(220, Math.max(64, Math.round(Math.min(128, THUMB_MAX_DIM / Math.max(1, ratio * 0.82)) * ratio)));
      const w = Math.max(48, Math.min(128, Math.round(h / ratio)));
      return { width: w, height: h };
    }
    const w = 136;
    return { width: w, height: Math.max(48, Math.min(220, Math.round(w * ratio))) };
  }, [metric.width, metric.height, rotation]);

  useEffect(() => {
    const node = wrapRef.current;
    if (!node) return;
    return observeThumb(node, setVisible);
  }, [observeThumb]);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!visible) {
      if (canvas) {
        canvas.width = 0;
        canvas.height = 0;
      }
      return;
    }
    if (!canvas) return;

    const ac = new AbortController();
    let renderTask: pdfjsLib.RenderTask | null = null;

    void thumbQueue.schedule(pageNumber, ac.signal, async () => {
      if (ac.signal.aborted) return;
      const page = await pdfProxy.getPage(pageNumber);
      if (ac.signal.aborted || !canvasRef.current) return;

      const intrinsicRot = normalizePdfRotation(page.rotate || 0);
      const natVp = page.getViewport({ scale: 1, rotation: intrinsicRot });
      onReportMetric(pageNumber, {
        width: Math.max(1, Math.floor(natVp.width)),
        height: Math.max(1, Math.floor(natVp.height)),
        rotate: intrinsicRot,
      });

      const effectiveRot = normalizePdfRotation(intrinsicRot + rotation);
      const baseVp = page.getViewport({ scale: 1, rotation: effectiveRot });
      const sc = boxDims.width / Math.max(1, baseVp.width);
      const cssVp = page.getViewport({ scale: sc, rotation: effectiveRot });
      const dpr = Math.min(window.devicePixelRatio || 1, 2);

      const offscreen = document.createElement('canvas');
      const pw = Math.max(1, Math.floor(cssVp.width * dpr));
      const ph = Math.max(1, Math.floor(cssVp.height * dpr));
      offscreen.width = pw;
      offscreen.height = ph;
      const offCtx = offscreen.getContext('2d', { alpha: false });
      if (!offCtx) {
        offscreen.width = 0;
        offscreen.height = 0;
        return;
      }
      offCtx.fillStyle = '#ffffff';
      offCtx.fillRect(0, 0, pw, ph);

      renderTask = page.render({
        canvasContext: offCtx,
        canvas: offscreen,
        viewport: cssVp,
        transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
      });

      try {
        await renderTask.promise;
        if (!ac.signal.aborted && canvasRef.current) {
          const target = canvasRef.current;
          target.width = pw;
          target.height = ph;
          const tctx = target.getContext('2d', { alpha: false });
          tctx?.drawImage(offscreen, 0, 0);
        }
      } finally {
        offscreen.width = 0;
        offscreen.height = 0;
      }
    });

    return () => {
      ac.abort();
      renderTask?.cancel();
      if (canvasRef.current) {
        canvasRef.current.width = 0;
        canvasRef.current.height = 0;
      }
    };
  }, [visible, pdfProxy, pageNumber, rotation, boxDims.width, thumbQueue, onReportMetric]);

  return (
    <div
      ref={wrapRef}
      data-thumb-page={pageNumber}
      className={`pdf-thumb-card ${active ? 'active' : ''}`}
      onClick={() => onSelect(pageNumber)}
    >
      <div
        className="pdf-thumb-canvas-box"
        style={{ width: boxDims.width, height: boxDims.height }}
      >
        <canvas ref={canvasRef} className="pdf-thumb-canvas" />
        {annCount > 0 && (
          <span className="pdf-thumb-ann-badge" title={`本页共有 ${annCount} 条协同批注`}>
            {annCount}
          </span>
        )}
      </div>
      <span className="pdf-thumb-label">第 {pageNumber} 页</span>
    </div>
  );
});

// ============================================================================
// Collapsible, Editable, Draggable Sticky Note Component (Light + Dark)
// ============================================================================

const PdfStickyNoteItem = memo(function PdfStickyNoteItem({
  ann,
  rotation,
  pageWidth,
  pageHeight,
  tool,
  canAnnotate,
  onUpsert,
  onDelete,
}: {
  ann: PdfAnnotationData;
  rotation: number;
  pageWidth: number;
  pageHeight: number;
  tool: ToolMode;
  canAnnotate: boolean;
  onUpsert: (next: PdfAnnotationData) => void;
  onDelete: (id: string) => void;
}) {
  const dispRect = canonicalRectToRotated(ann.rects[0], rotation);
  const [collapsed, setCollapsed] = useState(false);
  const [editing, setEditing] = useState(false);
  const [draftText, setDraftText] = useState(ann.content ?? '');
  const [dragDelta, setDragDelta] = useState<{ dx: number; dy: number } | null>(null);
  const dragStartRef = useRef<{
    pointerId: number;
    startX: number;
    startY: number;
    dx: number;
    dy: number;
  } | null>(null);

  useEffect(() => {
    if (!editing) setDraftText(ann.content ?? '');
  }, [ann.content, editing]);

  const rawContent = ann.content ?? '';
  const sepIdx = rawContent.indexOf('：');
  const authorLabel = sepIdx > 0 && sepIdx < 16 ? rawContent.slice(0, sepIdx) : '批注';
  const bodyLabel = sepIdx > 0 && sepIdx < 16 ? rawContent.slice(sepIdx + 1) : rawContent;

  const leftPx = Math.max(
    4,
    Math.min(pageWidth - 36, dispRect.x * pageWidth + (dragDelta?.dx ?? 0)),
  );
  const topPx = Math.max(
    4,
    Math.min(pageHeight - 32, dispRect.y * pageHeight + (dragDelta?.dy ?? 0)),
  );

  const handleHeaderPointerDown = (e: React.PointerEvent) => {
    if (tool === 'erase' && canAnnotate) {
      e.stopPropagation();
      onDelete(ann.id);
      return;
    }
    if (!canAnnotate || editing) return;
    if ((e.target as HTMLElement).closest('button')) return;
    e.stopPropagation();
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    dragStartRef.current = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      dx: 0,
      dy: 0,
    };
    setDragDelta({ dx: 0, dy: 0 });
  };

  const handleHeaderPointerMove = (e: React.PointerEvent) => {
    const st = dragStartRef.current;
    if (!st || st.pointerId !== e.pointerId) return;
    e.stopPropagation();
    st.dx = e.clientX - st.startX;
    st.dy = e.clientY - st.startY;
    setDragDelta({ dx: st.dx, dy: st.dy });
  };

  const handleHeaderPointerUp = (e: React.PointerEvent) => {
    const st = dragStartRef.current;
    if (!st || st.pointerId !== e.pointerId) return;
    e.stopPropagation();
    dragStartRef.current = null;
    setDragDelta(null);
    if (Math.hypot(st.dx, st.dy) < 3) return;

    const nextDispX = Math.max(0, Math.min(0.95, dispRect.x + st.dx / Math.max(1, pageWidth)));
    const nextDispY = Math.max(0, Math.min(0.95, dispRect.y + st.dy / Math.max(1, pageHeight)));
    const nextCanonical = rotatedRectToCanonical(
      { x: nextDispX, y: nextDispY, w: dispRect.w, h: dispRect.h },
      rotation,
    );
    onUpsert({
      ...ann,
      rects: [nextCanonical],
      updatedAt: Date.now(),
    });
  };

  const commitEdit = () => {
    const trimmed = draftText.trim();
    if (trimmed && trimmed !== ann.content) {
      onUpsert({
        ...ann,
        content: trimmed,
        updatedAt: Date.now(),
      });
    }
    setEditing(false);
  };

  if (collapsed) {
    return (
      <div
        className="pdf-sticky-note is-collapsed"
        style={{
          left: `${leftPx}px`,
          top: `${topPx}px`,
          borderLeftColor: ann.style.color,
        }}
        title={tool === 'erase' ? '点击删除此便利贴' : `${rawContent}\n（点击展开便利贴）`}
        onClick={(e) => {
          e.stopPropagation();
          if (tool === 'erase' && canAnnotate) {
            onDelete(ann.id);
          } else {
            setCollapsed(false);
          }
        }}
      >
        <StickyNote size={14} style={{ color: ann.style.color }} />
      </div>
    );
  }

  return (
    <div
      className={`pdf-sticky-note${dragDelta ? ' is-dragging' : ''}`}
      style={{
        left: `${leftPx}px`,
        top: `${topPx}px`,
        borderLeftColor: ann.style.color,
      }}
      onClick={(e) => {
        e.stopPropagation();
        if (tool === 'erase' && canAnnotate) onDelete(ann.id);
      }}
    >
      <div
        className="pdf-sticky-note-header"
        onPointerDown={handleHeaderPointerDown}
        onPointerMove={handleHeaderPointerMove}
        onPointerUp={handleHeaderPointerUp}
        onPointerCancel={handleHeaderPointerUp}
        title={canAnnotate ? '按住拖动便利贴位置' : authorLabel}
      >
        <span className="pdf-sticky-note-author">
          {canAnnotate && <GripVertical size={11} />}
          <span>{authorLabel}</span>
        </span>
        <span className="pdf-sticky-note-actions">
          {canAnnotate && !editing && (
            <button
              type="button"
              className="pdf-sticky-note-btn"
              title="编辑批注"
              onClick={(e) => {
                e.stopPropagation();
                setDraftText(ann.content ?? '');
                setEditing(true);
              }}
            >
              <Pencil size={11} />
            </button>
          )}
          <button
            type="button"
            className="pdf-sticky-note-btn"
            title="折叠便利贴"
            onClick={(e) => {
              e.stopPropagation();
              setCollapsed(true);
            }}
          >
            <Minimize2 size={11} />
          </button>
          {canAnnotate && (
            <button
              type="button"
              className="pdf-sticky-note-btn"
              title="删除便利贴"
              onClick={(e) => {
                e.stopPropagation();
                onDelete(ann.id);
              }}
            >
              <Trash2 size={11} />
            </button>
          )}
        </span>
      </div>

      {editing ? (
        <div className="pdf-sticky-note-editor" onClick={(e) => e.stopPropagation()}>
          <textarea
            autoFocus
            value={draftText}
            onChange={(e) => setDraftText(e.target.value)}
            onKeyDown={(e) => {
              if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                e.preventDefault();
                commitEdit();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                setEditing(false);
                setDraftText(ann.content ?? '');
              }
            }}
          />
          <div className="pdf-sticky-note-editor-actions">
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              onClick={() => {
                setEditing(false);
                setDraftText(ann.content ?? '');
              }}
            >
              取消
            </button>
            <button type="button" className="btn btn-primary btn-sm" onClick={commitEdit}>
              <Check size={12} /> 保存
            </button>
          </div>
        </div>
      ) : (
        <div
          className="pdf-sticky-note-body"
          onDoubleClick={(e) => {
            if (!canAnnotate) return;
            e.stopPropagation();
            setDraftText(ann.content ?? '');
            setEditing(true);
          }}
          title={canAnnotate ? '双击编辑内容' : rawContent}
        >
          {bodyLabel || rawContent}
        </div>
      )}
    </div>
  );
});

// ============================================================================
// Virtualized Single PDF Page View
// (Double-Buffered HiDPI Canvas + Parallel Streaming TextLayer + Native Links + Aspect-True SVG)
// ============================================================================

interface PdfPageViewProps {
  pdfProxy: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  visualScale: number;
  committedScale: number;
  rotation: number;
  width: number;
  height: number;
  tool: ToolMode;
  highlightColor: string;
  inkColor: string;
  inkWidth: number;
  canAnnotate: boolean;
  userId: string;
  userName: string;
  userColor: string;
  annotations: PdfAnnotationData[];
  pageSearchMatches: SearchMatch[];
  activeSearchMatchId: string | null;
  bitmapCache: PdfBitmapCache;
  pageRenderQueue: RenderQueue;
  activePageRef: React.RefObject<number>;
  observeStage: (el: Element, cb: (inView: boolean) => void) => () => void;
  onReportMetric: (pageNumber: number, metric: PageIntrinsicMetric) => void;
  onReportSearchRanges: (
    pageNumber: number,
    allRanges: Range[],
    activeRange: Range | null,
  ) => void;
  onUpsertAnnotation: (ann: PdfAnnotationData) => void;
  onDeleteAnnotation: (id: string) => void;
  onJumpToPage: (pageNumber: number) => void;
  onOpenAiSelection?: PdfAnnotatorPaneProps['onOpenAiSelection'];
  registerPageEl: (pageNumber: number, el: HTMLDivElement | null) => void;
}

// Mouse and keyboard actions must read a single current PDF text layer. A
// browser selection spanning pages, notes, or the surrounding UI is ineligible.
function readPdfTextSelection(frame: HTMLElement | null, rotation: number) {
  const selection = window.getSelection();
  if (!frame || !selection || selection.isCollapsed || selection.rangeCount !== 1) return null;
  const range = selection.getRangeAt(0);
  if (!frame.querySelector('.pdf-text-layer')?.contains(range.commonAncestorContainer)) return null;
  const text = selection.toString();
  if (!text.trim()) return null;
  const bounds = frame.getBoundingClientRect();
  if (!(bounds.width > 0 && bounds.height > 0)) return null;
  const raw = Array.from(range.getClientRects()).filter((rect) => rect.width > 2 && rect.height > 2);
  if (!raw.length) return null;
  const ratio = (value: number, size: number, min = 0) =>
    Math.max(min, Math.min(1, Number((value / size).toFixed(5))));
  const rects = raw.map((rect) => rotatedRectToCanonical({
    x: ratio(rect.left - bounds.left, bounds.width),
    y: ratio(rect.top - bounds.top, bounds.height),
    w: ratio(rect.width, bounds.width, 0.005),
    h: ratio(rect.height, bounds.height, 0.005),
  }, rotation));
  const first = raw[0];
  const margin = Math.min(180, bounds.width / 2);
  return {
    x: Math.max(margin, Math.min(bounds.width - margin, first.left - bounds.left + first.width / 2)),
    y: Math.max(8, first.top - bounds.top - 42),
    text,
    rects,
  };
}

function openPdfAiSelection(
  frame: HTMLElement | null,
  rotation: number,
  onOpenAiSelection: NonNullable<PdfAnnotatorPaneProps['onOpenAiSelection']>,
): boolean {
  const current = readPdfTextSelection(frame, rotation);
  if (!current) return false;
  const anchor = pdfSelectionAnchor(Number(frame?.dataset.pdfPage), current.rects[0]);
  if (!anchor) return false;
  onOpenAiSelection(current.text, anchor);
  window.getSelection()?.removeAllRanges();
  return true;
}

const PdfPageView = memo(function PdfPageView({
  pdfProxy,
  pageNumber,
  visualScale,
  committedScale,
  rotation,
  width,
  height,
  tool,
  highlightColor,
  inkColor,
  inkWidth,
  canAnnotate,
  userId,
  userName,
  userColor,
  annotations,
  pageSearchMatches,
  activeSearchMatchId,
  bitmapCache,
  pageRenderQueue,
  activePageRef,
  observeStage,
  onReportMetric,
  onReportSearchRanges,
  onUpsertAnnotation,
  onDeleteAnnotation,
  onJumpToPage,
  onOpenAiSelection,
  registerPageEl,
}: PdfPageViewProps) {
  const frameRef = useRef<HTMLDivElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const textLayerRef = useRef<HTMLDivElement | null>(null);
  const overlayRef = useRef<SVGSVGElement | null>(null);
  const draftRectElRef = useRef<SVGRectElement | null>(null);
  const draftInkElRef = useRef<SVGPathElement | null>(null);

  const [inWindow, setInWindow] = useState(
    () => Math.abs(pageNumber - (activePageRef.current ?? 1)) <= 1,
  );
  const [links, setLinks] = useState<PdfLinkOverlay[]>([]);
  const [pendingNote, setPendingNote] = useState<{ x: number; y: number; text: string } | null>(
    null,
  );
  const [textSelMenu, setTextSelMenu] = useState<ReturnType<typeof readPdfTextSelection>>(null);
  const [textLayerReadyRev, setTextLayerReadyRev] = useState(0);
  const [pageRenderError, setPageRenderError] = useState<string | null>(null);
  const [pageRetryNonce, setPageRetryNonce] = useState(0);

  const textLayerInstanceRef = useRef<{
    tl: pdfjsLib.TextLayer;
    pdfProxy: pdfjsLib.PDFDocumentProxy;
    pageNumber: number;
    rendered: boolean;
  } | null>(null);
  const rawLinksCacheRef = useRef<{
    pdfProxy: pdfjsLib.PDFDocumentProxy;
    pageNumber: number;
    items: RawPdfLinkAnnot[];
  } | null>(null);

  const drawStateRef = useRef<{
    active: boolean;
    mode: 'highlight' | 'ink';
    startPt: [number, number];
    rect: { x: number; y: number; w: number; h: number };
    ink: Array<[number, number]>;
    rafId: number | null;
  } | null>(null);

  const dimsRef = useRef({ width, height });
  dimsRef.current = { width, height };

  // Register with shared IntersectionObserver scoped to stageRef
  useEffect(() => {
    const el = frameRef.current;
    registerPageEl(pageNumber, el);
    if (!el) return;
    const unobserve = observeStage(el, setInWindow);
    return () => {
      unobserve();
      registerPageEl(pageNumber, null);
    };
  }, [pageNumber, observeStage, registerPageEl]);

  // Clear resources cleanly when page exits virtual window or pdfProxy changes
  useEffect(() => {
    if (inWindow) return;
    if (textLayerInstanceRef.current) {
      textLayerInstanceRef.current.tl.cancel();
      textLayerInstanceRef.current = null;
    }
    if (textLayerRef.current) {
      textLayerRef.current.replaceChildren();
    }
    if (canvasRef.current) {
      canvasRef.current.width = 0;
      canvasRef.current.height = 0;
    }
    onReportSearchRanges(pageNumber, [], null);
  }, [inWindow, pageNumber, onReportSearchRanges]);

  // Cleanup on full unmount
  useEffect(() => {
    return () => {
      if (drawStateRef.current?.rafId !== null && drawStateRef.current?.rafId !== undefined) {
        cancelAnimationFrame(drawStateRef.current.rafId);
      }
      drawStateRef.current = null;
      if (textLayerInstanceRef.current) {
        textLayerInstanceRef.current.tl.cancel();
        textLayerInstanceRef.current = null;
      }
      if (canvasRef.current) {
        canvasRef.current.width = 0;
        canvasRef.current.height = 0;
      }
      onReportSearchRanges(pageNumber, [], null);
    };
  }, [pageNumber, onReportSearchRanges]);

  // Double-Buffered HiDPI Canvas + Parallel Streaming TextLayer + Native Links
  useEffect(() => {
    if (!inWindow) return;
    setPageRenderError(null);
    const ac = new AbortController();
    let renderTask: pdfjsLib.RenderTask | null = null;
    let startedNewTextLayer: pdfjsLib.TextLayer | null = null;

    void pdfProxy
      .getPage(pageNumber)
      .then((page) => {
        if (ac.signal.aborted) return;
        const intrinsicRot = normalizePdfRotation(page.rotate || 0);
        const natVp = page.getViewport({ scale: 1, rotation: intrinsicRot });
        onReportMetric(pageNumber, {
          width: Math.max(1, Math.floor(natVp.width)),
          height: Math.max(1, Math.floor(natVp.height)),
          rotate: intrinsicRot,
        });

        const effectiveRot = normalizePdfRotation(intrinsicRot + rotation);
        const cssViewport = page.getViewport({ scale: committedScale, rotation: effectiveRot });
        const { dpr, pixelW, pixelH } = computeHiDpiParams(cssViewport.width, cssViewport.height, 3);
        const cacheKey = makeBitmapCacheKey(pageNumber, effectiveRot, committedScale, dpr);

        // Task A: Launch TextLayer IN PARALLEL with canvas render (or update in-place on scale/rot change!)
        const textContainer = textLayerRef.current;
        if (textContainer) {
          const existing = textLayerInstanceRef.current;
          if (
            existing &&
            existing.rendered &&
            existing.pdfProxy === pdfProxy &&
            existing.pageNumber === pageNumber &&
            textContainer.childNodes.length > 0
          ) {
            // Fast scale/rotation update without tearing down DOM or re-streaming text!
            try {
              existing.tl.update({ viewport: cssViewport });
            } catch {}
          } else {
            if (existing) {
              existing.tl.cancel();
              textLayerInstanceRef.current = null;
            }
            textContainer.replaceChildren();
            const TextLayerCtor = pdfjsLib.TextLayer;
            if (typeof TextLayerCtor === 'function') {
              const tl = new TextLayerCtor({
                textContentSource: page.streamTextContent({ includeMarkedContent: true }),
                container: textContainer,
                viewport: cssViewport,
              });
              startedNewTextLayer = tl;
              textLayerInstanceRef.current = { tl, pdfProxy, pageNumber, rendered: false };
              void tl
                .render()
                .then(() => {
                  if (ac.signal.aborted) return;
                  if (textLayerInstanceRef.current?.tl === tl) {
                    textLayerInstanceRef.current.rendered = true;
                    setTextLayerReadyRev((v) => v + 1);
                  }
                })
                .catch(() => {});
            }
          }
        }

        // Task B: Native PDF Hyperlinks (cached raw annotations per page, reprojected through cssViewport)
        const projectLinks = (rawItems: RawPdfLinkAnnot[]) => {
          if (ac.signal.aborted) return;
          const vpW = Math.max(1, cssViewport.width);
          const vpH = Math.max(1, cssViewport.height);
          const projected: PdfLinkOverlay[] = [];
          for (const item of rawItems) {
            const [vx1, vy1] = cssViewport.convertToViewportPoint(item.rect[0], item.rect[1]);
            const [vx2, vy2] = cssViewport.convertToViewportPoint(item.rect[2], item.rect[3]);
            const left = Math.min(vx1, vx2);
            const right = Math.max(vx1, vx2);
            const top = Math.min(vy1, vy2);
            const bottom = Math.max(vy1, vy2);
            const w = right - left;
            const h = bottom - top;
            if (w < 2 || h < 2) continue;
            projected.push({
              id: item.id,
              leftPct: (left / vpW) * 100,
              topPct: (top / vpH) * 100,
              widthPct: (w / vpW) * 100,
              heightPct: (h / vpH) * 100,
              url: item.url,
              dest: item.dest,
              title: item.title,
            });
          }
          setLinks(projected);
        };

        if (
          rawLinksCacheRef.current &&
          rawLinksCacheRef.current.pdfProxy === pdfProxy &&
          rawLinksCacheRef.current.pageNumber === pageNumber
        ) {
          projectLinks(rawLinksCacheRef.current.items);
        } else {
          void page
            .getAnnotations({ intent: 'display' })
            .then((rawAnnots) => {
              if (ac.signal.aborted) return;
              const extracted: RawPdfLinkAnnot[] = [];
              for (let i = 0; i < rawAnnots.length; i++) {
                const a = rawAnnots[i];
                if (!a || a.subtype !== 'Link' || !Array.isArray(a.rect) || a.rect.length !== 4) {
                  continue;
                }
                const safeUrl = sanitizePdfLinkUrl(a.url ?? a.unsafeUrl);
                const dest = a.dest;
                if (!safeUrl && !dest) continue;
                extracted.push({
                  id: String(a.id ?? `link-${pageNumber}-${i}`),
                  rect: [
                    Number(a.rect[0]),
                    Number(a.rect[1]),
                    Number(a.rect[2]),
                    Number(a.rect[3]),
                  ],
                  url: safeUrl,
                  dest,
                  title: safeUrl ? `打开链接：${safeUrl}` : '跳转到文档内目标位置',
                });
              }
              rawLinksCacheRef.current = { pdfProxy, pageNumber, items: extracted };
              projectLinks(extracted);
            })
            .catch(() => {});
        }

        // Task C: Double-Buffered HiDPI Canvas Render with LRU ImageBitmap Cache
        const cached = bitmapCache.get(cacheKey);
        if (cached && canvasRef.current) {
          const visCanvas = canvasRef.current;
          visCanvas.width = cached.width;
          visCanvas.height = cached.height;
          const visCtx = visCanvas.getContext('2d', { alpha: false });
          visCtx?.drawImage(cached.bitmap, 0, 0);
          return;
        }

        const priority = Math.abs(pageNumber - (activePageRef.current ?? 1));
        void pageRenderQueue.schedule(priority, ac.signal, async () => {
          if (ac.signal.aborted) return;
          // Re-check cache in case adjacent pre-render finished while waiting in queue
          const lateHit = bitmapCache.get(cacheKey);
          if (lateHit && canvasRef.current) {
            const visCanvas = canvasRef.current;
            visCanvas.width = lateHit.width;
            visCanvas.height = lateHit.height;
            const visCtx = visCanvas.getContext('2d', { alpha: false });
            visCtx?.drawImage(lateHit.bitmap, 0, 0);
            return;
          }

          const offscreen = document.createElement('canvas');
          offscreen.width = pixelW;
          offscreen.height = pixelH;
          const offCtx = offscreen.getContext('2d', { alpha: false });
          if (!offCtx) {
            offscreen.width = 0;
            offscreen.height = 0;
            return;
          }
          offCtx.fillStyle = '#ffffff';
          offCtx.fillRect(0, 0, pixelW, pixelH);

          renderTask = page.render({
            canvasContext: offCtx,
            canvas: offscreen,
            viewport: cssViewport,
            transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
          });

          try {
            await renderTask.promise;
            if (ac.signal.aborted) return;

            // Atomic blit to visible canvas (zero blank flash during zoom/rotate!)
            const visCanvas = canvasRef.current;
            if (visCanvas) {
              visCanvas.width = pixelW;
              visCanvas.height = pixelH;
              const visCtx = visCanvas.getContext('2d', { alpha: false });
              visCtx?.drawImage(offscreen, 0, 0);
            }
            setPageRenderError(null);

            // Store reusable ImageBitmap in document-scoped LRU cache
            if (typeof createImageBitmap === 'function') {
              try {
                const bitmap = await createImageBitmap(offscreen);
                if (ac.signal.aborted) {
                  bitmap.close();
                } else {
                  bitmapCache.set(cacheKey, {
                    bitmap,
                    width: pixelW,
                    height: pixelH,
                    pixels: pixelW * pixelH,
                  });
                }
              } catch {}
            }
          } catch (renderErr: any) {
            if (!ac.signal.aborted && renderErr?.name !== 'RenderingCancelledException') {
              setPageRenderError(renderErr?.message || `第 ${pageNumber} 页渲染失败`);
            }
          } finally {
            offscreen.width = 0;
            offscreen.height = 0;
          }
        });
      })
      .catch((pageErr: any) => {
        if (!ac.signal.aborted) {
          setPageRenderError(pageErr?.message || `第 ${pageNumber} 页加载失败`);
        }
      });

    return () => {
      ac.abort();
      renderTask?.cancel();
      if (startedNewTextLayer && textLayerInstanceRef.current?.tl === startedNewTextLayer) {
        if (!textLayerInstanceRef.current.rendered) {
          startedNewTextLayer.cancel();
          textLayerInstanceRef.current = null;
        }
      }
    };
  }, [
    inWindow,
    pdfProxy,
    pageNumber,
    committedScale,
    rotation,
    bitmapCache,
    pageRenderQueue,
    activePageRef,
    onReportMetric,
    pageRetryNonce,
  ]);

  // Exact per-match cross-span search highlighting (CSS Custom Highlight API + graceful fallback)
  useEffect(() => {
    const container = textLayerRef.current;
    const state = textLayerInstanceRef.current;
    const supportsHighlights = Boolean(getCssHighlights());

    // Clear legacy span fallback classes
    if (container) {
      container
        .querySelectorAll('.pdf-text-search-hit, .pdf-text-search-hit-active')
        .forEach((el) => el.classList.remove('pdf-text-search-hit', 'pdf-text-search-hit-active'));
    }

    if (
      !inWindow ||
      !state?.rendered ||
      !container ||
      pageSearchMatches.length === 0
    ) {
      onReportSearchRanges(pageNumber, [], null);
      return;
    }

    const index = buildPageTextIndex(state.tl.textContentItemsStr);
    const textDivs = state.tl.textDivs;
    const ranges: Range[] = [];
    let activeRange: Range | null = null;
    let activeScrollEl: HTMLElement | null = null;

    for (const m of pageSearchMatches) {
      const built = buildRangeForMatch(index, textDivs, m.start, m.end);
      if (!built) continue;
      ranges.push(built.range);
      const isActive = m.id === activeSearchMatchId;
      if (isActive) {
        activeRange = built.range;
        activeScrollEl = built.spans[0] ?? null;
      }
      if (!supportsHighlights) {
        const cls = isActive ? 'pdf-text-search-hit-active' : 'pdf-text-search-hit';
        for (const sp of built.spans) sp.classList.add(cls);
      }
    }

    onReportSearchRanges(pageNumber, ranges, activeRange);

    if (activeScrollEl) {
      activeScrollEl.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
    }
  }, [
    inWindow,
    pageNumber,
    pageSearchMatches,
    activeSearchMatchId,
    textLayerReadyRev,
    onReportSearchRanges,
  ]);

  const handleLinkClick = useCallback(
    async (e: React.MouseEvent, link: PdfLinkOverlay) => {
      if (link.url) return; // native <a target="_blank">
      e.preventDefault();
      if (!link.dest) return;
      try {
        const dest =
          typeof link.dest === 'string' ? await pdfProxy.getDestination(link.dest) : link.dest;
        if (Array.isArray(dest) && dest[0]) {
          const idx = await pdfProxy.getPageIndex(dest[0] as Parameters<typeof pdfProxy.getPageIndex>[0]);
          onJumpToPage(idx + 1);
        }
      } catch {}
    },
    [pdfProxy, onJumpToPage],
  );

  useEffect(() => {
    setTextSelMenu(null);
  }, [inWindow, pdfProxy, rotation, tool, visualScale]);

  useEffect(() => {
    if (!textSelMenu) return;
    const onSelectionChange = () => {
      const selection = window.getSelection();
      if (!selection || selection.isCollapsed || selection.rangeCount !== 1 ||
          !textLayerRef.current?.contains(selection.getRangeAt(0).commonAncestorContainer) ||
          selection.toString() !== textSelMenu.text) setTextSelMenu(null);
    };
    document.addEventListener('selectionchange', onSelectionChange);
    return () => document.removeEventListener('selectionchange', onSelectionChange);
  }, [textSelMenu]);

  const commitTextSelectionMarkup = (
    kind: 'highlight' | 'underline' | 'strikeout',
    color: string,
  ) => {
    if (!textSelMenu || !canAnnotate) return;
    onUpsertAnnotation({
      id: `ann_sel_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      pageNumber,
      type: kind,
      rects: textSelMenu.rects,
      textQuote: { exact: textSelMenu.text.slice(0, 140), prefix: '', suffix: '' },
      style: { color, opacity: kind === 'highlight' ? 0.42 : 0.95 },
      authorId: userId,
      createdAt: Date.now(),
      updatedAt: Date.now(),
    });
    window.getSelection()?.removeAllRanges();
    setTextSelMenu(null);
  };

  const getNormalizedPoint = (e: React.PointerEvent): [number, number] => {
    const rect = overlayRef.current!.getBoundingClientRect();
    const x = Math.max(0, Math.min(1, (e.clientX - rect.left) / Math.max(1, rect.width)));
    const y = Math.max(0, Math.min(1, (e.clientY - rect.top) / Math.max(1, rect.height)));
    return [Number(x.toFixed(5)), Number(y.toFixed(5))];
  };

  const handleOverlayPointerDown = (e: React.PointerEvent) => {
    if (!canAnnotate || tool === 'select' || tool === 'erase') return;
    if (e.button !== 0) return;
    const pt = getNormalizedPoint(e);
    if (tool === 'note') {
      setPendingNote({ x: pt[0], y: pt[1], text: '' });
      return;
    }

    (e.currentTarget as Element).setPointerCapture(e.pointerId);
    drawStateRef.current = {
      active: true,
      mode: tool,
      startPt: pt,
      rect: { x: pt[0], y: pt[1], w: 0, h: 0 },
      ink: [pt],
      rafId: null,
    };

    const { width: w, height: h } = dimsRef.current;
    if (tool === 'highlight' && draftRectElRef.current) {
      draftRectElRef.current.style.display = 'block';
      draftRectElRef.current.setAttribute('x', String(pt[0] * w));
      draftRectElRef.current.setAttribute('y', String(pt[1] * h));
      draftRectElRef.current.setAttribute('width', '0');
      draftRectElRef.current.setAttribute('height', '0');
    } else if (tool === 'ink' && draftInkElRef.current) {
      draftInkElRef.current.style.display = 'block';
      draftInkElRef.current.setAttribute(
        'd',
        buildSmoothSvgPath([[pt[0] * w, pt[1] * h]]),
      );
    }
  };

  const handleOverlayPointerMove = (e: React.PointerEvent) => {
    const st = drawStateRef.current;
    if (!st || !st.active) return;
    const pt = getNormalizedPoint(e);
    if (st.mode === 'highlight') {
      const [sx, sy] = st.startPt;
      st.rect = {
        x: Math.min(sx, pt[0]),
        y: Math.min(sy, pt[1]),
        w: Math.abs(pt[0] - sx),
        h: Math.abs(pt[1] - sy),
      };
    } else {
      const prev = st.ink[st.ink.length - 1];
      // Live point thinning: skip jitter points closer than 0.002 normalized units
      if (!prev || Math.hypot(pt[0] - prev[0], pt[1] - prev[1]) >= 0.002) {
        st.ink.push(pt);
      } else {
        return;
      }
    }

    if (st.rafId === null) {
      st.rafId = requestAnimationFrame(() => {
        const curr = drawStateRef.current;
        if (!curr) return;
        curr.rafId = null;
        const { width: w, height: h } = dimsRef.current;
        if (curr.mode === 'highlight' && draftRectElRef.current) {
          draftRectElRef.current.setAttribute('x', String(curr.rect.x * w));
          draftRectElRef.current.setAttribute('y', String(curr.rect.y * h));
          draftRectElRef.current.setAttribute('width', String(curr.rect.w * w));
          draftRectElRef.current.setAttribute('height', String(curr.rect.h * h));
        } else if (curr.mode === 'ink' && draftInkElRef.current) {
          const pxPts = curr.ink.map(([nx, ny]): [number, number] => [nx * w, ny * h]);
          draftInkElRef.current.setAttribute('d', buildSmoothSvgPath(pxPts));
        }
      });
    }
  };

  const handleOverlayPointerUp = () => {
    const st = drawStateRef.current;
    if (!st || !st.active) return;
    drawStateRef.current = null;
    if (st.rafId !== null) cancelAnimationFrame(st.rafId);

    if (draftRectElRef.current) draftRectElRef.current.style.display = 'none';
    if (draftInkElRef.current) draftInkElRef.current.style.display = 'none';

    if (st.mode === 'highlight' && st.rect.w > 0.008 && st.rect.h > 0.008) {
      onUpsertAnnotation({
        id: `ann_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        pageNumber,
        type: 'highlight',
        rects: [rotatedRectToCanonical(st.rect, rotation)],
        style: { color: highlightColor, opacity: 0.42 },
        authorId: userId,
        createdAt: Date.now(),
        updatedAt: Date.now(),
      });
    } else if (st.mode === 'ink' && st.ink.length >= 2) {
      onUpsertAnnotation({
        id: `ann_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        pageNumber,
        type: 'ink',
        rects: [],
        inkPaths: [st.ink.map((pt) => rotatedPointToCanonical(pt, rotation))],
        style: { color: inkColor, opacity: 0.92, strokeWidth: inkWidth },
        authorId: userId,
        createdAt: Date.now(),
        updatedAt: Date.now(),
      });
    }
  };

  const commitPendingNote = () => {
    if (!pendingNote) return;
    const text = pendingNote.text.trim();
    if (text) {
      const canonicalRect = rotatedRectToCanonical(
        { x: pendingNote.x, y: pendingNote.y, w: 0.24, h: 0.06 },
        rotation,
      );
      onUpsertAnnotation({
        id: `ann_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        pageNumber,
        type: 'freetext',
        rects: [canonicalRect],
        style: { color: userColor, opacity: 0.95, fontSize: 13 },
        content: `${userName.split('（')[0]}：${text}`,
        authorId: userId,
        createdAt: Date.now(),
        updatedAt: Date.now(),
      });
    }
    setPendingNote(null);
  };

  const hasActiveSearchOnPage =
    activeSearchMatchId !== null &&
    pageSearchMatches.some((m) => m.id === activeSearchMatchId);

  const frameStyle = useMemo(
    () =>
      ({
        width,
        height,
        '--scale-factor': String(visualScale),
        '--total-scale-factor': String(visualScale),
      }) as React.CSSProperties,
    [width, height, visualScale],
  );

  return (
    <div
      ref={frameRef}
      data-pdf-page={pageNumber}
      className={`pdf-page-frame ${hasActiveSearchOnPage ? 'pdf-page-search-hit' : ''}`}
      style={frameStyle}
    >
      {inWindow ? (
        <>
          <canvas ref={canvasRef} className="pdf-base-canvas" />
          {pageRenderError && (
            <div
              className="pdf-page-render-error"
              style={{
                position: 'absolute',
                inset: 0,
                display: 'flex',
                flexDirection: 'column',
                alignItems: 'center',
                justifyContent: 'center',
                gap: 8,
                background: 'rgba(248, 250, 252, 0.92)',
                color: '#334155',
                zIndex: 8,
                padding: 16,
                textAlign: 'center',
              }}
            >
              <AlertTriangle size={22} color="#DC2626" />
              <div style={{ fontSize: 13, fontWeight: 600 }}>第 {pageNumber} 页渲染异常</div>
              <div style={{ fontSize: 12, color: '#64748B', maxWidth: 280 }}>{pageRenderError}</div>
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                onClick={() => setPageRetryNonce((n) => n + 1)}
              >
                重试渲染本页
              </button>
            </div>
          )}

          {/* Native PDF.js transparent TextLayer (pdfjs-dist@6.5.438 contract) */}
          <div
            ref={textLayerRef}
            className={`pdf-text-layer textLayer ${tool === 'select' ? 'is-selectable' : ''}`}
            style={
              {
                '--scale-factor': String(visualScale),
                '--total-scale-factor': String(visualScale),
              } as React.CSSProperties
            }
            onMouseUp={() => {
              if (tool === 'select') setTextSelMenu(readPdfTextSelection(frameRef.current, rotation));
            }}
            onMouseDown={() => {
              if (textSelMenu) setTextSelMenu(null);
            }}
          />

          {/* Native PDF Hyperlinks Layer */}
          {links.length > 0 && tool === 'select' && (
            <div className="pdf-link-layer">
              {links.map((link) => (
                <a
                  key={link.id}
                  className="pdf-link-hotspot"
                  href={link.url || '#'}
                  target={link.url ? '_blank' : undefined}
                  rel={link.url ? 'noopener noreferrer' : undefined}
                  title={link.title}
                  style={{
                    left: `${link.leftPct}%`,
                    top: `${link.topPct}%`,
                    width: `${link.widthPct}%`,
                    height: `${link.heightPct}%`,
                  }}
                  onClick={(e) => void handleLinkClick(e, link)}
                />
              ))}
            </div>
          )}

          {/* Selection Floating Bar: Highlight / Underline / Strikeout / Comment / Copy */}
          {textSelMenu && (
            <div
              className="pdf-sel-floating-bar"
              style={{
                left: textSelMenu.x, top: textSelMenu.y, width: 'max-content', maxWidth: '100%',
                flexWrap: 'wrap', justifyContent: 'center',
              }}
              onMouseDown={(e) => e.preventDefault()}
            >
              {canAnnotate && (
                <>
                  {HIGHLIGHT_PRESETS.map((c) => (
                    <button
                      key={c}
                      type="button"
                      className="pdf-sel-color-btn"
                      title="精准高亮选中文字"
                      onClick={() => commitTextSelectionMarkup('highlight', c)}
                    >
                      <span className="bubble-dot" style={{ background: c }} />
                    </button>
                  ))}
                  <span className="bubble-sep" />
                  <button
                    type="button"
                    className="pdf-sel-action-btn"
                    title="为选中文字添加下划线"
                    onClick={() => commitTextSelectionMarkup('underline', '#2563EB')}
                  >
                    <Underline size={13} />
                  </button>
                  <button
                    type="button"
                    className="pdf-sel-action-btn"
                    title="为选中文字添加删除线"
                    onClick={() => commitTextSelectionMarkup('strikeout', '#EF4444')}
                  >
                    <Strikethrough size={13} />
                  </button>
                  <span className="bubble-sep" />
                  {onOpenAiSelection && tool === 'select' && (
                    <button
                      type="button"
                      className="pdf-sel-action-btn"
                      title="让 AI 处理 PDF 选中文字 (Ctrl+Alt+A)"
                      aria-label="让 AI 处理 PDF 选中文字"
                      aria-haspopup="dialog"
                      aria-keyshortcuts="Control+Alt+A Meta+Alt+A"
                      onClick={() => {
                        openPdfAiSelection(frameRef.current, rotation, onOpenAiSelection);
                        setTextSelMenu(null);
                      }}
                    >
                      <Sparkles size={13} /> AI
                    </button>
                  )}
                  <button
                    type="button"
                    className="pdf-sel-action-btn"
                    title="引用选中文本发起协同评论"
                    onClick={() => {
                      window.dispatchEvent(
                        new CustomEvent('office:anchor-comment', {
                          detail: { text: `[PDF 第 ${pageNumber} 页] ${textSelMenu.text}` },
                        }),
                      );
                      window.getSelection()?.removeAllRanges();
                      setTextSelMenu(null);
                    }}
                  >
                    评论
                  </button>
                  <span className="bubble-sep" />
                </>
              )}
              <button
                type="button"
                className="pdf-sel-action-btn"
                title="复制选中文本"
                onClick={() => {
                  void navigator.clipboard?.writeText(textSelMenu.text);
                  window.getSelection()?.removeAllRanges();
                  setTextSelMenu(null);
                }}
              >
                复制
              </button>
            </div>
          )}

          {/* Aspect-True Vector Annotation Overlay */}
          <svg
            ref={overlayRef}
            className={`pdf-overlay-svg tool-${tool}`}
            style={{ pointerEvents: tool === 'select' ? 'none' : 'auto' }}
            viewBox={`0 0 ${Math.max(1, width)} ${Math.max(1, height)}`}
            onPointerDown={handleOverlayPointerDown}
            onPointerMove={handleOverlayPointerMove}
            onPointerUp={handleOverlayPointerUp}
            onPointerCancel={handleOverlayPointerUp}
          >
            {annotations.map((ann) => {
              const handleErase = (e: React.MouseEvent) => {
                if (tool === 'erase' && canAnnotate) {
                  e.stopPropagation();
                  onDeleteAnnotation(ann.id);
                }
              };
              const isErase = tool === 'erase' && canAnnotate;

              if (ann.type === 'highlight') {
                return (
                  <g key={ann.id} className="pdf-ann-interactive" onClick={handleErase}>
                    {ann.rects.map((rawR, idx) => {
                      const r = canonicalRectToRotated(rawR, rotation);
                      return (
                        <rect
                          key={`${ann.id}-${idx}`}
                          className="pdf-highlight-rect"
                          x={r.x * width}
                          y={r.y * height}
                          width={r.w * width}
                          height={r.h * height}
                          rx={1.5}
                          fill={ann.style.color}
                          fillOpacity={ann.style.opacity}
                          style={{
                            mixBlendMode: 'multiply',
                            cursor: isErase ? 'pointer' : 'inherit',
                          }}
                        />
                      );
                    })}
                  </g>
                );
              }

              if (ann.type === 'underline' || ann.type === 'strikeout') {
                const isStrike = ann.type === 'strikeout';
                const strokeW = Math.max(1.5, 1.8 * visualScale);
                return (
                  <g key={ann.id} className="pdf-ann-interactive" onClick={handleErase}>
                    {ann.rects.map((rawR, idx) => {
                      const r = canonicalRectToRotated(rawR, rotation);
                      const x1 = r.x * width;
                      const x2 = (r.x + r.w) * width;
                      const y = isStrike
                        ? (r.y + r.h * 0.5) * height
                        : (r.y + r.h) * height - 1;
                      return (
                        <g key={`${ann.id}-${idx}`}>
                          <line
                            x1={x1}
                            y1={y}
                            x2={x2}
                            y2={y}
                            stroke={ann.style.color}
                            strokeWidth={strokeW}
                            strokeLinecap="round"
                            strokeOpacity={ann.style.opacity}
                          />
                          {isErase && (
                            <line
                              className="pdf-erase-hit"
                              x1={x1}
                              y1={y}
                              x2={x2}
                              y2={y}
                              stroke="transparent"
                              strokeWidth={Math.max(14, strokeW + 12)}
                            />
                          )}
                        </g>
                      );
                    })}
                  </g>
                );
              }

              if (ann.type === 'ink' && ann.inkPaths) {
                const strokeW = Math.max(1, (ann.style.strokeWidth ?? 2.5) * visualScale);
                return (
                  <g key={ann.id} className="pdf-ann-interactive" onClick={handleErase}>
                    {ann.inkPaths.map((pts, idx) => {
                      const pxPts = pts.map((pt): [number, number] => {
                        const [rx, ry] = canonicalPointToRotated(pt, rotation);
                        return [rx * width, ry * height];
                      });
                      const d = buildSmoothSvgPath(pxPts);
                      return (
                        <g key={`${ann.id}-${idx}`}>
                          <path
                            d={d}
                            fill="none"
                            stroke={ann.style.color}
                            strokeWidth={strokeW}
                            strokeLinecap="round"
                            strokeLinejoin="round"
                            strokeOpacity={ann.style.opacity}
                          />
                          {isErase && (
                            <path
                              className="pdf-erase-hit"
                              d={d}
                              fill="none"
                              stroke="transparent"
                              strokeWidth={Math.max(14, strokeW + 12)}
                              strokeLinecap="round"
                              strokeLinejoin="round"
                            />
                          )}
                        </g>
                      );
                    })}
                  </g>
                );
              }

              if (ann.type === 'rect' && ann.rects[0]) {
                const r = canonicalRectToRotated(ann.rects[0], rotation);
                const strokeW = Math.max(1.2, (ann.style.strokeWidth ?? 2) * visualScale);
                const x = r.x * width;
                const y = r.y * height;
                const rw = r.w * width;
                const rh = r.h * height;
                return (
                  <g key={ann.id} className="pdf-ann-interactive" onClick={handleErase}>
                    <rect
                      x={x}
                      y={y}
                      width={rw}
                      height={rh}
                      fill="none"
                      stroke={ann.style.color}
                      strokeWidth={strokeW}
                      strokeOpacity={ann.style.opacity}
                    />
                    {isErase && (
                      <rect
                        className="pdf-erase-hit"
                        x={x}
                        y={y}
                        width={rw}
                        height={rh}
                        fill="none"
                        stroke="transparent"
                        strokeWidth={Math.max(14, strokeW + 12)}
                      />
                    )}
                  </g>
                );
              }

              if (ann.type === 'stamp' && ann.rects[0]) {
                const r = canonicalRectToRotated(ann.rects[0], rotation);
                const x = r.x * width;
                const y = r.y * height;
                const rw = Math.max(48, r.w * width);
                const rh = Math.max(22, r.h * height);
                const label = ann.content || 'APPROVED';
                return (
                  <g
                    key={ann.id}
                    className="pdf-ann-interactive"
                    onClick={handleErase}
                    style={{ cursor: isErase ? 'pointer' : 'inherit' }}
                  >
                    <rect
                      x={x}
                      y={y}
                      width={rw}
                      height={rh}
                      rx={4}
                      fill="rgba(255,255,255,0.85)"
                      stroke={ann.style.color}
                      strokeWidth={Math.max(1.5, 2 * visualScale)}
                      strokeOpacity={ann.style.opacity}
                    />
                    <text
                      x={x + rw / 2}
                      y={y + rh / 2}
                      textAnchor="middle"
                      dominantBaseline="central"
                      fill={ann.style.color}
                      fontSize={Math.max(10, Math.min(16, rh * 0.48))}
                      fontWeight={700}
                    >
                      {label}
                    </text>
                  </g>
                );
              }

              return null;
            })}

            <rect
              ref={draftRectElRef}
              style={{ display: 'none', mixBlendMode: 'multiply' }}
              fill={highlightColor}
              fillOpacity={0.38}
              stroke="#CA8A04"
              strokeWidth={1.2}
            />
            <path
              ref={draftInkElRef}
              style={{ display: 'none' }}
              fill="none"
              stroke={inkColor}
              strokeWidth={Math.max(1, inkWidth * visualScale)}
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>

          {/* Collapsible / Editable / Draggable Sticky Notes */}
          {annotations
            .filter((a) => a.type === 'freetext' && a.rects[0])
            .map((ann) => (
              <PdfStickyNoteItem
                key={ann.id}
                ann={ann}
                rotation={rotation}
                pageWidth={width}
                pageHeight={height}
                tool={tool}
                canAnnotate={canAnnotate}
                onUpsert={onUpsertAnnotation}
                onDelete={onDeleteAnnotation}
              />
            ))}

          {pendingNote && (
            <div
              className="pdf-note-popover"
              style={{
                left: `${Math.min(72, pendingNote.x * 100)}%`,
                top: `${Math.min(82, pendingNote.y * 100)}%`,
              }}
              onClick={(e) => e.stopPropagation()}
            >
              <textarea
                autoFocus
                rows={2}
                placeholder="输入协同批注内容（Ctrl+Enter 提交，Esc 取消）..."
                value={pendingNote.text}
                onChange={(e) => setPendingNote({ ...pendingNote, text: e.target.value })}
                onKeyDown={(e) => {
                  if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                    e.preventDefault();
                    commitPendingNote();
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    setPendingNote(null);
                  }
                }}
              />
              <div className="pdf-note-popover-actions">
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  onClick={() => setPendingNote(null)}
                >
                  取消
                </button>
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  onClick={commitPendingNote}
                >
                  添加批注
                </button>
              </div>
            </div>
          )}
        </>
      ) : (
        <div className="pdf-page-skeleton">第 {pageNumber} 页</div>
      )}
    </div>
  );
});

// ============================================================================
// Main Acrobat-Grade PDF Reader & Collaborative Annotator
// ============================================================================

function PdfAnnotatorPaneImpl({
  ydoc,
  docId,
  docTitle,
  baseAssetId,
  pdfUrlOverride,
  role,
  canAnnotate,
  canReplaceBase,
  allowDownload = true,
  allowPrint = true,
  userId,
  userName,
  userColor,
  onPdfReplaced,
  onRegisterPrintProvider,
  onOpenPrintPreview,
  onOpenAiSelection,
  onNotify,
  isActiveView = true,
}: PdfAnnotatorPaneProps) {
  const pdfModel = useMemo(() => new PdfYjsModel(ydoc), [ydoc]);
  const openAiSelection = !IS_DEMO_MODE && canAnnotate ? onOpenAiSelection : undefined;

  // Document-scoped GPU bitmap cache & concurrency-limited render queues
  const bitmapCacheRef = useRef<PdfBitmapCache>(new PdfBitmapCache());
  const pageRenderQueueRef = useRef<RenderQueue>(new RenderQueue(2));
  const thumbRenderQueueRef = useRef<RenderQueue>(new RenderQueue(2));

  const [pdfProxy, setPdfProxy] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [loadState, setLoadState] = useState<'loading' | 'ready' | 'password' | 'error'>('loading');
  const [loadProgress, setLoadProgress] = useState<number | null>(null);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [passwordInput, setPasswordInput] = useState('');
  const [pdfPassword, setPdfPassword] = useState<string | undefined>(undefined);
  const [reloadNonce, setReloadNonce] = useState(0);

  const [numPages, setNumPages] = useState(1);
  const [pageNumber, setPageNumber] = useState(1);
  const [pageInputDraft, setPageInputDraft] = useState('1');

  // Separated visualScale (instant 60fps CSS) vs committedScale (debounced HiDPI render)
  const [visualScale, setVisualScale] = useState(1.0);
  const [committedScale, setCommittedScale] = useState(1.0);
  const [fitMode, setFitMode] = useState<FitMode>('custom');
  const [rotation, setRotation] = useState<0 | 90 | 180 | 270>(() => pdfModel.getRotation());
  const [viewMode, setViewMode] = useState<'continuous' | 'single'>('continuous');
  const [invertReading, setInvertReading] = useState(false);

  const [sidebarOpen, setSidebarOpen] = useState(
    () => (typeof window !== 'undefined' ? window.innerWidth >= 1360 : true),
  );
  const [sidebarTab, setSidebarTab] = useState<SidebarTab>('thumbs');
  const [outline, setOutline] = useState<PdfOutlineItem[]>([]);
  const [basePageSize, setBasePageSize] = useState<PageIntrinsicMetric>({
    width: 595,
    height: 842,
    rotate: 0,
  });
  const [pageMetrics, setPageMetrics] = useState<Map<number, PageIntrinsicMetric>>(
    () => new Map(),
  );

  // Annotation tools
  const [tool, setTool] = useState<ToolMode>('select');
  const [highlightColor, setHighlightColor] = useState('#FACC15');
  const [inkColor, setInkColor] = useState(() => userColor || '#EF4444');
  const [inkWidth, setInkWidth] = useState(2.5);
  const [allAnnotations, setAllAnnotations] = useState<PdfAnnotationData[]>([]);
  const [canUndo, setCanUndo] = useState(false);
  const [canRedo, setCanRedo] = useState(false);

  const [uploading, setUploading] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [exportMenuOpen, setExportMenuOpen] = useState(false);

  // Space + Drag Hand Pan state
  const [isSpacePanning, setIsSpacePanning] = useState(false);
  const [isDraggingPan, setIsDraggingPan] = useState(false);
  const panDragRef = useRef<{
    pointerId: number;
    startX: number;
    startY: number;
    startScrollLeft: number;
    startScrollTop: number;
  } | null>(null);

  // Cross-page exact per-match search
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [searchCaseSensitive, setSearchCaseSensitive] = useState(false);
  const [searchMatches, setSearchMatches] = useState<SearchMatch[]>([]);
  const [currentMatchIndex, setCurrentMatchIndex] = useState(0);
  const [searching, setSearching] = useState(false);

  const stageRef = useRef<HTMLDivElement | null>(null);
  const thumbListRef = useRef<HTMLDivElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const exportMenuRef = useRef<HTMLDivElement | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const pageElsRef = useRef<Map<number, HTMLDivElement>>(new Map());
  const textIndexCacheRef = useRef<Map<number, PageTextIndex>>(new Map());
  const pageSearchRangesRef = useRef<Map<number, { all: Range[]; active: Range | null }>>(
    new Map(),
  );
  const undoManagerRef = useRef<Y.UndoManager | null>(null);

  // Shared IntersectionObservers (2 total instead of 2*N)
  const stageObserverRef = useRef<IntersectionObserver | null>(null);
  const stageObserverCallbacksRef = useRef<Map<Element, (inView: boolean) => void>>(new Map());
  const thumbObserverRef = useRef<IntersectionObserver | null>(null);
  const thumbObserverCallbacksRef = useRef<Map<Element, (inView: boolean) => void>>(new Map());

  const zoomCommitTimerRef = useRef<number | null>(null);
  const printCleanupsRef = useRef<Set<() => void>>(new Set());
  const pendingZoomAnchorRef = useRef<{
    contentX: number;
    contentY: number;
    cursorX: number;
    cursorY: number;
    ratio: number;
  } | null>(null);

  const pageNumberRef = useRef(pageNumber);
  pageNumberRef.current = pageNumber;
  const visualScaleRef = useRef(visualScale);
  visualScaleRef.current = visualScale;
  const docTitleRef = useRef(docTitle);
  docTitleRef.current = docTitle;
  const basePageSizeRef = useRef(basePageSize);
  basePageSizeRef.current = basePageSize;

  // Keep editable page input synced with current pageNumber
  useEffect(() => {
    setPageInputDraft(String(pageNumber));
  }, [pageNumber]);

  // Close export dropdown on outside click
  useEffect(() => {
    if (!exportMenuOpen) return;
    const onPointerDown = (e: MouseEvent) => {
      if (exportMenuRef.current && !exportMenuRef.current.contains(e.target as Node)) {
        setExportMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', onPointerDown);
    return () => window.removeEventListener('mousedown', onPointerDown);
  }, [exportMenuOpen]);

  // Dispose LRU ImageBitmap cache, print iframes & CSS Highlights on unmount
  useEffect(() => {
    return () => {
      bitmapCacheRef.current.clear();
      if (zoomCommitTimerRef.current !== null) window.clearTimeout(zoomCommitTimerRef.current);
      for (const fn of printCleanupsRef.current) {
        try {
          fn();
        } catch {}
      }
      printCleanupsRef.current.clear();
      const hl = getCssHighlights();
      hl?.delete('pdf-search');
      hl?.delete('pdf-search-active');
    };
  }, []);

  const registerPageEl = useCallback((pNum: number, el: HTMLDivElement | null) => {
    if (el) pageElsRef.current.set(pNum, el);
    else pageElsRef.current.delete(pNum);
  }, []);

  // Shared Stage IntersectionObserver
  useEffect(() => {
    const root = stageRef.current;
    if (!root) return;
    const io = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const cb = stageObserverCallbacksRef.current.get(entry.target);
          cb?.(entry.isIntersecting);
        }
      },
      { root, rootMargin: '950px 0px' },
    );
    stageObserverRef.current = io;
    for (const el of stageObserverCallbacksRef.current.keys()) {
      io.observe(el);
    }
    return () => {
      io.disconnect();
      stageObserverRef.current = null;
    };
  }, [viewMode, pdfProxy]);

  const observeStage = useCallback((el: Element, cb: (inView: boolean) => void) => {
    stageObserverCallbacksRef.current.set(el, cb);
    stageObserverRef.current?.observe(el);
    return () => {
      stageObserverCallbacksRef.current.delete(el);
      stageObserverRef.current?.unobserve(el);
    };
  }, []);

  // Shared Thumbnail IntersectionObserver
  useEffect(() => {
    if (!sidebarOpen || sidebarTab !== 'thumbs' || !thumbListRef.current) return;
    const root = thumbListRef.current;
    const io = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const cb = thumbObserverCallbacksRef.current.get(entry.target);
          cb?.(entry.isIntersecting);
        }
      },
      { root, rootMargin: '260px 0px' },
    );
    thumbObserverRef.current = io;
    for (const el of thumbObserverCallbacksRef.current.keys()) {
      io.observe(el);
    }
    return () => {
      io.disconnect();
      thumbObserverRef.current = null;
    };
  }, [sidebarOpen, sidebarTab, pdfProxy]);

  const observeThumb = useCallback((el: Element, cb: (inView: boolean) => void) => {
    thumbObserverCallbacksRef.current.set(el, cb);
    thumbObserverRef.current?.observe(el);
    return () => {
      thumbObserverCallbacksRef.current.delete(el);
      thumbObserverRef.current?.unobserve(el);
    };
  }, []);

  // Report per-page true intrinsic metric only when different from stored value, compensating scrollTop for mixed-aspect pages
  const rotationRef = useRef(rotation);
  rotationRef.current = rotation;

  const handleReportMetric = useCallback((pNum: number, metric: PageIntrinsicMetric) => {
    setPageMetrics((prev) => {
      const existing = prev.get(pNum);
      if (
        existing &&
        existing.width === metric.width &&
        existing.height === metric.height &&
        existing.rotate === metric.rotate
      ) {
        return prev;
      }
      const def = basePageSizeRef.current;
      if (
        !existing &&
        metric.width === def.width &&
        metric.height === def.height &&
        metric.rotate === def.rotate
      ) {
        return prev;
      }
      // If a page above the current scroll position changes height, compensate scrollTop so view stays anchored
      const stage = stageRef.current;
      if (stage && pNum < pageNumberRef.current) {
        const prevM = existing ?? def;
        const rot90 = rotationRef.current % 180 !== 0;
        const oldH = Math.floor((rot90 ? prevM.width : prevM.height) * visualScaleRef.current);
        const newH = Math.floor((rot90 ? metric.width : metric.height) * visualScaleRef.current);
        const deltaH = newH - oldH;
        if (Math.abs(deltaH) >= 2 && stage.scrollTop > 0) {
          requestAnimationFrame(() => {
            if (stageRef.current) {
              stageRef.current.scrollTop = Math.max(0, stageRef.current.scrollTop + deltaH);
            }
          });
        }
      }
      const next = new Map(prev);
      next.set(pNum, metric);
      return next;
    });
  }, []);

  // Coordinate CSS Custom Highlights across visible pages
  const syncCssSearchHighlights = useCallback(() => {
    const hl = getCssHighlights();
    if (!hl) return;
    const allRanges: Range[] = [];
    let activeRange: Range | null = null;
    for (const entry of pageSearchRangesRef.current.values()) {
      for (const r of entry.all) allRanges.push(r);
      if (entry.active) activeRange = entry.active;
    }
    if (allRanges.length > 0) {
      hl.set('pdf-search', createCssHighlight(allRanges));
    } else {
      hl.delete('pdf-search');
    }
    if (activeRange) {
      hl.set('pdf-search-active', createCssHighlight([activeRange]));
    } else {
      hl.delete('pdf-search-active');
    }
  }, []);

  const handleReportSearchRanges = useCallback(
    (pNum: number, allRanges: Range[], activeRange: Range | null) => {
      if (allRanges.length === 0 && !activeRange) {
        pageSearchRangesRef.current.delete(pNum);
      } else {
        pageSearchRangesRef.current.set(pNum, { all: allRanges, active: activeRange });
      }
      syncCssSearchHighlights();
    },
    [syncCssSearchHighlights],
  );

  // Instant scale helper (used by discrete buttons & Fit modes)
  const applyImmediateScale = useCallback((next: number, nextFit: FitMode = 'custom') => {
    const clamped = clampScale(next);
    if (zoomCommitTimerRef.current !== null) {
      window.clearTimeout(zoomCommitTimerRef.current);
      zoomCommitTimerRef.current = null;
    }
    setFitMode(nextFit);
    setVisualScale(clamped);
    setCommittedScale(clamped);
  }, []);

  const effectivePdfUrl = pdfUrlOverride || (baseAssetId ? `/api/assets/${baseAssetId}` : null);

  // Reset cached unlock password when switching to a different PDF asset/URL
  useEffect(() => {
    setPdfPassword(undefined);
    setPasswordInput('');
  }, [baseAssetId, pdfUrlOverride]);

  // Load PDF with true progressive 206 Range streaming + offline CJK CMaps/StandardFonts/WASM/ICCs
  useEffect(() => {
    if (!effectivePdfUrl && !baseAssetId) {
      setLoadState('error');
      setLoadError('当前 PDF 文档尚未关联底图文件，请点击右上角「替换 PDF」上传。');
      return;
    }
    bitmapCacheRef.current.clear();
    textIndexCacheRef.current.clear();
    pageSearchRangesRef.current.clear();
    syncCssSearchHighlights();
    setPageMetrics(new Map());

    let cancelled = false;
    let activeTask: pdfjsLib.PDFDocumentLoadingTask | null = null;
    let loadedDoc: pdfjsLib.PDFDocumentProxy | null = null;
    setPdfProxy(null);
    setLoadState('loading');
    setLoadProgress(0);
    setLoadError(null);

    const assetBase = new URL(
      'pdfjs-assets/',
      new URL(import.meta.env.BASE_URL || '/', window.location.href),
    ).toString();
    const commonPdfOpts = {
      cMapUrl: `${assetBase}cmaps/`,
      cMapPacked: true,
      standardFontDataUrl: `${assetBase}standard_fonts/`,
      wasmUrl: `${assetBase}wasm/`,
      iccUrl: `${assetBase}iccs/`,
      useSystemFonts: true,
      canvasMaxAreaInBytes: MAX_CANVAS_PIXELS * 4,
      enableHWA: true,
      password: pdfPassword,
    };

    const loadDoc = async () => {
      if (pdfUrlOverride) {
        activeTask = pdfjsLib.getDocument({
          ...commonPdfOpts,
          url: pdfUrlOverride,
          disableStream: true,
          disableAutoFetch: true,
          rangeChunkSize: 262144,
        });
      } else if (IS_DEMO_MODE && baseAssetId) {
        const bytes = await loadDemoAssetBytes(baseAssetId);
        if (cancelled) return;
        activeTask = pdfjsLib.getDocument({
          ...commonPdfOpts,
          data: bytes.slice(),
        });
      } else if (effectivePdfUrl) {
        activeTask = pdfjsLib.getDocument({
          ...commonPdfOpts,
          url: effectivePdfUrl,
          disableStream: true,
          disableAutoFetch: true,
          rangeChunkSize: 262144,
        });
      } else {
        return;
      }

      activeTask.onProgress = ({ loaded, total }: { loaded: number; total: number }) => {
        if (cancelled) return;
        if (total > 0) {
          setLoadProgress(Math.max(4, Math.min(100, Math.round((loaded / total) * 100))));
        } else {
          setLoadProgress(-1); // indeterminate
        }
      };

      const doc = await activeTask.promise;
      loadedDoc = doc;
      if (cancelled) return;
      if (!doc.numPages || doc.numPages < 1) {
        setLoadState('error');
        setLoadProgress(null);
        setLoadError('该 PDF 文档不包含任何可渲染页面（0 页），请确认原文件完整无损。');
        return;
      }
      setPdfProxy(doc);
      setLoadState('ready');
      setLoadProgress(null);
      setNumPages(doc.numPages);
      setPageNumber(1);

      try {
        const p1 = await doc.getPage(1);
        const rot1 = normalizePdfRotation(p1.rotate || 0);
        const vp1 = p1.getViewport({ scale: 1, rotation: rot1 });
        if (!cancelled) {
          const metric1: PageIntrinsicMetric = {
            width: Math.max(1, Math.floor(vp1.width)),
            height: Math.max(1, Math.floor(vp1.height)),
            rotate: rot1,
          };
          setBasePageSize(metric1);
          const stageW = stageRef.current?.clientWidth ?? 0;
          if (stageW > 120 && metric1.width > 0) {
            const fitted = clampScale(Math.max(MIN_SCALE, Math.min(1.2, (stageW - 64) / metric1.width)));
            setVisualScale(fitted);
            setCommittedScale(fitted);
          }
        }
      } catch {}

      try {
        const rawOutline = await doc.getOutline();
        if (rawOutline && rawOutline.length > 0 && !cancelled) {
          const flat: PdfOutlineItem[] = [];
          const walk = async (items: any[], level: number) => {
            for (const item of items) {
              let targetPage = 1;
              try {
                const dest =
                  typeof item.dest === 'string'
                    ? await doc.getDestination(item.dest)
                    : item.dest;
                if (Array.isArray(dest) && dest[0]) {
                  const idx = await doc.getPageIndex(dest[0]);
                  targetPage = idx + 1;
                }
              } catch {}
              flat.push({ title: item.title || '未命名章节', pageNumber: targetPage, level });
              if (item.items?.length) await walk(item.items, level + 1);
            }
          };
          await walk(rawOutline, 0);
          if (!cancelled) setOutline(flat);
        } else if (!cancelled) {
          setOutline([]);
        }
      } catch {
        if (!cancelled) setOutline([]);
      }
    };

    void loadDoc().catch((err: any) => {
      if (cancelled) return;
      setLoadProgress(null);
      console.error('[pdfjs] load error:', err);
      if (err?.name === 'PasswordException') {
        setLoadState('password');
        setLoadError(
          err?.code === 2 ? '打开密码不正确，请重新输入' : '该 PDF 已加密，请输入打开密码',
        );
      } else {
        setLoadState('error');
        setLoadError(err?.message || 'PDF 加载失败，请检查文件是否完整或网络是否通畅');
      }
    });

    return () => {
      cancelled = true;
      bitmapCacheRef.current.clear();
      textIndexCacheRef.current.clear();
      pageSearchRangesRef.current.clear();
      syncCssSearchHighlights();
      if (loadedDoc) void loadedDoc.cleanup().catch(() => {});
      if (activeTask) void activeTask.destroy();
    };
  }, [baseAssetId, pdfUrlOverride, effectivePdfUrl, pdfPassword, reloadNonce, syncCssSearchHighlights]);

  // Idle pre-render adjacent pages (pageNumber ± 1) into LRU ImageBitmap cache
  useEffect(() => {
    if (!pdfProxy || loadState !== 'ready' || numPages <= 1) return;
    const candidates = [pageNumber + 1, pageNumber - 1].filter(
      (p) => p >= 1 && p <= numPages,
    );
    if (candidates.length === 0) return;

    const ac = new AbortController();
    const runPrefetch = () => {
      for (let i = 0; i < candidates.length; i++) {
        const targetPage = candidates[i];
        void pageRenderQueueRef.current.schedule(1000 + i, ac.signal, async () => {
          if (ac.signal.aborted) return;
          const page = await pdfProxy.getPage(targetPage);
          if (ac.signal.aborted) return;
          const intrinsicRot = normalizePdfRotation(page.rotate || 0);
          const effectiveRot = normalizePdfRotation(intrinsicRot + rotation);
          const cssVp = page.getViewport({ scale: committedScale, rotation: effectiveRot });
          const { dpr, pixelW, pixelH } = computeHiDpiParams(cssVp.width, cssVp.height, 3);
          const cacheKey = makeBitmapCacheKey(targetPage, effectiveRot, committedScale, dpr);
          if (bitmapCacheRef.current.has(cacheKey)) return;

          const offscreen = document.createElement('canvas');
          offscreen.width = pixelW;
          offscreen.height = pixelH;
          const offCtx = offscreen.getContext('2d', { alpha: false });
          if (!offCtx) {
            offscreen.width = 0;
            offscreen.height = 0;
            return;
          }
          offCtx.fillStyle = '#ffffff';
          offCtx.fillRect(0, 0, pixelW, pixelH);
          const task = page.render({
            canvasContext: offCtx,
            canvas: offscreen,
            viewport: cssVp,
            transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
          });
          const onAbort = () => task.cancel();
          ac.signal.addEventListener('abort', onAbort, { once: true });
          try {
            await task.promise;
            if (!ac.signal.aborted && typeof createImageBitmap === 'function') {
              const bitmap = await createImageBitmap(offscreen);
              if (ac.signal.aborted) {
                bitmap.close();
              } else {
                bitmapCacheRef.current.set(cacheKey, {
                  bitmap,
                  width: pixelW,
                  height: pixelH,
                  pixels: pixelW * pixelH,
                });
              }
            }
          } catch {
            // Cancelled or skipped cleanly
          } finally {
            ac.signal.removeEventListener('abort', onAbort);
            offscreen.width = 0;
            offscreen.height = 0;
          }
        });
      }
    };

    const win = window as unknown as {
      requestIdleCallback?: (cb: () => void, opts?: { timeout: number }) => number;
      cancelIdleCallback?: (id: number) => void;
    };
    let idleId: number | null = null;
    let timerId: number | null = null;
    if (typeof win.requestIdleCallback === 'function') {
      idleId = win.requestIdleCallback(runPrefetch, { timeout: 600 });
    } else {
      timerId = window.setTimeout(runPrefetch, 140);
    }

    return () => {
      ac.abort();
      if (idleId !== null && typeof win.cancelIdleCallback === 'function') {
        win.cancelIdleCallback(idleId);
      }
      if (timerId !== null) window.clearTimeout(timerId);
    };
  }, [pdfProxy, loadState, numPages, pageNumber, committedScale, rotation]);

  // Observe Yjs pdfLayers + reactive Y.UndoManager scoped strictly to `annotations` map
  useEffect(() => {
    const layers = ydoc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
    let um: Y.UndoManager | null = null;

    const syncUndoState = () => {
      setCanUndo(Boolean(um && um.undoStack.length > 0));
      setCanRedo(Boolean(um && um.redoStack.length > 0));
    };

    const attachUndoManagerIfReady = () => {
      if (um) return;
      let annotationsMap = layers.get('annotations') as Y.Map<PdfAnnotationData> | undefined;
      if (!(annotationsMap instanceof Y.Map)) {
        if (!canAnnotate) return;
        ydoc.transact(() => {
          if (!(layers.get('annotations') instanceof Y.Map)) {
            layers.set('annotations', new Y.Map<PdfAnnotationData>());
          }
        }, 'system-init');
        annotationsMap = layers.get('annotations') as Y.Map<PdfAnnotationData> | undefined;
      }
      if (annotationsMap instanceof Y.Map) {
        um = new Y.UndoManager(annotationsMap, {
          trackedOrigins: new Set(['local-pdf', 'local-smart-transform']),
        });
        um.on('stack-item-added', syncUndoState);
        um.on('stack-item-popped', syncUndoState);
        um.on('stack-cleared', syncUndoState);
        undoManagerRef.current = um;
        syncUndoState();
      }
    };

    const refresh = () => {
      attachUndoManagerIfReady();
      setAllAnnotations(pdfModel.listAnnotations());
      const syncedRot = pdfModel.getRotation();
      setRotation((prev) => (prev === syncedRot ? prev : syncedRot));
    };

    refresh();
    layers.observeDeep(refresh);
    return () => {
      layers.unobserveDeep(refresh);
      if (um) {
        um.off('stack-item-added', syncUndoState);
        um.off('stack-item-popped', syncUndoState);
        um.off('stack-cleared', syncUndoState);
        um.destroy();
      }
      undoManagerRef.current = null;
      setCanUndo(false);
      setCanRedo(false);
    };
  }, [ydoc, pdfModel, canAnnotate]);

  const annotationsByPage = useMemo(() => {
    const map = new Map<number, PdfAnnotationData[]>();
    for (const ann of allAnnotations) {
      const list = map.get(ann.pageNumber);
      if (list) list.push(ann);
      else map.set(ann.pageNumber, [ann]);
    }
    return map;
  }, [allAnnotations]);

  // Precompute exact per-page CSS dimensions & cumulative Y offsets for O(log N) scroll tracking
  const pageLayout = useMemo(() => {
    const widths = new Float64Array(numPages);
    const heights = new Float64Array(numPages);
    const offsets = new Float64Array(numPages);
    const rotated = rotation % 180 !== 0;
    let yCursor = STAGE_PAD_TOP;

    for (let i = 0; i < numPages; i++) {
      const m = pageMetrics.get(i + 1) ?? basePageSize;
      const baseW = rotated ? m.height : m.width;
      const baseH = rotated ? m.width : m.height;
      const w = Math.max(1, Math.floor(baseW * visualScale));
      const h = Math.max(1, Math.floor(baseH * visualScale));
      widths[i] = w;
      heights[i] = h;
      offsets[i] = yCursor;
      yCursor += h + PAGE_GAP;
    }
    return { widths, heights, offsets };
  }, [numPages, pageMetrics, basePageSize, visualScale, rotation]);

  const pageLayoutRef = useRef(pageLayout);
  pageLayoutRef.current = pageLayout;

  // Apply cursor-anchored scroll adjustment immediately after visualScale DOM resize
  useLayoutEffect(() => {
    const anchor = pendingZoomAnchorRef.current;
    const stage = stageRef.current;
    if (!anchor || !stage) return;
    pendingZoomAnchorRef.current = null;
    stage.scrollLeft = Math.max(0, anchor.contentX * anchor.ratio - anchor.cursorX);
    stage.scrollTop = Math.max(0, anchor.contentY * anchor.ratio - anchor.cursorY);
  }, [visualScale]);

  const jumpToPage = useCallback(
    (target: number) => {
      const clamped = Math.max(1, Math.min(numPages, Math.floor(target)));
      setPageNumber(clamped);
      if (viewMode === 'continuous' && stageRef.current) {
        const el = pageElsRef.current.get(clamped);
        if (el) {
          stageRef.current.scrollTo({
            top: Math.max(0, el.offsetTop - 16),
            behavior: 'smooth',
          });
        } else {
          const offset = pageLayoutRef.current.offsets[clamped - 1] ?? 0;
          stageRef.current.scrollTo({
            top: Math.max(0, offset - 16),
            behavior: 'smooth',
          });
        }
      }
    },
    [numPages, viewMode],
  );

  // Auto-scroll active thumbnail card into view in sidebar
  useEffect(() => {
    if (!sidebarOpen || sidebarTab !== 'thumbs' || !thumbListRef.current) return;
    const activeThumb = thumbListRef.current.querySelector(
      `[data-thumb-page="${pageNumber}"]`,
    ) as HTMLElement | null;
    activeThumb?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }, [pageNumber, sidebarOpen, sidebarTab]);

  // O(log N) binary search over cumulative page offsets while scrolling (zero getBoundingClientRect!)
  useEffect(() => {
    if (viewMode !== 'continuous' || !stageRef.current) return;
    const stage = stageRef.current;
    let rafId: number | null = null;

    const onScroll = () => {
      if (rafId !== null) return;
      rafId = requestAnimationFrame(() => {
        rafId = null;
        const { offsets, heights } = pageLayoutRef.current;
        if (offsets.length === 0) return;
        const probeY = stage.scrollTop + Math.min(140, stage.clientHeight * 0.28);
        let lo = 0;
        let hi = offsets.length - 1;
        while (lo < hi) {
          const mid = (lo + hi + 1) >> 1;
          if (offsets[mid] <= probeY) lo = mid;
          else hi = mid - 1;
        }
        if (lo + 1 < offsets.length && probeY > offsets[lo] + heights[lo] * 0.65) {
          lo += 1;
        }
        const bestPage = lo + 1;
        setPageNumber((prev) => (prev === bestPage ? prev : bestPage));
      });
    };

    stage.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      stage.removeEventListener('scroll', onScroll);
      if (rafId !== null) cancelAnimationFrame(rafId);
    };
  }, [viewMode]);

  // Fit-Width & Fit-Page calculation + ResizeObserver
  const computeFittedScale = useCallback(
    (mode: 'width' | 'page'): number | null => {
      const stage = stageRef.current;
      if (!stage) return null;
      const metric = pageMetrics.get(pageNumberRef.current) ?? basePageSize;
      const rotated = rotation % 180 !== 0;
      const natW = Math.max(1, rotated ? metric.height : metric.width);
      const natH = Math.max(1, rotated ? metric.width : metric.height);
      const availW = Math.max(280, stage.clientWidth - 64);
      const availH = Math.max(280, stage.clientHeight - 48);
      if (mode === 'width') {
        return clampScale(availW / natW);
      }
      return clampScale(Math.min(availW / natW, availH / natH));
    },
    [pageMetrics, basePageSize, rotation],
  );

  const handleFitWidth = useCallback(() => {
    const next = computeFittedScale('width');
    if (next !== null) applyImmediateScale(next, 'width');
  }, [computeFittedScale, applyImmediateScale]);

  const handleFitPage = useCallback(() => {
    const next = computeFittedScale('page');
    if (next !== null) applyImmediateScale(next, 'page');
  }, [computeFittedScale, applyImmediateScale]);

  useEffect(() => {
    if (fitMode === 'custom' || !stageRef.current) return;
    const stage = stageRef.current;
    let timer: number | null = null;
    const ro = new ResizeObserver(() => {
      if (timer !== null) window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        const next = computeFittedScale(fitMode);
        if (next !== null) {
          setVisualScale(next);
          setCommittedScale(next);
        }
      }, 90);
    });
    ro.observe(stage);
    return () => {
      ro.disconnect();
      if (timer !== null) window.clearTimeout(timer);
    };
  }, [fitMode, computeFittedScale]);

  // Smooth exponential Ctrl+Wheel zoom anchored to cursor + 120ms debounced HiDPI commit
  useEffect(() => {
    const stage = stageRef.current;
    if (!stage) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const prev = visualScaleRef.current;
      const clampedDy = Math.max(-120, Math.min(120, e.deltaY));
      const next = clampScale(prev * Math.exp(-clampedDy * 0.0022));
      if (Math.abs(next - prev) < 0.001) return;

      const stageRect = stage.getBoundingClientRect();
      const cursorX = e.clientX - stageRect.left;
      const cursorY = e.clientY - stageRect.top;
      pendingZoomAnchorRef.current = {
        contentX: stage.scrollLeft + cursorX,
        contentY: stage.scrollTop + cursorY,
        cursorX,
        cursorY,
        ratio: next / prev,
      };

      setFitMode('custom');
      setVisualScale(next);
      if (zoomCommitTimerRef.current !== null) {
        window.clearTimeout(zoomCommitTimerRef.current);
      }
      zoomCommitTimerRef.current = window.setTimeout(() => {
        zoomCommitTimerRef.current = null;
        setCommittedScale(next);
      }, 120);
    };
    stage.addEventListener('wheel', onWheel, { passive: false });
    return () => stage.removeEventListener('wheel', onWheel);
  }, []);

  // Space + Drag Hand Pan handlers (strictly gated on isActiveView!)
  useEffect(() => {
    if (!isActiveView) {
      setIsSpacePanning(false);
      setIsDraggingPan(false);
      panDragRef.current = null;
      return;
    }
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.code === 'Space' && !e.repeat && !isTyping(e.target)) {
        if (e.target instanceof Element && e.target.closest('button, a, [role="button"]')) return;
        if (document.querySelector('.modal-backdrop')) return;
        e.preventDefault();
        setIsSpacePanning(true);
      }
    };
    const onKeyUp = (e: KeyboardEvent) => {
      if (e.code === 'Space') {
        setIsSpacePanning(false);
        setIsDraggingPan(false);
        panDragRef.current = null;
      }
    };
    const onBlur = () => {
      setIsSpacePanning(false);
      setIsDraggingPan(false);
      panDragRef.current = null;
    };
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('keyup', onKeyUp);
    window.addEventListener('blur', onBlur);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('keyup', onKeyUp);
      window.removeEventListener('blur', onBlur);
    };
  }, [isActiveView]);

  const handleStagePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!isSpacePanning || !stageRef.current) return;
    e.preventDefault();
    e.currentTarget.setPointerCapture(e.pointerId);
    panDragRef.current = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      startScrollLeft: stageRef.current.scrollLeft,
      startScrollTop: stageRef.current.scrollTop,
    };
    setIsDraggingPan(true);
  };

  const handleStagePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const st = panDragRef.current;
    if (!st || st.pointerId !== e.pointerId || !stageRef.current) return;
    stageRef.current.scrollLeft = st.startScrollLeft - (e.clientX - st.startX);
    stageRef.current.scrollTop = st.startScrollTop - (e.clientY - st.startY);
  };

  const handleStagePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    if (panDragRef.current?.pointerId === e.pointerId) {
      panDragRef.current = null;
      setIsDraggingPan(false);
    }
  };

  // Progressive Cross-Page Per-Match Search (CJK-aware, case toggle)
  useEffect(() => {
    if (!searchOpen || !pdfProxy || !searchQuery.trim()) {
      setSearchMatches([]);
      setCurrentMatchIndex(0);
      setSearching(false);
      return;
    }
    let cancelled = false;
    const rawNeedle = searchQuery.trim();
    const needle = searchCaseSensitive ? rawNeedle : rawNeedle.toLowerCase();

    const timer = window.setTimeout(async () => {
      setSearching(true);
      const accumulated: SearchMatch[] = [];
      let jumpedToFirst = false;

      for (let p = 1; p <= pdfProxy.numPages; p++) {
        if (cancelled) return;
        let idx = textIndexCacheRef.current.get(p);
        if (!idx) {
          try {
            const page = await pdfProxy.getPage(p);
            const tc = await page.getTextContent();
            const strings: string[] = [];
            for (const it of tc.items as Array<{ str?: string }>) {
              if (typeof it.str === 'string') strings.push(it.str);
            }
            idx = buildPageTextIndex(strings);
            textIndexCacheRef.current.set(p, idx);
          } catch {
            idx = { fullText: '', spans: [] };
          }
        }

        const haystack = searchCaseSensitive ? idx.fullText : idx.fullText.toLowerCase();
        let pos = 0;
        let pageHitCount = 0;
        while (pos <= haystack.length - needle.length) {
          const found = haystack.indexOf(needle, pos);
          if (found === -1) break;
          const end = found + needle.length;
          accumulated.push({
            id: `m-${p}-${found}-${end}`,
            pageNumber: p,
            start: found,
            end,
            snippet: idx.fullText.slice(Math.max(0, found - 16), Math.min(idx.fullText.length, end + 24)),
          });
          pageHitCount++;
          pos = Math.max(found + 1, end);
        }

        // Stream matches progressively every batch or on first hit
        if (pageHitCount > 0 || p % 8 === 0 || p === pdfProxy.numPages) {
          if (cancelled) return;
          const snapshot = accumulated.slice();
          setSearchMatches(snapshot);
          if (!jumpedToFirst && snapshot.length > 0) {
            jumpedToFirst = true;
            setCurrentMatchIndex(0);
            jumpToPage(snapshot[0].pageNumber);
          }
        }
      }

      if (!cancelled) {
        setSearchMatches(accumulated);
        if (accumulated.length === 0) setCurrentMatchIndex(0);
        setSearching(false);
      }
    }, 180);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [searchOpen, searchQuery, searchCaseSensitive, pdfProxy, jumpToPage]);

  const matchesByPage = useMemo(() => {
    const map = new Map<number, SearchMatch[]>();
    for (const m of searchMatches) {
      const list = map.get(m.pageNumber);
      if (list) list.push(m);
      else map.set(m.pageNumber, [m]);
    }
    return map;
  }, [searchMatches]);

  const activeSearchMatch =
    searchOpen && searchMatches.length > 0
      ? searchMatches[Math.min(currentMatchIndex, searchMatches.length - 1)]
      : null;

  const navigateSearchMatch = useCallback(
    (delta: 1 | -1) => {
      if (searchMatches.length === 0) return;
      const next = (currentMatchIndex + delta + searchMatches.length) % searchMatches.length;
      setCurrentMatchIndex(next);
      const target = searchMatches[next];
      if (target) jumpToPage(target.pageNumber);
    },
    [searchMatches, currentMatchIndex, jumpToPage],
  );

  // Helpers to acquire PDF bytes (prefer pdfProxy.getData() before network fallback!)
  const fetchVerifiedPdfBytes = useCallback(async (): Promise<Uint8Array> => {
    if (pdfUrlOverride) {
      const res = await fetch(pdfUrlOverride);
      if (!res.ok) throw new Error(`拉取原始 PDF 失败（HTTP ${res.status}）`);
      return new Uint8Array(await res.arrayBuffer());
    }
    if (IS_DEMO_MODE && baseAssetId) {
      return (await loadDemoAssetBytes(baseAssetId)).slice();
    }
    if (!effectivePdfUrl) throw new Error('无可用的 PDF 文件地址');
    const res = await fetch(effectivePdfUrl);
    if (!res.ok) throw new Error(`拉取原始 PDF 失败（HTTP ${res.status}）`);
    return new Uint8Array(await res.arrayBuffer());
  }, [pdfUrlOverride, baseAssetId, effectivePdfUrl]);

  const getPdfBytesForExport = useCallback(async (): Promise<Uint8Array> => {
    if (pdfProxy) {
      try {
        const data = await pdfProxy.getData();
        if (data && data.byteLength > 0) return data;
      } catch {
        // Fall back to verified HTTP fetch
      }
    }
    return fetchVerifiedPdfBytes();
  }, [pdfProxy, fetchVerifiedPdfBytes]);

  // Build Native (/AP) or Flattened (Print-Ready) annotated PDF bytes
  const buildAnnotatedPdfBytes = useCallback(
    async (mode: 'native' | 'flattened'): Promise<Uint8Array> => {
      const [
        { PDFDocument, degrees, rgb },
        {
          appendNativePdfAnnotation,
          computeInkBoundingRect,
          hexToRgb01,
          mergeMarkupRectsToQuadPoints,
        },
      ] = await Promise.all([
        import('pdf-lib'),
        import('@online-office/shared-schema/pdf-annotations'),
      ]);

      const baseBytes = await getPdfBytesForExport();
      let outDoc: Awaited<ReturnType<typeof PDFDocument.load>>;
      try {
        outDoc = await PDFDocument.load(baseBytes);
      } catch (loadErr: any) {
        const msg = String(loadErr?.message ?? '');
        if (/encrypt/i.test(msg)) {
          throw new Error(
            '该 PDF 受密码或安全权限加密保护，暂不支持写入批注或展平导出；请选择「无批注原始 PDF」下载原件。',
          );
        }
        throw loadErr;
      }
      const pages = outDoc.getPages();
      const allAnns = pdfModel.listAnnotations();

      for (const ann of allAnns) {
        const pg = pages[ann.pageNumber - 1];
        if (!pg) continue;
        const rawSize = pg.getSize();
        const cropBox =
          typeof pg.getCropBox === 'function'
            ? pg.getCropBox()
            : { x: 0, y: 0, width: rawSize.width, height: rawSize.height };
        const intrinsicRot = normalizePdfRotation(pg.getRotation().angle || 0);
        const col = hexToRgb01(ann.style.color);

        if (mode === 'native') {
          if (
            ann.type === 'highlight' ||
            ann.type === 'underline' ||
            ann.type === 'strikeout'
          ) {
            const pdfRects = ann.rects.map((r) =>
              normalizedRectToPdfPointsWithBox(r, cropBox, intrinsicRot),
            );
            const merged = mergeMarkupRectsToQuadPoints(pdfRects, intrinsicRot);
            if (!merged) continue;
            appendNativePdfAnnotation(pg, {
              kind: ann.type,
              id: ann.id,
              rect: merged.rect,
              quadPoints: merged.quadPoints,
              color: col,
              opacity: ann.style.opacity,
              author: ann.authorId,
              content: ann.textQuote?.exact || ann.content,
            });
          } else if (ann.type === 'freetext' && ann.rects[0]) {
            const pt = normalizedRectToPdfPointsWithBox(ann.rects[0], cropBox, intrinsicRot);
            appendNativePdfAnnotation(pg, {
              kind: 'text',
              id: ann.id,
              rect: {
                x: pt.x,
                y: pt.y + Math.max(0, pt.height - 20),
                width: 20,
                height: 20,
              },
              color: col,
              opacity: ann.style.opacity,
              author: ann.authorId,
              content: ann.content || '批注',
            });
          } else if (ann.type === 'ink' && ann.inkPaths) {
            const paths = ann.inkPaths.map((path) =>
              path.map((point) => normalizedPointToPdfPointWithBox(point, cropBox, intrinsicRot)),
            );
            const strokeW = ann.style.strokeWidth ?? 2;
            const rect = computeInkBoundingRect(paths, strokeW);
            if (!rect) continue;
            appendNativePdfAnnotation(pg, {
              kind: 'ink',
              id: ann.id,
              rect,
              paths,
              strokeWidth: strokeW,
              color: col,
              opacity: ann.style.opacity,
              author: ann.authorId,
              content: ann.content,
            });
          } else if ((ann.type === 'rect' || ann.type === 'stamp') && ann.rects[0]) {
            const pt = normalizedRectToPdfPointsWithBox(ann.rects[0], cropBox, intrinsicRot);
            appendNativePdfAnnotation(
              pg,
              ann.type === 'rect'
                ? {
                    kind: 'square',
                    id: ann.id,
                    rect: pt,
                    strokeWidth: ann.style.strokeWidth ?? 2,
                    color: col,
                    opacity: ann.style.opacity,
                    author: ann.authorId,
                    content: ann.content,
                  }
                : {
                    kind: 'stamp',
                    id: ann.id,
                    rect: pt,
                    color: col,
                    opacity: ann.style.opacity,
                    author: ann.authorId,
                    content: ann.content,
                    name: ann.content || 'Approved',
                  },
            );
          }
        } else {
          // Flattened Print-Ready mode: bake vectors & HiDPI CJK PNG sticky notes directly into page stream
          const pdfColor = rgb(col.r, col.g, col.b);
          if (ann.type === 'highlight') {
            for (const r of ann.rects) {
              const pt = normalizedRectToPdfPointsWithBox(r, cropBox, intrinsicRot);
              pg.drawRectangle({
                x: pt.x,
                y: pt.y,
                width: pt.width,
                height: pt.height,
                color: pdfColor,
                opacity: Math.min(0.45, Math.max(0.15, ann.style.opacity)),
              });
            }
          } else if (ann.type === 'underline' || ann.type === 'strikeout') {
            // Compute start/end in upright normalized space so /Rotate 90/180/270 draws along the text baseline
            const yNormRatio = ann.type === 'strikeout' ? 0.52 : 0.92;
            for (const r of ann.rects) {
              const yNorm = r.y + r.h * yNormRatio;
              const p1 = normalizedPointToPdfPointWithBox([r.x, yNorm], cropBox, intrinsicRot);
              const p2 = normalizedPointToPdfPointWithBox([r.x + r.w, yNorm], cropBox, intrinsicRot);
              const pt = normalizedRectToPdfPointsWithBox(r, cropBox, intrinsicRot);
              const visualH = intrinsicRot % 180 === 0 ? pt.height : pt.width;
              pg.drawLine({
                start: { x: p1[0], y: p1[1] },
                end: { x: p2[0], y: p2[1] },
                thickness: Math.max(1, Math.min(2.4, visualH * 0.1)),
                color: pdfColor,
                opacity: ann.style.opacity,
              });
            }
          } else if (ann.type === 'ink' && ann.inkPaths) {
            const strokeW = Math.max(0.8, ann.style.strokeWidth ?? 2);
            for (const path of ann.inkPaths) {
              const pts = path.map((p) =>
                normalizedPointToPdfPointWithBox(p, cropBox, intrinsicRot),
              );
              for (let i = 1; i < pts.length; i++) {
                pg.drawLine({
                  start: { x: pts[i - 1][0], y: pts[i - 1][1] },
                  end: { x: pts[i][0], y: pts[i][1] },
                  thickness: strokeW,
                  color: pdfColor,
                  opacity: ann.style.opacity,
                });
              }
            }
          } else if (ann.type === 'rect' && ann.rects[0]) {
            const pt = normalizedRectToPdfPointsWithBox(ann.rects[0], cropBox, intrinsicRot);
            pg.drawRectangle({
              x: pt.x,
              y: pt.y,
              width: pt.width,
              height: pt.height,
              borderColor: pdfColor,
              borderWidth: Math.max(1, ann.style.strokeWidth ?? 2),
              opacity: 0,
              borderOpacity: ann.style.opacity,
            });
          } else if ((ann.type === 'freetext' || ann.type === 'stamp') && ann.rects[0]) {
            const pt = normalizedRectToPdfPointsWithBox(ann.rects[0], cropBox, intrinsicRot);
            const png = await renderStickyNoteCardToPng(
              ann.content || (ann.type === 'stamp' ? 'APPROVED' : '批注'),
              ann.style.color,
              ann.type === 'stamp',
            );
            if (png) {
              const img = await outDoc.embedPng(png.bytes);
              const visualW = intrinsicRot % 180 === 0 ? pt.width : pt.height;
              const visualH = intrinsicRot % 180 === 0 ? pt.height : pt.width;
              const drawW = ann.type === 'stamp' ? Math.max(visualW, png.widthPt) : png.widthPt;
              const drawH = ann.type === 'stamp' ? Math.max(visualH, png.heightPt) : png.heightPt;
              let drawX: number;
              let drawY: number;
              if (intrinsicRot === 90) {
                drawX = Math.max(cropBox.x + drawH + 4, Math.min(cropBox.x + cropBox.width - 4, pt.x + drawH));
                drawY = Math.max(cropBox.y + 4, Math.min(cropBox.y + cropBox.height - drawW - 4, pt.y));
              } else if (intrinsicRot === 180) {
                drawX = Math.max(cropBox.x + drawW + 4, Math.min(cropBox.x + cropBox.width - 4, pt.x + pt.width));
                drawY = Math.max(cropBox.y + drawH + 4, Math.min(cropBox.y + cropBox.height - 4, pt.y + drawH));
              } else if (intrinsicRot === 270) {
                drawX = Math.max(cropBox.x + 4, Math.min(cropBox.x + cropBox.width - drawH - 4, pt.x + pt.width - drawH));
                drawY = Math.max(cropBox.y + drawW + 4, Math.min(cropBox.y + cropBox.height - 4, pt.y + pt.height));
              } else {
                const topY = pt.y + pt.height;
                drawX = Math.max(cropBox.x + 4, Math.min(cropBox.x + cropBox.width - drawW - 4, pt.x));
                drawY = Math.max(cropBox.y + 4, topY - drawH);
              }
              pg.drawImage(img, {
                x: drawX,
                y: drawY,
                width: drawW,
                height: drawH,
                rotate: intrinsicRot ? degrees(intrinsicRot) : undefined,
                opacity: ann.style.opacity,
              });
            }
          }
        }
      }

      if (rotation !== 0) {
        for (const pg of pages) {
          const currentAngle = pg.getRotation().angle || 0;
          pg.setRotation(degrees(normalizePdfRotation(currentAngle + rotation)));
        }
      }

      return new Uint8Array(await outDoc.save());
    },
    [getPdfBytesForExport, pdfModel, rotation],
  );

  const triggerDownload = (bytes: Uint8Array, filename: string) => {
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const blob = new Blob([copy], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
  };

  const handleExportPdf = useCallback(
    async (mode: 'clean' | 'native' | 'flattened') => {
      if (!allowDownload || (!effectivePdfUrl && !baseAssetId)) return;
      setExportMenuOpen(false);
      setExporting(true);
      try {
        if (mode === 'clean') {
          const bytes = await getPdfBytesForExport();
          triggerDownload(bytes, `${docTitleRef.current}-无批注原版.pdf`);
          onNotify?.('已导出无批注原始 PDF 文件', 'success');
        } else if (mode === 'native') {
          const bytes = await buildAnnotatedPdfBytes('native');
          triggerDownload(bytes, `${docTitleRef.current}-可编辑批注.pdf`);
          onNotify?.('已导出含标准 /AP 外观流的可编辑批注 PDF', 'success');
        } else {
          const bytes = await buildAnnotatedPdfBytes('flattened');
          triggerDownload(bytes, `${docTitleRef.current}-展平打印版.pdf`);
          onNotify?.('已导出展平打印版 PDF（含高清中文便利贴）', 'success');
        }
      } catch (err) {
        onNotify?.(`导出 PDF 失败：${(err as Error).message}`, 'error');
      } finally {
        setExporting(false);
      }
    },
    [allowDownload, effectivePdfUrl, baseAssetId, getPdfBytesForExport, buildAnnotatedPdfBytes, onNotify],
  );

  const collectPdfPrintSource = useCallback((): PrintDocumentSource | null => {
    if (!allowPrint || (!effectivePdfUrl && !baseAssetId)) return null;
    const hasAnns = pdfModel.listAnnotations().length > 0 || rotation !== 0;
    return {
      docType: 'pdf',
      docTitle: docTitle || '文档',
      hasAnnotations: hasAnns,
      buildPdfBytes: async (includeAnnotations: boolean) => {
        if (includeAnnotations && (pdfModel.listAnnotations().length > 0 || rotation !== 0)) {
          return buildAnnotatedPdfBytes('flattened');
        }
        return getPdfBytesForExport();
      },
    };
  }, [
    allowPrint,
    effectivePdfUrl,
    baseAssetId,
    pdfModel,
    rotation,
    docTitle,
    buildAnnotatedPdfBytes,
    getPdfBytesForExport,
  ]);

  useEffect(() => {
    if (!onRegisterPrintProvider) return;
    onRegisterPrintProvider(collectPdfPrintSource);
    return () => onRegisterPrintProvider(null);
  }, [onRegisterPrintProvider, collectPdfPrintSource]);

  const handlePrintPdf = useCallback(async () => {
    if (!allowPrint || (!effectivePdfUrl && !baseAssetId)) return;
    if (onOpenPrintPreview) {
      const src = collectPdfPrintSource();
      if (src) {
        onOpenPrintPreview(src);
        return;
      }
    }
    setExporting(true);
    try {
      const hasAnns = pdfModel.listAnnotations().length > 0 || rotation !== 0;
      const bytes = hasAnns
        ? await buildAnnotatedPdfBytes('flattened')
        : await getPdfBytesForExport();
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const blob = new Blob([copy], { type: 'application/pdf' });
      const blobUrl = URL.createObjectURL(blob);

      const iframe = document.createElement('iframe');
      iframe.style.position = 'fixed';
      iframe.style.right = '0';
      iframe.style.bottom = '0';
      iframe.style.width = '0';
      iframe.style.height = '0';
      iframe.style.border = '0';
      iframe.style.visibility = 'hidden';

      let timerId: number | null = null;
      const cleanup = () => {
        if (timerId !== null) window.clearTimeout(timerId);
        timerId = null;
        printCleanupsRef.current.delete(cleanup);
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
        URL.revokeObjectURL(blobUrl);
      };
      printCleanupsRef.current.add(cleanup);

      iframe.onload = () => {
        try {
          iframe.contentWindow?.focus();
          iframe.contentWindow?.print();
        } catch {
          window.print();
        }
        timerId = window.setTimeout(cleanup, 60_000);
      };
      iframe.src = blobUrl;
      document.body.appendChild(iframe);
    } catch (err) {
      onNotify?.(`打印 PDF 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  }, [
    allowPrint,
    effectivePdfUrl,
    baseAssetId,
    onOpenPrintPreview,
    collectPdfPrintSource,
    pdfModel,
    rotation,
    buildAnnotatedPdfBytes,
    getPdfBytesForExport,
    onNotify,
  ]);

  // Desktop PDF reader keyboard shortcuts (strictly gated on isActiveView!)
  useEffect(() => {
    if (!isActiveView) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector('.modal-backdrop')) return;
      const mod = e.ctrlKey || e.metaKey;
      if (mod && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setSearchOpen(true);
        requestAnimationFrame(() => {
          searchInputRef.current?.focus();
          searchInputRef.current?.select();
        });
        return;
      }

      if (mod && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'p') {
        e.preventDefault();
        if (allowPrint) {
          void handlePrintPdf();
        }
        return;
      }

      if (e.key === 'Escape') {
        if (exportMenuOpen) {
          setExportMenuOpen(false);
          return;
        }
        if (searchOpen) {
          setSearchOpen(false);
          return;
        }
        setTool('select');
        return;
      }

      if (isTyping(e.target)) return;
      if (!mod && e.shiftKey && e.target instanceof Node && stageRef.current?.contains(e.target)) return;

      if (mod) {
        const key = e.key.toLowerCase();
        if (key === 'z' && !e.shiftKey && canAnnotate) {
          e.preventDefault();
          undoManagerRef.current?.undo();
        } else if ((key === 'y' || (key === 'z' && e.shiftKey)) && canAnnotate) {
          e.preventDefault();
          undoManagerRef.current?.redo();
        } else if (e.key === '=' || e.key === '+') {
          e.preventDefault();
          applyImmediateScale(visualScaleRef.current * 1.15);
        } else if (e.key === '-') {
          e.preventDefault();
          applyImmediateScale(visualScaleRef.current / 1.15);
        } else if (e.key === '0') {
          e.preventDefault();
          applyImmediateScale(1.0);
        }
        return;
      }

      if (e.key === 'ArrowRight' || e.key === 'PageDown') {
        if (viewMode === 'single') {
          e.preventDefault();
          jumpToPage(pageNumber + 1);
        }
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        if (viewMode === 'single') {
          e.preventDefault();
          jumpToPage(pageNumber - 1);
        }
      } else if (e.key === 'Home') {
        e.preventDefault();
        jumpToPage(1);
      } else if (e.key === 'End') {
        e.preventDefault();
        jumpToPage(numPages);
      } else {
        const k = e.key.toLowerCase();
        if (k === 'v' || k === '1') setTool('select');
        else if ((k === 'h' || k === '2') && canAnnotate) setTool('highlight');
        else if ((k === 'p' || k === '3') && canAnnotate) setTool('ink');
        else if ((k === 'n' || k === '4') && canAnnotate) setTool('note');
        else if ((k === 'e' || k === '5') && canAnnotate) setTool('erase');
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    isActiveView,
    numPages,
    pageNumber,
    viewMode,
    canAnnotate,
    allowPrint,
    searchOpen,
    exportMenuOpen,
    jumpToPage,
    applyImmediateScale,
    handlePrintPdf,
  ]);

  const handleUpsertAnnotation = useCallback(
    (ann: PdfAnnotationData) => {
      pdfModel.upsertAnnotation(ann);
    },
    [pdfModel],
  );

  const handleDeleteAnnotation = useCallback(
    (id: string) => {
      pdfModel.deleteAnnotation(id);
    },
    [pdfModel],
  );

  const handleUploadLocalPdf = async (file: File) => {
    const check = validateUploadFile(file, 'pdf');
    if (!check.ok) {
      onNotify?.(check.error, 'warning');
      return;
    }
    setUploading(true);
    try {
      const b64 = await fileToBase64(file);
      await api.replacePdfAsset(userId, docId, b64, file.name.replace(/\.pdf$/i, ''));
      onPdfReplaced();
      onNotify?.(`已替换为新的 PDF 文件「${file.name}」`, 'success');
    } catch (err) {
      onNotify?.(`替换 PDF 失败：${(err as Error).message}`, 'error');
    } finally {
      setUploading(false);
    }
  };

  const rotateBy = (delta: 90 | -90) => {
    const next = normalizePdfRotation(rotation + delta);
    setRotation(next);
    if (canReplaceBase) {
      pdfModel.setRotation(next);
    }
  };

  const commitPageInput = () => {
    const parsed = Number.parseInt(pageInputDraft.trim(), 10);
    if (Number.isFinite(parsed) && parsed >= 1 && parsed <= numPages) {
      jumpToPage(parsed);
    } else {
      setPageInputDraft(String(pageNumber));
    }
  };

  const renderedPageNumbers = useMemo(() => {
    if (viewMode === 'single') return [pageNumber];
    return Array.from({ length: numPages }, (_, i) => i + 1);
  }, [viewMode, pageNumber, numPages]);

  const sortedAnnotationsForSidebar = useMemo(
    () =>
      [...allAnnotations].sort((a, b) =>
        a.pageNumber !== b.pageNumber ? a.pageNumber - b.pageNumber : a.createdAt - b.createdAt,
      ),
    [allAnnotations],
  );

  return (
    <div className="engine-pane">
      <div className="editor-toolbar">
        <div className="toolbar-group">
          <button
            type="button"
            className={`tool-btn ${sidebarOpen ? 'active' : ''}`}
            onClick={() => setSidebarOpen((v) => !v)}
            title="显示/隐藏缩略图、目录与批注侧栏"
          >
            <PanelLeft size={16} />
          </button>
          <button
            type="button"
            className={`tool-btn ${tool === 'select' ? 'active' : ''}`}
            onClick={() => setTool('select')}
            title="浏览与划选文字模式（V / Esc，按住空格拖动画布）"
          >
            <MousePointer size={16} />
          </button>
          <button
            type="button"
            className={`tool-btn ${tool === 'highlight' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('highlight')}
            title="拖拽框选高亮（H）"
          >
            <Highlighter size={16} />
          </button>
          {tool === 'highlight' && canAnnotate && (
            <div className="pdf-hl-colors">
              {HIGHLIGHT_PRESETS.map((c) => (
                <button
                  key={c}
                  type="button"
                  className={`bg-swatch ${highlightColor === c ? 'active' : ''}`}
                  style={{ backgroundColor: c, width: 14, height: 14 }}
                  onClick={() => setHighlightColor(c)}
                  title={`高亮颜色 ${c}`}
                />
              ))}
            </div>
          )}
          <button
            type="button"
            className={`tool-btn ${tool === 'ink' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('ink')}
            title="自由手绘墨迹（P）"
          >
            <PenTool size={16} />
          </button>
          {tool === 'ink' && canAnnotate && (
            <div className="pdf-ink-controls">
              {INK_COLOR_PRESETS.map((c) => (
                <button
                  key={c}
                  type="button"
                  className={`bg-swatch ${inkColor === c ? 'active' : ''}`}
                  style={{ backgroundColor: c, width: 13, height: 13 }}
                  onClick={() => setInkColor(c)}
                  title={`墨迹颜色 ${c}`}
                />
              ))}
              {INK_WIDTH_PRESETS.map((preset) => (
                <button
                  key={preset.width}
                  type="button"
                  className={`pdf-ink-width-btn ${inkWidth === preset.width ? 'active' : ''}`}
                  onClick={() => setInkWidth(preset.width)}
                  title={`线宽：${preset.label} (${preset.width}px)`}
                >
                  <span
                    className="pdf-ink-width-dot"
                    style={{ width: preset.dot, height: preset.dot }}
                  />
                  {preset.label}
                </button>
              ))}
            </div>
          )}
          <button
            type="button"
            className={`tool-btn ${tool === 'note' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('note')}
            title="点击页面添加便利贴批注（N）"
          >
            <StickyNote size={16} />
          </button>
          <button
            type="button"
            className={`tool-btn ${tool === 'erase' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('erase')}
            title="点击批注擦除（E）"
          >
            <Eraser size={16} />
          </button>
          <button
            type="button"
            className="tool-btn"
            disabled={!canAnnotate || !canUndo}
            onClick={() => undoManagerRef.current?.undo()}
            title="撤销自己的批注（Ctrl+Z）"
          >
            <Undo2 size={16} />
          </button>
          <button
            type="button"
            className="tool-btn"
            disabled={!canAnnotate || !canRedo}
            onClick={() => undoManagerRef.current?.redo()}
            title="重做批注（Ctrl+Y）"
          >
            <Redo2 size={16} />
          </button>
        </div>

        <div className="toolbar-divider" />

        <div className="toolbar-group">
          <button
            type="button"
            className="tool-btn"
            disabled={pageNumber <= 1}
            onClick={() => jumpToPage(pageNumber - 1)}
            title="上一页"
          >
            <ChevronLeft size={16} />
          </button>
          <span className="pdf-page-jump-wrap">
            <input
              type="text"
              inputMode="numeric"
              aria-label="当前页码"
              className="pdf-page-jump-input"
              value={pageInputDraft}
              onChange={(e) => setPageInputDraft(e.target.value.replace(/[^\d]/g, ''))}
              onFocus={(e) => e.currentTarget.select()}
              onBlur={commitPageInput}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault();
                  commitPageInput();
                  e.currentTarget.blur();
                } else if (e.key === 'Escape') {
                  e.preventDefault();
                  setPageInputDraft(String(pageNumber));
                  e.currentTarget.blur();
                }
              }}
            />
            <span>/ {numPages}</span>
          </span>
          <button
            type="button"
            className="tool-btn"
            disabled={pageNumber >= numPages}
            onClick={() => jumpToPage(pageNumber + 1)}
            title="下一页"
          >
            <ChevronRight size={16} />
          </button>
          <button
            type="button"
            className={`slide-zoom-btn ${viewMode === 'continuous' ? 'active' : ''}`}
            onClick={() => setViewMode((m) => (m === 'continuous' ? 'single' : 'continuous'))}
            title="切换连续滚动阅读 / 单页阅读"
          >
            {viewMode === 'continuous' ? (
              <>
                <FileStack size={12} /> 连续
              </>
            ) : (
              <>
                <BookOpen size={12} /> 单页
              </>
            )}
          </button>
        </div>

        <div className="toolbar-divider" />

        <div className="toolbar-group">
          <button
            type="button"
            className="tool-btn"
            onClick={() => applyImmediateScale(visualScale / 1.15)}
            title="缩小（Ctrl+- / Ctrl+滚轮）"
          >
            <ZoomOut size={16} />
          </button>
          <span
            className="page-indicator"
            style={{ cursor: 'pointer' }}
            title="点击或按 Ctrl+0 还原 100%"
            onClick={() => applyImmediateScale(1.0)}
          >
            {Math.round(visualScale * 100)}%
          </span>
          <button
            type="button"
            className="tool-btn"
            onClick={() => applyImmediateScale(visualScale * 1.15)}
            title="放大（Ctrl++ / Ctrl+滚轮）"
          >
            <ZoomIn size={16} />
          </button>
          <button
            type="button"
            className={`slide-zoom-btn ${fitMode === 'width' ? 'active' : ''}`}
            onClick={handleFitWidth}
            title="适应页面宽度（随窗口自动调整）"
          >
            <Maximize2 size={11} /> 适宽
          </button>
          <button
            type="button"
            className={`slide-zoom-btn ${fitMode === 'page' ? 'active' : ''}`}
            onClick={handleFitPage}
            title="适应整页（一屏完整显示）"
          >
            <Scan size={11} /> 整页
          </button>
          <button
            type="button"
            className="tool-btn"
            onClick={() => rotateBy(-90)}
            title={
              canReplaceBase ? '逆时针旋转 90°（同步保存至文档）' : '逆时针旋转 90°（本地视图）'
            }
          >
            <RotateCcw size={15} />
          </button>
          <button
            type="button"
            className="tool-btn"
            onClick={() => rotateBy(90)}
            title={
              canReplaceBase ? '顺时针旋转 90°（同步保存至文档）' : '顺时针旋转 90°（本地视图）'
            }
          >
            <RotateCw size={15} />
          </button>
          <button
            type="button"
            className={`tool-btn ${invertReading ? 'active' : ''}`}
            onClick={() => setInvertReading((v) => !v)}
            title="护眼暗色反色阅读模式"
          >
            <Contrast size={15} />
          </button>
          <button
            type="button"
            className={`tool-btn ${searchOpen ? 'active' : ''}`}
            onClick={() => {
              setSearchOpen((v) => !v);
              requestAnimationFrame(() => searchInputRef.current?.focus());
            }}
            title="跨页全文搜索（Ctrl+F）"
          >
            <Search size={15} />
          </button>
        </div>

        <div className="toolbar-right-group">
          {role === 'viewer' && <span className="readonly-chip">只读预览模式</span>}
          {canReplaceBase && (
            <>
              <input
                ref={fileInputRef}
                type="file"
                accept="application/pdf"
                style={{ display: 'none' }}
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) void handleUploadLocalPdf(f);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                disabled={uploading}
                onClick={() => fileInputRef.current?.click()}
              >
                <Upload size={14} /> {uploading ? '上传中...' : '替换 PDF'}
              </button>
            </>
          )}
          {allowPrint && (
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              disabled={exporting || (!baseAssetId && !pdfUrlOverride)}
              onClick={() => void handlePrintPdf()}
              title="打印 PDF（Ctrl+P）"
            >
              <Printer size={14} /> 打印
            </button>
          )}
          {allowDownload && (
            <div className="pdf-export-menu-wrap" ref={exportMenuRef}>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={exporting || (!baseAssetId && !pdfUrlOverride)}
                onClick={() => setExportMenuOpen((v) => !v)}
                title="选择导出模式：可编辑批注 / 展平打印版 / 无批注原件"
              >
                <Download size={14} /> {exporting ? '处理中...' : '导出 PDF'}
                <ChevronDown size={13} />
              </button>
              {exportMenuOpen && (
                <div className="pdf-export-dropdown" role="menu">
                  <button
                    type="button"
                    className="pdf-export-option"
                    role="menuitem"
                    onClick={() => void handleExportPdf('native')}
                  >
                    <span className="pdf-export-option-title">
                      <FileDown size={13} /> 可编辑批注 PDF（推荐）
                    </span>
                    <span className="pdf-export-option-desc">
                      内嵌标准 /AP 外观流，Acrobat / 预览 / Chrome 均可完美显示并二次编辑
                    </span>
                  </button>
                  <button
                    type="button"
                    className="pdf-export-option"
                    role="menuitem"
                    onClick={() => void handleExportPdf('flattened')}
                  >
                    <span className="pdf-export-option-title">
                      <Printer size={13} /> 展平打印版 PDF
                    </span>
                    <span className="pdf-export-option-desc">
                      将批注与高清中文便利贴固化至页面内容流，防篡改、适合打印与归档
                    </span>
                  </button>
                  <button
                    type="button"
                    className="pdf-export-option"
                    role="menuitem"
                    onClick={() => void handleExportPdf('clean')}
                  >
                    <span className="pdf-export-option-title">
                      <Download size={13} /> 无批注原始 PDF
                    </span>
                    <span className="pdf-export-option-desc">仅下载纯净的原始 PDF 底稿</span>
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Streaming Range Loading Progress Bar */}
      {loadProgress !== null && (
        <div className="pdf-load-progress-track" aria-label="PDF 加载进度">
          <div
            className={`pdf-load-progress-fill${loadProgress < 0 ? ' indeterminate' : ''}`}
            style={loadProgress >= 0 ? { width: `${loadProgress}%` } : undefined}
          />
        </div>
      )}

      {/* Exact Cross-Span Per-Match Find Bar */}
      {searchOpen && (
        <div className="in-doc-find-bar">
          <Search size={14} />
          <input
            ref={searchInputRef}
            type="text"
            placeholder="全文精确查找（回车跳转下一处，Shift+回车上一处）..."
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && searchMatches.length > 0) {
                e.preventDefault();
                navigateSearchMatch(e.shiftKey ? -1 : 1);
              }
            }}
          />
          <button
            type="button"
            className={`pdf-search-case-btn ${searchCaseSensitive ? 'active' : ''}`}
            onClick={() => setSearchCaseSensitive((v) => !v)}
            title="区分大小写"
          >
            Aa
          </button>
          <span className="muted-text">
            {searchMatches.length > 0
              ? `${Math.min(currentMatchIndex + 1, searchMatches.length)} / ${searchMatches.length}${searching ? '+' : ''}（第 ${activeSearchMatch?.pageNumber ?? 1} 页）`
              : searching
                ? '检索中...'
                : searchQuery.trim()
                  ? '无匹配'
                  : ''}
          </span>
          <button
            type="button"
            className="tool-btn"
            disabled={searchMatches.length === 0}
            onClick={() => navigateSearchMatch(-1)}
            title="上一处匹配"
          >
            <ChevronUp size={15} />
          </button>
          <button
            type="button"
            className="tool-btn"
            disabled={searchMatches.length === 0}
            onClick={() => navigateSearchMatch(1)}
            title="下一处匹配"
          >
            <ChevronDown size={15} />
          </button>
          <button
            type="button"
            className="tool-btn"
            onClick={() => setSearchOpen(false)}
            title="关闭查找"
          >
            <X size={15} />
          </button>
        </div>
      )}

      <div className="pdf-workbench-body">
        {sidebarOpen && pdfProxy && (
          <aside className="pdf-thumb-sidebar">
            <div className="pdf-sidebar-tabs">
              <button
                type="button"
                className={sidebarTab === 'thumbs' ? 'active' : ''}
                onClick={() => setSidebarTab('thumbs')}
              >
                缩略图 ({numPages})
              </button>
              <button
                type="button"
                className={sidebarTab === 'outline' ? 'active' : ''}
                onClick={() => setSidebarTab('outline')}
              >
                目录 ({outline.length})
              </button>
              <button
                type="button"
                className={sidebarTab === 'annotations' ? 'active' : ''}
                onClick={() => setSidebarTab('annotations')}
              >
                批注 ({allAnnotations.length})
              </button>
            </div>

            {sidebarTab === 'thumbs' ? (
              <div className="pdf-thumb-list" ref={thumbListRef}>
                {Array.from({ length: numPages }, (_, i) => i + 1).map((p) => (
                  <PdfThumbItem
                    key={p}
                    pdfProxy={pdfProxy}
                    pageNumber={p}
                    active={pageNumber === p}
                    annCount={annotationsByPage.get(p)?.length ?? 0}
                    rotation={rotation}
                    metric={pageMetrics.get(p) ?? basePageSize}
                    thumbQueue={thumbRenderQueueRef.current}
                    observeThumb={observeThumb}
                    onReportMetric={handleReportMetric}
                    onSelect={jumpToPage}
                  />
                ))}
              </div>
            ) : sidebarTab === 'outline' ? (
              <div className="doc-outline-list">
                {outline.length === 0 ? (
                  <div className="doc-outline-empty">当前 PDF 未内置书签目录</div>
                ) : (
                  outline.map((item, idx) => (
                    <button
                      key={idx}
                      type="button"
                      className={`doc-outline-item pdf-outline-item level-${Math.min(4, item.level + 1)}${pageNumber === item.pageNumber ? ' active' : ''}`}
                      onClick={() => jumpToPage(item.pageNumber)}
                      title={`${item.title}（第 ${item.pageNumber} 页）`}
                    >
                      <span className="pdf-outline-title">{item.title}</span>
                      <span className="pdf-outline-page">P{item.pageNumber}</span>
                    </button>
                  ))
                )}
              </div>
            ) : (
              <div className="pdf-ann-list">
                {sortedAnnotationsForSidebar.length === 0 ? (
                  <div className="doc-outline-empty">
                    <MessageSquare size={18} style={{ opacity: 0.45, marginBottom: 4 }} />
                    <div>暂无协同批注</div>
                  </div>
                ) : (
                  sortedAnnotationsForSidebar.map((ann) => {
                    const summary =
                      ann.content ||
                      ann.textQuote?.exact ||
                      `${ANNOTATION_TYPE_LABELS[ann.type]}批注`;
                    return (
                      <div
                        key={ann.id}
                        role="button"
                        tabIndex={0}
                        className={`pdf-ann-item${ann.pageNumber === pageNumber ? ' active-page' : ''}`}
                        onClick={() => jumpToPage(ann.pageNumber)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter' || e.key === ' ') {
                            e.preventDefault();
                            jumpToPage(ann.pageNumber);
                          }
                        }}
                      >
                        <div className="pdf-ann-item-head">
                          <span className="pdf-ann-item-meta">
                            <span
                              className="pdf-ann-color-dot"
                              style={{ backgroundColor: ann.style.color }}
                            />
                            {ANNOTATION_TYPE_LABELS[ann.type]}
                          </span>
                          <span className="pdf-ann-item-right">
                            <span className="pdf-ann-page-badge">P{ann.pageNumber}</span>
                            {canAnnotate && (
                              <button
                                type="button"
                                className="pdf-ann-del-btn"
                                title="删除该批注"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  handleDeleteAnnotation(ann.id);
                                }}
                              >
                                <Trash2 size={12} />
                              </button>
                            )}
                          </span>
                        </div>
                        <div className="pdf-ann-item-text">{summary}</div>
                      </div>
                    );
                  })
                )}
              </div>
            )}
          </aside>
        )}

        <div
          ref={stageRef}
          className={`pdf-scroll-stage pdf-continuous-stage${invertReading ? ' pdf-invert-reading' : ''}${isSpacePanning ? ' is-space-pan' : ''}${isDraggingPan ? ' is-panning' : ''}`}
          tabIndex={0}
          aria-keyshortcuts={openAiSelection && tool === 'select' ? 'Control+Alt+A Meta+Alt+A' : undefined}
          onKeyDown={(e) => {
            if (
              !openAiSelection || tool !== 'select' || e.nativeEvent.isComposing || e.repeat || isTyping(e.target) ||
              !(e.ctrlKey || e.metaKey) || !e.altKey || e.shiftKey || (e.code !== 'KeyA' && e.key.toLowerCase() !== 'a')
            ) return;
            const frame = window.getSelection()?.anchorNode?.parentElement?.closest<HTMLElement>('[data-pdf-page]');
            if (frame && e.currentTarget.contains(frame) && openPdfAiSelection(frame, rotation, openAiSelection)) {
              e.preventDefault();
              e.stopPropagation();
            }
          }}
          onPointerDown={handleStagePointerDown}
          onPointerMove={handleStagePointerMove}
          onPointerUp={handleStagePointerUp}
          onPointerCancel={handleStagePointerUp}
        >
          {loadState === 'ready' && pdfProxy ? (
            renderedPageNumbers.map((pNum) => (
              <PdfPageView
                key={pNum}
                pdfProxy={pdfProxy}
                pageNumber={pNum}
                visualScale={visualScale}
                committedScale={committedScale}
                rotation={rotation}
                width={pageLayout.widths[pNum - 1] ?? Math.floor(basePageSize.width * visualScale)}
                height={
                  pageLayout.heights[pNum - 1] ?? Math.floor(basePageSize.height * visualScale)
                }
                tool={tool}
                highlightColor={highlightColor}
                inkColor={inkColor}
                inkWidth={inkWidth}
                canAnnotate={canAnnotate}
                userId={userId}
                userName={userName}
                userColor={userColor}
                annotations={annotationsByPage.get(pNum) ?? EMPTY_ANNOTATIONS}
                pageSearchMatches={
                  searchOpen ? (matchesByPage.get(pNum) ?? EMPTY_SEARCH_MATCHES) : EMPTY_SEARCH_MATCHES
                }
                activeSearchMatchId={
                  activeSearchMatch?.pageNumber === pNum ? activeSearchMatch.id : null
                }
                bitmapCache={bitmapCacheRef.current}
                pageRenderQueue={pageRenderQueueRef.current}
                activePageRef={pageNumberRef}
                observeStage={observeStage}
                onReportMetric={handleReportMetric}
                onReportSearchRanges={handleReportSearchRanges}
                onUpsertAnnotation={handleUpsertAnnotation}
                onDeleteAnnotation={handleDeleteAnnotation}
                onJumpToPage={jumpToPage}
                onOpenAiSelection={openAiSelection}
                registerPageEl={registerPageEl}
              />
            ))
          ) : loadState === 'password' ? (
            <div className="empty-stage">
              <div className="pdf-error-card">
                <Lock size={28} />
                <h4>该 PDF 文件已设置打开密码</h4>
                {loadError && <p className="muted-text">{loadError}</p>}
                <form
                  className="pdf-password-form"
                  onSubmit={(e) => {
                    e.preventDefault();
                    setPdfPassword(passwordInput);
                    setReloadNonce((n) => n + 1);
                  }}
                >
                  <input
                    autoFocus
                    type="password"
                    className="text-input"
                    placeholder="请输入 PDF 打开密码"
                    value={passwordInput}
                    onChange={(e) => setPasswordInput(e.target.value)}
                  />
                  <button type="submit" className="btn btn-primary btn-sm">
                    解锁查看
                  </button>
                </form>
              </div>
            </div>
          ) : loadState === 'error' ? (
            <div className="empty-stage">
              <div className="pdf-error-card">
                <AlertTriangle size={28} />
                <h4>PDF 加载失败</h4>
                <p className="muted-text">{loadError ?? '请检查文件格式或网络连接'}</p>
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  onClick={() => setReloadNonce((n) => n + 1)}
                >
                  重新加载
                </button>
              </div>
            </div>
          ) : (
            <div className="empty-stage muted-text">正在流式加载高清 PDF 文档...</div>
          )}
        </div>
      </div>
    </div>
  );
}

export const PdfAnnotatorPane = memo(PdfAnnotatorPaneImpl);
