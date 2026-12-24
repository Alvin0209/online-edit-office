import { memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  type DocRole,
  type PdfAnnotationData,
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
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Download,
  Eraser,
  FileStack,
  Highlighter,
  Lock,
  Maximize2,
  MousePointer,
  PanelLeft,
  PenTool,
  Redo2,
  RotateCw,
  Search,
  StickyNote,
  Undo2,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { api } from '../api';
import { IS_DEMO_MODE, loadDemoAssetBytes } from '../demo/localDemoBackend';
import { fileToBase64 } from '../fileUploadUtils';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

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
  userId: string;
  userName: string;
  userColor: string;
  onPdfReplaced: () => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

type ToolMode = 'select' | 'highlight' | 'ink' | 'note' | 'erase';

interface PdfOutlineItem {
  title: string;
  pageNumber: number;
  level: number;
}

function hexToRgb01(hex: string): { r: number; g: number; b: number } {
  const clean = hex.replace('#', '');
  const n = parseInt(clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean, 16);
  return {
    r: ((n >> 16) & 255) / 255,
    g: ((n >> 8) & 255) / 255,
    b: (n & 255) / 255,
  };
}

async function renderStickyNoteToPng(
  text: string,
  accentColor: string,
): Promise<{ pngBytes: Uint8Array; cssWidth: number; cssHeight: number }> {
  const dpr = 3;
  const maxWidth = 220;
  const padLeft = 12;
  const padRight = 10;
  const padY = 7;
  const fontSize = 12;
  const lineHeight = 18;
  const fontSpec = `500 ${fontSize}px "Microsoft YaHei", "PingFang SC", "Segoe UI", sans-serif`;

  const measureCanvas = document.createElement('canvas');
  const mCtx = measureCanvas.getContext('2d')!;
  mCtx.font = fontSpec;

  const maxTextWidth = maxWidth - padLeft - padRight;
  const lines: string[] = [];
  for (const rawPara of text.split('\n')) {
    if (!rawPara) {
      lines.push('');
      continue;
    }
    let current = '';
    for (const ch of rawPara) {
      const next = current + ch;
      if (mCtx.measureText(next).width > maxTextWidth && current.length > 0) {
        lines.push(current);
        current = ch;
      } else {
        current = next;
      }
    }
    if (current) lines.push(current);
  }
  if (lines.length === 0) lines.push(' ');

  const widest = Math.max(...lines.map((l) => mCtx.measureText(l).width));
  const cssWidth = Math.ceil(Math.min(maxWidth, Math.max(88, widest + padLeft + padRight + 2)));
  const cssHeight = Math.ceil(lines.length * lineHeight + padY * 2);

  const canvas = document.createElement('canvas');
  canvas.width = cssWidth * dpr;
  canvas.height = cssHeight * dpr;
  const ctx = canvas.getContext('2d')!;
  ctx.scale(dpr, dpr);

  const radius = 6;
  const drawRoundRect = (x: number, y: number, w: number, h: number, r: number) => {
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.lineTo(x + w - r, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + r);
    ctx.lineTo(x + w, y + h - r);
    ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
    ctx.lineTo(x + r, y + h);
    ctx.quadraticCurveTo(x, y + h, x, y + h - r);
    ctx.lineTo(x, y + r);
    ctx.quadraticCurveTo(x, y, x + r, y);
    ctx.closePath();
  };

  ctx.save();
  drawRoundRect(0.5, 0.5, cssWidth - 1, cssHeight - 1, radius);
  ctx.fillStyle = '#FEFCE8';
  ctx.fill();
  ctx.clip();
  ctx.fillStyle = accentColor || '#2563EB';
  ctx.fillRect(0, 0, 4.5, cssHeight);
  ctx.restore();

  drawRoundRect(0.5, 0.5, cssWidth - 1, cssHeight - 1, radius);
  ctx.strokeStyle = '#FDE047';
  ctx.lineWidth = 1;
  ctx.stroke();

  ctx.font = fontSpec;
  ctx.fillStyle = '#1E293B';
  ctx.textBaseline = 'middle';
  lines.forEach((line, idx) => {
    ctx.fillText(line, padLeft, padY + idx * lineHeight + lineHeight / 2);
  });

  const blob = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('PNG export failed'))), 'image/png'),
  );
  const pngBytes = new Uint8Array(await blob.arrayBuffer());
  return { pngBytes, cssWidth, cssHeight };
}

function isTyping(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  return target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable;
}

const HIGHLIGHT_PRESETS = ['#FACC15', '#4ADE80', '#60A5FA', '#F472B6'];

// ============================================================================
// Lazy Thumbnail Item (IntersectionObserver -> renders only visible thumbs!)
// ============================================================================
const PdfThumbItem = memo(function PdfThumbItem({
  pdfProxy,
  pageNumber,
  active,
  annCount,
  rotation,
  onSelect,
}: {
  pdfProxy: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  active: boolean;
  annCount: number;
  rotation: number;
  onSelect: (p: number) => void;
}) {
  const wrapRef = useRef<HTMLDivElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [visible, setVisible] = useState(false);

  useEffect(() => {
    const node = wrapRef.current;
    if (!node) return;
    const io = new IntersectionObserver(
      (entries) => {
        if (entries[0]?.isIntersecting) setVisible(true);
      },
      { rootMargin: '260px 0px' },
    );
    io.observe(node);
    return () => io.disconnect();
  }, []);

  useEffect(() => {
    if (!visible || !canvasRef.current) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;
    void pdfProxy
      .getPage(pageNumber)
      .then((page) => {
        if (cancelled || !canvasRef.current) return;
        const effectiveRot = normalizePdfRotation((page.rotate || 0) + rotation);
        const baseVp = page.getViewport({ scale: 1, rotation: effectiveRot });
        const targetW = 128;
        const sc = targetW / baseVp.width;
        const vp = page.getViewport({ scale: sc, rotation: effectiveRot });
        const canvas = canvasRef.current;
        canvas.width = Math.max(1, Math.floor(vp.width));
        canvas.height = Math.max(1, Math.floor(vp.height));
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        renderTask = page.render({ canvasContext: ctx, viewport: vp, canvas });
        return renderTask.promise;
      })
      .catch(() => {});

    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [visible, pdfProxy, pageNumber, rotation]);

  return (
    <div
      ref={wrapRef}
      className={`pdf-thumb-card ${active ? 'active' : ''}`}
      onClick={() => onSelect(pageNumber)}
    >
      <div className="pdf-thumb-canvas-box">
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
// Virtualized Single PDF Page View (HiDPI Canvas + Selectable TextLayer + Yjs SVG)
// ============================================================================
interface PdfPageViewProps {
  pdfProxy: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  scale: number;
  rotation: number;
  defaultDims: { width: number; height: number };
  tool: ToolMode;
  highlightColor: string;
  canAnnotate: boolean;
  userId: string;
  userName: string;
  userColor: string;
  annotations: PdfAnnotationData[];
  searchHighlightActive: boolean;
  searchQuery: string;
  onUpsertAnnotation: (ann: PdfAnnotationData) => void;
  onDeleteAnnotation: (id: string) => void;
  registerPageEl: (pageNumber: number, el: HTMLDivElement | null) => void;
}

const PdfPageView = memo(function PdfPageView({
  pdfProxy,
  pageNumber,
  scale,
  rotation,
  defaultDims,
  tool,
  highlightColor,
  canAnnotate,
  userId,
  userName,
  userColor,
  annotations,
  searchHighlightActive,
  searchQuery,
  onUpsertAnnotation,
  onDeleteAnnotation,
  registerPageEl,
}: PdfPageViewProps) {
  const frameRef = useRef<HTMLDivElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const textLayerRef = useRef<HTMLDivElement | null>(null);
  const overlayRef = useRef<SVGSVGElement | null>(null);
  const draftRectElRef = useRef<SVGRectElement | null>(null);
  const draftInkElRef = useRef<SVGPolylineElement | null>(null);

  const [inWindow, setInWindow] = useState(pageNumber <= 2);
  const [dims, setDims] = useState(defaultDims);
  const [pendingNote, setPendingNote] = useState<{ x: number; y: number; text: string } | null>(null);
  const [textSelMenu, setTextSelMenu] = useState<{
    x: number;
    y: number;
    text: string;
    rects: Array<{ x: number; y: number; w: number; h: number }>;
  } | null>(null);
  const [textLayerVersion, setTextLayerVersion] = useState(0);

  const drawStateRef = useRef<{
    active: boolean;
    mode: 'highlight' | 'ink';
    startPt: [number, number];
    rect: { x: number; y: number; w: number; h: number };
    ink: Array<[number, number]>;
    rafId: number | null;
  } | null>(null);

  useEffect(() => {
    setDims(defaultDims);
  }, [defaultDims.width, defaultDims.height]);

  useEffect(() => {
    const el = frameRef.current;
    registerPageEl(pageNumber, el);
    if (!el) return;
    const io = new IntersectionObserver(
      (entries) => {
        const hit = entries[0];
        if (hit) setInWindow(hit.isIntersecting);
      },
      { rootMargin: '950px 0px' },
    );
    io.observe(el);
    return () => {
      io.disconnect();
      registerPageEl(pageNumber, null);
    };
  }, [pageNumber, registerPageEl]);

  // Render HiDPI Canvas + PDF.js Selectable Text Layer ONLY when inside virtual window
  useEffect(() => {
    if (!inWindow) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;
    let textLayerInstance: { cancel?: () => void } | null = null;

    void pdfProxy
      .getPage(pageNumber)
      .then(async (page) => {
        if (cancelled) return;
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const effectiveRot = normalizePdfRotation((page.rotate || 0) + rotation);
        const cssViewport = page.getViewport({ scale, rotation: effectiveRot });
        const hiDpiViewport = page.getViewport({ scale: scale * dpr, rotation: effectiveRot });
        const w = Math.floor(cssViewport.width);
        const h = Math.floor(cssViewport.height);
        setDims((prev) => (prev.width === w && prev.height === h ? prev : { width: w, height: h }));

        const canvas = canvasRef.current;
        if (canvas) {
          canvas.width = Math.floor(hiDpiViewport.width);
          canvas.height = Math.floor(hiDpiViewport.height);
          canvas.style.width = `${w}px`;
          canvas.style.height = `${h}px`;
          const ctx = canvas.getContext('2d');
          if (ctx) {
            renderTask = page.render({ canvasContext: ctx, viewport: hiDpiViewport, canvas });
            await renderTask.promise;
          }
        }

        if (cancelled || !textLayerRef.current) return;
        // Build native PDF.js selectable TextLayer (enables true text selection & copy!)
        const textContainer = textLayerRef.current;
        textContainer.innerHTML = '';
        textContainer.style.setProperty('--scale-factor', String(scale));
        try {
          const textContent = await page.getTextContent();
          if (cancelled) return;
          const TextLayerCtor = (pdfjsLib as any).TextLayer;
          if (typeof TextLayerCtor === 'function') {
            const tl = new TextLayerCtor({
              textContentSource: textContent,
              container: textContainer,
              viewport: cssViewport,
            });
            textLayerInstance = tl;
            await tl.render();
            if (!cancelled) setTextLayerVersion((v) => v + 1);
          }
        } catch {
          // Graceful fallback if text layer cancelled during fast zoom
        }
      })
      .catch(() => {});

    return () => {
      cancelled = true;
      renderTask?.cancel();
      textLayerInstance?.cancel?.();
    };
  }, [inWindow, pdfProxy, pageNumber, scale, rotation]);

  // Highlight exact matching spans inside the PDF TextLayer when Ctrl+F search is active
  useEffect(() => {
    const container = textLayerRef.current;
    if (!container) return;
    const q = searchQuery.trim().toLowerCase();
    const spans = container.querySelectorAll('span');
    spans.forEach((span) => {
      if (q && (span.textContent ?? '').toLowerCase().includes(q)) {
        span.classList.add('pdf-text-search-hit');
      } else {
        span.classList.remove('pdf-text-search-hit');
      }
    });
  }, [searchQuery, textLayerVersion]);

  const handleTextLayerMouseUp = () => {
    if (tool !== 'select') return;
    const sel = window.getSelection();
    const frame = frameRef.current;
    if (!sel || sel.isCollapsed || !frame || sel.rangeCount === 0) {
      setTextSelMenu(null);
      return;
    }
    const text = sel.toString().trim();
    if (!text) {
      setTextSelMenu(null);
      return;
    }
    const range = sel.getRangeAt(0);
    if (!frame.contains(range.commonAncestorContainer)) {
      setTextSelMenu(null);
      return;
    }
    const frameRect = frame.getBoundingClientRect();
    const rawRects = Array.from(range.getClientRects()).filter(
      (r) => r.width > 2 && r.height > 2,
    );
    if (rawRects.length === 0) {
      setTextSelMenu(null);
      return;
    }
    const normRects = rawRects.map((r) =>
      rotatedRectToCanonical(
        {
          x: Math.max(0, Math.min(1, Number(((r.left - frameRect.left) / frameRect.width).toFixed(5)))),
          y: Math.max(0, Math.min(1, Number(((r.top - frameRect.top) / frameRect.height).toFixed(5)))),
          w: Math.max(0.005, Math.min(1, Number((r.width / frameRect.width).toFixed(5)))),
          h: Math.max(0.005, Math.min(1, Number((r.height / frameRect.height).toFixed(5)))),
        },
        rotation,
      ),
    );
    const first = rawRects[0];
    setTextSelMenu({
      x: Math.max(120, Math.min(dims.width - 140, first.left - frameRect.left + first.width / 2)),
      y: Math.max(8, first.top - frameRect.top - 42),
      text,
      rects: normRects,
    });
  };

  const commitTextSelectionHighlight = (color: string) => {
    if (!textSelMenu || !canAnnotate) return;
    onUpsertAnnotation({
      id: `ann_sel_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      pageNumber,
      type: 'highlight',
      rects: textSelMenu.rects,
      textQuote: { exact: textSelMenu.text.slice(0, 120), prefix: '', suffix: '' },
      style: { color, opacity: 0.4 },
      authorId: userId,
      createdAt: Date.now(),
      updatedAt: Date.now(),
    });
    window.getSelection()?.removeAllRanges();
    setTextSelMenu(null);
  };

  const getNormalizedPoint = (e: React.PointerEvent): [number, number] => {
    const rect = overlayRef.current!.getBoundingClientRect();
    const x = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
    const y = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
    return [Number(x.toFixed(5)), Number(y.toFixed(5))];
  };

  const handleOverlayPointerDown = (e: React.PointerEvent) => {
    if (!canAnnotate || tool === 'select' || tool === 'erase') return;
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

    if (tool === 'highlight' && draftRectElRef.current) {
      draftRectElRef.current.style.display = 'block';
      draftRectElRef.current.setAttribute('x', String(pt[0]));
      draftRectElRef.current.setAttribute('y', String(pt[1]));
      draftRectElRef.current.setAttribute('width', '0');
      draftRectElRef.current.setAttribute('height', '0');
    } else if (tool === 'ink' && draftInkElRef.current) {
      draftInkElRef.current.style.display = 'block';
      draftInkElRef.current.setAttribute('points', `${pt[0]},${pt[1]}`);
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
      st.ink.push(pt);
    }

    if (st.rafId === null) {
      st.rafId = requestAnimationFrame(() => {
        const curr = drawStateRef.current;
        if (!curr) return;
        curr.rafId = null;
        if (curr.mode === 'highlight' && draftRectElRef.current) {
          draftRectElRef.current.setAttribute('x', String(curr.rect.x));
          draftRectElRef.current.setAttribute('y', String(curr.rect.y));
          draftRectElRef.current.setAttribute('width', String(curr.rect.w));
          draftRectElRef.current.setAttribute('height', String(curr.rect.h));
        } else if (curr.mode === 'ink' && draftInkElRef.current) {
          draftInkElRef.current.setAttribute(
            'points',
            curr.ink.map(([x, y]) => `${x},${y}`).join(' '),
          );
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
        style: { color: highlightColor, opacity: 0.4 },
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
        style: { color: userColor, opacity: 0.9, strokeWidth: 2.5 },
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

  return (
    <div
      ref={frameRef}
      data-pdf-page={pageNumber}
      className={`pdf-page-frame ${searchHighlightActive ? 'pdf-page-search-hit' : ''}`}
      style={{ width: dims.width, height: dims.height }}
    >
      {inWindow ? (
        <>
          <canvas ref={canvasRef} className="pdf-base-canvas" />
          {/* Native PDF.js transparent text selection layer — enabled in Select mode! */}
          <div
            ref={textLayerRef}
            className={`pdf-text-layer ${tool === 'select' ? 'is-selectable' : ''}`}
            onMouseUp={handleTextLayerMouseUp}
            onMouseDown={() => {
              if (textSelMenu) setTextSelMenu(null);
            }}
          />

          {/* 划选文字直出浮动批注条（高亮 / 锚点评论 / 复制） */}
          {textSelMenu && (
            <div
              className="pdf-sel-floating-bar"
              style={{ left: `${textSelMenu.x}px`, top: `${textSelMenu.y}px` }}
              onMouseDown={(e) => e.preventDefault()}
            >
              {canAnnotate && (
                <>
                  {(['#FACC15', '#4ADE80', '#60A5FA'] as const).map((c) => (
                    <button
                      key={c}
                      type="button"
                      className="pdf-sel-color-btn"
                      title="一键精准高亮选中文字"
                      onClick={() => commitTextSelectionHighlight(c)}
                    >
                      <span className="bubble-dot" style={{ background: c }} />
                    </button>
                  ))}
                  <span className="bubble-sep" />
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
          <svg
            ref={overlayRef}
            className={`pdf-overlay-svg tool-${tool}`}
            style={{ pointerEvents: tool === 'select' ? 'none' : 'auto' }}
            viewBox="0 0 1 1"
            preserveAspectRatio="none"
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

              if (ann.type === 'highlight') {
                return ann.rects.map((rawR, idx) => {
                  const r = canonicalRectToRotated(rawR, rotation);
                  return (
                    <rect
                      key={`${ann.id}-${idx}`}
                      x={r.x}
                      y={r.y}
                      width={r.w}
                      height={r.h}
                      fill={ann.style.color}
                      fillOpacity={ann.style.opacity}
                      onClick={handleErase}
                      style={{ cursor: tool === 'erase' ? 'pointer' : 'inherit' }}
                    />
                  );
                });
              }

              if (ann.type === 'ink' && ann.inkPaths) {
                return ann.inkPaths.map((pts, idx) => (
                  <polyline
                    key={`${ann.id}-${idx}`}
                    fill="none"
                    stroke={ann.style.color}
                    strokeWidth={(ann.style.strokeWidth ?? 2.5) / 800}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeOpacity={ann.style.opacity}
                    points={pts
                      .map((pt) => {
                        const [rx, ry] = canonicalPointToRotated(pt, rotation);
                        return `${rx},${ry}`;
                      })
                      .join(' ')}
                    onClick={handleErase}
                  />
                ));
              }
              return null;
            })}

            <rect
              ref={draftRectElRef}
              style={{ display: 'none' }}
              fill={highlightColor}
              fillOpacity={0.38}
              stroke="#CA8A04"
              strokeWidth={0.002}
            />
            <polyline
              ref={draftInkElRef}
              style={{ display: 'none' }}
              fill="none"
              stroke={userColor}
              strokeWidth={0.003}
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>

          {annotations
            .filter((a) => a.type === 'freetext' && a.rects[0])
            .map((ann) => {
              const dispRect = canonicalRectToRotated(ann.rects[0], rotation);
              return (
                <div
                  key={ann.id}
                  className="pdf-sticky-note"
                  style={{
                    left: `${dispRect.x * 100}%`,
                    top: `${dispRect.y * 100}%`,
                    borderLeftColor: ann.style.color,
                  }}
                  onClick={() => {
                    if (tool === 'erase' && canAnnotate) onDeleteAnnotation(ann.id);
                  }}
                  title={tool === 'erase' ? '点击删除此便利贴' : ann.content}
                >
                  {ann.content}
                </div>
              );
            })}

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
                <button className="btn btn-ghost btn-sm" onClick={() => setPendingNote(null)}>
                  取消
                </button>
                <button className="btn btn-primary btn-sm" onClick={commitPendingNote}>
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
// Main Desktop-Grade PDF Reader & Collaborative Annotator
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
  userId,
  userName,
  userColor,
  onPdfReplaced,
  onNotify,
}: PdfAnnotatorPaneProps) {
  const pdfModel = useMemo(() => new PdfYjsModel(ydoc), [ydoc]);
  const [pdfProxy, setPdfProxy] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [loadState, setLoadState] = useState<'loading' | 'ready' | 'password' | 'error'>('loading');
  const [loadError, setLoadError] = useState<string | null>(null);
  const [passwordInput, setPasswordInput] = useState('');
  const [pdfPassword, setPdfPassword] = useState<string | undefined>(undefined);
  const [reloadNonce, setReloadNonce] = useState(0);
  const [numPages, setNumPages] = useState(1);
  const [pageNumber, setPageNumber] = useState(1);
  const [scale, setScale] = useState(1.0);
  const [rotation, setRotation] = useState<0 | 90 | 180 | 270>(() => pdfModel.getRotation());
  const [viewMode, setViewMode] = useState<'continuous' | 'single'>('continuous');
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [sidebarTab, setSidebarTab] = useState<'thumbs' | 'outline'>('thumbs');
  const [outline, setOutline] = useState<PdfOutlineItem[]>([]);
  const [basePageSize, setBasePageSize] = useState({ width: 595, height: 842 });
  const [tool, setTool] = useState<ToolMode>('select');
  const [highlightColor, setHighlightColor] = useState('#FACC15');
  const [allAnnotations, setAllAnnotations] = useState<PdfAnnotationData[]>([]);
  const [uploading, setUploading] = useState(false);
  const [exporting, setExporting] = useState(false);

  // Cross-page Ctrl+F PDF text search
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [searchHits, setSearchHits] = useState<number[]>([]);
  const [searchCursor, setSearchCursor] = useState(0);
  const [searching, setSearching] = useState(false);

  const stageRef = useRef<HTMLDivElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const pageElsRef = useRef<Map<number, HTMLDivElement>>(new Map());
  const textCacheRef = useRef<Map<number, string>>(new Map());
  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const pageNumberRef = useRef(pageNumber);
  pageNumberRef.current = pageNumber;
  const docTitleRef = useRef(docTitle);
  docTitleRef.current = docTitle;

  const registerPageEl = useCallback((pNum: number, el: HTMLDivElement | null) => {
    if (el) pageElsRef.current.set(pNum, el);
    else pageElsRef.current.delete(pNum);
  }, []);

  const effectivePdfUrl = pdfUrlOverride || (baseAssetId ? `/api/assets/${baseAssetId}` : null);

  // Load PDF via HTTP 206 Range streaming (or browser IndexedDB bytes in static Demo Mode)
  useEffect(() => {
    if (!effectivePdfUrl && !baseAssetId) {
      setLoadState('error');
      setLoadError('当前 PDF 文档尚未关联底图文件，请点击右上角「替换 PDF」上传。');
      return;
    }
    textCacheRef.current.clear();
    let cancelled = false;
    let activeTask: pdfjsLib.PDFDocumentLoadingTask | null = null;
    setLoadState('loading');
    setLoadError(null);

    const loadDoc = async () => {
      if (pdfUrlOverride) {
        activeTask = pdfjsLib.getDocument({
          url: pdfUrlOverride,
          password: pdfPassword,
          disableAutoFetch: true,
          disableStream: false,
        });
      } else if (IS_DEMO_MODE && baseAssetId) {
        const bytes = await loadDemoAssetBytes(baseAssetId);
        if (cancelled) return;
        activeTask = pdfjsLib.getDocument({ data: bytes.slice(), password: pdfPassword });
      } else if (effectivePdfUrl) {
        activeTask = pdfjsLib.getDocument({
          url: effectivePdfUrl,
          password: pdfPassword,
          disableAutoFetch: true,
          disableStream: false,
        });
      } else {
        return;
      }
      const doc = await activeTask.promise;
      if (cancelled) return;
      setPdfProxy(doc);
      setLoadState('ready');
      setNumPages(doc.numPages);
      setPageNumber(1);

      try {
        const p1 = await doc.getPage(1);
        const vp1 = p1.getViewport({ scale: 1 });
        if (!cancelled) {
          const pageW = Math.floor(vp1.width);
          const pageH = Math.floor(vp1.height);
          setBasePageSize({ width: pageW, height: pageH });
          const stageW = stageRef.current?.clientWidth ?? 0;
          if (stageW > 120 && pageW > 0) {
            const fitted = Math.max(0.65, Math.min(1.1, Number(((stageW - 44) / pageW).toFixed(2))));
            setScale(fitted);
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
      console.error('[pdfjs] load error:', err);
      if (err?.name === 'PasswordException') {
        setLoadState('password');
        setLoadError(err?.code === 2 ? '打开密码不正确，请重新输入' : '该 PDF 已加密，请输入打开密码');
      } else {
        setLoadState('error');
        setLoadError(err?.message || 'PDF 加载失败，请检查文件是否完整或网络是否通畅');
      }
    });

    return () => {
      cancelled = true;
      textCacheRef.current.clear();
      if (activeTask) void activeTask.destroy();
    };
  }, [baseAssetId, pdfUrlOverride, effectivePdfUrl, pdfPassword, reloadNonce]);

  // Observe Yjs pdfLayers across all pages (annotations + persisted rotation)
  useEffect(() => {
    const layers = ydoc.getMap(YDOC_ROOTS.PDF_LAYERS);
    const um = new Y.UndoManager(layers, {
      trackedOrigins: new Set(['local-pdf', 'local-smart-transform']),
    });
    undoManagerRef.current = um;

    const refresh = () => {
      setAllAnnotations(pdfModel.listAnnotations());
      const syncedRot = pdfModel.getRotation();
      setRotation((prev) => (prev === syncedRot ? prev : syncedRot));
    };
    refresh();
    layers.observeDeep(refresh);
    return () => {
      layers.unobserveDeep(refresh);
      um.destroy();
    };
  }, [ydoc, pdfModel]);

  const annotationsByPage = useMemo(() => {
    const map = new Map<number, PdfAnnotationData[]>();
    for (const ann of allAnnotations) {
      const list = map.get(ann.pageNumber);
      if (list) list.push(ann);
      else map.set(ann.pageNumber, [ann]);
    }
    return map;
  }, [allAnnotations]);

  const defaultScaledDims = useMemo(() => {
    const rotated = rotation % 180 !== 0;
    const w = rotated ? basePageSize.height : basePageSize.width;
    const h = rotated ? basePageSize.width : basePageSize.height;
    return {
      width: Math.floor(w * scale),
      height: Math.floor(h * scale),
    };
  }, [basePageSize, scale, rotation]);

  const jumpToPage = useCallback(
    (target: number) => {
      const clamped = Math.max(1, Math.min(numPages, target));
      setPageNumber(clamped);
      if (viewMode === 'continuous') {
        const el = pageElsRef.current.get(clamped);
        el?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    },
    [numPages, viewMode],
  );

  // Track current visible page smoothly while scrolling in continuous mode
  useEffect(() => {
    if (viewMode !== 'continuous' || !stageRef.current) return;
    const stage = stageRef.current;
    let rafId: number | null = null;

    const onScroll = () => {
      if (rafId !== null) return;
      rafId = requestAnimationFrame(() => {
        rafId = null;
        const stageTop = stage.getBoundingClientRect().top + 80;
        let bestPage = pageNumberRef.current;
        let bestDist = Infinity;
        pageElsRef.current.forEach((el, pNum) => {
          const dist = Math.abs(el.getBoundingClientRect().top - stageTop);
          if (dist < bestDist) {
            bestDist = dist;
            bestPage = pNum;
          }
        });
        setPageNumber((prev) => (prev === bestPage ? prev : bestPage));
      });
    };

    stage.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      stage.removeEventListener('scroll', onScroll);
      if (rafId !== null) cancelAnimationFrame(rafId);
    };
  }, [viewMode]);

  // Fit-to-width helper (like Adobe Acrobat / Chrome PDF)
  const handleFitWidth = useCallback(() => {
    const stage = stageRef.current;
    if (!stage) return;
    const availW = Math.max(360, stage.clientWidth - 64);
    const baseW = rotation % 180 !== 0 ? basePageSize.height : basePageSize.width;
    const next = Math.max(0.5, Math.min(2.5, Number((availW / Math.max(1, baseW)).toFixed(2))));
    setScale(next);
  }, [basePageSize, rotation]);

  // Smooth Ctrl + Wheel zoom
  useEffect(() => {
    const stage = stageRef.current;
    if (!stage) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const delta = e.deltaY < 0 ? 0.12 : -0.12;
      setScale((s) => Math.max(0.5, Math.min(2.5, Number((s + delta).toFixed(2)))));
    };
    stage.addEventListener('wheel', onWheel, { passive: false });
    return () => stage.removeEventListener('wheel', onWheel);
  }, []);

  // Cross-page PDF text search
  useEffect(() => {
    if (!searchOpen || !pdfProxy || !searchQuery.trim()) {
      setSearchHits([]);
      setSearchCursor(0);
      return;
    }
    let cancelled = false;
    const needle = searchQuery.trim().toLowerCase();
    const timer = setTimeout(async () => {
      setSearching(true);
      const hits: number[] = [];
      for (let p = 1; p <= pdfProxy.numPages; p++) {
        if (cancelled) return;
        let pageText = textCacheRef.current.get(p);
        if (pageText === undefined) {
          try {
            const page = await pdfProxy.getPage(p);
            const tc = await page.getTextContent();
            pageText = tc.items.map((it: any) => it.str || '').join(' ').toLowerCase();
            textCacheRef.current.set(p, pageText);
          } catch {
            pageText = '';
          }
        }
        if (pageText.includes(needle)) hits.push(p);
      }
      if (!cancelled) {
        setSearchHits(hits);
        setSearchCursor(0);
        setSearching(false);
        if (hits.length > 0) jumpToPage(hits[0]);
      }
    }, 260);
    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [searchOpen, searchQuery, pdfProxy, jumpToPage]);

  // Desktop PDF reader keyboard shortcuts
  useEffect(() => {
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

      if (e.key === 'Escape') {
        if (searchOpen) {
          setSearchOpen(false);
          return;
        }
        setTool('select');
        return;
      }

      if (isTyping(e.target)) return;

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
          setScale((s) => Math.min(2.5, Number((s + 0.15).toFixed(2))));
        } else if (e.key === '-') {
          e.preventDefault();
          setScale((s) => Math.max(0.5, Number((s - 0.15).toFixed(2))));
        } else if (e.key === '0') {
          e.preventDefault();
          setScale(1.2);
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
  }, [numPages, pageNumber, viewMode, canAnnotate, searchOpen, jumpToPage]);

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

  const fetchVerifiedPdfBytes = async (): Promise<ArrayBuffer> => {
    if (pdfUrlOverride) {
      const res = await fetch(pdfUrlOverride);
      if (!res.ok) throw new Error(`拉取原始 PDF 失败（HTTP ${res.status}）`);
      return res.arrayBuffer();
    }
    if (IS_DEMO_MODE && baseAssetId) {
      return (await loadDemoAssetBytes(baseAssetId)).slice().buffer as ArrayBuffer;
    }
    if (!effectivePdfUrl) throw new Error('无可用的 PDF 文件地址');
    const res = await fetch(effectivePdfUrl);
    if (!res.ok) throw new Error(`拉取原始 PDF 失败（HTTP ${res.status}）`);
    return res.arrayBuffer();
  };

  const handleExportCleanPdf = async () => {
    if (!effectivePdfUrl && !baseAssetId) return;
    setExporting(true);
    try {
      const baseBytes = await fetchVerifiedPdfBytes();
      const blob = new Blob([baseBytes], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}-无批注原版.pdf`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.('已导出无批注原始 PDF 文件', 'success');
    } catch (err) {
      onNotify?.(`导出无批注 PDF 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  const handleExportFlattenedPdf = async () => {
    if (!effectivePdfUrl && !baseAssetId) return;
    setExporting(true);
    try {
      const { PDFDocument, degrees, rgb } = await import('pdf-lib');
      const baseBytes = await fetchVerifiedPdfBytes();
      const outDoc = await PDFDocument.load(baseBytes, { ignoreEncryption: true });
      const pages = outDoc.getPages();
      const allAnns = pdfModel.listAnnotations();

      for (const ann of allAnns) {
        const pg = pages[ann.pageNumber - 1];
        if (!pg) continue;
        const rawSize = pg.getSize();
        const cropBox = typeof pg.getCropBox === 'function' ? pg.getCropBox() : { x: 0, y: 0, width: rawSize.width, height: rawSize.height };
        const intrinsicRot = normalizePdfRotation(pg.getRotation().angle || 0);
        const col = hexToRgb01(ann.style.color);

        if (ann.type === 'highlight') {
          for (const r of ann.rects) {
            const pt = normalizedRectToPdfPointsWithBox(r, cropBox, intrinsicRot);
            pg.drawRectangle({
              x: pt.x,
              y: pt.y,
              width: pt.width,
              height: pt.height,
              color: rgb(col.r, col.g, col.b),
              opacity: 0.35,
            });
          }
        } else if (ann.type === 'freetext' && ann.rects[0]) {
          const noteText = ann.content || '批注';
          const { pngBytes, cssWidth, cssHeight } = await renderStickyNoteToPng(
            noteText,
            ann.style.color,
          );
          const pngImg = await outDoc.embedPng(pngBytes);
          const uprightW = intrinsicRot % 180 !== 0 ? cropBox.height : cropBox.width;
          const refViewportWidth = 714;
          const ptWidth = (cssWidth / refViewportWidth) * uprightW;
          const ptHeight = (cssHeight / refViewportWidth) * uprightW;
          const [ax, ay] = normalizedPointToPdfPointWithBox(
            [ann.rects[0].x, ann.rects[0].y],
            cropBox,
            intrinsicRot,
          );
          const clampedX = Math.max(cropBox.x + 4, Math.min(cropBox.x + cropBox.width - ptWidth - 4, ax));
          const clampedY = Math.max(cropBox.y + 4, Math.min(cropBox.y + cropBox.height - ptHeight - 4, ay - ptHeight));

          pg.drawImage(pngImg, {
            x: clampedX,
            y: clampedY,
            width: ptWidth,
            height: ptHeight,
          });
        } else if (ann.type === 'ink' && ann.inkPaths) {
          for (const path of ann.inkPaths) {
            for (let i = 1; i < path.length; i++) {
              const [sx, sy] = normalizedPointToPdfPointWithBox(path[i - 1], cropBox, intrinsicRot);
              const [ex, ey] = normalizedPointToPdfPointWithBox(path[i], cropBox, intrinsicRot);
              pg.drawLine({
                start: { x: sx, y: sy },
                end: { x: ex, y: ey },
                thickness: ann.style.strokeWidth ?? 2,
                color: rgb(col.r, col.g, col.b),
                opacity: ann.style.opacity,
              });
            }
          }
        }
      }

      if (rotation !== 0) {
        for (const pg of pages) {
          const currentAngle = pg.getRotation().angle || 0;
          pg.setRotation(degrees((currentAngle + rotation) % 360));
        }
      }

      const finalBytes = await outDoc.save();
      const blob = new Blob([new Uint8Array(finalBytes)], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}-含协同批注.pdf`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.('已固化导出含协同批注的 PDF 文件', 'success');
    } catch (err) {
      onNotify?.(`导出含批注 PDF 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  const renderedPageNumbers = useMemo(() => {
    if (viewMode === 'single') return [pageNumber];
    return Array.from({ length: numPages }, (_, i) => i + 1);
  }, [viewMode, pageNumber, numPages]);

  const activeSearchPage = searchHits.length > 0 ? searchHits[searchCursor] : null;

  return (
    <div className="engine-pane">
      <div className="editor-toolbar">
        <div className="toolbar-group">
          <button
            className={`tool-btn ${sidebarOpen ? 'active' : ''}`}
            onClick={() => setSidebarOpen((v) => !v)}
            title="显示/隐藏缩略图与书签目录"
          >
            <PanelLeft size={16} />
          </button>
          <button
            className={`tool-btn ${tool === 'select' ? 'active' : ''}`}
            onClick={() => setTool('select')}
            title="浏览与划选复制文字模式（V 或 Esc）"
          >
            <MousePointer size={16} />
          </button>
          <button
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
                  className={`bg-swatch ${highlightColor === c ? 'active' : ''}`}
                  style={{ backgroundColor: c, width: 14, height: 14 }}
                  onClick={() => setHighlightColor(c)}
                  title={`高亮颜色 ${c}`}
                />
              ))}
            </div>
          )}
          <button
            className={`tool-btn ${tool === 'ink' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('ink')}
            title="自由手绘墨迹（P）"
          >
            <PenTool size={16} />
          </button>
          <button
            className={`tool-btn ${tool === 'note' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('note')}
            title="点击页面添加便利贴批注（N）"
          >
            <StickyNote size={16} />
          </button>
          <button
            className={`tool-btn ${tool === 'erase' ? 'active' : ''}`}
            disabled={!canAnnotate}
            onClick={() => setTool('erase')}
            title="点击批注擦除（E）"
          >
            <Eraser size={16} />
          </button>
          <button
            className="tool-btn"
            disabled={!canAnnotate}
            onClick={() => undoManagerRef.current?.undo()}
            title="撤销自己的批注（Ctrl+Z）"
          >
            <Undo2 size={16} />
          </button>
          <button
            className="tool-btn"
            disabled={!canAnnotate}
            onClick={() => undoManagerRef.current?.redo()}
            title="重做批注（Ctrl+Y）"
          >
            <Redo2 size={16} />
          </button>
        </div>

        <div className="toolbar-divider" />

        <div className="toolbar-group">
          <button
            className="tool-btn"
            disabled={pageNumber <= 1}
            onClick={() => jumpToPage(pageNumber - 1)}
            title="上一页"
          >
            <ChevronLeft size={16} />
          </button>
          <span className="page-indicator">
            第 {pageNumber} / {numPages} 页
          </span>
          <button
            className="tool-btn"
            disabled={pageNumber >= numPages}
            onClick={() => jumpToPage(pageNumber + 1)}
            title="下一页"
          >
            <ChevronRight size={16} />
          </button>
          <button
            className={`slide-zoom-btn ${viewMode === 'continuous' ? 'active' : ''}`}
            onClick={() => setViewMode((m) => (m === 'continuous' ? 'single' : 'continuous'))}
            title="切换连续滚动阅读 / 单页阅读"
          >
            {viewMode === 'continuous' ? (
              <>
                <FileStack size={12} /> 连续滚动
              </>
            ) : (
              <>
                <BookOpen size={12} /> 单页模式
              </>
            )}
          </button>
        </div>

        <div className="toolbar-divider" />

        <div className="toolbar-group">
          <button
            className="tool-btn"
            onClick={() => setScale((s) => Math.max(0.5, Number((s - 0.15).toFixed(2))))}
            title="缩小（Ctrl+- / Ctrl+滚轮）"
          >
            <ZoomOut size={16} />
          </button>
          <span
            className="page-indicator"
            style={{ cursor: 'pointer' }}
            title="点击或按 Ctrl+0 还原 120%"
            onClick={() => setScale(1.2)}
          >
            {Math.round(scale * 100)}%
          </span>
          <button
            className="tool-btn"
            onClick={() => setScale((s) => Math.min(2.5, Number((s + 0.15).toFixed(2))))}
            title="放大（Ctrl++ / Ctrl+滚轮）"
          >
            <ZoomIn size={16} />
          </button>
          <button className="slide-zoom-btn" onClick={handleFitWidth} title="自适应页面宽度">
            <Maximize2 size={11} /> 适应宽度
          </button>
          <button
            className="tool-btn"
            onClick={() => {
              const next = normalizePdfRotation(rotation + 90);
              setRotation(next);
              if (canReplaceBase) {
                pdfModel.setRotation(next);
              }
            }}
            title={canReplaceBase ? '顺时针旋转 90°（同步保存至文档）' : '顺时针旋转 90°（本地视图）'}
          >
            <RotateCw size={15} />
          </button>
          <button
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
                className="btn btn-ghost btn-sm"
                disabled={uploading}
                onClick={() => fileInputRef.current?.click()}
              >
                <Upload size={14} /> {uploading ? '上传中...' : '替换 PDF'}
              </button>
            </>
          )}
          <button
            className="btn btn-ghost btn-sm"
            disabled={exporting || (!baseAssetId && !pdfUrlOverride)}
            onClick={handleExportCleanPdf}
            title="仅导出干净的无批注原始 PDF 文件"
          >
            <Download size={14} /> 无批注 PDF
          </button>
          <button
            className="btn btn-primary btn-sm"
            disabled={exporting || (!baseAssetId && !pdfUrlOverride)}
            onClick={handleExportFlattenedPdf}
            title="将所有高亮、手绘墨迹与中文便利贴批注一并固化导出为 PDF"
          >
            <Download size={14} /> {exporting ? '导出中...' : '含批注 PDF'}
          </button>
        </div>
      </div>

      {searchOpen && (
        <div className="in-doc-find-bar">
          <Search size={14} />
          <input
            ref={searchInputRef}
            type="text"
            placeholder="在全部 PDF 页面中搜索关键词（回车跳转匹配页）..."
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && searchHits.length > 0) {
                e.preventDefault();
                const next = e.shiftKey
                  ? (searchCursor - 1 + searchHits.length) % searchHits.length
                  : (searchCursor + 1) % searchHits.length;
                setSearchCursor(next);
                jumpToPage(searchHits[next]);
              }
            }}
          />
          <span className="muted-text">
            {searching
              ? '搜索中...'
              : searchHits.length > 0
                ? `${searchCursor + 1} / ${searchHits.length} 页命中（第 ${searchHits[searchCursor]} 页）`
                : '无匹配'}
          </span>
          <button
            className="tool-btn"
            disabled={searchHits.length === 0}
            onClick={() => {
              const prev = (searchCursor - 1 + searchHits.length) % searchHits.length;
              setSearchCursor(prev);
              jumpToPage(searchHits[prev]);
            }}
            title="上一个命中页"
          >
            <ChevronUp size={15} />
          </button>
          <button
            className="tool-btn"
            disabled={searchHits.length === 0}
            onClick={() => {
              const next = (searchCursor + 1) % searchHits.length;
              setSearchCursor(next);
              jumpToPage(searchHits[next]);
            }}
            title="下一个命中页"
          >
            <ChevronDown size={15} />
          </button>
          <button className="tool-btn" onClick={() => setSearchOpen(false)} title="关闭搜索">
            <X size={15} />
          </button>
        </div>
      )}

      <div className="pdf-workbench-body">
        {sidebarOpen && pdfProxy && (
          <aside className="pdf-thumb-sidebar">
            <div className="pdf-sidebar-tabs">
              <button
                className={sidebarTab === 'thumbs' ? 'active' : ''}
                onClick={() => setSidebarTab('thumbs')}
              >
                缩略图 ({numPages})
              </button>
              <button
                className={sidebarTab === 'outline' ? 'active' : ''}
                onClick={() => setSidebarTab('outline')}
              >
                目录 ({outline.length})
              </button>
            </div>
            {sidebarTab === 'thumbs' ? (
              <div className="pdf-thumb-list">
                {Array.from({ length: numPages }, (_, i) => i + 1).map((p) => (
                  <PdfThumbItem
                    key={p}
                    pdfProxy={pdfProxy}
                    pageNumber={p}
                    active={pageNumber === p}
                    annCount={annotationsByPage.get(p)?.length ?? 0}
                    rotation={rotation}
                    onSelect={jumpToPage}
                  />
                ))}
              </div>
            ) : (
              <div className="doc-outline-list">
                {outline.length === 0 ? (
                  <div className="doc-outline-empty">当前 PDF 未内置书签目录</div>
                ) : (
                  outline.map((item, idx) => (
                    <button
                      key={idx}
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
            )}
          </aside>
        )}

        <div
          ref={stageRef}
          className="pdf-scroll-stage pdf-continuous-stage"
          tabIndex={0}
        >
          {loadState === 'ready' && pdfProxy ? (
            renderedPageNumbers.map((pNum) => (
              <PdfPageView
                key={pNum}
                pdfProxy={pdfProxy}
                pageNumber={pNum}
                scale={scale}
                rotation={rotation}
                defaultDims={defaultScaledDims}
                tool={tool}
                highlightColor={highlightColor}
                canAnnotate={canAnnotate}
                userId={userId}
                userName={userName}
                userColor={userColor}
                annotations={annotationsByPage.get(pNum) ?? []}
                searchHighlightActive={activeSearchPage === pNum}
                searchQuery={searchOpen ? searchQuery : ''}
                onUpsertAnnotation={handleUpsertAnnotation}
                onDeleteAnnotation={handleDeleteAnnotation}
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
