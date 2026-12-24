import { memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
import {
  type DocRole,
  type SlideElementData,
  type SlidePageData,
  SlidesYjsModel,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownToLine,
  ArrowUpToLine,
  Bold,
  ChevronLeft,
  ChevronRight,
  Copy,
  Download,
  ImagePlus,
  Maximize2,
  Minus,
  Palette,
  Play,
  Plus,
  Redo2,
  Square,
  Trash2,
  Type,
  Undo2,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
  Sparkles,
} from 'lucide-react';
import { api } from '../api';
import { exportSlidesToPptxBlob } from '../exporters/pptxExporter';
import { fileToBase64, stripExtension } from '../fileUploadUtils';
import { type ResizeHandleDir, SlideSurface } from './SlideSurface';

interface SlideDeckPaneProps {
  ydoc: Y.Doc;
  provider: HocuspocusProvider;
  docId: string;
  docTitle: string;
  role: DocRole;
  canEdit: boolean;
  userId: string;
  userName: string;
  userColor: string;
  onPptReplaced?: (msg: string) => void;
  onOpenSmartTransform?: () => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

const BG_PRESETS = [
  { label: '经典白', value: '#FFFFFF' },
  { label: '深海蓝', value: '#0F172A' },
  { label: '晨雾灰', value: '#F8FAFC' },
  { label: '浅天蓝', value: '#EFF6FF' },
  { label: '薄荷绿', value: '#ECFDF5' },
  { label: '暖米黄', value: '#FFFBEB' },
];

const THUMB_PREVIEW_WIDTH = 158;

function isTypingInInput(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName;
  return tag === 'INPUT' || tag === 'TEXTAREA' || target.isContentEditable;
}

interface SlideThumbProps {
  page: SlidePageData;
  index: number;
  active: boolean;
  canEdit: boolean;
  canDelete: boolean;
  isDragOver?: boolean;
  peers?: Array<{ name: string; color: string }>;
  onSelect: (slideId: string) => void;
  onDuplicate: (slideId: string) => void;
  onDelete: (slideId: string) => void;
  onDragStartThumb?: (idx: number) => void;
  onDragOverThumb?: (idx: number) => void;
  onDropThumb?: (idx: number) => void;
  onDragEndThumb?: () => void;
}

const SlideThumbItem = memo(function SlideThumbItem({
  page,
  index,
  active,
  canEdit,
  canDelete,
  isDragOver = false,
  peers,
  onSelect,
  onDuplicate,
  onDelete,
  onDragStartThumb,
  onDragOverThumb,
  onDropThumb,
  onDragEndThumb,
}: SlideThumbProps) {
  const slideW = page.slideWidth ?? 960;
  const thumbScale = THUMB_PREVIEW_WIDTH / slideW;
  return (
    <div
      draggable={canEdit}
      onDragStart={() => onDragStartThumb?.(index)}
      onDragOver={(e) => {
        if (!canEdit) return;
        e.preventDefault();
        onDragOverThumb?.(index);
      }}
      onDrop={(e) => {
        if (!canEdit) return;
        e.preventDefault();
        onDropThumb?.(index);
      }}
      onDragEnd={() => onDragEndThumb?.()}
      className={`slide-thumb-card ${active ? 'active' : ''} ${isDragOver ? 'thumb-drag-over' : ''}`}
      onClick={() => onSelect(page.id)}
      title={canEdit ? '点击切换页面，上下拖拽可调整幻灯片顺序' : undefined}
    >
      <div className="slide-thumb-header">
        <span className="slide-thumb-num">{index + 1}</span>
        {canEdit && (
          <div className="slide-thumb-actions" onClick={(e) => e.stopPropagation()}>
            <button
              className="icon-btn-dark"
              title="复制当前页（Ctrl+D）"
              onClick={() => onDuplicate(page.id)}
            >
              <Copy size={12} />
            </button>
            {canDelete && (
              <button
                className="icon-btn-dark danger"
                title="删除当前页"
                onClick={() => onDelete(page.id)}
              >
                <Trash2 size={12} />
              </button>
            )}
          </div>
        )}
      </div>
      <div className="slide-thumb-live-frame">
        <SlideSurface page={page} scale={thumbScale} interactive={false} />
      </div>
      {peers && peers.length > 0 && (
        <div className="slide-thumb-peers">
          {peers.map((p, i) => (
            <span
              key={i}
              className="mini-peer-dot"
              style={{ backgroundColor: p.color }}
              title={`${p.name} 正在查看此页`}
            />
          ))}
        </div>
      )}
    </div>
  );
});

function SlideDeckPaneImpl({
  ydoc,
  provider,
  docId,
  docTitle,
  role,
  canEdit,
  userId,
  userName,
  userColor,
  onPptReplaced,
  onOpenSmartTransform,
  onNotify,
}: SlideDeckPaneProps) {
  const model = useMemo(() => new SlidesYjsModel(ydoc), [ydoc]);
  const [slides, setSlides] = useState<SlidePageData[]>([]);
  const [activeSlideId, setActiveSlideId] = useState<string | null>(null);
  const [selectedElId, setSelectedElId] = useState<string | null>(null);
  const [editingElId, setEditingElId] = useState<string | null>(null);
  const [presenting, setPresenting] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [importingPpt, setImportingPpt] = useState(false);
  const [uploadingImage, setUploadingImage] = useState(false);
  const [snapGuides, setSnapGuides] = useState<{ x?: number; y?: number }>({});
  const [resizePreview, setResizePreview] = useState<{
    elId: string;
    x: number;
    y: number;
    w: number;
    h: number;
  } | null>(null);
  const [dragThumbIdx, setDragThumbIdx] = useState<number | null>(null);
  const [overThumbIdx, setOverThumbIdx] = useState<number | null>(null);
  const [zoomMode, setZoomMode] = useState<'fit' | number>('fit');
  const [stageBoxSize, setStageBoxSize] = useState({ width: 960, height: 600 });
  const [presentViewport, setPresentViewport] = useState(() => ({
    width: window.innerWidth,
    height: window.innerHeight,
  }));
  const [peerSlides, setPeerSlides] = useState<
    Record<string, Array<{ name: string; color: string }>>
  >({});
  // Local text draft cache for 0ms keystroke latency before 40ms Yjs coalesced commit
  const [textDrafts, setTextDrafts] = useState<Record<string, string>>({});

  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const stageScrollRef = useRef<HTMLDivElement | null>(null);
  const pptFileInputRef = useRef<HTMLInputElement | null>(null);
  const slideImgInputRef = useRef<HTMLInputElement | null>(null);
  const docTitleRef = useRef(docTitle);
  docTitleRef.current = docTitle;

  const textFlushTimersRef = useRef<
    Map<string, { timer: ReturnType<typeof setTimeout>; commit: () => void }>
  >(new Map());
  const activeResizeCleanupRef = useRef<(() => void) | null>(null);

  const flushAllPendingText = useCallback(() => {
    const entries = Array.from(textFlushTimersRef.current.entries());
    textFlushTimersRef.current.clear();
    for (const [, entry] of entries) {
      clearTimeout(entry.timer);
      try {
        entry.commit();
      } catch {
        // ignore if doc destroyed
      }
    }
  }, []);

  // 60FPS zero-rerender GPU drag state + smart magnetic alignment targets
  const dragRef = useRef<{
    slideId: string;
    elId: string;
    node: HTMLElement;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    elW: number;
    elH: number;
    snapTargetsX: number[];
    snapTargetsY: number[];
    scale: number;
    slideW: number;
    slideH: number;
    dxLogical: number;
    dyLogical: number;
    finalX: number;
    finalY: number;
    rafId: number | null;
  } | null>(null);

  // 60FPS live 8-handle resize state
  const resizeRef = useRef<{
    slideId: string;
    elId: string;
    dir: ResizeHandleDir;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
    scale: number;
    lastRect: { x: number; y: number; w: number; h: number };
  } | null>(null);

  useEffect(() => {
    const slidesRoot = ydoc.getMap(YDOC_ROOTS.SLIDES);
    const um = new Y.UndoManager(slidesRoot, {
      trackedOrigins: new Set(['local-slide', 'local-smart-transform']),
    });
    undoManagerRef.current = um;

    const refresh = () => {
      const list = model.listSlides();
      setSlides(list);
      setActiveSlideId((prev) =>
        prev && list.some((s) => s.id === prev) ? prev : (list[0]?.id ?? null),
      );
    };

    refresh();
    slidesRoot.observeDeep(refresh);
    const onGlobalFlush = () => flushAllPendingText();
    window.addEventListener('office:flush-pending', onGlobalFlush);
    window.addEventListener('beforeunload', onGlobalFlush);
    return () => {
      window.removeEventListener('office:flush-pending', onGlobalFlush);
      window.removeEventListener('beforeunload', onGlobalFlush);
      activeResizeCleanupRef.current?.();
      flushAllPendingText();
      slidesRoot.unobserveDeep(refresh);
      um.destroy();
    };
  }, [ydoc, model, flushAllPendingText]);

  // Measure center stage viewport via ResizeObserver for pixel-exact 1:1 auto-fit scaling
  useEffect(() => {
    const container = stageScrollRef.current;
    if (!container) return;
    const updateSize = () => {
      setStageBoxSize({
        width: Math.max(320, container.clientWidth - 56),
        height: Math.max(240, container.clientHeight - 108),
      });
    };
    updateSize();
    const ro = new ResizeObserver(updateSize);
    ro.observe(container);
    return () => ro.disconnect();
  }, []);

  // Track window resize for fullscreen F5 presentation scaling
  useEffect(() => {
    if (!presenting) return;
    const onResize = () =>
      setPresentViewport({ width: window.innerWidth, height: window.innerHeight });
    onResize();
    window.addEventListener('resize', onResize);
    return () => window.removeEventListener('resize', onResize);
  }, [presenting]);

  useEffect(() => {
    provider.awareness?.setLocalStateField('user', {
      name: userName,
      color: userColor,
    });
    provider.awareness?.setLocalStateField('activeSlideId', activeSlideId);
  }, [provider, activeSlideId, userName, userColor]);

  useEffect(() => {
    let lastSig = '';
    const updatePeers = () => {
      const states = provider.awareness?.getStates();
      if (!states) return;
      const bySlide: Record<string, Array<{ name: string; color: string }>> = {};
      states.forEach((st) => {
        const sid = st.activeSlideId as string | undefined;
        const u = st.user as { name?: string; color?: string } | undefined;
        if (sid && u?.name) {
          if (!bySlide[sid]) bySlide[sid] = [];
          bySlide[sid].push({ name: u.name, color: u.color ?? '#2563EB' });
        }
      });
      const sig = JSON.stringify(bySlide);
      if (sig !== lastSig) {
        lastSig = sig;
        setPeerSlides(bySlide);
      }
    };
    provider.awareness?.on('change', updatePeers);
    updatePeers();
    return () => {
      provider.awareness?.off('change', updatePeers);
    };
  }, [provider]);

  const activeIndex = slides.findIndex((s) => s.id === activeSlideId);
  const activeSlide = activeIndex >= 0 ? slides[activeIndex] : slides[0] ?? null;
  const slideW = activeSlide?.slideWidth ?? 960;
  const slideH = activeSlide?.slideHeight ?? 540;

  const fitScale = useMemo(() => {
    const sw = stageBoxSize.width / slideW;
    const sh = stageBoxSize.height / slideH;
    return Math.max(0.35, Math.min(1.5, Math.min(sw, sh)));
  }, [stageBoxSize, slideW, slideH]);

  const stageScale = zoomMode === 'fit' ? fitScale : zoomMode;

  const presentScale = useMemo(() => {
    const availW = Math.max(320, presentViewport.width - 48);
    const availH = Math.max(240, presentViewport.height - 120);
    return Math.min(availW / slideW, availH / slideH);
  }, [presentViewport, slideW, slideH]);

  const selectedEl = useMemo(
    () => activeSlide?.elements.find((e) => e.id === selectedElId) ?? null,
    [activeSlide, selectedElId],
  );

  // Full native PowerPoint / WPS Presentation keyboard shortcuts
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector('.modal-backdrop')) return;
      if (presenting) {
        if (e.key === 'Escape') {
          e.preventDefault();
          setPresenting(false);
        } else if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
          e.preventDefault();
          if (activeIndex < slides.length - 1) setActiveSlideId(slides[activeIndex + 1].id);
        } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
          e.preventDefault();
          if (activeIndex > 0) setActiveSlideId(slides[activeIndex - 1].id);
        } else if (e.key === 'Home' && slides.length > 0) {
          e.preventDefault();
          setActiveSlideId(slides[0].id);
        } else if (e.key === 'End' && slides.length > 0) {
          e.preventDefault();
          setActiveSlideId(slides[slides.length - 1].id);
        }
        return;
      }

      if (e.key === 'F5') {
        e.preventDefault();
        if (!e.shiftKey && slides.length > 0) setActiveSlideId(slides[0].id);
        setPresenting(true);
        return;
      }

      const mod = e.ctrlKey || e.metaKey;
      const typing = isTypingInInput(e.target);

      if (e.key === 'Escape') {
        if (editingElId) {
          setEditingElId(null);
        } else if (typing && e.target instanceof HTMLElement) {
          e.target.blur();
        } else {
          setSelectedElId(null);
        }
        return;
      }

      if (e.key === 'PageDown' && !typing) {
        e.preventDefault();
        if (activeIndex < slides.length - 1) {
          setActiveSlideId(slides[activeIndex + 1].id);
          setSelectedElId(null);
          setEditingElId(null);
        }
        return;
      }
      if (e.key === 'PageUp' && !typing) {
        e.preventDefault();
        if (activeIndex > 0) {
          setActiveSlideId(slides[activeIndex - 1].id);
          setSelectedElId(null);
          setEditingElId(null);
        }
        return;
      }

      if (!canEdit) return;

      if (e.key === 'Enter' && !typing && selectedEl && selectedEl.type !== 'image' && selectedEl.type !== 'line' && selectedEl.type !== 'table') {
        e.preventDefault();
        setEditingElId(selectedEl.id);
        return;
      }

      if (mod && !typing) {
        const key = e.key.toLowerCase();
        if (key === 'z' && !e.shiftKey) {
          e.preventDefault();
          undoManagerRef.current?.undo();
          return;
        }
        if (key === 'y' || (key === 'z' && e.shiftKey)) {
          e.preventDefault();
          undoManagerRef.current?.redo();
          return;
        }
      }

      if (mod && !typing && e.key.toLowerCase() === 'm' && !e.shiftKey) {
        e.preventDefault();
        flushAllPendingText();
        const created = model.addSlide(
          { title: `第 ${slides.length + 1} 页`, slideWidth: slideW, slideHeight: slideH },
          activeIndex >= 0 ? activeIndex + 1 : undefined,
        );
        setActiveSlideId(created.id);
        setSelectedElId(null);
        setEditingElId(null);
        return;
      }

      if (mod && !typing && e.key.toLowerCase() === 'd' && activeSlide) {
        e.preventDefault();
        flushAllPendingText();
        if (selectedEl) {
          const { id: _ignore, ...rest } = selectedEl;
          const cloned = model.addElement(activeSlide.id, {
            ...rest,
            x: Math.min(slideW - 60, selectedEl.x + 20),
            y: Math.min(slideH - 40, selectedEl.y + 20),
          });
          if (cloned) setSelectedElId(cloned.id);
        } else {
          const copy = model.duplicateSlide(activeSlide.id);
          if (copy) setActiveSlideId(copy.id);
        }
        return;
      }

      if (mod && !typing && activeSlide && selectedEl) {
        const key = e.key.toLowerCase();
        if (key === 'b') {
          e.preventDefault();
          const nextBold = !selectedEl.bold;
          model.updateElement(activeSlide.id, selectedEl.id, {
            bold: nextBold,
            paragraphs: selectedEl.paragraphs?.map((p) => ({
              ...p,
              runs: p.runs.map((r) => ({ ...r, bold: nextBold })),
            })),
          });
          return;
        }
        if (e.key === ']' || e.key === '[') {
          e.preventDefault();
          const delta = e.key === ']' ? 2 : -2;
          const nextSz = Math.max(8, Math.min(72, Math.round((selectedEl.fontSize ?? 16) + delta)));
          model.updateElement(activeSlide.id, selectedEl.id, {
            fontSize: nextSz,
            paragraphs: selectedEl.paragraphs?.map((p) => ({
              ...p,
              runs: p.runs.map((r) => ({
                ...r,
                fontSize: Math.max(8, Math.min(72, Math.round((r.fontSize ?? selectedEl.fontSize ?? 16) + delta))),
              })),
            })),
          });
          return;
        }
      }

      if (!typing && activeSlide && selectedEl) {
        if (e.key === 'Delete' || e.key === 'Backspace') {
          e.preventDefault();
          model.deleteElement(activeSlide.id, selectedEl.id);
          setSelectedElId(null);
          setEditingElId(null);
          return;
        }
        const step = e.shiftKey ? 10 : 2;
        if (e.key === 'ArrowLeft') {
          e.preventDefault();
          model.updateElement(activeSlide.id, selectedEl.id, { x: Math.max(0, selectedEl.x - step) });
        } else if (e.key === 'ArrowRight') {
          e.preventDefault();
          model.updateElement(activeSlide.id, selectedEl.id, { x: Math.min(slideW - 20, selectedEl.x + step) });
        } else if (e.key === 'ArrowUp') {
          e.preventDefault();
          model.updateElement(activeSlide.id, selectedEl.id, { y: Math.max(0, selectedEl.y - step) });
        } else if (e.key === 'ArrowDown') {
          e.preventDefault();
          model.updateElement(activeSlide.id, selectedEl.id, { y: Math.min(slideH - 20, selectedEl.y + step) });
        }
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [presenting, activeIndex, activeSlide, selectedEl, editingElId, slides, canEdit, model, slideW, slideH, flushAllPendingText]);

  // 60FPS GPU drag inside scaled logical coordinate space
  const handleElementPointerDown = useCallback(
    (e: React.PointerEvent, el: SlideElementData) => {
      if (!canEdit || presenting || !activeSlide || editingElId === el.id) return;
      if ((e.target as HTMLElement).tagName === 'TEXTAREA') return;
      e.stopPropagation();
      setSelectedElId(el.id);
      if (editingElId && editingElId !== el.id) setEditingElId(null);

      const node = e.currentTarget as HTMLElement;
      node.style.willChange = 'transform';

      // Precompute magnetic alignment snap lines (slide center + margins + sibling edges/centers)
      const targetsX: number[] = [slideW / 2, 48, slideW - 48];
      const targetsY: number[] = [slideH / 2, 36, slideH - 36];
      for (const sib of activeSlide.elements) {
        if (sib.id === el.id) continue;
        targetsX.push(sib.x, sib.x + sib.w / 2, sib.x + sib.w);
        targetsY.push(sib.y, sib.y + sib.h / 2, sib.y + sib.h);
      }

      dragRef.current = {
        slideId: activeSlide.id,
        elId: el.id,
        node,
        startClientX: e.clientX,
        startClientY: e.clientY,
        origX: el.x,
        origY: el.y,
        elW: el.w,
        elH: el.h,
        snapTargetsX: targetsX,
        snapTargetsY: targetsY,
        scale: stageScale,
        slideW,
        slideH,
        dxLogical: 0,
        dyLogical: 0,
        finalX: el.x,
        finalY: el.y,
        rafId: null,
      };
      node.setPointerCapture(e.pointerId);
    },
    [canEdit, presenting, activeSlide, editingElId, stageScale, slideW, slideH],
  );

  const handleElementPointerMove = useCallback((e: React.PointerEvent) => {
    const d = dragRef.current;
    if (!d) return;
    const rawDx = (e.clientX - d.startClientX) / d.scale;
    const rawDy = (e.clientY - d.startClientY) / d.scale;
    let nextX = Math.max(-40, Math.min(d.slideW - 10, Math.round((d.origX + rawDx) * 10) / 10));
    let nextY = Math.max(-40, Math.min(d.slideH - 10, Math.round((d.origY + rawDy) * 10) / 10));

    // Smart magnetic alignment snap (hold Alt to disable snap temporarily)
    const SNAP_TOL = 6;
    let guideX: number | undefined;
    let guideY: number | undefined;

    if (!e.altKey) {
      let bestDx = SNAP_TOL + 1;
      for (const tx of d.snapTargetsX) {
        for (const offset of [0, d.elW / 2, d.elW]) {
          const diff = tx - (nextX + offset);
          if (Math.abs(diff) < bestDx) {
            bestDx = Math.abs(diff);
            nextX = Math.round((tx - offset) * 10) / 10;
            guideX = tx;
          }
        }
      }
      let bestDy = SNAP_TOL + 1;
      for (const ty of d.snapTargetsY) {
        for (const offset of [0, d.elH / 2, d.elH]) {
          const diff = ty - (nextY + offset);
          if (Math.abs(diff) < bestDy) {
            bestDy = Math.abs(diff);
            nextY = Math.round((ty - offset) * 10) / 10;
            guideY = ty;
          }
        }
      }
    }

    d.finalX = nextX;
    d.finalY = nextY;
    d.dxLogical = nextX - d.origX;
    d.dyLogical = nextY - d.origY;

    if (d.rafId === null) {
      d.rafId = requestAnimationFrame(() => {
        if (!dragRef.current) return;
        dragRef.current.rafId = null;
        dragRef.current.node.style.translate = `${dragRef.current.dxLogical}px ${dragRef.current.dyLogical}px`;
        setSnapGuides((prev) =>
          prev.x === guideX && prev.y === guideY ? prev : { x: guideX, y: guideY },
        );
      });
    }
  }, []);

  const handleElementPointerUp = useCallback(() => {
    const d = dragRef.current;
    if (!d) return;
    dragRef.current = null;
    if (d.rafId !== null) cancelAnimationFrame(d.rafId);
    d.node.style.translate = '';
    d.node.style.willChange = '';
    setSnapGuides({});
    if (d.finalX !== d.origX || d.finalY !== d.origY) {
      model.updateElement(d.slideId, d.elId, { x: d.finalX, y: d.finalY });
    }
  }, [model]);

  // 8-handle live resize: local preview during drag, single atomic Yjs commit on pointerup/cancel!
  const handleResizePointerDown = useCallback(
    (e: React.PointerEvent, el: SlideElementData, dir: ResizeHandleDir) => {
      if (!canEdit || !activeSlide) return;
      e.preventDefault();
      e.stopPropagation();
      activeResizeCleanupRef.current?.();

      resizeRef.current = {
        slideId: activeSlide.id,
        elId: el.id,
        dir,
        startClientX: e.clientX,
        startClientY: e.clientY,
        origX: el.x,
        origY: el.y,
        origW: el.w,
        origH: el.h,
        scale: stageScale,
        lastRect: { x: el.x, y: el.y, w: el.w, h: el.h },
      };

      const onMove = (ev: PointerEvent) => {
        const r = resizeRef.current;
        if (!r) return;
        const dx = (ev.clientX - r.startClientX) / r.scale;
        const dy = (ev.clientY - r.startClientY) / r.scale;
        let { origX: nx, origY: ny, origW: nw, origH: nh } = r;

        if (r.dir.includes('e')) nw = Math.max(16, r.origW + dx);
        if (r.dir.includes('s')) nh = Math.max(12, r.origH + dy);
        if (r.dir.includes('w')) {
          const clampedDx = Math.min(dx, r.origW - 16);
          nx = r.origX + clampedDx;
          nw = r.origW - clampedDx;
        }
        if (r.dir.includes('n')) {
          const clampedDy = Math.min(dy, r.origH - 12);
          ny = r.origY + clampedDy;
          nh = r.origH - clampedDy;
        }
        r.lastRect = {
          x: Math.round(nx * 10) / 10,
          y: Math.round(ny * 10) / 10,
          w: Math.round(nw * 10) / 10,
          h: Math.round(nh * 10) / 10,
        };
        setResizePreview({ elId: r.elId, ...r.lastRect });
      };

      const finish = (commit: boolean) => {
        const r = resizeRef.current;
        resizeRef.current = null;
        activeResizeCleanupRef.current = null;
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        window.removeEventListener('pointercancel', onCancel);
        setResizePreview(null);
        if (
          commit &&
          r &&
          (r.lastRect.x !== r.origX ||
            r.lastRect.y !== r.origY ||
            r.lastRect.w !== r.origW ||
            r.lastRect.h !== r.origH)
        ) {
          model.updateElement(r.slideId, r.elId, r.lastRect);
        }
      };

      const onUp = () => finish(true);
      const onCancel = () => finish(false);
      activeResizeCleanupRef.current = () => finish(false);

      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      window.addEventListener('pointercancel', onCancel);
    },
    [canEdit, activeSlide, stageScale, model],
  );

  const handleTextChange = useCallback(
    (slideId: string, el: SlideElementData, val: string) => {
      const draftKey = `${slideId}:${el.id}`;
      setTextDrafts((prev) => ({ ...prev, [draftKey]: val }));

      const prevEntry = textFlushTimersRef.current.get(draftKey);
      if (prevEntry) clearTimeout(prevEntry.timer);

      const commit = () => {
        // Preserve imported base paragraph/run typography instead of wiping formatting!
        const firstPara = el.paragraphs?.[0];
        const firstRun = firstPara?.runs?.[0];
        const lines = val.split('\n');
        const preservedParagraphs =
          el.paragraphs && el.paragraphs.length > 0
            ? lines.map((line, idx) => {
                const tplPara = el.paragraphs?.[idx] ?? firstPara;
                const tplRun = tplPara?.runs?.[0] ?? firstRun;
                return {
                  ...(tplPara ?? {}),
                  runs: [{ ...(tplRun ?? {}), text: line }],
                };
              })
            : undefined;
        model.updateElement(slideId, el.id, {
          content: val,
          paragraphs: preservedParagraphs,
          ...(firstRun?.fontSize && !el.fontSize ? { fontSize: firstRun.fontSize } : {}),
          ...(firstRun?.fontFamily && !el.fontFamily ? { fontFamily: firstRun.fontFamily } : {}),
          ...(firstRun?.color && !el.textColor ? { textColor: firstRun.color } : {}),
          ...(firstRun?.bold !== undefined && el.bold === undefined ? { bold: firstRun.bold } : {}),
          ...(firstPara?.align && !el.align ? { align: firstPara.align } : {}),
        });
        if (el.type === 'title') {
          model.updateSlide(slideId, {
            title: lines[0].slice(0, 30) || '未命名页',
          });
        }
        setTextDrafts((prev) => {
          if (!(draftKey in prev)) return prev;
          const copy = { ...prev };
          delete copy[draftKey];
          return copy;
        });
      };

      const timer = setTimeout(() => {
        textFlushTimersRef.current.delete(draftKey);
        commit();
      }, 45);
      textFlushTimersRef.current.set(draftKey, { timer, commit });
    },
    [model],
  );

  const handleAddElement = (type: 'title' | 'text' | 'card') => {
    if (!activeSlide || !canEdit) return;
    const isDark = activeSlide.background === '#0F172A';
    const created = model.addElement(activeSlide.id, {
      type,
      x: 100 + (activeSlide.elements.length % 4) * 28,
      y: 100 + (activeSlide.elements.length % 4) * 24,
      w: type === 'title' ? 720 : type === 'card' ? 280 : 380,
      h: type === 'title' ? 62 : type === 'card' ? 190 : 100,
      content:
        type === 'title'
          ? '双击编辑新标题文本'
          : type === 'card'
            ? '要点卡片标题\n\n双击此处编辑详细内容...'
            : '双击编辑正文内容',
      bgColor: type === 'card' ? '#EFF6FF' : undefined,
      borderColor: type === 'card' ? '#BFDBFE' : undefined,
      borderWidth: type === 'card' ? 1 : undefined,
      borderRadius: type === 'card' ? 10 : undefined,
      textColor: type === 'card' ? '#1E3A8A' : isDark ? '#F8FAFC' : '#0F172A',
      fontSize: type === 'title' ? 30 : 16,
      bold: type === 'title',
      align: 'left',
      valign: 'top',
    });
    if (created) {
      setSelectedElId(created.id);
      setEditingElId(created.id);
    }
  };

  const handleReplacePptFile = async (file: File) => {
    if (!canEdit) return;
    setImportingPpt(true);
    try {
      const base64 = await fileToBase64(file);
      const res = await api.replacePptAsset(
        userId,
        docId,
        file.name,
        base64,
        stripExtension(file.name),
      );
      onPptReplaced?.(`已高保真重新导入「${file.name}」（${res.importSummary}）`);
    } catch (err) {
      onNotify?.(`导入 PPT 失败：${(err as Error).message}`, 'error');
    } finally {
      setImportingPpt(false);
    }
  };

  const handleExportPptx = async () => {
    setExporting(true);
    try {
      flushAllPendingText();
      const latestSlides = model.listSlides();
      const blob = await exportSlidesToPptxBlob(latestSlides, docTitleRef.current);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}.pptx`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.(`已导出高保真 PowerPoint 文件「${docTitleRef.current}.pptx」`, 'success');
    } catch (err) {
      onNotify?.(`导出 PPT 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  const handleSelectThumb = useCallback(
    (sid: string) => {
      flushAllPendingText();
      setActiveSlideId(sid);
      setSelectedElId(null);
      setEditingElId(null);
    },
    [flushAllPendingText],
  );

  const handleDuplicateThumb = useCallback(
    (sid: string) => {
      const copy = model.duplicateSlide(sid);
      if (copy) setActiveSlideId(copy.id);
    },
    [model],
  );

  const handleDeleteThumb = useCallback(
    (sid: string) => {
      model.deleteSlide(sid);
    },
    [model],
  );

  const handleInsertImageFile = async (file: File) => {
    if (!activeSlide || !canEdit) return;
    setUploadingImage(true);
    try {
      const dataBase64 = await fileToBase64(file);
      const uploaded = await api.uploadImageAsset(userId, {
        fileName: file.name,
        mimeType: file.type || 'image/png',
        dataBase64,
      });
      const added = model.addElement(activeSlide.id, {
        type: 'image',
        x: Math.round(slideW * 0.25),
        y: Math.round(slideH * 0.2),
        w: Math.round(slideW * 0.45),
        h: Math.round(slideH * 0.45),
        content: file.name,
        imageUrl: uploaded.url,
        borderRadius: 6,
      });
      if (added) setSelectedElId(added.id);
    } catch (err) {
      onNotify?.(`插入图片失败：${(err as Error).message}`, 'error');
    } finally {
      setUploadingImage(false);
    }
  };

  const applyElementAlign = (align: 'left' | 'center' | 'right') => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    model.updateElement(activeSlide.id, selectedEl.id, {
      align,
      paragraphs: selectedEl.paragraphs?.map((p) => ({ ...p, align })),
    });
  };

  const applyElementBold = () => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    const next = !selectedEl.bold;
    model.updateElement(activeSlide.id, selectedEl.id, {
      bold: next,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({ ...r, bold: next })),
      })),
    });
  };

  const applyElementFontDelta = (delta: number) => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    const nextSz = Math.max(8, Math.min(72, Math.round((selectedEl.fontSize ?? 16) + delta)));
    model.updateElement(activeSlide.id, selectedEl.id, {
      fontSize: nextSz,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({
          ...r,
          fontSize: Math.max(8, Math.min(72, Math.round((r.fontSize ?? selectedEl.fontSize ?? 16) + delta))),
        })),
      })),
    });
  };

  return (
    <div className="engine-pane">
      {/* 演示文稿专属工具栏 */}
      <div className="editor-toolbar">
        <div className="toolbar-group">
          <button
            className="tool-btn"
            disabled={!canEdit}
            onClick={() => undoManagerRef.current?.undo()}
            title="个人独立撤销（Ctrl+Z）"
          >
            <Undo2 size={16} />
          </button>
          <button
            className="tool-btn"
            disabled={!canEdit}
            onClick={() => undoManagerRef.current?.redo()}
            title="个人独立重做（Ctrl+Y）"
          >
            <Redo2 size={16} />
          </button>
        </div>

        <div className="toolbar-divider" />

        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit}
          title="新建一页幻灯片（Ctrl+M）"
          onClick={() => {
            const s = model.addSlide(
              { title: `第 ${slides.length + 1} 页`, slideWidth: slideW, slideHeight: slideH },
              activeIndex >= 0 ? activeIndex + 1 : undefined,
            );
            setActiveSlideId(s.id);
          }}
        >
          <Plus size={14} /> 新建页
        </button>
        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit || !activeSlide}
          onClick={() => handleAddElement('title')}
        >
          <Type size={14} /> 标题
        </button>
        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit || !activeSlide}
          onClick={() => handleAddElement('text')}
        >
          <Type size={14} /> 文本框
        </button>
        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit || !activeSlide}
          onClick={() => handleAddElement('card')}
        >
          <Square size={14} /> 卡片
        </button>
        <input
          ref={slideImgInputRef}
          type="file"
          accept="image/png,image/jpeg,image/webp,image/gif,image/svg+xml"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void handleInsertImageFile(f);
            e.target.value = '';
          }}
        />
        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit || !activeSlide || uploadingImage}
          title="上传本地高清图片并插入到当前幻灯片（自动同步至 S3）"
          onClick={() => slideImgInputRef.current?.click()}
        >
          <ImagePlus size={14} /> {uploadingImage ? '上传中...' : '插图'}
        </button>

        {/* 选中元素快捷格式条 + 图层置顶/置底 */}
        {canEdit && selectedEl && activeSlide && (
          <>
            <div className="toolbar-divider" />
            <div className="toolbar-group">
              <button
                className="tool-btn"
                title="置于顶层"
                onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'front')}
              >
                <ArrowUpToLine size={14} />
              </button>
              <button
                className="tool-btn"
                title="置于底层"
                onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'back')}
              >
                <ArrowDownToLine size={14} />
              </button>
              <button
                className={`tool-btn ${selectedEl.bold ? 'active' : ''}`}
                title="加粗（Ctrl+B）"
                onClick={applyElementBold}
              >
                <Bold size={14} />
              </button>
              <button
                className="tool-btn"
                title="缩小字号（Ctrl+[）"
                onClick={() => applyElementFontDelta(-2)}
              >
                <Minus size={13} />
              </button>
              <span className="slide-zoom-label">{Math.round(selectedEl.fontSize ?? 16)}px</span>
              <button
                className="tool-btn"
                title="增大字号（Ctrl+]）"
                onClick={() => applyElementFontDelta(2)}
              >
                <Plus size={13} />
              </button>
              <button
                className={`tool-btn ${selectedEl.align === 'left' ? 'active' : ''}`}
                title="左对齐"
                onClick={() => applyElementAlign('left')}
              >
                <AlignLeft size={14} />
              </button>
              <button
                className={`tool-btn ${selectedEl.align === 'center' ? 'active' : ''}`}
                title="居中对齐"
                onClick={() => applyElementAlign('center')}
              >
                <AlignCenter size={14} />
              </button>
              <button
                className={`tool-btn ${selectedEl.align === 'right' ? 'active' : ''}`}
                title="右对齐"
                onClick={() => applyElementAlign('right')}
              >
                <AlignRight size={14} />
              </button>
              <button
                className="tool-btn"
                title="删除选中元素（Delete）"
                onClick={() => {
                  model.deleteElement(activeSlide.id, selectedEl.id);
                  setSelectedElId(null);
                  setEditingElId(null);
                }}
              >
                <Trash2 size={14} />
              </button>
            </div>
          </>
        )}

        {canEdit && activeSlide && !selectedEl && (
          <div className="bg-picker-group" title="切换当前页背景">
            <Palette size={14} />
            {BG_PRESETS.map((bg) => (
              <button
                key={bg.value}
                className={`bg-swatch ${activeSlide.background === bg.value ? 'active' : ''}`}
                style={{ backgroundColor: bg.value }}
                title={bg.label}
                onClick={() =>
                  model.updateSlide(activeSlide.id, {
                    background: bg.value,
                    backgroundGradient: undefined,
                    backgroundImageUrl: undefined,
                  })
                }
              />
            ))}
          </div>
        )}

        <div className="toolbar-divider" />

        {/* 缩放控制：自适应 / 放大 / 缩小 */}
        <div className="toolbar-group">
          <button
            className="tool-btn"
            title="缩小画布"
            onClick={() => setZoomMode(Math.max(0.4, Number((stageScale - 0.15).toFixed(2))))}
          >
            <ZoomOut size={15} />
          </button>
          <button
            className="slide-zoom-btn"
            title="点击恢复自适应窗口大小"
            onClick={() => setZoomMode('fit')}
          >
            <Maximize2 size={11} /> {Math.round(stageScale * 100)}%
          </button>
          <button
            className="tool-btn"
            title="放大画布"
            onClick={() => setZoomMode(Math.min(2, Number((stageScale + 0.15).toFixed(2))))}
          >
            <ZoomIn size={15} />
          </button>
        </div>

        <div className="toolbar-right-group">
          {canEdit && onOpenSmartTransform && (
            <button
              className="btn btn-ghost btn-sm"
              onClick={onOpenSmartTransform}
              title="智能排版对齐（左对齐/水平居中/等距分布）或调用本地 AI 润色"
            >
              <Sparkles size={14} /> 智能助手
            </button>
          )}
          {!canEdit && (
            <span className="readonly-chip">
              {role === 'commenter' ? '评论者模式：幻灯片只读' : '只读预览模式'}
            </span>
          )}
          <input
            ref={pptFileInputRef}
            type="file"
            accept=".pptx"
            style={{ display: 'none' }}
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) void handleReplacePptFile(f);
              e.target.value = '';
            }}
          />
          {canEdit && (
            <button
              className="btn btn-ghost btn-sm"
              disabled={importingPpt}
              title="上传本地 .pptx 高保真重新解析替换当前演示文稿"
              onClick={() => pptFileInputRef.current?.click()}
            >
              <Upload size={14} /> {importingPpt ? '解析导入中...' : '重新导入 PPT'}
            </button>
          )}
          <button
            className="btn btn-primary btn-sm"
            title="全屏放映（F5 从头放映 / Shift+F5 从当前页放映）"
            onClick={() => setPresenting(true)}
          >
            <Play size={14} /> 全屏放映
          </button>
          <button
            className="btn btn-ghost btn-sm"
            disabled={exporting}
            onClick={handleExportPptx}
            title="导出标准 PowerPoint (.pptx) 文件"
          >
            <Download size={14} /> {exporting ? '正在导出...' : '导出 PPT'}
          </button>
        </div>
      </div>

      {/* 左侧实时微缩胶片栏 + 中央 1:1 比例画布 */}
      <div className="slide-workspace">
        <div className="slide-thumbnails">
          {slides.map((page, idx) => (
            <SlideThumbItem
              key={page.id}
              page={page}
              index={idx}
              active={activeSlide?.id === page.id}
              canEdit={canEdit}
              canDelete={slides.length > 1}
              isDragOver={overThumbIdx === idx && dragThumbIdx !== null && dragThumbIdx !== idx}
              peers={peerSlides[page.id]}
              onSelect={handleSelectThumb}
              onDuplicate={handleDuplicateThumb}
              onDelete={handleDeleteThumb}
              onDragStartThumb={(i) => setDragThumbIdx(i)}
              onDragOverThumb={(i) => setOverThumbIdx(i)}
              onDropThumb={(targetIdx) => {
                if (dragThumbIdx !== null && dragThumbIdx !== targetIdx) {
                  model.moveSlide(dragThumbIdx, targetIdx);
                }
                setDragThumbIdx(null);
                setOverThumbIdx(null);
              }}
              onDragEndThumb={() => {
                setDragThumbIdx(null);
                setOverThumbIdx(null);
              }}
            />
          ))}
        </div>

        <div
          ref={stageScrollRef}
          className="slide-stage-area"
          onClick={() => {
            setSelectedElId(null);
            setEditingElId(null);
          }}
        >
          {activeSlide && (
            <>
              <div className="slide-stage-card" style={{ position: 'relative' }}>
                <SlideSurface
                  page={
                    resizePreview
                      ? {
                          ...activeSlide,
                          elements: activeSlide.elements.map((e) =>
                            e.id === resizePreview.elId
                              ? { ...e, x: resizePreview.x, y: resizePreview.y, w: resizePreview.w, h: resizePreview.h }
                              : e,
                          ),
                        }
                      : activeSlide
                  }
                  scale={stageScale}
                  interactive
                  canEdit={canEdit}
                  selectedElId={selectedElId}
                  editingElId={editingElId}
                  textDrafts={textDrafts}
                  onSelectElement={(id) => {
                    setSelectedElId(id);
                    if (id !== editingElId) {
                      flushAllPendingText();
                      setEditingElId(null);
                    }
                  }}
                  onStartEdit={(id) => setEditingElId(id)}
                  onEndEdit={() => {
                    flushAllPendingText();
                    setEditingElId(null);
                  }}
                  onTextChange={handleTextChange}
                  onElementPointerDown={handleElementPointerDown}
                  onElementPointerMove={handleElementPointerMove}
                  onElementPointerUp={handleElementPointerUp}
                  onResizePointerDown={handleResizePointerDown}
                  onJumpToSlide={(targetIdx) => {
                    if (slides[targetIdx]) {
                      setActiveSlideId(slides[targetIdx].id);
                      setSelectedElId(null);
                      setEditingElId(null);
                    }
                  }}
                />
                {/* 智能磁吸对齐激光参考线 */}
                {snapGuides.x !== undefined && (
                  <div
                    className="slide-snap-guide-v"
                    style={{ left: `${snapGuides.x * stageScale}px` }}
                  />
                )}
                {snapGuides.y !== undefined && (
                  <div
                    className="slide-snap-guide-h"
                    style={{ top: `${snapGuides.y * stageScale}px` }}
                  />
                )}
              </div>

              <div
                className="slide-notes-bar"
                style={{ width: `${Math.max(460, Math.round(slideW * stageScale))}px` }}
                onClick={(e) => e.stopPropagation()}
              >
                <label htmlFor="slide-speaker-notes">演讲者备注：</label>
                <textarea
                  id="slide-speaker-notes"
                  rows={2}
                  disabled={!canEdit}
                  value={activeSlide.notes ?? ''}
                  placeholder="在此输入本页多行演讲备注（双击画布元素可编辑文字，拖拽四角可缩放）..."
                  onChange={(e) => model.updateSlide(activeSlide.id, { notes: e.target.value })}
                />
                <span className="slide-status-counter">
                  第 {activeIndex + 1} / {slides.length} 页
                </span>
              </div>
            </>
          )}
        </div>
      </div>

      {/* 全屏放映遮罩（1:1 真实高保真矢量缩放） */}
      {presenting && activeSlide && (
        <div className="present-overlay">
          <div className="present-topbar">
            <span>
              正在放映：{docTitle} · 第 {activeIndex + 1} / {slides.length} 页（方向键 / 空格翻页，Esc 退出）
            </span>
            <button className="btn btn-ghost" onClick={() => setPresenting(false)}>
              <X size={16} /> 退出放映
            </button>
          </div>
          <div className="present-stage-wrap">
            <SlideSurface
              page={activeSlide}
              scale={presentScale}
              interactive={false}
              presentMode
              onJumpToSlide={(targetIdx) => {
                if (slides[targetIdx]) setActiveSlideId(slides[targetIdx].id);
              }}
            />
          </div>
          <div className="present-controls">
            <button
              className="btn btn-ghost"
              disabled={activeIndex <= 0}
              onClick={() => setActiveSlideId(slides[activeIndex - 1].id)}
            >
              <ChevronLeft size={16} /> 上一页
            </button>
            <button
              className="btn btn-ghost"
              disabled={activeIndex >= slides.length - 1}
              onClick={() => setActiveSlideId(slides[activeIndex + 1].id)}
            >
              下一页 <ChevronRight size={16} />
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

export const SlideDeckPane = memo(SlideDeckPaneImpl);
