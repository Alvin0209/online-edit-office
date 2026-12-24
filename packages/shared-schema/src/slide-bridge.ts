import * as Y from 'yjs';
import {
  type SlideElementData,
  type SlidePageData,
  type SlidePackageSource,
  YDOC_ROOTS,
} from './types.js';

let slideCounter = 0;
function makeId(prefix: 'sl' | 'el'): string {
  slideCounter = (slideCounter + 1) % 1_000_000;
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}_${slideCounter.toString(36)}`;
}

/**
 * Stable projection fingerprint used to decide whether an imported slide can
 * be emitted byte-for-byte from its original OOXML package. It deliberately
 * excludes CRDT identity and passthrough bookkeeping fields.
 */
export function fingerprintSlidePage(page: SlidePageData): string {
  const projection = {
    title: page.title,
    background: page.background,
    backgroundGradient: page.backgroundGradient,
    backgroundImageUrl: page.backgroundImageUrl,
    slideWidth: page.slideWidth,
    slideHeight: page.slideHeight,
    notes: page.notes,
    elements: page.elements,
  };
  const json = JSON.stringify(projection);
  let hash = 2166136261;
  for (let i = 0; i < json.length; i += 1) {
    hash ^= json.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(16).padStart(8, '0');
}

export function readSlidePackageSource(doc: Y.Doc): SlidePackageSource | undefined {
  const raw = doc.getMap<unknown>(YDOC_ROOTS.META).get('pptxSource');
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined;
  const value = raw as Partial<SlidePackageSource>;
  if (value.version !== 1 || typeof value.sha256 !== 'string' || !Array.isArray(value.slides)) {
    return undefined;
  }
  const slides = value.slides.filter(
    (item): item is { partPath: string; fingerprint: string } =>
      Boolean(item) &&
      typeof item === 'object' &&
      typeof (item as { partPath?: unknown }).partPath === 'string' &&
      typeof (item as { fingerprint?: unknown }).fingerprint === 'string',
  );
  return { version: 1, sha256: value.sha256, fileName: value.fileName, slides };
}

/**
 * Pure CRDT model for collaborative slide decks ("slides" root namespace).
 *
 * Uses fine-grained per-element Y.Map overlays (`elemOverlays`, `elemAdded`,
 * `elemDeleted`, `elemOrder`) layered cleanly over base slide `pages` so that
 * multiple collaborators editing different elements on the EXACT SAME SLIDE
 * simultaneously converge with ZERO Last-Write-Wins overwrites while staying
 * 100% backward-compatible with existing slide snapshots.
 */
export class SlidesYjsModel {
  constructor(private readonly doc: Y.Doc) {}

  private getSlidesRoot(): Y.Map<unknown> {
    return this.doc.getMap<unknown>(YDOC_ROOTS.SLIDES);
  }

  private ensureCollections(): {
    order: Y.Array<string>;
    pages: Y.Map<SlidePageData>;
    elemOverlays: Y.Map<SlideElementData>;
    elemAdded: Y.Map<SlideElementData>;
    elemDeleted: Y.Map<boolean>;
    elemOrder: Y.Map<string[]>;
  } {
    const root = this.getSlidesRoot();
    let order = root.get('slideOrder') as Y.Array<string> | undefined;
    let pages = root.get('pages') as Y.Map<SlidePageData> | undefined;
    let elemOverlays = root.get('elemOverlays') as Y.Map<SlideElementData> | undefined;
    let elemAdded = root.get('elemAdded') as Y.Map<SlideElementData> | undefined;
    let elemDeleted = root.get('elemDeleted') as Y.Map<boolean> | undefined;
    let elemOrder = root.get('elemOrder') as Y.Map<string[]> | undefined;
    if (!order) {
      order = new Y.Array<string>();
      root.set('slideOrder', order);
    }
    if (!pages) {
      pages = new Y.Map<SlidePageData>();
      root.set('pages', pages);
    }
    if (!elemOverlays) {
      elemOverlays = new Y.Map<SlideElementData>();
      root.set('elemOverlays', elemOverlays);
    }
    if (!elemAdded) {
      elemAdded = new Y.Map<SlideElementData>();
      root.set('elemAdded', elemAdded);
    }
    if (!elemDeleted) {
      elemDeleted = new Y.Map<boolean>();
      root.set('elemDeleted', elemDeleted);
    }
    if (!elemOrder) {
      elemOrder = new Y.Map<string[]>();
      root.set('elemOrder', elemOrder);
    }
    return { order, pages, elemOverlays, elemAdded, elemDeleted, elemOrder };
  }

  private resolveSlideElements(
    slideId: string,
    baseElements: SlideElementData[],
    elemOverlays?: Y.Map<SlideElementData>,
    elemAdded?: Y.Map<SlideElementData>,
    elemDeleted?: Y.Map<boolean>,
    elemOrder?: Y.Map<string[]>,
  ): SlideElementData[] {
    const byId = new Map<string, SlideElementData>();
    const defaultOrder: string[] = [];

    for (const el of baseElements) {
      const k = `${slideId}:${el.id}`;
      if (elemDeleted?.get(k)) continue;
      const merged = elemOverlays?.get(k) ?? el;
      byId.set(el.id, merged);
      defaultOrder.push(el.id);
    }

    if (elemAdded) {
      const prefix = `${slideId}:`;
      const addedEntries: Array<{ id: string; el: SlideElementData }> = [];
      elemAdded.forEach((val, key) => {
        if (!key.startsWith(prefix)) return;
        if (elemDeleted?.get(key)) return;
        const eid = key.slice(prefix.length);
        if (!byId.has(eid)) {
          addedEntries.push({ id: eid, el: elemOverlays?.get(key) ?? val });
        }
      });
      addedEntries.sort((a, b) => a.id.localeCompare(b.id));
      for (const item of addedEntries) {
        byId.set(item.id, item.el);
        defaultOrder.push(item.id);
      }
    }

    const explicit = elemOrder?.get(slideId);
    if (!explicit || explicit.length === 0) {
      return defaultOrder.map((id) => byId.get(id)!).filter(Boolean);
    }

    const ordered: SlideElementData[] = [];
    const seen = new Set<string>();
    for (const id of explicit) {
      const el = byId.get(id);
      if (el && !seen.has(id)) {
        seen.add(id);
        ordered.push(el);
      }
    }
    for (const id of defaultOrder) {
      if (!seen.has(id)) {
        const el = byId.get(id);
        if (el) {
          seen.add(id);
          ordered.push(el);
        }
      }
    }
    return ordered;
  }

  /**
   * Pure read-only slide projection (never mutates Y.Doc on read).
   */
  listSlides(): SlidePageData[] {
    const root = this.getSlidesRoot();
    const order = root.get('slideOrder') as Y.Array<string> | undefined;
    const pages = root.get('pages') as Y.Map<SlidePageData> | undefined;
    if (!order || !pages) return [];

    const elemOverlays = root.get('elemOverlays') as Y.Map<SlideElementData> | undefined;
    const elemAdded = root.get('elemAdded') as Y.Map<SlideElementData> | undefined;
    const elemDeleted = root.get('elemDeleted') as Y.Map<boolean> | undefined;
    const elemOrder = root.get('elemOrder') as Y.Map<string[]> | undefined;

    const seen = new Set<string>();
    const result: SlidePageData[] = [];
    for (const id of order.toArray()) {
      if (seen.has(id)) continue;
      seen.add(id);
      const page = pages.get(id);
      if (!page) continue;
      const elements = this.resolveSlideElements(
        id,
        page.elements ?? [],
        elemOverlays,
        elemAdded,
        elemDeleted,
        elemOrder,
      );
      result.push({ ...page, elements });
    }
    return result;
  }

  addSlide(
    partial?: Partial<Omit<SlidePageData, 'id'>>,
    insertIndex?: number,
    origin = 'local-slide',
  ): SlidePageData {
    const page: SlidePageData = {
      id: makeId('sl'),
      title: partial?.title ?? '新建幻灯片',
      background: partial?.background ?? '#FFFFFF',
      backgroundGradient: partial?.backgroundGradient,
      backgroundImageUrl: partial?.backgroundImageUrl,
      slideWidth: partial?.slideWidth,
      slideHeight: partial?.slideHeight,
      notes: partial?.notes ?? '',
      sourcePartPath: partial?.sourcePartPath,
      sourceOrder: partial?.sourceOrder,
      sourceFingerprint: partial?.sourceFingerprint,
      elements: partial?.elements ?? [
        {
          id: makeId('el'),
          type: 'title',
          x: 64,
          y: 44,
          w: 832,
          h: 72,
          content: partial?.title ?? '请输入本页主标题',
          textColor: '#0F172A',
          fontSize: 32,
          bold: true,
          align: 'left',
        },
        {
          id: makeId('el'),
          type: 'text',
          x: 64,
          y: 140,
          w: 832,
          h: 280,
          content: '• 点击双击或选中后直接编辑要点内容\n• 支持多人同时编辑同一页不同元素且零冲突实时同步\n• 支持磁吸对齐参考线、拖拽排序、F5 全屏放映与 .pptx 导出',
          textColor: '#334155',
          fontSize: 20,
          align: 'left',
        },
      ],
    };

    this.doc.transact(() => {
      const { order, pages } = this.ensureCollections();
      pages.set(page.id, page);
      const idx =
        insertIndex !== undefined
          ? Math.max(0, Math.min(order.length, insertIndex))
          : order.length;
      order.insert(idx, [page.id]);
    }, origin);

    return page;
  }

  duplicateSlide(slideId: string, origin = 'local-slide'): SlidePageData | null {
    const slides = this.listSlides();
    const idx = slides.findIndex((s) => s.id === slideId);
    if (idx < 0) return null;
    const src = slides[idx];
    return this.addSlide(
      {
        title: `${src.title}（副本）`,
        background: src.background,
        backgroundGradient: src.backgroundGradient,
        backgroundImageUrl: src.backgroundImageUrl,
        slideWidth: src.slideWidth,
        slideHeight: src.slideHeight,
        notes: src.notes,
        sourcePartPath: undefined,
        sourceOrder: undefined,
        sourceFingerprint: undefined,
        elements: src.elements.map((el) => ({ ...el, id: makeId('el') })),
      },
      idx + 1,
      origin,
    );
  }

  deleteSlide(slideId: string, origin = 'local-slide'): void {
    this.doc.transact(() => {
      const { order, pages, elemOverlays, elemAdded, elemDeleted, elemOrder } =
        this.ensureCollections();
      const arr = order.toArray();
      if (arr.length <= 1) return; // Keep at least 1 slide
      const idx = arr.indexOf(slideId);
      if (idx >= 0) {
        order.delete(idx, 1);
      }
      pages.delete(slideId);
      elemOrder.delete(slideId);
      const prefix = `${slideId}:`;
      for (const map of [elemOverlays, elemAdded, elemDeleted]) {
        const toDel: string[] = [];
        map.forEach((_, k) => {
          if (k.startsWith(prefix)) toDel.push(k);
        });
        for (const k of toDel) map.delete(k);
      }
    }, origin);
  }

  moveSlide(fromIndex: number, toIndex: number, origin = 'local-slide'): void {
    this.doc.transact(() => {
      const { order } = this.ensureCollections();
      if (
        fromIndex < 0 ||
        toIndex < 0 ||
        fromIndex >= order.length ||
        toIndex >= order.length ||
        fromIndex === toIndex
      ) {
        return;
      }
      const id = order.get(fromIndex);
      order.delete(fromIndex, 1);
      order.insert(toIndex, [id]);
    }, origin);
  }

  updateSlide(
    slideId: string,
    patch: Partial<Omit<SlidePageData, 'id'>>,
    origin = 'local-slide',
  ): void {
    this.doc.transact(() => {
      const { pages, elemOverlays, elemAdded, elemDeleted, elemOrder } =
        this.ensureCollections();
      const curr = pages.get(slideId);
      if (!curr) return;
      if (patch.elements) {
        // Explicit full element replacement resets stale element overlays for this slide
        const prefix = `${slideId}:`;
        for (const map of [elemOverlays, elemAdded, elemDeleted]) {
          const toDel: string[] = [];
          map.forEach((_, k) => {
            if (k.startsWith(prefix)) toDel.push(k);
          });
          for (const k of toDel) map.delete(k);
        }
        elemOrder.delete(slideId);
      }
      pages.set(slideId, { ...curr, ...patch });
    }, origin);
  }

  addElement(
    slideId: string,
    el: Omit<SlideElementData, 'id'>,
    origin = 'local-slide',
  ): SlideElementData | null {
    let created: SlideElementData | null = null;
    this.doc.transact(() => {
      const { pages, elemAdded } = this.ensureCollections();
      if (!pages.get(slideId)) return;
      created = { ...el, id: makeId('el') };
      elemAdded.set(`${slideId}:${created.id}`, created);
    }, origin);
    return created;
  }

  updateElement(
    slideId: string,
    elementId: string,
    patch: Partial<Omit<SlideElementData, 'id'>>,
    origin = 'local-slide',
  ): void {
    this.doc.transact(() => {
      const { pages, elemOverlays, elemAdded, elemDeleted } = this.ensureCollections();
      const page = pages.get(slideId);
      if (!page) return;
      const key = `${slideId}:${elementId}`;
      if (elemDeleted.get(key)) return;
      const current =
        elemOverlays.get(key) ??
        elemAdded.get(key) ??
        page.elements.find((e) => e.id === elementId);
      if (!current) return;
      elemOverlays.set(key, { ...current, ...patch, id: elementId });
    }, origin);
  }

  deleteElement(slideId: string, elementId: string, origin = 'local-slide'): void {
    this.doc.transact(() => {
      const { pages, elemOverlays, elemAdded, elemDeleted } = this.ensureCollections();
      if (!pages.get(slideId)) return;
      const key = `${slideId}:${elementId}`;
      elemDeleted.set(key, true);
      elemOverlays.delete(key);
      elemAdded.delete(key);
    }, origin);
  }

  reorderElementZ(
    slideId: string,
    elementId: string,
    direction: 'front' | 'back',
    origin = 'local-slide',
  ): void {
    const slides = this.listSlides();
    const target = slides.find((s) => s.id === slideId);
    if (!target) return;
    const ids = target.elements.map((e) => e.id);
    const idx = ids.indexOf(elementId);
    if (idx < 0) return;
    ids.splice(idx, 1);
    if (direction === 'front') ids.push(elementId);
    else ids.unshift(elementId);
    this.doc.transact(() => {
      const { elemOrder } = this.ensureCollections();
      elemOrder.set(slideId, ids);
    }, origin);
  }
}
