import * as Y from 'yjs';
import {
  type SlideElementData,
  type SlidePageData,
  YDOC_ROOTS,
} from './types.js';

let slideCounter = 0;
function makeId(prefix: 'sl' | 'el'): string {
  slideCounter = (slideCounter + 1) % 1_000_000;
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}_${slideCounter.toString(36)}`;
}

/**
 * Pure CRDT model for collaborative slide decks ("slides" root namespace).
 * Stores ordered slide IDs in Y.Array and per-slide structured objects in Y.Map,
 * supporting concurrent editing across pages and per-user Y.UndoManager isolation.
 */
export class SlidesYjsModel {
  constructor(private readonly doc: Y.Doc) {}

  private getSlidesRoot(): Y.Map<unknown> {
    return this.doc.getMap<unknown>(YDOC_ROOTS.SLIDES);
  }

  private ensureCollections(): {
    order: Y.Array<string>;
    pages: Y.Map<SlidePageData>;
  } {
    const root = this.getSlidesRoot();
    let order = root.get('slideOrder') as Y.Array<string> | undefined;
    let pages = root.get('pages') as Y.Map<SlidePageData> | undefined;
    if (!order) {
      order = new Y.Array<string>();
      root.set('slideOrder', order);
    }
    if (!pages) {
      pages = new Y.Map<SlidePageData>();
      root.set('pages', pages);
    }
    return { order, pages };
  }

  listSlides(): SlidePageData[] {
    const root = this.getSlidesRoot();
    const order = root.get('slideOrder') as Y.Array<string> | undefined;
    const pages = root.get('pages') as Y.Map<SlidePageData> | undefined;
    if (!order || !pages) return [];

    const seen = new Set<string>();
    const result: SlidePageData[] = [];
    for (const id of order.toArray()) {
      if (seen.has(id)) continue;
      seen.add(id);
      const page = pages.get(id);
      if (page) result.push(page);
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
          content: '• 点击双击或选中后直接编辑要点内容\n• 支持多人同时编辑不同幻灯片页并实时同步\n• 支持一键导出标准演示文稿或全屏放映',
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
        elements: src.elements.map((el) => ({ ...el, id: makeId('el') })),
      },
      idx + 1,
      origin,
    );
  }

  deleteSlide(slideId: string, origin = 'local-slide'): void {
    this.doc.transact(() => {
      const { order, pages } = this.ensureCollections();
      const arr = order.toArray();
      if (arr.length <= 1) return; // Keep at least 1 slide
      const idx = arr.indexOf(slideId);
      if (idx >= 0) {
        order.delete(idx, 1);
      }
      pages.delete(slideId);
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
      const { pages } = this.ensureCollections();
      const curr = pages.get(slideId);
      if (!curr) return;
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
      const { pages } = this.ensureCollections();
      const curr = pages.get(slideId);
      if (!curr) return;
      created = { ...el, id: makeId('el') };
      pages.set(slideId, {
        ...curr,
        elements: [...curr.elements, created],
      });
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
      const { pages } = this.ensureCollections();
      const curr = pages.get(slideId);
      if (!curr) return;
      pages.set(slideId, {
        ...curr,
        elements: curr.elements.map((el) =>
          el.id === elementId ? { ...el, ...patch } : el,
        ),
      });
    }, origin);
  }

  deleteElement(slideId: string, elementId: string, origin = 'local-slide'): void {
    this.doc.transact(() => {
      const { pages } = this.ensureCollections();
      const curr = pages.get(slideId);
      if (!curr) return;
      pages.set(slideId, {
        ...curr,
        elements: curr.elements.filter((el) => el.id !== elementId),
      });
    }, origin);
  }
}
