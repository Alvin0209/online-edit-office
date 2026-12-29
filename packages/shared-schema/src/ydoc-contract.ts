import * as Y from 'yjs';
import {
  type AssetManifestItem,
  type DocType,
  type SlidePageData,
  YDOC_ROOTS,
} from './types.js';
import { UniverYjsModel } from './univer-bridge.js';
import { SlidesYjsModel } from './slide-bridge.js';

export interface InitYDocOptions {
  docId: string;
  docType: DocType;
  title: string;
  docEpoch?: number;
  baseAssetId?: string;
  baseAssetSha256?: string;
  initialText?: string;
}

/**
 * Initializes the canonical top-level namespaces for any document type.
 * Safe to invoke on an empty Y.Doc during document creation.
 */
export function initializeUnifiedYDoc(doc: Y.Doc, opts: InitYDocOptions): void {
  doc.transact(() => {
    const meta = doc.getMap<unknown>(YDOC_ROOTS.META);
    meta.set('schemaVersion', '1.0');
    meta.set('docId', opts.docId);
    meta.set('docType', opts.docType);
    meta.set('title', opts.title);
    meta.set('docEpoch', opts.docEpoch ?? 1);
    if (opts.baseAssetId) {
      meta.set('baseAssetId', opts.baseAssetId);
    }
    if (opts.baseAssetSha256) {
      meta.set('baseAssetSha256', opts.baseAssetSha256);
    }

    // Ensure shared top-level collections exist
    doc.getMap(YDOC_ROOTS.COMMENTS);
    doc.getMap(YDOC_ROOTS.ASSETS);

    if (opts.docType === 'doc') {
      const fragment = doc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      if (fragment.length === 0) {
        const heading = new Y.XmlElement('heading');
        heading.setAttribute('level', 1 as unknown as string);
        heading.insert(0, [new Y.XmlText(opts.title)]);

        const paragraph = new Y.XmlElement('paragraph');
        if (opts.initialText) {
          paragraph.insert(0, [new Y.XmlText(opts.initialText)]);
        }
        fragment.insert(0, [heading, paragraph]);
      }
    } else if (opts.docType === 'sheet') {
      const workbook = doc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
      if (!workbook.has('sheets')) {
        workbook.set('id', opts.docId);
        workbook.set('name', opts.title);
        workbook.set('locale', 'zhCN');
        workbook.set('styles', {});

        const sheetOrder = new Y.Array<string>();
        const defaultSheetId = 'sheet_01';
        sheetOrder.push([defaultSheetId]);
        workbook.set('sheetOrder', sheetOrder);

        const sheets = new Y.Map<Y.Map<unknown>>();
        const sheet = new Y.Map<unknown>();
        const sheetMeta = new Y.Map<unknown>();
        sheetMeta.set('name', '工作表1');
        sheetMeta.set('defaultRowHeight', 26);
        sheetMeta.set('defaultColumnWidth', 120);
        sheet.set('meta', sheetMeta);
        sheet.set('rowOrder', new Y.Array<string>());
        sheet.set('colOrder', new Y.Array<string>());
        sheet.set('rowMeta', new Y.Map());
        sheet.set('colMeta', new Y.Map());
        sheet.set('cells', new Y.Map());
        sheet.set('mergeData', new Y.Map());
        sheets.set(defaultSheetId, sheet);
        workbook.set('sheets', sheets);

        // Seed clean starter data with live Excel SUM formula
        const sheetModel = new UniverYjsModel(doc);
        sheetModel.setRangeCells(
          defaultSheetId,
          [
            { row: 0, col: 0, cell: { v: '项目名称' } },
            { row: 0, col: 1, cell: { v: '一季度预算（元）' } },
            { row: 0, col: 2, cell: { v: '二季度预算（元）' } },
            { row: 0, col: 3, cell: { v: '半年度汇总' } },
            { row: 1, col: 0, cell: { v: '协同引擎研发' } },
            { row: 1, col: 1, cell: { v: 120000 } },
            { row: 1, col: 2, cell: { v: 150000 } },
            { row: 1, col: 3, cell: { f: '=SUM(B2:C2)' } },
            { row: 2, col: 0, cell: { v: '安全与容灾建设' } },
            { row: 2, col: 1, cell: { v: 80000 } },
            { row: 2, col: 2, cell: { v: 95000 } },
            { row: 2, col: 3, cell: { f: '=SUM(B3:C3)' } },
            { row: 3, col: 0, cell: { v: '总计' } },
            { row: 3, col: 1, cell: { f: '=SUM(B2:B3)' } },
            { row: 3, col: 2, cell: { f: '=SUM(C2:C3)' } },
            { row: 3, col: 3, cell: { f: '=SUM(D2:D3)' } },
          ],
          'system-init',
        );
      }
    } else if (opts.docType === 'slide') {
      const slidesRoot = doc.getMap<unknown>(YDOC_ROOTS.SLIDES);
      if (!slidesRoot.has('pages')) {
        const slideModel = new SlidesYjsModel(doc);
        slideModel.addSlide(
          {
            title: opts.title,
            background: '#0F172A',
            notes: '封面开场白：欢迎参与团队演示汇报',
            elements: [
              {
                id: 'el_cover_title',
                type: 'title',
                x: 80,
                y: 165,
                w: 800,
                h: 96,
                content: opts.title,
                textColor: '#F8FAFC',
                fontSize: 42,
                bold: true,
                align: 'center',
              },
              {
                id: 'el_cover_sub',
                type: 'text',
                x: 160,
                y: 280,
                w: 640,
                h: 80,
                content: '多人在线实时协同演示文稿 · 支持全屏放映与标准格式导出',
                textColor: '#94A3B8',
                fontSize: 20,
                align: 'center',
              },
            ],
          },
          0,
          'system-init',
        );
        slideModel.addSlide(
          {
            title: '核心协同方案亮点',
            background: '#FFFFFF',
            notes: '重点介绍多人实时协作与低延迟架构',
            elements: [
              {
                id: 'el_p2_title',
                type: 'title',
                x: 64,
                y: 42,
                w: 832,
                h: 64,
                content: '核心协同方案亮点',
                textColor: '#0F172A',
                fontSize: 32,
                bold: true,
                align: 'left',
              },
              {
                id: 'el_p2_c1',
                type: 'card',
                x: 64,
                y: 140,
                w: 260,
                h: 260,
                content: '毫秒级多人协同\n\n支持多位成员同时编辑不同页面或元素，自动无冲突收敛。',
                bgColor: '#EFF6FF',
                textColor: '#1E3A8A',
                fontSize: 18,
                align: 'left',
              },
              {
                id: 'el_p2_c2',
                type: 'card',
                x: 350,
                y: 140,
                w: 260,
                h: 260,
                content: '纯宽松协议架构\n\n全栈零传染性协议依赖，支持企业私有化闭源商用交付。',
                bgColor: '#ECFDF5',
                textColor: '#065F46',
                fontSize: 18,
                align: 'left',
              },
              {
                id: 'el_p2_c3',
                type: 'card',
                x: 636,
                y: 140,
                w: 260,
                h: 260,
                content: '安全时光机回滚\n\n全自动快照压实与纪元号保护，彻底杜绝历史回滚脏数据。',
                bgColor: '#FEF3C7',
                textColor: '#92400E',
                fontSize: 18,
                align: 'left',
              },
            ],
          },
          1,
          'system-init',
        );
      }
    } else if (opts.docType === 'pdf') {
      const pdfLayers = doc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
      if (!pdfLayers.has('annotations')) {
        pdfLayers.set('annotations', new Y.Map());
        pdfLayers.set('formFields', new Y.Map());
        pdfLayers.set('pageRotations', new Y.Map());
      }
    }
  }, 'system-init');
}

/**
 * Extracts all referenced external assets from the document for GC-safe snapshot pinning.
 */
export function extractAssetManifest(doc: Y.Doc): AssetManifestItem[] {
  const assetsMap = doc.getMap<unknown>(YDOC_ROOTS.ASSETS);
  const manifest: AssetManifestItem[] = [];
  assetsMap.forEach((value: unknown, key: string) => {
    const raw =
      value instanceof Y.Map
        ? ((value as Y.Map<unknown>).toJSON() as Record<string, unknown>)
        : (value as Record<string, unknown>);
    if (raw && typeof raw === 'object' && typeof raw.sha256 === 'string') {
      manifest.push({
        assetId: String(raw.assetId ?? key),
        sha256: raw.sha256,
        mimeType: String(raw.mimeType ?? 'application/octet-stream'),
        byteSize: Number(raw.byteSize ?? 0),
        refType: (raw.refType as AssetManifestItem['refType']) ?? 'attachment',
        objectKey: typeof raw.objectKey === 'string' ? raw.objectKey : undefined,
      });
    }
  });
  return manifest;
}

function collectXmlText(node: Y.XmlElement | Y.XmlFragment | Y.XmlText, out: string[]): void {
  if (node instanceof Y.XmlText) {
    const str = node.toString();
    if (str) out.push(str);
    return;
  }
  for (let i = 0; i < node.length; i++) {
    const child = node.get(i);
    if (child instanceof Y.XmlText || child instanceof Y.XmlElement) {
      collectXmlText(child, out);
    }
  }
  if (node instanceof Y.XmlElement) {
    out.push('\n');
  }
}

/**
 * DOM-free plain text extraction across Doc / Sheet / PDF for version summaries and search indexing.
 */
export function extractPlainTextExcerpt(doc: Y.Doc, maxLength = 500): string {
  const meta = doc.getMap<unknown>(YDOC_ROOTS.META);
  const docType = (meta.get('docType') as DocType | undefined) ?? 'doc';
  const parts: string[] = [];

  if (docType === 'doc') {
    const fragment = doc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    collectXmlText(fragment, parts);
  } else if (docType === 'sheet') {
    const workbook = doc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
    const sheets = workbook.get('sheets');
    if (sheets instanceof Y.Map) {
      sheets.forEach((sheet: unknown) => {
        if (!(sheet instanceof Y.Map)) return;
        const cells = (sheet as Y.Map<unknown>).get('cells');
        if (cells instanceof Y.Map) {
          cells.forEach((cell: unknown) => {
            const c =
              cell instanceof Y.Map
                ? ((cell as Y.Map<unknown>).toJSON() as Record<string, unknown>)
                : (cell as Record<string, unknown>);
            if (c && c.v !== undefined && c.v !== null) {
              parts.push(String(c.v));
            }
          });
        }
      });
    }
  } else if (docType === 'slide') {
    const slideModel = new SlidesYjsModel(doc);
    for (const p of slideModel.listSlides()) {
      if (p.title) parts.push(p.title);
      for (const el of p.elements) {
        if (el.content) parts.push(el.content);
        if (Array.isArray(el.paragraphs)) {
          for (const para of el.paragraphs) {
            for (const run of para.runs ?? []) {
              if (run.text && !el.content.includes(run.text)) {
                parts.push(run.text);
              }
            }
          }
        }
      }
    }
  } else if (docType === 'pdf') {
    const pdfLayers = doc.getMap<unknown>(YDOC_ROOTS.PDF_LAYERS);
    const annotations = pdfLayers.get('annotations');
    if (annotations instanceof Y.Map) {
      annotations.forEach((ann: unknown) => {
        const a =
          ann instanceof Y.Map
            ? ((ann as Y.Map<unknown>).toJSON() as Record<string, unknown>)
            : (ann as Record<string, unknown>);
        if (a && typeof a.content === 'string') parts.push(a.content);
        const quote = a?.textQuote as Record<string, unknown> | undefined;
        if (quote && typeof quote.exact === 'string') parts.push(quote.exact);
      });
    }
  }

  const normalized = parts
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim();
  return normalized.length > maxLength ? `${normalized.slice(0, maxLength)}...` : normalized;
}
