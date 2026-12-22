import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import * as Y from 'yjs';
import { YDOC_ROOTS } from '@online-office/shared-schema';
import type { StoreMediaAssetFn } from './pptx-importer.js';

interface XmlNode {
  name: string;
  local: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
}

interface RelEntry {
  target: string;
  rawTarget: string;
  type: string;
  external: boolean;
}

interface DocxStyleDef {
  id: string;
  name?: string;
  basedOn?: string;
  outlineLevel?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSizePt?: number;
  fontFamily?: string;
  spaceBeforePx?: number;
  spaceAfterPx?: number;
  lineHeight?: number;
  indentLeftPx?: number;
  firstLinePx?: number;
}

interface RichInlineRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  code?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  color?: string;
  backgroundColor?: string;
  fontSize?: string;
  fontFamily?: string;
  href?: string;
}

interface ParagraphStyleAttrs {
  textAlign?: 'left' | 'center' | 'right' | 'justify';
  indent?: number;
  firstLineIndent?: number;
  lineHeight?: string;
  marginTop?: number;
  marginBottom?: number;
}

const WORD_HIGHLIGHT_HEX: Record<string, string> = {
  yellow: '#FEF08A',
  green: '#BBF7D0',
  cyan: '#A5F3FC',
  magenta: '#F5D0FE',
  blue: '#BFDBFE',
  red: '#FECACA',
  darkBlue: '#1E3A8A',
  darkCyan: '#155E75',
  darkGreen: '#14532D',
  darkMagenta: '#701A75',
  darkRed: '#7F1D1D',
  darkYellow: '#A16207',
  darkGray: '#9CA3AF',
  lightGray: '#E5E7EB',
  black: '#111827',
};

function localTag(name: string): string {
  const idx = name.indexOf(':');
  return idx >= 0 ? name.slice(idx + 1) : name;
}

function parseXmlTree(xml: string): XmlNode {
  const root: XmlNode = { name: '#root', local: '#root', attrs: {}, children: [], text: '' };
  const stack: XmlNode[] = [root];
  const parser = new SaxesParser({ xmlns: false });

  parser.on('opentag', (tag) => {
    const attrs: Record<string, string> = {};
    for (const [k, v] of Object.entries(tag.attributes)) {
      const sv = typeof v === 'string' ? v : String(v);
      attrs[k] = sv;
      const lk = localTag(k);
      if (!(lk in attrs)) attrs[lk] = sv;
    }
    const node: XmlNode = {
      name: tag.name,
      local: localTag(tag.name),
      attrs,
      children: [],
      text: '',
    };
    stack[stack.length - 1].children.push(node);
    stack.push(node);
  });

  parser.on('text', (txt) => {
    if (stack.length > 0) stack[stack.length - 1].text += txt;
  });

  parser.on('cdata', (txt) => {
    if (stack.length > 0) stack[stack.length - 1].text += txt;
  });

  parser.on('closetag', () => {
    if (stack.length > 1) stack.pop();
  });

  parser.on('error', () => {
    // Tolerate minor malformed XML exported by third-party editors
  });

  parser.write(xml).close();
  return root.children[0] ?? root;
}

function findChild(node: XmlNode | undefined, localName: string): XmlNode | undefined {
  return node?.children.find((c) => c.local === localName);
}

function findChildren(node: XmlNode | undefined, localName: string): XmlNode[] {
  return node?.children.filter((c) => c.local === localName) ?? [];
}

function findFirstDesc(node: XmlNode | undefined, localName: string): XmlNode | undefined {
  if (!node) return undefined;
  for (const child of node.children) {
    if (child.local === localName) return child;
    const hit = findFirstDesc(child, localName);
    if (hit) return hit;
  }
  return undefined;
}

function resolveZipPath(baseDir: string, target: string): string {
  const cleanTarget = target.replace(/^\/+/, '');
  if (target.startsWith('/')) return cleanTarget;
  const parts = (baseDir ? `${baseDir}/${cleanTarget}` : cleanTarget).split('/');
  const resolved: string[] = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') resolved.pop();
    else resolved.push(part);
  }
  return resolved.join('/');
}

function guessImageMime(pathName: string): string {
  const lower = pathName.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  return 'application/octet-stream';
}

function normalizeHex(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const clean = raw.trim().replace(/^#/, '');
  if (clean.toLowerCase() === 'auto' || clean.toLowerCase() === 'none') return undefined;
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  return undefined;
}

function parseJc(val: string | undefined): 'left' | 'center' | 'right' | 'justify' | undefined {
  if (!val) return undefined;
  const v = val.toLowerCase();
  if (v === 'center') return 'center';
  if (v === 'right' || v === 'end') return 'right';
  if (v === 'both' || v === 'distribute' || v === 'justify') return 'justify';
  if (v === 'left' || v === 'start') return 'left';
  return undefined;
}

function twipsToPx(twips: number): number {
  // 1 pt = 20 twips; 1 pt = 96/72 px => 1 twip = 1/15 px
  return Math.round((twips / 15) * 10) / 10;
}

function inferHeadingLevel(styleNameOrId: string): number | null {
  const s = styleNameOrId.trim().toLowerCase();
  if (!s) return null;
  if (s === 'title' || s === '标题') return 1;
  if (s === 'subtitle' || s === '副标题') return 2;
  const m = s.match(/^(?:heading|标题)\s*([1-6])$/i) || s.match(/^h([1-6])$/i);
  return m ? Number(m[1]) : null;
}

function flagEnabled(container: XmlNode | undefined, tag: string): boolean | undefined {
  const n = findChild(container, tag);
  if (!n) return undefined;
  const v = (n.attrs.val ?? '').toLowerCase();
  if (v === '0' || v === 'false' || v === 'none') return false;
  return true;
}

function appendRichRuns(el: Y.XmlElement, runs: RichInlineRun[]): void {
  const nonEmpty = runs.filter((r) => r.text.length > 0);
  if (nonEmpty.length === 0) return;
  const xmlText = new Y.XmlText();
  let offset = 0;

  for (const run of nonEmpty) {
    const marks: Record<string, Record<string, unknown>> = {};
    if (run.bold) marks.bold = {};
    if (run.italic) marks.italic = {};
    if (run.underline) marks.underline = {};
    if (run.strike) marks.strike = {};
    if (run.code) marks.code = {};
    if (run.superscript) marks.superscript = {};
    if (run.subscript) marks.subscript = {};
    if (run.href) marks.link = { href: run.href };

    const textStyle: Record<string, string> = {};
    if (run.color) textStyle.color = run.color;
    if (run.backgroundColor) textStyle.backgroundColor = run.backgroundColor;
    if (run.fontSize) textStyle.fontSize = run.fontSize;
    if (run.fontFamily) textStyle.fontFamily = run.fontFamily;
    if (Object.keys(textStyle).length > 0) {
      marks.textStyle = textStyle;
    }

    const hasMarks = Object.keys(marks).length > 0;
    xmlText.insert(offset, run.text, hasMarks ? marks : undefined);
    offset += run.text.length;
  }

  el.insert(0, [xmlText]);
}

function applyParagraphAttrs(el: Y.XmlElement, attrs: ParagraphStyleAttrs): void {
  if (attrs.textAlign && attrs.textAlign !== 'left') {
    el.setAttribute('textAlign', attrs.textAlign);
  }
  if (attrs.indent && attrs.indent > 0) {
    el.setAttribute('indent', Math.min(240, Math.round(attrs.indent)) as unknown as string);
  }
  if (attrs.firstLineIndent && attrs.firstLineIndent > 0) {
    el.setAttribute(
      'firstLineIndent',
      Math.min(120, Math.round(attrs.firstLineIndent)) as unknown as string,
    );
  }
  if (attrs.lineHeight) {
    el.setAttribute('lineHeight', attrs.lineHeight);
  }
  if (attrs.marginTop !== undefined && attrs.marginTop > 0) {
    el.setAttribute('marginTop', Math.min(80, Math.round(attrs.marginTop)) as unknown as string);
  }
  if (attrs.marginBottom !== undefined && attrs.marginBottom > 0) {
    el.setAttribute(
      'marginBottom',
      Math.min(80, Math.round(attrs.marginBottom)) as unknown as string,
    );
  }
}

function makeRichParagraph(runs: RichInlineRun[], attrs: ParagraphStyleAttrs = {}): Y.XmlElement {
  const p = new Y.XmlElement('paragraph');
  applyParagraphAttrs(p, attrs);
  appendRichRuns(p, runs);
  return p;
}

function makeRichHeading(
  level: number,
  runs: RichInlineRun[],
  attrs: ParagraphStyleAttrs = {},
): Y.XmlElement {
  const h = new Y.XmlElement('heading');
  h.setAttribute('level', Math.max(1, Math.min(6, level)) as unknown as string);
  applyParagraphAttrs(h, attrs);
  appendRichRuns(h, runs);
  return h;
}

function makeDocImageNode(params: {
  src: string;
  width?: number;
  height?: number;
  align?: 'left' | 'center' | 'right';
}): Y.XmlElement {
  const img = new Y.XmlElement('docImage');
  img.setAttribute('src', params.src);
  if (params.width) img.setAttribute('width', Math.round(params.width) as unknown as string);
  if (params.height) img.setAttribute('height', Math.round(params.height) as unknown as string);
  if (params.align) img.setAttribute('align', params.align);
  return img;
}

function makePageBreakNode(): Y.XmlElement {
  return new Y.XmlElement('pageBreak');
}

/**
 * High-Fidelity OOXML .docx -> Y.XmlFragment (ProseMirror / TipTap) Importer.
 * Pure permissive licenses (jszip MIT + saxes ISC + yjs MIT).
 * Preserves style inheritance, fonts, sizes, colors, highlights, alignments, indents,
 * spacing, hyperlinks, embedded images (SeaweedFS S3), page breaks, and merged/shaded tables.
 */
export async function parseDocxHighFidelity(params: {
  ydoc: Y.Doc;
  buffer: Buffer;
  storeMediaAsset?: StoreMediaAssetFn;
}): Promise<{ elements: Y.XmlElement[]; blockCount: number; imageCount: number; tableCount: number }> {
  const { ydoc, buffer, storeMediaAsset } = params;

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw Object.assign(
      new Error('无法解析 .docx 文件，请确认文件未损坏、未加密或未被本地安全软件拦截'),
      { statusCode: 400 },
    );
  }

  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw Object.assign(new Error('无效的 .docx 文件（缺少 word/document.xml）'), { statusCode: 400 });
  }

  // 1. Parse document relationships (embedded images + external hyperlinks)
  const relsMap = new Map<string, RelEntry>();
  const relsEntry = zip.file('word/_rels/document.xml.rels');
  if (relsEntry) {
    const relsTree = parseXmlTree(await relsEntry.async('string'));
    for (const rel of findChildren(relsTree, 'Relationship')) {
      if (rel.attrs.Id && rel.attrs.Target) {
        const external = (rel.attrs.TargetMode ?? '').toLowerCase() === 'external';
        relsMap.set(rel.attrs.Id, {
          target: external ? rel.attrs.Target : resolveZipPath('word', rel.attrs.Target),
          rawTarget: rel.attrs.Target,
          type: rel.attrs.Type ?? '',
          external,
        });
      }
    }
  }

  // 2. Parse theme colors & fonts (word/theme/theme1.xml)
  const themeColors: Record<string, string> = {
    dk1: '000000',
    lt1: 'FFFFFF',
    dk2: '1F497D',
    lt2: 'EEECE1',
    accent1: '2563EB',
    accent2: 'EA580C',
    accent3: '059669',
    accent4: '7C3AED',
    accent5: '0891B2',
    accent6: 'D97706',
    hyperlink: '2563EB',
  };
  let themeMajorFont = 'Microsoft YaHei';
  let themeMinorFont = 'Microsoft YaHei';
  const themeEntry = zip.file('word/theme/theme1.xml');
  if (themeEntry) {
    const themeTree = parseXmlTree(await themeEntry.async('string'));
    const clrScheme = findFirstDesc(themeTree, 'clrScheme');
    if (clrScheme) {
      for (const ch of clrScheme.children) {
        const v = findChild(ch, 'srgbClr')?.attrs.val ?? findChild(ch, 'sysClr')?.attrs.lastClr;
        if (v && /^[0-9a-fA-F]{6}$/.test(v)) themeColors[ch.local] = v.toUpperCase();
      }
    }
    const fontScheme = findFirstDesc(themeTree, 'fontScheme');
    if (fontScheme) {
      const mjEa = findChild(findChild(fontScheme, 'majorFont'), 'ea')?.attrs.typeface;
      const mjLt = findChild(findChild(fontScheme, 'majorFont'), 'latin')?.attrs.typeface;
      const mnEa = findChild(findChild(fontScheme, 'minorFont'), 'ea')?.attrs.typeface;
      const mnLt = findChild(findChild(fontScheme, 'minorFont'), 'latin')?.attrs.typeface;
      if (mjEa?.trim()) themeMajorFont = mjEa;
      else if (mjLt?.trim()) themeMajorFont = mjLt;
      if (mnEa?.trim()) themeMinorFont = mnEa;
      else if (mnLt?.trim()) themeMinorFont = mnLt;
    }
  }

  // 3. Parse word/styles.xml with full basedOn style inheritance
  const rawStyles = new Map<string, DocxStyleDef>();
  let defaultRunFontSizePt = 10.5; // Word default 五号 (10.5pt)
  let defaultRunFontFamily: string | undefined;

  const parseRunStyleProps = (rPr: XmlNode | undefined) => {
    if (!rPr) return {};
    const bold = flagEnabled(rPr, 'b') ?? flagEnabled(rPr, 'bCs');
    const italic = flagEnabled(rPr, 'i') ?? flagEnabled(rPr, 'iCs');
    const underline = flagEnabled(rPr, 'u');
    const strike = flagEnabled(rPr, 'strike') ?? flagEnabled(rPr, 'dstrike');
    const colorNode = findChild(rPr, 'color');
    let color = normalizeHex(colorNode?.attrs.val);
    if (!color && colorNode?.attrs.themeColor && themeColors[colorNode.attrs.themeColor]) {
      color = `#${themeColors[colorNode.attrs.themeColor]}`;
    }
    const szVal = findChild(rPr, 'sz')?.attrs.val ?? findChild(rPr, 'szCs')?.attrs.val;
    const fontSizePt = szVal && Number(szVal) > 0 ? Number(szVal) / 2 : undefined;
    const rFonts = findChild(rPr, 'rFonts');
    let fontFamily = rFonts?.attrs.eastAsia || rFonts?.attrs.ascii || rFonts?.attrs.hAnsi;
    if (!fontFamily && rFonts?.attrs.eastAsiaTheme) {
      fontFamily = rFonts.attrs.eastAsiaTheme.includes('major') ? themeMajorFont : themeMinorFont;
    }
    return { bold, italic, underline, strike, color, fontSizePt, fontFamily };
  };

  const parseParaStyleProps = (pPr: XmlNode | undefined) => {
    if (!pPr) return {};
    const align = parseJc(findChild(pPr, 'jc')?.attrs.val);
    const spc = findChild(pPr, 'spacing');
    const spaceBeforePx =
      spc?.attrs.before && Number(spc.attrs.before) > 0 ? twipsToPx(Number(spc.attrs.before)) : undefined;
    const spaceAfterPx =
      spc?.attrs.after && Number(spc.attrs.after) > 0 ? twipsToPx(Number(spc.attrs.after)) : undefined;
    let lineHeight: number | undefined;
    if (spc?.attrs.line && Number(spc.attrs.line) > 0) {
      const rule = spc.attrs.lineRule ?? 'auto';
      if (rule === 'auto') {
        const lh = Number(spc.attrs.line) / 240;
        if (lh >= 1.0 && lh <= 3.0) lineHeight = Math.round(lh * 100) / 100;
      }
    }
    const ind = findChild(pPr, 'ind');
    const indentLeftPx =
      ind?.attrs.left && Number(ind.attrs.left) > 0 ? twipsToPx(Number(ind.attrs.left)) : undefined;
    const firstLinePx =
      ind?.attrs.firstLine && Number(ind.attrs.firstLine) > 0
        ? twipsToPx(Number(ind.attrs.firstLine))
        : undefined;
    const outlineVal = findChild(pPr, 'outlineLvl')?.attrs.val;
    const outlineLevel =
      outlineVal !== undefined && Number.isFinite(Number(outlineVal))
        ? Math.min(6, Math.max(1, Number(outlineVal) + 1))
        : undefined;
    return { align, spaceBeforePx, spaceAfterPx, lineHeight, indentLeftPx, firstLinePx, outlineLevel };
  };

  const stylesEntry = zip.file('word/styles.xml');
  if (stylesEntry) {
    const stylesTree = parseXmlTree(await stylesEntry.async('string'));
    const docDefaults = findChild(stylesTree, 'docDefaults');
    const defRPr = findFirstDesc(findChild(docDefaults, 'rPrDefault'), 'rPr');
    const defRun = parseRunStyleProps(defRPr);
    if (defRun.fontSizePt) defaultRunFontSizePt = defRun.fontSizePt;
    if (defRun.fontFamily) defaultRunFontFamily = defRun.fontFamily;

    for (const st of findChildren(stylesTree, 'style')) {
      const id = st.attrs.styleId;
      if (!id) continue;
      const name = findChild(st, 'name')?.attrs.val;
      const basedOn = findChild(st, 'basedOn')?.attrs.val;
      const pProps = parseParaStyleProps(findChild(st, 'pPr'));
      const rProps = parseRunStyleProps(findChild(st, 'rPr'));
      const headingLvl = inferHeadingLevel(name ?? '') ?? inferHeadingLevel(id) ?? pProps.outlineLevel;
      rawStyles.set(id, {
        id,
        name,
        basedOn,
        ...pProps,
        ...rProps,
        outlineLevel: headingLvl ?? undefined,
      });
    }
  }

  const resolvedStyleCache = new Map<string, DocxStyleDef>();
  const resolveStyle = (styleId: string | undefined, depth = 0): DocxStyleDef | undefined => {
    if (!styleId || depth > 8) return undefined;
    if (resolvedStyleCache.has(styleId)) return resolvedStyleCache.get(styleId);
    const raw = rawStyles.get(styleId);
    if (!raw) return undefined;
    const parent = raw.basedOn ? resolveStyle(raw.basedOn, depth + 1) : undefined;
    const merged: DocxStyleDef = {
      ...(parent ?? {}),
      ...Object.fromEntries(Object.entries(raw).filter(([, v]) => v !== undefined)),
      id: raw.id,
    };
    resolvedStyleCache.set(styleId, merged);
    return merged;
  };

  // 4. Parse word/numbering.xml (ordered vs bullet lists)
  const abstractNumFmt = new Map<string, boolean>();
  const numOrderedMap = new Map<string, boolean>();
  const numberingEntry = zip.file('word/numbering.xml');
  if (numberingEntry) {
    const numTree = parseXmlTree(await numberingEntry.async('string'));
    for (const abs of findChildren(numTree, 'abstractNum')) {
      const id = abs.attrs.abstractNumId;
      const lvl0 = findChildren(abs, 'lvl')[0];
      const fmt = findChild(lvl0, 'numFmt')?.attrs.val ?? 'bullet';
      if (id) abstractNumFmt.set(id, fmt !== 'bullet' && fmt !== 'none');
    }
    for (const num of findChildren(numTree, 'num')) {
      const numId = num.attrs.numId;
      const absRef = findChild(num, 'abstractNumId')?.attrs.val;
      if (numId && absRef && abstractNumFmt.has(absRef)) {
        numOrderedMap.set(numId, abstractNumFmt.get(absRef)!);
      }
    }
  }

  // 5. Image asset extraction helper -> SeaweedFS S3
  const mediaUrlCache = new Map<string, string | null>();
  let imageCount = 0;

  const resolveWordImageUrl = async (rId: string | undefined): Promise<string | null> => {
    if (!rId) return null;
    const rel = relsMap.get(rId);
    if (!rel || rel.external || !rel.target) return null;
    if (mediaUrlCache.has(rel.target)) return mediaUrlCache.get(rel.target)!;

    const entry = zip.file(rel.target);
    if (!entry) {
      mediaUrlCache.set(rel.target, null);
      return null;
    }
    const mimeType = guessImageMime(rel.target);
    if (mimeType === 'application/octet-stream') {
      mediaUrlCache.set(rel.target, null);
      return null;
    }
    try {
      const buf = await entry.async('nodebuffer');
      // API imports persist media in SeaweedFS. The preview and CLI paths do
      // not always have an asset store, so retain the image inline instead of
      // silently dropping it from the document.
      if (storeMediaAsset) {
        try {
          const stored = await storeMediaAsset({ buffer: buf, mimeType });
          const url = stored.url ?? `/api/assets/${stored.id}`;
          mediaUrlCache.set(rel.target, url);
          imageCount++;
          ydoc.transact(() => {
            ydoc.getMap(YDOC_ROOTS.ASSETS).set(stored.id, {
              assetId: stored.id,
              sha256: stored.sha256,
              mimeType: stored.mimeType,
              byteSize: stored.byteSize,
              refType: 'image',
              objectKey: stored.objectKey,
            });
          }, 'system-import');
          return url;
        } catch {
          // Fall through to the inline representation when storage is down.
        }
      }
      const url = `data:${mimeType};base64,${buf.toString('base64')}`;
      mediaUrlCache.set(rel.target, url);
      imageCount++;
      return url;
    } catch {
      mediaUrlCache.set(rel.target, null);
      return null;
    }
  };

  // 6. Paragraph extractor returning rich runs, embedded images & page-break flags
  const extractParagraphContent = async (
    pNode: XmlNode,
    paraStyle: DocxStyleDef | undefined,
  ): Promise<{
    runs: RichInlineRun[];
    images: Array<{ src: string; width?: number; height?: number }>;
    hasPageBreakBefore: boolean;
    hasPageBreakAfter: boolean;
  }> => {
    const pPr = findChild(pNode, 'pPr');
    let hasPageBreakBefore = flagEnabled(pPr, 'pageBreakBefore') === true;
    let hasPageBreakAfter = false;
    const runs: RichInlineRun[] = [];
    const images: Array<{ src: string; width?: number; height?: number }> = [];

    const visit = async (container: XmlNode, activeHref?: string) => {
      for (const child of container.children) {
        if (child.local === 'hyperlink') {
          const rid = child.attrs['r:id'] ?? child.attrs.id;
          const rel = rid ? relsMap.get(rid) : undefined;
          const href = rel?.external && /^(https?:|mailto:)/i.test(rel.rawTarget) ? rel.rawTarget : undefined;
          await visit(child, href ?? activeHref);
          continue;
        }
        if (child.local === 'sdt' || child.local === 'sdtContent' || child.local === 'ins' || child.local === 'smartTag') {
          await visit(child, activeHref);
          continue;
        }
        if (child.local !== 'r') continue;

        const rPr = findChild(child, 'rPr');
        const rStyleId = findChild(rPr, 'rStyle')?.attrs.val;
        const rStyle = resolveStyle(rStyleId);
        const rProps = parseRunStyleProps(rPr);

        const bold = rProps.bold ?? rStyle?.bold ?? paraStyle?.bold ?? false;
        const italic = rProps.italic ?? rStyle?.italic ?? paraStyle?.italic ?? false;
        const underline = rProps.underline ?? rStyle?.underline ?? paraStyle?.underline ?? Boolean(activeHref);
        const strike = rProps.strike ?? rStyle?.strike ?? paraStyle?.strike ?? false;

        const vertAlign = findChild(rPr, 'vertAlign')?.attrs.val;
        const superscript = vertAlign === 'superscript';
        const subscript = vertAlign === 'subscript';

        const hlName = findChild(rPr, 'highlight')?.attrs.val;
        const shdFill = normalizeHex(findChild(rPr, 'shd')?.attrs.fill);
        const backgroundColor = (hlName ? WORD_HIGHLIGHT_HEX[hlName] : undefined) ?? shdFill;

        const color =
          rProps.color ??
          rStyle?.color ??
          paraStyle?.color ??
          (activeHref ? '#2563EB' : undefined);

        const fontSizePt = rProps.fontSizePt ?? rStyle?.fontSizePt ?? paraStyle?.fontSizePt;
        const fontSize =
          fontSizePt && Math.abs(fontSizePt - defaultRunFontSizePt) >= 0.4
            ? `${Math.round((fontSizePt * 96) / 72 * 10) / 10}px`
            : undefined;
        const fontFamily = rProps.fontFamily ?? rStyle?.fontFamily ?? paraStyle?.fontFamily ?? defaultRunFontFamily;

        let text = '';
        for (const rc of child.children) {
          if (rc.local === 't') {
            text += rc.text;
          } else if (rc.local === 'tab') {
            text += '    ';
          } else if (rc.local === 'br') {
            if (rc.attrs.type === 'page') {
              hasPageBreakAfter = true;
            } else {
              text += '\n';
            }
          } else if (rc.local === 'cr') {
            text += '\n';
          } else if (rc.local === 'lastRenderedPageBreak') {
            // Word writes this marker after pagination has been calculated.
            // Treat it as a page break so an imported document keeps the
            // visible page boundary even when there is no explicit w:br.
            if (runs.length === 0 && text.length === 0) hasPageBreakBefore = true;
            else hasPageBreakAfter = true;
          } else if (rc.local === 'drawing' || rc.local === 'pict') {
            // Embedded Word image (<a:blip r:embed="..."/> or <v:imagedata r:id="..."/>)
            const blip = findFirstDesc(rc, 'blip');
            const imgData = findFirstDesc(rc, 'imagedata');
            const embedId =
              blip?.attrs['r:embed'] ??
              blip?.attrs.embed ??
              imgData?.attrs['r:id'] ??
              imgData?.attrs.id;
            const url = await resolveWordImageUrl(embedId);
            if (url) {
              const extent = findFirstDesc(rc, 'extent');
              const cx = extent?.attrs.cx ? Math.round(Number(extent.attrs.cx) / 9525) : undefined;
              const cy = extent?.attrs.cy ? Math.round(Number(extent.attrs.cy) / 9525) : undefined;
              images.push({
                src: url,
                width: cx && cx > 10 ? Math.min(680, cx) : undefined,
                height: cy && cy > 10 ? cy : undefined,
              });
            }
          }
        }

        if (text) {
          runs.push({
            text,
            bold: bold || undefined,
            italic: italic || undefined,
            underline: underline || undefined,
            strike: strike || undefined,
            superscript: superscript || undefined,
            subscript: subscript || undefined,
            color,
            backgroundColor,
            fontSize,
            fontFamily: fontFamily && fontFamily !== defaultRunFontFamily ? fontFamily : undefined,
            href: activeHref,
          });
        }
      }
    };

    await visit(pNode);
    return { runs, images, hasPageBreakBefore, hasPageBreakAfter };
  };

  // 7. Walk body children preserving headings, lists, images, page breaks & merged shaded tables
  const docTree = parseXmlTree(await docEntry.async('string'));
  const body = findChild(docTree, 'body') ?? docTree;

  const elements: Y.XmlElement[] = [];
  let tableCount = 0;
  let pendingList: { ordered: boolean; items: Array<{ runs: RichInlineRun[]; attrs: ParagraphStyleAttrs }> } | null =
    null;

  const flushList = () => {
    if (pendingList && pendingList.items.length > 0) {
      const list = new Y.XmlElement(pendingList.ordered ? 'orderedList' : 'bulletList');
      const items = pendingList.items.map((item) => {
        const li = new Y.XmlElement('listItem');
        li.insert(0, [makeRichParagraph(item.runs, item.attrs)]);
        return li;
      });
      list.insert(0, items);
      elements.push(list);
    }
    pendingList = null;
  };

  const buildParagraphAttrs = (
    pPr: XmlNode | undefined,
    style: DocxStyleDef | undefined,
  ): ParagraphStyleAttrs => {
    const pProps = parseParaStyleProps(pPr);
    const align = pProps.align ?? style?.align;
    const indent = pProps.indentLeftPx ?? style?.indentLeftPx;
    const firstLineIndent = pProps.firstLinePx ?? style?.firstLinePx;
    const lineHeightNum = pProps.lineHeight ?? style?.lineHeight;
    return {
      textAlign: align,
      indent,
      firstLineIndent,
      lineHeight: lineHeightNum ? String(lineHeightNum) : undefined,
      marginTop: pProps.spaceBeforePx ?? style?.spaceBeforePx,
      marginBottom: pProps.spaceAfterPx ?? style?.spaceAfterPx,
    };
  };

  const processBlockNode = async (child: XmlNode) => {
    if (child.local === 'sdt') {
      const content = findChild(child, 'sdtContent');
      if (content) {
        for (const inner of content.children) {
          await processBlockNode(inner);
        }
      }
      return;
    }

    if (child.local === 'p') {
      const pPr = findChild(child, 'pPr');
      const styleId = findChild(pPr, 'pStyle')?.attrs.val;
      const paraStyle = resolveStyle(styleId);
      const numPr = findChild(pPr, 'numPr');
      const pAttrs = buildParagraphAttrs(pPr, paraStyle);
      const extracted = await extractParagraphContent(child, paraStyle);

      if (extracted.hasPageBreakBefore) {
        flushList();
        elements.push(makePageBreakNode());
      }

      const plainText = extracted.runs.map((r) => r.text).join('').trim();
      const outlineVal = findChild(pPr, 'outlineLvl')?.attrs.val;
      const explicitOutline =
        outlineVal !== undefined && Number.isFinite(Number(outlineVal))
          ? Math.min(6, Math.max(1, Number(outlineVal) + 1))
          : undefined;
      const headingLevel = explicitOutline ?? paraStyle?.outlineLevel;

      // Render embedded images
      if (extracted.images.length > 0) {
        flushList();
        for (const img of extracted.images) {
          elements.push(
            makeDocImageNode({
              src: img.src,
              width: img.width,
              height: img.height,
              align: pAttrs.textAlign === 'right' ? 'right' : pAttrs.textAlign === 'center' ? 'center' : 'left',
            }),
          );
        }
      }

      if (plainText) {
        if (headingLevel && !numPr) {
          flushList();
          elements.push(makeRichHeading(headingLevel, extracted.runs, pAttrs));
        } else if (numPr) {
          const numId = findChild(numPr, 'numId')?.attrs.val ?? '';
          const ordered = numOrderedMap.get(numId) ?? false;
          if (!pendingList || pendingList.ordered !== ordered) {
            flushList();
            pendingList = { ordered, items: [] };
          }
          pendingList.items.push({ runs: extracted.runs, attrs: pAttrs });
        } else {
          flushList();
          elements.push(makeRichParagraph(extracted.runs, pAttrs));
        }
      } else if (extracted.images.length === 0 && !extracted.hasPageBreakAfter && !extracted.hasPageBreakBefore) {
        // Preserve intentional blank spacing paragraph if document isn't empty
        if (elements.length > 0 && !pendingList) {
          elements.push(makeRichParagraph([], pAttrs));
        }
      }

      if (extracted.hasPageBreakAfter) {
        flushList();
        elements.push(makePageBreakNode());
      }
      return;
    }

    if (child.local === 'tbl') {
      flushList();
      tableCount++;
      const trNodes = findChildren(child, 'tr');
      if (trNodes.length === 0) return;

      // Grid tracking for vertical merges (w:vMerge) and horizontal spans (w:gridSpan)
      interface CellSpec {
        isHeader: boolean;
        colspan: number;
        rowspan: number;
        bgColor?: string;
        hidden: boolean;
        vMergeStart?: boolean;
        vMergeContinue?: boolean;
        colStart: number;
        paragraphs: Y.XmlElement[];
      }

      const rowSpecs: CellSpec[][] = [];
      for (let rIdx = 0; rIdx < trNodes.length; rIdx++) {
        const tr = trNodes[rIdx];
        const trPr = findChild(tr, 'trPr');
        const isHeaderRow = rIdx === 0 || Boolean(findChild(trPr, 'tblHeader'));
        const tcNodes = findChildren(tr, 'tc');
        const cells: CellSpec[] = [];
        let colCursor = 0;

        for (const tc of tcNodes) {
          const tcPr = findChild(tc, 'tcPr');
          const gridSpanVal = Number(findChild(tcPr, 'gridSpan')?.attrs.val ?? 1);
          const colspan = Number.isFinite(gridSpanVal) && gridSpanVal > 1 ? gridSpanVal : 1;
          const vMergeNode = findChild(tcPr, 'vMerge');
          const vMergeStart = Boolean(vMergeNode && vMergeNode.attrs.val === 'restart');
          const vMergeContinue = Boolean(vMergeNode && vMergeNode.attrs.val !== 'restart');
          const bgColor = normalizeHex(findChild(tcPr, 'shd')?.attrs.fill);

          const cellBlocks: Y.XmlElement[] = [];
          for (const tcChild of tc.children) {
            if (tcChild.local === 'p') {
              const cpPr = findChild(tcChild, 'pPr');
              const cStyle = resolveStyle(findChild(cpPr, 'pStyle')?.attrs.val);
              const cAttrs = buildParagraphAttrs(cpPr, cStyle);
              const ext = await extractParagraphContent(tcChild, cStyle);
              for (const img of ext.images) {
                cellBlocks.push(makeDocImageNode({ src: img.src, width: img.width ? Math.min(280, img.width) : undefined }));
              }
              if (ext.runs.length > 0 || cellBlocks.length === 0) {
                cellBlocks.push(makeRichParagraph(ext.runs, cAttrs));
              }
            }
          }
          if (cellBlocks.length === 0) cellBlocks.push(makeRichParagraph([]));

          cells.push({
            isHeader: isHeaderRow,
            colspan,
            rowspan: 1,
            bgColor,
            hidden: vMergeContinue,
            vMergeStart,
            vMergeContinue,
            colStart: colCursor,
            paragraphs: cellBlocks,
          });
          colCursor += colspan;
        }
        rowSpecs.push(cells);
      }

      // Compute exact rowspan for vertical merges
      for (let r = 0; r < rowSpecs.length; r++) {
        for (const cell of rowSpecs[r]) {
          if (!cell.vMergeStart || cell.hidden) continue;
          let span = 1;
          while (r + span < rowSpecs.length) {
            const below = rowSpecs[r + span].find((c) => c.colStart === cell.colStart);
            if (below && below.vMergeContinue) {
              span++;
            } else {
              break;
            }
          }
          cell.rowspan = span;
        }
      }

      const table = new Y.XmlElement('table');
      const rowEls: Y.XmlElement[] = [];
      for (const cells of rowSpecs) {
        const visible = cells.filter((c) => !c.hidden);
        if (visible.length === 0) continue;
        const trEl = new Y.XmlElement('tableRow');
        const tdEls = visible.map((c) => {
          const td = new Y.XmlElement(c.isHeader ? 'tableHeader' : 'tableCell');
          if (c.colspan > 1) td.setAttribute('colspan', c.colspan as unknown as string);
          if (c.rowspan > 1) td.setAttribute('rowspan', c.rowspan as unknown as string);
          if (c.bgColor) td.setAttribute('backgroundColor', c.bgColor);
          td.insert(0, c.paragraphs);
          return td;
        });
        trEl.insert(0, tdEls);
        rowEls.push(trEl);
      }
      if (rowEls.length > 0) {
        table.insert(0, rowEls);
        elements.push(table);
      }
    }
  };

  for (const child of body.children) {
    await processBlockNode(child);
  }
  flushList();

  if (elements.length === 0) {
    elements.push(makeRichParagraph([]));
  }

  return {
    elements,
    blockCount: elements.length,
    imageCount,
    tableCount,
  };
}
