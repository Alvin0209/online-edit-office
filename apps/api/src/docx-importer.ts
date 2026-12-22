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
  lineHeight?: string;
  indentLeftPx?: number;
  firstLinePx?: number;
  pageBreakBefore?: boolean;
  backgroundColor?: string;
  borderBottom?: string;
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
  backgroundColor?: string;
  borderBottom?: string;
  borderColor?: string;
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

function parseWordBorderCss(bdr: XmlNode | undefined): string | undefined {
  if (!bdr) return undefined;
  const val = (bdr.attrs.val ?? '').toLowerCase();
  if (!val || val === 'none' || val === 'nil') return undefined;
  const szEighths = Number(bdr.attrs.sz ?? 4);
  const px = Math.max(1, Math.min(6, Math.round(((Number.isFinite(szEighths) && szEighths > 0 ? szEighths : 4) / 8) * (96 / 72) * 10) / 10));
  const color = normalizeHex(bdr.attrs.color) ?? '#334155';
  let style = 'solid';
  if (val === 'double' || val === 'triple') style = 'double';
  else if (val.includes('dash')) style = 'dashed';
  else if (val.includes('dot')) style = 'dotted';
  const effectivePx = style === 'double' ? Math.max(3, px) : px;
  return `${effectivePx}px ${style} ${color}`;
}

const SUP_MAP: Record<string, string> = { '0': '⁰', '1': '¹', '2': '²', '3': '³', '4': '⁴', '5': '⁵', '6': '⁶', '7': '⁷', '8': '⁸', '9': '⁹', '+': '⁺', '-': '⁻' };

function extractOmmlText(node: XmlNode | undefined): string {
  if (!node) return '';
  switch (node.local) {
    case 't':
      return node.text;
    case 'f': {
      const num = extractOmmlText(findChild(node, 'num')).trim();
      const den = extractOmmlText(findChild(node, 'den')).trim();
      if (!num && !den) return '';
      const wrapNum = /[+\-−±]/.test(num) ? `(${num})` : num;
      const wrapDen = /[+\-−±*/\s]/.test(den) || den.length > 1 ? `(${den})` : den;
      return `${wrapNum} / ${wrapDen}`;
    }
    case 'rad': {
      const deg = extractOmmlText(findChild(node, 'deg')).trim();
      const base = extractOmmlText(findChild(node, 'e')).trim();
      return deg ? `${deg}√(${base})` : `√(${base})`;
    }
    case 'sSup': {
      const base = extractOmmlText(findChild(node, 'e')).trim();
      const sup = extractOmmlText(findChild(node, 'sup')).trim();
      if (sup.length > 0 && [...sup].every((ch) => ch in SUP_MAP)) {
        return `${base}${[...sup].map((ch) => SUP_MAP[ch]).join('')}`;
      }
      return sup ? `${base}^(${sup})` : base;
    }
    case 'sSub': {
      const base = extractOmmlText(findChild(node, 'e')).trim();
      const sub = extractOmmlText(findChild(node, 'sub')).trim();
      return sub ? `${base}_${sub}` : base;
    }
    case 'd': {
      const dPr = findChild(node, 'dPr');
      const beg = findChild(dPr, 'begChr')?.attrs.val ?? '(';
      const end = findChild(dPr, 'endChr')?.attrs.val ?? ')';
      const inner = findChildren(node, 'e').map((e) => extractOmmlText(e)).join(', ');
      return `${beg}${inner}${end}`;
    }
    case 'rPr':
    case 'fPr':
    case 'radPr':
    case 'dPr':
    case 'ctrlPr':
      return '';
    default:
      return node.children.map((ch) => extractOmmlText(ch)).join('');
  }
}

function appendRichRuns(el: Y.XmlElement, runs: RichInlineRun[]): void {
  const nonEmpty = runs.filter((r) => r.text.length > 0);
  if (nonEmpty.length === 0) return;
  const xmlText = new Y.XmlText();
  let offset = 0;
  // Track previously active Y.XmlText mark keys and explicitly emit `null` to stop inheritance!
  // In Yjs, `xmlText.insert(offset, text, undefined)` inherits all formatting attributes from `offset - 1`.
  let prevMarkKeys = new Set<string>();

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

    const nextMarkKeys = new Set(Object.keys(marks));
    const insertAttrs: Record<string, unknown> = { ...marks };
    for (const oldKey of prevMarkKeys) {
      if (!nextMarkKeys.has(oldKey)) {
        insertAttrs[oldKey] = null;
      }
    }

    xmlText.insert(offset, run.text, Object.keys(insertAttrs).length > 0 ? insertAttrs : undefined);
    offset += run.text.length;
    prevMarkKeys = nextMarkKeys;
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
  if (attrs.backgroundColor) {
    el.setAttribute('backgroundColor', attrs.backgroundColor);
  }
  if (attrs.borderBottom) {
    el.setAttribute('borderBottom', attrs.borderBottom);
  }
  if (attrs.borderColor) {
    el.setAttribute('borderColor', attrs.borderColor);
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
      spc?.attrs.before !== undefined && Number(spc.attrs.before) >= 0 ? twipsToPx(Number(spc.attrs.before)) : undefined;
    const spaceAfterPx =
      spc?.attrs.after !== undefined && Number(spc.attrs.after) >= 0 ? twipsToPx(Number(spc.attrs.after)) : undefined;
    let lineHeight: string | undefined;
    if (spc?.attrs.line && Number(spc.attrs.line) > 0) {
      const rule = spc.attrs.lineRule ?? 'auto';
      if (rule === 'auto') {
        const lh = Number(spc.attrs.line) / 240;
        if (lh >= 1.0 && lh <= 3.0) lineHeight = String(Math.round(lh * 100) / 100);
      } else if (rule === 'exact' || rule === 'atLeast') {
        const px = twipsToPx(Number(spc.attrs.line));
        if (px >= 12 && px <= 96) lineHeight = `${px}px`;
      }
    }
    const ind = findChild(pPr, 'ind');
    const indentLeftPx =
      ind?.attrs.left !== undefined && Number(ind.attrs.left) >= 0 ? twipsToPx(Number(ind.attrs.left)) : undefined;
    const firstLinePx =
      ind?.attrs.firstLine !== undefined && Number(ind.attrs.firstLine) >= 0
        ? twipsToPx(Number(ind.attrs.firstLine))
        : undefined;
    const outlineVal = findChild(pPr, 'outlineLvl')?.attrs.val;
    const outlineLevel =
      outlineVal !== undefined && Number.isFinite(Number(outlineVal))
        ? Math.min(6, Math.max(1, Number(outlineVal) + 1))
        : undefined;
    const pageBreakBefore = flagEnabled(pPr, 'pageBreakBefore');
    const backgroundColor = normalizeHex(findChild(pPr, 'shd')?.attrs.fill);
    const borderBottom = parseWordBorderCss(findChild(findChild(pPr, 'pBdr'), 'bottom'));
    return {
      align,
      spaceBeforePx,
      spaceAfterPx,
      lineHeight,
      indentLeftPx,
      firstLinePx,
      outlineLevel,
      pageBreakBefore,
      backgroundColor,
      borderBottom,
    };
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

  // 4. Parse word/numbering.xml (full multi-level ordered vs bullet & listStyleType per ilvl)
  interface NumLevelInfo {
    ordered: boolean;
    listStyle?: string;
  }
  const mapNumFmtToCss = (fmt: string): NumLevelInfo => {
    const f = fmt.toLowerCase();
    if (f === 'bullet' || f === 'none') return { ordered: false };
    if (f === 'lowerletter') return { ordered: true, listStyle: 'lower-alpha' };
    if (f === 'upperletter') return { ordered: true, listStyle: 'upper-alpha' };
    if (f === 'lowerroman') return { ordered: true, listStyle: 'lower-roman' };
    if (f === 'upperroman') return { ordered: true, listStyle: 'upper-roman' };
    return { ordered: true, listStyle: 'decimal' };
  };
  const abstractNumLevels = new Map<string, Map<number, NumLevelInfo>>();
  const numLevelMap = new Map<string, Map<number, NumLevelInfo>>();
  const numberingEntry = zip.file('word/numbering.xml');
  if (numberingEntry) {
    const numTree = parseXmlTree(await numberingEntry.async('string'));
    for (const abs of findChildren(numTree, 'abstractNum')) {
      const id = abs.attrs.abstractNumId;
      if (!id) continue;
      const lvlMap = new Map<number, NumLevelInfo>();
      for (const lvl of findChildren(abs, 'lvl')) {
        const ilvl = Number(lvl.attrs.ilvl ?? 0);
        const fmt = findChild(lvl, 'numFmt')?.attrs.val ?? 'bullet';
        lvlMap.set(Number.isFinite(ilvl) ? ilvl : 0, mapNumFmtToCss(fmt));
      }
      abstractNumLevels.set(id, lvlMap);
    }
    for (const num of findChildren(numTree, 'num')) {
      const numId = num.attrs.numId;
      const absRef = findChild(num, 'abstractNumId')?.attrs.val;
      if (numId && absRef && abstractNumLevels.has(absRef)) {
        numLevelMap.set(numId, abstractNumLevels.get(absRef)!);
      }
    }
  }

  // 4b. Parse word/footnotes.xml (collect real footnote bodies, skipping separator ids -1/0)
  const footnotesMap = new Map<string, string>();
  const footnotesEntry = zip.file('word/footnotes.xml');
  if (footnotesEntry) {
    const fnTree = parseXmlTree(await footnotesEntry.async('string'));
    for (const fn of findChildren(fnTree, 'footnote')) {
      const id = fn.attrs.id;
      const fnType = (fn.attrs.type ?? '').toLowerCase();
      if (!id || fnType === 'separator' || fnType === 'continuationseparator' || Number(id) <= 0) continue;
      const collectText = (n: XmlNode): string =>
        n.local === 't' ? n.text : n.children.map(collectText).join('');
      const txt = findChildren(fn, 'p')
        .map((p) => collectText(p).trim())
        .filter(Boolean)
        .join(' ')
        .trim();
      if (txt) footnotesMap.set(id, txt);
    }
  }
  const referencedFootnotes: Array<{ id: string; num: number; text: string }> = [];
  const seenFootnoteIds = new Set<string>();

  // 4c. Parse document headers & footers (first/default) so critical metadata is never lost
  const extractPartTextLines = async (partName: string): Promise<string[]> => {
    const entry = zip.file(partName);
    if (!entry) return [];
    const tree = parseXmlTree(await entry.async('string'));
    const collectText = (n: XmlNode): string => {
      if (n.local === 't') return n.text;
      if (n.local === 'instrText') return '';
      return n.children.map(collectText).join('');
    };
    const out: string[] = [];
    for (const p of findChildren(tree, 'p')) {
      const txt = collectText(p).replace(/\s+/g, ' ').trim();
      if (txt) out.push(txt);
    }
    return out;
  };
  const headerTexts: string[] = [];
  const footerTexts: string[] = [];
  for (const name of Object.keys(zip.files).sort()) {
    if (/^word\/header\d+\.xml$/i.test(name)) {
      for (const line of await extractPartTextLines(name)) {
        if (!headerTexts.includes(line)) headerTexts.push(line);
      }
    } else if (/^word\/footer\d+\.xml$/i.test(name)) {
      for (const line of await extractPartTextLines(name)) {
        if (!footerTexts.includes(line)) footerTexts.push(line);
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

  // 6. Paragraph extractor returning rich runs, embedded images, DrawingML textBoxes & page-break flags
  const extractParagraphContent = async (
    pNode: XmlNode,
    paraStyle: DocxStyleDef | undefined,
  ): Promise<{
    runs: RichInlineRun[];
    images: Array<{ src: string; width?: number; height?: number }>;
    textBoxes: Array<{ text: string; bgColor?: string; borderColor?: string }>;
    hasPageBreakBefore: boolean;
    hasPageBreakAfter: boolean;
  }> => {
    const pPr = findChild(pNode, 'pPr');
    let hasPageBreakBefore = (flagEnabled(pPr, 'pageBreakBefore') ?? paraStyle?.pageBreakBefore) === true;
    let hasPageBreakAfter = false;
    const runs: RichInlineRun[] = [];
    const images: Array<{ src: string; width?: number; height?: number }> = [];
    const textBoxes: Array<{ text: string; bgColor?: string; borderColor?: string }> = [];

    const visit = async (container: XmlNode, activeHref?: string) => {
      for (const child of container.children) {
        if (child.local === 'AlternateContent') {
          // Prefer <mc:Choice> over <mc:Fallback> so DrawingML shapes/textboxes are never duplicated
          const choice = findChild(child, 'Choice') ?? findChild(child, 'Fallback');
          if (choice) await visit(choice, activeHref);
          continue;
        }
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
        if (child.local === 'oMath' || child.local === 'oMathPara') {
          const mathText = extractOmmlText(child).replace(/\s+/g, ' ').trim();
          if (mathText) {
            runs.push({
              text: ` ${mathText} `,
              italic: true,
              fontFamily: 'Cambria Math, Times New Roman, serif',
            });
          }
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
          } else if (rc.local === 'footnoteReference') {
            const fnId = rc.attrs.id;
            if (fnId && footnotesMap.has(fnId)) {
              if (!seenFootnoteIds.has(fnId)) {
                seenFootnoteIds.add(fnId);
                referencedFootnotes.push({
                  id: fnId,
                  num: referencedFootnotes.length + 1,
                  text: footnotesMap.get(fnId)!,
                });
              }
              const fnNum = referencedFootnotes.find((f) => f.id === fnId)?.num ?? Number(fnId);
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
                text = '';
              }
              runs.push({ text: `[${fnNum}]`, superscript: true, color: '#2563EB' });
            }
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
            // Check DrawingML / VML floating textbox (<w:txbxContent>) before blip lookup
            const txbx = findFirstDesc(rc, 'txbxContent');
            if (txbx) {
              const collectTxbx = (n: XmlNode): string =>
                n.local === 't' ? n.text : n.children.map(collectTxbx).join('');
              const boxText = findChildren(txbx, 'p')
                .map((p) => collectTxbx(p).trim())
                .filter(Boolean)
                .join('\n')
                .trim();
              if (boxText) {
                const spPr = findFirstDesc(rc, 'spPr');
                const bgColor = normalizeHex(findChild(findChild(spPr, 'solidFill'), 'srgbClr')?.attrs.val) ?? '#FEF3C7';
                const borderColor = normalizeHex(findChild(findChild(findChild(spPr, 'ln'), 'solidFill'), 'srgbClr')?.attrs.val) ?? '#D97706';
                textBoxes.push({ text: boxText, bgColor, borderColor });
              }
            }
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
    return { runs, images, textBoxes, hasPageBreakBefore, hasPageBreakAfter };
  };

  // 7. Walk body children preserving headings, nested lists, images, textboxes, page breaks & nested shaded/bordered tables
  const docTree = parseXmlTree(await docEntry.async('string'));
  const body = findChild(docTree, 'body') ?? docTree;

  const elements: Y.XmlElement[] = [];
  let tableCount = 0;

  // Render document header text cleanly at top when present
  if (headerTexts.length > 0) {
    elements.push(
      makeRichParagraph(
        [{ text: headerTexts[0], color: '#64748B', fontSize: '12px' }],
        { textAlign: 'right', marginBottom: 12, borderBottom: '1px solid #E2E8F0' },
      ),
    );
  }

  interface PendingListItem {
    runs: RichInlineRun[];
    attrs: ParagraphStyleAttrs;
    level: number;
    ordered: boolean;
    listStyle?: string;
  }
  let pendingListItems: PendingListItem[] = [];

  const flushList = () => {
    if (pendingListItems.length === 0) return;

    const buildNestedLists = (
      items: PendingListItem[],
      startIdx: number,
      baseLevel: number,
    ): { nodes: Y.XmlElement[]; nextIdx: number } => {
      const nodes: Y.XmlElement[] = [];
      let i = startIdx;
      while (i < items.length) {
        const cur = items[i];
        if (cur.level < baseLevel) break;
        const groupOrdered = cur.ordered;
        const groupListStyle = cur.listStyle;
        const listEl = new Y.XmlElement(groupOrdered ? 'orderedList' : 'bulletList');
        if (groupOrdered && groupListStyle && groupListStyle !== 'decimal') {
          listEl.setAttribute('listStyleType', groupListStyle);
        }
        const liNodes: Y.XmlElement[] = [];
        while (i < items.length && items[i].level === baseLevel && items[i].ordered === groupOrdered) {
          const item = items[i];
          const li = new Y.XmlElement('listItem');
          const liChildren: Y.XmlElement[] = [makeRichParagraph(item.runs, item.attrs)];
          i++;
          if (i < items.length && items[i].level > baseLevel) {
            const sub = buildNestedLists(items, i, items[i].level);
            liChildren.push(...sub.nodes);
            i = sub.nextIdx;
          }
          li.insert(0, liChildren);
          liNodes.push(li);
        }
        if (liNodes.length > 0) {
          listEl.insert(0, liNodes);
          nodes.push(listEl);
        } else {
          // Guard against unexpected level jump
          i++;
        }
      }
      return { nodes, nextIdx: i };
    };

    const minLevel = Math.min(...pendingListItems.map((it) => it.level));
    const built = buildNestedLists(pendingListItems, 0, minLevel);
    elements.push(...built.nodes);
    pendingListItems = [];
  };

  const buildParagraphAttrs = (
    pPr: XmlNode | undefined,
    style: DocxStyleDef | undefined,
  ): ParagraphStyleAttrs => {
    const pProps = parseParaStyleProps(pPr);
    const align = pProps.align ?? style?.align;
    const indent = pProps.indentLeftPx ?? style?.indentLeftPx;
    const firstLineIndent = pProps.firstLinePx ?? style?.firstLinePx;
    const lineHeight = pProps.lineHeight ?? style?.lineHeight;
    return {
      textAlign: align,
      indent: indent && indent > 0 ? indent : undefined,
      firstLineIndent: firstLineIndent && firstLineIndent > 0 ? firstLineIndent : undefined,
      lineHeight,
      marginTop: pProps.spaceBeforePx ?? style?.spaceBeforePx,
      marginBottom: pProps.spaceAfterPx ?? style?.spaceAfterPx,
      backgroundColor: pProps.backgroundColor ?? style?.backgroundColor,
      borderBottom: pProps.borderBottom ?? style?.borderBottom,
    };
  };

  const buildTableElement = async (tblNode: XmlNode): Promise<Y.XmlElement | null> => {
    tableCount++;
    const trNodes = findChildren(tblNode, 'tr');
    if (trNodes.length === 0) return null;

    const tblPr = findChild(tblNode, 'tblPr');
    const tblBorders = findChild(tblPr, 'tblBorders');
    const tblTopCss = parseWordBorderCss(findChild(tblBorders, 'top'));
    const tblBottomCss = parseWordBorderCss(findChild(tblBorders, 'bottom'));
    const tblLeftCss = parseWordBorderCss(findChild(tblBorders, 'left'));
    const tblRightCss = parseWordBorderCss(findChild(tblBorders, 'right'));
    const tblInsideHCss = parseWordBorderCss(findChild(tblBorders, 'insideH'));
    const tblInsideVCss = parseWordBorderCss(findChild(tblBorders, 'insideV'));

    // Grid tracking for vertical merges (w:vMerge) and horizontal spans (w:gridSpan)
    interface CellSpec {
      isHeader: boolean;
      colspan: number;
      rowspan: number;
      bgColor?: string;
      borderTop?: string;
      borderRight?: string;
      borderBottom?: string;
      borderLeft?: string;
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

      for (let cIdx = 0; cIdx < tcNodes.length; cIdx++) {
        const tc = tcNodes[cIdx];
        const tcPr = findChild(tc, 'tcPr');
        const gridSpanVal = Number(findChild(tcPr, 'gridSpan')?.attrs.val ?? 1);
        const colspan = Number.isFinite(gridSpanVal) && gridSpanVal > 1 ? gridSpanVal : 1;
        const vMergeNode = findChild(tcPr, 'vMerge');
        const vMergeStart = Boolean(vMergeNode && vMergeNode.attrs.val === 'restart');
        const vMergeContinue = Boolean(vMergeNode && vMergeNode.attrs.val !== 'restart');
        const bgColor = normalizeHex(findChild(tcPr, 'shd')?.attrs.fill);

        const tcBorders = findChild(tcPr, 'tcBorders');
        const borderTop = parseWordBorderCss(findChild(tcBorders, 'top')) ?? (rIdx === 0 ? tblTopCss : tblInsideHCss);
        const borderBottom = parseWordBorderCss(findChild(tcBorders, 'bottom')) ?? (rIdx === trNodes.length - 1 ? tblBottomCss : tblInsideHCss);
        const borderLeft = parseWordBorderCss(findChild(tcBorders, 'left')) ?? (cIdx === 0 ? tblLeftCss : tblInsideVCss);
        const borderRight = parseWordBorderCss(findChild(tcBorders, 'right')) ?? (cIdx === tcNodes.length - 1 ? tblRightCss : tblInsideVCss);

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
          } else if (tcChild.local === 'tbl') {
            // Preserve nested OOXML tables recursively inside tableCell!
            const nestedTbl = await buildTableElement(tcChild);
            if (nestedTbl) cellBlocks.push(nestedTbl);
          }
        }
        if (cellBlocks.length === 0) cellBlocks.push(makeRichParagraph([]));

        cells.push({
          isHeader: isHeaderRow,
          colspan,
          rowspan: 1,
          bgColor,
          borderTop,
          borderRight,
          borderBottom,
          borderLeft,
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
        if (c.borderTop) td.setAttribute('borderTop', c.borderTop);
        if (c.borderRight) td.setAttribute('borderRight', c.borderRight);
        if (c.borderBottom) td.setAttribute('borderBottom', c.borderBottom);
        if (c.borderLeft) td.setAttribute('borderLeft', c.borderLeft);
        td.insert(0, c.paragraphs);
        return td;
      });
      trEl.insert(0, tdEls);
      rowEls.push(trEl);
    }
    if (rowEls.length === 0) return null;
    table.insert(0, rowEls);
    return table;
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
      // Section break inside pPr implies a page break after this paragraph
      if (findChild(pPr, 'sectPr')) {
        extracted.hasPageBreakAfter = true;
      }

      if (extracted.hasPageBreakBefore && elements.length > 0) {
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
          const ilvlRaw = Number(findChild(numPr, 'ilvl')?.attrs.val ?? 0);
          const level = Number.isFinite(ilvlRaw) && ilvlRaw >= 0 ? Math.min(6, ilvlRaw) : 0;
          const lvlMap = numLevelMap.get(numId);
          const lvlInfo = lvlMap?.get(level) ?? lvlMap?.get(0) ?? { ordered: false };
          pendingListItems.push({
            runs: extracted.runs,
            attrs: pAttrs,
            level,
            ordered: lvlInfo.ordered,
            listStyle: lvlInfo.listStyle,
          });
        } else {
          flushList();
          elements.push(makeRichParagraph(extracted.runs, pAttrs));
        }
      } else if (
        extracted.images.length === 0 &&
        extracted.textBoxes.length === 0 &&
        !extracted.hasPageBreakAfter &&
        !extracted.hasPageBreakBefore
      ) {
        // Preserve intentional blank spacing paragraph if document isn't empty
        if (elements.length > 0 && pendingListItems.length === 0) {
          elements.push(makeRichParagraph([], pAttrs));
        }
      }

      // Render extracted DrawingML floating textboxes as distinct shaded callout blocks
      if (extracted.textBoxes.length > 0) {
        flushList();
        for (const tb of extracted.textBoxes) {
          elements.push(
            makeRichParagraph([{ text: tb.text, bold: true, color: '#78350F' }], {
              backgroundColor: tb.bgColor,
              borderColor: tb.borderColor,
              marginTop: 8,
              marginBottom: 8,
            }),
          );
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
      const tblEl = await buildTableElement(child);
      if (tblEl) elements.push(tblEl);
    }
  };

  for (const child of body.children) {
    await processBlockNode(child);
  }
  flushList();

  // Append referenced footnotes & document footers cleanly at bottom of document
  if (referencedFootnotes.length > 0) {
    for (let fi = 0; fi < referencedFootnotes.length; fi++) {
      const fn = referencedFootnotes[fi];
      elements.push(
        makeRichParagraph(
          [{ text: `[${fn.num}] ${fn.text}`, color: '#475569', fontSize: '12px' }],
          { marginTop: fi === 0 ? 18 : 4, ...(fi === 0 ? { borderBottom: 'none' } : {}) },
        ),
      );
    }
  }
  if (footerTexts.length > 0) {
    elements.push(
      makeRichParagraph(
        [{ text: footerTexts[0], color: '#64748B', fontSize: '12px' }],
        { textAlign: 'center', marginTop: 16 },
      ),
    );
  }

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
