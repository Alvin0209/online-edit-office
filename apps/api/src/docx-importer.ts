import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import * as Y from 'yjs';
import { type DocPageSetup, type ImportWarning, YDOC_ROOTS } from '@online-office/shared-schema';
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
  /** `null` explicitly clears inherited heading level (ECMA-376 outlineLvl=9 Body Text). */
  outlineLevel?: number | null;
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
  numId?: string;
  numIlvl?: number;
}

interface RichInlineRun {
  text: string;
  hardBreak?: boolean;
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

function findAllDesc(node: XmlNode | undefined, localName: string, out: XmlNode[] = []): XmlNode[] {
  if (!node) return out;
  for (const child of node.children) {
    if (child.local === localName) {
      out.push(child);
    } else {
      findAllDesc(child, localName, out);
    }
  }
  return out;
}

function resolveZipPath(baseDir: string, target: string): string {
  let normalized = target.replace(/\\/g, '/');
  try {
    normalized = decodeURIComponent(normalized);
  } catch {
    // keep raw if malformed percent-encoding
  }
  const cleanTarget = normalized.replace(/^\/+/, '');
  if (normalized.startsWith('/')) return cleanTarget;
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

function applyThemeTintShade(baseHex6: string, tintHex?: string, shadeHex?: string): string {
  let r = parseInt(baseHex6.slice(0, 2), 16);
  let g = parseInt(baseHex6.slice(2, 4), 16);
  let b = parseInt(baseHex6.slice(4, 6), 16);
  if (tintHex && /^[0-9a-fA-F]{2}$/.test(tintHex)) {
    const f = parseInt(tintHex, 16) / 255;
    r = Math.round(r * f + 255 * (1 - f));
    g = Math.round(g * f + 255 * (1 - f));
    b = Math.round(b * f + 255 * (1 - f));
  }
  if (shadeHex && /^[0-9a-fA-F]{2}$/.test(shadeHex)) {
    const f = parseInt(shadeHex, 16) / 255;
    r = Math.round(r * f);
    g = Math.round(g * f);
    b = Math.round(b * f);
  }
  const toHex = (n: number) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0').toUpperCase();
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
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

function parseWordBorderCss(bdr: XmlNode | undefined, preserveExplicitNone = false): string | undefined {
  if (!bdr) return undefined;
  const val = (bdr.attrs.val ?? '').toLowerCase();
  if (!val) return undefined;
  if (val === 'none' || val === 'nil') {
    return preserveExplicitNone ? 'none' : undefined;
  }
  const szEighths = Number(bdr.attrs.sz ?? 4);
  const px = Math.max(
    1,
    Math.min(6, Math.round(((Number.isFinite(szEighths) && szEighths > 0 ? szEighths : 4) / 8) * (96 / 72) * 10) / 10),
  );
  const color = normalizeHex(bdr.attrs.color) ?? '#334155';
  let style = 'solid';
  if (val === 'double' || val === 'triple') style = 'double';
  else if (val.includes('dash')) style = 'dashed';
  else if (val.includes('dot')) style = 'dotted';
  const effectivePx = style === 'double' ? Math.max(3, px) : px;
  return `${effectivePx}px ${style} ${color}`;
}

const SUP_MAP: Record<string, string> = {
  '0': '⁰',
  '1': '¹',
  '2': '²',
  '3': '³',
  '4': '⁴',
  '5': '⁵',
  '6': '⁶',
  '7': '⁷',
  '8': '⁸',
  '9': '⁹',
  '+': '⁺',
  '-': '⁻',
};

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
      const inner = findChildren(node, 'e')
        .map((e) => extractOmmlText(e))
        .join(', ');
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
  const validRuns = runs.filter((r) => r.hardBreak || r.text.length > 0);
  if (validRuns.length === 0) return;

  const nodes: Array<Y.XmlText | Y.XmlElement> = [];
  let xmlText: Y.XmlText | null = null;
  let offset = 0;
  let prevMarkKeys = new Set<string>();

  const flushText = () => {
    if (xmlText && offset > 0) {
      nodes.push(xmlText);
    }
    xmlText = null;
    offset = 0;
    prevMarkKeys = new Set<string>();
  };

  for (const run of validRuns) {
    if (run.hardBreak) {
      flushText();
      nodes.push(new Y.XmlElement('hardBreak'));
      continue;
    }

    if (!xmlText) xmlText = new Y.XmlText();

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

  flushText();
  if (nodes.length > 0) {
    el.insert(0, nodes);
  }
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
  if (attrs.marginTop !== undefined && attrs.marginTop >= 0) {
    el.setAttribute('marginTop', Math.min(80, Math.round(attrs.marginTop)) as unknown as string);
  }
  if (attrs.marginBottom !== undefined && attrs.marginBottom >= 0) {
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
 * Preserves style inheritance, pPrDefault, Chinese char/line indents & spacing,
 * true hardBreak nodes, theme tints/shades, hyperlinks, parallel embedded images,
 * page setup metadata (`docPageSetup`), tblGrid/tcW widths, explicit borderless cells,
 * vAlign, page breaks, and merged/shaded tables.
 */
export async function parseDocxHighFidelity(params: {
  ydoc: Y.Doc;
  buffer: Buffer;
  storeMediaAsset?: StoreMediaAssetFn;
}): Promise<{
  elements: Y.XmlElement[];
  blockCount: number;
  imageCount: number;
  tableCount: number;
  warnings: ImportWarning[];
}> {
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

  // Case-insensitive ZIP index for WPS / third-party archives with mixed-case paths
  const zipIndex = new Map<string, JSZip.JSZipObject>();
  for (const [k, obj] of Object.entries(zip.files)) {
    zipIndex.set(k.replace(/\\/g, '/').toLowerCase(), obj);
  }
  const getZipEntry = (p: string): JSZip.JSZipObject | null => {
    const clean = p.replace(/\\/g, '/').replace(/^\/+/, '');
    return zip.file(clean) ?? zipIndex.get(clean.toLowerCase()) ?? null;
  };

  // Resolve main document path from _rels/.rels (fallback to word/document.xml)
  let mainDocPath = 'word/document.xml';
  const rootRelsEntry = getZipEntry('_rels/.rels');
  if (rootRelsEntry) {
    const rootRelsTree = parseXmlTree(await rootRelsEntry.async('string'));
    for (const rel of findChildren(rootRelsTree, 'Relationship')) {
      const relType = (rel.attrs.Type ?? '').toLowerCase();
      if (relType.endsWith('/officedocument') && rel.attrs.Target) {
        const candidate = resolveZipPath('', rel.attrs.Target);
        if (getZipEntry(candidate)) {
          mainDocPath = candidate;
          break;
        }
      }
    }
  }
  const mainDocDir = mainDocPath.includes('/') ? mainDocPath.slice(0, mainDocPath.lastIndexOf('/')) : '';
  const mainDocBase = mainDocPath.includes('/') ? mainDocPath.slice(mainDocPath.lastIndexOf('/') + 1) : mainDocPath;

  const docEntry = getZipEntry(mainDocPath);
  if (!docEntry) {
    throw Object.assign(new Error('无效的 .docx 文件（缺少正文 document.xml）'), { statusCode: 400 });
  }

  const runtimeWarnings: ImportWarning[] = [];
  let skippedUnsupportedMediaCount = 0;
  let externalLinkedImageCount = 0;
  let flattenedTextboxCount = 0;

  // 1. Parse document relationships (embedded images + external hyperlinks + header/footer refs)
  const relsMap = new Map<string, RelEntry>();
  const relsPath = mainDocDir ? `${mainDocDir}/_rels/${mainDocBase}.rels` : `_rels/${mainDocBase}.rels`;
  const relsEntry = getZipEntry(relsPath) ?? getZipEntry('word/_rels/document.xml.rels');
  if (relsEntry) {
    const relsTree = parseXmlTree(await relsEntry.async('string'));
    for (const rel of findChildren(relsTree, 'Relationship')) {
      if (rel.attrs.Id && rel.attrs.Target) {
        const external =
          (rel.attrs.TargetMode ?? '').toLowerCase() === 'external' ||
          /^(https?:|mailto:)/i.test(rel.attrs.Target);
        relsMap.set(rel.attrs.Id, {
          target: external ? rel.attrs.Target : resolveZipPath(mainDocDir || 'word', rel.attrs.Target),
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
  const themeEntry = getZipEntry('word/theme/theme1.xml');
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

  const resolveShadingColor = (shd: XmlNode | undefined): string | undefined => {
    if (!shd) return undefined;
    const direct = normalizeHex(shd.attrs.fill);
    if (direct) return direct;
    const themeFill = shd.attrs.themeFill;
    if (themeFill && themeColors[themeFill]) {
      return applyThemeTintShade(themeColors[themeFill], shd.attrs.themeFillTint, shd.attrs.themeFillShade);
    }
    return undefined;
  };

  // 3. Parse word/styles.xml with docDefaults (rPrDefault + pPrDefault) & full basedOn inheritance
  const rawStyles = new Map<string, DocxStyleDef>();
  let defaultRunFontSizePt = 10.5; // Word default 五号 (10.5pt)
  let defaultRunFontFamily: string | undefined;
  let defaultParaStyle: Partial<DocxStyleDef> = {};

  const defaultFontSizePx = () => (defaultRunFontSizePt * 96) / 72;

  const parseRunStyleProps = (rPr: XmlNode | undefined) => {
    if (!rPr) return {};
    const bold = flagEnabled(rPr, 'b') ?? flagEnabled(rPr, 'bCs');
    const italic = flagEnabled(rPr, 'i') ?? flagEnabled(rPr, 'iCs');
    const underline = flagEnabled(rPr, 'u');
    const strike = flagEnabled(rPr, 'strike') ?? flagEnabled(rPr, 'dstrike');
    const colorNode = findChild(rPr, 'color');
    let color = normalizeHex(colorNode?.attrs.val);
    if (!color && colorNode?.attrs.themeColor && themeColors[colorNode.attrs.themeColor]) {
      color = applyThemeTintShade(
        themeColors[colorNode.attrs.themeColor],
        colorNode.attrs.themeTint,
        colorNode.attrs.themeShade,
      );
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
    const emPx = defaultFontSizePx();
    const align = parseJc(findChild(pPr, 'jc')?.attrs.val);
    const spc = findChild(pPr, 'spacing');
    // Per ECMA-376, non-zero beforeLines/afterLines take precedence over 0 twips (common in WPS)
    const beforeLinesVal = spc?.attrs.beforeLines !== undefined ? Number(spc.attrs.beforeLines) : NaN;
    const beforeTwipsVal = spc?.attrs.before !== undefined ? Number(spc.attrs.before) : NaN;
    let spaceBeforePx: number | undefined;
    if (Number.isFinite(beforeLinesVal) && beforeLinesVal > 0) {
      spaceBeforePx = Math.round(((beforeLinesVal / 100) * emPx * 1.4) * 10) / 10;
    } else if (Number.isFinite(beforeTwipsVal) && beforeTwipsVal >= 0) {
      spaceBeforePx = twipsToPx(beforeTwipsVal);
    } else if (Number.isFinite(beforeLinesVal) && beforeLinesVal === 0) {
      spaceBeforePx = 0;
    }

    const afterLinesVal = spc?.attrs.afterLines !== undefined ? Number(spc.attrs.afterLines) : NaN;
    const afterTwipsVal = spc?.attrs.after !== undefined ? Number(spc.attrs.after) : NaN;
    let spaceAfterPx: number | undefined;
    if (Number.isFinite(afterLinesVal) && afterLinesVal > 0) {
      spaceAfterPx = Math.round(((afterLinesVal / 100) * emPx * 1.4) * 10) / 10;
    } else if (Number.isFinite(afterTwipsVal) && afterTwipsVal >= 0) {
      spaceAfterPx = twipsToPx(afterTwipsVal);
    } else if (Number.isFinite(afterLinesVal) && afterLinesVal === 0) {
      spaceAfterPx = 0;
    }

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
    const leftCharsVal = ind?.attrs.leftChars !== undefined ? Number(ind.attrs.leftChars) : NaN;
    const leftTwipsVal =
      ind?.attrs.left !== undefined
        ? Number(ind.attrs.left)
        : ind?.attrs.start !== undefined
          ? Number(ind.attrs.start)
          : NaN;
    let indentLeftPx: number | undefined;
    if (Number.isFinite(leftCharsVal) && leftCharsVal > 0) {
      indentLeftPx = Math.round(((leftCharsVal / 100) * emPx) * 10) / 10;
    } else if (Number.isFinite(leftTwipsVal) && leftTwipsVal >= 0) {
      indentLeftPx = twipsToPx(leftTwipsVal);
    }

    const firstLineCharsVal =
      ind?.attrs.firstLineChars !== undefined ? Number(ind.attrs.firstLineChars) : NaN;
    const firstLineTwipsVal = ind?.attrs.firstLine !== undefined ? Number(ind.attrs.firstLine) : NaN;
    let firstLinePx: number | undefined;
    if (Number.isFinite(firstLineCharsVal) && firstLineCharsVal > 0) {
      firstLinePx = Math.round(((firstLineCharsVal / 100) * emPx) * 10) / 10;
    } else if (Number.isFinite(firstLineTwipsVal) && firstLineTwipsVal >= 0) {
      firstLinePx = twipsToPx(firstLineTwipsVal);
    }
    if (ind?.attrs.hanging !== undefined && Number(ind.attrs.hanging) > 0 && indentLeftPx === undefined) {
      indentLeftPx = twipsToPx(Number(ind.attrs.hanging));
    }

    // Per ECMA-376 §17.3.1.20: outlineLvl >= 9 explicitly means normal Body Text (NOT h6!)
    const outlineVal = findChild(pPr, 'outlineLvl')?.attrs.val;
    let outlineLevel: number | null | undefined;
    if (outlineVal !== undefined && Number.isFinite(Number(outlineVal))) {
      const numVal = Number(outlineVal);
      outlineLevel = numVal >= 9 ? null : Math.min(6, Math.max(1, numVal + 1));
    }
    const pageBreakBefore = flagEnabled(pPr, 'pageBreakBefore');
    const backgroundColor = resolveShadingColor(findChild(pPr, 'shd'));
    const borderBottom = parseWordBorderCss(findChild(findChild(pPr, 'pBdr'), 'bottom'), false);
    const numPr = findChild(pPr, 'numPr');
    const numId = findChild(numPr, 'numId')?.attrs.val;
    const numIlvlRaw = findChild(numPr, 'ilvl')?.attrs.val;
    const numIlvl = numIlvlRaw !== undefined && Number.isFinite(Number(numIlvlRaw)) ? Number(numIlvlRaw) : undefined;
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
      numId,
      numIlvl,
    };
  };

  interface TableStyleDef {
    tblBorders?: {
      top?: string;
      bottom?: string;
      left?: string;
      right?: string;
      insideH?: string;
      insideV?: string;
    };
    firstRowBg?: string;
    firstRowColor?: string;
    firstRowBold?: boolean;
  }
  const tableStylesMap = new Map<string, TableStyleDef>();
  let defaultParagraphStyleId: string | undefined;

  const stylesEntry = getZipEntry('word/styles.xml');
  if (stylesEntry) {
    const stylesTree = parseXmlTree(await stylesEntry.async('string'));
    const docDefaults = findChild(stylesTree, 'docDefaults');
    const defRPr = findFirstDesc(findChild(docDefaults, 'rPrDefault'), 'rPr');
    const defRun = parseRunStyleProps(defRPr);
    if (defRun.fontSizePt) defaultRunFontSizePt = defRun.fontSizePt;
    if (defRun.fontFamily) defaultRunFontFamily = defRun.fontFamily;
    const defPPr = findFirstDesc(findChild(docDefaults, 'pPrDefault'), 'pPr');
    if (defPPr) {
      defaultParaStyle = parseParaStyleProps(defPPr);
    }

    for (const st of findChildren(stylesTree, 'style')) {
      const id = st.attrs.styleId;
      if (!id) continue;
      const stType = (st.attrs.type ?? '').toLowerCase();
      if (stType === 'table') {
        const tblPr = findChild(st, 'tblPr');
        const tblBordersNode = findChild(tblPr, 'tblBorders');
        const def: TableStyleDef = {};
        if (tblBordersNode) {
          def.tblBorders = {
            top: parseWordBorderCss(findChild(tblBordersNode, 'top'), true),
            bottom: parseWordBorderCss(findChild(tblBordersNode, 'bottom'), true),
            left: parseWordBorderCss(findChild(tblBordersNode, 'left'), true),
            right: parseWordBorderCss(findChild(tblBordersNode, 'right'), true),
            insideH: parseWordBorderCss(findChild(tblBordersNode, 'insideH'), true),
            insideV: parseWordBorderCss(findChild(tblBordersNode, 'insideV'), true),
          };
        }
        const firstRowPr = findChildren(st, 'tblStylePr').find((p) => p.attrs.type === 'firstRow');
        if (firstRowPr) {
          def.firstRowBg = resolveShadingColor(findChild(findChild(firstRowPr, 'tcPr'), 'shd'));
          const frRun = parseRunStyleProps(findChild(firstRowPr, 'rPr'));
          def.firstRowColor = frRun.color;
          def.firstRowBold = frRun.bold;
        }
        tableStylesMap.set(id, def);
        continue;
      }

      if (stType === 'paragraph' && (st.attrs.default === '1' || st.attrs.default === 'true')) {
        defaultParagraphStyleId = id;
      }
      const name = findChild(st, 'name')?.attrs.val;
      const basedOn = findChild(st, 'basedOn')?.attrs.val;
      const pProps = parseParaStyleProps(findChild(st, 'pPr'));
      const rProps = parseRunStyleProps(findChild(st, 'rPr'));
      const inferredHeading = inferHeadingLevel(name ?? '') ?? inferHeadingLevel(id);
      const outlineLevel =
        pProps.outlineLevel === null
          ? null
          : (inferredHeading ?? pProps.outlineLevel ?? undefined);
      rawStyles.set(id, {
        id,
        name,
        basedOn,
        ...pProps,
        ...rProps,
        outlineLevel,
      });
    }
  }

  const resolvedStyleCache = new Map<string, DocxStyleDef>();
  const resolveStyle = (styleId: string | undefined, depth = 0): DocxStyleDef | undefined => {
    const effectiveId = styleId ?? (depth === 0 ? defaultParagraphStyleId : undefined);
    if (!effectiveId || depth > 8) return undefined;
    if (resolvedStyleCache.has(effectiveId)) return resolvedStyleCache.get(effectiveId);
    const raw = rawStyles.get(effectiveId);
    if (!raw) return undefined;
    const parent = raw.basedOn ? resolveStyle(raw.basedOn, depth + 1) : undefined;
    const merged: DocxStyleDef = {
      ...(parent ?? {}),
      ...Object.fromEntries(Object.entries(raw).filter(([, v]) => v !== undefined)),
      id: raw.id,
    };
    // Keep explicit null sentinel so child style with outlineLvl=9 clears parent heading level
    if (raw.outlineLevel === null) {
      merged.outlineLevel = null;
    }
    resolvedStyleCache.set(effectiveId, merged);
    return merged;
  };

  // 4. Parse word/numbering.xml (multi-level ordered/bullet/none + start & lvlOverride)
  interface NumLevelInfo {
    ordered: boolean;
    isNone?: boolean;
    listStyle?: string;
    start?: number;
  }
  const mapNumFmtToCss = (fmt: string, start?: number): NumLevelInfo => {
    const f = fmt.toLowerCase();
    if (f === 'none') return { ordered: false, isNone: true };
    if (f === 'bullet') return { ordered: false };
    if (f === 'lowerletter') return { ordered: true, listStyle: 'lower-alpha', start };
    if (f === 'upperletter') return { ordered: true, listStyle: 'upper-alpha', start };
    if (f === 'lowerroman') return { ordered: true, listStyle: 'lower-roman', start };
    if (f === 'upperroman') return { ordered: true, listStyle: 'upper-roman', start };
    return { ordered: true, listStyle: 'decimal', start };
  };
  const abstractNumLevels = new Map<string, Map<number, NumLevelInfo>>();
  const numLevelMap = new Map<string, Map<number, NumLevelInfo>>();
  const numberingEntry = getZipEntry('word/numbering.xml');
  if (numberingEntry) {
    const numTree = parseXmlTree(await numberingEntry.async('string'));
    for (const abs of findChildren(numTree, 'abstractNum')) {
      const id = abs.attrs.abstractNumId;
      if (!id) continue;
      const lvlMap = new Map<number, NumLevelInfo>();
      for (const lvl of findChildren(abs, 'lvl')) {
        const ilvl = Number(lvl.attrs.ilvl ?? 0);
        const fmt = findChild(lvl, 'numFmt')?.attrs.val ?? 'bullet';
        const startRaw = Number(findChild(lvl, 'start')?.attrs.val ?? 1);
        const start = Number.isFinite(startRaw) && startRaw >= 1 ? startRaw : 1;
        lvlMap.set(Number.isFinite(ilvl) ? ilvl : 0, mapNumFmtToCss(fmt, start));
      }
      abstractNumLevels.set(id, lvlMap);
    }
    for (const num of findChildren(numTree, 'num')) {
      const numId = num.attrs.numId;
      const absRef = findChild(num, 'abstractNumId')?.attrs.val;
      if (numId && absRef && abstractNumLevels.has(absRef)) {
        const cloned = new Map<number, NumLevelInfo>();
        for (const [k, v] of abstractNumLevels.get(absRef)!) {
          cloned.set(k, { ...v });
        }
        for (const ov of findChildren(num, 'lvlOverride')) {
          const ilvl = Number(ov.attrs.ilvl ?? 0);
          if (!Number.isFinite(ilvl)) continue;
          const startOv = Number(findChild(ov, 'startOverride')?.attrs.val ?? NaN);
          const ovLvl = findChild(ov, 'lvl');
          if (ovLvl) {
            const fmt = findChild(ovLvl, 'numFmt')?.attrs.val ?? 'bullet';
            const st = Number(findChild(ovLvl, 'start')?.attrs.val ?? (Number.isFinite(startOv) ? startOv : 1));
            cloned.set(ilvl, mapNumFmtToCss(fmt, Number.isFinite(st) && st >= 1 ? st : 1));
          } else if (Number.isFinite(startOv) && startOv >= 1) {
            const existing = cloned.get(ilvl) ?? { ordered: true, listStyle: 'decimal' };
            cloned.set(ilvl, { ...existing, start: startOv });
          }
        }
        numLevelMap.set(numId, cloned);
      }
    }
  }

  // 4b. Parse word/footnotes.xml
  const footnotesMap = new Map<string, string>();
  const footnotesEntry = getZipEntry('word/footnotes.xml');
  if (footnotesEntry) {
    const fnTree = parseXmlTree(await footnotesEntry.async('string'));
    for (const fn of findChildren(fnTree, 'footnote')) {
      const id = fn.attrs.id;
      const fnType = (fn.attrs.type ?? '').toLowerCase();
      if (!id || fnType === 'separator' || fnType === 'continuationseparator' || Number(id) <= 0) continue;
      const collectText = (n: XmlNode): string =>
        n.local === 't' ? n.text : n.children.map(collectText).join('');
      const txt = findAllDesc(fn, 'p')
        .map((p) => collectText(p).trim())
        .filter(Boolean)
        .join(' ')
        .trim();
      if (txt) footnotesMap.set(id, txt);
    }
  }
  const referencedFootnotes: Array<{ id: string; num: number; text: string }> = [];
  const seenFootnoteIds = new Set<string>();

  // 4c. Parse document.xml first so we can resolve default header/footer via sectPr
  const docTree = parseXmlTree(await docEntry.async('string'));
  const body = findChild(docTree, 'body') ?? docTree;
  const sectPr = findChild(body, 'sectPr');

  const extractPartTextLines = async (partName: string): Promise<string[]> => {
    const entry = getZipEntry(partName);
    if (!entry) return [];
    const tree = parseXmlTree(await entry.async('string'));
    const collectText = (n: XmlNode): string => {
      if (n.local === 't') return n.text;
      if (n.local === 'instrText' || n.local === 'del' || n.local === 'delText') return '';
      if (n.local === 'AlternateContent') {
        const ch = findChild(n, 'Choice') ?? findChild(n, 'Fallback');
        return ch ? collectText(ch) : '';
      }
      return n.children.map(collectText).join('');
    };
    const out: string[] = [];
    for (const p of findAllDesc(tree, 'p')) {
      const txt = collectText(p).replace(/\s+/g, ' ').trim();
      if (txt && !out.includes(txt)) out.push(txt);
    }
    return out;
  };

  const resolveHeaderFooterParts = (refTag: 'headerReference' | 'footerReference', pattern: RegExp): string[] => {
    const refs = findChildren(sectPr, refTag);
    const defaultRef = refs.find((r) => (r.attrs.type ?? 'default').toLowerCase() === 'default') ?? refs[0];
    if (defaultRef) {
      const rid = defaultRef.attrs['r:id'] ?? defaultRef.attrs.id;
      const rel = rid ? relsMap.get(rid) : undefined;
      if (rel && !rel.external && rel.target) return [rel.target];
    }
    return Object.keys(zip.files)
      .filter((name) => pattern.test(name))
      .sort();
  };

  const headerTexts: string[] = [];
  const footerTexts: string[] = [];
  for (const name of resolveHeaderFooterParts('headerReference', /^word\/header\d+\.xml$/i)) {
    for (const line of await extractPartTextLines(name)) {
      if (!headerTexts.includes(line)) headerTexts.push(line);
    }
  }
  for (const name of resolveHeaderFooterParts('footerReference', /^word\/footer\d+\.xml$/i)) {
    for (const line of await extractPartTextLines(name)) {
      if (!footerTexts.includes(line)) footerTexts.push(line);
    }
  }

  // 4d. Extract <w:sectPr> page setup (dimensions, margins, orientation) into META
  const pgSz = findChild(sectPr, 'pgSz');
  const pgMar = findChild(sectPr, 'pgMar');
  const pageSetup: DocPageSetup = {};
  if (pgSz?.attrs.w && Number(pgSz.attrs.w) > 0) pageSetup.pageWidthPx = Math.round(twipsToPx(Number(pgSz.attrs.w)));
  if (pgSz?.attrs.h && Number(pgSz.attrs.h) > 0) pageSetup.pageHeightPx = Math.round(twipsToPx(Number(pgSz.attrs.h)));
  if (pgSz?.attrs.orient === 'landscape') pageSetup.orientation = 'landscape';
  else if (pageSetup.pageWidthPx && pageSetup.pageHeightPx && pageSetup.pageWidthPx > pageSetup.pageHeightPx) {
    pageSetup.orientation = 'landscape';
  }
  if (pgMar?.attrs.top && Number(pgMar.attrs.top) >= 0) pageSetup.marginTopPx = Math.round(twipsToPx(Number(pgMar.attrs.top)));
  if (pgMar?.attrs.right && Number(pgMar.attrs.right) >= 0) pageSetup.marginRightPx = Math.round(twipsToPx(Number(pgMar.attrs.right)));
  if (pgMar?.attrs.bottom && Number(pgMar.attrs.bottom) >= 0) pageSetup.marginBottomPx = Math.round(twipsToPx(Number(pgMar.attrs.bottom)));
  if (pgMar?.attrs.left && Number(pgMar.attrs.left) >= 0) pageSetup.marginLeftPx = Math.round(twipsToPx(Number(pgMar.attrs.left)));
  if (headerTexts.length > 0) pageSetup.headerText = headerTexts[0];
  if (footerTexts.length > 0) pageSetup.footerText = footerTexts[0];

  const usablePageWidthPx = Math.max(
    360,
    (pageSetup.pageWidthPx ?? 794) - (pageSetup.marginLeftPx ?? 76) - (pageSetup.marginRightPx ?? 76),
  );

  // 5. Parallel image asset extraction -> batched single Y.Doc transaction
  const mediaUrlCache = new Map<string, string | null>();
  const pendingAssetManifest: Array<{
    assetId: string;
    sha256: string;
    mimeType: string;
    byteSize: number;
    refType: 'image';
    objectKey?: string;
  }> = [];
  let imageCount = 0;

  // Smart AlternateContent picker: avoid walking both Choice and Fallback for images
  const hasSupportedImageInBranch = (branch: XmlNode): boolean => {
    for (const blip of findAllDesc(branch, 'blip')) {
      const rid = blip.attrs['r:embed'] ?? blip.attrs.embed;
      const rel = rid ? relsMap.get(rid) : undefined;
      if (rel && !rel.external && rel.target && guessImageMime(rel.target) !== 'application/octet-stream') {
        return true;
      }
    }
    for (const imgData of findAllDesc(branch, 'imagedata')) {
      const rid = imgData.attrs['r:id'] ?? imgData.attrs['o:relid'] ?? imgData.attrs.id ?? imgData.attrs.relid;
      const rel = rid ? relsMap.get(rid) : undefined;
      if (rel && !rel.external && rel.target && guessImageMime(rel.target) !== 'application/octet-stream') {
        return true;
      }
    }
    return false;
  };

  const hasRenderableContentInBranch = (branch: XmlNode): boolean => {
    if (findFirstDesc(branch, 't') || findFirstDesc(branch, 'txbxContent')) return true;
    return hasSupportedImageInBranch(branch);
  };

  const pickAlternateContentBranch = (acNode: XmlNode): XmlNode | undefined => {
    const choice = findChild(acNode, 'Choice');
    const fallback = findChild(acNode, 'Fallback');
    if (choice && hasRenderableContentInBranch(choice)) return choice;
    return fallback ?? choice;
  };

  const referencedTargets = new Set<string>();
  const collectReferencedImageRIds = (n: XmlNode) => {
    if (n.local === 'AlternateContent') {
      const picked = pickAlternateContentBranch(n);
      if (picked) collectReferencedImageRIds(picked);
      return;
    }
    if (n.local === 'del') return;
    if (n.local === 'blip') {
      const rid = n.attrs['r:embed'] ?? n.attrs.embed;
      const linkRid = n.attrs['r:link'] ?? n.attrs.link;
      if (!rid && linkRid) {
        externalLinkedImageCount++;
      } else {
        const rel = rid ? relsMap.get(rid) : undefined;
        if (rel && !rel.external && rel.target) referencedTargets.add(rel.target);
      }
    } else if (n.local === 'imagedata') {
      const rid = n.attrs['r:id'] ?? n.attrs['o:relid'] ?? n.attrs.id ?? n.attrs.relid;
      const rel = rid ? relsMap.get(rid) : undefined;
      if (rel && !rel.external && rel.target) referencedTargets.add(rel.target);
    }
    for (const ch of n.children) collectReferencedImageRIds(ch);
  };
  collectReferencedImageRIds(body);

  const resolveMediaTarget = async (target: string): Promise<string | null> => {
    if (mediaUrlCache.has(target)) return mediaUrlCache.get(target)!;
    const entry = getZipEntry(target);
    if (!entry) {
      mediaUrlCache.set(target, null);
      return null;
    }
    const mimeType = guessImageMime(target);
    if (mimeType === 'application/octet-stream') {
      skippedUnsupportedMediaCount++;
      mediaUrlCache.set(target, null);
      return null;
    }
    try {
      const buf = await entry.async('nodebuffer');
      if (storeMediaAsset) {
        try {
          const stored = await storeMediaAsset({ buffer: buf, mimeType });
          const url = stored.url ?? `/api/assets/${stored.id}`;
          mediaUrlCache.set(target, url);
          imageCount++;
          pendingAssetManifest.push({
            assetId: stored.id,
            sha256: stored.sha256,
            mimeType: stored.mimeType,
            byteSize: stored.byteSize,
            refType: 'image',
            objectKey: stored.objectKey,
          });
          return url;
        } catch {
          // Fall through to inline data URL when storage is unavailable.
        }
      }
      const url = `data:${mimeType};base64,${buf.toString('base64')}`;
      mediaUrlCache.set(target, url);
      imageCount++;
      return url;
    } catch {
      mediaUrlCache.set(target, null);
      return null;
    }
  };

  if (referencedTargets.size > 0) {
    const queue = Array.from(referencedTargets);
    let idx = 0;
    const concurrency = Math.min(6, queue.length);
    await Promise.all(
      Array.from({ length: concurrency }, async () => {
        while (idx < queue.length) {
          const target = queue[idx++];
          await resolveMediaTarget(target);
        }
      }),
    );
  }

  const resolveWordImageUrl = async (rId: string | undefined): Promise<string | null> => {
    if (!rId) return null;
    const rel = relsMap.get(rId);
    if (!rel || rel.external || !rel.target) return null;
    return resolveMediaTarget(rel.target);
  };

  // 6. Paragraph extractor returning rich runs (including true hardBreak), images, textBoxes & page breaks
  const parseVmlStyleDimPx = (styleStr: string | undefined, prop: 'width' | 'height'): number | undefined => {
    if (!styleStr) return undefined;
    const m = styleStr.match(new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([0-9.]+)(pt|px|in|cm|mm)?`, 'i'));
    if (!m) return undefined;
    const val = Number(m[1]);
    if (!Number.isFinite(val) || val <= 0) return undefined;
    const unit = (m[2] ?? 'pt').toLowerCase();
    if (unit === 'px') return Math.round(val);
    if (unit === 'in') return Math.round(val * 96);
    if (unit === 'cm') return Math.round((val / 2.54) * 96);
    if (unit === 'mm') return Math.round((val / 25.4) * 96);
    return Math.round((val * 96) / 72);
  };

  const scaleImageToUsableWidth = (
    cx: number | undefined,
    cy: number | undefined,
  ): { width?: number; height?: number } => {
    const validW = cx && cx > 10 ? cx : undefined;
    const validH = cy && cy > 10 ? cy : undefined;
    if (validW && validW > usablePageWidthPx) {
      const ratio = usablePageWidthPx / validW;
      return {
        width: Math.round(usablePageWidthPx),
        height: validH ? Math.max(12, Math.round(validH * ratio)) : undefined,
      };
    }
    return { width: validW, height: validH };
  };

  const extractHyperlinkFromFieldInstr = (instr: string): string | undefined => {
    const m = instr.match(/HYPERLINK\s+(?:"([^"]+)"|'([^']+)'|(\S+))/i);
    const candidate = (m?.[1] ?? m?.[2] ?? m?.[3] ?? '').trim();
    if (/^(https?:|mailto:)/i.test(candidate)) return candidate;
    return undefined;
  };

  const extractParagraphContent = async (
    pNode: XmlNode,
    paraStyle: DocxStyleDef | undefined,
  ): Promise<{
    runs: RichInlineRun[];
    segmentsAfterPageBreak: RichInlineRun[][];
    images: Array<{ src: string; width?: number; height?: number }>;
    textBoxes: Array<{ blocks: Y.XmlElement[]; bgColor?: string; borderColor?: string }>;
    hasPageBreakBefore: boolean;
    hasPageBreakAfter: boolean;
  }> => {
    const pPr = findChild(pNode, 'pPr');
    let hasPageBreakBefore = (flagEnabled(pPr, 'pageBreakBefore') ?? paraStyle?.pageBreakBefore) === true;
    let hasPageBreakAfter = false;
    const segments: RichInlineRun[][] = [[]];
    let runs = segments[0];
    const images: Array<{ src: string; width?: number; height?: number }> = [];
    const textBoxes: Array<{ blocks: Y.XmlElement[]; bgColor?: string; borderColor?: string }> = [];

    // Complex field (w:fldChar begin/separate/end + w:instrText) state stack
    const fieldStack: Array<{ phase: 'instr' | 'result'; instr: string; href?: string }> = [];
    const currentFieldHref = (): string | undefined => {
      for (let idx = fieldStack.length - 1; idx >= 0; idx--) {
        if (fieldStack[idx].phase === 'result' && fieldStack[idx].href) {
          return fieldStack[idx].href;
        }
      }
      return undefined;
    };
    const isInsideFieldInstr = (): boolean =>
      fieldStack.length > 0 && fieldStack[fieldStack.length - 1].phase === 'instr';

    const processDrawingOrPict = async (node: XmlNode) => {
      // Collect ALL textboxes inside drawing/pict (including grouped shapes wpg:wgp / v:group)
      const txbxNodes = findAllDesc(node, 'txbxContent');
      for (const txbx of txbxNodes) {
        const spPr = findFirstDesc(node, 'spPr');
        const hasNoFill = Boolean(findChild(spPr, 'noFill'));
        const tbBgColor = hasNoFill
          ? undefined
          : normalizeHex(findChild(findChild(spPr, 'solidFill'), 'srgbClr')?.attrs.val);
        const lnNode = findChild(spPr, 'ln');
        const hasNoLn = Boolean(findChild(lnNode, 'noFill'));
        const tbBorderColor = hasNoLn
          ? undefined
          : normalizeHex(findChild(findChild(lnNode, 'solidFill'), 'srgbClr')?.attrs.val) ?? '#CBD5E1';

        const tbBlocks: Y.XmlElement[] = [];
        for (const tChild of txbx.children) {
          if (tChild.local === 'p') {
            const tpPr = findChild(tChild, 'pPr');
            const tStyle = resolveStyle(findChild(tpPr, 'pStyle')?.attrs.val);
            const tAttrs = buildParagraphAttrs(tpPr, tStyle);
            const innerExt = await extractParagraphContent(tChild, tStyle);
            for (const img of innerExt.images) {
              tbBlocks.push(makeDocImageNode({ src: img.src, width: img.width, height: img.height }));
            }
            if (innerExt.runs.length > 0) {
              tbBlocks.push(
                makeRichParagraph(innerExt.runs, {
                  ...tAttrs,
                  backgroundColor: tAttrs.backgroundColor ?? tbBgColor,
                  borderColor: tAttrs.borderColor ?? tbBorderColor,
                }),
              );
            }
          } else if (tChild.local === 'tbl') {
            const nestedTbl = await buildTableElement(tChild);
            if (nestedTbl) tbBlocks.push(nestedTbl);
          } else if (tChild.local === 'sdt') {
            const sdtContent = findChild(tChild, 'sdtContent');
            if (sdtContent) {
              for (const sc of sdtContent.children) {
                if (sc.local === 'p') {
                  const tpPr = findChild(sc, 'pPr');
                  const tStyle = resolveStyle(findChild(tpPr, 'pStyle')?.attrs.val);
                  const tAttrs = buildParagraphAttrs(tpPr, tStyle);
                  const innerExt = await extractParagraphContent(sc, tStyle);
                  if (innerExt.runs.length > 0) {
                    tbBlocks.push(
                      makeRichParagraph(innerExt.runs, {
                        ...tAttrs,
                        backgroundColor: tAttrs.backgroundColor ?? tbBgColor,
                        borderColor: tAttrs.borderColor ?? tbBorderColor,
                      }),
                    );
                  }
                }
              }
            }
          }
        }
        if (tbBlocks.length > 0) {
          flattenedTextboxCount++;
          textBoxes.push({ blocks: tbBlocks, bgColor: tbBgColor, borderColor: tbBorderColor });
        }
      }

      // Collect ALL embedded images inside drawing/pict (blip + VML imagedata)
      const seenEmbedIds = new Set<string>();
      const blips = findAllDesc(node, 'blip');
      for (const blip of blips) {
        const embedId = blip.attrs['r:embed'] ?? blip.attrs.embed;
        if (!embedId || seenEmbedIds.has(embedId)) continue;
        seenEmbedIds.add(embedId);
        const url = await resolveWordImageUrl(embedId);
        if (url) {
          const extent = findFirstDesc(node, 'extent');
          const cx = extent?.attrs.cx ? Math.round(Number(extent.attrs.cx) / 9525) : undefined;
          const cy = extent?.attrs.cy ? Math.round(Number(extent.attrs.cy) / 9525) : undefined;
          const scaled = scaleImageToUsableWidth(cx, cy);
          images.push({ src: url, width: scaled.width, height: scaled.height });
        }
      }
      const imgDatas = findAllDesc(node, 'imagedata');
      for (const imgData of imgDatas) {
        const embedId =
          imgData.attrs['r:id'] ?? imgData.attrs['o:relid'] ?? imgData.attrs.id ?? imgData.attrs.relid;
        if (!embedId || seenEmbedIds.has(embedId)) continue;
        seenEmbedIds.add(embedId);
        const url = await resolveWordImageUrl(embedId);
        if (url) {
          const shapeNode = findFirstDesc(node, 'shape');
          const cx = parseVmlStyleDimPx(shapeNode?.attrs.style, 'width');
          const cy = parseVmlStyleDimPx(shapeNode?.attrs.style, 'height');
          const scaled = scaleImageToUsableWidth(cx, cy);
          images.push({ src: url, width: scaled.width, height: scaled.height });
        }
      }
    };

    const visitRunChildren = async (
      children: XmlNode[],
      pushText: (str: string) => void,
      pushHardBreak: () => void,
      pushInlineRun: (r: RichInlineRun) => void,
      flushTextBuf: () => void,
    ) => {
      for (const rc of children) {
        if (rc.local === 'AlternateContent') {
          const picked = pickAlternateContentBranch(rc);
          if (picked) {
            await visitRunChildren(picked.children, pushText, pushHardBreak, pushInlineRun, flushTextBuf);
          }
          continue;
        }
        if (rc.local === 'fldChar') {
          const fldType = (rc.attrs.fldCharType ?? '').toLowerCase();
          if (fldType === 'begin') {
            fieldStack.push({ phase: 'instr', instr: '' });
          } else if (fldType === 'separate') {
            const top = fieldStack[fieldStack.length - 1];
            if (top) {
              top.phase = 'result';
              top.href = extractHyperlinkFromFieldInstr(top.instr);
            }
          } else if (fldType === 'end') {
            fieldStack.pop();
          }
          continue;
        }
        if (rc.local === 'instrText') {
          const top = fieldStack[fieldStack.length - 1];
          if (top && top.phase === 'instr') {
            top.instr += rc.text;
          }
          continue;
        }
        if (isInsideFieldInstr()) {
          // Skip display-less tokens inside field instructions (between begin and separate)
          continue;
        }

        if (rc.local === 't') {
          pushText(rc.text);
        } else if (rc.local === 'tab') {
          pushText('    ');
        } else if (rc.local === 'noBreakHyphen') {
          pushText('-');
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
            flushTextBuf();
            pushInlineRun({ text: `[${fnNum}]`, superscript: true, color: '#2563EB' });
          }
        } else if (rc.local === 'br') {
          if (rc.attrs.type === 'page') {
            flushTextBuf();
            if (runs.length === 0 && segments.length === 1) {
              hasPageBreakBefore = true;
            } else {
              // Start a new segment after mid-paragraph page break
              const nextSeg: RichInlineRun[] = [];
              segments.push(nextSeg);
              runs = nextSeg;
            }
          } else {
            flushTextBuf();
            pushHardBreak();
          }
        } else if (rc.local === 'cr') {
          flushTextBuf();
          pushHardBreak();
        } else if (rc.local === 'lastRenderedPageBreak') {
          // Transient Word line-wrap pagination hint — NEVER inject synthetic hard page breaks
          continue;
        } else if (rc.local === 'drawing' || rc.local === 'pict') {
          await processDrawingOrPict(rc);
        }
      }
    };

    const visit = async (container: XmlNode, activeHref?: string) => {
      for (const child of container.children) {
        if (child.local === 'del' || child.local === 'moveFrom') continue;
        if (child.local === 'AlternateContent') {
          const picked = pickAlternateContentBranch(child);
          if (picked) await visit(picked, activeHref);
          continue;
        }
        if (child.local === 'hyperlink') {
          const rid = child.attrs['r:id'] ?? child.attrs.id;
          const rel = rid ? relsMap.get(rid) : undefined;
          const href = rel && /^(https?:|mailto:)/i.test(rel.rawTarget) ? rel.rawTarget : undefined;
          await visit(child, href ?? activeHref);
          continue;
        }
        if (child.local === 'fldSimple') {
          const fldHref = extractHyperlinkFromFieldInstr(child.attrs.instr ?? '');
          await visit(child, fldHref ?? activeHref);
          continue;
        }
        if (
          child.local === 'sdt' ||
          child.local === 'sdtContent' ||
          child.local === 'ins' ||
          child.local === 'moveTo' ||
          child.local === 'smartTag'
        ) {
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
        const strike = rProps.strike ?? rStyle?.strike ?? paraStyle?.strike ?? false;

        const vertAlign = findChild(rPr, 'vertAlign')?.attrs.val;
        const superscript = vertAlign === 'superscript';
        const subscript = vertAlign === 'subscript';

        const hlName = findChild(rPr, 'highlight')?.attrs.val;
        const shdFill = resolveShadingColor(findChild(rPr, 'shd'));
        const backgroundColor = (hlName ? WORD_HIGHLIGHT_HEX[hlName] : undefined) ?? shdFill;

        const fontSizePt = rProps.fontSizePt ?? rStyle?.fontSizePt ?? paraStyle?.fontSizePt;
        const fontSize =
          fontSizePt && Math.abs(fontSizePt - defaultRunFontSizePt) >= 0.4
            ? `${Math.round(((fontSizePt * 96) / 72) * 10) / 10}px`
            : undefined;
        const fontFamily = rProps.fontFamily ?? rStyle?.fontFamily ?? paraStyle?.fontFamily ?? defaultRunFontFamily;

        let text = '';
        const pushTextBuffer = () => {
          if (!text) return;
          const effHref = activeHref ?? currentFieldHref();
          const underline =
            rProps.underline ?? rStyle?.underline ?? paraStyle?.underline ?? Boolean(effHref);
          const color =
            rProps.color ?? rStyle?.color ?? paraStyle?.color ?? (effHref ? '#2563EB' : undefined);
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
            href: effHref,
          });
          text = '';
        };

        await visitRunChildren(
          child.children,
          (str) => {
            text += str;
          },
          () => {
            runs.push({ text: '', hardBreak: true });
          },
          (r) => {
            runs.push(r);
          },
          pushTextBuffer,
        );

        pushTextBuffer();
      }
    };

    await visit(pNode);

    // If the last segment is empty because of a trailing <w:br w:type="page"/>, mark hasPageBreakAfter
    if (segments.length > 1 && segments[segments.length - 1].length === 0) {
      hasPageBreakAfter = true;
      segments.pop();
    }

    return {
      runs: segments[0],
      segmentsAfterPageBreak: segments.slice(1),
      images,
      textBoxes,
      hasPageBreakBefore,
      hasPageBreakAfter,
    };
  };

  // 7. Walk body children
  const elements: Y.XmlElement[] = [];
  let tableCount = 0;

  interface PendingListItem {
    runs: RichInlineRun[];
    attrs: ParagraphStyleAttrs;
    level: number;
    numId: string;
    ordered: boolean;
    listStyle?: string;
    start?: number;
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
        // If items start deeper than baseLevel (e.g. jump 0 -> 2 -> 1), recurse at cur.level instead of dropping!
        if (cur.level > baseLevel) {
          const nested = buildNestedLists(items, i, cur.level);
          nodes.push(...nested.nodes);
          i = nested.nextIdx;
          continue;
        }
        const groupOrdered = cur.ordered;
        const groupListStyle = cur.listStyle;
        const groupNumId = cur.numId;
        const groupStart = cur.start;
        const listEl = new Y.XmlElement(groupOrdered ? 'orderedList' : 'bulletList');
        if (groupOrdered && groupListStyle && groupListStyle !== 'decimal') {
          listEl.setAttribute('listStyleType', groupListStyle);
        }
        if (groupOrdered && groupStart && groupStart > 1) {
          listEl.setAttribute('start', groupStart as unknown as string);
        }
        const liNodes: Y.XmlElement[] = [];
        while (
          i < items.length &&
          items[i].level === baseLevel &&
          items[i].ordered === groupOrdered &&
          items[i].numId === groupNumId
        ) {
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
          // Guard against non-progressing loops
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
    const align = pProps.align ?? style?.align ?? defaultParaStyle.align;
    const indent = pProps.indentLeftPx ?? style?.indentLeftPx ?? defaultParaStyle.indentLeftPx;
    const firstLineIndent = pProps.firstLinePx ?? style?.firstLinePx ?? defaultParaStyle.firstLinePx;
    const lineHeight = pProps.lineHeight ?? style?.lineHeight ?? defaultParaStyle.lineHeight;
    return {
      textAlign: align,
      indent: indent && indent > 0 ? indent : undefined,
      firstLineIndent: firstLineIndent && firstLineIndent > 0 ? firstLineIndent : undefined,
      lineHeight,
      marginTop: pProps.spaceBeforePx ?? style?.spaceBeforePx ?? defaultParaStyle.spaceBeforePx,
      marginBottom: pProps.spaceAfterPx ?? style?.spaceAfterPx ?? defaultParaStyle.spaceAfterPx,
      backgroundColor: pProps.backgroundColor ?? style?.backgroundColor,
      borderBottom: pProps.borderBottom ?? style?.borderBottom,
    };
  };

  // Helper to unwrap w:sdt / w:sdtContent / w:ins / w:moveTo inside tables/rows/cells
  const unwrapContainerChildren = (node: XmlNode, targetLocal: string): XmlNode[] => {
    const out: XmlNode[] = [];
    const walk = (container: XmlNode) => {
      for (const ch of container.children) {
        if (ch.local === 'del' || ch.local === 'moveFrom') continue;
        if (ch.local === targetLocal) {
          out.push(ch);
        } else if (
          ch.local === 'sdt' ||
          ch.local === 'sdtContent' ||
          ch.local === 'ins' ||
          ch.local === 'moveTo' ||
          ch.local === 'smartTag'
        ) {
          walk(ch);
        } else if (ch.local === 'AlternateContent') {
          const picked = pickAlternateContentBranch(ch);
          if (picked) walk(picked);
        }
      }
    };
    walk(node);
    return out;
  };

  const buildTableElement = async (tblNode: XmlNode): Promise<Y.XmlElement | null> => {
    tableCount++;
    const trNodes = unwrapContainerChildren(tblNode, 'tr');
    if (trNodes.length === 0) return null;

    // Parse <w:tblGrid><w:gridCol w:w="..."/> and proportionally scale to usable A4 width so wide tables never overflow
    const tblGrid = findChild(tblNode, 'tblGrid');
    const rawGridColsPx = findChildren(tblGrid, 'gridCol').map((gc) => {
      const wTwips = Number(gc.attrs.w ?? 0);
      return Number.isFinite(wTwips) && wTwips > 0 ? Math.max(36, Math.round(twipsToPx(wTwips))) : 0;
    });
    const gridSum = rawGridColsPx.reduce((a, b) => a + b, 0);
    const gridScale = gridSum > usablePageWidthPx ? usablePageWidthPx / gridSum : 1;
    const gridColsPx = rawGridColsPx.map((w) =>
      w > 0 ? Math.max(32, Math.round(w * gridScale)) : 0,
    );

    const tblPr = findChild(tblNode, 'tblPr');
    const tblStyleId = findChild(tblPr, 'tblStyle')?.attrs.val;
    const tblStyleDef = tblStyleId ? tableStylesMap.get(tblStyleId) : undefined;
    const tblBorders = findChild(tblPr, 'tblBorders');
    const tblTopCss = parseWordBorderCss(findChild(tblBorders, 'top'), true) ?? tblStyleDef?.tblBorders?.top;
    const tblBottomCss =
      parseWordBorderCss(findChild(tblBorders, 'bottom'), true) ?? tblStyleDef?.tblBorders?.bottom;
    const tblLeftCss = parseWordBorderCss(findChild(tblBorders, 'left'), true) ?? tblStyleDef?.tblBorders?.left;
    const tblRightCss = parseWordBorderCss(findChild(tblBorders, 'right'), true) ?? tblStyleDef?.tblBorders?.right;
    const tblInsideHCss =
      parseWordBorderCss(findChild(tblBorders, 'insideH'), true) ?? tblStyleDef?.tblBorders?.insideH;
    const tblInsideVCss =
      parseWordBorderCss(findChild(tblBorders, 'insideV'), true) ?? tblStyleDef?.tblBorders?.insideV;

    const tblLook = findChild(tblPr, 'tblLook');
    const lookFirstRowDisabled =
      tblLook?.attrs.firstRow === '0' || tblLook?.attrs.firstRow === 'false';

    interface CellSpec {
      isHeader: boolean;
      colspan: number;
      rowspan: number;
      colwidth?: number[];
      bgColor?: string;
      verticalAlign?: string;
      borderTop?: string;
      borderRight?: string;
      borderBottom?: string;
      borderLeft?: string;
      hidden: boolean;
      vMergeStart?: boolean;
      vMergeContinue?: boolean;
      colStart: number;
      hasBoldText: boolean;
      paragraphs: Y.XmlElement[];
    }

    const rowSpecs: CellSpec[][] = [];
    for (let rIdx = 0; rIdx < trNodes.length; rIdx++) {
      const tr = trNodes[rIdx];
      const trPr = findChild(tr, 'trPr');
      const explicitTblHeader = Boolean(findChild(trPr, 'tblHeader'));
      const tcNodes = unwrapContainerChildren(tr, 'tc');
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
        let bgColor = resolveShadingColor(findChild(tcPr, 'shd'));
        if (!bgColor && rIdx === 0 && !lookFirstRowDisabled && tblStyleDef?.firstRowBg) {
          bgColor = tblStyleDef.firstRowBg;
        }

        // Column widths from <w:tblGrid> or <w:tcW w:type="dxa" | "pct">
        let colwidth: number[] | undefined;
        const sliceFromGrid = gridColsPx.slice(colCursor, colCursor + colspan);
        if (sliceFromGrid.length === colspan && sliceFromGrid.every((w) => w > 0)) {
          colwidth = sliceFromGrid;
        } else {
          const tcW = findChild(tcPr, 'tcW');
          const tcWType = (tcW?.attrs.type ?? 'dxa').toLowerCase();
          const tcWVal = Number(tcW?.attrs.w ?? 0);
          if (tcWType === 'dxa' && Number.isFinite(tcWVal) && tcWVal > 0) {
            const scaledTotal = Math.min(usablePageWidthPx, Math.round(twipsToPx(tcWVal) * gridScale));
            const perCol = Math.max(32, Math.round(scaledTotal / colspan));
            colwidth = Array.from({ length: colspan }, () => perCol);
          } else if (tcWType === 'pct' && Number.isFinite(tcWVal) && tcWVal > 0) {
            // OOXML pct is in fiftieths of a percent (5000 = 100%)
            const pct = Math.min(1, tcWVal / 5000);
            const perCol = Math.max(32, Math.round((usablePageWidthPx * pct) / colspan));
            colwidth = Array.from({ length: colspan }, () => perCol);
          }
        }

        const vAlignNode = findChild(tcPr, 'vAlign');
        const rawVAlign = (vAlignNode?.attrs.val ?? '').toLowerCase();
        const verticalAlign =
          rawVAlign === 'top' ? 'top' : rawVAlign === 'bottom' ? 'bottom' : rawVAlign === 'center' ? 'middle' : undefined;

        const tcBorders = findChild(tcPr, 'tcBorders');
        const borderTop =
          parseWordBorderCss(findChild(tcBorders, 'top'), true) ?? (rIdx === 0 ? tblTopCss : tblInsideHCss);
        const borderBottom =
          parseWordBorderCss(findChild(tcBorders, 'bottom'), true) ??
          (rIdx === trNodes.length - 1 ? tblBottomCss : tblInsideHCss);
        const borderLeft =
          parseWordBorderCss(findChild(tcBorders, 'left'), true) ?? (cIdx === 0 ? tblLeftCss : tblInsideVCss);
        const borderRight =
          parseWordBorderCss(findChild(tcBorders, 'right'), true) ??
          (cIdx === tcNodes.length - 1 ? tblRightCss : tblInsideVCss);

        const cellBlocks: Y.XmlElement[] = [];
        let hasBoldText = false;
        const walkCellChildren = async (container: XmlNode) => {
          for (const tcChild of container.children) {
            if (tcChild.local === 'del' || tcChild.local === 'moveFrom') continue;
            if (
              tcChild.local === 'sdt' ||
              tcChild.local === 'sdtContent' ||
              tcChild.local === 'ins' ||
              tcChild.local === 'moveTo'
            ) {
              await walkCellChildren(tcChild);
              continue;
            }
            if (tcChild.local === 'AlternateContent') {
              const picked = pickAlternateContentBranch(tcChild);
              if (picked) await walkCellChildren(picked);
              continue;
            }
            if (tcChild.local === 'p') {
              const cpPr = findChild(tcChild, 'pPr');
              const cStyle = resolveStyle(findChild(cpPr, 'pStyle')?.attrs.val);
              const cAttrs = buildParagraphAttrs(cpPr, cStyle);
              const ext = await extractParagraphContent(tcChild, cStyle);
              if (ext.runs.some((r) => r.bold)) hasBoldText = true;
              for (const img of ext.images) {
                cellBlocks.push(
                  makeDocImageNode({ src: img.src, width: img.width ? Math.min(280, img.width) : undefined }),
                );
              }
              const cellPlain = ext.runs.map((r) => r.text).join('').trim();
              const cellOutlineRaw = findChild(cpPr, 'outlineLvl')?.attrs.val;
              const cellOutline =
                cellOutlineRaw !== undefined && Number.isFinite(Number(cellOutlineRaw))
                  ? Number(cellOutlineRaw) >= 9
                    ? null
                    : Math.min(6, Math.max(1, Number(cellOutlineRaw) + 1))
                  : undefined;
              const cellHeadingLvl =
                cellOutline === null ? undefined : (cellOutline ?? (cStyle?.outlineLevel ?? undefined));
              if (cellPlain && cellHeadingLvl) {
                cellBlocks.push(makeRichHeading(cellHeadingLvl, ext.runs, cAttrs));
              } else if (ext.runs.length > 0 || (ext.images.length === 0 && ext.textBoxes.length === 0)) {
                cellBlocks.push(makeRichParagraph(ext.runs, cAttrs));
              }
              for (const tb of ext.textBoxes) {
                cellBlocks.push(...tb.blocks);
              }
            } else if (tcChild.local === 'tbl') {
              const nestedTbl = await buildTableElement(tcChild);
              if (nestedTbl) cellBlocks.push(nestedTbl);
            }
          }
        };
        await walkCellChildren(tc);
        if (cellBlocks.length === 0) cellBlocks.push(makeRichParagraph([]));

        cells.push({
          isHeader: explicitTblHeader,
          colspan,
          rowspan: 1,
          colwidth,
          bgColor,
          verticalAlign,
          borderTop,
          borderRight,
          borderBottom,
          borderLeft,
          hidden: vMergeContinue,
          vMergeStart,
          vMergeContinue,
          colStart: colCursor,
          hasBoldText,
          paragraphs: cellBlocks,
        });
        colCursor += colspan;
      }

      // Mark row 0 as header when explicitly marked OR multi-row table with header styling cues
      if (rIdx === 0 && !explicitTblHeader && !lookFirstRowDisabled && trNodes.length > 1) {
        const allBorderless =
          tblTopCss === 'none' &&
          tblBottomCss === 'none' &&
          tblLeftCss === 'none' &&
          tblRightCss === 'none' &&
          tblInsideHCss === 'none' &&
          tblInsideVCss === 'none';
        const row0HasHeaderCue =
          cells.some((c) => Boolean(c.bgColor) || c.hasBoldText) ||
          Boolean(tblStyleDef?.firstRowBg || tblStyleDef?.firstRowBold);
        if (!allBorderless && row0HasHeaderCue) {
          for (const c of cells) c.isHeader = true;
        }
      }

      rowSpecs.push(cells);
    }

    // Track which rows actually survive (not 100% hidden vMergeContinue) so rowspan never desyncs TableMap
    const rowVisibleMask = rowSpecs.map((cells) => cells.some((c) => !c.hidden));

    // Compute exact rowspan & bottom border from the bottom-most merged cell
    for (let r = 0; r < rowSpecs.length; r++) {
      for (const cell of rowSpecs[r]) {
        if (!cell.vMergeStart || cell.hidden) continue;
        let rawSpan = 1;
        let visibleSpan = 1;
        let lastMergedCell: CellSpec = cell;
        while (r + rawSpan < rowSpecs.length) {
          const below = rowSpecs[r + rawSpan].find((c) => c.colStart === cell.colStart);
          if (below && below.vMergeContinue) {
            lastMergedCell = below;
            if (rowVisibleMask[r + rawSpan]) visibleSpan++;
            rawSpan++;
          } else {
            break;
          }
        }
        cell.rowspan = visibleSpan;
        if (lastMergedCell !== cell && lastMergedCell.borderBottom) {
          cell.borderBottom = lastMergedCell.borderBottom;
        }
      }
    }

    const table = new Y.XmlElement('table');
    const rowEls: Y.XmlElement[] = [];
    for (let r = 0; r < rowSpecs.length; r++) {
      if (!rowVisibleMask[r]) continue;
      const visible = rowSpecs[r].filter((c) => !c.hidden);
      const trEl = new Y.XmlElement('tableRow');
      const tdEls = visible.map((c) => {
        const td = new Y.XmlElement(c.isHeader ? 'tableHeader' : 'tableCell');
        if (c.colspan > 1) td.setAttribute('colspan', c.colspan as unknown as string);
        if (c.rowspan > 1) td.setAttribute('rowspan', c.rowspan as unknown as string);
        if (c.colwidth) td.setAttribute('colwidth', c.colwidth as unknown as string);
        if (c.bgColor) td.setAttribute('backgroundColor', c.bgColor);
        if (c.verticalAlign) td.setAttribute('verticalAlign', c.verticalAlign);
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
    if (child.local === 'del' || child.local === 'moveFrom') return;

    if (child.local === 'AlternateContent') {
      const picked = pickAlternateContentBranch(child);
      if (picked) {
        for (const inner of picked.children) {
          await processBlockNode(inner);
        }
      }
      return;
    }

    if (child.local === 'sdt') {
      const content = findChild(child, 'sdtContent');
      if (content) {
        for (const inner of content.children) {
          await processBlockNode(inner);
        }
      }
      return;
    }

    if (child.local === 'ins' || child.local === 'moveTo' || child.local === 'smartTag') {
      for (const inner of child.children) {
        await processBlockNode(inner);
      }
      return;
    }

    if (child.local === 'p') {
      const pPr = findChild(child, 'pPr');
      const styleId = findChild(pPr, 'pStyle')?.attrs.val;
      const paraStyle = resolveStyle(styleId);
      const inlineNumPr = findChild(pPr, 'numPr');
      const effectiveNumId = findChild(inlineNumPr, 'numId')?.attrs.val ?? paraStyle?.numId;
      const effectiveNumIlvlRaw = findChild(inlineNumPr, 'ilvl')?.attrs.val;
      const effectiveNumIlvl =
        effectiveNumIlvlRaw !== undefined && Number.isFinite(Number(effectiveNumIlvlRaw))
          ? Number(effectiveNumIlvlRaw)
          : (paraStyle?.numIlvl ?? 0);
      const level =
        Number.isFinite(effectiveNumIlvl) && effectiveNumIlvl >= 0 ? Math.min(6, effectiveNumIlvl) : 0;
      const lvlMap = effectiveNumId ? numLevelMap.get(effectiveNumId) : undefined;
      const lvlInfo = lvlMap?.get(level) ?? lvlMap?.get(0);
      const hasListNum = Boolean(effectiveNumId && effectiveNumId !== '0' && !lvlInfo?.isNone);

      const pAttrs = buildParagraphAttrs(pPr, paraStyle);
      const extracted = await extractParagraphContent(child, paraStyle);

      // Only emit page break for section breaks that are NOT continuous
      const inlineSectPr = findChild(pPr, 'sectPr');
      if (inlineSectPr) {
        const sectType = (findChild(inlineSectPr, 'type')?.attrs.val ?? 'nextPage').toLowerCase();
        if (sectType !== 'continuous') {
          extracted.hasPageBreakAfter = true;
        }
      }

      if (extracted.hasPageBreakBefore && elements.length > 0) {
        flushList();
        elements.push(makePageBreakNode());
      }

      const plainText = extracted.runs.map((r) => r.text).join('').trim();
      const outlineVal = findChild(pPr, 'outlineLvl')?.attrs.val;
      let explicitOutline: number | null | undefined;
      if (outlineVal !== undefined && Number.isFinite(Number(outlineVal))) {
        const n = Number(outlineVal);
        explicitOutline = n >= 9 ? null : Math.min(6, Math.max(1, n + 1));
      }
      const headingLevel =
        explicitOutline === null
          ? undefined
          : (explicitOutline ?? (paraStyle?.outlineLevel ?? undefined));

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
        // Always preserve headings (even auto-numbered headings like "1.1 架构设计") as heading nodes!
        if (headingLevel) {
          flushList();
          elements.push(makeRichHeading(headingLevel, extracted.runs, pAttrs));
        } else if (hasListNum && effectiveNumId) {
          const resolvedLvl = lvlInfo ?? { ordered: false };
          pendingListItems.push({
            runs: extracted.runs,
            attrs: pAttrs,
            level,
            numId: effectiveNumId,
            ordered: resolvedLvl.ordered,
            listStyle: resolvedLvl.listStyle,
            start: resolvedLvl.start,
          });
        } else {
          flushList();
          elements.push(makeRichParagraph(extracted.runs, pAttrs));
        }
      } else if (
        extracted.images.length === 0 &&
        extracted.textBoxes.length === 0 &&
        extracted.segmentsAfterPageBreak.length === 0 &&
        !extracted.hasPageBreakAfter &&
        !extracted.hasPageBreakBefore
      ) {
        if (elements.length > 0 && pendingListItems.length === 0) {
          elements.push(makeRichParagraph([], pAttrs));
        }
      }

      // Emit split segments created by mid-paragraph <w:br w:type="page"/>
      for (const segRuns of extracted.segmentsAfterPageBreak) {
        flushList();
        elements.push(makePageBreakNode());
        if (segRuns.length > 0) {
          elements.push(makeRichParagraph(segRuns, pAttrs));
        }
      }

      if (extracted.textBoxes.length > 0) {
        flushList();
        for (const tb of extracted.textBoxes) {
          for (const blk of tb.blocks) {
            elements.push(blk);
          }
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

  // Append referenced footnotes cleanly at bottom (headers/footers live solely in docPageSetup to avoid duplicate display/export)
  if (referencedFootnotes.length > 0) {
    for (let fi = 0; fi < referencedFootnotes.length; fi++) {
      const fn = referencedFootnotes[fi];
      elements.push(
        makeRichParagraph([{ text: `[${fn.num}] ${fn.text}`, color: '#475569', fontSize: '12px' }], {
          marginTop: fi === 0 ? 18 : 4,
          ...(fi === 0 ? { borderBottom: 'none' } : {}),
        }),
      );
    }
  }

  if (elements.length === 0) {
    elements.push(makeRichParagraph([]));
  }

  if (skippedUnsupportedMediaCount > 0) {
    runtimeWarnings.push({
      code: 'DOCX_UNSUPPORTED_IMAGE_EMF_WMF',
      feature: 'EMF / WMF / TIFF 矢量图像',
      count: skippedUnsupportedMediaCount,
      message: `原文档包含 ${skippedUnsupportedMediaCount} 张浏览器不支持原生显示的 EMF/WMF/TIFF 图片，已跳过显示（可下载原件查看）。`,
    });
  }
  if (externalLinkedImageCount > 0) {
    runtimeWarnings.push({
      code: 'DOCX_EXTERNAL_LINKED_IMAGES',
      feature: '外链图片资源',
      count: externalLinkedImageCount,
      message: `原文档包含 ${externalLinkedImageCount} 张外部路径引用图片，未内嵌于 .docx 包中。`,
    });
  }
  if (flattenedTextboxCount > 0) {
    runtimeWarnings.push({
      code: 'DOCX_TEXTBOX_FLATTENED',
      feature: '浮动文本框',
      count: flattenedTextboxCount,
      message: `原文档包含 ${flattenedTextboxCount} 处浮动文本框，已提取文本与结构并按流式区块呈现。`,
    });
  }

  // Single batched Y.Doc transaction for all assets + pageSetup metadata
  const hasPageSetup = Object.keys(pageSetup).length > 0;
  if (pendingAssetManifest.length > 0 || hasPageSetup) {
    ydoc.transact(() => {
      if (pendingAssetManifest.length > 0) {
        const assetsMap = ydoc.getMap(YDOC_ROOTS.ASSETS);
        for (const item of pendingAssetManifest) {
          assetsMap.set(item.assetId, item);
        }
      }
      if (hasPageSetup) {
        ydoc.getMap(YDOC_ROOTS.META).set('docPageSetup', pageSetup);
      }
    }, 'system-import');
  }

  return {
    elements,
    blockCount: elements.length,
    imageCount,
    tableCount,
    warnings: runtimeWarnings,
  };
}
