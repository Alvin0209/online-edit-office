import crypto from 'node:crypto';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import * as Y from 'yjs';
import {
  type CustomGeometrySpec,
  type PresetPathCommand,
  type PresetPathDef,
  type SlideChartData,
  type SlideChartSeries,
  type SlideElementData,
  type SlideEmbeddedFont,
  type SlideImageCrop,
  type SlidePageData,
  type SlideParagraph,
  type SlideShapeKind,
  type SlideTableBorderSide,
  type SlideTableCell,
  type SlideTextRun,
  SlidesYjsModel,
  evaluateGeometrySpec,
  fingerprintSlidePage,
  isKnownPresetGeometry,
  YDOC_ROOTS,
} from '@online-office/shared-schema';

export interface StoredMediaAsset {
  id: string;
  sha256: string;
  objectKey: string;
  byteSize: number;
  mimeType: string;
  url?: string;
}

export type StoreMediaAssetFn = (params: {
  buffer: Buffer;
  mimeType: string;
}) => Promise<StoredMediaAsset>;

// ============================================================================
// Lightweight XML Tree Helpers (saxes — ISC License)
// ============================================================================
interface XmlNode {
  name: string;
  local: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
}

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
      const strVal = typeof v === 'string' ? v : String(v);
      attrs[k] = strVal;
      const lk = localTag(k);
      if (!(lk in attrs)) attrs[lk] = strVal;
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
    // Tolerate non-strict XML emitted by third-party slide generators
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
    if (child.local === localName) out.push(child);
    findAllDesc(child, localName, out);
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
  const parts = (baseDir ? `${baseDir.replace(/\\/g, '/')}/${cleanTarget}` : cleanTarget).split('/');
  const resolved: string[] = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') resolved.pop();
    else resolved.push(part);
  }
  return resolved.join('/');
}

function getZipFileCaseInsensitive(
  zip: JSZip,
  zipIndex: Map<string, JSZip.JSZipObject>,
  p: string,
): JSZip.JSZipObject | null {
  const clean = p.replace(/\\/g, '/').replace(/^\/+/, '');
  return zip.file(clean) ?? zipIndex.get(clean.toLowerCase()) ?? null;
}

function isHiddenShapeNode(node: XmlNode | undefined, nvTag?: string): boolean {
  const nv = nvTag ? findChild(node, nvTag) : node;
  const cNvPr = findChild(nv, 'cNvPr');
  const hidden = cNvPr?.attrs.hidden;
  return hidden === '1' || hidden === 'true';
}

function isDarkGradientCss(grad: string | undefined): boolean {
  if (!grad) return false;
  const hexes = grad.match(/#[0-9a-fA-F]{6}\b/g);
  if (!hexes || hexes.length === 0) return false;
  let lumSum = 0;
  for (const h of hexes) {
    const r = parseInt(h.slice(1, 3), 16);
    const g = parseInt(h.slice(3, 5), 16);
    const b = parseInt(h.slice(5, 7), 16);
    lumSum += (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  }
  return lumSum / hexes.length < 0.48;
}

const WINGDINGS_BULLET_MAP: Record<string, string> = {
  '\uF0B7': '•',
  '\uF0A7': '▪',
  '\uF0A8': '▫',
  '\uF076': '❖',
  '\uF0D8': '➢',
  '\uF0FC': '✓',
  '\uF06E': '▪',
  '\uF071': '❑',
  '\uF075': '◆',
  '\uF077': '◆',
  '\uF0A1': '○',
  '\uF06C': '●',
  '\uF0E0': '➜',
  '\uF0B0': '○',
  '\uF02D': '–',
};

function normalizeBulletGlyph(rawChar: string, bulletFont?: string): string {
  if (WINGDINGS_BULLET_MAP[rawChar]) return WINGDINGS_BULLET_MAP[rawChar];
  const lf = (bulletFont ?? '').toLowerCase();
  if (lf.includes('wingdings') || lf.includes('webdings') || lf.includes('symbol')) {
    if (rawChar === 'l' || rawChar === 'n') return '•';
    if (rawChar === 'q' || rawChar === 'o') return '▪';
    if (rawChar === 'v' || rawChar === 'u') return '❖';
    if (rawChar === 'ü' || rawChar === 'þ') return '✓';
    if (rawChar === 'Ø' || rawChar === 'à') return '➢';
    if (rawChar.charCodeAt(0) >= 0xf000) return '•';
  }
  return rawChar;
}

function getDirName(zipPath: string): string {
  const idx = zipPath.lastIndexOf('/');
  return idx >= 0 ? zipPath.slice(0, idx) : '';
}

function getBaseName(zipPath: string): string {
  const idx = zipPath.lastIndexOf('/');
  return idx >= 0 ? zipPath.slice(idx + 1) : zipPath;
}

interface RelEntry {
  target: string;
  rawTarget: string;
  type: string;
  external: boolean;
}

async function readRelsMap(
  zip: JSZip,
  partPath: string,
  zipIndex?: Map<string, JSZip.JSZipObject>,
): Promise<Map<string, RelEntry>> {
  const map = new Map<string, RelEntry>();
  const dir = getDirName(partPath);
  const base = getBaseName(partPath);
  const relsPath = dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
  const relsFile = zipIndex ? getZipFileCaseInsensitive(zip, zipIndex, relsPath) : zip.file(relsPath);
  if (!relsFile) return map;
  const tree = parseXmlTree(await relsFile.async('string'));
  for (const rel of findChildren(tree, 'Relationship')) {
    if (rel.attrs.Id && rel.attrs.Target) {
      const external = (rel.attrs.TargetMode ?? '').toLowerCase() === 'external';
      map.set(rel.attrs.Id, {
        target: external ? rel.attrs.Target : resolveZipPath(dir, rel.attrs.Target),
        rawTarget: rel.attrs.Target,
        type: rel.attrs.Type ?? '',
        external,
      });
    }
  }
  return map;
}

function resolveHyperlink(
  hlinkNode: XmlNode | undefined,
  rels: Map<string, RelEntry> | undefined,
  slidePathToIndex: Map<string, number> | undefined,
): { href?: string; slideJumpIndex?: number } {
  if (!hlinkNode || !rels) return {};
  const rid = hlinkNode.attrs['r:id'] ?? hlinkNode.attrs.id;
  if (!rid) return {};
  const rel = rels.get(rid);
  if (!rel) return {};
  const action = hlinkNode.attrs.action ?? '';
  if (action.includes('hlinksldjump') || (!rel.external && slidePathToIndex?.has(rel.target))) {
    const idx = slidePathToIndex?.get(rel.target);
    if (idx !== undefined) return { slideJumpIndex: idx };
  }
  if (rel.external && /^(https?:|mailto:)/i.test(rel.rawTarget)) {
    return { href: rel.rawTarget };
  }
  return {};
}

// ============================================================================
// OOXML Theme, Font & Color Space Engine (ECMA-376)
// ============================================================================
interface ThemeContext {
  colors: Record<string, string>; // scheme key -> 6-char hex (no #)
  clrMap: Record<string, string>; // bg1 -> lt1, tx1 -> dk1, etc.
  majorFont: string;
  minorFont: string;
  majorLatinFont: string;
  majorEaFont: string;
  minorLatinFont: string;
  minorEaFont: string;
  fillStyleLst?: XmlNode[];
  bgFillStyleLst?: XmlNode[];
  lnStyleLst?: XmlNode[];
}

const DEFAULT_THEME_COLORS: Record<string, string> = {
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
  hlink: '2563EB',
  folHlink: '7C3AED',
};

const DEFAULT_CLR_MAP: Record<string, string> = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'lt2',
  tx2: 'dk2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
};

const PRESET_COLORS: Record<string, string> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  cyan: '00FFFF',
  magenta: 'FF00FF',
  gray: '808080',
  grey: '808080',
  ltGray: 'D3D3D3',
  dkGray: 'A9A9A9',
  silver: 'C0C0C0',
  navy: '000080',
  teal: '008080',
  orange: 'FFA500',
  purple: '800080',
  brown: 'A52A2A',
  pink: 'FFC0CB',
  gold: 'FFD700',
  dkBlue: '00008B',
  ltBlue: 'ADD8E6',
  dkGreen: '006400',
  dkRed: '8B0000',
};

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
  const hue2rgb = (p: number, q: number, t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    Math.round(hue2rgb(p, q, h + 1 / 3) * 255),
    Math.round(hue2rgb(p, q, h) * 255),
    Math.round(hue2rgb(p, q, h - 1 / 3) * 255),
  ];
}

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function toHexByte(n: number): string {
  return clampByte(n).toString(16).padStart(2, '0').toUpperCase();
}

function resolveColorNode(
  container: XmlNode | undefined,
  theme: ThemeContext,
  phColorOverride?: string,
): string | undefined {
  if (!container) return undefined;

  let colorEl: XmlNode | undefined;
  let baseHex: string | undefined;

  for (const child of container.children) {
    if (child.local === 'srgbClr' && child.attrs.val) {
      colorEl = child;
      baseHex = child.attrs.val.replace('#', '');
      break;
    }
    if (child.local === 'schemeClr' && child.attrs.val) {
      colorEl = child;
      const key = child.attrs.val;
      if (key === 'phClr' && phColorOverride) {
        baseHex = phColorOverride.replace('#', '');
      } else {
        const mapped = theme.clrMap[key] ?? key;
        baseHex = theme.colors[mapped] ?? theme.colors[key] ?? DEFAULT_THEME_COLORS[mapped] ?? '0F172A';
      }
      break;
    }
    if (child.local === 'sysClr') {
      colorEl = child;
      baseHex = child.attrs.lastClr ?? (child.attrs.val === 'window' ? 'FFFFFF' : '000000');
      break;
    }
    if (child.local === 'prstClr' && child.attrs.val) {
      colorEl = child;
      baseHex = PRESET_COLORS[child.attrs.val] ?? '0F172A';
      break;
    }
    if (child.local === 'scrgbClr') {
      colorEl = child;
      const r = clampByte((Number(child.attrs.r ?? 0) / 100000) * 255);
      const g = clampByte((Number(child.attrs.g ?? 0) / 100000) * 255);
      const b = clampByte((Number(child.attrs.b ?? 0) / 100000) * 255);
      baseHex = `${toHexByte(r)}${toHexByte(g)}${toHexByte(b)}`;
      break;
    }
  }

  if (!baseHex || !colorEl) return undefined;
  const clean = baseHex.replace('#', '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return undefined;

  let r = parseInt(clean.slice(0, 2), 16);
  let g = parseInt(clean.slice(2, 4), 16);
  let b = parseInt(clean.slice(4, 6), 16);
  let alpha = 1;

  let lumMod: number | undefined;
  let lumOff: number | undefined;
  let satMod: number | undefined;
  let satOff: number | undefined;
  let tint: number | undefined;
  let shade: number | undefined;

  for (const mod of colorEl.children) {
    const val = Number(mod.attrs.val);
    if (!Number.isFinite(val)) continue;
    if (mod.local === 'alpha') alpha = Math.max(0, Math.min(1, val / 100000));
    else if (mod.local === 'lumMod') lumMod = val / 100000;
    else if (mod.local === 'lumOff') lumOff = val / 100000;
    else if (mod.local === 'satMod') satMod = val / 100000;
    else if (mod.local === 'satOff') satOff = val / 100000;
    else if (mod.local === 'tint') tint = val / 100000;
    else if (mod.local === 'shade') shade = val / 100000;
  }

  if (lumMod !== undefined || lumOff !== undefined || satMod !== undefined || satOff !== undefined) {
    let [h, s, l] = rgbToHsl(r, g, b);
    if (satMod !== undefined) s = Math.max(0, Math.min(1, s * satMod));
    if (satOff !== undefined) s = Math.max(0, Math.min(1, s + satOff));
    if (lumMod !== undefined) l = l * lumMod;
    if (lumOff !== undefined) l = l + lumOff;
    l = Math.max(0, Math.min(1, l));
    [r, g, b] = hslToRgb(h, s, l);
  }

  if (tint !== undefined) {
    r = clampByte(r * tint + 255 * (1 - tint));
    g = clampByte(g * tint + 255 * (1 - tint));
    b = clampByte(b * tint + 255 * (1 - tint));
  }
  if (shade !== undefined) {
    r = clampByte(r * shade);
    g = clampByte(g * shade);
    b = clampByte(b * shade);
  }

  if (alpha < 0.995) {
    return `rgba(${r}, ${g}, ${b}, ${Number(alpha.toFixed(3))})`;
  }
  return `#${toHexByte(r)}${toHexByte(g)}${toHexByte(b)}`;
}

function parseGradientFill(
  gradNode: XmlNode | undefined,
  theme: ThemeContext,
  phColorOverride?: string,
): string | undefined {
  if (!gradNode) return undefined;
  const gsLst = findChild(gradNode, 'gsLst');
  if (!gsLst) return undefined;
  const stops = findChildren(gsLst, 'gs')
    .map((gs) => {
      const pos = Math.max(0, Math.min(100, Math.round(Number(gs.attrs.pos ?? 0) / 1000)));
      const color = resolveColorNode(gs, theme, phColorOverride);
      return color ? { pos, color } : null;
    })
    .filter((s): s is { pos: number; color: string } => Boolean(s))
    .sort((a, b) => a.pos - b.pos);

  if (stops.length < 2) return undefined;
  const stopStr = stops.map((s) => `${s.color} ${s.pos}%`).join(', ');
  const lin = findChild(gradNode, 'lin');
  if (!lin) {
    const pathNode = findChild(gradNode, 'path');
    if (pathNode) {
      const fillToRect = findChild(pathNode, 'fillToRect');
      const l = finiteNumber(fillToRect?.attrs.l, 50000);
      const t = finiteNumber(fillToRect?.attrs.t, 50000);
      const r = finiteNumber(fillToRect?.attrs.r, 50000);
      const b = finiteNumber(fillToRect?.attrs.b, 50000);
      const cx = Math.max(0, Math.min(100, Math.round((l + (100000 - r)) / 2000)));
      const cy = Math.max(0, Math.min(100, Math.round((t + (100000 - b)) / 2000)));
      const shape = pathNode.attrs.path === 'circle' ? 'circle' : 'ellipse';
      return `radial-gradient(${shape} at ${cx}% ${cy}%, ${stopStr})`;
    }
  }
  const ooxmlDeg = lin?.attrs.ang ? Number(lin.attrs.ang) / 60000 : 0;
  const cssDeg = Math.round((ooxmlDeg + 90) % 360);
  return `linear-gradient(${cssDeg}deg, ${stopStr})`;
}

function parseOuterShadow(effectLst: XmlNode | undefined, theme: ThemeContext, scalePx: number): string | undefined {
  if (!effectLst) return undefined;
  const safeScale = Number.isFinite(scalePx) && scalePx > 0 ? scalePx : 1;
  const shadows: string[] = [];

  const shdw = findChild(effectLst, 'outerShdw');
  if (shdw) {
    const blur = Math.max(2, Math.min(24, Math.round(finiteNumber(shdw.attrs.blurRad, 38100) * safeScale)));
    const dist = Math.max(0, Math.min(16, Math.round(finiteNumber(shdw.attrs.dist, 19050) * safeScale)));
    const dirRad = ((finiteNumber(shdw.attrs.dir, 2700000) / 60000) * Math.PI) / 180;
    const ox = Math.round(Math.cos(dirRad) * dist);
    const oy = Math.round(Math.sin(dirRad) * dist);
    const col = resolveColorNode(shdw, theme) ?? 'rgba(15, 23, 42, 0.14)';
    shadows.push(`${ox}px ${oy}px ${blur}px ${col}`);
  }

  const glow = findChild(effectLst, 'glow');
  if (glow) {
    const blur = Math.max(2, Math.min(32, Math.round(finiteNumber(glow.attrs.rad, 63500) * safeScale)));
    const col = resolveColorNode(glow, theme) ?? 'rgba(59, 130, 246, 0.5)';
    shadows.push(`0px 0px ${blur}px ${col}`);
  }

  return shadows.length > 0 ? shadows.join(', ') : undefined;
}

function parseBlipOpacity(blip: XmlNode | undefined): number | undefined {
  if (!blip) return undefined;
  const alphaModFix = findChild(blip, 'alphaModFix');
  if (!alphaModFix || alphaModFix.attrs.amt === undefined) return undefined;
  const amt = finiteNumber(alphaModFix.attrs.amt, 100000);
  if (amt >= 99900) return undefined;
  return Math.max(0, Math.min(1, Math.round((amt / 100000) * 1000) / 1000));
}

function isDarkColor(color: string | undefined): boolean {
  if (!color) return false;
  let r = 255;
  let g = 255;
  let b = 255;
  const hex = color.match(/^#([0-9a-fA-F]{6})$/);
  if (hex) {
    r = parseInt(hex[1].slice(0, 2), 16);
    g = parseInt(hex[1].slice(2, 4), 16);
    b = parseInt(hex[1].slice(4, 6), 16);
  } else {
    const rgba = color.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/);
    if (!rgba) return false;
    r = Number(rgba[1]);
    g = Number(rgba[2]);
    b = Number(rgba[3]);
  }
  return 0.299 * r + 0.587 * g + 0.114 * b < 130;
}

function resolveFontName(typeface: string | undefined, theme: ThemeContext): string | undefined {
  const tf = typeface?.trim();
  if (!tf) return undefined;
  if (tf === '+mj-lt' || tf === '+mj-cs') return theme.majorLatinFont;
  if (tf === '+mj-ea') return theme.majorEaFont;
  if (tf === '+mn-lt' || tf === '+mn-cs') return theme.minorLatinFont;
  if (tf === '+mn-ea') return theme.minorEaFont;
  return tf;
}

/**
 * Builds a script-aware CSS font stack with Latin font first so East-Asian fallback
 * fonts (e.g. Verdana / 宋体) do not hijack ASCII/Latin serif or sans typography.
 */
function composeFontFamily(
  latinRaw: string | undefined,
  eaRaw: string | undefined,
  theme: ThemeContext,
): string | undefined {
  const latin = resolveFontName(latinRaw, theme);
  const ea = resolveFontName(eaRaw, theme);
  const parts: string[] = [];
  if (latin) parts.push(`"${latin.replace(/"/g, '')}"`);
  if (ea && ea.toLowerCase() !== latin?.toLowerCase()) {
    parts.push(`"${ea.replace(/"/g, '')}"`);
  }
  return parts.length > 0 ? parts.join(', ') : undefined;
}

function parsePatternFill(pattNode: XmlNode | undefined, theme: ThemeContext): string | undefined {
  if (!pattNode) return undefined;
  const prst = pattNode.attrs.prst ?? 'pct10';
  const fg = resolveColorNode(findChild(pattNode, 'fgClr'), theme) ?? '#94A3B8';
  const bg = resolveColorNode(findChild(pattNode, 'bgClr'), theme) ?? '#FFFFFF';
  const pctMatch = prst.match(/^pct(\d+)$/);
  if (pctMatch) {
    const pct = Number(pctMatch[1]);
    const step = pct <= 10 ? 6 : pct <= 25 ? 5 : pct <= 50 ? 4 : 3;
    const dot = pct <= 20 ? 1 : pct <= 50 ? 1.5 : 2;
    return `radial-gradient(${fg} ${dot}px, ${bg} ${dot}px) 0 0 / ${step}px ${step}px`;
  }
  if (prst.includes('DnDiag')) {
    return `repeating-linear-gradient(45deg, ${fg} 0 1px, ${bg} 1px 6px)`;
  }
  if (prst.includes('UpDiag')) {
    return `repeating-linear-gradient(-45deg, ${fg} 0 1px, ${bg} 1px 6px)`;
  }
  if (prst.includes('Vert')) {
    return `repeating-linear-gradient(90deg, ${fg} 0 1px, ${bg} 1px 6px)`;
  }
  if (prst.includes('Horz')) {
    return `repeating-linear-gradient(0deg, ${fg} 0 1px, ${bg} 1px 6px)`;
  }
  return bg;
}

async function parseThemeFromZip(
  zip: JSZip,
  themePath: string,
  zipIndex?: Map<string, JSZip.JSZipObject>,
): Promise<ThemeContext> {
  const ctx: ThemeContext = {
    colors: { ...DEFAULT_THEME_COLORS },
    clrMap: { ...DEFAULT_CLR_MAP },
    majorFont: 'Microsoft YaHei',
    minorFont: 'Microsoft YaHei',
    majorLatinFont: 'Calibri',
    majorEaFont: 'Microsoft YaHei',
    minorLatinFont: 'Calibri',
    minorEaFont: 'Microsoft YaHei',
  };
  const file = zipIndex ? getZipFileCaseInsensitive(zip, zipIndex, themePath) : zip.file(themePath);
  if (!file) return ctx;
  const tree = parseXmlTree(await file.async('string'));
  const clrScheme = findFirstDesc(tree, 'clrScheme');
  if (clrScheme) {
    for (const child of clrScheme.children) {
      const srgb = findChild(child, 'srgbClr')?.attrs.val;
      const sys = findChild(child, 'sysClr')?.attrs.lastClr;
      const val = srgb ?? sys;
      if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
        ctx.colors[child.local] = val.toUpperCase();
      }
    }
  }
  const fontScheme = findFirstDesc(tree, 'fontScheme');
  if (fontScheme) {
    const readGroup = (grp: XmlNode | undefined) => {
      const lt = findChild(grp, 'latin')?.attrs.typeface?.trim();
      const ea = findChild(grp, 'ea')?.attrs.typeface?.trim();
      const cjk = findChildren(grp, 'font').find((f) =>
        ['Hans', 'Hant', 'Jpan', 'Hang'].includes(f.attrs.script ?? ''),
      )?.attrs.typeface?.trim();
      return { lt, ea: ea || cjk };
    };
    const mj = readGroup(findChild(fontScheme, 'majorFont'));
    const mn = readGroup(findChild(fontScheme, 'minorFont'));
    if (mj.lt) ctx.majorLatinFont = mj.lt;
    if (mj.ea) ctx.majorEaFont = mj.ea;
    if (mn.lt) ctx.minorLatinFont = mn.lt;
    if (mn.ea) ctx.minorEaFont = mn.ea;
    ctx.majorFont = mj.ea || mj.lt || ctx.majorFont;
    ctx.minorFont = mn.ea || mn.lt || ctx.minorFont;
  }
  const fmtScheme = findFirstDesc(tree, 'fmtScheme');
  if (fmtScheme) {
    const fillStyleLst = findChild(fmtScheme, 'fillStyleLst');
    if (fillStyleLst) ctx.fillStyleLst = fillStyleLst.children;
    const bgFillStyleLst = findChild(fmtScheme, 'bgFillStyleLst');
    if (bgFillStyleLst) ctx.bgFillStyleLst = bgFillStyleLst.children;
    const lnStyleLst = findChild(fmtScheme, 'lnStyleLst');
    if (lnStyleLst) ctx.lnStyleLst = lnStyleLst.children;
  }
  return ctx;
}

// ============================================================================
// Coordinate Transform & Geometry Mapping
// ============================================================================
interface MappedBox {
  x: number;
  y: number;
  w: number;
  h: number;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
}

interface AffineTransform {
  // Maps child EMU coordinates (x, y, w, h) into logical slide pixel space
  originX: number;
  originY: number;
  scaleX: number;
  scaleY: number;
  /** Composed world-space mapper when an ancestor <p:grpSp> carries rotation or flip */
  mapBox?: (box: MappedBox) => MappedBox;
}

interface TextLevelStyle {
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  latinFont?: string;
  eaFont?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  bullet?: string;
  buNone?: boolean;
  buAutoNum?: string;
  bulletColor?: string;
  bulletFontFamily?: string;
  bulletFontSize?: number;
  bulletSizePct?: number;
  marginLeft?: number;
  indent?: number;
  lineHeight?: number;
  lineHeightPx?: number;
  spaceBefore?: number;
  spaceBeforePct?: number;
  spaceAfter?: number;
  spaceAfterPct?: number;
}

interface PlaceholderDefault {
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  latinFont?: string;
  eaFont?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  valign?: 'top' | 'middle' | 'bottom';
  paddingTop?: number;
  paddingRight?: number;
  paddingBottom?: number;
  paddingLeft?: number;
  noWrap?: boolean;
  textOrientation?: 'horizontal' | 'vertical-rl' | 'vertical-lr';
  autoFit?: 'none' | 'normal' | 'shape';
  fontScale?: number;
  bgColor?: string;
  bgGradient?: string;
  borderColor?: string;
  borderWidth?: number;
  levels?: Map<number, TextLevelStyle>;
}

interface PlaceholderBundle {
  presDefaultLevels?: Map<number, TextLevelStyle>;
  masterTxStyles: {
    title?: Map<number, TextLevelStyle>;
    body?: Map<number, TextLevelStyle>;
    other?: Map<number, TextLevelStyle>;
  };
  masterByType: Map<string, PlaceholderDefault>;
  masterByIdx: Map<string, PlaceholderDefault>;
  layoutByType: Map<string, PlaceholderDefault>;
  layoutByIdx: Map<string, PlaceholderDefault>;
}

interface TableStylePart {
  bgColor?: string;
  textColor?: string;
  bold?: boolean;
  borderTop?: SlideTableBorderSide;
  borderRight?: SlideTableBorderSide;
  borderBottom?: SlideTableBorderSide;
  borderLeft?: SlideTableBorderSide;
  insideH?: SlideTableBorderSide;
  insideV?: SlideTableBorderSide;
}

interface ParsedTableStyle {
  id: string;
  wholeTbl?: TableStylePart;
  firstRow?: TableStylePart;
  lastRow?: TableStylePart;
  firstCol?: TableStylePart;
  lastCol?: TableStylePart;
  band1H?: TableStylePart;
  band2H?: TableStylePart;
  band1V?: TableStylePart;
  band2V?: TableStylePart;
}

function mapPresetGeometry(prst: string | undefined): SlideShapeKind {
  switch (prst) {
    case 'roundRect':
    case 'snipRoundRect':
    case 'round1Rect':
    case 'round2SameRect':
    case 'round2DiagRect':
      return 'roundRect';
    case 'ellipse':
    case 'oval':
    case 'pie':
    case 'donut':
      return 'ellipse';
    case 'triangle':
    case 'rtTriangle':
      return 'triangle';
    case 'diamond':
      return 'diamond';
    case 'hexagon':
      return 'hexagon';
    case 'octagon':
      return 'octagon';
    case 'plus':
    case 'mathPlus':
      return 'plus';
    case 'star5':
    case 'star4':
    case 'star6':
      return 'star5';
    case 'rightArrow':
    case 'notchedRightArrow':
    case 'stripedRightArrow':
      return 'rightArrow';
    case 'leftArrow':
      return 'leftArrow';
    case 'upArrow':
      return 'upArrow';
    case 'downArrow':
      return 'downArrow';
    case 'chevron':
      return 'chevron';
    case 'homePlate':
    case 'pentagon':
      return 'pentagon';
    case 'parallelogram':
    case 'trapezoid':
      return 'parallelogram';
    case 'line':
    case 'lineInv':
    case 'straightConnector1':
    case 'bentConnector2':
    case 'bentConnector3':
    case 'bentConnector4':
    case 'bentConnector5':
    case 'curvedConnector2':
    case 'curvedConnector3':
    case 'curvedConnector4':
    case 'curvedConnector5':
      return 'line';
    default:
      return 'rect';
  }
}

function extractAdjustValues(prstGeom: XmlNode | undefined): Record<string, number> | undefined {
  const avLst = findChild(prstGeom, 'avLst');
  if (!avLst) return undefined;
  const out: Record<string, number> = {};
  let count = 0;
  for (const gd of findChildren(avLst, 'gd')) {
    const name = gd.attrs.name?.trim();
    const fmla = gd.attrs.fmla?.trim();
    if (!name || !fmla) continue;
    const match = fmla.match(/^val\s+(-?\d+(?:\.\d+)?)$/);
    if (!match) continue;
    const value = Number(match[1]);
    if (Number.isFinite(value)) {
      out[name] = value;
      count++;
    }
  }
  return count > 0 ? out : undefined;
}

function parseCustomGeometry(
  spPr: XmlNode | undefined,
  shapeW?: number,
  shapeH?: number,
): {
  d: string;
  viewBox: [number, number];
} | undefined {
  const custGeom = findChild(spPr, 'custGeom');
  if (!custGeom) return undefined;
  const pathLst = findChild(custGeom, 'pathLst');
  const pathNodes = findChildren(pathLst, 'path');
  if (pathNodes.length === 0) return undefined;

  const avLst: Array<[string, string]> = [];
  for (const gd of findChildren(findChild(custGeom, 'avLst'), 'gd')) {
    if (gd.attrs.name && gd.attrs.fmla) avLst.push([gd.attrs.name, gd.attrs.fmla.trim()]);
  }
  const gdLst: Array<[string, string]> = [];
  for (const gd of findChildren(findChild(custGeom, 'gdLst'), 'gd')) {
    if (gd.attrs.name && gd.attrs.fmla) gdLst.push([gd.attrs.name, gd.attrs.fmla.trim()]);
  }

  let inferredW = 0;
  let inferredH = 0;
  const paths: PresetPathDef[] = [];

  for (const pathNode of pathNodes) {
    const pw = Number(pathNode.attrs.w ?? 0);
    const ph = Number(pathNode.attrs.h ?? 0);
    if (pw > inferredW) inferredW = pw;
    if (ph > inferredH) inferredH = ph;

    const cmds: PresetPathCommand[] = [];
    for (const cmd of pathNode.children) {
      if (cmd.local === 'moveTo') {
        const pt = findChild(cmd, 'pt');
        if (pt) {
          const x = pt.attrs.x ?? '0';
          const y = pt.attrs.y ?? '0';
          const nx = Number(x);
          const ny = Number(y);
          if (Number.isFinite(nx) && nx > inferredW) inferredW = nx;
          if (Number.isFinite(ny) && ny > inferredH) inferredH = ny;
          cmds.push(['M', x, y]);
        }
      } else if (cmd.local === 'lnTo') {
        const pt = findChild(cmd, 'pt');
        if (pt) {
          const x = pt.attrs.x ?? '0';
          const y = pt.attrs.y ?? '0';
          const nx = Number(x);
          const ny = Number(y);
          if (Number.isFinite(nx) && nx > inferredW) inferredW = nx;
          if (Number.isFinite(ny) && ny > inferredH) inferredH = ny;
          cmds.push(['L', x, y]);
        }
      } else if (cmd.local === 'cubicBezTo') {
        const pts = findChildren(cmd, 'pt');
        if (pts.length === 3) {
          for (const pt of pts) {
            const nx = Number(pt.attrs.x ?? 0);
            const ny = Number(pt.attrs.y ?? 0);
            if (Number.isFinite(nx) && nx > inferredW) inferredW = nx;
            if (Number.isFinite(ny) && ny > inferredH) inferredH = ny;
          }
          cmds.push([
            'C',
            pts[0].attrs.x ?? '0',
            pts[0].attrs.y ?? '0',
            pts[1].attrs.x ?? '0',
            pts[1].attrs.y ?? '0',
            pts[2].attrs.x ?? '0',
            pts[2].attrs.y ?? '0',
          ]);
        }
      } else if (cmd.local === 'quadBezTo') {
        const pts = findChildren(cmd, 'pt');
        if (pts.length === 2) {
          for (const pt of pts) {
            const nx = Number(pt.attrs.x ?? 0);
            const ny = Number(pt.attrs.y ?? 0);
            if (Number.isFinite(nx) && nx > inferredW) inferredW = nx;
            if (Number.isFinite(ny) && ny > inferredH) inferredH = ny;
          }
          cmds.push([
            'Q',
            pts[0].attrs.x ?? '0',
            pts[0].attrs.y ?? '0',
            pts[1].attrs.x ?? '0',
            pts[1].attrs.y ?? '0',
          ]);
        }
      } else if (cmd.local === 'arcTo') {
        cmds.push([
          'A',
          cmd.attrs.wR ?? '0',
          cmd.attrs.hR ?? '0',
          cmd.attrs.stAng ?? '0',
          cmd.attrs.swAng ?? '0',
        ]);
      } else if (cmd.local === 'close') {
        cmds.push(['Z']);
      }
    }

    if (cmds.length > 0) {
      paths.push({
        c: cmds,
        ...(pw > 0 ? { w: pw } : {}),
        ...(ph > 0 ? { h: ph } : {}),
      });
    }
  }

  const targetW = shapeW && shapeW > 0 ? shapeW : inferredW;
  const targetH = shapeH && shapeH > 0 ? shapeH : inferredH;
  if (paths.length === 0 || targetW <= 0 || targetH <= 0) return undefined;

  // If paths omit explicit w/h and use raw numeric coordinates larger than shapeW/H,
  // treat inferredW/inferredH as the path viewBox so coordinates stay proportional.
  const useInferredViewBox =
    paths.every((p) => !p.w && !p.h) && gdLst.length === 0 && inferredW > 0 && inferredH > 0;
  const evalW = useInferredViewBox ? inferredW : targetW;
  const evalH = useInferredViewBox ? inferredH : targetH;

  const spec: CustomGeometrySpec = { avLst, gdLst, paths };
  const evaluated = evaluateGeometrySpec(spec, evalW, evalH);
  if (!evaluated || evaluated.paths.length === 0) return undefined;
  return {
    d: evaluated.paths.map((p) => p.d).join(' '),
    viewBox: [evalW, evalH],
  };
}

function parseImageCrop(blipFill: XmlNode | undefined): SlideImageCrop | undefined {
  const srcRect = findChild(blipFill, 'srcRect');
  if (!srcRect) return undefined;
  // ECMA-376 §20.1.8.55 allows negative srcRect values (out-crop / padded image frame)
  const clamp = (v: number) => Math.max(-20, Math.min(0.95, Math.round(v * 10000) / 10000));
  const left = clamp(Number(srcRect.attrs.l ?? 0) / 100000);
  const top = clamp(Number(srcRect.attrs.t ?? 0) / 100000);
  const right = clamp(Number(srcRect.attrs.r ?? 0) / 100000);
  const bottom = clamp(Number(srcRect.attrs.b ?? 0) / 100000);
  if (
    Math.abs(left) < 0.0005 &&
    Math.abs(top) < 0.0005 &&
    Math.abs(right) < 0.0005 &&
    Math.abs(bottom) < 0.0005
  ) return undefined;
  if (left + right >= 0.98 || top + bottom >= 0.98) return undefined;
  return { top, right, bottom, left };
}

function parseTableBorderSide(
  ln: XmlNode | undefined,
  theme: ThemeContext,
  scaleEmu: number,
): SlideTableBorderSide | undefined {
  if (!ln) return undefined;
  if (findChild(ln, 'noFill')) return { none: true };
  const color = resolveColorNode(findChild(ln, 'solidFill'), theme);
  if (!color) return undefined;
  const rawW = ln.attrs.w !== undefined ? finiteNumber(ln.attrs.w, 12700) : 12700;
  if (rawW === 0) return { none: true };
  const width = Math.max(0.5, Math.round(rawW * scaleEmu * 10) / 10);
  const dash = parseBorderDash(findChild(ln, 'prstDash')?.attrs.val);
  return { color, width, dash };
}

function parseChartXml(
  chartTree: XmlNode,
  theme: ThemeContext,
  ptToPx: number,
): SlideChartData | undefined {
  const chartNode = findChild(chartTree, 'chart') ?? findFirstDesc(chartTree, 'chart');
  const plotArea = findChild(chartNode, 'plotArea');
  if (!plotArea) return undefined;

  let chartType: SlideChartData['chartType'] | undefined;
  let typeNode: XmlNode | undefined;

  const barChart = findChild(plotArea, 'barChart') ?? findChild(plotArea, 'bar3DChart');
  const lineChart = findChild(plotArea, 'lineChart') ?? findChild(plotArea, 'line3DChart');
  const pieChart = findChild(plotArea, 'pieChart') ?? findChild(plotArea, 'pie3DChart');
  const doughnutChart = findChild(plotArea, 'doughnutChart');
  const areaChart = findChild(plotArea, 'areaChart') ?? findChild(plotArea, 'area3DChart');

  if (barChart) {
    typeNode = barChart;
    const barDir = findChild(barChart, 'barDir')?.attrs.val ?? 'col';
    chartType = barDir === 'bar' ? 'bar' : 'col';
  } else if (lineChart) {
    typeNode = lineChart;
    chartType = 'line';
  } else if (doughnutChart) {
    typeNode = doughnutChart;
    chartType = 'doughnut';
  } else if (pieChart) {
    typeNode = pieChart;
    chartType = 'pie';
  } else if (areaChart) {
    typeNode = areaChart;
    chartType = 'area';
  }
  if (!chartType || !typeNode) return undefined;

  // Chart title (with color/size & PowerPoint single-series auto-title support)
  let title: string | undefined;
  let titleColor: string | undefined;
  let titleFontSize: number | undefined;
  const autoTitleDeleted = findChild(chartNode, 'autoTitleDeleted')?.attrs.val === '1';
  const titleNode = findChild(chartNode, 'title');
  if (titleNode && !autoTitleDeleted) {
    const titleTexts = findAllDesc(titleNode, 't')
      .map((t) => t.text)
      .join('')
      .trim();
    if (titleTexts) title = titleTexts;
    const tDefRPr = findFirstDesc(findChild(titleNode, 'txPr'), 'defRPr');
    titleColor = resolveColorNode(findChild(tDefRPr, 'solidFill'), theme);
    if (tDefRPr?.attrs.sz && Number(tDefRPr.attrs.sz) > 0) {
      titleFontSize = Math.round(((Number(tDefRPr.attrs.sz) / 100) * ptToPx) * 10) / 10;
    }
  }

  // Helper to extract ordered string/numeric cache points (including OOXML <c:multiLvlStrCache>)
  const extractPoints = (container: XmlNode | undefined): string[] => {
    if (!container) return [];
    const multiCache = findFirstDesc(container, 'multiLvlStrCache');
    if (multiCache) {
      const lvls = findChildren(multiCache, 'lvl');
      if (lvls.length > 0) {
        const merged: string[] = [];
        // OOXML lists innermost level first; combine across levels cleanly when multiple exist
        for (let li = lvls.length - 1; li >= 0; li--) {
          const pts = findChildren(lvls[li], 'pt')
            .map((pt) => ({
              idx: Number(pt.attrs.idx ?? 0),
              val: findChild(pt, 'v')?.text ?? '',
            }))
            .sort((a, b) => a.idx - b.idx);
          for (const pt of pts) {
            if (!pt.val) continue;
            merged[pt.idx] = merged[pt.idx] ? `${merged[pt.idx]} ${pt.val}` : pt.val;
          }
        }
        if (merged.some((v) => Boolean(v))) {
          return Array.from({ length: merged.length }, (_, idx) => merged[idx] ?? '');
        }
      }
    }
    const cache =
      findFirstDesc(container, 'strCache') ??
      findFirstDesc(container, 'strLit') ??
      findFirstDesc(container, 'numCache') ??
      findFirstDesc(container, 'numLit');
    if (!cache) return [];
    const pts = findChildren(cache, 'pt')
      .map((pt) => ({
        idx: Number(pt.attrs.idx ?? 0),
        val: findChild(pt, 'v')?.text ?? '',
      }))
      .sort((a, b) => a.idx - b.idx);
    const out: string[] = [];
    for (const pt of pts) {
      out[pt.idx] = pt.val;
    }
    return out.map((v) => v ?? '');
  };

  const accentFallbacks = [
    `#${theme.colors.accent1 ?? '2563EB'}`,
    `#${theme.colors.accent2 ?? 'EA580C'}`,
    `#${theme.colors.accent3 ?? '059669'}`,
    `#${theme.colors.accent4 ?? '7C3AED'}`,
    `#${theme.colors.accent5 ?? '0891B2'}`,
    `#${theme.colors.accent6 ?? 'D97706'}`,
  ];

  let categories: string[] = [];
  const series: SlideChartSeries[] = [];

  for (const [sIdx, ser] of findChildren(typeNode, 'ser').entries()) {
    const tx = findChild(ser, 'tx');
    const serName =
      findChild(tx, 'v')?.text?.trim() ||
      findAllDesc(tx, 'v')
        .map((v) => v.text)
        .join('')
        .trim() ||
      `系列 ${sIdx + 1}`;

    const serSpPr = findChild(ser, 'spPr');
    const serColor =
      resolveColorNode(findChild(serSpPr, 'solidFill'), theme) ??
      resolveColorNode(findChild(findChild(serSpPr, 'ln'), 'solidFill'), theme) ??
      accentFallbacks[sIdx % accentFallbacks.length];

    const cats = extractPoints(findChild(ser, 'cat'));
    if (cats.length > categories.length) categories = cats;

    const rawVals = extractPoints(findChild(ser, 'val'));
    const values = rawVals.map((v) => {
      const n = Number(v);
      return Number.isFinite(n) ? n : 0;
    });

    const dPts = findChildren(ser, 'dPt');
    let pointColors: Array<string | undefined> | undefined;
    if (dPts.length > 0) {
      pointColors = [];
      for (const dpt of dPts) {
        const ptIdx = Number(findChild(dpt, 'idx')?.attrs.val ?? -1);
        const col = resolveColorNode(findChild(findChild(dpt, 'spPr'), 'solidFill'), theme);
        if (ptIdx >= 0 && col) pointColors[ptIdx] = col;
      }
    }

    series.push({ name: serName, color: serColor, values, pointColors });
  }

  if (series.length === 0) return undefined;
  const maxLen = Math.max(categories.length, ...series.map((s) => s.values.length));
  if (categories.length < maxLen) {
    for (let i = categories.length; i < maxLen; i++) categories.push(`${i + 1}`);
  }

  // Data labels
  const dLbls = findChild(typeNode, 'dLbls') ?? findChild(findChildren(typeNode, 'ser')[0], 'dLbls');
  const showValAttr = findChild(dLbls, 'showVal')?.attrs.val;
  const showPctAttr = findChild(dLbls, 'showPercent')?.attrs.val;
  const showDataLabels = showValAttr === '1' || showPctAttr === '1';
  const dataLabelFormat = findChild(dLbls, 'numFmt')?.attrs.formatCode;
  const dLblRPr = findFirstDesc(findChild(dLbls, 'txPr'), 'defRPr');
  const dataLabelFontSize = dLblRPr?.attrs.sz
    ? Math.max(7, Math.round(((Number(dLblRPr.attrs.sz) / 100) * ptToPx) * 10) / 10)
    : undefined;
  const dataLabelBold = dLblRPr?.attrs.b === '1' || dLblRPr?.attrs.b === 'true' || undefined;
  const dataLabelColor = resolveColorNode(findChild(dLblRPr, 'solidFill'), theme);

  // Gap width
  const gapVal = findChild(typeNode, 'gapWidth')?.attrs.val;
  const gapWidth = gapVal && Number.isFinite(Number(gapVal)) ? Number(gapVal) : undefined;

  // Axes
  const catAx = findChild(plotArea, 'catAx');
  const valAx = findChild(plotArea, 'valAx');
  const catOrient = findChild(findChild(catAx, 'scaling'), 'orientation')?.attrs.val ?? 'minMax';
  const catReverseOrder = catOrient === 'maxMin';

  const catTxRPr = findFirstDesc(findChild(catAx, 'txPr'), 'defRPr');
  const valTxRPr = findFirstDesc(findChild(valAx, 'txPr'), 'defRPr');

  const catLabelColor = resolveColorNode(findChild(catTxRPr, 'solidFill'), theme);
  const catLabelFontSize = catTxRPr?.attrs.sz
    ? Math.max(7, Math.round(((Number(catTxRPr.attrs.sz) / 100) * ptToPx) * 10) / 10)
    : undefined;
  const valLabelColor = resolveColorNode(findChild(valTxRPr, 'solidFill'), theme);
  const valLabelFontSize = valTxRPr?.attrs.sz
    ? Math.max(7, Math.round(((Number(valTxRPr.attrs.sz) / 100) * ptToPx) * 10) / 10)
    : undefined;

  const axisColor =
    resolveColorNode(findChild(findChild(findChild(catAx, 'spPr'), 'ln'), 'solidFill'), theme) ??
    resolveColorNode(findChild(findChild(findChild(valAx, 'spPr'), 'ln'), 'solidFill'), theme);

  const catGridNode = findChild(catAx, 'majorGridlines');
  const valGridNode = findChild(valAx, 'majorGridlines');
  const gridColor =
    resolveColorNode(findChild(findChild(findChild(valGridNode, 'spPr'), 'ln'), 'solidFill'), theme) ??
    resolveColorNode(findChild(findChild(findChild(catGridNode, 'spPr'), 'ln'), 'solidFill'), theme);

  const valMinRaw = findChild(findChild(valAx, 'scaling'), 'min')?.attrs.val;
  const valMaxRaw = findChild(findChild(valAx, 'scaling'), 'max')?.attrs.val;
  const valMin = valMinRaw !== undefined && Number.isFinite(Number(valMinRaw)) ? Number(valMinRaw) : undefined;
  const valMax = valMaxRaw !== undefined && Number.isFinite(Number(valMaxRaw)) ? Number(valMaxRaw) : undefined;

  const chartSpPr = findChild(chartTree, 'spPr');
  const plotSpPr = findChild(plotArea, 'spPr');
  const bgColor = findChild(chartSpPr, 'noFill')
    ? 'transparent'
    : resolveColorNode(findChild(chartSpPr, 'solidFill'), theme);
  const plotBgColor = findChild(plotSpPr, 'noFill')
    ? 'transparent'
    : resolveColorNode(findChild(plotSpPr, 'solidFill'), theme);
  const chartLn = findChild(chartSpPr, 'ln');
  const borderColor = findChild(chartLn, 'noFill')
    ? undefined
    : resolveColorNode(findChild(chartLn, 'solidFill'), theme);

  // Auto-title fallback: PowerPoint shows single series name when <c:title> exists without explicit <c:tx>
  if (!title && titleNode && !autoTitleDeleted && series.length === 1 && series[0].name) {
    title = series[0].name;
  }

  const legendNode = findChild(chartNode, 'legend');
  const rawLegendPos = findChild(legendNode, 'legendPos')?.attrs.val;
  const legendPos: SlideChartData['legendPos'] =
    rawLegendPos === 'b' || rawLegendPos === 't' || rawLegendPos === 'l' || rawLegendPos === 'r' || rawLegendPos === 'tr'
      ? rawLegendPos
      : undefined;
  const firstSliceRaw = findChild(typeNode, 'firstSliceAng')?.attrs.val;
  const firstSliceAng =
    firstSliceRaw !== undefined && Number.isFinite(Number(firstSliceRaw))
      ? Number(firstSliceRaw)
      : undefined;

  // Grouping (clustered / stacked / percentStacked)
  const rawGrouping = findChild(typeNode, 'grouping')?.attrs.val;
  const grouping: SlideChartData['grouping'] =
    rawGrouping === 'stacked' || rawGrouping === 'percentStacked' || rawGrouping === 'clustered'
      ? rawGrouping
      : undefined;

  return {
    chartType,
    grouping,
    title,
    titleColor,
    titleFontSize,
    categories,
    series,
    catReverseOrder,
    gapWidth,
    showDataLabels: showDataLabels || undefined,
    dataLabelFormat,
    dataLabelColor,
    dataLabelFontSize,
    dataLabelBold,
    axisColor,
    gridColor,
    catLabelColor,
    catLabelFontSize,
    valLabelColor,
    valLabelFontSize,
    valMin,
    valMax,
    showLegend: Boolean(legendNode) || undefined,
    legendPos,
    firstSliceAng,
    showCatGridlines: Boolean(catGridNode) || undefined,
    showValGridlines: Boolean(valGridNode) || undefined,
    bgColor,
    plotBgColor,
    borderColor,
  };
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

function detectImageMimeFromBytes(buf: Buffer, pathName: string): string {
  const byExt = guessImageMime(pathName);
  if (byExt !== 'application/octet-stream') return byExt;
  if (buf.length >= 8 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) {
    return 'image/png';
  }
  if (buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) {
    return 'image/jpeg';
  }
  if (buf.length >= 6 && (buf.subarray(0, 6).toString('ascii') === 'GIF87a' || buf.subarray(0, 6).toString('ascii') === 'GIF89a')) {
    return 'image/gif';
  }
  if (buf.length >= 12 && buf.subarray(0, 4).toString('ascii') === 'RIFF' && buf.subarray(8, 12).toString('ascii') === 'WEBP') {
    return 'image/webp';
  }
  if (buf.length >= 2 && buf[0] === 0x42 && buf[1] === 0x4d) {
    return 'image/bmp';
  }
  const head = buf.subarray(0, Math.min(256, buf.length)).toString('utf8').trimStart();
  if (head.startsWith('<svg') || (head.startsWith('<?xml') && head.includes('<svg'))) {
    return 'image/svg+xml';
  }
  return 'application/octet-stream';
}

function inspectSfntFontMagic(
  buf: Buffer,
): { mimeType: string; format: 'truetype' | 'opentype' | 'woff2' } | null {
  if (buf.length < 12) return null;
  // TrueType: 0x00010000 or 'true'
  if (
    (buf[0] === 0x00 && buf[1] === 0x01 && buf[2] === 0x00 && buf[3] === 0x00) ||
    buf.subarray(0, 4).toString('ascii') === 'true'
  ) {
    return { mimeType: 'font/ttf', format: 'truetype' };
  }
  // OpenType CFF: 'OTTO'
  if (buf.subarray(0, 4).toString('ascii') === 'OTTO') {
    return { mimeType: 'font/otf', format: 'opentype' };
  }
  // WOFF2: 'wOF2'
  if (buf.subarray(0, 4).toString('ascii') === 'wOF2') {
    return { mimeType: 'font/woff2', format: 'woff2' };
  }
  return null;
}

/**
 * Unwraps PowerPoint `ppt/fonts/*.fntdata` (raw TTF/OTF, uncompressed W3C EOT container,
 * or ECMA-376 GUID-XOR obfuscated font) into browser-loadable TTF/OTF/WOFF2 bytes.
 * Returns null cleanly for MTX-compressed or unrecognized proprietary containers.
 */
export function extractRawFontFromFntData(
  raw: Buffer,
  guidHint?: string,
): { buffer: Buffer; mimeType: string; format: 'truetype' | 'opentype' | 'woff2' } | null {
  if (raw.length < 16) return null;

  // 1. Direct raw TTF / OTF / WOFF2
  const direct = inspectSfntFontMagic(raw);
  if (direct) return { buffer: raw, ...direct };

  // 2. W3C EOT container (MagicNumber 0x504C at byte offset 34)
  if (raw.length >= 82 && raw.readUInt16LE(34) === 0x504c) {
    const eotSize = raw.readUInt32LE(0);
    const fontDataSize = raw.readUInt32LE(4);
    const flags = raw.readUInt32LE(12);
    // Bit 0x1 = TTEMBED_TTCOMPRESSED (proprietary Agfa MTX compression — skip safely)
    if ((flags & 0x00000001) !== 0) return null;
    if (fontDataSize >= 12 && fontDataSize <= raw.length) {
      const startOffset =
        eotSize > 0 && eotSize <= raw.length && eotSize >= fontDataSize
          ? eotSize - fontDataSize
          : raw.length - fontDataSize;
      const slice = Buffer.from(raw.subarray(startOffset, startOffset + fontDataSize));
      // Bit 0x10000000 = TTEMBED_XORENCRYPTDATA (XOR with 0x50)
      if ((flags & 0x10000000) !== 0) {
        for (let i = 0; i < slice.length; i++) slice[i] ^= 0x50;
      }
      const magic = inspectSfntFontMagic(slice);
      if (magic) return { buffer: slice, ...magic };
    }
  }

  // 3. ECMA-376 Part 2 GUID-XOR obfuscation (.odttf / GUID-named .fntdata)
  const hexGuid = guidHint?.replace(/[^0-9a-fA-F]/g, '');
  if (hexGuid && hexGuid.length === 32 && raw.length >= 32) {
    const keyBytes = new Uint8Array(16);
    for (let i = 0; i < 16; i++) {
      keyBytes[15 - i] = parseInt(hexGuid.slice(i * 2, i * 2 + 2), 16);
    }
    const decoded = Buffer.from(raw);
    for (let i = 0; i < 32; i++) {
      decoded[i] ^= keyBytes[i % 16];
    }
    const magic = inspectSfntFontMagic(decoded);
    if (magic) return { buffer: decoded, ...magic };
  }

  return null;
}

function parseAlign(algn: string | undefined): 'left' | 'center' | 'right' | 'justify' | undefined {
  if (algn === 'ctr') return 'center';
  if (algn === 'r') return 'right';
  if (algn === 'just' || algn === 'dist') return 'justify';
  if (algn === 'l') return 'left';
  return undefined;
}

function parseValign(anchor: string | undefined): 'top' | 'middle' | 'bottom' | undefined {
  if (anchor === 'ctr') return 'middle';
  if (anchor === 'b') return 'bottom';
  if (anchor === 't') return 'top';
  return undefined;
}

function parseBorderDash(prstDash: string | undefined): 'solid' | 'dashed' | 'dotted' | undefined {
  if (!prstDash || prstDash === 'solid') return 'solid';
  if (prstDash.includes('dot') && !prstDash.includes('dash')) return 'dotted';
  return 'dashed';
}

function finiteNumber(raw: string | number | undefined, fallback = 0): number {
  const value = typeof raw === 'number' ? raw : Number(raw);
  return Number.isFinite(value) ? value : fallback;
}

function parseTextOrientation(vert: string | undefined): 'horizontal' | 'vertical-rl' | 'vertical-lr' {
  switch (vert) {
    case 'vert':
    case 'eaVert':
    case 'wordArtVert':
      return 'vertical-rl';
    case 'vert270':
    case 'wordArtVertRtl':
      return 'vertical-lr';
    default:
      return 'horizontal';
  }
}

// ============================================================================
// Rich Text Body Extractor
// ============================================================================
function extractRichTextBody(params: {
  txBody: XmlNode;
  theme: ThemeContext;
  ptToPx: number;
  scaleEmuX: number;
  scaleEmuY: number;
  slideIndex: number;
  phDefault?: PlaceholderDefault;
  defaultTextColor: string;
  rels?: Map<string, RelEntry>;
  slidePathToIndex?: Map<string, number>;
}): {
  content: string;
  paragraphs: SlideParagraph[];
  dominantFontSize: number;
  dominantBold: boolean;
  dominantColor: string;
  dominantAlign: 'left' | 'center' | 'right' | 'justify';
  valign: 'top' | 'middle' | 'bottom';
  padding: [number, number, number, number];
  noWrap: boolean;
  textOrientation: 'horizontal' | 'vertical-rl' | 'vertical-lr';
  autoFit?: 'none' | 'normal' | 'shape';
  fontScale?: number;
  dominantFontFamily?: string;
  textShadow?: string;
} {
  const {
    txBody,
    theme,
    ptToPx,
    scaleEmuX,
    scaleEmuY,
    slideIndex,
    phDefault,
    defaultTextColor,
    rels,
    slidePathToIndex,
  } = params;
  const bodyPr = findChild(txBody, 'bodyPr');
  const lstStyle = findChild(txBody, 'lstStyle');
  const noWrap =
    bodyPr?.attrs.wrap !== undefined
      ? bodyPr.attrs.wrap === 'none'
      : Boolean(phDefault?.noWrap);
  const textOrientation = parseTextOrientation(bodyPr?.attrs.vert) === 'horizontal'
    ? (phDefault?.textOrientation ?? 'horizontal')
    : parseTextOrientation(bodyPr?.attrs.vert);

  // PowerPoint default text insets: lIns=91440 (0.1in), rIns=91440, tIns=45720 (0.05in), bIns=45720
  // Inherit from layout/master placeholder bodyPr before falling back to global OOXML defaults
  const defaultPadX = Math.max(0, Math.round(91440 * scaleEmuX * 10) / 10);
  const defaultPadY = Math.max(0, Math.round(45720 * scaleEmuY * 10) / 10);
  const padding: [number, number, number, number] = [
      bodyPr?.attrs.tIns !== undefined
      ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.tIns) * scaleEmuY * 10) / 10)
      : (phDefault?.paddingTop ?? defaultPadY),
      bodyPr?.attrs.rIns !== undefined
      ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.rIns) * scaleEmuX * 10) / 10)
      : (phDefault?.paddingRight ?? defaultPadX),
      bodyPr?.attrs.bIns !== undefined
      ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.bIns) * scaleEmuY * 10) / 10)
      : (phDefault?.paddingBottom ?? defaultPadY),
      bodyPr?.attrs.lIns !== undefined
      ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.lIns) * scaleEmuX * 10) / 10)
      : (phDefault?.paddingLeft ?? defaultPadX),
  ];

  // PowerPoint auto-fit font shrink multiplier (e.g., fontScale="85000" -> 0.85)
  const normAutofit = findChild(bodyPr, 'normAutofit');
  const spAutoFit = findChild(bodyPr, 'spAutoFit');
  const noAutofit = findChild(bodyPr, 'noAutofit');
  const autoFit: 'none' | 'normal' | 'shape' | undefined = normAutofit
    ? 'normal'
    : spAutoFit
      ? 'shape'
      : noAutofit
        ? 'none'
        : phDefault?.autoFit;
  const fontScale =
    normAutofit?.attrs.fontScale && finiteNumber(normAutofit.attrs.fontScale) > 0
      ? finiteNumber(normAutofit.attrs.fontScale) / 100000
      : (phDefault?.fontScale ?? 1);

  const valign = parseValign(bodyPr?.attrs.anchor) ?? phDefault?.valign ?? 'top';

  // Merge inherited placeholder 9-level styles with shape-level <a:lstStyle> (lvl1pPr .. lvl9pPr)
  const shapeLevels = extractLevelStylesFromContainer(lstStyle, theme, ptToPx, scaleEmuX);
  const lvlDefaults = mergeLevelStyleMaps(phDefault?.levels, shapeLevels);

  const paragraphs: SlideParagraph[] = [];
  const plainLines: string[] = [];
  let firstFontSize: number | undefined;
  let firstBold: boolean | undefined;
  let firstColor: string | undefined;
  let firstFontFamily: string | undefined;
  let firstAlign: 'left' | 'center' | 'right' | 'justify' | undefined;
  let firstTextShadow: string | undefined;
  const autoNumCounters = new Map<number, number>();

  for (const p of findChildren(txBody, 'p')) {
    const pPr = findChild(p, 'pPr');
    const level = pPr?.attrs.lvl ? Number(pPr.attrs.lvl) : 0;
    const lvlDef = lvlDefaults.get(level);

    const align = parseAlign(pPr?.attrs.algn) ?? lvlDef?.align ?? phDefault?.align ?? 'left';
    if (!firstAlign) firstAlign = align;

    // Bullets / numbering (per-level counters + startAt + Wingdings/Symbol PUA glyph normalization)
    let bullet: string | undefined;
    const bulletColor: string | undefined =
      resolveColorNode(findChild(pPr, 'buClr'), theme) ?? lvlDef?.bulletColor;
    const buFontRaw = findChild(pPr, 'buFont')?.attrs.typeface ?? lvlDef?.bulletFontFamily;
    const hasBuNone = Boolean(findChild(pPr, 'buNone'));
    if (!hasBuNone) {
      const buChar = findChild(pPr, 'buChar')?.attrs.char;
      const buAutoNum = findChild(pPr, 'buAutoNum');
      if (buChar) {
        bullet = normalizeBulletGlyph(buChar, buFontRaw);
        autoNumCounters.delete(level);
      } else if (buAutoNum) {
        const startAt = buAutoNum.attrs.startAt ? Number(buAutoNum.attrs.startAt) : 1;
        const nextNum = autoNumCounters.has(level)
          ? autoNumCounters.get(level)! + 1
          : (Number.isFinite(startAt) && startAt >= 1 ? startAt : 1);
        autoNumCounters.set(level, nextNum);
        bullet = formatAutoNum(buAutoNum.attrs.type, nextNum);
      } else if (!lvlDef?.buNone) {
        if (lvlDef?.bullet) {
          bullet = normalizeBulletGlyph(lvlDef.bullet, buFontRaw);
          autoNumCounters.delete(level);
        } else if (lvlDef?.buAutoNum) {
          const nextNum = (autoNumCounters.get(level) ?? 0) + 1;
          autoNumCounters.set(level, nextNum);
          bullet = formatAutoNum(lvlDef.buAutoNum, nextNum);
        } else {
          autoNumCounters.delete(level);
        }
      } else {
        autoNumCounters.delete(level);
      }
    } else {
      autoNumCounters.delete(level);
    }

    // Paragraph spacing, margins & line height (supports BOTH spcPts AND spcPct + inherits from lvlDefaults!)
    const ownPStyle = parseParagraphStyleProps(pPr, theme, ptToPx, scaleEmuX);
    let spaceBefore = ownPStyle.spaceBefore ?? lvlDef?.spaceBefore;
    const spaceBeforePct = ownPStyle.spaceBeforePct ?? lvlDef?.spaceBeforePct;
    let spaceAfter = ownPStyle.spaceAfter ?? lvlDef?.spaceAfter;
    const spaceAfterPct = ownPStyle.spaceAfterPct ?? lvlDef?.spaceAfterPct;

    const lineHeight = ownPStyle.lineHeight ?? (ownPStyle.lineHeightPx === undefined ? lvlDef?.lineHeight : undefined);
    let lineHeightPx = ownPStyle.lineHeightPx ?? (ownPStyle.lineHeight === undefined ? lvlDef?.lineHeightPx : undefined);
    if (lineHeightPx !== undefined && fontScale !== 1) {
      lineHeightPx = Math.round(lineHeightPx * fontScale * 10) / 10;
    }

    // Preserve explicit 0 marginLeft so SlideSurface does not fabricate level*16px indentation
    const marginLeft =
      ownPStyle.marginLeft !== undefined
        ? ownPStyle.marginLeft
        : lvlDef?.marginLeft !== undefined
          ? lvlDef.marginLeft
          : undefined;
    const indent =
      ownPStyle.indent !== undefined
        ? ownPStyle.indent
        : lvlDef?.indent !== undefined
          ? lvlDef.indent
          : undefined;

    const pDefRPr = findChild(pPr, 'defRPr');
    const bulletFontNode = findChild(pPr, 'buFont');
    const bulletSizePctRaw = findChild(pPr, 'buSzPct')?.attrs.val;
    const bulletSizePtsRaw = findChild(pPr, 'buSzPts')?.attrs.val;
    const bulletFontFamily = bulletFontNode?.attrs.typeface
      ? composeFontFamily(bulletFontNode.attrs.typeface, undefined, theme)
      : lvlDef?.bulletFontFamily;
    const bulletFontSize = bulletSizePtsRaw !== undefined
      ? Math.max(5.5, Math.round((finiteNumber(bulletSizePtsRaw) / 100) * ptToPx * 10) / 10)
      : lvlDef?.bulletFontSize;
    const bulletSizePct = bulletSizePctRaw !== undefined
      ? Math.max(0.1, Math.min(4, finiteNumber(bulletSizePctRaw) / 100000))
      : lvlDef?.bulletSizePct;
    const runs: SlideTextRun[] = [];
    let lineText = '';

    for (const child of p.children) {
      if (child.local === 'r' || child.local === 'fld') {
        const rPr = findChild(child, 'rPr');
        const tNode = findChild(child, 't');
        let txt = tNode?.text ?? '';
        if (child.local === 'fld' && child.attrs.type === 'slidenum') {
          const digits = txt.trim();
          txt = digits.length === 2 && digits.startsWith('0')
            ? String(slideIndex + 1).padStart(2, '0')
            : String(slideIndex + 1);
        }
        if (!txt) continue;

        const rawSz = rPr?.attrs.sz ?? pDefRPr?.attrs.sz;
        const rawSzNumber = rawSz !== undefined ? finiteNumber(rawSz, 0) : 0;
        const baseSz = rawSzNumber > 0
          ? (rawSzNumber / 100) * ptToPx
          : lvlDef?.fontSize ?? phDefault?.fontSize ?? 14 * ptToPx;
        const fontSize = Math.max(5.5, Math.round(baseSz * fontScale * 10) / 10);

        const boldAttr = rPr?.attrs.b ?? pDefRPr?.attrs.b;
        const bold =
          boldAttr !== undefined
            ? boldAttr === '1' || boldAttr === 'true'
            : lvlDef?.bold ?? phDefault?.bold ?? false;

        const italicAttr = rPr?.attrs.i ?? pDefRPr?.attrs.i;
        const italic =
          italicAttr !== undefined
            ? italicAttr === '1' || italicAttr === 'true'
            : lvlDef?.italic ?? phDefault?.italic ?? false;

        const hlinkNode = findChild(rPr, 'hlinkClick');
        const link = resolveHyperlink(hlinkNode, rels, slidePathToIndex);
        const hasLink = Boolean(link.href || link.slideJumpIndex !== undefined);

        const uAttr = rPr?.attrs.u ?? pDefRPr?.attrs.u;
        const underline = uAttr !== undefined ? uAttr !== 'none' : hasLink;

        const sAttr = rPr?.attrs.strike ?? pDefRPr?.attrs.strike;
        const strike = Boolean(sAttr && sAttr !== 'noStrike');

        const explicitColor =
          resolveColorNode(findChild(rPr, 'solidFill'), theme) ??
          resolveColorNode(findChild(pDefRPr, 'solidFill'), theme);
        const color =
          explicitColor ??
          (hasLink ? `#${theme.colors.hlink ?? '2563EB'}` : undefined) ??
          lvlDef?.color ??
          phDefault?.color ??
          defaultTextColor;

        const ltFont =
          findChild(rPr, 'latin')?.attrs.typeface?.trim() ||
          findChild(pDefRPr, 'latin')?.attrs.typeface?.trim() ||
          lvlDef?.latinFont ||
          phDefault?.latinFont ||
          theme.minorLatinFont;
        const eaFont =
          findChild(rPr, 'ea')?.attrs.typeface?.trim() ||
          findChild(pDefRPr, 'ea')?.attrs.typeface?.trim() ||
          lvlDef?.eaFont ||
          phDefault?.eaFont ||
          theme.minorEaFont;
        const fontFamily = composeFontFamily(ltFont, eaFont, theme);
        if (firstFontFamily === undefined) firstFontFamily = fontFamily;

        const cap = rPr?.attrs.cap ?? pDefRPr?.attrs.cap;
        const smallCapsAttr = rPr?.attrs.smallCap ?? pDefRPr?.attrs.smallCap;
        const baseline = finiteNumber(rPr?.attrs.baseline ?? pDefRPr?.attrs.baseline, 0);
        const verticalAlign = baseline > 0 ? 'super' : baseline < 0 ? 'sub' : undefined;

        const rawSpc = rPr?.attrs.spc ?? pDefRPr?.attrs.spc;
        const letterSpacing =
          rawSpc && finiteNumber(rawSpc) !== 0
            ? Math.round(((finiteNumber(rawSpc) / 100) * ptToPx) * 100) / 100
            : undefined;

        if (firstFontSize === undefined) firstFontSize = fontSize;
        if (firstBold === undefined) firstBold = bold;
        if (firstColor === undefined) firstColor = color;
        if (firstTextShadow === undefined) {
          firstTextShadow =
            parseOuterShadow(findChild(rPr, 'effectLst'), theme, scaleEmuX) ??
            parseOuterShadow(findChild(pDefRPr, 'effectLst'), theme, scaleEmuX);
        }

        runs.push({
          text: txt,
          fontSize,
          bold: bold || undefined,
          italic: italic || undefined,
          underline: underline || undefined,
          strike: strike || undefined,
          color,
          fontFamily,
          letterSpacing,
          textTransform: cap === 'all' ? 'uppercase' : undefined,
          smallCaps: cap === 'small' || smallCapsAttr === '1' || smallCapsAttr === 'true' || undefined,
          verticalAlign,
          href: link.href,
          slideJumpIndex: link.slideJumpIndex,
        });
        lineText += txt;
      } else if (child.local === 'br') {
        runs.push({ text: '\n' });
        lineText += '\n';
      } else if (child.local === 'tab') {
        runs.push({ text: '\t' });
        lineText += '\t';
      }
    }

    const refFontSize =
      runs.reduce((m, r) => (r.fontSize && r.fontSize > m ? r.fontSize : m), 0) ||
      lvlDef?.fontSize ||
      phDefault?.fontSize ||
      14 * ptToPx;
    if (spaceBefore === undefined && spaceBeforePct && spaceBeforePct > 0) {
      spaceBefore = Math.round(refFontSize * spaceBeforePct * 10) / 10;
    }
    if (spaceAfter === undefined && spaceAfterPct && spaceAfterPct > 0) {
      spaceAfter = Math.round(refFontSize * spaceAfterPct * 10) / 10;
    }
    const endParaSzRaw = findChild(p, 'endParaRPr')?.attrs.sz;
    const emptyFontSize =
      runs.length === 0
        ? Math.max(
            5.5,
            Math.round(
              (endParaSzRaw ? (finiteNumber(endParaSzRaw) / 100) * ptToPx : refFontSize) * fontScale * 10,
            ) / 10,
          )
        : undefined;

    if (runs.length > 0 || paragraphs.length > 0) {
      paragraphs.push({
        runs,
        align,
        bullet: runs.length > 0 ? bullet : undefined,
        bulletColor: runs.length > 0 && bullet ? bulletColor : undefined,
        bulletFontFamily: runs.length > 0 && bullet ? bulletFontFamily : undefined,
        bulletFontSize:
          runs.length > 0 && bullet
            ? bulletFontSize ?? (bulletSizePct ? Math.round(refFontSize * bulletSizePct * 10) / 10 : undefined)
            : undefined,
        emptyFontSize,
        level: level > 0 ? level : undefined,
        spaceBefore,
        spaceAfter,
        lineHeight,
        lineHeightPx,
        marginLeft,
        indent,
      });
    }
    plainLines.push(bullet && lineText ? `${bullet} ${lineText}` : lineText);
  }

  // Trim trailing empty paragraphs
  while (
    paragraphs.length > 1 &&
    paragraphs[paragraphs.length - 1].runs.every((r) => !r.text.trim())
  ) {
    paragraphs.pop();
  }

  return {
    content: plainLines.join('\n').trim(),
    paragraphs,
    dominantFontSize: firstFontSize ?? phDefault?.fontSize ?? Math.round(14 * ptToPx),
    dominantBold: firstBold ?? phDefault?.bold ?? false,
    dominantColor: firstColor ?? phDefault?.color ?? defaultTextColor,
    dominantAlign: firstAlign ?? phDefault?.align ?? 'left',
    valign,
    padding,
    noWrap,
    textOrientation,
    autoFit,
    fontScale: fontScale !== 1 ? fontScale : undefined,
    dominantFontFamily: firstFontFamily,
    textShadow: firstTextShadow,
  };
}

// ============================================================================
// ECMA-376 Full 9-Level Style & Placeholder Inheritance Helpers
// ============================================================================
function formatAutoNum(type: string | undefined, n: number): string {
  switch (type) {
    case 'alphaLcPeriod': return `${String.fromCharCode(96 + ((n - 1) % 26) + 1)}.`;
    case 'alphaUcPeriod': return `${String.fromCharCode(64 + ((n - 1) % 26) + 1)}.`;
    case 'alphaLcParenR': return `${String.fromCharCode(96 + ((n - 1) % 26) + 1)})`;
    case 'arabicParenR': return `${n})`;
    case 'arabicParenBoth': return `(${n})`;
    default: return `${n}.`;
  }
}

function parseOptionalBool(val: string | undefined): boolean | undefined {
  if (val === undefined) return undefined;
  if (val === '1' || val === 'true' || val === 'on') return true;
  if (val === '0' || val === 'false' || val === 'off') return false;
  return undefined;
}

function parseParagraphStyleProps(
  pPr: XmlNode | undefined,
  theme: ThemeContext,
  ptToPx: number,
  scaleEmuX: number,
): TextLevelStyle {
  if (!pPr) return {};
  const defRPr = findChild(pPr, 'defRPr');

  const spcBefNode = findChild(pPr, 'spcBef');
  const spcBefPts = findChild(spcBefNode, 'spcPts')?.attrs.val;
  const spcBefPctRaw = findChild(spcBefNode, 'spcPct')?.attrs.val;
  const spaceBefore =
    spcBefPts !== undefined ? Math.round(((finiteNumber(spcBefPts) / 100) * ptToPx) * 10) / 10 : undefined;
  const spaceBeforePct =
    spcBefPts === undefined && spcBefPctRaw !== undefined ? finiteNumber(spcBefPctRaw) / 100000 : undefined;

  const spcAftNode = findChild(pPr, 'spcAft');
  const spcAftPts = findChild(spcAftNode, 'spcPts')?.attrs.val;
  const spcAftPctRaw = findChild(spcAftNode, 'spcPct')?.attrs.val;
  const spaceAfter =
    spcAftPts !== undefined ? Math.round(((finiteNumber(spcAftPts) / 100) * ptToPx) * 10) / 10 : undefined;
  const spaceAfterPct =
    spcAftPts === undefined && spcAftPctRaw !== undefined ? finiteNumber(spcAftPctRaw) / 100000 : undefined;

  let lineHeight: number | undefined;
  let lineHeightPx: number | undefined;
  const lnSpc = findChild(pPr, 'lnSpc');
  const lnSpcPct = findChild(lnSpc, 'spcPct')?.attrs.val;
  const lnSpcPts = findChild(lnSpc, 'spcPts')?.attrs.val;
  if (lnSpcPct !== undefined) {
    const lh = finiteNumber(lnSpcPct) / 100000;
    if (lh >= 0.7 && lh <= 3.5) lineHeight = Math.round(lh * 100) / 100;
  } else if (lnSpcPts !== undefined) {
    const lhp = (finiteNumber(lnSpcPts) / 100) * ptToPx;
    if (lhp >= 6 && lhp <= 240) lineHeightPx = Math.round(lhp * 10) / 10;
  }

  const marginLeft =
    pPr.attrs.marL !== undefined ? Math.round(finiteNumber(pPr.attrs.marL) * scaleEmuX * 10) / 10 : undefined;
  const indent =
    pPr.attrs.indent !== undefined ? Math.round(finiteNumber(pPr.attrs.indent) * scaleEmuX * 10) / 10 : undefined;

  const buNone = Boolean(findChild(pPr, 'buNone')) || undefined;
  const bullet = !buNone ? findChild(pPr, 'buChar')?.attrs.char : undefined;
  const buAutoNumNode = !buNone ? findChild(pPr, 'buAutoNum') : undefined;
  const buAutoNum = buAutoNumNode ? (buAutoNumNode.attrs.type ?? 'arabicPeriod') : undefined;
  const bulletColor = resolveColorNode(findChild(pPr, 'buClr'), theme);
  const bulletFontNode = findChild(pPr, 'buFont');
  const bulletSizePctRaw = findChild(pPr, 'buSzPct')?.attrs.val;
  const bulletSizePtsRaw = findChild(pPr, 'buSzPts')?.attrs.val;

  return {
    fontSize: defRPr?.attrs.sz ? (finiteNumber(defRPr.attrs.sz) / 100) * ptToPx : undefined,
    bold: parseOptionalBool(defRPr?.attrs.b),
    italic: parseOptionalBool(defRPr?.attrs.i),
    color: resolveColorNode(findChild(defRPr, 'solidFill'), theme),
    latinFont: findChild(defRPr, 'latin')?.attrs.typeface?.trim() || undefined,
    eaFont: findChild(defRPr, 'ea')?.attrs.typeface?.trim() || undefined,
    align: parseAlign(pPr.attrs.algn),
    bullet,
    buNone,
    buAutoNum,
    bulletColor,
    bulletFontFamily: bulletFontNode?.attrs.typeface
      ? composeFontFamily(bulletFontNode.attrs.typeface, undefined, theme)
      : undefined,
    bulletFontSize:
      bulletSizePtsRaw !== undefined
        ? Math.max(5.5, (finiteNumber(bulletSizePtsRaw) / 100) * ptToPx)
        : undefined,
    bulletSizePct:
      bulletSizePctRaw !== undefined
        ? Math.max(0.1, Math.min(4, finiteNumber(bulletSizePctRaw) / 100000))
        : undefined,
    marginLeft,
    indent,
    lineHeight,
    lineHeightPx,
    spaceBefore,
    spaceBeforePct,
    spaceAfter,
    spaceAfterPct,
  };
}

function extractLevelStylesFromContainer(
  container: XmlNode | undefined,
  theme: ThemeContext,
  ptToPx: number,
  scaleEmuX: number,
): Map<number, TextLevelStyle> {
  const map = new Map<number, TextLevelStyle>();
  if (!container) return map;
  const defP = parseParagraphStyleProps(findChild(container, 'defPPr'), theme, ptToPx, scaleEmuX);
  for (let lvl = 1; lvl <= 9; lvl++) {
    const lp = findChild(container, `lvl${lvl}pPr`);
    if (!lp) {
      if (lvl === 1 && Object.values(defP).some((v) => v !== undefined)) {
        map.set(0, { ...defP });
      }
      continue;
    }
    const parsed = parseParagraphStyleProps(lp, theme, ptToPx, scaleEmuX);
    map.set(lvl - 1, mergeTextLevelStyle(defP, parsed));
  }
  return map;
}

function mergeTextLevelStyle(
  base: TextLevelStyle | undefined,
  over: TextLevelStyle | undefined,
): TextLevelStyle {
  if (!base) return over ? { ...over } : {};
  if (!over) return { ...base };
  const overSetsBullet = over.bullet !== undefined || over.buAutoNum !== undefined;
  const buNone = over.buNone ? true : overSetsBullet ? false : base.buNone;
  const bullet = buNone ? undefined : overSetsBullet ? over.bullet : base.bullet;
  const buAutoNum = buNone ? undefined : overSetsBullet ? over.buAutoNum : base.buAutoNum;
  const overSetsLine = over.lineHeight !== undefined || over.lineHeightPx !== undefined;
  const overSetsSpcBef = over.spaceBefore !== undefined || over.spaceBeforePct !== undefined;
  const overSetsSpcAft = over.spaceAfter !== undefined || over.spaceAfterPct !== undefined;
  return {
    fontSize: over.fontSize ?? base.fontSize,
    bold: over.bold !== undefined ? over.bold : base.bold,
    italic: over.italic !== undefined ? over.italic : base.italic,
    color: over.color ?? base.color,
    latinFont: over.latinFont ?? base.latinFont,
    eaFont: over.eaFont ?? base.eaFont,
    align: over.align ?? base.align,
    bullet,
    buNone,
    buAutoNum,
    bulletColor: over.bulletColor ?? base.bulletColor,
    bulletFontFamily: over.bulletFontFamily ?? base.bulletFontFamily,
    bulletFontSize: over.bulletFontSize ?? base.bulletFontSize,
    bulletSizePct: over.bulletSizePct ?? base.bulletSizePct,
    marginLeft: over.marginLeft !== undefined ? over.marginLeft : base.marginLeft,
    indent: over.indent !== undefined ? over.indent : base.indent,
    lineHeight: overSetsLine ? over.lineHeight : base.lineHeight,
    lineHeightPx: overSetsLine ? over.lineHeightPx : base.lineHeightPx,
    spaceBefore: overSetsSpcBef ? over.spaceBefore : base.spaceBefore,
    spaceBeforePct: overSetsSpcBef ? over.spaceBeforePct : base.spaceBeforePct,
    spaceAfter: overSetsSpcAft ? over.spaceAfter : base.spaceAfter,
    spaceAfterPct: overSetsSpcAft ? over.spaceAfterPct : base.spaceAfterPct,
  };
}

function mergeLevelStyleMaps(
  base: Map<number, TextLevelStyle> | undefined,
  over: Map<number, TextLevelStyle> | undefined,
): Map<number, TextLevelStyle> {
  const out = new Map<number, TextLevelStyle>();
  if (base) {
    for (const [k, v] of base.entries()) out.set(k, { ...v });
  }
  if (over) {
    for (const [k, v] of over.entries()) {
      out.set(k, mergeTextLevelStyle(out.get(k), v));
    }
  }
  return out;
}

function mergePlaceholderDefaults(
  base: PlaceholderDefault | undefined,
  over: PlaceholderDefault | undefined,
): PlaceholderDefault {
  if (!base) return over ? { ...over, levels: over.levels ? new Map(over.levels) : undefined } : {};
  if (!over) return { ...base, levels: base.levels ? new Map(base.levels) : undefined };
  return {
    x: over.x !== undefined ? over.x : base.x,
    y: over.y !== undefined ? over.y : base.y,
    w: over.w !== undefined ? over.w : base.w,
    h: over.h !== undefined ? over.h : base.h,
    fontSize: over.fontSize ?? base.fontSize,
    bold: over.bold !== undefined ? over.bold : base.bold,
    italic: over.italic !== undefined ? over.italic : base.italic,
    color: over.color ?? base.color,
    latinFont: over.latinFont ?? base.latinFont,
    eaFont: over.eaFont ?? base.eaFont,
    align: over.align ?? base.align,
    valign: over.valign ?? base.valign,
    paddingTop: over.paddingTop !== undefined ? over.paddingTop : base.paddingTop,
    paddingRight: over.paddingRight !== undefined ? over.paddingRight : base.paddingRight,
    paddingBottom: over.paddingBottom !== undefined ? over.paddingBottom : base.paddingBottom,
    paddingLeft: over.paddingLeft !== undefined ? over.paddingLeft : base.paddingLeft,
    noWrap: over.noWrap !== undefined ? over.noWrap : base.noWrap,
    textOrientation: over.textOrientation ?? base.textOrientation,
    autoFit: over.autoFit ?? base.autoFit,
    fontScale: over.fontScale !== undefined ? over.fontScale : base.fontScale,
    bgColor: over.bgColor ?? base.bgColor,
    bgGradient: over.bgGradient ?? base.bgGradient,
    borderColor: over.borderColor ?? base.borderColor,
    borderWidth: over.borderWidth !== undefined ? over.borderWidth : base.borderWidth,
    levels: mergeLevelStyleMaps(base.levels, over.levels),
  };
}

function extractPlaceholdersFromTree(
  tree: XmlNode | undefined,
  theme: ThemeContext,
  baseTransform: AffineTransform,
  ptToPx: number,
): {
  byType: Map<string, PlaceholderDefault>;
  byIdx: Map<string, PlaceholderDefault>;
  txStyles: {
    title?: Map<number, TextLevelStyle>;
    body?: Map<number, TextLevelStyle>;
    other?: Map<number, TextLevelStyle>;
  };
} {
  const byType = new Map<string, PlaceholderDefault>();
  const byIdx = new Map<string, PlaceholderDefault>();
  const txStyles: {
    title?: Map<number, TextLevelStyle>;
    body?: Map<number, TextLevelStyle>;
    other?: Map<number, TextLevelStyle>;
  } = {};
  if (!tree) return { byType, byIdx, txStyles };

  const cSld = findChild(tree, 'cSld') ?? tree;
  const spTree = findChild(cSld, 'spTree');
  if (spTree) {
    for (const sp of findChildren(spTree, 'sp')) {
      const ph = findFirstDesc(findChild(sp, 'nvSpPr'), 'ph');
      if (!ph) continue;
      const phType = ph.attrs.type ?? '';
      const phIdx = ph.attrs.idx ?? '';

      const spPr = findChild(sp, 'spPr');
      const xfrm = findChild(spPr, 'xfrm');
      const off = findChild(xfrm, 'off');
      const ext = findChild(xfrm, 'ext');

      const txBody = findChild(sp, 'txBody');
      const bodyPr = findChild(txBody, 'bodyPr');
      const lstStyle = findChild(txBody, 'lstStyle');
      const levels = extractLevelStylesFromContainer(lstStyle, theme, ptToPx, baseTransform.scaleX);
      const lvl0 = levels.get(0);
      const normAutofit = findChild(bodyPr, 'normAutofit');
      const spAutoFit = findChild(bodyPr, 'spAutoFit');
      const noAutofit = findChild(bodyPr, 'noAutofit');
      const autoFit: 'none' | 'normal' | 'shape' | undefined = normAutofit
        ? 'normal'
        : spAutoFit
          ? 'shape'
          : noAutofit
            ? 'none'
            : undefined;
      const fontScale =
        normAutofit?.attrs.fontScale && Number(normAutofit.attrs.fontScale) > 0
          ? Number(normAutofit.attrs.fontScale) / 100000
          : undefined;
      const ln = findChild(spPr, 'ln');
      const hasNoLine = Boolean(findChild(ln, 'noFill')) || ln?.attrs.w === '0';
      const borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        const borderWidth = borderColor
          ? Math.max(0.5, Math.round(finiteNumber(ln?.attrs.w, 12700) * baseTransform.scaleX * 10) / 10)
        : undefined;

      const def: PlaceholderDefault = {
        x: off?.attrs.x !== undefined ? baseTransform.originX + finiteNumber(off.attrs.x) * baseTransform.scaleX : undefined,
        y: off?.attrs.y !== undefined ? baseTransform.originY + finiteNumber(off.attrs.y) * baseTransform.scaleY : undefined,
        w: ext?.attrs.cx !== undefined ? finiteNumber(ext.attrs.cx) * baseTransform.scaleX : undefined,
        h: ext?.attrs.cy !== undefined ? finiteNumber(ext.attrs.cy) * baseTransform.scaleY : undefined,
        fontSize: lvl0?.fontSize,
        bold: lvl0?.bold,
        italic: lvl0?.italic,
        color: lvl0?.color,
        latinFont: lvl0?.latinFont,
        eaFont: lvl0?.eaFont,
        align: lvl0?.align,
        valign: parseValign(bodyPr?.attrs.anchor),
        paddingTop:
          bodyPr?.attrs.tIns !== undefined
            ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.tIns) * baseTransform.scaleY * 10) / 10)
            : undefined,
        paddingRight:
          bodyPr?.attrs.rIns !== undefined
            ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.rIns) * baseTransform.scaleX * 10) / 10)
            : undefined,
        paddingBottom:
          bodyPr?.attrs.bIns !== undefined
            ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.bIns) * baseTransform.scaleY * 10) / 10)
            : undefined,
        paddingLeft:
          bodyPr?.attrs.lIns !== undefined
            ? Math.max(0, Math.round(finiteNumber(bodyPr.attrs.lIns) * baseTransform.scaleX * 10) / 10)
            : undefined,
        noWrap: bodyPr?.attrs.wrap !== undefined ? bodyPr.attrs.wrap === 'none' : undefined,
        textOrientation: bodyPr?.attrs.vert ? parseTextOrientation(bodyPr.attrs.vert) : undefined,
        autoFit,
        fontScale,
        bgColor: resolveColorNode(findChild(spPr, 'solidFill'), theme),
        bgGradient:
          parseGradientFill(findChild(spPr, 'gradFill'), theme) ??
          parsePatternFill(findChild(spPr, 'pattFill'), theme),
        borderColor,
        borderWidth,
        levels: levels.size > 0 ? levels : undefined,
      };

      if (phIdx) byIdx.set(phIdx, mergePlaceholderDefaults(byIdx.get(phIdx), def));
      if (phType && !byType.has(phType)) byType.set(phType, def);
    }
  }

  const txStylesNode = findChild(tree, 'txStyles');
  if (txStylesNode) {
    const t = extractLevelStylesFromContainer(findChild(txStylesNode, 'titleStyle'), theme, ptToPx, baseTransform.scaleX);
    const b = extractLevelStylesFromContainer(findChild(txStylesNode, 'bodyStyle'), theme, ptToPx, baseTransform.scaleX);
    const o = extractLevelStylesFromContainer(findChild(txStylesNode, 'otherStyle'), theme, ptToPx, baseTransform.scaleX);
    if (t.size > 0) txStyles.title = t;
    if (b.size > 0) txStyles.body = b;
    if (o.size > 0) txStyles.other = o;
  }

  return { byType, byIdx, txStyles };
}

function levelsToPlaceholder(levels: Map<number, TextLevelStyle> | undefined): PlaceholderDefault | undefined {
  if (!levels || levels.size === 0) return undefined;
  const lvl0 = levels.get(0);
  return {
    fontSize: lvl0?.fontSize,
    bold: lvl0?.bold,
    italic: lvl0?.italic,
    color: lvl0?.color,
    latinFont: lvl0?.latinFont,
    eaFont: lvl0?.eaFont,
    align: lvl0?.align,
    levels: new Map(levels),
  };
}

/**
 * Resolves a slide placeholder strictly per ECMA-376 §19.3.1.36 inheritance chain:
 * presDefault -> master txStyles -> master(type) -> master(idx) -> layout(type) -> layout(idx)
 * Never short-circuits on an empty layout idx placeholder!
 */
function resolvePlaceholderFromBundle(
  bundle: PlaceholderBundle,
  rawType: string,
  rawIdx: string,
): PlaceholderDefault {
  // Per ECMA-376, omitted <p:ph type="..."> defaults to "obj" (or "title" when idx="0")
  const effectiveType = rawType || (rawIdx === '0' ? 'title' : 'obj');
  const isTitle = effectiveType === 'title' || effectiveType === 'ctrTitle';
  const isBody = ['body', 'subTitle', 'obj', 'tbl', 'chart', 'pic', 'clipArt', 'media', 'dgm'].includes(effectiveType);
  const txBucket = isTitle
    ? bundle.masterTxStyles.title
    : isBody
      ? bundle.masterTxStyles.body
      : bundle.masterTxStyles.other;

  const masterTypeLayer =
    bundle.masterByType.get(effectiveType) ??
    (effectiveType === 'obj' ? bundle.masterByType.get('body') : undefined);
  const masterIdxLayer = rawIdx ? bundle.masterByIdx.get(rawIdx) : undefined;
  const layoutTypeLayer = bundle.layoutByType.get(effectiveType);
  const layoutIdxLayer = rawIdx ? bundle.layoutByIdx.get(rawIdx) : undefined;
  const layers: Array<PlaceholderDefault | undefined> = [
    levelsToPlaceholder(bundle.presDefaultLevels),
    levelsToPlaceholder(txBucket),
    masterTypeLayer,
    masterIdxLayer,
    layoutTypeLayer,
    layoutIdxLayer,
  ];
  let acc: PlaceholderDefault = {};
  for (const layer of layers) {
    if (layer) acc = mergePlaceholderDefaults(acc, layer);
  }
  return acc;
}

function parseTableStylesXml(
  tree: XmlNode | undefined,
  theme: ThemeContext,
  scaleX: number,
  scaleY: number,
): Map<string, ParsedTableStyle> {
  const map = new Map<string, ParsedTableStyle>();
  if (!tree) return map;
  const parsePart = (node: XmlNode | undefined): TableStylePart | undefined => {
    if (!node) return undefined;
    const tcStyle = findChild(node, 'tcStyle');
    const tcTxStyle = findChild(node, 'tcTxStyle');
    const fill = findChild(tcStyle, 'fill');
    const fillRef = findChild(tcStyle, 'fillRef');
    const bgColor =
      resolveColorNode(findChild(fill, 'solidFill'), theme) ??
      (fillRef && fillRef.attrs.idx !== '0' ? resolveColorNode(fillRef, theme) : undefined);
    const tcBdr = findChild(tcStyle, 'tcBdr');
    const readSide = (name: string, sc: number): SlideTableBorderSide | undefined => {
      const side = findChild(tcBdr, name);
      if (!side) return undefined;
      const ln = findChild(side, 'ln');
      if (ln) return parseTableBorderSide(ln, theme, sc);
      const lnRef = findChild(side, 'lnRef');
      if (lnRef) {
        if (lnRef.attrs.idx === '0') return { none: true };
        const color = resolveColorNode(lnRef, theme);
        if (color) {
          return {
            color,
            width: Math.max(0.75, Math.round(12700 * sc * 10) / 10),
          };
        }
      }
      return undefined;
    };
    const textColor = resolveColorNode(tcTxStyle, theme);
    const bold = parseOptionalBool(tcTxStyle?.attrs.b);
    return {
      bgColor,
      textColor,
      bold,
      borderTop: readSide('top', scaleY),
      borderRight: readSide('right', scaleX),
      borderBottom: readSide('bottom', scaleY),
      borderLeft: readSide('left', scaleX),
      insideH: readSide('insideH', scaleY),
      insideV: readSide('insideV', scaleX),
    };
  };
  for (const st of findAllDesc(tree, 'tblStyle')) {
    const id = st.attrs.styleId;
    if (!id) continue;
    map.set(id, {
      id,
      wholeTbl: parsePart(findChild(st, 'wholeTbl')),
      firstRow: parsePart(findChild(st, 'firstRow')),
      lastRow: parsePart(findChild(st, 'lastRow')),
      firstCol: parsePart(findChild(st, 'firstCol')),
      lastCol: parsePart(findChild(st, 'lastCol')),
      band1H: parsePart(findChild(st, 'band1H')),
      band2H: parsePart(findChild(st, 'band2H')),
      band1V: parsePart(findChild(st, 'band1V')),
      band2V: parsePart(findChild(st, 'band2V')),
    });
  }
  return map;
}

// ============================================================================
// Main High-Fidelity PPTX -> Y.Doc Importer
// ============================================================================
export async function populateSlideYDocFromPptxHighFidelity(params: {
  ydoc: Y.Doc;
  buffer: Buffer;
  storeMediaAsset?: StoreMediaAssetFn;
}): Promise<string> {
  const { ydoc, buffer, storeMediaAsset } = params;
  const sourceSha256 = crypto.createHash('sha256').update(buffer).digest('hex');

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw Object.assign(
      new Error('无法解析 .pptx 演示文稿，请确认文件未损坏、未设置打开密码或未被本地安全软件加密'),
      { statusCode: 400 },
    );
  }

  // Case-insensitive ZIP index so WPS / Keynote / LibreOffice archives with mixed-case paths never drop assets
  const zipIndex = new Map<string, JSZip.JSZipObject>();
  for (const [k, obj] of Object.entries(zip.files)) {
    zipIndex.set(k.replace(/\\/g, '/').toLowerCase(), obj);
  }
  const getZipEntry = (p: string) => getZipFileCaseInsensitive(zip, zipIndex, p);

  // 1. Read presentation.xml for exact slide aspect ratio & slide order
  let slideCx = 12_192_000; // Default 16:9 widescreen (13.333 in)
  let slideCy = 6_858_000;  // 7.5 in
  const slidePaths: string[] = [];

  let presDefaultTextStyleNode: XmlNode | undefined;
  let presTree: XmlNode | undefined;
  let presRels: Map<string, RelEntry> | undefined;
  const presEntry = getZipEntry('ppt/presentation.xml');
  if (presEntry) {
    presTree = parseXmlTree(await presEntry.async('string'));
    presDefaultTextStyleNode = findFirstDesc(presTree, 'defaultTextStyle');
    const sldSz = findFirstDesc(presTree, 'sldSz');
    if (sldSz?.attrs.cx && sldSz?.attrs.cy) {
      const cx = Number(sldSz.attrs.cx);
      const cy = Number(sldSz.attrs.cy);
      if (cx > 0 && cy > 0) {
        slideCx = cx;
        slideCy = cy;
      }
    }
    presRels = await readRelsMap(zip, 'ppt/presentation.xml', zipIndex);
    const sldIdLst = findFirstDesc(presTree, 'sldIdLst');
    for (const sldId of findChildren(sldIdLst, 'sldId')) {
      const rid = sldId.attrs['r:id'] ?? sldId.attrs.id;
      const target = rid ? presRels.get(rid)?.target : undefined;
      if (target && getZipEntry(target)) {
        slidePaths.push(target);
      }
    }
  }

  if (slidePaths.length === 0) {
    const discovered = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => Number(a.match(/(\d+)\.xml$/i)?.[1] ?? 0) - Number(b.match(/(\d+)\.xml$/i)?.[1] ?? 0));
    slidePaths.push(...discovered);
  }

  if (slidePaths.length === 0) {
    throw Object.assign(new Error('未在 .pptx 中发现幻灯片页面'), { statusCode: 400 });
  }

  // Keep one uniform EMU -> logical-pixel scale for every slide.  The previous
  // min/max height clamp silently changed scaleY for portrait and ultra-wide
  // decks, which made text, borders and groups drift away from PowerPoint.
  // Fit unusually tall decks into the same 960px editing envelope while
  // preserving their exact aspect ratio.
  const MAX_STAGE_DIM = 960;
  const stageScale = Math.min(MAX_STAGE_DIM / slideCx, MAX_STAGE_DIM / slideCy);
  const STAGE_W = Math.max(1, Math.round(slideCx * stageScale));
  const STAGE_H = Math.max(1, Math.round(slideCy * stageScale));
  const baseTransform: AffineTransform = {
    originX: 0,
    originY: 0,
    scaleX: STAGE_W / slideCx,
    scaleY: STAGE_H / slideCy,
  };
  // Exact typographic point -> logical canvas px conversion (1 pt = 12700 EMU)
  const ptToPx = 12700 * baseTransform.scaleY;

  // Caches to avoid re-parsing shared themes/masters/layouts/media across slides
  const xmlCache = new Map<string, XmlNode>();
  const relsCache = new Map<string, Map<string, RelEntry>>();
  const themeCache = new Map<string, ThemeContext>();
  const tableStylesCache = new Map<string, Map<string, ParsedTableStyle>>();
  const placeholderTreeCache = new Map<string, ReturnType<typeof extractPlaceholdersFromTree>>();
  const mediaAssetCache = new Map<string, StoredMediaAsset | null>();
  const slidePathToIndex = new Map<string, number>();
  slidePaths.forEach((sp, i) => slidePathToIndex.set(sp, i));
  const tableStylesEntry = getZipEntry('ppt/tableStyles.xml');
  const tableStylesTree = tableStylesEntry ? parseXmlTree(await tableStylesEntry.async('string')) : undefined;

  const loadXmlCached = async (p: string): Promise<XmlNode | undefined> => {
    const key = p.replace(/\\/g, '/').toLowerCase();
    if (xmlCache.has(key)) return xmlCache.get(key);
    const f = getZipEntry(p);
    if (!f) return undefined;
    const parsed = parseXmlTree(await f.async('string'));
    xmlCache.set(key, parsed);
    return parsed;
  };

  const loadRelsCached = async (p: string) => {
    const key = p.replace(/\\/g, '/').toLowerCase();
    if (relsCache.has(key)) return relsCache.get(key)!;
    const m = await readRelsMap(zip, p, zipIndex);
    relsCache.set(key, m);
    return m;
  };

  const loadThemeCached = async (themePath: string, clrMapNode?: XmlNode): Promise<ThemeContext> => {
    const key = themePath.replace(/\\/g, '/').toLowerCase();
    let base = themeCache.get(key);
    if (!base) {
      base = await parseThemeFromZip(zip, themePath, zipIndex);
      themeCache.set(key, base);
    }
    if (!clrMapNode) return base;
    const clrMap = { ...base.clrMap };
    for (const [k, v] of Object.entries(clrMapNode.attrs)) {
      if (v) clrMap[k] = v;
    }
    return { ...base, clrMap };
  };

  const resolveMediaAsset = async (
    partPath: string,
    rId: string | undefined,
  ): Promise<StoredMediaAsset | null> => {
    if (!rId || !storeMediaAsset) return null;
    const rels = await loadRelsCached(partPath);
    const rel = rels.get(rId);
    if (!rel?.target) return null;
    const cacheKey = rel.target.toLowerCase();
    if (mediaAssetCache.has(cacheKey)) return mediaAssetCache.get(cacheKey)!;

    const entry = getZipEntry(rel.target);
    if (!entry) {
      mediaAssetCache.set(cacheKey, null);
      return null;
    }
    try {
      const buf = await entry.async('nodebuffer');
      const mimeType = detectImageMimeFromBytes(buf, rel.target);
      // Skip non-browser EMF/WMF metafiles cleanly
      if (mimeType === 'application/octet-stream') {
        mediaAssetCache.set(cacheKey, null);
        return null;
      }
      const stored = await storeMediaAsset({ buffer: buf, mimeType });
      mediaAssetCache.set(cacheKey, stored);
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
      return stored;
    } catch {
      mediaAssetCache.set(cacheKey, null);
      return null;
    }
  };

  /**
   * Resolves an OOXML <a:blip>, preferring modern Office <asvg:svgBlip> lossless SVG
   * when present and falling back to any browser-renderable image inside <a:extLst>
   * if the primary blip points to an EMF/WMF metafile.
   */
  const resolveBlipMediaAsset = async (
    partPath: string,
    blip: XmlNode | undefined,
  ): Promise<StoredMediaAsset | null> => {
    if (!blip) return null;
    // 1. Prefer crisp lossless <asvg:svgBlip r:embed="..."/> inside <a:extLst>
    const svgBlip = findFirstDesc(blip, 'svgBlip');
    const svgRid = svgBlip?.attrs['r:embed'] ?? svgBlip?.attrs.embed;
    if (svgRid) {
      const svgAsset = await resolveMediaAsset(partPath, svgRid);
      if (svgAsset) return svgAsset;
    }
    // 2. Primary <a:blip r:embed="..."/>
    const primaryRid = blip.attrs['r:embed'] ?? blip.attrs.embed;
    if (primaryRid) {
      const primaryAsset = await resolveMediaAsset(partPath, primaryRid);
      if (primaryAsset) return primaryAsset;
    }
    // 3. Scan <a:extLst> for alternate renderable image relationships (e.g. PNG fallback for EMF/WMF)
    const extLst = findChild(blip, 'extLst');
    if (extLst) {
      const stack = [...extLst.children];
      while (stack.length > 0) {
        const node = stack.shift()!;
        const candidateRid = node.attrs['r:embed'] ?? node.attrs.embed;
        if (candidateRid && candidateRid !== primaryRid && candidateRid !== svgRid) {
          const fallbackAsset = await resolveMediaAsset(partPath, candidateRid);
          if (fallbackAsset) return fallbackAsset;
        }
        for (const c of node.children) stack.push(c);
      }
    }
    return null;
  };

  // Extract browser-usable embedded fonts (<p:embeddedFontLst> -> ppt/fonts/*.fntdata)
  const embeddedFonts: SlideEmbeddedFont[] = [];
  if (presTree && presRels && storeMediaAsset) {
    const embeddedFontLst = findFirstDesc(presTree, 'embeddedFontLst');
    const variantTags: Array<{ tag: string; weight: 'normal' | 'bold'; style: 'normal' | 'italic' }> = [
      { tag: 'regular', weight: 'normal', style: 'normal' },
      { tag: 'bold', weight: 'bold', style: 'normal' },
      { tag: 'italic', weight: 'normal', style: 'italic' },
      { tag: 'boldItalic', weight: 'bold', style: 'italic' },
    ];
    for (const emb of findChildren(embeddedFontLst, 'embeddedFont')) {
      if (embeddedFonts.length >= 12) break;
      const fontEl = findChild(emb, 'font');
      const family = fontEl?.attrs.typeface?.trim();
      if (!family) continue;
      for (const variant of variantTags) {
        if (embeddedFonts.length >= 12) break;
        const vNode = findChild(emb, variant.tag);
        const rid = vNode?.attrs['r:id'] ?? vNode?.attrs.id;
        if (!rid) continue;
        const target = presRels.get(rid)?.target;
        if (!target) continue;
        const entry = getZipEntry(target);
        if (!entry) continue;
        try {
          const raw = await entry.async('nodebuffer');
          if (raw.byteLength === 0 || raw.byteLength > 8 * 1024 * 1024) continue;
          const guidHint = vNode?.attrs.fontKey ?? target;
          const decoded = extractRawFontFromFntData(raw, guidHint);
          if (!decoded) continue;
          const stored = await storeMediaAsset({
            buffer: decoded.buffer,
            mimeType: decoded.mimeType,
          });
          embeddedFonts.push({
            family,
            weight: variant.weight,
            style: variant.style,
            url: stored.url ?? `/api/assets/${stored.id}`,
            assetId: stored.id,
            format: decoded.format,
          });
        } catch {
          // Skip unreadable or unsupported proprietary embedded fonts safely
        }
      }
    }
  }

  const extractBackground = async (
    tree: XmlNode | undefined,
    partPath: string,
    theme: ThemeContext,
  ): Promise<{ color?: string; gradient?: string; imageUrl?: string }> => {
    if (!tree) return {};
    const cSld = findChild(tree, 'cSld') ?? tree;
    const bg = findChild(cSld, 'bg');
    if (!bg) return {};
    const bgPr = findChild(bg, 'bgPr');
    if (bgPr) {
      const solid = resolveColorNode(findChild(bgPr, 'solidFill'), theme);
      if (solid) return { color: solid };
      const grad = parseGradientFill(findChild(bgPr, 'gradFill'), theme);
      if (grad) return { gradient: grad };
      const blipFill = findChild(bgPr, 'blipFill');
      const asset = await resolveBlipMediaAsset(partPath, findChild(blipFill, 'blip'));
      if (asset) return { imageUrl: asset.url ?? `/api/assets/${asset.id}` };
    }
    const bgRef = findChild(bg, 'bgRef');
    if (bgRef) {
      const refCol = resolveColorNode(bgRef, theme);
      const refIdx = Number(bgRef.attrs.idx ?? 0);
      // ECMA-376: bgRef idx >= 1001 references fmtScheme/bgFillStyleLst[idx - 1001] with phClr = refCol
      if (refIdx >= 1001 && theme.bgFillStyleLst && theme.bgFillStyleLst[refIdx - 1001]) {
        const styleFill = theme.bgFillStyleLst[refIdx - 1001];
        if (styleFill.local === 'solidFill') {
          const c = resolveColorNode(styleFill, theme, refCol);
          if (c) return { color: c };
        } else if (styleFill.local === 'gradFill') {
          const g = parseGradientFill(styleFill, theme, refCol);
          if (g) return { gradient: g, color: refCol };
        }
      }
      if (refCol) return { color: refCol };
    }
    return {};
  };

  const resolveBlipMediaAssetWithFallback = async (
    partPath: string,
    blip: XmlNode | undefined,
    fallbackPartPath?: string,
  ): Promise<StoredMediaAsset | null> => {
    const primary = await resolveBlipMediaAsset(partPath, blip);
    if (primary) return primary;
    if (fallbackPartPath && fallbackPartPath !== partPath) {
      return resolveBlipMediaAsset(fallbackPartPath, blip);
    }
    return null;
  };

  // Recursive parser for spTree / grpSp in exact document Z-order
  const parseContainerNodes = async (opts: {
    container: XmlNode;
    partPath: string;
    fallbackPartPath?: string;
    theme: ThemeContext;
    transform: AffineTransform;
    slideIndex: number;
    darkSlideBg: boolean;
    placeholders: PlaceholderBundle;
    tableStyles: Map<string, ParsedTableStyle>;
    groupFill?: { bgColor?: string; bgGradient?: string };
    isMasterOrLayout: boolean;
    usedDiagramDrawings?: Set<string>;
    out: SlideElementData[];
  }): Promise<void> => {
    const {
      container,
      partPath,
      fallbackPartPath,
      theme,
      transform,
      slideIndex,
      darkSlideBg,
      placeholders,
      tableStyles,
      groupFill,
      isMasterOrLayout,
      usedDiagramDrawings,
      out,
    } = opts;

    const partRels = await loadRelsCached(partPath);

    for (const child of container.children) {
      // 0. <mc:AlternateContent>: try Choice first; if Choice produces zero renderable
      //    elements (e.g. EMF/WMF-only media or 3D model), automatically fall back to Fallback.
      if (child.local === 'AlternateContent') {
        const choice = findChild(child, 'Choice');
        const fallback = findChild(child, 'Fallback');
        const beforeCount = out.length;
        if (choice) {
          await parseContainerNodes({ ...opts, container: choice });
        }
        if (out.length === beforeCount && fallback) {
          await parseContainerNodes({ ...opts, container: fallback });
        }
        continue;
      }

      // 1. Nested Group Shape (<p:grpSp>) with accurate affine coordinate remapping
      if (child.local === 'grpSp') {
        if (isHiddenShapeNode(findChild(child, 'nvGrpSpPr'))) continue;
        const grpSpPr = findChild(child, 'grpSpPr');
        const xfrm = findChild(grpSpPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        const chOff = findChild(xfrm, 'chOff');
        const chExt = findChild(xfrm, 'chExt');

        let nextTransform = transform;
        if (off && ext && chOff && chExt) {
          const gw = finiteNumber(ext.attrs.cx);
          const gh = finiteNumber(ext.attrs.cy);
          const cw = finiteNumber(chExt.attrs.cx);
          const ch = finiteNumber(chExt.attrs.cy);
          if (gw > 0 && gh > 0 && cw > 0 && ch > 0) {
            const gx = finiteNumber(off.attrs.x);
            const gy = finiteNumber(off.attrs.y);
            const cx0 = finiteNumber(chOff.attrs.x);
            const cy0 = finiteNumber(chOff.attrs.y);
            const ratioX = gw / cw;
            const ratioY = gh / ch;
            const newScaleX = transform.scaleX * ratioX;
            const newScaleY = transform.scaleY * ratioY;
            const grpRotDeg = xfrm?.attrs.rot ? Number(xfrm.attrs.rot) / 60000 : 0;
            const grpFlipH = xfrm?.attrs.flipH === '1';
            const grpFlipV = xfrm?.attrs.flipV === '1';

            let nextMapBox = transform.mapBox;
            if ((Number.isFinite(grpRotDeg) && Math.abs(grpRotDeg) > 1e-3) || grpFlipH || grpFlipV) {
              const gcx = transform.originX + (gx + gw / 2) * transform.scaleX;
              const gcy = transform.originY + (gy + gh / 2) * transform.scaleY;
              const rad = (grpRotDeg * Math.PI) / 180;
              const cosA = Math.cos(rad);
              const sinA = Math.sin(rad);
              const parentMap = transform.mapBox;
              const flipParity = grpFlipH !== grpFlipV ? -1 : 1;
              nextMapBox = (box: MappedBox): MappedBox => {
                let mcx = box.x + box.w / 2;
                let mcy = box.y + box.h / 2;
                if (grpFlipH) mcx = 2 * gcx - mcx;
                if (grpFlipV) mcy = 2 * gcy - mcy;
                if (Math.abs(grpRotDeg) > 1e-3) {
                  const dx = mcx - gcx;
                  const dy = mcy - gcy;
                  mcx = gcx + dx * cosA - dy * sinA;
                  mcy = gcy + dx * sinA + dy * cosA;
                }
                const combinedRot = (((box.rotation ?? 0) * flipParity + grpRotDeg) % 360 + 360) % 360;
                const mapped: MappedBox = {
                  x: Math.round((mcx - box.w / 2) * 10) / 10,
                  y: Math.round((mcy - box.h / 2) * 10) / 10,
                  w: box.w,
                  h: box.h,
                  rotation: combinedRot > 1e-3 && combinedRot < 359.999 ? Math.round(combinedRot * 10) / 10 : undefined,
                  flipH: (Boolean(box.flipH) !== grpFlipH) || undefined,
                  flipV: (Boolean(box.flipV) !== grpFlipV) || undefined,
                };
                return parentMap ? parentMap(mapped) : mapped;
              };
            }

            nextTransform = {
              originX: transform.originX + gx * transform.scaleX - cx0 * newScaleX,
              originY: transform.originY + gy * transform.scaleY - cy0 * newScaleY,
              scaleX: newScaleX,
              scaleY: newScaleY,
              mapBox: nextMapBox,
            };
          }
        }
        const grpSolid = resolveColorNode(findChild(grpSpPr, 'solidFill'), theme);
        const grpGrad =
          parseGradientFill(findChild(grpSpPr, 'gradFill'), theme) ??
          parsePatternFill(findChild(grpSpPr, 'pattFill'), theme);
        const nextGroupFill =
          grpSolid || grpGrad ? { bgColor: grpSolid, bgGradient: grpGrad } : groupFill;
        await parseContainerNodes({
          ...opts,
          container: child,
          transform: nextTransform,
          groupFill: nextGroupFill,
        });
        continue;
      }

      // 2. Embedded Picture (<p:pic>) with OOXML srcRect crop + placeholder geometry + click hyperlinks
      if (child.local === 'pic') {
        const nvPicPr = findChild(child, 'nvPicPr');
        if (isHiddenShapeNode(nvPicPr)) continue;
        const picPh = findFirstDesc(nvPicPr, 'ph');
        if (isMasterOrLayout && picPh) continue;
        const picPhDefault = picPh
          ? resolvePlaceholderFromBundle(placeholders, picPh.attrs.type ?? 'pic', picPh.attrs.idx ?? '')
          : undefined;

        const spPr = findChild(child, 'spPr');
        const xfrm = findChild(spPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');

        const rawPicX =
          off?.attrs.x !== undefined ? transform.originX + finiteNumber(off.attrs.x) * transform.scaleX : picPhDefault?.x;
        const rawPicY =
          off?.attrs.y !== undefined ? transform.originY + finiteNumber(off.attrs.y) * transform.scaleY : picPhDefault?.y;
        const rawPicW = ext?.attrs.cx !== undefined ? finiteNumber(ext.attrs.cx) * transform.scaleX : picPhDefault?.w;
        const rawPicH = ext?.attrs.cy !== undefined ? finiteNumber(ext.attrs.cy) * transform.scaleY : picPhDefault?.h;
        if (rawPicX === undefined || rawPicY === undefined || rawPicW === undefined || rawPicH === undefined) continue;

        const blipFill = findChild(child, 'blipFill');
        const blip = findChild(blipFill, 'blip');
        const asset = await resolveBlipMediaAssetWithFallback(partPath, blip, fallbackPartPath);
        if (!asset) continue;

        const picCNvPr = findChild(nvPicPr, 'cNvPr');
        const picLink = resolveHyperlink(findChild(picCNvPr, 'hlinkClick'), partRels, slidePathToIndex);

        const rawPicBox: MappedBox = {
          x: Math.round(rawPicX * 10) / 10,
          y: Math.round(rawPicY * 10) / 10,
          w: Math.max(4, Math.round(rawPicW * 10) / 10),
          h: Math.max(4, Math.round(rawPicH * 10) / 10),
          rotation: xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined,
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
        };
        const picBox = transform.mapBox ? transform.mapBox(rawPicBox) : rawPicBox;
        const { x, y, w, h, rotation, flipH, flipV } = picBox;
        const prstGeom = findChild(spPr, 'prstGeom');
        const prst = prstGeom?.attrs.prst;
        const adjustValues = extractAdjustValues(prstGeom);
        const shapeKind = mapPresetGeometry(prst);
        const ln = findChild(spPr, 'ln');
        const hasNoLine = Boolean(findChild(ln, 'noFill'));
        const borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        // Absolute EMU styling props ALWAYS use baseTransform.scaleX (never group chExt ratio!)
        const borderWidth = borderColor
          ? Math.max(0.5, Math.round(finiteNumber(ln?.attrs.w, 12700) * baseTransform.scaleX * 10) / 10)
          : undefined;
        const imageCrop = parseImageCrop(blipFill);
        const picBgColor = resolveColorNode(findChild(spPr, 'solidFill'), theme);
        const picOpacity = parseBlipOpacity(blip);

        out.push({
          id: `el_img_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
          type: 'image',
          bgColor: picBgColor,
          x,
          y,
          w,
          h,
          content: '',
          shapeKind,
          presetGeom: prst && isKnownPresetGeometry(prst) ? prst : undefined,
          adjustValues,
          borderRadius: shapeKind === 'roundRect' ? Math.round(Math.min(w, h) * 0.12) : undefined,
          borderColor,
          borderWidth,
          shadow: parseOuterShadow(findChild(spPr, 'effectLst'), theme, baseTransform.scaleX),
          opacity: picOpacity,
          rotation,
          flipH,
          flipV,
          imageAssetId: asset.id,
          imageUrl: asset.url ?? `/api/assets/${asset.id}`,
          imageFit: 'fill',
          imageCrop,
          href: picLink.href,
          slideJumpIndex: picLink.slideJumpIndex,
          fromMaster: isMasterOrLayout || undefined,
        });
        continue;
      }

      // 3. Connectors & Arrows (<p:cxnSp>)
      if (child.local === 'cxnSp') {
        if (isHiddenShapeNode(findChild(child, 'nvCxnSpPr'))) continue;
        const spPr = findChild(child, 'spPr');
        const styleNode = findChild(child, 'style');
        const xfrm = findChild(spPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        if (!off || !ext) continue;

        const ln = findChild(spPr, 'ln');
        const hasNoLine = Boolean(findChild(ln, 'noFill'));
        const lnRef = findChild(styleNode, 'lnRef');
        const lnRefIdx = lnRef ? Number(lnRef.attrs.idx ?? 0) : 0;
        const themeLnStyle = lnRefIdx >= 1 ? theme.lnStyleLst?.[lnRefIdx - 1] : undefined;
        let borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        if (!borderColor && !hasNoLine && lnRef && lnRefIdx > 0) {
          const refCol = resolveColorNode(lnRef, theme);
          borderColor = themeLnStyle
            ? (resolveColorNode(findChild(themeLnStyle, 'solidFill'), theme, refCol) ?? refCol)
            : refCol;
        }
        if (!borderColor) borderColor = '#94A3B8';

        const rawCxnBox: MappedBox = {
          x: Math.round((transform.originX + finiteNumber(off.attrs.x) * transform.scaleX) * 10) / 10,
          y: Math.round((transform.originY + finiteNumber(off.attrs.y) * transform.scaleY) * 10) / 10,
          w: Math.round(finiteNumber(ext.attrs.cx) * transform.scaleX * 10) / 10,
          h: Math.round(finiteNumber(ext.attrs.cy) * transform.scaleY * 10) / 10,
          rotation: xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined,
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
        };
        const cxnBox = transform.mapBox ? transform.mapBox(rawCxnBox) : rawCxnBox;
        const { x, y, w, h, rotation, flipH, flipV } = cxnBox;
        const rawLnW = ln?.attrs.w ?? themeLnStyle?.attrs.w;
        const borderWidth = Math.max(0.5, Math.round(finiteNumber(rawLnW, 12700) * baseTransform.scaleX * 10) / 10);
        const borderDash = parseBorderDash(
          findChild(ln, 'prstDash')?.attrs.val ?? findChild(themeLnStyle, 'prstDash')?.attrs.val,
        );
        const headType = findChild(ln, 'headEnd')?.attrs.type;
        const tailType = findChild(ln, 'tailEnd')?.attrs.type;
        const lineStartArrow = Boolean(headType && headType !== 'none');
        const lineEndArrow = Boolean(tailType && tailType !== 'none');
        const cxnPrstGeom = findChild(spPr, 'prstGeom');
        const cxnPrst = cxnPrstGeom?.attrs.prst;
        const cxnAdjustValues = extractAdjustValues(cxnPrstGeom);

        out.push({
          id: `el_ln_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
          type: 'line',
          shapeKind: 'line',
          presetGeom: cxnPrst && isKnownPresetGeometry(cxnPrst) ? cxnPrst : undefined,
          adjustValues: cxnAdjustValues,
          x,
          y,
          w,
          h,
          content: '',
          borderColor,
          borderWidth,
          borderDash,
          lineStartArrow: lineStartArrow || undefined,
          lineEndArrow: lineEndArrow || undefined,
          rotation,
          flipH,
          flipV,
          fromMaster: isMasterOrLayout || undefined,
        });
        continue;
      }

      // 4. Graphic Frames: Native PowerPoint Charts (<c:chart>), SmartArt (<dgm:relIds>) & Tables (<a:tbl>)
      if (child.local === 'graphicFrame') {
        const nvGfPr = findChild(child, 'nvGraphicFramePr');
        if (isHiddenShapeNode(nvGfPr)) continue;
        const gfPh = findFirstDesc(nvGfPr, 'ph');
        if (isMasterOrLayout && gfPh) continue;
        const gfPhDefault = gfPh
          ? resolvePlaceholderFromBundle(placeholders, gfPh.attrs.type ?? 'obj', gfPh.attrs.idx ?? '')
          : undefined;

        const xfrm = findChild(child, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        const rawFrameBox: MappedBox = {
          x:
            off?.attrs.x !== undefined
              ? Math.round((transform.originX + finiteNumber(off.attrs.x) * transform.scaleX) * 10) / 10
              : (gfPhDefault?.x !== undefined ? Math.round(gfPhDefault.x * 10) / 10 : 48),
          y:
            off?.attrs.y !== undefined
              ? Math.round((transform.originY + finiteNumber(off.attrs.y) * transform.scaleY) * 10) / 10
              : (gfPhDefault?.y !== undefined ? Math.round(gfPhDefault.y * 10) / 10 : 110),
          w:
            ext?.attrs.cx !== undefined
              ? Math.max(1, Math.round(finiteNumber(ext.attrs.cx) * transform.scaleX * 10) / 10)
              : (gfPhDefault?.w !== undefined ? Math.max(1, Math.round(gfPhDefault.w * 10) / 10) : 864),
          h:
            ext?.attrs.cy !== undefined
              ? Math.max(1, Math.round(finiteNumber(ext.attrs.cy) * transform.scaleY * 10) / 10)
              : (gfPhDefault?.h !== undefined ? Math.max(1, Math.round(gfPhDefault.h * 10) / 10) : 260),
          rotation: xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined,
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
        };
        const frameBox = transform.mapBox ? transform.mapBox(rawFrameBox) : rawFrameBox;
        const { x, y, w, h } = frameBox;

        // 4A. DrawingML Chart (<c:chart r:id="..."/>)
        const chartRef = findFirstDesc(child, 'chart');
        if (chartRef) {
          const chartRid = chartRef.attrs['r:id'] ?? chartRef.attrs.id;
          const chartTarget = chartRid ? partRels.get(chartRid)?.target : undefined;
          const chartTree = chartTarget ? await loadXmlCached(chartTarget) : undefined;
          const chartData = chartTree ? parseChartXml(chartTree, theme, ptToPx) : undefined;
          if (chartData) {
            out.push({
              id: `el_cht_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
              type: 'chart',
              x,
              y,
              w,
              h,
              content: chartData.title || chartData.series.map((s) => s.name).join(' / '),
              chart: chartData,
              bgColor: chartData.bgColor,
              borderColor: chartData.borderColor,
              fromMaster: isMasterOrLayout || undefined,
            });
          }
          continue;
        }

        // 4A-bis. SmartArt Diagram (<dgm:relIds>) -> render PowerPoint cached fallback drawing*.xml
        const dgmRelIds = findFirstDesc(child, 'relIds');
        if (dgmRelIds) {
          const dmRid = dgmRelIds.attrs['r:dm'] ?? dgmRelIds.attrs.dm;
          const dataTarget = dmRid ? partRels.get(dmRid)?.target : undefined;
          const dataTree = dataTarget ? await loadXmlCached(dataTarget) : undefined;

          // Resolve cached <dsp:drawing> part via <dsp:dataModelExt relId="..."/> in slide rels,
          // data rels, or sibling ppt/diagrams/drawingN.xml convention.
          let drawingTarget: string | undefined;
          const extRelId = findFirstDesc(dataTree, 'dataModelExt')?.attrs.relId;
          if (extRelId) {
            drawingTarget = partRels.get(extRelId)?.target;
            if (!drawingTarget && dataTarget) {
              const dataRels = await loadRelsCached(dataTarget);
              drawingTarget = dataRels.get(extRelId)?.target;
            }
          }
          if (!drawingTarget && dataTarget) {
            const numMatch = dataTarget.match(/data(\d+)\.xml$/i);
            if (numMatch) {
              const sibling = `ppt/diagrams/drawing${numMatch[1]}.xml`;
              if (getZipEntry(sibling)) drawingTarget = sibling;
            }
          }
          if (!drawingTarget) {
            for (const rel of partRels.values()) {
              const normTarget = rel.target.replace(/\\/g, '/').toLowerCase();
              if (
                rel.type.toLowerCase().includes('diagramdrawing') &&
                getZipEntry(rel.target) &&
                !usedDiagramDrawings?.has(normTarget)
              ) {
                drawingTarget = rel.target;
                break;
              }
            }
          }
          if (drawingTarget) {
            usedDiagramDrawings?.add(drawingTarget.replace(/\\/g, '/').toLowerCase());
          }

          const drawingTree = drawingTarget ? await loadXmlCached(drawingTarget) : undefined;
          const drawingSpTree = drawingTree ? findFirstDesc(drawingTree, 'spTree') : undefined;
          if (drawingTarget && drawingSpTree) {
            const frameOffX = off?.attrs.x !== undefined ? finiteNumber(off.attrs.x) : 0;
            const frameOffY = off?.attrs.y !== undefined ? finiteNumber(off.attrs.y) : 0;
            let diagramTransform: AffineTransform = {
              originX: transform.originX + frameOffX * transform.scaleX,
              originY: transform.originY + frameOffY * transform.scaleY,
              scaleX: transform.scaleX,
              scaleY: transform.scaleY,
              mapBox: transform.mapBox,
            };
            const dgmGrpSpPr = findChild(drawingSpTree, 'grpSpPr');
            const dgmXfrm = findChild(dgmGrpSpPr, 'xfrm');
            const dOff = findChild(dgmXfrm, 'off');
            const dExt = findChild(dgmXfrm, 'ext');
            const dChOff = findChild(dgmXfrm, 'chOff');
            const dChExt = findChild(dgmXfrm, 'chExt');
            if (dOff && dExt && dChOff && dChExt) {
              const gw = finiteNumber(dExt.attrs.cx);
              const gh = finiteNumber(dExt.attrs.cy);
              const cw = finiteNumber(dChExt.attrs.cx);
              const ch = finiteNumber(dChExt.attrs.cy);
              if (gw > 0 && gh > 0 && cw > 0 && ch > 0) {
                const dOffX = finiteNumber(dOff.attrs.x);
                const dOffY = finiteNumber(dOff.attrs.y);
                // Some PowerPoint exports store slide-absolute frameOff inside dOff as well as graphicFrame/xfrm/off; avoid double-offsetting!
                const dOffDuplicatesFrame =
                  (frameOffX !== 0 || frameOffY !== 0) &&
                  Math.abs(dOffX - frameOffX) <= 10 &&
                  Math.abs(dOffY - frameOffY) <= 10;
                const baseOriginX = dOffDuplicatesFrame ? transform.originX : diagramTransform.originX;
                const baseOriginY = dOffDuplicatesFrame ? transform.originY : diagramTransform.originY;
                const nsx = diagramTransform.scaleX * (gw / cw);
                const nsy = diagramTransform.scaleY * (gh / ch);
                diagramTransform = {
                  originX:
                    baseOriginX +
                    dOffX * diagramTransform.scaleX -
                    finiteNumber(dChOff.attrs.x) * nsx,
                  originY:
                    baseOriginY +
                    dOffY * diagramTransform.scaleY -
                    finiteNumber(dChOff.attrs.y) * nsy,
                  scaleX: nsx,
                  scaleY: nsy,
                  mapBox: transform.mapBox,
                };
              }
            }

            await parseContainerNodes({
              ...opts,
              container: drawingSpTree,
              partPath: drawingTarget,
              fallbackPartPath: dataTarget ?? partPath,
              transform: diagramTransform,
            });
            continue;
          }

          // Graceful fallback when a third-party PPTX omits cached drawing*.xml:
          // extract SmartArt data model text points into clean horizontal cards inside the frame.
          if (dataTree) {
            const nodeTexts: string[] = [];
            for (const pt of findAllDesc(dataTree, 'pt')) {
              const ptType = pt.attrs.type ?? 'node';
              if (ptType === 'parTrans' || ptType === 'sibTrans' || ptType === 'pres' || ptType === 'doc') {
                continue;
              }
              const txNode = findChild(pt, 't');
              if (!txNode) continue;
              const extracted = extractRichTextBody({
                txBody: txNode,
                theme,
                ptToPx,
                scaleEmuX: baseTransform.scaleX,
                scaleEmuY: baseTransform.scaleY,
                slideIndex,
                defaultTextColor: '#FFFFFF',
              });
              if (extracted.content.trim()) nodeTexts.push(extracted.content.trim());
            }
            if (nodeTexts.length > 0) {
              const gap = 10;
              const cols = Math.min(nodeTexts.length, Math.max(1, Math.floor(w / 110)));
              const rowsCount = Math.ceil(nodeTexts.length / cols);
              const cardW = Math.max(48, Math.round(((w - gap * (cols - 1)) / cols) * 10) / 10);
              const cardH = Math.max(32, Math.round(((h - gap * (rowsCount - 1)) / rowsCount) * 10) / 10);
              const accentKeys = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
              nodeTexts.forEach((text, idx) => {
                const col = idx % cols;
                const row = Math.floor(idx / cols);
                const bgHex = `#${theme.colors[accentKeys[idx % accentKeys.length]] ?? '2563EB'}`;
                out.push({
                  id: `el_dgm_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
                  type: 'card',
                  shapeKind: 'roundRect',
                  presetGeom: 'roundRect',
                  x: Math.round((x + col * (cardW + gap)) * 10) / 10,
                  y: Math.round((y + row * (cardH + gap)) * 10) / 10,
                  w: cardW,
                  h: cardH,
                  content: text,
                  bgColor: bgHex,
                  textColor: isDarkColor(bgHex) ? '#FFFFFF' : '#0F172A',
                  fontSize: Math.max(11, Math.min(16, Math.round(cardH * 0.24))),
                  bold: true,
                  align: 'center',
                  valign: 'middle',
                  borderRadius: 8,
                  fromMaster: isMasterOrLayout || undefined,
                });
              });
            }
          }
          continue;
        }

        // 4B. Native Table (<a:tbl>) with exact per-side borders, margins & merges
        const tbl = findFirstDesc(child, 'tbl');
        if (!tbl) continue;

        const tblPr = findChild(tbl, 'tblPr');
        const firstRowAccent = tblPr?.attrs.firstRow === '1';
        const lastRowAccent = tblPr?.attrs.lastRow === '1';
        const firstColAccent = tblPr?.attrs.firstCol === '1';
        const lastColAccent = tblPr?.attrs.lastCol === '1';
        const bandRow = tblPr?.attrs.bandRow === '1';
        const bandCol = tblPr?.attrs.bandCol === '1';
        const tableStyleId = findChild(tblPr, 'tableStyleId')?.text?.trim();
        const tblStyle = tableStyleId ? tableStyles.get(tableStyleId) : undefined;

        const gridCols = findChildren(findChild(tbl, 'tblGrid'), 'gridCol').map((gc) =>
          Math.max(16, Math.round(Number(gc.attrs.w ?? 0) * transform.scaleX * 10) / 10),
        );
        const rowNodes = findChildren(tbl, 'tr');
        const rowHeights = rowNodes.map((tr) =>
          Math.max(14, Math.round(Number(tr.attrs.h ?? 300000) * transform.scaleY * 10) / 10),
        );

        const rawCellsMeta: Array<Array<{ vMerge: boolean; hMerge: boolean }>> = [];
        const rows: SlideTableCell[][] = rowNodes.map((tr, rIdx) => {
          const metaRow: Array<{ vMerge: boolean; hMerge: boolean }> = [];
          rawCellsMeta.push(metaRow);
          const tcNodes = findChildren(tr, 'tc');
          return tcNodes.map((tc, cIdx) => {
            const hMerge =
              tc.attrs.hMerge !== undefined &&
              tc.attrs.hMerge !== '0' &&
              tc.attrs.hMerge !== 'false';
            const vMerge =
              tc.attrs.vMerge !== undefined &&
              tc.attrs.vMerge !== '0' &&
              tc.attrs.vMerge !== 'false';
            metaRow.push({ vMerge, hMerge });

            const colSpan = tc.attrs.gridSpan ? Number(tc.attrs.gridSpan) : undefined;
            const rowSpan = tc.attrs.rowSpan ? Number(tc.attrs.rowSpan) : undefined;
            const tcPr = findChild(tc, 'tcPr');

            const isFirstRow = firstRowAccent && rIdx === 0;
            const isLastRow = lastRowAccent && rIdx + (rowSpan && rowSpan > 1 ? rowSpan : 1) >= rowNodes.length;
            const isFirstCol = firstColAccent && cIdx === 0;
            const isLastCol = lastColAccent && cIdx + (colSpan && colSpan > 1 ? colSpan : 1) >= tcNodes.length;
            const bodyRowIdx = firstRowAccent ? rIdx - 1 : rIdx;
            const bodyColIdx = firstColAccent ? cIdx - 1 : cIdx;
            const styleLayers: Array<TableStylePart | undefined> = tblStyle
              ? [
                  tblStyle.wholeTbl,
                  bandRow && bodyRowIdx >= 0 ? (bodyRowIdx % 2 === 0 ? tblStyle.band1H : tblStyle.band2H) : undefined,
                  bandCol && bodyColIdx >= 0 ? (bodyColIdx % 2 === 0 ? tblStyle.band1V : tblStyle.band2V) : undefined,
                  isFirstCol ? tblStyle.firstCol : undefined,
                  isLastCol ? tblStyle.lastCol : undefined,
                  isLastRow ? tblStyle.lastRow : undefined,
                  isFirstRow ? tblStyle.firstRow : undefined,
                ]
              : [];
            const pickStyle = <K extends keyof TableStylePart>(k: K): TableStylePart[K] => {
              for (let i = styleLayers.length - 1; i >= 0; i--) {
                const v = styleLayers[i]?.[k];
                if (v !== undefined) return v;
              }
              return undefined;
            };

            const cellHasNoFill = Boolean(findChild(tcPr, 'noFill'));
            let cellBg = !cellHasNoFill ? resolveColorNode(findChild(tcPr, 'solidFill'), theme) : undefined;
            if (!cellHasNoFill && !cellBg) {
              cellBg = pickStyle('bgColor');
            }
            if (!cellHasNoFill && !cellBg && !tblStyle) {
              if (isFirstRow) cellBg = `#${theme.colors.accent1 ?? '2563EB'}`;
              else if (bandRow && rIdx > 0 && rIdx % 2 === 1) cellBg = '#F8FAFC';
            }

            const regionEntries: Array<{ part?: TableStylePart; scope: 'whole' | 'row' | 'col' }> = tblStyle
              ? [
                  { part: tblStyle.wholeTbl, scope: 'whole' },
                  { part: bandRow && bodyRowIdx >= 0 ? (bodyRowIdx % 2 === 0 ? tblStyle.band1H : tblStyle.band2H) : undefined, scope: 'row' },
                  { part: bandCol && bodyColIdx >= 0 ? (bodyColIdx % 2 === 0 ? tblStyle.band1V : tblStyle.band2V) : undefined, scope: 'col' },
                  { part: isFirstCol ? tblStyle.firstCol : undefined, scope: 'col' },
                  { part: isLastCol ? tblStyle.lastCol : undefined, scope: 'col' },
                  { part: isLastRow ? tblStyle.lastRow : undefined, scope: 'row' },
                  { part: isFirstRow ? tblStyle.firstRow : undefined, scope: 'row' },
                ]
              : [];
            const pickBorder = (edge: 'top' | 'bottom' | 'left' | 'right'): SlideTableBorderSide | undefined => {
              let outBorder: SlideTableBorderSide | undefined;
              const atBottomEdge = rIdx + (rowSpan && rowSpan > 1 ? rowSpan : 1) >= rowNodes.length;
              const atRightEdge = cIdx + (colSpan && colSpan > 1 ? colSpan : 1) >= tcNodes.length;
              for (const { part, scope } of regionEntries) {
                if (!part) continue;
                let v: SlideTableBorderSide | undefined;
                if (edge === 'top') v = scope === 'row' || rIdx === 0 ? part.borderTop : part.insideH;
                else if (edge === 'bottom') v = scope === 'row' || atBottomEdge ? part.borderBottom : part.insideH;
                else if (edge === 'left') v = scope === 'col' || cIdx === 0 ? part.borderLeft : part.insideV;
                else v = scope === 'col' || atRightEdge ? part.borderRight : part.insideV;
                if (v !== undefined) outBorder = v;
              }
              return outBorder;
            };
            const styleTop = pickBorder('top');
            const styleBottom = pickBorder('bottom');
            const styleLeft = pickBorder('left');
            const styleRight = pickBorder('right');

            // Table borders, padding & text insets are absolute EMUs -> baseTransform!
            const borderTop = parseTableBorderSide(findChild(tcPr, 'lnT'), theme, baseTransform.scaleY) ?? styleTop;
            const borderRight = parseTableBorderSide(findChild(tcPr, 'lnR'), theme, baseTransform.scaleX) ?? styleRight;
            const borderBottom = parseTableBorderSide(findChild(tcPr, 'lnB'), theme, baseTransform.scaleY) ?? styleBottom;
            const borderLeft = parseTableBorderSide(findChild(tcPr, 'lnL'), theme, baseTransform.scaleX) ?? styleLeft;

            const cellBorder =
              borderBottom?.color ??
              borderRight?.color ??
              borderTop?.color ??
              borderLeft?.color ??
              '#CBD5E1';

            const marL = tcPr?.attrs.marL !== undefined ? finiteNumber(tcPr.attrs.marL, 91440) : 91440;
            const marR = tcPr?.attrs.marR !== undefined ? finiteNumber(tcPr.attrs.marR, 91440) : 91440;
            const marT = tcPr?.attrs.marT !== undefined ? finiteNumber(tcPr.attrs.marT, 45720) : 45720;
            const marB = tcPr?.attrs.marB !== undefined ? finiteNumber(tcPr.attrs.marB, 45720) : 45720;
            const cellPadding: [number, number, number, number] = [
              Math.max(0, Math.round(marT * baseTransform.scaleY * 10) / 10),
              Math.max(0, Math.round(marR * baseTransform.scaleX * 10) / 10),
              Math.max(0, Math.round(marB * baseTransform.scaleY * 10) / 10),
              Math.max(0, Math.round(marL * baseTransform.scaleX * 10) / 10),
            ];

            const cellDark = isDarkColor(cellBg);
            const styleBold = pickStyle('bold');
            const txBody = findChild(tc, 'txBody');
            const extracted = txBody
              ? extractRichTextBody({
                  txBody,
                  theme,
                  ptToPx,
                  scaleEmuX: baseTransform.scaleX,
                  scaleEmuY: baseTransform.scaleY,
                  slideIndex,
                  phDefault: styleBold !== undefined ? { bold: styleBold } : undefined,
                  defaultTextColor: pickStyle('textColor') ?? (cellDark ? '#FFFFFF' : '#0F172A'),
                  rels: partRels,
                  slidePathToIndex,
                })
              : null;

            return {
              text: extracted?.content ?? '',
              paragraphs: extracted?.paragraphs,
              bgColor: cellBg,
              borderColor: cellBorder,
              borderTop,
              borderRight,
              borderBottom,
              borderLeft,
              padding: cellPadding,
              colSpan: colSpan && colSpan > 1 ? colSpan : undefined,
              rowSpan: rowSpan && rowSpan > 1 ? rowSpan : undefined,
              valign: parseValign(tcPr?.attrs.anchor) ?? 'middle',
              hidden: hMerge || vMerge || undefined,
            };
          });
        });

        // Infer missing rowSpan / colSpan when merges only specify vMerge / hMerge on continuation cells
        for (let r = 0; r < rows.length; r++) {
          for (let c = 0; c < rows[r].length; c++) {
            const cell = rows[r][c];
            if (cell.hidden) continue;
            if (!cell.rowSpan) {
              let rSpan = 1;
              while (r + rSpan < rows.length && rawCellsMeta[r + rSpan]?.[c]?.vMerge) {
                rSpan++;
              }
              if (rSpan > 1) cell.rowSpan = rSpan;
            }
            if (!cell.colSpan) {
              let cSpan = 1;
              while (c + cSpan < rows[r].length && rawCellsMeta[r]?.[c + cSpan]?.hMerge) {
                cSpan++;
              }
              if (cSpan > 1) cell.colSpan = cSpan;
            }
          }
        }

        if (rows.length > 0) {
          out.push({
            id: `el_tbl_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
            type: 'table',
            x,
            y,
            w,
            h,
            content: rows
              .map((r) => r.filter((c) => !c.hidden).map((c) => c.text).join(' | '))
              .join('\n'),
            table: {
              colWidths: gridCols,
              rowHeights,
              rows,
            },
            fromMaster: isMasterOrLayout || undefined,
          });
        }
        continue;
      }

      // 5. Standard Shape / Text Box (<p:sp>)
      if (child.local === 'sp') {
        const nvSpPr = findChild(child, 'nvSpPr');
        if (isHiddenShapeNode(nvSpPr)) continue;
        const cNvPr = findChild(nvSpPr, 'cNvPr');
        const shapeLink = resolveHyperlink(findChild(cNvPr, 'hlinkClick'), partRels, slidePathToIndex);
        const ph = findFirstDesc(nvSpPr, 'ph');
        const phType = ph?.attrs.type ?? '';
        const phIdx = ph?.attrs.idx ?? '';

        // Skip master/layout placeholder prompts ("Click to add title", etc.)
        if (isMasterOrLayout && ph) continue;

        const phDefault = ph
          ? resolvePlaceholderFromBundle(placeholders, phType, phIdx)
          : levelsToPlaceholder(placeholders.presDefaultLevels);

        const spPr = findChild(child, 'spPr');
        const styleNode = findChild(child, 'style');
        const xfrm = findChild(spPr, 'xfrm') ?? findChild(child, 'txXfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');

        const rawX = off?.attrs.x !== undefined ? transform.originX + finiteNumber(off.attrs.x) * transform.scaleX : phDefault?.x;
        const rawY = off?.attrs.y !== undefined ? transform.originY + finiteNumber(off.attrs.y) * transform.scaleY : phDefault?.y;
        const rawW = ext?.attrs.cx !== undefined ? finiteNumber(ext.attrs.cx) * transform.scaleX : phDefault?.w;
        const rawH = ext?.attrs.cy !== undefined ? finiteNumber(ext.attrs.cy) * transform.scaleY : phDefault?.h;

        if (rawX === undefined || rawY === undefined || rawW === undefined || rawH === undefined) {
          continue;
        }

        const rawSpBox: MappedBox = {
          x: Math.round(rawX * 10) / 10,
          y: Math.round(rawY * 10) / 10,
          w: Math.max(0, Math.round(rawW * 10) / 10),
          h: Math.max(0, Math.round(rawH * 10) / 10),
          rotation: xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined,
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
        };
        const spBox = transform.mapBox ? transform.mapBox(rawSpBox) : rawSpBox;
        const { x, y, w, h, rotation, flipH, flipV } = spBox;

        const prstGeom = findChild(spPr, 'prstGeom');
        const prst = prstGeom?.attrs.prst;
        const adjustValues = extractAdjustValues(prstGeom);
        const customGeom = !prst ? parseCustomGeometry(spPr, w, h) : undefined;
        const shapeKind: SlideShapeKind = customGeom ? 'custom' : mapPresetGeometry(prst);
        const presetGeom = !customGeom && prst && isKnownPresetGeometry(prst) ? prst : undefined;

        // Fill resolution: explicit spPr -> style/fillRef -> placeholder default
        const hasNoFill = Boolean(findChild(spPr, 'noFill'));
        const hasGrpFill = Boolean(findChild(spPr, 'grpFill'));
        let bgColor = !hasNoFill
          ? (resolveColorNode(findChild(spPr, 'solidFill'), theme) ?? (hasGrpFill ? groupFill?.bgColor : undefined))
          : undefined;
        let bgGradient = !hasNoFill
          ? (parseGradientFill(findChild(spPr, 'gradFill'), theme) ??
            parsePatternFill(findChild(spPr, 'pattFill'), theme) ??
            (hasGrpFill ? groupFill?.bgGradient : undefined))
          : undefined;
        let imageAsset: StoredMediaAsset | null = null;
        let shapeOpacity: number | undefined;
        let shapeImageCrop: SlideElementData['imageCrop'];
        if (!hasNoFill && !bgColor && !bgGradient) {
          const blipFill = findChild(spPr, 'blipFill');
          const shapeBlip = findChild(blipFill, 'blip');
          imageAsset = await resolveBlipMediaAssetWithFallback(partPath, shapeBlip, fallbackPartPath);
          if (imageAsset) {
            shapeOpacity = parseBlipOpacity(shapeBlip);
            shapeImageCrop = parseImageCrop(blipFill);
          }
        }
        if (!hasNoFill && !bgColor && !bgGradient && !imageAsset) {
          const fillRef = findChild(styleNode, 'fillRef');
          const fillIdx = fillRef ? Number(fillRef.attrs.idx ?? 0) : 0;
          if (fillRef && fillIdx > 0) {
            const refCol = resolveColorNode(fillRef, theme);
            const styleFill =
              fillIdx >= 1001
                ? theme.bgFillStyleLst?.[fillIdx - 1001]
                : theme.fillStyleLst?.[fillIdx - 1];
            if (styleFill?.local === 'gradFill') {
              bgGradient = parseGradientFill(styleFill, theme, refCol);
              bgColor = refCol;
            } else if (styleFill?.local === 'solidFill') {
              bgColor = resolveColorNode(styleFill, theme, refCol) ?? refCol;
            } else if (styleFill?.local === 'noFill') {
              // explicit theme noFill
            } else {
              bgColor = refCol;
            }
          } else if (phDefault) {
            bgColor = phDefault.bgColor;
            bgGradient = phDefault.bgGradient;
          }
        }

        // Border / stroke resolution: explicit <a:ln> -> style/lnRef (+ fmtScheme lnStyleLst)
        const ln = findChild(spPr, 'ln');
        const hasNoLine = Boolean(findChild(ln, 'noFill')) || ln?.attrs.w === '0';
        const lnRef = findChild(styleNode, 'lnRef');
        const lnRefIdx = lnRef ? Number(lnRef.attrs.idx ?? 0) : 0;
        const themeLnStyle = lnRefIdx >= 1 ? theme.lnStyleLst?.[lnRefIdx - 1] : undefined;
        let borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        if (!borderColor && !hasNoLine && lnRef && lnRefIdx > 0) {
          const refCol = resolveColorNode(lnRef, theme);
          borderColor = themeLnStyle
            ? (resolveColorNode(findChild(themeLnStyle, 'solidFill'), theme, refCol) ?? refCol)
            : refCol;
        }
        // Absolute EMU styling props ALWAYS use baseTransform.scaleX (never group chExt ratio!)
        const rawLnW = ln?.attrs.w ?? themeLnStyle?.attrs.w;
        const borderWidth = borderColor
          ? Math.max(0.5, Math.round(finiteNumber(rawLnW, 12700) * baseTransform.scaleX * 10) / 10)
          : undefined;
        const borderDash = borderColor
          ? parseBorderDash(findChild(ln, 'prstDash')?.attrs.val ?? findChild(themeLnStyle, 'prstDash')?.attrs.val)
          : undefined;

        // Exact rounded corner radius from <a:avLst><a:gd name="adj" fmla="val ..."/>
        // Note: ellipses use CSS `border-radius: 50%` via `shapeKind === 'ellipse'` (never 9999px stadium/pill!)
        let borderRadius: number | undefined;
        if (shapeKind === 'roundRect') {
          const gd = findChildren(findChild(prstGeom, 'avLst'), 'gd').find(
            (g) => !g.attrs.name || g.attrs.name === 'adj' || g.attrs.name === 'adj1',
          );
          const adjMatch = gd?.attrs.fmla?.match(/val\s+(\d+)/);
          const adjRatio = adjMatch ? Math.min(0.5, Number(adjMatch[1]) / 100000) : 0.1667;
          borderRadius = Math.round(Math.min(w, h) * adjRatio * 10) / 10;
        }

        const shadow = parseOuterShadow(findChild(spPr, 'effectLst'), theme, baseTransform.scaleX);

        // Handle line-like <p:sp prst="line">
        if (shapeKind === 'line') {
          if (!borderColor && !bgColor) continue;
          const headType = findChild(ln, 'headEnd')?.attrs.type;
          const tailType = findChild(ln, 'tailEnd')?.attrs.type;
          out.push({
            id: `el_sp_ln_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
            type: 'line',
            shapeKind: 'line',
            presetGeom,
            adjustValues,
            x,
            y,
            w,
            h,
            content: '',
            borderColor: borderColor ?? bgColor ?? '#94A3B8',
            borderWidth: borderWidth ?? 1,
            borderDash,
            lineStartArrow: Boolean(headType && headType !== 'none') || undefined,
            lineEndArrow: Boolean(tailType && tailType !== 'none') || undefined,
            rotation,
            flipH,
            flipV,
            fromMaster: isMasterOrLayout || undefined,
          });
          continue;
        }

        // Rich text extraction (absolute EMU insets & margins use baseTransform!)
        const fontRefColor = resolveColorNode(findChild(styleNode, 'fontRef'), theme);
        const containerDark = bgColor
          ? isDarkColor(bgColor)
          : bgGradient
            ? isDarkGradientCss(bgGradient)
            : darkSlideBg;
        const defaultTextColor = fontRefColor ?? (containerDark ? '#F8FAFC' : '#0F172A');

        const txBody = findChild(child, 'txBody');
        const extracted = txBody
          ? extractRichTextBody({
              txBody,
              theme,
              ptToPx,
              scaleEmuX: baseTransform.scaleX,
              scaleEmuY: baseTransform.scaleY,
              slideIndex,
              phDefault,
              defaultTextColor,
              rels: partRels,
              slidePathToIndex,
            })
          : null;

        const hasText = Boolean(extracted && extracted.content.length > 0);
        const hasVisual = Boolean(bgColor || bgGradient || borderColor || shadow || imageAsset || customGeom);

        // Skip completely invisible empty shapes
        if (!hasText && !hasVisual) continue;

        const isTitle = phType === 'title' || phType === 'ctrTitle';
        const elType: SlideElementData['type'] = isTitle
          ? 'title'
          : !hasText
            ? 'shape'
            : bgColor || bgGradient || borderColor
              ? 'card'
              : 'text';

        out.push({
          id: `el_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
          type: elType,
          x,
          y,
          w: Math.max(1, w),
          h: Math.max(1, h),
          content: extracted?.content ?? '',
          paragraphs: hasText ? extracted?.paragraphs : undefined,
          bgColor,
          bgGradient,
          textColor: extracted?.dominantColor ?? defaultTextColor,
          fontSize: extracted?.dominantFontSize,
          fontFamily: extracted?.dominantFontFamily,
          bold: extracted?.dominantBold || undefined,
          align: extracted?.dominantAlign,
          valign: extracted?.valign,
          padding: extracted?.padding,
          noWrap: extracted?.noWrap || undefined,
          textOrientation: extracted?.textOrientation,
          autoFit: extracted?.autoFit,
          fontScale: extracted?.fontScale,
          shapeKind,
          presetGeom,
          adjustValues,
          borderColor,
          borderWidth,
          borderDash,
          borderRadius,
          shadow,
          textShadow: extracted?.textShadow,
          opacity: shapeOpacity,
          rotation,
          flipH,
          flipV,
          customSvgPath: customGeom?.d,
          customSvgViewBox: customGeom?.viewBox,
          imageAssetId: imageAsset?.id,
          imageUrl: imageAsset ? imageAsset.url ?? `/api/assets/${imageAsset.id}` : undefined,
          imageCrop: shapeImageCrop,
          href: shapeLink.href,
          slideJumpIndex: shapeLink.slideJumpIndex,
          fromMaster: isMasterOrLayout || undefined,
        });
      }
    }
  };

  // 2. Process every slide in presentation order
  const model = new SlidesYjsModel(ydoc);
  let totalElements = 0;
  const importedSlidesPayload: Array<{ page: Omit<SlidePageData, 'id'>; order: number }> = [];

  for (let idx = 0; idx < slidePaths.length; idx++) {
    const sPath = slidePaths[idx];
    const slideTree = await loadXmlCached(sPath);
    if (!slideTree) continue;

    const slideRels = await loadRelsCached(sPath);

    // Resolve Slide -> SlideLayout -> SlideMaster -> Theme chain
    let layoutPath: string | undefined;
    let masterPath: string | undefined;
    let themePath = 'ppt/theme/theme1.xml';

    for (const rel of slideRels.values()) {
      if (rel.type.toLowerCase().includes('slidelayout')) layoutPath = rel.target;
    }

    const layoutTree = layoutPath ? await loadXmlCached(layoutPath) : undefined;
    if (layoutPath) {
      const layoutRels = await loadRelsCached(layoutPath);
      for (const rel of layoutRels.values()) {
        if (rel.type.toLowerCase().includes('slidemaster')) masterPath = rel.target;
      }
    }

    const masterTree = masterPath ? await loadXmlCached(masterPath) : undefined;
    if (masterPath) {
      const masterRels = await loadRelsCached(masterPath);
      for (const rel of masterRels.values()) {
        if (rel.type.toLowerCase().includes('theme')) themePath = rel.target;
      }
    }

    const clrMapNode = findChild(masterTree, 'clrMap');
    const baseTheme = await loadThemeCached(themePath, clrMapNode);
    const applyClrMapOvr = (t: ThemeContext, node: XmlNode | undefined): ThemeContext => {
      const ovr = findChild(findChild(node, 'clrMapOvr'), 'overrideClrMapping');
      if (!ovr) return t;
      const clrMap = { ...t.clrMap };
      for (const [k, v] of Object.entries(ovr.attrs)) {
        if (v) clrMap[k] = v;
      }
      return { ...t, clrMap };
    };
    const layoutTheme = applyClrMapOvr(baseTheme, layoutTree);
    const theme = applyClrMapOvr(layoutTheme, slideTree);

    // Memoize tableStyles & placeholder trees by resolved theme color-map signature
    const themeSig = `${themePath.toLowerCase()}|${Object.keys(theme.clrMap)
      .sort()
      .map((k) => `${k}:${theme.clrMap[k]}`)
      .join(',')}`;
    let tableStyles = tableStylesCache.get(themeSig);
    if (!tableStyles) {
      tableStyles = parseTableStylesXml(tableStylesTree, theme, baseTransform.scaleX, baseTransform.scaleY);
      tableStylesCache.set(themeSig, tableStyles);
    }

    // Background inheritance: Slide -> Layout -> Master -> #FFFFFF
    const slideBg = await extractBackground(slideTree, sPath, theme);
    const layoutBg =
      !slideBg.color && !slideBg.gradient && !slideBg.imageUrl && layoutPath
        ? await extractBackground(layoutTree, layoutPath, theme)
        : {};
    const masterBg =
      !slideBg.color &&
      !slideBg.gradient &&
      !slideBg.imageUrl &&
      !layoutBg.color &&
      !layoutBg.gradient &&
      !layoutBg.imageUrl &&
      masterPath
        ? await extractBackground(masterTree, masterPath, theme)
        : {};

    const finalBgColor = slideBg.color ?? layoutBg.color ?? masterBg.color ?? '#FFFFFF';
    const finalBgGradient = slideBg.gradient ?? layoutBg.gradient ?? masterBg.gradient;
    const finalBgImageUrl = slideBg.imageUrl ?? layoutBg.imageUrl ?? masterBg.imageUrl;
    const darkSlideBg = finalBgGradient
      ? isDarkGradientCss(finalBgGradient)
      : isDarkColor(finalBgColor);

    // Full ECMA-376 placeholder geometry & 9-level style inheritance bundle (using final slide `theme` so clrMapOvr applies!)
    const presDefaultLevels = extractLevelStylesFromContainer(
      presDefaultTextStyleNode,
      theme,
      ptToPx,
      baseTransform.scaleX,
    );
    const getPlaceholdersCached = (tree: XmlNode | undefined, partPathKey: string | undefined) => {
      if (!tree) return extractPlaceholdersFromTree(undefined, theme, baseTransform, ptToPx);
      const cacheKey = `${(partPathKey ?? '').toLowerCase()}|${themeSig}`;
      let hit = placeholderTreeCache.get(cacheKey);
      if (!hit) {
        hit = extractPlaceholdersFromTree(tree, theme, baseTransform, ptToPx);
        placeholderTreeCache.set(cacheKey, hit);
      }
      return hit;
    };
    const masterPh = getPlaceholdersCached(masterTree, masterPath);
    const layoutPh = getPlaceholdersCached(layoutTree, layoutPath);
    const placeholders: PlaceholderBundle = {
      presDefaultLevels: presDefaultLevels.size > 0 ? presDefaultLevels : undefined,
      masterTxStyles: masterPh.txStyles,
      masterByType: masterPh.byType,
      masterByIdx: masterPh.byIdx,
      layoutByType: layoutPh.byType,
      layoutByIdx: layoutPh.byIdx,
    };

    // Collect elements in exact painter's Z-order: Master decor -> Layout decor -> Slide content
    const elements: SlideElementData[] = [];
    const usedDiagramDrawings = new Set<string>();
    const slideShowMaster = slideTree.attrs.showMasterSp !== '0';
    const layoutShowMaster = layoutTree?.attrs.showMasterSp !== '0';

    if (slideShowMaster && layoutShowMaster && masterTree && masterPath) {
      const spTree = findChild(findChild(masterTree, 'cSld') ?? masterTree, 'spTree');
      if (spTree) {
        await parseContainerNodes({
          container: spTree,
          partPath: masterPath,
          theme,
          transform: baseTransform,
          slideIndex: idx,
          darkSlideBg,
          placeholders,
          tableStyles,
          isMasterOrLayout: true,
          usedDiagramDrawings,
          out: elements,
        });
      }
    }

    if (slideShowMaster && layoutTree && layoutPath) {
      const spTree = findChild(findChild(layoutTree, 'cSld') ?? layoutTree, 'spTree');
      if (spTree) {
        await parseContainerNodes({
          container: spTree,
          partPath: layoutPath,
          theme,
          transform: baseTransform,
          slideIndex: idx,
          darkSlideBg,
          placeholders,
          tableStyles,
          isMasterOrLayout: true,
          usedDiagramDrawings,
          out: elements,
        });
      }
    }

    const slideSpTree = findChild(findChild(slideTree, 'cSld') ?? slideTree, 'spTree');
    if (slideSpTree) {
      await parseContainerNodes({
        container: slideSpTree,
        partPath: sPath,
        theme,
        transform: baseTransform,
        slideIndex: idx,
        darkSlideBg,
        placeholders,
        tableStyles,
        isMasterOrLayout: false,
        usedDiagramDrawings,
        out: elements,
      });
    }

    // Speaker notes
    let notes = '';
    for (const rel of slideRels.values()) {
      if (!rel.type.toLowerCase().includes('notesslide')) continue;
      const notesTree = await loadXmlCached(rel.target);
      if (!notesTree) continue;
      const noteLines: string[] = [];
      for (const sp of findAllDesc(notesTree, 'sp')) {
        const phType = findFirstDesc(sp, 'ph')?.attrs.type ?? '';
        if (phType === 'sldNum' || phType === 'hdr' || phType === 'ftr' || phType === 'dt') continue;
        const tx = findChild(sp, 'txBody');
        if (!tx) continue;
        const extracted = extractRichTextBody({
          txBody: tx,
          theme,
          ptToPx,
          scaleEmuX: baseTransform.scaleX,
          scaleEmuY: baseTransform.scaleY,
          slideIndex: idx,
          defaultTextColor: '#0F172A',
        });
        if (extracted.content) noteLines.push(extracted.content);
      }
      notes = noteLines.join('\n').trim();
    }

    // Smart slide title: explicit title placeholder -> largest prominent heading -> fallback
    let slideTitle = '';
    const explicitTitle = elements.find((e) => e.type === 'title' && e.content.trim());
    if (explicitTitle) {
      slideTitle = explicitTitle.content.split('\n')[0].slice(0, 60);
    } else {
      const textEls = elements
        .filter((e) => !e.fromMaster && e.content.trim().length > 0 && e.type !== 'table')
        .sort((a, b) => (b.fontSize ?? 14) - (a.fontSize ?? 14));
      if (textEls[0]) {
        slideTitle = textEls[0].content.split('\n')[0].slice(0, 60);
      }
    }

    const importedPage = {
      title: slideTitle || `第 ${idx + 1} 页`,
      background: finalBgColor,
      backgroundGradient: finalBgGradient,
      backgroundImageUrl: finalBgImageUrl,
      slideWidth: STAGE_W,
      slideHeight: STAGE_H,
      notes,
      elements,
      sourcePartPath: sPath,
      sourceOrder: idx,
    };
    importedSlidesPayload.push({
      page: {
        ...importedPage,
        sourceFingerprint: fingerprintSlidePage({
          id: `source-${idx}`,
          ...importedPage,
        }),
      },
      order: idx,
    });
    totalElements += elements.length;
  }

  // Batch all slide writes + metadata in a single atomic Yjs transaction for 10x faster large-deck imports
  ydoc.transact(() => {
    for (const item of importedSlidesPayload) {
      model.addSlide(item.page, item.order, 'system-import');
    }
    const importedSlides = model.listSlides();
    const meta = ydoc.getMap<unknown>(YDOC_ROOTS.META);
    meta.set('pptxSource', {
      version: 1,
      sha256: sourceSha256,
      slides: importedSlides.map((slide) => ({
        partPath: slide.sourcePartPath ?? '',
        fingerprint: slide.sourceFingerprint ?? fingerprintSlidePage(slide),
      })),
    });
    if (embeddedFonts.length > 0) {
      meta.set('embeddedFonts', embeddedFonts);
    }
  }, 'system-import');

  return `${slidePaths.length} 页幻灯片（${STAGE_W}×${STAGE_H}），高保真导入 ${totalElements} 个矢量/图文元素`;
}
