import crypto from 'node:crypto';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import * as Y from 'yjs';
import {
  type SlideChartData,
  type SlideChartSeries,
  type SlideElementData,
  type SlideImageCrop,
  type SlideParagraph,
  type SlideShapeKind,
  type SlideTableBorderSide,
  type SlideTableCell,
  type SlideTextRun,
  SlidesYjsModel,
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

async function readRelsMap(zip: JSZip, partPath: string): Promise<Map<string, RelEntry>> {
  const map = new Map<string, RelEntry>();
  const dir = getDirName(partPath);
  const base = getBaseName(partPath);
  const relsPath = dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
  const relsFile = zip.file(relsPath);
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

function expandAlternateContent(children: XmlNode[]): XmlNode[] {
  const out: XmlNode[] = [];
  for (const child of children) {
    if (child.local === 'AlternateContent') {
      const choice = findChild(child, 'Choice');
      const fallback = findChild(child, 'Fallback');
      const hasRenderable = (node: XmlNode | undefined) =>
        Boolean(
          node?.children.some((c) =>
            ['sp', 'pic', 'grpSp', 'cxnSp', 'graphicFrame', 'AlternateContent'].includes(c.local),
          ),
        );
      const chosen = hasRenderable(choice) ? choice : fallback ?? choice;
      if (chosen) {
        out.push(...expandAlternateContent(chosen.children));
      }
    } else {
      out.push(child);
    }
  }
  return out;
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

function parseGradientFill(gradNode: XmlNode | undefined, theme: ThemeContext): string | undefined {
  if (!gradNode) return undefined;
  const gsLst = findChild(gradNode, 'gsLst');
  if (!gsLst) return undefined;
  const stops = findChildren(gsLst, 'gs')
    .map((gs) => {
      const pos = Math.max(0, Math.min(100, Math.round(Number(gs.attrs.pos ?? 0) / 1000)));
      const color = resolveColorNode(gs, theme);
      return color ? { pos, color } : null;
    })
    .filter((s): s is { pos: number; color: string } => Boolean(s))
    .sort((a, b) => a.pos - b.pos);

  if (stops.length < 2) return undefined;
  const lin = findChild(gradNode, 'lin');
  const ooxmlDeg = lin?.attrs.ang ? Number(lin.attrs.ang) / 60000 : 0;
  const cssDeg = Math.round((ooxmlDeg + 90) % 360);
  const stopStr = stops.map((s) => `${s.color} ${s.pos}%`).join(', ');
  return `linear-gradient(${cssDeg}deg, ${stopStr})`;
}

function parseOuterShadow(effectLst: XmlNode | undefined, theme: ThemeContext, scalePx: number): string | undefined {
  const shdw = findChild(effectLst, 'outerShdw');
  if (!shdw) return undefined;
  const blur = Math.max(2, Math.min(24, Math.round(Number(shdw.attrs.blurRad ?? 38100) * scalePx)));
  const dist = Math.max(0, Math.min(16, Math.round(Number(shdw.attrs.dist ?? 19050) * scalePx)));
  const dirRad = ((Number(shdw.attrs.dir ?? 2700000) / 60000) * Math.PI) / 180;
  const ox = Math.round(Math.cos(dirRad) * dist);
  const oy = Math.round(Math.sin(dirRad) * dist);
  const col = resolveColorNode(shdw, theme) ?? 'rgba(15, 23, 42, 0.14)';
  return `${ox}px ${oy}px ${blur}px ${col}`;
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
  if (!typeface) return undefined;
  if (typeface === '+mj-ea' || typeface === '+mj-lt' || typeface === '+mj-cs') return theme.majorFont;
  if (typeface === '+mn-ea' || typeface === '+mn-lt' || typeface === '+mn-cs') return theme.minorFont;
  return typeface;
}

async function parseThemeFromZip(zip: JSZip, themePath: string): Promise<ThemeContext> {
  const ctx: ThemeContext = {
    colors: { ...DEFAULT_THEME_COLORS },
    clrMap: { ...DEFAULT_CLR_MAP },
    majorFont: 'Microsoft YaHei',
    minorFont: 'Microsoft YaHei',
  };
  const file = zip.file(themePath);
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
    const major = findChild(fontScheme, 'majorFont');
    const minor = findChild(fontScheme, 'minorFont');
    const mjEa = findChild(major, 'ea')?.attrs.typeface;
    const mjLt = findChild(major, 'latin')?.attrs.typeface;
    const mnEa = findChild(minor, 'ea')?.attrs.typeface;
    const mnLt = findChild(minor, 'latin')?.attrs.typeface;
    if (mjEa && mjEa.trim()) ctx.majorFont = mjEa;
    else if (mjLt && mjLt.trim()) ctx.majorFont = mjLt;
    if (mnEa && mnEa.trim()) ctx.minorFont = mnEa;
    else if (mnLt && mnLt.trim()) ctx.minorFont = mnLt;
  }
  return ctx;
}

// ============================================================================
// Coordinate Transform & Geometry Mapping
// ============================================================================
interface AffineTransform {
  // Maps child EMU coordinates (x, y, w, h) into logical slide pixel space
  originX: number;
  originY: number;
  scaleX: number;
  scaleY: number;
}

interface PlaceholderDefault {
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  fontSize?: number;
  bold?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  valign?: 'top' | 'middle' | 'bottom';
  bgColor?: string;
  bgGradient?: string;
  borderColor?: string;
  borderWidth?: number;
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
    case 'straightConnector1':
    case 'bentConnector2':
    case 'bentConnector3':
    case 'curvedConnector3':
      return 'line';
    default:
      return 'rect';
  }
}

function parseCustomGeometry(spPr: XmlNode | undefined): {
  d: string;
  viewBox: [number, number];
} | undefined {
  const custGeom = findChild(spPr, 'custGeom');
  if (!custGeom) return undefined;
  const pathLst = findChild(custGeom, 'pathLst');
  const paths = findChildren(pathLst, 'path');
  if (paths.length === 0) return undefined;

  let maxW = 0;
  let maxH = 0;
  const segments: string[] = [];

  for (const pathNode of paths) {
    const pw = Number(pathNode.attrs.w ?? 0);
    const ph = Number(pathNode.attrs.h ?? 0);
    if (pw > maxW) maxW = pw;
    if (ph > maxH) maxH = ph;

    for (const cmd of pathNode.children) {
      if (cmd.local === 'moveTo') {
        const pt = findChild(cmd, 'pt');
        if (pt) {
          const x = Number(pt.attrs.x ?? 0);
          const y = Number(pt.attrs.y ?? 0);
          if (x > maxW) maxW = x;
          if (y > maxH) maxH = y;
          segments.push(`M ${x} ${y}`);
        }
      } else if (cmd.local === 'lnTo') {
        const pt = findChild(cmd, 'pt');
        if (pt) {
          const x = Number(pt.attrs.x ?? 0);
          const y = Number(pt.attrs.y ?? 0);
          if (x > maxW) maxW = x;
          if (y > maxH) maxH = y;
          segments.push(`L ${x} ${y}`);
        }
      } else if (cmd.local === 'cubicBezTo') {
        const pts = findChildren(cmd, 'pt');
        if (pts.length === 3) {
          const coords = pts.map((pt) => {
            const x = Number(pt.attrs.x ?? 0);
            const y = Number(pt.attrs.y ?? 0);
            if (x > maxW) maxW = x;
            if (y > maxH) maxH = y;
            return `${x} ${y}`;
          });
          segments.push(`C ${coords.join(' ')}`);
        }
      } else if (cmd.local === 'quadBezTo') {
        const pts = findChildren(cmd, 'pt');
        if (pts.length === 2) {
          const coords = pts.map((pt) => {
            const x = Number(pt.attrs.x ?? 0);
            const y = Number(pt.attrs.y ?? 0);
            if (x > maxW) maxW = x;
            if (y > maxH) maxH = y;
            return `${x} ${y}`;
          });
          segments.push(`Q ${coords.join(' ')}`);
        }
      } else if (cmd.local === 'close') {
        segments.push('Z');
      }
    }
  }

  if (segments.length === 0 || maxW <= 0 || maxH <= 0) return undefined;
  return { d: segments.join(' '), viewBox: [maxW, maxH] };
}

function parseImageCrop(blipFill: XmlNode | undefined): SlideImageCrop | undefined {
  const srcRect = findChild(blipFill, 'srcRect');
  if (!srcRect) return undefined;
  const clamp = (v: number) => Math.max(0, Math.min(0.95, Math.round(v * 10000) / 10000));
  const left = clamp(Number(srcRect.attrs.l ?? 0) / 100000);
  const top = clamp(Number(srcRect.attrs.t ?? 0) / 100000);
  const right = clamp(Number(srcRect.attrs.r ?? 0) / 100000);
  const bottom = clamp(Number(srcRect.attrs.b ?? 0) / 100000);
  if (left < 0.001 && top < 0.001 && right < 0.001 && bottom < 0.001) return undefined;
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
  const rawW = ln.attrs.w !== undefined ? Number(ln.attrs.w) : 12700;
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

  // Chart title
  let title: string | undefined;
  const autoTitleDeleted = findChild(chartNode, 'autoTitleDeleted')?.attrs.val === '1';
  const titleNode = findChild(chartNode, 'title');
  if (titleNode && !autoTitleDeleted) {
    const titleTexts = findAllDesc(titleNode, 't')
      .map((t) => t.text)
      .join('')
      .trim();
    if (titleTexts) title = titleTexts;
  }

  // Helper to extract ordered string/numeric cache points
  const extractPoints = (container: XmlNode | undefined): string[] => {
    if (!container) return [];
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

  return {
    chartType,
    title,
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
    showLegend: Boolean(findChild(chartNode, 'legend')) || undefined,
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
  const noWrap = bodyPr?.attrs.wrap === 'none';

  // PowerPoint default text insets: lIns=91440 (0.1in), rIns=91440, tIns=45720 (0.05in), bIns=45720
  const lInsEmu = bodyPr?.attrs.lIns !== undefined ? Number(bodyPr.attrs.lIns) : 91440;
  const rInsEmu = bodyPr?.attrs.rIns !== undefined ? Number(bodyPr.attrs.rIns) : 91440;
  const tInsEmu = bodyPr?.attrs.tIns !== undefined ? Number(bodyPr.attrs.tIns) : 45720;
  const bInsEmu = bodyPr?.attrs.bIns !== undefined ? Number(bodyPr.attrs.bIns) : 45720;

  const padding: [number, number, number, number] = [
    Math.max(0, Math.round(tInsEmu * scaleEmuY * 10) / 10),
    Math.max(0, Math.round(rInsEmu * scaleEmuX * 10) / 10),
    Math.max(0, Math.round(bInsEmu * scaleEmuY * 10) / 10),
    Math.max(0, Math.round(lInsEmu * scaleEmuX * 10) / 10),
  ];

  // PowerPoint auto-fit font shrink multiplier (e.g., fontScale="85000" -> 0.85)
  const normAutofit = findChild(bodyPr, 'normAutofit');
  const fontScale =
    normAutofit?.attrs.fontScale && Number(normAutofit.attrs.fontScale) > 0
      ? Number(normAutofit.attrs.fontScale) / 100000
      : 1;

  const valign = parseValign(bodyPr?.attrs.anchor) ?? phDefault?.valign ?? 'top';

  // Extract lstStyle level default styles (lvl1pPr .. lvl5pPr)
  const lvlDefaults = new Map<
    number,
    { fontSize?: number; bold?: boolean; color?: string; align?: 'left' | 'center' | 'right' | 'justify'; bullet?: string }
  >();
  if (lstStyle) {
    for (let lvl = 1; lvl <= 5; lvl++) {
      const lp = findChild(lstStyle, `lvl${lvl}pPr`);
      if (!lp) continue;
      const defRPr = findChild(lp, 'defRPr');
      const sz = defRPr?.attrs.sz ? (Number(defRPr.attrs.sz) / 100) * ptToPx : undefined;
      const bold = defRPr?.attrs.b === '1' || defRPr?.attrs.b === 'true' ? true : undefined;
      const color = resolveColorNode(findChild(defRPr, 'solidFill'), theme);
      const buChar = findChild(lp, 'buChar')?.attrs.char;
      lvlDefaults.set(lvl - 1, {
        fontSize: sz,
        bold,
        color,
        align: parseAlign(lp.attrs.algn),
        bullet: findChild(lp, 'buNone') ? undefined : buChar,
      });
    }
  }

  const paragraphs: SlideParagraph[] = [];
  const plainLines: string[] = [];
  let firstFontSize: number | undefined;
  let firstBold: boolean | undefined;
  let firstColor: string | undefined;
  let firstAlign: 'left' | 'center' | 'right' | 'justify' | undefined;
  let autoNumCounter = 0;

  for (const p of findChildren(txBody, 'p')) {
    const pPr = findChild(p, 'pPr');
    const level = pPr?.attrs.lvl ? Number(pPr.attrs.lvl) : 0;
    const lvlDef = lvlDefaults.get(level);

    const align = parseAlign(pPr?.attrs.algn) ?? lvlDef?.align ?? phDefault?.align ?? 'left';
    if (!firstAlign) firstAlign = align;

    // Bullets / numbering
    let bullet: string | undefined;
    const hasBuNone = Boolean(findChild(pPr, 'buNone'));
    if (!hasBuNone) {
      const buChar = findChild(pPr, 'buChar')?.attrs.char;
      const buAutoNum = findChild(pPr, 'buAutoNum');
      if (buChar) {
        bullet = buChar;
        autoNumCounter = 0;
      } else if (buAutoNum) {
        autoNumCounter++;
        bullet = `${autoNumCounter}.`;
      } else if (lvlDef?.bullet) {
        bullet = lvlDef.bullet;
      }
    } else {
      autoNumCounter = 0;
    }

    // Paragraph spacing, margins & line height (supports BOTH spcPct AND spcPts!)
    let spaceBefore: number | undefined;
    const spcBefPts = findChild(findChild(pPr, 'spcBef'), 'spcPts')?.attrs.val;
    if (spcBefPts) spaceBefore = Math.round(((Number(spcBefPts) / 100) * ptToPx) * 10) / 10;

    let spaceAfter: number | undefined;
    const spcAftPts = findChild(findChild(pPr, 'spcAft'), 'spcPts')?.attrs.val;
    if (spcAftPts) spaceAfter = Math.round(((Number(spcAftPts) / 100) * ptToPx) * 10) / 10;

    let lineHeight: number | undefined;
    let lineHeightPx: number | undefined;
    const lnSpc = findChild(pPr, 'lnSpc');
    const lnSpcPct = findChild(lnSpc, 'spcPct')?.attrs.val;
    const lnSpcPts = findChild(lnSpc, 'spcPts')?.attrs.val;
    if (lnSpcPct) {
      const lh = Number(lnSpcPct) / 100000;
      if (lh >= 0.8 && lh <= 3.0) lineHeight = Math.round(lh * 100) / 100;
    } else if (lnSpcPts) {
      const lhp = (Number(lnSpcPts) / 100) * ptToPx * fontScale;
      if (lhp >= 6 && lhp <= 220) lineHeightPx = Math.round(lhp * 10) / 10;
    }

    const marginLeft =
      pPr?.attrs.marL && Number(pPr.attrs.marL) > 0
        ? Math.round(Number(pPr.attrs.marL) * scaleEmuX * 10) / 10
        : undefined;
    const indent =
      pPr?.attrs.indent && Number(pPr.attrs.indent) !== 0
        ? Math.round(Number(pPr.attrs.indent) * scaleEmuX * 10) / 10
        : undefined;

    const pDefRPr = findChild(pPr, 'defRPr');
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
        const baseSz = rawSz
          ? (Number(rawSz) / 100) * ptToPx
          : lvlDef?.fontSize ?? phDefault?.fontSize ?? 14 * ptToPx;
        const fontSize = Math.max(5.5, Math.round(baseSz * fontScale * 10) / 10);

        const boldAttr = rPr?.attrs.b ?? pDefRPr?.attrs.b;
        const bold =
          boldAttr !== undefined
            ? boldAttr === '1' || boldAttr === 'true'
            : lvlDef?.bold ?? phDefault?.bold ?? false;

        const italicAttr = rPr?.attrs.i ?? pDefRPr?.attrs.i;
        const italic = italicAttr === '1' || italicAttr === 'true';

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

        const eaFont = findChild(rPr, 'ea')?.attrs.typeface;
        const ltFont = findChild(rPr, 'latin')?.attrs.typeface;
        const fontFamily = resolveFontName(eaFont || ltFont, theme);

        const rawSpc = rPr?.attrs.spc ?? pDefRPr?.attrs.spc;
        const letterSpacing =
          rawSpc && Number(rawSpc) !== 0
            ? Math.round(((Number(rawSpc) / 100) * ptToPx) * 100) / 100
            : undefined;

        if (firstFontSize === undefined) firstFontSize = fontSize;
        if (firstBold === undefined) firstBold = bold;
        if (firstColor === undefined) firstColor = color;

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
          href: link.href,
          slideJumpIndex: link.slideJumpIndex,
        });
        lineText += txt;
      } else if (child.local === 'br') {
        runs.push({ text: '\n' });
        lineText += '\n';
      }
    }

    if (runs.length > 0 || paragraphs.length > 0) {
      paragraphs.push({
        runs,
        align,
        bullet: runs.length > 0 ? bullet : undefined,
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
  };
}

// ============================================================================
// Placeholder Map Extraction from SlideLayout / SlideMaster
// ============================================================================
function extractPlaceholdersFromTree(
  tree: XmlNode | undefined,
  theme: ThemeContext,
  baseTransform: AffineTransform,
  ptToPx: number,
): Map<string, PlaceholderDefault> {
  const map = new Map<string, PlaceholderDefault>();
  if (!tree) return map;
  const cSld = findChild(tree, 'cSld') ?? tree;
  const spTree = findChild(cSld, 'spTree');
  if (!spTree) return map;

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
    const lvl1 = findChild(lstStyle, 'lvl1pPr');
    const defRPr = findChild(lvl1, 'defRPr');

    const def: PlaceholderDefault = {
      x: off?.attrs.x !== undefined ? baseTransform.originX + Number(off.attrs.x) * baseTransform.scaleX : undefined,
      y: off?.attrs.y !== undefined ? baseTransform.originY + Number(off.attrs.y) * baseTransform.scaleY : undefined,
      w: ext?.attrs.cx !== undefined ? Number(ext.attrs.cx) * baseTransform.scaleX : undefined,
      h: ext?.attrs.cy !== undefined ? Number(ext.attrs.cy) * baseTransform.scaleY : undefined,
      fontSize: defRPr?.attrs.sz ? (Number(defRPr.attrs.sz) / 100) * ptToPx : undefined,
      bold: defRPr?.attrs.b === '1' || defRPr?.attrs.b === 'true' ? true : undefined,
      color: resolveColorNode(findChild(defRPr, 'solidFill'), theme),
      align: parseAlign(lvl1?.attrs.algn),
      valign: parseValign(bodyPr?.attrs.anchor),
      bgColor: resolveColorNode(findChild(spPr, 'solidFill'), theme),
      bgGradient: parseGradientFill(findChild(spPr, 'gradFill'), theme),
    };

    if (phIdx) map.set(`idx:${phIdx}`, def);
    if (phType) map.set(`type:${phType}`, def);
  }

  // Also read slideMaster txStyles (titleStyle / bodyStyle)
  const txStyles = findChild(tree, 'txStyles');
  if (txStyles) {
    const applyTxStyle = (styleName: string, phTypes: string[]) => {
      const styleNode = findChild(txStyles, styleName);
      const lvl1 = findChild(styleNode, 'lvl1pPr');
      const defRPr = findChild(lvl1, 'defRPr');
      if (!lvl1 && !defRPr) return;
      const fontSize = defRPr?.attrs.sz ? (Number(defRPr.attrs.sz) / 100) * ptToPx : undefined;
      const bold = defRPr?.attrs.b === '1' || defRPr?.attrs.b === 'true' ? true : undefined;
      const color = resolveColorNode(findChild(defRPr, 'solidFill'), theme);
      const align = parseAlign(lvl1?.attrs.algn);
      for (const pt of phTypes) {
        const key = `type:${pt}`;
        const existing = map.get(key) ?? {};
        map.set(key, {
          ...existing,
          fontSize: existing.fontSize ?? fontSize,
          bold: existing.bold ?? bold,
          color: existing.color ?? color,
          align: existing.align ?? align,
        });
      }
    };
    applyTxStyle('titleStyle', ['title', 'ctrTitle']);
    applyTxStyle('bodyStyle', ['body', 'subTitle', 'obj']);
  }

  return map;
}

function mergePlaceholderMaps(
  masterMap: Map<string, PlaceholderDefault>,
  layoutMap: Map<string, PlaceholderDefault>,
): Map<string, PlaceholderDefault> {
  const merged = new Map<string, PlaceholderDefault>();
  const keys = new Set([...masterMap.keys(), ...layoutMap.keys()]);
  for (const k of keys) {
    const m = masterMap.get(k);
    const l = layoutMap.get(k);
    merged.set(k, {
      x: l?.x ?? m?.x,
      y: l?.y ?? m?.y,
      w: l?.w ?? m?.w,
      h: l?.h ?? m?.h,
      fontSize: l?.fontSize ?? m?.fontSize,
      bold: l?.bold ?? m?.bold,
      color: l?.color ?? m?.color,
      align: l?.align ?? m?.align,
      valign: l?.valign ?? m?.valign,
      bgColor: l?.bgColor ?? m?.bgColor,
      bgGradient: l?.bgGradient ?? m?.bgGradient,
      borderColor: l?.borderColor ?? m?.borderColor,
      borderWidth: l?.borderWidth ?? m?.borderWidth,
    });
  }
  return merged;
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

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw Object.assign(
      new Error('无法解析 .pptx 演示文稿，请确认文件未损坏、未设置打开密码或未被本地安全软件加密'),
      { statusCode: 400 },
    );
  }

  // 1. Read presentation.xml for exact slide aspect ratio & slide order
  let slideCx = 12_192_000; // Default 16:9 widescreen (13.333 in)
  let slideCy = 6_858_000;  // 7.5 in
  const slidePaths: string[] = [];

  const presEntry = zip.file('ppt/presentation.xml');
  if (presEntry) {
    const presTree = parseXmlTree(await presEntry.async('string'));
    const sldSz = findFirstDesc(presTree, 'sldSz');
    if (sldSz?.attrs.cx && sldSz?.attrs.cy) {
      const cx = Number(sldSz.attrs.cx);
      const cy = Number(sldSz.attrs.cy);
      if (cx > 0 && cy > 0) {
        slideCx = cx;
        slideCy = cy;
      }
    }
    const presRels = await readRelsMap(zip, 'ppt/presentation.xml');
    const sldIdLst = findFirstDesc(presTree, 'sldIdLst');
    for (const sldId of findChildren(sldIdLst, 'sldId')) {
      const rid = sldId.attrs['r:id'] ?? sldId.attrs.id;
      const target = rid ? presRels.get(rid)?.target : undefined;
      if (target && zip.file(target)) {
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

  const STAGE_W = 960;
  const STAGE_H = Math.max(360, Math.min(960, Math.round(STAGE_W * (slideCy / slideCx))));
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
  const mediaAssetCache = new Map<string, StoredMediaAsset | null>();
  const slidePathToIndex = new Map<string, number>();
  slidePaths.forEach((sp, i) => slidePathToIndex.set(sp, i));

  const loadXmlCached = async (p: string): Promise<XmlNode | undefined> => {
    if (xmlCache.has(p)) return xmlCache.get(p);
    const f = zip.file(p);
    if (!f) return undefined;
    const parsed = parseXmlTree(await f.async('string'));
    xmlCache.set(p, parsed);
    return parsed;
  };

  const loadRelsCached = async (p: string) => {
    if (relsCache.has(p)) return relsCache.get(p)!;
    const m = await readRelsMap(zip, p);
    relsCache.set(p, m);
    return m;
  };

  const loadThemeCached = async (themePath: string, clrMapNode?: XmlNode): Promise<ThemeContext> => {
    let base = themeCache.get(themePath);
    if (!base) {
      base = await parseThemeFromZip(zip, themePath);
      themeCache.set(themePath, base);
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
    if (mediaAssetCache.has(rel.target)) return mediaAssetCache.get(rel.target)!;

    const entry = zip.file(rel.target);
    if (!entry) {
      mediaAssetCache.set(rel.target, null);
      return null;
    }
    const mimeType = guessImageMime(rel.target);
    // Skip non-browser EMF/WMF metafiles cleanly
    if (mimeType === 'application/octet-stream') {
      mediaAssetCache.set(rel.target, null);
      return null;
    }
    try {
      const buf = await entry.async('nodebuffer');
      const stored = await storeMediaAsset({ buffer: buf, mimeType });
      mediaAssetCache.set(rel.target, stored);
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
      mediaAssetCache.set(rel.target, null);
      return null;
    }
  };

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
      const rId = findChild(blipFill, 'blip')?.attrs['r:embed'] ?? findChild(blipFill, 'blip')?.attrs.embed;
      const asset = await resolveMediaAsset(partPath, rId);
      if (asset) return { imageUrl: asset.url ?? `/api/assets/${asset.id}` };
    }
    const bgRef = findChild(bg, 'bgRef');
    if (bgRef) {
      const refCol = resolveColorNode(bgRef, theme);
      if (refCol) return { color: refCol };
    }
    return {};
  };

  // Recursive parser for spTree / grpSp in exact document Z-order
  const parseContainerNodes = async (opts: {
    container: XmlNode;
    partPath: string;
    theme: ThemeContext;
    transform: AffineTransform;
    slideIndex: number;
    darkSlideBg: boolean;
    placeholders: Map<string, PlaceholderDefault>;
    isMasterOrLayout: boolean;
    out: SlideElementData[];
  }): Promise<void> => {
    const {
      container,
      partPath,
      theme,
      transform,
      slideIndex,
      darkSlideBg,
      placeholders,
      isMasterOrLayout,
      out,
    } = opts;

    const partRels = await loadRelsCached(partPath);
    const effectiveChildren = expandAlternateContent(container.children);

    for (const child of effectiveChildren) {
      // 1. Nested Group Shape (<p:grpSp>) with accurate affine coordinate remapping
      if (child.local === 'grpSp') {
        const grpSpPr = findChild(child, 'grpSpPr');
        const xfrm = findChild(grpSpPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        const chOff = findChild(xfrm, 'chOff');
        const chExt = findChild(xfrm, 'chExt');

        let nextTransform = transform;
        if (off && ext && chOff && chExt) {
          const gw = Number(ext.attrs.cx ?? 0);
          const gh = Number(ext.attrs.cy ?? 0);
          const cw = Number(chExt.attrs.cx ?? 0);
          const ch = Number(chExt.attrs.cy ?? 0);
          if (gw > 0 && gh > 0 && cw > 0 && ch > 0) {
            const gx = Number(off.attrs.x ?? 0);
            const gy = Number(off.attrs.y ?? 0);
            const cx0 = Number(chOff.attrs.x ?? 0);
            const cy0 = Number(chOff.attrs.y ?? 0);
            const ratioX = gw / cw;
            const ratioY = gh / ch;
            const newScaleX = transform.scaleX * ratioX;
            const newScaleY = transform.scaleY * ratioY;
            nextTransform = {
              originX: transform.originX + gx * transform.scaleX - cx0 * newScaleX,
              originY: transform.originY + gy * transform.scaleY - cy0 * newScaleY,
              scaleX: newScaleX,
              scaleY: newScaleY,
            };
          }
        }
        await parseContainerNodes({ ...opts, container: child, transform: nextTransform });
        continue;
      }

      // 2. Embedded Picture (<p:pic>) with OOXML srcRect crop + click hyperlinks
      if (child.local === 'pic') {
        const spPr = findChild(child, 'spPr');
        const xfrm = findChild(spPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        if (!off || !ext) continue;

        const blipFill = findChild(child, 'blipFill');
        const blip = findChild(blipFill, 'blip');
        const rId = blip?.attrs['r:embed'] ?? blip?.attrs.embed;
        const asset = await resolveMediaAsset(partPath, rId);
        if (!asset) continue;

        const picCNvPr = findChild(findChild(child, 'nvPicPr'), 'cNvPr');
        const picLink = resolveHyperlink(findChild(picCNvPr, 'hlinkClick'), partRels, slidePathToIndex);

        const x = Math.round((transform.originX + Number(off.attrs.x ?? 0) * transform.scaleX) * 10) / 10;
        const y = Math.round((transform.originY + Number(off.attrs.y ?? 0) * transform.scaleY) * 10) / 10;
        const w = Math.max(4, Math.round(Number(ext.attrs.cx ?? 0) * transform.scaleX * 10) / 10);
        const h = Math.max(4, Math.round(Number(ext.attrs.cy ?? 0) * transform.scaleY * 10) / 10);
        const prst = findChild(spPr, 'prstGeom')?.attrs.prst;
        const shapeKind = mapPresetGeometry(prst);
        const rotation = xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined;
        const ln = findChild(spPr, 'ln');
        const hasNoLine = Boolean(findChild(ln, 'noFill'));
        const borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        const borderWidth = borderColor
          ? Math.max(0.5, Math.round(Number(ln?.attrs.w ?? 12700) * transform.scaleX * 10) / 10)
          : undefined;
        const imageCrop = parseImageCrop(blipFill);

        out.push({
          id: `el_img_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
          type: 'image',
          x,
          y,
          w,
          h,
          content: '',
          shapeKind,
          borderRadius: shapeKind === 'ellipse' ? 9999 : shapeKind === 'roundRect' ? Math.round(Math.min(w, h) * 0.12) : undefined,
          borderColor,
          borderWidth,
          shadow: parseOuterShadow(findChild(spPr, 'effectLst'), theme, transform.scaleX),
          rotation,
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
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
        const spPr = findChild(child, 'spPr');
        const styleNode = findChild(child, 'style');
        const xfrm = findChild(spPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        if (!off || !ext) continue;

        const ln = findChild(spPr, 'ln');
        const hasNoLine = Boolean(findChild(ln, 'noFill'));
        let borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        if (!borderColor && !hasNoLine) {
          const lnRef = findChild(styleNode, 'lnRef');
          if (lnRef && lnRef.attrs.idx !== '0') {
            borderColor = resolveColorNode(lnRef, theme);
          }
        }
        if (!borderColor) borderColor = '#94A3B8';

        const x = Math.round((transform.originX + Number(off.attrs.x ?? 0) * transform.scaleX) * 10) / 10;
        const y = Math.round((transform.originY + Number(off.attrs.y ?? 0) * transform.scaleY) * 10) / 10;
        const w = Math.round(Number(ext.attrs.cx ?? 0) * transform.scaleX * 10) / 10;
        const h = Math.round(Number(ext.attrs.cy ?? 0) * transform.scaleY * 10) / 10;
        const borderWidth = Math.max(0.5, Math.round(Number(ln?.attrs.w ?? 12700) * transform.scaleX * 10) / 10);
        const borderDash = parseBorderDash(findChild(ln, 'prstDash')?.attrs.val);
        const headType = findChild(ln, 'headEnd')?.attrs.type;
        const tailType = findChild(ln, 'tailEnd')?.attrs.type;
        const lineStartArrow = Boolean(headType && headType !== 'none');
        const lineEndArrow = Boolean(tailType && tailType !== 'none');
        const rotation = xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined;

        out.push({
          id: `el_ln_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
          type: 'line',
          shapeKind: 'line',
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
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
          fromMaster: isMasterOrLayout || undefined,
        });
        continue;
      }

      // 4. Graphic Frames: Native PowerPoint Charts (<c:chart>) & Tables (<a:tbl>)
      if (child.local === 'graphicFrame') {
        const xfrm = findChild(child, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');
        const x = off?.attrs.x ? Math.round((transform.originX + Number(off.attrs.x) * transform.scaleX) * 10) / 10 : 48;
        const y = off?.attrs.y ? Math.round((transform.originY + Number(off.attrs.y) * transform.scaleY) * 10) / 10 : 110;
        const w = ext?.attrs.cx ? Math.max(80, Math.round(Number(ext.attrs.cx) * transform.scaleX * 10) / 10) : 864;
        const h = ext?.attrs.cy ? Math.max(60, Math.round(Number(ext.attrs.cy) * transform.scaleY * 10) / 10) : 260;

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

        // 4B. Native Table (<a:tbl>) with exact per-side borders, margins & merges
        const tbl = findFirstDesc(child, 'tbl');
        if (!tbl) continue;

        const tblPr = findChild(tbl, 'tblPr');
        const firstRowAccent = tblPr?.attrs.firstRow === '1';
        const bandRow = tblPr?.attrs.bandRow === '1';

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
          return findChildren(tr, 'tc').map((tc) => {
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

            let cellBg = resolveColorNode(findChild(tcPr, 'solidFill'), theme);
            if (!cellBg && firstRowAccent && rIdx === 0) {
              cellBg = `#${theme.colors.accent1 ?? '2563EB'}`;
            } else if (!cellBg && bandRow && rIdx > 0 && rIdx % 2 === 1) {
              cellBg = '#F8FAFC';
            }

            const borderTop = parseTableBorderSide(findChild(tcPr, 'lnT'), theme, transform.scaleY);
            const borderRight = parseTableBorderSide(findChild(tcPr, 'lnR'), theme, transform.scaleX);
            const borderBottom = parseTableBorderSide(findChild(tcPr, 'lnB'), theme, transform.scaleY);
            const borderLeft = parseTableBorderSide(findChild(tcPr, 'lnL'), theme, transform.scaleX);

            const cellBorder =
              borderBottom?.color ??
              borderRight?.color ??
              borderTop?.color ??
              borderLeft?.color ??
              '#CBD5E1';

            const marL = tcPr?.attrs.marL !== undefined ? Number(tcPr.attrs.marL) : 91440;
            const marR = tcPr?.attrs.marR !== undefined ? Number(tcPr.attrs.marR) : 91440;
            const marT = tcPr?.attrs.marT !== undefined ? Number(tcPr.attrs.marT) : 45720;
            const marB = tcPr?.attrs.marB !== undefined ? Number(tcPr.attrs.marB) : 45720;
            const cellPadding: [number, number, number, number] = [
              Math.max(0, Math.round(marT * transform.scaleY * 10) / 10),
              Math.max(0, Math.round(marR * transform.scaleX * 10) / 10),
              Math.max(0, Math.round(marB * transform.scaleY * 10) / 10),
              Math.max(0, Math.round(marL * transform.scaleX * 10) / 10),
            ];

            const cellDark = isDarkColor(cellBg);
            const txBody = findChild(tc, 'txBody');
            const extracted = txBody
              ? extractRichTextBody({
                  txBody,
                  theme,
                  ptToPx,
                  scaleEmuX: transform.scaleX,
                  scaleEmuY: transform.scaleY,
                  slideIndex,
                  defaultTextColor: cellDark ? '#FFFFFF' : '#0F172A',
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

        // Infer missing rowSpan when vertical merges only specify vMerge on continuation cells
        for (let r = 0; r < rows.length; r++) {
          for (let c = 0; c < rows[r].length; c++) {
            const cell = rows[r][c];
            if (cell.hidden || cell.rowSpan) continue;
            let span = 1;
            while (r + span < rows.length && rawCellsMeta[r + span]?.[c]?.vMerge) {
              span++;
            }
            if (span > 1) cell.rowSpan = span;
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
        const cNvPr = findChild(nvSpPr, 'cNvPr');
        const shapeLink = resolveHyperlink(findChild(cNvPr, 'hlinkClick'), partRels, slidePathToIndex);
        const ph = findFirstDesc(nvSpPr, 'ph');
        const phType = ph?.attrs.type ?? '';
        const phIdx = ph?.attrs.idx ?? '';

        // Skip master/layout placeholder prompts ("Click to add title", etc.)
        if (isMasterOrLayout && ph) continue;

        const phDefault =
          (phIdx ? placeholders.get(`idx:${phIdx}`) : undefined) ??
          (phType ? placeholders.get(`type:${phType}`) : undefined);

        const spPr = findChild(child, 'spPr');
        const styleNode = findChild(child, 'style');
        const xfrm = findChild(spPr, 'xfrm');
        const off = findChild(xfrm, 'off');
        const ext = findChild(xfrm, 'ext');

        const rawX = off?.attrs.x !== undefined ? transform.originX + Number(off.attrs.x) * transform.scaleX : phDefault?.x;
        const rawY = off?.attrs.y !== undefined ? transform.originY + Number(off.attrs.y) * transform.scaleY : phDefault?.y;
        const rawW = ext?.attrs.cx !== undefined ? Number(ext.attrs.cx) * transform.scaleX : phDefault?.w;
        const rawH = ext?.attrs.cy !== undefined ? Number(ext.attrs.cy) * transform.scaleY : phDefault?.h;

        if (rawX === undefined || rawY === undefined || rawW === undefined || rawH === undefined) {
          continue;
        }

        const x = Math.round(rawX * 10) / 10;
        const y = Math.round(rawY * 10) / 10;
        const w = Math.max(0, Math.round(rawW * 10) / 10);
        const h = Math.max(0, Math.round(rawH * 10) / 10);

        const prstGeom = findChild(spPr, 'prstGeom');
        const prst = prstGeom?.attrs.prst;
        const customGeom = !prst ? parseCustomGeometry(spPr) : undefined;
        const shapeKind: SlideShapeKind = customGeom ? 'custom' : mapPresetGeometry(prst);

        // Fill resolution: explicit spPr -> style/fillRef -> placeholder default
        const hasNoFill = Boolean(findChild(spPr, 'noFill'));
        let bgColor = !hasNoFill ? resolveColorNode(findChild(spPr, 'solidFill'), theme) : undefined;
        let bgGradient = !hasNoFill ? parseGradientFill(findChild(spPr, 'gradFill'), theme) : undefined;
        let imageAsset: StoredMediaAsset | null = null;
        if (!hasNoFill && !bgColor && !bgGradient) {
          const blipFill = findChild(spPr, 'blipFill');
          const rId = findChild(blipFill, 'blip')?.attrs['r:embed'] ?? findChild(blipFill, 'blip')?.attrs.embed;
          if (rId) imageAsset = await resolveMediaAsset(partPath, rId);
        }
        if (!hasNoFill && !bgColor && !bgGradient && !imageAsset) {
          const fillRef = findChild(styleNode, 'fillRef');
          if (fillRef && fillRef.attrs.idx && fillRef.attrs.idx !== '0') {
            bgColor = resolveColorNode(fillRef, theme);
          } else if (phDefault) {
            bgColor = phDefault.bgColor;
            bgGradient = phDefault.bgGradient;
          }
        }

        // Border / stroke resolution: explicit <a:ln> -> style/lnRef
        const ln = findChild(spPr, 'ln');
        const hasNoLine = Boolean(findChild(ln, 'noFill')) || ln?.attrs.w === '0';
        let borderColor = !hasNoLine ? resolveColorNode(findChild(ln, 'solidFill'), theme) : undefined;
        if (!borderColor && !hasNoLine) {
          const lnRef = findChild(styleNode, 'lnRef');
          if (lnRef && lnRef.attrs.idx && lnRef.attrs.idx !== '0') {
            borderColor = resolveColorNode(lnRef, theme);
          }
        }
        const borderWidth = borderColor
          ? Math.max(0.5, Math.round(Number(ln?.attrs.w ?? 12700) * transform.scaleX * 10) / 10)
          : undefined;
        const borderDash = borderColor ? parseBorderDash(findChild(ln, 'prstDash')?.attrs.val) : undefined;

        // Exact rounded corner radius from <a:avLst><a:gd name="adj" fmla="val ..."/>
        let borderRadius: number | undefined;
        if (shapeKind === 'ellipse') {
          borderRadius = 9999;
        } else if (shapeKind === 'roundRect') {
          const gd = findChildren(findChild(prstGeom, 'avLst'), 'gd').find(
            (g) => !g.attrs.name || g.attrs.name === 'adj' || g.attrs.name === 'adj1',
          );
          const adjMatch = gd?.attrs.fmla?.match(/val\s+(\d+)/);
          const adjRatio = adjMatch ? Math.min(0.5, Number(adjMatch[1]) / 100000) : 0.1667;
          borderRadius = Math.round(Math.min(w, h) * adjRatio * 10) / 10;
        }

        const shadow = parseOuterShadow(findChild(spPr, 'effectLst'), theme, transform.scaleX);
        const rotation = xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 10) / 10 : undefined;

        // Handle line-like <p:sp prst="line">
        if (shapeKind === 'line') {
          if (!borderColor && !bgColor) continue;
          const headType = findChild(ln, 'headEnd')?.attrs.type;
          const tailType = findChild(ln, 'tailEnd')?.attrs.type;
          out.push({
            id: `el_sp_ln_${slideIndex}_${out.length}_${crypto.randomBytes(2).toString('hex')}`,
            type: 'line',
            shapeKind: 'line',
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
            flipH: xfrm?.attrs.flipH === '1' || undefined,
            flipV: xfrm?.attrs.flipV === '1' || undefined,
            fromMaster: isMasterOrLayout || undefined,
          });
          continue;
        }

        // Rich text extraction
        const fontRefColor = resolveColorNode(findChild(styleNode, 'fontRef'), theme);
        const containerDark = bgColor ? isDarkColor(bgColor) : darkSlideBg;
        const defaultTextColor = fontRefColor ?? (containerDark ? '#F8FAFC' : '#0F172A');

        const txBody = findChild(child, 'txBody');
        const extracted = txBody
          ? extractRichTextBody({
              txBody,
              theme,
              ptToPx,
              scaleEmuX: transform.scaleX,
              scaleEmuY: transform.scaleY,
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
          bold: extracted?.dominantBold || undefined,
          align: extracted?.dominantAlign,
          valign: extracted?.valign,
          padding: extracted?.padding,
          noWrap: extracted?.noWrap || undefined,
          shapeKind,
          borderColor,
          borderWidth,
          borderDash,
          borderRadius,
          shadow,
          rotation,
          flipH: xfrm?.attrs.flipH === '1' || undefined,
          flipV: xfrm?.attrs.flipV === '1' || undefined,
          customSvgPath: customGeom?.d,
          customSvgViewBox: customGeom?.viewBox,
          imageAssetId: imageAsset?.id,
          imageUrl: imageAsset ? imageAsset.url ?? `/api/assets/${imageAsset.id}` : undefined,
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
    const theme = await loadThemeCached(themePath, clrMapNode);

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
    const darkSlideBg = isDarkColor(finalBgColor);

    // Placeholder geometry & style inheritance map
    const masterPh = extractPlaceholdersFromTree(masterTree, theme, baseTransform, ptToPx);
    const layoutPh = extractPlaceholdersFromTree(layoutTree, theme, baseTransform, ptToPx);
    const placeholders = mergePlaceholderMaps(masterPh, layoutPh);

    // Collect elements in exact painter's Z-order: Master decor -> Layout decor -> Slide content
    const elements: SlideElementData[] = [];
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
          isMasterOrLayout: true,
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
          isMasterOrLayout: true,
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
        isMasterOrLayout: false,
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

    model.addSlide(
      {
        title: slideTitle || `第 ${idx + 1} 页`,
        background: finalBgColor,
        backgroundGradient: finalBgGradient,
        backgroundImageUrl: finalBgImageUrl,
        slideWidth: STAGE_W,
        slideHeight: STAGE_H,
        notes,
        elements,
      },
      idx,
      'system-import',
    );
    totalElements += elements.length;
  }

  return `${slidePaths.length} 页幻灯片（${STAGE_W}×${STAGE_H}），高保真导入 ${totalElements} 个矢量/图文元素`;
}
