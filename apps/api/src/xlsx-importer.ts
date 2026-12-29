import crypto from 'node:crypto';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import * as Y from 'yjs';
import {
  type SheetCellData,
  type SheetChartConfig,
  type SheetChartSeriesSpec,
  type SheetChartType,
  type SheetColumnData,
  type SheetDefinedName,
  type SheetRowData,
  type WorkbookResourceEntry,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import type { StoreMediaAssetFn } from './pptx-importer.js';

// ============================================================================
// Lightweight XML Tree Helpers (saxes — ISC License, preserves whitespace)
// ============================================================================
interface XmlNode {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
}

function localName(tag: string): string {
  const idx = tag.indexOf(':');
  return idx >= 0 ? tag.slice(idx + 1) : tag;
}

function parseXmlTree(xml: string): XmlNode {
  const root: XmlNode = { name: '#root', attrs: {}, children: [], text: '' };
  const stack: XmlNode[] = [root];
  const parser = new SaxesParser({ xmlns: false });
  parser.on('opentag', (tag) => {
    const attrs: Record<string, string> = {};
    for (const [k, v] of Object.entries(tag.attributes)) {
      const val = typeof v === 'string' ? v : String(v);
      attrs[k] = val;
      const ln = localName(k);
      if (ln !== k && attrs[ln] === undefined) attrs[ln] = val;
    }
    const node: XmlNode = { name: localName(tag.name), attrs, children: [], text: '' };
    stack[stack.length - 1].children.push(node);
    stack.push(node);
  });
  parser.on('text', (txt) => {
    stack[stack.length - 1].text += txt;
  });
  parser.on('cdata', (txt) => {
    stack[stack.length - 1].text += txt;
  });
  parser.on('closetag', () => {
    if (stack.length > 1) stack.pop();
  });
  parser.on('error', () => {
    // Ignore minor non-fatal quirks in third-party ERP/WPS spreadsheets
  });
  parser.write(xml).close();
  return root;
}

function findChild(node: XmlNode | undefined, name: string): XmlNode | undefined {
  return node?.children.find((c) => c.name === name);
}

function findChildren(node: XmlNode | undefined, name: string): XmlNode[] {
  if (!node) return [];
  return node.children.filter((c) => c.name === name);
}

function findDesc(node: XmlNode | undefined, name: string): XmlNode | undefined {
  if (!node) return undefined;
  for (const c of node.children) {
    if (c.name === name) return c;
    const hit = findDesc(c, name);
    if (hit) return hit;
  }
  return undefined;
}

function findAllDesc(node: XmlNode | undefined, name: string, out: XmlNode[] = []): XmlNode[] {
  if (!node) return out;
  for (const c of node.children) {
    if (c.name === name) out.push(c);
    findAllDesc(c, name, out);
  }
  return out;
}

function decodeOoxmlUnicodeEscapes(raw: string): string {
  if (!raw || !raw.includes('_x')) return raw;
  return raw.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex: string) => {
    const code = parseInt(hex, 16);
    if (!Number.isFinite(code)) return _;
    if (code === 0x000d) return '\r';
    if (code === 0x000a) return '\n';
    if (code === 0x0009) return '\t';
    if (code >= 0x20) return String.fromCharCode(code);
    return '';
  });
}

function collectText(node: XmlNode | undefined): string {
  if (!node) return '';
  if (node.name === 'rPh') return '';
  let out = node.text;
  for (const c of node.children) {
    out += collectText(c);
  }
  return decodeOoxmlUnicodeEscapes(out);
}

function normalizeZipEntryPath(p: string): string {
  let clean = p.replace(/\\/g, '/');
  try {
    clean = decodeURIComponent(clean);
  } catch {
    // keep raw if malformed percent-encoding
  }
  return clean.replace(/^\/+/, '');
}

async function readZipText(zip: JSZip, target: string): Promise<string | undefined> {
  const normalized = normalizeZipEntryPath(target);
  const exact = zip.file(normalized);
  if (exact) return exact.async('text');
  const lower = normalized.toLowerCase();
  const key = Object.keys(zip.files).find(
    (k) => k.replace(/\\/g, '/').toLowerCase() === lower && !zip.files[k].dir,
  );
  return key ? zip.file(key)!.async('text') : undefined;
}

async function readZipBuffer(zip: JSZip, target: string): Promise<Buffer | undefined> {
  const normalized = normalizeZipEntryPath(target);
  const exact = zip.file(normalized);
  if (exact) return exact.async('nodebuffer');
  const lower = normalized.toLowerCase();
  const key = Object.keys(zip.files).find(
    (k) => k.replace(/\\/g, '/').toLowerCase() === lower && !zip.files[k].dir,
  );
  return key ? zip.file(key)!.async('nodebuffer') : undefined;
}

function resolveZipRelPath(basePart: string, relTarget: string): string {
  let normTarget = relTarget.replace(/\\/g, '/');
  try {
    normTarget = decodeURIComponent(normTarget);
  } catch {
    // keep raw
  }
  if (normTarget.startsWith('/')) return normTarget.replace(/^\/+/, '');
  const parts = basePart.replace(/\\/g, '/').split('/');
  parts.pop();
  for (const seg of normTarget.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

interface RelEntry {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

async function readRels(zip: JSZip, partPath: string): Promise<Map<string, RelEntry>> {
  const map = new Map<string, RelEntry>();
  const slash = partPath.lastIndexOf('/');
  const relsPath =
    slash >= 0
      ? `${partPath.slice(0, slash)}/_rels/${partPath.slice(slash + 1)}.rels`
      : `_rels/${partPath}.rels`;
  const xml = await readZipText(zip, relsPath);
  if (!xml) return map;
  const tree = parseXmlTree(xml);
  for (const rel of findAllDesc(tree, 'Relationship')) {
    const id = rel.attrs.Id;
    const rawTarget = rel.attrs.Target ?? '';
    const external = rel.attrs.TargetMode?.toLowerCase() === 'external';
    if (!id) continue;
    map.set(id, {
      id,
      type: rel.attrs.Type ?? '',
      target: external ? rawTarget : resolveZipRelPath(partPath, rawTarget),
      external,
    });
  }
  return map;
}

// ============================================================================
// Coordinate & Range Helpers
// ============================================================================
function colLettersToIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n - 1;
}

function indexToColLetters(idx: number): string {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = ref.trim().toUpperCase().match(/^\$?([A-Z]{1,3})\$?(\d+)$/);
  if (!m) return null;
  const col = colLettersToIndex(m[1]);
  const row = Number(m[2]) - 1;
  if (row < 0 || col < 0 || row > 1_048_575 || col > 16_383) return null;
  return { row, col };
}

interface CellRange {
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
}

function parseRangeRef(ref: string): CellRange | null {
  const cleaned = ref.trim().replace(/^'[^']*'!|^[^!]+!/, '');
  const parts = cleaned.split(':');
  const a = parseCellRef(parts[0]);
  if (!a) return null;
  const b = parts[1] ? parseCellRef(parts[1]) : a;
  if (!b) return null;
  return {
    startRow: Math.min(a.row, b.row),
    endRow: Math.max(a.row, b.row),
    startCol: Math.min(a.col, b.col),
    endCol: Math.max(a.col, b.col),
  };
}

function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

// ============================================================================
// Color Engine: Theme (lt1/dk1/lt2/dk2 swapped per ECMA-376) + HLS Tint + Indexed
// ============================================================================
// ECMA-376 §18.8.27 standard 64-color palette
const DEFAULT_INDEXED_COLORS: string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

// Default Office 2013+ theme colors in SpreadsheetML index order
const DEFAULT_THEME_COLORS: string[] = [
  'FFFFFF', // 0 lt1
  '000000', // 1 dk1
  'E7E6E6', // 2 lt2
  '44546A', // 3 dk2
  '4472C4', // 4 accent1
  'ED7D31', // 5 accent2
  'A5A5A5', // 6 accent3
  'FFC000', // 7 accent4
  '5B9BD5', // 8 accent5
  '70AD47', // 9 accent6
  '0563C1', // 10 hlink
  '954F72', // 11 folHlink
];

const THEME_TAG_TO_INDEX: Record<string, number> = {
  lt1: 0,
  bg1: 0,
  dk1: 1,
  tx1: 1,
  lt2: 2,
  bg2: 2,
  dk2: 3,
  tx2: 3,
  accent1: 4,
  accent2: 5,
  accent3: 6,
  accent4: 7,
  accent5: 8,
  accent6: 9,
  hlink: 10,
  folHlink: 11,
};

interface ThemePalette {
  colors: string[]; // 12 entries (6-hex uppercase, no #)
  majorFont?: string;
  minorFont?: string;
  majorEaFont?: string;
  minorEaFont?: string;
}

function normalizeHex6(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const c = raw.trim().replace(/^#/, '');
  if (c.length === 8 && /^[0-9a-fA-F]{8}$/.test(c)) {
    // 00xxxxxx (especially 00000000 emitted by WPS/POI for unset/transparent fill) must NOT become solid black!
    if (c.slice(0, 2) === '00') return undefined;
    return c.slice(2).toUpperCase();
  }
  if (c.length === 6 && /^[0-9a-fA-F]{6}$/.test(c)) return c.toUpperCase();
  return undefined;
}

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function rgbToHex(r: number, g: number, b: number): string {
  return (
    clampByte(r).toString(16).padStart(2, '0') +
    clampByte(g).toString(16).padStart(2, '0') +
    clampByte(b).toString(16).padStart(2, '0')
  ).toUpperCase();
}

/** Exact ECMA-376 §18.8.19 HLS luminance tint algorithm used by Microsoft Excel */
function applyExcelTint(hex6: string, tint: number): string {
  if (!Number.isFinite(tint) || Math.abs(tint) < 0.0001) return hex6;
  const r = parseInt(hex6.slice(0, 2), 16) / 255;
  const g = parseInt(hex6.slice(2, 4), 16) / 255;
  const b = parseInt(hex6.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let l = (max + min) / 2;
  let h = 0;
  let s = 0;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  l = Math.max(0, Math.min(1, l));
  if (s === 0) return rgbToHex(l * 255, l * 255, l * 255);
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue2rgb = (t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  return rgbToHex(hue2rgb(h + 1 / 3) * 255, hue2rgb(h) * 255, hue2rgb(h - 1 / 3) * 255);
}

function blendHex(fgHex6: string, bgHex6: string, alpha: number): string {
  const a = Math.max(0, Math.min(1, alpha));
  const fr = parseInt(fgHex6.slice(0, 2), 16);
  const fg = parseInt(fgHex6.slice(2, 4), 16);
  const fb = parseInt(fgHex6.slice(4, 6), 16);
  const br = parseInt(bgHex6.slice(0, 2), 16);
  const bg = parseInt(bgHex6.slice(2, 4), 16);
  const bb = parseInt(bgHex6.slice(4, 6), 16);
  return rgbToHex(fr * a + br * (1 - a), fg * a + bg * (1 - a), fb * a + bb * (1 - a));
}

function parseTheme(xml: string | undefined): ThemePalette {
  const colors = [...DEFAULT_THEME_COLORS];
  const out: ThemePalette = { colors };
  if (!xml) return out;
  const tree = parseXmlTree(xml);
  const clrScheme = findDesc(tree, 'clrScheme');
  if (clrScheme) {
    for (const child of clrScheme.children) {
      const idx = THEME_TAG_TO_INDEX[child.name];
      if (idx === undefined) continue;
      const srgb = findChild(child, 'srgbClr');
      const sys = findChild(child, 'sysClr');
      const hex = normalizeHex6(srgb?.attrs.val ?? sys?.attrs.lastClr);
      if (hex) colors[idx] = hex;
    }
  }
  const fontScheme = findDesc(tree, 'fontScheme');
  if (fontScheme) {
    const readBucket = (bName: string) => {
      const b = findChild(fontScheme, bName);
      if (!b) return {};
      const latin = findChild(b, 'latin')?.attrs.typeface || undefined;
      const ea = findChild(b, 'ea')?.attrs.typeface || undefined;
      const hans = findChildren(b, 'font').find((f) => f.attrs.script === 'Hans')?.attrs.typeface;
      return { latin, ea: ea || hans };
    };
    const maj = readBucket('majorFont');
    const min = readBucket('minorFont');
    out.majorFont = maj.latin;
    out.majorEaFont = maj.ea;
    out.minorFont = min.latin;
    out.minorEaFont = min.ea;
  }
  return out;
}

interface ColorContext {
  theme: ThemePalette;
  indexed: string[];
}

function resolveSpreadsheetColor(node: XmlNode | undefined, ctx: ColorContext): string | undefined {
  if (!node) return undefined;
  if (node.attrs.auto === '1' || node.attrs.auto === 'true') return undefined;
  let hex: string | undefined;
  if (node.attrs.rgb) {
    hex = normalizeHex6(node.attrs.rgb);
  } else if (node.attrs.theme !== undefined) {
    const idx = Number(node.attrs.theme);
    if (Number.isInteger(idx) && idx >= 0 && idx < ctx.theme.colors.length) {
      hex = ctx.theme.colors[idx];
    }
  } else if (node.attrs.indexed !== undefined) {
    const idx = Number(node.attrs.indexed);
    // 64 = system foreground (auto), 65 = system background (auto), 81 = tooltip
    if (idx === 64 || idx === 65) return undefined;
    if (idx === 81) hex = 'FFFFE1';
    else if (Number.isInteger(idx) && idx >= 0 && idx < ctx.indexed.length) {
      hex = ctx.indexed[idx];
    }
  }
  if (!hex) return undefined;
  if (node.attrs.tint !== undefined) {
    const tint = Number(node.attrs.tint);
    if (Number.isFinite(tint)) hex = applyExcelTint(hex, tint);
  }
  return `#${hex}`;
}

/** Resolve DrawingML color container (<a:solidFill>, <a:ln>, etc.) for floating shapes */
function resolveDrawingColor(container: XmlNode | undefined, theme: ThemePalette): string | undefined {
  if (!container) return undefined;
  const srgb = findChild(container, 'srgbClr');
  const scheme = findChild(container, 'schemeClr');
  const sys = findChild(container, 'sysClr');
  const node = srgb ?? scheme ?? sys;
  if (!node) return undefined;
  let hex: string | undefined;
  if (srgb) hex = normalizeHex6(srgb.attrs.val);
  else if (sys) hex = normalizeHex6(sys.attrs.lastClr);
  else if (scheme) {
    const idx = THEME_TAG_TO_INDEX[scheme.attrs.val ?? ''];
    if (idx !== undefined) hex = theme.colors[idx];
  }
  if (!hex) return undefined;
  const tintNode = findChild(node, 'tint');
  if (tintNode) {
    const t = Number(tintNode.attrs.val ?? 100000) / 100000;
    hex = blendHex(hex, 'FFFFFF', t);
  }
  const shadeNode = findChild(node, 'shade');
  if (shadeNode) {
    const s = Number(shadeNode.attrs.val ?? 100000) / 100000;
    hex = blendHex(hex, '000000', s);
  }
  const lumMod = findChild(node, 'lumMod');
  const lumOff = findChild(node, 'lumOff');
  if (lumMod || lumOff) {
    const mod = lumMod ? Number(lumMod.attrs.val ?? 100000) / 100000 : 1;
    const off = lumOff ? Number(lumOff.attrs.val ?? 0) / 100000 : 0;
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    hex = rgbToHex(r * mod + 255 * off, g * mod + 255 * off, b * mod + 255 * off);
  }
  return `#${hex}`;
}

// ============================================================================
// Styles.xml Parser (numFmts, fonts, fills, borders, alignments, cellXfs, dxfs)
// ============================================================================
const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);("$"#,##0)',
  6: '"$"#,##0_);[Red]("$"#,##0)',
  7: '"$"#,##0.00_);("$"#,##0.00)',
  8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'yyyy/mm/dd',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'yyyy/mm/dd h:mm',
  // East-Asian (CJK) built-in date/time formats used by Chinese Windows Excel & WPS
  27: 'yyyy"年"m"月"',
  28: 'm"月"d"日"',
  29: 'm"月"d"日"',
  30: 'm-d-yy',
  31: 'yyyy"年"m"月"d"日"',
  32: 'h"时"mm"分"',
  33: 'h"时"mm"分"ss"秒"',
  34: '上午/下午h"时"mm"分"',
  35: '上午/下午h"时"mm"分"ss"秒"',
  36: 'yyyy"年"m"月"',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
  50: 'yyyy"年"m"月"',
  51: 'm"月"d"日"',
  52: 'yyyy"年"m"月"',
  53: 'm"月"d"日"',
  54: 'm"月"d"日"',
  55: '上午/下午h"时"mm"分"',
  56: '上午/下午h"时"mm"分"ss"秒"',
  57: 'yyyy"年"m"月"',
  58: 'm"月"d"日"',
};

function sanitizeNumFmt(code: string): string {
  return code
    // [$¥-804], [$$-409], [$€-2] -> "¥", "$", "€"
    .replace(/\[\$([^\]-]+)(?:-[^\]]*)?\]/g, (_, sym: string) => `"${sym.replace(/"/g, '')}"`)
    // Bare locale tags like [$-409], [$-F800], [$-804]
    .replace(/\[\$-[^\]]*\]/g, '')
    // Unescape simple escaped hyphens/slashes in dates (d\-mmm\-yy -> d-mmm-yy)
    .replace(/\\([-/:,])/g, '$1');
}

// Univer 1.6.3 exact BorderStyleTypes enum
const BORDER_STYLE_MAP: Record<string, number> = {
  none: 0,
  thin: 1,
  hair: 2,
  dotted: 3,
  dashed: 4,
  dashDot: 5,
  dashDotDot: 6,
  double: 7,
  medium: 8,
  mediumDashed: 9,
  mediumDashDot: 10,
  mediumDashDotDot: 11,
  slantDashDot: 12,
  thick: 13,
};

const PATTERN_DENSITY: Record<string, number> = {
  solid: 1,
  darkGray: 0.75,
  mediumGray: 0.5,
  lightGray: 0.25,
  gray125: 0.125,
  gray0625: 0.0625,
  darkHorizontal: 0.45,
  darkVertical: 0.45,
  darkDown: 0.45,
  darkUp: 0.45,
  darkGrid: 0.5,
  darkTrellis: 0.55,
  lightHorizontal: 0.2,
  lightVertical: 0.2,
  lightDown: 0.2,
  lightUp: 0.2,
  lightGrid: 0.25,
  lightTrellis: 0.3,
};

interface UniverBorderSide {
  s: number;
  cl: { rgb: string };
}

interface UniverBorderData {
  t?: UniverBorderSide;
  r?: UniverBorderSide;
  b?: UniverBorderSide;
  l?: UniverBorderSide;
  tl_br?: UniverBorderSide;
  bl_tr?: UniverBorderSide;
}

interface UniverStyle {
  ff?: string;
  fs?: number;
  it?: number;
  bl?: number;
  ul?: { s: number; t?: number };
  st?: { s: number };
  va?: number;
  cl?: { rgb: string };
  bg?: { rgb: string };
  bd?: UniverBorderData;
  ht?: number;
  vt?: number;
  tb?: number;
  stf?: number;
  tr?: { a?: number; v?: number };
  pd?: { t?: number; r?: number; b?: number; l?: number };
  n?: { pattern: string };
}

function parseBoolTag(parent: XmlNode | undefined, tagName: string): boolean | undefined {
  const child = findChild(parent, tagName);
  if (!child) return undefined;
  const v = child.attrs.val;
  if (v === '0' || v === 'false') return false;
  return true;
}

function parseFontNode(
  node: XmlNode | undefined,
  ctx: ColorContext,
  isDxf = false,
): Partial<UniverStyle> {
  if (!node) return {};
  const out: Partial<UniverStyle> = {};
  const b = parseBoolTag(node, 'b');
  if (b === true) out.bl = 1;
  else if (b === false && isDxf) out.bl = 0;

  const it = parseBoolTag(node, 'i');
  if (it === true) out.it = 1;
  else if (it === false && isDxf) out.it = 0;

  const st = parseBoolTag(node, 'strike');
  if (st === true) out.st = { s: 1 };
  else if (st === false && isDxf) out.st = { s: 0 };

  const u = findChild(node, 'u');
  if (u) {
    const uv = u.attrs.val;
    if (uv === 'none') {
      if (isDxf) out.ul = { s: 0 };
    } else if (uv === 'double') {
      // @univerjs/core TextDecoration.DOUBLE = 10
      out.ul = { s: 1, t: 10 };
    } else if (uv === 'doubleAccounting') {
      // @univerjs/core TextDecoration.DOUBLE_ACCOUNTING = 19
      out.ul = { s: 1, t: 19 };
    } else {
      out.ul = { s: 1 };
    }
  }

  const sz = findChild(node, 'sz')?.attrs.val;
  if (sz !== undefined) {
    const n = Number(sz);
    if (Number.isFinite(n) && n > 0) out.fs = Math.round(n * 2) / 2;
  }

  const name = findChild(node, 'name')?.attrs.val ?? findChild(node, 'rFont')?.attrs.val;
  const scheme = findChild(node, 'scheme')?.attrs.val;
  if (name) {
    out.ff = name;
  } else if (scheme === 'major' && ctx.theme.majorFont) {
    out.ff = ctx.theme.majorFont;
  } else if (scheme === 'minor' && ctx.theme.minorFont) {
    out.ff = ctx.theme.minorFont;
  }

  const cl = resolveSpreadsheetColor(findChild(node, 'color'), ctx);
  if (cl) out.cl = { rgb: cl };

  const va = findChild(node, 'vertAlign')?.attrs.val;
  if (va === 'subscript') out.va = 2;
  else if (va === 'superscript') out.va = 3;

  return out;
}

function parseFillNode(
  node: XmlNode | undefined,
  ctx: ColorContext,
  isDxf = false,
): string | undefined {
  if (!node) return undefined;
  const pf = findChild(node, 'patternFill');
  if (pf) {
    // OOXML ECMA-376 §18.8.14: inside <dxf> (tableStyles / conditional formatting), Excel omits
    // patternType on <patternFill> and writes the solid fill color directly into <bgColor>.
    const pType = pf.attrs.patternType ?? (isDxf ? 'solid' : '');
    if (!pType || pType === 'none') return undefined;
    const fg = resolveSpreadsheetColor(findChild(pf, 'fgColor'), ctx);
    const bg = resolveSpreadsheetColor(findChild(pf, 'bgColor'), ctx);
    if (pType === 'solid') {
      return isDxf ? (bg ?? fg) : (fg ?? bg);
    }
    const density = PATTERN_DENSITY[pType];
    if (density !== undefined) {
      if (!fg && !bg && pType === 'gray125') return '#DFDFDF';
      if (!fg && !bg) return undefined;
      return `#${blendHex((fg ?? '#000000').slice(1), (bg ?? '#FFFFFF').slice(1), density)}`;
    }
    return fg ?? bg;
  }
  const gf = findChild(node, 'gradientFill');
  if (gf) {
    const stops = findChildren(gf, 'stop');
    const c0 = resolveSpreadsheetColor(findChild(stops[0], 'color'), ctx);
    const c1 = resolveSpreadsheetColor(findChild(stops[stops.length - 1], 'color'), ctx);
    if (c0 && c1) return `#${blendHex(c0.slice(1), c1.slice(1), 0.5)}`;
    return c0 ?? c1;
  }
  return undefined;
}

function parseBorderNode(node: XmlNode | undefined, ctx: ColorContext): UniverBorderData | undefined {
  if (!node) return undefined;
  const bd: UniverBorderData = {};
  const readSide = (name: string): UniverBorderSide | undefined => {
    const side = findChild(node, name);
    if (!side) return undefined;
    const stName = side.attrs.style;
    if (!stName || stName === 'none') return undefined;
    const s = BORDER_STYLE_MAP[stName] ?? 1;
    const rgb = resolveSpreadsheetColor(findChild(side, 'color'), ctx) ?? '#000000';
    return { s, cl: { rgb } };
  };
  const t = readSide('top');
  const r = readSide('right');
  const b = readSide('bottom');
  const l = readSide('left');
  if (t) bd.t = t;
  if (r) bd.r = r;
  if (b) bd.b = b;
  if (l) bd.l = l;
  const diag = readSide('diagonal');
  if (diag) {
    if (node.attrs.diagonalDown === '1' || node.attrs.diagonalDown === 'true') bd.tl_br = diag;
    if (node.attrs.diagonalUp === '1' || node.attrs.diagonalUp === 'true') bd.bl_tr = diag;
    if (!bd.tl_br && !bd.bl_tr) bd.tl_br = diag;
  }
  return Object.keys(bd).length > 0 ? bd : undefined;
}

function parseAlignmentNode(node: XmlNode | undefined): Partial<UniverStyle> {
  if (!node) return {};
  const out: Partial<UniverStyle> = {};
  const h = node.attrs.horizontal;
  if (h === 'left') out.ht = 1;
  else if (h === 'center' || h === 'centerContinuous') out.ht = 2;
  else if (h === 'right') out.ht = 3;
  else if (h === 'justify' || h === 'fill') out.ht = 4;
  else if (h === 'distributed') out.ht = 6;

  const v = node.attrs.vertical;
  if (v === 'top') out.vt = 1;
  else if (v === 'center' || v === 'justify' || v === 'distributed') out.vt = 2;
  else if (v === 'bottom') out.vt = 3;

  if (node.attrs.wrapText === '1' || node.attrs.wrapText === 'true') out.tb = 3;
  if (node.attrs.shrinkToFit === '1' || node.attrs.shrinkToFit === 'true') out.stf = 1;

  if (node.attrs.textRotation !== undefined) {
    const rot = Number(node.attrs.textRotation);
    if (rot === 255) out.tr = { v: 1 };
    else if (rot > 0 && rot <= 90) out.tr = { a: rot };
    else if (rot > 90 && rot <= 180) out.tr = { a: -(rot - 90) };
  }

  if (node.attrs.indent !== undefined) {
    const ind = Number(node.attrs.indent);
    if (Number.isFinite(ind) && ind > 0) {
      const px = Math.min(200, Math.round(ind * 12) + 2);
      if (out.ht === 3) out.pd = { r: px };
      else out.pd = { l: px };
    }
  }
  return out;
}

interface ParsedDxf {
  style: UniverStyle;
  insideH?: UniverBorderSide;
  insideV?: UniverBorderSide;
}

interface ParsedXf {
  style: UniverStyle;
  hasExplicitFill: boolean;
  hasExplicitFontColor: boolean;
  isDateNumFmt: boolean;
}

interface CustomTableStyleDef {
  elements: Map<string, { dxfId: number; size: number }>;
}

interface ParsedStyles {
  colorCtx: ColorContext;
  cellXfs: ParsedXf[];
  dxfs: ParsedDxf[];
  customTableStyles: Map<string, CustomTableStyleDef>;
  defaultFontName: string;
  defaultFontSize: number;
  normalStyle: UniverStyle;
  mdw: number;
}

function looksLikeDateFormat(numFmtId: number, pattern: string | undefined): boolean {
  if (
    (numFmtId >= 14 && numFmtId <= 22) ||
    (numFmtId >= 27 && numFmtId <= 36) ||
    (numFmtId >= 45 && numFmtId <= 47) ||
    (numFmtId >= 50 && numFmtId <= 58)
  ) {
    return true;
  }
  if (!pattern || pattern === 'General' || pattern === '@') return false;
  const stripped = pattern.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').replace(/\\./g, '');
  return /[ymdhHsS]/.test(stripped) && !/[#0?]/.test(stripped.replace(/s\.0+/gi, ''));
}

/** Estimate Excel's Maximum Digit Width (px at 96 DPI) for font[0] to match exact column widths */
function estimateMdw(fontName: string, fontSize: number): number {
  const lower = fontName.toLowerCase();
  const scale = fontSize > 0 ? fontSize / 11 : 1;
  if (lower === 'arial' || lower === 'helvetica') {
    if (Math.abs(fontSize - 11) < 0.25) return 8;
    if (Math.abs(fontSize - 10) < 0.25) return 7;
    return Math.max(5, Math.round(8 * scale));
  }
  if (lower.includes('calibri') || lower.includes('aptos') || lower.includes('segoe')) {
    return Math.max(5, Math.round(7.1 * scale));
  }
  if (lower.includes('verdana') || lower.includes('tahoma') || lower.includes('consolas') || lower.includes('courier')) {
    return Math.max(6, Math.round(8 * scale));
  }
  if (lower.includes('trebuchet')) return Math.max(5, Math.round(7.4 * scale));
  if (lower.includes('宋体') || lower.includes('simsun') || lower.includes('等线') || lower.includes('dengxian')) {
    return Math.max(5, Math.round(7.2 * scale));
  }
  return Math.max(5, Math.round(7.3 * scale));
}

function mergeUniverStyle(
  base: UniverStyle,
  overlay: Partial<UniverStyle>,
  opts?: { preserveBaseColorIfLight?: boolean; overlayHasExplicitColor?: boolean },
): UniverStyle {
  const out: UniverStyle = { ...base };
  if (overlay.ff !== undefined) out.ff = overlay.ff;
  if (overlay.fs !== undefined) out.fs = overlay.fs;
  if (overlay.bl !== undefined) out.bl = overlay.bl;
  if (overlay.it !== undefined) out.it = overlay.it;
  if (overlay.ul !== undefined) out.ul = overlay.ul;
  if (overlay.st !== undefined) out.st = overlay.st;
  if (overlay.va !== undefined) out.va = overlay.va;
  if (overlay.cl !== undefined) {
    if (!(opts?.preserveBaseColorIfLight && !opts?.overlayHasExplicitColor && base.cl?.rgb)) {
      out.cl = overlay.cl;
    }
  }
  if (overlay.bg !== undefined) out.bg = overlay.bg;
  if (overlay.ht !== undefined) out.ht = overlay.ht;
  if (overlay.vt !== undefined) out.vt = overlay.vt;
  if (overlay.tb !== undefined) out.tb = overlay.tb;
  if (overlay.stf !== undefined) out.stf = overlay.stf;
  if (overlay.tr !== undefined) out.tr = overlay.tr;
  if (overlay.pd !== undefined) out.pd = { ...(base.pd ?? {}), ...overlay.pd };
  if (overlay.n !== undefined) out.n = overlay.n;
  if (overlay.bd) {
    out.bd = { ...(base.bd ?? {}), ...overlay.bd };
  }
  return out;
}

function isDarkHex(hex: string | undefined): boolean {
  if (!hex || hex.length < 7) return false;
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b < 130;
}

function parseStylesXml(xml: string | undefined, theme: ThemePalette): ParsedStyles {
  const indexed = [...DEFAULT_INDEXED_COLORS];
  const colorCtx: ColorContext = { theme, indexed };
  if (!xml) {
    return {
      colorCtx,
      cellXfs: [{ style: {}, hasExplicitFill: false, hasExplicitFontColor: false, isDateNumFmt: false }],
      dxfs: [],
      customTableStyles: new Map(),
      defaultFontName: 'Calibri',
      defaultFontSize: 11,
      normalStyle: { ff: 'Calibri', fs: 11 },
      mdw: 7,
    };
  }
  const tree = parseXmlTree(xml);
  const ss = findChild(tree, 'styleSheet') ?? tree;

  // Custom indexedColors palette (overrides default 0..63)
  const indexedColorsNode = findChild(findChild(ss, 'colors'), 'indexedColors');
  if (indexedColorsNode) {
    const rgbNodes = findChildren(indexedColorsNode, 'rgbColor');
    rgbNodes.forEach((rn, i) => {
      const hex = normalizeHex6(rn.attrs.rgb);
      if (hex && i < indexed.length) indexed[i] = hex;
      else if (hex) indexed.push(hex);
    });
  }

  // numFmts
  const numFmts = new Map<number, string>(Object.entries(BUILTIN_NUM_FMTS).map(([k, v]) => [Number(k), v]));
  const numFmtsNode = findChild(ss, 'numFmts');
  for (const nf of findChildren(numFmtsNode, 'numFmt')) {
    const id = Number(nf.attrs.numFmtId);
    const code = nf.attrs.formatCode;
    if (Number.isFinite(id) && code !== undefined) {
      numFmts.set(id, sanitizeNumFmt(code));
    }
  }

  // fonts, fills, borders
  const fontNodes = findChildren(findChild(ss, 'fonts'), 'font');
  const fonts = fontNodes.map((fn) => parseFontNode(fn, colorCtx, false));
  const defaultFontName = fonts[0]?.ff ?? theme.minorFont ?? 'Calibri';
  const defaultFontSize = fonts[0]?.fs ?? 11;
  const mdw = estimateMdw(defaultFontName, defaultFontSize);

  const fillNodes = findChildren(findChild(ss, 'fills'), 'fill');
  const fills = fillNodes.map((fn) => parseFillNode(fn, colorCtx, false));

  const borderNodes = findChildren(findChild(ss, 'borders'), 'border');
  const borders = borderNodes.map((bn) => parseBorderNode(bn, colorCtx));

  // cellStyleXfs (base named styles referenced by xfId)
  const styleXfNodes = findChildren(findChild(ss, 'cellStyleXfs'), 'xf');
  const styleXfs: UniverStyle[] = styleXfNodes.map((xf) => {
    let st: UniverStyle = {};
    const fId = Number(xf.attrs.fontId ?? -1);
    const flId = Number(xf.attrs.fillId ?? -1);
    const bId = Number(xf.attrs.borderId ?? -1);
    const nfId = Number(xf.attrs.numFmtId ?? 0);
    if (fId >= 0 && fonts[fId]) st = mergeUniverStyle(st, fonts[fId]);
    if (flId >= 0 && fills[flId]) st.bg = { rgb: fills[flId]! };
    if (bId >= 0 && borders[bId]) st.bd = borders[bId];
    const fmt = numFmts.get(nfId);
    if (fmt && fmt !== 'General') st.n = { pattern: fmt };
    const al = findChild(xf, 'alignment');
    if (al) st = mergeUniverStyle(st, parseAlignmentNode(al));
    return st;
  });

  // cellXfs
  const cellXfNodes = findChildren(findChild(ss, 'cellXfs'), 'xf');
  const cellXfs: ParsedXf[] = cellXfNodes.map((xf) => {
    const xfId = Number(xf.attrs.xfId ?? -1);
    const base = xfId >= 0 && styleXfs[xfId] ? styleXfs[xfId] : {};
    let st: UniverStyle = { ...base };
    let hasExplicitFill = false;
    let hasExplicitFontColor = false;

    const applyFont = xf.attrs.applyFont !== '0';
    const applyFill = xf.attrs.applyFill !== '0';
    const applyBorder = xf.attrs.applyBorder !== '0';
    const applyAlign = xf.attrs.applyAlignment !== '0';
    const applyNumFmt = xf.attrs.applyNumberFormat !== '0';

    if (xf.attrs.fontId !== undefined && (applyFont || xf.attrs.fontId !== '0')) {
      const f = fonts[Number(xf.attrs.fontId)];
      if (f) {
        st = mergeUniverStyle(st, f);
        if (f.cl) hasExplicitFontColor = true;
      }
    }
    if (xf.attrs.fillId !== undefined && applyFill) {
      const flId = Number(xf.attrs.fillId);
      if (flId === 0) {
        delete st.bg;
      } else {
        const fl = fills[flId];
        if (fl) {
          st.bg = { rgb: fl };
          hasExplicitFill = true;
        }
      }
    }
    if (xf.attrs.borderId !== undefined && applyBorder) {
      const bId = Number(xf.attrs.borderId);
      if (bId === 0) {
        delete st.bd;
      } else {
        const bd = borders[bId];
        if (bd) st.bd = bd;
      }
    }
    const nfId = Number(xf.attrs.numFmtId ?? 0);
    const fmt = numFmts.get(nfId);
    if (applyNumFmt) {
      if (nfId === 0 || fmt === 'General') {
        delete st.n;
      } else if (fmt) {
        st.n = { pattern: fmt };
      }
    }
    const al = findChild(xf, 'alignment');
    if (al && applyAlign) {
      st = mergeUniverStyle(st, parseAlignmentNode(al));
    }
    const effectiveFmt = st.n?.pattern ?? fmt;
    return {
      style: st,
      hasExplicitFill,
      hasExplicitFontColor,
      isDateNumFmt: looksLikeDateFormat(nfId, effectiveFmt),
    };
  });

  if (cellXfs.length === 0) {
    cellXfs.push({ style: {}, hasExplicitFill: false, hasExplicitFontColor: false, isDateNumFmt: false });
  }

  // dxfs (differential formatting records for Tables & Conditional Formatting)
  const dxfs: ParsedDxf[] = findChildren(findChild(ss, 'dxfs'), 'dxf').map((dxf) => {
    let st: UniverStyle = {};
    const font = findChild(dxf, 'font');
    if (font) st = mergeUniverStyle(st, parseFontNode(font, colorCtx, true));
    const fill = findChild(dxf, 'fill');
    const bg = parseFillNode(fill, colorCtx, true);
    if (bg) st.bg = { rgb: bg };
    const nf = findChild(dxf, 'numFmt');
    if (nf?.attrs.formatCode) {
      const sanitized = sanitizeNumFmt(nf.attrs.formatCode);
      if (sanitized !== 'General') st.n = { pattern: sanitized };
    }
    const al = findChild(dxf, 'alignment');
    if (al) st = mergeUniverStyle(st, parseAlignmentNode(al));
    const borderNode = findChild(dxf, 'border');
    const bd = parseBorderNode(borderNode, colorCtx);
    if (bd) st.bd = bd;
    const readInside = (name: string): UniverBorderSide | undefined => {
      const side = findChild(borderNode, name);
      if (!side?.attrs.style || side.attrs.style === 'none') return undefined;
      return {
        s: BORDER_STYLE_MAP[side.attrs.style] ?? 1,
        cl: { rgb: resolveSpreadsheetColor(findChild(side, 'color'), colorCtx) ?? '#000000' },
      };
    };
    return {
      style: st,
      insideH: readInside('horizontal'),
      insideV: readInside('vertical'),
    };
  });

  // Custom tableStyles
  const customTableStyles = new Map<string, CustomTableStyleDef>();
  for (const ts of findChildren(findChild(ss, 'tableStyles'), 'tableStyle')) {
    const name = ts.attrs.name;
    if (!name) continue;
    const elements = new Map<string, { dxfId: number; size: number }>();
    for (const el of findChildren(ts, 'tableStyleElement')) {
      const type = el.attrs.type;
      const dxfId = Number(el.attrs.dxfId);
      const size = Math.max(1, Number(el.attrs.size ?? 1) || 1);
      if (type && Number.isFinite(dxfId)) elements.set(type, { dxfId, size });
    }
    customTableStyles.set(name, { elements });
  }

  return {
    colorCtx,
    cellXfs,
    dxfs,
    customTableStyles,
    defaultFontName,
    defaultFontSize,
    normalStyle: mergeUniverStyle({ ff: defaultFontName, fs: defaultFontSize, vt: 3 }, cellXfs[0]?.style ?? {}),
    mdw,
  };
}

// ============================================================================
// Built-In 60 Excel Table Styles (Light 1-21, Medium 1-28, Dark 1-11)
// ============================================================================
interface TablePartStyle {
  bg?: string;
  cl?: string;
  bl?: number;
  it?: number;
  top?: UniverBorderSide;
  bottom?: UniverBorderSide;
  left?: UniverBorderSide;
  right?: UniverBorderSide;
  insideH?: UniverBorderSide;
  insideV?: UniverBorderSide;
}

interface ResolvedTableStyle {
  wholeTbl?: TablePartStyle;
  headerRow?: TablePartStyle;
  totalRow?: TablePartStyle;
  firstRowStripe?: TablePartStyle;
  secondRowStripe?: TablePartStyle;
  firstColStripe?: TablePartStyle;
  secondColStripe?: TablePartStyle;
  firstColumn?: TablePartStyle;
  lastColumn?: TablePartStyle;
}

function bdSide(s: number, hexWithHash: string): UniverBorderSide {
  return { s, cl: { rgb: hexWithHash } };
}

function getBuiltInTableStyle(name: string, theme: ThemePalette): ResolvedTableStyle | undefined {
  const m = name.match(/^TableStyle(Light|Medium|Dark)(\d+)$/i);
  if (!m) return undefined;
  const tier = m[1].toLowerCase() as 'light' | 'medium' | 'dark';
  const num = Number(m[2]);
  const dk1 = theme.colors[1] ?? '000000';
  const lt1 = theme.colors[0] ?? 'FFFFFF';
  const slot = (num - 1) % 7;
  const accentHex = slot === 0 ? dk1 : (theme.colors[3 + slot] ?? '4472C4');
  const accent = `#${accentHex}`;
  const isBlackSlot = slot === 0;
  const t80 = `#${isBlackSlot ? blendHex(dk1, lt1, 0.15) : applyExcelTint(accentHex, 0.8)}`;
  const t60 = `#${isBlackSlot ? blendHex(dk1, lt1, 0.3) : applyExcelTint(accentHex, 0.6)}`;
  const t40 = `#${isBlackSlot ? blendHex(dk1, lt1, 0.45) : applyExcelTint(accentHex, 0.4)}`;
  const s50 = `#${isBlackSlot ? dk1 : applyExcelTint(accentHex, -0.5)}`;
  const white = `#${lt1}`;
  const black = `#${dk1}`;
  const textOnAccent = isDarkHex(accent) ? white : black;

  if (tier === 'light') {
    if (num <= 7) {
      return {
        headerRow: { bl: 1, cl: black, top: bdSide(1, accent), bottom: bdSide(1, accent) },
        totalRow: { bl: 1, cl: black, top: bdSide(1, accent), bottom: bdSide(7, accent) },
        firstRowStripe: { top: bdSide(1, accent), bottom: bdSide(1, accent) },
        firstColStripe: { left: bdSide(1, accent), right: bdSide(1, accent) },
        firstColumn: { bl: 1 },
        lastColumn: { bl: 1 },
      };
    }
    if (num <= 14) {
      return {
        wholeTbl: { top: bdSide(1, accent), bottom: bdSide(1, accent), left: bdSide(1, accent), right: bdSide(1, accent) },
        headerRow: { bg: accent, cl: textOnAccent, bl: 1, bottom: bdSide(1, accent) },
        totalRow: { bl: 1, top: bdSide(1, accent), bottom: bdSide(7, accent) },
        firstRowStripe: { bg: t80 },
        firstColStripe: { bg: t80 },
        firstColumn: { bl: 1 },
        lastColumn: { bl: 1 },
      };
    }
    return {
      wholeTbl: {
        top: bdSide(1, accent),
        bottom: bdSide(1, accent),
        left: bdSide(1, accent),
        right: bdSide(1, accent),
        insideH: bdSide(1, t40),
        insideV: bdSide(1, t40),
      },
      headerRow: { bg: white, cl: black, bl: 1, bottom: bdSide(1, accent) },
      totalRow: { bg: white, cl: black, bl: 1, top: bdSide(1, accent), bottom: bdSide(7, accent) },
      firstRowStripe: { bg: t80 },
      firstColStripe: { bg: t80 },
      firstColumn: { bl: 1 },
      lastColumn: { bl: 1 },
    };
  }

  if (tier === 'medium') {
    if (num <= 7) {
      // Includes TableStyleMedium2 (Excel's default classic blue table!)
      return {
        wholeTbl: {
          top: bdSide(1, t40),
          bottom: bdSide(1, t40),
          left: bdSide(1, t40),
          right: bdSide(1, t40),
          insideH: bdSide(1, t40),
        },
        headerRow: { bg: accent, cl: textOnAccent, bl: 1, top: bdSide(1, accent), bottom: bdSide(1, accent) },
        totalRow: { bl: 1, top: bdSide(1, accent), bottom: bdSide(7, accent) },
        firstRowStripe: { bg: t80 },
        firstColStripe: { bg: t80 },
        firstColumn: { bl: 1 },
        lastColumn: { bl: 1 },
      };
    }
    if (num <= 14) {
      return {
        wholeTbl: {
          bg: t80,
          top: bdSide(1, white),
          bottom: bdSide(1, white),
          left: bdSide(1, white),
          right: bdSide(1, white),
          insideH: bdSide(1, white),
          insideV: bdSide(1, white),
        },
        headerRow: { bg: accent, cl: textOnAccent, bl: 1 },
        totalRow: { bg: accent, cl: textOnAccent, bl: 1, top: bdSide(7, white) },
        firstRowStripe: { bg: t60 },
        firstColStripe: { bg: t60 },
        firstColumn: { bg: accent, cl: textOnAccent, bl: 1 },
        lastColumn: { bg: accent, cl: textOnAccent, bl: 1 },
      };
    }
    if (num <= 21) {
      return {
        wholeTbl: {
          top: bdSide(1, accent),
          bottom: bdSide(1, accent),
          left: bdSide(1, accent),
          right: bdSide(1, accent),
          insideH: bdSide(1, t40),
        },
        headerRow: { bg: black, cl: white, bl: 1 },
        totalRow: { bg: t60, bl: 1, top: bdSide(1, black), bottom: bdSide(7, black) },
        firstRowStripe: { bg: t80 },
        firstColStripe: { bg: t80 },
        firstColumn: { bl: 1 },
        lastColumn: { bl: 1 },
      };
    }
    return {
      wholeTbl: {
        top: bdSide(1, accent),
        bottom: bdSide(1, accent),
        left: bdSide(1, accent),
        right: bdSide(1, accent),
        insideH: bdSide(1, t40),
        insideV: bdSide(1, t40),
      },
      headerRow: { bg: t80, cl: black, bl: 1, bottom: bdSide(1, accent) },
      totalRow: { bg: t80, cl: black, bl: 1, top: bdSide(1, accent), bottom: bdSide(7, accent) },
      firstRowStripe: { bg: white },
      secondRowStripe: { bg: t80 },
      firstColumn: { bl: 1 },
      lastColumn: { bl: 1 },
    };
  }

  // Dark 1..11
  return {
    wholeTbl: { bg: t80, top: bdSide(8, s50), bottom: bdSide(8, s50), left: bdSide(1, s50), right: bdSide(1, s50) },
    headerRow: { bg: num === 1 ? black : s50, cl: white, bl: 1, bottom: bdSide(8, black) },
    totalRow: { bg: accent, cl: textOnAccent, bl: 1, top: bdSide(1, black), bottom: bdSide(8, black) },
    firstRowStripe: { bg: t60 },
    firstColStripe: { bg: t60 },
    firstColumn: { bg: t60, bl: 1 },
    lastColumn: { bg: t60, bl: 1 },
  };
}

function dxfToTablePart(dxf: ParsedDxf | undefined): TablePartStyle | undefined {
  if (!dxf) return undefined;
  return {
    bg: dxf.style.bg?.rgb,
    cl: dxf.style.cl?.rgb,
    bl: dxf.style.bl,
    it: dxf.style.it,
    top: dxf.style.bd?.t,
    bottom: dxf.style.bd?.b,
    left: dxf.style.bd?.l,
    right: dxf.style.bd?.r,
    insideH: dxf.insideH,
    insideV: dxf.insideV,
  };
}

interface ParsedTable {
  name: string;
  sheetId: string;
  sheetName: string;
  range: CellRange;
  headerRowCount: number;
  totalsRowCount: number;
  columns: Array<{
    name: string;
    headerDxfId?: number;
    dataDxfId?: number;
    totalsDxfId?: number;
  }>;
  styleName?: string;
  showFirstColumn: boolean;
  showLastColumn: boolean;
  showRowStripes: boolean;
  showColumnStripes: boolean;
  headerRowDxfId?: number;
  dataDxfId?: number;
  totalsRowDxfId?: number;
  headerRowBorderDxfId?: number;
  tableBorderDxfId?: number;
  totalsRowBorderDxfId?: number;
  autoFilterRef?: CellRange;
}

function parseTableXml(xml: string, sheetId: string, sheetName: string): ParsedTable | undefined {
  const tree = parseXmlTree(xml);
  const tbl = findChild(tree, 'table') ?? tree;
  const ref = tbl.attrs.ref;
  const range = ref ? parseRangeRef(ref) : null;
  if (!range) return undefined;
  const name = (tbl.attrs.name ?? tbl.attrs.displayName ?? '').trim();
  const headerRowCount = tbl.attrs.headerRowCount !== undefined ? Number(tbl.attrs.headerRowCount) : 1;
  const totalsRowCount = tbl.attrs.totalsRowCount !== undefined ? Number(tbl.attrs.totalsRowCount) : 0;
  const optNum = (v: string | undefined) => (v !== undefined && v !== '' ? Number(v) : undefined);

  const columns = findChildren(findChild(tbl, 'tableColumns'), 'tableColumn').map((tc) => ({
    name: tc.attrs.name ?? '',
    headerDxfId: optNum(tc.attrs.headerRowDxfId),
    dataDxfId: optNum(tc.attrs.dataDxfId),
    totalsDxfId: optNum(tc.attrs.totalsRowDxfId),
  }));

  const si = findChild(tbl, 'tableStyleInfo');
  const af = findChild(tbl, 'autoFilter');
  const autoFilterRef = af?.attrs.ref ? (parseRangeRef(af.attrs.ref) ?? undefined) : undefined;

  return {
    name,
    sheetId,
    sheetName,
    range,
    headerRowCount: Number.isFinite(headerRowCount) ? headerRowCount : 1,
    totalsRowCount: Number.isFinite(totalsRowCount) ? totalsRowCount : 0,
    columns,
    styleName: si?.attrs.name || undefined,
    showFirstColumn: si?.attrs.showFirstColumn === '1',
    showLastColumn: si?.attrs.showLastColumn === '1',
    showRowStripes: si?.attrs.showRowStripes === '1',
    showColumnStripes: si?.attrs.showColumnStripes === '1',
    headerRowDxfId: optNum(tbl.attrs.headerRowDxfId),
    dataDxfId: optNum(tbl.attrs.dataDxfId),
    totalsRowDxfId: optNum(tbl.attrs.totalsRowDxfId),
    headerRowBorderDxfId: optNum(tbl.attrs.headerRowBorderDxfId),
    tableBorderDxfId: optNum(tbl.attrs.tableBorderDxfId),
    totalsRowBorderDxfId: optNum(tbl.attrs.totalsRowBorderDxfId),
    autoFilterRef,
  };
}

function resolveTableStyleDef(tbl: ParsedTable, styles: ParsedStyles): ResolvedTableStyle | undefined {
  if (!tbl.styleName) return undefined;
  const custom = styles.customTableStyles.get(tbl.styleName);
  if (custom) {
    const get = (k: string) => {
      const entry = custom.elements.get(k);
      return entry ? dxfToTablePart(styles.dxfs[entry.dxfId]) : undefined;
    };
    return {
      wholeTbl: get('wholeTable'),
      headerRow: get('headerRow'),
      totalRow: get('totalRow'),
      firstRowStripe: get('firstRowStripe'),
      secondRowStripe: get('secondRowStripe'),
      firstColStripe: get('firstColumnStripe'),
      secondColStripe: get('secondColumnStripe'),
      firstColumn: get('firstColumn'),
      lastColumn: get('lastColumn'),
    };
  }
  return getBuiltInTableStyle(tbl.styleName, styles.colorCtx.theme);
}

function computeTableCellStyle(
  tbl: ParsedTable,
  ts: ResolvedTableStyle | undefined,
  r: number,
  c: number,
  styles: ParsedStyles,
): { style: UniverStyle; isHeaderRow: boolean } {
  const { startRow, endRow, startCol, endCol } = tbl.range;
  const relR = r - startRow;
  const relC = c - startCol;
  const isHeader = tbl.headerRowCount > 0 && relR < tbl.headerRowCount;
  const isTotal = tbl.totalsRowCount > 0 && r > endRow - tbl.totalsRowCount;
  const isBody = !isHeader && !isTotal;
  const bodyR = relR - tbl.headerRowCount;
  const isFirstCol = relC === 0;
  const isLastCol = c === endCol;
  const isTopEdge = r === startRow;
  const isBottomEdge = r === endRow;

  let out: UniverStyle = {};
  const applyPart = (
    part: TablePartStyle | undefined,
    scope: 'whole' | 'row' | 'col',
  ) => {
    if (!part) return;
    if (part.bg) out.bg = { rgb: part.bg };
    if (part.cl) out.cl = { rgb: part.cl };
    if (part.bl !== undefined) out.bl = part.bl;
    if (part.it !== undefined) out.it = part.it;
    const bd: UniverBorderData = { ...(out.bd ?? {}) };
    const top = scope === 'row' || isTopEdge ? part.top : part.insideH;
    const bottom = scope === 'row' || isBottomEdge ? part.bottom : part.insideH;
    const left = scope === 'col' || isFirstCol ? part.left : part.insideV;
    const right = scope === 'col' || isLastCol ? part.right : part.insideV;
    if (top) bd.t = top;
    if (bottom) bd.b = bottom;
    if (left) bd.l = left;
    if (right) bd.r = right;
    if (Object.keys(bd).length > 0) out.bd = bd;
  };

  if (ts) {
    applyPart(ts.wholeTbl, 'whole');
    if (tbl.showColumnStripes && isBody) {
      applyPart(relC % 2 === 0 ? ts.firstColStripe : ts.secondColStripe, 'col');
    }
    if (tbl.showRowStripes && isBody && bodyR >= 0) {
      applyPart(bodyR % 2 === 0 ? ts.firstRowStripe : ts.secondRowStripe, 'row');
    }
    if (tbl.showFirstColumn && isFirstCol) applyPart(ts.firstColumn, 'col');
    if (tbl.showLastColumn && isLastCol) applyPart(ts.lastColumn, 'col');
    if (isTotal) applyPart(ts.totalRow, 'row');
    if (isHeader) applyPart(ts.headerRow, 'row');
  }

  // Layer table-level & column-level dxfIds (only applying defined overrides)
  const applyDxf = (dxfId: number | undefined, bordersOnly = false) => {
    if (dxfId === undefined) return;
    const dxf = styles.dxfs[dxfId];
    if (!dxf) return;
    if (bordersOnly) {
      if (dxf.style.bd) {
        const bd: UniverBorderData = { ...(out.bd ?? {}) };
        if (isTopEdge && dxf.style.bd.t) bd.t = dxf.style.bd.t;
        if (isBottomEdge && dxf.style.bd.b) bd.b = dxf.style.bd.b;
        if (isFirstCol && dxf.style.bd.l) bd.l = dxf.style.bd.l;
        if (isLastCol && dxf.style.bd.r) bd.r = dxf.style.bd.r;
        if (Object.keys(bd).length > 0) out.bd = bd;
      }
      return;
    }
    out = mergeUniverStyle(out, dxf.style);
  };

  applyDxf(tbl.tableBorderDxfId, true);
  if (isBody) {
    applyDxf(tbl.dataDxfId);
    applyDxf(tbl.columns[relC]?.dataDxfId);
  } else if (isHeader) {
    applyDxf(tbl.headerRowBorderDxfId, true);
    applyDxf(tbl.headerRowDxfId);
    applyDxf(tbl.columns[relC]?.headerDxfId);
  } else if (isTotal) {
    applyDxf(tbl.totalsRowBorderDxfId, true);
    applyDxf(tbl.totalsRowDxfId);
    applyDxf(tbl.columns[relC]?.totalsDxfId);
  }

  return { style: out, isHeaderRow: isHeader };
}

// ============================================================================
// Formula Engine Helpers: Shared Formula Shift & Structured Reference Rewriter
// ============================================================================
function shiftA1Formula(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  let out = '';
  let inQuote = false;
  let inSingle = false;
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' && !inSingle) {
      inQuote = !inQuote;
      out += ch;
      i++;
      continue;
    }
    if (ch === "'" && !inQuote) {
      inSingle = !inSingle;
      out += ch;
      i++;
      continue;
    }
    if (!inQuote && !inSingle) {
      const rest = formula.slice(i);
      const prev = i > 0 ? formula[i - 1] : '';
      if (!/[A-Za-z0-9_.]/.test(prev)) {
        // 1. Standard A1 cell reference (negative lookahead includes `!` so sheet names like Q1!B2 NEVER shift!)
        const m = rest.match(/^(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Z0-9_(!])/i);
        if (m) {
          const colAbs = m[1] === '$';
          const colIdx = colLettersToIndex(m[2].toUpperCase());
          const rowAbs = m[3] === '$';
          const rowNum = Number(m[4]);
          if (colIdx <= 16_383 && rowNum >= 1 && rowNum <= 1_048_576) {
            const newCol = colAbs ? colIdx : colIdx + dCol;
            const newRow = rowAbs ? rowNum : rowNum + dRow;
            if (newCol < 0 || newRow < 1) out += '#REF!';
            else out += `${colAbs ? '$' : ''}${indexToColLetters(newCol)}${rowAbs ? '$' : ''}${newRow}`;
            i += m[0].length;
            continue;
          }
        }
        // 2. Whole-column range reference (e.g., B:D or $B:D)
        const colRange = rest.match(/^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![A-Z0-9_(!])/i);
        if (colRange) {
          const c1Abs = colRange[1] === '$';
          const c1Idx = colLettersToIndex(colRange[2].toUpperCase());
          const c2Abs = colRange[3] === '$';
          const c2Idx = colLettersToIndex(colRange[4].toUpperCase());
          if (c1Idx <= 16_383 && c2Idx <= 16_383) {
            const n1 = c1Abs ? c1Idx : c1Idx + dCol;
            const n2 = c2Abs ? c2Idx : c2Idx + dCol;
            out +=
              n1 < 0 || n2 < 0
                ? '#REF!'
                : `${c1Abs ? '$' : ''}${indexToColLetters(n1)}:${c2Abs ? '$' : ''}${indexToColLetters(n2)}`;
            i += colRange[0].length;
            continue;
          }
        }
        // 3. Whole-row range reference (e.g., 2:5 or $2:5)
        const rowRange = rest.match(/^(\$?)(\d+):(\$?)(\d+)(?![A-Z0-9_(!])/i);
        if (rowRange) {
          const r1Abs = rowRange[1] === '$';
          const r1 = Number(rowRange[2]);
          const r2Abs = rowRange[3] === '$';
          const r2 = Number(rowRange[4]);
          if (r1 >= 1 && r1 <= 1_048_576 && r2 >= 1 && r2 <= 1_048_576) {
            const n1 = r1Abs ? r1 : r1 + dRow;
            const n2 = r2Abs ? r2 : r2 + dRow;
            out +=
              n1 < 1 || n2 < 1
                ? '#REF!'
                : `${r1Abs ? '$' : ''}${n1}:${r2Abs ? '$' : ''}${n2}`;
            i += rowRange[0].length;
            continue;
          }
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

/**
 * Strip Excel future-function prefixes (_xlfn., _xlws., _xlpm.) ONLY outside double-quoted string literals,
 * and rewrite `_xlfn.SINGLE(` to implicit-intersection `@(` so Univer does not emit `#NAME?`.
 */
function normalizeExcelFormulaPrefixes(formula: string): string {
  let out = '';
  let inQuote = false;
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      inQuote = !inQuote;
      out += ch;
      i++;
      continue;
    }
    if (!inQuote) {
      const rest = formula.slice(i);
      const prev = i > 0 ? formula[i - 1] : '';
      if (!/[A-Za-z0-9_.]/.test(prev)) {
        const singleMatch = rest.match(/^_xlfn\.SINGLE\(/i);
        if (singleMatch) {
          out += '@(';
          i += singleMatch[0].length;
          continue;
        }
        const prefixMatch = rest.match(/^(?:_xlfn\._xlws\.|_xlfn\.|_xlws\.|_xlpm\.)/i);
        if (prefixMatch) {
          i += prefixMatch[0].length;
          continue;
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

function isExternalWorkbookFormula(formula: string): boolean {
  let inQuote = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') {
      inQuote = !inQuote;
      continue;
    }
    if (!inQuote && ch === '[') {
      if (/^\[\d+\][^\]!]+!/.test(formula.slice(i))) return true;
    }
  }
  return false;
}

function unescapeStructCol(raw: string): string {
  return raw.replace(/'([#[\]'])/g, '$1').trim().toLowerCase();
}

function translateStructuredReferences(
  formula: string,
  curSheetId: string,
  curRow: number,
  curCol: number,
  tablesByLowerName: Map<string, ParsedTable>,
  sheetTables: ParsedTable[],
): string {
  const cleaned = normalizeExcelFormulaPrefixes(formula);
  if (!cleaned.includes('[')) return cleaned;

  const findImplicitTable = () =>
    sheetTables.find(
      (t) =>
        curRow >= t.range.startRow &&
        curRow <= t.range.endRow &&
        curCol >= t.range.startCol &&
        curCol <= t.range.endCol,
    );

  const resolveTableRef = (tbl: ParsedTable, body: string): string | null => {
    const prefix = tbl.sheetId !== curSheetId ? `${quoteSheetName(tbl.sheetName)}!` : '';
    const dataStart = tbl.range.startRow + tbl.headerRowCount;
    const dataEnd = tbl.range.endRow - tbl.totalsRowCount;
    const headerStart = tbl.range.startRow;
    const headerEnd = tbl.range.startRow + Math.max(0, tbl.headerRowCount - 1);
    const totalStart = tbl.range.endRow - Math.max(0, tbl.totalsRowCount - 1);
    const totalEnd = tbl.range.endRow;

    const findColIdx = (colRaw: string): number => {
      const target = unescapeStructCol(colRaw);
      const rel = tbl.columns.findIndex((col) => col.name.trim().toLowerCase() === target);
      return rel >= 0 ? tbl.range.startCol + rel : -1;
    };

    const trimmed = body.trim();
    if (!trimmed) {
      return `${prefix}${indexToColLetters(tbl.range.startCol)}${dataStart + 1}:${indexToColLetters(tbl.range.endCol)}${dataEnd + 1}`;
    }

    // Parse comma-separated specifier tokens outside nested brackets
    const tokens: string[] = [];
    let depth = 0;
    let start = 0;
    for (let i = 0; i < trimmed.length; i++) {
      const ch = trimmed[i];
      if (ch === "'" && i + 1 < trimmed.length) {
        i++;
        continue;
      }
      if (ch === '[') depth++;
      else if (ch === ']') depth--;
      else if (ch === ',' && depth === 0) {
        tokens.push(trimmed.slice(start, i).trim());
        start = i + 1;
      }
    }
    tokens.push(trimmed.slice(start).trim());

    let mode: 'data' | 'thisRow' | 'headers' | 'totals' | 'all' = 'data';
    let colStart = tbl.range.startCol;
    let colEnd = tbl.range.endCol;

    const stripBrackets = (s: string) => (s.startsWith('[') && s.endsWith(']') ? s.slice(1, -1) : s);

    for (const rawTok of tokens) {
      if (!rawTok) continue;
      let tok = rawTok;
      if (tok.startsWith('@')) {
        mode = 'thisRow';
        tok = tok.slice(1).trim();
        if (!tok) continue;
      }
      const inner = stripBrackets(tok);
      const low = inner.toLowerCase();
      if (low === '#this row') {
        mode = 'thisRow';
        continue;
      }
      if (low === '#headers') {
        mode = 'headers';
        continue;
      }
      if (low === '#totals') {
        mode = 'totals';
        continue;
      }
      if (low === '#data') {
        mode = 'data';
        continue;
      }
      if (low === '#all') {
        mode = 'all';
        continue;
      }
      // Range of two columns: [ColA]:[ColB]
      const colonIdx = tok.indexOf(']:[');
      if (colonIdx >= 0 && tok.startsWith('[') && tok.endsWith(']')) {
        const c1 = findColIdx(tok.slice(1, colonIdx));
        const c2 = findColIdx(tok.slice(colonIdx + 3, -1));
        if (c1 < 0 || c2 < 0) return null;
        colStart = Math.min(c1, c2);
        colEnd = Math.max(c1, c2);
      } else {
        const c1 = findColIdx(inner);
        if (c1 < 0) return null;
        colStart = c1;
        colEnd = c1;
      }
    }

    let r1 = dataStart;
    let r2 = dataEnd;
    if (mode === 'thisRow') {
      r1 = curRow;
      r2 = curRow;
    } else if (mode === 'headers') {
      r1 = headerStart;
      r2 = headerEnd;
    } else if (mode === 'totals') {
      r1 = totalStart;
      r2 = totalEnd;
    } else if (mode === 'all') {
      r1 = tbl.range.startRow;
      r2 = tbl.range.endRow;
    }
    if (r1 > r2) return '#REF!';
    const a = `${indexToColLetters(colStart)}${r1 + 1}`;
    const b = `${indexToColLetters(colEnd)}${r2 + 1}`;
    return a === b ? `${prefix}${a}` : `${prefix}${a}:${b}`;
  };

  let out = '';
  let inQuote = false;
  let i = 0;
  while (i < cleaned.length) {
    const ch = cleaned[i];
    if (ch === '"') {
      inQuote = !inQuote;
      out += ch;
      i++;
      continue;
    }
    if (!inQuote) {
      // Match optional TableName followed by [...] (balanced brackets)
      const rest = cleaned.slice(i);
      const nameMatch = rest.match(/^([A-Za-z_\\][A-Za-z0-9_.\\]*)\[/);
      const prev = i > 0 ? cleaned[i - 1] : '';
      if (nameMatch && !/[A-Za-z0-9_.]/.test(prev)) {
        const tbl = tablesByLowerName.get(nameMatch[1].toLowerCase());
        if (tbl) {
          let depth = 0;
          let end = nameMatch[0].length - 1;
          while (end < rest.length) {
            if (rest[end] === "'" && end + 1 < rest.length) {
              end += 2;
              continue;
            }
            if (rest[end] === '[') depth++;
            else if (rest[end] === ']') {
              depth--;
              if (depth === 0) break;
            }
            end++;
          }
          if (depth === 0) {
            const body = rest.slice(nameMatch[0].length, end);
            const replaced = resolveTableRef(tbl, body);
            if (replaced !== null) {
              out += replaced;
              i += end + 1;
              continue;
            }
          }
        }
      } else if (ch === '[' && (rest.startsWith('[@') || rest.startsWith('[[#'))) {
        const tbl = findImplicitTable();
        if (tbl) {
          let depth = 0;
          let end = 0;
          while (end < rest.length) {
            if (rest[end] === "'" && end + 1 < rest.length) {
              end += 2;
              continue;
            }
            if (rest[end] === '[') depth++;
            else if (rest[end] === ']') {
              depth--;
              if (depth === 0) break;
            }
            end++;
          }
          if (depth === 0) {
            const replaced = resolveTableRef(tbl, rest.slice(1, end));
            if (replaced !== null) {
              out += replaced;
              i += end + 1;
              continue;
            }
          }
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

// ============================================================================
// Rich Text & Hyperlink IDocumentData Builders (Univer 1.6.3)
// ============================================================================
interface RichRun {
  text: string;
  ts?: Partial<UniverStyle>;
}

interface ParsedSharedString {
  text: string;
  runs?: RichRun[];
}

/**
 * Streaming SAX parser for xl/sharedStrings.xml — avoids allocating a full DOM tree
 * across tens of thousands of <si> elements while preserving rich-text <r>/<rPr> runs
 * and ignoring <rPh> phonetic runs.
 */
function parseSharedStringsXml(xml: string | undefined, colorCtx: ColorContext): ParsedSharedString[] {
  if (!xml) return [];
  const out: ParsedSharedString[] = [];
  const parser = new SaxesParser({ xmlns: false });

  let inSi = false;
  let inR = false;
  let inT = false;
  let inRPh = false;
  let rPrDepth = 0;
  let rPrStack: XmlNode[] = [];
  let currentRPr: XmlNode | undefined;

  let siPlainText = '';
  let runText = '';
  let runs: RichRun[] = [];
  let hasRuns = false;
  let hasAnyStyle = false;

  parser.on('opentag', (tag) => {
    const name = localName(tag.name);
    if (name === 'rPh') {
      inRPh = true;
      return;
    }
    if (inRPh) return;

    if (rPrDepth > 0) {
      const attrs: Record<string, string> = {};
      for (const [k, v] of Object.entries(tag.attributes)) {
        const val = typeof v === 'string' ? v : String(v);
        attrs[k] = val;
        const ln = localName(k);
        if (ln !== k && attrs[ln] === undefined) attrs[ln] = val;
      }
      const node: XmlNode = { name, attrs, children: [], text: '' };
      rPrStack[rPrStack.length - 1].children.push(node);
      rPrStack.push(node);
      rPrDepth++;
      return;
    }

    if (name === 'si') {
      inSi = true;
      inR = false;
      inT = false;
      siPlainText = '';
      runText = '';
      runs = [];
      hasRuns = false;
      hasAnyStyle = false;
      currentRPr = undefined;
    } else if (inSi && name === 'r') {
      inR = true;
      hasRuns = true;
      runText = '';
      currentRPr = undefined;
    } else if (inR && name === 'rPr') {
      const node: XmlNode = { name: 'rPr', attrs: {}, children: [], text: '' };
      currentRPr = node;
      rPrStack = [node];
      rPrDepth = 1;
    } else if (inSi && name === 't') {
      inT = true;
    }
  });

  parser.on('text', (txt) => {
    if (inRPh) return;
    if (rPrDepth > 0) {
      rPrStack[rPrStack.length - 1].text += txt;
      return;
    }
    if (inT) {
      if (inR) runText += txt;
      else siPlainText += txt;
    }
  });

  parser.on('cdata', (txt) => {
    if (inRPh) return;
    if (inT) {
      if (inR) runText += txt;
      else siPlainText += txt;
    }
  });

  parser.on('closetag', (tag) => {
    const name = localName(tag.name);
    if (name === 'rPh') {
      inRPh = false;
      return;
    }
    if (inRPh) return;

    if (rPrDepth > 0) {
      rPrStack.pop();
      rPrDepth--;
      return;
    }

    if (name === 't') {
      inT = false;
    } else if (name === 'r' && inR) {
      inR = false;
      if (runText) {
        const ts = currentRPr ? parseFontNode(currentRPr, colorCtx, false) : undefined;
        if (ts && Object.keys(ts).length > 0) hasAnyStyle = true;
        runs.push({ text: runText, ts });
        siPlainText += runText;
      }
      runText = '';
      currentRPr = undefined;
    } else if (name === 'si' && inSi) {
      inSi = false;
      if (hasRuns) {
        out.push({ text: siPlainText, runs: hasAnyStyle && runs.length > 0 ? runs : undefined });
      } else {
        out.push({ text: siPlainText });
      }
      siPlainText = '';
      runs = [];
    }
  });

  parser.on('error', () => {
    // Ignore minor non-fatal quirks in third-party ERP/WPS spreadsheets
  });

  parser.write(xml).close();
  return out;
}

/**
 * Converts an OOXML ISO-8601 date/datetime cell (t="d") into an Excel serial number
 * respecting the workbook's 1900 vs 1904 date system.
 */
function parseIsoDateToExcelSerial(
  raw: string,
  isDate1904: boolean,
): { serial: number; hasTime: boolean } | null {
  const trimmed = raw.trim();
  const m = trimmed.match(
    /^(\d{4})-(\d{2})-(\d{2})(?:[T\s](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/,
  );
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  const hh = m[4] ? Number(m[4]) : 0;
  const mm = m[5] ? Number(m[5]) : 0;
  const ss = m[6] ? Number(m[6]) : 0;
  const ms = m[7] ? Number(m[7].slice(0, 3).padEnd(3, '0')) : 0;
  const hasTime = Boolean(m[4] && (hh !== 0 || mm !== 0 || ss !== 0 || ms !== 0));
  const utcMs = Date.UTC(year, month - 1, day, hh, mm, ss, ms);
  if (!Number.isFinite(utcMs)) return null;
  if (isDate1904) {
    return { serial: (utcMs - Date.UTC(1904, 0, 1)) / 86_400_000, hasTime };
  }
  let serial = (utcMs - Date.UTC(1899, 11, 30)) / 86_400_000;
  if (utcMs < Date.UTC(1900, 2, 1)) {
    serial -= 1;
  }
  return { serial, hasTime };
}

function buildUniverRichDoc(
  text: string,
  runs: RichRun[] | undefined,
  hyperlink?: { id: string; url: string; tooltip?: string },
  baseStyle?: UniverStyle,
): Record<string, unknown> {
  const cleanText = text.replace(/\r\n/g, '\r').replace(/\n/g, '\r');
  const dataStream = `${cleanText}\r\n`;
  const baseTs: Record<string, unknown> = {};
  if (baseStyle?.ff !== undefined) baseTs.ff = baseStyle.ff;
  if (baseStyle?.fs !== undefined) baseTs.fs = baseStyle.fs;
  if (baseStyle?.bl !== undefined) baseTs.bl = baseStyle.bl;
  if (baseStyle?.it !== undefined) baseTs.it = baseStyle.it;
  if (baseStyle?.ul !== undefined) baseTs.ul = baseStyle.ul;
  if (baseStyle?.st !== undefined) baseTs.st = baseStyle.st;
  if (baseStyle?.cl !== undefined) baseTs.cl = baseStyle.cl;
  const hasBaseTs = Object.keys(baseTs).length > 0;

  const textRuns: Array<{ st: number; ed: number; ts: Record<string, unknown> }> = [];
  if (runs && runs.length > 0) {
    let cursor = 0;
    for (const r of runs) {
      const seg = r.text.replace(/\r\n/g, '\r').replace(/\n/g, '\r');
      if (seg.length === 0) continue;
      // Per ECMA-376, a rich-text <r> without <rPr> inherits the cell's own font style
      const mergedTs = r.ts && Object.keys(r.ts).length > 0 ? { ...baseTs, ...r.ts } : (hasBaseTs ? { ...baseTs } : null);
      if (mergedTs && Object.keys(mergedTs).length > 0) {
        textRuns.push({ st: cursor, ed: cursor + seg.length, ts: mergedTs });
      }
      cursor += seg.length;
    }
  } else if (hasBaseTs && cleanText.length > 0) {
    textRuns.push({ st: 0, ed: cleanText.length, ts: { ...baseTs } });
  }
  const paragraphs: Array<{ startIndex: number }> = [];
  for (let i = 0; i <= cleanText.length; i++) {
    if (dataStream[i] === '\r') paragraphs.push({ startIndex: i });
  }
  if (paragraphs.length === 0) paragraphs.push({ startIndex: cleanText.length });

  const customRanges =
    hyperlink && cleanText.length > 0
      ? [
          {
            rangeId: hyperlink.id,
            rangeType: 0, // CustomRangeType.HYPERLINK
            startIndex: 0,
            endIndex: cleanText.length - 1,
            properties: {
              url: hyperlink.url,
              refId: hyperlink.id,
              ...(hyperlink.tooltip ? { tooltip: hyperlink.tooltip } : {}),
            },
          },
        ]
      : undefined;

  return {
    id: `d_${crypto.randomBytes(4).toString('hex')}`,
    body: {
      dataStream,
      textRuns,
      paragraphs,
      sectionBreaks: [{ startIndex: cleanText.length + 1 }],
      ...(customRanges ? { customRanges } : {}),
    },
    documentStyle: {},
  };
}

// ============================================================================
// Floating Shape -> Pure Vector SVG Renderer (Canvas-2D safe, no foreignObject)
// ============================================================================
function escapeXmlAttr(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function renderShapeToSvgDataUri(
  spNode: XmlNode,
  isConnector: boolean,
  width: number,
  height: number,
  theme: ThemePalette,
): string | null {
  const w = Math.max(8, Math.round(width));
  const h = Math.max(8, Math.round(height));
  const spPr = findChild(spNode, 'spPr');
  const styleNode = findChild(spNode, 'style');
  const prst = findChild(spPr, 'prstGeom')?.attrs.prst ?? (isConnector ? 'line' : 'rect');

  const noFill = Boolean(findChild(spPr, 'noFill'));
  let fill = noFill ? 'none' : resolveDrawingColor(findChild(spPr, 'solidFill'), theme);
  if (!noFill && !fill && !isConnector) {
    const fillRef = findChild(styleNode, 'fillRef');
    if (fillRef && fillRef.attrs.idx !== '0') fill = resolveDrawingColor(fillRef, theme);
  }
  if (!fill) fill = 'none';

  const ln = findChild(spPr, 'ln');
  const lnNoFill = Boolean(findChild(ln, 'noFill'));
  let stroke = lnNoFill ? 'none' : resolveDrawingColor(findChild(ln, 'solidFill'), theme);
  if (!lnNoFill && !stroke) {
    const lnRef = findChild(styleNode, 'lnRef');
    if (lnRef && lnRef.attrs.idx !== '0') stroke = resolveDrawingColor(lnRef, theme);
  }
  const strokeW = ln?.attrs.w ? Math.max(0.75, Math.min(8, Number(ln.attrs.w) / 12700)) : 1;
  const pad = stroke && stroke !== 'none' ? strokeW / 2 + 0.5 : 0;

  let geomSvg = '';
  if (isConnector || prst === 'line' || prst === 'straightConnector1') {
    const sc = stroke && stroke !== 'none' ? stroke : '#334155';
    geomSvg = `<line x1="${pad}" y1="${pad}" x2="${w - pad}" y2="${h - pad}" stroke="${sc}" stroke-width="${strokeW}" />`;
  } else if (prst === 'ellipse') {
    geomSvg = `<ellipse cx="${w / 2}" cy="${h / 2}" rx="${Math.max(1, w / 2 - pad)}" ry="${Math.max(1, h / 2 - pad)}" fill="${fill}" stroke="${stroke ?? 'none'}" stroke-width="${strokeW}" />`;
  } else {
    const rx = prst === 'roundRect' || prst === 'snipRoundRect' || prst.includes('Callout') ? Math.min(12, Math.min(w, h) * 0.16) : 0;
    geomSvg = `<rect x="${pad}" y="${pad}" width="${Math.max(1, w - pad * 2)}" height="${Math.max(1, h - pad * 2)}" rx="${rx}" fill="${fill}" stroke="${stroke ?? 'none'}" stroke-width="${strokeW}" />`;
  }

  // Extract wrapped text lines from txBody
  const txBody = findChild(spNode, 'txBody');
  const bodyPr = findChild(txBody, 'bodyPr');
  const valign = bodyPr?.attrs.anchor === 'ctr' ? 'ctr' : bodyPr?.attrs.anchor === 'b' ? 'b' : 't';
  const lIns = bodyPr?.attrs.lIns !== undefined ? Number(bodyPr.attrs.lIns) / 9525 : 8;
  const rIns = bodyPr?.attrs.rIns !== undefined ? Number(bodyPr.attrs.rIns) / 9525 : 8;
  const tIns = bodyPr?.attrs.tIns !== undefined ? Number(bodyPr.attrs.tIns) / 9525 : 6;
  const maxTextW = Math.max(20, w - lIns - rIns);

  const fontRef = findChild(styleNode, 'fontRef');
  const defaultTextColor = resolveDrawingColor(fontRef, theme) ?? '#0F172A';

  interface WrappedLine {
    text: string;
    fs: number;
    bold: boolean;
    color: string;
    align: 'start' | 'middle' | 'end';
  }
  const lines: WrappedLine[] = [];
  for (const p of findChildren(txBody, 'p')) {
    const pPr = findChild(p, 'pPr');
    const algn = pPr?.attrs.algn;
    const align: WrappedLine['align'] = algn === 'ctr' ? 'middle' : algn === 'r' ? 'end' : 'start';
    const runs = findChildren(p, 'r');
    const fullText = runs.map((r) => findChild(r, 't')?.text ?? '').join('');
    const rPr0 = findChild(runs[0], 'rPr');
    const fs = rPr0?.attrs.sz ? Math.max(7, Math.min(48, Number(rPr0.attrs.sz) / 75)) : 12;
    const bold = rPr0?.attrs.b === '1' || rPr0?.attrs.b === 'true';
    const color = resolveDrawingColor(findChild(rPr0, 'solidFill'), theme) ?? defaultTextColor;
    if (!fullText.trim()) {
      lines.push({ text: '', fs: fs * 0.6, bold: false, color, align });
      continue;
    }
    const charW = fs * 0.56;
    const maxChars = Math.max(4, Math.floor(maxTextW / charW));
    const words = fullText.split(/(\s+)/);
    let cur = '';
    for (const word of words) {
      if (cur.length + word.length > maxChars && cur.trim()) {
        lines.push({ text: cur.trimEnd(), fs, bold, color, align });
        cur = word.trimStart();
      } else {
        cur += word;
      }
    }
    if (cur.trim()) lines.push({ text: cur.trimEnd(), fs, bold, color, align });
  }

  if (fill === 'none' && (!stroke || stroke === 'none') && lines.every((l) => !l.text)) {
    return null;
  }

  const totalH = lines.reduce((sum, l) => sum + l.fs * 1.28, 0);
  let y = tIns;
  if (valign === 'ctr') y = Math.max(tIns, (h - totalH) / 2);
  else if (valign === 'b') y = Math.max(tIns, h - totalH - tIns);

  const textSvg = lines
    .map((l) => {
      y += l.fs * 1.05;
      const x = l.align === 'middle' ? w / 2 : l.align === 'end' ? w - rIns : lIns;
      const el = l.text
        ? `<text x="${x.toFixed(1)}" y="${y.toFixed(1)}" text-anchor="${l.align}" font-family="Calibri,Arial,Microsoft YaHei,sans-serif" font-size="${l.fs.toFixed(1)}" font-weight="${l.bold ? 700 : 400}" fill="${l.color}">${escapeXmlAttr(l.text)}</text>`
        : '';
      y += l.fs * 0.23;
      return el;
    })
    .join('');

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">${geomSvg}${textSvg}</svg>`;
  return `data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}`;
}

const IMAGE_MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
};

// ============================================================================
// Conditional Formatting Mapper (OOXML -> Univer SHEET_CONDITIONAL_FORMATTING_PLUGIN)
// ============================================================================
const CF_NUM_OP_MAP: Record<string, string> = {
  greaterThan: 'greaterThan',
  greaterThanOrEqual: 'greaterThanOrEqual',
  lessThan: 'lessThan',
  lessThanOrEqual: 'lessThanOrEqual',
  between: 'between',
  notBetween: 'notBetween',
  equal: 'equal',
  notEqual: 'notEqual',
};

function mapCfvo(node: XmlNode): { type: string; value?: number | string } {
  const t = node.attrs.type ?? 'num';
  const v = node.attrs.val ?? findChild(node, 'f')?.text?.trim();
  if (t === 'min' || t === 'autoMin') return { type: 'min' };
  if (t === 'max' || t === 'autoMax') return { type: 'max' };
  if (t === 'percent') return { type: 'percent', value: Number(v ?? 0) };
  if (t === 'percentile') return { type: 'percentile', value: Number(v ?? 50) };
  if (t === 'formula') return { type: 'formula', value: v ?? '' };
  return { type: 'num', value: Number(v ?? 0) };
}

function normalizeIconSetName(raw: string | undefined): string {
  const valid = new Set([
    '3Arrows', '3ArrowsGray', '4Arrows', '4ArrowsGray', '5Arrows', '5ArrowsGray',
    '3Triangles', '3TrafficLights1', '3TrafficLights2', '3Signs', '4RedToBlack',
    '4TrafficLights', '3Symbols', '3Symbols2', '3Flags', '4Rating', '5Rating',
    '5Quarters', '5Boxes', '3Stars',
  ]);
  if (raw && valid.has(raw)) return raw;
  return '3TrafficLights1';
}

function buildUniverIconSetConfig(iconNode: XmlNode | undefined): Record<string, unknown> | null {
  if (!iconNode) return null;
  const cfvos = findChildren(iconNode, 'cfvo');
  if (cfvos.length < 2) return null;
  const iconType = normalizeIconSetName(iconNode.attrs.iconSet);
  const reverse = iconNode.attrs.reverse === '1' || iconNode.attrs.reverse === 'true';
  const isShowValue = iconNode.attrs.showValue !== '0' && iconNode.attrs.showValue !== 'false';
  // OOXML cfvos are ordered lowest-to-highest; Univer IIconSet.config is ordered highest-to-lowest
  const count = cfvos.length;
  const config = cfvos
    .map((cv, idx) => ({
      operator: cv.attrs.gte === '0' ? 'greaterThan' : 'greaterThanOrEqual',
      value: mapCfvo(cv),
      iconType,
      iconId: String(reverse ? idx : count - 1 - idx),
    }))
    .reverse();
  return {
    type: 'iconSet',
    isShowValue,
    config,
  };
}

function parseInlineDxfNode(dxfNode: XmlNode | undefined, colorCtx: ColorContext): UniverStyle | undefined {
  if (!dxfNode) return undefined;
  let st: UniverStyle = {};
  const font = findChild(dxfNode, 'font');
  if (font) st = mergeUniverStyle(st, parseFontNode(font, colorCtx, true));
  const fill = findChild(dxfNode, 'fill');
  const bg = parseFillNode(fill, colorCtx, true);
  if (bg) st.bg = { rgb: bg };
  const borderNode = findChild(dxfNode, 'border');
  const bd = parseBorderNode(borderNode, colorCtx);
  if (bd) st.bd = bd;
  return Object.keys(st).length > 0 ? st : undefined;
}

function parseConditionalFormattings(
  wsNode: XmlNode,
  styles: ParsedStyles,
  sheetId: string,
): Array<Record<string, unknown>> {
  const rules: Array<{ priority: number; rule: Record<string, unknown>; x14Id?: string }> = [];
  const rulesByX14Id = new Map<string, Record<string, unknown>>();
  let seq = 0;

  const parseSqrefRanges = (sqref: string) =>
    sqref
      .trim()
      .split(/\s+/)
      .map(parseRangeRef)
      .filter((r): r is CellRange => Boolean(r))
      .map((r) => ({
        startRow: r.startRow,
        endRow: r.endRow,
        startColumn: r.startCol,
        endColumn: r.endCol,
        rangeType: 0,
      }));

  const mapCfRuleNode = (
    cfRule: XmlNode,
    dxfStyle: UniverStyle | undefined,
  ): Record<string, unknown> | null => {
    const type = cfRule.attrs.type ?? '';
    const formulas = [
      ...findChildren(cfRule, 'formula').map((f) => f.text.trim()),
      ...findChildren(cfRule, 'f').map((f) => f.text.trim()),
    ].filter(Boolean);

    if (type === 'cellIs' && dxfStyle) {
      const op = CF_NUM_OP_MAP[cfRule.attrs.operator ?? ''];
      if (op) {
        const toNum = (s: string | undefined) => {
          const n = Number(s);
          return Number.isFinite(n) ? n : 0;
        };
        return {
          type: 'highlightCell',
          subType: 'number',
          operator: op,
          value: op === 'between' || op === 'notBetween' ? [toNum(formulas[0]), toNum(formulas[1])] : toNum(formulas[0]),
          style: dxfStyle,
        };
      }
    } else if (
      (type === 'containsText' || type === 'notContainsText' || type === 'beginsWith' || type === 'endsWith') &&
      dxfStyle
    ) {
      return {
        type: 'highlightCell',
        subType: 'text',
        operator: type,
        value: cfRule.attrs.text ?? '',
        style: dxfStyle,
      };
    } else if ((type === 'containsBlanks' || type === 'notContainsBlanks') && dxfStyle) {
      return {
        type: 'highlightCell',
        subType: 'text',
        operator: type === 'containsBlanks' ? 'containsBlanks' : 'notContainsBlanks',
        style: dxfStyle,
      };
    } else if ((type === 'duplicateValues' || type === 'uniqueValues') && dxfStyle) {
      return { type: 'highlightCell', subType: type, style: dxfStyle };
    } else if (type === 'top10' && dxfStyle) {
      return {
        type: 'highlightCell',
        subType: 'rank',
        isBottom: cfRule.attrs.bottom === '1',
        isPercent: cfRule.attrs.percent === '1',
        value: Number(cfRule.attrs.rank ?? 10),
        style: dxfStyle,
      };
    } else if (type === 'aboveAverage' && dxfStyle) {
      const below = cfRule.attrs.aboveAverage === '0';
      const eq = cfRule.attrs.equalAverage === '1';
      return {
        type: 'highlightCell',
        subType: 'average',
        operator: below
          ? (eq ? 'lessThanOrEqual' : 'lessThan')
          : (eq ? 'greaterThanOrEqual' : 'greaterThan'),
        style: dxfStyle,
      };
    } else if (type === 'expression' && dxfStyle && formulas[0]) {
      return {
        type: 'highlightCell',
        subType: 'formula',
        value: formulas[0].startsWith('=') ? formulas[0] : `=${formulas[0]}`,
        style: dxfStyle,
      };
    } else if (type === 'colorScale') {
      const cs = findChild(cfRule, 'colorScale');
      const cfvos = findChildren(cs, 'cfvo');
      const clrs = findChildren(cs, 'color');
      if (cfvos.length >= 2 && cfvos.length === clrs.length) {
        return {
          type: 'colorScale',
          config: cfvos.map((cv, idx) => ({
            index: idx,
            color: resolveSpreadsheetColor(clrs[idx], styles.colorCtx) ?? '#FFFFFF',
            value: mapCfvo(cv),
          })),
        };
      }
    } else if (type === 'dataBar') {
      const db = findChild(cfRule, 'dataBar');
      const cfvos = findChildren(db, 'cfvo');
      const clr =
        resolveSpreadsheetColor(findChild(db, 'color') ?? findChild(db, 'fillColor'), styles.colorCtx) ??
        '#638EC6';
      const negClr =
        resolveSpreadsheetColor(findChild(db, 'negativeFillColor'), styles.colorCtx) ?? '#FF555A';
      if (cfvos.length >= 2) {
        return {
          type: 'dataBar',
          isShowValue: db?.attrs.showValue !== '0',
          config: {
            min: mapCfvo(cfvos[0]),
            max: mapCfvo(cfvos[1]),
            isGradient: db?.attrs.gradient !== '0',
            positiveColor: clr,
            nativeColor: negClr, // Univer 1.6.3 field name (intentional spelling)
          },
        };
      }
    } else if (type === 'iconSet') {
      return buildUniverIconSetConfig(findChild(cfRule, 'iconSet'));
    }
    return null;
  };

  for (const cf of findChildren(wsNode, 'conditionalFormatting')) {
    const ranges = parseSqrefRanges(cf.attrs.sqref ?? '');
    if (ranges.length === 0) continue;

    for (const cfRule of findChildren(cf, 'cfRule')) {
      const priority = Number(cfRule.attrs.priority ?? ++seq);
      const stopIfTrue = cfRule.attrs.stopIfTrue === '1';
      const dxfId = cfRule.attrs.dxfId !== undefined ? Number(cfRule.attrs.dxfId) : undefined;
      const dxfStyle = dxfId !== undefined ? styles.dxfs[dxfId]?.style : undefined;
      const cfId = `cf_${sheetId}_${++seq}`;
      const mapped = mapCfRuleNode(cfRule, dxfStyle);
      const x14Id = findDesc(findChild(cfRule, 'extLst'), 'id')?.text?.trim();

      if (mapped) {
        const entry: Record<string, unknown> = { cfId, ranges, stopIfTrue, rule: mapped };
        rules.push({ priority, rule: entry, x14Id });
        if (x14Id) rulesByX14Id.set(x14Id, entry);
      }
    }
  }

  // Parse Excel 2010+ <extLst><ext><x14:conditionalFormattings> (extended dataBars, iconSets, cross-sheet rules)
  for (const x14Cfs of findAllDesc(findChild(wsNode, 'extLst'), 'conditionalFormattings')) {
    for (const x14Cf of findChildren(x14Cfs, 'conditionalFormatting')) {
      const sqrefText = findChild(x14Cf, 'sqref')?.text ?? x14Cf.attrs.sqref ?? '';
      const ranges = parseSqrefRanges(sqrefText);
      if (ranges.length === 0) continue;

      for (const cfRule of findChildren(x14Cf, 'cfRule')) {
        const x14RuleId = cfRule.attrs.id?.trim();
        const existing = x14RuleId ? rulesByX14Id.get(x14RuleId) : undefined;
        const inlineDxf = parseInlineDxfNode(findChild(cfRule, 'dxf'), styles.colorCtx);
        const mapped = mapCfRuleNode(cfRule, inlineDxf);
        if (!mapped) continue;

        if (existing) {
          // Enhance matching standard rule with x14 fidelity (e.g. non-gradient dataBar / negativeFillColor / x14 iconSet)
          if (mapped.type === 'dataBar' && (existing.rule as any)?.type === 'dataBar') {
            const exRule = existing.rule as any;
            const mCfg = (mapped as any).config;
            exRule.isShowValue = (mapped as any).isShowValue;
            exRule.config = {
              ...exRule.config,
              isGradient: mCfg.isGradient,
              ...(mCfg.positiveColor ? { positiveColor: mCfg.positiveColor } : {}),
              ...(mCfg.nativeColor ? { nativeColor: mCfg.nativeColor } : {}),
            };
          } else if (mapped.type === 'iconSet') {
            existing.rule = mapped;
          }
        } else {
          const priority = Number(cfRule.attrs.priority ?? ++seq);
          const stopIfTrue = cfRule.attrs.stopIfTrue === '1';
          const cfId = `cf_x14_${sheetId}_${++seq}`;
          rules.push({ priority, rule: { cfId, ranges, stopIfTrue, rule: mapped } });
        }
      }
    }
  }

  rules.sort((a, b) => a.priority - b.priority);
  return rules.map((r) => r.rule);
}

/**
 * Parses <dataValidations> from worksheet metadata into Univer SHEET_DATA_VALIDATION_PLUGIN format.
 */
function parseDataValidations(wsNode: XmlNode, sheetId: string): Array<Record<string, unknown>> {
  const dvContainer = findChild(wsNode, 'dataValidations');
  if (!dvContainer) return [];
  const rules: Array<Record<string, unknown>> = [];
  let seq = 0;

  const mapType = (raw: string | undefined): string => {
    switch (raw) {
      case 'whole': return 'whole';
      case 'decimal': return 'decimal';
      case 'list': return 'list';
      case 'date': return 'date';
      case 'time': return 'time';
      case 'textLength': return 'textLength';
      case 'custom': return 'custom';
      default: return 'any';
    }
  };

  for (const dv of findChildren(dvContainer, 'dataValidation')) {
    const sqref = dv.attrs.sqref ?? '';
    const ranges = sqref
      .trim()
      .split(/\s+/)
      .map(parseRangeRef)
      .filter((r): r is CellRange => Boolean(r))
      .map((r) => ({
        startRow: r.startRow,
        endRow: r.endRow,
        startColumn: r.startCol,
        endColumn: r.endCol,
        rangeType: 0,
      }));
    if (ranges.length === 0) continue;

    const rawFormula1 = findChild(dv, 'formula1')?.text?.trim();
    const rawFormula2 = findChild(dv, 'formula2')?.text?.trim();
    const type = mapType(dv.attrs.type);
    // For inline quoted list formulas ("Yes,No,Maybe"), strip surrounding quotes for Univer
    const formula1 =
      type === 'list' && rawFormula1 && rawFormula1.startsWith('"') && rawFormula1.endsWith('"')
        ? rawFormula1.slice(1, -1)
        : rawFormula1;

    const rule: Record<string, unknown> = {
      uid: `dv_${sheetId}_${++seq}`,
      type,
      ranges,
      allowBlank: dv.attrs.allowBlank !== '0',
    };
    if (dv.attrs.operator) rule.operator = dv.attrs.operator;
    if (formula1 !== undefined && formula1 !== '') rule.formula1 = formula1;
    if (rawFormula2 !== undefined && rawFormula2 !== '') rule.formula2 = rawFormula2;
    if (dv.attrs.showErrorMessage === '1') rule.showErrorMessage = true;
    if (dv.attrs.errorTitle) rule.errorTitle = dv.attrs.errorTitle;
    if (dv.attrs.error) rule.error = dv.attrs.error;
    if (dv.attrs.showInputMessage === '1') rule.showInputMessage = true;
    if (dv.attrs.promptTitle) rule.promptTitle = dv.attrs.promptTitle;
    if (dv.attrs.prompt) rule.prompt = dv.attrs.prompt;
    rules.push(rule);
  }

  return rules;
}

/**
 * Parses an OOXML DrawingML chart part (xl/charts/chart*.xml) into an interactive SheetChartConfig
 * anchored accurately to the worksheet grid.
 */
function parseOoxmlChartXml(params: {
  chartXml: string;
  chartId: string;
  sheetId: string;
  fallbackName?: string;
  theme: ThemePalette;
  anchor: {
    anchorRow: number;
    anchorCol: number;
    anchorRowOffset: number;
    anchorColOffset: number;
    colSpan: number;
    rowSpan: number;
    customSized: boolean;
    x: number;
    y: number;
    w: number;
    h: number;
  };
}): SheetChartConfig | null {
  const { chartXml, chartId, sheetId, fallbackName, theme, anchor } = params;
  const tree = parseXmlTree(chartXml);
  const chartNode = findDesc(tree, 'chart');
  const plotArea = findChild(chartNode, 'plotArea');
  if (!plotArea) return null;

  const barCharts = findChildren(plotArea, 'barChart').concat(findChildren(plotArea, 'bar3DChart'));
  const lineCharts = findChildren(plotArea, 'lineChart').concat(findChildren(plotArea, 'line3DChart'));
  const areaCharts = findChildren(plotArea, 'areaChart').concat(findChildren(plotArea, 'area3DChart'));
  const pieCharts = findChildren(plotArea, 'pieChart').concat(findChildren(plotArea, 'pie3DChart'));
  const doughnutCharts = findChildren(plotArea, 'doughnutChart');
  const scatterCharts = findChildren(plotArea, 'scatterChart');

  let chartType: SheetChartType | null = null;
  if (barCharts.length > 0 && lineCharts.length > 0) {
    chartType = 'combo';
  } else if (barCharts.length > 0) {
    const barDir = findChild(barCharts[0], 'barDir')?.attrs.val;
    const grouping = findChild(barCharts[0], 'grouping')?.attrs.val;
    if (barDir === 'bar') chartType = 'bar';
    else if (grouping === 'stacked' || grouping === 'percentStacked') chartType = 'stacked_column';
    else chartType = 'column';
  } else if (lineCharts.length > 0) {
    chartType = 'line';
  } else if (areaCharts.length > 0) {
    chartType = 'area';
  } else if (doughnutCharts.length > 0) {
    chartType = 'doughnut';
  } else if (pieCharts.length > 0) {
    chartType = 'pie';
  } else if (scatterCharts.length > 0) {
    chartType = 'scatter';
  }
  if (!chartType) return null;

  // Identify secondary (right-side) value axis IDs for dual-axis combo charts
  const rightAxisIds = new Set<string>();
  for (const valAx of findChildren(plotArea, 'valAx')) {
    const pos = findChild(valAx, 'axPos')?.attrs.val;
    const axId = findChild(valAx, 'axId')?.attrs.val;
    if (pos === 'r' && axId) rightAxisIds.add(axId);
  }

  // Extract chart title
  const titleNode = findChild(chartNode, 'title');
  const titleTextParts = findAllDesc(titleNode, 't').map((n) => n.text);
  const titleFromRef = findDesc(titleNode, 'v')?.text ?? '';
  const title = (titleTextParts.join('').trim() || titleFromRef.trim() || fallbackName || '数据图表').trim();

  // Legend configuration
  const legendNode = findChild(chartNode, 'legend');
  const showLegend = Boolean(legendNode);
  const legPosRaw = findChild(legendNode, 'legendPos')?.attrs.val;
  const legendPosition: 'top' | 'bottom' | 'right' =
    legPosRaw === 't' ? 'top' : legPosRaw === 'r' || legPosRaw === 'tr' ? 'right' : 'bottom';

  let showDataLabels = false;
  let smooth = false;
  let categoriesRange: string | undefined;
  const seriesSpecs: SheetChartSeriesSpec[] = [];

  const chartGroups: Array<{ node: XmlNode; kind: 'column' | 'line' }> = [
    ...barCharts.map((node) => ({ node, kind: 'column' as const })),
    ...lineCharts.map((node) => ({ node, kind: 'line' as const })),
    ...areaCharts.map((node) => ({ node, kind: 'line' as const })),
    ...pieCharts.map((node) => ({ node, kind: 'column' as const })),
    ...doughnutCharts.map((node) => ({ node, kind: 'column' as const })),
    ...scatterCharts.map((node) => ({ node, kind: 'line' as const })),
  ];

  for (const grp of chartGroups) {
    const grpDl = findChild(grp.node, 'dLbls');
    if (
      findChild(grpDl, 'showVal')?.attrs.val === '1' ||
      findChild(grpDl, 'showPercent')?.attrs.val === '1'
    ) {
      showDataLabels = true;
    }
    const grpAxIds = findChildren(grp.node, 'axId').map((a) => a.attrs.val);
    const isRightAxis = grpAxIds.some((id) => id && rightAxisIds.has(id));

    for (const ser of findChildren(grp.node, 'ser')) {
      const serDl = findChild(ser, 'dLbls');
      if (
        findChild(serDl, 'showVal')?.attrs.val === '1' ||
        findChild(serDl, 'showPercent')?.attrs.val === '1'
      ) {
        showDataLabels = true;
      }
      if (findChild(ser, 'smooth')?.attrs.val === '1') {
        smooth = true;
      }

      const valNode = findChild(ser, 'val') ?? findChild(ser, 'yVal');
      const valuesFormula = findDesc(valNode, 'f')?.text?.trim();
      if (!valuesFormula) continue;

      if (!categoriesRange) {
        const catNode = findChild(ser, 'cat') ?? findChild(ser, 'xVal');
        const catFormula = findDesc(catNode, 'f')?.text?.trim();
        if (catFormula) categoriesRange = catFormula;
      }

      const txNode = findChild(ser, 'tx');
      const txVal = findChild(txNode, 'v')?.text?.trim() || findDesc(findChild(txNode, 'strRef'), 'v')?.text?.trim();

      const spPr = findChild(ser, 'spPr');
      const color =
        resolveDrawingColor(findChild(spPr, 'solidFill'), theme) ??
        resolveDrawingColor(findChild(findChild(spPr, 'ln'), 'solidFill'), theme);

      seriesSpecs.push({
        ...(txVal ? { name: txVal } : {}),
        valuesRange: valuesFormula,
        ...(color ? { color } : {}),
        ...(chartType === 'combo' ? { seriesType: grp.kind, yAxis: isRightAxis ? 'right' : 'left' } : {}),
      });
    }
  }

  if (seriesSpecs.length === 0) return null;

  return {
    id: chartId,
    sheetId,
    chartType,
    title,
    ...(categoriesRange ? { categoriesRange } : {}),
    series: seriesSpecs,
    anchorRow: anchor.anchorRow,
    anchorCol: anchor.anchorCol,
    anchorRowOffset: anchor.anchorRowOffset,
    anchorColOffset: anchor.anchorColOffset,
    colSpan: anchor.colSpan,
    rowSpan: anchor.rowSpan,
    customSized: anchor.customSized,
    x: anchor.x,
    y: anchor.y,
    w: anchor.w,
    h: anchor.h,
    showLegend,
    legendPosition,
    showDataLabels,
    ...(smooth ? { smooth: true } : {}),
    palette: 'business',
  };
}

// ============================================================================
// Main High-Fidelity XLSX -> UniverYjsModel Importer
// ============================================================================
let idSeq = 0;
function fastStableId(prefix: 'r' | 'c'): string {
  idSeq = (idSeq + 1) % 10_000_000;
  return `${prefix}${idSeq.toString(36)}`;
}

export async function populateSheetYDocFromXlsxHighFidelity(params: {
  ydoc: Y.Doc;
  docId: string;
  title: string;
  buffer: Buffer;
  storeMediaAsset?: StoreMediaAssetFn;
}): Promise<string> {
  const { ydoc, docId, title, buffer, storeMediaAsset } = params;

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw Object.assign(new Error('无法解析 .xlsx 表格，请确认文件未损坏且未设置打开密码'), {
      statusCode: 400,
    });
  }

  // Locate workbook.xml via _rels/.rels (fallback xl/workbook.xml)
  const rootRels = await readRels(zip, '');
  let wbPath = 'xl/workbook.xml';
  for (const rel of rootRels.values()) {
    if (rel.type.endsWith('/officeDocument')) {
      wbPath = rel.target;
      break;
    }
  }
  const wbXml = await readZipText(zip, wbPath);
  if (!wbXml) {
    throw Object.assign(new Error('无法解析 .xlsx 表格（缺少 workbook.xml），请确认文件未损坏或未加密'), {
      statusCode: 400,
    });
  }
  const wbRels = await readRels(zip, wbPath);
  const wbTree = parseXmlTree(wbXml);
  const wbNode = findChild(wbTree, 'workbook') ?? wbTree;

  const wbPr = findChild(wbNode, 'workbookPr');
  const isDate1904 = wbPr?.attrs.date1904 === '1' || wbPr?.attrs.date1904 === 'true';

  const bookView = findChild(findChild(wbNode, 'bookViews'), 'workbookView');
  const activeTabIdx = bookView?.attrs.activeTab !== undefined ? Number(bookView.attrs.activeTab) : -1;

  // Read theme, styles, sharedStrings
  let themePath: string | undefined;
  let stylesPath: string | undefined;
  let sharedStringsPath: string | undefined;
  for (const rel of wbRels.values()) {
    if (rel.type.endsWith('/theme')) themePath = rel.target;
    else if (rel.type.endsWith('/styles')) stylesPath = rel.target;
    else if (rel.type.endsWith('/sharedStrings')) sharedStringsPath = rel.target;
  }
  const theme = parseTheme(await readZipText(zip, themePath ?? 'xl/theme/theme1.xml'));
  const styles = parseStylesXml(await readZipText(zip, stylesPath ?? 'xl/styles.xml'), theme);
  const sharedStrings = parseSharedStringsXml(
    await readZipText(zip, sharedStringsPath ?? 'xl/sharedStrings.xml'),
    styles.colorCtx,
  );

  // Sheet directory
  interface SheetEntry {
    index: number;
    sheetId: string;
    name: string;
    hidden: number; // 0 visible, 1 hidden, 2 veryHidden
    partPath: string;
    rels: Map<string, RelEntry>;
    wsXml?: string;
    tables: ParsedTable[];
  }

  const sheetEntries: SheetEntry[] = [];
  const sheetNodes = findChildren(findChild(wbNode, 'sheets'), 'sheet');
  const sheetNameToId = new Map<string, string>();
  const allTablesByLowerName = new Map<string, ParsedTable>();

  for (let i = 0; i < sheetNodes.length; i++) {
    const sn = sheetNodes[i];
    const rId = sn.attrs['r:id'] ?? sn.attrs.id ?? '';
    const rel = wbRels.get(rId);
    if (!rel || !rel.type.endsWith('/worksheet')) continue; // skip chartsheets/dialogsheets cleanly
    const sheetId = `sheet_${String(sheetEntries.length + 1).padStart(2, '0')}`;
    const name = sn.attrs.name || `工作表${sheetEntries.length + 1}`;
    const state = sn.attrs.state;
    const hidden = state === 'veryHidden' ? 2 : state === 'hidden' ? 1 : 0;
    const rels = await readRels(zip, rel.target);
    const tables: ParsedTable[] = [];
    for (const sRel of rels.values()) {
      if (sRel.type.endsWith('/table')) {
        const tXml = await readZipText(zip, sRel.target);
        if (tXml) {
          const parsed = parseTableXml(tXml, sheetId, name);
          if (parsed) {
            tables.push(parsed);
            if (parsed.name) allTablesByLowerName.set(parsed.name.toLowerCase(), parsed);
          }
        }
      }
    }
    // Load wsXml lazily per sheet inside the loop below to avoid holding all raw XML strings in RAM simultaneously
    sheetEntries.push({ index: i, sheetId, name, hidden, partPath: rel.target, rels, tables });
    sheetNameToId.set(name.toLowerCase(), sheetId);
  }

  // Deduplicated style registry + O(1) cellXfs styleId cache
  const stylesDict: Record<string, UniverStyle> = {};
  const styleSigToId = new Map<string, string>();
  const xfStyleIdCache = new Map<number, string | undefined>();
  const registerStyle = (st: UniverStyle): string | undefined => {
    const cleaned: Record<string, unknown> = {};
    let count = 0;
    for (const [k, v] of Object.entries(st)) {
      if (v !== undefined) {
        cleaned[k] = v;
        count++;
      }
    }
    if (count === 0) return undefined;
    const sig = JSON.stringify(cleaned);
    const hit = styleSigToId.get(sig);
    if (hit) return hit;
    const id = `xs_${styleSigToId.size + 1}`;
    styleSigToId.set(sig, id);
    stylesDict[id] = cleaned as UniverStyle;
    return id;
  };
  const getCachedXfStyleId = (sIdx: number): string | undefined => {
    if (sIdx <= 0 || !styles.cellXfs[sIdx]) return undefined;
    if (xfStyleIdCache.has(sIdx)) return xfStyleIdCache.get(sIdx);
    const id = registerStyle(styles.cellXfs[sIdx].style);
    xfStyleIdCache.set(sIdx, id);
    return id;
  };

  // Parse workbook-level & sheet-level <definedNames> into SHEET_DEFINED_NAME_PLUGIN
  const definedNameResource: Record<string, SheetDefinedName> = {};
  const sheetIndexToId = new Map<number, string>();
  for (const se of sheetEntries) sheetIndexToId.set(se.index, se.sheetId);
  let dnSeq = 0;
  for (const dn of findChildren(findChild(wbNode, 'definedNames'), 'definedName')) {
    const name = dn.attrs.name?.trim();
    const formulaOrRefString = dn.text.trim();
    if (!name || !formulaOrRefString) continue;
    const id = `dn_${++dnSeq}`;
    const rawLocalIdx = dn.attrs.localSheetId !== undefined ? Number(dn.attrs.localSheetId) : undefined;
    const mappedLocalSheetId =
      rawLocalIdx !== undefined && Number.isInteger(rawLocalIdx)
        ? sheetIndexToId.get(rawLocalIdx)
        : 'AllDefaultWorkbook';
    definedNameResource[id] = {
      id,
      name,
      formulaOrRefString: formulaOrRefString.startsWith('=') ? formulaOrRefString : `=${formulaOrRefString}`,
      ...(dn.attrs.comment ? { comment: dn.attrs.comment } : {}),
      ...(mappedLocalSheetId ? { localSheetId: mappedLocalSheetId } : {}),
      ...(dn.attrs.hidden === '1' || dn.attrs.hidden === 'true' ? { hidden: true } : {}),
    };
  }

  // Deduplicated media asset cache
  const mediaUrlCache = new Map<string, { source: string; sourceType: 'URL' | 'BASE64' } | null>();
  const resolveMediaSource = async (
    mediaPath: string,
  ): Promise<{ source: string; sourceType: 'URL' | 'BASE64' } | null> => {
    if (mediaUrlCache.has(mediaPath)) return mediaUrlCache.get(mediaPath)!;
    const ext = mediaPath.split('.').pop()?.toLowerCase() ?? '';
    const mimeType = IMAGE_MIME_BY_EXT[ext];
    if (!mimeType) {
      mediaUrlCache.set(mediaPath, null);
      return null;
    }
    const buf = await readZipBuffer(zip, mediaPath);
    if (!buf || buf.byteLength === 0) {
      mediaUrlCache.set(mediaPath, null);
      return null;
    }
    if (storeMediaAsset) {
      try {
        const stored = await storeMediaAsset({ buffer: buf, mimeType });
        const url = stored.url ?? `/api/assets/${stored.id}`;
        const entry = { source: url, sourceType: 'URL' as const };
        mediaUrlCache.set(mediaPath, entry);
        return entry;
      } catch {
        // Fallback to inline base64 data URI if asset storage fails
      }
    }
    const entry = {
      source: `data:${mimeType};base64,${buf.toString('base64')}`,
      sourceType: 'BASE64' as const,
    };
    mediaUrlCache.set(mediaPath, entry);
    return entry;
  };

  // Plugin resources aggregated across all sheets
  const drawingResource: Record<string, { data: Record<string, unknown>; order: string[] }> = {};
  const filterResource: Record<string, unknown> = {};
  // Preserve table definitions for a lossless XLSX export. Univer renders
  // table styles as cell styles, while ExcelJS needs the original range and
  // table name to recreate a structured table.
  const tableResource: Record<string, Array<Record<string, unknown>>> = {};
  const noteResource: Record<string, Record<number, Record<number, unknown>>> = {};
  const cfResource: Record<string, Array<Record<string, unknown>>> = {};
  const dvResource: Record<string, Array<Record<string, unknown>>> = {};
  const importedCharts: SheetChartConfig[] = [];

  let totalCells = 0;
  let totalImages = 0;
  let totalTables = 0;
  let totalCharts = 0;
  let activeSheetId: string | undefined;
  let firstVisibleSheetId: string | undefined;

  const workbook = ydoc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
  const sheetOrder = new Y.Array<string>();
  const sheetsMap = new Y.Map<Y.Map<unknown>>();

  interface PreparedSheet {
    sheetId: string;
    name: string;
    rowCount: number;
    colCount: number;
    metaEntries: Array<[string, unknown]>;
    rowData: Record<number, SheetRowData>;
    columnData: Record<number, SheetColumnData>;
    cells: Array<{ r: number; c: number; cell: SheetCellData }>;
    merges: CellRange[];
  }
  const preparedSheets: PreparedSheet[] = [];

  for (const entry of sheetEntries) {
    if (entry.hidden === 0 && !firstVisibleSheetId) firstVisibleSheetId = entry.sheetId;
    if (entry.index === activeTabIdx && entry.hidden === 0) activeSheetId = entry.sheetId;

    const wsXml = await readZipText(zip, entry.partPath);
    if (!wsXml) {
      preparedSheets.push({
        sheetId: entry.sheetId,
        name: entry.name,
        rowCount: 100,
        colCount: 26,
        metaEntries: [['name', entry.name], ['hidden', entry.hidden]],
        rowData: {},
        columnData: {},
        cells: [],
        merges: [],
      });
      continue;
    }

    const resolvedTableStyles = entry.tables.map((t) => resolveTableStyleDef(t, styles));
    interface TableLookupHit {
      tbl: ParsedTable;
      ts: ResolvedTableStyle | undefined;
    }
    const findTableAt = (r: number, c: number): TableLookupHit | undefined => {
      for (let ti = 0; ti < entry.tables.length; ti++) {
        const t = entry.tables[ti];
        if (r >= t.range.startRow && r <= t.range.endRow && c >= t.range.startCol && c <= t.range.endCol) {
          return { tbl: t, ts: resolvedTableStyles[ti] };
        }
      }
      return undefined;
    };

    // Single-pass streaming SAX worksheet parser:
    //  - Outside <sheetData>: builds compact metadata XmlNode tree (views, cols, merges, hyperlinks, CF, DV, print).
    //  - Inside <sheetData>: streams every <row> and <c> with ZERO XmlNode retention so 30k+ cell workbooks
    //    consume minimal RAM and finish in a fraction of DOM-parse time!
    const rowData: Record<number, SheetRowData> = {};
    const sharedFormulas = new Map<string, { masterRow: number; masterCol: number; formula: string }>();
    const pendingSharedSlaves: Array<{ r: number; c: number; si: string }> = [];
    const arrayFormulaRanges: CellRange[] = [];
    const parsedCellMap = new Map<string, { r: number; c: number; cell: SheetCellData }>();
    const rowStyleByIdx = new Map<number, number>();
    let maxRow = 0;
    let maxCol = 0;

    const wsRoot: XmlNode = { name: '#root', attrs: {}, children: [], text: '' };
    const metaStack: XmlNode[] = [wsRoot];
    let inSheetData = false;
    let sheetDataDepth = 0;

    // Streaming <row> / <c> state
    let autoRow = 0;
    let curRowIdx = -1;
    let autoCol = -1;
    let inCell = false;
    let curCellCol = -1;
    let curCellSIdx = -1;
    let curCellTAttr = 'n';
    let inV = false;
    let hasV = false;
    let vBuf = '';
    let inF = false;
    let hasF = false;
    let fBuf = '';
    let fType: string | undefined;
    let fSi: string | undefined;
    let fRef: string | undefined;
    let inIs = false;
    let inIsR = false;
    let inIsT = false;
    let inIsRPh = false;
    let isPlainBuf = '';
    let isRunBuf = '';
    let isRuns: RichRun[] = [];
    let isHasRuns = false;
    let isRPrDepth = 0;
    let isRPrStack: XmlNode[] = [];
    let isCurrentRPr: XmlNode | undefined;

    const extractAttrs = (rawAttrs: Record<string, unknown>): Record<string, string> => {
      const attrs: Record<string, string> = {};
      for (const [k, v] of Object.entries(rawAttrs)) {
        const val = typeof v === 'string' ? v : String(v);
        attrs[k] = val;
        const ln = localName(k);
        if (ln !== k && attrs[ln] === undefined) attrs[ln] = val;
      }
      return attrs;
    };

    const emitStreamedCell = () => {
      const rIdx = curRowIdx;
      const cIdx = curCellCol;
      if (rIdx < 0 || rIdx > 200_000 || cIdx < 0 || cIdx > 2_000) return;

      const sIdx = curCellSIdx;
      const tAttr = curCellTAttr;
      const tblHit = entry.tables.length > 0 ? findTableAt(rIdx, cIdx) : undefined;
      const xf = sIdx >= 0 && styles.cellXfs[sIdx] ? styles.cellXfs[sIdx] : undefined;

      let v: string | number | boolean | undefined;
      let t: number | undefined;
      let richRuns: RichRun[] | undefined;
      let formula: string | undefined;
      let isoDateFmt: string | undefined;

      let deferredSharedSi: string | undefined;
      if (hasF) {
        let rawF = fBuf.trim();
        if (fType === 'shared' && fSi !== undefined) {
          if (rawF) {
            sharedFormulas.set(fSi, { masterRow: rIdx, masterCol: cIdx, formula: rawF });
          } else {
            const master = sharedFormulas.get(fSi);
            if (master) {
              rawF = shiftA1Formula(master.formula, rIdx - master.masterRow, cIdx - master.masterCol);
            } else {
              // Out-of-order shared formula slave (WPS / Apache POI): resolve after sheetData finishes
              deferredSharedSi = fSi;
            }
          }
        } else if (fType === 'array' && fRef) {
          const ar = parseRangeRef(fRef);
          if (ar && (ar.endRow > ar.startRow || ar.endCol > ar.startCol)) {
            arrayFormulaRanges.push(ar);
          }
        }
        if (rawF) {
          if (isExternalWorkbookFormula(rawF)) {
            // Preserve cached value rather than storing broken `[1]Sheet!A1` external formula
            formula = undefined;
          } else {
            const rewritten = translateStructuredReferences(
              rawF,
              entry.sheetId,
              rIdx,
              cIdx,
              allTablesByLowerName,
              entry.tables,
            );
            formula = rewritten.startsWith('=') ? rewritten : `=${rewritten}`;
          }
        }
      }

      if (tAttr === 's' && hasV) {
        const ssItem = sharedStrings[Number(vBuf)];
        if (ssItem) {
          v = decodeOoxmlUnicodeEscapes(ssItem.text);
          richRuns = ssItem.runs?.map((rn) => ({ ...rn, text: decodeOoxmlUnicodeEscapes(rn.text) }));
          t = 1;
        }
      } else if (tAttr === 'inlineStr') {
        if (isHasRuns && isRuns.length > 0) {
          const decodedRuns = isRuns.map((rn) => ({ ...rn, text: decodeOoxmlUnicodeEscapes(rn.text) }));
          const hasAnyRunStyle = decodedRuns.some((rn) => rn.ts && Object.keys(rn.ts).length > 0);
          v = decodedRuns.map((rn) => rn.text).join('');
          richRuns = hasAnyRunStyle ? decodedRuns : undefined;
        } else {
          v = decodeOoxmlUnicodeEscapes(isPlainBuf);
        }
        t = 1;
      } else if (tAttr === 'str' && hasV) {
        v = decodeOoxmlUnicodeEscapes(vBuf);
        t = 1;
      } else if (tAttr === 'b' && hasV) {
        v = vBuf === '1' || vBuf.toLowerCase() === 'true' ? 1 : 0;
        t = 3;
      } else if (tAttr === 'e' && hasV) {
        v = vBuf;
        t = 1;
      } else if (tAttr === 'd' && hasV) {
        const parsedDate = parseIsoDateToExcelSerial(vBuf, isDate1904);
        if (parsedDate) {
          v = parsedDate.serial;
          t = 2;
          if (!xf?.isDateNumFmt) {
            isoDateFmt = parsedDate.hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd';
          }
        } else {
          v = vBuf;
          t = 1;
        }
      } else if (hasV && vBuf !== '') {
        const num = Number(vBuf);
        if (Number.isFinite(num)) {
          v = num;
          t = 2;
        } else {
          v = vBuf;
          t = 1;
        }
      }

      const hasContent = v !== undefined || formula !== undefined || deferredSharedSi !== undefined;
      let styleId: string | undefined;
      let effectiveStyleForRich: UniverStyle | undefined;

      // O(1) fast path for standard non-table cells (99% of cells on large workbooks!)
      if (!tblHit && !isoDateFmt) {
        if (xf && sIdx > 0) {
          const hasVisibleBoxStyle = Boolean(xf.style.bg || xf.style.bd);
          if (!hasContent && !hasVisibleBoxStyle) return;
          styleId = getCachedXfStyleId(sIdx);
          if (!hasContent && !styleId) return;
          if (richRuns) effectiveStyleForRich = xf.style;
        } else {
          if (!hasContent) return;
        }
      } else {
        let effectiveStyle: UniverStyle = {};
        let isTableHeader = false;
        let tableBgDark = false;
        if (tblHit) {
          const res = computeTableCellStyle(tblHit.tbl, tblHit.ts, rIdx, cIdx, styles);
          effectiveStyle = res.style;
          isTableHeader = res.isHeaderRow;
          tableBgDark = isDarkHex(effectiveStyle.bg?.rgb);
        }
        if (xf && sIdx > 0) {
          effectiveStyle = mergeUniverStyle(effectiveStyle, xf.style, {
            preserveBaseColorIfLight: isTableHeader && tableBgDark,
            overlayHasExplicitColor: xf.hasExplicitFontColor && !isDarkHex(xf.style.cl?.rgb),
          });
          if (xf.hasExplicitFill && !isDarkHex(xf.style.bg?.rgb) && xf.style.cl) {
            effectiveStyle.cl = xf.style.cl;
          }
          if (isTableHeader && tableBgDark && xf.hasExplicitFontColor && xf.style.cl) {
            const cHex = xf.style.cl.rgb.toUpperCase();
            if (cHex !== '#000000' || xf.hasExplicitFill) effectiveStyle.cl = xf.style.cl;
          }
        } else if (!xf && rowStyleByIdx.has(rIdx) && tblHit) {
          effectiveStyle = mergeUniverStyle(effectiveStyle, styles.cellXfs[rowStyleByIdx.get(rIdx)!].style);
        }
        if (isoDateFmt && !effectiveStyle.n) {
          effectiveStyle = { ...effectiveStyle, n: { pattern: isoDateFmt } };
        }
        const hasVisibleBoxStyle = Boolean(effectiveStyle.bg || effectiveStyle.bd);
        if (!hasContent && !hasVisibleBoxStyle) return;
        styleId = registerStyle(effectiveStyle);
        if (!hasContent && !styleId) return;
        if (richRuns) effectiveStyleForRich = effectiveStyle;
      }

      const displayStr = typeof v === 'string' ? v : v !== undefined ? String(v) : '';
      const cell: SheetCellData = {};
      if (!formula && richRuns && displayStr) {
        cell.p = buildUniverRichDoc(displayStr, richRuns, undefined, effectiveStyleForRich);
        cell.v = v;
        if (t !== undefined) cell.t = t;
      } else {
        if (formula) cell.f = formula;
        if (v !== undefined) cell.v = v;
        if (t !== undefined && v !== undefined) cell.t = t;
      }
      if (styleId) cell.s = styleId;

      parsedCellMap.set(`${rIdx}:${cIdx}`, { r: rIdx, c: cIdx, cell });
      if (deferredSharedSi !== undefined) {
        pendingSharedSlaves.push({ r: rIdx, c: cIdx, si: deferredSharedSi });
      }
      if (rIdx > maxRow) maxRow = rIdx;
      if (cIdx > maxCol) maxCol = cIdx;
    };

    const wsParser = new SaxesParser({ xmlns: false });
    wsParser.on('opentag', (tag) => {
      const name = localName(tag.name);
      if (!inSheetData) {
        if (name === 'sheetData') {
          inSheetData = true;
          sheetDataDepth = 1;
          return;
        }
        const node: XmlNode = { name, attrs: extractAttrs(tag.attributes), children: [], text: '' };
        metaStack[metaStack.length - 1].children.push(node);
        metaStack.push(node);
        return;
      }

      sheetDataDepth++;
      if (isRPrDepth > 0) {
        const node: XmlNode = { name, attrs: extractAttrs(tag.attributes), children: [], text: '' };
        isRPrStack[isRPrStack.length - 1].children.push(node);
        isRPrStack.push(node);
        isRPrDepth++;
        return;
      }

      if (name === 'row' && sheetDataDepth === 2) {
        const rawR = tag.attributes.r as string | undefined;
        const rNum = rawR ? Number(rawR) : autoRow + 1;
        autoRow = rNum;
        curRowIdx = rNum - 1;
        autoCol = -1;
        if (curRowIdx >= 0 && curRowIdx <= 200_000) {
          const rd: SheetRowData = {};
          const rawHt = tag.attributes.ht as string | undefined;
          const rawCustomHeight = tag.attributes.customHeight as string | undefined;
          const isExplicitCustomHeight = rawCustomHeight === '1' || rawCustomHeight === 'true';
          if (rawHt !== undefined) {
            const ht = Number(rawHt);
            if (Number.isFinite(ht) && ht === 0) {
              rd.hd = 1;
            } else if (Number.isFinite(ht) && ht > 0) {
              rd.h = Math.max(2, Math.min(800, Math.round((ht * 4) / 3)));
              // Only lock ia: 0 when customHeight="1"; otherwise allow Univer auto-height for wrapped text!
              rd.ia = isExplicitCustomHeight ? 0 : 1;
            }
          }
          const rawHidden = tag.attributes.hidden as string | undefined;
          if (rawHidden === '1' || rawHidden === 'true') rd.hd = 1;
          if (tag.attributes.customFormat === '1' && tag.attributes.s !== undefined) {
            const rsIdx = Number(tag.attributes.s);
            if (rsIdx > 0 && styles.cellXfs[rsIdx]) {
              rowStyleByIdx.set(curRowIdx, rsIdx);
              const sid = getCachedXfStyleId(rsIdx);
              if (sid) rd.s = sid;
            }
          }
          if (Object.keys(rd).length > 0) {
            rowData[curRowIdx] = rd;
            if (curRowIdx > maxRow) maxRow = curRowIdx;
          }
        }
      } else if (name === 'c' && sheetDataDepth === 3) {
        inCell = true;
        const rawRef = tag.attributes.r as string | undefined;
        const pos = rawRef ? parseCellRef(rawRef) : { row: curRowIdx, col: autoCol + 1 };
        curCellCol = pos ? pos.col : -1;
        if (pos) autoCol = pos.col;
        const rawS = tag.attributes.s as string | undefined;
        curCellSIdx = rawS !== undefined ? Number(rawS) : -1;
        curCellTAttr = (tag.attributes.t as string | undefined) ?? 'n';
        inV = false;
        hasV = false;
        vBuf = '';
        inF = false;
        hasF = false;
        fBuf = '';
        fType = undefined;
        fSi = undefined;
        fRef = undefined;
        inIs = false;
        inIsR = false;
        inIsT = false;
        inIsRPh = false;
        isPlainBuf = '';
        isRunBuf = '';
        isRuns = [];
        isHasRuns = false;
        isCurrentRPr = undefined;
      } else if (inCell && name === 'v') {
        inV = true;
        hasV = true;
        vBuf = '';
      } else if (inCell && name === 'f') {
        inF = true;
        hasF = true;
        fBuf = '';
        fType = tag.attributes.t as string | undefined;
        fSi = tag.attributes.si as string | undefined;
        fRef = tag.attributes.ref as string | undefined;
      } else if (inCell && name === 'is') {
        inIs = true;
      } else if (inIs && name === 'rPh') {
        inIsRPh = true;
      } else if (inIs && !inIsRPh && name === 'r') {
        inIsR = true;
        isHasRuns = true;
        isRunBuf = '';
        isCurrentRPr = undefined;
      } else if (inIsR && !inIsRPh && name === 'rPr') {
        const node: XmlNode = { name: 'rPr', attrs: {}, children: [], text: '' };
        isCurrentRPr = node;
        isRPrStack = [node];
        isRPrDepth = 1;
      } else if (inIs && !inIsRPh && name === 't') {
        inIsT = true;
      }
    });

    wsParser.on('text', (txt) => {
      if (!inSheetData) {
        metaStack[metaStack.length - 1].text += txt;
        return;
      }
      if (isRPrDepth > 0) {
        isRPrStack[isRPrStack.length - 1].text += txt;
        return;
      }
      if (inV) vBuf += txt;
      else if (inF) fBuf += txt;
      else if (inIsT) {
        if (inIsR) isRunBuf += txt;
        else isPlainBuf += txt;
      }
    });

    wsParser.on('cdata', (txt) => {
      if (!inSheetData) {
        metaStack[metaStack.length - 1].text += txt;
        return;
      }
      if (inV) vBuf += txt;
      else if (inF) fBuf += txt;
      else if (inIsT) {
        if (inIsR) isRunBuf += txt;
        else isPlainBuf += txt;
      }
    });

    wsParser.on('closetag', (tag) => {
      const name = localName(tag.name);
      if (!inSheetData) {
        if (metaStack.length > 1) metaStack.pop();
        return;
      }
      if (isRPrDepth > 0) {
        isRPrStack.pop();
        isRPrDepth--;
        sheetDataDepth--;
        return;
      }
      if (name === 'v') inV = false;
      else if (name === 'f') inF = false;
      else if (inIs && name === 'rPh') inIsRPh = false;
      else if (inIs && !inIsRPh && name === 't') inIsT = false;
      else if (inIsR && !inIsRPh && name === 'r') {
        inIsR = false;
        isRuns.push({
          text: isRunBuf,
          ts: isCurrentRPr ? parseFontNode(isCurrentRPr, styles.colorCtx, false) : undefined,
        });
        isRunBuf = '';
        isCurrentRPr = undefined;
      } else if (inIs && name === 'is') {
        inIs = false;
        inIsRPh = false;
      } else if (inCell && name === 'c' && sheetDataDepth === 3) {
        emitStreamedCell();
        inCell = false;
      } else if (name === 'row' && sheetDataDepth === 2) {
        curRowIdx = -1;
      }
      sheetDataDepth--;
      if (sheetDataDepth <= 0) {
        inSheetData = false;
      }
    });

    wsParser.on('error', () => {
      // Ignore minor non-fatal quirks in third-party ERP/WPS spreadsheets
    });
    wsParser.write(wsXml).close();

    // Post-sheetData pass 1: resolve out-of-order shared formula slaves whose master appeared later in XML
    if (pendingSharedSlaves.length > 0) {
      for (const slave of pendingSharedSlaves) {
        const master = sharedFormulas.get(slave.si);
        if (!master) continue;
        const shifted = shiftA1Formula(master.formula, slave.r - master.masterRow, slave.c - master.masterCol);
        if (!shifted || isExternalWorkbookFormula(shifted)) continue;
        const rewritten = translateStructuredReferences(
          shifted,
          entry.sheetId,
          slave.r,
          slave.c,
          allTablesByLowerName,
          entry.tables,
        );
        const rec = parsedCellMap.get(`${slave.r}:${slave.c}`);
        if (rec) {
          rec.cell.f = rewritten.startsWith('=') ? rewritten : `=${rewritten}`;
          delete rec.cell.p;
        }
      }
    }

    // Post-sheetData pass 2: prevent static cached spill cells inside array formula ranges from triggering #SPILL!
    for (const ar of arrayFormulaRanges) {
      const rEnd = Math.min(ar.endRow, ar.startRow + 2000);
      const cEnd = Math.min(ar.endCol, ar.startCol + 200);
      for (let r = ar.startRow; r <= rEnd; r++) {
        for (let c = ar.startCol; c <= cEnd; c++) {
          if (r === ar.startRow && c === ar.startCol) continue;
          const spillRec = parsedCellMap.get(`${r}:${c}`);
          if (spillRec && !spillRec.cell.f) {
            delete spillRec.cell.v;
            delete spillRec.cell.t;
            delete spillRec.cell.p;
          }
        }
      }
    }

    const wsNode = findChild(wsRoot, 'worksheet') ?? wsRoot;

    // 1. sheetPr (tabColor)
    const sheetPr = findChild(wsNode, 'sheetPr');
    const tabColor = resolveSpreadsheetColor(findChild(sheetPr, 'tabColor'), styles.colorCtx);

    // 2. sheetViews (showGridLines, showRowColHeaders, zoomScale, rightToLeft, tabSelected, freeze pane)
    const view = findChild(findChild(wsNode, 'sheetViews'), 'sheetView');
    const showGridlines = view?.attrs.showGridLines === '0' || view?.attrs.showGridLines === 'false' ? 0 : 1;
    const hideHeaders = view?.attrs.showRowColHeaders === '0' || view?.attrs.showRowColHeaders === 'false';
    const rightToLeft = view?.attrs.rightToLeft === '1' ? 1 : 0;
    const zoomScale = view?.attrs.zoomScale ? Number(view.attrs.zoomScale) : 100;
    const zoomRatio =
      Number.isFinite(zoomScale) && zoomScale >= 25 && zoomScale <= 400
        ? Math.round(zoomScale) / 100
        : 1;
    const printOptionsNode = findChild(wsNode, 'printOptions');
    const pageMarginsNode = findChild(wsNode, 'pageMargins');
    const pageSetupNode = findChild(wsNode, 'pageSetup');
    const headerFooterNode = findChild(wsNode, 'headerFooter');
    if (!activeSheetId && view?.attrs.tabSelected === '1' && entry.hidden === 0) {
      activeSheetId = entry.sheetId;
    }
    const pane = findChild(view, 'pane');
    let freeze: { xSplit: number; ySplit: number; startRow: number; startColumn: number } | undefined;
    if (pane && (pane.attrs.state === 'frozen' || pane.attrs.state === 'frozenSplit')) {
      const xSplit = Math.max(0, Math.round(Number(pane.attrs.xSplit ?? 0)));
      const ySplit = Math.max(0, Math.round(Number(pane.attrs.ySplit ?? 0)));
      const viewTopLeft = view?.attrs.topLeftCell ? parseCellRef(view.attrs.topLeftCell) : null;
      if (xSplit > 0 || ySplit > 0) {
        // Univer computes top-left visible frozen cell as (startRow - ySplit, startColumn - xSplit).
        // Never use scrolled pane@topLeftCell here, or rows 1..N vanish permanently above the freeze line!
        freeze = {
          xSplit,
          ySplit,
          startRow: (viewTopLeft?.row ?? 0) + ySplit,
          startColumn: (viewTopLeft?.col ?? 0) + xSplit,
        };
      }
    }

    // 3. sheetFormatPr (defaults with ECMA-376 +5px padding)
    const fmtPr = findChild(wsNode, 'sheetFormatPr');
    const rawDefColW = fmtPr?.attrs.defaultColWidth ? Number(fmtPr.attrs.defaultColWidth) : 8.43;
    const defaultColumnWidth = Math.max(
      24,
      Math.min(300, Math.round((Number.isFinite(rawDefColW) && rawDefColW > 0 ? rawDefColW : 8.43) * styles.mdw + 5)),
    );
    const rawDefRowH = fmtPr?.attrs.defaultRowHeight ? Number(fmtPr.attrs.defaultRowHeight) : 15;
    const defaultRowHeight = Math.max(
      14,
      Math.min(120, Math.round(((Number.isFinite(rawDefRowH) && rawDefRowH > 0 ? rawDefRowH : 15) * 4) / 3)),
    );

    // 4. Dimension (bounded strictly so whole-column A1:J1048576 formatting NEVER allocates 1M Y.Array rows!)
    const dimRef = findChild(wsNode, 'dimension')?.attrs.ref;
    const dimRange = dimRef ? parseRangeRef(dimRef) : null;
    if (dimRange) {
      const safeDimRow = Math.min(dimRange.endRow, Math.max(maxRow + 20, 100), 200_000);
      const safeDimCol = Math.min(dimRange.endCol, Math.max(maxCol + 6, 26), 2_000);
      if (safeDimRow > maxRow) maxRow = safeDimRow;
      if (safeDimCol > maxCol) maxCol = safeDimCol;
    }

    const merges: CellRange[] = [];
    for (const mc of findChildren(findChild(wsNode, 'mergeCells'), 'mergeCell')) {
      const mr = mc.attrs.ref ? parseRangeRef(mc.attrs.ref) : null;
      if (mr) {
        merges.push(mr);
        if (mr.endRow > maxRow) maxRow = mr.endRow;
        if (mr.endCol > maxCol) maxCol = mr.endCol;
      }
    }

    if (entry.tables.length > 0) {
      tableResource[entry.sheetId] = entry.tables.map((tbl) => ({
        name: tbl.name,
        ref: {
          startRow: tbl.range.startRow,
          endRow: tbl.range.endRow,
          startColumn: tbl.range.startCol,
          endColumn: tbl.range.endCol,
        },
        headerRow: tbl.headerRowCount > 0,
        totalsRow: tbl.totalsRowCount > 0,
        styleName: tbl.styleName,
        showFirstColumn: tbl.showFirstColumn,
        showLastColumn: tbl.showLastColumn,
        showRowStripes: tbl.showRowStripes,
        showColumnStripes: tbl.showColumnStripes,
        columns: tbl.columns.map((column) => ({ name: column.name })),
      }));
    }
    for (const tbl of entry.tables) {
      totalTables++;
      if (tbl.range.endRow > maxRow) maxRow = tbl.range.endRow;
      if (tbl.range.endCol > maxCol) maxCol = tbl.range.endCol;
    }

    // 5. O(H) Hyperlink post-pass attaching links cleanly onto streamed cells
    let hlSeq = 0;
    for (const hl of findChildren(findChild(wsNode, 'hyperlinks'), 'hyperlink')) {
      const hr = hl.attrs.ref ? parseRangeRef(hl.attrs.ref) : null;
      if (!hr) continue;
      const rId = hl.attrs['r:id'] ?? hl.attrs.id;
      const rel = rId ? entry.rels.get(rId) : undefined;
      let url = rel?.external ? rel.target : '';
      const location = hl.attrs.location;
      if (url && location && !url.includes('#')) {
        url = `${url}#${location}`;
      } else if (!url && location) {
        const bang = location.indexOf('!');
        if (bang >= 0) {
          const targetSheet = location.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
          const targetRef = location.slice(bang + 1);
          const gid = sheetNameToId.get(targetSheet.toLowerCase());
          if (gid) url = `#gid=${gid}&range=${targetRef}`;
        } else {
          url = `#gid=${entry.sheetId}&range=${location}`;
        }
      }
      if (!url) continue;
      const tooltip = hl.attrs.tooltip || undefined;
      const rEnd = Math.min(hr.endRow, hr.startRow + 200);
      const cEnd = Math.min(hr.endCol, hr.startCol + 50);
      for (let r = hr.startRow; r <= rEnd; r++) {
        for (let c = hr.startCol; c <= cEnd; c++) {
          const key = `${r}:${c}`;
          const existing = parsedCellMap.get(key);
          if (!existing || existing.cell.f) continue;
          const displayStr =
            typeof existing.cell.v === 'string'
              ? existing.cell.v
              : existing.cell.v !== undefined && existing.cell.v !== null
                ? String(existing.cell.v)
                : '';
          if (!displayStr) continue;

          const hlMeta = { id: `hl_${entry.sheetId}_${++hlSeq}`, url, tooltip };
          const baseSt: UniverStyle = existing.cell.s && stylesDict[existing.cell.s] ? { ...stylesDict[existing.cell.s] } : {};
          if (!baseSt.cl) baseSt.cl = { rgb: `#${theme.colors[10] ?? '0563C1'}` };
          if (!baseSt.ul) baseSt.ul = { s: 1 };
          const updatedStyleId = registerStyle(baseSt);
          if (updatedStyleId) existing.cell.s = updatedStyleId;

          if (existing.cell.p && typeof (existing.cell.p as any).body === 'object') {
            const body = (existing.cell.p as any).body;
            const streamLen = typeof body.dataStream === 'string' ? Math.max(0, body.dataStream.length - 2) : displayStr.length;
            if (streamLen > 0) {
              body.customRanges = [
                ...(Array.isArray(body.customRanges) ? body.customRanges : []),
                {
                  rangeId: hlMeta.id,
                  rangeType: 0,
                  startIndex: 0,
                  endIndex: streamLen - 1,
                  properties: {
                    url: hlMeta.url,
                    refId: hlMeta.id,
                    ...(hlMeta.tooltip ? { tooltip: hlMeta.tooltip } : {}),
                  },
                },
              ];
            }
          } else {
            existing.cell.p = buildUniverRichDoc(displayStr, undefined, hlMeta, baseSt);
          }
        }
      }
    }

    // 6. AutoFilter (worksheet-level or first table with explicit <autoFilter>, including <filterColumn> criteria!)
    const wsAf = findChild(wsNode, 'autoFilter');
    let afRange = wsAf?.attrs.ref ? (parseRangeRef(wsAf.attrs.ref) ?? undefined) : undefined;
    if (!afRange) {
      afRange = entry.tables.find((t) => t.autoFilterRef)?.autoFilterRef;
    }
    if (afRange) {
      const filterColumns: Array<Record<string, unknown>> = [];
      if (wsAf) {
        for (const fc of findChildren(wsAf, 'filterColumn')) {
          const colId = Number(fc.attrs.colId);
          if (!Number.isFinite(colId) || colId < 0) continue;
          const filtersNode = findChild(fc, 'filters');
          const customFiltersNode = findChild(fc, 'customFilters');
          if (filtersNode) {
            const vals = findChildren(filtersNode, 'filter')
              .map((f) => f.attrs.val)
              .filter((v): v is string => v !== undefined);
            const blank = filtersNode.attrs.blank === '1' || filtersNode.attrs.blank === 'true';
            if (vals.length > 0 || blank) {
              filterColumns.push({
                colId,
                filters: {
                  ...(vals.length > 0 ? { filters: vals } : {}),
                  ...(blank ? { blank: true } : {}),
                },
              });
            }
          } else if (customFiltersNode) {
            const cFilters = findChildren(customFiltersNode, 'customFilter')
              .map((cf) => ({
                val: cf.attrs.val ?? '',
                ...(cf.attrs.operator ? { operator: cf.attrs.operator } : {}),
              }))
              .slice(0, 2);
            if (cFilters.length > 0) {
              filterColumns.push({
                colId,
                customFilters: {
                  and: customFiltersNode.attrs.and === '1' ? 1 : undefined,
                  customFilters: cFilters,
                },
              });
            }
          }
        }
      }
      filterResource[entry.sheetId] = {
        ref: {
          startRow: afRange.startRow,
          endRow: afRange.endRow,
          startColumn: afRange.startCol,
          endColumn: afRange.endCol,
        },
        ...(filterColumns.length > 0 ? { filterColumns } : {}),
      };
    }

    // 7b. Data Validations
    const dvRules = parseDataValidations(wsNode, entry.sheetId);
    if (dvRules.length > 0) dvResource[entry.sheetId] = dvRules;

    // Fill any un-emitted cells inside Excel Tables so header/stripe backgrounds & borders are complete
    for (let ti = 0; ti < entry.tables.length; ti++) {
      const tbl = entry.tables[ti];
      const ts = resolvedTableStyles[ti];
      const rEnd = Math.min(tbl.range.endRow, tbl.range.startRow + 5_000);
      const cEnd = Math.min(tbl.range.endCol, tbl.range.startCol + 100);
      for (let r = tbl.range.startRow; r <= rEnd; r++) {
        for (let c = tbl.range.startCol; c <= cEnd; c++) {
          const key = `${r}:${c}`;
          if (parsedCellMap.has(key)) continue;
          const { style } = computeTableCellStyle(tbl, ts, r, c, styles);
          const sid = registerStyle(style);
          if (sid) parsedCellMap.set(key, { r, c, cell: { s: sid } });
        }
      }
    }

    // 8. Columns (widths, hidden, default style — capped cleanly to avoid 16,384-col bloat)
    const columnData: Record<number, SheetColumnData> = {};
    const colNodes = findChildren(findChild(wsNode, 'cols'), 'col');
    const colStyleCap = Math.min(256, Math.max(maxCol, 20) + 6);
    for (const cn of colNodes) {
      const min = Math.max(1, Number(cn.attrs.min ?? 1));
      const rawMax = Math.max(min, Number(cn.attrs.max ?? min));
      const isHidden = cn.attrs.hidden === '1' || cn.attrs.hidden === 'true';
      const hasCustomW = cn.attrs.width !== undefined;
      const wVal = hasCustomW ? Number(cn.attrs.width) : undefined;
      const wPx =
        wVal !== undefined && Number.isFinite(wVal)
          ? Math.max(isHidden ? 0 : 4, Math.min(600, Math.round(wVal * styles.mdw + 5)))
          : undefined;
      const csIdx = cn.attrs.style !== undefined ? Number(cn.attrs.style) : -1;
      const isTrailingSpan = rawMax >= 1000;
      const end = isTrailingSpan ? Math.min(rawMax, colStyleCap) : Math.min(rawMax, 512);
      // For huge trailing span (e.g. col 17..16384), only emit if it has a non-default width/hidden/visible style
      if (isTrailingSpan && !isHidden && (wPx === undefined || Math.abs(wPx - defaultColumnWidth) <= 1) && csIdx <= 0) {
        continue;
      }
      let colStyleId: string | undefined;
      if (csIdx > 0 && styles.cellXfs[csIdx]) {
        const cst = styles.cellXfs[csIdx].style;
        // Skip empty-only default font styles on huge trailing spans
        if (!isTrailingSpan || cst.bg || cst.bd) {
          colStyleId = getCachedXfStyleId(csIdx);
        }
      }
      for (let c = min; c <= end; c++) {
        const cIdx = c - 1;
        const cd: SheetColumnData = { ...(columnData[cIdx] ?? {}) };
        if (wPx !== undefined) cd.w = wPx;
        if (isHidden) cd.hd = 1;
        if (colStyleId) cd.s = colStyleId;
        if (Object.keys(cd).length > 0) {
          columnData[cIdx] = cd;
          if (!isTrailingSpan && cIdx > maxCol) maxCol = cIdx;
        }
      }
    }

    // 9. Helper cumulative pixel geometry (skipping hidden cols/rows) for accurate drawing transforms
    const getColWidth = (c: number) => {
      const cd = columnData[c];
      if (cd?.hd === 1) return 0;
      return cd?.w ?? defaultColumnWidth;
    };
    const getRowHeight = (r: number) => {
      const rd = rowData[r];
      if (rd?.hd === 1) return 0;
      return rd?.h ?? defaultRowHeight;
    };
    const colLeftCache: number[] = [0];
    const getColLeft = (c: number) => {
      while (colLeftCache.length <= c) {
        const i = colLeftCache.length - 1;
        colLeftCache.push(colLeftCache[i] + getColWidth(i));
      }
      return colLeftCache[c];
    };
    const rowTopCache: number[] = [0];
    const getRowTop = (r: number) => {
      while (rowTopCache.length <= r) {
        const i = rowTopCache.length - 1;
        rowTopCache.push(rowTopCache[i] + getRowHeight(i));
      }
      return rowTopCache[r];
    };
    const pxToMarker = (x: number, y: number) => {
      let c = 0;
      while (c < 512 && getColLeft(c + 1) <= x) c++;
      let r = 0;
      while (r < 50_000 && getRowTop(r + 1) <= y) r++;
      return {
        column: c,
        columnOffset: Math.round((x - getColLeft(c)) * 100) / 100,
        row: r,
        rowOffset: Math.round((y - getRowTop(r)) * 100) / 100,
      };
    };

    // 10. Drawings (embedded images & floating shapes/textboxes)
    const sheetDrawings: Record<string, unknown> = {};
    const sheetDrawingOrder: string[] = [];
    for (const sRel of entry.rels.values()) {
      if (!sRel.type.endsWith('/drawing')) continue;
      const dXml = await readZipText(zip, sRel.target);
      if (!dXml) continue;
      const dRels = await readRels(zip, sRel.target);
      const dTree = parseXmlTree(dXml);
      const wsDr = findChild(dTree, 'wsDr') ?? dTree;
      let dSeq = 0;

      for (const anchor of wsDr.children) {
        if (
          anchor.name !== 'twoCellAnchor' &&
          anchor.name !== 'oneCellAnchor' &&
          anchor.name !== 'absoluteAnchor'
        ) {
          continue;
        }
        const readMarker = (tag: string) => {
          const m = findChild(anchor, tag);
          if (!m) return null;
          return {
            column: Math.max(0, Number(findChild(m, 'col')?.text ?? 0)),
            columnOffset: Math.round((Number(findChild(m, 'colOff')?.text ?? 0) / 9525) * 100) / 100,
            row: Math.max(0, Number(findChild(m, 'row')?.text ?? 0)),
            rowOffset: Math.round((Number(findChild(m, 'rowOff')?.text ?? 0) / 9525) * 100) / 100,
          };
        };

        let anchorType: '0' | '1' | '2' = '1';
        let from = { column: 0, columnOffset: 0, row: 0, rowOffset: 0 };
        let to = { column: 0, columnOffset: 0, row: 0, rowOffset: 0 };
        let left = 0;
        let top = 0;
        let width = 100;
        let height = 100;

        if (anchor.name === 'twoCellAnchor') {
          const f = readMarker('from');
          const t = readMarker('to');
          if (!f || !t) continue;
          from = f;
          to = t;
          const editAs = anchor.attrs.editAs;
          anchorType = editAs === 'absolute' ? '2' : editAs === 'oneCell' ? '0' : '1';
          left = getColLeft(f.column) + f.columnOffset;
          top = getRowTop(f.row) + f.rowOffset;
          width = Math.max(1, getColLeft(t.column) + t.columnOffset - left);
          height = Math.max(1, getRowTop(t.row) + t.rowOffset - top);
          if (t.row > maxRow) maxRow = t.row;
          if (t.column > maxCol) maxCol = t.column;
        } else if (anchor.name === 'oneCellAnchor') {
          const f = readMarker('from');
          const ext = findChild(anchor, 'ext');
          if (!f || !ext) continue;
          from = f;
          anchorType = '0';
          left = getColLeft(f.column) + f.columnOffset;
          top = getRowTop(f.row) + f.rowOffset;
          width = Math.max(1, Number(ext.attrs.cx ?? 0) / 9525);
          height = Math.max(1, Number(ext.attrs.cy ?? 0) / 9525);
          to = pxToMarker(left + width, top + height);
          if (to.row > maxRow) maxRow = to.row;
          if (to.column > maxCol) maxCol = to.column;
        } else {
          const pos = findChild(anchor, 'pos');
          const ext = findChild(anchor, 'ext');
          if (!pos || !ext) continue;
          anchorType = '2';
          left = Math.max(0, Number(pos.attrs.x ?? 0) / 9525);
          top = Math.max(0, Number(pos.attrs.y ?? 0) / 9525);
          width = Math.max(1, Number(ext.attrs.cx ?? 0) / 9525);
          height = Math.max(1, Number(ext.attrs.cy ?? 0) / 9525);
          from = pxToMarker(left, top);
          to = pxToMarker(left + width, top + height);
          if (to.row > maxRow) maxRow = to.row;
          if (to.column > maxCol) maxCol = to.column;
        }

        // Unwrap mc:AlternateContent if present
        let targetNode = anchor;
        const ac = findChild(anchor, 'AlternateContent');
        if (ac) {
          targetNode = findChild(ac, 'Fallback') ?? findChild(ac, 'Choice') ?? anchor;
        }

        const pic = findChild(targetNode, 'pic');
        const sp = findChild(targetNode, 'sp');
        const cxn = findChild(targetNode, 'cxnSp');
        const graphicFrame = findChild(targetNode, 'graphicFrame');
        const nodeCNvPr = findDesc(pic ?? sp ?? cxn ?? graphicFrame, 'cNvPr');
        if (nodeCNvPr?.attrs.hidden === '1' || nodeCNvPr?.attrs.hidden === 'true') continue;

        // Native OOXML Chart import (<xdr:graphicFrame> -> <c:chart> -> xl/charts/chart*.xml -> SheetChartConfig)
        if (graphicFrame) {
          const chartRef = findDesc(graphicFrame, 'chart');
          const chartRelId = chartRef?.attrs.id ?? chartRef?.attrs['r:id'];
          const chartRel = chartRelId ? dRels.get(chartRelId) : undefined;
          if (chartRel && !chartRel.external) {
            const chartXml = await readZipText(zip, chartRel.target);
            if (chartXml) {
              const parsedChart = parseOoxmlChartXml({
                chartXml,
                chartId: `ch_${entry.sheetId}_${++dSeq}`,
                sheetId: entry.sheetId,
                fallbackName: nodeCNvPr?.attrs.name,
                theme,
                anchor: {
                  anchorRow: from.row,
                  anchorCol: from.column,
                  anchorRowOffset: Math.max(0, Math.round(from.rowOffset)),
                  anchorColOffset: Math.max(0, Math.round(from.columnOffset)),
                  colSpan: Math.max(3, Math.min(20, to.column - from.column)),
                  rowSpan: Math.max(6, Math.min(35, to.row - from.row)),
                  customSized: anchor.name === 'oneCellAnchor' || anchor.name === 'absoluteAnchor',
                  x: Math.max(0, Math.round(left)),
                  y: Math.max(0, Math.round(top)),
                  w: Math.max(240, Math.round(width)),
                  h: Math.max(180, Math.round(height)),
                },
              });
              if (parsedChart) {
                importedCharts.push(parsedChart);
                totalCharts++;
              }
            }
          }
          continue;
        }

        const spPr = findChild(pic ?? sp ?? cxn, 'spPr');
        const xfrm = findChild(spPr, 'xfrm');
        const angle = xfrm?.attrs.rot ? Math.round((Number(xfrm.attrs.rot) / 60000) * 100) / 100 : 0;
        const flipX = xfrm?.attrs.flipH === '1';
        const flipY = xfrm?.attrs.flipV === '1';

        // For editAs="oneCell" twoCellAnchor, prefer explicit xfrm cx/cy if positive and matches better
        if (anchor.name === 'twoCellAnchor' && width <= 2 && xfrm) {
          const xExt = findChild(xfrm, 'ext');
          if (xExt) {
            width = Math.max(1, Number(xExt.attrs.cx ?? 0) / 9525);
            height = Math.max(1, Number(xExt.attrs.cy ?? 0) / 9525);
            to = pxToMarker(left + width, top + height);
          }
        }

        if (pic) {
          const blipFill = findChild(pic, 'blipFill');
          const blip = findChild(blipFill, 'blip');
          const embedId = blip?.attrs.embed ?? blip?.attrs['r:embed'];
          const rel = embedId ? dRels.get(embedId) : undefined;
          let media = rel && !rel.external ? await resolveMediaSource(rel.target) : null;
          // Check Office 365 svgBlip alternate when base image is EMF/WMF
          if (!media) {
            const svgBlip = findDesc(blip, 'svgBlip');
            const svgId = svgBlip?.attrs.embed ?? svgBlip?.attrs['r:embed'];
            const svgRel = svgId ? dRels.get(svgId) : undefined;
            if (svgRel && !svgRel.external) media = await resolveMediaSource(svgRel.target);
          }
          if (!media) continue;

          const drawingId = `dr_${entry.sheetId}_${++dSeq}`;
          const cNvPr = findDesc(pic, 'cNvPr');
          sheetDrawings[drawingId] = {
            unitId: docId,
            subUnitId: entry.sheetId,
            drawingId,
            drawingType: 0, // DrawingTypeEnum.DRAWING_IMAGE
            title: cNvPr?.attrs.name ?? drawingId,
            imageSourceType: media.sourceType,
            source: media.source,
            anchorType,
            transform: {
              left: Math.round(left * 100) / 100,
              top: Math.round(top * 100) / 100,
              width: Math.round(width * 100) / 100,
              height: Math.round(height * 100) / 100,
              angle,
              flipX,
              flipY,
            },
            sheetTransform: { from, to },
          };
          sheetDrawingOrder.push(drawingId);
          totalImages++;
        } else if (sp || cxn) {
          const svgUri = renderShapeToSvgDataUri((sp ?? cxn)!, Boolean(cxn), width, height, theme);
          if (!svgUri) continue;
          const drawingId = `sh_${entry.sheetId}_${++dSeq}`;
          sheetDrawings[drawingId] = {
            unitId: docId,
            subUnitId: entry.sheetId,
            drawingId,
            drawingType: 0,
            imageSourceType: 'BASE64',
            source: svgUri,
            anchorType,
            transform: {
              left: Math.round(left * 100) / 100,
              top: Math.round(top * 100) / 100,
              width: Math.round(width * 100) / 100,
              height: Math.round(height * 100) / 100,
              angle,
              flipX,
              flipY,
            },
            sheetTransform: { from, to },
          };
          sheetDrawingOrder.push(drawingId);
        }
      }
    }
    if (sheetDrawingOrder.length > 0) {
      drawingResource[entry.sheetId] = { data: sheetDrawings, order: sheetDrawingOrder };
    }

    // 11. Worksheet background image (<picture r:id="..."/>)
    let backgroundImage: Record<string, unknown> | undefined;
    const bgPic = findChild(wsNode, 'picture');
    const bgRelId = bgPic?.attrs.id ?? bgPic?.attrs['r:id'];
    if (bgRelId) {
      const bgRel = entry.rels.get(bgRelId);
      if (bgRel && !bgRel.external) {
        const media = await resolveMediaSource(bgRel.target);
        if (media) {
          backgroundImage = { source: media.source, imageSourceType: media.sourceType };
        }
      }
    }

    // 12. Comments / Notes (xl/comments*.xml)
    const sheetNotes: Record<number, Record<number, unknown>> = {};
    let noteCount = 0;
    for (const sRel of entry.rels.values()) {
      if (!sRel.type.endsWith('/comments')) continue;
      const cXml = await readZipText(zip, sRel.target);
      if (!cXml) continue;
      const cTree = parseXmlTree(cXml);
      const authors = findChildren(findDesc(cTree, 'authors'), 'author').map((a) => a.text.trim());
      for (const cm of findAllDesc(cTree, 'comment')) {
        const pos = cm.attrs.ref ? parseCellRef(cm.attrs.ref) : null;
        if (!pos) continue;
        const text = collectText(findChild(cm, 'text')).trim();
        if (!text) continue;
        const author = authors[Number(cm.attrs.authorId ?? -1)];
        const label = author && !text.startsWith(author) ? `${author}:\n${text}` : text;
        if (!sheetNotes[pos.row]) sheetNotes[pos.row] = {};
        const lineCount = Math.max(2, Math.min(12, label.split('\n').length + Math.floor(label.length / 36)));
        sheetNotes[pos.row][pos.col] = {
          id: `nt_${entry.sheetId}_${++noteCount}`,
          row: pos.row,
          col: pos.col,
          width: 220,
          height: Math.max(72, lineCount * 20),
          note: label,
          show: false,
        };
      }
    }
    if (noteCount > 0) noteResource[entry.sheetId] = sheetNotes;

    // 13. Conditional Formatting
    const cfRules = parseConditionalFormattings(wsNode, styles, entry.sheetId);
    if (cfRules.length > 0) cfResource[entry.sheetId] = cfRules;

    const cellsList = Array.from(parsedCellMap.values());
    totalCells += cellsList.length;

    const metaEntries: Array<[string, unknown]> = [
      ['name', entry.name],
      ['defaultColumnWidth', defaultColumnWidth],
      ['defaultRowHeight', defaultRowHeight],
      ['showGridlines', showGridlines],
      ['hidden', entry.hidden],
      ['zoomRatio', zoomRatio],
      ['rightToLeft', rightToLeft],
      ['defaultStyle', styles.normalStyle],
    ];
    if (tabColor) metaEntries.push(['tabColor', tabColor]);
    if (hideHeaders) {
      metaEntries.push(['rowHeader', { width: 46, hidden: 1 }]);
      metaEntries.push(['columnHeader', { height: 20, hidden: 1 }]);
    }
    // Store rowData / columnData inside CRDT logical-ID rowMeta / colMeta below so row/col edits never drift!
    if (freeze) metaEntries.push(['freeze', freeze]);
    if (backgroundImage) metaEntries.push(['backgroundImage', backgroundImage]);
    if (printOptionsNode) metaEntries.push(['printOptions', { ...printOptionsNode.attrs }]);
    if (pageMarginsNode) metaEntries.push(['pageMargins', { ...pageMarginsNode.attrs }]);
    if (pageSetupNode) metaEntries.push(['pageSetup', { ...pageSetupNode.attrs }]);
    if (headerFooterNode) {
      const headerFooter: Record<string, unknown> = { ...headerFooterNode.attrs };
      for (const child of headerFooterNode.children) {
        if (child.text) headerFooter[localName(child.name)] = child.text;
      }
      metaEntries.push(['headerFooter', headerFooter]);
    }

    preparedSheets.push({
      sheetId: entry.sheetId,
      name: entry.name,
      rowCount: Math.min(200_000, maxRow + 1),
      colCount: Math.min(2_000, maxCol + 1),
      metaEntries,
      rowData,
      columnData,
      cells: cellsList,
      merges,
    });
  }

  // Fallback empty sheet
  if (preparedSheets.length === 0) {
    preparedSheets.push({
      sheetId: 'sheet_01',
      name: '工作表1',
      rowCount: 100,
      colCount: 26,
      metaEntries: [['name', '工作表1']],
      rowData: {},
      columnData: {},
      cells: [],
      merges: [],
    });
  }

  // Assemble Univer plugin resources map
  const resources: WorkbookResourceEntry[] = [];
  if (Object.keys(drawingResource).length > 0) {
    resources.push({ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify(drawingResource) });
  }
  if (Object.keys(filterResource).length > 0) {
    resources.push({ name: 'SHEET_FILTER_PLUGIN', data: JSON.stringify(filterResource) });
  }
  if (Object.keys(tableResource).length > 0) {
    resources.push({ name: 'SHEET_TABLE_PLUGIN', data: JSON.stringify(tableResource) });
  }
  if (Object.keys(noteResource).length > 0) {
    resources.push({ name: 'SHEET_NOTE_PLUGIN', data: JSON.stringify(noteResource) });
  }
  if (Object.keys(cfResource).length > 0) {
    resources.push({ name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN', data: JSON.stringify(cfResource) });
  }
  if (Object.keys(dvResource).length > 0) {
    resources.push({ name: 'SHEET_DATA_VALIDATION_PLUGIN', data: JSON.stringify(dvResource) });
  }
  if (Object.keys(definedNameResource).length > 0) {
    resources.push({ name: 'SHEET_DEFINED_NAME_PLUGIN', data: JSON.stringify(definedNameResource) });
  }

  // Write entire workbook into Y.Doc in a single fast atomic transaction
  ydoc.transact(() => {
    workbook.set('id', docId);
    workbook.set('name', title);
    workbook.set('locale', 'zhCN');
    workbook.set('defaultStyle', styles.normalStyle);
    if (isDate1904) workbook.set('dateSystem', 'date1904');
    if (activeSheetId || firstVisibleSheetId) {
      workbook.set('activeSheetId', activeSheetId ?? firstVisibleSheetId);
    }
    workbook.set('sheetOrder', sheetOrder);
    workbook.set('sheets', sheetsMap);

    for (const ps of preparedSheets) {
      const sheet = new Y.Map<unknown>();
      const meta = new Y.Map<unknown>();
      for (const [k, v] of ps.metaEntries) meta.set(k, v);

      const rLen = Math.max(1, ps.rowCount);
      const cLen = Math.max(1, ps.colCount);
      const rowIds = Array.from({ length: rLen }, () => fastStableId('r'));
      const colIds = Array.from({ length: cLen }, () => fastStableId('c'));
      const rowOrder = new Y.Array<string>();
      const colOrder = new Y.Array<string>();
      rowOrder.push(rowIds);
      colOrder.push(colIds);

      const cells = new Y.Map<SheetCellData>();
      for (const item of ps.cells) {
        const rId = rowIds[item.r];
        const cId = colIds[item.c];
        if (rId && cId) cells.set(`${rId}:${cId}`, item.cell);
      }

      const mergeMap = new Y.Map<Record<string, string>>();
      ps.merges.forEach((mr, mIdx) => {
        const startRowId = rowIds[mr.startRow];
        const endRowId = rowIds[mr.endRow];
        const startColId = colIds[mr.startCol];
        const endColId = colIds[mr.endCol];
        if (startRowId && endRowId && startColId && endColId) {
          mergeMap.set(`m_${ps.sheetId}_${mIdx}`, { startRowId, endRowId, startColId, endColId });
        }
      });

      const rowMeta = new Y.Map<SheetRowData>();
      for (const [rKey, rVal] of Object.entries(ps.rowData)) {
        const rId = rowIds[Number(rKey)];
        if (rId && rVal && Object.keys(rVal).length > 0) rowMeta.set(rId, rVal);
      }
      const colMeta = new Y.Map<SheetColumnData>();
      for (const [cKey, cVal] of Object.entries(ps.columnData)) {
        const cId = colIds[Number(cKey)];
        if (cId && cVal && Object.keys(cVal).length > 0) colMeta.set(cId, cVal);
      }

      sheet.set('meta', meta);
      sheet.set('rowOrder', rowOrder);
      sheet.set('colOrder', colOrder);
      sheet.set('rowMeta', rowMeta);
      sheet.set('colMeta', colMeta);
      sheet.set('cells', cells);
      sheet.set('mergeData', mergeMap);
      sheetsMap.set(ps.sheetId, sheet);
      sheetOrder.push([ps.sheetId]);
    }

    const styleEntries = Object.entries(stylesDict);
    if (styleEntries.length > 0) {
      const stylesYMap = new Y.Map<Record<string, unknown>>();
      for (const [sid, st] of styleEntries) {
        stylesYMap.set(sid, st as Record<string, unknown>);
      }
      workbook.set('styles', stylesYMap);
    }
    if (resources.length > 0) {
      const pluginResMap = new Y.Map<string>();
      for (const res of resources) {
        pluginResMap.set(res.name, res.data);
      }
      workbook.set('pluginResources', pluginResMap);
    }
    if (importedCharts.length > 0) {
      const chartsYMap = new Y.Map<SheetChartConfig>();
      for (const ch of importedCharts) {
        chartsYMap.set(ch.id, ch);
      }
      workbook.set('charts', chartsYMap);
    }
  }, 'system-import');

  const extras: string[] = [];
  if (Object.keys(stylesDict).length > 0) extras.push(`${Object.keys(stylesDict).length} 套样式`);
  if (totalTables > 0) extras.push(`${totalTables} 个结构化表格`);
  if (totalCharts > 0) extras.push(`${totalCharts} 张原生图表`);
  if (totalImages > 0) extras.push(`${totalImages} 张内嵌图片`);
  return `${preparedSheets.length} 个工作表，高保真导入 ${totalCells} 个单元格${extras.length ? `（含 ${extras.join('、')}）` : ''}`;
}
