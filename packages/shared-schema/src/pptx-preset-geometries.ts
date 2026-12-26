import {
  PPTX_PRESET_SHAPES,
  type PresetFillMode,
  type PresetPathCommand,
  type PresetPathDef,
  type PresetShapeDef,
} from './pptx-preset-data.js';

export type { PresetFillMode, PresetPathCommand, PresetPathDef, PresetShapeDef };

export interface EvaluatedPresetPath {
  d: string;
  fillMode: PresetFillMode;
  stroke: boolean;
}

export interface EvaluatedPresetGeometry {
  paths: EvaluatedPresetPath[];
  /** PowerPoint internal text-box rectangle in logical px coordinates (when declared by preset). */
  textRect?: { left: number; top: number; right: number; bottom: number };
}

export interface CustomGeometrySpec {
  avLst?: Array<[string, string]>;
  gdLst?: Array<[string, string]>;
  rect?: [string, string, string, string];
  paths: PresetPathDef[];
}

const ANGLE_UNIT = 60000;
const DEG_TO_RAD = Math.PI / 180;
const RAD_TO_ANGLE_UNIT = (180 / Math.PI) * ANGLE_UNIT;

function createBaseVars(w: number, h: number): Map<string, number> {
  const ss = Math.min(w, h);
  const ls = Math.max(w, h);
  const vars = new Map<string, number>([
    ['l', 0],
    ['t', 0],
    ['r', w],
    ['b', h],
    ['w', w],
    ['h', h],
    ['hc', w / 2],
    ['vc', h / 2],
    ['ss', ss],
    ['ls', ls],
    ['ssd2', ss / 2],
    ['ssd4', ss / 4],
    ['ssd6', ss / 6],
    ['ssd8', ss / 8],
    ['ssd16', ss / 16],
    ['ssd32', ss / 32],
    ['wd2', w / 2],
    ['wd3', w / 3],
    ['wd4', w / 4],
    ['wd5', w / 5],
    ['wd6', w / 6],
    ['wd8', w / 8],
    ['wd10', w / 10],
    ['wd12', w / 12],
    ['wd32', w / 32],
    ['hd2', h / 2],
    ['hd3', h / 3],
    ['hd4', h / 4],
    ['hd5', h / 5],
    ['hd6', h / 6],
    ['hd8', h / 8],
    ['hd10', h / 10],
    ['hd12', h / 12],
    ['hd32', h / 32],
    ['cd2', 10800000],
    ['cd4', 5400000],
    ['cd8', 2700000],
    ['3cd4', 16200000],
    ['3cd8', 8100000],
    ['5cd8', 13500000],
    ['7cd8', 18900000],
  ]);
  return vars;
}

function resolveArg(token: string | undefined, vars: Map<string, number>): number {
  if (!token) return 0;
  const cached = vars.get(token);
  if (cached !== undefined) return cached;
  const parsed = Number(token);
  return Number.isFinite(parsed) ? parsed : 0;
}

function evalGuideFormula(fmla: string, vars: Map<string, number>): number {
  const parts = fmla.trim().split(/\s+/);
  const op = parts[0];
  const x = resolveArg(parts[1], vars);
  const y = resolveArg(parts[2], vars);
  const z = resolveArg(parts[3], vars);

  switch (op) {
    case 'val':
      return x;
    case '*/':
      return z === 0 ? 0 : (x * y) / z;
    case '+-':
      return x + y - z;
    case '+/':
      return z === 0 ? 0 : (x + y) / z;
    case '?:':
      return x > 0 ? y : z;
    case 'abs':
      return Math.abs(x);
    case 'at2':
      return Math.atan2(y, x) * RAD_TO_ANGLE_UNIT;
    case 'cat2':
      return x * Math.cos(Math.atan2(z, y));
    case 'sat2':
      return x * Math.sin(Math.atan2(z, y));
    case 'cos':
      return x * Math.cos((y / ANGLE_UNIT) * DEG_TO_RAD);
    case 'sin':
      return x * Math.sin((y / ANGLE_UNIT) * DEG_TO_RAD);
    case 'tan':
      return x * Math.tan((y / ANGLE_UNIT) * DEG_TO_RAD);
    case 'max':
      return Math.max(x, y);
    case 'min':
      return Math.min(x, y);
    case 'mod':
      return Math.sqrt(x * x + y * y + z * z);
    case 'pin':
      return y < x ? x : y > z ? z : y;
    case 'sqrt':
      return Math.sqrt(Math.max(0, x));
    default:
      return 0;
  }
}

function fmt(n: number): string {
  if (!Number.isFinite(n)) return '0';
  const rounded = Math.round(n * 100) / 100;
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

/**
 * Converts a DrawingML geometric/polar angle (radians) on an ellipse with radii (rx, ry)
 * to its parametric/eccentric angle t where point = (cx + rx*cos(t), cy + ry*sin(t)).
 */
function polarToParametricAngle(angleRad: number, rx: number, ry: number): number {
  const sinA = Math.sin(angleRad);
  const cosA = Math.cos(angleRad);
  if (rx === ry || rx <= 0 || ry <= 0) return angleRad;
  return Math.atan2(sinA * rx, cosA * ry);
}

function evaluatePathDef(
  pathDef: PresetPathDef,
  shapeW: number,
  shapeH: number,
  vars: Map<string, number>,
): EvaluatedPresetPath | null {
  const sx = pathDef.w && pathDef.w > 0 ? shapeW / pathDef.w : 1;
  const sy = pathDef.h && pathDef.h > 0 ? shapeH / pathDef.h : 1;
  const segments: string[] = [];

  // Track cursor in path coordinate space (before sx/sy scaling) for exact arcTo math
  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;

  for (const cmd of pathDef.c) {
    switch (cmd[0]) {
      case 'M': {
        curX = resolveArg(cmd[1], vars);
        curY = resolveArg(cmd[2], vars);
        startX = curX;
        startY = curY;
        segments.push(`M ${fmt(curX * sx)} ${fmt(curY * sy)}`);
        break;
      }
      case 'L': {
        curX = resolveArg(cmd[1], vars);
        curY = resolveArg(cmd[2], vars);
        segments.push(`L ${fmt(curX * sx)} ${fmt(curY * sy)}`);
        break;
      }
      case 'C': {
        const x1 = resolveArg(cmd[1], vars);
        const y1 = resolveArg(cmd[2], vars);
        const x2 = resolveArg(cmd[3], vars);
        const y2 = resolveArg(cmd[4], vars);
        curX = resolveArg(cmd[5], vars);
        curY = resolveArg(cmd[6], vars);
        segments.push(
          `C ${fmt(x1 * sx)} ${fmt(y1 * sy)} ${fmt(x2 * sx)} ${fmt(y2 * sy)} ${fmt(curX * sx)} ${fmt(curY * sy)}`,
        );
        break;
      }
      case 'Q': {
        const x1 = resolveArg(cmd[1], vars);
        const y1 = resolveArg(cmd[2], vars);
        curX = resolveArg(cmd[3], vars);
        curY = resolveArg(cmd[4], vars);
        segments.push(
          `Q ${fmt(x1 * sx)} ${fmt(y1 * sy)} ${fmt(curX * sx)} ${fmt(curY * sy)}`,
        );
        break;
      }
      case 'A': {
        const rx = Math.abs(resolveArg(cmd[1], vars));
        const ry = Math.abs(resolveArg(cmd[2], vars));
        const stAng = resolveArg(cmd[3], vars);
        const swAng = resolveArg(cmd[4], vars);
        if (rx <= 1e-6 || ry <= 1e-6 || Math.abs(swAng) <= 1e-6) break;

        const stRad = (stAng / ANGLE_UNIT) * DEG_TO_RAD;
        const swRad = (swAng / ANGLE_UNIT) * DEG_TO_RAD;
        const tStart = polarToParametricAngle(stRad, rx, ry);
        const cx = curX - rx * Math.cos(tStart);
        const cy = curY - ry * Math.sin(tStart);
        const sweepFlag = swRad >= 0 ? 1 : 0;

        // Split arcs >= 180 deg into equal segments <= 180 deg so full 360-deg ellipses
        // and wide sweeps never collapse in SVG endpoint parameterization.
        const stepCount = Math.max(1, Math.ceil(Math.abs(swRad) / (Math.PI - 1e-4)));
        const stepSw = swRad / stepCount;
        const outRx = rx * sx;
        const outRy = ry * sy;

        for (let i = 1; i <= stepCount; i++) {
          const nextPolar = stRad + stepSw * i;
          const tEnd = polarToParametricAngle(nextPolar, rx, ry);
          curX = cx + rx * Math.cos(tEnd);
          curY = cy + ry * Math.sin(tEnd);
          segments.push(
            `A ${fmt(outRx)} ${fmt(outRy)} 0 0 ${sweepFlag} ${fmt(curX * sx)} ${fmt(curY * sy)}`,
          );
        }
        break;
      }
      case 'Z': {
        curX = startX;
        curY = startY;
        segments.push('Z');
        break;
      }
    }
  }

  if (segments.length === 0) return null;
  return {
    d: segments.join(' '),
    fillMode: pathDef.f ?? 'norm',
    stroke: pathDef.s !== 0,
  };
}

class BoundedLruCache<K, V> {
  private readonly map = new Map<K, V>();

  constructor(private readonly maxEntries: number) {}

  has(key: K): boolean {
    return this.map.has(key);
  }

  get(key: K): V | undefined {
    if (!this.map.has(key)) return undefined;
    const value = this.map.get(key) as V;
    this.map.delete(key);
    this.map.set(key, value);
    return value;
  }

  set(key: K, value: V): void {
    if (this.map.has(key)) {
      this.map.delete(key);
    } else if (this.map.size >= this.maxEntries) {
      const oldest = this.map.keys().next().value;
      if (oldest !== undefined) this.map.delete(oldest);
    }
    this.map.set(key, value);
  }

  clear(): void {
    this.map.clear();
  }
}

const presetGeometryCache = new BoundedLruCache<string, EvaluatedPresetGeometry | null>(1024);
const metricFontFamilyCache = new BoundedLruCache<string, string | undefined>(512);

export function clearPresetGeometryCaches(): void {
  presetGeometryCache.clear();
  metricFontFamilyCache.clear();
}

export function isKnownPresetGeometry(name: string | undefined): name is string {
  return Boolean(name && Object.prototype.hasOwnProperty.call(PPTX_PRESET_SHAPES, name));
}

export function listPresetGeometryNames(): string[] {
  return Object.keys(PPTX_PRESET_SHAPES);
}

/**
 * Evaluates any of the 187 ECMA-376 DrawingML preset shapes into exact SVG paths
 * at logical dimensions (w × h) with optional OOXML <a:avLst> adjustment overrides.
 * Results are memoized in a bounded 1024-entry LRU cache quantized to 0.1px.
 */
export function evaluatePresetGeometry(
  presetName: string,
  w: number,
  h: number,
  adjustValues?: Record<string, number>,
): EvaluatedPresetGeometry | null {
  const def = PPTX_PRESET_SHAPES[presetName];
  if (!def) return null;

  const safeW = Math.max(0.5, Number.isFinite(w) ? w : 1);
  const safeH = Math.max(0.5, Number.isFinite(h) ? h : 1);
  const qW = Math.round(safeW * 10);
  const qH = Math.round(safeH * 10);

  let adjKey = '';
  if (adjustValues) {
    const keys = Object.keys(adjustValues);
    if (keys.length === 1) {
      const k0 = keys[0];
      adjKey = `${k0}=${adjustValues[k0]}`;
    } else if (keys.length > 1) {
      keys.sort();
      adjKey = keys.map((k) => `${k}=${adjustValues[k]}`).join(',');
    }
  }

  const cacheKey = adjKey ? `${presetName}|${qW}|${qH}|${adjKey}` : `${presetName}|${qW}|${qH}`;
  if (presetGeometryCache.has(cacheKey)) {
    return presetGeometryCache.get(cacheKey) ?? null;
  }

  const evaluated = evaluateGeometrySpec(
    {
      avLst: def.a,
      gdLst: def.g,
      rect: def.r,
      paths: def.p,
    },
    qW / 10,
    qH / 10,
    adjustValues,
  );
  presetGeometryCache.set(cacheKey, evaluated);
  return evaluated;
}

/**
 * Evaluates either a preset or custom (<a:custGeom>) DrawingML geometry specification
 * with full guide formula resolution and exact elliptical arc conversion.
 */
export function evaluateGeometrySpec(
  spec: CustomGeometrySpec,
  w: number,
  h: number,
  adjustValues?: Record<string, number>,
): EvaluatedPresetGeometry | null {
  const safeW = Math.max(0.5, Number.isFinite(w) ? w : 1);
  const safeH = Math.max(0.5, Number.isFinite(h) ? h : 1);
  const vars = createBaseVars(safeW, safeH);

  // 1. Default adjustment values (<a:avLst>), overridden by shape-specific adjustValues
  if (spec.avLst) {
    for (const [name, fmla] of spec.avLst) {
      if (adjustValues && Object.prototype.hasOwnProperty.call(adjustValues, name)) {
        const override = adjustValues[name];
        vars.set(name, Number.isFinite(override) ? override : evalGuideFormula(fmla, vars));
      } else {
        vars.set(name, evalGuideFormula(fmla, vars));
      }
    }
  }
  if (adjustValues) {
    for (const [name, val] of Object.entries(adjustValues)) {
      if (!vars.has(name) && Number.isFinite(val)) {
        vars.set(name, val);
      }
    }
  }

  // 2. Derived guides (<a:gdLst>) in exact specification order
  if (spec.gdLst) {
    for (const [name, fmla] of spec.gdLst) {
      vars.set(name, evalGuideFormula(fmla, vars));
    }
  }

  // 3. Evaluate all subpaths
  const paths: EvaluatedPresetPath[] = [];
  for (const pathDef of spec.paths) {
    const evaluated = evaluatePathDef(pathDef, safeW, safeH, vars);
    if (evaluated) paths.push(evaluated);
  }
  if (paths.length === 0) return null;

  // 4. Optional text rectangle (<a:rect>)
  let textRect: EvaluatedPresetGeometry['textRect'];
  if (spec.rect) {
    const left = Math.max(0, Math.min(safeW, resolveArg(spec.rect[0], vars)));
    const top = Math.max(0, Math.min(safeH, resolveArg(spec.rect[1], vars)));
    const right = Math.max(left, Math.min(safeW, resolveArg(spec.rect[2], vars)));
    const bottom = Math.max(top, Math.min(safeH, resolveArg(spec.rect[3], vars)));
    textRect = { left, top, right, bottom };
  }

  return { paths, textRect };
}

function parseRgbColor(raw: string): [number, number, number, number] | null {
  const s = raw.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(s)) {
    return [parseInt(s.slice(1, 3), 16), parseInt(s.slice(3, 5), 16), parseInt(s.slice(5, 7), 16), 1];
  }
  if (/^#[0-9a-fA-F]{8}$/.test(s)) {
    return [
      parseInt(s.slice(1, 3), 16),
      parseInt(s.slice(3, 5), 16),
      parseInt(s.slice(5, 7), 16),
      parseInt(s.slice(7, 9), 16) / 255,
    ];
  }
  if (/^#[0-9a-fA-F]{3}$/.test(s)) {
    return [
      parseInt(s[1] + s[1], 16),
      parseInt(s[2] + s[2], 16),
      parseInt(s[3] + s[3], 16),
      1,
    ];
  }
  const rgba = s.match(/^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)$/i);
  if (rgba) {
    return [
      Math.max(0, Math.min(255, Number(rgba[1]))),
      Math.max(0, Math.min(255, Number(rgba[2]))),
      Math.max(0, Math.min(255, Number(rgba[3]))),
      rgba[4] !== undefined ? Math.max(0, Math.min(1, Number(rgba[4]))) : 1,
    ];
  }
  return null;
}

/**
 * Applies ECMA-376 ST_PathFillMode shading (darken / darkenLess / lighten / lightenLess)
 * used by multi-face shapes like cube, can, bevel, foldedCorner, ribbon, and action buttons.
 */
export function applyDrawingMlFillShade(baseColor: string | undefined, fillMode: PresetFillMode): string {
  if (fillMode === 'none' || !baseColor || baseColor === 'transparent' || baseColor === 'none') {
    return 'none';
  }
  if (fillMode === 'norm') return baseColor;
  const rgba = parseRgbColor(baseColor);
  if (!rgba) return baseColor;
  const [r, g, b, a] = rgba;
  let nr = r;
  let ng = g;
  let nb = b;
  if (fillMode === 'darken') {
    nr = r * 0.6;
    ng = g * 0.6;
    nb = b * 0.6;
  } else if (fillMode === 'darkenLess') {
    nr = r * 0.8;
    ng = g * 0.8;
    nb = b * 0.8;
  } else if (fillMode === 'lighten') {
    nr = r + (255 - r) * 0.4;
    ng = g + (255 - g) * 0.4;
    nb = b + (255 - b) * 0.4;
  } else if (fillMode === 'lightenLess') {
    nr = r + (255 - r) * 0.2;
    ng = g + (255 - g) * 0.2;
    nb = b + (255 - b) * 0.2;
  }
  const rr = Math.round(Math.max(0, Math.min(255, nr)));
  const gg = Math.round(Math.max(0, Math.min(255, ng)));
  const bb = Math.round(Math.max(0, Math.min(255, nb)));
  if (a < 0.995) {
    return `rgba(${rr}, ${gg}, ${bb}, ${Math.round(a * 1000) / 1000})`;
  }
  return `#${rr.toString(16).padStart(2, '0')}${gg.toString(16).padStart(2, '0')}${bb.toString(16).padStart(2, '0')}`;
}

/**
 * Curated open-source 1:1 metric-compatible font fallback map for cross-OS PowerPoint parity.
 * Keeps the original requested font first so native Windows hosts use it directly, while
 * Linux/macOS/web hosts fall back to metric-equivalent OFL/Apache-2.0 fonts to prevent reflow.
 */
export const SLIDE_METRIC_FONT_FALLBACKS: Record<string, readonly string[]> = {
  calibri: ['Carlito', 'Liberation Sans', 'Noto Sans'],
  'calibri light': ['Carlito', 'Liberation Sans', 'Noto Sans'],
  cambria: ['Caladea', 'Liberation Serif', 'Noto Serif'],
  arial: ['Liberation Sans', 'Arimo', 'Helvetica Neue'],
  'arial narrow': ['Liberation Sans Narrow', 'Arial'],
  'times new roman': ['Liberation Serif', 'Tinos', 'Georgia'],
  'courier new': ['Liberation Mono', 'Cousine', 'monospace'],
  georgia: ['Gelasio', 'Liberation Serif'],
  verdana: ['DejaVu Sans', 'Liberation Sans'],
  tahoma: ['DejaVu Sans', 'Liberation Sans'],
  'trebuchet ms': ['Fira Sans', 'Liberation Sans'],
  'segoe ui': ['Inter', 'Liberation Sans', 'PingFang SC'],
  'franklin gothic book': ['Libre Franklin', 'Liberation Sans', 'Arial'],
  'franklin gothic medium': ['Libre Franklin', 'Liberation Sans', 'Arial'],
  consolas: ['Inconsolata', 'Liberation Mono', 'monospace'],
  'microsoft yahei': ['PingFang SC', 'Noto Sans CJK SC', 'Source Han Sans SC', 'Hiragino Sans GB'],
  '微软雅黑': ['Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'Hiragino Sans GB'],
  dengxian: ['Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC'],
  '等线': ['DengXian', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC'],
  simsun: ['Songti SC', 'Noto Serif CJK SC', 'Source Han Serif SC'],
  '宋体': ['SimSun', 'Songti SC', 'Noto Serif CJK SC'],
  simhei: ['Heiti SC', 'Noto Sans CJK SC', 'Microsoft YaHei'],
  '黑体': ['SimHei', 'Heiti SC', 'Noto Sans CJK SC'],
  kaiti: ['Kaiti SC', 'STKaiti', 'Noto Serif CJK SC'],
  '楷体': ['KaiTi', 'Kaiti SC', 'STKaiti', 'Noto Serif CJK SC'],
  fangsong: ['FangSong', 'STFangsong', 'Songti SC', 'Noto Serif CJK SC'],
  '仿宋': ['FangSong', 'STFangsong', 'Songti SC', 'Noto Serif CJK SC'],
};

const BASE_SLIDE_FALLBACK =
  '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Segoe UI", -apple-system, BlinkMacSystemFont, sans-serif';

export function composeMetricSlideFontFamily(raw: string | undefined): string | undefined {
  if (!raw || !raw.trim()) return undefined;
  if (metricFontFamilyCache.has(raw)) {
    return metricFontFamilyCache.get(raw);
  }
  const tokens = raw
    .split(',')
    .map((part) => part.trim().replace(/^['"]|['"]$/g, ''))
    .filter(Boolean);
  if (tokens.length === 0) {
    metricFontFamilyCache.set(raw, undefined);
    return undefined;
  }

  const out: string[] = [];
  const seen = new Set<string>();
  const push = (name: string) => {
    const key = name.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    const isGeneric = ['sans-serif', 'serif', 'monospace', 'cursive', 'fantasy', 'system-ui'].includes(key);
    out.push(isGeneric ? name : `"${name.replace(/"/g, '')}"`);
  };

  for (const token of tokens) {
    push(token);
    const equivalents = SLIDE_METRIC_FONT_FALLBACKS[token.toLowerCase()];
    if (equivalents) {
      for (const eq of equivalents) push(eq);
    }
  }
  const result = `${out.join(', ')}, ${BASE_SLIDE_FALLBACK}`;
  metricFontFamilyCache.set(raw, result);
  return result;
}
