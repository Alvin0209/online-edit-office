import { memo, useId, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  type SlideChartData,
  type SlideElementData,
  type SlidePageData,
  type SlideParagraph,
  type SlideShapeKind,
  type SlideTableBorderSide,
  applyDrawingMlFillShade,
  composeMetricSlideFontFamily,
  evaluatePresetGeometry,
} from '@online-office/shared-schema';
import { SlideRichTextEditor } from './SlideRichTextEditor';

export type ResizeHandleDir = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

export type TableMutateAction = 'addRow' | 'delRow' | 'addCol' | 'delCol' | 'toggleHeader';

export interface SlideSurfaceProps {
  page: SlidePageData;
  scale: number;
  interactive?: boolean;
  presentMode?: boolean;
  thumbnailMode?: boolean;
  canEdit?: boolean;
  selectedElId?: string | null;
  selectedElIds?: ReadonlySet<string>;
  editingElId?: string | null;
  textDrafts?: Record<string, string>;
  richDrafts?: Record<string, { content: string; paragraphs: SlideParagraph[] }>;
  onSelectElement?: (elId: string | null, opts?: { shiftKey?: boolean }) => void;
  onStartEdit?: (elId: string) => void;
  onEndEdit?: () => void;
  onTextChange?: (slideId: string, el: SlideElementData, val: string) => void;
  onRichTextChange?: (slideId: string, el: SlideElementData, content: string, paragraphs: SlideParagraph[]) => void;
  onElementPointerDown?: (e: React.PointerEvent, el: SlideElementData) => void;
  onElementPointerMove?: (e: React.PointerEvent) => void;
  onElementPointerUp?: () => void;
  onResizePointerDown?: (
    e: React.PointerEvent,
    el: SlideElementData,
    dir: ResizeHandleDir,
  ) => void;
  onRotatePointerDown?: (e: React.PointerEvent, el: SlideElementData) => void;
  onTableCellChange?: (
    slideId: string,
    el: SlideElementData,
    rowIdx: number,
    colIdx: number,
    value: string,
  ) => void;
  onTableMutate?: (
    slideId: string,
    el: SlideElementData,
    action: TableMutateAction,
    rowIdx?: number,
    colIdx?: number,
  ) => void;
  onJumpToSlide?: (slideIndex: number) => void;
}

const RESIZE_HANDLES: ResizeHandleDir[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

const FONT_FALLBACK =
  '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Segoe UI", -apple-system, BlinkMacSystemFont, sans-serif';

const CHART_PALETTE = ['#2563EB', '#0891B2', '#EA580C', '#059669', '#7C3AED', '#D97706', '#0EA5E9', '#EC4899'];

function cssFontFamily(raw: string | undefined): string | undefined {
  return composeMetricSlideFontFamily(raw);
}

type ParsedSvgGradient =
  | {
      kind: 'linear';
      x1: string;
      y1: string;
      x2: string;
      y2: string;
      stops: Array<{ offset: string; color: string }>;
    }
  | {
      kind: 'radial';
      cx: string;
      cy: string;
      r: string;
      stops: Array<{ offset: string; color: string }>;
    };

const GRADIENT_CACHE_MAX = 512;
const gradientParseCache = new Map<string, ParsedSvgGradient | null>();

/**
 * Parses CSS `linear-gradient(...)` and `radial-gradient(...)` into SVG gradient definitions,
 * memoized in a bounded 512-entry LRU cache.
 */
function parseCssGradientForSvg(gradientCss: string | undefined): ParsedSvgGradient | null {
  if (!gradientCss) return null;
  if (gradientParseCache.has(gradientCss)) {
    const cached = gradientParseCache.get(gradientCss) ?? null;
    gradientParseCache.delete(gradientCss);
    gradientParseCache.set(gradientCss, cached);
    return cached;
  }

  let parsed: ParsedSvgGradient | null = null;
  const stopRegex = /(#[0-9a-fA-F]{3,8}|rgba?\([^)]+\))(?:\s+([\d.]+)%)?/g;

  if (/radial-gradient\(/i.test(gradientCss) && !/repeating-radial-gradient/i.test(gradientCss)) {
    const innerMatch = gradientCss.match(/radial-gradient\(([\s\S]+)\)/i);
    if (innerMatch) {
      const raw = innerMatch[1];
      const atMatch = raw.match(/at\s+(\d+(?:\.\d+)?)%\s+(\d+(?:\.\d+)?)%/i);
      const cx = atMatch ? `${atMatch[1]}%` : '50%';
      const cy = atMatch ? `${atMatch[2]}%` : '50%';
      const matches = [...raw.matchAll(stopRegex)];
      if (matches.length >= 2) {
        const stops = matches.map((m, idx) => ({
          color: m[1],
          offset: m[2] ? `${m[2]}%` : `${Math.round((idx / (matches.length - 1)) * 100)}%`,
        }));
        parsed = { kind: 'radial', cx, cy, r: '72%', stops };
      }
    }
  } else if (/linear-gradient\(/i.test(gradientCss) && !/repeating-linear-gradient/i.test(gradientCss)) {
    const innerMatch = gradientCss.match(/linear-gradient\(([\s\S]+)\)/i);
    if (innerMatch) {
      const raw = innerMatch[1];
      const angleMatch = raw.match(/(-?\d+(?:\.\d+)?)deg/i);
      const angleDeg = angleMatch ? Number(angleMatch[1]) : 180;
      const rad = ((angleDeg - 90) * Math.PI) / 180;
      const dx = Math.cos(rad);
      const dy = Math.sin(rad);
      const x1 = `${Math.round((0.5 - dx * 0.5) * 100)}%`;
      const y1 = `${Math.round((0.5 - dy * 0.5) * 100)}%`;
      const x2 = `${Math.round((0.5 + dx * 0.5) * 100)}%`;
      const y2 = `${Math.round((0.5 + dy * 0.5) * 100)}%`;
      const matches = [...raw.matchAll(stopRegex)];
      if (matches.length >= 2) {
        const stops = matches.map((m, idx) => ({
          color: m[1],
          offset: m[2] ? `${m[2]}%` : `${Math.round((idx / (matches.length - 1)) * 100)}%`,
        }));
        parsed = { kind: 'linear', x1, y1, x2, y2, stops };
      }
    }
  }

  if (gradientParseCache.size >= GRADIENT_CACHE_MAX) {
    const oldest = gradientParseCache.keys().next().value;
    if (oldest !== undefined) gradientParseCache.delete(oldest);
  }
  gradientParseCache.set(gradientCss, parsed);
  return parsed;
}

function renderSvgGradientDef(id: string, grad: ParsedSvgGradient) {
  if (grad.kind === 'radial') {
    return (
      <radialGradient id={id} cx={grad.cx} cy={grad.cy} r={grad.r}>
        {grad.stops.map((st, sIdx) => (
          <stop key={sIdx} offset={st.offset} stopColor={st.color} />
        ))}
      </radialGradient>
    );
  }
  return (
    <linearGradient id={id} x1={grad.x1} y1={grad.y1} x2={grad.x2} y2={grad.y2}>
      {grad.stops.map((st, sIdx) => (
        <stop key={sIdx} offset={st.offset} stopColor={st.color} />
      ))}
    </linearGradient>
  );
}

/**
 * Splits a CSS multi-shadow string (e.g. `2px 2px 6px rgba(...), 0px 0px 8px #3b82f6`)
 * into chained SVG `drop-shadow(...)` filter functions.
 */
function cssShadowToSvgFilter(shadow: string | undefined): string | undefined {
  if (!shadow) return undefined;
  const parts: string[] = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < shadow.length; i += 1) {
    const ch = shadow[i];
    if (ch === '(') depth += 1;
    else if (ch === ')') depth = Math.max(0, depth - 1);
    else if (ch === ',' && depth === 0) {
      const seg = shadow.slice(start, i).trim();
      if (seg) parts.push(seg);
      start = i + 1;
    }
  }
  const tail = shadow.slice(start).trim();
  if (tail) parts.push(tail);
  return parts.length > 0 ? parts.map((p) => `drop-shadow(${p})`).join(' ') : undefined;
}

function borderDashToSvgArray(
  dash: SlideElementData['borderDash'],
  strokeWidth: number,
): string | undefined {
  if (dash === 'dashed') return `${strokeWidth * 4} ${strokeWidth * 2.5}`;
  if (dash === 'dotted') return `${strokeWidth * 1.4} ${strokeWidth * 2}`;
  return undefined;
}

function getColorLuminance(color: string | undefined): number {
  if (!color) return 128;
  const s = color.trim();
  let r = 128;
  let g = 128;
  let b = 128;
  const hex6 = s.match(/^#([0-9a-fA-F]{6})/);
  if (hex6) {
    r = parseInt(hex6[1].slice(0, 2), 16);
    g = parseInt(hex6[1].slice(2, 4), 16);
    b = parseInt(hex6[1].slice(4, 6), 16);
  } else {
    const hex3 = s.match(/^#([0-9a-fA-F]{3})$/);
    if (hex3) {
      r = parseInt(hex3[1][0] + hex3[1][0], 16);
      g = parseInt(hex3[1][1] + hex3[1][1], 16);
      b = parseInt(hex3[1][2] + hex3[1][2], 16);
    } else {
      const rgb = s.match(/^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)/i);
      if (rgb) {
        r = Number(rgb[1]);
        g = Number(rgb[2]);
        b = Number(rgb[3]);
      }
    }
  }
  return 0.299 * r + 0.587 * g + 0.114 * b;
}

const CSS_NATIVE_PRESETS = new Set(['rect', 'roundRect', 'ellipse']);
const TEXT_RECT_INSET_PRESET_RE = /callout|cloud|ribbon|foldedCorner|star|burst|scroll|banner|heart|sun|moon/i;

const POLYGON_SHAPES = new Set<SlideShapeKind>([
  'triangle',
  'diamond',
  'hexagon',
  'octagon',
  'plus',
  'star5',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'chevron',
  'pentagon',
  'parallelogram',
]);

function getPolygonPointsPx(kind: SlideShapeKind, w: number, h: number, strokePad: number): string {
  const p = strokePad;
  const x0 = p;
  const y0 = p;
  const x1 = Math.max(p + 1, w - p);
  const y1 = Math.max(p + 1, h - p);
  const rw = x1 - x0;
  const rh = y1 - y0;
  const cx = x0 + rw / 2;
  const cy = y0 + rh / 2;

  switch (kind) {
    case 'triangle':
      return `${cx},${y0} ${x1},${y1} ${x0},${y1}`;
    case 'diamond':
      return `${cx},${y0} ${x1},${cy} ${cx},${y1} ${x0},${cy}`;
    case 'hexagon': {
      const dx = Math.min(rw * 0.35, Math.min(rw, rh) * 0.25);
      return `${x0 + dx},${y0} ${x1 - dx},${y0} ${x1},${cy} ${x1 - dx},${y1} ${x0 + dx},${y1} ${x0},${cy}`;
    }
    case 'octagon': {
      const d = Math.min(rw, rh) * 0.2929;
      return `${x0 + d},${y0} ${x1 - d},${y0} ${x1},${y0 + d} ${x1},${y1 - d} ${x1 - d},${y1} ${x0 + d},${y1} ${x0},${y1 - d} ${x0},${y0 + d}`;
    }
    case 'plus': {
      const t = Math.min(rw, rh) * 0.25;
      return `${x0 + t},${y0} ${x1 - t},${y0} ${x1 - t},${y0 + t} ${x1},${y0 + t} ${x1},${y1 - t} ${x1 - t},${y1 - t} ${x1 - t},${y1} ${x0 + t},${y1} ${x0 + t},${y1 - t} ${x0},${y1 - t} ${x0},${y0 + t} ${x0 + t},${y0 + t}`;
    }
    case 'star5': {
      const pts: string[] = [];
      const rx = rw / 2;
      const ry = rh / 2;
      for (let i = 0; i < 10; i++) {
        const angle = -Math.PI / 2 + (i * Math.PI) / 5;
        const factor = i % 2 === 0 ? 1 : 0.4;
        pts.push(`${(cx + Math.cos(angle) * rx * factor).toFixed(1)},${(cy + Math.sin(angle) * ry * factor).toFixed(1)}`);
      }
      return pts.join(' ');
    }
    case 'rightArrow': {
      const headW = Math.min(rw * 0.45, rh * 0.65);
      const shaftTop = y0 + rh * 0.25;
      const shaftBot = y1 - rh * 0.25;
      return `${x0},${shaftTop} ${x1 - headW},${shaftTop} ${x1 - headW},${y0} ${x1},${cy} ${x1 - headW},${y1} ${x1 - headW},${shaftBot} ${x0},${shaftBot}`;
    }
    case 'leftArrow': {
      const headW = Math.min(rw * 0.45, rh * 0.65);
      const shaftTop = y0 + rh * 0.25;
      const shaftBot = y1 - rh * 0.25;
      return `${x1},${shaftTop} ${x0 + headW},${shaftTop} ${x0 + headW},${y0} ${x0},${cy} ${x0 + headW},${y1} ${x0 + headW},${shaftBot} ${x1},${shaftBot}`;
    }
    case 'upArrow': {
      const headH = Math.min(rh * 0.45, rw * 0.65);
      const shaftL = x0 + rw * 0.25;
      const shaftR = x1 - rw * 0.25;
      return `${shaftL},${y1} ${shaftL},${y0 + headH} ${x0},${y0 + headH} ${cx},${y0} ${x1},${y0 + headH} ${shaftR},${y0 + headH} ${shaftR},${y1}`;
    }
    case 'downArrow': {
      const headH = Math.min(rh * 0.45, rw * 0.65);
      const shaftL = x0 + rw * 0.25;
      const shaftR = x1 - rw * 0.25;
      return `${shaftL},${y0} ${shaftL},${y1 - headH} ${x0},${y1 - headH} ${cx},${y1} ${x1},${y1 - headH} ${shaftR},${y1 - headH} ${shaftR},${y0}`;
    }
    case 'chevron': {
      const notch = Math.min(rw * 0.42, Math.min(rw, rh) * 0.5);
      return `${x0},${y0} ${x1 - notch},${y0} ${x1},${cy} ${x1 - notch},${y1} ${x0},${y1} ${x0 + notch},${cy}`;
    }
    case 'pentagon': {
      const notch = Math.min(rw * 0.35, rh * 0.5);
      return `${x0},${y0} ${x1 - notch},${y0} ${x1},${cy} ${x1 - notch},${y1} ${x0},${y1}`;
    }
    case 'parallelogram': {
      const skew = Math.min(rw * 0.25, rh * 0.35);
      return `${x0 + skew},${y0} ${x1},${y0} ${x1 - skew},${y1} ${x0},${y1}`;
    }
    default:
      return `${x0},${y0} ${x1},${y0} ${x1},${y1} ${x0},${y1}`;
  }
}

function formatTableBorderCss(
  side: SlideTableBorderSide | undefined,
  fallbackColor: string | undefined,
): string {
  if (side?.none) return 'none';
  if (side?.color) {
    return `${side.width ?? 0.75}px ${side.dash ?? 'solid'} ${side.color}`;
  }
  if (fallbackColor) {
    return `0.75px solid ${fallbackColor}`;
  }
  return 'none';
}

function formatChartNumber(val: number, fmt: string | undefined): string {
  const rounded = Math.abs(val - Math.round(val)) < 1e-6 ? String(Math.round(val)) : String(Number(val.toFixed(1)));
  if (!fmt) return rounded;
  const quoted = fmt.match(/"([^"]+)"/);
  if (quoted) return `${rounded}${quoted[1]}`;
  if (fmt.includes('%')) {
    return Math.abs(val) <= 1 && !fmt.includes('"%"')
      ? `${Math.round(val * 100)}%`
      : `${rounded}%`;
  }
  return rounded;
}

function formatAxisTick(val: number, isPercentStacked = false): string {
  if (isPercentStacked) return `${Math.round(val)}%`;
  const abs = Math.abs(val);
  if (abs >= 1_000_000) return `${Number((val / 1_000_000).toFixed(1))}M`;
  if (abs >= 10_000) return `${Number((val / 1_000).toFixed(1))}k`;
  return Math.abs(val - Math.round(val)) < 1e-6 ? String(Math.round(val)) : String(Number(val.toFixed(1)));
}

function niceStep(rawStep: number): number {
  const safe = Math.max(1e-6, Math.abs(rawStep));
  const mag = Math.pow(10, Math.floor(Math.log10(safe)));
  const norm = safe / mag;
  return (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
}

function computeNiceAxisScale(
  maxVal: number,
  explicitMin: number | undefined,
  explicitMax: number | undefined,
  reserveLabelHeadroom: boolean,
  minDataVal?: number,
): { min: number; max: number; ticks: number[] } {
  const actualMinData = minDataVal ?? 0;

  // Support negative values cleanly by spanning [min <= 0, max >= 0]
  if (actualMinData < 0 && explicitMin === undefined) {
    const posMax = Math.max(0, maxVal);
    const negMin = actualMinData;
    const paddedMax = explicitMax !== undefined ? explicitMax : posMax > 0 && reserveLabelHeadroom ? posMax * 1.12 : posMax;
    const paddedMin = reserveLabelHeadroom ? negMin * 1.12 : negMin;
    const span = Math.max(1e-6, paddedMax - paddedMin);
    const step = niceStep(span / 5);
    const min = Math.floor(paddedMin / step) * step;
    const max = explicitMax !== undefined && explicitMax > min ? explicitMax : Math.ceil(paddedMax / step) * step;
    const ticks: number[] = [];
    for (let v = min; v <= max + step * 0.01; v += step) {
      const clean = Math.abs(v) < step * 1e-6 ? 0 : Math.round(v * 1000) / 1000;
      ticks.push(clean);
    }
    return { min, max, ticks };
  }

  const effectiveMax = Math.max(1, maxVal);
  const min = explicitMin ?? 0;

  if (
    explicitMin === undefined &&
    minDataVal !== undefined &&
    minDataVal > 0 &&
    minDataVal > (effectiveMax * 5) / 6 &&
    effectiveMax > minDataVal
  ) {
    const dataSpan = effectiveMax - minDataVal;
    const step = niceStep(Math.max(dataSpan / 3, effectiveMax * 0.05));
    const autoMin = Math.max(0, Math.floor((minDataVal - step * 1.1) / step) * step);
    const autoMax = explicitMax !== undefined && explicitMax > autoMin
      ? explicitMax
      : Math.ceil(effectiveMax / step) * step;
    const ticks: number[] = [];
    for (let v = autoMin; v <= autoMax + step * 0.01; v += step) {
      ticks.push(Math.round(v * 1000) / 1000);
    }
    return { min: autoMin, max: autoMax, ticks };
  }

  if (explicitMax !== undefined && explicitMax > min) {
    const step = niceStep((explicitMax - min) / 5);
    const ticks: number[] = [];
    for (let v = min; v <= explicitMax + step * 0.01; v += step) {
      ticks.push(Math.round(v * 1000) / 1000);
    }
    return { min, max: explicitMax, ticks };
  }

  if (effectiveMax <= 100 && effectiveMax >= 50 && reserveLabelHeadroom) {
    return { min: 0, max: 120, ticks: [0, 20, 40, 60, 80, 100, 120] };
  }
  const target = reserveLabelHeadroom ? effectiveMax * 1.15 : effectiveMax;
  const step = niceStep(target / 5);
  const max = Math.ceil(target / step) * step;
  const ticks: number[] = [];
  for (let v = min; v <= max + step * 0.01; v += step) {
    ticks.push(Math.round(v * 1000) / 1000);
  }
  return { min, max, ticks };
}

function estimateTextWidthPx(text: string, fontSize: number): number {
  let units = 0;
  for (const ch of text) {
    units += ch.charCodeAt(0) > 255 ? 1.02 : 0.56;
  }
  return units * fontSize;
}

function truncateTextToWidth(text: string, maxPx: number, fontSize: number): string {
  if (estimateTextWidthPx(text, fontSize) <= maxPx) return text;
  const ellipsisW = estimateTextWidthPx('…', fontSize);
  const budget = Math.max(fontSize, maxPx - ellipsisW);
  let acc = '';
  let w = 0;
  for (const ch of text) {
    const cw = (ch.charCodeAt(0) > 255 ? 1.02 : 0.56) * fontSize;
    if (w + cw > budget) break;
    acc += ch;
    w += cw;
  }
  return acc ? `${acc}…` : text.slice(0, 1);
}

interface ChartTooltipState {
  x: number;
  y: number;
  title: string;
  value: string;
  color: string;
}

/**
 * Pure vector SVG renderer for native OOXML DrawingML charts (bar, col, line, area, pie, doughnut).
 * Supports stacked/percentStacked grouping, negative zero-baseline anchoring, luminance-aware labels,
 * X-label collision tilt/truncation, area gradients, line halos, and view/present hover tooltips.
 */
function SlideChartRenderer({
  chart,
  w,
  h,
  surfaceUid,
  elKey,
  enableTooltip,
}: {
  chart: SlideChartData;
  w: number;
  h: number;
  surfaceUid: string;
  elKey: string;
  enableTooltip: boolean;
}) {
  const [tip, setTip] = useState<ChartTooltipState | null>(null);
  const {
    chartType,
    grouping,
    title,
    categories,
    series,
    catReverseOrder,
    gapWidth = 100,
    showDataLabels,
    dataLabelFormat,
    dataLabelColor = '#202C3D',
    dataLabelFontSize = 10,
    dataLabelBold = true,
    axisColor = '#D5DFEC',
    gridColor = '#D5DFEC',
    catLabelColor = '#202C3D',
    catLabelFontSize = 10,
    valLabelColor = '#617184',
    valLabelFontSize = 9,
    valMin,
    valMax,
    showLegend,
    legendPos = 'r',
    firstSliceAng = 0,
    titleColor,
    titleFontSize,
    showCatGridlines,
    showValGridlines,
    bgColor,
    plotBgColor,
  } = chart;

  const isStacked = grouping === 'stacked' || grouping === 'percentStacked';
  const isPercentStacked = grouping === 'percentStacked';
  const hasExplicitGrid = showCatGridlines !== undefined || showValGridlines !== undefined;
  const renderCatGrid = hasExplicitGrid ? Boolean(showCatGridlines) : false;
  const renderValGrid = hasExplicitGrid ? Boolean(showValGridlines) : true;

  const renderTooltip = () => {
    if (!enableTooltip || !tip) return null;
    const text = `${tip.title}: ${tip.value}`;
    const boxW = Math.min(w - 12, Math.max(64, Math.ceil(estimateTextWidthPx(text, 10)) + 24));
    const boxH = 22;
    const bx = Math.max(6, Math.min(w - boxW - 6, tip.x - boxW / 2));
    const by = tip.y - boxH - 8 >= 4 ? tip.y - boxH - 8 : Math.min(h - boxH - 4, tip.y + 10);
    return (
      <g className="slide-chart-tooltip" style={{ pointerEvents: 'none' }}>
        <rect
          x={bx}
          y={by}
          width={boxW}
          height={boxH}
          rx={6}
          fill="rgba(15, 23, 42, 0.92)"
          stroke="rgba(148, 163, 184, 0.35)"
          strokeWidth={0.8}
        />
        <circle cx={bx + 10} cy={by + boxH / 2} r={3.5} fill={tip.color} />
        <text
          x={bx + 18}
          y={by + boxH / 2}
          dominantBaseline="central"
          fill="#F8FAFC"
          fontSize={10}
          fontWeight={600}
        >
          {truncateTextToWidth(text, boxW - 22, 10)}
        </text>
      </g>
    );
  };

  // Pie / Doughnut chart
  if (chartType === 'pie' || chartType === 'doughnut') {
    const s0 = series[0];
    if (!s0) return null;
    const total = s0.values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    const titleSz = titleFontSize ? Math.max(10, Math.min(20, titleFontSize)) : 12;
    const titleH = title ? Math.ceil(titleSz * 1.5) + 4 : 6;
    const isHorizLegend = Boolean(showLegend && (legendPos === 'b' || legendPos === 't'));
    const isLeftLegend = Boolean(showLegend && legendPos === 'l');
    const isRightLegend = Boolean(showLegend && !isHorizLegend && !isLeftLegend);
    const legendFontSz = 9.5;

    const horizRows: Array<Array<{ idx: number; label: string; color: string; itemW: number }>> = [];
    if (isHorizLegend) {
      const maxRowW = Math.max(80, w - 16);
      let curRow: Array<{ idx: number; label: string; color: string; itemW: number }> = [];
      let curW = 0;
      s0.values.forEach((_, idx) => {
        const label = categories[idx] ?? '';
        const color = s0.pointColors?.[idx] ?? CHART_PALETTE[idx % CHART_PALETTE.length];
        const itemW = Math.ceil(14 + estimateTextWidthPx(label, legendFontSz) + 12);
        if (curRow.length > 0 && curW + itemW > maxRowW) {
          horizRows.push(curRow);
          curRow = [];
          curW = 0;
        }
        curRow.push({ idx, label, color, itemW });
        curW += itemW;
      });
      if (curRow.length > 0) horizRows.push(curRow);
    }

    const horizLegendH = isHorizLegend ? horizRows.length * 16 + 10 : 0;
    const topPad = titleH + (isHorizLegend && legendPos === 't' ? horizLegendH : 2);
    const bottomPad = isHorizLegend && legendPos === 'b' ? horizLegendH + 4 : 8;
    const sideLegendW = isLeftLegend || isRightLegend ? Math.min(130, w * 0.36) : 0;
    const plotLeft = isLeftLegend ? sideLegendW : 0;
    const plotW = Math.max(40, w - sideLegendW);
    const plotH = Math.max(40, h - topPad - bottomPad);
    const cx = plotLeft + plotW / 2;
    const cy = topPad + plotH / 2;
    const r = Math.max(16, Math.min(plotW / 2 - 14, plotH / 2 - 8));
    const innerR = chartType === 'doughnut' ? r * 0.52 : 0;
    const labelRadius = innerR > 0 ? (r + innerR) / 2 : r * 0.66;

    let accAngle = -Math.PI / 2 + (firstSliceAng * Math.PI) / 180;
    const slices = s0.values.map((val, idx) => {
      const safeVal = Math.max(0, val);
      const frac = safeVal / total;
      const start = accAngle;
      const end = accAngle + frac * Math.PI * 2;
      accAngle = end;
      const isFullCircle = frac >= 0.9999;
      let d: string;
      if (isFullCircle) {
        if (innerR > 0) {
          d =
            `M ${cx - r} ${cy} A ${r} ${r} 0 1 0 ${cx + r} ${cy} A ${r} ${r} 0 1 0 ${cx - r} ${cy} Z ` +
            `M ${cx - innerR} ${cy} A ${innerR} ${innerR} 0 1 1 ${cx + innerR} ${cy} A ${innerR} ${innerR} 0 1 1 ${cx - innerR} ${cy} Z`;
        } else {
          d = `M ${cx - r} ${cy} A ${r} ${r} 0 1 0 ${cx + r} ${cy} A ${r} ${r} 0 1 0 ${cx - r} ${cy} Z`;
        }
      } else {
        const largeArc = end - start > Math.PI ? 1 : 0;
        const x1 = cx + Math.cos(start) * r;
        const y1 = cy + Math.sin(start) * r;
        const x2 = cx + Math.cos(end) * r;
        const y2 = cy + Math.sin(end) * r;
        if (innerR > 0) {
          const ix1 = cx + Math.cos(end) * innerR;
          const iy1 = cy + Math.sin(end) * innerR;
          const ix2 = cx + Math.cos(start) * innerR;
          const iy2 = cy + Math.sin(start) * innerR;
          d = `M ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} L ${ix1} ${iy1} A ${innerR} ${innerR} 0 ${largeArc} 0 ${ix2} ${iy2} Z`;
        } else {
          d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
        }
      }
      const mid = isFullCircle ? -Math.PI / 2 : (start + end) / 2;
      const lx = isFullCircle && innerR === 0 ? cx : cx + Math.cos(mid) * labelRadius;
      const ly = isFullCircle && innerR === 0 ? cy : cy + Math.sin(mid) * labelRadius;
      const color = s0.pointColors?.[idx] ?? CHART_PALETTE[idx % CHART_PALETTE.length];
      const labelFill = getColorLuminance(color) > 165 ? '#0F172A' : '#FFFFFF';
      return { d, color, lx, ly, val: safeVal, frac, labelFill, isFullCircle, label: categories[idx] ?? '' };
    });

    return (
      <svg
        width={w}
        height={h}
        viewBox={`0 0 ${w} ${h}`}
        style={{ display: 'block', fontFamily: FONT_FALLBACK }}
        onMouseLeave={enableTooltip ? () => setTip(null) : undefined}
      >
        {bgColor && bgColor !== 'transparent' && <rect x={0} y={0} width={w} height={h} fill={bgColor} />}
        {title && (
          <text
            x={w / 2}
            y={Math.round(titleSz * 1.15)}
            textAnchor="middle"
            fill={titleColor ?? catLabelColor}
            fontSize={titleSz}
            fontWeight={500}
          >
            {title}
          </text>
        )}
        {slices.map((sl, i) => (
          <g
            key={i}
            onMouseEnter={
              enableTooltip && sl.val > 0
                ? () =>
                    setTip({
                      x: sl.lx,
                      y: sl.ly,
                      title: sl.label || `#${i + 1}`,
                      value: `${formatChartNumber(sl.val, dataLabelFormat)} (${Math.round(sl.frac * 100)}%)`,
                      color: sl.color,
                    })
                : undefined
            }
          >
            {sl.val > 0 && (
              <path
                d={sl.d}
                fill={sl.color}
                fillRule={sl.isFullCircle && innerR > 0 ? 'evenodd' : undefined}
                stroke={sl.isFullCircle ? 'none' : '#FFFFFF'}
                strokeWidth={1.2}
              />
            )}
            {showDataLabels && sl.val > 0 && sl.frac >= 0.04 && (
              <text
                x={sl.lx}
                y={sl.ly}
                textAnchor="middle"
                dominantBaseline="central"
                fill={sl.labelFill}
                fontSize={dataLabelFontSize}
                fontWeight={700}
              >
                {formatChartNumber(sl.val, dataLabelFormat)}
              </text>
            )}
          </g>
        ))}
        {isHorizLegend && (
          <g transform={`translate(0, ${legendPos === 't' ? titleH + 2 : h - horizLegendH})`}>
            {horizRows.map((row, rIdx) => {
              const rowTotalW = row.reduce((sum, it) => sum + it.itemW, 0) - 10;
              let cursorX = Math.max(6, (w - rowTotalW) / 2);
              return (
                <g key={rIdx} transform={`translate(0, ${rIdx * 16 + 4})`}>
                  {row.map((it) => {
                    const x0 = cursorX;
                    cursorX += it.itemW;
                    return (
                      <g key={it.idx} transform={`translate(${x0}, 0)`}>
                        <rect x={0} y={2} width={8} height={8} rx={1.5} fill={it.color} />
                        <text x={12} y={9.5} fill={catLabelColor} fontSize={legendFontSz}>
                          {it.label}
                        </text>
                      </g>
                    );
                  })}
                </g>
              );
            })}
          </g>
        )}
        {(isLeftLegend || isRightLegend) && (
          <g transform={`translate(${isLeftLegend ? 6 : w - sideLegendW + 6}, ${topPad + 8})`}>
            {slices.map((sl, i) => (
              <g key={i} transform={`translate(0, ${i * 16})`}>
                <rect x={0} y={2} width={9} height={9} rx={1.5} fill={sl.color} />
                <text x={14} y={10} fill={catLabelColor} fontSize={legendFontSz}>
                  {sl.label}
                </text>
              </g>
            ))}
          </g>
        )}
        {renderTooltip()}
      </svg>
    );
  }

  // Compute data min/max accounting for clustered vs stacked vs percentStacked
  const catLen = Math.max(1, categories.length);
  const catTotals = isPercentStacked
    ? Array.from({ length: catLen }, (_, cIdx) =>
        series.reduce((sum, s) => sum + Math.abs(s.values[cIdx] ?? 0), 0) || 1,
      )
    : [];

  let computedMin = 0;
  let computedMax = 0;
  if (isPercentStacked) {
    computedMin = 0;
    computedMax = 100;
  } else if (isStacked) {
    for (let cIdx = 0; cIdx < catLen; cIdx += 1) {
      let pos = 0;
      let neg = 0;
      for (const s of series) {
        const v = s.values[cIdx] ?? 0;
        if (v >= 0) pos += v;
        else neg += v;
      }
      if (pos > computedMax) computedMax = pos;
      if (neg < computedMin) computedMin = neg;
    }
  } else {
    const allValues = series.flatMap((s) => s.values);
    computedMax = allValues.length > 0 ? Math.max(...allValues) : 0;
    computedMin = allValues.length > 0 ? Math.min(...allValues) : 0;
  }

  const titleSz = titleFontSize ? Math.max(10, Math.min(20, titleFontSize)) : 12;
  const legendFontSz = 9.5;
  const hasHorizLegend = Boolean(showLegend && series.length > 0 && (legendPos === 'b' || legendPos === 't'));
  const hasRightLegend = Boolean(showLegend && series.length > 0 && !hasHorizLegend);
  const sideLegendW = hasRightLegend
    ? Math.min(108, Math.max(54, Math.max(...series.map((s) => estimateTextWidthPx(s.name, legendFontSz))) + 20))
    : 0;
  const horizLegendItems = hasHorizLegend
    ? series.map((ser, sIdx) => ({
        idx: sIdx,
        name: ser.name,
        color: ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length],
        itemW: Math.ceil(12 + estimateTextWidthPx(ser.name, legendFontSz) + 12),
      }))
    : [];
  const horizLegendTotalW = horizLegendItems.reduce((sum, it) => sum + it.itemW, 0) - 10;

  // Horizontal Bar Chart (barDir="bar")
  if (chartType === 'bar') {
    const orderedIndices = categories.map((_, i) => i);
    if (!catReverseOrder) orderedIndices.reverse();

    const maxCatW = Math.max(46, ...categories.map((c) => estimateTextWidthPx(c, catLabelFontSize)));
    const padLeft = Math.min(w * 0.34, Math.ceil(maxCatW) + 14);
    const padRight = (showDataLabels && !isStacked ? 28 : 14) + (hasRightLegend ? sideLegendW + 4 : 0);
    const padTop =
      (title ? Math.ceil(titleSz * 1.45) + 6 : 6) + (hasHorizLegend && legendPos === 't' ? 18 : 0);
    const padBottom =
      Math.max(18, valLabelFontSize + 10) + (hasHorizLegend && legendPos === 'b' ? 18 : 0);
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(30, h - padTop - padBottom);

    const scale = isPercentStacked
      ? { min: 0, max: 100, ticks: [0, 20, 40, 60, 80, 100] }
      : computeNiceAxisScale(computedMax, valMin, valMax, Boolean(showDataLabels && !isStacked), computedMin);
    const span = Math.max(1e-6, scale.max - scale.min);
    const xOf = (val: number) => padLeft + ((val - scale.min) / span) * plotW;
    const zeroX = xOf(Math.max(scale.min, Math.min(scale.max, 0)));

    const catCount = Math.max(1, orderedIndices.length);
    const slotH = plotH / catCount;
    const sCount = Math.max(1, series.length);
    const groupRatio = 1 / (1 + Math.max(10, Math.min(300, gapWidth)) / 100);
    const barH = isStacked ? Math.max(5, slotH * groupRatio) : Math.max(3, (slotH * groupRatio) / sCount);
    const groupH = isStacked ? barH : barH * sCount;

    return (
      <svg
        width={w}
        height={h}
        viewBox={`0 0 ${w} ${h}`}
        style={{ display: 'block', fontFamily: FONT_FALLBACK }}
        onMouseLeave={enableTooltip ? () => setTip(null) : undefined}
      >
        {bgColor && bgColor !== 'transparent' && <rect x={0} y={0} width={w} height={h} fill={bgColor} />}
        {plotBgColor && plotBgColor !== 'transparent' && (
          <rect x={padLeft} y={padTop} width={plotW} height={plotH} fill={plotBgColor} />
        )}
        {title && (
          <text
            x={w / 2}
            y={Math.round(titleSz * 1.15)}
            textAnchor="middle"
            fill={titleColor ?? catLabelColor}
            fontSize={titleSz}
            fontWeight={600}
          >
            {title}
          </text>
        )}

        {renderCatGrid &&
          orderedIndices.map((_, rowIdx) => {
            if (rowIdx === catCount - 1) return null;
            const yGrid = padTop + (rowIdx + 1) * slotH;
            return (
              <line
                key={`hgrid_${rowIdx}`}
                x1={padLeft}
                y1={yGrid}
                x2={padLeft + plotW}
                y2={yGrid}
                stroke={gridColor}
                strokeWidth={0.75}
                opacity={0.75}
              />
            );
          })}

        {scale.ticks.map((tk, i) => {
          const gx = xOf(tk);
          return (
            <g key={`vtick_${i}`}>
              {renderValGrid && i > 0 && (
                <line
                  x1={gx}
                  y1={padTop}
                  x2={gx}
                  y2={padTop + plotH}
                  stroke={gridColor}
                  strokeWidth={0.65}
                  opacity={0.55}
                />
              )}
              <text
                x={gx}
                y={padTop + plotH + valLabelFontSize + 4}
                textAnchor="middle"
                fill={valLabelColor}
                fontSize={valLabelFontSize}
              >
                {formatAxisTick(tk, isPercentStacked)}
              </text>
            </g>
          );
        })}

        {orderedIndices.map((catIdx, rowIdx) => {
          const rowCenterY = padTop + (rowIdx + 0.5) * slotH;
          const groupTopY = rowCenterY - groupH / 2;
          let posAcc = 0;
          let negAcc = 0;
          return (
            <g key={`row_${catIdx}`}>
              <text
                x={padLeft - 8}
                y={rowCenterY}
                textAnchor="end"
                dominantBaseline="central"
                fill={catLabelColor}
                fontSize={catLabelFontSize}
              >
                {truncateTextToWidth(categories[catIdx] ?? '', padLeft - 12, catLabelFontSize)}
              </text>
              {series.map((ser, sIdx) => {
                const rawV = ser.values[catIdx] ?? 0;
                const v = isPercentStacked ? (Math.max(0, rawV) / (catTotals[catIdx] || 1)) * 100 : rawV;
                const fill = ser.pointColors?.[catIdx] ?? ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length];
                let bx0: number;
                let bx1: number;
                let by: number;

                if (isStacked) {
                  by = groupTopY;
                  if (v >= 0) {
                    bx0 = xOf(posAcc);
                    posAcc += v;
                    bx1 = xOf(posAcc);
                  } else {
                    bx1 = xOf(negAcc);
                    negAcc += v;
                    bx0 = xOf(negAcc);
                  }
                } else {
                  by = groupTopY + sIdx * barH;
                  if (v >= 0) {
                    bx0 = zeroX;
                    bx1 = xOf(v);
                  } else {
                    bx0 = xOf(v);
                    bx1 = zeroX;
                  }
                }
                const bw = Math.max(1, bx1 - bx0);
                const labelText = isPercentStacked ? `${Math.round(v)}%` : formatChartNumber(rawV, dataLabelFormat);
                const insideLabelFill = getColorLuminance(fill) > 165 ? '#0F172A' : '#FFFFFF';
                return (
                  <g
                    key={`bar_${sIdx}_${catIdx}`}
                    onMouseEnter={
                      enableTooltip
                        ? () =>
                            setTip({
                              x: (bx0 + bx1) / 2,
                              y: by,
                              title: series.length > 1 ? `${categories[catIdx]} · ${ser.name}` : categories[catIdx],
                              value: labelText,
                              color: fill,
                            })
                        : undefined
                    }
                  >
                    <rect x={bx0} y={by} width={bw} height={barH} rx={isStacked ? 0 : 1.5} fill={fill} />
                    {showDataLabels &&
                      (isStacked ? (
                        bw > 24 && (
                          <text
                            x={bx0 + bw / 2}
                            y={by + barH / 2}
                            textAnchor="middle"
                            dominantBaseline="central"
                            fill={insideLabelFill}
                            fontSize={Math.max(8, dataLabelFontSize - 1)}
                            fontWeight={dataLabelBold ? 700 : 400}
                          >
                            {labelText}
                          </text>
                        )
                      ) : (
                        <text
                          x={rawV >= 0 ? bx1 + 5 : bx0 - 5}
                          y={by + barH / 2}
                          textAnchor={rawV >= 0 ? 'start' : 'end'}
                          dominantBaseline="central"
                          fill={dataLabelColor}
                          fontSize={dataLabelFontSize}
                          fontWeight={dataLabelBold ? 700 : 400}
                        >
                          {labelText}
                        </text>
                      ))}
                  </g>
                );
              })}
            </g>
          );
        })}

        {scale.min < 0 && scale.max > 0 && (
          <line x1={zeroX} y1={padTop} x2={zeroX} y2={padTop + plotH} stroke={axisColor} strokeWidth={1.1} />
        )}
        <line x1={padLeft} y1={padTop} x2={padLeft} y2={padTop + plotH} stroke={axisColor} strokeWidth={1} />
        <line x1={padLeft} y1={padTop + plotH} x2={padLeft + plotW} y2={padTop + plotH} stroke={axisColor} strokeWidth={1} />

        {hasHorizLegend && (() => {
          let cursorX = Math.max(6, (w - horizLegendTotalW) / 2);
          const ly = legendPos === 't' ? (title ? Math.ceil(titleSz * 1.45) + 4 : 4) : h - 16;
          return (
            <g transform={`translate(0, ${ly})`}>
              {horizLegendItems.map((it) => {
                const x0 = cursorX;
                cursorX += it.itemW;
                return (
                  <g key={`bleg_${it.idx}`} transform={`translate(${x0}, 0)`}>
                    <rect x={0} y={2} width={8} height={8} rx={1.5} fill={it.color} />
                    <text x={12} y={9.5} fill={catLabelColor} fontSize={legendFontSz}>
                      {it.name}
                    </text>
                  </g>
                );
              })}
            </g>
          );
        })()}
        {hasRightLegend && (
          <g transform={`translate(${padLeft + plotW + 10}, ${padTop + 8})`}>
            {series.map((ser, sIdx) => (
              <g key={`brleg_${sIdx}`} transform={`translate(0, ${sIdx * 16})`}>
                <rect x={0} y={2} width={8} height={8} rx={1.5} fill={ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length]} />
                <text x={12} y={9.5} fill={catLabelColor} fontSize={legendFontSz}>
                  {ser.name}
                </text>
              </g>
            ))}
          </g>
        )}
        {renderTooltip()}
      </svg>
    );
  }

  // Vertical Column / Line / Area Chart
  const scale = isPercentStacked
    ? { min: 0, max: 100, ticks: [0, 20, 40, 60, 80, 100] }
    : computeNiceAxisScale(computedMax, valMin, valMax, Boolean(showDataLabels && !isStacked), computedMin);

  const maxTickW = Math.max(
    18,
    ...scale.ticks.map((tk) => estimateTextWidthPx(formatAxisTick(tk, isPercentStacked), valLabelFontSize)),
  );
  const padLeft = Math.max(32, Math.min(w * 0.28, Math.ceil(maxTickW) + 12));
  const padRight = hasRightLegend ? sideLegendW + 8 : 14;
  const padTop =
    (title ? Math.ceil(titleSz * 1.45) + 6 : showDataLabels ? 18 : 10) +
    (hasHorizLegend && legendPos === 't' ? 18 : 0);

  const plotW = Math.max(40, w - padLeft - padRight);
  const catCount = Math.max(1, categories.length);
  const slotW = plotW / catCount;
  const maxCatLabelW = Math.max(0, ...categories.map((c) => estimateTextWidthPx(c, catLabelFontSize)));
  const tiltXLabels = maxCatLabelW > slotW - 4 && catCount > 1;
  const xLabelBandH = tiltXLabels ? Math.min(44, Math.max(26, Math.round(Math.min(maxCatLabelW, 74) * 0.56))) : 20;
  const padBottom = xLabelBandH + (hasHorizLegend && legendPos === 'b' ? 20 : 4);
  const plotH = Math.max(30, h - padTop - padBottom);

  const span = Math.max(1e-6, scale.max - scale.min);
  const yOf = (val: number) => padTop + plotH - ((val - scale.min) / span) * plotH;
  const zeroY = yOf(Math.max(scale.min, Math.min(scale.max, 0)));
  const sCount = Math.max(1, series.length);
  const groupRatio = 1 / (1 + Math.max(15, Math.min(300, gapWidth)) / 100);
  const barW = isStacked ? Math.max(6, slotW * groupRatio) : Math.max(4, (slotW * groupRatio) / sCount);
  const groupW = isStacked ? barW : barW * sCount;

  const renderCategoryLabels = () =>
    categories.map((cat, cIdx) => {
      const cx = padLeft + (cIdx + 0.5) * slotW;
      if (tiltXLabels) {
        const label = truncateTextToWidth(cat, 68, catLabelFontSize);
        return (
          <text
            key={`cat_${cIdx}`}
            x={cx + 2}
            y={padTop + plotH + 10}
            textAnchor="end"
            fill={catLabelColor}
            fontSize={catLabelFontSize}
            transform={`rotate(-32 ${cx + 2} ${padTop + plotH + 10})`}
          >
            {label}
          </text>
        );
      }
      return (
        <text
          key={`cat_${cIdx}`}
          x={cx}
          y={padTop + plotH + 13}
          textAnchor="middle"
          fill={catLabelColor}
          fontSize={catLabelFontSize}
        >
          {truncateTextToWidth(cat, Math.max(18, slotW - 2), catLabelFontSize)}
        </text>
      );
    });

  // Precompute stacked area bands when chartType === 'area' && isStacked
  const stackedAreaSeries =
    chartType === 'area' && isStacked
      ? (() => {
          const running = new Array<number>(catCount).fill(0);
          return series.map((ser, sIdx) => {
            const color = ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length];
            const prevPts = running.map((val, cIdx) => ({
              x: padLeft + (cIdx + 0.5) * slotW,
              y: yOf(val),
            }));
            const topPts = categories.map((_, cIdx) => {
              const rawV = Math.max(0, ser.values[cIdx] ?? 0);
              const v = isPercentStacked ? (rawV / (catTotals[cIdx] || 1)) * 100 : rawV;
              running[cIdx] += v;
              return {
                x: padLeft + (cIdx + 0.5) * slotW,
                y: yOf(running[cIdx]),
                rawV,
                displayV: v,
              };
            });
            return { ser, sIdx, color, prevPts, topPts };
          });
        })()
      : null;

  return (
    <svg
      width={w}
      height={h}
      viewBox={`0 0 ${w} ${h}`}
      style={{ display: 'block', fontFamily: FONT_FALLBACK }}
      onMouseLeave={enableTooltip ? () => setTip(null) : undefined}
    >
      {chartType === 'area' && (
        <defs>
          {series.map((ser, sIdx) => {
            const color = ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length];
            return (
              <linearGradient
                key={`ag_${sIdx}`}
                id={`${surfaceUid}_area_${elKey}_${sIdx}`}
                x1="0%"
                y1="0%"
                x2="0%"
                y2="100%"
              >
                <stop offset="0%" stopColor={color} stopOpacity={isStacked ? 0.62 : 0.36} />
                <stop offset="100%" stopColor={color} stopOpacity={isStacked ? 0.24 : 0.03} />
              </linearGradient>
            );
          })}
        </defs>
      )}
      {bgColor && bgColor !== 'transparent' && <rect x={0} y={0} width={w} height={h} fill={bgColor} />}
      {plotBgColor && plotBgColor !== 'transparent' && (
        <rect x={padLeft} y={padTop} width={plotW} height={plotH} fill={plotBgColor} />
      )}
      {title && (
        <text
          x={w / 2}
          y={Math.round(titleSz * 1.15)}
          textAnchor="middle"
          fill={titleColor ?? catLabelColor}
          fontSize={titleSz}
          fontWeight={600}
        >
          {title}
        </text>
      )}

      {/* Horizontal value gridlines & Y ticks */}
      {scale.ticks.map((tk, i) => {
        const gy = yOf(tk);
        return (
          <g key={`yt_${i}`}>
            {renderValGrid && (
              <line x1={padLeft} y1={gy} x2={padLeft + plotW} y2={gy} stroke={gridColor} strokeWidth={0.75} opacity={0.72} />
            )}
            <text
              x={padLeft - 6}
              y={gy}
              textAnchor="end"
              dominantBaseline="central"
              fill={valLabelColor}
              fontSize={valLabelFontSize}
            >
              {formatAxisTick(tk, isPercentStacked)}
            </text>
          </g>
        );
      })}

      {/* Optional vertical category gridlines */}
      {renderCatGrid &&
        categories.map((_, cIdx) => {
          if (cIdx === 0) return null;
          const gx = padLeft + cIdx * slotW;
          return (
            <line
              key={`cg_${cIdx}`}
              x1={gx}
              y1={padTop}
              x2={gx}
              y2={padTop + plotH}
              stroke={gridColor}
              strokeWidth={0.65}
              opacity={0.5}
            />
          );
        })}

      {chartType === 'col' ? (
        categories.map((cat, cIdx) => {
          const cx = padLeft + (cIdx + 0.5) * slotW;
          const left0 = cx - groupW / 2;
          let posAcc = 0;
          let negAcc = 0;
          return (
            <g key={`col_${cIdx}`}>
              {series.map((ser, sIdx) => {
                const rawV = ser.values[cIdx] ?? 0;
                const v = isPercentStacked ? (Math.max(0, rawV) / (catTotals[cIdx] || 1)) * 100 : rawV;
                const fill = ser.pointColors?.[cIdx] ?? ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length];
                let bx: number;
                let by: number;
                let bh: number;

                if (isStacked) {
                  bx = left0;
                  if (v >= 0) {
                    const yBot = yOf(posAcc);
                    posAcc += v;
                    const yTop = yOf(posAcc);
                    by = yTop;
                    bh = Math.max(1, yBot - yTop);
                  } else {
                    const yTop = yOf(negAcc);
                    negAcc += v;
                    const yBot = yOf(negAcc);
                    by = yTop;
                    bh = Math.max(1, yBot - yTop);
                  }
                } else {
                  bx = left0 + sIdx * barW;
                  if (v >= 0) {
                    by = yOf(v);
                    bh = Math.max(1, zeroY - by);
                  } else {
                    by = zeroY;
                    bh = Math.max(1, yOf(v) - zeroY);
                  }
                }
                const labelText = isPercentStacked ? `${Math.round(v)}%` : formatChartNumber(rawV, dataLabelFormat);
                const insideLabelFill = getColorLuminance(fill) > 165 ? '#0F172A' : '#FFFFFF';
                return (
                  <g
                    key={`cb_${sIdx}`}
                    onMouseEnter={
                      enableTooltip
                        ? () =>
                            setTip({
                              x: bx + barW / 2,
                              y: rawV >= 0 ? by : by + bh,
                              title: series.length > 1 ? `${cat} · ${ser.name}` : cat,
                              value: labelText,
                              color: fill,
                            })
                        : undefined
                    }
                  >
                    <rect x={bx} y={by} width={barW} height={bh} rx={isStacked ? 0 : 1.5} fill={fill} />
                    {showDataLabels &&
                      (isStacked ? (
                        bh > 14 && (
                          <text
                            x={bx + barW / 2}
                            y={by + bh / 2}
                            textAnchor="middle"
                            dominantBaseline="central"
                            fill={insideLabelFill}
                            fontSize={Math.max(8, dataLabelFontSize - 1)}
                            fontWeight={dataLabelBold ? 700 : 400}
                          >
                            {labelText}
                          </text>
                        )
                      ) : (
                        <text
                          x={bx + barW / 2}
                          y={rawV >= 0 ? by - 4 : by + bh + dataLabelFontSize + 1}
                          textAnchor="middle"
                          fill={dataLabelColor}
                          fontSize={dataLabelFontSize}
                          fontWeight={dataLabelBold ? 700 : 400}
                        >
                          {labelText}
                        </text>
                      ))}
                  </g>
                );
              })}
            </g>
          );
        })
      ) : stackedAreaSeries ? (
        <>
          {stackedAreaSeries.map(({ ser, sIdx, color, prevPts, topPts }) => {
            const topPath = topPts.map((pt, i) => `${i === 0 ? 'M' : 'L'} ${pt.x} ${pt.y}`).join(' ');
            const revPrev = [...prevPts].reverse().map((pt) => `L ${pt.x} ${pt.y}`).join(' ');
            const areaD = topPts.length > 0 ? `${topPath} ${revPrev} Z` : '';
            return (
              <g key={`sa_${sIdx}`}>
                {areaD && <path d={areaD} fill={`url(#${surfaceUid}_area_${elKey}_${sIdx})`} />}
                <path d={topPath} fill="none" stroke={color} strokeWidth={1.8} strokeLinejoin="round" />
                {topPts.map((pt, i) => (
                  <circle
                    key={i}
                    cx={pt.x}
                    cy={pt.y}
                    r={3.2}
                    fill={color}
                    stroke="#FFFFFF"
                    strokeWidth={1.5}
                    onMouseEnter={
                      enableTooltip
                        ? () =>
                            setTip({
                              x: pt.x,
                              y: pt.y,
                              title: `${categories[i]} · ${ser.name}`,
                              value: isPercentStacked
                                ? `${Math.round(pt.displayV)}%`
                                : formatChartNumber(pt.rawV, dataLabelFormat),
                              color,
                            })
                        : undefined
                    }
                  />
                ))}
              </g>
            );
          })}
        </>
      ) : (
        <>
          {series.map((ser, sIdx) => {
            const pts = categories.map((_, cIdx) => {
              const rawVal = ser.values[cIdx] ?? 0;
              let plottedVal = rawVal;
              if (isPercentStacked) {
                let acc = 0;
                for (let k = 0; k <= sIdx; k++) acc += Math.abs(series[k].values[cIdx] ?? 0);
                plottedVal = (acc / (catTotals[cIdx] || 1)) * 100;
              } else if (isStacked) {
                let acc = 0;
                for (let k = 0; k <= sIdx; k++) acc += series[k].values[cIdx] ?? 0;
                plottedVal = acc;
              }
              return {
                x: padLeft + (cIdx + 0.5) * slotW,
                y: yOf(plottedVal),
                v: rawVal,
              };
            });
            const linePath = pts.map((pt, i) => `${i === 0 ? 'M' : 'L'} ${pt.x} ${pt.y}`).join(' ');
            const color = ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length];
            return (
              <g key={`ln_${sIdx}`}>
                {chartType === 'area' && pts.length > 0 && (
                  <path
                    d={`${linePath} L ${pts[pts.length - 1].x} ${zeroY} L ${pts[0].x} ${zeroY} Z`}
                    fill={`url(#${surfaceUid}_area_${elKey}_${sIdx})`}
                  />
                )}
                <path d={linePath} fill="none" stroke={color} strokeWidth={2.2} strokeLinejoin="round" strokeLinecap="round" />
                {pts.map((pt, i) => (
                  <g
                    key={i}
                    onMouseEnter={
                      enableTooltip
                        ? () =>
                            setTip({
                              x: pt.x,
                              y: pt.y,
                              title: series.length > 1 ? `${categories[i]} · ${ser.name}` : categories[i],
                              value: formatChartNumber(pt.v, dataLabelFormat),
                              color,
                            })
                        : undefined
                    }
                  >
                    <circle cx={pt.x} cy={pt.y} r={3.5} fill={color} stroke="#FFFFFF" strokeWidth={1.6} />
                    {showDataLabels && (
                      <text
                        x={pt.x}
                        y={pt.y - 7}
                        textAnchor="middle"
                        fill={dataLabelColor}
                        fontSize={dataLabelFontSize}
                        fontWeight={dataLabelBold ? 700 : 400}
                      >
                        {formatChartNumber(pt.v, dataLabelFormat)}
                      </text>
                    )}
                  </g>
                ))}
              </g>
            );
          })}
        </>
      )}

      {renderCategoryLabels()}

      {scale.min < 0 && scale.max > 0 && (
        <line x1={padLeft} y1={zeroY} x2={padLeft + plotW} y2={zeroY} stroke={axisColor} strokeWidth={1.1} />
      )}
      <line x1={padLeft} y1={padTop} x2={padLeft} y2={padTop + plotH} stroke={axisColor} strokeWidth={1} />
      <line x1={padLeft} y1={padTop + plotH} x2={padLeft + plotW} y2={padTop + plotH} stroke={axisColor} strokeWidth={1} />

      {hasHorizLegend && (() => {
        let cursorX = Math.max(6, (w - horizLegendTotalW) / 2);
        const ly = legendPos === 't' ? (title ? Math.ceil(titleSz * 1.45) + 4 : 4) : h - 16;
        return (
          <g transform={`translate(0, ${ly})`}>
            {horizLegendItems.map((it) => {
              const x0 = cursorX;
              cursorX += it.itemW;
              return (
                <g key={`leg_${it.idx}`} transform={`translate(${x0}, 0)`}>
                  <rect x={0} y={2} width={8} height={8} rx={1.5} fill={it.color} />
                  <text x={12} y={9.5} fill={catLabelColor} fontSize={legendFontSz}>
                    {it.name}
                  </text>
                </g>
              );
            })}
          </g>
        );
      })()}
      {hasRightLegend && (
        <g transform={`translate(${padLeft + plotW + 10}, ${padTop + 8})`}>
          {series.map((ser, sIdx) => (
            <g key={`rleg_${sIdx}`} transform={`translate(0, ${sIdx * 16})`}>
              <rect x={0} y={2} width={8} height={8} rx={1.5} fill={ser.color ?? CHART_PALETTE[sIdx % CHART_PALETTE.length]} />
              <text x={12} y={9.5} fill={catLabelColor} fontSize={legendFontSz}>
                {ser.name}
              </text>
            </g>
          ))}
        </g>
      )}
      {renderTooltip()}
    </svg>
  );
}

function renderRichParagraphs(
  paragraphs: SlideParagraph[],
  fallbackColor: string,
  fallbackFontSize: number,
  options?: {
    presentMode?: boolean;
    onJumpToSlide?: (slideIndex: number) => void;
    fitScale?: number;
  },
) {
  const fit = options?.fitScale ?? 1;
  return paragraphs.map((p, pIdx) => {
    const hasContent = p.runs.some((r) => r.text.length > 0);
    const computedPaddingLeft =
      p.marginLeft !== undefined
        ? `${p.marginLeft}px`
        : p.level
          ? `${p.level * 16}px`
          : undefined;

    const maxRunFontSize = (hasContent
      ? p.runs.reduce((m, r) => (r.fontSize && r.fontSize > m ? r.fontSize : m), 0) || fallbackFontSize
      : (p.emptyFontSize ?? fallbackFontSize)) * fit;

    return (
      <div
        key={pIdx}
        className="slide-rich-para"
        style={{
          fontSize: `${Math.round(maxRunFontSize * 100) / 100}px`,
          textAlign: p.align ?? 'left',
          marginTop: p.spaceBefore ? `${Math.round(p.spaceBefore * fit * 10) / 10}px` : undefined,
          marginBottom: p.spaceAfter ? `${Math.round(p.spaceAfter * fit * 10) / 10}px` : undefined,
          paddingLeft: computedPaddingLeft,
          textIndent: p.indent ? `${p.indent}px` : undefined,
          lineHeight: p.lineHeightPx
            ? `${Math.round(p.lineHeightPx * fit * 10) / 10}px`
            : (p.lineHeight ?? 1.15),
        }}
      >
        {p.bullet && hasContent && (
          <span
            className="slide-rich-bullet"
            style={{
              color: p.bulletColor ?? p.runs[0]?.color ?? fallbackColor,
              fontSize: `${Math.round((p.bulletFontSize ?? p.runs[0]?.fontSize ?? fallbackFontSize) * fit * 100) / 100}px`,
              fontFamily: cssFontFamily(p.bulletFontFamily),
            }}
          >
            {p.bullet}{' '}
          </span>
        )}
        {hasContent ? (
          p.runs.map((r, rIdx) => {
            const decorations: string[] = [];
            if (r.underline) decorations.push('underline');
            if (r.strike) decorations.push('line-through');
            const isClickableLink = Boolean(r.href || r.slideJumpIndex !== undefined);

            const handleLinkClick = (e: React.MouseEvent) => {
              if (!isClickableLink) return;
              if (!options?.presentMode && !e.ctrlKey && !e.metaKey) return;
              e.stopPropagation();
              if (r.slideJumpIndex !== undefined) {
                options?.onJumpToSlide?.(r.slideJumpIndex);
              } else if (r.href) {
                window.open(r.href, '_blank', 'noopener,noreferrer');
              }
            };

            return (
              <span
                key={rIdx}
                className={isClickableLink ? 'slide-rich-link' : undefined}
                title={
                  r.slideJumpIndex !== undefined
                    ? `${options?.presentMode ? '点击' : 'Ctrl+点击'}跳转至第 ${r.slideJumpIndex + 1} 页`
                    : r.href
                      ? `${options?.presentMode ? '点击' : 'Ctrl+点击'}打开链接：${r.href}`
                      : undefined
                }
                onClick={isClickableLink ? handleLinkClick : undefined}
                style={{
                  color: r.color ?? fallbackColor,
                  fontSize: `${Math.round((r.fontSize ?? fallbackFontSize) * fit * 100) / 100}px`,
                  fontWeight: r.bold ? 700 : 400,
                  fontStyle: r.italic ? 'italic' : 'normal',
                  textTransform: r.textTransform,
                  fontVariant: r.smallCaps ? 'small-caps' : undefined,
                  verticalAlign: r.verticalAlign,
                  textDecoration: decorations.length > 0 ? decorations.join(' ') : undefined,
                  fontFamily: cssFontFamily(r.fontFamily),
                  letterSpacing: r.letterSpacing ? `${r.letterSpacing}px` : undefined,
                  cursor: isClickableLink && options?.presentMode ? 'pointer' : undefined,
                }}
              >
                {r.text}
              </span>
            );
          })
        ) : (
          <span style={{ fontSize: `${Math.round((p.emptyFontSize ?? fallbackFontSize) * fit * 100) / 100}px` }}>
            {'\u00A0'}
          </span>
        )}
      </div>
    );
  });
}

/**
 * Runtime DrawingML <a:normAutofit> guard.
 * Skips synchronous DOM `scrollHeight` reflow completely when `thumbnailMode` is true.
 */
function AutoFitRichText({
  paragraphs,
  fallbackColor,
  fallbackFontSize,
  availableHeight,
  enabled,
  thumbnailMode,
  noWrap,
  textOrientation,
  textShadow,
  presentMode,
  onJumpToSlide,
}: {
  paragraphs: SlideParagraph[];
  fallbackColor: string;
  fallbackFontSize: number;
  availableHeight: number;
  enabled: boolean;
  thumbnailMode: boolean;
  noWrap?: boolean;
  textOrientation?: SlideElementData['textOrientation'];
  textShadow?: string;
  presentMode?: boolean;
  onJumpToSlide?: (slideIndex: number) => void;
}) {
  const ref = useRef<HTMLDivElement | null>(null);
  const contentKey = useMemo(
    () =>
      `${enabled ? '1' : '0'}:${Math.round(availableHeight)}:${paragraphs
        .map((p) => p.runs.map((r) => `${r.text}:${r.fontSize ?? ''}`).join('|'))
        .join('\n')}`,
    [enabled, availableHeight, paragraphs],
  );
  const [fitScale, setFitScale] = useState(1);
  const lastKeyRef = useRef<string>(contentKey);
  const stepCountRef = useRef<number>(0);

  useLayoutEffect(() => {
    if (thumbnailMode || !enabled || availableHeight <= 8) {
      stepCountRef.current = 0;
      lastKeyRef.current = contentKey;
      if (fitScale !== 1) setFitScale(1);
      return;
    }
    if (lastKeyRef.current !== contentKey) {
      lastKeyRef.current = contentKey;
      stepCountRef.current = 0;
      if (fitScale !== 1) {
        setFitScale(1);
        return;
      }
    }
    const node = ref.current;
    if (!node || stepCountRef.current >= 8) return;
    const measuredH = node.scrollHeight;
    // Strictly monotonic shrink (never bounce back to 1 inside measurement!) to prevent React infinite loop crashes
    if (measuredH > availableHeight + 2 && fitScale > 0.55) {
      const ratio = Math.sqrt(availableHeight / measuredH);
      const next = Math.max(0.55, Math.min(fitScale - 0.03, Math.round(fitScale * ratio * 100) / 100));
      if (next < fitScale) {
        stepCountRef.current += 1;
        setFitScale(next);
      }
    }
  }, [thumbnailMode, enabled, availableHeight, contentKey, fitScale]);

  return (
    <div
      ref={ref}
      className="slide-rich-text"
      style={{
        ...(noWrap ? { whiteSpace: 'nowrap' } : {}),
        textShadow,
        writingMode: textOrientation === 'horizontal' ? undefined : textOrientation,
        textOrientation: textOrientation === 'horizontal' ? undefined : 'mixed',
      }}
    >
      {renderRichParagraphs(paragraphs, fallbackColor, fallbackFontSize, {
        presentMode,
        onJumpToSlide,
        fitScale: !thumbnailMode && enabled ? fitScale : 1,
      })}
    </div>
  );
}

interface SlideElementViewProps {
  el: SlideElementData;
  slideId: string;
  scale: number;
  surfaceUid: string;
  interactive: boolean;
  presentMode: boolean;
  thumbnailMode: boolean;
  canEdit: boolean;
  isSelected: boolean;
  isMultiSelected: boolean;
  isEditing: boolean;
  textDraft?: string;
  richDraft?: { content: string; paragraphs: SlideParagraph[] };
  onSelectElement?: (elId: string | null, opts?: { shiftKey?: boolean }) => void;
  onStartEdit?: (elId: string) => void;
  onEndEdit?: () => void;
  onTextChange?: (slideId: string, el: SlideElementData, val: string) => void;
  onRichTextChange?: (slideId: string, el: SlideElementData, content: string, paragraphs: SlideParagraph[]) => void;
  onElementPointerDown?: (e: React.PointerEvent, el: SlideElementData) => void;
  onElementPointerMove?: (e: React.PointerEvent) => void;
  onElementPointerUp?: () => void;
  onResizePointerDown?: (e: React.PointerEvent, el: SlideElementData, dir: ResizeHandleDir) => void;
  onRotatePointerDown?: (e: React.PointerEvent, el: SlideElementData) => void;
  onTableCellChange?: (slideId: string, el: SlideElementData, rowIdx: number, colIdx: number, value: string) => void;
  onTableMutate?: (
    slideId: string,
    el: SlideElementData,
    action: TableMutateAction,
    rowIdx?: number,
    colIdx?: number,
  ) => void;
  onJumpToSlide?: (slideIndex: number) => void;
}

const SlideElementView = memo(function SlideElementView({
  el,
  slideId,
  scale,
  surfaceUid,
  interactive,
  presentMode,
  thumbnailMode,
  canEdit,
  isSelected,
  isMultiSelected,
  isEditing,
  textDraft,
  richDraft,
  onSelectElement,
  onStartEdit,
  onEndEdit,
  onTextChange,
  onRichTextChange,
  onElementPointerDown,
  onElementPointerMove,
  onElementPointerUp,
  onResizePointerDown,
  onRotatePointerDown,
  onTableCellChange,
  onTableMutate,
  onJumpToSlide,
}: SlideElementViewProps) {
  const [editingCell, setEditingCell] = useState<{ r: number; c: number; draft: string } | null>(null);
  const isMaster = Boolean(el.fromMaster);
  const cleanId = el.id.replace(/[^a-zA-Z0-9_-]/g, '');

  const displayText = richDraft
    ? richDraft.content
    : textDraft !== undefined
      ? textDraft
      : el.content;
  const displayParagraphs = richDraft?.paragraphs ?? el.paragraphs;
  const hasShapeLink = Boolean(el.href || el.slideJumpIndex !== undefined);

  const transforms: string[] = [];
  if (el.rotation) transforms.push(`rotate(${el.rotation}deg)`);
  if (el.type !== 'line') {
    if (el.flipH) transforms.push('scaleX(-1)');
    if (el.flipV) transforms.push('scaleY(-1)');
  }

  const triggerShapeLink = (e: React.MouseEvent): boolean => {
    if (!hasShapeLink) return false;
    if (!presentMode && !e.ctrlKey && !e.metaKey) return false;
    e.stopPropagation();
    if (el.slideJumpIndex !== undefined) {
      onJumpToSlide?.(el.slideJumpIndex);
      return true;
    }
    if (el.href) {
      window.open(el.href, '_blank', 'noopener,noreferrer');
      return true;
    }
    return false;
  };

  const commonEvents =
    interactive && !isMaster
      ? {
          onPointerDown: (e: React.PointerEvent) => onElementPointerDown?.(e, el),
          onPointerMove: onElementPointerMove,
          onPointerUp: onElementPointerUp,
          onPointerCancel: onElementPointerUp,
          onClick: (e: React.MouseEvent) => {
            if (triggerShapeLink(e)) return;
            e.stopPropagation();
            onSelectElement?.(el.id, { shiftKey: e.shiftKey });
          },
          onDoubleClick: (e: React.MouseEvent) => {
            e.stopPropagation();
            if (
              canEdit &&
              el.type !== 'image' &&
              el.type !== 'line' &&
              el.type !== 'table' &&
              el.type !== 'chart'
            ) {
              onSelectElement?.(el.id);
              onStartEdit?.(el.id);
            }
          },
        }
      : presentMode && hasShapeLink
        ? {
            onClick: (e: React.MouseEvent) => {
              triggerShapeLink(e);
            },
          }
        : {};

  const shapeLinkTitle = hasShapeLink
    ? el.slideJumpIndex !== undefined
      ? `${presentMode ? '点击' : 'Ctrl+点击'}跳转至第 ${el.slideJumpIndex + 1} 页`
      : `${presentMode ? '点击' : 'Ctrl+点击'}打开链接：${el.href}`
    : undefined;

  const renderHandles = () =>
    isSelected && !isMultiSelected && canEdit && !isEditing ? (
      <>
        {onRotatePointerDown && el.type !== 'table' && el.type !== 'chart' && (
          <div className="slide-rotate-anchor" onPointerDown={(e) => e.stopPropagation()}>
            <div className="slide-rotate-stem" />
            <div
              className="slide-rotate-handle"
              title="拖拽旋转（按住 Shift 以 15° 对齐）"
              onPointerDown={(e) => {
                e.stopPropagation();
                onRotatePointerDown(e, el);
              }}
            />
          </div>
        )}
        {RESIZE_HANDLES.map((dir) => (
          <div
            key={dir}
            className={`slide-resize-handle handle-${dir}`}
            onPointerDown={(e) => {
              e.stopPropagation();
              onResizePointerDown?.(e, el, dir);
            }}
          />
        ))}
      </>
    ) : null;

  // 1. Line / Connector / Arrow
  if (el.type === 'line') {
    const boxW = Math.max(el.w, 1);
    const boxH = Math.max(el.h, 1);
    const x1 = el.flipH ? el.w : 0;
    const y1 = el.flipV ? el.h : 0;
    const x2 = el.flipH ? 0 : el.w;
    const y2 = el.flipV ? 0 : el.h;
    const strokeColor = el.borderColor ?? '#64748B';
    const strokeWidth = el.borderWidth ?? 1;
    const dash = borderDashToSvgArray(el.borderDash, strokeWidth);
    const markerId = `${surfaceUid}_arr_${cleanId}_end`;
    const evaluatedConnector =
      el.presetGeom && el.presetGeom !== 'line' && el.presetGeom !== 'straightConnector1'
        ? evaluatePresetGeometry(el.presetGeom, boxW, boxH, el.adjustValues)
        : null;
    const lineTransforms = [...transforms];
    if (evaluatedConnector) {
      if (el.flipH) lineTransforms.push('scaleX(-1)');
      if (el.flipV) lineTransforms.push('scaleY(-1)');
    }

    return (
      <div
        data-slide-el-id={el.id}
        className={`slide-el-node el-line ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''} ${isMultiSelected ? 'is-multi-selected' : ''}`}
        style={{
          left: `${el.x}px`,
          top: `${el.y}px`,
          width: `${Math.max(boxW, 4)}px`,
          height: `${Math.max(boxH, 4)}px`,
          opacity: el.opacity,
          transform: lineTransforms.length > 0 ? lineTransforms.join(' ') : undefined,
          pointerEvents: interactive && !isMaster ? 'auto' : 'none',
        }}
        {...commonEvents}
      >
        <svg
          width={boxW}
          height={boxH}
          viewBox={`0 0 ${boxW} ${boxH}`}
          style={{ overflow: 'visible', display: 'block' }}
        >
          {(el.lineStartArrow || el.lineEndArrow) && (
            <defs>
              <marker
                id={markerId}
                viewBox="0 0 10 10"
                refX="8.5"
                refY="5"
                markerWidth="6"
                markerHeight="6"
                orient="auto-start-reverse"
              >
                <path d="M 0 1.2 L 9.5 5 L 0 8.8 z" fill={strokeColor} />
              </marker>
            </defs>
          )}
          {evaluatedConnector ? (
            evaluatedConnector.paths.map((p, idx) => (
              <path
                key={idx}
                d={p.d}
                fill="none"
                stroke={strokeColor}
                strokeWidth={strokeWidth}
                strokeDasharray={dash}
                strokeLinecap="round"
                strokeLinejoin="round"
                markerStart={idx === 0 && el.lineStartArrow ? `url(#${markerId})` : undefined}
                markerEnd={
                  idx === evaluatedConnector.paths.length - 1 && el.lineEndArrow
                    ? `url(#${markerId})`
                    : undefined
                }
              />
            ))
          ) : (
            <line
              x1={x1}
              y1={y1}
              x2={x2}
              y2={y2}
              stroke={strokeColor}
              strokeWidth={strokeWidth}
              strokeDasharray={dash}
              strokeLinecap="round"
              markerStart={el.lineStartArrow ? `url(#${markerId})` : undefined}
              markerEnd={el.lineEndArrow ? `url(#${markerId})` : undefined}
            />
          )}
        </svg>
        {renderHandles()}
      </div>
    );
  }

  // 2. Embedded Picture (with OOXML srcRect crop, opacity, preset clipping, lazy decoding)
  if (el.type === 'image' && el.imageUrl) {
    const crop = el.imageCrop;
    let imgStyle: React.CSSProperties;
    const imgRadius =
      el.shapeKind === 'ellipse'
        ? '50%'
        : el.borderRadius
          ? `${el.borderRadius}px`
          : undefined;
    const imgClipGeom =
      el.presetGeom && !CSS_NATIVE_PRESETS.has(el.presetGeom)
        ? evaluatePresetGeometry(el.presetGeom, el.w, el.h, el.adjustValues)
        : null;
    const imgClipPathCss = imgClipGeom?.paths[0]?.d
      ? `path('${imgClipGeom.paths[0].d}')`
      : undefined;
    if (crop) {
      const visW = Math.max(0.02, 1 - crop.left - crop.right);
      const visH = Math.max(0.02, 1 - crop.top - crop.bottom);
      imgStyle = {
        position: 'absolute',
        width: `${(100 / visW).toFixed(4)}%`,
        height: `${(100 / visH).toFixed(4)}%`,
        left: `${((-crop.left / visW) * 100).toFixed(4)}%`,
        top: `${((-crop.top / visH) * 100).toFixed(4)}%`,
        maxWidth: 'none',
        maxHeight: 'none',
        objectFit: 'fill',
        display: 'block',
      };
    } else {
      imgStyle = {
        width: '100%',
        height: '100%',
        objectFit: el.imageFit ?? 'fill',
        borderRadius: imgRadius,
        display: 'block',
      };
    }

    return (
      <div
        data-slide-el-id={el.id}
        title={shapeLinkTitle}
        className={`slide-el-node el-image ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''} ${isMultiSelected ? 'is-multi-selected' : ''}`}
        style={{
          left: `${el.x}px`,
          top: `${el.y}px`,
          width: `${el.w}px`,
          height: `${el.h}px`,
          backgroundColor: el.bgColor,
          overflow: isSelected && !isMultiSelected ? 'visible' : 'hidden',
          borderRadius: imgRadius,
          border: el.borderColor
            ? `${el.borderWidth ?? 1}px ${el.borderDash ?? 'solid'} ${el.borderColor}`
            : undefined,
          boxShadow: el.shadow,
          opacity: el.opacity,
          transform: transforms.length > 0 ? transforms.join(' ') : undefined,
          pointerEvents: interactive && !isMaster ? 'auto' : presentMode && hasShapeLink ? 'auto' : 'none',
          cursor: presentMode && hasShapeLink ? 'pointer' : undefined,
        }}
        {...commonEvents}
      >
        <div
          style={{
            position: 'relative',
            width: '100%',
            height: '100%',
            overflow: 'hidden',
            borderRadius: imgClipPathCss ? undefined : imgRadius,
            clipPath: imgClipPathCss,
          }}
        >
          <img
            src={el.imageUrl}
            alt=""
            draggable={false}
            loading={!interactive ? 'lazy' : undefined}
            decoding={!interactive ? 'async' : undefined}
            style={imgStyle}
          />
        </div>
        {renderHandles()}
      </div>
    );
  }

  // 3. Native PowerPoint DrawingML Chart
  if (el.type === 'chart' && el.chart) {
    return (
      <div
        data-slide-el-id={el.id}
        className={`slide-el-node el-chart ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''} ${isMultiSelected ? 'is-multi-selected' : ''}`}
        style={{
          left: `${el.x}px`,
          top: `${el.y}px`,
          width: `${el.w}px`,
          height: `${el.h}px`,
          border: el.borderColor ? `1px solid ${el.borderColor}` : undefined,
          boxShadow: el.shadow,
          opacity: el.opacity,
          transform: transforms.length > 0 ? transforms.join(' ') : undefined,
          pointerEvents: interactive && !isMaster ? 'auto' : presentMode ? 'auto' : 'none',
        }}
        {...commonEvents}
      >
        <SlideChartRenderer
          chart={el.chart}
          w={el.w}
          h={el.h}
          surfaceUid={surfaceUid}
          elKey={cleanId}
          enableTooltip={!thumbnailMode && (presentMode || !canEdit)}
        />
        {renderHandles()}
      </div>
    );
  }

  // 4. Native Styled PowerPoint Table (inline editable cells + mini row/col/header controls)
  if (el.type === 'table' && el.table) {
    const tbl = el.table;
    const totalColW = tbl.colWidths.reduce((a, b) => a + b, 0) || 1;
    const invScale = Math.max(0.65, Math.min(2, 1 / Math.max(0.35, scale)));
    const placeTableBarBelow = el.y < 44;

    const commitCellEdit = (nextCell?: { r: number; c: number }) => {
      if (!editingCell) return;
      const curCell = tbl.rows[editingCell.r]?.[editingCell.c];
      if (curCell && editingCell.draft !== curCell.text) {
        onTableCellChange?.(slideId, el, editingCell.r, editingCell.c, editingCell.draft);
      }
      if (nextCell && tbl.rows[nextCell.r]?.[nextCell.c] && !tbl.rows[nextCell.r][nextCell.c].hidden) {
        setEditingCell({
          r: nextCell.r,
          c: nextCell.c,
          draft: tbl.rows[nextCell.r][nextCell.c].text,
        });
      } else {
        setEditingCell(null);
      }
    };

    return (
      <div
        data-slide-el-id={el.id}
        className={`slide-el-node el-table ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''} ${isMultiSelected ? 'is-multi-selected' : ''}`}
        style={{
          left: `${el.x}px`,
          top: `${el.y}px`,
          width: `${el.w}px`,
          height: `${el.h}px`,
          boxShadow: el.shadow,
          opacity: el.opacity,
          transform: transforms.length > 0 ? transforms.join(' ') : undefined,
          pointerEvents: interactive && !isMaster ? 'auto' : 'none',
        }}
        {...commonEvents}
      >
        {isSelected && !isMultiSelected && canEdit && onTableMutate && (
          <div
            className={`slide-table-minibar ${placeTableBarBelow ? 'minibar-below' : ''}`}
            style={{
              transform: `scale(${invScale})`,
              transformOrigin: placeTableBarBelow ? 'top left' : 'bottom left',
            }}
            onPointerDown={(e) => e.stopPropagation()}
            onClick={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              className="slide-table-mini-btn"
              title="在末尾添加一行"
              onClick={() => onTableMutate(slideId, el, 'addRow', editingCell?.r)}
            >
              + 行
            </button>
            <button
              type="button"
              className="slide-table-mini-btn"
              title="删除当前行或末行"
              disabled={tbl.rows.length <= 1}
              onClick={() => {
                setEditingCell(null);
                onTableMutate(slideId, el, 'delRow', editingCell?.r);
              }}
            >
              - 行
            </button>
            <span className="slide-minibar-sep" />
            <button
              type="button"
              className="slide-table-mini-btn"
              title="在右侧添加一列"
              onClick={() => onTableMutate(slideId, el, 'addCol', undefined, editingCell?.c)}
            >
              + 列
            </button>
            <button
              type="button"
              className="slide-table-mini-btn"
              title="删除当前列或末列"
              disabled={(tbl.rows[0]?.length ?? 0) <= 1}
              onClick={() => {
                setEditingCell(null);
                onTableMutate(slideId, el, 'delCol', undefined, editingCell?.c);
              }}
            >
              - 列
            </button>
            <span className="slide-minibar-sep" />
            <button
              type="button"
              className="slide-table-mini-btn"
              title="切换首行表头高亮"
              onClick={() => onTableMutate(slideId, el, 'toggleHeader')}
            >
              表头
            </button>
          </div>
        )}
        <table className="slide-native-table">
          {tbl.colWidths.length > 0 && (
            <colgroup>
              {tbl.colWidths.map((cw, idx) => (
                <col key={idx} style={{ width: `${(cw / totalColW) * 100}%` }} />
              ))}
            </colgroup>
          )}
          <tbody>
            {tbl.rows.map((row, rIdx) => (
              <tr
                key={rIdx}
                style={{
                  height: tbl.rowHeights[rIdx] ? `${tbl.rowHeights[rIdx]}px` : undefined,
                }}
              >
                {row.map((cell, cIdx) => {
                  if (cell.hidden) return null;
                  const hasExplicitSides = Boolean(
                    cell.borderTop || cell.borderRight || cell.borderBottom || cell.borderLeft,
                  );
                  const cellPad = cell.padding
                    ? `${cell.padding[0]}px ${cell.padding[1]}px ${cell.padding[2]}px ${cell.padding[3]}px`
                    : '3px 6px';
                  const isEditingThisCell =
                    isSelected && canEdit && editingCell?.r === rIdx && editingCell?.c === cIdx;
                  const firstRun = cell.paragraphs?.[0]?.runs?.[0];
                  return (
                    <td
                      key={cIdx}
                      colSpan={cell.colSpan}
                      rowSpan={cell.rowSpan}
                      className={isEditingThisCell ? 'is-cell-editing' : undefined}
                      onDoubleClick={
                        interactive && canEdit && !isMaster && onTableCellChange
                          ? (e) => {
                              e.stopPropagation();
                              onSelectElement?.(el.id);
                              setEditingCell({ r: rIdx, c: cIdx, draft: cell.text });
                            }
                          : undefined
                      }
                      style={{
                        backgroundColor: cell.bgColor,
                        borderTop: hasExplicitSides
                          ? formatTableBorderCss(cell.borderTop, undefined)
                          : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`,
                        borderRight: hasExplicitSides
                          ? formatTableBorderCss(cell.borderRight, undefined)
                          : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`,
                        borderBottom: hasExplicitSides
                          ? formatTableBorderCss(cell.borderBottom, undefined)
                          : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`,
                        borderLeft: hasExplicitSides
                          ? formatTableBorderCss(cell.borderLeft, undefined)
                          : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`,
                        padding: cellPad,
                        verticalAlign: cell.valign ?? 'middle',
                      }}
                    >
                      {isEditingThisCell ? (
                        <input
                          type="text"
                          autoFocus
                          className="slide-table-cell-input"
                          value={editingCell.draft}
                          style={{
                            color: firstRun?.color ?? (getColorLuminance(cell.bgColor) < 130 ? '#FFFFFF' : '#0F172A'),
                            fontSize: `${firstRun?.fontSize ?? 11}px`,
                            fontWeight: firstRun?.bold ? 700 : 400,
                            textAlign: cell.paragraphs?.[0]?.align ?? 'left',
                          }}
                          onPointerDown={(e) => e.stopPropagation()}
                          onClick={(e) => e.stopPropagation()}
                          onChange={(e) =>
                            setEditingCell((prev) => (prev ? { ...prev, draft: e.target.value } : null))
                          }
                          onBlur={() => commitCellEdit()}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.preventDefault();
                              e.stopPropagation();
                              setEditingCell(null);
                            } else if (e.key === 'Enter') {
                              e.preventDefault();
                              e.stopPropagation();
                              commitCellEdit(rIdx + 1 < tbl.rows.length ? { r: rIdx + 1, c: cIdx } : undefined);
                            } else if (e.key === 'Tab') {
                              e.preventDefault();
                              e.stopPropagation();
                              const nextC = e.shiftKey ? cIdx - 1 : cIdx + 1;
                              if (nextC >= 0 && nextC < row.length) {
                                commitCellEdit({ r: rIdx, c: nextC });
                              } else if (!e.shiftKey && rIdx + 1 < tbl.rows.length) {
                                commitCellEdit({ r: rIdx + 1, c: 0 });
                              } else {
                                commitCellEdit();
                              }
                            }
                          }}
                        />
                      ) : cell.paragraphs && cell.paragraphs.length > 0 ? (
                        renderRichParagraphs(cell.paragraphs, '#0F172A', 11, {
                          presentMode,
                          onJumpToSlide,
                        })
                      ) : (
                        <span>{cell.text}</span>
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
        {renderHandles()}
      </div>
    );
  }

  // 5. All 187 ECMA-376 Preset Geometries, Legacy Polygons & Custom Vector Shapes
  const isCustomPath = el.shapeKind === 'custom' && Boolean(el.customSvgPath && el.customSvgViewBox);
  const evaluatedPreset =
    !isCustomPath && el.presetGeom && !CSS_NATIVE_PRESETS.has(el.presetGeom)
      ? evaluatePresetGeometry(el.presetGeom, el.w, el.h, el.adjustValues)
      : null;
  const isPresetSvg = Boolean(evaluatedPreset && evaluatedPreset.paths.length > 0);
  const isPolygon = !isPresetSvg && Boolean(el.shapeKind && POLYGON_SHAPES.has(el.shapeKind));
  const isSvgShape = isPresetSvg || isPolygon || isCustomPath;

  // 6. Standard Shape / Card / Text / Title
  let padTuple: [number, number, number, number] = el.padding
    ? [el.padding[0], el.padding[1], el.padding[2], el.padding[3]]
    : el.type === 'card'
      ? [10, 14, 10, 14]
      : el.bgColor || el.bgGradient || el.borderColor
        ? [4, 8, 4, 8]
        : [2, 4, 2, 4];
  if (
    isPresetSvg &&
    evaluatedPreset?.textRect &&
    el.presetGeom &&
    TEXT_RECT_INSET_PRESET_RE.test(el.presetGeom)
  ) {
    const tr = evaluatedPreset.textRect;
    const trW = tr.right - tr.left;
    const trH = tr.bottom - tr.top;
    if (trW >= el.w * 0.35 && trH >= el.h * 0.35) {
      padTuple = [
        Math.max(padTuple[0], Math.round(tr.top * 10) / 10),
        Math.max(padTuple[1], Math.round((el.w - tr.right) * 10) / 10),
        Math.max(padTuple[2], Math.round((el.h - tr.bottom) * 10) / 10),
        Math.max(padTuple[3], Math.round(tr.left * 10) / 10),
      ];
    }
  }
  const pad = `${padTuple[0]}px ${padTuple[1]}px ${padTuple[2]}px ${padTuple[3]}px`;

  const justifyContent =
    el.valign === 'middle'
      ? 'center'
      : el.valign === 'bottom'
        ? 'flex-end'
        : 'flex-start';

  const computedRadius =
    el.shapeKind === 'ellipse'
      ? '50%'
      : el.borderRadius !== undefined
        ? `${el.borderRadius}px`
        : !el.shapeKind && el.bgColor
          ? '10px'
          : '0px';

  const useRichParagraphs =
    !isEditing &&
    !(textDraft !== undefined && !richDraft) &&
    displayParagraphs &&
    displayParagraphs.length > 0;

  const strokeW = el.borderColor ? (el.borderWidth ?? 1) : 0;
  const svgDash = borderDashToSvgArray(el.borderDash, strokeW || 1);
  const svgGradId = `${surfaceUid}_sgrad_${cleanId}`;
  const svgGradient = isSvgShape ? parseCssGradientForSvg(el.bgGradient) : null;
  const svgImgPatternId = `${surfaceUid}_simg_${cleanId}`;
  const svgFilterShadow = isSvgShape ? cssShadowToSvgFilter(el.shadow) : undefined;
  const availableTextHeight = Math.max(8, el.h - padTuple[0] - padTuple[2]);

  return (
    <div
      data-slide-el-id={el.id}
      title={shapeLinkTitle}
      className={`slide-el-node ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''} ${isMultiSelected ? 'is-multi-selected' : ''} ${isEditing ? 'is-editing' : ''}`}
      style={{
        left: `${el.x}px`,
        top: `${el.y}px`,
        width: `${el.w}px`,
        height: `${el.h}px`,
        backgroundColor: isSvgShape ? 'transparent' : (el.bgColor ?? 'transparent'),
        backgroundImage: !isSvgShape
          ? el.imageUrl
            ? `url(${el.imageUrl})`
            : el.bgGradient
          : undefined,
        backgroundSize: el.imageUrl ? '100% 100%' : undefined,
        border:
          !isSvgShape && el.borderColor
            ? `${el.borderWidth ?? 1}px ${el.borderDash ?? 'solid'} ${el.borderColor}`
            : undefined,
        borderRadius: !isSvgShape ? computedRadius : undefined,
        boxShadow: !isSvgShape ? el.shadow : undefined,
        opacity: el.opacity,
        transform: transforms.length > 0 ? transforms.join(' ') : undefined,
        padding: el.content || isEditing ? pad : '0px',
        display: 'flex',
        flexDirection: 'column',
        justifyContent,
        pointerEvents:
          interactive && !isMaster
            ? 'auto'
            : presentMode && hasShapeLink
              ? 'auto'
              : 'none',
        cursor: presentMode && hasShapeLink ? 'pointer' : undefined,
      }}
      {...commonEvents}
    >
      {isPresetSvg && evaluatedPreset && (
        <svg
          className="slide-polygon-bg"
          width={el.w}
          height={el.h}
          viewBox={`0 0 ${Math.max(1, el.w)} ${Math.max(1, el.h)}`}
          style={{ overflow: 'visible', filter: svgFilterShadow }}
        >
          {(svgGradient || el.imageUrl) && (
            <defs>
              {svgGradient && renderSvgGradientDef(svgGradId, svgGradient)}
              {el.imageUrl && (
                <pattern id={svgImgPatternId} width="100%" height="100%" patternContentUnits="objectBoundingBox">
                  <image href={el.imageUrl} width="1" height="1" preserveAspectRatio="none" />
                </pattern>
              )}
            </defs>
          )}
          {evaluatedPreset.paths.map((p, idx) => {
            const gradBaseHex =
              !el.bgColor && el.bgGradient ? el.bgGradient.match(/#[0-9a-fA-F]{6}\b/)?.[0] : undefined;
            const shadeBase = el.bgColor ?? gradBaseHex;
            const pathFill =
              p.fillMode === 'none'
                ? 'none'
                : el.imageUrl && p.fillMode === 'norm'
                  ? `url(#${svgImgPatternId})`
                  : svgGradient && p.fillMode === 'norm'
                    ? `url(#${svgGradId})`
                    : applyDrawingMlFillShade(shadeBase, p.fillMode);
            return (
              <path
                key={idx}
                d={p.d}
                fill={pathFill}
                stroke={p.stroke && el.borderColor ? el.borderColor : 'none'}
                strokeWidth={p.stroke ? strokeW : 0}
                strokeDasharray={p.stroke ? svgDash : undefined}
                strokeLinejoin="miter"
              />
            );
          })}
        </svg>
      )}

      {isPolygon && el.shapeKind && (
        <svg
          className="slide-polygon-bg"
          width={el.w}
          height={el.h}
          viewBox={`0 0 ${Math.max(1, el.w)} ${Math.max(1, el.h)}`}
          style={{ overflow: 'visible', filter: svgFilterShadow }}
        >
          {svgGradient && <defs>{renderSvgGradientDef(svgGradId, svgGradient)}</defs>}
          <polygon
            points={getPolygonPointsPx(el.shapeKind, el.w, el.h, strokeW / 2)}
            fill={svgGradient ? `url(#${svgGradId})` : (el.bgColor ?? 'transparent')}
            stroke={el.borderColor ?? 'none'}
            strokeWidth={strokeW}
            strokeDasharray={svgDash}
            strokeLinejoin="miter"
          />
        </svg>
      )}

      {isCustomPath && el.customSvgPath && el.customSvgViewBox && (
        <svg
          className="slide-polygon-bg"
          viewBox={`0 0 ${el.customSvgViewBox[0]} ${el.customSvgViewBox[1]}`}
          preserveAspectRatio="none"
          style={{ overflow: 'visible', filter: svgFilterShadow }}
        >
          {svgGradient && <defs>{renderSvgGradientDef(svgGradId, svgGradient)}</defs>}
          <path
            d={el.customSvgPath}
            fill={svgGradient ? `url(#${svgGradId})` : (el.bgColor ?? 'transparent')}
            stroke={el.borderColor ?? 'none'}
            strokeWidth={strokeW}
            strokeDasharray={svgDash}
            vectorEffect="non-scaling-stroke"
          />
        </svg>
      )}

      {(() => {
        // Per ECMA-376, flipH/flipV mirrors ONLY shape geometry, NEVER text glyphs!
        const counterFlip =
          el.flipH || el.flipV
            ? [el.flipH ? 'scaleX(-1)' : '', el.flipV ? 'scaleY(-1)' : ''].filter(Boolean).join(' ')
            : undefined;
        const textBody = isEditing ? (
          <SlideRichTextEditor
            el={richDraft ? { ...el, content: richDraft.content, paragraphs: richDraft.paragraphs } : el}
            scale={scale}
            onRichChange={(content, paragraphs) => {
              if (onRichTextChange) {
                onRichTextChange(slideId, el, content, paragraphs);
              } else {
                onTextChange?.(slideId, el, content);
              }
            }}
            onEndEdit={() => onEndEdit?.()}
          />
        ) : useRichParagraphs ? (
          <AutoFitRichText
            paragraphs={displayParagraphs!}
            fallbackColor={el.textColor ?? '#0F172A'}
            fallbackFontSize={el.fontSize ?? 14}
            availableHeight={availableTextHeight}
            enabled={el.autoFit === 'normal'}
            thumbnailMode={thumbnailMode}
            noWrap={el.noWrap}
            textOrientation={el.textOrientation}
            textShadow={el.textShadow}
            presentMode={presentMode}
            onJumpToSlide={onJumpToSlide}
          />
        ) : displayText ? (
          <div
            className="slide-rich-text"
            style={{
              color: el.textColor ?? '#0F172A',
              fontSize: `${el.fontSize ?? 16}px`,
              fontWeight: el.bold ? 700 : 400,
              fontStyle: el.italic ? 'italic' : 'normal',
              textAlign: el.align ?? 'left',
              fontFamily: cssFontFamily(el.fontFamily),
              textShadow: el.textShadow,
              lineHeight: 1.22,
              whiteSpace: el.noWrap ? 'nowrap' : 'pre-wrap',
              writingMode: el.textOrientation === 'horizontal' ? undefined : el.textOrientation,
              textOrientation: el.textOrientation === 'horizontal' ? undefined : 'mixed',
            }}
          >
            {displayText}
          </div>
        ) : null;
        if (!textBody) return null;
        return counterFlip ? (
          <div style={{ transform: counterFlip, width: '100%' }}>{textBody}</div>
        ) : (
          textBody
        );
      })()}

      {renderHandles()}
    </div>
  );
});

function SlideSurfaceImpl({
  page,
  scale,
  interactive = false,
  presentMode = false,
  thumbnailMode,
  canEdit = false,
  selectedElId = null,
  selectedElIds,
  editingElId = null,
  textDrafts,
  richDrafts,
  onSelectElement,
  onStartEdit,
  onEndEdit,
  onTextChange,
  onRichTextChange,
  onElementPointerDown,
  onElementPointerMove,
  onElementPointerUp,
  onResizePointerDown,
  onRotatePointerDown,
  onTableCellChange,
  onTableMutate,
  onJumpToSlide,
}: SlideSurfaceProps) {
  const surfaceUid = useId().replace(/:/g, '');
  const isThumbMode = thumbnailMode ?? (!interactive && !presentMode);
  const slideW = page.slideWidth ?? 960;
  const slideH = page.slideHeight ?? 540;
  const multiCount = selectedElIds ? selectedElIds.size : selectedElId ? 1 : 0;

  const bgStyle = {
    width: `${slideW}px`,
    height: `${slideH}px`,
    transform: `scale(${scale})`,
    transformOrigin: 'top left',
    backgroundColor: page.background || '#FFFFFF',
    backgroundImage: page.backgroundImageUrl
      ? `url(${page.backgroundImageUrl})`
      : page.backgroundGradient,
    backgroundSize: page.backgroundImageUrl ? '100% 100%' : 'cover',
    backgroundPosition: 'center',
    color: '#0F172A',
    colorScheme: 'light',
    fontFamily: FONT_FALLBACK,
    '--slide-scale': String(scale),
  } as React.CSSProperties;

  return (
    <div
      className="slide-surface-viewport"
      style={{
        width: `${Math.round(slideW * scale)}px`,
        height: `${Math.round(slideH * scale)}px`,
      }}
      onClick={
        interactive
          ? (e) => {
              e.stopPropagation();
              onSelectElement?.(null);
              onEndEdit?.();
            }
          : undefined
      }
    >
      <div className="slide-surface-logical" style={bgStyle}>
        {page.elements.map((el) => {
          const isMaster = Boolean(el.fromMaster);
          const isSelected =
            interactive &&
            !isMaster &&
            (selectedElIds ? selectedElIds.has(el.id) : selectedElId === el.id);
          const isMultiSelected = isSelected && multiCount > 1;
          const isEditing = interactive && canEdit && !isMaster && editingElId === el.id;
          const draftKey = `${page.id}:${el.id}`;
          return (
            <SlideElementView
              key={el.id}
              el={el}
              slideId={page.id}
              scale={scale}
              surfaceUid={surfaceUid}
              interactive={interactive}
              presentMode={presentMode}
              thumbnailMode={isThumbMode}
              canEdit={canEdit}
              isSelected={isSelected}
              isMultiSelected={isMultiSelected}
              isEditing={isEditing}
              textDraft={textDrafts && draftKey in textDrafts ? textDrafts[draftKey] : undefined}
              richDraft={richDrafts && draftKey in richDrafts ? richDrafts[draftKey] : undefined}
              onSelectElement={onSelectElement}
              onStartEdit={onStartEdit}
              onEndEdit={onEndEdit}
              onTextChange={onTextChange}
              onRichTextChange={onRichTextChange}
              onElementPointerDown={onElementPointerDown}
              onElementPointerMove={onElementPointerMove}
              onElementPointerUp={onElementPointerUp}
              onResizePointerDown={onResizePointerDown}
              onRotatePointerDown={onRotatePointerDown}
              onTableCellChange={onTableCellChange}
              onTableMutate={onTableMutate}
              onJumpToSlide={onJumpToSlide}
            />
          );
        })}
      </div>
    </div>
  );
}

export const SlideSurface = memo(SlideSurfaceImpl);
