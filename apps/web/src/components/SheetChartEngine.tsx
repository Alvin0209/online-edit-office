import { memo, useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import {
  type SheetChartConfig,
  type SheetChartType,
  type WorkbookSnapshotView,
} from '@online-office/shared-schema';
import {
  BarChart2,
  BarChart3,
  BarChartHorizontal,
  Download,
  Edit3,
  Layers,
  LineChart,
  PieChart,
  ScatterChart,
  Trash2,
  TrendingUp,
} from 'lucide-react';

import {
  CHART_PALETTES,
  resolveChartDataset,
  toNumericCell,
  type LiveCellReader,
  type ResolvedChartDataset,
  type ResolvedChartSeries,
} from './sheetChartData';
export {
  CHART_PALETTES,
  resolveChartDataset,
  type LiveCellReader,
  type ResolvedChartDataset,
  type ResolvedChartSeries,
} from './sheetChartData';

export const CHART_TYPE_META: Record<
  SheetChartType,
  { label: string; shortLabel: string; desc: string }
> = {
  column: { label: '柱状图', shortLabel: '柱状', desc: '多维度指标纵向对比，财务/营收标配' },
  stacked_column: { label: '堆叠柱状图', shortLabel: '堆叠', desc: '展示总量与各分项构成变化' },
  bar: { label: '条形图', shortLabel: '条形', desc: '横向排名对比，适合长中文类别名' },
  line: { label: '折线图', shortLabel: '折线', desc: '时间序列走势与环比同比波动' },
  area: { label: '面积图', shortLabel: '面积', desc: '强调累计趋势与体量变化' },
  pie: { label: '饼图', shortLabel: '饼图', desc: '直观展示各项占比结构' },
  doughnut: { label: '环形图', shortLabel: '环形', desc: '带中心总计 KPI 的现代占比图' },
  combo: { label: '柱折组合图', shortLabel: '组合', desc: '左轴金额柱状 + 右轴比率折线双轴分析' },
  scatter: { label: '散点图', shortLabel: '散点', desc: '分析两项指标相关性与离群分布' },
};

interface ChartThemeTokens {
  bg: string;
  title: string;
  subtitle: string;
  grid: string;
  zeroLine: string;
  axisText: string;
  labelText: string;
  legendText: string;
  strokeBg: string;
  emptyBg: string;
  emptyStroke: string;
  crosshair: string;
  bandFill: string;
}

const CHART_THEMES: Record<'light' | 'dark', ChartThemeTokens> = {
  light: {
    bg: '#FFFFFF',
    title: '#0F172A',
    subtitle: '#64748B',
    grid: '#E2E8F0',
    zeroLine: '#CBD5E1',
    axisText: '#64748B',
    labelText: '#334155',
    legendText: '#334155',
    strokeBg: '#FFFFFF',
    emptyBg: 'rgba(248,250,252,0.92)',
    emptyStroke: '#E2E8F0',
    crosshair: '#94A3B8',
    bandFill: 'rgba(37, 99, 235, 0.06)',
  },
  dark: {
    bg: '#0F172A',
    title: '#F1F5F9',
    subtitle: '#94A3B8',
    grid: '#1E293B',
    zeroLine: '#334155',
    axisText: '#94A3B8',
    labelText: '#CBD5E1',
    legendText: '#CBD5E1',
    strokeBg: '#0F172A',
    emptyBg: 'rgba(30,41,59,0.92)',
    emptyStroke: '#334155',
    crosshair: '#64748B',
    bandFill: 'rgba(96, 165, 250, 0.11)',
  },
};

function readDocumentDarkTheme(): boolean {
  if (typeof document === 'undefined') return false;
  return document.documentElement.getAttribute('data-theme') === 'dark';
}

function useIsDarkTheme(override?: 'light' | 'dark', enabled = true): boolean {
  const [dark, setDark] = useState<boolean>(() =>
    override ? override === 'dark' : enabled ? readDocumentDarkTheme() : false,
  );

  useEffect(() => {
    if (override) {
      setDark(override === 'dark');
      return;
    }
    if (!enabled || typeof document === 'undefined') {
      setDark(false);
      return;
    }
    const sync = () => setDark(readDocumentDarkTheme());
    sync();
    const obs = new MutationObserver(sync);
    obs.observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
    return () => obs.disconnect();
  }, [override, enabled]);

  return dark;
}

export function formatChartValue(val: number, isPercent?: boolean, unitSuffix?: string): string {
  if (!Number.isFinite(val)) return '0';
  if (isPercent) {
    return `${(val * 100).toFixed(Math.abs(val) < 0.1 && val !== 0 ? 2 : 1)}%`;
  }
  const abs = Math.abs(val);
  let text: string;
  if (abs >= 1e8) text = `${(val / 1e8).toFixed(2)}亿`;
  else if (abs >= 1e4) text = `${(val / 1e4).toFixed(abs >= 1e6 ? 1 : 2)}万`;
  else if (Math.abs(val - Math.round(val)) < 1e-6) text = Math.round(val).toLocaleString('zh-CN');
  else text = Number(val.toFixed(2)).toLocaleString('zh-CN');
  return unitSuffix ? `${text}${unitSuffix}` : text;
}

interface ScaleSpec {
  min: number;
  max: number;
  ticks: number[];
}

function niceScale(minVal: number, maxVal: number, steps = 4, includeZero = true): ScaleSpec {
  const lo = includeZero ? Math.min(0, minVal) : minVal;
  const hi = includeZero ? Math.max(0, maxVal) : maxVal;
  if (lo === 0 && hi === 0) {
    return { min: 0, max: 100, ticks: [0, 25, 50, 75, 100] };
  }
  const rawSpan = hi - lo;
  const padLo = !includeZero && rawSpan === 0 ? lo - Math.max(1, Math.abs(lo) * 0.1) : lo;
  const padHi = !includeZero && rawSpan === 0 ? hi + Math.max(1, Math.abs(hi) * 0.1) : hi;
  const span = Math.max(1e-9, padHi - padLo);
  const rawStep = span / steps;
  const mag = Math.pow(10, Math.floor(Math.log10(rawStep)));
  const norm = rawStep / mag;
  const niceNorm = norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10;
  const step = niceNorm * mag;
  const niceMin = Math.floor(padLo / step) * step;
  const topTarget = padHi > 0 && includeZero ? padHi * 1.08 : padHi;
  const niceMax = Math.ceil(topTarget / step) * step;
  const ticks: number[] = [];
  for (let v = niceMin; v <= niceMax + step * 0.001 && ticks.length < 10; v += step) {
    ticks.push(Math.abs(v) < step * 1e-6 ? 0 : Number(v.toPrecision(10)));
  }
  return { min: niceMin, max: niceMax === niceMin ? niceMin + step : niceMax, ticks };
}

function estimateLabelPx(text: string, fontSize = 10): number {
  let px = 0;
  for (let i = 0; i < text.length; i++) {
    px += text.charCodeAt(i) > 0x2e7f ? fontSize : fontSize * 0.58;
  }
  return px;
}

function truncateLabelByPx(text: string, maxPx: number, fontSize = 10): string {
  if (estimateLabelPx(text, fontSize) <= maxPx) return text;
  const ellipsisW = fontSize * 0.85;
  let acc = 0;
  let cut = 0;
  for (let i = 0; i < text.length; i++) {
    const chW = text.charCodeAt(i) > 0x2e7f ? fontSize : fontSize * 0.58;
    if (acc + chW + ellipsisW > maxPx) break;
    acc += chW;
    cut = i + 1;
  }
  return `${text.slice(0, Math.max(1, cut))}…`;
}

function buildSmoothPath(pts: Array<{ x: number; y: number }>): string {
  if (pts.length === 0) return '';
  if (pts.length === 1) return `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
  let d = `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
  for (let i = 0; i < pts.length - 1; i++) {
    const p0 = pts[Math.max(0, i - 1)];
    const p1 = pts[i];
    const p2 = pts[i + 1];
    const p3 = pts[Math.min(pts.length - 1, i + 2)];
    const cp1x = p1.x + (p2.x - p0.x) / 6;
    const cp1y = p1.y + (p2.y - p0.y) / 6;
    const cp2x = p2.x - (p3.x - p1.x) / 6;
    const cp2y = p2.y - (p3.y - p1.y) / 6;
    d += ` C ${cp1x.toFixed(1)} ${cp1y.toFixed(1)}, ${cp2x.toFixed(1)} ${cp2y.toFixed(1)}, ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`;
  }
  return d;
}

interface LegendItemSpec {
  label: string;
  color: string;
  isLine?: boolean;
  suffix?: string;
}

interface LegendRowLayout {
  items: Array<LegendItemSpec & { x: number; width: number }>;
  totalWidth: number;
}

interface LegendLayout {
  pos: 'top' | 'bottom' | 'right';
  rows: LegendRowLayout[];
  rightItems: Array<LegendItemSpec & { y: number }>;
  overflowCount: number;
  height: number;
  rightWidth: number;
}

function computeLegendLayout(
  items: LegendItemSpec[],
  showLegend: boolean,
  legendPos: 'top' | 'bottom' | 'right',
  width: number,
  height: number,
  headerH: number,
): LegendLayout {
  if (!showLegend || items.length === 0) {
    return { pos: legendPos, rows: [], rightItems: [], overflowCount: 0, height: 0, rightWidth: 0 };
  }
  if (legendPos === 'right') {
    const rightWidth = Math.min(132, Math.max(92, width * 0.28));
    const availH = Math.max(40, height - headerH - 22);
    const maxVisible = Math.max(1, Math.floor(availH / 18));
    const hasOverflow = items.length > maxVisible;
    const take = hasOverflow ? Math.max(1, maxVisible - 1) : items.length;
    const rightItems = items.slice(0, take).map((it, idx) => ({
      ...it,
      y: headerH + 18 + idx * 18,
    }));
    return {
      pos: 'right',
      rows: [],
      rightItems,
      overflowCount: hasOverflow ? items.length - take : 0,
      height: 0,
      rightWidth,
    };
  }

  const maxRowW = Math.max(120, width - 28);
  const gap = 12;
  const maxRows = 2;
  const rows: LegendRowLayout[] = [];
  let curItems: Array<LegendItemSpec & { x: number; width: number }> = [];
  let curW = 0;
  let placed = 0;

  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const displayLabel = truncateLabelByPx(it.label, 110, 10);
    const itemW = Math.min(136, 16 + estimateLabelPx(displayLabel + (it.suffix ?? ''), 10));
    const needed = curItems.length === 0 ? itemW : curW + gap + itemW;
    if (needed <= maxRowW) {
      curItems.push({ ...it, label: displayLabel, x: curItems.length === 0 ? 0 : curW + gap, width: itemW });
      curW = needed;
      placed++;
    } else if (rows.length + 1 < maxRows) {
      rows.push({ items: curItems, totalWidth: curW });
      curItems = [{ ...it, label: displayLabel, x: 0, width: itemW }];
      curW = itemW;
      placed++;
    } else {
      break;
    }
  }
  if (curItems.length > 0) {
    rows.push({ items: curItems, totalWidth: curW });
  }
  const overflowCount = Math.max(0, items.length - placed);
  if (overflowCount > 0 && rows.length > 0) {
    const lastRow = rows[rows.length - 1];
    const badgeW = 36;
    while (lastRow.items.length > 1 && lastRow.totalWidth + gap + badgeW > maxRowW) {
      lastRow.items.pop();
      const tail = lastRow.items[lastRow.items.length - 1];
      lastRow.totalWidth = tail ? tail.x + tail.width : 0;
      placed--;
    }
  }
  const finalOverflow = Math.max(0, items.length - placed);
  const legendH = rows.length * 18 + 8;
  return {
    pos: legendPos,
    rows,
    rightItems: [],
    overflowCount: finalOverflow,
    height: legendH,
    rightWidth: 0,
  };
}

interface PieSliceGeom {
  label: string;
  value: number;
  color: string;
  frac: number;
  start: number;
  end: number;
  mid: number;
  isFullCircle: boolean;
  d: string;
}

interface ScatterPointGeom {
  seriesIdx: number;
  catIdx: number;
  xVal: number;
  yVal: number;
  cx: number;
  cy: number;
  color: string;
}

interface ChartLayoutGeometry {
  emptyState: boolean;
  isPie: boolean;
  isHorizontal: boolean;
  isScatter: boolean;
  headerH: number;
  plotTop: number;
  plotBottom: number;
  legend: LegendLayout;
  // Pie geometry
  pieCx: number;
  pieCy: number;
  pieR: number;
  pieInnerR: number;
  pieTotal: number;
  pieSlices: PieSliceGeom[];
  // Cartesian geometry
  leftPad: number;
  rightPad: number;
  bottomAxisH: number;
  innerPlotTop: number;
  innerPlotBottom: number;
  innerPlotW: number;
  innerPlotH: number;
  hasRightAxis: boolean;
  rightAxisColor: string;
  leftScale: ScaleSpec;
  rightScale: ScaleSpec;
  leftIsPercent: boolean;
  rightIsPercent: boolean;
  zeroY: number;
  zeroX: number;
  slotW: number;
  slotH: number;
  tiltXLabels: boolean;
  labelEvery: number;
  colSeries: ResolvedChartSeries[];
  lineSeries: ResolvedChartSeries[];
  // Scatter numeric X geometry
  scatterNumericX: boolean;
  xScale: ScaleSpec | null;
  scatterPoints: ScatterPointGeom[];
  mapLeftY: (v: number) => number;
  mapRightY: (v: number) => number;
  mapHorizX: (v: number) => number;
  mapScatterX: (v: number) => number;
}

function computeChartLayout(
  chart: SheetChartConfig,
  dataset: ResolvedChartDataset,
  width: number,
  height: number,
): ChartLayoutGeometry {
  const { categories, series } = dataset;
  const palette = CHART_PALETTES[chart.palette ?? 'business'] ?? CHART_PALETTES.business;
  const emptyState = categories.length === 0 || series.length === 0;
  const isPie = chart.chartType === 'pie' || chart.chartType === 'doughnut';
  const isHorizontal = chart.chartType === 'bar';
  const isScatter = chart.chartType === 'scatter';
  const headerH = chart.subtitle ? 44 : 28;
  const showLegend = chart.showLegend !== false && !emptyState;
  const legendPos = chart.legendPosition ?? 'bottom';

  // Legend items
  let legendItems: LegendItemSpec[] = [];
  if (isPie && !emptyState) {
    const s0 = series[0];
    const total = categories.reduce((acc, _, idx) => acc + Math.max(0, s0.values[idx] ?? 0), 0);
    legendItems = categories.map((label, idx) => {
      const val = Math.max(0, s0.values[idx] ?? 0);
      const pct = total > 0 && legendPos === 'right' ? ` ${Math.round((val / total) * 100)}%` : '';
      return { label, color: palette[idx % palette.length], suffix: pct };
    });
  } else if (!emptyState) {
    legendItems = series.map((s) => ({
      label: s.name,
      color: s.color,
      isLine: s.seriesType === 'line',
    }));
  }

  const legend = computeLegendLayout(legendItems, showLegend, legendPos, width, height, headerH);
  const plotTop = headerH + (legend.pos === 'top' ? legend.height : 6);
  const plotBottom = height - (legend.pos === 'bottom' ? legend.height + 6 : 12);

  // Pie / Doughnut geometry
  let pieCx = width / 2;
  let pieCy = (plotTop + plotBottom) / 2;
  let pieR = 40;
  let pieInnerR = 0;
  let pieTotal = 0;
  let pieSlices: PieSliceGeom[] = [];

  if (isPie && !emptyState) {
    const s0 = series[0];
    const items = categories.map((label, idx) => ({
      label,
      value: Math.max(0, s0.values[idx] ?? 0),
      color: palette[idx % palette.length],
    }));
    pieTotal = items.reduce((acc, it) => acc + it.value, 0);
    const plotW = Math.max(80, width - legend.rightWidth - 24);
    const plotH = Math.max(80, plotBottom - plotTop);
    pieCx = 12 + plotW / 2;
    pieCy = plotTop + plotH / 2;
    pieR = Math.max(24, Math.min(plotW, plotH) * 0.42);
    pieInnerR = chart.chartType === 'doughnut' ? pieR * 0.56 : 0;

    let accAngle = -Math.PI / 2;
    if (pieTotal > 0) {
      pieSlices = items
        .filter((it) => it.value > 0)
        .map((it) => {
          const frac = it.value / pieTotal;
          const start = accAngle;
          const end = accAngle + Math.max(0.002, frac * Math.PI * 2);
          accAngle = end;
          const mid = (start + end) / 2;
          const largeArc = end - start > Math.PI ? 1 : 0;
          if (frac >= 0.9999) {
            return { ...it, frac, start, end, mid, isFullCircle: true, d: '' };
          }
          const x1 = pieCx + Math.cos(start) * pieR;
          const y1 = pieCy + Math.sin(start) * pieR;
          const x2 = pieCx + Math.cos(end) * pieR;
          const y2 = pieCy + Math.sin(end) * pieR;
          const d =
            pieInnerR > 0
              ? `M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${pieR} ${pieR} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${(pieCx + Math.cos(end) * pieInnerR).toFixed(1)} ${(pieCy + Math.sin(end) * pieInnerR).toFixed(1)} A ${pieInnerR} ${pieInnerR} 0 ${largeArc} 0 ${(pieCx + Math.cos(start) * pieInnerR).toFixed(1)} ${(pieCy + Math.sin(start) * pieInnerR).toFixed(1)} Z`
              : `M ${pieCx.toFixed(1)} ${pieCy.toFixed(1)} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${pieR} ${pieR} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
          return { ...it, frac, start, end, mid, isFullCircle: false, d };
        });
    }
  }

  // Cartesian geometry
  const hasRightAxis = chart.chartType === 'combo' && series.some((s) => s.yAxis === 'right');
  const leftSeries = series.filter((s) => !hasRightAxis || s.yAxis !== 'right');
  const rightSeries = hasRightAxis ? series.filter((s) => s.yAxis === 'right') : [];
  const rightAxisColor = rightSeries[0]?.color ?? '#EA580C';

  let leftMin = 0;
  let leftMax = 0;
  if (chart.chartType === 'stacked_column') {
    for (let i = 0; i < categories.length; i++) {
      let posSum = 0;
      let negSum = 0;
      for (const s of leftSeries) {
        const v = s.values[i] ?? 0;
        if (v >= 0) posSum += v;
        else negSum += v;
      }
      if (posSum > leftMax) leftMax = posSum;
      if (negSum < leftMin) leftMin = negSum;
    }
  } else {
    for (const s of leftSeries) {
      for (const v of s.values) {
        if (v > leftMax) leftMax = v;
        if (v < leftMin) leftMin = v;
      }
    }
  }
  const leftScale = niceScale(leftMin, leftMax, 4, true);
  const leftIsPercent = leftSeries.length > 0 && leftSeries.every((s) => s.isPercent);

  let rightMin = 0;
  let rightMax = 0;
  for (const s of rightSeries) {
    for (const v of s.values) {
      if (v > rightMax) rightMax = v;
      if (v < rightMin) rightMin = v;
    }
  }
  const rightScale = niceScale(rightMin, rightMax, 4, true);
  const rightIsPercent = rightSeries.length > 0 && rightSeries.every((s) => s.isPercent);

  // Dynamic Y-axis left padding based on formatted tick width
  const widestLeftTick = leftScale.ticks.reduce(
    (max, t) => Math.max(max, estimateLabelPx(formatChartValue(t, leftIsPercent), 9.5)),
    30,
  );
  const widestHorizCat = isHorizontal
    ? categories.reduce((max, cat) => Math.max(max, estimateLabelPx(cat, 10)), 40)
    : 0;
  const leftPad = isHorizontal
    ? Math.min(116, Math.max(60, Math.min(width * 0.24, widestHorizCat + 14)))
    : Math.min(72, Math.max(46, Math.ceil(widestLeftTick) + 14));
  const rightPad = (hasRightAxis ? 52 : 16) + legend.rightWidth;
  const innerPlotW = Math.max(80, width - leftPad - rightPad);

  const catCount = Math.max(1, categories.length);
  const slotW = innerPlotW / catCount;

  // Scatter numeric X detection
  const parsedXNums = categories.map((cat, idx) => {
    const pre = dataset.numericCategories?.[idx];
    if (typeof pre === 'number' && Number.isFinite(pre)) return pre;
    return toNumericCell(cat);
  });
  const validXNums = parsedXNums.filter((v): v is number => v !== null);
  const scatterNumericX =
    isScatter && validXNums.length >= 2 && validXNums.length >= Math.ceil(categories.length * 0.7);
  let xScale: ScaleSpec | null = null;
  if (scatterNumericX) {
    const xMin = Math.min(...validXNums);
    const xMax = Math.max(...validXNums);
    const includeZeroX = xMin >= 0 && xMax > 0 && xMin <= xMax * 0.2;
    xScale = niceScale(xMin, xMax, 5, includeZeroX);
  }

  // CJK-aware X-label width & -35° auto-tilt detection
  const maxCatPx = !isHorizontal && !isPie && !scatterNumericX
    ? categories.reduce((max, cat) => Math.max(max, estimateLabelPx(cat, 9.5)), 0)
    : 0;
  const tiltXLabels =
    !isHorizontal &&
    !isPie &&
    !scatterNumericX &&
    categories.length > 2 &&
    maxCatPx > slotW * 0.9;
  const bottomAxisH = isHorizontal || scatterNumericX
    ? 26
    : tiltXLabels
      ? Math.min(58, Math.max(38, Math.round(Math.min(maxCatPx, 88) * 0.6) + 12))
      : 28;

  const innerPlotTop = plotTop + (chart.showDataLabels ? 14 : 8);
  const innerPlotBottom = Math.max(innerPlotTop + 50, plotBottom - bottomAxisH);
  const innerPlotH = Math.max(50, innerPlotBottom - innerPlotTop);
  const slotH = innerPlotH / catCount;

  const minLabelGapPx = tiltXLabels ? 24 : Math.max(32, Math.min(72, maxCatPx + 8));
  const labelEvery = slotW >= minLabelGapPx ? 1 : Math.max(1, Math.ceil(minLabelGapPx / Math.max(1, slotW)));

  const mapLeftY = (v: number) => {
    const span = leftScale.max - leftScale.min || 1;
    return innerPlotBottom - ((v - leftScale.min) / span) * innerPlotH;
  };
  const mapRightY = (v: number) => {
    const span = rightScale.max - rightScale.min || 1;
    return innerPlotBottom - ((v - rightScale.min) / span) * innerPlotH;
  };
  const mapHorizX = (v: number) => {
    const span = leftScale.max - leftScale.min || 1;
    return leftPad + ((v - leftScale.min) / span) * innerPlotW;
  };
  const mapScatterX = (v: number) => {
    if (!xScale) return leftPad + innerPlotW / 2;
    const span = xScale.max - xScale.min || 1;
    return leftPad + ((v - xScale.min) / span) * innerPlotW;
  };

  const zeroY = mapLeftY(0);
  const zeroX = mapHorizX(0);

  const colSeries = series.filter((s) =>
    chart.chartType === 'combo'
      ? s.seriesType === 'column'
      : chart.chartType === 'column' || chart.chartType === 'stacked_column',
  );
  const lineSeries = series.filter((s) =>
    chart.chartType === 'combo'
      ? s.seriesType === 'line'
      : chart.chartType === 'line' || chart.chartType === 'area',
  );

  // Precompute scatter points for both static render & fast hover hit-testing
  const scatterPoints: ScatterPointGeom[] = [];
  if (isScatter && !emptyState) {
    series.forEach((s, sIdx) => {
      s.values.forEach((yVal, cIdx) => {
        const xNum = parsedXNums[cIdx];
        const xVal = scatterNumericX ? (xNum ?? cIdx) : cIdx;
        const cx = scatterNumericX ? mapScatterX(xVal) : leftPad + (cIdx + 0.5) * slotW;
        const cy = mapLeftY(yVal);
        scatterPoints.push({ seriesIdx: sIdx, catIdx: cIdx, xVal, yVal, cx, cy, color: s.color });
      });
    });
  }

  return {
    emptyState,
    isPie,
    isHorizontal,
    isScatter,
    headerH,
    plotTop,
    plotBottom,
    legend,
    pieCx,
    pieCy,
    pieR,
    pieInnerR,
    pieTotal,
    pieSlices,
    leftPad,
    rightPad,
    bottomAxisH,
    innerPlotTop,
    innerPlotBottom,
    innerPlotW,
    innerPlotH,
    hasRightAxis,
    rightAxisColor,
    leftScale,
    rightScale,
    leftIsPercent,
    rightIsPercent,
    zeroY,
    zeroX,
    slotW,
    slotH,
    tiltXLabels,
    labelEvery,
    colSeries,
    lineSeries,
    scatterNumericX,
    xScale,
    scatterPoints,
    mapLeftY,
    mapRightY,
    mapHorizX,
    mapScatterX,
  };
}

const TABULAR_NUMS_STYLE = { fontVariantNumeric: 'tabular-nums' } as const;

/**
 * Pure static memoized SVG renderer — ZERO hover state, NEVER re-renders on mouse movement.
 */
const ChartCanvasSvg = memo(function ChartCanvasSvg({
  chart,
  dataset,
  width,
  height,
  isDark,
  layout,
  svgRef,
}: {
  chart: SheetChartConfig;
  dataset: ResolvedChartDataset;
  width: number;
  height: number;
  isDark: boolean;
  layout: ChartLayoutGeometry;
  svgRef?: React.RefObject<SVGSVGElement | null>;
}) {
  const tokens = isDark ? CHART_THEMES.dark : CHART_THEMES.light;
  const { categories, series, hasNonZeroData } = dataset;
  const {
    emptyState,
    isPie,
    isHorizontal,
    isScatter,
    headerH,
    legend,
    pieCx,
    pieCy,
    pieR,
    pieInnerR,
    pieTotal,
    pieSlices,
    leftPad,
    rightPad,
    innerPlotTop,
    innerPlotBottom,
    innerPlotW,
    innerPlotH,
    hasRightAxis,
    rightAxisColor,
    leftScale,
    rightScale,
    leftIsPercent,
    rightIsPercent,
    zeroY,
    zeroX,
    slotW,
    slotH,
    tiltXLabels,
    labelEvery,
    colSeries,
    lineSeries,
    scatterNumericX,
    xScale,
    scatterPoints,
    mapLeftY,
    mapRightY,
    mapHorizX,
    mapScatterX,
  } = layout;

  const renderLegend = () => {
    if (legend.pos === 'right') {
      if (legend.rightItems.length === 0) return null;
      return (
        <g>
          {legend.rightItems.map((it, idx) => (
            <g key={idx} transform={`translate(${width - legend.rightWidth + 6}, ${it.y})`}>
              {it.isLine ? (
                <line x1={0} y1={-3} x2={11} y2={-3} stroke={it.color} strokeWidth={2.5} strokeLinecap="round" />
              ) : (
                <rect x={0} y={-7.5} width={9} height={9} rx={2} fill={it.color} />
              )}
              <text x={14} y={1} fontSize={10} fill={tokens.legendText} style={TABULAR_NUMS_STYLE}>
                {truncateLabelByPx(it.label, legend.rightWidth - 28, 10)}
                {it.suffix ?? ''}
              </text>
            </g>
          ))}
          {legend.overflowCount > 0 && (
            <text
              x={width - legend.rightWidth + 20}
              y={headerH + 18 + legend.rightItems.length * 18}
              fontSize={9.5}
              fill={tokens.subtitle}
              style={TABULAR_NUMS_STYLE}
            >
              +{legend.overflowCount} 项
            </text>
          )}
        </g>
      );
    }

    if (legend.rows.length === 0) return null;
    const baseY = legend.pos === 'top' ? headerH + 13 : height - legend.height + 11;
    return (
      <g>
        {legend.rows.map((row, rIdx) => {
          const isLast = rIdx === legend.rows.length - 1;
          const badgeW = isLast && legend.overflowCount > 0 ? 44 : 0;
          const startX = Math.max(12, (width - (row.totalWidth + badgeW)) / 2);
          const ly = baseY + rIdx * 18;
          return (
            <g key={rIdx}>
              {row.items.map((it, idx) => (
                <g key={idx} transform={`translate(${startX + it.x}, ${ly})`}>
                  {it.isLine ? (
                    <line x1={0} y1={-3} x2={12} y2={-3} stroke={it.color} strokeWidth={2.5} strokeLinecap="round" />
                  ) : (
                    <rect x={0} y={-7.5} width={9} height={9} rx={2} fill={it.color} />
                  )}
                  <text x={14} y={1} fontSize={10} fill={tokens.legendText}>
                    {it.label}
                  </text>
                </g>
              ))}
              {isLast && legend.overflowCount > 0 && (
                <text
                  x={startX + row.totalWidth + 10}
                  y={ly + 1}
                  fontSize={9.5}
                  fontWeight={600}
                  fill={tokens.subtitle}
                  style={TABULAR_NUMS_STYLE}
                >
                  +{legend.overflowCount}
                </text>
              )}
            </g>
          );
        })}
      </g>
    );
  };

  return (
    <svg
      ref={svgRef}
      xmlns="http://www.w3.org/2000/svg"
      width={width}
      height={height}
      viewBox={`0 0 ${width} ${height}`}
      style={{ display: 'block', fontFamily: '"Microsoft YaHei","PingFang SC",-apple-system,sans-serif' }}
    >
      <defs>
        {!isPie &&
          lineSeries.map((s, idx) => (
            <linearGradient key={idx} id={`area_g_${chart.id}_${idx}`} x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stopColor={s.color} stopOpacity={isDark ? '0.34' : '0.26'} />
              <stop offset="100%" stopColor={s.color} stopOpacity="0.02" />
            </linearGradient>
          ))}
      </defs>

      <rect x={0} y={0} width={width} height={height} fill={tokens.bg} rx={8} />
      <text x={14} y={20} fontSize={13} fontWeight={700} fill={tokens.title}>
        {truncateLabelByPx(chart.title, Math.max(120, width - 28), 13)}
      </text>
      {chart.subtitle && (
        <text x={14} y={36} fontSize={10.5} fill={tokens.subtitle}>
          {truncateLabelByPx(chart.subtitle, Math.max(120, width - 28), 10.5)}
        </text>
      )}

      {emptyState ? (
        <text x={width / 2} y={height / 2} textAnchor="middle" fontSize={12} fill={tokens.subtitle}>
          所选区域暂无可绘制数据，请点击编辑调整数据区域
        </text>
      ) : isPie ? (
        pieTotal <= 0 ? (
          <>
            <circle
              cx={pieCx}
              cy={pieCy}
              r={pieR}
              fill="none"
              stroke={tokens.grid}
              strokeWidth={pieInnerR > 0 ? pieR - pieInnerR : 2}
              strokeDasharray="5 4"
            />
            <text x={pieCx} y={pieCy - 4} textAnchor="middle" fontSize={11.5} fontWeight={600} fill={tokens.subtitle}>
              数据当前为 0
            </text>
            <text x={pieCx} y={pieCy + 14} textAnchor="middle" fontSize={10} fill={tokens.axisText}>
              填入数值后实时联动更新
            </text>
          </>
        ) : (
          <>
            {pieSlices.map((sl, idx) =>
              sl.isFullCircle ? (
                <circle
                  key={idx}
                  cx={pieCx}
                  cy={pieCy}
                  r={pieInnerR > 0 ? (pieR + pieInnerR) / 2 : pieR}
                  fill={pieInnerR > 0 ? 'none' : sl.color}
                  stroke={pieInnerR > 0 ? sl.color : tokens.strokeBg}
                  strokeWidth={pieInnerR > 0 ? pieR - pieInnerR : 1.5}
                />
              ) : (
                <path
                  key={idx}
                  d={sl.d}
                  fill={sl.color}
                  stroke={tokens.strokeBg}
                  strokeWidth={1.6}
                />
              ),
            )}
            {chart.showDataLabels &&
              pieSlices.map((sl, idx) => {
                if (sl.frac < 0.045) return null;
                const labelR = pieInnerR > 0 ? (pieR + pieInnerR) / 2 : pieR * 0.68;
                const lx = pieCx + Math.cos(sl.mid) * labelR;
                const ly = pieCy + Math.sin(sl.mid) * labelR;
                return (
                  <text
                    key={`lbl_${idx}`}
                    x={lx}
                    y={ly}
                    textAnchor="middle"
                    dominantBaseline="middle"
                    fontSize={10}
                    fontWeight={700}
                    fill="#FFFFFF"
                    style={TABULAR_NUMS_STYLE}
                  >
                    {`${Math.round(sl.frac * 100)}%`}
                  </text>
                );
              })}
            {chart.chartType === 'doughnut' && (
              <>
                <text x={pieCx} y={pieCy - 5} textAnchor="middle" fontSize={10} fill={tokens.subtitle}>
                  总计
                </text>
                <text
                  x={pieCx}
                  y={pieCy + 13}
                  textAnchor="middle"
                  fontSize={13.5}
                  fontWeight={700}
                  fill={tokens.title}
                  style={TABULAR_NUMS_STYLE}
                >
                  {formatChartValue(pieTotal, series[0]?.isPercent, chart.unitSuffix)}
                </text>
              </>
            )}
          </>
        )
      ) : isHorizontal ? (
        <>
          {leftScale.ticks.map((tick, idx) => {
            const x = mapHorizX(tick);
            return (
              <g key={idx}>
                <line
                  x1={x}
                  y1={innerPlotTop}
                  x2={x}
                  y2={innerPlotBottom}
                  stroke={tick === 0 ? tokens.zeroLine : tokens.grid}
                  strokeDasharray={tick === 0 ? undefined : '3 3'}
                />
                <text
                  x={x}
                  y={innerPlotBottom + 15}
                  textAnchor="middle"
                  fontSize={9.5}
                  fill={tokens.axisText}
                  style={TABULAR_NUMS_STYLE}
                >
                  {formatChartValue(tick, leftIsPercent)}
                </text>
              </g>
            );
          })}
          {categories.map((cat, cIdx) => {
            const ySlotTop = innerPlotTop + cIdx * slotH;
            const groupH = Math.min(28, slotH * 0.72);
            const barH = Math.max(4, groupH / Math.max(1, series.length) - 1.5);
            const groupStart = ySlotTop + (slotH - groupH) / 2;
            return (
              <g key={cIdx}>
                <text
                  x={leftPad - 8}
                  y={ySlotTop + slotH / 2 + 3.5}
                  textAnchor="end"
                  fontSize={10}
                  fill={tokens.labelText}
                >
                  {truncateLabelByPx(cat, leftPad - 14, 10)}
                </text>
                {series.map((s, sIdx) => {
                  const v = s.values[cIdx] ?? 0;
                  const xVal = mapHorizX(v);
                  const bx = Math.min(zeroX, xVal);
                  const bw = Math.max(1.5, Math.abs(xVal - zeroX));
                  const by = groupStart + sIdx * (barH + 1.5);
                  return (
                    <g key={sIdx}>
                      <rect x={bx} y={by} width={bw} height={barH} rx={2.5} fill={s.color} />
                      {chart.showDataLabels && Math.abs(v) > 0 && (
                        <text
                          x={v >= 0 ? bx + bw + 4 : bx - 4}
                          y={by + barH / 2 + 3.5}
                          textAnchor={v >= 0 ? 'start' : 'end'}
                          fontSize={9.5}
                          fill={tokens.labelText}
                          style={TABULAR_NUMS_STYLE}
                        >
                          {formatChartValue(v, s.isPercent)}
                        </text>
                      )}
                    </g>
                  );
                })}
              </g>
            );
          })}
        </>
      ) : isScatter ? (
        <>
          {leftScale.ticks.map((tick, idx) => {
            const y = mapLeftY(tick);
            return (
              <g key={idx}>
                <line
                  x1={leftPad}
                  y1={y}
                  x2={width - rightPad}
                  y2={y}
                  stroke={tick === 0 ? tokens.zeroLine : tokens.grid}
                  strokeDasharray={tick === 0 ? undefined : '3 3'}
                />
                <text
                  x={leftPad - 6}
                  y={y + 3.5}
                  textAnchor="end"
                  fontSize={9.5}
                  fill={tokens.axisText}
                  style={TABULAR_NUMS_STYLE}
                >
                  {formatChartValue(tick, leftIsPercent)}
                </text>
              </g>
            );
          })}
          {scatterNumericX && xScale ? (
            xScale.ticks.map((tick, idx) => {
              const x = mapScatterX(tick);
              return (
                <g key={`xt_${idx}`}>
                  <line
                    x1={x}
                    y1={innerPlotTop}
                    x2={x}
                    y2={innerPlotBottom}
                    stroke={tick === 0 ? tokens.zeroLine : tokens.grid}
                    strokeDasharray={tick === 0 ? undefined : '3 3'}
                  />
                  <text
                    x={x}
                    y={innerPlotBottom + 15}
                    textAnchor="middle"
                    fontSize={9.5}
                    fill={tokens.axisText}
                    style={TABULAR_NUMS_STYLE}
                  >
                    {formatChartValue(tick, false)}
                  </text>
                </g>
              );
            })
          ) : (
            categories.map((cat, idx) => {
              if (idx % labelEvery !== 0) return null;
              const cx = leftPad + (idx + 0.5) * slotW;
              return (
                <text
                  key={idx}
                  x={cx}
                  y={innerPlotBottom + 15}
                  textAnchor="middle"
                  fontSize={9.5}
                  fill={tokens.axisText}
                >
                  {truncateLabelByPx(cat, Math.max(36, slotW * labelEvery - 6), 9.5)}
                </text>
              );
            })
          )}
          <line x1={leftPad} y1={innerPlotBottom} x2={width - rightPad} y2={innerPlotBottom} stroke={tokens.zeroLine} />
          {scatterPoints.map((pt, idx) => (
            <circle
              key={idx}
              cx={pt.cx}
              cy={pt.cy}
              r={5}
              fill={pt.color}
              fillOpacity={0.85}
              stroke={tokens.strokeBg}
              strokeWidth={1.5}
            />
          ))}
        </>
      ) : (
        <>
          {/* Vertical Gridlines & Left Y Axis */}
          {leftScale.ticks.map((tick, idx) => {
            const y = mapLeftY(tick);
            return (
              <g key={idx}>
                <line
                  x1={leftPad}
                  y1={y}
                  x2={width - rightPad}
                  y2={y}
                  stroke={tick === 0 ? tokens.zeroLine : tokens.grid}
                  strokeDasharray={tick === 0 ? undefined : '3 3'}
                />
                <text
                  x={leftPad - 6}
                  y={y + 3.5}
                  textAnchor="end"
                  fontSize={9.5}
                  fill={tokens.axisText}
                  style={TABULAR_NUMS_STYLE}
                >
                  {formatChartValue(tick, leftIsPercent)}
                </text>
              </g>
            );
          })}

          {/* Dynamic-Color Right Secondary Y Axis for Combo Charts */}
          {hasRightAxis &&
            rightScale.ticks.map((tick, idx) => {
              const y = mapRightY(tick);
              return (
                <text
                  key={`ry_${idx}`}
                  x={width - rightPad + 6}
                  y={y + 3.5}
                  textAnchor="start"
                  fontSize={9.5}
                  fill={rightAxisColor}
                  style={TABULAR_NUMS_STYLE}
                >
                  {formatChartValue(tick, rightIsPercent)}
                </text>
              );
            })}

          {/* X-Axis Category Labels with CJK-aware width & -35° auto-tilt */}
          {categories.map((cat, cIdx) => {
            if (cIdx % labelEvery !== 0) return null;
            const cx = leftPad + (cIdx + 0.5) * slotW;
            if (tiltXLabels) {
              const ly = innerPlotBottom + 12;
              return (
                <text
                  key={cIdx}
                  x={cx}
                  y={ly}
                  textAnchor="end"
                  fontSize={9.5}
                  fill={tokens.labelText}
                  transform={`rotate(-35 ${cx.toFixed(1)} ${ly.toFixed(1)})`}
                >
                  {truncateLabelByPx(cat, 84, 9.5)}
                </text>
              );
            }
            return (
              <text
                key={cIdx}
                x={cx}
                y={innerPlotBottom + 16}
                textAnchor="middle"
                fontSize={9.5}
                fill={tokens.labelText}
              >
                {truncateLabelByPx(cat, Math.max(32, slotW * labelEvery - 6), 9.5)}
              </text>
            );
          })}

          {/* Column / Stacked Column Bars */}
          {colSeries.length > 0 &&
            categories.map((_, cIdx) => {
              const slotLeft = leftPad + cIdx * slotW;
              if (chart.chartType === 'stacked_column') {
                const barW = Math.min(40, Math.max(8, slotW * 0.56));
                const bx = slotLeft + (slotW - barW) / 2;
                let posBase = 0;
                let negBase = 0;
                const segments = colSeries.map((s, sIdx) => {
                  const v = s.values[cIdx] ?? 0;
                  const y0 = mapLeftY(v >= 0 ? posBase : negBase);
                  if (v >= 0) posBase += v;
                  else negBase += v;
                  const y1 = mapLeftY(v >= 0 ? posBase : negBase);
                  return {
                    s,
                    sIdx,
                    v,
                    y: Math.min(y0, y1),
                    bh: Math.max(0, Math.abs(y1 - y0)),
                  };
                });
                const topY = mapLeftY(posBase);
                return (
                  <g key={`stk_${cIdx}`}>
                    {segments.map(({ s, sIdx, v, y, bh }) => (
                      <g key={sIdx}>
                        <rect
                          x={bx}
                          y={y}
                          width={barW}
                          height={bh}
                          rx={sIdx === colSeries.length - 1 ? 3 : 0}
                          fill={s.color}
                        />
                        {chart.showDataLabels && Math.abs(v) > 0 && bh >= 15 && barW >= 22 && (
                          <text
                            x={bx + barW / 2}
                            y={y + bh / 2 + 3}
                            textAnchor="middle"
                            fontSize={8.5}
                            fontWeight={600}
                            fill="#FFFFFF"
                            style={TABULAR_NUMS_STYLE}
                          >
                            {formatChartValue(v, s.isPercent)}
                          </text>
                        )}
                      </g>
                    ))}
                    {chart.showDataLabels && posBase > 0 && barW >= 16 && (
                      <text
                        x={bx + barW / 2}
                        y={Math.max(innerPlotTop + 8, topY - 4)}
                        textAnchor="middle"
                        fontSize={9}
                        fontWeight={700}
                        fill={tokens.labelText}
                        style={TABULAR_NUMS_STYLE}
                      >
                        {formatChartValue(posBase, leftIsPercent)}
                      </text>
                    )}
                  </g>
                );
              }
              const groupW = Math.min(64, slotW * 0.72);
              const gap = colSeries.length > 1 ? 2 : 0;
              const barW = Math.max(5, (groupW - gap * (colSeries.length - 1)) / colSeries.length);
              const groupStart = slotLeft + (slotW - groupW) / 2;
              return (
                <g key={`col_${cIdx}`}>
                  {colSeries.map((s, sIdx) => {
                    const v = s.values[cIdx] ?? 0;
                    const yVal = mapLeftY(v);
                    const by = Math.min(zeroY, yVal);
                    const bh = Math.max(v === 0 ? 0 : 1.5, Math.abs(yVal - zeroY));
                    const bx = groupStart + sIdx * (barW + gap);
                    const canShowLabel = chart.showDataLabels && Math.abs(v) > 0 && barW >= 16;
                    const staggerOffset = colSeries.length > 1 && barW < 34 && sIdx % 2 === 1 ? 10 : 0;
                    return (
                      <g key={sIdx}>
                        <rect x={bx} y={by} width={barW} height={bh} rx={3} fill={s.color} />
                        {canShowLabel && (
                          <text
                            x={bx + barW / 2}
                            y={
                              v >= 0
                                ? Math.max(innerPlotTop + 9, by - 4 - staggerOffset)
                                : by + bh + 11 + staggerOffset
                            }
                            textAnchor="middle"
                            fontSize={barW < 28 ? 8 : 9}
                            fontWeight={600}
                            fill={tokens.labelText}
                            style={TABULAR_NUMS_STYLE}
                          >
                            {formatChartValue(v, s.isPercent)}
                          </text>
                        )}
                      </g>
                    );
                  })}
                </g>
              );
            })}

          {/* Line & Area Series */}
          {lineSeries.map((s, sIdx) => {
            const yMap = s.yAxis === 'right' && hasRightAxis ? mapRightY : mapLeftY;
            const pts = categories.map((_, cIdx) => ({
              x: leftPad + (cIdx + 0.5) * slotW,
              y: yMap(s.values[cIdx] ?? 0),
              v: s.values[cIdx] ?? 0,
            }));
            const linePath = chart.smooth
              ? buildSmoothPath(pts)
              : pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ');
            const areaPath =
              chart.chartType === 'area' && pts.length >= 2
                ? `${linePath} L ${pts[pts.length - 1].x.toFixed(1)} ${zeroY.toFixed(1)} L ${pts[0].x.toFixed(1)} ${zeroY.toFixed(1)} Z`
                : null;
            return (
              <g key={`ln_${sIdx}`}>
                {areaPath && <path d={areaPath} fill={`url(#area_g_${chart.id}_${sIdx})`} />}
                <path
                  d={linePath}
                  fill="none"
                  stroke={s.color}
                  strokeWidth={2.4}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
                {pts.map((p, cIdx) => (
                  <g key={cIdx}>
                    <circle
                      cx={p.x}
                      cy={p.y}
                      r={3.5}
                      fill={tokens.strokeBg}
                      stroke={s.color}
                      strokeWidth={2.1}
                    />
                    {chart.showDataLabels && Math.abs(p.v) > 0 && (
                      <text
                        x={p.x}
                        y={p.y - 8}
                        textAnchor="middle"
                        fontSize={9}
                        fontWeight={600}
                        fill={s.color}
                        style={TABULAR_NUMS_STYLE}
                      >
                        {formatChartValue(p.v, s.isPercent)}
                      </text>
                    )}
                  </g>
                ))}
              </g>
            );
          })}

          {/* Subtle Zero Data Banner */}
          {!hasNonZeroData && (
            <g pointerEvents="none">
              <rect
                x={leftPad + innerPlotW / 2 - 115}
                y={innerPlotTop + innerPlotH / 2 - 16}
                width={230}
                height={30}
                rx={6}
                fill={tokens.emptyBg}
                stroke={tokens.emptyStroke}
              />
              <text
                x={leftPad + innerPlotW / 2}
                y={innerPlotTop + innerPlotH / 2 + 3}
                textAnchor="middle"
                fontSize={10.5}
                fill={tokens.subtitle}
              >
                数据源当前为 0，填数后自动联动更新
              </text>
            </g>
          )}
        </>
      )}

      {!emptyState && renderLegend()}
    </svg>
  );
});

interface ActiveHoverState {
  pointerX: number;
  pointerY: number;
  title: string;
  lines: Array<{ label: string; value: string; color: string }>;
  crosshairX?: number;
  crosshairY?: number;
  bandRect?: { x: number; y: number; w: number; h: number };
  halos?: Array<{ cx: number; cy: number; color: string }>;
}

/**
 * Ultra-lightweight interactive overlay — updates at 60fps on mousemove without EVER re-rendering ChartCanvasSvg.
 */
const ChartHoverOverlay = memo(function ChartHoverOverlay({
  chart,
  dataset,
  width,
  height,
  isDark,
  layout,
}: {
  chart: SheetChartConfig;
  dataset: ResolvedChartDataset;
  width: number;
  height: number;
  isDark: boolean;
  layout: ChartLayoutGeometry;
}) {
  const [hover, setHover] = useState<ActiveHoverState | null>(null);
  const tokens = isDark ? CHART_THEMES.dark : CHART_THEMES.light;

  const handleMouseMove = useCallback(
    (e: React.MouseEvent<HTMLDivElement>) => {
      if (layout.emptyState) return;
      const rect = e.currentTarget.getBoundingClientRect();
      if (!rect.width || !rect.height) return;
      // Normalize pointer coordinates into logical SVG space (handles Univer zoom scaling!)
      const mx = ((e.clientX - rect.left) / rect.width) * width;
      const my = ((e.clientY - rect.top) / rect.height) * height;
      const { categories, series } = dataset;

      if (layout.isPie) {
        if (layout.pieTotal <= 0) {
          setHover(null);
          return;
        }
        const dx = mx - layout.pieCx;
        const dy = my - layout.pieCy;
        const dist = Math.hypot(dx, dy);
        if (dist > layout.pieR + 4 || (layout.pieInnerR > 0 && dist < layout.pieInnerR - 4)) {
          setHover(null);
          return;
        }
        let angle = Math.atan2(dy, dx);
        if (angle < -Math.PI / 2) angle += Math.PI * 2;
        const slice = layout.pieSlices.find((sl) => angle >= sl.start && angle <= sl.end) ?? layout.pieSlices[0];
        if (!slice) {
          setHover(null);
          return;
        }
        const s0 = series[0];
        const midR = layout.pieInnerR > 0 ? (layout.pieR + layout.pieInnerR) / 2 : layout.pieR * 0.65;
        setHover({
          pointerX: mx,
          pointerY: my,
          title: slice.label,
          lines: [
            {
              label: s0.name,
              value: `${formatChartValue(slice.value, s0.isPercent, chart.unitSuffix)} (${(slice.frac * 100).toFixed(1)}%)`,
              color: slice.color,
            },
          ],
          halos: [
            {
              cx: layout.pieCx + Math.cos(slice.mid) * midR,
              cy: layout.pieCy + Math.sin(slice.mid) * midR,
              color: slice.color,
            },
          ],
        });
        return;
      }

      // Check plot area bounds
      const plotRight = width - layout.rightPad;
      if (
        mx < layout.leftPad - 4 ||
        mx > plotRight + 4 ||
        my < layout.innerPlotTop - 4 ||
        my > layout.innerPlotBottom + 4
      ) {
        setHover(null);
        return;
      }

      if (layout.isScatter) {
        let best: ScatterPointGeom | null = null;
        let bestDist = 28;
        for (const pt of layout.scatterPoints) {
          const d = Math.hypot(pt.cx - mx, pt.cy - my);
          if (d < bestDist) {
            bestDist = d;
            best = pt;
          }
        }
        if (!best) {
          setHover(null);
          return;
        }
        const s = series[best.seriesIdx];
        setHover({
          pointerX: mx,
          pointerY: my,
          title: layout.scatterNumericX
            ? `X: ${formatChartValue(best.xVal, false)}`
            : categories[best.catIdx] ?? `点 ${best.catIdx + 1}`,
          lines: [
            {
              label: s.name,
              value: formatChartValue(best.yVal, s.isPercent, s.isPercent ? undefined : chart.unitSuffix),
              color: best.color,
            },
          ],
          crosshairX: best.cx,
          crosshairY: best.cy,
          halos: [{ cx: best.cx, cy: best.cy, color: best.color }],
        });
        return;
      }

      if (layout.isHorizontal) {
        const cIdx = Math.max(0, Math.min(categories.length - 1, Math.floor((my - layout.innerPlotTop) / layout.slotH)));
        const yTop = layout.innerPlotTop + cIdx * layout.slotH;
        setHover({
          pointerX: mx,
          pointerY: my,
          title: categories[cIdx] ?? `项 ${cIdx + 1}`,
          lines: series.map((s) => ({
            label: s.name,
            value: formatChartValue(s.values[cIdx] ?? 0, s.isPercent, s.isPercent ? undefined : chart.unitSuffix),
            color: s.color,
          })),
          bandRect: { x: layout.leftPad, y: yTop, w: layout.innerPlotW, h: layout.slotH },
        });
        return;
      }

      // Vertical cartesian: column / stacked_column / line / area / combo
      const cIdx = Math.max(0, Math.min(categories.length - 1, Math.floor((mx - layout.leftPad) / layout.slotW)));
      const cx = layout.leftPad + (cIdx + 0.5) * layout.slotW;
      const halos: Array<{ cx: number; cy: number; color: string }> = [];
      for (const s of layout.lineSeries) {
        const yMap = s.yAxis === 'right' && layout.hasRightAxis ? layout.mapRightY : layout.mapLeftY;
        halos.push({ cx, cy: yMap(s.values[cIdx] ?? 0), color: s.color });
      }
      setHover({
        pointerX: mx,
        pointerY: my,
        title: categories[cIdx] ?? `项 ${cIdx + 1}`,
        lines: series.map((s) => ({
          label: s.name,
          value: formatChartValue(s.values[cIdx] ?? 0, s.isPercent, s.isPercent ? undefined : chart.unitSuffix),
          color: s.color,
        })),
        crosshairX: cx,
        bandRect:
          layout.colSeries.length > 0
            ? { x: layout.leftPad + cIdx * layout.slotW, y: layout.innerPlotTop, w: layout.slotW, h: layout.innerPlotH }
            : undefined,
        halos,
      });
    },
    [chart.unitSuffix, dataset, height, layout, width],
  );

  const handleMouseLeave = useCallback(() => setHover(null), []);

  const tooltipW = 178;
  const tipLeft = hover
    ? hover.pointerX + 14 + tooltipW > width
      ? Math.max(8, hover.pointerX - tooltipW - 12)
      : Math.max(8, hover.pointerX + 14)
    : 0;
  const tipTop = hover ? Math.max(8, Math.min(height - 76, hover.pointerY - 36)) : 0;

  return (
    <div
      className="sheet-chart-hit-layer"
      onMouseMove={handleMouseMove}
      onMouseLeave={handleMouseLeave}
      style={{
        position: 'absolute',
        inset: 0,
        cursor: layout.emptyState ? 'default' : 'crosshair',
      }}
    >
      {hover && (
        <>
          <svg
            width={width}
            height={height}
            viewBox={`0 0 ${width} ${height}`}
            style={{ position: 'absolute', inset: 0, pointerEvents: 'none', display: 'block' }}
          >
            {hover.bandRect && (
              <rect
                x={hover.bandRect.x}
                y={hover.bandRect.y}
                width={hover.bandRect.w}
                height={hover.bandRect.h}
                fill={tokens.bandFill}
                rx={3}
              />
            )}
            {hover.crosshairX !== undefined && (
              <line
                x1={hover.crosshairX}
                y1={layout.innerPlotTop}
                x2={hover.crosshairX}
                y2={layout.innerPlotBottom}
                stroke={tokens.crosshair}
                strokeWidth={1}
                strokeDasharray="3 3"
              />
            )}
            {hover.crosshairY !== undefined && (
              <line
                x1={layout.leftPad}
                y1={hover.crosshairY}
                x2={width - layout.rightPad}
                y2={hover.crosshairY}
                stroke={tokens.crosshair}
                strokeWidth={1}
                strokeDasharray="3 3"
              />
            )}
            {hover.halos?.map((h, idx) => (
              <g key={idx}>
                <circle cx={h.cx} cy={h.cy} r={8.5} fill={h.color} fillOpacity={0.22} />
                <circle cx={h.cx} cy={h.cy} r={4.4} fill={tokens.strokeBg} stroke={h.color} strokeWidth={2.4} />
              </g>
            ))}
          </svg>

          <div
            className="sheet-chart-tooltip"
            style={{ left: tipLeft, top: tipTop, fontVariantNumeric: 'tabular-nums' }}
          >
            <div className="sheet-chart-tooltip-title">{hover.title}</div>
            {hover.lines.map((ln, idx) => (
              <div key={idx} className="sheet-chart-tooltip-row">
                <span className="dot" style={{ background: ln.color }} />
                <span>{ln.label}:</span>
                <strong style={TABULAR_NUMS_STYLE}>{ln.value}</strong>
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  );
});

export const SheetChartSvg = memo(function SheetChartSvg({
  chart,
  dataset,
  width,
  height,
  interactive = true,
  theme,
  svgRef,
}: {
  chart: SheetChartConfig;
  dataset: ResolvedChartDataset;
  width: number;
  height: number;
  interactive?: boolean;
  theme?: 'light' | 'dark';
  svgRef?: React.RefObject<SVGSVGElement | null>;
}) {
  const isDark = useIsDarkTheme(theme ?? (interactive ? undefined : 'light'), interactive);
  const layout = useMemo(
    () => computeChartLayout(chart, dataset, width, height),
    [chart, dataset, width, height],
  );

  return (
    <div className="sheet-chart-svg-wrap">
      <ChartCanvasSvg
        chart={chart}
        dataset={dataset}
        width={width}
        height={height}
        isDark={isDark}
        layout={layout}
        svgRef={svgRef}
      />
      {interactive && (
        <ChartHoverOverlay
          chart={chart}
          dataset={dataset}
          width={width}
          height={height}
          isDark={isDark}
          layout={layout}
        />
      )}
    </div>
  );
});

/**
 * Renders a SheetChartSVG element into a crisp 2x Retina PNG base64 string
 * for standalone PNG downloads.
 */
export async function svgElementToPngBase64(
  svgEl: SVGSVGElement,
  scale = 2,
): Promise<string | null> {
  try {
    const serializer = new XMLSerializer();
    let svgStr = serializer.serializeToString(svgEl);
    if (!svgStr.includes('xmlns="http://www.w3.org/2000/svg"')) {
      svgStr = svgStr.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
    }
    const w = Number(svgEl.getAttribute('width') || 480);
    const h = Number(svgEl.getAttribute('height') || 300);
    return await svgStringToPngBase64(svgStr, w, h, scale);
  } catch {
    return null;
  }
}

export async function svgStringToPngBase64(
  svgStr: string,
  w: number,
  h: number,
  scale = 2,
): Promise<string | null> {
  try {
    const normalized = svgStr.includes('xmlns="http://www.w3.org/2000/svg"')
      ? svgStr
      : svgStr.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
    const blob = new Blob([normalized], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    try {
      const img = await new Promise<HTMLImageElement>((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = reject;
        el.src = url;
      });
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(w * scale);
      canvas.height = Math.round(h * scale);
      const ctx = canvas.getContext('2d');
      if (!ctx) return null;
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, w, h);
      const dataUrl = canvas.toDataURL('image/png');
      return dataUrl.replace(/^data:image\/png;base64,/, '');
    } finally {
      URL.revokeObjectURL(url);
    }
  } catch {
    return null;
  }
}

/**
 * Renders a crisp light-theme PNG base64 snapshot of any chart (always white publication background).
 */
export async function renderSheetChartToPngBase64(
  wb: WorkbookSnapshotView,
  chart: SheetChartConfig,
  liveReader?: LiveCellReader,
): Promise<string | null> {
  try {
    const { renderToStaticMarkup } = await import('react-dom/server');
    const dataset = resolveChartDataset(wb, chart, liveReader);
    if (!dataset.series.some((s) => s.values.length)) return null;
    const w = Math.max(360, Math.round(chart.w || 480));
    const h = Math.max(240, Math.round(chart.h || 300));
    const markup = renderToStaticMarkup(
      <SheetChartSvg chart={chart} dataset={dataset} width={w} height={h} interactive={false} theme="light" />,
    );
    const svgMatch = markup.match(/<svg[\s\S]*<\/svg>/);
    if (!svgMatch) return null;
    return await svgStringToPngBase64(svgMatch[0], w, h, 2);
  } catch {
    return null;
  }
}

export function ChartTypeIcon({ type, size = 14 }: { type: SheetChartType; size?: number }) {
  switch (type) {
    case 'column':
      return <BarChart3 size={size} />;
    case 'stacked_column':
      return <Layers size={size} />;
    case 'bar':
      return <BarChartHorizontal size={size} />;
    case 'line':
      return <LineChart size={size} />;
    case 'area':
      return <TrendingUp size={size} />;
    case 'pie':
    case 'doughnut':
      return <PieChart size={size} />;
    case 'combo':
      return <BarChart2 size={size} />;
    case 'scatter':
      return <ScatterChart size={size} />;
    default:
      return <BarChart3 size={size} />;
  }
}

const QUICK_SWITCH_TYPES: SheetChartType[] = ['column', 'line', 'pie', 'doughnut', 'combo', 'bar'];

export interface SheetChartHostSnapshot {
  wb: WorkbookSnapshotView;
  liveReader?: LiveCellReader;
  canEdit: boolean;
  version: number;
  onUpdateChart: (updated: SheetChartConfig) => void;
  onEditChart: (chart: SheetChartConfig) => void;
  onDeleteChart: (chartId: string) => void;
}

/**
 * Lightweight reactive external store connecting UniverSheetPane to Univer's native
 * FloatDom chart components so mounted embedded charts refresh live on cell/formula edits
 * without ever unmounting or losing Univer selection handles!
 */
export class SheetChartHostBridge {
  private snapshot: SheetChartHostSnapshot;
  private listeners = new Set<() => void>();

  constructor(initial: SheetChartHostSnapshot) {
    this.snapshot = initial;
  }

  getSnapshot = (): SheetChartHostSnapshot => this.snapshot;

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  };

  publish(next: SheetChartHostSnapshot): void {
    this.snapshot = next;
    for (const fn of this.listeners) {
      fn();
    }
  }
}

export function createUniverEmbeddedChartComponent(bridge: SheetChartHostBridge) {
  return memo(function UniverEmbeddedChartNode(props: { data?: { chartId?: string } }) {
    const chartId = props?.data?.chartId;
    const host = useSyncExternalStore(bridge.subscribe, bridge.getSnapshot);
    const wrapRef = useRef<HTMLDivElement | null>(null);
    const svgRef = useRef<SVGSVGElement | null>(null);
    const [box, setBox] = useState<{ w: number; h: number }>({ w: 480, h: 310 });

    const chart = useMemo(
      () => (host.wb.charts ?? []).find((c) => c.id === chartId),
      [host.wb, chartId],
    );

    useEffect(() => {
      const el = wrapRef.current;
      if (!el) return;
      const updateSize = () => {
        const r = el.getBoundingClientRect();
        // Use clientWidth/clientHeight (pre-transform logical px inside Univer scaled FloatDom!)
        const w = Math.max(240, Math.round(el.clientWidth || r.width || 480));
        const h = Math.max(180, Math.round(el.clientHeight || r.height || 310));
        setBox((prev) => (Math.abs(prev.w - w) <= 1 && Math.abs(prev.h - h) <= 1 ? prev : { w, h }));
      };
      updateSize();
      if (typeof ResizeObserver === 'undefined') return;
      const ro = new ResizeObserver(updateSize);
      ro.observe(el);
      return () => ro.disconnect();
    }, []);

    const dataset = useMemo(
      () =>
        chart
          ? resolveChartDataset(host.wb, chart, host.liveReader)
          : { categories: [], series: [], hasNonZeroData: false },
      // eslint-disable-next-line react-hooks/exhaustive-deps
      [chart, host.wb, host.liveReader, host.version],
    );

    if (!chart) return null;

    const stopDragBubble = (e: React.PointerEvent | React.MouseEvent) => {
      e.stopPropagation();
    };

    const handleDownloadPng = async (e: React.MouseEvent) => {
      e.stopPropagation();
      // Always export with crisp white background even when UI is in dark mode
      const base64 = readDocumentDarkTheme()
        ? await renderSheetChartToPngBase64(host.wb, { ...chart, w: box.w, h: box.h }, host.liveReader)
        : svgRef.current
          ? await svgElementToPngBase64(svgRef.current, 2)
          : await renderSheetChartToPngBase64(host.wb, { ...chart, w: box.w, h: box.h }, host.liveReader);
      if (!base64) return;
      const a = document.createElement('a');
      a.href = `data:image/png;base64,${base64}`;
      a.download = `${chart.title || 'chart'}.png`;
      a.click();
    };

    const svgWidth = Math.max(220, box.w - 2);
    const svgHeight = Math.max(160, box.h - 2);

    return (
      <div
        ref={wrapRef}
        className="sheet-embedded-chart-card"
        data-chart-id={chart.id}
        data-embedded-excel-chart="true"
      >
        <div className="sheet-embedded-chart-bar">
          <div className="sheet-floating-chart-title">
            <ChartTypeIcon type={chart.chartType} size={13} />
            <span>{CHART_TYPE_META[chart.chartType]?.label ?? '图表'}</span>
            {chart.dataRange && <code>{chart.dataRange}</code>}
          </div>
          <div
            className="sheet-floating-chart-actions"
            onPointerDown={stopDragBubble}
            onMouseDown={stopDragBubble}
          >
            {host.canEdit && (
              <div className="sheet-chart-quick-types" title="一键切换图表类型">
                {QUICK_SWITCH_TYPES.map((t) => (
                  <button
                    key={t}
                    type="button"
                    className={chart.chartType === t ? 'active' : ''}
                    onPointerDown={stopDragBubble}
                    onClick={(e) => {
                      e.stopPropagation();
                      host.onUpdateChart({ ...chart, chartType: t });
                    }}
                    title={`切换为${CHART_TYPE_META[t].label}`}
                  >
                    {CHART_TYPE_META[t].shortLabel}
                  </button>
                ))}
              </div>
            )}
            <button
              type="button"
              className="chart-icon-btn"
              onPointerDown={stopDragBubble}
              onClick={(e) => void handleDownloadPng(e)}
              title="导出高清白底 PNG 图片"
            >
              <Download size={12} />
            </button>
            {host.canEdit && (
              <>
                <button
                  type="button"
                  className="chart-icon-btn"
                  onPointerDown={stopDragBubble}
                  onClick={(e) => {
                    e.stopPropagation();
                    host.onEditChart(chart);
                  }}
                  title="编辑图表配置与数据源"
                >
                  <Edit3 size={12} />
                </button>
                <button
                  type="button"
                  className="chart-icon-btn danger"
                  onPointerDown={stopDragBubble}
                  onClick={(e) => {
                    e.stopPropagation();
                    host.onDeleteChart(chart.id);
                  }}
                  title="删除图表（支持 Ctrl+Z 撤销）"
                >
                  <Trash2 size={12} />
                </button>
              </>
            )}
          </div>
        </div>
        <div className="sheet-floating-chart-body">
          <SheetChartSvg
            chart={chart}
            dataset={dataset}
            width={svgWidth}
            height={svgHeight}
            interactive
            svgRef={svgRef}
          />
        </div>
      </div>
    );
  });
}
