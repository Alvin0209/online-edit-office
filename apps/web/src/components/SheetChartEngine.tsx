import { memo, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import {
  type SheetChartConfig,
  type SheetChartPalette,
  type SheetChartType,
  type WorkbookSnapshotView,
  colIndexToLetters,
  parseA1Range,
  resolveSheetFromSnapshot,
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

export const CHART_PALETTES: Record<SheetChartPalette, string[]> = {
  business: ['#2563EB', '#0EA5E9', '#10B981', '#F59E0B', '#8B5CF6', '#EC4899', '#14B8A6', '#64748B'],
  ocean: ['#0369A1', '#0284C7', '#06B6D4', '#0D9488', '#38BDF8', '#22D3EE', '#6366F1', '#1D4ED8'],
  emerald: ['#059669', '#10B981', '#34D399', '#0EA5E9', '#84CC16', '#14B8A6', '#F59E0B', '#047857'],
  warm: ['#EA580C', '#F59E0B', '#E11D48', '#D97706', '#FB7185', '#7C3AED', '#2563EB', '#10B981'],
  vivid: ['#4F46E5', '#EC4899', '#06B6D4', '#F59E0B', '#10B981', '#8B5CF6', '#EF4444', '#14B8A6'],
};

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

export interface ResolvedChartSeries {
  name: string;
  color: string;
  values: number[];
  seriesType: 'column' | 'line';
  yAxis: 'left' | 'right';
  isPercent: boolean;
}

export interface ResolvedChartDataset {
  categories: string[];
  series: ResolvedChartSeries[];
  hasNonZeroData: boolean;
}

export type LiveCellReader = (sheetId: string, row: number, col: number) => unknown;

function toNumericCell(raw: unknown): number | null {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  if (typeof raw === 'string') {
    const cleaned = raw.trim().replace(/[,，¥￥$€£\s]/g, '');
    if (!cleaned || cleaned === '-' || cleaned === '--') return null;
    if (cleaned.endsWith('%')) {
      const n = Number(cleaned.slice(0, -1));
      if (Number.isFinite(n)) return n / 100;
    }
    const n = Number(cleaned);
    if (Number.isFinite(n)) return n;
  }
  return null;
}

function readEffectiveCellValue(
  wb: WorkbookSnapshotView,
  sheetId: string,
  row: number,
  col: number,
  liveReader?: LiveCellReader,
): { raw: unknown; numFmt?: string } {
  const sheet = wb.sheets[sheetId];
  const yCell = sheet?.cellData[row]?.[col];
  const style = typeof yCell?.s === 'string' ? wb.styles?.[yCell.s] : undefined;
  const numFmt = typeof (style?.n as { pattern?: string } | undefined)?.pattern === 'string'
    ? (style!.n as { pattern: string }).pattern
    : undefined;

  if (liveReader) {
    try {
      const liveVal = liveReader(sheetId, row, col);
      if (liveVal !== undefined && liveVal !== null && liveVal !== '') {
        return { raw: liveVal, numFmt };
      }
    } catch {
      // fall through to Y.Doc
    }
  }
  if (yCell?.v !== undefined && yCell?.v !== null) {
    return { raw: yCell.v, numFmt };
  }
  if (yCell?.p && typeof yCell.p === 'object') {
    const stream = (yCell.p as { body?: { dataStream?: string } }).body?.dataStream;
    if (typeof stream === 'string') {
      return { raw: stream.replace(/\r?\n+$/g, '').trim(), numFmt };
    }
  }
  return { raw: null, numFmt };
}

function read1DRange(
  wb: WorkbookSnapshotView,
  defaultSheetId: string,
  rangeStr: string,
  liveReader?: LiveCellReader,
): Array<{ raw: unknown; numFmt?: string }> {
  try {
    const parsed = parseA1Range(rangeStr, 500);
    const sheet = parsed.sheetName
      ? resolveSheetFromSnapshot(wb, parsed.sheetName)
      : wb.sheets[defaultSheetId] ?? resolveSheetFromSnapshot(wb);
    const out: Array<{ raw: unknown; numFmt?: string }> = [];
    const rowSpan = parsed.endRow - parsed.startRow + 1;
    const colSpan = parsed.endCol - parsed.startCol + 1;
    if (rowSpan >= colSpan) {
      for (let r = parsed.startRow; r <= parsed.endRow && out.length < 120; r++) {
        out.push(readEffectiveCellValue(wb, sheet.id, r, parsed.startCol, liveReader));
      }
    } else {
      for (let c = parsed.startCol; c <= parsed.endCol && out.length < 120; c++) {
        out.push(readEffectiveCellValue(wb, sheet.id, parsed.startRow, c, liveReader));
      }
    }
    return out;
  } catch {
    return [];
  }
}

export function resolveChartDataset(
  wb: WorkbookSnapshotView,
  chart: SheetChartConfig,
  liveReader?: LiveCellReader,
): ResolvedChartDataset {
  const colors = CHART_PALETTES[chart.palette ?? 'business'] ?? CHART_PALETTES.business;

  // Mode A: Explicit series specifications (supports combo dual-axis & cross-sheet series!)
  if (chart.series && chart.series.length > 0) {
    let categories: string[] = [];
    if (chart.categoriesRange) {
      const catCells = read1DRange(wb, chart.sheetId, chart.categoriesRange, liveReader);
      categories = catCells.map((c, idx) =>
        c.raw !== null && c.raw !== undefined && String(c.raw).trim() !== ''
          ? String(c.raw).trim()
          : `项 ${idx + 1}`,
      );
    }

    const series: ResolvedChartSeries[] = chart.series.map((spec, idx) => {
      const cells = read1DRange(wb, chart.sheetId, spec.valuesRange, liveReader);
      let values = cells.map((c) => toNumericCell(c.raw) ?? 0);
      let seriesName = spec.name;
      // If first cell in range is a text header and the rest are numbers, peel it off as series name
      if (
        cells.length >= 2 &&
        toNumericCell(cells[0].raw) === null &&
        typeof cells[0].raw === 'string' &&
        cells[0].raw.trim() !== ''
      ) {
        if (!seriesName) seriesName = cells[0].raw.trim();
        values = cells.slice(1).map((c) => toNumericCell(c.raw) ?? 0);
      }
      const numericCells = cells.filter((c) => toNumericCell(c.raw) !== null);
      const pctCells = numericCells.filter((c) => Boolean(c.numFmt?.includes('%')));
      const maxAbs = values.reduce((m, v) => Math.max(m, Math.abs(v)), 0);
      const isPercent =
        maxAbs <= 10 &&
        ((numericCells.length > 0 && pctCells.length / numericCells.length >= 0.6) ||
          Boolean(seriesName && /(率|占比|比例|%|增长|同比|环比)/.test(seriesName) && maxAbs <= 5));
      const isLastCombo = chart.chartType === 'combo' && idx === chart.series!.length - 1 && chart.series!.length >= 2;
      return {
        name: seriesName || `系列 ${idx + 1}`,
        color: spec.color || colors[idx % colors.length],
        values,
        seriesType: spec.seriesType ?? (isLastCombo || (chart.chartType === 'combo' && isPercent) ? 'line' : chart.chartType === 'line' || chart.chartType === 'area' ? 'line' : 'column'),
        yAxis: spec.yAxis ?? (isLastCombo || (chart.chartType === 'combo' && isPercent) ? 'right' : 'left'),
        isPercent,
      };
    });

    const maxLen = Math.max(categories.length, ...series.map((s) => s.values.length), 0);
    if (categories.length === 0) {
      categories = Array.from({ length: maxLen }, (_, i) => `项 ${i + 1}`);
    } else if (categories.length > maxLen && maxLen > 0) {
      // If categoriesRange included header cell while series peeled header, align from bottom
      if (categories.length === maxLen + 1) categories = categories.slice(1);
      else categories = categories.slice(0, maxLen);
    }
    const hasNonZeroData = series.some((s) => s.values.some((v) => Math.abs(v) > 1e-12));
    return { categories, series, hasNonZeroData };
  }

  // Mode B: Single rectangular A1 dataRange (WPS / Excel default!)
  if (!chart.dataRange) {
    return { categories: [], series: [], hasNonZeroData: false };
  }
  try {
    const parsed = parseA1Range(chart.dataRange, 300);
    const sheet = parsed.sheetName
      ? resolveSheetFromSnapshot(wb, parsed.sheetName)
      : wb.sheets[chart.sheetId] ?? resolveSheetFromSnapshot(wb);
    const rowCount = Math.min(80, parsed.endRow - parsed.startRow + 1);
    const colCount = Math.min(20, parsed.endCol - parsed.startCol + 1);
    if (rowCount <= 0 || colCount <= 0) {
      return { categories: [], series: [], hasNonZeroData: false };
    }

    const matrix: Array<Array<{ raw: unknown; numFmt?: string }>> = [];
    for (let r = 0; r < rowCount; r++) {
      const rowCells: Array<{ raw: unknown; numFmt?: string }> = [];
      for (let c = 0; c < colCount; c++) {
        rowCells.push(readEffectiveCellValue(wb, sheet.id, parsed.startRow + r, parsed.startCol + c, liveReader));
      }
      matrix.push(rowCells);
    }

    // Single column: treat as 1 series with row indices as categories
    if (colCount === 1) {
      const firstIsHeader = rowCount >= 2 && toNumericCell(matrix[0][0].raw) === null && Boolean(matrix[0][0].raw);
      const startR = firstIsHeader ? 1 : 0;
      const name = firstIsHeader ? String(matrix[0][0].raw) : colIndexToLetters(parsed.startCol);
      const values = matrix.slice(startR).map((row) => toNumericCell(row[0].raw) ?? 0);
      const categories = values.map((_, i) => `第 ${i + 1} 项`);
      const isPercent = matrix.slice(startR).some((row) => Boolean(row[0].numFmt?.includes('%')));
      return {
        categories,
        series: [{ name, color: colors[0], values, seriesType: 'column', yAxis: 'left', isPercent }],
        hasNonZeroData: values.some((v) => Math.abs(v) > 1e-12),
      };
    }

    // Detect if row 0 is a header row (non-numeric strings in cols 1..colCount-1)
    let row0NumericCount = 0;
    let row0TextCount = 0;
    for (let c = 1; c < colCount; c++) {
      const raw = matrix[0][c].raw;
      if (toNumericCell(raw) !== null) row0NumericCount++;
      else if (typeof raw === 'string' && raw.trim() !== '') row0TextCount++;
    }
    const hasHeaderRow = rowCount >= 2 && row0TextCount > 0 && row0NumericCount === 0;
    const dataStart = hasHeaderRow ? 1 : 0;

    const seriesHeaders: string[] = [];
    for (let c = 1; c < colCount; c++) {
      if (hasHeaderRow && matrix[0][c].raw) {
        seriesHeaders.push(String(matrix[0][c].raw).trim());
      } else if (parsed.startRow > 0) {
        const above = readEffectiveCellValue(wb, sheet.id, parsed.startRow - 1, parsed.startCol + c, liveReader);
        seriesHeaders.push(above.raw ? String(above.raw).trim() : `系列 ${c}`);
      } else {
        seriesHeaders.push(`系列 ${c}`);
      }
    }

    const categories: string[] = [];
    const seriesValues: number[][] = Array.from({ length: colCount - 1 }, () => []);
    const seriesPctCount: number[] = Array.from({ length: colCount - 1 }, () => 0);
    const seriesNumCount: number[] = Array.from({ length: colCount - 1 }, () => 0);

    for (let r = dataStart; r < rowCount; r++) {
      const catRaw = matrix[r][0].raw;
      const catLabel = catRaw !== null && catRaw !== undefined ? String(catRaw).trim() : '';
      // Check if row has at least one label or numeric value (skip completely blank spacer rows)
      let rowHasNumeric = false;
      let rowHasAnyVal = false;
      const nums: number[] = [];
      for (let c = 1; c < colCount; c++) {
        const cell = matrix[r][c];
        if (cell.raw !== null && cell.raw !== undefined && String(cell.raw).trim() !== '') {
          rowHasAnyVal = true;
        }
        const n = toNumericCell(cell.raw);
        if (n !== null) {
          rowHasNumeric = true;
          seriesNumCount[c - 1]++;
          if (cell.numFmt?.includes('%')) seriesPctCount[c - 1]++;
        }
        nums.push(n ?? 0);
      }
      if (!catLabel && !rowHasAnyVal) continue;
      // Skip section divider banners (text in col 0, nothing in value columns)
      if (catLabel && !rowHasAnyVal && !rowHasNumeric) continue;
      categories.push(catLabel || `行 ${parsed.startRow + r + 1}`);
      for (let i = 0; i < nums.length; i++) {
        seriesValues[i].push(nums[i]);
      }
    }

    const series: ResolvedChartSeries[] = seriesHeaders.map((name, idx) => {
      const vals = seriesValues[idx];
      const maxAbs = vals.reduce((m, v) => Math.max(m, Math.abs(v)), 0);
      const pctRatio = seriesNumCount[idx] > 0 ? seriesPctCount[idx] / seriesNumCount[idx] : 0;
      // Never format large currency/amount series (e.g. 5,800,000) as percentages even if 1 summary row had a % format!
      const isPercent =
        maxAbs <= 10 &&
        (pctRatio >= 0.6 || (/(率|占比|比例|%|增长|同比|环比)/.test(name) && maxAbs <= 5));
      const isComboSecondary =
        chart.chartType === 'combo' &&
        seriesHeaders.length >= 2 &&
        (isPercent || idx === seriesHeaders.length - 1);
      return {
        name,
        color: colors[idx % colors.length],
        values: vals,
        seriesType: isComboSecondary
          ? 'line'
          : chart.chartType === 'line' || chart.chartType === 'area'
            ? 'line'
            : 'column',
        yAxis: isComboSecondary ? 'right' : 'left',
        isPercent,
      };
    });

    const hasNonZeroData = series.some((s) => s.values.some((v) => Math.abs(v) > 1e-12));
    return { categories, series, hasNonZeroData };
  } catch {
    return { categories: [], series: [], hasNonZeroData: false };
  }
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

function niceScale(minVal: number, maxVal: number, steps = 4): { min: number; max: number; ticks: number[] } {
  const lo = Math.min(0, minVal);
  const hi = Math.max(0, maxVal);
  if (lo === 0 && hi === 0) {
    return { min: 0, max: 100, ticks: [0, 25, 50, 75, 100] };
  }
  const span = Math.max(1e-9, hi - lo);
  const rawStep = span / steps;
  const mag = Math.pow(10, Math.floor(Math.log10(rawStep)));
  const norm = rawStep / mag;
  const niceNorm = norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10;
  const step = niceNorm * mag;
  const niceMin = Math.floor(lo / step) * step;
  const niceMax = Math.ceil((hi * (hi > 0 ? 1.08 : 1)) / step) * step;
  const ticks: number[] = [];
  for (let v = niceMin; v <= niceMax + step * 0.001 && ticks.length < 10; v += step) {
    ticks.push(Math.abs(v) < step * 1e-6 ? 0 : Number(v.toPrecision(10)));
  }
  return { min: niceMin, max: niceMax, ticks };
}

function truncateLabel(text: string, maxChars: number): string {
  if (text.length <= maxChars) return text;
  return `${text.slice(0, Math.max(1, maxChars - 1))}…`;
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

interface HoverTip {
  x: number;
  y: number;
  title: string;
  lines: Array<{ label: string; value: string; color: string }>;
}

export const SheetChartSvg = memo(function SheetChartSvg({
  chart,
  dataset,
  width,
  height,
  interactive = true,
  svgRef,
}: {
  chart: SheetChartConfig;
  dataset: ResolvedChartDataset;
  width: number;
  height: number;
  interactive?: boolean;
  svgRef?: React.RefObject<SVGSVGElement | null>;
}) {
  const [hover, setHover] = useState<HoverTip | null>(null);
  const { categories, series, hasNonZeroData } = dataset;
  const palette = CHART_PALETTES[chart.palette ?? 'business'] ?? CHART_PALETTES.business;
  const showLegend = chart.showLegend !== false && (series.length > 0 || categories.length > 0);
  const legendPos = chart.legendPosition ?? 'bottom';
  const legendH = showLegend && legendPos !== 'right' ? 28 : 0;
  const legendRightW = showLegend && legendPos === 'right' ? Math.min(126, width * 0.3) : 0;
  const headerH = chart.subtitle ? 44 : 28;
  const plotTop = headerH + (showLegend && legendPos === 'top' ? legendH : 8);
  const plotBottom = height - (showLegend && legendPos === 'bottom' ? legendH + 8 : 14);

  const emptyState = categories.length === 0 || series.length === 0;

  // ==================== PIE / DOUGHNUT ====================
  if (!emptyState && (chart.chartType === 'pie' || chart.chartType === 'doughnut')) {
    const s0 = series[0];
    const items = categories.map((label, idx) => ({
      label,
      value: Math.max(0, s0.values[idx] ?? 0),
      color: palette[idx % palette.length],
    }));
    const total = items.reduce((acc, it) => acc + it.value, 0);
    const plotW = Math.max(80, width - legendRightW - 24);
    const plotH = Math.max(80, plotBottom - plotTop);
    const cx = 12 + plotW / 2;
    const cy = plotTop + plotH / 2;
    const r = Math.max(24, Math.min(plotW, plotH) * 0.42);
    const innerR = chart.chartType === 'doughnut' ? r * 0.56 : 0;

    let accAngle = -Math.PI / 2;
    const slices =
      total > 0
        ? items
            .filter((it) => it.value > 0)
            .map((it) => {
              const frac = it.value / total;
              const start = accAngle;
              const end = accAngle + Math.max(0.002, frac * Math.PI * 2);
              accAngle = end;
              const mid = (start + end) / 2;
              const largeArc = end - start > Math.PI ? 1 : 0;
              // Full-circle single slice guard
              if (frac >= 0.9999) {
                return { ...it, frac, mid, isFullCircle: true, d: '' };
              }
              const x1 = cx + Math.cos(start) * r;
              const y1 = cy + Math.sin(start) * r;
              const x2 = cx + Math.cos(end) * r;
              const y2 = cy + Math.sin(end) * r;
              const d =
                innerR > 0
                  ? `M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${(cx + Math.cos(end) * innerR).toFixed(1)} ${(cy + Math.sin(end) * innerR).toFixed(1)} A ${innerR} ${innerR} 0 ${largeArc} 0 ${(cx + Math.cos(start) * innerR).toFixed(1)} ${(cy + Math.sin(start) * innerR).toFixed(1)} Z`
                  : `M ${cx.toFixed(1)} ${cy.toFixed(1)} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
              return { ...it, frac, mid, isFullCircle: false, d };
            })
        : [];

    return (
      <div className="sheet-chart-svg-wrap" onMouseLeave={() => setHover(null)}>
        <svg
          ref={svgRef}
          xmlns="http://www.w3.org/2000/svg"
          width={width}
          height={height}
          viewBox={`0 0 ${width} ${height}`}
          style={{ display: 'block', fontFamily: '"Microsoft YaHei","PingFang SC",sans-serif' }}
        >
          <rect x={0} y={0} width={width} height={height} fill="#FFFFFF" rx={8} />
          <text x={14} y={20} fontSize={13} fontWeight={700} fill="#0F172A">
            {truncateLabel(chart.title, 34)}
          </text>
          {chart.subtitle && (
            <text x={14} y={36} fontSize={10.5} fill="#64748B">
              {truncateLabel(chart.subtitle, 46)}
            </text>
          )}
          {total <= 0 ? (
            <>
              <circle cx={cx} cy={cy} r={r} fill="none" stroke="#E2E8F0" strokeWidth={innerR > 0 ? r - innerR : 2} strokeDasharray="5 4" />
              <text x={cx} y={cy - 4} textAnchor="middle" fontSize={11.5} fontWeight={600} fill="#64748B">
                数据当前为 0
              </text>
              <text x={cx} y={cy + 14} textAnchor="middle" fontSize={10} fill="#94A3B8">
                填入数值后实时联动更新
              </text>
            </>
          ) : (
            <>
              {slices.map((sl, idx) =>
                sl.isFullCircle ? (
                  <circle
                    key={idx}
                    cx={cx}
                    cy={cy}
                    r={innerR > 0 ? (r + innerR) / 2 : r}
                    fill={innerR > 0 ? 'none' : sl.color}
                    stroke={innerR > 0 ? sl.color : '#FFFFFF'}
                    strokeWidth={innerR > 0 ? r - innerR : 1.5}
                    style={{ cursor: interactive ? 'pointer' : 'default' }}
                    onMouseMove={(e) => {
                      if (!interactive) return;
                      const rect = e.currentTarget.ownerSVGElement?.getBoundingClientRect();
                      if (!rect) return;
                      setHover({
                        x: e.clientX - rect.left,
                        y: e.clientY - rect.top,
                        title: sl.label,
                        lines: [
                          {
                            label: s0.name,
                            value: `${formatChartValue(sl.value, s0.isPercent, chart.unitSuffix)} (100%)`,
                            color: sl.color,
                          },
                        ],
                      });
                    }}
                  />
                ) : (
                  <path
                    key={idx}
                    d={sl.d}
                    fill={sl.color}
                    stroke="#FFFFFF"
                    strokeWidth={1.6}
                    style={{ cursor: interactive ? 'pointer' : 'default', transition: 'opacity 140ms' }}
                    onMouseMove={(e) => {
                      if (!interactive) return;
                      const rect = e.currentTarget.ownerSVGElement?.getBoundingClientRect();
                      if (!rect) return;
                      setHover({
                        x: e.clientX - rect.left,
                        y: e.clientY - rect.top,
                        title: sl.label,
                        lines: [
                          {
                            label: s0.name,
                            value: `${formatChartValue(sl.value, s0.isPercent, chart.unitSuffix)} (${(sl.frac * 100).toFixed(1)}%)`,
                            color: sl.color,
                          },
                        ],
                      });
                    }}
                  />
                ),
              )}
              {chart.showDataLabels &&
                slices.map((sl, idx) => {
                  if (sl.frac < 0.045) return null;
                  const labelR = innerR > 0 ? (r + innerR) / 2 : r * 0.68;
                  const lx = cx + Math.cos(sl.mid) * labelR;
                  const ly = cy + Math.sin(sl.mid) * labelR;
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
                      pointerEvents="none"
                    >
                      {`${Math.round(sl.frac * 100)}%`}
                    </text>
                  );
                })}
              {chart.chartType === 'doughnut' && (
                <>
                  <text x={cx} y={cy - 5} textAnchor="middle" fontSize={10} fill="#64748B">
                    总计
                  </text>
                  <text x={cx} y={cy + 13} textAnchor="middle" fontSize={13.5} fontWeight={700} fill="#0F172A">
                    {formatChartValue(total, s0.isPercent, chart.unitSuffix)}
                  </text>
                </>
              )}
            </>
          )}
          {showLegend && (
            <g>
              {legendPos === 'right'
                ? items.slice(0, 8).map((it, idx) => {
                    const ly = plotTop + 14 + idx * 19;
                    const pct = total > 0 ? ` ${Math.round((it.value / total) * 100)}%` : '';
                    return (
                      <g key={idx} transform={`translate(${width - legendRightW + 4}, ${ly})`}>
                        <rect x={0} y={-7} width={9} height={9} rx={2} fill={it.color} />
                        <text x={14} y={1} fontSize={10} fill="#334155">
                          {truncateLabel(it.label, 9)}
                          {pct}
                        </text>
                      </g>
                    );
                  })
                : items.slice(0, 6).map((it, idx) => {
                    const count = Math.min(6, items.length);
                    const cellW = Math.max(56, (width - 24) / count);
                    const lx = 12 + idx * cellW;
                    const ly = legendPos === 'top' ? headerH + 14 : height - 12;
                    return (
                      <g key={idx} transform={`translate(${lx}, ${ly})`}>
                        <rect x={0} y={-7} width={9} height={9} rx={2} fill={it.color} />
                        <text x={13} y={1} fontSize={10} fill="#334155">
                          {truncateLabel(it.label, Math.max(4, Math.floor((cellW - 18) / 10)))}
                        </text>
                      </g>
                    );
                  })}
            </g>
          )}
        </svg>
        {hover && interactive && (
          <div
            className="sheet-chart-tooltip"
            style={{
              left: Math.min(width - 175, Math.max(8, hover.x + 12)),
              top: Math.max(8, hover.y - 44),
            }}
          >
            <div className="sheet-chart-tooltip-title">{hover.title}</div>
            {hover.lines.map((ln, idx) => (
              <div key={idx} className="sheet-chart-tooltip-row">
                <span className="dot" style={{ background: ln.color }} />
                <span>{ln.label}:</span>
                <strong>{ln.value}</strong>
              </div>
            ))}
          </div>
        )}
      </div>
    );
  }

  // ==================== CARTESIAN CHARTS (Column / Stacked / Bar / Line / Area / Combo / Scatter) ====================
  const isHorizontal = chart.chartType === 'bar';
  const hasRightAxis =
    chart.chartType === 'combo' && series.some((s) => s.yAxis === 'right');
  const leftPad = isHorizontal ? Math.min(110, Math.max(62, width * 0.22)) : 56;
  const rightPad = (hasRightAxis ? 52 : 16) + legendRightW;
  const bottomAxisH = 34;
  const innerPlotTop = plotTop + 8;
  const innerPlotBottom = Math.max(innerPlotTop + 50, plotBottom - bottomAxisH);
  const innerPlotW = Math.max(80, width - leftPad - rightPad);
  const innerPlotH = Math.max(50, innerPlotBottom - innerPlotTop);

  // Compute axis scales
  const leftSeries = series.filter((s) => !hasRightAxis || s.yAxis !== 'right');
  const rightSeries = hasRightAxis ? series.filter((s) => s.yAxis === 'right') : [];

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
  const leftScale = niceScale(leftMin, leftMax, 4);
  const leftIsPercent = leftSeries.length > 0 && leftSeries.every((s) => s.isPercent);

  let rightMin = 0;
  let rightMax = 0;
  for (const s of rightSeries) {
    for (const v of s.values) {
      if (v > rightMax) rightMax = v;
      if (v < rightMin) rightMin = v;
    }
  }
  const rightScale = niceScale(rightMin, rightMax, 4);
  const rightIsPercent = rightSeries.length > 0 && rightSeries.every((s) => s.isPercent);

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
  const zeroY = mapLeftY(0);
  const zeroX = mapHorizX(0);

  const catCount = Math.max(1, categories.length);
  const slotW = innerPlotW / catCount;
  const slotH = innerPlotH / catCount;
  const labelEvery = catCount > 12 ? Math.ceil(catCount / 8) : catCount > 7 ? 2 : 1;

  const colSeries = series.filter((s) =>
    chart.chartType === 'combo' ? s.seriesType === 'column' : chart.chartType === 'column' || chart.chartType === 'stacked_column',
  );
  const lineSeries = series.filter((s) =>
    chart.chartType === 'combo' ? s.seriesType === 'line' : chart.chartType === 'line' || chart.chartType === 'area',
  );

  const triggerCatHover = (e: React.MouseEvent<SVGElement>, catIdx: number) => {
    if (!interactive) return;
    const rect = e.currentTarget.ownerSVGElement?.getBoundingClientRect();
    if (!rect) return;
    setHover({
      x: e.clientX - rect.left,
      y: e.clientY - rect.top,
      title: categories[catIdx] ?? `项 ${catIdx + 1}`,
      lines: series.map((s) => ({
        label: s.name,
        value: formatChartValue(s.values[catIdx] ?? 0, s.isPercent, s.isPercent ? undefined : chart.unitSuffix),
        color: s.color,
      })),
    });
  };

  return (
    <div className="sheet-chart-svg-wrap" onMouseLeave={() => setHover(null)}>
      <svg
        ref={svgRef}
        xmlns="http://www.w3.org/2000/svg"
        width={width}
        height={height}
        viewBox={`0 0 ${width} ${height}`}
        style={{ display: 'block', fontFamily: '"Microsoft YaHei","PingFang SC",sans-serif' }}
      >
        <defs>
          {lineSeries.map((s, idx) => (
            <linearGradient key={idx} id={`area_g_${chart.id}_${idx}`} x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stopColor={s.color} stopOpacity="0.28" />
              <stop offset="100%" stopColor={s.color} stopOpacity="0.02" />
            </linearGradient>
          ))}
        </defs>
        <rect x={0} y={0} width={width} height={height} fill="#FFFFFF" rx={8} />
        <text x={14} y={20} fontSize={13} fontWeight={700} fill="#0F172A">
          {truncateLabel(chart.title, 34)}
        </text>
        {chart.subtitle && (
          <text x={14} y={36} fontSize={10.5} fill="#64748B">
            {truncateLabel(chart.subtitle, 46)}
          </text>
        )}

        {emptyState ? (
          <text x={width / 2} y={height / 2} textAnchor="middle" fontSize={12} fill="#94A3B8">
            所选区域暂无可绘制数据，请点击编辑调整数据区域
          </text>
        ) : isHorizontal ? (
          <>
            {/* Horizontal Bar Gridlines */}
            {leftScale.ticks.map((tick, idx) => {
              const x = mapHorizX(tick);
              return (
                <g key={idx}>
                  <line x1={x} y1={innerPlotTop} x2={x} y2={innerPlotBottom} stroke="#E2E8F0" strokeDasharray={tick === 0 ? undefined : '3 3'} />
                  <text x={x} y={innerPlotBottom + 15} textAnchor="middle" fontSize={9.5} fill="#64748B">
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
                <g key={cIdx} onMouseMove={(e) => triggerCatHover(e, cIdx)} style={{ cursor: interactive ? 'pointer' : 'default' }}>
                  <text x={leftPad - 8} y={ySlotTop + slotH / 2 + 3.5} textAnchor="end" fontSize={10} fill="#334155">
                    {truncateLabel(cat, 9)}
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
                          <text x={v >= 0 ? bx + bw + 4 : bx - 4} y={by + barH / 2 + 3.5} textAnchor={v >= 0 ? 'start' : 'end'} fontSize={9.5} fill="#334155">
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
        ) : chart.chartType === 'scatter' ? (
          <>
            {/* Scatter Plot (series[0] = Y or pairs if 2+ series) */}
            {leftScale.ticks.map((tick, idx) => {
              const y = mapLeftY(tick);
              return (
                <g key={idx}>
                  <line x1={leftPad} y1={y} x2={width - rightPad} y2={y} stroke="#E2E8F0" strokeDasharray={tick === 0 ? undefined : '3 3'} />
                  <text x={leftPad - 6} y={y + 3.5} textAnchor="end" fontSize={9.5} fill="#64748B">
                    {formatChartValue(tick, leftIsPercent)}
                  </text>
                </g>
              );
            })}
            <line x1={leftPad} y1={innerPlotBottom} x2={width - rightPad} y2={innerPlotBottom} stroke="#CBD5E1" />
            {categories.map((cat, idx) => {
              if (idx % labelEvery !== 0) return null;
              const cx = leftPad + (idx + 0.5) * slotW;
              return (
                <text key={idx} x={cx} y={innerPlotBottom + 15} textAnchor="middle" fontSize={9.5} fill="#64748B">
                  {truncateLabel(cat, 7)}
                </text>
              );
            })}
            {series.map((s, sIdx) =>
              s.values.map((v, cIdx) => {
                const cx = leftPad + (cIdx + 0.5) * slotW;
                const cy = mapLeftY(v);
                return (
                  <circle
                    key={`${sIdx}_${cIdx}`}
                    cx={cx}
                    cy={cy}
                    r={5}
                    fill={s.color}
                    fillOpacity={0.82}
                    stroke="#FFFFFF"
                    strokeWidth={1.5}
                    style={{ cursor: interactive ? 'pointer' : 'default' }}
                    onMouseMove={(e) => triggerCatHover(e, cIdx)}
                  />
                );
              }),
            )}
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
                    stroke={tick === 0 ? '#CBD5E1' : '#E2E8F0'}
                    strokeDasharray={tick === 0 ? undefined : '3 3'}
                  />
                  <text x={leftPad - 6} y={y + 3.5} textAnchor="end" fontSize={9.5} fill="#64748B">
                    {formatChartValue(tick, leftIsPercent)}
                  </text>
                </g>
              );
            })}

            {/* Right Secondary Y Axis for Combo Charts */}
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
                    fill="#EA580C"
                  >
                    {formatChartValue(tick, rightIsPercent)}
                  </text>
                );
              })}

            {/* X-Axis Category Labels */}
            {categories.map((cat, cIdx) => {
              if (cIdx % labelEvery !== 0) return null;
              const cx = leftPad + (cIdx + 0.5) * slotW;
              return (
                <text key={cIdx} x={cx} y={innerPlotBottom + 16} textAnchor="middle" fontSize={9.5} fill="#475569">
                  {truncateLabel(cat, Math.max(4, Math.floor((slotW * labelEvery) / 11)))}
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
                  return (
                    <g key={`stk_${cIdx}`} onMouseMove={(e) => triggerCatHover(e, cIdx)} style={{ cursor: interactive ? 'pointer' : 'default' }}>
                      {colSeries.map((s, sIdx) => {
                        const v = s.values[cIdx] ?? 0;
                        const y0 = mapLeftY(v >= 0 ? posBase : negBase);
                        if (v >= 0) posBase += v;
                        else negBase += v;
                        const y1 = mapLeftY(v >= 0 ? posBase : negBase);
                        const bh = Math.max(0, Math.abs(y1 - y0));
                        return (
                          <rect
                            key={sIdx}
                            x={bx}
                            y={Math.min(y0, y1)}
                            width={barW}
                            height={bh}
                            rx={sIdx === colSeries.length - 1 ? 3 : 0}
                            fill={s.color}
                          />
                        );
                      })}
                    </g>
                  );
                }
                const groupW = Math.min(64, slotW * 0.72);
                const gap = colSeries.length > 1 ? 2 : 0;
                const barW = Math.max(5, (groupW - gap * (colSeries.length - 1)) / colSeries.length);
                const groupStart = slotLeft + (slotW - groupW) / 2;
                return (
                  <g key={`col_${cIdx}`} onMouseMove={(e) => triggerCatHover(e, cIdx)} style={{ cursor: interactive ? 'pointer' : 'default' }}>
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
                              y={v >= 0 ? Math.max(innerPlotTop + 9, by - 4 - staggerOffset) : by + bh + 11 + staggerOffset}
                              textAnchor="middle"
                              fontSize={barW < 28 ? 8 : 9}
                              fontWeight={600}
                              fill="#334155"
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
                  <path d={linePath} fill="none" stroke={s.color} strokeWidth={2.4} strokeLinecap="round" strokeLinejoin="round" />
                  {pts.map((p, cIdx) => (
                    <g key={cIdx}>
                      <circle
                        cx={p.x}
                        cy={p.y}
                        r={3.8}
                        fill="#FFFFFF"
                        stroke={s.color}
                        strokeWidth={2.2}
                        style={{ cursor: interactive ? 'pointer' : 'default' }}
                        onMouseMove={(e) => triggerCatHover(e, cIdx)}
                      />
                      {chart.showDataLabels && Math.abs(p.v) > 0 && (
                        <text x={p.x} y={p.y - 8} textAnchor="middle" fontSize={9} fontWeight={600} fill={s.color}>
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
                  fill="rgba(248,250,252,0.92)"
                  stroke="#E2E8F0"
                />
                <text
                  x={leftPad + innerPlotW / 2}
                  y={innerPlotTop + innerPlotH / 2 + 3}
                  textAnchor="middle"
                  fontSize={10.5}
                  fill="#64748B"
                >
                  数据源当前为 0，填数后自动联动更新
                </text>
              </g>
            )}
          </>
        )}

        {/* Series Legend */}
        {showLegend && !emptyState && (
          <g>
            {legendPos === 'right'
              ? series.slice(0, 8).map((s, idx) => (
                  <g key={idx} transform={`translate(${width - legendRightW + 6}, ${plotTop + 14 + idx * 19})`}>
                    <rect x={0} y={-7} width={10} height={10} rx={2} fill={s.color} />
                    <text x={14} y={1.5} fontSize={10} fill="#334155">
                      {truncateLabel(s.name, 10)}
                    </text>
                  </g>
                ))
              : series.slice(0, 6).map((s, idx) => {
                  const count = Math.min(6, series.length);
                  const stepW = Math.min(130, (width - 28) / count);
                  const startX = Math.max(14, (width - stepW * count) / 2);
                  const lx = startX + idx * stepW;
                  const ly = legendPos === 'top' ? headerH + 14 : height - 11;
                  return (
                    <g key={idx} transform={`translate(${lx}, ${ly})`}>
                      {s.seriesType === 'line' ? (
                        <line x1={0} y1={-3} x2={12} y2={-3} stroke={s.color} strokeWidth={2.5} />
                      ) : (
                        <rect x={0} y={-8} width={10} height={10} rx={2} fill={s.color} />
                      )}
                      <text x={15} y={1} fontSize={10} fill="#334155">
                        {truncateLabel(s.name, 10)}
                      </text>
                    </g>
                  );
                })}
          </g>
        )}
      </svg>

      {hover && interactive && (
        <div
          className="sheet-chart-tooltip"
          style={{
            left: Math.min(width - 180, Math.max(8, hover.x + 12)),
            top: Math.max(8, hover.y - 50),
          }}
        >
          <div className="sheet-chart-tooltip-title">{hover.title}</div>
          {hover.lines.map((ln, idx) => (
            <div key={idx} className="sheet-chart-tooltip-row">
              <span className="dot" style={{ background: ln.color }} />
              <span>{ln.label}:</span>
              <strong>{ln.value}</strong>
            </div>
          ))}
        </div>
      )}
    </div>
  );
});

/**
 * Renders a SheetChartSVG element (or serialized SVG string) into a crisp 2x Retina PNG base64 string
 * for instant PNG download AND native embedded image export inside `.xlsx`!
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
 * Renders any SheetChartConfig (even on non-active tabs) to a crisp 2x PNG for `.xlsx` export.
 */
export async function renderSheetChartToPngBase64(
  wb: WorkbookSnapshotView,
  chart: SheetChartConfig,
  liveReader?: LiveCellReader,
): Promise<string | null> {
  try {
    const { renderToStaticMarkup } = await import('react-dom/server');
    const dataset = resolveChartDataset(wb, chart, liveReader);
    const w = Math.max(360, Math.round(chart.w || 480));
    const h = Math.max(240, Math.round(chart.h || 300));
    const markup = renderToStaticMarkup(
      <SheetChartSvg chart={chart} dataset={dataset} width={w} height={h} interactive={false} />,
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

interface FloatingChartCardProps {
  chart: SheetChartConfig;
  wb: WorkbookSnapshotView;
  liveReader?: LiveCellReader;
  dataVersion: number;
  canEdit: boolean;
  onUpdateChart: (updated: SheetChartConfig) => void;
  onEditChart: (chart: SheetChartConfig) => void;
  onDeleteChart: (chartId: string) => void;
}

const FloatingChartCard = memo(function FloatingChartCard({
  chart,
  wb,
  liveReader,
  dataVersion,
  canEdit,
  onUpdateChart,
  onEditChart,
  onDeleteChart,
}: FloatingChartCardProps) {
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [dragPos, setDragPos] = useState<{ x: number; y: number } | null>(null);
  const [resizeSize, setResizeSize] = useState<{ w: number; h: number } | null>(null);

  const curX = dragPos?.x ?? chart.x;
  const curY = dragPos?.y ?? chart.y;
  const curW = resizeSize?.w ?? chart.w;
  const curH = resizeSize?.h ?? chart.h;

  const dataset = useMemo(
    () => resolveChartDataset(wb, chart, liveReader),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [wb, chart, liveReader, dataVersion],
  );

  const handleHeaderPointerDown = (e: React.PointerEvent) => {
    if (!canEdit || (e.target as HTMLElement).closest('button')) return;
    e.preventDefault();
    const startX = e.clientX;
    const startY = e.clientY;
    const origX = curX;
    const origY = curY;

    const onMove = (ev: PointerEvent) => {
      setDragPos({
        x: Math.max(8, Math.round(origX + (ev.clientX - startX))),
        y: Math.max(8, Math.round(origY + (ev.clientY - startY))),
      });
    };
    const onUp = (ev: PointerEvent) => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      const nextX = Math.max(8, Math.round(origX + (ev.clientX - startX)));
      const nextY = Math.max(8, Math.round(origY + (ev.clientY - startY)));
      setDragPos(null);
      if (nextX !== chart.x || nextY !== chart.y) {
        onUpdateChart({ ...chart, x: nextX, y: nextY });
      }
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const handleResizePointerDown = (e: React.PointerEvent) => {
    if (!canEdit) return;
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startY = e.clientY;
    const origW = curW;
    const origH = curH;

    const onMove = (ev: PointerEvent) => {
      setResizeSize({
        w: Math.max(300, Math.min(960, Math.round(origW + (ev.clientX - startX)))),
        h: Math.max(220, Math.min(680, Math.round(origH + (ev.clientY - startY)))),
      });
    };
    const onUp = (ev: PointerEvent) => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      const nextW = Math.max(300, Math.min(960, Math.round(origW + (ev.clientX - startX))));
      const nextH = Math.max(220, Math.min(680, Math.round(origH + (ev.clientY - startY))));
      setResizeSize(null);
      if (nextW !== chart.w || nextH !== chart.h) {
        onUpdateChart({ ...chart, w: nextW, h: nextH });
      }
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const handleDownloadPng = async () => {
    if (!svgRef.current) return;
    const base64 = await svgElementToPngBase64(svgRef.current, 2);
    if (!base64) return;
    const a = document.createElement('a');
    a.href = `data:image/png;base64,${base64}`;
    a.download = `${chart.title || 'chart'}.png`;
    a.click();
  };

  const svgHeight = Math.max(160, curH - 36);

  return (
    <div
      className="sheet-floating-chart-card"
      data-chart-id={chart.id}
      style={{
        left: curX,
        top: curY,
        width: curW,
        height: curH,
      }}
    >
      <div
        className={`sheet-floating-chart-bar${canEdit ? ' draggable' : ''}`}
        onPointerDown={handleHeaderPointerDown}
      >
        <div className="sheet-floating-chart-title">
          <ChartTypeIcon type={chart.chartType} size={13} />
          <span>{CHART_TYPE_META[chart.chartType]?.label ?? '图表'}</span>
          {chart.dataRange && <code>{chart.dataRange}</code>}
        </div>
        <div className="sheet-floating-chart-actions">
          {canEdit && (
            <div className="sheet-chart-quick-types" title="一键切换图表类型">
              {QUICK_SWITCH_TYPES.map((t) => (
                <button
                  key={t}
                  type="button"
                  className={chart.chartType === t ? 'active' : ''}
                  onClick={() => onUpdateChart({ ...chart, chartType: t })}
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
            onClick={() => void handleDownloadPng()}
            title="导出高清 PNG 图片"
          >
            <Download size={12} />
          </button>
          {canEdit && (
            <>
              <button
                type="button"
                className="chart-icon-btn"
                onClick={() => onEditChart(chart)}
                title="编辑图表配置与数据源"
              >
                <Edit3 size={12} />
              </button>
              <button
                type="button"
                className="chart-icon-btn danger"
                onClick={() => onDeleteChart(chart.id)}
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
          width={curW - 2}
          height={svgHeight}
          interactive
          svgRef={svgRef}
        />
      </div>

      {canEdit && (
        <div
          className="sheet-chart-resize-handle"
          onPointerDown={handleResizePointerDown}
          title="拖拽调整图表尺寸"
        />
      )}
    </div>
  );
});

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
      () => (chart ? resolveChartDataset(host.wb, chart, host.liveReader) : { categories: [], series: [], hasNonZeroData: false }),
      // eslint-disable-next-line react-hooks/exhaustive-deps
      [chart, host.wb, host.liveReader, host.version],
    );

    if (!chart) return null;

    const stopDragBubble = (e: React.PointerEvent | React.MouseEvent) => {
      e.stopPropagation();
    };

    const handleDownloadPng = async (e: React.MouseEvent) => {
      e.stopPropagation();
      if (!svgRef.current) return;
      const base64 = await svgElementToPngBase64(svgRef.current, 2);
      if (!base64) return;
      const a = document.createElement('a');
      a.href = `data:image/png;base64,${base64}`;
      a.download = `${chart.title || 'chart'}.png`;
      a.click();
    };

    const svgWidth = Math.max(220, box.w - 2);
    const svgHeight = Math.max(140, box.h - 32);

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
              title="导出高清 PNG 图片"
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

export interface SheetChartOverlayProps {
  charts: SheetChartConfig[];
  wb: WorkbookSnapshotView;
  liveReader?: LiveCellReader;
  dataVersion: number;
  visible: boolean;
  canEdit: boolean;
  onUpdateChart: (updated: SheetChartConfig) => void;
  onEditChart: (chart: SheetChartConfig) => void;
  onDeleteChart: (chartId: string) => void;
}

export const SheetChartOverlay = memo(function SheetChartOverlay({
  charts,
  wb,
  liveReader,
  dataVersion,
  visible,
  canEdit,
  onUpdateChart,
  onEditChart,
  onDeleteChart,
}: SheetChartOverlayProps) {
  if (!visible || charts.length === 0) return null;
  return (
    <div className="sheet-chart-overlay-layer" aria-label="表格交互式图表浮层">
      {charts.map((ch) => (
        <FloatingChartCard
          key={ch.id}
          chart={ch}
          wb={wb}
          liveReader={liveReader}
          dataVersion={dataVersion}
          canEdit={canEdit}
          onUpdateChart={onUpdateChart}
          onEditChart={onEditChart}
          onDeleteChart={onDeleteChart}
        />
      ))}
    </div>
  );
});
