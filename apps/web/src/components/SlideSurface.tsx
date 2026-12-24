import { memo, useEffect, useRef } from 'react';
import type {
  SlideChartData,
  SlideElementData,
  SlidePageData,
  SlideParagraph,
  SlideShapeKind,
  SlideTableBorderSide,
} from '@online-office/shared-schema';

export type ResizeHandleDir = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

interface SlideSurfaceProps {
  page: SlidePageData;
  scale: number;
  interactive?: boolean;
  presentMode?: boolean;
  canEdit?: boolean;
  selectedElId?: string | null;
  editingElId?: string | null;
  textDrafts?: Record<string, string>;
  onSelectElement?: (elId: string | null) => void;
  onStartEdit?: (elId: string) => void;
  onEndEdit?: () => void;
  onTextChange?: (slideId: string, el: SlideElementData, val: string) => void;
  onElementPointerDown?: (e: React.PointerEvent, el: SlideElementData) => void;
  onElementPointerMove?: (e: React.PointerEvent) => void;
  onElementPointerUp?: () => void;
  onResizePointerDown?: (
    e: React.PointerEvent,
    el: SlideElementData,
    dir: ResizeHandleDir,
  ) => void;
  onJumpToSlide?: (slideIndex: number) => void;
}

const RESIZE_HANDLES: ResizeHandleDir[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

const FONT_FALLBACK =
  '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Segoe UI", -apple-system, BlinkMacSystemFont, sans-serif';

function cssFontFamily(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  return raw.includes(',') || raw.includes('"')
    ? `${raw}, ${FONT_FALLBACK}`
    : `"${raw}", ${FONT_FALLBACK}`;
}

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

/**
 * Generates geometrically exact polygon points directly in logical (w × h) pixel space
 * so angled sides (hexagons, chevrons, arrows) keep true PowerPoint proportions and uniform stroke widths.
 */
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
      // OOXML preset hexagon default adj = 25000 (0.25 * min(w, h))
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
      // OOXML preset chevron default adj = 50000 (0.5 * min(w, h))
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
  // Handle OOXML literal quoted suffix like 0"%" or standard % format
  const quoted = fmt.match(/"([^"]+)"/);
  if (quoted) return `${rounded}${quoted[1]}`;
  if (fmt.includes('%')) {
    return Math.abs(val) <= 1 && !fmt.includes('"%"')
      ? `${Math.round(val * 100)}%`
      : `${rounded}%`;
  }
  return rounded;
}

function computeNiceAxisScale(
  maxVal: number,
  explicitMin: number | undefined,
  explicitMax: number | undefined,
  reserveLabelHeadroom: boolean,
  minDataVal?: number,
): { min: number; max: number; ticks: number[] } {
  const effectiveMax = Math.max(1, maxVal);
  let min = explicitMin ?? 0;

  // Microsoft Office / PowerPoint standard auto-scaling rule:
  // When no explicit <c:min> is set and all positive series values cluster tightly above 5/6 of max
  // (e.g. 85..99), Office auto-offsets the value axis minimum instead of anchoring at 0.
  if (
    explicitMin === undefined &&
    minDataVal !== undefined &&
    minDataVal > 0 &&
    minDataVal > (effectiveMax * 5) / 6 &&
    effectiveMax > minDataVal
  ) {
    const dataSpan = effectiveMax - minDataVal;
    const rawStep = Math.max(dataSpan / 3, effectiveMax * 0.05);
    const mag = Math.pow(10, Math.floor(Math.log10(rawStep || 1)));
    const norm = rawStep / mag;
    const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10) * mag;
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
    const span = explicitMax - min;
    const rawStep = span / 5;
    const mag = Math.pow(10, Math.floor(Math.log10(rawStep || 1)));
    const norm = rawStep / mag;
    const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10) * mag;
    const ticks: number[] = [];
    for (let v = min; v <= explicitMax + step * 0.01; v += step) {
      ticks.push(Math.round(v * 1000) / 1000);
    }
    return { min, max: explicitMax, ticks };
  }

  // PowerPoint auto-scales horizontal bar charts with data max=100 to 120 (step 20)
  if (effectiveMax <= 100 && effectiveMax >= 50 && reserveLabelHeadroom) {
    return { min: 0, max: 120, ticks: [0, 20, 40, 60, 80, 100, 120] };
  }
  const target = reserveLabelHeadroom ? effectiveMax * 1.15 : effectiveMax;
  const rawStep = target / 5;
  const mag = Math.pow(10, Math.floor(Math.log10(rawStep || 1)));
  const norm = rawStep / mag;
  const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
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

/**
 * Pure vector SVG renderer for native OOXML DrawingML charts (bar, col, line, area, pie, doughnut).
 * Zero third-party dependencies — renders 1:1 with PowerPoint's category order, gapWidth, gridlines & data labels.
 */
function SlideChartRenderer({
  chart,
  w,
  h,
}: {
  chart: SlideChartData;
  w: number;
  h: number;
}) {
  const {
    chartType,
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
    bgColor,
    plotBgColor,
  } = chart;

  const allValues = series.flatMap((s) => s.values);
  const rawMax = Math.max(0, ...allValues);

  // Pie / Doughnut chart (supports OOXML legendPos b/t/l/r/tr & firstSliceAng)
  if (chartType === 'pie' || chartType === 'doughnut') {
    const s0 = series[0];
    const total = s0.values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    const titleSz = titleFontSize ? Math.max(10, Math.min(20, titleFontSize)) : 12;
    const titleH = title ? Math.ceil(titleSz * 1.5) + 4 : 6;
    const isHorizLegend = Boolean(showLegend && (legendPos === 'b' || legendPos === 't'));
    const isLeftLegend = Boolean(showLegend && legendPos === 'l');
    const isRightLegend = Boolean(showLegend && !isHorizLegend && !isLeftLegend);
    const legendFontSz = 9.5;
    const palette = ['#087E8B', '#2563EB', '#EA580C', '#059669', '#7C3AED', '#D97706', '#0EA5E9'];

    // Pre-wrap horizontal legend rows so bottom/top legends center cleanly even in narrow chart boxes
    const horizRows: Array<Array<{ idx: number; label: string; color: string; itemW: number }>> = [];
    if (isHorizLegend) {
      const maxRowW = Math.max(80, w - 16);
      let curRow: Array<{ idx: number; label: string; color: string; itemW: number }> = [];
      let curW = 0;
      s0.values.forEach((_, idx) => {
        const label = categories[idx] ?? '';
        const color = s0.pointColors?.[idx] ?? palette[idx % palette.length];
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

    let accAngle = -Math.PI / 2 + (firstSliceAng * Math.PI) / 180;
    const slices = s0.values.map((val, idx) => {
      const frac = Math.max(0, val) / total;
      const start = accAngle;
      const end = accAngle + frac * Math.PI * 2;
      accAngle = end;
      const largeArc = end - start > Math.PI ? 1 : 0;
      const x1 = cx + Math.cos(start) * r;
      const y1 = cy + Math.sin(start) * r;
      const x2 = cx + Math.cos(end) * r;
      const y2 = cy + Math.sin(end) * r;
      let d: string;
      if (innerR > 0) {
        const ix1 = cx + Math.cos(end) * innerR;
        const iy1 = cy + Math.sin(end) * innerR;
        const ix2 = cx + Math.cos(start) * innerR;
        const iy2 = cy + Math.sin(start) * innerR;
        d = `M ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} L ${ix1} ${iy1} A ${innerR} ${innerR} 0 ${largeArc} 0 ${ix2} ${iy2} Z`;
      } else {
        d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
      }
      const mid = (start + end) / 2;
      const lx = cx + Math.cos(mid) * (r * 0.68);
      const ly = cy + Math.sin(mid) * (r * 0.68);
      const color = s0.pointColors?.[idx] ?? palette[idx % palette.length];
      return { d, color, lx, ly, val, label: categories[idx] ?? '' };
    });

    return (
      <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ display: 'block', fontFamily: FONT_FALLBACK }}>
        {bgColor && bgColor !== 'transparent' && <rect x={0} y={0} width={w} height={h} fill={bgColor} />}
        {title && (
          <text x={w / 2} y={Math.round(titleSz * 1.15)} textAnchor="middle" fill={titleColor ?? '#595959'} fontSize={titleSz} fontWeight={400}>
            {title}
          </text>
        )}
        {slices.map((sl, i) => (
          <g key={i}>
            <path d={sl.d} fill={sl.color} stroke="#FFFFFF" strokeWidth={1.2} />
            {showDataLabels && sl.val > 0 && (
              <text x={sl.lx} y={sl.ly} textAnchor="middle" dominantBaseline="central" fill="#FFFFFF" fontSize={dataLabelFontSize} fontWeight={700}>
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
                        <rect x={0} y={2} width={8} height={8} rx={1} fill={it.color} />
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
      </svg>
    );
  }

  // Horizontal Bar Chart (barDir="bar" — e.g. Slide 5 已量化项目进度)
  if (chartType === 'bar') {
    const orderedIndices = categories.map((_, i) => i);
    // In PowerPoint horizontal barChart, orientation="minMax" (catReverseOrder=false) places index 0 at bottom!
    if (!catReverseOrder) orderedIndices.reverse();

    const maxCatW = Math.max(
      46,
      ...categories.map((c) => estimateTextWidthPx(c, catLabelFontSize)),
    );
    const padLeft = Math.min(w * 0.32, Math.ceil(maxCatW) + 14);
    const padRight = showDataLabels ? 24 : 14;
    const padTop = title ? 24 : 6;
    const padBottom = Math.max(18, valLabelFontSize + 10);
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(30, h - padTop - padBottom);

    const scale = computeNiceAxisScale(rawMax, valMin, valMax, Boolean(showDataLabels));
    const span = Math.max(1e-6, scale.max - scale.min);
    const xOf = (val: number) => padLeft + ((val - scale.min) / span) * plotW;

    const catCount = Math.max(1, orderedIndices.length);
    const slotH = plotH / catCount;
    const sCount = Math.max(1, series.length);
    const groupRatio = 1 / (1 + Math.max(10, Math.min(300, gapWidth)) / 100);
    const barH = Math.max(3, (slotH * groupRatio) / sCount);
    const groupH = barH * sCount;

    return (
      <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ display: 'block', fontFamily: FONT_FALLBACK }}>
        {bgColor && bgColor !== 'transparent' && <rect x={0} y={0} width={w} height={h} fill={bgColor} />}
        {plotBgColor && plotBgColor !== 'transparent' && (
          <rect x={padLeft} y={padTop} width={plotW} height={plotH} fill={plotBgColor} />
        )}
        {title && (
          <text x={w / 2} y={15} textAnchor="middle" fill="#1E293B" fontSize={12} fontWeight={700}>
            {title}
          </text>
        )}

        {/* Horizontal category gridlines & Vertical value tick lines */}
        {orderedIndices.map((_, rowIdx) => {
          const yGrid = padTop + (rowIdx + 1) * slotH;
          if (rowIdx === catCount - 1) return null;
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
              {i > 0 && (
                <line
                  x1={gx}
                  y1={padTop}
                  x2={gx}
                  y2={padTop + plotH}
                  stroke={gridColor}
                  strokeWidth={0.6}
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
                {tk}
              </text>
            </g>
          );
        })}

        {/* Bars, Category labels & Data labels */}
        {orderedIndices.map((catIdx, rowIdx) => {
          const rowCenterY = padTop + (rowIdx + 0.5) * slotH;
          const groupTopY = rowCenterY - groupH / 2;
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
                {categories[catIdx]}
              </text>
              {series.map((ser, sIdx) => {
                const v = ser.values[catIdx] ?? 0;
                const bx0 = xOf(Math.max(scale.min, Math.min(0, v)));
                const bx1 = xOf(Math.max(scale.min, v));
                const bw = Math.max(1, bx1 - bx0);
                const by = groupTopY + sIdx * barH;
                const fill = ser.pointColors?.[catIdx] ?? ser.color ?? '#087E8B';
                return (
                  <g key={`bar_${sIdx}_${catIdx}`}>
                    <rect x={bx0} y={by} width={bw} height={barH} fill={fill} />
                    {showDataLabels && (
                      <text
                        x={bx1 + 5}
                        y={by + barH / 2}
                        textAnchor="start"
                        dominantBaseline="central"
                        fill={dataLabelColor}
                        fontSize={dataLabelFontSize}
                        fontWeight={dataLabelBold ? 700 : 400}
                      >
                        {formatChartNumber(v, dataLabelFormat)}
                      </text>
                    )}
                  </g>
                );
              })}
            </g>
          );
        })}

        {/* Axis lines drawn cleanly on top */}
        <line x1={padLeft} y1={padTop} x2={padLeft} y2={padTop + plotH} stroke={axisColor} strokeWidth={1} />
        <line x1={padLeft} y1={padTop + plotH} x2={padLeft + plotW} y2={padTop + plotH} stroke={axisColor} strokeWidth={1} />
      </svg>
    );
  }

  // Vertical Column / Line / Area Chart
  const rawMin = allValues.length > 0 ? Math.min(...allValues) : 0;
  const titleSz = titleFontSize ? Math.max(10, Math.min(20, titleFontSize)) : 12;
  const legendFontSz = 9.5;
  const hasHorizLegend = Boolean(showLegend && series.length > 0 && (legendPos === 'b' || legendPos === 't'));
  const hasRightLegend = Boolean(showLegend && series.length > 0 && !hasHorizLegend);
  const sideLegendW = hasRightLegend ? Math.min(100, Math.max(52, Math.max(...series.map((s) => estimateTextWidthPx(s.name, legendFontSz))) + 20)) : 0;
  const padLeft = 36;
  const padRight = hasRightLegend ? sideLegendW + 8 : 14;
  const padTop = (title ? Math.ceil(titleSz * 1.45) + 6 : showDataLabels ? 18 : 10) + (hasHorizLegend && legendPos === 't' ? 18 : 0);
  const padBottom = hasHorizLegend && legendPos === 'b' ? 40 : 24;
  const plotW = Math.max(40, w - padLeft - padRight);
  const plotH = Math.max(30, h - padTop - padBottom);
  const scale = computeNiceAxisScale(rawMax, valMin, valMax, Boolean(showDataLabels), rawMin);
  const span = Math.max(1e-6, scale.max - scale.min);
  const yOf = (val: number) => padTop + plotH - ((val - scale.min) / span) * plotH;
  const catCount = Math.max(1, categories.length);
  const slotW = plotW / catCount;
  const sCount = Math.max(1, series.length);
  const groupRatio = 1 / (1 + Math.max(15, Math.min(300, gapWidth)) / 100);
  const barW = Math.max(4, (slotW * groupRatio) / sCount);
  const groupW = barW * sCount;

  const horizLegendItems = hasHorizLegend
    ? series.map((ser, sIdx) => ({
        idx: sIdx,
        name: ser.name,
        color: ser.color ?? '#087E8B',
        itemW: Math.ceil(12 + estimateTextWidthPx(ser.name, legendFontSz) + 12),
      }))
    : [];
  const horizLegendTotalW = horizLegendItems.reduce((sum, it) => sum + it.itemW, 0) - 10;

  return (
    <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ display: 'block', fontFamily: FONT_FALLBACK }}>
      {bgColor && bgColor !== 'transparent' && <rect x={0} y={0} width={w} height={h} fill={bgColor} />}
      {plotBgColor && plotBgColor !== 'transparent' && (
        <rect x={padLeft} y={padTop} width={plotW} height={plotH} fill={plotBgColor} />
      )}
      {title && (
        <text x={w / 2} y={Math.round(titleSz * 1.15)} textAnchor="middle" fill={titleColor ?? '#1E293B'} fontSize={titleSz} fontWeight={500}>
          {title}
        </text>
      )}
      {scale.ticks.map((tk, i) => {
        const gy = yOf(tk);
        return (
          <g key={`yt_${i}`}>
            <line x1={padLeft} y1={gy} x2={padLeft + plotW} y2={gy} stroke={gridColor} strokeWidth={0.75} opacity={0.75} />
            <text x={padLeft - 6} y={gy} textAnchor="end" dominantBaseline="central" fill={valLabelColor} fontSize={valLabelFontSize}>
              {tk}
            </text>
          </g>
        );
      })}
      {chartType === 'col' ? (
        categories.map((cat, cIdx) => {
          const cx = padLeft + (cIdx + 0.5) * slotW;
          const left0 = cx - groupW / 2;
          return (
            <g key={`col_${cIdx}`}>
              {series.map((ser, sIdx) => {
                const v = ser.values[cIdx] ?? 0;
                const by = yOf(v);
                const bh = Math.max(1, padTop + plotH - by);
                const bx = left0 + sIdx * barW;
                const fill = ser.pointColors?.[cIdx] ?? ser.color ?? '#087E8B';
                return (
                  <g key={`cb_${sIdx}`}>
                    <rect x={bx} y={by} width={barW} height={bh} fill={fill} />
                    {showDataLabels && (
                      <text x={bx + barW / 2} y={by - 4} textAnchor="middle" fill={dataLabelColor} fontSize={dataLabelFontSize} fontWeight={dataLabelBold ? 700 : 400}>
                        {formatChartNumber(v, dataLabelFormat)}
                      </text>
                    )}
                  </g>
                );
              })}
              <text x={cx} y={padTop + plotH + 13} textAnchor="middle" fill={catLabelColor} fontSize={catLabelFontSize}>
                {cat}
              </text>
            </g>
          );
        })
      ) : (
        <>
          {series.map((ser, sIdx) => {
            const pts = categories.map((_, cIdx) => ({
              x: padLeft + (cIdx + 0.5) * slotW,
              y: yOf(ser.values[cIdx] ?? 0),
              v: ser.values[cIdx] ?? 0,
            }));
            const linePath = pts.map((pt, i) => `${i === 0 ? 'M' : 'L'} ${pt.x} ${pt.y}`).join(' ');
            const color = ser.color ?? '#087E8B';
            return (
              <g key={`ln_${sIdx}`}>
                {chartType === 'area' && pts.length > 0 && (
                  <path
                    d={`${linePath} L ${pts[pts.length - 1].x} ${padTop + plotH} L ${pts[0].x} ${padTop + plotH} Z`}
                    fill={color}
                    fillOpacity={0.2}
                  />
                )}
                <path d={linePath} fill="none" stroke={color} strokeWidth={2} />
                {pts.map((pt, i) => (
                  <g key={i}>
                    <circle cx={pt.x} cy={pt.y} r={3} fill={color} />
                    {showDataLabels && (
                      <text x={pt.x} y={pt.y - 7} textAnchor="middle" fill={dataLabelColor} fontSize={dataLabelFontSize} fontWeight={dataLabelBold ? 700 : 400}>
                        {formatChartNumber(pt.v, dataLabelFormat)}
                      </text>
                    )}
                  </g>
                ))}
              </g>
            );
          })}
          {categories.map((cat, cIdx) => (
            <text key={`lc_${cIdx}`} x={padLeft + (cIdx + 0.5) * slotW} y={padTop + plotH + 13} textAnchor="middle" fill={catLabelColor} fontSize={catLabelFontSize}>
              {cat}
            </text>
          ))}
        </>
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
                  <rect x={0} y={2} width={8} height={8} rx={1} fill={it.color} />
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
              <rect x={0} y={2} width={8} height={8} rx={1} fill={ser.color ?? '#087E8B'} />
              <text x={12} y={9.5} fill={catLabelColor} fontSize={legendFontSz}>
                {ser.name}
              </text>
            </g>
          ))}
        </g>
      )}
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
  },
) {
  return paragraphs.map((p, pIdx) => {
    const hasContent = p.runs.some((r) => r.text.length > 0);
    const computedPaddingLeft =
      p.marginLeft !== undefined
        ? `${p.marginLeft}px`
        : p.level
          ? `${p.level * 16}px`
          : undefined;

    const maxRunFontSize = hasContent
      ? p.runs.reduce((m, r) => (r.fontSize && r.fontSize > m ? r.fontSize : m), 0) || fallbackFontSize
      : (p.emptyFontSize ?? fallbackFontSize);

    return (
      <div
        key={pIdx}
        className="slide-rich-para"
        style={{
          fontSize: `${maxRunFontSize}px`,
          textAlign: p.align ?? 'left',
          marginTop: p.spaceBefore ? `${p.spaceBefore}px` : undefined,
          marginBottom: p.spaceAfter ? `${p.spaceAfter}px` : undefined,
          paddingLeft: computedPaddingLeft,
          textIndent: p.indent ? `${p.indent}px` : undefined,
          lineHeight: p.lineHeightPx ? `${p.lineHeightPx}px` : (p.lineHeight ?? 1.15),
        }}
      >
        {p.bullet && hasContent && (
          <span
            className="slide-rich-bullet"
            style={{
              color: p.bulletColor ?? p.runs[0]?.color ?? fallbackColor,
              fontSize: `${p.bulletFontSize ?? p.runs[0]?.fontSize ?? fallbackFontSize}px`,
              fontFamily: p.bulletFontFamily
                ? `${p.bulletFontFamily}, ${FONT_FALLBACK}`
                : undefined,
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
              // In presentation mode, direct click triggers link; in edit mode, Ctrl/Cmd+Click triggers link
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
                  fontSize: `${r.fontSize ?? fallbackFontSize}px`,
                  fontWeight: r.bold ? 700 : 400,
                  fontStyle: r.italic ? 'italic' : 'normal',
                  textTransform: r.textTransform,
                  fontVariant: r.smallCaps ? 'small-caps' : undefined,
                  verticalAlign: r.verticalAlign,
                  textDecoration: decorations.length > 0 ? decorations.join(' ') : undefined,
                  fontFamily: r.fontFamily
                    ? (r.fontFamily.includes(',') || r.fontFamily.includes('"')
                        ? `${r.fontFamily}, ${FONT_FALLBACK}`
                        : `"${r.fontFamily}", ${FONT_FALLBACK}`)
                    : undefined,
                  letterSpacing: r.letterSpacing ? `${r.letterSpacing}px` : undefined,
                  cursor: isClickableLink && options?.presentMode ? 'pointer' : undefined,
                }}
              >
                {r.text}
              </span>
            );
          })
        ) : (
          <span style={{ fontSize: `${p.emptyFontSize ?? fallbackFontSize}px` }}>{'\u00A0'}</span>
        )}
      </div>
    );
  });
}

function InlineTextEditor({
  value,
  el,
  onChange,
  onEndEdit,
}: {
  value: string;
  el: SlideElementData;
  onChange: (val: string) => void;
  onEndEdit: () => void;
}) {
  const ref = useRef<HTMLTextAreaElement | null>(null);
  useEffect(() => {
    const node = ref.current;
    if (!node) return;
    node.focus();
    node.setSelectionRange(node.value.length, node.value.length);
  }, []);

  return (
    <textarea
      ref={ref}
      className="slide-inline-editor"
      value={value}
      style={{
        color: el.textColor ?? '#0F172A',
        fontSize: `${el.fontSize ?? 16}px`,
        fontWeight: el.bold ? 700 : 400,
        fontStyle: el.italic ? 'italic' : 'normal',
        textAlign: el.align ?? 'left',
        fontFamily: cssFontFamily(el.fontFamily) ?? FONT_FALLBACK,
        writingMode: el.textOrientation === 'horizontal' ? undefined : el.textOrientation,
        textOrientation: el.textOrientation === 'horizontal' ? undefined : 'mixed',
      }}
      onClick={(e) => e.stopPropagation()}
      onPointerDown={(e) => e.stopPropagation()}
      onChange={(e) => onChange(e.target.value)}
      onBlur={onEndEdit}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          onEndEdit();
        }
      }}
    />
  );
}

function SlideSurfaceImpl({
  page,
  scale,
  interactive = false,
  presentMode = false,
  canEdit = false,
  selectedElId = null,
  editingElId = null,
  textDrafts,
  onSelectElement,
  onStartEdit,
  onEndEdit,
  onTextChange,
  onElementPointerDown,
  onElementPointerMove,
  onElementPointerUp,
  onResizePointerDown,
  onJumpToSlide,
}: SlideSurfaceProps) {
  const slideW = page.slideWidth ?? 960;
  const slideH = page.slideHeight ?? 540;

  const bgStyle: React.CSSProperties = {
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
    fontFamily: FONT_FALLBACK,
  };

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
          const isSelected = interactive && !isMaster && selectedElId === el.id;
          const isEditing = interactive && canEdit && !isMaster && editingElId === el.id;
          const draftKey = `${page.id}:${el.id}`;
          const displayText =
            textDrafts && draftKey in textDrafts ? textDrafts[draftKey] : el.content;
          const hasShapeLink = Boolean(el.href || el.slideJumpIndex !== undefined);

          // Build rotation transform (handle flip separately for lines vs shapes)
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
                    onSelectElement?.(el.id);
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
            isSelected && canEdit && !isEditing ? (
              <>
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

          // 1. Line / Connector / Arrow (crisp SVG)
          if (el.type === 'line') {
            const boxW = Math.max(el.w, 1);
            const boxH = Math.max(el.h, 1);
            const x1 = el.flipH ? el.w : 0;
            const y1 = el.flipV ? el.h : 0;
            const x2 = el.flipH ? 0 : el.w;
            const y2 = el.flipV ? 0 : el.h;
            const strokeColor = el.borderColor ?? '#64748B';
            const strokeWidth = el.borderWidth ?? 1;
            const dash =
              el.borderDash === 'dashed'
                ? `${strokeWidth * 4} ${strokeWidth * 2.5}`
                : el.borderDash === 'dotted'
                  ? `${strokeWidth * 1.4} ${strokeWidth * 2}`
                  : undefined;
            const markerId = `arr_${el.id.replace(/[^a-zA-Z0-9_-]/g, '')}`;

            return (
              <div
                key={el.id}
                className={`slide-el-node el-line ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''}`}
                style={{
                  left: `${el.x}px`,
                  top: `${el.y}px`,
                  width: `${Math.max(boxW, 4)}px`,
                  height: `${Math.max(boxH, 4)}px`,
                  transform: transforms.length > 0 ? transforms.join(' ') : undefined,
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
                        id={`${markerId}_end`}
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
                  <line
                    x1={x1}
                    y1={y1}
                    x2={x2}
                    y2={y2}
                    stroke={strokeColor}
                    strokeWidth={strokeWidth}
                    strokeDasharray={dash}
                    strokeLinecap="round"
                    markerStart={el.lineStartArrow ? `url(#${markerId}_end)` : undefined}
                    markerEnd={el.lineEndArrow ? `url(#${markerId}_end)` : undefined}
                  />
                </svg>
                {renderHandles()}
              </div>
            );
          }

          // 2. Embedded Picture (with exact OOXML srcRect crop support!)
          if (el.type === 'image' && el.imageUrl) {
            const crop = el.imageCrop;
            let imgStyle: React.CSSProperties;
            const imgRadius =
              el.shapeKind === 'ellipse'
                ? '50%'
                : el.borderRadius
                  ? `${el.borderRadius}px`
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
                key={el.id}
                title={shapeLinkTitle}
                className={`slide-el-node el-image ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''}`}
                style={{
                  left: `${el.x}px`,
                  top: `${el.y}px`,
                  width: `${el.w}px`,
                  height: `${el.h}px`,
                  backgroundColor: el.bgColor,
                  overflow: 'hidden',
                  borderRadius: imgRadius,
                  border: el.borderColor
                    ? `${el.borderWidth ?? 1}px ${el.borderDash ?? 'solid'} ${el.borderColor}`
                    : undefined,
                  boxShadow: el.shadow,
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
                    borderRadius: imgRadius,
                  }}
                >
                  <img src={el.imageUrl} alt="" draggable={false} style={imgStyle} />
                </div>
                {renderHandles()}
              </div>
            );
          }

          // 3. Native PowerPoint DrawingML Chart (crisp SVG)
          if (el.type === 'chart' && el.chart) {
            return (
              <div
                key={el.id}
                className={`slide-el-node el-chart ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''}`}
                style={{
                  left: `${el.x}px`,
                  top: `${el.y}px`,
                  width: `${el.w}px`,
                  height: `${el.h}px`,
                  border: el.borderColor ? `1px solid ${el.borderColor}` : undefined,
                  boxShadow: el.shadow,
                  transform: transforms.length > 0 ? transforms.join(' ') : undefined,
                  pointerEvents: interactive && !isMaster ? 'auto' : 'none',
                }}
                {...commonEvents}
              >
                <SlideChartRenderer chart={el.chart} w={el.w} h={el.h} />
                {renderHandles()}
              </div>
            );
          }

          // 4. Native Styled PowerPoint Table (exact per-side borders & margins)
          if (el.type === 'table' && el.table) {
            const totalColW = el.table.colWidths.reduce((a, b) => a + b, 0) || 1;
            return (
              <div
                key={el.id}
                className={`slide-el-node el-table ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''}`}
                style={{
                  left: `${el.x}px`,
                  top: `${el.y}px`,
                  width: `${el.w}px`,
                  height: `${el.h}px`,
                  boxShadow: el.shadow,
                  transform: transforms.length > 0 ? transforms.join(' ') : undefined,
                  pointerEvents: interactive && !isMaster ? 'auto' : 'none',
                }}
                {...commonEvents}
              >
                <table className="slide-native-table">
                  {el.table.colWidths.length > 0 && (
                    <colgroup>
                      {el.table.colWidths.map((cw, idx) => (
                        <col key={idx} style={{ width: `${(cw / totalColW) * 100}%` }} />
                      ))}
                    </colgroup>
                  )}
                  <tbody>
                    {el.table.rows.map((row, rIdx) => (
                      <tr
                        key={rIdx}
                        style={{
                          height: el.table?.rowHeights[rIdx]
                            ? `${el.table.rowHeights[rIdx]}px`
                            : undefined,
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
                          return (
                            <td
                              key={cIdx}
                              colSpan={cell.colSpan}
                              rowSpan={cell.rowSpan}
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
                              {cell.paragraphs && cell.paragraphs.length > 0 ? (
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

          // 5. Polygon & Custom Vector Shapes (hexagon, chevron, arrows, diamonds, triangles, custGeom)
          const isCustomPath = el.shapeKind === 'custom' && Boolean(el.customSvgPath && el.customSvgViewBox);
          const isPolygon = Boolean(el.shapeKind && POLYGON_SHAPES.has(el.shapeKind));
          const isSvgShape = isPolygon || isCustomPath;

          // 6. Standard Shape / Card / Text / Title
          const pad = el.padding
            ? `${el.padding[0]}px ${el.padding[1]}px ${el.padding[2]}px ${el.padding[3]}px`
            : el.type === 'card'
              ? '10px 14px'
              : el.bgColor || el.bgGradient || el.borderColor
                ? '4px 8px'
                : '2px 4px';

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
            !(textDrafts && draftKey in textDrafts) &&
            el.paragraphs &&
            el.paragraphs.length > 0;

          const strokeW = el.borderColor ? (el.borderWidth ?? 1) : 0;

          return (
            <div
              key={el.id}
              title={shapeLinkTitle}
              className={`slide-el-node ${interactive && !isMaster ? 'is-interactive' : ''} ${isSelected ? 'is-selected' : ''} ${isEditing ? 'is-editing' : ''}`}
              style={{
                left: `${el.x}px`,
                top: `${el.y}px`,
                width: `${el.w}px`,
                height: `${el.h}px`,
                backgroundColor: isSvgShape ? 'transparent' : el.bgColor ?? 'transparent',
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
              {isPolygon && el.shapeKind && (
                <svg
                  className="slide-polygon-bg"
                  width={el.w}
                  height={el.h}
                  viewBox={`0 0 ${Math.max(1, el.w)} ${Math.max(1, el.h)}`}
                  style={{ overflow: 'visible' }}
                >
                  <polygon
                    points={getPolygonPointsPx(el.shapeKind, el.w, el.h, strokeW / 2)}
                    fill={el.bgColor ?? 'transparent'}
                    stroke={el.borderColor ?? 'none'}
                    strokeWidth={strokeW}
                    strokeLinejoin="miter"
                  />
                </svg>
              )}

              {isCustomPath && el.customSvgPath && el.customSvgViewBox && (
                <svg
                  className="slide-polygon-bg"
                  viewBox={`0 0 ${el.customSvgViewBox[0]} ${el.customSvgViewBox[1]}`}
                  preserveAspectRatio="none"
                >
                  <path
                    d={el.customSvgPath}
                    fill={el.bgColor ?? 'transparent'}
                    stroke={el.borderColor ?? 'none'}
                    strokeWidth={strokeW}
                    vectorEffect="non-scaling-stroke"
                  />
                </svg>
              )}

              {isEditing ? (
                <InlineTextEditor
                  value={displayText}
                  el={el}
                  onChange={(val) => onTextChange?.(page.id, el, val)}
                  onEndEdit={() => onEndEdit?.()}
                />
              ) : useRichParagraphs ? (
                <div
                  className="slide-rich-text"
                  style={{
                    ...(el.noWrap ? { whiteSpace: 'nowrap' } : {}),
                    writingMode: el.textOrientation === 'horizontal' ? undefined : el.textOrientation,
                    textOrientation: el.textOrientation === 'horizontal' ? undefined : 'mixed',
                  }}
                >
                  {renderRichParagraphs(
                    el.paragraphs!,
                    el.textColor ?? '#0F172A',
                    el.fontSize ?? 14,
                    { presentMode, onJumpToSlide },
                  )}
                </div>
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
                    lineHeight: 1.22,
                    whiteSpace: el.noWrap ? 'nowrap' : 'pre-wrap',
                    writingMode: el.textOrientation === 'horizontal' ? undefined : el.textOrientation,
                    textOrientation: el.textOrientation === 'horizontal' ? undefined : 'mixed',
                  }}
                >
                  {displayText}
                </div>
              ) : null}

              {renderHandles()}
            </div>
          );
        })}
      </div>
    </div>
  );
}

export const SlideSurface = memo(SlideSurfaceImpl);
