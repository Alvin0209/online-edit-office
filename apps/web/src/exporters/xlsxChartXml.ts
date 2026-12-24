import {
  colIndexToLetters,
  parseA1Range,
  resolveSheetFromSnapshot,
  type SheetChartConfig,
  type SheetSnapshotView,
  type WorkbookSnapshotView,
} from '@online-office/shared-schema';
import { CHART_PALETTES, resolveChartDataset, toNumericCell, type ResolvedChartSeries } from '../components/sheetChartData';

export const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006';
export const relationshipNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function escapeXml(text: string): string {
  return text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

type Range = ReturnType<typeof parseA1Range> & { sheet: SheetSnapshotView };
type Data = { ref: string; values: unknown[]; count: number };
type Series = ResolvedChartSeries & { index: number; data: Data; header?: Data };

function source(snapshot: WorkbookSnapshotView, chart: SheetChartConfig, ref: string, hint: number): Range {
  const range = parseA1Range(ref, hint);
  const sheet = range.sheetName ? resolveSheetFromSnapshot(snapshot, range.sheetName) : snapshot.sheets[chart.sheetId];
  if (!sheet || !Number.isInteger(range.endCol) || range.endCol >= 16384 || range.endRow >= 1048576) {
    throw new Error('无效的图表数据范围');
  }
  return { ...range, sheet };
}

// Preserve the entire worksheet reference even for ranges larger than the on-screen preview.
// Very long ranges can omit their optional caches. Excel populates them from the cells.
function vector(range: Range, skipHeader = false, headerOnly = false): Data {
  const { sheet, startRow, startCol, endRow, endCol } = range;
  const vertical = endRow - startRow >= endCol - startCol;
  const r = startRow + Number(skipHeader && vertical);
  const c = startCol + Number(skipHeader && !vertical);
  const lastRow = headerOnly || !vertical ? r : endRow;
  const lastCol = headerOnly || vertical ? c : endCol;
  const address = (row: number, col: number) => '$' + colIndexToLetters(col) + '$' + (row + 1);
  const count = lastRow - r + lastCol - c + 1;
  if (count <= 0) throw new Error('空图表范围');
  // ExcelJS limits worksheet names to 31 UTF-16 code units in the file.
  const ref = "'" + (sheet.name || '工作表').slice(0, 31).replace(/'/g, "''") + "'!" + address(r, c)
    + (count > 1 ? ':' + address(lastRow, lastCol) : '');
  const values: unknown[] = [];
  if (count <= 10000) {
    for (let i = 0; i < count; i++) {
      const cell = sheet.cellData[r + (vertical ? i : 0)]?.[c + (vertical ? 0 : i)];
      const body = cell?.p?.body as { dataStream?: string } | undefined;
      values.push(cell?.v ?? body?.dataStream?.trimEnd());
    }
  }
  return { ref, count, values };
}

function bind(snapshot: WorkbookSnapshotView, chart: SheetChartConfig) {
  const dataset = resolveChartDataset(snapshot, chart);
  const explicit = !!chart.series?.length;
  const block = !explicit && chart.dataRange ? source(snapshot, chart, chart.dataRange, 300) : undefined;
  if (!dataset.series.length || (!explicit && !block)) throw new Error('缺少图表数据源');
  const single = block && block.startCol === block.endCol;
  const series: Series[] = dataset.series.map((spec, index) => {
    const item = chart.series?.[index];
    let range: Range;
    if (item) {
      range = source(snapshot, chart, item.valuesRange, 500);
    } else if (block) {
      const col = block.startCol + (single ? 0 : index + 1);
      range = { ...block, startCol: col, endCol: col };
    } else {
      throw new Error('无效的图表系列');
    }
    const data = vector(range, spec.hasHeader);
    let header: Data | undefined;
    if (!item?.name && spec.hasHeader) header = vector(range, false, true);
    if (block && !single && !spec.hasHeader && range.startRow > 0) {
      const above = vector({ ...range, startRow: range.startRow - 1 }, false, true);
      if (above.values[0] && String(above.values[0]).trim() === spec.name) header = above;
    }
    return { ...spec, index, data, header };
  });
  let categories: Data | undefined;
  if (explicit && chart.categoriesRange) {
    // Compare actual lengths. The preview samples at most 120 points and can
    // otherwise mistake the first label for a header in a longer range.
    const range = source(snapshot, chart, chart.categoriesRange, 500);
    const length = Math.max(range.endRow - range.startRow, range.endCol - range.startCol) + 1;
    categories = vector(range, length === Math.max(...series.map(s => s.data.count)) + 1);
  } else if (block && !single) {
    categories = vector({ ...block, endCol: block.startCol }, dataset.categoriesHaveHeader);
  }
  return { series, categories };
}

function reference(data: Data, numeric: boolean, percent = false): string {
  const kind = numeric ? 'num' : 'str';
  const formula = '<c:f>' + escapeXml(data.ref) + '</c:f>';
  const points = data.values.map((raw, i) => {
    const value = numeric ? toNumericCell(raw) : raw;
    if (value == null || value === '') return '';
    return `<c:pt idx="${i}"><c:v>${escapeXml(String(value))}</c:v></c:pt>`;
  }).join('');
  const format = numeric ? `<c:formatCode>${percent ? '0.00%' : 'General'}</c:formatCode>` : '';
  const cache = data.values.length
    ? `<c:${kind}Cache>${format}<c:ptCount val="${data.count}"/>${points}</c:${kind}Cache>` : '';
  return `<c:${kind}Ref>${formula}${cache}</c:${kind}Ref>`;
}

function fill(color: string): string {
  const hex = /^#?[0-9a-f]{6}$/i.test(color) ? color.replace('#', '').toUpperCase() : '2563EB';
  return `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
}

type PlotType = Exclude<SheetChartConfig['chartType'], 'combo'>;
function seriesXml(s: Series, kind: PlotType, chart: SheetChartConfig, categories?: Data): string {
  const name = s.header ? reference(s.header, false) : `<c:v>${escapeXml(s.name)}</c:v>`;
  const prefix = `<c:ser><c:idx val="${s.index}"/><c:order val="${s.index}"/><c:tx>${name}</c:tx>`;
  const color = fill(s.color);
  const marker = `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${color}</c:spPr></c:marker>`;
  const values = reference(s.data, true, s.isPercent);
  if (kind === 'scatter') {
    const numericX = categories && (!categories.values.length || categories.values.some(v => toNumericCell(v) != null));
    const x = numericX ? `<c:xVal>${reference(categories, true)}</c:xVal>` : '';
    return prefix + '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' + marker + x + `<c:yVal>${values}</c:yVal></c:ser>`;
  }
  let style = `<c:spPr>${color}</c:spPr>`;
  if (kind === 'line') style = `<c:spPr><a:ln w="28575">${color}</a:ln></c:spPr>` + marker;
  if (kind === 'pie' || kind === 'doughnut') {
    const palette = CHART_PALETTES[chart.palette ?? 'business'] ?? CHART_PALETTES.business;
    style = s.data.values.slice(0, 256).map((_, i) =>
      `<c:dPt><c:idx val="${i}"/><c:spPr>${fill(palette[i % palette.length])}</c:spPr></c:dPt>`).join('');
  }
  const cat = categories ? `<c:cat>${reference(categories, false)}</c:cat>` : '';
  const smooth = kind === 'line' ? `<c:smooth val="${chart.smooth ? 1 : 0}"/>` : '';
  return prefix + style + cat + `<c:val>${values}</c:val>${smooth}</c:ser>`;
}

function axisIds(secondary: boolean) {
  return secondary ? '<c:axId val="30"/><c:axId val="40"/>' : '<c:axId val="10"/><c:axId val="20"/>';
}

function axes(secondary: boolean, horizontal: boolean, scatter: boolean, percent: boolean): string {
  const [x, y] = secondary ? [30, 40] : [10, 20];
  const scale = '<c:scaling><c:orientation val="minMax"/></c:scaling>';
  const xType = scatter ? 'valAx' : 'catAx';
  const xPosition = horizontal ? 'l' : secondary ? 't' : 'b';
  const yPosition = horizontal ? 'b' : secondary ? 'r' : 'l';
  const cat = `<c:${xType}><c:axId val="${x}"/>${scale}<c:delete val="${secondary ? 1 : 0}"/>`
    + `<c:axPos val="${xPosition}"/><c:tickLblPos val="${secondary ? 'none' : 'low'}"/>`
    + `<c:crossAx val="${y}"/><c:crosses val="autoZero"/></c:${xType}>`;
  return cat + `<c:valAx><c:axId val="${y}"/>${scale}<c:axPos val="${yPosition}"/>`
    + (secondary ? '' : '<c:majorGridlines/>')
    + `<c:numFmt formatCode="${percent ? '0.##%' : '#,##0.##'}" sourceLinked="0"/>`
    + `<c:crossAx val="${x}"/><c:crosses val="${secondary ? 'max' : 'autoZero'}"/>`
    + (scatter ? '' : '<c:crossBetween val="between"/>') + '</c:valAx>';
}

function plotXml(chart: SheetChartConfig, series: Series[], categories?: Data): string {
  const kind = chart.chartType;
  const pie = kind === 'pie' || kind === 'doughnut';
  const labels = chart.showDataLabels
    ? `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${pie ? 0 : 1}"/><c:showCatName val="0"/>`
      + `<c:showSerName val="0"/><c:showPercent val="${pie ? 1 : 0}"/></c:dLbls>` : '';
  if (pie) {
    // The editor draws the first series as one ring, even for multi-column tables.
    return `<c:${kind}Chart><c:varyColors val="1"/>` + seriesXml(series[0], kind, chart, categories)
      + labels + '<c:firstSliceAng val="270"/>' + (kind === 'doughnut' ? '<c:holeSize val="56"/>' : '')
      + `</c:${kind}Chart>`;
  }
  const combo = kind === 'combo';
  const primary = series.some(s => s.yAxis === 'left');
  let plots = '';
  let scales = '';
  for (const secondary of [false, true]) {
    const group = series.filter(s => (combo && primary && s.yAxis === 'right') === secondary);
    if (!group.length) continue;
    const ids = axisIds(secondary);
    const types: PlotType[] = combo ? ['column', 'line'] : [kind];
    for (const type of types) {
      const selected = group.filter(s => !combo || s.seriesType === type);
      if (!selected.length) continue;
      const items = selected.map(s => seriesXml(s, type, chart, categories)).join('') + labels;
      if (type === 'scatter') {
        plots += `<c:scatterChart><c:scatterStyle val="marker"/>${items}${ids}</c:scatterChart>`;
      } else if (type === 'area' || type === 'line') {
        plots += `<c:${type}Chart><c:grouping val="standard"/>${items}${ids}</c:${type}Chart>`;
      } else {
        const stacked = type === 'stacked_column';
        plots += `<c:barChart><c:barDir val="${type === 'bar' ? 'bar' : 'col'}"/>`
          + `<c:grouping val="${stacked ? 'stacked' : 'clustered'}"/>${items}`
          + `<c:gapWidth val="70"/><c:overlap val="${stacked ? 100 : 0}"/>${ids}</c:barChart>`;
      }
    }
    scales += axes(secondary, kind === 'bar', kind === 'scatter', group.every(s => s.isPercent));
  }
  return plots + scales;
}

export function nativeChartXml(snapshot: WorkbookSnapshotView, chart: SheetChartConfig): string {
  const { series, categories } = bind(snapshot, chart);
  const lines = [chart.title, chart.subtitle].map((line, i) => line
    ? `<a:p><a:r><a:rPr lang="zh-CN" sz="${i ? 1000 : 1300}" b="${i ? 0 : 1}"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>` : '').join('');
  const title = lines ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${lines}</c:rich></c:tx><c:overlay val="0"/></c:title>` : '';
  const position = chart.legendPosition === 'right' ? 'r' : chart.legendPosition === 'top' ? 't' : 'b';
  const legend = chart.showLegend === false ? '' : `<c:legend><c:legendPos val="${position}"/><c:overlay val="0"/></c:legend>`;
  return xmlDeclaration + `<c:chartSpace xmlns:c="${drawingNs}/chart" xmlns:a="${drawingNs}/main" xmlns:r="${relationshipNs}">`
    + `<c:date1904 val="${snapshot.dateSystem === 'date1904' ? 1 : 0}"/><c:lang val="zh-CN"/><c:chart>${title}`
    + `<c:plotArea><c:layout/>${plotXml(chart, series, categories)}</c:plotArea>${legend}`
    + '<c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>';
}
