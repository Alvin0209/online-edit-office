import {
  type SheetChartConfig,
  type SheetChartPalette,
  type WorkbookSnapshotView,
  colIndexToLetters,
  parseA1Range,
  resolveSheetFromSnapshot,
} from '@online-office/shared-schema';

export const CHART_PALETTES: Record<SheetChartPalette, string[]> = {
  business: ['#2563EB', '#0EA5E9', '#10B981', '#F59E0B', '#8B5CF6', '#EC4899', '#14B8A6', '#64748B'],
  ocean: ['#0369A1', '#0284C7', '#06B6D4', '#0D9488', '#38BDF8', '#22D3EE', '#6366F1', '#1D4ED8'],
  emerald: ['#059669', '#10B981', '#34D399', '#0EA5E9', '#84CC16', '#14B8A6', '#F59E0B', '#047857'],
  warm: ['#EA580C', '#F59E0B', '#E11D48', '#D97706', '#FB7185', '#7C3AED', '#2563EB', '#10B981'],
  vivid: ['#4F46E5', '#EC4899', '#06B6D4', '#F59E0B', '#10B981', '#8B5CF6', '#EF4444', '#14B8A6'],
};

export interface ResolvedChartSeries {
  name: string;
  color: string;
  values: number[];
  seriesType: 'column' | 'line';
  yAxis: 'left' | 'right';
  isPercent: boolean;
  /** Header consumed by the preview. Keep the full data range linked in XLSX. */
  hasHeader?: boolean;
}

export interface ResolvedChartDataset {
  categories: string[];
  /** Parsed numeric values parallel to `categories` (null where non-numeric); used by scatter plots for true numeric X scales. */
  numericCategories?: Array<number | null>;
  series: ResolvedChartSeries[];
  hasNonZeroData: boolean;
  categoriesHaveHeader?: boolean;
}

export type LiveCellReader = (sheetId: string, row: number, col: number) => unknown;

export function toNumericCell(raw: unknown): number | null {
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

type ChartCell = { raw: unknown; numFmt?: string; formula?: string };

function readEffectiveCellValue(
  wb: WorkbookSnapshotView,
  sheetId: string,
  row: number,
  col: number,
  liveReader?: LiveCellReader,
): ChartCell {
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
        return { raw: liveVal, numFmt, formula: yCell?.f };
      }
    } catch {
      // fall through to Y.Doc
    }
  }
  if (yCell?.v !== undefined && yCell?.v !== null) {
    return { raw: yCell.v, numFmt, formula: yCell.f };
  }
  if (yCell?.p && typeof yCell.p === 'object') {
    const stream = (yCell.p as { body?: { dataStream?: string } }).body?.dataStream;
    if (typeof stream === 'string') {
      return { raw: stream.replace(/\r?\n+$/g, '').trim(), numFmt };
    }
  }
  return { raw: null, numFmt, formula: yCell?.f };
}

function read1DRange(
  wb: WorkbookSnapshotView,
  defaultSheetId: string,
  rangeStr: string,
  liveReader?: LiveCellReader,
): Array<ChartCell> {
  try {
    const parsed = parseA1Range(rangeStr, 500);
    const sheet = parsed.sheetName
      ? resolveSheetFromSnapshot(wb, parsed.sheetName)
      : wb.sheets[defaultSheetId] ?? resolveSheetFromSnapshot(wb);
    const out: Array<ChartCell> = [];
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
    let numericCategories: Array<number | null> = [];
    if (chart.categoriesRange) {
      const catCells = read1DRange(wb, chart.sheetId, chart.categoriesRange, liveReader);
      categories = catCells.map((c, idx) =>
        c.raw !== null && c.raw !== undefined && String(c.raw).trim() !== ''
          ? String(c.raw).trim()
          : `项 ${idx + 1}`,
      );
      numericCategories = catCells.map((c) => toNumericCell(c.raw));
    }

    const series: ResolvedChartSeries[] = chart.series.map((spec, idx) => {
      const cells = read1DRange(wb, chart.sheetId, spec.valuesRange, liveReader);
      let values = cells.map((c) => toNumericCell(c.raw) ?? 0);
      let seriesName = spec.name;
      // If first cell in range is a text header and the rest are numbers, peel it off as series name
      const hasHeader =
        cells.length >= 2 &&
        toNumericCell(cells[0].raw) === null &&
        typeof cells[0].raw === 'string' &&
        cells[0].raw.trim() !== '' &&
        !cells[0].formula;
      if (hasHeader) {
        if (!seriesName) seriesName = String(cells[0].raw).trim();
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
        hasHeader,
        color: spec.color || colors[idx % colors.length],
        values,
        seriesType: spec.seriesType ?? (isLastCombo || (chart.chartType === 'combo' && isPercent) ? 'line' : chart.chartType === 'line' || chart.chartType === 'area' ? 'line' : 'column'),
        yAxis: spec.yAxis ?? (isLastCombo || (chart.chartType === 'combo' && isPercent) ? 'right' : 'left'),
        isPercent,
      };
    });

    const maxLen = Math.max(...series.map((s) => s.values.length), 0);
    const categoriesHaveHeader = maxLen > 0 && categories.length === maxLen + 1;
    if (categories.length === 0) {
      categories = Array.from({ length: maxLen }, (_, i) => `项 ${i + 1}`);
      numericCategories = Array.from({ length: maxLen }, () => null);
    } else if (categories.length > maxLen && maxLen > 0) {
      // If categoriesRange included header cell while series peeled header, align from bottom
      if (categoriesHaveHeader) {
        categories = categories.slice(1);
        numericCategories = numericCategories.slice(1);
      } else {
        categories = categories.slice(0, maxLen);
        numericCategories = numericCategories.slice(0, maxLen);
      }
    }
    const hasNonZeroData = series.some((s) => s.values.some((v) => Math.abs(v) > 1e-12));
    return { categories, numericCategories, series, hasNonZeroData, categoriesHaveHeader };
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

    const matrix: Array<Array<ChartCell>> = [];
    for (let r = 0; r < rowCount; r++) {
      const rowCells: Array<ChartCell> = [];
      for (let c = 0; c < colCount; c++) {
        rowCells.push(readEffectiveCellValue(wb, sheet.id, parsed.startRow + r, parsed.startCol + c, liveReader));
      }
      matrix.push(rowCells);
    }

    // Single column: treat as 1 series with row indices as categories
    if (colCount === 1) {
      const firstIsHeader = rowCount >= 2 && !matrix[0][0].formula && toNumericCell(matrix[0][0].raw) === null && Boolean(matrix[0][0].raw);
      const startR = firstIsHeader ? 1 : 0;
      const name = firstIsHeader ? String(matrix[0][0].raw) : colIndexToLetters(parsed.startCol);
      const values = matrix.slice(startR).map((row) => toNumericCell(row[0].raw) ?? 0);
      const categories = values.map((_, i) => `第 ${i + 1} 项`);
      const isPercent = matrix.slice(startR).some((row) => Boolean(row[0].numFmt?.includes('%')));
      return {
        categories,
        series: [{ name, color: colors[0], values, seriesType: 'column', yAxis: 'left', isPercent, hasHeader: firstIsHeader }],
        hasNonZeroData: values.some((v) => Math.abs(v) > 1e-12),
      };
    }

    // Detect if row 0 is a header row (non-numeric strings in cols 1..colCount-1)
    let row0NumericCount = 0;
    let row0TextCount = 0;
    for (let c = 1; c < colCount; c++) {
      const raw = matrix[0][c].raw;
      if (matrix[0][c].formula || toNumericCell(raw) !== null) row0NumericCount++;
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
    const numericCategories: Array<number | null> = [];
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
      numericCategories.push(toNumericCell(catRaw));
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
        hasHeader: hasHeaderRow,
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
    return { categories, numericCategories, series, hasNonZeroData, categoriesHaveHeader: hasHeaderRow };
  } catch {
    return { categories: [], series: [], hasNonZeroData: false };
  }
}
