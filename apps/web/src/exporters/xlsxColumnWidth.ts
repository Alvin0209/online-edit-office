import { numfmt } from '@univerjs/core';
import type { Cell, Worksheet } from 'exceljs';

const MAX_FIT_WIDTH = 48;

function numericDisplay(cell: Cell): string {
  // ExcelJS omits a zero formula result from cell.value, but retains it in cell.result.
  const value = cell.result ?? cell.value;
  const pattern = cell.numFmt || 'General';
  const general = pattern === 'General';
  let number: number | Date;
  if (typeof value === 'number' && Number.isFinite(value)) {
    if (general && Number.isInteger(value) && Math.abs(value) < 1e11) return String(value);
    number = value;
  } else if (value instanceof Date) {
    number = value;
  } else if (!general && value && typeof value === 'object' && ('formula' in value || 'sharedFormula' in value)) {
    // A formula awaiting recalculation has no display string yet. Reserve space only
    // for explicit numeric/date formats, without writing a guessed result to the file.
    try {
      if (numfmt.isDateFormat(pattern)) number = 45657.75;
      else if (numfmt.isPercentFormat(pattern)) number = -1.2345;
      else if (/[0#?]/.test(pattern)) number = -123456789.01;
      else return '';
    } catch {
      return '';
    }
  } else {
    return '';
  }

  try {
    return numfmt.format(general && number instanceof Date ? 'yyyy-mm-dd' : pattern, number, {
      locale: 'zh-CN',
      skipChar: ' ',
      fillChar: false,
    });
  } catch {
    return String(number);
  }
}

/** Expand only undersized numeric columns. Excel column widths are in default-font digit units. */
export function fitNumericColumnWidths(ws: Worksheet): void {
  const defaultWidth = ws.properties.defaultColWidth ?? 8.43;
  // Walk populated cells only, never the rectangular used range (often very sparse).
  ws.eachRow((row) => {
    if (row.hidden) return;
    row.eachCell((cell, index) => {
      if (cell.isMerged || cell.alignment?.shrinkToFit || cell.alignment?.textRotation === 'vertical') return;
      const column = ws.getColumn(index);
      const width = column.width ?? defaultWidth;
      if (column.hidden || width <= 0 || width >= MAX_FIT_WIDTH) return;
      const text = numericDisplay(cell);
      if (!text) return;

      // Reserve extra room for wide currency/unit glyphs, font substitution and cell padding.
      let units = 0;
      for (const char of text) units += char.charCodeAt(0) > 255 ? 2 : 1;
      const scale = ((cell.font?.size || 11) / 11) * (cell.font?.bold ? 1.15 : 1.05);
      const padding = 1.5 + (cell.alignment?.indent ?? 0) * 3;
      const needed = Math.min(MAX_FIT_WIDTH, Math.ceil(units * scale + padding));
      if (needed > width) column.width = needed;
    });
  });
}
