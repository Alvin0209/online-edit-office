import { colIndexToLetters, type SheetCellData, type WorkbookSnapshotView } from '@online-office/shared-schema';
import ExcelJS from 'exceljs';
import { applyWorksheetMerges, excelFormulaValue } from './xlsxCells';
import { writeXlsxWithCharts } from './xlsxCharts';
import { fitNumericColumnWidths } from './xlsxColumnWidth';

type ExcelColorValue = { argb: string };

function toExcelArgb(value: unknown): string | undefined {
  const raw = typeof value === 'string' ? value : (value as { rgb?: unknown } | undefined)?.rgb;
  if (typeof raw !== 'string') return undefined;
  const clean = raw.trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{8}$/.test(clean)) return clean;
  if (/^[0-9A-F]{6}$/.test(clean)) return `FF${clean}`;
  return undefined;
}

function toExcelColor(value: unknown): ExcelColorValue | undefined {
  const argb = toExcelArgb(value);
  return argb ? { argb } : undefined;
}

function univerStyleToExcel(style: Record<string, any> | undefined): Record<string, any> {
  if (!style) return {};
  const out: Record<string, any> = {};
  if (style.ff || style.fs || style.bl || style.it || style.st || style.ul || style.cl || style.va) {
    const font: Record<string, any> = {};
    if (style.ff) font.name = style.ff;
    if (style.fs !== undefined) font.size = Number(style.fs);
    if (style.bl !== undefined) font.bold = Boolean(style.bl);
    if (style.it !== undefined) font.italic = Boolean(style.it);
    if (style.st !== undefined) font.strike = Boolean(style.st?.s ?? style.st);
    if (style.ul !== undefined) {
      const ulType = Number(style.ul?.t ?? 1);
      const underline = ulType === 10 || ulType === 19 || ulType === 2 ? 'double' : 'single';
      font.underline = style.ul?.s === 0 ? false : underline;
    }
    if (style.va === 2) font.vertAlign = 'subscript';
    if (style.va === 3) font.vertAlign = 'superscript';
    const color = toExcelColor(style.cl);
    if (color) font.color = color;
    out.font = font;
  }
  if (style.bg) {
    const color = toExcelColor(style.bg);
    if (color) out.fill = { type: 'pattern', pattern: 'solid', fgColor: color };
  }
  if (style.bd) {
    const border: Record<string, any> = {};
    const sideName: Record<string, string> = { t: 'top', r: 'right', b: 'bottom', l: 'left' };
    const borderName: Record<number, string> = {
      1: 'thin', 2: 'hair', 3: 'dotted', 4: 'dashed', 5: 'dashDot', 6: 'dashDotDot',
      7: 'double', 8: 'medium', 9: 'mediumDashed', 10: 'mediumDashDot', 11: 'mediumDashDotDot',
      12: 'slantDashDot', 13: 'thick',
    };
    for (const [key, name] of Object.entries(sideName)) {
      const side = style.bd[key];
      if (!side || Number(side.s) === 0) continue;
      border[name] = {
        style: borderName[Number(side.s)] ?? 'thin',
        ...(toExcelColor(side.cl) ? { color: toExcelColor(side.cl) } : {}),
      };
    }
    const diagDown = style.bd.tl_br;
    const diagUp = style.bd.bl_tr;
    if ((diagDown && Number(diagDown.s) !== 0) || (diagUp && Number(diagUp.s) !== 0)) {
      const activeDiag = diagDown && Number(diagDown.s) !== 0 ? diagDown : diagUp;
      border.diagonal = {
        down: Boolean(diagDown && Number(diagDown.s) !== 0),
        up: Boolean(diagUp && Number(diagUp.s) !== 0),
        style: borderName[Number(activeDiag.s)] ?? 'thin',
        ...(toExcelColor(activeDiag.cl) ? { color: toExcelColor(activeDiag.cl) } : {}),
      };
    }
    if (Object.keys(border).length > 0) out.border = border;
  }
  if (style.ht || style.vt || style.tb || style.stf || style.tr || style.pd) {
    const alignment: Record<string, any> = {};
    const horizontal: Record<number, string> = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 6: 'distributed' };
    const vertical: Record<number, string> = { 1: 'top', 2: 'middle', 3: 'bottom' };
    if (horizontal[Number(style.ht)]) alignment.horizontal = horizontal[Number(style.ht)];
    if (vertical[Number(style.vt)]) alignment.vertical = vertical[Number(style.vt)];
    if (style.tb === 3) alignment.wrapText = true;
    if (style.stf === 1) alignment.shrinkToFit = true;
    if (style.tr?.v === 1) alignment.textRotation = 'vertical';
    else if (style.tr?.a !== undefined) alignment.textRotation = Number(style.tr.a);
    if (style.pd?.l !== undefined) alignment.indent = Math.max(0, Math.round(Number(style.pd.l) / 12));
    if (Object.keys(alignment).length > 0) out.alignment = alignment;
  }
  if (style.n?.pattern) out.numFmt = style.n.pattern;
  return out;
}

function excelColumnRef(index: number): string {
  return colIndexToLetters(index);
}

function excelRangeRef(range: any): string {
  return `${excelColumnRef(Number(range.startColumn))}${Number(range.startRow) + 1}:${excelColumnRef(Number(range.endColumn))}${Number(range.endRow) + 1}`;
}

function excelAbsoluteRangeRef(range: any): string {
  return `$${excelColumnRef(Number(range.startColumn))}$${Number(range.startRow) + 1}:$${excelColumnRef(Number(range.endColumn))}$${Number(range.endRow) + 1}`;
}

function excelTopLeftRef(range: any): string {
  return `${excelColumnRef(Number(range.startColumn))}${Number(range.startRow) + 1}`;
}

/**
 * Converts Univer rich-text `cell.p` into a clean ExcelJS cell value:
 *  - ALWAYS preserves `{ text, hyperlink, tooltip? }` whenever a hyperlink is present
 *    (even when the cell also carries blue/underline textRuns!)
 *  - Plain string when no textRuns & no hyperlink
 *  - `{ richText: [...] }` preserving ALL unstyled gaps between textRuns
 */
function richCellValue(cell: SheetCellData): any | undefined {
  const doc = cell.p as any;
  const body = doc?.body;
  const stream = typeof body?.dataStream === 'string' ? body.dataStream : '';
  const plain = stream.replace(/\r\n?$/, '').replace(/\r/g, '\n');
  if (!plain) return undefined;

  const ranges = Array.isArray(body?.customRanges) ? body.customRanges : [];
  const hyperlinkProps = ranges.find((range: any) => range?.properties?.url)?.properties as
    | { url?: string; tooltip?: string }
    | undefined;
  const hyperlink = typeof hyperlinkProps?.url === 'string' && hyperlinkProps.url ? hyperlinkProps.url : undefined;
  const tooltip = typeof hyperlinkProps?.tooltip === 'string' && hyperlinkProps.tooltip ? hyperlinkProps.tooltip : undefined;

  if (hyperlink) {
    return { text: plain, hyperlink, ...(tooltip ? { tooltip } : {}) };
  }

  const textRuns = Array.isArray(body?.textRuns)
    ? [...body.textRuns].sort((a, b) => Number(a?.st ?? 0) - Number(b?.st ?? 0))
    : [];

  if (textRuns.length === 0) {
    return plain;
  }

  const richText: Array<Record<string, any>> = [];
  let cursor = 0;
  for (const run of textRuns) {
    const start = Math.max(cursor, Math.min(plain.length, Number(run.st ?? 0)));
    const end = Math.max(start, Math.min(plain.length, Number(run.ed ?? start)));
    if (start > cursor) {
      richText.push({ text: plain.slice(cursor, start) });
    }
    if (end > start) {
      const ts = run.ts ?? {};
      const font = univerStyleToExcel(ts).font ?? {};
      richText.push({
        text: plain.slice(start, end),
        ...(Object.keys(font).length > 0 ? { font } : {}),
      });
      cursor = end;
    }
  }
  if (cursor < plain.length) {
    richText.push({ text: plain.slice(cursor) });
  }
  if (richText.length === 0) return plain;
  return { richText };
}

function coerceExportCellScalar(cell: SheetCellData): string | number | boolean | null {
  if (cell.t === 3) {
    return cell.v === true || cell.v === 1 || cell.v === 'TRUE' || cell.v === 'true';
  }
  if (cell.t === 2 && typeof cell.v === 'string' && cell.v.trim() && Number.isFinite(Number(cell.v))) {
    return Number(cell.v);
  }
  if (typeof cell.v === 'boolean' || typeof cell.v === 'number' || typeof cell.v === 'string') {
    return cell.v;
  }
  return null;
}

const PRIMITIVE_ICON_SETS = new Set([
  '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs',
  '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating',
  '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters',
]);

function applyConditionalFormattingResource(ws: any, resource: any): void {
  if (!resource || typeof ws.addConditionalFormatting !== 'function') return;
  for (const item of Array.isArray(resource) ? resource : []) {
    const ranges = Array.isArray(item?.ranges) ? item.ranges : [];
    const ref = ranges.map(excelRangeRef).join(' ');
    const rule = item?.rule;
    if (!ref || !rule) continue;
    const style = univerStyleToExcel(rule.style);
    const primaryRange = ranges[0];
    const tlCell = excelTopLeftRef(primaryRange);
    const absRange = excelAbsoluteRangeRef(primaryRange);

    let mapped: any;
    if (rule.type === 'colorScale') {
      const cfg = Array.isArray(rule.config) ? rule.config : [];
      if (cfg.length >= 2) {
        mapped = {
          type: 'colorScale',
          cfvo: cfg.map((entry: any) => ({
            type: entry.value?.type ?? 'num',
            ...(entry.value?.value !== undefined ? { value: entry.value.value } : {}),
          })),
          color: cfg.map((entry: any) => toExcelColor(entry.color) ?? { argb: 'FFFFFFFF' }),
        };
      }
    } else if (rule.type === 'dataBar') {
      const minCfg = rule.config?.min;
      const maxCfg = rule.config?.max;
      const toCfvo = (v: any, fallbackType: 'min' | 'max') => {
        if (!v || !v.type) return { type: fallbackType };
        const t =
          v.type === 'min' ||
          v.type === 'max' ||
          v.type === 'num' ||
          v.type === 'percent' ||
          v.type === 'percentile' ||
          v.type === 'formula'
            ? v.type
            : fallbackType;
        return t === 'min' || t === 'max'
          ? { type: t }
          : { type: t, ...(v.value !== undefined ? { value: v.value } : {}) };
      };
      mapped = {
        type: 'dataBar',
        showValue: rule.isShowValue !== false,
        gradient: rule.config?.isGradient !== false,
        cfvo: [toCfvo(minCfg, 'min'), toCfvo(maxCfg, 'max')],
        ...(toExcelColor(rule.config?.positiveColor) ? { color: toExcelColor(rule.config?.positiveColor) } : {}),
      };
    } else if (rule.type === 'iconSet') {
      const cfg = Array.isArray(rule.config) ? rule.config : [];
      if (cfg.length >= 2) {
        const rawIconType = String(cfg[0]?.iconType ?? '3TrafficLights1');
        // Map extended-only icon names (3Stars/3Triangles/5Boxes) to primitive OOXML equivalents so ExcelJS renders valid <iconSet>
        const iconSet = PRIMITIVE_ICON_SETS.has(rawIconType)
          ? rawIconType
          : cfg.length === 5
            ? '5Rating'
            : cfg.length === 4
              ? '4Rating'
              : '3TrafficLights1';
        // Univer stores iconSet config highest-to-lowest; OOXML expects lowest-to-highest
        const cfvo = [...cfg].reverse().map((entry: any) => ({
          type: entry?.value?.type ?? 'percent',
          ...(entry?.value?.value !== undefined ? { value: Number(entry.value.value) } : {}),
        }));
        mapped = {
          type: 'iconSet',
          iconSet,
          showValue: rule.isShowValue !== false,
          cfvo,
        };
      }
    } else if (rule.type === 'highlightCell') {
      const sub = rule.subType;
      if (sub === 'number') {
        mapped = {
          type: 'cellIs',
          operator: rule.operator,
          formulae: Array.isArray(rule.value) ? rule.value : [rule.value],
        };
      } else if (sub === 'formula') {
        mapped = { type: 'expression', formulae: [String(rule.value ?? '').replace(/^=/, '')] };
      } else if (sub === 'rank') {
        mapped = {
          type: 'top10',
          rank: Math.max(1, Number(rule.value ?? 10)),
          percent: Boolean(rule.isPercent),
          bottom: Boolean(rule.isBottom),
        };
      } else if (sub === 'average') {
        mapped = {
          type: 'aboveAverage',
          aboveAverage: rule.operator !== 'lessThan' && rule.operator !== 'lessThanOrEqual',
        };
      } else if (sub === 'duplicateValues') {
        mapped = {
          type: 'expression',
          formulae: [`COUNTIF(${absRange},${tlCell})>1`],
        };
      } else if (sub === 'uniqueValues') {
        mapped = {
          type: 'expression',
          formulae: [`COUNTIF(${absRange},${tlCell})=1`],
        };
      } else if (sub === 'text') {
        const op = rule.operator;
        const textVal = String(rule.value ?? '');
        const esc = textVal.replace(/"/g, '""');
        if (op === 'beginsWith') {
          mapped = {
            type: 'containsText',
            operator: 'beginsWith',
            text: textVal,
            formulae: [`LEFT(${tlCell},${textVal.length})="${esc}"`],
          };
        } else if (op === 'endsWith') {
          mapped = {
            type: 'containsText',
            operator: 'endsWith',
            text: textVal,
            formulae: [`RIGHT(${tlCell},${textVal.length})="${esc}"`],
          };
        } else if (op === 'notContainsText') {
          mapped = {
            type: 'containsText',
            operator: 'notContains',
            text: textVal,
            formulae: [`ISERROR(SEARCH("${esc}",${tlCell}))`],
          };
        } else if (op === 'containsBlanks' || op === 'notContainsBlanks') {
          mapped = { type: 'containsText', operator: op };
        } else {
          mapped = { type: 'containsText', operator: 'containsText', text: textVal };
        }
      }
    }
    if (!mapped) continue;
    if (Object.keys(style).length > 0) mapped.style = style;
    ws.addConditionalFormatting({
      ref,
      rules: [{ priority: Number(item.priority ?? 1), stopIfTrue: Boolean(item.stopIfTrue), ...mapped }],
    });
  }
}

async function fetchImageAsBase64ForExcel(
  source: string,
): Promise<{ base64: string; extension: 'png' | 'jpeg' | 'gif' } | null> {
  if (!source) return null;
  try {
    if (source.startsWith('data:')) {
      const m = source.match(/^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i);
      if (!m) return null;
      const ext = m[1].toLowerCase() === 'jpg' ? 'jpeg' : (m[1].toLowerCase() as 'png' | 'jpeg' | 'gif');
      return { base64: m[2], extension: ext };
    }
    const res = await fetch(source);
    if (!res.ok) return null;
    const ct = (res.headers.get('content-type') || 'image/png').toLowerCase();
    const ext: 'png' | 'jpeg' | 'gif' = ct.includes('jpeg') || ct.includes('jpg') ? 'jpeg' : ct.includes('gif') ? 'gif' : 'png';
    const bytes = new Uint8Array(await res.arrayBuffer());
    let bin = '';
    const chunk = 8192;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return { base64: btoa(bin), extension: ext };
  } catch {
    return null;
  }
}

export async function exportXlsx(snap: WorkbookSnapshotView, options?: Parameters<typeof writeXlsxWithCharts>[2]) {
  const wb = new ExcelJS.Workbook();
  if (snap.dateSystem === 'date1904') wb.properties.date1904 = true;
  const activeIndex = snap.activeSheetId ? snap.sheetOrder.indexOf(snap.activeSheetId) : 0;
  if (activeIndex >= 0) (wb as any).views = [{ activeTab: activeIndex }];

  const resources = new Map<string, any>();
  for (const resource of snap.resources ?? []) {
    try {
      resources.set(resource.name, JSON.parse(resource.data));
    } catch {
      // ignore malformed plugin payload
    }
  }
  const tableResources = resources.get('SHEET_TABLE_PLUGIN') ?? {};
  const filterResources = resources.get('SHEET_FILTER_PLUGIN') ?? {};
  const noteResources = resources.get('SHEET_NOTE_PLUGIN') ?? {};
  const cfResources = resources.get('SHEET_CONDITIONAL_FORMATTING_PLUGIN') ?? {};
  const drawingResources = resources.get('SHEET_DRAWING_PLUGIN') ?? {};
  const hyperlinkResources = resources.get('SHEET_HYPER_LINK_PLUGIN') ?? {};
  const definedNameResource = resources.get('SHEET_DEFINED_NAME_PLUGIN') ?? {};

  // Cache converted ExcelJS styles per styleId for O(1) reuse across large sheets
  const styles = snap.styles ?? {};
  const excelStyleCache = new Map<string, Record<string, any>>();
  const getCachedExcelStyle = (styleId?: string): Record<string, any> | undefined => {
    if (!styleId || !styles[styleId]) return undefined;
    let cached = excelStyleCache.get(styleId);
    if (!cached) {
      cached = univerStyleToExcel(styles[styleId]);
      excelStyleCache.set(styleId, cached);
    }
    return cached;
  };

  for (const sid of snap.sheetOrder) {
    const sheetView = snap.sheets[sid];
    if (!sheetView) continue;
    const ws = wb.addWorksheet(sheetView.name || '工作表');
    if (sheetView.hidden === 1) ws.state = 'hidden';
    else if (sheetView.hidden === 2) ws.state = 'veryHidden';
    ws.properties.showGridLines = sheetView.showGridlines !== 0;
    if (sheetView.tabColor) ws.properties.tabColor = { argb: toExcelArgb(sheetView.tabColor) ?? 'FFFFFFFF' };
    if (sheetView.defaultRowHeight !== undefined) ws.properties.defaultRowHeight = Number(sheetView.defaultRowHeight) * 0.75;
    if (sheetView.defaultColumnWidth !== undefined) ws.properties.defaultColWidth = Number(sheetView.defaultColumnWidth) / 7;

    const sheetViewConfig: Record<string, any> = {
      rightToLeft: sheetView.rightToLeft === 1,
      showGridLines: sheetView.showGridlines !== 0,
      showRowColHeaders: !(sheetView.rowHeader?.hidden === 1 || sheetView.columnHeader?.hidden === 1),
      ...(sheetView.zoomRatio !== undefined ? { zoomScale: Math.round(Number(sheetView.zoomRatio) * 100) } : {}),
    };
    if (sheetView.freeze && (sheetView.freeze.xSplit > 0 || sheetView.freeze.ySplit > 0)) {
      Object.assign(sheetViewConfig, {
        state: 'frozen',
        xSplit: sheetView.freeze.xSplit,
        ySplit: sheetView.freeze.ySplit,
        topLeftCell: `${excelColumnRef(sheetView.freeze.startColumn)}${sheetView.freeze.startRow + 1}`,
      });
    }
    (ws as any).views = [sheetViewConfig];

    let exportedRows = 0;
    for (const [rStr, cols] of Object.entries(sheetView.cellData)) {
      const rIdx = Number(rStr);
      const r = rIdx + 1;
      for (const [cStr, cell] of Object.entries(cols)) {
        const cIdx = Number(cStr);
        const c = cIdx + 1;
        const target = ws.getCell(r, c);
        if (cell.f) {
          target.value = excelFormulaValue(cell);
        } else if (cell.p) {
          const rich = richCellValue(cell);
          if (rich !== undefined) target.value = rich;
          else {
            const scalar = coerceExportCellScalar(cell);
            if (scalar !== null) target.value = scalar as any;
          }
        } else {
          const scalar = coerceExportCellScalar(cell);
          if (scalar !== null) target.value = scalar as any;
        }
        const excelStyle = getCachedExcelStyle(cell.s);
        if (excelStyle) Object.assign(target, excelStyle);
      }
      exportedRows++;
      // Yield back to the event loop every 5,000 rows so large workbook exports never freeze the UI
      if (exportedRows % 5000 === 0) {
        await new Promise<void>((resolve) => setTimeout(resolve, 0));
      }
    }

    // Apply Ribbon-created plugin hyperlinks for cells not already carrying rich-text hyperlink payloads
    const sheetLinks = Array.isArray(hyperlinkResources[sid]) ? hyperlinkResources[sid] : [];
    for (const link of sheetLinks) {
      if (typeof link?.row !== 'number' || typeof link?.column !== 'number' || typeof link?.payload !== 'string') continue;
      if (!link.payload) continue;
      const target = ws.getCell(link.row + 1, link.column + 1);
      if (target.value && typeof target.value === 'object' && 'hyperlink' in (target.value as any)) continue;
      const text =
        typeof link.display === 'string' && link.display
          ? link.display
          : target.value !== null && target.value !== undefined
            ? String(target.value)
            : link.payload;
      target.value = { text, hyperlink: link.payload };
    }

    for (const [cStr, column] of Object.entries(sheetView.columnData ?? {})) {
      const target = ws.getColumn(Number(cStr) + 1);
      if (column.w !== undefined) target.width = Math.max(0, Number(column.w) / 7);
      if (column.hd !== undefined) target.hidden = column.hd === 1;
      const colExcelStyle = getCachedExcelStyle(column.s);
      if (colExcelStyle) Object.assign(target, { style: colExcelStyle });
    }
    for (const [rStr, row] of Object.entries(sheetView.rowData ?? {})) {
      const target = ws.getRow(Number(rStr) + 1);
      if (row.h !== undefined) target.height = Math.max(2, Number(row.h) * 0.75);
      if (row.hd !== undefined) target.hidden = row.hd === 1;
      const rowExcelStyle = getCachedExcelStyle(row.s);
      if (rowExcelStyle) Object.assign(target, { style: rowExcelStyle });
    }
    applyWorksheetMerges(ws, sheetView);

    // Export embedded images in parallel with exact EMU sub-cell offsets (nativeColOff / nativeRowOff)!
    const sheetDrawings = drawingResources[sid]?.data;
    if (sheetDrawings && typeof sheetDrawings === 'object') {
      const drawingEntries = Object.values<any>(sheetDrawings).filter(
        (d) => typeof d?.source === 'string' && d.source.length > 0,
      );
      const fetchedImages = await Promise.all(
        drawingEntries.map(async (drawing) => ({
          drawing,
          imgData: await fetchImageAsBase64ForExcel(drawing.source),
        })),
      );
      for (const { drawing, imgData } of fetchedImages) {
        if (!imgData) continue;
        try {
          const imgId = wb.addImage({
            base64: imgData.base64,
            extension: imgData.extension,
          });
          const st = drawing?.sheetTransform;
          const editAs =
            drawing?.anchorType === '2' ? 'absolute' : drawing?.anchorType === '0' ? 'oneCell' : 'twoCell';
          if (st?.from && st?.to) {
            ws.addImage(imgId, {
              tl: {
                nativeCol: Math.max(0, Math.floor(Number(st.from.column ?? 0))),
                nativeColOff: Math.max(0, Math.round(Number(st.from.columnOffset ?? 0) * 9525)),
                nativeRow: Math.max(0, Math.floor(Number(st.from.row ?? 0))),
                nativeRowOff: Math.max(0, Math.round(Number(st.from.rowOffset ?? 0) * 9525)),
              },
              br: {
                nativeCol: Math.max(0, Math.floor(Number(st.to.column ?? 4))),
                nativeColOff: Math.max(0, Math.round(Number(st.to.columnOffset ?? 0) * 9525)),
                nativeRow: Math.max(0, Math.floor(Number(st.to.row ?? 8))),
                nativeRowOff: Math.max(0, Math.round(Number(st.to.rowOffset ?? 0) * 9525)),
              },
              editAs,
            } as any);
          } else {
            const t = drawing?.transform;
            ws.addImage(imgId, {
              tl: {
                nativeCol: Math.max(0, Math.floor(Number(st?.from?.column ?? 0))),
                nativeColOff: Math.max(0, Math.round(Number(st?.from?.columnOffset ?? 0) * 9525)),
                nativeRow: Math.max(0, Math.floor(Number(st?.from?.row ?? 0))),
                nativeRowOff: Math.max(0, Math.round(Number(st?.from?.rowOffset ?? 0) * 9525)),
              },
              ext: { width: Number(t?.width ?? 320), height: Number(t?.height ?? 200) },
              editAs,
            } as any);
          }
        } catch {
          // ignore non-critical image anchor failure
        }
      }
    }

    const filter = filterResources[sid]?.ref;
    if (filter) ws.autoFilter = excelRangeRef(filter);

    const notes = noteResources[sid];
    if (notes) {
      for (const [rStr, cols] of Object.entries(notes)) {
        for (const [cStr, note] of Object.entries(cols as Record<string, any>)) {
          if ((note as any)?.note) ws.getCell(Number(rStr) + 1, Number(cStr) + 1).note = (note as any).note;
        }
      }
    }

    const tables = Array.isArray(tableResources[sid]) ? tableResources[sid] : [];
    for (const table of tables) {
      const ref = table?.ref;
      const tableName = String(table?.name ?? '').replace(/[^A-Za-z0-9_]/g, '_');
      if (!ref || !tableName) continue;
      try {
        const startCol = Number(ref.startColumn);
        const endCol = Number(ref.endColumn);
        const totalsRowIdx = Number(ref.endRow);
        const columns = Array.isArray(table.columns) && table.columns.length > 0
          ? table.columns.map((column: any, index: number) => {
              const colDef: Record<string, any> = { name: String(column?.name || `Column${index + 1}`) };
              if (table.totalsRow === true) {
                const tCell = sheetView.cellData[totalsRowIdx]?.[startCol + index];
                if (tCell?.f) {
                  colDef.totalsRowFunction = 'custom';
                  colDef.totalsRowFormula = tCell.f.replace(/^=/, '');
                } else if (tCell?.v !== undefined && tCell?.v !== null && String(tCell.v).trim() !== '') {
                  colDef.totalsRowLabel = String(tCell.v);
                }
              }
              return colDef;
            })
          : undefined;
        const tableRows: any[][] = [];
        const bodyStart = Number(ref.startRow) + (table.headerRow !== false ? 1 : 0);
        const bodyEnd = Number(ref.endRow) - (table.totalsRow === true ? 1 : 0);
        for (let rowIndex = bodyStart; rowIndex <= bodyEnd; rowIndex++) {
          const row: any[] = [];
          for (let colIndex = startCol; colIndex <= endCol; colIndex++) {
            const cell = sheetView.cellData[rowIndex]?.[colIndex];
            if (cell?.f) {
              row.push(excelFormulaValue(cell));
            } else if (cell?.p) {
              row.push(richCellValue(cell) ?? cell.v ?? null);
            } else {
              row.push(cell ? coerceExportCellScalar(cell) : null);
            }
          }
          tableRows.push(row);
        }
        (ws as any).addTable({
          name: tableName,
          ref: excelRangeRef(ref),
          headerRow: table.headerRow !== false,
          totalsRow: table.totalsRow === true,
          ...(columns ? { columns } : {}),
          rows: tableRows,
          style: {
            theme: typeof table.styleName === 'string' && table.styleName.startsWith('TableStyle') ? table.styleName : 'TableStyleMedium2',
            showFirstColumn: Boolean(table.showFirstColumn),
            showLastColumn: Boolean(table.showLastColumn),
            showRowStripes: table.showRowStripes !== false,
            showColumnStripes: Boolean(table.showColumnStripes),
          },
        });
        // Re-apply exact cached formula values & styles on the totals row after ExcelJS addTable()
        // so SUBTOTAL(109, ...) formulas & cached values are never wiped to null!
        if (table.totalsRow === true) {
          for (let colIndex = startCol; colIndex <= endCol; colIndex++) {
            const tCell = sheetView.cellData[totalsRowIdx]?.[colIndex];
            if (!tCell) continue;
            const target = ws.getCell(totalsRowIdx + 1, colIndex + 1);
            if (tCell.f) {
              target.value = excelFormulaValue(tCell);
            }
            const excelStyle = getCachedExcelStyle(tCell.s);
            if (excelStyle) Object.assign(target, excelStyle);
          }
        }
      } catch {
        // Invalid table metadata should not abort workbook export
      }
    }
    applyConditionalFormattingResource(ws, cfResources[sid]);

    const coercePageAttr = (key: string, value: unknown): unknown => {
      if (typeof value !== 'string') return value;
      const numericKeys = new Set([
        'paperSize', 'scale', 'firstPageNumber', 'fitToWidth', 'fitToHeight', 'horizontalDpi', 'verticalDpi', 'copies',
      ]);
      const boolKeys = new Set([
        'blackAndWhite', 'draft', 'useFirstPageNumber', 'gridLines', 'headings', 'horizontalCentered', 'verticalCentered', 'fitToPage',
      ]);
      if (numericKeys.has(key)) {
        const n = Number(value);
        return Number.isFinite(n) ? n : value;
      }
      if (boolKeys.has(key)) {
        return value === '1' || value.toLowerCase() === 'true';
      }
      return value;
    };
    const mergedPageSetup: Record<string, unknown> = { ...(ws.pageSetup as Record<string, unknown>) };
    if (sheetView.pageSetup) {
      for (const [k, v] of Object.entries(sheetView.pageSetup)) {
        mergedPageSetup[k] = coercePageAttr(k, v);
      }
    }
    if (sheetView.printOptions) {
      for (const [k, v] of Object.entries(sheetView.printOptions)) {
        mergedPageSetup[k] = coercePageAttr(k, v);
      }
    }
    if (sheetView.pageMargins) {
      mergedPageSetup.margins = Object.fromEntries(
        Object.entries(sheetView.pageMargins).map(([key, value]) => [key, Number(value)]),
      );
    }
    if (sheetView.pageSetup || sheetView.printOptions || sheetView.pageMargins) {
      ws.pageSetup = mergedPageSetup as any;
    }
    if (sheetView.headerFooter) ws.headerFooter = { ...sheetView.headerFooter } as any;
    fitNumericColumnWidths(ws);
  }

  // Export workbook Defined Names (cell/range references)
  const allDefinedNames: Array<{ name: string; formulaOrRefString: string }> = [];
  if (Array.isArray((snap as any).definedNames)) {
    for (const dn of (snap as any).definedNames) {
      if (dn?.name && dn?.formulaOrRefString) allDefinedNames.push(dn);
    }
  } else if (definedNameResource && typeof definedNameResource === 'object') {
    for (const dn of Object.values<any>(definedNameResource)) {
      if (dn?.name && dn?.formulaOrRefString) allDefinedNames.push(dn);
    }
  }
  for (const dn of allDefinedNames) {
    const rawRef = String(dn.formulaOrRefString).trim().replace(/^=/, '');
    if (!rawRef) continue;
    try {
      wb.definedNames.add(rawRef, dn.name);
    } catch {
      // ExcelJS definedNames.add only accepts A1 cell/range locations; ignore pure formula constants cleanly
    }
  }

  return writeXlsxWithCharts(wb, snap, options);
}
