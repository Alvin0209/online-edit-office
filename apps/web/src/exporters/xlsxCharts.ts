import { computeSmartChartAnchor, type SheetChartConfig, type WorkbookSnapshotView } from '@online-office/shared-schema';
import type { Workbook } from 'exceljs';
import type JSZip from 'jszip';
import { drawingNs, nativeChartXml, relationshipNs, xmlDeclaration } from './xlsxChartXml';

const emptyRels = xmlDeclaration + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
const newDrawing = xmlDeclaration + `<xdr:wsDr xmlns:xdr="${drawingNs}/spreadsheetDrawing" xmlns:a="${drawingNs}/main"></xdr:wsDr>`;
const contentType = 'application/vnd.openxmlformats-officedocument';

function nextId(xml: string, pattern: RegExp): number {
  let next = 1;
  for (const match of xml.matchAll(pattern)) next = Math.max(next, Number(match[1]) + 1);
  return next;
}

function appendRelation(xml: string, id: number, type: 'chart' | 'drawing', target: string): string {
  const rel = `<Relationship Id="rId${id}" Type="${relationshipNs}/${type}" Target="${target}"/>`;
  return xml.replace('</Relationships>', rel + '</Relationships>');
}

function anchor(chart: SheetChartConfig, shapeId: number, relId: number): string {
  const emu = (value = 0) => Math.round(Math.min(100000, Math.max(0, Number(value) || 0)) * 9525);
  const col = Math.max(0, Math.min(16383, Math.floor(chart.anchorCol || 0)));
  const row = Math.max(0, Math.min(1048575, Math.floor(chart.anchorRow || 0)));
  const spanCols = Math.floor(chart.colSpan ?? 0);
  const spanRows = Math.floor(chart.rowSpan ?? 0);
  const useGrid = !chart.customSized && spanCols > 0 && spanRows > 0
    && col + spanCols < 16384 && row + spanRows < 1048576;
  const tag = useGrid ? 'twoCellAnchor' : 'oneCellAnchor';
  const extent = useGrid
    ? `<xdr:to><xdr:col>${col + spanCols}</xdr:col><xdr:colOff>0</xdr:colOff>`
      + `<xdr:row>${row + spanRows}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`
    : `<xdr:ext cx="${emu(chart.w || 500)}" cy="${emu(chart.h || 325)}"/>`;
  return `<xdr:${tag}><xdr:from>`
    + `<xdr:col>${col}</xdr:col><xdr:colOff>${emu(chart.anchorColOffset)}</xdr:colOff>`
    + `<xdr:row>${row}</xdr:row><xdr:rowOff>${emu(chart.anchorRowOffset)}</xdr:rowOff></xdr:from>`
    + extent
    + `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${shapeId}" name="Chart ${shapeId}"/>`
    + '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
    + `<a:graphic><a:graphicData uri="${drawingNs}/chart">`
    + `<c:chart xmlns:c="${drawingNs}/chart" xmlns:r="${relationshipNs}" r:id="rId${relId}"/>`
    + `</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:${tag}>`;
}

type Part = { chart: SheetChartConfig; xml: string };

// ExcelJS serializes fonts in property iteration order. The Open XML SDK
// requires the following sequence for the children of a worksheet font.
const fontOrder = [
  'b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u',
  'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme',
];
function normalizeFonts(styles: string): string {
  return styles.replace(/<font>([^]*?)<\/font>/g, (original, body: string) => {
    const tags = [...body.matchAll(/<(\w+)\b[^>]*\/>/g)];
    if (tags.map(m => m[0]).join('') !== body || tags.some(m => !fontOrder.includes(m[1]))) return original;
    tags.sort((a, b) => fontOrder.indexOf(a[1]) - fontOrder.indexOf(b[1]));
    return '<font>' + tags.map(m => m[0]).join('') + '</font>';
  });
}

async function requiredXml(zip: JSZip, path: string) {
  const part = zip.file(path);
  if (!part) throw new Error(`Excel 导出缺少 ${path}`);
  return part.async('string');
}

// Only edit the archive just emitted by ExcelJS. Sheet file numbers correspond to
// worksheet IDs, while drawing numbers depend on the order images were added.
async function addNativeCharts(buffer: ArrayBuffer, groups: Map<number, Part[]>): Promise<ArrayBuffer> {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(buffer);
  zip.file('xl/styles.xml', normalizeFonts(await requiredXml(zip, 'xl/styles.xml')));
  let types = await requiredXml(zip, '[Content_Types].xml');
  let drawingNumber = 0;
  let chartNumber = 0;
  for (const [sheetId, parts] of groups) {
    const base = `sheet${sheetId}.xml`;
    const path = 'xl/worksheets/' + base;
    const sheetRelsPath = 'xl/worksheets/_rels/' + base + '.rels';
    const sheetRels = await zip.file(sheetRelsPath)?.async('string') ?? emptyRels;
    const sheet = await requiredXml(zip, path);
    const drawingId = sheet.match(/<drawing\b[^>]*\br:id="(rId\d+)"/)?.[1];
    let name: string;
    if (drawingId) {
      const relation = [...sheetRels.matchAll(/<Relationship\b[^>]+>/g)]
        .find(([entry]) => entry.includes(`Id="${drawingId}"`))?.[0];
      const target = relation?.match(/Target="\.\.\/drawings\/(drawing\d+\.xml)"/)?.[1];
      if (!target) throw new Error('Excel 图片关系无效，无法合并图表');
      name = target;
    } else {
      do { name = `drawing${++drawingNumber}.xml`; } while (zip.file('xl/drawings/' + name));
      const id = nextId(sheetRels, /\bId="rId(\d+)"/g);
      zip.file(sheetRelsPath, appendRelation(sheetRels, id, 'drawing', '../drawings/' + name));
      // Drawing precedes the VML used for notes, pictures, controls and tableParts.
      const at = sheet.search(/<(?:legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts)\b|<\/worksheet>/);
      if (at < 0) throw new Error('Excel 工作表结构无效');
      zip.file(path, sheet.slice(0, at) + `<drawing r:id="rId${id}"/>` + sheet.slice(at));
      types = types.replace('</Types>', `<Override PartName="/xl/drawings/${name}" ContentType="${contentType}.drawing+xml"/></Types>`);
    }
    const drawingPath = 'xl/drawings/' + name;
    const relsPath = 'xl/drawings/_rels/' + name + '.rels';
    const drawing = drawingId ? await requiredXml(zip, drawingPath) : newDrawing;
    let rels = await zip.file(relsPath)?.async('string') ?? emptyRels;
    let shapeId = nextId(drawing, /<xdr:cNvPr\b[^>]*\bid="(\d+)"/g);
    let relId = nextId(rels, /\bId="rId(\d+)"/g);
    const frames: string[] = [];
    for (const { chart, xml } of parts) {
      const file = `chart${++chartNumber}.xml`;
      zip.file('xl/charts/' + file, xml);
      frames.push(anchor(chart, shapeId++, relId));
      rels = appendRelation(rels, relId++, 'chart', '../charts/' + file);
      types = types.replace('</Types>', `<Override PartName="/xl/charts/${file}" ContentType="${contentType}.drawingml.chart+xml"/></Types>`);
    }
    zip.file(drawingPath, drawing.replace('</xdr:wsDr>', frames.join('') + '</xdr:wsDr>'));
    zip.file(relsPath, rels);
  }
  zip.file('[Content_Types].xml', types);
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE', compressionOptions: { level: 4 } });
}

export async function writeXlsxWithCharts(
  book: Workbook,
  snapshot: WorkbookSnapshotView,
  options: { renderFallback?: (chart: SheetChartConfig) => Promise<string | null> } = {},
) {
  const groups = new Map<number, Part[]>();
  const placed = new Map<number, SheetChartConfig[]>();
  let nativeCount = 0;
  let fallbackCount = 0;
  let skippedCount = 0;
  for (const config of snapshot.charts ?? []) {
    const host = snapshot.sheets[config.sheetId];
    const ws = host && book.getWorksheet((host.name || '工作表').slice(0, 31));
    if (!ws) {
      skippedCount++;
      continue;
    }
    const previous = placed.get(ws.id) ?? [];
    const auto = config.anchorCol == null || config.anchorRow == null
      ? computeSmartChartAnchor(host, previous) : undefined;
    const chart = { ...config, anchorCol: config.anchorCol ?? auto?.anchorCol, anchorRow: config.anchorRow ?? auto?.anchorRow };
    previous.push(chart);
    placed.set(ws.id, previous);
    try {
      const xml = nativeChartXml(snapshot, chart);
      const parts = groups.get(ws.id) ?? [];
      parts.push({ chart, xml });
      groups.set(ws.id, parts);
      nativeCount++;
    } catch {
      // Invalid legacy references cannot be bound. Finish any image fallback BEFORE serialization.
      const base64 = await options.renderFallback?.(chart);
      if (!base64) {
        skippedCount++;
        continue;
      }
      const imageId = book.addImage({ base64, extension: 'png' });
      ws.addImage(imageId, {
        tl: { col: chart.anchorCol ?? 0, row: chart.anchorRow ?? 0 },
        ext: { width: chart.w || 500, height: chart.h || 325 },
      });
      fallbackCount++;
    }
  }
  book.calcProperties.fullCalcOnLoad = true;
  const raw = await book.xlsx.writeBuffer();
  const buffer = nativeCount ? await addNativeCharts(raw, groups) : raw;
  return { buffer, nativeCount, fallbackCount, skippedCount };
}
