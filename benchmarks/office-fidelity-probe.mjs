import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import path from 'node:path';
import process from 'node:process';
import { fileURLToPath } from 'node:url';
import * as Y from 'yjs';
import { YDOC_ROOTS, SlidesYjsModel, UniverYjsModel } from '@online-office/shared-schema';
import { parseDocxHighFidelity } from '../apps/api/dist/docx-importer.js';
import { populateSlideYDocFromPptxHighFidelity } from '../apps/api/dist/pptx-importer.js';
import { populateSheetYDocFromXlsxHighFidelity } from '../apps/api/dist/xlsx-importer.js';

const root = fileURLToPath(new URL('..', import.meta.url));
const manifest = JSON.parse(await readFile(path.join(root, 'benchmarks/office-fixtures.json'), 'utf8'));
const fixtureDir = process.env.OFFICE_FIXTURE_DIR
  ? path.resolve(process.env.OFFICE_FIXTURE_DIR)
  : path.join(root, 'benchmarks/.office-fixtures');
const shouldDownload = process.argv.includes('--download');

await mkdir(fixtureDir, { recursive: true });

async function getFixture(entry) {
  const filePath = path.join(fixtureDir, `${entry.name}.${entry.format}`);
  let buffer;
  try {
    buffer = await readFile(filePath);
  } catch {
    if (!shouldDownload) {
      throw new Error(`Missing ${filePath}. Re-run with --download or set OFFICE_FIXTURE_DIR.`);
    }
    let lastError;
    for (let attempt = 1; attempt <= 3; attempt++) {
      try {
        const response = await fetch(entry.url);
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        buffer = Buffer.from(await response.arrayBuffer());
        break;
      } catch (error) {
        lastError = error;
        if (attempt < 3) await new Promise((resolve) => setTimeout(resolve, attempt * 1000));
      }
    }
    if (!buffer) throw new Error(`Download failed for ${entry.name}: ${lastError?.message ?? 'unknown error'}`);
    await writeFile(filePath, buffer);
  }
  const sha256 = createHash('sha256').update(buffer).digest('hex').toUpperCase();
  if (sha256 !== entry.sha256.toUpperCase()) {
    throw new Error(`${entry.name} SHA-256 mismatch. Expected ${entry.sha256}, got ${sha256}`);
  }
  return buffer;
}

const results = [];
for (const entry of manifest) {
  const buffer = await getFixture(entry);
  if (entry.format === 'docx') {
    const ydoc = new Y.Doc();
    const parsed = await parseDocxHighFidelity({ ydoc, buffer });
    const fragment = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    fragment.insert(0, parsed.elements);
    const text = fragment.toString();
    results.push({
      name: entry.name,
      format: entry.format,
      blockCount: parsed.blockCount,
      imageCount: parsed.imageCount,
      tableCount: parsed.tableCount,
      textLength: text.length,
      hasPageBreak: parsed.elements.some((element) => element.nodeName === 'pageBreak'),
    });
  } else {
    const ydoc = new Y.Doc();
    const summary = await populateSheetYDocFromXlsxHighFidelity({
      ydoc,
      docId: `probe-${entry.name}`,
      title: entry.name,
      buffer,
    });
    const snapshot = new UniverYjsModel(ydoc).toWorkbookSnapshot();
    const cellCount = Object.values(snapshot.sheets).reduce(
      (total, sheet) => total + Object.values(sheet.cellData).reduce((n, row) => n + Object.keys(row).length, 0),
      0,
    );
    results.push({
      name: entry.name,
      format: entry.format,
      summary,
      sheetCount: snapshot.sheetOrder.length,
      cellCount,
      styleCount: Object.keys(snapshot.styles ?? {}).length,
      resourceNames: (snapshot.resources ?? []).map((resource) => resource.name),
    });
  }
}

// Deterministic package-level PPT probe. It exercises the same importer path
// used for uploads and verifies that source part identity/fingerprints survive
// in the collaborative model alongside an unsupported transition/custom part.
const { default: JSZip } = await import('jszip');
const pptProbe = new JSZip();
pptProbe.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>');
pptProbe.file('ppt/presentation.xml', '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>');
pptProbe.file('ppt/_rels/presentation.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>');
pptProbe.file('ppt/slides/slide1.xml', '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="685800"/><a:ext cx="10363200" cy="1143000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="3200"/><a:t>Parity probe</a:t></a:r></a:p></p:txBody></p:sp><p:transition advClick="1"/></p:spTree></p:cSld></p:sld>');
pptProbe.file('ppt/customXml/item1.xml', '<custom:marker xmlns:custom="urn:online-office">keep-me</custom:marker>');
const pptProbeBuffer = await pptProbe.generateAsync({ type: 'nodebuffer' });
const pptProbeDoc = new Y.Doc();
await populateSlideYDocFromPptxHighFidelity({ ydoc: pptProbeDoc, buffer: pptProbeBuffer });
const pptProbeSlides = new SlidesYjsModel(pptProbeDoc).listSlides();
results.push({
  name: 'pptx-package-passthrough-probe',
  format: 'pptx',
  slideCount: pptProbeSlides.length,
  sourcePartPath: pptProbeSlides[0]?.sourcePartPath,
  hasSourceFingerprint: Boolean(pptProbeSlides[0]?.sourceFingerprint),
  hasPackageMetadata: Boolean(pptProbeDoc.getMap(YDOC_ROOTS.META).get('pptxSource')),
});

const EXPECTATIONS = {
  'complex-word-bullets': { minBlocks: 14, minTextLength: 15000 },
  'word-header-and-page-break': { minBlocks: 8, minTextLength: 2500, requirePageBreak: true },
  'word-body-image': { minBlocks: 5, minImages: 1, minTextLength: 5000 },
  'excel-styles-and-tables': { minSheets: 3, minCells: 120, minStyles: 15, requireResource: 'SHEET_TABLE_PLUGIN' },
  'excel-conditional-formatting': { minSheets: 3, minCells: 15, requireResource: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN' },
  'excel-performance-workbook': { minSheets: 1, minCells: 37000, minStyles: 5 },
  'excel-pivot-workbook': { minSheets: 4, minCells: 13, minStyles: 1 },
  'pptx-package-passthrough-probe': { minSlides: 1, requireSourcePart: true },
};

const failures = [];
for (const r of results) {
  const exp = EXPECTATIONS[r.name];
  if (!exp) continue;
  if (r.format === 'docx') {
    if (exp.minBlocks !== undefined && r.blockCount < exp.minBlocks) {
      failures.push(`${r.name}: blockCount ${r.blockCount} < ${exp.minBlocks}`);
    }
    if (exp.minTextLength !== undefined && r.textLength < exp.minTextLength) {
      failures.push(`${r.name}: textLength ${r.textLength} < ${exp.minTextLength}`);
    }
    if (exp.minImages !== undefined && r.imageCount < exp.minImages) {
      failures.push(`${r.name}: imageCount ${r.imageCount} < ${exp.minImages}`);
    }
    if (exp.requirePageBreak && !r.hasPageBreak) {
      failures.push(`${r.name}: expected pageBreak marker to be preserved`);
    }
  } else if (r.format === 'pptx') {
    if (exp.minSlides !== undefined && r.slideCount < exp.minSlides) {
      failures.push(`${r.name}: slideCount ${r.slideCount} < ${exp.minSlides}`);
    }
    if (exp.requireSourcePart && (!r.sourcePartPath || !r.hasSourceFingerprint || !r.hasPackageMetadata)) {
      failures.push(`${r.name}: source package metadata/fingerprint missing`);
    }
  } else {
    if (exp.minSheets !== undefined && r.sheetCount < exp.minSheets) {
      failures.push(`${r.name}: sheetCount ${r.sheetCount} < ${exp.minSheets}`);
    }
    if (exp.minCells !== undefined && r.cellCount < exp.minCells) {
      failures.push(`${r.name}: cellCount ${r.cellCount} < ${exp.minCells}`);
    }
    if (exp.minStyles !== undefined && r.styleCount < exp.minStyles) {
      failures.push(`${r.name}: styleCount ${r.styleCount} < ${exp.minStyles}`);
    }
    if (exp.requireResource && !(r.resourceNames ?? []).includes(exp.requireResource)) {
      failures.push(`${r.name}: missing required resource ${exp.requireResource}`);
    }
  }
}

console.log(JSON.stringify({ fixtureDir, passed: failures.length === 0, failures, results }, null, 2));
if (failures.length > 0) {
  console.error('\n[office-fidelity-probe] REGRESSION DETECTED:\n - ' + failures.join('\n - '));
  process.exit(1);
}
