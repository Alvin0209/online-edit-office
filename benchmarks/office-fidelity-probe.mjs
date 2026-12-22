import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import path from 'node:path';
import process from 'node:process';
import { fileURLToPath } from 'node:url';
import * as Y from 'yjs';
import { YDOC_ROOTS, UniverYjsModel } from '@online-office/shared-schema';
import { parseDocxHighFidelity } from '../apps/api/dist/docx-importer.js';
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

console.log(JSON.stringify({ fixtureDir, results }, null, 2));
