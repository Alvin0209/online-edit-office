import crypto from 'node:crypto';
import http from 'node:http';
import zlib from 'node:zlib';
import Fastify from 'fastify';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { registerAiRoutes } from '../ai-routes.js';
import { registerHttpCompression } from '../http-compression.js';
import { registerPreviewRoutes } from '../preview-routes.js';

async function buildSampleDocxWithRevision(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello Preview Contract</w:t></w:r><w:ins w:id="1" w:author="Tester"><w:r><w:t> Revised</w:t></w:r></w:ins></w:p></w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function buildSampleXlsmWithMacro(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>KPI</t></is></c><c r="B1"><v>42</v></c></row></sheetData></worksheet>`,
  );
  zip.file('xl/vbaProject.bin', Buffer.from('FAKE_VBA_BINARY'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

function buildMinimalBmp(): Buffer {
  // 1x1 24-bit BMP (58 bytes) starting with 'BM'
  const buf = Buffer.alloc(58, 0);
  buf[0] = 0x42; // B
  buf[1] = 0x4d; // M
  buf.writeUInt32LE(58, 2);
  buf.writeUInt32LE(54, 10);
  buf.writeUInt32LE(40, 14);
  buf.writeInt32LE(1, 18);
  buf.writeInt32LE(1, 22);
  buf.writeUInt16LE(1, 26);
  buf.writeUInt16LE(24, 28);
  buf[54] = 255;
  return buf;
}

describe('HTTP Compression, Preview Security & AI Guardrails', () => {
  let fileServer: http.Server;
  let baseFileUrl = '';
  let sampleDocx: Buffer;
  let sampleXlsm: Buffer;
  let samplePdf: Buffer;
  let sampleBmp: Buffer;
  const sampleSvg = Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><script>alert(1)</script><rect width="10" height="10"/></svg>',
  );

  beforeAll(async () => {
    sampleDocx = await buildSampleDocxWithRevision();
    sampleXlsm = await buildSampleXlsmWithMacro();
    const pdf = await PDFDocument.create();
    pdf.addPage([400, 600]);
    samplePdf = Buffer.from(await pdf.save());
    sampleBmp = buildMinimalBmp();

    fileServer = http.createServer((req, res) => {
      const path = (req.url ?? '').split('?')[0];
      if (path === '/sample.docx') {
        res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
        res.end(sampleDocx);
      } else if (path === '/macro.xlsm') {
        res.writeHead(200, { 'Content-Type': 'application/vnd.ms-excel.sheet.macroEnabled.12' });
        res.end(sampleXlsm);
      } else if (path === '/sample.pdf') {
        res.writeHead(200, { 'Content-Type': 'application/pdf' });
        res.end(samplePdf);
      } else if (path === '/sample.bmp') {
        res.writeHead(200, { 'Content-Type': 'image/bmp' });
        res.end(sampleBmp);
      } else if (path === '/sample.svg') {
        res.writeHead(200, { 'Content-Type': 'image/svg+xml' });
        res.end(sampleSvg);
      } else {
        res.writeHead(404);
        res.end('Not found');
      }
    });

    await new Promise<void>((resolve) => {
      fileServer.listen(0, '127.0.0.1', () => {
        const addr = fileServer.address() as { port: number };
        baseFileUrl = `http://127.0.0.1:${addr.port}`;
        resolve();
      });
    });
  });

  afterAll(async () => {
    await new Promise<void>((resolve) => fileServer.close(() => resolve()));
  });

  it('compresses large JSON with Brotli/Gzip while skipping small, SSE, and 206 responses', async () => {
    const app = Fastify();
    registerHttpCompression(app);
    const bigPayload = { items: Array.from({ length: 120 }, (_, i) => ({ id: i, label: 'Online Edit Office Compression Test Payload' })) };

    app.get('/big', async () => bigPayload);
    app.get('/small', async () => ({ ok: true }));
    app.get('/partial', async (_req, reply) => {
      reply.code(206).header('Content-Type', 'application/json');
      return JSON.stringify(bigPayload);
    });
    app.get('/sse', async (_req, reply) => {
      reply.header('Content-Type', 'text/event-stream');
      return 'data: ' + 'x'.repeat(3000) + '\n\n';
    });

    const brRes = await app.inject({ method: 'GET', url: '/big', headers: { 'accept-encoding': 'br, gzip' } });
    expect(brRes.statusCode).toBe(200);
    expect(brRes.headers['content-encoding']).toBe('br');
    expect(String(brRes.headers['vary'] ?? '')).toContain('Accept-Encoding');
    expect(JSON.parse(zlib.brotliDecompressSync(brRes.rawPayload).toString('utf8')).items).toHaveLength(120);

    const gzRes = await app.inject({ method: 'GET', url: '/big', headers: { 'accept-encoding': 'gzip' } });
    expect(gzRes.headers['content-encoding']).toBe('gzip');
    expect(JSON.parse(zlib.gunzipSync(gzRes.rawPayload).toString('utf8')).items).toHaveLength(120);

    const smallRes = await app.inject({ method: 'GET', url: '/small', headers: { 'accept-encoding': 'br' } });
    expect(smallRes.headers['content-encoding']).toBeUndefined();

    const partialRes = await app.inject({ method: 'GET', url: '/partial', headers: { 'accept-encoding': 'br' } });
    expect(partialRes.statusCode).toBe(206);
    expect(partialRes.headers['content-encoding']).toBeUndefined();

    const sseRes = await app.inject({ method: 'GET', url: '/sse', headers: { 'accept-encoding': 'br' } });
    expect(sseRes.headers['content-encoding']).toBeUndefined();

    await app.close();
  });

  it('resolves .docx, .xlsm, .bmp, .svg, .pdf with compatibility warnings, SVG sandbox CSP, and Range 206/416', async () => {
    const prevSecret = process.env.PREVIEW_SIGN_SECRET;
    delete process.env.PREVIEW_SIGN_SECRET;
    const app = Fastify();
    registerPreviewRoutes(app);

    try {
      const docxRes = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(`${baseFileUrl}/sample.docx`)}`,
      });
      expect(docxRes.statusCode).toBe(200);
      const docxBody = docxRes.json();
      expect(docxBody.previewType).toBe('doc');
      expect(Array.isArray(docxBody.warnings)).toBe(true);
      expect(docxBody.warnings.some((w: { code: string }) => w.code === 'DOCX_TRACK_CHANGES')).toBe(true);

      const xlsmRes = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(`${baseFileUrl}/macro.xlsm`)}`,
      });
      expect(xlsmRes.statusCode).toBe(200);
      const xlsmBody = xlsmRes.json();
      expect(xlsmBody.previewType).toBe('sheet');
      expect(xlsmBody.warnings.some((w: { code: string }) => w.code === 'XLSX_VBA_MACROS')).toBe(true);

      const bmpRes = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(`${baseFileUrl}/sample.bmp`)}`,
      });
      expect(bmpRes.statusCode).toBe(200);
      expect(bmpRes.json().previewType).toBe('image');

      const svgRes = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(`${baseFileUrl}/sample.svg`)}`,
      });
      expect(svgRes.statusCode).toBe(200);
      const svgStream = await app.inject({ method: 'GET', url: svgRes.json().fileStreamUrl });
      expect(svgStream.statusCode).toBe(200);
      expect(String(svgStream.headers['content-security-policy'] ?? '')).toContain('sandbox');

      const pdfRes = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(`${baseFileUrl}/sample.pdf`)}`,
      });
      expect(pdfRes.statusCode).toBe(200);
      const streamUrl = pdfRes.json().fileStreamUrl as string;

      const range206 = await app.inject({
        method: 'GET',
        url: streamUrl,
        headers: { range: 'bytes=0-15' },
      });
      expect(range206.statusCode).toBe(206);
      expect(range206.rawPayload.byteLength).toBe(16);

      const range416 = await app.inject({
        method: 'GET',
        url: streamUrl,
        headers: { range: 'bytes=999999-1000010' },
      });
      expect(range416.statusCode).toBe(416);
      expect(String(range416.headers['content-range'] ?? '')).toMatch(/^bytes \*\/\d+$/);
    } finally {
      if (prevSecret === undefined) delete process.env.PREVIEW_SIGN_SECRET;
      else process.env.PREVIEW_SIGN_SECRET = prevSecret;
      await app.close();
    }
  });

  it('closes download-lock bypass on Office files & enforces HMAC signatures', async () => {
    const prevSecret = process.env.PREVIEW_SIGN_SECRET;
    process.env.PREVIEW_SIGN_SECRET = 'unit-test-preview-secret';
    const app = Fastify();
    registerPreviewRoutes(app);

    try {
      // 1. Opaque ticket with download: false for .docx
      const tRes = await app.inject({
        method: 'POST',
        url: '/api/preview/ticket',
        headers: { 'x-preview-secret': 'unit-test-preview-secret' },
        payload: {
          url: `${baseFileUrl}/sample.docx`,
          watermark: 'CONFIDENTIAL',
          download: false,
          print: false,
        },
      });
      expect(tRes.statusCode).toBe(200);
      const { ticket } = tRes.json();

      const resolved = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?ticket=${encodeURIComponent(ticket)}`,
      });
      expect(resolved.statusCode).toBe(200);
      const body = resolved.json();
      expect(body.allowDownload).toBe(false);
      expect(body.watermark).toBe('CONFIDENTIAL');

      // Both ?download=1 AND omitting ?download=1 must be blocked (403) for Office docs!
      const blockedWithDl = await app.inject({
        method: 'GET',
        url: `${body.fileStreamUrl}&download=1`,
      });
      expect(blockedWithDl.statusCode).toBe(403);

      const blockedWithoutDl = await app.inject({
        method: 'GET',
        url: body.fileStreamUrl,
      });
      expect(blockedWithoutDl.statusCode).toBe(403);

      // 2. Opaque ticket with download: false for .pdf allows inline PDF.js stream but blocks ?download=1
      const pdfTicket = await app.inject({
        method: 'POST',
        url: '/api/preview/ticket',
        headers: { 'x-preview-secret': 'unit-test-preview-secret' },
        payload: { url: `${baseFileUrl}/sample.pdf`, download: false },
      });
      const pdfResolved = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?ticket=${encodeURIComponent(pdfTicket.json().ticket)}`,
      });
      const pdfStreamUrl = pdfResolved.json().fileStreamUrl as string;
      const pdfInline = await app.inject({ method: 'GET', url: pdfStreamUrl });
      expect(pdfInline.statusCode).toBe(200);
      const pdfDownload = await app.inject({ method: 'GET', url: `${pdfStreamUrl}&download=1` });
      expect(pdfDownload.statusCode).toBe(403);

      // 3. HMAC signature verification rejects tampered watermark
      const targetUrl = `${baseFileUrl}/sample.docx`;
      const exp = String(Math.floor(Date.now() / 1000) + 600);
      const wm = 'SignedWatermark';
      const sig = crypto
        .createHmac('sha256', 'unit-test-preview-secret')
        .update(`${targetUrl}|${exp}|${wm}|1|`)
        .digest('hex');

      const okSigned = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(targetUrl)}&exp=${exp}&watermark=${encodeURIComponent(wm)}&download=1&sign=${sig}`,
      });
      expect(okSigned.statusCode).toBe(200);

      const tampered = await app.inject({
        method: 'GET',
        url: `/api/preview/resolve?url=${encodeURIComponent(targetUrl)}&exp=${exp}&watermark=HACKED&download=1&sign=${sig}`,
      });
      expect(tampered.statusCode).toBe(403);
    } finally {
      if (prevSecret === undefined) delete process.env.PREVIEW_SIGN_SECRET;
      else process.env.PREVIEW_SIGN_SECRET = prevSecret;
      await app.close();
    }
  });

  it('enforces AI disabled-by-default (503) and local-only egress guard (403)', async () => {
    const prev = {
      AI_ENABLED: process.env.AI_ENABLED,
      AI_LOCAL_ONLY: process.env.AI_LOCAL_ONLY,
      AI_BASE_URL: process.env.AI_BASE_URL,
    };
    const app = Fastify();
    registerAiRoutes(app, {
      resolveCurrentUser: async () => ({
        id: '11111111-1111-4111-8111-111111111111',
        email: 'owner@local',
        name: 'Owner',
        avatar_color: '#2563EB',
      }),
      requireDocRole: async () => 'owner',
    });

    try {
      delete process.env.AI_ENABLED;
      const st = await app.inject({ method: 'GET', url: '/api/ai/status' });
      expect(st.statusCode).toBe(200);
      expect(st.json().enabled).toBe(false);

      const disabledRes = await app.inject({
        method: 'POST',
        url: '/api/ai/propose',
        payload: {
          docId: '00000000-0000-4000-8000-000000000001',
          docType: 'doc',
          instruction: 'Summarize this',
          selectionText: 'Test paragraph',
        },
      });
      expect(disabledRes.statusCode).toBe(503);

      // Enable AI with a public URL while AI_LOCAL_ONLY defaults to true -> MUST block with 403!
      process.env.AI_ENABLED = 'true';
      process.env.AI_LOCAL_ONLY = 'true';
      process.env.AI_BASE_URL = 'https://api.openai.com/v1';

      const egressBlocked = await app.inject({
        method: 'POST',
        url: '/api/ai/propose',
        payload: {
          docId: '00000000-0000-4000-8000-000000000001',
          docType: 'doc',
          instruction: 'Summarize this',
          selectionText: 'Test paragraph',
        },
      });
      expect(egressBlocked.statusCode).toBe(403);
    } finally {
      for (const [k, v] of Object.entries(prev)) {
        if (v === undefined) delete process.env[k];
        else process.env[k] = v;
      }
      await app.close();
    }
  });
});
