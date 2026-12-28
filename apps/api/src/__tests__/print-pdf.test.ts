import http from 'node:http';
import Fastify from 'fastify';
import { PDFArray, PDFDocument, PDFRawStream, decodePDFRawStream } from 'pdf-lib';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import {
  type PrintPdfRenderOptions,
  buildHeaderFooterTemplates,
  findHeadlessBrowserBinary,
  getPrintPdfCapabilities,
  renderHtmlToPdfBuffer,
  resolveMarginsInches,
  resolvePaperDimensionsInches,
  sanitizePrintHtml,
  shutdownPrintPdfBrowser,
} from '../print-pdf-service.js';
import { registerPrintRoutes } from '../print-routes.js';

const TINY_PNG_DATA_URI =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const BASE_OPTIONS: PrintPdfRenderOptions = {
  paperSize: 'A4',
  orientation: 'portrait',
  margins: 'normal',
  scale: 1,
  printBackground: true,
  showHeaderFooter: false,
  pageNumberFormat: 'none',
};

function expectVectorText(pdf: PDFDocument): void {
  for (const page of pdf.getPages()) {
    const contents = page.node.Contents();
    const streams = contents instanceof PDFArray
      ? contents.asArray().map((ref) => pdf.context.lookup(ref, PDFRawStream))
      : [contents];
    const operators = streams.map((stream) => {
      if (!(stream instanceof PDFRawStream)) throw new Error('Missing PDF page content stream');
      return Buffer.from(decodePDFRawStream(stream).decode()).toString('latin1');
    }).join('\n');
    // A screenshot in an otherwise valid page has no PDF text-showing operators.
    expect(operators).toMatch(/\bBT\b[\s\S]*?\bT[jJ]\b[\s\S]*?\bET\b/);
  }
}

describe('Backend Headless Vector PDF Print Engine', () => {
  afterAll(async () => {
    await shutdownPrintPdfBrowser();
  });

  describe('sanitizePrintHtml', () => {
    it('strips dangerous elements, event handlers, and forbidden URL schemes while preserving safe content', () => {
      const hostileHtml = `
        <!DOCTYPE html>
        <html lang="zh-CN">
        <head>
          <meta charset="utf-8" />
          <meta http-equiv="refresh" content="0;url=http://evil.example" />
          <base href="https://evil.example/" />
          <style>
            body { font-family: "Microsoft YaHei", sans-serif; color: #111; }
            .bad-bg { background: url("file:///C:/Windows/win.ini"); }
            .js-bg { background: url(javascript:alert(1)); }
            .ok-bg { background: url("${TINY_PNG_DATA_URI}"); }
          </style>
          <script>alert("xss")</script>
          <scr<script></script>ipt>window.pwn = true;</script>
        </head>
        <body onload="evilInit()">
          <h1 onclick="steal()">季度财务分析报告 Q4</h1>
          <iframe src="http://169.254.169.254/latest/meta-data"></iframe>
          <object data="file:///etc/passwd"></object>
          <embed src="http://evil.example/a.swf" />
          <applet code="Evil.class">bad</applet>
          <a href="JaVaScRiPt:alert(1)">恶意链接</a>
          <a href="vbscript:msgbox(1)">VBS</a>
          <img src="file:///etc/passwd" onerror=alert(1) alt="bad" />
          <img src="${TINY_PNG_DATA_URI}" onerror="alert(2)" alt="安全图表" />
          <svg width="24" height="24" viewBox="0 0 24 24">
            <a xlink:href="javascript:alert(3)"><rect width="24" height="24" fill="#2563eb" /></a>
          </svg>
          <div style="background: url('file:///etc/shadow'); color: #0f172a;">内联样式</div>
          <table>
            <thead><tr><th>指标</th><th>数值</th></tr></thead>
            <tbody><tr><td>营收增长率</td><td>+38.5%</td></tr></tbody>
          </table>
        </body>
        </html>
      `;

      const cleaned = sanitizePrintHtml(hostileHtml);

      expect(cleaned).not.toMatch(/<script\b/i);
      expect(cleaned).not.toMatch(/<iframe\b/i);
      expect(cleaned).not.toMatch(/<object\b/i);
      expect(cleaned).not.toMatch(/<embed\b/i);
      expect(cleaned).not.toMatch(/<applet\b/i);
      expect(cleaned).not.toMatch(/<base\b/i);
      expect(cleaned).not.toMatch(/http-equiv\s*=\s*["']?refresh/i);
      expect(cleaned).not.toMatch(/\son(?:load|click|error)\s*=/i);
      expect(cleaned.toLowerCase()).not.toContain('javascript:');
      expect(cleaned.toLowerCase()).not.toContain('vbscript:');
      expect(cleaned.toLowerCase()).not.toContain('file:///');

      // Preserves safe structure, inline styles, SVG, data-URI images, tables, and CJK text
      expect(cleaned).toContain('<style>');
      expect(cleaned).toContain('季度财务分析报告 Q4');
      expect(cleaned).toContain('<table>');
      expect(cleaned).toContain('营收增长率');
      expect(cleaned).toContain('<svg');
      expect(cleaned).toContain('<rect');
      expect(cleaned).toContain(TINY_PNG_DATA_URI);
      expect(cleaned).toContain('alt="安全图表"');
    });
  });

  describe('layout geometry & header/footer templates', () => {
    it('resolves exact standard paper dimensions in inches', () => {
      expect(resolvePaperDimensionsInches('A4')).toEqual({ width: 8.27, height: 11.69 });
      expect(resolvePaperDimensionsInches('A3')).toEqual({ width: 11.69, height: 16.54 });
      expect(resolvePaperDimensionsInches('Letter')).toEqual({ width: 8.5, height: 11 });
      expect(resolvePaperDimensionsInches('B5')).toEqual({ width: 6.93, height: 9.84 });
    });

    it('resolves margins and expands narrow/none vertical margins when header/footer is enabled', () => {
      expect(resolveMarginsInches('normal', false)).toEqual({
        top: 0.78,
        bottom: 0.78,
        left: 0.75,
        right: 0.75,
      });
      expect(resolveMarginsInches('narrow', false)).toEqual({
        top: 0.5,
        bottom: 0.5,
        left: 0.45,
        right: 0.45,
      });
      expect(resolveMarginsInches('narrow', true)).toEqual({
        top: 0.58,
        bottom: 0.58,
        left: 0.45,
        right: 0.45,
      });
      expect(resolveMarginsInches('wide', false)).toEqual({
        top: 0.95,
        bottom: 0.95,
        left: 1.15,
        right: 1.15,
      });
      expect(resolveMarginsInches('none', false)).toEqual({
        top: 0,
        bottom: 0,
        left: 0,
        right: 0,
      });
      expect(resolveMarginsInches('none', true)).toEqual({
        top: 0.45,
        bottom: 0.45,
        left: 0,
        right: 0,
      });
    });

    it('disables header/footer when flag is off or all parts are empty', () => {
      const off = buildHeaderFooterTemplates({
        ...BASE_OPTIONS,
        showHeaderFooter: false,
        headerText: 'Should Not Appear',
        pageNumberFormat: 'of-total',
      });
      expect(off.displayHeaderFooter).toBe(false);

      const empty = buildHeaderFooterTemplates({
        ...BASE_OPTIONS,
        showHeaderFooter: true,
        headerText: '   ',
        footerText: '',
        pageNumberFormat: 'none',
      });
      expect(empty.displayHeaderFooter).toBe(false);
    });

    it('escapes HTML entities in header/footer text and renders pageNumber/totalPages tokens', () => {
      const ofTotal = buildHeaderFooterTemplates({
        ...BASE_OPTIONS,
        showHeaderFooter: true,
        headerText: '<script>alert("x")</script> & 机密文档',
        footerText: 'Online Office "内部专用"',
        pageNumberFormat: 'of-total',
      });

      expect(ofTotal.displayHeaderFooter).toBe(true);
      expect(ofTotal.headerTemplate).not.toContain('<script>');
      expect(ofTotal.headerTemplate).toContain('&lt;script&gt;alert(&quot;x&quot;)&lt;/script&gt; &amp; 机密文档');
      expect(ofTotal.footerTemplate).toContain('Online Office &quot;内部专用&quot;');
      expect(ofTotal.footerTemplate).toContain('<span class="pageNumber"></span>');
      expect(ofTotal.footerTemplate).toContain('<span class="totalPages"></span>');

      const simple = buildHeaderFooterTemplates({
        ...BASE_OPTIONS,
        showHeaderFooter: true,
        pageNumberFormat: 'simple',
      });
      expect(simple.displayHeaderFooter).toBe(true);
      expect(simple.headerTemplate).toBe('<span></span>');
      expect(simple.footerTemplate).toContain('<span class="pageNumber"></span>');
      expect(simple.footerTemplate).not.toContain('totalPages');
    });
  });

  const detectedBrowser = findHeadlessBrowserBinary();
  const describeLive = detectedBrowser ? describe : describe.skip;

  describeLive('Live Headless Chromium CDP Integration', () => {
    // A fresh profile on CI pays for Chromium startup and first-use font and
    // print initialization. Validate a real cold print even when filtering to
    // one integration test, then measure the reusable browser independently.
    beforeAll(async () => {
      const coldPdf = await renderHtmlToPdfBuffer({
        title: '首次打印',
        html: '<!DOCTYPE html><html lang="zh-CN"><body><h1>首次打印 · Print test</h1></body></html>',
        options: { ...BASE_OPTIONS, showHeaderFooter: true, pageNumberFormat: 'of-total' },
      });
      const parsedCold = await PDFDocument.load(coldPdf);
      expect(parsedCold.getPageCount()).toBe(1);
      expectVectorText(parsedCold);
    }, 30_000);

    it('renders a warm two-page vector PDF in under 10s, blocks external requests, and supports pageRanges', async () => {
      let ssrfHits = 0;
      const trapServer = http.createServer((_req, res) => {
        ssrfHits += 1;
        res.writeHead(200, { 'Content-Type': 'text/plain' });
        res.end('SECRET_METADATA');
      });
      await new Promise<void>((resolve) => {
        trapServer.listen(0, '127.0.0.1', () => resolve());
      });
      const trapPort = (trapServer.address() as { port: number }).port;

      try {
        const chineseDocHtml = `
          <!DOCTYPE html>
          <html lang="zh-CN">
          <head>
            <meta charset="utf-8" />
            <title>2026 年度产品战略规划书</title>
            <style>
              body {
                font-family: "Microsoft YaHei", "PingFang SC", sans-serif;
                color: #0f172a;
                line-height: 1.7;
                font-size: 14px;
              }
              h1 { color: #1d4ed8; border-bottom: 2px solid #bfdbfe; padding-bottom: 8px; }
              .callout {
                background: #eff6ff;
                border-left: 4px solid #2563eb;
                padding: 12px 16px;
                margin: 16px 0;
                border-radius: 6px;
              }
              table { width: 100%; border-collapse: collapse; margin-top: 16px; }
              th, td { border: 1px solid #cbd5e1; padding: 8px 12px; text-align: left; }
              th { background: #f1f5f9; }
              .page-break { break-after: page; page-break-after: always; }
            </style>
          </head>
          <body>
            <section class="page-break">
              <h1>2026 年度协同办公平台规划</h1>
              <div class="callout">
                <strong>核心目标：</strong>实现媲美飞书文档与 Google Docs 的高清矢量 PDF 服务端打印编译能力。
              </div>
              <p>以下为各核心模块季度交付指标与性能基线：</p>
              <table>
                <thead>
                  <tr><th>模块</th><th>引擎</th><th>状态</th></tr>
                </thead>
                <tbody>
                  <tr><td>文档打印</td><td>Headless Chromium CDP</td><td>矢量渲染</td></tr>
                  <tr><td>网络隔离</td><td>Fetch.requestPaused 拦截</td><td>零外网访问</td></tr>
                  <tr><td>电子表格</td><td>Univer + Yjs CRDT</td><td>已上线</td></tr>
                </tbody>
              </table>
              <img src="${TINY_PNG_DATA_URI}" width="16" height="16" alt="内联图片" />
              <img src="http://169.254.169.254/latest/meta-data" width="16" height="16" alt="aws-ssrf-probe" />
              <img src="http://127.0.0.1:${trapPort}/ssrf-probe" width="16" height="16" alt="local-ssrf-probe" />
            </section>
            <section>
              <h2>第二页：安全隔离与合规架构</h2>
              <p>所有文档内容在独立 BrowserContext 中渲染，禁用 JavaScript 执行并拦截全部外部 HTTP/HTTPS/FILE 请求。</p>
              <svg width="160" height="40" viewBox="0 0 160 40">
                <rect x="0" y="0" width="160" height="40" rx="8" fill="#10b981" />
                <text x="16" y="25" fill="#ffffff" font-size="14">Vector SVG OK</text>
              </svg>
            </section>
          </body>
          </html>
        `;

        const renderOptions: PrintPdfRenderOptions = {
          paperSize: 'A4',
          orientation: 'portrait',
          margins: 'normal',
          scale: 1,
          printBackground: true,
          showHeaderFooter: true,
          headerText: 'Online Edit Office · 机密规划文档',
          footerText: '内部评审版',
          pageNumberFormat: 'of-total',
        };

        const startedAt = performance.now();
        const fullPdf = await renderHtmlToPdfBuffer({
          title: '2026年度产品战略规划书',
          html: chineseDocHtml,
          options: renderOptions,
        });
        const elapsedMs = performance.now() - startedAt;

        expect(elapsedMs).toBeLessThan(10_000);
        expect(ssrfHits).toBe(0);
        expect(fullPdf.subarray(0, 7).toString('ascii')).toMatch(/^%PDF-1\./);
        expect(fullPdf.byteLength).toBeGreaterThan(5 * 1024);
        expect(fullPdf.toString('latin1')).toContain('/Type /Page');

        const parsedFull = await PDFDocument.load(fullPdf);
        expect(parsedFull.getPageCount()).toBe(2);
        expectVectorText(parsedFull);

        const singlePagePdf = await renderHtmlToPdfBuffer({
          title: '2026年度产品战略规划书',
          html: chineseDocHtml,
          options: {
            ...renderOptions,
            pageRanges: '1',
          },
        });

        expect(ssrfHits).toBe(0);
        expect(singlePagePdf.subarray(0, 7).toString('ascii')).toMatch(/^%PDF-1\./);
        expect(singlePagePdf.byteLength).toBeLessThan(fullPdf.byteLength);

        const parsedSingle = await PDFDocument.load(singlePagePdf);
        expect(parsedSingle.getPageCount()).toBe(1);
        expectVectorText(parsedSingle);
      } finally {
        await new Promise<void>((resolve) => trapServer.close(() => resolve()));
      }
    }, 30_000);

    it('serves /api/print/capabilities and /api/print/pdf with auth, validation, and PDF headers', async () => {
      const app = Fastify({ logger: false });
      registerPrintRoutes(app);

      try {
        const capRes = await app.inject({
          method: 'GET',
          url: '/api/print/capabilities',
        });
        expect(capRes.statusCode).toBe(200);
        const capBody = capRes.json();
        expect(capBody).toEqual(getPrintPdfCapabilities());
        expect(capBody.serverPdfAvailable).toBe(true);
        expect(capBody.engine).toBe('chromium-cdp');

        // Missing X-User-Id -> 401
        const unauthRes = await app.inject({
          method: 'POST',
          url: '/api/print/pdf',
          payload: { title: 'Test', html: '<p>Hello</p>' },
        });
        expect(unauthRes.statusCode).toBe(401);

        // Invalid pageRanges -> 400
        const badRangeRes = await app.inject({
          method: 'POST',
          url: '/api/print/pdf',
          headers: { 'x-user-id': 'user-alice' },
          payload: {
            title: 'Test',
            html: '<p>Hello</p>',
            options: { pageRanges: '1;rm -rf /' },
          },
        });
        expect(badRangeRes.statusCode).toBe(400);

        // Valid compile -> 200 application/pdf
        const okRes = await app.inject({
          method: 'POST',
          url: '/api/print/pdf',
          headers: { 'x-user-id': 'user-alice' },
          payload: {
            title: '中文测试文档',
            html: '<!DOCTYPE html><html><body><h1>测试标题</h1><p>内容正常渲染。</p></body></html>',
            options: {
              paperSize: 'A4',
              orientation: 'portrait',
              margins: 'narrow',
              scale: 1,
              printBackground: true,
              showHeaderFooter: true,
              headerText: '页眉测试',
              pageNumberFormat: 'simple',
            },
          },
        });

        expect(okRes.statusCode).toBe(200);
        expect(okRes.headers['content-type']).toBe('application/pdf');
        expect(okRes.headers['x-print-engine']).toBe('chromium-cdp');
        expect(okRes.headers['cache-control']).toBe('no-store');
        expect(String(okRes.headers['content-disposition'])).toContain(
          `filename*=UTF-8''${encodeURIComponent('中文测试文档.pdf')}`,
        );
        expect(okRes.rawPayload.subarray(0, 7).toString('ascii')).toMatch(/^%PDF-1\./);
      } finally {
        await app.close();
      }
    }, 30_000);

    it('handles concurrent renders through the semaphore and respects landscape paper dimensions', async () => {
      const results = await Promise.all([
        renderHtmlToPdfBuffer({
          title: '横向报表-1',
          html: '<!DOCTYPE html><html><body><h1>横向宽表 1</h1></body></html>',
          options: {
            ...BASE_OPTIONS,
            paperSize: 'Letter',
            orientation: 'landscape',
          },
        }),
        renderHtmlToPdfBuffer({
          title: '横向报表-2',
          html: '<!DOCTYPE html><html><body><h1>横向宽表 2</h1></body></html>',
          options: {
            ...BASE_OPTIONS,
            paperSize: 'A4',
            orientation: 'portrait',
          },
        }),
        renderHtmlToPdfBuffer({
          title: '横向报表-3',
          html: '<!DOCTYPE html><html><body><h1>排队渲染验证 3</h1></body></html>',
          options: {
            ...BASE_OPTIONS,
            paperSize: 'B5',
            orientation: 'landscape',
          },
        }),
      ]);

      expect(results).toHaveLength(3);
      for (const buf of results) {
        expect(buf.subarray(0, 7).toString('ascii')).toMatch(/^%PDF-1\./);
      }

      const landscapeLetter = await PDFDocument.load(results[0]);
      const { width, height } = landscapeLetter.getPage(0).getSize();
      // Letter landscape = 11in x 8.5in = 792pt x 612pt
      expect(width).toBeGreaterThan(height);
      expect(Math.round(width)).toBe(792);
      expect(Math.round(height)).toBe(612);
    }, 30_000);
  });
});
