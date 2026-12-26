import type { FastifyInstance } from 'fastify';
import {
  MAX_PRINT_HTML_BYTES,
  type PrintMarginPreset,
  type PrintOrientation,
  type PrintPageNumberFormat,
  type PrintPaperSize,
  type PrintPdfRenderOptions,
  getPrintPdfCapabilities,
  renderHtmlToPdfBuffer,
} from './print-pdf-service.js';

const VALID_PAPER_SIZES = new Set<PrintPaperSize>(['A4', 'A3', 'Letter', 'B5']);
const VALID_ORIENTATIONS = new Set<PrintOrientation>(['portrait', 'landscape']);
const VALID_MARGIN_PRESETS = new Set<PrintMarginPreset>(['normal', 'narrow', 'wide', 'none']);
const VALID_PAGE_NUMBER_FORMATS = new Set<PrintPageNumberFormat>(['none', 'simple', 'of-total']);
const PAGE_RANGES_RE = /^[0-9,\-\s]+$/;

interface RawPrintPdfBody {
  title?: unknown;
  html?: unknown;
  options?: unknown;
}

function sanitizeFileTitle(raw: unknown): string {
  const base = typeof raw === 'string' ? raw.trim() : '';
  const cleaned = base
    .replace(/[\u0000-\u001f\u007f/\\:*?"<>|]/g, '_')
    .replace(/\.pdf$/i, '')
    .trim()
    .slice(0, 120);
  return cleaned || 'document';
}

function parsePrintOptions(
  raw: unknown,
): { ok: true; value: PrintPdfRenderOptions } | { ok: false; message: string } {
  if (raw !== undefined && (typeof raw !== 'object' || raw === null || Array.isArray(raw))) {
    return { ok: false, message: 'options 必须是对象' };
  }

  const obj = (raw ?? {}) as Record<string, unknown>;

  let paperSize: PrintPaperSize = 'A4';
  if (obj.paperSize !== undefined) {
    if (typeof obj.paperSize !== 'string' || !VALID_PAPER_SIZES.has(obj.paperSize as PrintPaperSize)) {
      return { ok: false, message: '不支持的纸张规格，仅支持 A4、A3、Letter、B5' };
    }
    paperSize = obj.paperSize as PrintPaperSize;
  }

  let orientation: PrintOrientation = 'portrait';
  if (obj.orientation !== undefined) {
    if (
      typeof obj.orientation !== 'string' ||
      !VALID_ORIENTATIONS.has(obj.orientation as PrintOrientation)
    ) {
      return { ok: false, message: '不支持的页面方向，仅支持 portrait、landscape' };
    }
    orientation = obj.orientation as PrintOrientation;
  }

  let margins: PrintMarginPreset = 'normal';
  if (obj.margins !== undefined) {
    if (
      typeof obj.margins !== 'string' ||
      !VALID_MARGIN_PRESETS.has(obj.margins as PrintMarginPreset)
    ) {
      return { ok: false, message: '不支持的页边距预设，仅支持 normal、narrow、wide、none' };
    }
    margins = obj.margins as PrintMarginPreset;
  }

  let scale = 1;
  if (obj.scale !== undefined) {
    if (typeof obj.scale !== 'number' || !Number.isFinite(obj.scale) || obj.scale <= 0) {
      return { ok: false, message: '缩放比例 scale 必须是大于 0 的有限数字' };
    }
    scale = Math.max(0.4, Math.min(2, obj.scale));
  }

  let printBackground = true;
  if (obj.printBackground !== undefined) {
    if (typeof obj.printBackground !== 'boolean') {
      return { ok: false, message: 'printBackground 必须是布尔值' };
    }
    printBackground = obj.printBackground;
  }

  let showHeaderFooter = false;
  if (obj.showHeaderFooter !== undefined) {
    if (typeof obj.showHeaderFooter !== 'boolean') {
      return { ok: false, message: 'showHeaderFooter 必须是布尔值' };
    }
    showHeaderFooter = obj.showHeaderFooter;
  }

  let headerText: string | undefined;
  if (obj.headerText !== undefined) {
    if (typeof obj.headerText !== 'string') {
      return { ok: false, message: 'headerText 必须是字符串' };
    }
    headerText = obj.headerText.slice(0, 300);
  }

  let footerText: string | undefined;
  if (obj.footerText !== undefined) {
    if (typeof obj.footerText !== 'string') {
      return { ok: false, message: 'footerText 必须是字符串' };
    }
    footerText = obj.footerText.slice(0, 300);
  }

  let pageNumberFormat: PrintPageNumberFormat = 'none';
  if (obj.pageNumberFormat !== undefined) {
    if (
      typeof obj.pageNumberFormat !== 'string' ||
      !VALID_PAGE_NUMBER_FORMATS.has(obj.pageNumberFormat as PrintPageNumberFormat)
    ) {
      return { ok: false, message: '不支持的页码格式，仅支持 none、simple、of-total' };
    }
    pageNumberFormat = obj.pageNumberFormat as PrintPageNumberFormat;
  }

  let pageRanges: string | undefined;
  if (obj.pageRanges !== undefined) {
    if (typeof obj.pageRanges !== 'string') {
      return { ok: false, message: 'pageRanges 必须是字符串' };
    }
    const trimmed = obj.pageRanges.trim();
    if (trimmed.length > 0) {
      if (trimmed.length > 100 || !PAGE_RANGES_RE.test(trimmed)) {
        return {
          ok: false,
          message: '无效的页码范围格式，仅允许数字、逗号与连字符（如 1-3, 5）',
        };
      }
      pageRanges = trimmed;
    }
  }

  let preferCSSPageSize = false;
  if (obj.preferCSSPageSize !== undefined) {
    if (typeof obj.preferCSSPageSize !== 'boolean') {
      return { ok: false, message: 'preferCSSPageSize 必须是布尔值' };
    }
    preferCSSPageSize = obj.preferCSSPageSize;
  }

  return {
    ok: true,
    value: {
      paperSize,
      orientation,
      margins,
      scale,
      printBackground,
      showHeaderFooter,
      headerText,
      footerText,
      pageNumberFormat,
      pageRanges,
      preferCSSPageSize,
    },
  };
}

export function registerPrintRoutes(app: FastifyInstance): void {
  app.get('/api/print/capabilities', async () => {
    return getPrintPdfCapabilities();
  });

  app.post<{ Body: RawPrintPdfBody }>('/api/print/pdf', async (req, reply) => {
    const rawUserId = req.headers['x-user-id'];
    const userId = (Array.isArray(rawUserId) ? rawUserId[0] : rawUserId)?.trim();
    if (!userId) {
      return reply.code(401).send({
        code: 'UNAUTHORIZED',
        message: '缺少用户身份标识 (X-User-Id)',
      });
    }

    const body = req.body;
    if (!body || typeof body !== 'object' || Array.isArray(body)) {
      return reply.code(400).send({
        code: 'INVALID_BODY',
        message: '请求体格式无效',
      });
    }

    if (body.title !== undefined && typeof body.title !== 'string') {
      return reply.code(400).send({
        code: 'INVALID_TITLE',
        message: 'title 必须是字符串',
      });
    }

    if (typeof body.html !== 'string' || body.html.trim().length === 0) {
      return reply.code(400).send({
        code: 'INVALID_HTML',
        message: 'html 内容不能为空',
      });
    }

    if (body.html.length > MAX_PRINT_HTML_BYTES) {
      return reply.code(413).send({
        code: 'HTML_TOO_LARGE',
        message: '打印文档体积超过 12MB 限制',
      });
    }

    const parsedOptions = parsePrintOptions(body.options);
    if (!parsedOptions.ok) {
      return reply.code(400).send({
        code: 'INVALID_OPTIONS',
        message: parsedOptions.message,
      });
    }

    if (!getPrintPdfCapabilities().serverPdfAvailable) {
      return reply.code(503).send({
        code: 'PRINT_ENGINE_UNAVAILABLE',
        message: '服务端未检测到 Chromium/Edge 渲染器，前端将自动切换洁净零网址直打模式',
      });
    }

    const safeTitle = sanitizeFileTitle(body.title);

    try {
      const pdfBuffer = await renderHtmlToPdfBuffer({
        title: safeTitle,
        html: body.html,
        options: parsedOptions.value,
      });

      reply.header('Content-Type', 'application/pdf');
      reply.header(
        'Content-Disposition',
        `inline; filename="document.pdf"; filename*=UTF-8''${encodeURIComponent(`${safeTitle}.pdf`)}`,
      );
      reply.header('X-Print-Engine', 'chromium-cdp');
      reply.header('Cache-Control', 'no-store');
      reply.header('Access-Control-Expose-Headers', 'Content-Disposition, X-Print-Engine');
      return reply.send(pdfBuffer);
    } catch (err: unknown) {
      const errorObj = err as { statusCode?: number; code?: string; message?: string };
      if (errorObj.code === 'PRINT_ENGINE_UNAVAILABLE' || errorObj.statusCode === 503) {
        return reply.code(503).send({
          code: 'PRINT_ENGINE_UNAVAILABLE',
          message: '服务端未检测到 Chromium/Edge 渲染器，前端将自动切换洁净零网址直打模式',
        });
      }
      if (
        typeof errorObj.message === 'string' &&
        /page range/i.test(errorObj.message)
      ) {
        return reply.code(400).send({
          code: 'INVALID_PAGE_RANGES',
          message: '指定的页码范围超出文档总页数或格式无效',
        });
      }
      const statusCode =
        typeof errorObj.statusCode === 'number' && errorObj.statusCode >= 400
          ? errorObj.statusCode
          : 500;
      req.log.error({ err }, '[print-pdf] failed to compile vector PDF');
      return reply.code(statusCode).send({
        code: 'PRINT_RENDER_FAILED',
        message: errorObj.message || '服务端 PDF 渲染失败',
      });
    }
  });
}
