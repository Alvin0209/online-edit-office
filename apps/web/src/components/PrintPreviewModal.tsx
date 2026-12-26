import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertCircle,
  Check,
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  FileText,
  Layers,
  Loader2,
  Maximize2,
  Minus,
  Plus,
  Presentation,
  Printer,
  RefreshCw,
  RotateCcw,
  Shield,
  Sparkles,
  X,
} from 'lucide-react';
import { api } from '../api';
import type {
  PrintCapabilitiesResponse,
  PrintMarginPreset,
  PrintOrientation,
  PrintPageNumberFormat,
  PrintPaperSize,
} from '../apiTypes';
import {
  PAPER_MM,
  type ExcelPrintFitMode,
  type PptPrintLayout,
  type PrintDocumentSource,
  type PrintSettings,
  buildPrintableHtml,
  downloadBlobFile,
  getDefaultPrintSettings,
  getPaperDimensionsMm,
  printHtmlInZeroUrlIframe,
  printPdfBlobInHiddenIframe,
  toServerPdfOptions,
  validatePageRangesInput,
} from '../print/printEngine';
import '../styles/print-preview.css';

export interface PrintPreviewModalProps {
  source: PrintDocumentSource;
  userId: string;
  onClose: () => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

const FALLBACK_CAPABILITIES: PrintCapabilitiesResponse = {
  serverPdfAvailable: false,
  engine: 'client-fallback',
  browserName: null,
};

let cachedCapabilities: PrintCapabilitiesResponse | null = null;
let capabilitiesInFlight: Promise<PrintCapabilitiesResponse> | null = null;

async function resolvePrintCapabilities(): Promise<PrintCapabilitiesResponse> {
  if (cachedCapabilities) return cachedCapabilities;
  if (!capabilitiesInFlight) {
    capabilitiesInFlight = api
      .getPrintCapabilities()
      .then((res) => {
        cachedCapabilities = res;
        return res;
      })
      .catch(() => {
        cachedCapabilities = FALLBACK_CAPABILITIES;
        return FALLBACK_CAPABILITIES;
      })
      .finally(() => {
        capabilitiesInFlight = null;
      });
  }
  return capabilitiesInFlight;
}

const PAPER_ORDER: PrintPaperSize[] = ['A4', 'A3', 'Letter', 'B5'];

const MARGIN_OPTIONS: Array<{ value: PrintMarginPreset; label: string }> = [
  { value: 'normal', label: '常规' },
  { value: 'narrow', label: '窄' },
  { value: 'wide', label: '宽' },
  { value: 'none', label: '无' },
];

const MARGIN_LABELS: Record<PrintMarginPreset, string> = {
  normal: '常规边距',
  narrow: '窄边距',
  wide: '宽边距',
  none: '无边距',
};

const EXCEL_FIT_OPTIONS: Array<{ value: ExcelPrintFitMode; label: string }> = [
  { value: 'none', label: '实际大小' },
  { value: 'fit-width', label: '所有列缩至一页宽' },
  { value: 'fit-page', label: '整表缩至一页' },
];

const PPT_LAYOUT_OPTIONS: Array<{ value: PptPrintLayout; label: string; desc: string }> = [
  { value: '1-slide', label: '单页全幅', desc: '1 页/张' },
  { value: '2-handout', label: '2 张讲义', desc: '双页竖排' },
  { value: '4-handout', label: '4 张讲义', desc: '2×2 网格' },
  { value: 'notes', label: '幻灯片+备注', desc: '含演讲笔记' },
];

const PAGE_NUM_OPTIONS: Array<{ value: PrintPageNumberFormat; label: string }> = [
  { value: 'of-total', label: '第 1 / N 页' },
  { value: 'simple', label: '第 1 页' },
  { value: 'none', label: '不显示' },
];

type PreviewMode = 'pdf' | 'html';
type ZoomMode = 'fit' | number;

function getDocTypeMeta(docType: PrintDocumentSource['docType']): { label: string } {
  switch (docType) {
    case 'doc':
      return { label: 'Word 文档' };
    case 'sheet':
      return { label: 'Excel 表格' };
    case 'slide':
      return { label: 'PPT 演示文稿' };
    case 'pdf':
      return { label: 'PDF 文档' };
  }
}

export function PrintPreviewModal({
  source,
  userId,
  onClose,
  onNotify,
}: PrintPreviewModalProps) {
  const [capabilities, setCapabilities] = useState<PrintCapabilitiesResponse>(
    () => cachedCapabilities ?? FALLBACK_CAPABILITIES,
  );
  const [capsLoaded, setCapsLoaded] = useState<boolean>(() => cachedCapabilities !== null);
  const [settings, setSettings] = useState<PrintSettings>(() => getDefaultPrintSettings(source));
  const [previewMode, setPreviewMode] = useState<PreviewMode>(() =>
    source.docType === 'pdf' || cachedCapabilities?.serverPdfAvailable ? 'pdf' : 'html',
  );
  const [pdfBlobUrl, setPdfBlobUrl] = useState<string | null>(null);
  const [previewHtml, setPreviewHtml] = useState<string>('');
  const [compilingPdf, setCompilingPdf] = useState<boolean>(false);
  const [pdfError, setPdfError] = useState<string | null>(null);
  const [printing, setPrinting] = useState<boolean>(false);
  const [downloading, setDownloading] = useState<boolean>(false);
  const [zoomMode, setZoomMode] = useState<ZoomMode>('fit');
  const [stageWidth, setStageWidth] = useState<number>(960);
  const [iframeContentHeight, setIframeContentHeight] = useState<number>(0);
  const [advancedOpen, setAdvancedOpen] = useState<boolean>(false);
  const [compileNonce, setCompileNonce] = useState<number>(0);

  const stageRef = useRef<HTMLDivElement | null>(null);
  const previewIframeRef = useRef<HTMLIFrameElement | null>(null);
  const pdfBlobRef = useRef<{ blob: Blob; sig: string } | null>(null);
  const activePdfUrlRef = useRef<string | null>(null);
  const activeAbortRef = useRef<AbortController | null>(null);
  const printingRef = useRef<boolean>(false);

  const serverPdfAvailable = capabilities.serverPdfAvailable;
  const isPdfDoc = source.docType === 'pdf';
  const isSlideFullBleed = source.docType === 'slide' && settings.pptLayout === '1-slide';
  const pageRangeValidation = useMemo(
    () => validatePageRangesInput(settings.pageRanges),
    [settings.pageRanges],
  );

  const settingsSig = useMemo(() => JSON.stringify(settings), [settings]);

  const sheetCount = useMemo(() => {
    if (source.docType !== 'sheet') return 0;
    const ids =
      source.snapshot.sheetOrder.length > 0
        ? source.snapshot.sheetOrder
        : Object.keys(source.snapshot.sheets);
    return ids.filter((id) => source.snapshot.sheets[id] && source.snapshot.sheets[id].hidden !== 1)
      .length;
  }, [source]);

  const updateSettings = useCallback((patch: Partial<PrintSettings>) => {
    setSettings((prev) => ({ ...prev, ...patch }));
    if (
      patch.orientation !== undefined ||
      patch.paperSize !== undefined ||
      patch.pptLayout !== undefined
    ) {
      setZoomMode('fit');
    }
  }, []);

  const replacePdfBlobUrl = useCallback((nextBlob: Blob | null, sig: string) => {
    if (activePdfUrlRef.current) {
      URL.revokeObjectURL(activePdfUrlRef.current);
      activePdfUrlRef.current = null;
    }
    if (!nextBlob) {
      pdfBlobRef.current = null;
      setPdfBlobUrl(null);
      return;
    }
    const url = URL.createObjectURL(nextBlob);
    activePdfUrlRef.current = url;
    pdfBlobRef.current = { blob: nextBlob, sig };
    setPdfBlobUrl(url);
  }, []);

  // Cleanup blob URL and inflight requests on unmount
  useEffect(() => {
    return () => {
      activeAbortRef.current?.abort();
      if (activePdfUrlRef.current) {
        URL.revokeObjectURL(activePdfUrlRef.current);
        activePdfUrlRef.current = null;
      }
    };
  }, []);

  // Detect print capabilities once on mount (cached at module scope)
  useEffect(() => {
    if (cachedCapabilities) {
      setCapabilities(cachedCapabilities);
      setCapsLoaded(true);
      if (cachedCapabilities.serverPdfAvailable || source.docType === 'pdf') {
        setPreviewMode('pdf');
      }
      return;
    }
    let alive = true;
    void resolvePrintCapabilities().then((caps) => {
      if (!alive) return;
      setCapabilities(caps);
      setCapsLoaded(true);
      if (caps.serverPdfAvailable && source.docType !== 'pdf') {
        setPreviewMode('pdf');
      }
    });
    return () => {
      alive = false;
    };
  }, [source.docType]);

  // Track stage width for crisp auto-fit zoom in HTML preview mode
  useEffect(() => {
    const node = stageRef.current;
    if (!node) return;
    const updateWidth = () => {
      const rect = node.getBoundingClientRect();
      if (rect.width > 0) setStageWidth(rect.width);
    };
    updateWidth();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(updateWidth);
    ro.observe(node);
    return () => ro.disconnect();
  }, []);

  // Build instant HTML preview whenever in 'html' preview mode (or as quick backup)
  useEffect(() => {
    if (source.docType === 'pdf') return;
    if (previewMode !== 'html') return;
    let alive = true;
    void buildPrintableHtml(source, settings, 'preview').then((html) => {
      if (alive) setPreviewHtml(html);
    });
    return () => {
      alive = false;
    };
  }, [source, settings, previewMode]);

  // Compile PDF for native PDF documents
  useEffect(() => {
    if (source.docType !== 'pdf') return;
    let alive = true;
    setCompilingPdf(true);
    setPdfError(null);

    void source
      .buildPdfBytes(settings.pdfIncludeAnnotations)
      .then((bytes) => {
        if (!alive) return;
        const copy = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        const blob = new Blob([copy], { type: 'application/pdf' });
        replacePdfBlobUrl(blob, settingsSig);
      })
      .catch((err) => {
        if (!alive) return;
        setPdfError((err as Error)?.message || '生成 PDF 打印预览失败');
      })
      .finally(() => {
        if (alive) setCompilingPdf(false);
      });

    return () => {
      alive = false;
    };
  }, [source, settings.pdfIncludeAnnotations, settingsSig, compileNonce, replacePdfBlobUrl]);

  // Debounced server Chromium Vector PDF compilation for doc / sheet / slide
  useEffect(() => {
    if (source.docType === 'pdf') return;
    if (!capsLoaded || !serverPdfAvailable || previewMode !== 'pdf') return;
    if (settings.pageRangeMode === 'custom' && !pageRangeValidation.valid) return;

    const controller = new AbortController();
    activeAbortRef.current?.abort();
    activeAbortRef.current = controller;

    const timer = window.setTimeout(() => {
      setCompilingPdf(true);
      setPdfError(null);
      void (async () => {
        try {
          const html = await buildPrintableHtml(source, settings, 'server-pdf');
          if (controller.signal.aborted) return;
          const options = toServerPdfOptions(settings, source);
          const blob = await api.compilePrintPdf(
            userId,
            {
              title: source.docTitle || '未命名文档',
              html,
              options,
            },
            controller.signal,
          );
          if (controller.signal.aborted) return;
          replacePdfBlobUrl(blob, settingsSig);
        } catch (err) {
          if (controller.signal.aborted) return;
          const msg = (err as Error)?.message || '服务端矢量 PDF 引擎暂不可用';
          setPdfError(msg);
          setPreviewMode('html');
        } finally {
          if (!controller.signal.aborted) {
            setCompilingPdf(false);
          }
        }
      })();
    }, 320);

    return () => {
      window.clearTimeout(timer);
      controller.abort();
    };
  }, [
    source,
    settings,
    settingsSig,
    userId,
    capsLoaded,
    serverPdfAvailable,
    previewMode,
    pageRangeValidation.valid,
    compileNonce,
    replacePdfBlobUrl,
  ]);

  const ensureCompiledPdfBlob = useCallback(async (): Promise<Blob> => {
    if (pdfBlobRef.current && pdfBlobRef.current.sig === settingsSig) {
      return pdfBlobRef.current.blob;
    }

    if (source.docType === 'pdf') {
      const bytes = await source.buildPdfBytes(settings.pdfIncludeAnnotations);
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const blob = new Blob([copy], { type: 'application/pdf' });
      replacePdfBlobUrl(blob, settingsSig);
      return blob;
    }

    setCompilingPdf(true);
    try {
      const html = await buildPrintableHtml(source, settings, 'server-pdf');
      const options = toServerPdfOptions(settings, source);
      const blob = await api.compilePrintPdf(userId, {
        title: source.docTitle || '未命名文档',
        html,
        options,
      });
      replacePdfBlobUrl(blob, settingsSig);
      return blob;
    } finally {
      setCompilingPdf(false);
    }
  }, [source, settings, settingsSig, userId, replacePdfBlobUrl]);

  const handlePrintNow = useCallback(async () => {
    if (printingRef.current) return;
    if (source.docType !== 'pdf' && settings.pageRangeMode === 'custom' && !pageRangeValidation.valid) {
      onNotify?.('请检查自定义页码范围格式（例如：1-3, 5）', 'warning');
      return;
    }

    printingRef.current = true;
    setPrinting(true);
    try {
      if (source.docType === 'pdf' || serverPdfAvailable) {
        try {
          const blob = await ensureCompiledPdfBlob();
          await printPdfBlobInHiddenIframe(blob);
          return;
        } catch (err) {
          if (source.docType === 'pdf') {
            throw err;
          }
          // Seamless fallback to client Zero-URL print if server Chromium failed
          onNotify?.('矢量 PDF 服务暂不可用，已自动切换至洁净零网址直打引擎', 'warning');
        }
      }

      const html = await buildPrintableHtml(source, settings, 'client-zero-url');
      await printHtmlInZeroUrlIframe(html, source.docTitle);
    } catch (err) {
      onNotify?.(`打印启动失败：${(err as Error)?.message || '未知错误'}`, 'error');
    } finally {
      printingRef.current = false;
      setPrinting(false);
    }
  }, [source, settings, serverPdfAvailable, pageRangeValidation.valid, ensureCompiledPdfBlob, onNotify]);

  const handleDownloadPdf = useCallback(async () => {
    if (downloading) return;
    if (source.docType !== 'pdf' && settings.pageRangeMode === 'custom' && !pageRangeValidation.valid) {
      onNotify?.('请检查自定义页码范围格式（例如：1-3, 5）', 'warning');
      return;
    }

    setDownloading(true);
    try {
      const blob = await ensureCompiledPdfBlob();
      const base = (source.docTitle || '文档').replace(/\.pdf$/i, '');
      downloadBlobFile(blob, `${base}.pdf`);
      onNotify?.(`已导出高清 PDF：${base}.pdf`, 'success');
    } catch (err) {
      onNotify?.(`导出高清 PDF 失败：${(err as Error)?.message || '未知错误'}`, 'error');
    } finally {
      setDownloading(false);
    }
  }, [downloading, source, settings.pageRangeMode, pageRangeValidation.valid, ensureCompiledPdfBlob, onNotify]);

  // Global keyboard shortcuts inside modal: Esc to close, Ctrl+P / Cmd+P to print
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        if (!printingRef.current) onClose();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'p') {
        e.preventDefault();
        e.stopPropagation();
        void handlePrintNow();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [onClose, handlePrintNow]);

  const handlePptLayoutSelect = (layout: PptPrintLayout) => {
    if (layout === '1-slide') {
      updateSettings({
        pptLayout: layout,
        orientation: 'landscape',
        margins: 'none',
        showHeaderFooter: false,
      });
    } else if (layout === '4-handout') {
      updateSettings({
        pptLayout: layout,
        orientation: 'landscape',
        margins: 'narrow',
      });
    } else {
      updateSettings({
        pptLayout: layout,
        orientation: 'portrait',
        margins: 'narrow',
      });
    }
  };

  // Compute HTML preview scale
  const paperDims = getPaperDimensionsMm(settings.paperSize, settings.orientation);
  const paperNaturalWidthPx = (paperDims.width / 25.4) * 96;
  const paperNaturalHeightPx = (paperDims.height / 25.4) * 96;
  const effectiveIframeWidth = Math.round(paperNaturalWidthPx + 48);
  const minIframeHeight = Math.round(Math.max(760, paperNaturalHeightPx + 96));
  const effectiveIframeHeight = Math.max(minIframeHeight, iframeContentHeight);

  const handlePreviewIframeLoad = useCallback(() => {
    const iframe = previewIframeRef.current;
    if (!iframe) return;
    try {
      const doc = iframe.contentDocument;
      if (!doc) return;
      const bodyH = doc.body?.scrollHeight ?? 0;
      const rootH = doc.documentElement?.scrollHeight ?? 0;
      const measured = Math.max(bodyH, rootH);
      if (measured > 0) {
        setIframeContentHeight(measured + 24);
      }
    } catch {
      // ignore cross-origin guards
    }
  }, []);

  useEffect(() => {
    setIframeContentHeight(0);
  }, [previewHtml]);

  const computedHtmlZoom = useMemo(() => {
    if (zoomMode !== 'fit') return zoomMode;
    const avail = Math.max(320, stageWidth - 64);
    const fit = Math.min(1, avail / effectiveIframeWidth);
    return Math.max(0.45, Math.round(fit * 100) / 100);
  }, [zoomMode, stageWidth, effectiveIframeWidth]);

  const stepZoom = (delta: number) => {
    const cur = computedHtmlZoom;
    const next = Math.max(0.45, Math.min(1.5, Math.round((cur + delta) * 20) / 20));
    setZoomMode(next);
  };

  const docMeta = getDocTypeMeta(source.docType);
  const statusSummary = useMemo(() => {
    if (source.docType === 'pdf') {
      return settings.pdfIncludeAnnotations
        ? '原始 PDF 页面尺寸 · 包含批注图层'
        : '原始 PDF 页面尺寸 · 仅原文档内容';
    }
    const orientLabel = settings.orientation === 'landscape' ? '横向' : '纵向';
    const marginLabel = MARGIN_LABELS[isSlideFullBleed ? 'none' : settings.margins];
    const extra =
      source.docType === 'slide'
        ? PPT_LAYOUT_OPTIONS.find((item) => item.value === settings.pptLayout)?.label ?? ''
        : source.docType === 'sheet'
          ? EXCEL_FIT_OPTIONS.find((item) => item.value === settings.excelFitMode)?.label ?? ''
          : `${Math.round(settings.scale * 100)}% 缩放`;
    return `${settings.paperSize} · ${orientLabel} · ${marginLabel}${extra ? ` · ${extra}` : ''}`;
  }, [source.docType, settings, isSlideFullBleed]);

  const DocIcon =
    source.docType === 'sheet'
      ? FileSpreadsheet
      : source.docType === 'slide'
        ? Presentation
        : FileText;

  const modalContent = (
    <div
      className="print-studio-backdrop"
      role="dialog"
      aria-modal="true"
      aria-label="打印预览"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !printing) {
          onClose();
        }
      }}
    >
      <div className="print-studio-shell">
        {/* Top Studio Header */}
        <header className="print-studio-header">
          <div className="print-studio-header-left">
            <div className="print-studio-brand">
              <span className="print-studio-brand-icon">
                <Printer size={16} />
              </span>
              <span className="print-studio-brand-title">打印预览</span>
            </div>

            <div className="print-studio-doc-pill" title={source.docTitle}>
              <DocIcon size={13} />
              <span className="print-studio-doc-name">{source.docTitle || '未命名文档'}</span>
              <span className="print-studio-doc-kind">{docMeta.label}</span>
            </div>

            {isPdfDoc ? (
              <span className="print-engine-badge is-vector">
                <span className="print-engine-dot" />
                原生 PDF 引擎
              </span>
            ) : serverPdfAvailable ? (
              <span className="print-engine-badge is-vector">
                <span className="print-engine-dot" />
                高保真矢量 PDF 引擎（{capabilities.browserName || 'Chromium'}）
              </span>
            ) : (
              <span className="print-engine-badge is-clean">
                <span className="print-engine-dot" />
                洁净零网址直打引擎
              </span>
            )}
          </div>

          <div className="print-studio-header-center">
            {serverPdfAvailable && !isPdfDoc && (
              <div className="print-segmented-control" role="tablist" aria-label="预览模式">
                <button
                  type="button"
                  role="tab"
                  aria-selected={previewMode === 'pdf'}
                  className={`print-segmented-btn ${previewMode === 'pdf' ? 'is-active' : ''}`}
                  onClick={() => {
                    setPdfError(null);
                    setPreviewMode('pdf');
                  }}
                >
                  <Sparkles size={13} />
                  真实 PDF 分页
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={previewMode === 'html'}
                  className={`print-segmented-btn ${previewMode === 'html' ? 'is-active' : ''}`}
                  onClick={() => setPreviewMode('html')}
                >
                  <Layers size={13} />
                  极速纸张预览
                </button>
              </div>
            )}
          </div>

          <div className="print-studio-header-right">
            <span className="print-kbd-hint" aria-hidden="true">
              <kbd>Ctrl</kbd>+<kbd>P</kbd> 打印
            </span>
            <button
              type="button"
              className="print-close-btn"
              onClick={onClose}
              title="关闭打印预览 (Esc)"
              aria-label="关闭打印预览"
            >
              <X size={17} />
            </button>
          </div>
        </header>

        {/* Main Split Workspace */}
        <div className="print-studio-body">
          {/* Left Preview Stage */}
          <section className="print-studio-stage" ref={stageRef}>
            {compilingPdf && <div className="print-progress-bar" aria-label="正在编译矢量 PDF" />}

            {pdfError && (
              <div className="print-fallback-banner" role="status">
                <AlertCircle size={15} />
                <span className="print-fallback-text">
                  {isPdfDoc
                    ? `PDF 渲染异常：${pdfError}`
                    : `矢量 PDF 编译受限（${pdfError}），已平滑切换至洁净纸张预览。`}
                </span>
                <button
                  type="button"
                  className="print-fallback-retry"
                  onClick={() => {
                    setPdfError(null);
                    if (!isPdfDoc && serverPdfAvailable) setPreviewMode('pdf');
                    setCompileNonce((n) => n + 1);
                  }}
                >
                  <RefreshCw size={12} />
                  重试
                </button>
              </div>
            )}

            {isPdfDoc || (serverPdfAvailable && previewMode === 'pdf') ? (
              <div className="print-pdf-stage-wrap">
                {pdfBlobUrl ? (
                  <iframe
                    className="print-pdf-iframe"
                    src={pdfBlobUrl}
                    title={isPdfDoc ? 'PDF 打印预览' : '高保真矢量 PDF 打印预览'}
                  />
                ) : (
                  <div className="print-stage-placeholder">
                    <Loader2 size={26} className="print-spin" />
                    <strong>正在编译高保真矢量 PDF 预览…</strong>
                    <span>真实分页、矢量字体与精确边距，彻底告别浏览器网址页脚</span>
                  </div>
                )}
              </div>
            ) : (
              <div className="print-html-stage-wrap">
                <div className="print-html-scroll">
                  <div
                    className="print-html-zoom-frame"
                    style={{
                      width: `${Math.round(effectiveIframeWidth * computedHtmlZoom)}px`,
                      height: `${Math.round(effectiveIframeHeight * computedHtmlZoom)}px`,
                    }}
                  >
                    <iframe
                      ref={previewIframeRef}
                      className="print-html-iframe"
                      srcDoc={previewHtml}
                      title="实时纸张打印预览"
                      onLoad={handlePreviewIframeLoad}
                      style={{
                        width: `${effectiveIframeWidth}px`,
                        height: `${effectiveIframeHeight}px`,
                        transform: `scale(${computedHtmlZoom})`,
                        transformOrigin: 'top left',
                      }}
                    />
                  </div>
                </div>

                {/* Floating Zoom Controls */}
                <div className="print-floating-bar">
                  <div className="print-zoom-pill" role="toolbar" aria-label="预览缩放">
                    <button
                      type="button"
                      className="print-zoom-icon-btn"
                      onClick={() => stepZoom(-0.1)}
                      title="缩小"
                      aria-label="缩小"
                    >
                      <Minus size={13} />
                    </button>
                    {([0.65, 0.85, 1] as const).map((preset) => (
                      <button
                        key={preset}
                        type="button"
                        className={`print-zoom-chip ${zoomMode === preset ? 'is-active' : ''}`}
                        onClick={() => setZoomMode(preset)}
                      >
                        {Math.round(preset * 100)}%
                      </button>
                    ))}
                    <button
                      type="button"
                      className={`print-zoom-chip ${zoomMode === 'fit' ? 'is-active' : ''}`}
                      onClick={() => setZoomMode('fit')}
                      title="自动适应窗口宽度"
                    >
                      <Maximize2 size={11} />
                      适应
                    </button>
                    <button
                      type="button"
                      className="print-zoom-icon-btn"
                      onClick={() => stepZoom(0.1)}
                      title="放大"
                      aria-label="放大"
                    >
                      <Plus size={13} />
                    </button>
                  </div>

                  <div className="print-status-pill">{statusSummary}</div>
                </div>
              </div>
            )}
          </section>

          {/* Right Office Print Settings Sidebar */}
          <aside className="print-studio-sidebar" aria-label="打印设置">
            <div className="print-sidebar-scroll">
              {source.docType === 'pdf' ? (
                <>
                  <div className="print-section-card">
                    <div className="print-section-title">PDF 批注与图层</div>
                    <label
                      className={`print-switch-row ${!source.hasAnnotations ? 'is-disabled' : ''}`}
                    >
                      <div className="print-switch-meta">
                        <span className="print-switch-label">包含协同批注</span>
                        <span className="print-switch-sub">
                          {source.hasAnnotations
                            ? '展平高清中文便利贴、高亮与自由手写批注'
                            : '当前 PDF 暂无协同批注'}
                        </span>
                      </div>
                      <input
                        type="checkbox"
                        className="print-toggle-input"
                        checked={settings.pdfIncludeAnnotations}
                        disabled={!source.hasAnnotations}
                        onChange={(e) =>
                          updateSettings({ pdfIncludeAnnotations: e.target.checked })
                        }
                      />
                      <span className="print-toggle-track" aria-hidden="true" />
                    </label>
                  </div>

                  <div className="print-info-callout">
                    <Check size={15} />
                    <div>
                      <strong>原生矢量保真</strong>
                      <p>
                        保留原 PDF 的纸张规格、物理页边距与嵌入字体，打印时由系统 PDF 渲染管线直接输出，无任何浏览器页眉页脚干扰。
                      </p>
                    </div>
                  </div>
                </>
              ) : (
                <>
                  {/* Paper Size & Orientation */}
                  <div className="print-section-card">
                    <div className="print-section-head">
                      <span className="print-section-title">纸张与方向</span>
                      <button
                        type="button"
                        className="print-reset-link"
                        title="恢复推荐打印默认设置"
                        onClick={() => setSettings(getDefaultPrintSettings(source))}
                      >
                        <RotateCcw size={11} />
                        重置
                      </button>
                    </div>

                    <div className="print-field">
                      <label className="print-field-label" htmlFor="print-paper-select">
                        纸张大小
                      </label>
                      <select
                        id="print-paper-select"
                        className="print-select"
                        value={settings.paperSize}
                        onChange={(e) =>
                          updateSettings({ paperSize: e.target.value as PrintPaperSize })
                        }
                      >
                        {PAPER_ORDER.map((size) => (
                          <option key={size} value={size}>
                            {PAPER_MM[size].label}
                          </option>
                        ))}
                      </select>
                    </div>

                    <div className="print-field">
                      <span className="print-field-label">页面方向</span>
                      <div className="print-seg-group cols-2">
                        {(
                          [
                            { value: 'portrait', label: '纵向' },
                            { value: 'landscape', label: '横向' },
                          ] as Array<{ value: PrintOrientation; label: string }>
                        ).map((opt) => (
                          <button
                            key={opt.value}
                            type="button"
                            className={`print-seg-item ${settings.orientation === opt.value ? 'is-active' : ''}`}
                            onClick={() => updateSettings({ orientation: opt.value })}
                          >
                            <span
                              className={`print-orient-glyph ${opt.value === 'landscape' ? 'is-land' : ''}`}
                              aria-hidden="true"
                            />
                            {opt.label}
                          </button>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* PPT Specific Controls */}
                  {source.docType === 'slide' && (
                    <div className="print-section-card">
                      <div className="print-section-head">
                        <span className="print-section-title">幻灯片排版</span>
                        <span className="print-count-badge">共 {source.slides.length} 页</span>
                      </div>

                      <div className="print-ppt-layout-grid">
                        {PPT_LAYOUT_OPTIONS.map((opt) => (
                          <button
                            key={opt.value}
                            type="button"
                            className={`print-ppt-card ${settings.pptLayout === opt.value ? 'is-active' : ''}`}
                            onClick={() => handlePptLayoutSelect(opt.value)}
                          >
                            <span className="print-ppt-card-title">{opt.label}</span>
                            <span className="print-ppt-card-desc">{opt.desc}</span>
                          </button>
                        ))}
                      </div>

                      <label className="print-switch-row compact">
                        <span className="print-switch-label">显示幻灯片页码</span>
                        <input
                          type="checkbox"
                          className="print-toggle-input"
                          checked={settings.pptShowSlideNumber}
                          onChange={(e) =>
                            updateSettings({ pptShowSlideNumber: e.target.checked })
                          }
                        />
                        <span className="print-toggle-track" aria-hidden="true" />
                      </label>
                    </div>
                  )}

                  {/* Excel Specific Controls */}
                  {source.docType === 'sheet' && (
                    <div className="print-section-card">
                      <div className="print-section-head">
                        <span className="print-section-title">电子表格设置</span>
                        <span className="print-count-badge">{sheetCount} 个工作表</span>
                      </div>

                      <div className="print-field">
                        <span className="print-field-label">打印范围</span>
                        <div className="print-seg-group cols-2">
                          <button
                            type="button"
                            className={`print-seg-item ${settings.excelScope === 'active' ? 'is-active' : ''}`}
                            onClick={() => updateSettings({ excelScope: 'active' })}
                          >
                            当前工作表
                          </button>
                          <button
                            type="button"
                            className={`print-seg-item ${settings.excelScope === 'all' ? 'is-active' : ''}`}
                            onClick={() => updateSettings({ excelScope: 'all' })}
                          >
                            全部工作表
                          </button>
                        </div>
                      </div>

                      <div className="print-field">
                        <label className="print-field-label" htmlFor="print-excel-fit">
                          缩放适配
                        </label>
                        <select
                          id="print-excel-fit"
                          className="print-select"
                          value={settings.excelFitMode}
                          onChange={(e) =>
                            updateSettings({ excelFitMode: e.target.value as ExcelPrintFitMode })
                          }
                        >
                          {EXCEL_FIT_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div className="print-toggle-stack">
                        <label className="print-switch-row compact">
                          <span className="print-switch-label">重复冻结表头</span>
                          <input
                            type="checkbox"
                            className="print-toggle-input"
                            checked={settings.excelRepeatHeaders}
                            onChange={(e) =>
                              updateSettings({ excelRepeatHeaders: e.target.checked })
                            }
                          />
                          <span className="print-toggle-track" aria-hidden="true" />
                        </label>
                        <label className="print-switch-row compact">
                          <span className="print-switch-label">显示网格线</span>
                          <input
                            type="checkbox"
                            className="print-toggle-input"
                            checked={settings.excelShowGridlines}
                            onChange={(e) =>
                              updateSettings({ excelShowGridlines: e.target.checked })
                            }
                          />
                          <span className="print-toggle-track" aria-hidden="true" />
                        </label>
                        <label className="print-switch-row compact">
                          <span className="print-switch-label">显示行列号 (A/1)</span>
                          <input
                            type="checkbox"
                            className="print-toggle-input"
                            checked={settings.excelShowRowColHeaders}
                            onChange={(e) =>
                              updateSettings({ excelShowRowColHeaders: e.target.checked })
                            }
                          />
                          <span className="print-toggle-track" aria-hidden="true" />
                        </label>
                      </div>
                    </div>
                  )}

                  {/* Margins, Scale & Background */}
                  <div className="print-section-card">
                    <div className="print-section-title">页边距与画面</div>

                    <div className="print-field">
                      <span className="print-field-label">
                        页边距
                        {isSlideFullBleed && (
                          <span className="print-inline-note">（单页全幅自动无边距）</span>
                        )}
                      </span>
                      <div className="print-seg-group cols-4">
                        {MARGIN_OPTIONS.map((opt) => (
                          <button
                            key={opt.value}
                            type="button"
                            disabled={isSlideFullBleed}
                            className={`print-seg-item ${(isSlideFullBleed ? 'none' : settings.margins) === opt.value ? 'is-active' : ''}`}
                            onClick={() => updateSettings({ margins: opt.value })}
                          >
                            {opt.label}
                          </button>
                        ))}
                      </div>
                    </div>

                    {!isSlideFullBleed && (
                      <div className="print-field">
                        <div className="print-slider-head">
                          <label className="print-field-label" htmlFor="print-scale-range">
                            内容缩放
                          </label>
                          <button
                            type="button"
                            className="print-scale-val"
                            title="点击重置为 100%"
                            onClick={() => updateSettings({ scale: 1 })}
                          >
                            {Math.round(settings.scale * 100)}%
                          </button>
                        </div>
                        <input
                          id="print-scale-range"
                          type="range"
                          className="print-range-slider"
                          min={60}
                          max={140}
                          step={5}
                          value={Math.round(settings.scale * 100)}
                          onChange={(e) =>
                            updateSettings({ scale: Number(e.target.value) / 100 })
                          }
                        />
                      </div>
                    )}

                    <label className="print-switch-row compact">
                      <span className="print-switch-label">打印背景色与底纹</span>
                      <input
                        type="checkbox"
                        className="print-toggle-input"
                        checked={isSlideFullBleed ? true : settings.printBackground}
                        disabled={isSlideFullBleed}
                        onChange={(e) => updateSettings({ printBackground: e.target.checked })}
                      />
                      <span className="print-toggle-track" aria-hidden="true" />
                    </label>
                  </div>

                  {/* Header & Footer */}
                  <div className="print-section-card">
                    <label
                      className={`print-switch-row compact ${isSlideFullBleed ? 'is-disabled' : ''}`}
                    >
                      <span className="print-section-title" style={{ margin: 0 }}>
                        页眉与页脚
                      </span>
                      <input
                        type="checkbox"
                        className="print-toggle-input"
                        checked={!isSlideFullBleed && settings.showHeaderFooter}
                        disabled={isSlideFullBleed}
                        onChange={(e) => updateSettings({ showHeaderFooter: e.target.checked })}
                      />
                      <span className="print-toggle-track" aria-hidden="true" />
                    </label>

                    {!isSlideFullBleed && settings.showHeaderFooter && (
                      <div className="print-hf-fields">
                        <div className="print-field">
                          <label className="print-field-label" htmlFor="print-header-text">
                            页眉文字
                          </label>
                          <input
                            id="print-header-text"
                            type="text"
                            className="print-text-input"
                            placeholder="留空则不显示页眉文字"
                            value={settings.headerText}
                            onChange={(e) => updateSettings({ headerText: e.target.value })}
                          />
                        </div>
                        <div className="print-field">
                          <label className="print-field-label" htmlFor="print-footer-text">
                            页脚文字
                          </label>
                          <input
                            id="print-footer-text"
                            type="text"
                            className="print-text-input"
                            placeholder="例如：机密文档 / 部门名称"
                            value={settings.footerText}
                            onChange={(e) => updateSettings({ footerText: e.target.value })}
                          />
                        </div>
                        <div className="print-field">
                          <span className="print-field-label">页码样式</span>
                          <div className="print-seg-group cols-3">
                            {PAGE_NUM_OPTIONS.map((opt) => (
                              <button
                                key={opt.value}
                                type="button"
                                className={`print-seg-item ${settings.pageNumberFormat === opt.value ? 'is-active' : ''}`}
                                onClick={() => updateSettings({ pageNumberFormat: opt.value })}
                              >
                                {opt.label}
                              </button>
                            ))}
                          </div>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Page Ranges & Security Watermark */}
                  <div className="print-section-card">
                    <button
                      type="button"
                      className="print-accordion-trigger"
                      aria-expanded={advancedOpen}
                      onClick={() => setAdvancedOpen((v) => !v)}
                    >
                      <span className="print-accordion-title">
                        <Shield size={13} />
                        页码范围与安全水印
                      </span>
                      {advancedOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                    </button>

                    {advancedOpen && (
                      <div className="print-accordion-body">
                        <div className="print-field">
                          <span className="print-field-label">打印页码</span>
                          <div className="print-seg-group cols-2">
                            <button
                              type="button"
                              className={`print-seg-item ${settings.pageRangeMode === 'all' ? 'is-active' : ''}`}
                              onClick={() => updateSettings({ pageRangeMode: 'all' })}
                            >
                              全部页面
                            </button>
                            <button
                              type="button"
                              className={`print-seg-item ${settings.pageRangeMode === 'custom' ? 'is-active' : ''}`}
                              onClick={() => updateSettings({ pageRangeMode: 'custom' })}
                            >
                              自定义页码
                            </button>
                          </div>
                        </div>

                        {settings.pageRangeMode === 'custom' && (
                          <div className="print-field">
                            <input
                              type="text"
                              className={`print-text-input ${!pageRangeValidation.valid ? 'is-invalid' : ''}`}
                              placeholder="例如：1-3, 5"
                              value={settings.pageRanges}
                              onChange={(e) => updateSettings({ pageRanges: e.target.value })}
                            />
                            {!pageRangeValidation.valid ? (
                              <span className="print-field-error">
                                请输入合法页码，如 1-3, 5
                              </span>
                            ) : !serverPdfAvailable ? (
                              <span className="print-field-hint">
                                当前直打模式下可在系统打印对话框进一步微调页码范围
                              </span>
                            ) : null}
                          </div>
                        )}

                        <div className="print-field">
                          <label className="print-field-label" htmlFor="print-watermark-input">
                            对角安全水印
                          </label>
                          <input
                            id="print-watermark-input"
                            type="text"
                            className="print-text-input"
                            placeholder="例如：内部机密 · 请勿外传"
                            maxLength={48}
                            value={settings.watermarkText}
                            onChange={(e) => updateSettings({ watermarkText: e.target.value })}
                          />
                        </div>
                      </div>
                    )}
                  </div>
                </>
              )}
            </div>

            {/* Sticky Bottom Action Bar */}
            <footer className="print-sidebar-footer">
              <button
                type="button"
                className="print-btn-primary"
                disabled={printing}
                onClick={() => void handlePrintNow()}
              >
                {printing ? <Loader2 size={15} className="print-spin" /> : <Printer size={15} />}
                <span>{printing ? '正在呼起打印…' : '立即打印'}</span>
              </button>

              {(serverPdfAvailable || isPdfDoc) && (
                <button
                  type="button"
                  className="print-btn-secondary"
                  disabled={downloading || printing}
                  onClick={() => void handleDownloadPdf()}
                >
                  {downloading ? (
                    <Loader2 size={15} className="print-spin" />
                  ) : (
                    <Download size={15} />
                  )}
                  <span>{downloading ? '正在导出…' : '导出高清 PDF'}</span>
                </button>
              )}
            </footer>
          </aside>
        </div>
      </div>
    </div>
  );

  if (typeof document === 'undefined') {
    return modalContent;
  }
  return createPortal(modalContent, document.body);
}
