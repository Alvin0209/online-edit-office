import { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
import { Awareness } from 'y-protocols/awareness';
import * as Y from 'yjs';
import type { ImportWarning } from '@online-office/shared-schema';
import {
  AlertCircle,
  AlertTriangle,
  Check,
  Code2,
  Copy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FileType2,
  Image as ImageIcon,
  Loader2,
  Maximize2,
  Minimize2,
  Presentation,
  RefreshCw,
  RotateCw,
  ShieldCheck,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { IS_DEMO_MODE } from '../demo/localDemoBackend';
import { formatByteSize } from '../i18n';

const DocTipTapPane = lazy(() =>
  import('./DocTipTapPane').then((m) => ({ default: m.DocTipTapPane })),
);
const UniverSheetPane = lazy(() =>
  import('./UniverSheetPane').then((m) => ({ default: m.UniverSheetPane })),
);
const SlideDeckPane = lazy(() =>
  import('./SlideDeckPane').then((m) => ({ default: m.SlideDeckPane })),
);
const PdfAnnotatorPane = lazy(() =>
  import('./PdfAnnotatorPane').then((m) => ({ default: m.PdfAnnotatorPane })),
);

type PreviewKind = 'doc' | 'sheet' | 'slide' | 'pdf' | 'image';

interface PreviewResolveResult {
  ok: boolean;
  cacheId: string;
  previewType: PreviewKind;
  fileName: string;
  extension: string;
  mimeType: string;
  byteSize: number;
  summary: string;
  cached: boolean;
  elapsedMs: number;
  fileStreamUrl: string;
  watermark?: string;
  watermarkLocked?: boolean;
  allowDownload?: boolean;
  allowPrint?: boolean;
  showToolbar?: boolean;
  theme?: 'light' | 'dark';
  warnings?: ImportWarning[];
  yjsUpdateV2Base64?: string;
}

const PREVIEW_TYPE_LABELS: Record<PreviewKind, string> = {
  doc: 'Word 预览',
  sheet: 'Excel 预览',
  slide: 'PPT 预览',
  pdf: 'PDF 预览',
  image: '图片预览',
};

function base64ToUint8Array(b64: string): Uint8Array {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function createReadOnlyStubProvider(ydoc: Y.Doc): HocuspocusProvider {
  const awareness = new Awareness(ydoc);
  const stub = {
    awareness,
    document: ydoc,
    on: () => stub,
    off: () => stub,
    connect: () => {},
    disconnect: () => {},
    destroy: () => {
      awareness.destroy();
    },
  };
  return stub as unknown as HocuspocusProvider;
}

function postParentEvent(payload: Record<string, unknown>): void {
  try {
    if (window.parent && window.parent !== window) {
      window.parent.postMessage({ source: 'online-office-preview', ...payload }, '*');
    }
  } catch {
    // ignore cross-origin postMessage restriction
  }
}

function WatermarkOverlay({
  text,
  theme,
  containerRef,
}: {
  text: string;
  theme: 'light' | 'dark';
  containerRef: React.RefObject<HTMLDivElement | null>;
}) {
  const bgDataUri = useMemo(() => {
    const safe = text
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
    const fill = theme === 'dark' ? 'rgba(226,232,240,0.18)' : 'rgba(71,85,105,0.17)';
    const stroke = theme === 'dark' ? 'rgba(15,23,42,0.28)' : 'rgba(255,255,255,0.28)';
    const width = Math.max(280, Math.min(520, safe.length * 14 + 140));
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="190"><text x="50%" y="50%" text-anchor="middle" dominant-baseline="middle" transform="rotate(-24 ${Math.round(width / 2)} 95)" fill="${fill}" stroke="${stroke}" stroke-width="0.6" paint-order="stroke" font-family="PingFang SC,Microsoft YaHei,sans-serif" font-size="14" font-weight="600">${safe}</text></svg>`;
    return `url("data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}")`;
  }, [text, theme]);

  // Self-healing DOM overlay protected by MutationObserver + periodic computedStyle check
  useEffect(() => {
    const parent = containerRef.current;
    if (!parent || !text.trim()) return;

    let overlay: HTMLDivElement | null = null;
    let disposed = false;
    let restoring = false;

    const lockedCss = (forPrint = false) =>
      [
        `position: ${forPrint ? 'fixed' : 'absolute'} !important`,
        'inset: 0 !important',
        'top: 0 !important',
        'left: 0 !important',
        'right: 0 !important',
        'bottom: 0 !important',
        'width: 100% !important',
        'height: 100% !important',
        'display: block !important',
        'visibility: visible !important',
        'opacity: 1 !important',
        'transform: none !important',
        'filter: none !important',
        'clip: auto !important',
        'clip-path: none !important',
        'pointer-events: none !important',
        'user-select: none !important',
        '-webkit-user-select: none !important',
        'z-index: 2147483000 !important',
        'background-repeat: repeat !important',
        'background-position: 0 0 !important',
        `background-image: ${bgDataUri} !important`,
        'background-size: auto !important',
        '-webkit-print-color-adjust: exact !important',
        'print-color-adjust: exact !important',
      ].join('; ') + ';';

    const mountOverlay = () => {
      if (disposed || restoring) return;
      restoring = true;
      try {
        if (overlay && overlay.parentNode) {
          overlay.parentNode.removeChild(overlay);
        }
        const el = document.createElement('div');
        el.className = 'preview-watermark-layer';
        el.setAttribute('aria-hidden', 'true');
        el.setAttribute('data-wm-guard', Math.random().toString(36).slice(2, 8));
        el.style.cssText = lockedCss();
        parent.appendChild(el);
        overlay = el;
      } finally {
        restoring = false;
      }
    };

    const enforceIntegrity = () => {
      if (disposed || restoring) return;
      if (!overlay || overlay.parentNode !== parent) {
        mountOverlay();
        return;
      }
      const cs = window.getComputedStyle(overlay);
      const pr = parent.getBoundingClientRect();
      const or = overlay.getBoundingClientRect();
      const tampered =
        cs.display === 'none' ||
        cs.visibility !== 'visible' ||
        Number(cs.opacity) < 0.95 ||
        !cs.backgroundImage ||
        cs.backgroundImage === 'none' ||
        cs.clipPath !== 'none' ||
        cs.transform !== 'none' ||
        cs.filter !== 'none' ||
        Number(cs.zIndex) < 2147480000 ||
        (pr.width > 50 && or.width < pr.width * 0.85) ||
        (pr.height > 50 && or.height < pr.height * 0.85);
      if (tampered) {
        mountOverlay();
      }
    };

    mountOverlay();

    const observer = new MutationObserver(() => {
      if (restoring || disposed) return;
      const prev = overlay;
      enforceIntegrity();
      if (overlay !== prev) attachObservers();
    });

    const attachObservers = () => {
      observer.disconnect();
      observer.observe(parent, { childList: true });
      if (overlay) {
        observer.observe(overlay, {
          attributes: true,
          attributeFilter: ['style', 'class', 'hidden', 'id', 'aria-hidden'],
        });
      }
    };
    attachObservers();

    const onBeforePrint = () => {
      if (overlay && !disposed) {
        restoring = true;
        overlay.style.cssText = lockedCss(true);
        restoring = false;
      }
    };
    const onAfterPrint = () => {
      if (overlay && !disposed) {
        restoring = true;
        overlay.style.cssText = lockedCss(false);
        restoring = false;
      }
    };
    window.addEventListener('beforeprint', onBeforePrint);
    window.addEventListener('afterprint', onAfterPrint);

    const timer = window.setInterval(() => {
      const prev = overlay;
      enforceIntegrity();
      if (overlay !== prev) attachObservers();
    }, 1000);

    return () => {
      disposed = true;
      window.removeEventListener('beforeprint', onBeforePrint);
      window.removeEventListener('afterprint', onAfterPrint);
      window.clearInterval(timer);
      observer.disconnect();
      if (overlay && overlay.parentNode) {
        overlay.parentNode.removeChild(overlay);
      }
      overlay = null;
    };
  }, [bgDataUri, containerRef, text]);

  return null;
}

function ImagePreviewPane({ src, fileName }: { src: string; fileName: string }) {
  const [zoom, setZoom] = useState(1);
  const [rotation, setRotation] = useState(0);
  const stageRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    const el = stageRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        const delta = e.deltaY < 0 ? 0.15 : -0.15;
        setZoom((z) => Math.max(0.25, Math.min(4, Number((z + delta).toFixed(2)))));
      }
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, []);

  return (
    <div className="engine-pane preview-image-pane">
      <div className="editor-toolbar preview-image-toolbar">
        <div className="toolbar-group">
          <button
            type="button"
            className="tool-btn"
            onClick={() => setZoom((z) => Math.max(0.25, Number((z - 0.2).toFixed(2))))}
            title="缩小"
          >
            <ZoomOut size={16} />
          </button>
          <span
            className="page-indicator"
            style={{ cursor: 'pointer' }}
            onClick={() => {
              setZoom(1);
              setRotation(0);
            }}
            title="点击还原 100%"
          >
            {Math.round(zoom * 100)}%
          </span>
          <button
            type="button"
            className="tool-btn"
            onClick={() => setZoom((z) => Math.min(4, Number((z + 0.2).toFixed(2))))}
            title="放大"
          >
            <ZoomIn size={16} />
          </button>
          <button
            type="button"
            className="tool-btn"
            onClick={() => setRotation((r) => (r + 90) % 360)}
            title="顺时针旋转 90°"
          >
            <RotateCw size={15} />
          </button>
        </div>
        <span className="muted-text">支持 Ctrl+滚轮缩放与 90° 旋转</span>
      </div>
      <div className="preview-image-stage" ref={stageRef}>
        <img
          src={src}
          alt={fileName}
          className="preview-image-el"
          style={{
            transform: `scale(${zoom}) rotate(${rotation}deg)`,
          }}
        />
      </div>
    </div>
  );
}

/**
 * Standalone iframe-ready URL File Preview Page (`/preview?url=...`).
 *
 * Supported query params:
 * - url / urlB64 : Remote file URL (required; if omitted, shows interactive test playground)
 * - name         : Optional display filename & format hint (helpful for extensionless URLs)
 * - watermark    : Optional diagonal repeating watermark text
 * - toolbar      : '1' (default) | '0' (hide slim header for ultra-clean iframe embedding)
 * - download     : '1' (default) | '0' (hide Download Original button)
 * - theme        : 'light' (default) | 'dark'
 * - refresh      : '1' (bypass preview cache)
 * - sign / exp   : Optional HMAC signature parameters when PREVIEW_SIGN_SECRET is set
 */
export function StandalonePreviewPage() {
  const initialParams = useMemo(() => new URLSearchParams(window.location.search), []);

  const [targetUrl, setTargetUrl] = useState(() => initialParams.get('url') ?? '');
  const [targetUrlB64, setTargetUrlB64] = useState(() => initialParams.get('urlB64') ?? '');
  const [fileNameHint, setFileNameHint] = useState(() => initialParams.get('name') ?? '');
  const [watermark, setWatermark] = useState(() => initialParams.get('watermark') ?? '');
  const [showToolbar, setShowToolbar] = useState(() => initialParams.get('toolbar') !== '0');
  const [allowDownload, setAllowDownload] = useState(() => initialParams.get('download') !== '0');
  const [allowPrint, setAllowPrint] = useState(() => {
    const p = initialParams.get('print');
    if (p !== null) return p !== '0' && p !== 'false';
    return initialParams.get('download') !== '0';
  });
  const [theme, setTheme] = useState<'light' | 'dark'>(() =>
    initialParams.get('theme') === 'dark' ? 'dark' : 'light',
  );
  const [ticketParam, setTicketParam] = useState(() => (initialParams.get('ticket') ?? '').trim());
  const signParam = initialParams.get('sign') ?? '';
  const expParam = initialParams.get('exp') ?? '';
  const previewBodyRef = useRef<HTMLDivElement | null>(null);

  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [resolved, setResolved] = useState<PreviewResolveResult | null>(null);
  const [warningsDismissed, setWarningsDismissed] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [copiedCode, setCopiedCode] = useState(false);
  const reqOptsRef = useRef({ watermark, allowDownload, allowPrint });
  reqOptsRef.current = { watermark, allowDownload, allowPrint };

  // Playground input states when opened without ?url=
  const [draftUrl, setDraftUrl] = useState('');
  const [draftName, setDraftName] = useState('');
  const [draftWatermark, setDraftWatermark] = useState('');

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
  }, [theme]);

  useEffect(() => {
    const onFsChange = () => setIsFullscreen(Boolean(document.fullscreenElement));
    document.addEventListener('fullscreenchange', onFsChange);
    return () => document.removeEventListener('fullscreenchange', onFsChange);
  }, []);

  useEffect(() => {
    if (allowPrint) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'p') {
        e.preventDefault();
        e.stopPropagation();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [allowPrint]);

  const hasTarget = Boolean(ticketParam || targetUrl.trim() || targetUrlB64.trim());

  const fetchPreview = useCallback(
    async (forceRefresh = false) => {
      if (!ticketParam && !targetUrl.trim() && !targetUrlB64.trim()) return;
      setLoading(true);
      setError(null);
      try {
        if (IS_DEMO_MODE) {
          throw new Error(
            '当前为 GitHub Pages 纯静态演示环境，无后端中转服务。请在本地或内网部署后端（npm run dev 或 npm run dev:preview）后使用 URL 预览接口。',
          );
        }

        const qs = new URLSearchParams();
        if (ticketParam) {
          qs.set('ticket', ticketParam);
        } else {
          if (targetUrlB64.trim()) qs.set('urlB64', targetUrlB64.trim());
          else qs.set('url', targetUrl.trim());
          if (fileNameHint.trim()) qs.set('name', fileNameHint.trim());
          const reqWatermark = signParam
            ? (initialParams.get('watermark') ?? '')
            : reqOptsRef.current.watermark;
          const reqDownload = signParam
            ? (initialParams.get('download') ?? '1')
            : reqOptsRef.current.allowDownload
              ? '1'
              : '0';
          if (reqWatermark) qs.set('watermark', reqWatermark);
          qs.set('download', reqDownload);
          qs.set('print', reqOptsRef.current.allowPrint ? '1' : '0');
          if (signParam) qs.set('sign', signParam);
          if (expParam) qs.set('exp', expParam);
        }
        if (forceRefresh || initialParams.get('refresh') === '1') qs.set('refresh', '1');

        const res = await fetch(`/api/preview/resolve?${qs.toString()}`);
        const text = await res.text();
        let data: any = null;
        try {
          data = JSON.parse(text);
        } catch {
          // non-JSON error
        }
        if (!res.ok) {
          throw new Error(data?.message || text || `预览解析失败（HTTP ${res.status}）`);
        }
        const parsed = data as PreviewResolveResult;
        setWarningsDismissed(false);
        setResolved(parsed);
        // Always honor server-authoritative watermark & permission flags
        if (typeof parsed.watermark === 'string') setWatermark(parsed.watermark);
        if (typeof parsed.allowDownload === 'boolean') setAllowDownload(parsed.allowDownload);
        if (typeof parsed.allowPrint === 'boolean') setAllowPrint(parsed.allowPrint);
        if (typeof parsed.showToolbar === 'boolean') setShowToolbar(parsed.showToolbar);
        if (parsed.theme === 'dark' || parsed.theme === 'light') setTheme(parsed.theme);
        document.title = `${parsed.fileName} - 在线预览 · 云协办公`;
        postParentEvent({
          type: 'ready',
          cacheId: parsed.cacheId,
          fileName: parsed.fileName,
          previewType: parsed.previewType,
          byteSize: parsed.byteSize,
          elapsedMs: parsed.elapsedMs,
        });
      } catch (err) {
        const msg = (err as Error).message || '文件预览加载失败';
        setError(msg);
        setResolved(null);
        postParentEvent({ type: 'error', message: msg });
      } finally {
        setLoading(false);
      }
    },
    [ticketParam, targetUrl, targetUrlB64, fileNameHint, initialParams, signParam, expParam],
  );

  useEffect(() => {
    if (hasTarget) {
      void fetchPreview(false);
    }
  }, [hasTarget, fetchPreview]);

  // Build isolated read-only Y.Doc + zero-network stub provider for Office preview engines
  const officeModel = useMemo(() => {
    if (!resolved || resolved.previewType === 'image') return null;
    const ydoc = new Y.Doc({ gc: false });
    let decodeError: string | null = null;
    if (resolved.yjsUpdateV2Base64) {
      try {
        Y.applyUpdateV2(ydoc, base64ToUint8Array(resolved.yjsUpdateV2Base64));
      } catch (err) {
        decodeError = `预览文档数据解码失败：${(err as Error).message || '无效的二进制载荷'}`;
      }
    }
    const stubProvider = createReadOnlyStubProvider(ydoc);
    return { ydoc, stubProvider, decodeError };
  }, [resolved]);

  useEffect(() => {
    return () => {
      if (officeModel) {
        officeModel.stubProvider.destroy();
        officeModel.ydoc.destroy();
      }
    };
  }, [officeModel]);

  const toggleFullscreen = () => {
    if (!document.fullscreenElement) {
      void document.documentElement.requestFullscreen?.();
    } else {
      void document.exitFullscreen?.();
    }
  };

  const renderTypeIcon = (kind: PreviewKind) => {
    if (kind === 'doc') return <FileText size={15} className="icon-doc" />;
    if (kind === 'sheet') return <FileSpreadsheet size={15} className="icon-sheet" />;
    if (kind === 'slide') return <Presentation size={15} className="icon-slide" />;
    if (kind === 'pdf') return <FileType2 size={15} className="icon-pdf" />;
    return <ImageIcon size={15} style={{ color: '#8B5CF6' }} />;
  };

  // Interactive Playground & iframe snippet generator when opened at /preview without ?url=
  if (!hasTarget) {
    const origin = window.location.origin;
    const previewPath = window.location.pathname.endsWith('/preview')
      ? window.location.pathname
      : '/preview';
    const sampleUrl = draftUrl.trim() || 'http://10.1.1.20/files/2026年度技术汇报.pptx';
    const buildPreviewHref = () => {
      const p = new URLSearchParams();
      p.set('url', sampleUrl);
      if (draftName.trim()) p.set('name', draftName.trim());
      if (draftWatermark.trim()) p.set('watermark', draftWatermark.trim());
      if (!showToolbar) p.set('toolbar', '0');
      if (!allowDownload) p.set('download', '0');
      if (theme === 'dark') p.set('theme', 'dark');
      return `${origin}${previewPath}?${p.toString()}`;
    };
    const previewHref = buildPreviewHref();
    const iframeSnippet = `<iframe\n  src="${previewHref}"\n  width="100%"\n  height="760"\n  frameborder="0"\n  allowfullscreen\n></iframe>`;

    return (
      <div className="preview-playground-page">
        <div className="preview-playground-card">
          <div className="preview-pg-head">
            <div className="preview-pg-brand">
              <ShieldCheck size={22} style={{ color: '#2563EB' }} />
              <div>
                <h1>云协办公 · 独立 URL 文件在线预览服务</h1>
                <p>
                  传入任意内网或公网文件 URL，即可通过 <code>iframe</code> 无缝嵌入预览 Word / Excel / PPT / PDF / 图片（纯宽松协议，无数据库依赖）
                </p>
              </div>
            </div>
            <a className="btn btn-ghost btn-sm" href="/">
              <ExternalLink size={14} /> 返回协同工作台
            </a>
          </div>

          <form
            className="preview-pg-form"
            onSubmit={(e) => {
              e.preventDefault();
              if (!draftUrl.trim()) return;
              const p = new URLSearchParams();
              p.set('url', draftUrl.trim());
              if (draftName.trim()) p.set('name', draftName.trim());
              if (draftWatermark.trim()) p.set('watermark', draftWatermark.trim());
              if (!showToolbar) p.set('toolbar', '0');
              if (!allowDownload) p.set('download', '0');
              if (theme === 'dark') p.set('theme', 'dark');
              window.history.pushState({}, '', `${previewPath}?${p.toString()}`);
              setFileNameHint(draftName.trim());
              setWatermark(draftWatermark.trim());
              setTargetUrl(draftUrl.trim());
            }}
          >
                <label className="field-label">
                  目标文件 URL（必填）
                </label>
                <div className="preview-format-chips" aria-label="支持格式">
                  {['.docx', '.xlsx', '.xlsm', '.csv', '.pptx', '.pdf', '.md', '.png / .jpg / .bmp / .svg'].map((ext) => (
                    <span key={ext} className="preview-format-chip">
                      {ext}
                    </span>
                  ))}
                </div>
            <input
              type="url"
              className="text-input"
              required
              placeholder="例如：http://10.1.1.20:8080/files/合同模板.docx 或带参数的下载地址"
              value={draftUrl}
              onChange={(e) => setDraftUrl(e.target.value)}
            />

            <div className="preview-pg-grid">
              <div>
                <label className="field-label">自定义文件名 / 格式提示（可选，无后缀接口推荐填写）</label>
                <input
                  type="text"
                  className="text-input"
                  placeholder="例如：采购审批单.xlsx"
                  value={draftName}
                  onChange={(e) => setDraftName(e.target.value)}
                />
              </div>
              <div>
                <label className="field-label">动态防截屏水印文案（可选）</label>
                <input
                  type="text"
                  className="text-input"
                  placeholder="例如：张明 2026-12-15 内部机密"
                  value={draftWatermark}
                  onChange={(e) => setDraftWatermark(e.target.value)}
                />
              </div>
            </div>

            <div className="preview-pg-toggles">
              <label>
                <input
                  type="checkbox"
                  checked={showToolbar}
                  onChange={(e) => setShowToolbar(e.target.checked)}
                />
                <span>显示顶部预览栏</span>
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={allowDownload}
                  onChange={(e) => setAllowDownload(e.target.checked)}
                />
                <span>允许下载原件</span>
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={theme === 'dark'}
                  onChange={(e) => setTheme(e.target.checked ? 'dark' : 'light')}
                />
                <span>深色外观</span>
              </label>
            </div>

            <div className="preview-pg-actions">
              <button type="submit" className="btn btn-primary" disabled={!draftUrl.trim()}>
                立即打开在线预览
              </button>
              <button
                type="button"
                className="btn btn-ghost"
                onClick={() => {
                  void navigator.clipboard?.writeText(iframeSnippet);
                  setCopiedCode(true);
                  setTimeout(() => setCopiedCode(false), 2000);
                }}
              >
                {copiedCode ? <Check size={14} /> : <Copy size={14} />}
                {copiedCode ? '已复制 iframe 代码' : '复制 iframe 嵌入代码'}
              </button>
            </div>
          </form>

          <div className="preview-pg-codebox">
            <div className="preview-pg-code-title">
              <Code2 size={14} /> 第三方业务系统 iframe 接入示例
            </div>
            <pre>{iframeSnippet}</pre>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className={`preview-shell${!allowDownload ? ' no-download' : ''}${!allowPrint ? ' no-print' : ''}`}>
      {showToolbar && (
        <header className="preview-topbar">
          <div className="preview-topbar-left">
            {resolved ? renderTypeIcon(resolved.previewType) : <ShieldCheck size={16} style={{ color: '#2563EB' }} />}
            <span className="preview-file-title" title={resolved?.fileName || fileNameHint || targetUrl}>
              {resolved?.fileName || fileNameHint || '正在加载预览文件...'}
            </span>
            {resolved && (
              <>
                <span className={`doc-type-badge badge-${resolved.previewType === 'image' ? 'slide' : resolved.previewType}`}>
                  {PREVIEW_TYPE_LABELS[resolved.previewType]}
                </span>
                <span className="muted-text preview-meta-chip">
                  {formatByteSize(resolved.byteSize)} · {resolved.cached ? '缓存秒开' : `${resolved.elapsedMs}ms 解析`}
                </span>
              </>
            )}
          </div>

          <div className="preview-topbar-right">
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              disabled={loading}
              onClick={() => void fetchPreview(true)}
              title="忽略缓存并重新从源地址拉取最新文件"
            >
              <RefreshCw size={13} /> 刷新
            </button>
            {allowDownload && resolved && (
              <a
                className="btn btn-ghost btn-sm"
                href={`${resolved.fileStreamUrl}${resolved.fileStreamUrl.includes('?') ? '&' : '?'}download=1`}
                download={resolved.fileName}
              >
                <Download size={13} /> 下载原件
              </a>
            )}
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              onClick={toggleFullscreen}
              title={isFullscreen ? '退出全屏' : '全屏预览'}
            >
              {isFullscreen ? <Minimize2 size={13} /> : <Maximize2 size={13} />}
              {isFullscreen ? '退出全屏' : '全屏'}
            </button>
          </div>
        </header>
      )}

      <div className="preview-body" ref={previewBodyRef} onContextMenu={watermark.trim() || !allowDownload ? (e) => { if ((e.target as HTMLElement)?.tagName === 'IMG') e.preventDefault(); } : undefined}>
        {loading && (
          <div className="preview-center-state">
            <Loader2 size={30} className="spin-icon" style={{ color: '#2563EB' }} />
            <strong>正在拉取并高保真解析远程文件...</strong>
            <span className="muted-text">{fileNameHint || targetUrl}</span>
          </div>
        )}

        {!loading && error && (
          <div className="preview-center-state preview-error-state">
            <AlertCircle size={34} style={{ color: '#DC2626' }} />
            <strong>文件预览加载失败</strong>
            <p>{error}</p>
            <div style={{ display: 'flex', gap: 10, marginTop: 8 }}>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                onClick={() => void fetchPreview(true)}
              >
                <RefreshCw size={13} /> 重新尝试
              </button>
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                onClick={() => {
                  setTicketParam('');
                  setTargetUrl('');
                  setTargetUrlB64('');
                  setResolved(null);
                  setError(null);
                  window.history.replaceState({}, '', '/preview');
                }}
              >
                更换文件 URL
              </button>
            </div>
          </div>
        )}

        {!loading && !error && resolved && (
          <>
            {!warningsDismissed && resolved.warnings && resolved.warnings.length > 0 && (
              <div className="import-warning-banner" role="status">
                <AlertTriangle size={15} />
                <div className="import-warning-text">
                  <strong>兼容性提示：</strong>
                  <span>{resolved.warnings.map((w) => w.message).join('；')}</span>
                </div>
                <button
                  type="button"
                  className="icon-btn"
                  aria-label="关闭兼容性提示"
                  onClick={() => setWarningsDismissed(true)}
                >
                  <X size={14} />
                </button>
              </div>
            )}
            {resolved.previewType === 'image' ? (
              <ImagePreviewPane src={resolved.fileStreamUrl} fileName={resolved.fileName} />
            ) : officeModel?.decodeError ? (
              <div className="preview-center-state preview-error-state">
                <AlertCircle size={34} style={{ color: '#DC2626' }} />
                <strong>预览内容解析异常</strong>
                <p>{officeModel.decodeError}</p>
              </div>
            ) : (
              officeModel && (
                <Suspense
                  fallback={
                    <div className="preview-center-state">
                      <Loader2 size={28} className="spin-icon" style={{ color: '#2563EB' }} />
                      <strong>正在渲染预览引擎...</strong>
                    </div>
                  }
                >
                  {resolved.previewType === 'doc' && (
                    <DocTipTapPane
                      key={`preview-doc-${resolved.cacheId}`}
                      ydoc={officeModel.ydoc}
                      provider={officeModel.stubProvider}
                      docId={`preview-${resolved.cacheId}`}
                      docTitle={resolved.fileName}
                      userId="preview-viewer"
                      role="viewer"
                      canEdit={false}
                      userName="预览访客"
                      userColor="#64748B"
                    />
                  )}
                  {resolved.previewType === 'sheet' && (
                    <UniverSheetPane
                      key={`preview-sheet-${resolved.cacheId}`}
                      ydoc={officeModel.ydoc}
                      docTitle={resolved.fileName}
                      role="viewer"
                      canEdit={false}
                      dataReady
                    />
                  )}
                  {resolved.previewType === 'slide' && (
                    <SlideDeckPane
                      key={`preview-slide-${resolved.cacheId}`}
                      ydoc={officeModel.ydoc}
                      provider={officeModel.stubProvider}
                      docId={`preview-${resolved.cacheId}`}
                      docTitle={resolved.fileName}
                      userId="preview-viewer"
                      role="viewer"
                      canEdit={false}
                      userName="预览访客"
                      userColor="#64748B"
                    />
                  )}
                  {resolved.previewType === 'pdf' && (
                    <PdfAnnotatorPane
                      key={`preview-pdf-${resolved.cacheId}`}
                      ydoc={officeModel.ydoc}
                      docId={`preview-${resolved.cacheId}`}
                      docTitle={resolved.fileName}
                      baseAssetId={null}
                      pdfUrlOverride={resolved.fileStreamUrl}
                      role="viewer"
                      canAnnotate={false}
                      canReplaceBase={false}
                      allowDownload={allowDownload}
                      allowPrint={allowPrint}
                      userId="preview-viewer"
                      userName="预览访客"
                      userColor="#64748B"
                      onPdfReplaced={() => {}}
                    />
                  )}
                </Suspense>
              )
            )}
          </>
        )}

        {!allowPrint && (
          <div className="preview-print-guard" aria-hidden="true">
            当前文档受安全水印保护，禁止打印或另存为 PDF
          </div>
        )}
        {watermark.trim() && (
          <WatermarkOverlay text={watermark.trim()} theme={theme} containerRef={previewBodyRef} />
        )}
      </div>
    </div>
  );
}
