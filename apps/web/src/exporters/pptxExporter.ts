import type {
  SlideElementData,
  SlideImageCrop,
  SlidePageData,
  SlideParagraph,
  SlideShapeKind,
  SlideTableBorderSide,
} from '@online-office/shared-schema';
import { fingerprintSlidePage } from '@online-office/shared-schema';

/**
 * Parses hex (`#RRGGBB`, `#RGB`) or `rgb()` / `rgba()` into PowerPoint `{ color: 'RRGGBB', transparency?: 0..100 }`.
 */
function parsePptxColor(raw?: string): { color: string; transparency?: number } | undefined {
  if (!raw) return undefined;
  const s = raw.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(s)) {
    return { color: s.slice(1).toUpperCase() };
  }
  if (/^#[0-9a-fA-F]{8}$/.test(s)) {
    const alpha = parseInt(s.slice(7, 9), 16) / 255;
    return {
      color: s.slice(1, 7).toUpperCase(),
      transparency: Math.round((1 - alpha) * 100),
    };
  }
  if (/^#[0-9a-fA-F]{3}$/.test(s)) {
    const [, r, g, b] = s;
    return { color: `${r}${r}${g}${g}${b}${b}`.toUpperCase() };
  }
  const rgba = s.match(/^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)$/i);
  if (rgba) {
    const hex = [rgba[1], rgba[2], rgba[3]]
      .map((n) => Math.max(0, Math.min(255, Math.round(Number(n)))).toString(16).padStart(2, '0').toUpperCase())
      .join('');
    const alpha = rgba[4] !== undefined ? Math.max(0, Math.min(1, Number(rgba[4]))) : 1;
    return {
      color: hex,
      ...(alpha < 0.995 ? { transparency: Math.round((1 - alpha) * 100) } : {}),
    };
  }
  return undefined;
}

function bytesToBase64(bytes: Uint8Array): string {
  let bin = '';
  const chunk = 8192;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

async function loadImageAsDataUrl(url: string, crop?: SlideImageCrop): Promise<string | null> {
  if (!url) return null;
  try {
    let dataUrl = url;
    if (!url.startsWith('data:')) {
      const res = await fetch(url);
      if (!res.ok) return null;
      const mime = (res.headers.get('content-type') || 'image/png').split(';')[0].trim();
      const bytes = new Uint8Array(await res.arrayBuffer());
      if (bytes.byteLength === 0) return null;
      dataUrl = `data:${mime};base64,${bytesToBase64(bytes)}`;
    }

    const needsCrop =
      crop && (crop.top > 0.001 || crop.right > 0.001 || crop.bottom > 0.001 || crop.left > 0.001);
    const needsRasterize = dataUrl.startsWith('data:image/webp') || dataUrl.startsWith('data:image/svg');

    if ((needsCrop || needsRasterize) && typeof document !== 'undefined' && typeof Image !== 'undefined') {
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.crossOrigin = 'anonymous';
          el.onload = () => resolve(el);
          el.onerror = reject;
          el.src = dataUrl;
        });
        const nw = Math.max(1, img.naturalWidth || 640);
        const nh = Math.max(1, img.naturalHeight || 360);
        const sx = needsCrop ? Math.round(nw * Math.max(0, Math.min(0.95, crop!.left))) : 0;
        const sy = needsCrop ? Math.round(nh * Math.max(0, Math.min(0.95, crop!.top))) : 0;
        const sw = needsCrop
          ? Math.max(1, Math.round(nw * Math.max(0.05, 1 - crop!.left - crop!.right)))
          : nw;
        const sh = needsCrop
          ? Math.max(1, Math.round(nh * Math.max(0.05, 1 - crop!.top - crop!.bottom)))
          : nh;
        const canvas = document.createElement('canvas');
        canvas.width = sw;
        canvas.height = sh;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh);
          return canvas.toDataURL('image/png');
        }
      } catch {
        // fallback to uncropped dataUrl
      }
    }
    return dataUrl;
  } catch {
    return null;
  }
}

/**
 * Rasterizes a CSS `linear-gradient(...)` or `radial-gradient(...)` slide background into
 * a crisp PNG data URI so PowerPoint displays the exact gradient instead of dropping it.
 */
function rasterizeCssGradientToDataUrl(gradientCss: string, w: number, h: number): string | null {
  if (typeof document === 'undefined') return null;
  try {
    const colorMatches = gradientCss.match(/#[0-9a-fA-F]{3,8}|rgba?\([^)]+\)/g);
    if (!colorMatches || colorMatches.length < 2) return null;
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(64, Math.min(1280, Math.round(w)));
    canvas.height = Math.max(36, Math.min(720, Math.round(h)));
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;

    let grad: CanvasGradient;
    if (/radial-gradient/i.test(gradientCss)) {
      const atMatch = gradientCss.match(/at\s+(\d+(?:\.\d+)?)%\s+(\d+(?:\.\d+)?)%/i);
      const rcx = atMatch ? (Number(atMatch[1]) / 100) * canvas.width : canvas.width / 2;
      const rcy = atMatch ? (Number(atMatch[2]) / 100) * canvas.height : canvas.height / 2;
      const radius = Math.hypot(
        Math.max(rcx, canvas.width - rcx),
        Math.max(rcy, canvas.height - rcy),
      );
      grad = ctx.createRadialGradient(rcx, rcy, 0, rcx, rcy, Math.max(1, radius));
    } else {
      const angleMatch = gradientCss.match(/(-?\d+(?:\.\d+)?)deg/i);
      const angleDeg = angleMatch ? Number(angleMatch[1]) : 180;
      const rad = ((angleDeg - 90) * Math.PI) / 180;
      const cx = canvas.width / 2;
      const cy = canvas.height / 2;
      const halfLen = Math.hypot(canvas.width, canvas.height) / 2;
      grad = ctx.createLinearGradient(
        cx - Math.cos(rad) * halfLen,
        cy - Math.sin(rad) * halfLen,
        cx + Math.cos(rad) * halfLen,
        cy + Math.sin(rad) * halfLen,
      );
    }
    colorMatches.forEach((col, i) => {
      grad.addColorStop(i / (colorMatches.length - 1), col);
    });
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    return canvas.toDataURL('image/png');
  } catch {
    return null;
  }
}

function parseCssShadowToPptx(shadowCss?: string):
  | {
      type: 'outer';
      blur: number;
      offset: number;
      angle: number;
      color: string;
      opacity: number;
    }
  | undefined {
  if (!shadowCss) return undefined;
  const match = shadowCss.match(
    /(-?\d+(?:\.\d+)?)px\s+(-?\d+(?:\.\d+)?)px\s+(\d+(?:\.\d+)?)px(?:\s+-?\d+(?:\.\d+)?px)?\s+(#[0-9a-fA-F]{3,8}|rgba?\([^)]+\))/,
  );
  if (!match) return undefined;
  const ox = Number(match[1]);
  const oy = Number(match[2]);
  const blurPx = Number(match[3]);
  const parsedCol = parsePptxColor(match[4]);
  if (!parsedCol) return undefined;
  const offset = Math.round(Math.hypot(ox, oy) * 0.75 * 10) / 10;
  const blur = Math.max(1, Math.round(blurPx * 0.75 * 10) / 10);
  const angle = offset > 0.01 ? ((Math.round((Math.atan2(oy, ox) * 180) / Math.PI) % 360) + 360) % 360 : 0;
  const opacity = parsedCol.transparency !== undefined
    ? Math.max(0.05, Math.min(1, Number(((100 - parsedCol.transparency) / 100).toFixed(2))))
    : 0.35;
  return {
    type: 'outer',
    blur,
    offset,
    angle,
    color: parsedCol.color,
    opacity,
  };
}

function extractGradientFallbackColor(gradientCss?: string): { color: string; transparency?: number } | undefined {
  if (!gradientCss) return undefined;
  const match = gradientCss.match(/#[0-9a-fA-F]{3,8}|rgba?\([^)]+\)/);
  return match ? parsePptxColor(match[0]) : undefined;
}

function toPptxTableBorderSide(
  side: SlideTableBorderSide | undefined,
  fallbackColor: string | undefined,
): { type: 'none' | 'dash' | 'solid'; pt?: number; color?: string } {
  if (side?.none) return { type: 'none' };
  if (side?.color) {
    const parsed = parsePptxColor(side.color);
    if (parsed) {
      return {
        type: side.dash === 'dashed' || side.dash === 'dotted' ? 'dash' : 'solid',
        pt: Math.max(0.5, Math.round((side.width ?? 0.75) * 0.75 * 10) / 10),
        color: parsed.color,
      };
    }
  }
  if (fallbackColor) {
    const parsed = parsePptxColor(fallbackColor);
    if (parsed) return { type: 'solid', pt: 0.75, color: parsed.color };
  }
  return { type: 'none' };
}

function mapShapeKindToPptx(
  pptx: any,
  kind?: SlideShapeKind,
  borderRadius?: number,
  presetGeom?: string,
): any {
  const st = pptx.ShapeType;
  // Exact 187-shape OOXML preset match in PptxGenJS ShapeType dictionary
  if (presetGeom && st && Object.prototype.hasOwnProperty.call(st, presetGeom)) {
    return st[presetGeom];
  }
  switch (kind) {
    case 'roundRect':
      return st.roundRect;
    case 'ellipse':
      return st.ellipse;
    case 'triangle':
      return st.triangle;
    case 'diamond':
      return st.diamond;
    case 'hexagon':
      return st.hexagon;
    case 'octagon':
      return st.octagon;
    case 'plus':
      return st.plus ?? st.mathPlus ?? st.rect;
    case 'star5':
      return st.star5;
    case 'rightArrow':
      return st.rightArrow;
    case 'leftArrow':
      return st.leftArrow;
    case 'upArrow':
      return st.upArrow;
    case 'downArrow':
      return st.downArrow;
    case 'chevron':
      return st.chevron;
    case 'pentagon':
      return st.pentagon ?? st.homePlate ?? st.rect;
    case 'parallelogram':
      return st.parallelogram;
    case 'line':
    case 'connector':
      return st.line;
    case 'rect':
    default:
      return borderRadius && borderRadius > 0 ? st.roundRect : st.rect;
  }
}

function mapBorderDash(dash?: 'solid' | 'dashed' | 'dotted'): 'solid' | 'dash' | 'sysDot' {
  if (dash === 'dashed') return 'dash';
  if (dash === 'dotted') return 'sysDot';
  return 'solid';
}

function pxToPt(px: number | undefined, fallbackPx = 14): number {
  const v = px && Number.isFinite(px) && px > 0 ? px : fallbackPx;
  return Math.max(6, Math.round(v * 0.75 * 10) / 10);
}

function buildTextPropsFromParagraphs(
  paragraphs: SlideParagraph[],
  el: SlideElementData,
): any[] {
  const items: any[] = [];
  paragraphs.forEach((p, pIdx) => {
    const isLastPara = pIdx === paragraphs.length - 1;
    const align = p.align === 'justify' ? 'justify' : (p.align ?? (el.align === 'justify' ? 'justify' : el.align ?? 'left'));
    const runs = p.runs.length > 0 ? p.runs : [{ text: '' }];
    runs.forEach((r, rIdx) => {
      const isLastRun = rIdx === runs.length - 1;
      const runColor = parsePptxColor(r.color ?? el.textColor);
      const opts: Record<string, any> = {
        fontSize: pxToPt(r.fontSize ?? el.fontSize, 14),
        bold: r.bold ?? Boolean(el.bold),
        italic: r.italic ?? Boolean(el.italic),
        align,
      };
      if (r.verticalAlign === 'super') opts.superscript = true;
      if (r.verticalAlign === 'sub') opts.subscript = true;
      if (r.letterSpacing) opts.charSpacing = r.letterSpacing;
      if (runColor) opts.color = runColor.color;
      if (r.underline) opts.underline = { style: 'sng' };
      if (r.strike) opts.strike = 'sngStrike';
      if (r.fontFamily || el.fontFamily) {
        opts.fontFace = (r.fontFamily || el.fontFamily || '').split(',')[0].replace(/['"]/g, '').trim();
      }
      if (r.href && /^(https?:|mailto:)/i.test(r.href)) {
        opts.hyperlink = { url: r.href };
      } else if (typeof r.slideJumpIndex === 'number') {
        opts.hyperlink = { slide: r.slideJumpIndex + 1 };
      }
      if (rIdx === 0 && p.bullet) {
        const codePoint = p.bullet.codePointAt(0);
        opts.bullet = {
          type: 'bullet',
          ...(codePoint !== undefined ? { characterCode: codePoint.toString(16).toUpperCase() } : {}),
          ...(p.marginLeft !== undefined ? { indent: pxToPt(p.marginLeft, 10) } : {}),
        };
      }
      if (rIdx === 0 && p.spaceBefore) {
        opts.paraSpaceBefore = pxToPt(p.spaceBefore, 0);
      }
      if (isLastRun && p.spaceAfter) {
        opts.paraSpaceAfter = pxToPt(p.spaceAfter, 0);
      }
      if (isLastRun && !isLastPara) {
        opts.breakLine = true;
      }
      items.push({ text: r.textTransform === 'uppercase' ? r.text.toUpperCase() : r.text, options: opts });
    });
  });
  return items;
}

/**
 * Exports collaborative SlidePageData[] to a high-fidelity PowerPoint `.pptx` Blob.
 * Preserves images (+ crop), native charts, custom layouts, gradients, rich multi-run text,
 * all 16+ vector shapes (with unified shape+text), tables, links, and speaker notes.
 */
export async function exportSlidesToPptxBlob(
  slides: SlidePageData[],
  docTitle: string,
  options: { sourcePptx?: Blob | ArrayBuffer | Uint8Array } = {},
): Promise<Blob> {
  // Preserve the original package byte-for-byte when the logical slide
  // projection has not changed. This retains animations, SmartArt, embedded
  // objects, custom XML, signatures and vendor extensions exactly.
  if (options.sourcePptx && slides.length > 0 && slides.every((page) =>
    page.sourceOrder !== undefined &&
    page.sourceOrder === slides.indexOf(page) &&
    Boolean(page.sourceFingerprint) && fingerprintSlidePage(page) === page.sourceFingerprint,
  )) {
    if (options.sourcePptx instanceof Blob) return options.sourcePptx;
    const sourcePart = options.sourcePptx instanceof Uint8Array
      ? new Uint8Array(options.sourcePptx).buffer
      : options.sourcePptx;
    return new Blob([sourcePart as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    });
  }
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS();

  const firstW = slides[0]?.slideWidth ?? 960;
  const firstH = slides[0]?.slideHeight ?? 540;
  const ratio = firstW / firstH;
  let inchW = 10;
  let inchH = 5.625;
  if (Math.abs(ratio - 4 / 3) < 0.08) {
    pptx.layout = 'LAYOUT_4x3';
    inchW = 10;
    inchH = 7.5;
  } else if (Math.abs(ratio - 16 / 9) < 0.08) {
    pptx.layout = 'LAYOUT_16x9';
    inchW = 10;
    inchH = 5.625;
  } else {
    // Keep the exact logical-slide aspect ratio. Clamping width and height
    // independently turns portrait and ultra-wide imports into a different
    // canvas when they are exported back to PowerPoint.
    const rawW = Math.max(0.1, firstW / 96);
    const rawH = Math.max(0.1, firstH / 96);
    const fit = Math.min(20 / rawW, 15 / rawH, 1);
    inchW = Number((rawW * fit).toFixed(3));
    inchH = Number((rawH * fit).toFixed(3));
    pptx.defineLayout({ name: 'CUSTOM_DECK', width: inchW, height: inchH });
    pptx.layout = 'CUSTOM_DECK';
  }
  pptx.title = docTitle;

  const imageCache = new Map<string, string | null>();
  const getCachedImage = async (url: string, crop?: SlideImageCrop): Promise<string | null> => {
    const key = `${url}|${crop ? `${crop.top},${crop.right},${crop.bottom},${crop.left}` : ''}`;
    if (imageCache.has(key)) return imageCache.get(key) ?? null;
    const loaded = await loadImageAsDataUrl(url, crop);
    imageCache.set(key, loaded);
    return loaded;
  };

  for (const page of slides) {
    const slide = pptx.addSlide();
    const pw = page.slideWidth ?? firstW;
    const ph = page.slideHeight ?? firstH;

    // 1. Slide background (image > gradient > solid color)
    if (page.backgroundImageUrl) {
      const bgData = await getCachedImage(page.backgroundImageUrl);
      if (bgData) {
        slide.background = { data: bgData };
      } else {
        const bgCol = parsePptxColor(page.background);
        if (bgCol) slide.background = { color: bgCol.color };
      }
    } else if (page.backgroundGradient) {
      const gradData = rasterizeCssGradientToDataUrl(page.backgroundGradient, pw, ph);
      if (gradData) {
        slide.background = { data: gradData };
      } else {
        const bgCol = parsePptxColor(page.background);
        if (bgCol) slide.background = { color: bgCol.color };
      }
    } else {
      const bgCol = parsePptxColor(page.background);
      if (bgCol) slide.background = { color: bgCol.color };
    }

    for (const el of page.elements) {
      const x = (el.x / pw) * inchW;
      const y = (el.y / ph) * inchH;
      const w = Math.max(0.04, (el.w / pw) * inchW);
      const h = Math.max(0.04, (el.h / ph) * inchH);
      const rotate = typeof el.rotation === 'number' && el.rotation !== 0 ? el.rotation : undefined;

      // 2. Embedded Images (with optional crop)
      if (el.type === 'image' && el.imageUrl) {
        const data = await getCachedImage(el.imageUrl, el.imageCrop);
        if (data) {
          const imgOpts: Record<string, any> = { x, y, w, h, data };
          if (rotate) imgOpts.rotate = rotate;
          if (el.flipH) imgOpts.flipH = true;
          if (el.flipV) imgOpts.flipV = true;
          if (el.borderRadius && el.borderRadius >= Math.min(el.w, el.h) * 0.45) {
            imgOpts.rounding = true;
          }
          if (typeof el.opacity === 'number' && el.opacity < 1) {
            imgOpts.transparency = Math.round((1 - Math.max(0, el.opacity)) * 100);
          }
          const imgShadow = parseCssShadowToPptx(el.shadow);
          if (imgShadow) imgOpts.shadow = imgShadow;
          if (el.href && /^(https?:|mailto:)/i.test(el.href)) {
            imgOpts.hyperlink = { url: el.href };
          } else if (typeof el.slideJumpIndex === 'number') {
            imgOpts.hyperlink = { slide: el.slideJumpIndex + 1 };
          }
          slide.addImage(imgOpts);
        }
        continue;
      }

      // 3. Native DrawingML Charts
      if (el.type === 'chart' && el.chart && el.chart.series.length > 0) {
        const ch = el.chart;
        const chartData = ch.series.map((s) => ({
          name: s.name || '系列',
          labels: ch.categories.length > 0 ? ch.categories : s.values.map((_, i) => String(i + 1)),
          values: s.values,
        }));
        const chartColors = ch.series
          .map((s) => parsePptxColor(s.color)?.color)
          .filter((c): c is string => Boolean(c));

        const chartTypeMap: Record<string, any> = {
          bar: pptx.ChartType.bar,
          col: pptx.ChartType.bar,
          line: pptx.ChartType.line,
          pie: pptx.ChartType.pie,
          doughnut: pptx.ChartType.doughnut,
          area: pptx.ChartType.area,
        };
        const pptxChartType = chartTypeMap[ch.chartType] ?? pptx.ChartType.bar;
        const chartOpts: Record<string, any> = {
          x,
          y,
          w,
          h,
          showTitle: Boolean(ch.title),
          ...(ch.title ? { title: ch.title } : {}),
          showLegend: ch.showLegend !== false,
          legendPos: ch.legendPos ?? 'b',
          showValue: Boolean(ch.showDataLabels),
          ...(chartColors.length > 0 ? { chartColors } : {}),
          ...(ch.chartType === 'bar' ? { barDir: 'bar' } : {}),
          ...(ch.chartType === 'col' ? { barDir: 'col' } : {}),
          ...((ch.chartType === 'bar' || ch.chartType === 'col') && ch.grouping
            ? { barGrouping: ch.grouping }
            : {}),
          ...(ch.valMin !== undefined ? { valAxisMinVal: ch.valMin } : {}),
          ...(ch.valMax !== undefined ? { valAxisMaxVal: ch.valMax } : {}),
        };
        if (ch.catLabelColor) {
          const c = parsePptxColor(ch.catLabelColor);
          if (c) chartOpts.catAxisLabelColor = c.color;
        }
        if (ch.valLabelColor) {
          const c = parsePptxColor(ch.valLabelColor);
          if (c) chartOpts.valAxisLabelColor = c.color;
        }
        try {
          slide.addChart(pptxChartType, chartData, chartOpts);
        } catch {
          // Graceful fallback if chart data is degenerate
        }
        continue;
      }

      // 4. Lines & Connectors (preserves bent/curved preset connectors when supported by PptxGenJS)
      if (el.type === 'line' || el.shapeKind === 'line' || el.shapeKind === 'connector') {
        const lineColor = parsePptxColor(el.borderColor) ?? { color: '64748B' };
        const shapeTypes = pptx.ShapeType as Record<string, any>;
        const connectorShape =
          el.presetGeom && shapeTypes && Object.prototype.hasOwnProperty.call(shapeTypes, el.presetGeom)
            ? shapeTypes[el.presetGeom]
            : pptx.ShapeType.line;
        slide.addShape(connectorShape, {
          x,
          y,
          w,
          h: Math.max(0.01, h),
          rotate,
          flipH: el.flipH,
          flipV: el.flipV,
          line: {
            color: lineColor.color,
            transparency: lineColor.transparency,
            width: Math.max(0.75, (el.borderWidth ?? 1.5) * 0.75),
            dashType: mapBorderDash(el.borderDash),
            ...(el.lineStartArrow ? { beginArrowType: 'triangle' } : {}),
            ...(el.lineEndArrow ? { endArrowType: 'triangle' } : {}),
          },
        });
        continue;
      }

      // 5. Native PowerPoint Tables (with per-side borders & cell padding)
      if (el.type === 'table' && el.table) {
        const tblRows = el.table.rows.map((row) =>
          row
            .filter((cell) => !cell.hidden)
            .map((cell) => {
              const fill = parsePptxColor(cell.bgColor);
              const borderCol = parsePptxColor(cell.borderColor) ?? { color: 'CBD5E1' };
              const hasExplicitSides = Boolean(
                cell.borderTop || cell.borderRight || cell.borderBottom || cell.borderLeft,
              );
              type PptxBorder = { type: 'none' | 'dash' | 'solid'; pt?: number; color?: string };
              const cellBorder: PptxBorder | [PptxBorder, PptxBorder, PptxBorder, PptxBorder] = hasExplicitSides
                ? [
                    toPptxTableBorderSide(cell.borderTop, undefined),
                    toPptxTableBorderSide(cell.borderRight, undefined),
                    toPptxTableBorderSide(cell.borderBottom, undefined),
                    toPptxTableBorderSide(cell.borderLeft, undefined),
                  ]
                : { type: 'solid', pt: 0.75, color: borderCol.color };
              const cellMargin: [number, number, number, number] | undefined = cell.padding
                ? [
                    pxToPt(cell.padding[0], 3),
                    pxToPt(cell.padding[1], 5),
                    pxToPt(cell.padding[2], 3),
                    pxToPt(cell.padding[3], 5),
                  ]
                : undefined;
              const cellText =
                cell.paragraphs && cell.paragraphs.length > 0
                  ? buildTextPropsFromParagraphs(cell.paragraphs, el)
                  : cell.text;
              return {
                text: cellText,
                options: {
                  ...(fill ? { fill } : {}),
                  border: cellBorder,
                  ...(cellMargin ? { margin: cellMargin } : {}),
                  fontSize: 10,
                  valign: cell.valign ?? 'middle',
                  colspan: cell.colSpan && cell.colSpan > 1 ? cell.colSpan : undefined,
                  rowspan: cell.rowSpan && cell.rowSpan > 1 ? cell.rowSpan : undefined,
                },
              };
            }),
        );
        const colW =
          el.table.colWidths?.length > 0
            ? el.table.colWidths.map((cw) => Math.max(0.2, (cw / pw) * inchW))
            : undefined;
        const rowH =
          el.table.rowHeights?.length > 0
            ? el.table.rowHeights.map((rh) => Math.max(0.15, (rh / ph) * inchH))
            : undefined;
        slide.addTable(tblRows, {
          x,
          y,
          w,
          h,
          ...(colW ? { colW } : {}),
          ...(rowH ? { rowH } : {}),
        });
        continue;
      }

      // 6. Unified Shape + Text (or standalone Shape / Textbox)
      const fill = parsePptxColor(el.bgColor) ?? extractGradientFallbackColor(el.bgGradient);
      const border = parsePptxColor(el.borderColor);
      const shapeShadow = parseCssShadowToPptx(el.shadow);
      const hasVisualShape = Boolean(fill || border || el.type === 'shape' || el.type === 'card' || el.presetGeom);
      const hasText =
        (el.paragraphs && el.paragraphs.some((p) => p.runs.some((r) => r.text.length > 0))) ||
        Boolean(el.content && el.content.trim().length > 0);
      const pptxShape = mapShapeKindToPptx(pptx, el.shapeKind, el.borderRadius, el.presetGeom);

      const lineObj = border
        ? {
            color: border.color,
            transparency: border.transparency,
            width: Math.max(0.75, (el.borderWidth ?? 1) * 0.75),
            dashType: mapBorderDash(el.borderDash),
          }
        : undefined;

      const fillObj = fill
        ? {
            color: fill.color,
            transparency:
              typeof el.opacity === 'number' && el.opacity < 1
                ? Math.max(fill.transparency ?? 0, Math.round((1 - Math.max(0, el.opacity)) * 100))
                : fill.transparency,
          }
        : undefined;

      const marginPt: [number, number, number, number] | undefined = el.padding
        ? [
            pxToPt(el.padding[0], 4),
            pxToPt(el.padding[1], 6),
            pxToPt(el.padding[2], 4),
            pxToPt(el.padding[3], 6),
          ]
        : [3, 5, 3, 5];

      if (hasText) {
        const textPayload =
          el.paragraphs && el.paragraphs.length > 0
            ? buildTextPropsFromParagraphs(el.paragraphs, el)
            : el.content;
        const textColor = parsePptxColor(el.textColor) ?? { color: '0F172A' };
        const textOpts: Record<string, any> = {
          x,
          y,
          w,
          h,
          fontSize: pxToPt(el.fontSize, 14),
          bold: Boolean(el.bold),
          italic: Boolean(el.italic),
          color: textColor.color,
          align: el.align === 'justify' ? 'justify' : (el.align ?? 'left'),
          valign: el.valign ?? 'top',
          margin: marginPt,
          wrap: !el.noWrap,
          ...(el.textOrientation && el.textOrientation !== 'horizontal'
            ? { vert: el.textOrientation === 'vertical-lr' ? 'vert270' : 'vert' }
            : {}),
          ...(rotate ? { rotate } : {}),
          ...(hasVisualShape ? { shape: pptxShape } : {}),
          ...(fillObj ? { fill: fillObj } : {}),
          ...(lineObj ? { line: lineObj } : {}),
          ...(shapeShadow ? { shadow: shapeShadow } : {}),
        };
        if (el.fontFamily) {
          textOpts.fontFace = el.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
        }
        if (el.href && /^(https?:|mailto:)/i.test(el.href)) {
          textOpts.hyperlink = { url: el.href };
        } else if (typeof el.slideJumpIndex === 'number') {
          textOpts.hyperlink = { slide: el.slideJumpIndex + 1 };
        }
        slide.addText(textPayload as any, textOpts);
      } else if (hasVisualShape) {
        slide.addShape(pptxShape, {
          x,
          y,
          w,
          h,
          ...(rotate ? { rotate } : {}),
          ...(el.flipH ? { flipH: true } : {}),
          ...(el.flipV ? { flipV: true } : {}),
          ...(fillObj ? { fill: fillObj } : {}),
          ...(lineObj ? { line: lineObj } : {}),
          ...(shapeShadow ? { shadow: shapeShadow } : {}),
        });
      }
    }

    if (page.notes) {
      slide.addNotes(page.notes);
    }
  }

  const out = await pptx.write({ outputType: 'blob' });
  const rebuilt = out instanceof Blob
    ? out
    : new Blob([out as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      });

  if (!options.sourcePptx) return rebuilt;

  // Keep package-level parts which pptxgenjs cannot model. Known generated
  // parts remain authoritative for edited content.
  try {
    const { default: JSZip } = await import('jszip');
    const sourceBytes = options.sourcePptx instanceof Blob
      ? await options.sourcePptx.arrayBuffer()
      : options.sourcePptx instanceof Uint8Array
        ? options.sourcePptx
        : new Uint8Array(options.sourcePptx);
    const sourceZip = await JSZip.loadAsync(sourceBytes);
    const outputZip = await JSZip.loadAsync(await rebuilt.arrayBuffer());
    for (const path of Object.keys(sourceZip.files)) {
      if (outputZip.file(path)) continue;
      const entry = sourceZip.file(path);
      if (entry) outputZip.file(path, await entry.async('uint8array'));
    }

    // A copied custom part must also have a matching content-type declaration
    // or Office will report the package as corrupt. Merge missing Default and
    // Override entries from the source package without touching generated ones.
    const sourceTypes = sourceZip.file('[Content_Types].xml');
    const outputTypes = outputZip.file('[Content_Types].xml');
    if (sourceTypes && outputTypes) {
      const [sourceXml, outputXml] = await Promise.all([
        sourceTypes.async('string'),
        outputTypes.async('string'),
      ]);
      const missingEntries = [...sourceXml.matchAll(/<(?:Default|Override)\b[^>]*\/\s*>/g)]
        .map((match) => match[0])
        .filter((entry) => {
          const key = entry.match(/\b(?:Extension|PartName)="([^"]+)"/)?.[1];
          return key ? !outputXml.includes(`"${key}"`) : false;
        });
      if (missingEntries.length > 0) {
        outputZip.file(
          '[Content_Types].xml',
          outputXml.replace('</Types>', `${missingEntries.join('')}</Types>`),
        );
      }
    }

    // Unchanged slides retain their original slide XML and relationships,
    // preserving per-slide animation and transition extensions exactly.
    for (let index = 0; index < slides.length; index += 1) {
      const page = slides[index];
      const sourcePath = page.sourcePartPath;
      if (!sourcePath || !page.sourceFingerprint || fingerprintSlidePage(page) !== page.sourceFingerprint) continue;
      const generatedPath = `ppt/slides/slide${index + 1}.xml`;
      if (sourcePath !== generatedPath) continue;
      const sourceSlide = sourceZip.file(sourcePath);
      if (sourceSlide) outputZip.file(generatedPath, await sourceSlide.async('uint8array'));
      const relsPath = `ppt/slides/_rels/${sourcePath.slice(sourcePath.lastIndexOf('/') + 1)}.rels`;
      const sourceRels = sourceZip.file(relsPath);
      if (sourceRels) {
        outputZip.file(`ppt/slides/_rels/slide${index + 1}.xml.rels`, await sourceRels.async('uint8array'));
      }
    }
    const merged = await outputZip.generateAsync({ type: 'blob' });
    return merged instanceof Blob
      ? merged
      : new Blob([merged as ArrayBuffer], {
          type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        });
  } catch {
    // The rebuilt deck is still a valid fallback if the source asset is absent.
    return rebuilt;
  }
}
