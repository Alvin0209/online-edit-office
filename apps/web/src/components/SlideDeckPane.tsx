import { memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
import {
  type DocRole,
  type SlideChartData,
  type SlideElementData,
  type SlidePageData,
  type SlideParagraph,
  type SlideShapeKind,
  type SlideTableCell,
  SlidesYjsModel,
  YDOC_ROOTS,
  evaluatePresetGeometry,
  readSlideEmbeddedFonts,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlignCenter,
  AlignCenterHorizontal,
  AlignCenterVertical,
  AlignEndHorizontal,
  AlignEndVertical,
  AlignLeft,
  AlignRight,
  AlignStartHorizontal,
  AlignStartVertical,
  ArrowDown,
  ArrowDownToLine,
  ArrowUp,
  ArrowUpToLine,
  BarChart3,
  Bold,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Copy,
  Download,
  Grid2X2,
  ImagePlus,
  Italic,
  LayoutTemplate,
  Maximize2,
  Minus,
  MoveHorizontal,
  MoveVertical,
  Palette,
  Pause,
  Play,
  Plus,
  Printer,
  Redo2,
  RotateCcw,
  Shapes,
  SlidersHorizontal,
  Sparkles,
  Square,
  StickyNote,
  Table,
  Trash2,
  Type,
  Undo2,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { api } from '../api';
import { exportSlidesToPptxBlob } from '../exporters/pptxExporter';
import { UPLOAD_CONFIG_BY_TYPE, fileToBase64, stripExtension, validateUploadFile } from '../fileUploadUtils';
import type { PrintDocumentSource } from '../print/printEngine';
import { type ResizeHandleDir, SlideSurface, type TableMutateAction } from './SlideSurface';

interface SlideDeckPaneProps {
  ydoc: Y.Doc;
  provider: HocuspocusProvider;
  docId: string;
  docTitle: string;
  role: DocRole;
  canEdit: boolean;
  userId: string;
  userName: string;
  userColor: string;
  onPptReplaced?: (msg: string) => void;
  onRegisterPrintProvider?: (fn: (() => PrintDocumentSource | null) | null) => void;
  onOpenPrintPreview?: (source: PrintDocumentSource) => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
  onOpenAiSelection?: (text: string, context: { slideIndex: number; elementId: string }) => void;
  isActiveView?: boolean;
}

interface DeckTheme {
  id: string;
  name: string;
  bg: string;
  gradient?: string;
  accent: string;
  accentSoft: string;
  titleColor: string;
  bodyColor: string;
  cardBg: string;
  cardBorder: string;
  dark: boolean;
}

const DECK_THEMES: readonly DeckTheme[] = [
  {
    id: 'executive-light',
    name: '极简商务白',
    bg: '#FFFFFF',
    accent: '#2563EB',
    accentSoft: '#EFF6FF',
    titleColor: '#0F172A',
    bodyColor: '#334155',
    cardBg: '#F8FAFC',
    cardBorder: '#E2E8F0',
    dark: false,
  },
  {
    id: 'midnight-navy',
    name: '深海午夜蓝',
    bg: '#0F172A',
    gradient: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)',
    accent: '#38BDF8',
    accentSoft: '#1E293B',
    titleColor: '#F8FAFC',
    bodyColor: '#CBD5E1',
    cardBg: 'rgba(30, 41, 59, 0.85)',
    cardBorder: '#334155',
    dark: true,
  },
  {
    id: 'editorial-ivory',
    name: '象牙纸感',
    bg: '#FAF8F5',
    accent: '#B45309',
    accentSoft: '#FEF3C7',
    titleColor: '#1C1917',
    bodyColor: '#44403C',
    cardBg: '#FFFFFF',
    cardBorder: '#E7E5E4',
    dark: false,
  },
  {
    id: 'aurora-indigo',
    name: '科技极光紫',
    bg: '#13111C',
    gradient: 'linear-gradient(135deg, #13111C 0%, #1E1B4B 100%)',
    accent: '#A855F7',
    accentSoft: '#2E1065',
    titleColor: '#F8FAFC',
    bodyColor: '#DDD6FE',
    cardBg: 'rgba(30, 27, 75, 0.72)',
    cardBorder: '#4C1D95',
    dark: true,
  },
  {
    id: 'pine-emerald',
    name: '翡翠松林绿',
    bg: '#06281E',
    gradient: 'linear-gradient(135deg, #06281E 0%, #0D3B2E 100%)',
    accent: '#34D399',
    accentSoft: '#064E3B',
    titleColor: '#ECFDF5',
    bodyColor: '#A7F3D0',
    cardBg: 'rgba(6, 78, 59, 0.65)',
    cardBorder: '#047857',
    dark: true,
  },
  {
    id: 'sky-breeze',
    name: '柔和天空蓝',
    bg: '#F0F9FF',
    gradient: 'linear-gradient(135deg, #F0F9FF 0%, #E0F2FE 100%)',
    accent: '#0284C7',
    accentSoft: '#BAE6FD',
    titleColor: '#0C4A6E',
    bodyColor: '#0369A1',
    cardBg: '#FFFFFF',
    cardBorder: '#BAE6FD',
    dark: false,
  },
  {
    id: 'warm-coral',
    name: '暖阳珊瑚橙',
    bg: '#FFF7ED',
    accent: '#EA580C',
    accentSoft: '#FFEDD5',
    titleColor: '#431407',
    bodyColor: '#7C2D12',
    cardBg: '#FFFFFF',
    cardBorder: '#FED7AA',
    dark: false,
  },
  {
    id: 'carbon-amber',
    name: '石墨极客黑',
    bg: '#18181B',
    gradient: 'linear-gradient(135deg, #18181B 0%, #27272A 100%)',
    accent: '#F59E0B',
    accentSoft: '#27272A',
    titleColor: '#FAFAFA',
    bodyColor: '#D4D4D8',
    cardBg: 'rgba(39, 39, 42, 0.85)',
    cardBorder: '#3F3F46',
    dark: true,
  },
];

const CURATED_SHAPES: ReadonlyArray<{ preset: string; label: string; kind: SlideShapeKind }> = [
  { preset: 'rect', label: '矩形', kind: 'rect' },
  { preset: 'roundRect', label: '圆角矩形', kind: 'roundRect' },
  { preset: 'ellipse', label: '椭圆', kind: 'ellipse' },
  { preset: 'triangle', label: '三角形', kind: 'triangle' },
  { preset: 'diamond', label: '菱形', kind: 'diamond' },
  { preset: 'pentagon', label: '五边形', kind: 'pentagon' },
  { preset: 'hexagon', label: '六边形', kind: 'hexagon' },
  { preset: 'octagon', label: '八边形', kind: 'octagon' },
  { preset: 'parallelogram', label: '平行四边形', kind: 'parallelogram' },
  { preset: 'trapezoid', label: '梯形', kind: 'parallelogram' },
  { preset: 'rightArrow', label: '右箭头', kind: 'rightArrow' },
  { preset: 'leftArrow', label: '左箭头', kind: 'leftArrow' },
  { preset: 'upArrow', label: '上箭头', kind: 'upArrow' },
  { preset: 'downArrow', label: '下箭头', kind: 'downArrow' },
  { preset: 'chevron', label: '流程燕尾', kind: 'chevron' },
  { preset: 'homePlate', label: '五角流程', kind: 'pentagon' },
  { preset: 'star5', label: '五角星', kind: 'star5' },
  { preset: 'star8', label: '八角星', kind: 'star5' },
  { preset: 'plus', label: '十字', kind: 'plus' },
  { preset: 'cloud', label: '云朵', kind: 'rect' },
  { preset: 'wedgeRoundRectCallout', label: '圆角标注', kind: 'roundRect' },
  { preset: 'wedgeEllipseCallout', label: '椭圆标注', kind: 'ellipse' },
  { preset: 'cube', label: '立方体', kind: 'rect' },
  { preset: 'foldedCorner', label: '折角便签', kind: 'rect' },
];

const FILL_SWATCHES = [
  'transparent',
  '#FFFFFF',
  '#F8FAFC',
  '#EFF6FF',
  '#DBEAFE',
  '#2563EB',
  '#0891B2',
  '#059669',
  '#D97706',
  '#DC2626',
  '#7C3AED',
  '#0F172A',
];

const TEXT_SWATCHES = ['#0F172A', '#334155', '#64748B', '#FFFFFF', '#2563EB', '#059669', '#D97706', '#DC2626'];

const SHADOW_PRESETS = [
  { label: '无阴影', value: '' },
  { label: '柔和', value: '0px 4px 12px rgba(15, 23, 42, 0.12)' },
  { label: '悬浮', value: '0px 10px 24px rgba(15, 23, 42, 0.22)' },
  { label: '蓝光', value: '0px 0px 16px rgba(37, 99, 235, 0.42)' },
];

const FONT_OPTIONS = [
  { label: '微软雅黑', value: 'Microsoft YaHei' },
  { label: '苹方 / 思源', value: 'PingFang SC' },
  { label: 'Calibri', value: 'Calibri' },
  { label: 'Arial', value: 'Arial' },
  { label: 'Georgia', value: 'Georgia' },
  { label: '宋体', value: 'SimSun' },
  { label: '楷体', value: 'KaiTi' },
  { label: 'Consolas', value: 'Consolas' },
];

type SlideLayoutKind = 'cover' | 'title-body' | 'two-col' | 'three-cards' | 'split-media' | 'blank';

const SLIDE_LAYOUTS: ReadonlyArray<{ id: SlideLayoutKind; name: string; desc: string }> = [
  { id: 'cover', name: '封面标题页', desc: '居中主标题 + 副标题 + 强调色条' },
  { id: 'title-body', name: '标题 + 要点', desc: '顶部标题栏 + 结构化正文区' },
  { id: 'two-col', name: '双栏对比', desc: '左右两列卡片对比视图' },
  { id: 'three-cards', name: '三栏指标卡', desc: '三个核心 KPI / 特性卡片' },
  { id: 'split-media', name: '图文混排', desc: '左侧说明 + 右侧视觉展示框' },
  { id: 'blank', name: '空白画布', desc: '自由发挥的纯净空白页' },
];

const THUMB_PREVIEW_WIDTH = 152;
const THUMB_OVERSCAN = 6;

interface SpacingGuide {
  axis: 'h' | 'v';
  pos: number;
  start: number;
  end: number;
  gap: number;
}

interface LiveHudBadge {
  x: number;
  y: number;
  text: string;
}

function isTypingInInput(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName;
  return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || target.isContentEditable;
}

function isHexDark(hex: string | undefined): boolean {
  if (!hex) return false;
  const m = hex.trim().match(/^#([0-9a-fA-F]{6})$/);
  if (!m) return false;
  const r = parseInt(m[1].slice(0, 2), 16);
  const g = parseInt(m[1].slice(2, 4), 16);
  const b = parseInt(m[1].slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b < 128;
}

function buildLayoutElements(
  layout: SlideLayoutKind,
  w: number,
  h: number,
  dark: boolean,
): Array<Omit<SlideElementData, 'id'>> {
  const titleColor = dark ? '#F8FAFC' : '#0F172A';
  const bodyColor = dark ? '#CBD5E1' : '#334155';
  const cardBg = dark ? 'rgba(30, 41, 59, 0.85)' : '#F8FAFC';
  const cardBorder = dark ? '#334155' : '#E2E8F0';
  const accent = dark ? '#38BDF8' : '#2563EB';

  if (layout === 'blank') return [];
  if (layout === 'cover') {
    return [
      {
        type: 'shape',
        shapeKind: 'roundRect',
        presetGeom: 'roundRect',
        x: Math.round(w * 0.43),
        y: Math.round(h * 0.28),
        w: Math.round(w * 0.14),
        h: 6,
        content: '',
        bgColor: accent,
        borderRadius: 4,
      },
      {
        type: 'title',
        x: 80,
        y: Math.round(h * 0.34),
        w: w - 160,
        h: 84,
        content: '演示文稿主标题',
        textColor: titleColor,
        fontSize: 42,
        bold: true,
        align: 'center',
        valign: 'middle',
      },
      {
        type: 'text',
        x: 140,
        y: Math.round(h * 0.54),
        w: w - 280,
        h: 56,
        content: '副标题 · 汇报人 / 日期',
        textColor: bodyColor,
        fontSize: 18,
        align: 'center',
        valign: 'top',
      },
    ];
  }
  if (layout === 'two-col') {
    const colW = Math.round((w - 152) / 2);
    return [
      {
        type: 'title',
        x: 64,
        y: 38,
        w: w - 128,
        h: 60,
        content: '双栏核心观点对比',
        textColor: titleColor,
        fontSize: 30,
        bold: true,
        align: 'left',
      },
      {
        type: 'card',
        shapeKind: 'roundRect',
        presetGeom: 'roundRect',
        x: 64,
        y: 120,
        w: colW,
        h: h - 172,
        content: '方案 A · 现状与优势\n\n• 要点一：明确关键指标与里程碑\n• 要点二：保持架构简洁高效\n• 要点三：支持渐进式迭代落地',
        bgColor: cardBg,
        borderColor: cardBorder,
        borderWidth: 1,
        borderRadius: 12,
        textColor: bodyColor,
        fontSize: 16,
        align: 'left',
        valign: 'top',
      },
      {
        type: 'card',
        shapeKind: 'roundRect',
        presetGeom: 'roundRect',
        x: 88 + colW,
        y: 120,
        w: colW,
        h: h - 172,
        content: '方案 B · 升级与突破\n\n• 要点一：60fps 高性能渲染引擎\n• 要点二：多人零冲突 CRDT 协作\n• 要点三：端到端 OOXML 高保真导出',
        bgColor: cardBg,
        borderColor: accent,
        borderWidth: 1.5,
        borderRadius: 12,
        textColor: bodyColor,
        fontSize: 16,
        align: 'left',
        valign: 'top',
      },
    ];
  }
  if (layout === 'three-cards') {
    const gap = 22;
    const cardW = Math.round((w - 128 - gap * 2) / 3);
    return [
      {
        type: 'title',
        x: 64,
        y: 38,
        w: w - 128,
        h: 60,
        content: '三大核心指标与成果',
        textColor: titleColor,
        fontSize: 30,
        bold: true,
        align: 'left',
      },
      ...[
        { kpi: '99.9%', desc: '同步可用性\n\n基于 Yjs CRDT 实现零冲突协同与断网重连恢复' },
        { kpi: '60 FPS', desc: '画布交互帧率\n\n结构共享与虚拟列表确保百页文稿依然丝滑' },
        { kpi: '187 项', desc: '原生矢量几何\n\n完整覆盖 ECMA-376 标准预设形状与图表' },
      ].map((item, idx) => ({
        type: 'card' as const,
        shapeKind: 'roundRect' as const,
        presetGeom: 'roundRect',
        x: 64 + idx * (cardW + gap),
        y: 128,
        w: cardW,
        h: h - 186,
        content: `${item.kpi}\n${item.desc}`,
        bgColor: cardBg,
        borderColor: cardBorder,
        borderWidth: 1,
        borderRadius: 14,
        shadow: '0px 4px 12px rgba(15, 23, 42, 0.08)',
        textColor: titleColor,
        fontSize: 17,
        align: 'left' as const,
        valign: 'top' as const,
      })),
    ];
  }
  if (layout === 'split-media') {
    return [
      {
        type: 'title',
        x: 64,
        y: 40,
        w: w - 128,
        h: 58,
        content: '图文并茂模块展示',
        textColor: titleColor,
        fontSize: 30,
        bold: true,
        align: 'left',
      },
      {
        type: 'text',
        x: 64,
        y: 122,
        w: Math.round((w - 152) * 0.48),
        h: h - 172,
        content: '核心说明\n\n• 左侧聚焦叙事逻辑与关键结论\n• 右侧放置产品截图、架构图或数据图表\n• 双击任意文本框即可原地富文本编辑',
        textColor: bodyColor,
        fontSize: 18,
        align: 'left',
        valign: 'top',
      },
      {
        type: 'card',
        shapeKind: 'roundRect',
        presetGeom: 'roundRect',
        x: 88 + Math.round((w - 152) * 0.48),
        y: 122,
        w: Math.round((w - 152) * 0.52),
        h: h - 172,
        content: '视觉图表 / 图片区域\n（可点击工具栏「插图」或「插入 -> 图表」替换）',
        bgColor: dark ? 'rgba(56, 189, 248, 0.12)' : '#EFF6FF',
        borderColor: accent,
        borderWidth: 1.5,
        borderDash: 'dashed',
        borderRadius: 14,
        textColor: accent,
        fontSize: 15,
        align: 'center',
        valign: 'middle',
      },
    ];
  }
  return [
    {
      type: 'title',
      x: 64,
      y: 44,
      w: w - 128,
      h: 72,
      content: '请输入本页主标题',
      textColor: titleColor,
      fontSize: 32,
      bold: true,
      align: 'left',
    },
    {
      type: 'text',
      x: 64,
      y: 140,
      w: w - 128,
      h: Math.max(180, h - 220),
      content:
        '• 双击任意元素即可原地富文本编辑\n• 支持 Shift 多选、框选、智能等距磁吸与自由旋转\n• 按 F5 进入 Keynote 级全屏演示模式（支持激光笔与演讲者视图）',
      textColor: bodyColor,
      fontSize: 20,
      align: 'left',
    },
  ];
}

function buildStarterChart(
  chartType: SlideChartData['chartType'],
  grouping?: SlideChartData['grouping'],
  dark = false,
): SlideChartData {
  const labelCol = dark ? '#E2E8F0' : '#1E293B';
  const mutedCol = dark ? '#94A3B8' : '#64748B';
  const gridCol = dark ? '#334155' : '#E2E8F0';
  if (chartType === 'pie' || chartType === 'doughnut') {
    return {
      chartType,
      title: chartType === 'doughnut' ? '业务收入构成' : '市场份额占比',
      categories: ['云协作', '企业安全', '数据分析', '生态服务'],
      series: [
        {
          name: '占比',
          values: [42, 26, 20, 12],
          pointColors: ['#2563EB', '#0891B2', '#059669', '#D97706'],
        },
      ],
      showDataLabels: true,
      dataLabelFormat: '0"%"',
      showLegend: true,
      legendPos: 'r',
      titleColor: labelCol,
      catLabelColor: labelCol,
    };
  }
  return {
    chartType,
    grouping,
    title:
      grouping === 'stacked'
        ? '季度堆叠增长'
        : grouping === 'percentStacked'
          ? '结构占比演变'
          : chartType === 'line'
            ? '用户活跃趋势'
            : chartType === 'area'
              ? '累计营收走势'
              : '季度业绩对比',
    categories: ['Q1', 'Q2', 'Q3', 'Q4'],
    series: [
      { name: '核心产品', color: '#2563EB', values: [38, 52, 64, 82] },
      { name: '增值服务', color: '#0891B2', values: [22, 28, 36, 48] },
    ],
    showDataLabels: true,
    showLegend: true,
    legendPos: 'b',
    showValGridlines: true,
    showCatGridlines: false,
    titleColor: labelCol,
    catLabelColor: labelCol,
    valLabelColor: mutedCol,
    dataLabelColor: labelCol,
    axisColor: gridCol,
    gridColor: gridCol,
  };
}

function buildStarterTable(rows: number, cols: number, dark = false): Omit<SlideElementData, 'id'> {
  const w = Math.min(820, Math.max(360, cols * 124));
  const rowH = 38;
  const h = rows * rowH;
  const colW = Math.round((w / cols) * 10) / 10;
  const headerBg = '#1D4ED8';
  const zebraBg = dark ? '#1E293B' : '#F8FAFC';
  const cellBg = dark ? '#0F172A' : '#FFFFFF';
  const borderCol = dark ? '#334155' : '#CBD5E1';
  const textCol = dark ? '#F1F5F9' : '#0F172A';

  const tableRows: SlideTableCell[][] = Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (_, c) => {
      const isHead = r === 0;
      const text = isHead ? `列标题 ${c + 1}` : r === 1 && c === 0 ? '示例项' : '';
      return {
        text,
        paragraphs: [
          {
            align: isHead ? 'center' : 'left',
            runs: [
              {
                text,
                bold: isHead || undefined,
                color: isHead ? '#FFFFFF' : textCol,
                fontSize: isHead ? 13 : 12,
              },
            ],
          },
        ],
        bgColor: isHead ? headerBg : r % 2 === 0 ? zebraBg : cellBg,
        borderColor: borderCol,
        padding: [6, 10, 6, 10],
        valign: 'middle',
      };
    }),
  );

  return {
    type: 'table',
    x: Math.round((960 - w) / 2),
    y: 140,
    w,
    h,
    content: tableRows.map((r) => r.map((c) => c.text).join(' | ')).join('\n'),
    table: {
      colWidths: Array.from({ length: cols }, () => colW),
      rowHeights: Array.from({ length: rows }, () => rowH),
      rows: tableRows,
    },
  };
}

function formatTimerClock(seconds: number): string {
  const m = Math.floor(seconds / 60);
  const s = seconds % 60;
  return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

interface SlideThumbProps {
  page: SlidePageData;
  index: number;
  active: boolean;
  canEdit: boolean;
  canDelete: boolean;
  isDragOver?: boolean;
  thumbHeight: number;
  peers?: Array<{ name: string; color: string }>;
  onSelect: (slideId: string) => void;
  onDuplicate: (slideId: string) => void;
  onDelete: (slideId: string) => void;
  onDragStartThumb?: (idx: number) => void;
  onDragOverThumb?: (idx: number) => void;
  onDropThumb?: (idx: number) => void;
  onDragEndThumb?: () => void;
}

const SlideThumbItem = memo(function SlideThumbItem({
  page,
  index,
  active,
  canEdit,
  canDelete,
  isDragOver = false,
  thumbHeight,
  peers,
  onSelect,
  onDuplicate,
  onDelete,
  onDragStartThumb,
  onDragOverThumb,
  onDropThumb,
  onDragEndThumb,
}: SlideThumbProps) {
  const slideW = page.slideWidth ?? 960;
  const thumbScale = THUMB_PREVIEW_WIDTH / slideW;
  return (
    <div
      draggable={canEdit}
      onDragStart={() => onDragStartThumb?.(index)}
      onDragOver={(e) => {
        if (!canEdit) return;
        e.preventDefault();
        onDragOverThumb?.(index);
      }}
      onDrop={(e) => {
        if (!canEdit) return;
        e.preventDefault();
        onDropThumb?.(index);
      }}
      onDragEnd={() => onDragEndThumb?.()}
      className={`slide-thumb-card ${active ? 'active' : ''} ${isDragOver ? 'thumb-drag-over' : ''}`}
      style={{ height: `${thumbHeight + 14}px` }}
      onClick={() => onSelect(page.id)}
      title={canEdit ? '点击切换页面，上下拖拽调整幻灯片顺序' : undefined}
    >
      <span className="slide-thumb-num">{index + 1}</span>
      <div className="slide-thumb-body">
        <div
          className="slide-thumb-live-frame"
          style={{ width: `${THUMB_PREVIEW_WIDTH}px`, height: `${thumbHeight}px` }}
        >
          <SlideSurface page={page} scale={thumbScale} interactive={false} thumbnailMode />
        </div>
        {canEdit && (
          <div className="slide-thumb-actions" onClick={(e) => e.stopPropagation()}>
            <button
              type="button"
              className="icon-btn-dark"
              title="复制当前页（Ctrl+D）"
              onClick={() => onDuplicate(page.id)}
            >
              <Copy size={11} />
            </button>
            {canDelete && (
              <button
                type="button"
                className="icon-btn-dark danger"
                title="删除当前页"
                onClick={() => onDelete(page.id)}
              >
                <Trash2 size={11} />
              </button>
            )}
          </div>
        )}
        {peers && peers.length > 0 && (
          <div className="slide-thumb-peers">
            {peers.map((p, i) => (
              <span
                key={i}
                className="mini-peer-dot"
                style={{ backgroundColor: p.color }}
                title={`${p.name} 正在查看此页`}
              />
            ))}
          </div>
        )}
      </div>
    </div>
  );
});

function SlideDeckPaneImpl({
  ydoc,
  provider,
  docId,
  docTitle,
  role,
  canEdit,
  userId,
  userName,
  userColor,
  onPptReplaced,
  onRegisterPrintProvider,
  onOpenPrintPreview,
  onNotify,
  onOpenAiSelection,
  isActiveView = true,
}: SlideDeckPaneProps) {
  const model = useMemo(() => new SlidesYjsModel(ydoc), [ydoc]);
  const [slides, setSlides] = useState<SlidePageData[]>([]);
  const slidesRef = useRef<SlidePageData[]>(slides);
  slidesRef.current = slides;

  const [activeSlideId, setActiveSlideId] = useState<string | null>(null);
  const [selectedElIds, setSelectedElIds] = useState<Set<string>>(() => new Set());
  const [editingElId, setEditingElId] = useState<string | null>(null);
  const [inspectorOpen, setInspectorOpen] = useState(false);
  const [openMenu, setOpenMenu] = useState<'insert' | 'layout' | 'theme' | null>(null);
  const [insertTab, setInsertTab] = useState<'shapes' | 'lines' | 'table' | 'chart'>('shapes');
  const [tableHover, setTableHover] = useState<{ r: number; c: number }>({ r: 3, c: 4 });

  // Presentation mode state (Keynote-grade)
  const [presenting, setPresenting] = useState(false);
  const [presentDir, setPresentDir] = useState<'next' | 'prev'>('next');
  const [presentIdle, setPresentIdle] = useState(false);
  const [presentScreenMask, setPresentScreenMask] = useState<'none' | 'black' | 'white'>('none');
  const [presentLaserOn, setPresentLaserOn] = useState(false);
  const [laserPos, setLaserPos] = useState<{ x: number; y: number } | null>(null);
  const [presentGridOpen, setPresentGridOpen] = useState(false);
  const [presentHudOpen, setPresentHudOpen] = useState(false);
  const [presentTimerSec, setPresentTimerSec] = useState(0);
  const [presentTimerPaused, setPresentTimerPaused] = useState(false);
  const [jumpDigitBuf, setJumpDigitBuf] = useState('');

  const [exporting, setExporting] = useState(false);
  const [importingPpt, setImportingPpt] = useState(false);
  const [uploadingImage, setUploadingImage] = useState(false);

  // Canvas interaction overlays
  const [snapGuides, setSnapGuides] = useState<{ x?: number; y?: number }>({});
  const [spacingGuides, setSpacingGuides] = useState<SpacingGuide[]>([]);
  const [liveHud, setLiveHud] = useState<LiveHudBadge | null>(null);
  const [marqueeBox, setMarqueeBox] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const [resizePreview, setResizePreview] = useState<{
    elId: string;
    x: number;
    y: number;
    w: number;
    h: number;
  } | null>(null);
  const [rotatePreview, setRotatePreview] = useState<{ elId: string; rotation: number } | null>(null);

  // Thumbnail drag & virtualization state
  const [dragThumbIdx, setDragThumbIdx] = useState<number | null>(null);
  const [overThumbIdx, setOverThumbIdx] = useState<number | null>(null);
  const dragThumbIdxRef = useRef<number | null>(null);
  const thumbRailRef = useRef<HTMLDivElement | null>(null);
  const [thumbScrollTop, setThumbScrollTop] = useState(0);
  const [thumbRailHeight, setThumbRailHeight] = useState(640);

  const sourcePptxRef = useRef<Uint8Array | null>(null);
  const [zoomMode, setZoomMode] = useState<'fit' | number>('fit');
  const [stageBoxSize, setStageBoxSize] = useState({ width: 960, height: 600 });
  const [presentViewport, setPresentViewport] = useState(() => ({
    width: window.innerWidth,
    height: window.innerHeight,
  }));
  const [peerSlides, setPeerSlides] = useState<
    Record<string, Array<{ name: string; color: string }>>
  >({});

  // Local 0ms latency text/rich/notes drafts before coalesced Yjs commits
  const [textDrafts, setTextDrafts] = useState<Record<string, string>>({});
  const [richDrafts, setRichDrafts] = useState<
    Record<string, { content: string; paragraphs: SlideParagraph[] }>
  >({});
  const [notesDraft, setNotesDraft] = useState<{ slideId: string; value: string } | null>(null);
  const loadedFontKeysRef = useRef<Set<string>>(new Set());

  const undoManagerRef = useRef<Y.UndoManager | null>(null);
  const stageScrollRef = useRef<HTMLDivElement | null>(null);
  const stageCardRef = useRef<HTMLDivElement | null>(null);
  const presentOverlayRef = useRef<HTMLDivElement | null>(null);
  const presentIdleTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const jumpBufTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const pptFileInputRef = useRef<HTMLInputElement | null>(null);
  const slideImgInputRef = useRef<HTMLInputElement | null>(null);
  const clipboardElsRef = useRef<SlideElementData[]>([]);
  const suppressStageClickRef = useRef(false);
  const suppressElClickRef = useRef(false);
  const docTitleRef = useRef(docTitle);
  docTitleRef.current = docTitle;

  const textFlushTimersRef = useRef<
    Map<string, { timer: ReturnType<typeof setTimeout>; commit: () => void }>
  >(new Map());
  const activeResizeCleanupRef = useRef<(() => void) | null>(null);
  const activeRotateCleanupRef = useRef<(() => void) | null>(null);
  const activeMarqueeCleanupRef = useRef<(() => void) | null>(null);

  const selectedElId = useMemo(() => {
    const first = selectedElIds.values().next();
    return first.done ? null : first.value;
  }, [selectedElIds]);

  const flushAllPendingText = useCallback(() => {
    const entries = Array.from(textFlushTimersRef.current.entries());
    textFlushTimersRef.current.clear();
    for (const [, entry] of entries) {
      clearTimeout(entry.timer);
      try {
        entry.commit();
      } catch {
        // ignore if doc destroyed
      }
    }
  }, []);

  // 60FPS zero-rerender GPU drag state (single & multi-select + equal-spacing + fresh guide refs)
  const dragRef = useRef<{
    slideId: string;
    elId: string;
    node: HTMLElement;
    multiNodes: Array<{ elId: string; node: HTMLElement; origX: number; origY: number }>;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    elW: number;
    elH: number;
    snapTargetsX: number[];
    snapTargetsY: number[];
    siblings: Array<{ x: number; y: number; w: number; h: number }>;
    scale: number;
    slideW: number;
    slideH: number;
    dxLogical: number;
    dyLogical: number;
    finalX: number;
    finalY: number;
    guideX?: number;
    guideY?: number;
    spacing: SpacingGuide[];
    hud: LiveHudBadge | null;
    rafId: number | null;
  } | null>(null);

  // 60FPS RAF-throttled 8-handle resize state with magnetic snap & Shift aspect-lock
  const resizeRef = useRef<{
    slideId: string;
    elId: string;
    elType: SlideElementData['type'];
    dir: ResizeHandleDir;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
    scale: number;
    snapTargetsX: number[];
    snapTargetsY: number[];
    lastRect: { x: number; y: number; w: number; h: number };
    guideX?: number;
    guideY?: number;
    rafId: number | null;
  } | null>(null);

  // 60FPS RAF-throttled rotation state
  const rotateRef = useRef<{
    slideId: string;
    elId: string;
    cx: number;
    cy: number;
    origRot: number;
    lastRot: number;
    hudX: number;
    hudY: number;
    rafId: number | null;
  } | null>(null);

  useEffect(() => {
    const slidesRoot = ydoc.getMap(YDOC_ROOTS.SLIDES);
    const um = new Y.UndoManager(slidesRoot, {
      trackedOrigins: new Set(['local-slide', 'local-smart-transform']),
    });
    undoManagerRef.current = um;

    const refresh = () => {
      const list = model.listSlides();
      setSlides(list);
      setActiveSlideId((prev) =>
        prev && list.some((s) => s.id === prev) ? prev : (list[0]?.id ?? null),
      );
    };

    refresh();
    slidesRoot.observeDeep(refresh);
    const onGlobalFlush = () => flushAllPendingText();
    window.addEventListener('office:flush-pending', onGlobalFlush);
    window.addEventListener('beforeunload', onGlobalFlush);
    return () => {
      window.removeEventListener('office:flush-pending', onGlobalFlush);
      window.removeEventListener('beforeunload', onGlobalFlush);
      activeResizeCleanupRef.current?.();
      activeRotateCleanupRef.current?.();
      activeMarqueeCleanupRef.current?.();
      flushAllPendingText();
      slidesRoot.unobserveDeep(refresh);
      um.destroy();
    };
  }, [ydoc, model, flushAllPendingText]);

  // Register embedded fonts extracted from ppt/fonts/*.fntdata
  useEffect(() => {
    if (typeof FontFace === 'undefined' || typeof document === 'undefined' || !document.fonts) {
      return;
    }
    const metaMap = ydoc.getMap<unknown>(YDOC_ROOTS.META);
    let cancelled = false;

    const loadEmbeddedFonts = () => {
      const fonts = readSlideEmbeddedFonts(ydoc);
      for (const font of fonts) {
        const key = `${font.family}|${font.weight ?? 'normal'}|${font.style ?? 'normal'}|${font.url}`;
        if (loadedFontKeysRef.current.has(key)) continue;
        loadedFontKeysRef.current.add(key);
        const face = new FontFace(font.family, `url("${font.url}")`, {
          weight: font.weight ?? 'normal',
          style: font.style ?? 'normal',
        });
        void face
          .load()
          .then((loaded) => {
            if (!cancelled) document.fonts.add(loaded);
          })
          .catch(() => {
            // Metric fallback stack applies cleanly
          });
      }
    };

    loadEmbeddedFonts();
    metaMap.observe(loadEmbeddedFonts);
    return () => {
      cancelled = true;
      metaMap.unobserve(loadEmbeddedFonts);
    };
  }, [ydoc]);

  // Measure center stage viewport via ResizeObserver
  useEffect(() => {
    const container = stageScrollRef.current;
    if (!container) return;
    const updateSize = () => {
      setStageBoxSize({
        width: Math.max(320, container.clientWidth - 56),
        height: Math.max(240, container.clientHeight - 108),
      });
    };
    updateSize();
    const ro = new ResizeObserver(updateSize);
    ro.observe(container);
    return () => ro.disconnect();
  }, [inspectorOpen]);

  // Measure thumbnail rail viewport for virtualization
  useEffect(() => {
    const rail = thumbRailRef.current;
    if (!rail) return;
    const updateRail = () => setThumbRailHeight(Math.max(240, rail.clientHeight));
    updateRail();
    const ro = new ResizeObserver(updateRail);
    ro.observe(rail);
    return () => ro.disconnect();
  }, []);

  // Ctrl+Wheel smooth canvas zoom on .slide-stage-area
  const stageScaleRef = useRef(1);
  useEffect(() => {
    const el = stageScrollRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const step = e.deltaY < 0 ? 0.1 : -0.1;
      setZoomMode((prev) => {
        const base = prev === 'fit' ? stageScaleRef.current : prev;
        return Math.max(0.35, Math.min(2.5, Number((base + step).toFixed(2))));
      });
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, []);

  // Close open toolbar popovers on outside click
  useEffect(() => {
    if (!openMenu) return;
    const onDocClick = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('.ppt-popover-anchor')) return;
      setOpenMenu(null);
    };
    window.addEventListener('pointerdown', onDocClick);
    return () => window.removeEventListener('pointerdown', onDocClick);
  }, [openMenu]);

  // Native Fullscreen API sync + viewport resize + idle capsule timer + elapsed timer
  useEffect(() => {
    if (!presenting) {
      setPresentScreenMask('none');
      setPresentLaserOn(false);
      setLaserPos(null);
      setPresentGridOpen(false);
      setPresentHudOpen(false);
      setJumpDigitBuf('');
      if (presentIdleTimerRef.current) clearTimeout(presentIdleTimerRef.current);
      if (document.fullscreenElement && document.fullscreenElement === presentOverlayRef.current) {
        void document.exitFullscreen?.().catch(() => {});
      }
      return;
    }

    setPresentTimerSec(0);
    setPresentTimerPaused(false);
    setPresentIdle(false);

    const overlay = presentOverlayRef.current;
    if (overlay && document.fullscreenElement !== overlay) {
      void overlay.requestFullscreen?.().catch(() => {
        // Browsers without fullscreen or gesture restrictions keep full-viewport fixed overlay
      });
    }

    const onResize = () =>
      setPresentViewport({ width: window.innerWidth, height: window.innerHeight });
    const onFsChange = () => {
      onResize();
      if (!document.fullscreenElement && overlay) {
        // User exited native fullscreen via browser Esc or system button
        setPresenting(false);
      }
    };
    onResize();
    window.addEventListener('resize', onResize);
    document.addEventListener('fullscreenchange', onFsChange);
    return () => {
      window.removeEventListener('resize', onResize);
      document.removeEventListener('fullscreenchange', onFsChange);
    };
  }, [presenting]);

  // Elapsed timer in Presentation Presenter HUD
  useEffect(() => {
    if (!presenting || presentTimerPaused) return;
    const id = window.setInterval(() => {
      setPresentTimerSec((s) => s + 1);
    }, 1000);
    return () => window.clearInterval(id);
  }, [presenting, presentTimerPaused]);

  const bumpPresentActivity = useCallback(() => {
    setPresentIdle(false);
    if (presentIdleTimerRef.current) clearTimeout(presentIdleTimerRef.current);
    presentIdleTimerRef.current = setTimeout(() => {
      setPresentIdle(true);
    }, 2200);
  }, []);

  useEffect(() => {
    if (presenting) bumpPresentActivity();
  }, [presenting, bumpPresentActivity]);

  // Awareness sync
  useEffect(() => {
    provider.awareness?.setLocalStateField('user', {
      name: userName,
      color: userColor,
    });
    provider.awareness?.setLocalStateField('activeSlideId', activeSlideId);
  }, [provider, activeSlideId, userName, userColor]);

  useEffect(() => {
    let lastSig = '';
    const updatePeers = () => {
      const states = provider.awareness?.getStates();
      if (!states) return;
      const bySlide: Record<string, Array<{ name: string; color: string }>> = {};
      states.forEach((st) => {
        const sid = st.activeSlideId as string | undefined;
        const u = st.user as { name?: string; color?: string } | undefined;
        if (sid && u?.name) {
          if (!bySlide[sid]) bySlide[sid] = [];
          bySlide[sid].push({ name: u.name, color: u.color ?? '#2563EB' });
        }
      });
      const sig = JSON.stringify(bySlide);
      if (sig !== lastSig) {
        lastSig = sig;
        setPeerSlides(bySlide);
      }
    };
    provider.awareness?.on('change', updatePeers);
    updatePeers();
    return () => {
      provider.awareness?.off('change', updatePeers);
    };
  }, [provider]);

  const activeIndex = slides.findIndex((s) => s.id === activeSlideId);
  const activeSlide = activeIndex >= 0 ? slides[activeIndex] : slides[0] ?? null;
  const slideW = activeSlide?.slideWidth ?? 960;
  const slideH = activeSlide?.slideHeight ?? 540;

  const fitScale = useMemo(() => {
    const sw = stageBoxSize.width / slideW;
    const sh = stageBoxSize.height / slideH;
    return Math.max(0.35, Math.min(1.5, Math.min(sw, sh)));
  }, [stageBoxSize, slideW, slideH]);

  const stageScale = zoomMode === 'fit' ? fitScale : zoomMode;
  stageScaleRef.current = stageScale;

  const presentScale = useMemo(() => {
    const hudReserveW = presentHudOpen ? Math.min(340, Math.round(presentViewport.width * 0.28)) : 0;
    const availW = Math.max(320, presentViewport.width - hudReserveW - (presentHudOpen ? 36 : 0));
    const availH = Math.max(240, presentViewport.height - (presentHudOpen ? 32 : 0));
    return Math.min(availW / slideW, availH / slideH);
  }, [presentViewport, presentHudOpen, slideW, slideH]);

  const selectedElements = useMemo(
    () => (activeSlide ? activeSlide.elements.filter((e) => selectedElIds.has(e.id)) : []),
    [activeSlide, selectedElIds],
  );
  const selectedEl = selectedElements.length === 1 ? selectedElements[0] : null;
  const selectedDraftKey = activeSlide && selectedEl ? `${activeSlide.id}:${selectedEl.id}` : '';
  const selectedText = selectedEl && !['image', 'chart', 'line', 'table'].includes(selectedEl.type)
    ? richDrafts[selectedDraftKey]?.content ?? textDrafts[selectedDraftKey] ?? selectedEl.content
    : '';

  // Virtualized thumbnail rail geometry
  const thumbHeight = Math.max(64, Math.round(THUMB_PREVIEW_WIDTH * (slideH / slideW)));
  const thumbStride = thumbHeight + 22; // card height (thumbHeight + 14) + 8px gap
  const virtualStart = Math.max(0, Math.floor(thumbScrollTop / thumbStride) - THUMB_OVERSCAN);
  const virtualEnd = Math.min(
    slides.length,
    Math.ceil((thumbScrollTop + thumbRailHeight) / thumbStride) + THUMB_OVERSCAN,
  );

  // Auto-scroll thumbnail rail when active slide moves out of visible window
  useEffect(() => {
    const rail = thumbRailRef.current;
    if (!rail || activeIndex < 0) return;
    const cardTop = activeIndex * thumbStride;
    const cardBottom = cardTop + thumbStride;
    if (cardTop < rail.scrollTop) {
      rail.scrollTo({ top: Math.max(0, cardTop - 8), behavior: 'smooth' });
    } else if (cardBottom > rail.scrollTop + rail.clientHeight) {
      rail.scrollTo({ top: cardBottom - rail.clientHeight + 8, behavior: 'smooth' });
    }
  }, [activeIndex, thumbStride]);

  const navigateSlide = useCallback(
    (nextIndex: number) => {
      const list = slidesRef.current;
      if (nextIndex < 0 || nextIndex >= list.length) return;
      const curIdx = list.findIndex((s) => s.id === activeSlideId);
      setPresentDir(nextIndex >= curIdx ? 'next' : 'prev');
      setActiveSlideId(list[nextIndex].id);
    },
    [activeSlideId],
  );

  // Full PowerPoint / Keynote keyboard shortcuts (strictly gated on isActiveView so hidden keep-alive PPT never intercepts File Drive keys!)
  useEffect(() => {
    if (!isActiveView) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector('.modal-backdrop')) return;
      if (presenting) {
        bumpPresentActivity();
        if (e.key === 'Escape') {
          e.preventDefault();
          if (presentGridOpen) setPresentGridOpen(false);
          else if (presentScreenMask !== 'none') setPresentScreenMask('none');
          else setPresenting(false);
          return;
        }
        if (presentScreenMask !== 'none') {
          const lk = e.key.toLowerCase();
          if (lk === 'b' || lk === 'w' || e.key === ' ') {
            e.preventDefault();
            setPresentScreenMask('none');
            return;
          }
        }
        if (/^[0-9]$/.test(e.key)) {
          e.preventDefault();
          setJumpDigitBuf((prev) => (prev + e.key).slice(-3));
          if (jumpBufTimerRef.current) clearTimeout(jumpBufTimerRef.current);
          jumpBufTimerRef.current = setTimeout(() => setJumpDigitBuf(''), 2000);
          return;
        }
        if (e.key === 'Enter' && jumpDigitBuf) {
          e.preventDefault();
          const num = parseInt(jumpDigitBuf, 10);
          setJumpDigitBuf('');
          if (Number.isFinite(num) && slides.length > 0) {
            const targetIdx = Math.max(0, Math.min(slides.length - 1, num - 1));
            setPresentDir(targetIdx >= activeIndex ? 'next' : 'prev');
            setActiveSlideId(slides[targetIdx].id);
            setPresentGridOpen(false);
          }
          return;
        }
        const lk = e.key.toLowerCase();
        if (lk === 'b') {
          e.preventDefault();
          setPresentScreenMask((m) => (m === 'black' ? 'none' : 'black'));
        } else if (lk === 'w') {
          e.preventDefault();
          setPresentScreenMask((m) => (m === 'white' ? 'none' : 'white'));
        } else if (lk === 'l') {
          e.preventDefault();
          setPresentLaserOn((on) => !on);
        } else if (lk === 'g') {
          e.preventDefault();
          setPresentGridOpen((open) => !open);
        } else if (lk === 'n') {
          e.preventDefault();
          setPresentHudOpen((open) => !open);
        } else if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ' || e.key === 'ArrowDown') {
          e.preventDefault();
          setPresentGridOpen(false);
          if (activeIndex < slides.length - 1) {
            setPresentDir('next');
            setActiveSlideId(slides[activeIndex + 1].id);
          }
        } else if (e.key === 'ArrowLeft' || e.key === 'PageUp' || e.key === 'ArrowUp' || e.key === 'Backspace') {
          e.preventDefault();
          setPresentGridOpen(false);
          if (activeIndex > 0) {
            setPresentDir('prev');
            setActiveSlideId(slides[activeIndex - 1].id);
          }
        } else if (e.key === 'Home' && slides.length > 0) {
          e.preventDefault();
          setPresentDir('prev');
          setActiveSlideId(slides[0].id);
        } else if (e.key === 'End' && slides.length > 0) {
          e.preventDefault();
          setPresentDir('next');
          setActiveSlideId(slides[slides.length - 1].id);
        }
        return;
      }

      if (e.key === 'F5') {
        e.preventDefault();
        flushAllPendingText();
        if (!e.shiftKey && slides.length > 0) setActiveSlideId(slides[0].id);
        setPresenting(true);
        return;
      }

      const mod = e.ctrlKey || e.metaKey;
      const typing = isTypingInInput(e.target);

      if (e.key === 'Escape') {
        if (openMenu) {
          setOpenMenu(null);
        } else if (editingElId) {
          flushAllPendingText();
          setEditingElId(null);
        } else if (typing && e.target instanceof HTMLElement) {
          e.target.blur();
        } else {
          setSelectedElIds(new Set());
        }
        return;
      }

      if (e.key === 'PageDown' && !typing) {
        e.preventDefault();
        if (activeIndex < slides.length - 1) {
          flushAllPendingText();
          setActiveSlideId(slides[activeIndex + 1].id);
          setSelectedElIds(new Set());
          setEditingElId(null);
        }
        return;
      }
      if (e.key === 'PageUp' && !typing) {
        e.preventDefault();
        if (activeIndex > 0) {
          flushAllPendingText();
          setActiveSlideId(slides[activeIndex - 1].id);
          setSelectedElIds(new Set());
          setEditingElId(null);
        }
        return;
      }

      if (!canEdit) return;

      if (
        e.key === 'Enter' &&
        !typing &&
        selectedEl &&
        selectedEl.type !== 'image' &&
        selectedEl.type !== 'line' &&
        selectedEl.type !== 'table' &&
        selectedEl.type !== 'chart'
      ) {
        e.preventDefault();
        setEditingElId(selectedEl.id);
        return;
      }

      if (mod && !typing) {
        const key = e.key.toLowerCase();
        if (key === 'z' && !e.shiftKey) {
          e.preventDefault();
          undoManagerRef.current?.undo();
          return;
        }
        if (key === 'y' || (key === 'z' && e.shiftKey)) {
          e.preventDefault();
          undoManagerRef.current?.redo();
          return;
        }
        if (key === 'a' && activeSlide) {
          e.preventDefault();
          const allIds = activeSlide.elements.filter((el) => !el.fromMaster).map((el) => el.id);
          setSelectedElIds(new Set(allIds));
          return;
        }
        if (key === 'c' && activeSlide && selectedElements.length > 0) {
          e.preventDefault();
          clipboardElsRef.current = selectedElements.map((el) => JSON.parse(JSON.stringify(el)));
          onNotify?.(`已复制 ${selectedElements.length} 个元素`, 'info');
          return;
        }
        if (key === 'v' && activeSlide && clipboardElsRef.current.length > 0) {
          e.preventDefault();
          const pastedIds: string[] = [];
          ydoc.transact(() => {
            for (const src of clipboardElsRef.current) {
              const { id: _ignore, fromMaster: _fm, ...rest } = src;
              const created = model.addElement(activeSlide.id, {
                ...rest,
                x: Math.min(slideW - 40, src.x + 20),
                y: Math.min(slideH - 30, src.y + 20),
              });
              if (created) pastedIds.push(created.id);
            }
          }, 'local-slide');
          if (pastedIds.length > 0) {
            setSelectedElIds(new Set(pastedIds));
            // Shift clipboard offset so repeated Ctrl+V cascades neatly
            clipboardElsRef.current = clipboardElsRef.current.map((c) => ({
              ...c,
              x: Math.min(slideW - 40, c.x + 20),
              y: Math.min(slideH - 30, c.y + 20),
            }));
          }
          return;
        }
      }

      if (mod && !typing && e.key.toLowerCase() === 'm' && !e.shiftKey) {
        e.preventDefault();
        flushAllPendingText();
        const created = model.addSlide(
          { title: `第 ${slides.length + 1} 页`, slideWidth: slideW, slideHeight: slideH },
          activeIndex >= 0 ? activeIndex + 1 : undefined,
        );
        setActiveSlideId(created.id);
        setSelectedElIds(new Set());
        setEditingElId(null);
        return;
      }

      if (mod && !typing && e.key.toLowerCase() === 'd' && activeSlide) {
        e.preventDefault();
        flushAllPendingText();
        if (selectedElements.length > 0) {
          const clonedIds: string[] = [];
          ydoc.transact(() => {
            for (const el of selectedElements) {
              const { id: _ignore, ...rest } = el;
              const cloned = model.addElement(activeSlide.id, {
                ...rest,
                x: Math.min(slideW - 60, el.x + 20),
                y: Math.min(slideH - 40, el.y + 20),
              });
              if (cloned) clonedIds.push(cloned.id);
            }
          }, 'local-slide');
          if (clonedIds.length > 0) setSelectedElIds(new Set(clonedIds));
        } else {
          const copy = model.duplicateSlide(activeSlide.id);
          if (copy) setActiveSlideId(copy.id);
        }
        return;
      }

      if (mod && !typing && activeSlide && selectedEl) {
        const key = e.key.toLowerCase();
        if (key === 'b') {
          e.preventDefault();
          const nextBold = !selectedEl.bold;
          model.updateElement(activeSlide.id, selectedEl.id, {
            bold: nextBold,
            paragraphs: selectedEl.paragraphs?.map((p) => ({
              ...p,
              runs: p.runs.map((r) => ({ ...r, bold: nextBold })),
            })),
          });
          return;
        }
        if (e.key === ']' || e.key === '[') {
          e.preventDefault();
          const delta = e.key === ']' ? 2 : -2;
          const nextSz = Math.max(8, Math.min(72, Math.round((selectedEl.fontSize ?? 16) + delta)));
          model.updateElement(activeSlide.id, selectedEl.id, {
            fontSize: nextSz,
            paragraphs: selectedEl.paragraphs?.map((p) => ({
              ...p,
              runs: p.runs.map((r) => ({
                ...r,
                fontSize: Math.max(8, Math.min(72, Math.round((r.fontSize ?? selectedEl.fontSize ?? 16) + delta))),
              })),
            })),
          });
          return;
        }
      }

      if (!typing && activeSlide && selectedElements.length > 0) {
        if (e.key === 'Delete' || e.key === 'Backspace') {
          e.preventDefault();
          ydoc.transact(() => {
            for (const el of selectedElements) {
              model.deleteElement(activeSlide.id, el.id);
            }
          }, 'local-slide');
          setSelectedElIds(new Set());
          setEditingElId(null);
          return;
        }
        const step = e.shiftKey ? 10 : 2;
        if (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'ArrowUp' || e.key === 'ArrowDown') {
          e.preventDefault();
          const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
          const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
          ydoc.transact(() => {
            for (const el of selectedElements) {
              model.updateElement(activeSlide.id, el.id, {
                x: Math.max(-40, Math.min(slideW - 20, el.x + dx)),
                y: Math.max(-40, Math.min(slideH - 20, el.y + dy)),
              });
            }
          }, 'local-slide');
        }
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    isActiveView,
    presenting,
    presentGridOpen,
    presentScreenMask,
    jumpDigitBuf,
    activeIndex,
    activeSlide,
    selectedEl,
    selectedElements,
    editingElId,
    openMenu,
    slides,
    canEdit,
    model,
    ydoc,
    slideW,
    slideH,
    flushAllPendingText,
    bumpPresentActivity,
    onNotify,
  ]);

  // 60FPS GPU drag (single & multi-select + fresh guide refs + equal-spacing badges + live HUD)
  const handleElementPointerDown = useCallback(
    (e: React.PointerEvent, el: SlideElementData) => {
      if (!canEdit || presenting || !activeSlide || editingElId === el.id) return;
      const targetEl = e.target as HTMLElement;
      if (
        targetEl.tagName === 'TEXTAREA' ||
        targetEl.tagName === 'INPUT' ||
        targetEl.closest?.('.slide-rich-editor-shell') ||
        targetEl.closest?.('.slide-table-minibar')
      ) {
        return;
      }
      e.stopPropagation();

      // Let onClick perform clean Shift+Click multi-select toggling without double-toggling
      if (e.shiftKey) {
        return;
      }

      // Determine active selection set for drag (preserve multi-select when clicking a selected item)
      let dragSet: Set<string>;
      if (selectedElIds.has(el.id) && selectedElIds.size > 1) {
        dragSet = selectedElIds;
      } else {
        dragSet = new Set([el.id]);
        setSelectedElIds(dragSet);
      }

      if (editingElId && editingElId !== el.id) {
        flushAllPendingText();
        setEditingElId(null);
      }

      const node = e.currentTarget as HTMLElement;
      node.style.willChange = 'transform';

      const multiNodes: Array<{ elId: string; node: HTMLElement; origX: number; origY: number }> = [];
      if (dragSet.size > 1 && stageCardRef.current) {
        for (const item of activeSlide.elements) {
          if (!dragSet.has(item.id)) continue;
          const dom = stageCardRef.current.querySelector<HTMLElement>(`[data-slide-el-id="${CSS.escape(item.id)}"]`);
          if (dom) {
            dom.style.willChange = 'transform';
            multiNodes.push({ elId: item.id, node: dom, origX: item.x, origY: item.y });
          }
        }
      }

      // Precompute snap targets & non-selected siblings for smart equal-spacing guides
      const targetsX: number[] = [slideW / 2, 48, slideW - 48];
      const targetsY: number[] = [slideH / 2, 36, slideH - 36];
      const siblings: Array<{ x: number; y: number; w: number; h: number }> = [];
      for (const sib of activeSlide.elements) {
        if (dragSet.has(sib.id) || sib.fromMaster) continue;
        targetsX.push(sib.x, sib.x + sib.w / 2, sib.x + sib.w);
        targetsY.push(sib.y, sib.y + sib.h / 2, sib.y + sib.h);
        siblings.push({ x: sib.x, y: sib.y, w: sib.w, h: sib.h });
      }

      dragRef.current = {
        slideId: activeSlide.id,
        elId: el.id,
        node,
        multiNodes,
        startClientX: e.clientX,
        startClientY: e.clientY,
        origX: el.x,
        origY: el.y,
        elW: el.w,
        elH: el.h,
        snapTargetsX: targetsX,
        snapTargetsY: targetsY,
        siblings,
        scale: stageScale,
        slideW,
        slideH,
        dxLogical: 0,
        dyLogical: 0,
        finalX: el.x,
        finalY: el.y,
        guideX: undefined,
        guideY: undefined,
        spacing: [],
        hud: null,
        rafId: null,
      };
      node.setPointerCapture(e.pointerId);
    },
    [canEdit, presenting, activeSlide, editingElId, selectedElIds, stageScale, slideW, slideH, flushAllPendingText],
  );

  const handleElementPointerMove = useCallback((e: React.PointerEvent) => {
    const d = dragRef.current;
    if (!d) return;
    const rawDx = (e.clientX - d.startClientX) / d.scale;
    const rawDy = (e.clientY - d.startClientY) / d.scale;
    let nextX = Math.max(-40, Math.min(d.slideW - 10, Math.round((d.origX + rawDx) * 10) / 10));
    let nextY = Math.max(-40, Math.min(d.slideH - 10, Math.round((d.origY + rawDy) * 10) / 10));

    const SNAP_TOL = 6;
    let guideX: number | undefined;
    let guideY: number | undefined;
    const spacing: SpacingGuide[] = [];

    if (!e.altKey) {
      let bestDx = SNAP_TOL + 1;
      for (const tx of d.snapTargetsX) {
        for (const offset of [0, d.elW / 2, d.elW]) {
          const diff = tx - (nextX + offset);
          if (Math.abs(diff) < bestDx) {
            bestDx = Math.abs(diff);
            nextX = Math.round((tx - offset) * 10) / 10;
            guideX = tx;
          }
        }
      }
      let bestDy = SNAP_TOL + 1;
      for (const ty of d.snapTargetsY) {
        for (const offset of [0, d.elH / 2, d.elH]) {
          const diff = ty - (nextY + offset);
          if (Math.abs(diff) < bestDy) {
            bestDy = Math.abs(diff);
            nextY = Math.round((ty - offset) * 10) / 10;
            guideY = ty;
          }
        }
      }

      // Equal-spacing snap & distance pills between adjacent horizontal / vertical siblings
      let leftNeighbor: { x: number; y: number; w: number; h: number } | null = null;
      let rightNeighbor: { x: number; y: number; w: number; h: number } | null = null;
      let topNeighbor: { x: number; y: number; w: number; h: number } | null = null;
      let bottomNeighbor: { x: number; y: number; w: number; h: number } | null = null;

      for (const sib of d.siblings) {
        const yOverlap = Math.min(nextY + d.elH, sib.y + sib.h) - Math.max(nextY, sib.y);
        if (yOverlap > 6) {
          if (sib.x + sib.w <= nextX + 2) {
            if (!leftNeighbor || sib.x + sib.w > leftNeighbor.x + leftNeighbor.w) leftNeighbor = sib;
          } else if (sib.x >= nextX + d.elW - 2) {
            if (!rightNeighbor || sib.x < rightNeighbor.x) rightNeighbor = sib;
          }
        }
        const xOverlap = Math.min(nextX + d.elW, sib.x + sib.w) - Math.max(nextX, sib.x);
        if (xOverlap > 6) {
          if (sib.y + sib.h <= nextY + 2) {
            if (!topNeighbor || sib.y + sib.h > topNeighbor.y + topNeighbor.h) topNeighbor = sib;
          } else if (sib.y >= nextY + d.elH - 2) {
            if (!bottomNeighbor || sib.y < bottomNeighbor.y) bottomNeighbor = sib;
          }
        }
      }

      if (leftNeighbor && rightNeighbor) {
        const leftEnd = leftNeighbor.x + leftNeighbor.w;
        const rightStart = rightNeighbor.x;
        const avail = rightStart - leftEnd - d.elW;
        if (avail > 4) {
          const eqGap = avail / 2;
          const targetX = leftEnd + eqGap;
          if (Math.abs(nextX - targetX) <= SNAP_TOL) {
            nextX = Math.round(targetX * 10) / 10;
            const midY = nextY + d.elH / 2;
            const gapPx = Math.round(eqGap);
            spacing.push(
              { axis: 'h', pos: midY, start: leftEnd, end: nextX, gap: gapPx },
              { axis: 'h', pos: midY, start: nextX + d.elW, end: rightStart, gap: gapPx },
            );
          }
        }
      }
      if (topNeighbor && bottomNeighbor) {
        const topEnd = topNeighbor.y + topNeighbor.h;
        const bottomStart = bottomNeighbor.y;
        const avail = bottomStart - topEnd - d.elH;
        if (avail > 4) {
          const eqGap = avail / 2;
          const targetY = topEnd + eqGap;
          if (Math.abs(nextY - targetY) <= SNAP_TOL) {
            nextY = Math.round(targetY * 10) / 10;
            const midX = nextX + d.elW / 2;
            const gapPx = Math.round(eqGap);
            spacing.push(
              { axis: 'v', pos: midX, start: topEnd, end: nextY, gap: gapPx },
              { axis: 'v', pos: midX, start: nextY + d.elH, end: bottomStart, gap: gapPx },
            );
          }
        }
      }
    }

    // Store ALL frame values on dragRef.current so RAF never reads a stale closure!
    d.finalX = nextX;
    d.finalY = nextY;
    d.dxLogical = nextX - d.origX;
    d.dyLogical = nextY - d.origY;
    d.guideX = guideX;
    d.guideY = guideY;
    d.spacing = spacing;
    d.hud =
      Math.abs(d.dxLogical) > 1 || Math.abs(d.dyLogical) > 1
        ? {
            x: (nextX + d.elW / 2) * d.scale,
            y: Math.max(8, nextY * d.scale - 28),
            text: `X ${Math.round(nextX)} · Y ${Math.round(nextY)}`,
          }
        : null;

    if (d.rafId === null) {
      d.rafId = requestAnimationFrame(() => {
        const cur = dragRef.current;
        if (!cur) return;
        cur.rafId = null;
        if (cur.multiNodes.length > 1) {
          for (const item of cur.multiNodes) {
            item.node.style.translate = `${cur.dxLogical}px ${cur.dyLogical}px`;
          }
        } else {
          cur.node.style.translate = `${cur.dxLogical}px ${cur.dyLogical}px`;
        }
        setSnapGuides((prev) =>
          prev.x === cur.guideX && prev.y === cur.guideY ? prev : { x: cur.guideX, y: cur.guideY },
        );
        setSpacingGuides((prev) =>
          prev.length === 0 && cur.spacing.length === 0 ? prev : cur.spacing,
        );
        setLiveHud((prev) =>
          prev && cur.hud && prev.text === cur.hud.text && Math.abs(prev.x - cur.hud.x) < 2 && Math.abs(prev.y - cur.hud.y) < 2
            ? prev
            : cur.hud,
        );
      });
    }
  }, []);

  const handleElementPointerUp = useCallback(() => {
    const d = dragRef.current;
    if (!d) return;
    dragRef.current = null;
    if (d.rafId !== null) cancelAnimationFrame(d.rafId);
    if (d.multiNodes.length > 1) {
      for (const item of d.multiNodes) {
        item.node.style.translate = '';
        item.node.style.willChange = '';
      }
    } else {
      d.node.style.translate = '';
      d.node.style.willChange = '';
    }
    setSnapGuides({});
    setSpacingGuides([]);
    setLiveHud(null);
    if (d.dxLogical !== 0 || d.dyLogical !== 0) {
      suppressElClickRef.current = true;
      window.setTimeout(() => {
        suppressElClickRef.current = false;
      }, 0);
      if (d.multiNodes.length > 1) {
        ydoc.transact(() => {
          for (const item of d.multiNodes) {
            model.updateElement(d.slideId, item.elId, {
              x: Math.round((item.origX + d.dxLogical) * 10) / 10,
              y: Math.round((item.origY + d.dyLogical) * 10) / 10,
            });
          }
        }, 'local-slide');
      } else {
        model.updateElement(d.slideId, d.elId, { x: d.finalX, y: d.finalY });
      }
    }
  }, [model, ydoc]);

  // 8-handle RAF-throttled live resize with magnetic snap & Shift aspect-ratio lock (default on for images)
  const handleResizePointerDown = useCallback(
    (e: React.PointerEvent, el: SlideElementData, dir: ResizeHandleDir) => {
      if (!canEdit || !activeSlide) return;
      e.preventDefault();
      e.stopPropagation();
      activeResizeCleanupRef.current?.();

      const targetsX: number[] = [slideW / 2, 48, slideW - 48];
      const targetsY: number[] = [slideH / 2, 36, slideH - 36];
      for (const sib of activeSlide.elements) {
        if (sib.id === el.id || sib.fromMaster) continue;
        targetsX.push(sib.x, sib.x + sib.w / 2, sib.x + sib.w);
        targetsY.push(sib.y, sib.y + sib.h / 2, sib.y + sib.h);
      }

      resizeRef.current = {
        slideId: activeSlide.id,
        elId: el.id,
        elType: el.type,
        dir,
        startClientX: e.clientX,
        startClientY: e.clientY,
        origX: el.x,
        origY: el.y,
        origW: el.w,
        origH: el.h,
        scale: stageScale,
        snapTargetsX: targetsX,
        snapTargetsY: targetsY,
        lastRect: { x: el.x, y: el.y, w: el.w, h: el.h },
        guideX: undefined,
        guideY: undefined,
        rafId: null,
      };

      const onMove = (ev: PointerEvent) => {
        const r = resizeRef.current;
        if (!r) return;
        const dx = (ev.clientX - r.startClientX) / r.scale;
        const dy = (ev.clientY - r.startClientY) / r.scale;
        let nx = r.origX;
        let ny = r.origY;
        let nw = r.origW;
        let nh = r.origH;
        const SNAP_TOL = 6;
        let guideX: number | undefined;
        let guideY: number | undefined;

        if (r.dir.includes('e')) {
          nw = Math.max(16, r.origW + dx);
          if (!ev.altKey) {
            const right = nx + nw;
            let best = SNAP_TOL + 1;
            for (const tx of r.snapTargetsX) {
              const diff = Math.abs(tx - right);
              if (diff < best && tx - nx >= 16) {
                best = diff;
                nw = tx - nx;
                guideX = tx;
              }
            }
          }
        }
        if (r.dir.includes('w')) {
          const clampedDx = Math.min(dx, r.origW - 16);
          nx = r.origX + clampedDx;
          nw = r.origW - clampedDx;
          if (!ev.altKey) {
            const anchorRight = r.origX + r.origW;
            let best = SNAP_TOL + 1;
            for (const tx of r.snapTargetsX) {
              const diff = Math.abs(tx - nx);
              if (diff < best && anchorRight - tx >= 16) {
                best = diff;
                nx = tx;
                nw = anchorRight - tx;
                guideX = tx;
              }
            }
          }
        }
        if (r.dir.includes('s')) {
          nh = Math.max(12, r.origH + dy);
          if (!ev.altKey) {
            const bottom = ny + nh;
            let best = SNAP_TOL + 1;
            for (const ty of r.snapTargetsY) {
              const diff = Math.abs(ty - bottom);
              if (diff < best && ty - ny >= 12) {
                best = diff;
                nh = ty - ny;
                guideY = ty;
              }
            }
          }
        }
        if (r.dir.includes('n')) {
          const clampedDy = Math.min(dy, r.origH - 12);
          ny = r.origY + clampedDy;
          nh = r.origH - clampedDy;
          if (!ev.altKey) {
            const anchorBottom = r.origY + r.origH;
            let best = SNAP_TOL + 1;
            for (const ty of r.snapTargetsY) {
              const diff = Math.abs(ty - ny);
              if (diff < best && anchorBottom - ty >= 12) {
                best = diff;
                ny = ty;
                nh = anchorBottom - ty;
                guideY = ty;
              }
            }
          }
        }

        // Aspect ratio lock on corner handles (default ON for images; Shift toggles)
        const isCorner = r.dir.length === 2;
        const lockAspect = isCorner && (r.elType === 'image' ? !ev.shiftKey : ev.shiftKey);
        if (lockAspect && r.origH > 0) {
          const ratio = r.origW / r.origH;
          if (Math.abs(dx) >= Math.abs(dy)) {
            const targetH = Math.max(12, nw / ratio);
            if (r.dir.includes('n')) ny = r.origY + r.origH - targetH;
            nh = targetH;
          } else {
            const targetW = Math.max(16, nh * ratio);
            if (r.dir.includes('w')) nx = r.origX + r.origW - targetW;
            nw = targetW;
          }
        }

        r.lastRect = {
          x: Math.round(nx * 10) / 10,
          y: Math.round(ny * 10) / 10,
          w: Math.round(nw * 10) / 10,
          h: Math.round(nh * 10) / 10,
        };
        r.guideX = guideX;
        r.guideY = guideY;

        if (r.rafId === null) {
          r.rafId = requestAnimationFrame(() => {
            const cur = resizeRef.current;
            if (!cur) return;
            cur.rafId = null;
            setResizePreview({ elId: cur.elId, ...cur.lastRect });
            setSnapGuides((prev) =>
              prev.x === cur.guideX && prev.y === cur.guideY ? prev : { x: cur.guideX, y: cur.guideY },
            );
            setLiveHud({
              x: (cur.lastRect.x + cur.lastRect.w / 2) * cur.scale,
              y: Math.max(8, cur.lastRect.y * cur.scale - 28),
              text: `${Math.round(cur.lastRect.w)} × ${Math.round(cur.lastRect.h)}`,
            });
          });
        }
      };

      const finish = (commit: boolean) => {
        const r = resizeRef.current;
        resizeRef.current = null;
        activeResizeCleanupRef.current = null;
        if (r?.rafId !== null && r?.rafId !== undefined) cancelAnimationFrame(r.rafId);
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        window.removeEventListener('pointercancel', onCancel);
        setResizePreview(null);
        setSnapGuides({});
        setLiveHud(null);
        if (
          commit &&
          r &&
          (r.lastRect.x !== r.origX ||
            r.lastRect.y !== r.origY ||
            r.lastRect.w !== r.origW ||
            r.lastRect.h !== r.origH)
        ) {
          model.updateElement(r.slideId, r.elId, r.lastRect);
        }
      };

      const onUp = () => finish(true);
      const onCancel = () => finish(false);
      activeResizeCleanupRef.current = () => finish(false);

      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      window.addEventListener('pointercancel', onCancel);
    },
    [canEdit, activeSlide, stageScale, slideW, slideH, model],
  );

  // Top rotation lollipop handle (15° snap on Shift, RAF-throttled)
  const handleRotatePointerDown = useCallback(
    (e: React.PointerEvent, el: SlideElementData) => {
      if (!canEdit || !activeSlide || !stageCardRef.current) return;
      e.preventDefault();
      e.stopPropagation();
      activeRotateCleanupRef.current?.();

      const rect = stageCardRef.current.getBoundingClientRect();
      const cx = rect.left + (el.x + el.w / 2) * stageScale;
      const cy = rect.top + (el.y + el.h / 2) * stageScale;
      const origRot = el.rotation ?? 0;

      rotateRef.current = {
        slideId: activeSlide.id,
        elId: el.id,
        cx,
        cy,
        origRot,
        lastRot: origRot,
        hudX: (el.x + el.w / 2) * stageScale,
        hudY: Math.max(8, el.y * stageScale - 36),
        rafId: null,
      };

      const onMove = (ev: PointerEvent) => {
        const r = rotateRef.current;
        if (!r) return;
        let deg = (Math.atan2(ev.clientY - r.cy, ev.clientX - r.cx) * 180) / Math.PI + 90;
        deg = ((deg % 360) + 360) % 360;
        if (ev.shiftKey) {
          deg = Math.round(deg / 15) * 15;
          if (deg === 360) deg = 0;
        } else {
          deg = Math.round(deg);
          if (deg === 360) deg = 0;
        }
        r.lastRot = deg;
        if (r.rafId === null) {
          r.rafId = requestAnimationFrame(() => {
            const cur = rotateRef.current;
            if (!cur) return;
            cur.rafId = null;
            setRotatePreview({ elId: cur.elId, rotation: cur.lastRot });
            setLiveHud({ x: cur.hudX, y: cur.hudY, text: `${cur.lastRot}°` });
          });
        }
      };

      const finish = (commit: boolean) => {
        const r = rotateRef.current;
        rotateRef.current = null;
        activeRotateCleanupRef.current = null;
        if (r?.rafId !== null && r?.rafId !== undefined) cancelAnimationFrame(r.rafId);
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        window.removeEventListener('pointercancel', onCancel);
        setRotatePreview(null);
        setLiveHud(null);
        if (commit && r && r.lastRot !== r.origRot) {
          model.updateElement(r.slideId, r.elId, {
            rotation: r.lastRot === 0 ? undefined : r.lastRot,
          });
        }
      };

      const onUp = () => finish(true);
      const onCancel = () => finish(false);
      activeRotateCleanupRef.current = () => finish(false);

      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      window.addEventListener('pointercancel', onCancel);
    },
    [canEdit, activeSlide, stageScale, model],
  );

  // Marquee multi-select on empty canvas drag
  const handleStageCardPointerDown = useCallback(
    (e: React.PointerEvent<HTMLDivElement>) => {
      if (!canEdit || presenting || !activeSlide || e.button !== 0) return;
      const target = e.target as HTMLElement;
      if (target.closest('.slide-el-node') || target.closest('.slide-rich-minibar')) return;
      const card = stageCardRef.current;
      if (!card) return;
      activeMarqueeCleanupRef.current?.();
      const rect = card.getBoundingClientRect();
      const startX = (e.clientX - rect.left) / stageScale;
      const startY = (e.clientY - rect.top) / stageScale;
      let moved = false;
      let latestBox = { x: startX, y: startY, w: 0, h: 0 };

      const onMove = (ev: PointerEvent) => {
        const curX = Math.max(0, Math.min(slideW, (ev.clientX - rect.left) / stageScale));
        const curY = Math.max(0, Math.min(slideH, (ev.clientY - rect.top) / stageScale));
        const x = Math.min(startX, curX);
        const y = Math.min(startY, curY);
        const w = Math.abs(curX - startX);
        const h = Math.abs(curY - startY);
        if (!moved && (w > 4 || h > 4)) moved = true;
        if (moved) {
          latestBox = { x, y, w, h };
          setMarqueeBox(latestBox);
        }
      };

      const cleanupMarquee = () => {
        activeMarqueeCleanupRef.current = null;
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        window.removeEventListener('pointercancel', onCancel);
        setMarqueeBox(null);
      };

      const onUp = () => {
        cleanupMarquee();
        if (moved) {
          suppressStageClickRef.current = true;
          window.setTimeout(() => {
            suppressStageClickRef.current = false;
          }, 0);
          const hits = activeSlide.elements
            .filter((el) => {
              if (el.fromMaster) return false;
              return (
                el.x < latestBox.x + latestBox.w &&
                el.x + el.w > latestBox.x &&
                el.y < latestBox.y + latestBox.h &&
                el.y + el.h > latestBox.y
              );
            })
            .map((el) => el.id);
          setSelectedElIds(new Set(hits));
          setEditingElId(null);
        }
      };

      const onCancel = () => {
        cleanupMarquee();
      };

      activeMarqueeCleanupRef.current = cleanupMarquee;
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      window.addEventListener('pointercancel', onCancel);
    },
    [canEdit, presenting, activeSlide, stageScale, slideW, slideH],
  );

  // Text / RichText / Speaker Notes debounced commits
  const handleTextChange = useCallback(
    (slideId: string, el: SlideElementData, val: string) => {
      const draftKey = `${slideId}:${el.id}`;
      setTextDrafts((prev) => ({ ...prev, [draftKey]: val }));

      const prevEntry = textFlushTimersRef.current.get(draftKey);
      if (prevEntry) clearTimeout(prevEntry.timer);

      const commit = () => {
        const firstPara = el.paragraphs?.[0];
        const firstRun = firstPara?.runs?.[0];
        const lines = val.split('\n');
        const preservedParagraphs =
          el.paragraphs && el.paragraphs.length > 0
            ? lines.map((line, idx) => {
                const tplPara = el.paragraphs?.[idx] ?? firstPara;
                const tplRun = tplPara?.runs?.[0] ?? firstRun;
                return {
                  ...(tplPara ?? {}),
                  runs: [{ ...(tplRun ?? {}), text: line }],
                };
              })
            : undefined;
        model.updateElement(slideId, el.id, {
          content: val,
          paragraphs: preservedParagraphs,
          ...(firstRun?.fontSize && !el.fontSize ? { fontSize: firstRun.fontSize } : {}),
          ...(firstRun?.fontFamily && !el.fontFamily ? { fontFamily: firstRun.fontFamily } : {}),
          ...(firstRun?.color && !el.textColor ? { textColor: firstRun.color } : {}),
          ...(firstRun?.bold !== undefined && el.bold === undefined ? { bold: firstRun.bold } : {}),
          ...(firstPara?.align && !el.align ? { align: firstPara.align } : {}),
        });
        if (el.type === 'title') {
          model.updateSlide(slideId, {
            title: lines[0].slice(0, 30) || '未命名页',
          });
        }
        setTextDrafts((prev) => {
          if (!(draftKey in prev)) return prev;
          const copy = { ...prev };
          delete copy[draftKey];
          return copy;
        });
      };

      const timer = setTimeout(() => {
        textFlushTimersRef.current.delete(draftKey);
        commit();
      }, 45);
      textFlushTimersRef.current.set(draftKey, { timer, commit });
    },
    [model],
  );

  const handleRichTextChange = useCallback(
    (slideId: string, el: SlideElementData, content: string, paragraphs: SlideParagraph[]) => {
      const draftKey = `${slideId}:${el.id}`;
      setRichDrafts((prev) => ({ ...prev, [draftKey]: { content, paragraphs } }));

      const prevEntry = textFlushTimersRef.current.get(draftKey);
      if (prevEntry) clearTimeout(prevEntry.timer);

      const commit = () => {
        const firstPara = paragraphs[0];
        const firstRun = firstPara?.runs?.[0];
        model.updateElement(slideId, el.id, {
          content,
          paragraphs,
          ...(firstRun?.fontSize !== undefined ? { fontSize: firstRun.fontSize } : {}),
          ...(firstRun?.fontFamily ? { fontFamily: firstRun.fontFamily } : {}),
          ...(firstRun?.color ? { textColor: firstRun.color } : {}),
          ...(firstRun?.bold !== undefined ? { bold: firstRun.bold } : {}),
          ...(firstRun?.italic !== undefined ? { italic: firstRun.italic } : {}),
          ...(firstPara?.align ? { align: firstPara.align } : {}),
        });
        if (el.type === 'title') {
          const firstLine = content.split('\n')[0] ?? '';
          model.updateSlide(slideId, {
            title: firstLine.slice(0, 30) || '未命名页',
          });
        }
        setRichDrafts((prev) => {
          if (!(draftKey in prev)) return prev;
          const copy = { ...prev };
          delete copy[draftKey];
          return copy;
        });
      };

      const timer = setTimeout(() => {
        textFlushTimersRef.current.delete(draftKey);
        commit();
      }, 45);
      textFlushTimersRef.current.set(draftKey, { timer, commit });
    },
    [model],
  );

  const handleNotesChange = useCallback(
    (slideId: string, value: string) => {
      setNotesDraft({ slideId, value });
      const key = `notes:${slideId}`;
      const prevEntry = textFlushTimersRef.current.get(key);
      if (prevEntry) clearTimeout(prevEntry.timer);

      const commit = () => {
        model.updateSlide(slideId, { notes: value });
        setNotesDraft((cur) => (cur?.slideId === slideId && cur.value === value ? null : cur));
      };
      const timer = setTimeout(() => {
        textFlushTimersRef.current.delete(key);
        commit();
      }, 150);
      textFlushTimersRef.current.set(key, { timer, commit });
    },
    [model],
  );

  // Inline table cell edit & row/col/header mutations
  const handleTableCellChange = useCallback(
    (slideId: string, el: SlideElementData, rowIdx: number, colIdx: number, value: string) => {
      if (!el.table) return;
      const nextRows = el.table.rows.map((row, r) =>
        r !== rowIdx
          ? row
          : row.map((cell, c) => {
              if (c !== colIdx) return cell;
              const tplPara = cell.paragraphs?.[0];
              const tplRun = tplPara?.runs?.[0];
              const nextParagraphs: SlideParagraph[] | undefined = cell.paragraphs
                ? [
                    {
                      ...(tplPara ?? {}),
                      runs: [{ ...(tplRun ?? {}), text: value }],
                    },
                  ]
                : undefined;
              return { ...cell, text: value, paragraphs: nextParagraphs };
            }),
      );
      model.updateElement(slideId, el.id, {
        content: nextRows.map((r) => r.filter((c) => !c.hidden).map((c) => c.text).join(' | ')).join('\n'),
        table: { ...el.table, rows: nextRows },
      });
    },
    [model],
  );

  const handleTableMutate = useCallback(
    (
      slideId: string,
      el: SlideElementData,
      action: TableMutateAction,
      rowIdx?: number,
      colIdx?: number,
    ) => {
      if (!el.table) return;
      const tbl = el.table;
      let nextRows = tbl.rows.map((r) => r.map((c) => ({ ...c })));
      let nextColWidths = [...tbl.colWidths];
      let nextRowHeights = [...tbl.rowHeights];
      let nextH = el.h;

      if (action === 'addRow') {
        const colCount = nextRows[0]?.length ?? Math.max(1, nextColWidths.length);
        const tplRow = nextRows[nextRows.length - 1];
        const newRow: SlideTableCell[] = Array.from({ length: colCount }, (_, c) => ({
          text: '',
          bgColor: nextRows.length % 2 === 0 ? '#F8FAFC' : '#FFFFFF',
          borderColor: tplRow?.[c]?.borderColor ?? '#CBD5E1',
          padding: tplRow?.[c]?.padding ?? [6, 10, 6, 10],
          valign: 'middle',
        }));
        const insertAt = rowIdx !== undefined ? rowIdx + 1 : nextRows.length;
        nextRows.splice(insertAt, 0, newRow);
        const rh = nextRowHeights[nextRowHeights.length - 1] ?? 36;
        nextRowHeights.splice(insertAt, 0, rh);
        nextH = Math.round(el.h + rh);
      } else if (action === 'delRow' && nextRows.length > 1) {
        const delAt = rowIdx !== undefined && rowIdx < nextRows.length ? rowIdx : nextRows.length - 1;
        // Guard & repair vertical rowSpans crossing the deleted row so the HTML table grid never corrupts
        for (let r = 0; r < nextRows.length; r++) {
          for (let c = 0; c < nextRows[r].length; c++) {
            const cell = nextRows[r][c];
            if (cell.rowSpan && cell.rowSpan > 1) {
              if (r < delAt && r + cell.rowSpan > delAt) {
                cell.rowSpan = cell.rowSpan - 1 > 1 ? cell.rowSpan - 1 : undefined;
              } else if (r === delAt && delAt + 1 < nextRows.length) {
                const below = nextRows[delAt + 1][c];
                if (below) {
                  below.hidden = undefined;
                  below.text = cell.text;
                  below.paragraphs = cell.paragraphs;
                  below.bgColor = cell.bgColor ?? below.bgColor;
                  below.colSpan = cell.colSpan;
                  below.rowSpan = cell.rowSpan - 1 > 1 ? cell.rowSpan - 1 : undefined;
                }
              }
            }
          }
        }
        const removedH = nextRowHeights[delAt] ?? 36;
        nextRows.splice(delAt, 1);
        nextRowHeights.splice(delAt, 1);
        nextH = Math.max(40, Math.round(el.h - removedH));
      } else if (action === 'addCol') {
        const insertAt = colIdx !== undefined ? colIdx + 1 : (nextRows[0]?.length ?? 1);
        nextRows = nextRows.map((row, r) => {
          const tpl = row[Math.max(0, insertAt - 1)] ?? row[0];
          const next = [...row];
          next.splice(insertAt, 0, {
            text: r === 0 ? `列 ${insertAt + 1}` : '',
            bgColor: tpl?.bgColor,
            borderColor: tpl?.borderColor ?? '#CBD5E1',
            padding: tpl?.padding ?? [6, 10, 6, 10],
            valign: 'middle',
            paragraphs: tpl?.paragraphs
              ? [{ ...(tpl.paragraphs[0] ?? {}), runs: [{ ...(tpl.paragraphs[0]?.runs?.[0] ?? {}), text: r === 0 ? `列 ${insertAt + 1}` : '' }] }]
              : undefined,
          });
          return next;
        });
        const newColW = Math.round((el.w / Math.max(1, nextRows[0].length)) * 10) / 10;
        nextColWidths = Array.from({ length: nextRows[0].length }, () => newColW);
      } else if (action === 'delCol' && (nextRows[0]?.length ?? 0) > 1) {
        const delAt = colIdx !== undefined && colIdx < nextRows[0].length ? colIdx : nextRows[0].length - 1;
        // Guard & repair horizontal colSpans crossing the deleted column
        for (let r = 0; r < nextRows.length; r++) {
          for (let c = 0; c < nextRows[r].length; c++) {
            const cell = nextRows[r][c];
            if (cell.colSpan && cell.colSpan > 1) {
              if (c < delAt && c + cell.colSpan > delAt) {
                cell.colSpan = cell.colSpan - 1 > 1 ? cell.colSpan - 1 : undefined;
              } else if (c === delAt && delAt + 1 < nextRows[r].length) {
                const right = nextRows[r][delAt + 1];
                if (right) {
                  right.hidden = undefined;
                  right.text = cell.text;
                  right.paragraphs = cell.paragraphs;
                  right.bgColor = cell.bgColor ?? right.bgColor;
                  right.rowSpan = cell.rowSpan;
                  right.colSpan = cell.colSpan - 1 > 1 ? cell.colSpan - 1 : undefined;
                }
              }
            }
          }
        }
        nextRows = nextRows.map((row) => row.filter((_, c) => c !== delAt));
        nextColWidths = nextColWidths.filter((_, c) => c !== delAt);
      } else if (action === 'toggleHeader' && nextRows.length > 0) {
        const currentlyDark = isHexDark(nextRows[0][0]?.bgColor);
        nextRows[0] = nextRows[0].map((cell) => {
          const bgColor = currentlyDark ? '#F8FAFC' : '#1D4ED8';
          const textColor = currentlyDark ? '#0F172A' : '#FFFFFF';
          return {
            ...cell,
            bgColor,
            paragraphs: [
              {
                ...(cell.paragraphs?.[0] ?? {}),
                align: cell.paragraphs?.[0]?.align ?? 'center',
                runs: [
                  {
                    ...(cell.paragraphs?.[0]?.runs?.[0] ?? {}),
                    text: cell.text,
                    bold: !currentlyDark,
                    color: textColor,
                    fontSize: cell.paragraphs?.[0]?.runs?.[0]?.fontSize ?? 13,
                  },
                ],
              },
            ],
          };
        });
      }

      model.updateElement(slideId, el.id, {
        h: nextH,
        content: nextRows.map((r) => r.filter((c) => !c.hidden).map((c) => c.text).join(' | ')).join('\n'),
        table: { colWidths: nextColWidths, rowHeights: nextRowHeights, rows: nextRows },
      });
    },
    [model],
  );

  // Align & Distribute multi-selected elements
  const alignSelectedElements = useCallback(
    (mode: 'left' | 'centerH' | 'right' | 'top' | 'centerV' | 'bottom' | 'distH' | 'distV') => {
      if (!activeSlide || !canEdit || selectedElements.length < 2) return;
      const minX = Math.min(...selectedElements.map((e) => e.x));
      const maxX = Math.max(...selectedElements.map((e) => e.x + e.w));
      const minY = Math.min(...selectedElements.map((e) => e.y));
      const maxY = Math.max(...selectedElements.map((e) => e.y + e.h));
      const midX = (minX + maxX) / 2;
      const midY = (minY + maxY) / 2;

      ydoc.transact(() => {
        if (mode === 'distH' && selectedElements.length >= 3) {
          const sorted = [...selectedElements].sort((a, b) => a.x - b.x);
          const totalW = sorted.reduce((acc, el) => acc + el.w, 0);
          const span = sorted[sorted.length - 1].x + sorted[sorted.length - 1].w - sorted[0].x;
          const gap = (span - totalW) / (sorted.length - 1);
          let cursor = sorted[0].x;
          for (const el of sorted) {
            model.updateElement(activeSlide.id, el.id, { x: Math.round(cursor * 10) / 10 });
            cursor += el.w + gap;
          }
          return;
        }
        if (mode === 'distV' && selectedElements.length >= 3) {
          const sorted = [...selectedElements].sort((a, b) => a.y - b.y);
          const totalH = sorted.reduce((acc, el) => acc + el.h, 0);
          const span = sorted[sorted.length - 1].y + sorted[sorted.length - 1].h - sorted[0].y;
          const gap = (span - totalH) / (sorted.length - 1);
          let cursor = sorted[0].y;
          for (const el of sorted) {
            model.updateElement(activeSlide.id, el.id, { y: Math.round(cursor * 10) / 10 });
            cursor += el.h + gap;
          }
          return;
        }
        for (const el of selectedElements) {
          if (mode === 'left') model.updateElement(activeSlide.id, el.id, { x: minX });
          else if (mode === 'centerH') model.updateElement(activeSlide.id, el.id, { x: Math.round((midX - el.w / 2) * 10) / 10 });
          else if (mode === 'right') model.updateElement(activeSlide.id, el.id, { x: Math.round((maxX - el.w) * 10) / 10 });
          else if (mode === 'top') model.updateElement(activeSlide.id, el.id, { y: minY });
          else if (mode === 'centerV') model.updateElement(activeSlide.id, el.id, { y: Math.round((midY - el.h / 2) * 10) / 10 });
          else if (mode === 'bottom') model.updateElement(activeSlide.id, el.id, { y: Math.round((maxY - el.h) * 10) / 10 });
        }
      }, 'local-slide');
    },
    [activeSlide, canEdit, selectedElements, model, ydoc],
  );

  // Apply Curated Deck Theme to current slide or entire deck
  const applyDeckTheme = useCallback(
    (theme: DeckTheme, scope: 'current' | 'all') => {
      if (!canEdit) return;
      const targets = scope === 'all' ? slides : activeSlide ? [activeSlide] : [];
      if (targets.length === 0) return;
      ydoc.transact(() => {
        for (const page of targets) {
          model.updateSlide(page.id, {
            background: theme.bg,
            backgroundGradient: theme.gradient,
            backgroundImageUrl: undefined,
          });
          for (const el of page.elements) {
            if (el.fromMaster) continue;
            if (el.type === 'title') {
              model.updateElement(page.id, el.id, {
                textColor: theme.titleColor,
                paragraphs: el.paragraphs?.map((p) => ({
                  ...p,
                  runs: p.runs.map((r) => ({ ...r, color: theme.titleColor })),
                })),
              });
            } else if (el.type === 'text') {
              model.updateElement(page.id, el.id, {
                textColor: theme.bodyColor,
                paragraphs: el.paragraphs?.map((p) => ({
                  ...p,
                  runs: p.runs.map((r) => ({ ...r, color: theme.bodyColor })),
                })),
              });
            } else if (el.type === 'card') {
              model.updateElement(page.id, el.id, {
                bgColor: theme.cardBg,
                borderColor: theme.cardBorder,
                textColor: theme.titleColor,
                paragraphs: el.paragraphs?.map((p) => ({
                  ...p,
                  runs: p.runs.map((r) => ({ ...r, color: theme.titleColor })),
                })),
              });
            }
          }
        }
      }, 'local-slide');
      onNotify?.(`已应用「${theme.name}」主题（${scope === 'all' ? '全部页面' : '当前页'}）`, 'success');
      setOpenMenu(null);
    },
    [canEdit, slides, activeSlide, model, ydoc, onNotify],
  );

  const handleAddSlideWithLayout = (layout: SlideLayoutKind) => {
    if (!canEdit) return;
    flushAllPendingText();
    const dark = isHexDark(activeSlide?.background);
    const elements = buildLayoutElements(layout, slideW, slideH, dark);
    const s = model.addSlide(
      {
        title: `第 ${slides.length + 1} 页`,
        background: activeSlide?.background ?? '#FFFFFF',
        backgroundGradient: activeSlide?.backgroundGradient,
        slideWidth: slideW,
        slideHeight: slideH,
        elements: elements.map((el, i) => ({ ...el, id: `el_tpl_${Date.now().toString(36)}_${i}` })),
      },
      activeIndex >= 0 ? activeIndex + 1 : undefined,
    );
    setActiveSlideId(s.id);
    setSelectedElIds(new Set());
    setEditingElId(null);
    setOpenMenu(null);
  };

  const handleAddElement = (type: 'title' | 'text' | 'card') => {
    if (!activeSlide || !canEdit) return;
    const isDark = isHexDark(activeSlide.background);
    const created = model.addElement(activeSlide.id, {
      type,
      x: 100 + (activeSlide.elements.length % 4) * 28,
      y: 100 + (activeSlide.elements.length % 4) * 24,
      w: type === 'title' ? 720 : type === 'card' ? 280 : 380,
      h: type === 'title' ? 62 : type === 'card' ? 190 : 100,
      content:
        type === 'title'
          ? '双击编辑新标题文本'
          : type === 'card'
            ? '要点卡片标题\n\n双击此处编辑详细内容...'
            : '双击编辑正文内容',
      bgColor: type === 'card' ? (isDark ? '#1E293B' : '#EFF6FF') : undefined,
      borderColor: type === 'card' ? (isDark ? '#334155' : '#BFDBFE') : undefined,
      borderWidth: type === 'card' ? 1 : undefined,
      borderRadius: type === 'card' ? 10 : undefined,
      textColor: type === 'card' ? (isDark ? '#F8FAFC' : '#1E3A8A') : isDark ? '#F8FAFC' : '#0F172A',
      fontSize: type === 'title' ? 30 : 16,
      bold: type === 'title',
      align: 'left',
      valign: 'top',
    });
    if (created) {
      setSelectedElIds(new Set([created.id]));
      setEditingElId(created.id);
    }
  };

  const handleInsertShape = (preset: string, kind: SlideShapeKind) => {
    if (!activeSlide || !canEdit) return;
    const isDark = isHexDark(activeSlide.background);
    const offset = (activeSlide.elements.length % 5) * 20;
    const created = model.addElement(activeSlide.id, {
      type: 'shape',
      shapeKind: kind,
      presetGeom: preset,
      x: 240 + offset,
      y: 150 + offset,
      w: 180,
      h: preset.includes('Arrow') || preset === 'chevron' ? 96 : 130,
      content: '',
      bgColor: isDark ? '#38BDF8' : '#2563EB',
      borderColor: isDark ? '#7DD3FC' : '#1D4ED8',
      borderWidth: 1.5,
      borderRadius: preset === 'roundRect' ? 14 : undefined,
      textColor: '#FFFFFF',
      fontSize: 15,
      align: 'center',
      valign: 'middle',
    });
    if (created) {
      setSelectedElIds(new Set([created.id]));
      setInspectorOpen(true);
    }
    setOpenMenu(null);
  };

  const handleInsertLine = (variant: 'straight' | 'arrow' | 'double' | 'elbow' | 'curved') => {
    if (!activeSlide || !canEdit) return;
    const isDark = isHexDark(activeSlide.background);
    const created = model.addElement(activeSlide.id, {
      type: 'line',
      shapeKind: 'line',
      presetGeom:
        variant === 'elbow' ? 'bentConnector3' : variant === 'curved' ? 'curvedConnector3' : 'line',
      x: 220,
      y: 220,
      w: 240,
      h: variant === 'elbow' || variant === 'curved' ? 90 : 2,
      content: '',
      borderColor: isDark ? '#38BDF8' : '#2563EB',
      borderWidth: 2.5,
      borderDash: 'solid',
      lineStartArrow: variant === 'double' || undefined,
      lineEndArrow: variant !== 'straight' || undefined,
    });
    if (created) setSelectedElIds(new Set([created.id]));
    setOpenMenu(null);
  };

  const handleInsertTable = (rows: number, cols: number) => {
    if (!activeSlide || !canEdit) return;
    const created = model.addElement(
      activeSlide.id,
      buildStarterTable(rows, cols, isHexDark(activeSlide.background)),
    );
    if (created) setSelectedElIds(new Set([created.id]));
    setOpenMenu(null);
  };

  const handleInsertChart = (
    chartType: SlideChartData['chartType'],
    grouping?: SlideChartData['grouping'],
  ) => {
    if (!activeSlide || !canEdit) return;
    const dark = isHexDark(activeSlide.background);
    const chart = buildStarterChart(chartType, grouping, dark);
    const created = model.addElement(activeSlide.id, {
      type: 'chart',
      x: 160,
      y: 120,
      w: 560,
      h: 320,
      content: chart.title ?? '数据图表',
      chart,
      bgColor: dark ? 'rgba(15, 23, 42, 0.5)' : '#FFFFFF',
      borderColor: dark ? '#334155' : '#E2E8F0',
    });
    if (created) {
      setSelectedElIds(new Set([created.id]));
      setInspectorOpen(true);
    }
    setOpenMenu(null);
  };

  const handleReplacePptFile = async (file: File) => {
    if (!canEdit) return;
    const check = validateUploadFile(file, 'slide');
    if (!check.ok) {
      onNotify?.(check.error || '文件校验未通过', 'warning');
      return;
    }
    setImportingPpt(true);
    try {
      const base64 = await fileToBase64(file);
      const res = await api.replacePptAsset(
        userId,
        docId,
        file.name,
        base64,
        stripExtension(file.name),
      );
      const warnSuffix =
        res.importWarnings && res.importWarnings.length > 0
          ? `（含 ${res.importWarnings.length} 项格式兼容提示）`
          : '';
      onPptReplaced?.(`已高保真重新导入「${file.name}」（${res.importSummary}）${warnSuffix}`);
    } catch (err) {
      onNotify?.(`导入 PPT 失败：${(err as Error).message}`, 'error');
    } finally {
      setImportingPpt(false);
    }
  };

  const collectSlidePrintSource = useCallback((): PrintDocumentSource | null => {
    flushAllPendingText();
    const list = model.listSlides();
    if (list.length === 0) return null;
    return {
      docType: 'slide',
      docTitle: docTitleRef.current,
      slides: list,
    };
  }, [flushAllPendingText, model]);

  useEffect(() => {
    if (!onRegisterPrintProvider) return;
    onRegisterPrintProvider(collectSlidePrintSource);
    return () => onRegisterPrintProvider(null);
  }, [onRegisterPrintProvider, collectSlidePrintSource]);

  const handlePrintSlides = useCallback(() => {
    const src = collectSlidePrintSource();
    if (src && onOpenPrintPreview) {
      onOpenPrintPreview(src);
    }
  }, [collectSlidePrintSource, onOpenPrintPreview]);

  const handleExportPptx = async () => {
    setExporting(true);
    try {
      flushAllPendingText();
      const latestSlides = model.listSlides();
      if (!sourcePptxRef.current) {
        try {
          sourcePptxRef.current = await api.fetchSourceFileBytes(userId, docId);
        } catch {
          // New decks may not have an imported source
        }
      }
      const blob = await exportSlidesToPptxBlob(latestSlides, docTitleRef.current, {
        sourcePptx: sourcePptxRef.current ?? undefined,
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}.pptx`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.(`已导出高保真 PowerPoint 文件「${docTitleRef.current}.pptx」`, 'success');
    } catch (err) {
      onNotify?.(`导出 PPT 失败：${(err as Error).message}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  // Stabilized thumbnail callbacks so memo(SlideThumbItem) hits cache cleanly
  const handleSelectThumb = useCallback(
    (sid: string) => {
      flushAllPendingText();
      setActiveSlideId(sid);
      setSelectedElIds(new Set());
      setEditingElId(null);
    },
    [flushAllPendingText],
  );

  const handleDuplicateThumb = useCallback(
    (sid: string) => {
      const copy = model.duplicateSlide(sid);
      if (copy) setActiveSlideId(copy.id);
    },
    [model],
  );

  const handleDeleteThumb = useCallback(
    (sid: string) => {
      model.deleteSlide(sid);
    },
    [model],
  );

  const handleDragStartThumb = useCallback((idx: number) => {
    dragThumbIdxRef.current = idx;
    setDragThumbIdx(idx);
  }, []);

  const handleDragOverThumb = useCallback((idx: number) => {
    setOverThumbIdx((prev) => (prev === idx ? prev : idx));
  }, []);

  const handleDropThumb = useCallback(
    (targetIdx: number) => {
      const from = dragThumbIdxRef.current;
      if (from !== null && from !== targetIdx) {
        model.moveSlide(from, targetIdx);
      }
      dragThumbIdxRef.current = null;
      setDragThumbIdx(null);
      setOverThumbIdx(null);
    },
    [model],
  );

  const handleDragEndThumb = useCallback(() => {
    dragThumbIdxRef.current = null;
    setDragThumbIdx(null);
    setOverThumbIdx(null);
  }, []);

  // Stabilized stage callbacks for SlideSurface
  const handleSelectElement = useCallback(
    (id: string | null, opts?: { shiftKey?: boolean }) => {
      if (id === null) {
        if (suppressStageClickRef.current) {
          suppressStageClickRef.current = false;
          return;
        }
        setSelectedElIds(new Set());
        flushAllPendingText();
        setEditingElId(null);
        return;
      }
      if (opts?.shiftKey) {
        setSelectedElIds((prev) => {
          const next = new Set(prev);
          if (next.has(id)) next.delete(id);
          else next.add(id);
          return next;
        });
      } else {
        if (suppressElClickRef.current) {
          suppressElClickRef.current = false;
          return;
        }
        setSelectedElIds((prev) => (prev.size === 1 && prev.has(id) ? prev : new Set([id])));
      }
      setEditingElId((prev) => {
        if (prev && prev !== id) {
          flushAllPendingText();
          return null;
        }
        return prev;
      });
    },
    [flushAllPendingText],
  );

  const handleStartEdit = useCallback((id: string) => {
    setEditingElId(id);
  }, []);

  const handleEndEdit = useCallback(() => {
    flushAllPendingText();
    setEditingElId(null);
  }, [flushAllPendingText]);

  const handleJumpToSlide = useCallback((targetIdx: number) => {
    const target = slidesRef.current[targetIdx];
    if (target) {
      setActiveSlideId(target.id);
      setSelectedElIds(new Set());
      setEditingElId(null);
    }
  }, []);

  const handleInsertImageFile = async (file: File) => {
    if (!activeSlide || !canEdit) return;
    setUploadingImage(true);
    try {
      const dataBase64 = await fileToBase64(file);
      const uploaded = await api.uploadImageAsset(userId, {
        fileName: file.name,
        mimeType: file.type || 'image/png',
        dataBase64,
      });
      const added = model.addElement(activeSlide.id, {
        type: 'image',
        x: Math.round(slideW * 0.25),
        y: Math.round(slideH * 0.2),
        w: Math.round(slideW * 0.45),
        h: Math.round(slideH * 0.45),
        content: file.name,
        imageUrl: uploaded.url,
        borderRadius: 6,
      });
      if (added) setSelectedElIds(new Set([added.id]));
    } catch (err) {
      onNotify?.(`插入图片失败：${(err as Error).message}`, 'error');
    } finally {
      setUploadingImage(false);
    }
  };

  const applyElementAlign = (align: 'left' | 'center' | 'right') => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    model.updateElement(activeSlide.id, selectedEl.id, {
      align,
      paragraphs: selectedEl.paragraphs?.map((p) => ({ ...p, align })),
    });
  };

  const applyElementBold = () => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    const next = !selectedEl.bold;
    model.updateElement(activeSlide.id, selectedEl.id, {
      bold: next,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({ ...r, bold: next })),
      })),
    });
  };

  const applyElementItalic = () => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    const next = !selectedEl.italic;
    model.updateElement(activeSlide.id, selectedEl.id, {
      italic: next,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({ ...r, italic: next })),
      })),
    });
  };

  const applyElementFontDelta = (delta: number) => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    const nextSz = Math.max(8, Math.min(96, Math.round((selectedEl.fontSize ?? 16) + delta)));
    model.updateElement(activeSlide.id, selectedEl.id, {
      fontSize: nextSz,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({
          ...r,
          fontSize: Math.max(8, Math.min(96, Math.round((r.fontSize ?? selectedEl.fontSize ?? 16) + delta))),
        })),
      })),
    });
  };

  const applyElementTextColor = (color: string) => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    model.updateElement(activeSlide.id, selectedEl.id, {
      textColor: color,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({ ...r, color })),
      })),
    });
  };

  const applyElementFontFamily = (fontFamily: string) => {
    if (!activeSlide || !selectedEl || !canEdit) return;
    model.updateElement(activeSlide.id, selectedEl.id, {
      fontFamily,
      paragraphs: selectedEl.paragraphs?.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({ ...r, fontFamily })),
      })),
    });
  };

  // Compose live stage page with resize/rotate previews without recreating untouched sibling elements
  const stagePage = useMemo(() => {
    if (!activeSlide) return null;
    if (!resizePreview && !rotatePreview) return activeSlide;
    return {
      ...activeSlide,
      elements: activeSlide.elements.map((e) => {
        if (resizePreview && e.id === resizePreview.elId) {
          return { ...e, x: resizePreview.x, y: resizePreview.y, w: resizePreview.w, h: resizePreview.h };
        }
        if (rotatePreview && e.id === rotatePreview.elId) {
          return { ...e, rotation: rotatePreview.rotation };
        }
        return e;
      }),
    };
  }, [activeSlide, resizePreview, rotatePreview]);

  const currentNotesValue =
    activeSlide && notesDraft?.slideId === activeSlide.id
      ? notesDraft.value
      : (activeSlide?.notes ?? '');

  const nextSlide = activeIndex >= 0 && activeIndex + 1 < slides.length ? slides[activeIndex + 1] : null;
  const presentProgressPct = slides.length > 0 ? ((Math.max(0, activeIndex) + 1) / slides.length) * 100 : 0;

  return (
    <div className="engine-pane">
      {/* 演示文稿专属工具栏 */}
      <div className="editor-toolbar ppt-toolbar">
        <div className="toolbar-group">
          <button
            className="tool-btn"
            disabled={!canEdit}
            onClick={() => undoManagerRef.current?.undo()}
            title="个人独立撤销（Ctrl+Z）"
          >
            <Undo2 size={16} />
          </button>
          <button
            className="tool-btn"
            disabled={!canEdit}
            onClick={() => undoManagerRef.current?.redo()}
            title="个人独立重做（Ctrl+Y）"
          >
            <Redo2 size={16} />
          </button>
        </div>

        <div className="toolbar-divider" />

        {/* 新建页 + 版式选择器 */}
        <div className="ppt-popover-anchor">
          <button
            className="btn btn-ghost btn-sm"
            disabled={!canEdit}
            title="新建一页幻灯片（Ctrl+M）"
            onClick={() => handleAddSlideWithLayout('title-body')}
          >
            <Plus size={14} /> 新建页
          </button>
          <button
            className={`tool-btn ppt-caret-btn ${openMenu === 'layout' ? 'active' : ''}`}
            disabled={!canEdit}
            title="选择版式新建页面"
            onClick={() => setOpenMenu((m) => (m === 'layout' ? null : 'layout'))}
          >
            <ChevronDown size={12} />
          </button>
          {openMenu === 'layout' && (
            <div className="ppt-popover-panel ppt-layout-popover" onClick={(e) => e.stopPropagation()}>
              <div className="ppt-popover-title">
                <LayoutTemplate size={13} /> 选择幻灯片版式
              </div>
              <div className="ppt-layout-grid">
                {SLIDE_LAYOUTS.map((lay) => (
                  <button
                    key={lay.id}
                    type="button"
                    className="ppt-layout-card"
                    onClick={() => handleAddSlideWithLayout(lay.id)}
                  >
                    <div className={`ppt-layout-wireframe wf-${lay.id}`}>
                      <span />
                      <span />
                      <span />
                    </div>
                    <strong>{lay.name}</strong>
                    <small>{lay.desc}</small>
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>

        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit || !activeSlide}
          onClick={() => handleAddElement('text')}
          title="插入文本框"
        >
          <Type size={14} /> 文本
        </button>

        {/* 全能插入弹窗（形状 / 线条箭头 / 表格网格 / 数据图表） */}
        <div className="ppt-popover-anchor">
          <button
            className={`btn btn-ghost btn-sm ${openMenu === 'insert' ? 'active' : ''}`}
            disabled={!canEdit || !activeSlide}
            onClick={() => setOpenMenu((m) => (m === 'insert' ? null : 'insert'))}
            title="插入矢量形状、箭头连线、原生表格或图表"
          >
            <Shapes size={14} /> 插入 <ChevronDown size={11} />
          </button>
          {openMenu === 'insert' && (
            <div className="ppt-popover-panel ppt-insert-popover" onClick={(e) => e.stopPropagation()}>
              <div className="ppt-popover-tabs">
                <button
                  type="button"
                  className={insertTab === 'shapes' ? 'active' : ''}
                  onClick={() => setInsertTab('shapes')}
                >
                  <Shapes size={12} /> 形状
                </button>
                <button
                  type="button"
                  className={insertTab === 'lines' ? 'active' : ''}
                  onClick={() => setInsertTab('lines')}
                >
                  <MoveHorizontal size={12} /> 线条
                </button>
                <button
                  type="button"
                  className={insertTab === 'table' ? 'active' : ''}
                  onClick={() => setInsertTab('table')}
                >
                  <Table size={12} /> 表格
                </button>
                <button
                  type="button"
                  className={insertTab === 'chart' ? 'active' : ''}
                  onClick={() => setInsertTab('chart')}
                >
                  <BarChart3 size={12} /> 图表
                </button>
              </div>

              {insertTab === 'shapes' && (
                <div className="ppt-shape-grid">
                  {CURATED_SHAPES.map((item) => {
                    const geom = evaluatePresetGeometry(item.preset, 28, 22);
                    return (
                      <button
                        key={item.preset}
                        type="button"
                        className="ppt-shape-btn"
                        title={item.label}
                        onClick={() => handleInsertShape(item.preset, item.kind)}
                      >
                        <svg width={28} height={22} viewBox="0 0 28 22">
                          {geom ? (
                            geom.paths.map((p, i) => (
                              <path
                                key={i}
                                d={p.d}
                                fill={p.fillMode === 'none' ? 'none' : 'currentColor'}
                                fillOpacity={0.18}
                                stroke="currentColor"
                                strokeWidth={1.4}
                              />
                            ))
                          ) : (
                            <rect x={2} y={2} width={24} height={18} rx={3} fill="currentColor" fillOpacity={0.18} stroke="currentColor" strokeWidth={1.4} />
                          )}
                        </svg>
                        <span>{item.label}</span>
                      </button>
                    );
                  })}
                </div>
              )}

              {insertTab === 'lines' && (
                <div className="ppt-insert-list">
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertLine('straight')}>
                    <span>—</span> 直线段
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertLine('arrow')}>
                    <span>→</span> 单向箭头
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertLine('double')}>
                    <span>↔</span> 双向箭头
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertLine('elbow')}>
                    <span>↳</span> 肘形折线连接符
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertLine('curved')}>
                    <span>∿</span> 曲线连接符
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => { handleAddElement('card'); setOpenMenu(null); }}>
                    <Square size={13} /> 要点信息卡片
                  </button>
                </div>
              )}

              {insertTab === 'table' && (
                <div className="ppt-table-picker">
                  <div className="ppt-table-picker-label">
                    插入 {tableHover.r} 行 × {tableHover.c} 列原生表格
                  </div>
                  <div className="ppt-table-picker-grid">
                    {Array.from({ length: 6 }, (_, rIdx) =>
                      Array.from({ length: 6 }, (_, cIdx) => {
                        const activeCell = rIdx < tableHover.r && cIdx < tableHover.c;
                        return (
                          <button
                            key={`${rIdx}_${cIdx}`}
                            type="button"
                            className={`ppt-table-picker-cell ${activeCell ? 'active' : ''}`}
                            onMouseEnter={() => setTableHover({ r: rIdx + 1, c: cIdx + 1 })}
                            onClick={() => handleInsertTable(rIdx + 1, cIdx + 1)}
                          />
                        );
                      }),
                    )}
                  </div>
                </div>
              )}

              {insertTab === 'chart' && (
                <div className="ppt-insert-list">
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('col', 'clustered')}>
                    <BarChart3 size={14} /> 簇状柱形图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('col', 'stacked')}>
                    <BarChart3 size={14} /> 堆叠柱形图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('col', 'percentStacked')}>
                    <BarChart3 size={14} /> 百分比堆叠柱形图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('bar', 'clustered')}>
                    <BarChart3 size={14} /> 水平条形图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('line')}>
                    <BarChart3 size={14} /> 折线趋势图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('area')}>
                    <BarChart3 size={14} /> 渐变面积图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('pie')}>
                    <BarChart3 size={14} /> 饼图
                  </button>
                  <button type="button" className="ppt-insert-row-btn" onClick={() => handleInsertChart('doughnut')}>
                    <BarChart3 size={14} /> 环形图
                  </button>
                </div>
              )}
            </div>
          )}
        </div>

        <input
          ref={slideImgInputRef}
          type="file"
          accept="image/png,image/jpeg,image/webp,image/gif,image/svg+xml"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void handleInsertImageFile(f);
            e.target.value = '';
          }}
        />
        <button
          className="btn btn-ghost btn-sm"
          disabled={!canEdit || !activeSlide || uploadingImage}
          title="上传本地高清图片并插入到当前幻灯片（自动同步至 S3）"
          onClick={() => slideImgInputRef.current?.click()}
        >
          <ImagePlus size={14} /> {uploadingImage ? '上传中...' : '插图'}
        </button>

        {/* 8 套精选演示文稿主题 */}
        {canEdit && activeSlide && (
          <div className="ppt-popover-anchor">
            <button
              className={`btn btn-ghost btn-sm ${openMenu === 'theme' ? 'active' : ''}`}
              title="切换精选配色主题"
              onClick={() => setOpenMenu((m) => (m === 'theme' ? null : 'theme'))}
            >
              <Sparkles size={14} /> 主题
            </button>
            {openMenu === 'theme' && (
              <div className="ppt-popover-panel ppt-theme-popover" onClick={(e) => e.stopPropagation()}>
                <div className="ppt-popover-title">
                  <Palette size={13} /> 8 套精选幻灯片主题
                </div>
                <div className="ppt-theme-grid">
                  {DECK_THEMES.map((th) => (
                    <div key={th.id} className="ppt-theme-item">
                      <button
                        type="button"
                        className="ppt-theme-swatch"
                        style={{
                          backgroundColor: th.bg,
                          backgroundImage: th.gradient,
                          color: th.titleColor,
                          borderColor: th.cardBorder,
                        }}
                        onClick={() => applyDeckTheme(th, 'current')}
                        title={`将「${th.name}」应用到当前页`}
                      >
                        <span className="ppt-theme-dot" style={{ backgroundColor: th.accent }} />
                        <span>{th.name}</span>
                      </button>
                      <button
                        type="button"
                        className="ppt-theme-apply-all"
                        title={`将「${th.name}」应用到全部页面`}
                        onClick={() => applyDeckTheme(th, 'all')}
                      >
                        全套
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* 选中元素快捷格式条 */}
        {canEdit && selectedEl && activeSlide && (
          <>
            <div className="toolbar-divider" />
            <div className="toolbar-group">
              {onOpenAiSelection && activeIndex >= 0 && selectedText.trim() && (
                <button
                  type="button"
                  className="tool-btn"
                  title="让 AI 处理选中元素文本"
                  aria-label="让 AI 处理选中元素文本"
                  aria-haspopup="dialog"
                  onClick={() => {
                    flushAllPendingText();
                    onOpenAiSelection(selectedText, {
                      slideIndex: activeIndex + 1,
                      elementId: selectedEl.id,
                    });
                  }}
                >
                  <Sparkles size={14} /> AI
                </button>
              )}
              <button
                className="tool-btn"
                title="上移一层"
                onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'forward')}
              >
                <ArrowUp size={13} />
              </button>
              <button
                className="tool-btn"
                title="下移一层"
                onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'backward')}
              >
                <ArrowDown size={13} />
              </button>
              <button
                className={`tool-btn ${selectedEl.bold ? 'active' : ''}`}
                title="加粗（Ctrl+B）"
                onClick={applyElementBold}
              >
                <Bold size={14} />
              </button>
              <button
                className="tool-btn"
                title="缩小字号（Ctrl+[）"
                onClick={() => applyElementFontDelta(-2)}
              >
                <Minus size={13} />
              </button>
              <span className="slide-zoom-label">{Math.round(selectedEl.fontSize ?? 16)}px</span>
              <button
                className="tool-btn"
                title="增大字号（Ctrl+]）"
                onClick={() => applyElementFontDelta(2)}
              >
                <Plus size={13} />
              </button>
              <button
                className={`tool-btn ${selectedEl.align === 'left' ? 'active' : ''}`}
                title="左对齐"
                onClick={() => applyElementAlign('left')}
              >
                <AlignLeft size={14} />
              </button>
              <button
                className={`tool-btn ${selectedEl.align === 'center' ? 'active' : ''}`}
                title="居中对齐"
                onClick={() => applyElementAlign('center')}
              >
                <AlignCenter size={14} />
              </button>
              <button
                className={`tool-btn ${selectedEl.align === 'right' ? 'active' : ''}`}
                title="右对齐"
                onClick={() => applyElementAlign('right')}
              >
                <AlignRight size={14} />
              </button>
              <button
                className="tool-btn"
                title="删除选中元素（Delete）"
                onClick={() => {
                  model.deleteElement(activeSlide.id, selectedEl.id);
                  setSelectedElIds(new Set());
                  setEditingElId(null);
                }}
              >
                <Trash2 size={14} />
              </button>
            </div>
          </>
        )}

        {/* 多选对齐快捷条 */}
        {canEdit && selectedElements.length > 1 && activeSlide && (
          <>
            <div className="toolbar-divider" />
            <div className="toolbar-group">
              <span className="slide-zoom-label">已选 {selectedElements.length}</span>
              <button className="tool-btn" title="左对齐" onClick={() => alignSelectedElements('left')}>
                <AlignStartVertical size={14} />
              </button>
              <button className="tool-btn" title="水平居中" onClick={() => alignSelectedElements('centerH')}>
                <AlignCenterVertical size={14} />
              </button>
              <button className="tool-btn" title="右对齐" onClick={() => alignSelectedElements('right')}>
                <AlignEndVertical size={14} />
              </button>
              <button className="tool-btn" title="顶对齐" onClick={() => alignSelectedElements('top')}>
                <AlignStartHorizontal size={14} />
              </button>
              <button className="tool-btn" title="垂直居中" onClick={() => alignSelectedElements('centerV')}>
                <AlignCenterHorizontal size={14} />
              </button>
              <button className="tool-btn" title="底对齐" onClick={() => alignSelectedElements('bottom')}>
                <AlignEndHorizontal size={14} />
              </button>
              {selectedElements.length >= 3 && (
                <>
                  <button className="tool-btn" title="水平等距分布" onClick={() => alignSelectedElements('distH')}>
                    <MoveHorizontal size={14} />
                  </button>
                  <button className="tool-btn" title="垂直等距分布" onClick={() => alignSelectedElements('distV')}>
                    <MoveVertical size={14} />
                  </button>
                </>
              )}
            </div>
          </>
        )}

        <div className="toolbar-divider" />

        {/* 缩放控制 */}
        <div className="toolbar-group">
          <button
            className="tool-btn"
            title="缩小画布（Ctrl+滚轮）"
            onClick={() => setZoomMode(Math.max(0.35, Number((stageScale - 0.15).toFixed(2))))}
          >
            <ZoomOut size={15} />
          </button>
          <button
            className="slide-zoom-btn"
            title="点击恢复自适应窗口大小"
            onClick={() => setZoomMode('fit')}
          >
            <Maximize2 size={11} /> {Math.round(stageScale * 100)}%
          </button>
          <button
            className="tool-btn"
            title="放大画布（Ctrl+滚轮）"
            onClick={() => setZoomMode(Math.min(2.5, Number((stageScale + 0.15).toFixed(2))))}
          >
            <ZoomIn size={15} />
          </button>
        </div>

        <div className="toolbar-right-group">
          {canEdit && (
            <button
              className={`btn btn-ghost btn-sm ${inspectorOpen ? 'active' : ''}`}
              title="展开 / 收起属性检查器"
              onClick={() => setInspectorOpen((o) => !o)}
            >
              <SlidersHorizontal size={14} /> 属性
            </button>
          )}
          {!canEdit && (
            <span className="readonly-chip">
              {role === 'commenter' ? '评论者模式：幻灯片只读' : '只读预览模式'}
            </span>
          )}
          <input
            ref={pptFileInputRef}
            type="file"
            accept={UPLOAD_CONFIG_BY_TYPE.slide.accept}
            style={{ display: 'none' }}
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) void handleReplacePptFile(f);
              e.target.value = '';
            }}
          />
          {canEdit && (
            <button
              className="btn btn-ghost btn-sm"
              disabled={importingPpt}
              title="上传本地 .pptx 高保真重新解析替换当前演示文稿"
              onClick={() => pptFileInputRef.current?.click()}
            >
              <Upload size={14} /> {importingPpt ? '解析导入中...' : '导入 PPT'}
            </button>
          )}
          {onOpenPrintPreview && (
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              onClick={handlePrintSlides}
              title="PPT 打印预览 / 讲义与备注排版 / 导出高清 PDF（Ctrl+P）"
            >
              <Printer size={14} /> 打印 / PDF
            </button>
          )}
          <button
            className="btn btn-primary btn-sm"
            title="全屏放映（F5 从头放映 / Shift+F5 从当前页放映）"
            onClick={() => {
              flushAllPendingText();
              setPresenting(true);
            }}
          >
            <Play size={14} /> 放映
          </button>
          <button
            className="btn btn-ghost btn-sm"
            disabled={exporting}
            onClick={handleExportPptx}
            title="导出标准 PowerPoint (.pptx) 文件"
          >
            <Download size={14} /> {exporting ? '导出中...' : '导出'}
          </button>
        </div>
      </div>

      {/* 左侧虚拟化胶片栏 + 中央 1:1 比例画布 + 可折叠属性检查器 */}
      <div className="slide-workspace">
        <div
          ref={thumbRailRef}
          className="slide-thumbnails"
          onScroll={(e) => {
            const nextTop = e.currentTarget.scrollTop;
            const quantized = Math.floor(nextTop / Math.max(1, thumbStride)) * thumbStride;
            setThumbScrollTop((prev) => (prev === quantized ? prev : quantized));
          }}
        >
          {virtualStart > 0 && (
            <div style={{ height: `${virtualStart * thumbStride}px`, flexShrink: 0 }} aria-hidden="true" />
          )}
          {slides.slice(virtualStart, virtualEnd).map((page, offset) => {
            const idx = virtualStart + offset;
            return (
              <SlideThumbItem
                key={page.id}
                page={page}
                index={idx}
                active={activeSlide?.id === page.id}
                canEdit={canEdit}
                canDelete={slides.length > 1}
                isDragOver={overThumbIdx === idx && dragThumbIdx !== null && dragThumbIdx !== idx}
                thumbHeight={thumbHeight}
                peers={peerSlides[page.id]}
                onSelect={handleSelectThumb}
                onDuplicate={handleDuplicateThumb}
                onDelete={handleDeleteThumb}
                onDragStartThumb={handleDragStartThumb}
                onDragOverThumb={handleDragOverThumb}
                onDropThumb={handleDropThumb}
                onDragEndThumb={handleDragEndThumb}
              />
            );
          })}
          {virtualEnd < slides.length && (
            <div
              style={{ height: `${(slides.length - virtualEnd) * thumbStride}px`, flexShrink: 0 }}
              aria-hidden="true"
            />
          )}
        </div>

        <div
          ref={stageScrollRef}
          className="slide-stage-area"
          onClick={() => {
            if (suppressStageClickRef.current) {
              suppressStageClickRef.current = false;
              return;
            }
            flushAllPendingText();
            setSelectedElIds(new Set());
            setEditingElId(null);
          }}
        >
          {stagePage && activeSlide && (
            <>
              <div
                ref={stageCardRef}
                className="slide-stage-card"
                style={{ position: 'relative' }}
                onPointerDown={handleStageCardPointerDown}
              >
                <SlideSurface
                  page={stagePage}
                  scale={stageScale}
                  interactive
                  canEdit={canEdit}
                  selectedElId={selectedElId}
                  selectedElIds={selectedElIds}
                  editingElId={editingElId}
                  textDrafts={textDrafts}
                  richDrafts={richDrafts}
                  onSelectElement={handleSelectElement}
                  onStartEdit={handleStartEdit}
                  onEndEdit={handleEndEdit}
                  onTextChange={handleTextChange}
                  onRichTextChange={handleRichTextChange}
                  onElementPointerDown={handleElementPointerDown}
                  onElementPointerMove={handleElementPointerMove}
                  onElementPointerUp={handleElementPointerUp}
                  onResizePointerDown={handleResizePointerDown}
                  onRotatePointerDown={handleRotatePointerDown}
                  onTableCellChange={handleTableCellChange}
                  onTableMutate={handleTableMutate}
                  onJumpToSlide={handleJumpToSlide}
                />

                {/* 智能磁吸对齐参考线 */}
                {snapGuides.x !== undefined && (
                  <div className="slide-snap-guide-v" style={{ left: `${snapGuides.x * stageScale}px` }} />
                )}
                {snapGuides.y !== undefined && (
                  <div className="slide-snap-guide-h" style={{ top: `${snapGuides.y * stageScale}px` }} />
                )}

                {/* 等距分布线段 + px 胶囊标尺 */}
                {spacingGuides.map((g, i) =>
                  g.axis === 'h' ? (
                    <div
                      key={`sg_${i}`}
                      className="slide-spacing-guide-h"
                      style={{
                        top: `${g.pos * stageScale}px`,
                        left: `${g.start * stageScale}px`,
                        width: `${Math.max(2, (g.end - g.start) * stageScale)}px`,
                      }}
                    >
                      <span className="slide-spacing-pill">{g.gap}px</span>
                    </div>
                  ) : (
                    <div
                      key={`sg_${i}`}
                      className="slide-spacing-guide-v"
                      style={{
                        left: `${g.pos * stageScale}px`,
                        top: `${g.start * stageScale}px`,
                        height: `${Math.max(2, (g.end - g.start) * stageScale)}px`,
                      }}
                    >
                      <span className="slide-spacing-pill">{g.gap}px</span>
                    </div>
                  ),
                )}

                {/* 框选蓝框 */}
                {marqueeBox && (
                  <div
                    className="slide-marquee-box"
                    style={{
                      left: `${marqueeBox.x * stageScale}px`,
                      top: `${marqueeBox.y * stageScale}px`,
                      width: `${marqueeBox.w * stageScale}px`,
                      height: `${marqueeBox.h * stageScale}px`,
                    }}
                  />
                )}

                {/* 拖拽/缩放/旋转实时坐标胶囊 */}
                {liveHud && (
                  <div
                    className="slide-canvas-hud-pill"
                    style={{ left: `${liveHud.x}px`, top: `${liveHud.y}px` }}
                  >
                    {liveHud.text}
                  </div>
                )}
              </div>

              <div
                className="slide-notes-bar"
                style={{ width: `${Math.max(460, Math.round(slideW * stageScale))}px` }}
                onClick={(e) => e.stopPropagation()}
              >
                <label htmlFor="slide-speaker-notes">演讲者备注：</label>
                <textarea
                  id="slide-speaker-notes"
                  rows={2}
                  disabled={!canEdit}
                  value={currentNotesValue}
                  placeholder="输入本页演讲备注（双击编辑文本 · Shift+点击或拖拽框选可多选 · F5 全屏演示）..."
                  onChange={(e) => handleNotesChange(activeSlide.id, e.target.value)}
                />
                <span className="slide-status-counter">
                  第 {activeIndex + 1} / {slides.length} 页
                </span>
              </div>
            </>
          )}
        </div>

        {/* 可折叠右侧上下文属性检查器 */}
        {canEdit && inspectorOpen && activeSlide && (
          <aside className="ppt-inspector" onClick={(e) => e.stopPropagation()}>
            <div className="ppt-inspector-header">
              <span>
                {selectedElements.length > 1
                  ? `多选排版（${selectedElements.length} 项）`
                  : selectedEl
                    ? '元素属性'
                    : '页面外观'}
              </span>
              <button type="button" className="tool-btn" onClick={() => setInspectorOpen(false)} title="收起检查器">
                <X size={14} />
              </button>
            </div>

            <div className="ppt-inspector-body">
              {selectedElements.length > 1 ? (
                <div className="ppt-insp-section">
                  <div className="ppt-insp-label">对齐与分布</div>
                  <div className="ppt-insp-btn-grid">
                    <button type="button" onClick={() => alignSelectedElements('left')}>
                      <AlignStartVertical size={13} /> 左对齐
                    </button>
                    <button type="button" onClick={() => alignSelectedElements('centerH')}>
                      <AlignCenterVertical size={13} /> 水平居中
                    </button>
                    <button type="button" onClick={() => alignSelectedElements('right')}>
                      <AlignEndVertical size={13} /> 右对齐
                    </button>
                    <button type="button" onClick={() => alignSelectedElements('top')}>
                      <AlignStartHorizontal size={13} /> 顶对齐
                    </button>
                    <button type="button" onClick={() => alignSelectedElements('centerV')}>
                      <AlignCenterHorizontal size={13} /> 垂直居中
                    </button>
                    <button type="button" onClick={() => alignSelectedElements('bottom')}>
                      <AlignEndHorizontal size={13} /> 底对齐
                    </button>
                    {selectedElements.length >= 3 && (
                      <>
                        <button type="button" onClick={() => alignSelectedElements('distH')}>
                          <MoveHorizontal size={13} /> 水平等距
                        </button>
                        <button type="button" onClick={() => alignSelectedElements('distV')}>
                          <MoveVertical size={13} /> 垂直等距
                        </button>
                      </>
                    )}
                  </div>
                  <button
                    type="button"
                    className="ppt-insp-danger-btn"
                    onClick={() => {
                      ydoc.transact(() => {
                        for (const el of selectedElements) model.deleteElement(activeSlide.id, el.id);
                      }, 'local-slide');
                      setSelectedElIds(new Set());
                    }}
                  >
                    <Trash2 size={13} /> 删除所选 {selectedElements.length} 个元素
                  </button>
                </div>
              ) : selectedEl ? (
                <>
                  {/* 几何与旋转 */}
                  <div className="ppt-insp-section">
                    <div className="ppt-insp-label">位置与旋转</div>
                    <div className="ppt-insp-xy-grid">
                      <label>
                        <span>X</span>
                        <input
                          type="number"
                          value={Math.round(selectedEl.x)}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, { x: Number(e.target.value) || 0 })
                          }
                        />
                      </label>
                      <label>
                        <span>Y</span>
                        <input
                          type="number"
                          value={Math.round(selectedEl.y)}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, { y: Number(e.target.value) || 0 })
                          }
                        />
                      </label>
                      <label>
                        <span>W</span>
                        <input
                          type="number"
                          min={8}
                          value={Math.round(selectedEl.w)}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              w: Math.max(8, Number(e.target.value) || 8),
                            })
                          }
                        />
                      </label>
                      <label>
                        <span>H</span>
                        <input
                          type="number"
                          min={2}
                          value={Math.round(selectedEl.h)}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              h: Math.max(2, Number(e.target.value) || 2),
                            })
                          }
                        />
                      </label>
                    </div>
                    <div className="ppt-insp-row">
                      <span>旋转角度</span>
                      <input
                        type="range"
                        min={0}
                        max={359}
                        value={Math.round(selectedEl.rotation ?? 0)}
                        onChange={(e) => {
                          const rot = Number(e.target.value);
                          model.updateElement(activeSlide.id, selectedEl.id, { rotation: rot === 0 ? undefined : rot });
                        }}
                      />
                      <span className="ppt-insp-val">{Math.round(selectedEl.rotation ?? 0)}°</span>
                    </div>
                  </div>

                  {/* 填充、描边、圆角、透明度、阴影 */}
                  {selectedEl.type !== 'line' && selectedEl.type !== 'table' && (
                    <div className="ppt-insp-section">
                      <div className="ppt-insp-label">填充与外观</div>
                      <div className="ppt-swatch-row">
                        {FILL_SWATCHES.map((col) => (
                          <button
                            key={col}
                            type="button"
                            className={`ppt-swatch-btn ${col === 'transparent' ? 'is-none' : ''} ${(selectedEl.bgColor ?? 'transparent') === col ? 'active' : ''}`}
                            style={{ backgroundColor: col === 'transparent' ? undefined : col }}
                            title={col === 'transparent' ? '无填充' : col}
                            onClick={() =>
                              model.updateElement(activeSlide.id, selectedEl.id, {
                                bgColor: col === 'transparent' ? undefined : col,
                                bgGradient: undefined,
                              })
                            }
                          />
                        ))}
                      </div>
                      <div className="ppt-insp-row">
                        <span>自定义色</span>
                        <input
                          type="color"
                          value={selectedEl.bgColor?.startsWith('#') ? selectedEl.bgColor.slice(0, 7) : '#2563EB'}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              bgColor: e.target.value,
                              bgGradient: undefined,
                            })
                          }
                        />
                      </div>
                      <div className="ppt-insp-row">
                        <span>描边</span>
                        <input
                          type="color"
                          value={selectedEl.borderColor?.startsWith('#') ? selectedEl.borderColor.slice(0, 7) : '#CBD5E1'}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              borderColor: e.target.value,
                              borderWidth: selectedEl.borderWidth ?? 1.5,
                            })
                          }
                        />
                        <input
                          type="number"
                          min={0}
                          max={12}
                          step={0.5}
                          className="ppt-insp-mini-num"
                          value={selectedEl.borderColor ? (selectedEl.borderWidth ?? 1) : 0}
                          onChange={(e) => {
                            const bw = Number(e.target.value);
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              borderColor: bw <= 0 ? undefined : (selectedEl.borderColor ?? '#64748B'),
                              borderWidth: bw <= 0 ? undefined : bw,
                            });
                          }}
                        />
                        <select
                          value={selectedEl.borderDash ?? 'solid'}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              borderDash: e.target.value as SlideElementData['borderDash'],
                            })
                          }
                        >
                          <option value="solid">实线</option>
                          <option value="dashed">虚线</option>
                          <option value="dotted">点线</option>
                        </select>
                      </div>
                      <div className="ppt-insp-row">
                        <span>圆角</span>
                        <input
                          type="range"
                          min={0}
                          max={64}
                          value={Math.round(selectedEl.borderRadius ?? 0)}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              borderRadius: Number(e.target.value),
                            })
                          }
                        />
                        <span className="ppt-insp-val">{Math.round(selectedEl.borderRadius ?? 0)}px</span>
                      </div>
                      <div className="ppt-insp-row">
                        <span>不透明度</span>
                        <input
                          type="range"
                          min={10}
                          max={100}
                          value={Math.round((selectedEl.opacity ?? 1) * 100)}
                          onChange={(e) => {
                            const pct = Number(e.target.value);
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              opacity: pct >= 100 ? undefined : Number((pct / 100).toFixed(2)),
                            });
                          }}
                        />
                        <span className="ppt-insp-val">{Math.round((selectedEl.opacity ?? 1) * 100)}%</span>
                      </div>
                      <div className="ppt-insp-chips">
                        {SHADOW_PRESETS.map((sh) => (
                          <button
                            key={sh.label}
                            type="button"
                            className={(selectedEl.shadow ?? '') === sh.value ? 'active' : ''}
                            onClick={() =>
                              model.updateElement(activeSlide.id, selectedEl.id, {
                                shadow: sh.value || undefined,
                              })
                            }
                          >
                            {sh.label}
                          </button>
                        ))}
                      </div>
                    </div>
                  )}

                  {/* 线条专属属性 */}
                  {selectedEl.type === 'line' && (
                    <div className="ppt-insp-section">
                      <div className="ppt-insp-label">线条样式</div>
                      <div className="ppt-insp-row">
                        <span>颜色</span>
                        <input
                          type="color"
                          value={selectedEl.borderColor?.startsWith('#') ? selectedEl.borderColor.slice(0, 7) : '#2563EB'}
                          onChange={(e) => model.updateElement(activeSlide.id, selectedEl.id, { borderColor: e.target.value })}
                        />
                        <span>粗细</span>
                        <input
                          type="number"
                          min={0.5}
                          max={12}
                          step={0.5}
                          className="ppt-insp-mini-num"
                          value={selectedEl.borderWidth ?? 2}
                          onChange={(e) =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              borderWidth: Math.max(0.5, Number(e.target.value) || 1),
                            })
                          }
                        />
                      </div>
                      <div className="ppt-insp-chips">
                        <button
                          type="button"
                          className={selectedEl.lineStartArrow ? 'active' : ''}
                          onClick={() =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              lineStartArrow: !selectedEl.lineStartArrow || undefined,
                            })
                          }
                        >
                          起点箭头
                        </button>
                        <button
                          type="button"
                          className={selectedEl.lineEndArrow ? 'active' : ''}
                          onClick={() =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              lineEndArrow: !selectedEl.lineEndArrow || undefined,
                            })
                          }
                        >
                          终点箭头
                        </button>
                      </div>
                    </div>
                  )}

                  {/* 字体排版 */}
                  {selectedEl.type !== 'image' && selectedEl.type !== 'line' && selectedEl.type !== 'chart' && selectedEl.type !== 'table' && (
                    <div className="ppt-insp-section">
                      <div className="ppt-insp-label">文字排版</div>
                      <select
                        className="ppt-insp-select"
                        value={selectedEl.fontFamily?.split(',')[0].replace(/['"]/g, '').trim() ?? 'Microsoft YaHei'}
                        onChange={(e) => applyElementFontFamily(e.target.value)}
                      >
                        {FONT_OPTIONS.map((f) => (
                          <option key={f.value} value={f.value}>
                            {f.label}
                          </option>
                        ))}
                      </select>
                      <div className="ppt-insp-row">
                        <button type="button" className={`tool-btn ${selectedEl.bold ? 'active' : ''}`} onClick={applyElementBold}>
                          <Bold size={13} />
                        </button>
                        <button type="button" className={`tool-btn ${selectedEl.italic ? 'active' : ''}`} onClick={applyElementItalic}>
                          <Italic size={13} />
                        </button>
                        <button type="button" className="tool-btn" onClick={() => applyElementFontDelta(-2)}>
                          <Minus size={12} />
                        </button>
                        <span className="ppt-insp-val">{Math.round(selectedEl.fontSize ?? 16)}px</span>
                        <button type="button" className="tool-btn" onClick={() => applyElementFontDelta(2)}>
                          <Plus size={12} />
                        </button>
                      </div>
                      <div className="ppt-swatch-row">
                        {TEXT_SWATCHES.map((col) => (
                          <button
                            key={col}
                            type="button"
                            className={`ppt-swatch-btn ${selectedEl.textColor === col ? 'active' : ''}`}
                            style={{ backgroundColor: col }}
                            title={col}
                            onClick={() => applyElementTextColor(col)}
                          />
                        ))}
                        <input
                          type="color"
                          title="自定义文字色"
                          value={selectedEl.textColor?.startsWith('#') ? selectedEl.textColor.slice(0, 7) : '#0F172A'}
                          onChange={(e) => applyElementTextColor(e.target.value)}
                        />
                      </div>
                      <div className="ppt-insp-chips">
                        {(['top', 'middle', 'bottom'] as const).map((va) => (
                          <button
                            key={va}
                            type="button"
                            className={(selectedEl.valign ?? 'top') === va ? 'active' : ''}
                            onClick={() => model.updateElement(activeSlide.id, selectedEl.id, { valign: va })}
                          >
                            {va === 'top' ? '顶对齐' : va === 'middle' ? '居中' : '底对齐'}
                          </button>
                        ))}
                      </div>
                    </div>
                  )}

                  {/* 图表专属属性 */}
                  {selectedEl.type === 'chart' && selectedEl.chart && (
                    <div className="ppt-insp-section">
                      <div className="ppt-insp-label">图表配置</div>
                      <div className="ppt-insp-chips">
                        {(['col', 'bar', 'line', 'area', 'pie', 'doughnut'] as const).map((ct) => (
                          <button
                            key={ct}
                            type="button"
                            className={selectedEl.chart?.chartType === ct ? 'active' : ''}
                            onClick={() =>
                              model.updateElement(activeSlide.id, selectedEl.id, {
                                chart: { ...selectedEl.chart!, chartType: ct },
                              })
                            }
                          >
                            {ct === 'col' ? '柱形' : ct === 'bar' ? '条形' : ct === 'line' ? '折线' : ct === 'area' ? '面积' : ct === 'pie' ? '饼图' : '环形'}
                          </button>
                        ))}
                      </div>
                      {(selectedEl.chart.chartType === 'col' || selectedEl.chart.chartType === 'bar' || selectedEl.chart.chartType === 'area') && (
                        <div className="ppt-insp-chips">
                          {(['clustered', 'stacked', 'percentStacked'] as const).map((gr) => (
                            <button
                              key={gr}
                              type="button"
                              className={(selectedEl.chart?.grouping ?? 'clustered') === gr ? 'active' : ''}
                              onClick={() =>
                                model.updateElement(activeSlide.id, selectedEl.id, {
                                  chart: { ...selectedEl.chart!, grouping: gr },
                                })
                              }
                            >
                              {gr === 'clustered' ? '簇状' : gr === 'stacked' ? '堆叠' : '100%'}
                            </button>
                          ))}
                        </div>
                      )}
                      <div className="ppt-insp-chips">
                        <button
                          type="button"
                          className={selectedEl.chart.showDataLabels ? 'active' : ''}
                          onClick={() =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              chart: { ...selectedEl.chart!, showDataLabels: !selectedEl.chart!.showDataLabels },
                            })
                          }
                        >
                          数值标签
                        </button>
                        <button
                          type="button"
                          className={selectedEl.chart.showLegend ? 'active' : ''}
                          onClick={() =>
                            model.updateElement(activeSlide.id, selectedEl.id, {
                              chart: { ...selectedEl.chart!, showLegend: !selectedEl.chart!.showLegend },
                            })
                          }
                        >
                          显示图例
                        </button>
                      </div>
                    </div>
                  )}

                  {/* 图层顺序（含单步上移/下移） */}
                  <div className="ppt-insp-section">
                    <div className="ppt-insp-label">图层层级</div>
                    <div className="ppt-insp-btn-grid">
                      <button type="button" onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'front')}>
                        <ArrowUpToLine size={13} /> 置顶
                      </button>
                      <button type="button" onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'forward')}>
                        <ArrowUp size={13} /> 上移一层
                      </button>
                      <button type="button" onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'backward')}>
                        <ArrowDown size={13} /> 下移一层
                      </button>
                      <button type="button" onClick={() => model.reorderElementZ(activeSlide.id, selectedEl.id, 'back')}>
                        <ArrowDownToLine size={13} /> 置底
                      </button>
                    </div>
                  </div>
                </>
              ) : (
                /* 未选元素：画布背景与主题快捷设置 */
                <div className="ppt-insp-section">
                  <div className="ppt-insp-label">当前页背景色</div>
                  <div className="ppt-swatch-row">
                    {['#FFFFFF', '#F8FAFC', '#EFF6FF', '#ECFDF5', '#FFFBEB', '#FAF8F5', '#0F172A', '#18181B'].map((col) => (
                      <button
                        key={col}
                        type="button"
                        className={`ppt-swatch-btn ${activeSlide.background === col && !activeSlide.backgroundGradient ? 'active' : ''}`}
                        style={{ backgroundColor: col }}
                        onClick={() =>
                          model.updateSlide(activeSlide.id, {
                            background: col,
                            backgroundGradient: undefined,
                            backgroundImageUrl: undefined,
                          })
                        }
                      />
                    ))}
                  </div>
                  <div className="ppt-insp-label" style={{ marginTop: 10 }}>一键套用精选主题</div>
                  <div className="ppt-insp-theme-list">
                    {DECK_THEMES.map((th) => (
                      <button
                        key={th.id}
                        type="button"
                        className="ppt-theme-swatch"
                        style={{
                          backgroundColor: th.bg,
                          backgroundImage: th.gradient,
                          color: th.titleColor,
                          borderColor: th.cardBorder,
                        }}
                        onClick={() => applyDeckTheme(th, 'current')}
                      >
                        <span className="ppt-theme-dot" style={{ backgroundColor: th.accent }} />
                        <span>{th.name}</span>
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>
          </aside>
        )}
      </div>

      {/* Keynote 级全屏放映覆盖层（原生 Fullscreen + 玻璃悬浮胶囊 + 激光笔 + 黑白屏 + 缩略图导航 + 演讲者 HUD） */}
      {presenting && activeSlide && (
        <div
          ref={presentOverlayRef}
          className={`present-overlay ppt-keynote-overlay ${presentIdle && !presentGridOpen && !presentHudOpen ? 'is-idle' : ''} ${presentLaserOn ? 'is-laser' : ''}`}
          onMouseMove={(e) => {
            bumpPresentActivity();
            if (presentLaserOn) {
              setLaserPos({ x: e.clientX, y: e.clientY });
            }
          }}
        >
          <div className={`present-body ${presentHudOpen ? 'has-hud' : ''}`}>
            <div
              className="present-stage-wrap"
              onClick={(e) => {
                const target = e.target as HTMLElement;
                if (target.closest('button') || target.closest('.slide-rich-link')) return;
                if (presentScreenMask !== 'none') {
                  setPresentScreenMask('none');
                  return;
                }
                if (!presentGridOpen && activeIndex < slides.length - 1) {
                  setPresentDir('next');
                  setActiveSlideId(slides[activeIndex + 1].id);
                }
              }}
            >
              <div
                key={activeSlide.id}
                className={`present-slide-anim dir-${presentDir}`}
              >
                <SlideSurface
                  page={activeSlide}
                  scale={presentScale}
                  interactive={false}
                  presentMode
                  onJumpToSlide={(targetIdx) => navigateSlide(targetIdx)}
                />
              </div>
            </div>

            {/* N 键切换 Keynote 演讲者 HUD（备注 + 下一页预告 + 计时器） */}
            {presentHudOpen && (
              <aside className="present-hud-dock" onClick={(e) => e.stopPropagation()}>
                <div className="present-hud-timer-card">
                  <div className="present-hud-timer-val">{formatTimerClock(presentTimerSec)}</div>
                  <div className="present-hud-timer-actions">
                    <button
                      type="button"
                      className="present-pill-btn"
                      onClick={() => setPresentTimerPaused((p) => !p)}
                      title={presentTimerPaused ? '继续计时' : '暂停计时'}
                    >
                      {presentTimerPaused ? <Play size={13} /> : <Pause size={13} />}
                    </button>
                    <button
                      type="button"
                      className="present-pill-btn"
                      onClick={() => setPresentTimerSec(0)}
                      title="重置计时器"
                    >
                      <RotateCcw size={13} />
                    </button>
                  </div>
                </div>

                <div className="present-hud-next">
                  <div className="present-hud-label">下一页预告</div>
                  {nextSlide ? (
                    <div
                      className="present-hud-next-frame"
                      onClick={() => navigateSlide(activeIndex + 1)}
                    >
                      <SlideSurface
                        page={nextSlide}
                        scale={240 / (nextSlide.slideWidth ?? 960)}
                        interactive={false}
                        thumbnailMode
                      />
                    </div>
                  ) : (
                    <div className="present-hud-end">已是最后一页</div>
                  )}
                </div>

                <div className="present-hud-notes">
                  <div className="present-hud-label">
                    <StickyNote size={12} /> 演讲者备注（第 {activeIndex + 1} 页）
                  </div>
                  <div className="present-hud-notes-text">
                    {activeSlide.notes?.trim() || '本页暂无演讲备注'}
                  </div>
                </div>
              </aside>
            )}
          </div>

          {/* 2px 底部演示进度条 */}
          <div className="present-progress-track">
            <div className="present-progress-bar" style={{ width: `${presentProgressPct}%` }} />
          </div>

          {/* 自动隐藏的玻璃悬浮控制胶囊 */}
          <div
            className={`present-glass-capsule ${presentIdle && !presentGridOpen && !presentHudOpen ? 'is-hidden' : ''}`}
            onClick={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              className="present-pill-btn"
              disabled={activeIndex <= 0}
              title="上一页（←）"
              onClick={() => navigateSlide(activeIndex - 1)}
            >
              <ChevronLeft size={16} />
            </button>
            <span className="present-page-counter">
              {activeIndex + 1} / {slides.length}
            </span>
            <button
              type="button"
              className="present-pill-btn"
              disabled={activeIndex >= slides.length - 1}
              title="下一页（→ / 空格）"
              onClick={() => navigateSlide(activeIndex + 1)}
            >
              <ChevronRight size={16} />
            </button>
            <span className="present-capsule-sep" />
            <button
              type="button"
              className={`present-pill-btn ${presentLaserOn ? 'active' : ''}`}
              title="红色激光笔（L）"
              onClick={() => setPresentLaserOn((on) => !on)}
            >
              <span className="present-laser-icon" />
            </button>
            <button
              type="button"
              className={`present-pill-btn ${presentGridOpen ? 'active' : ''}`}
              title="所有页面缩略图导航（G）"
              onClick={() => setPresentGridOpen((o) => !o)}
            >
              <Grid2X2 size={15} />
            </button>
            <button
              type="button"
              className={`present-pill-btn ${presentHudOpen ? 'active' : ''}`}
              title="演讲者备注与计时器（N）"
              onClick={() => setPresentHudOpen((o) => !o)}
            >
              <StickyNote size={15} />
            </button>
            <button
              type="button"
              className={`present-pill-btn ${presentScreenMask === 'black' ? 'active' : ''}`}
              title="黑屏（B）"
              onClick={() => setPresentScreenMask((m) => (m === 'black' ? 'none' : 'black'))}
            >
              B
            </button>
            <button
              type="button"
              className={`present-pill-btn ${presentScreenMask === 'white' ? 'active' : ''}`}
              title="白屏（W）"
              onClick={() => setPresentScreenMask((m) => (m === 'white' ? 'none' : 'white'))}
            >
              W
            </button>
            <span className="present-capsule-sep" />
            <button
              type="button"
              className="present-pill-btn danger"
              title="退出放映（Esc）"
              onClick={() => setPresenting(false)}
            >
              <X size={15} />
            </button>
          </div>

          {/* 数字键直接跳转页码胶囊 */}
          {jumpDigitBuf && (
            <div className="present-jump-pill">
              跳转至第 <strong>{jumpDigitBuf}</strong> 页（按 Enter 确认）
            </div>
          )}

          {/* B/W 黑屏/白屏遮罩 */}
          {presentScreenMask !== 'none' && (
            <div
              className={`present-screen-mask mask-${presentScreenMask}`}
              onClick={() => setPresentScreenMask('none')}
            >
              <span>按 B / W 或点击屏幕恢复演示</span>
            </div>
          )}

          {/* G 键全局缩略图网格切换浮层 */}
          {presentGridOpen && (
            <div className="present-grid-overlay" onClick={() => setPresentGridOpen(false)}>
              <div className="present-grid-header" onClick={(e) => e.stopPropagation()}>
                <span>{docTitle} · 共 {slides.length} 页（点击任意页面跳转）</span>
                <button type="button" className="present-pill-btn" onClick={() => setPresentGridOpen(false)}>
                  <X size={16} />
                </button>
              </div>
              <div className="present-grid-cards" onClick={(e) => e.stopPropagation()}>
                {slides.map((pg, i) => {
                  const gw = 220;
                  const gScale = gw / (pg.slideWidth ?? 960);
                  return (
                    <button
                      key={pg.id}
                      type="button"
                      className={`present-grid-card ${i === activeIndex ? 'active' : ''}`}
                      onClick={() => {
                        setPresentDir(i >= activeIndex ? 'next' : 'prev');
                        setActiveSlideId(pg.id);
                        setPresentGridOpen(false);
                      }}
                    >
                      <div className="present-grid-thumb">
                        <SlideSurface page={pg} scale={gScale} interactive={false} thumbnailMode />
                      </div>
                      <div className="present-grid-caption">
                        <span>{i + 1}</span>
                        <strong>{pg.title}</strong>
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* L 键红色发光激光笔 */}
          {presentLaserOn && laserPos && (
            <div
              className="present-laser-dot"
              style={{ transform: `translate3d(${laserPos.x}px, ${laserPos.y}px, 0)` }}
            />
          )}
        </div>
      )}
    </div>
  );
}

export const SlideDeckPane = memo(SlideDeckPaneImpl);
