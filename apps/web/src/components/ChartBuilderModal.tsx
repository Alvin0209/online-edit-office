import { useMemo, useState } from 'react';
import {
  type SheetChartConfig,
  type SheetChartPalette,
  type SheetChartType,
  type WorkbookSnapshotView,
  computeSmartChartAnchor,
  formatA1Cell,
  parseA1Cell,
} from '@online-office/shared-schema';
import { Check } from 'lucide-react';
import { ModalShell } from './ModalShell';
import {
  CHART_PALETTES,
  CHART_TYPE_META,
  ChartTypeIcon,
  type LiveCellReader,
  SheetChartSvg,
  resolveChartDataset,
} from './SheetChartEngine';

interface ChartBuilderModalProps {
  wb: WorkbookSnapshotView;
  activeSheetId: string;
  defaultRangeA1?: string;
  editingChart?: SheetChartConfig | null;
  liveReader?: LiveCellReader;
  onSave: (chart: Omit<SheetChartConfig, 'id'> & { id?: string }) => void;
  onClose: () => void;
}

const ALL_CHART_TYPES: SheetChartType[] = [
  'column',
  'stacked_column',
  'bar',
  'line',
  'area',
  'pie',
  'doughnut',
  'combo',
  'scatter',
];

const PALETTE_LABELS: Record<SheetChartPalette, string> = {
  business: '商务蓝',
  ocean: '海洋青',
  emerald: '翡翠绿',
  warm: '暖阳橙',
  vivid: '炫彩多色',
};

export function ChartBuilderModal({
  wb,
  activeSheetId,
  defaultRangeA1,
  editingChart,
  liveReader,
  onSave,
  onClose,
}: ChartBuilderModalProps) {
  const activeSheet = wb.sheets[activeSheetId] ?? wb.sheets[wb.sheetOrder[0]];
  const smartDefaultRange = useMemo(() => {
    // Opening an AI chart to adjust its appearance must not replace its explicit
    // series and cross-sheet references with the current selection.
    if (editingChart?.series?.length) return '';
    if (editingChart?.dataRange) return editingChart.dataRange;
    if (defaultRangeA1 && defaultRangeA1.includes(':')) return defaultRangeA1;
    // Detect populated block on active sheet
    if (activeSheet) {
      const rows = Object.keys(activeSheet.cellData).map(Number).filter(Number.isFinite);
      if (rows.length >= 2) {
        const minR = Math.min(...rows);
        const maxR = Math.min(minR + 15, Math.max(...rows));
        let maxC = 1;
        for (let r = minR; r <= maxR; r++) {
          const cols = Object.keys(activeSheet.cellData[r] ?? {}).map(Number).filter(Number.isFinite);
          if (cols.length > 0) maxC = Math.max(maxC, Math.min(6, Math.max(...cols)));
        }
        const colLetter = String.fromCharCode(65 + Math.min(25, maxC));
        return `A${minR + 1}:${colLetter}${maxR + 1}`;
      }
    }
    return 'A1:D6';
  }, [activeSheet, defaultRangeA1, editingChart]);

  const [chartType, setChartType] = useState<SheetChartType>(editingChart?.chartType ?? 'column');
  const [title, setTitle] = useState(editingChart?.title ?? `${activeSheet?.name || '数据'}可视化分析`);
  const [subtitle, setSubtitle] = useState(editingChart?.subtitle ?? '');
  const [dataRange, setDataRange] = useState(smartDefaultRange);
  const [anchorCell, setAnchorCell] = useState(
    editingChart?.anchorRow !== undefined && editingChart?.anchorCol !== undefined
      ? formatA1Cell(editingChart.anchorRow, editingChart.anchorCol)
      : '',
  );
  const [palette, setPalette] = useState<SheetChartPalette>(editingChart?.palette ?? 'business');
  const [legendPosition, setLegendPosition] = useState<'top' | 'bottom' | 'right'>(
    editingChart?.legendPosition ?? 'bottom',
  );
  const [showLegend, setShowLegend] = useState(editingChart?.showLegend !== false);
  const [showDataLabels, setShowDataLabels] = useState(Boolean(editingChart?.showDataLabels));
  const [smooth, setSmooth] = useState(editingChart?.smooth ?? true);
  const [unitSuffix, setUnitSuffix] = useState(editingChart?.unitSuffix ?? '');

  const previewChart: SheetChartConfig = useMemo(
    () => ({
      id: editingChart?.id ?? 'preview_chart',
      sheetId: editingChart?.sheetId ?? activeSheetId,
      chartType,
      title: title.trim() || '数据图表',
      subtitle: subtitle.trim() || undefined,
      dataRange: dataRange.trim() || undefined,
      categoriesRange: editingChart?.categoriesRange,
      series: !dataRange.trim() ? editingChart?.series : undefined,
      x: editingChart?.x ?? 56,
      y: editingChart?.y ?? 56,
      w: editingChart?.w ?? 490,
      h: editingChart?.h ?? 310,
      showLegend,
      legendPosition,
      showDataLabels,
      smooth,
      palette,
      unitSuffix: unitSuffix.trim() || undefined,
    }),
    [
      activeSheetId,
      chartType,
      dataRange,
      editingChart,
      legendPosition,
      palette,
      showDataLabels,
      showLegend,
      smooth,
      subtitle,
      title,
      unitSuffix,
    ],
  );

  const previewDataset = useMemo(
    () => resolveChartDataset(wb, previewChart, liveReader),
    [wb, previewChart, liveReader],
  );

  const handleSubmit = () => {
    const existingOnSheet = (wb.charts ?? []).filter(
      (c) => c.sheetId === activeSheetId && c.id !== editingChart?.id,
    );
    let preferredAnchor: { anchorRow?: number; anchorCol?: number; colSpan?: number; rowSpan?: number } | undefined;
    if (anchorCell.trim()) {
      try {
        const parsed = parseA1Cell(anchorCell.trim());
        preferredAnchor = {
          anchorRow: parsed.row,
          anchorCol: parsed.col,
          colSpan: editingChart?.colSpan,
          rowSpan: editingChart?.rowSpan,
        };
      } catch {
        // fallback to smart placement
      }
    } else if (editingChart?.anchorRow !== undefined && editingChart?.anchorCol !== undefined) {
      preferredAnchor = {
        anchorRow: editingChart.anchorRow,
        anchorCol: editingChart.anchorCol,
        colSpan: editingChart.colSpan,
        rowSpan: editingChart.rowSpan,
      };
    }
    const smart = activeSheet
      ? computeSmartChartAnchor(activeSheet, existingOnSheet, preferredAnchor)
      : { anchorRow: 1, anchorCol: 6, colSpan: 5, rowSpan: 13, w: 500, h: 325 };

    onSave({
      ...(editingChart ? { id: editingChart.id } : {}),
      sheetId: editingChart?.sheetId ?? activeSheetId,
      chartType,
      title: title.trim() || '数据图表',
      ...(subtitle.trim() ? { subtitle: subtitle.trim() } : {}),
      ...(dataRange.trim() ? { dataRange: dataRange.trim() } : {}),
      ...(editingChart?.categoriesRange && !dataRange.trim() ? { categoriesRange: editingChart.categoriesRange } : {}),
      ...(editingChart?.series && !dataRange.trim() ? { series: editingChart.series } : {}),
      anchorRow: smart.anchorRow,
      anchorCol: smart.anchorCol,
      ...(editingChart && {
        customSized: editingChart.customSized,
        anchorRowOffset: editingChart.anchorRowOffset,
        anchorColOffset: editingChart.anchorColOffset,
      }),
      colSpan: editingChart?.colSpan ?? smart.colSpan,
      rowSpan: editingChart?.rowSpan ?? smart.rowSpan,
      x: editingChart?.x ?? smart.anchorCol * 116,
      y: editingChart?.y ?? smart.anchorRow * 26,
      w: editingChart?.w ?? smart.w,
      h: editingChart?.h ?? smart.h,
      showLegend,
      legendPosition,
      showDataLabels,
      smooth,
      palette,
      ...(unitSuffix.trim() ? { unitSuffix: unitSuffix.trim() } : {}),
    });
    onClose();
  };

  return (
    <ModalShell
      title={editingChart ? '编辑表格图表' : '插入交互式图表（实时联动公式）'}
      subtitle="支持柱状图、堆叠图、条形图、折线图、面积图、饼图、环形图、柱折双轴组合图与散点图，修改单元格实时更新并支持导出至 Excel"
      onClose={onClose}
      className="modal-wide"
    >
      <div className="chart-builder-grid">
        <div className="chart-builder-left">
          <div className="chart-builder-section-label">1. 选择图表类型</div>
          <div className="chart-type-gallery">
            {ALL_CHART_TYPES.map((t) => (
              <button
                key={t}
                type="button"
                className={`chart-type-card${chartType === t ? ' active' : ''}`}
                onClick={() => setChartType(t)}
              >
                <ChartTypeIcon type={t} size={18} />
                <span className="chart-type-card-name">{CHART_TYPE_META[t].label}</span>
              </button>
            ))}
          </div>
          <div className="chart-type-hint">{CHART_TYPE_META[chartType].desc}</div>

          <div className="chart-builder-section-label">2. 数据源、标题与嵌入位置</div>
          <div className="chart-form-two">
            <label>
              <span>数据区域（A1 坐标，支持跨表如 &apos;利润表&apos;!A4:D10）</span>
              <input
                className="input"
                value={dataRange}
                onChange={(e) => setDataRange(e.target.value)}
                placeholder={editingChart?.series?.length ? '留空保留原有系列，填写新区域可替换' : "例如 A1:D8 或 '利润表'!A4:C15"}
              />
            </label>
            <label>
              <span>嵌入单元格锚点（留空自动避开数据区）</span>
              <input
                className="input"
                value={anchorCell}
                onChange={(e) => setAnchorCell(e.target.value)}
                placeholder="自动放在空白列，如 I2"
              />
            </label>
          </div>
          <div className="chart-form-two">
            <label>
              <span>图表主标题</span>
              <input
                className="input"
                value={title}
                onChange={(e) => setTitle(e.target.value)}
                placeholder="输入图表标题"
              />
            </label>
            <label>
              <span>副标题 / 单位说明（可选）</span>
              <input
                className="input"
                value={subtitle}
                onChange={(e) => setSubtitle(e.target.value)}
                placeholder="例如 单位：万元"
              />
            </label>
          </div>

          <div className="chart-builder-section-label">3. 配色主题与展示选项</div>
          <div className="chart-palette-row">
            {(Object.keys(CHART_PALETTES) as SheetChartPalette[]).map((p) => (
              <button
                key={p}
                type="button"
                className={`chart-palette-btn${palette === p ? ' active' : ''}`}
                onClick={() => setPalette(p)}
              >
                <span className="chart-palette-swatches">
                  {CHART_PALETTES[p].slice(0, 4).map((c) => (
                    <i key={c} style={{ background: c }} />
                  ))}
                </span>
                <span>{PALETTE_LABELS[p]}</span>
              </button>
            ))}
          </div>

          <div className="chart-toggles-row">
            <label className="chart-toggle-item">
              <input
                type="checkbox"
                checked={showLegend}
                onChange={(e) => setShowLegend(e.target.checked)}
              />
              <span>显示图例</span>
            </label>
            <label className="chart-toggle-item">
              <input
                type="checkbox"
                checked={showDataLabels}
                onChange={(e) => setShowDataLabels(e.target.checked)}
              />
              <span>显示数值标签</span>
            </label>
            {(chartType === 'line' || chartType === 'area' || chartType === 'combo') && (
              <label className="chart-toggle-item">
                <input
                  type="checkbox"
                  checked={smooth}
                  onChange={(e) => setSmooth(e.target.checked)}
                />
                <span>平滑曲线</span>
              </label>
            )}
            <select
              className="select select-xs"
              value={legendPosition}
              onChange={(e) => setLegendPosition(e.target.value as 'top' | 'bottom' | 'right')}
              title="图例位置"
            >
              <option value="bottom">图例置底</option>
              <option value="top">图例置顶</option>
              <option value="right">图例置右</option>
            </select>
            <input
              className="input input-xs"
              style={{ width: 88 }}
              value={unitSuffix}
              onChange={(e) => setUnitSuffix(e.target.value)}
              placeholder="单位后缀"
            />
          </div>
        </div>

        <div className="chart-builder-right">
          <div className="chart-builder-section-label">
            实时效果预览（识别 {previewDataset.categories.length} 类目 · {previewDataset.series.length} 系列）
          </div>
          <div className="chart-preview-stage">
            <SheetChartSvg
              chart={previewChart}
              dataset={previewDataset}
              width={410}
              height={290}
              interactive
            />
          </div>
          <div className="chart-builder-footer">
            <button type="button" className="btn btn-ghost" onClick={onClose}>
              取消
            </button>
            <button type="button" className="btn btn-primary" onClick={handleSubmit}>
              <Check size={15} /> {editingChart ? '保存图表修改' : '插入到当前工作表'}
            </button>
          </div>
        </div>
      </div>
    </ModalShell>
  );
}
