import { useMemo, useState } from 'react';
import {
  EXCEL_TEMPLATES,
  type ExcelTemplateCategory,
  type ExcelTemplateMeta,
  type OrgNodeDto,
} from '@online-office/shared-schema';
import {
  Building2,
  Calculator,
  Check,
  FileSpreadsheet,
  Layers,
  Search,
  Sparkles,
  X,
} from 'lucide-react';
import { buildOrgPathOptions } from './OrgTreePanel';

interface ExcelTemplatesModalProps {
  creating: boolean;
  orgNodes: OrgNodeDto[];
  defaultOrgNodeId: string | null;
  onClose: () => void;
  onSelectTemplate: (
    template: ExcelTemplateMeta,
    customTitle: string,
    parentFolderId: string | null,
  ) => Promise<void>;
}

const CATEGORIES: Array<'全部' | ExcelTemplateCategory> = [
  '全部',
  '项目管理',
  '财务预算',
  '绩效管理',
  '销售运营',
  '供应链',
  '研发测试',
  '人事行政',
  '生产制造',
];

export function ExcelTemplatesModal({
  creating,
  orgNodes,
  defaultOrgNodeId,
  onClose,
  onSelectTemplate,
}: ExcelTemplatesModalProps) {
  const [category, setCategory] = useState<'全部' | ExcelTemplateCategory>('全部');
  const [query, setQuery] = useState('');
  const [selectedId, setSelectedId] = useState<string>(EXCEL_TEMPLATES[0].id);
  const [customTitle, setCustomTitle] = useState('');
  const [targetOrgNodeId, setTargetOrgNodeId] = useState<string>(defaultOrgNodeId ?? '');
  const orgOptions = useMemo(() => buildOrgPathOptions(orgNodes), [orgNodes]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return EXCEL_TEMPLATES.filter((t) => {
      if (category !== '全部' && t.category !== category) return false;
      if (!q) return true;
      return (
        t.name.toLowerCase().includes(q) ||
        t.description.toLowerCase().includes(q) ||
        t.category.toLowerCase().includes(q) ||
        t.tags.some((tag) => tag.toLowerCase().includes(q))
      );
    });
  }, [category, query]);

  const activeTemplate = useMemo(
    () => EXCEL_TEMPLATES.find((t) => t.id === selectedId) ?? filtered[0] ?? EXCEL_TEMPLATES[0],
    [selectedId, filtered],
  );

  const handleConfirm = async () => {
    if (!activeTemplate || creating) return;
    await onSelectTemplate(
      activeTemplate,
      customTitle.trim() || activeTemplate.name,
      targetOrgNodeId || null,
    );
  };

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-panel excel-templates-modal" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3 style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <Sparkles size={18} color="#059669" />
              Excel 开源企业级模板库（{EXCEL_TEMPLATES.length} 套精选）
            </h3>
            <p className="muted-text">
              全部基于纯宽松协议（MIT）内置构建，自带专业配色、冻结表头、多工作表与动态可计算公式，支持多人在线实时协同
            </p>
          </div>
          <button className="btn btn-ghost" title="关闭" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        <div className="modal-body excel-tpl-body">
          {/* 顶部搜索与分类筛选 */}
          <div className="excel-tpl-filterbar">
            <div className="excel-tpl-search">
              <Search size={14} />
              <input
                type="text"
                placeholder="搜索模板（如：预算、甘特图、KPI、库存、薪资、OEE、报价）..."
                value={query}
                onChange={(e) => setQuery(e.target.value)}
              />
            </div>
            <div className="excel-tpl-cats">
              {CATEGORIES.map((cat) => (
                <button
                  key={cat}
                  type="button"
                  className={`tpl-cat-pill ${category === cat ? 'active' : ''}`}
                  onClick={() => setCategory(cat)}
                >
                  {cat}
                </button>
              ))}
            </div>
          </div>

          {/* 模板网格 + 实时微缩结构预览 */}
          <div className="excel-tpl-grid">
            {filtered.map((tpl) => {
              const selected = activeTemplate?.id === tpl.id;
              return (
                <div
                  key={tpl.id}
                  className={`excel-tpl-card ${selected ? 'selected' : ''}`}
                  style={selected ? { borderColor: tpl.accent } : undefined}
                  onClick={() => {
                    setSelectedId(tpl.id);
                    setCustomTitle('');
                  }}
                  onDoubleClick={() =>
                    void onSelectTemplate(tpl, tpl.name, targetOrgNodeId || null)
                  }
                >
                  <div className="excel-tpl-card-top">
                    <span
                      className="tpl-badge-cat"
                      style={{ backgroundColor: `${tpl.accent}18`, color: tpl.accent }}
                    >
                      {tpl.category}
                    </span>
                    <div className="excel-tpl-metrics">
                      <span title="工作表数量">
                        <Layers size={11} /> {tpl.sheetNames.length} 表
                      </span>
                      <span title="内置动态公式数量">
                        <Calculator size={11} /> {tpl.formulaCount}+ 公式
                      </span>
                    </div>
                  </div>

                  <div className="excel-tpl-title">
                    <FileSpreadsheet size={15} color={tpl.accent} />
                    <strong>{tpl.name}</strong>
                    {selected && (
                      <span className="tpl-selected-mark" style={{ backgroundColor: tpl.accent }}>
                        <Check size={11} />
                      </span>
                    )}
                  </div>
                  <p className="excel-tpl-desc">{tpl.description}</p>

                  {/* 迷你电子表格真实结构预览 */}
                  <div className="excel-tpl-mini-table">
                    <table>
                      <thead>
                        <tr>
                          {tpl.previewHeaders.map((h, i) => (
                            <th key={i} style={{ backgroundColor: `${tpl.accent}15`, color: '#1e293b' }}>
                              {h}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {tpl.previewRows.map((row, rIdx) => (
                          <tr key={rIdx}>
                            {row.map((cell, cIdx) => (
                              <td key={cIdx}>{cell}</td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  <div className="excel-tpl-tags">
                    {tpl.tags.map((tag) => (
                      <span key={tag} className="tpl-tag">
                        {tag}
                      </span>
                    ))}
                  </div>
                </div>
              );
            })}
            {filtered.length === 0 && (
              <div className="empty-hint" style={{ gridColumn: '1 / -1', textAlign: 'center', padding: 32 }}>
                未找到匹配的模板，请更换关键词或切换全部分类
              </div>
            )}
          </div>

          {/* 底部创建确认条 */}
          {activeTemplate && (
            <div className="excel-tpl-footer">
              <div className="excel-tpl-title-input-wrap">
                <label>新建表格标题：</label>
                <input
                  type="text"
                  placeholder={activeTemplate.name}
                  value={customTitle}
                  onChange={(e) => setCustomTitle(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') void handleConfirm();
                  }}
                />
                <label style={{ marginLeft: 8, display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                  <Building2 size={13} color="#2563EB" /> 归属：
                </label>
                <select
                  className="org-select-input compact"
                  value={targetOrgNodeId}
                  onChange={(e) => setTargetOrgNodeId(e.target.value)}
                >
                  <option value="">未归类</option>
                  {orgOptions.map((opt) => (
                    <option key={opt.id} value={opt.id}>
                      {opt.label}
                    </option>
                  ))}
                </select>
              </div>
              <div className="excel-tpl-footer-actions">
                <button type="button" className="btn btn-ghost" onClick={onClose}>
                  取消
                </button>
                <button
                  type="button"
                  className="btn btn-primary"
                  disabled={creating}
                  onClick={() => void handleConfirm()}
                >
                  <Sparkles size={14} />
                  {creating ? '正在生成公式表格...' : `使用「${activeTemplate.name.slice(0, 12)}...」创建`}
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
