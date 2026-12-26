import { useEffect, useMemo, useRef, useState } from 'react';
import type { DocType, OrgNodeDto } from '@online-office/shared-schema';
import {
  Building2,
  CornerDownLeft,
  FileSpreadsheet,
  FileText,
  FileType2,
  HardDrive,
  LayoutTemplate,
  Moon,
  PanelLeft,
  Presentation,
  Search,
  Star,
  Sun,
  UploadCloud,
  X,
} from 'lucide-react';
import { type DocListItem, api } from '../api';
import { DOC_TYPE_SHORT_LABELS } from '../i18n';
import { buildOrgPathOptions } from './OrgTreePanel';

interface CommandPaletteModalProps {
  docs: DocListItem[];
  currentUserId?: string;
  orgNodes: OrgNodeDto[];
  theme: 'light' | 'dark';
  sidebarCollapsed: boolean;
  viewMode?: 'drive' | 'workspace';
  onSwitchToDrive?: () => void;
  onSwitchToWorkspace?: () => void;
  onClose: () => void;
  onOpenDoc: (docId: string) => void;
  onSelectOrg: (orgNodeId: string) => void;
  onCreateDoc: (docType: DocType) => void;
  onOpenExcelTemplates: () => void;
  onOpenBatchUpload: () => void;
  onToggleTheme: () => void;
  onToggleSidebar: () => void;
}

interface PaletteItem {
  id: string;
  group: '快捷操作' | '组织架构' | '文档直达';
  title: string;
  subtitle?: string;
  keywords: string;
  icon: React.ReactNode;
  badge?: string;
  action: () => void;
}

export function CommandPaletteModal({
  docs,
  currentUserId,
  orgNodes,
  theme,
  sidebarCollapsed,
  viewMode,
  onSwitchToDrive,
  onSwitchToWorkspace,
  onClose,
  onOpenDoc,
  onSelectOrg,
  onCreateDoc,
  onOpenExcelTemplates,
  onOpenBatchUpload,
  onToggleTheme,
  onToggleSidebar,
}: CommandPaletteModalProps) {
  const [query, setQuery] = useState('');
  const [activeIdx, setActiveIdx] = useState(0);
  const [globalDocs, setGlobalDocs] = useState<DocListItem[] | null>(null);
  const inputRef = useRef<HTMLInputElement | null>(null);
  const listRef = useRef<HTMLDivElement | null>(null);

  // Fetch ALL active docs (unfiltered by sidebar org/type filters) so Ctrl+K truly searches the whole workspace
  useEffect(() => {
    if (!currentUserId) return;
    let cancelled = false;
    void api
      .listDocs(currentUserId, { scope: 'active' })
      .then((res) => {
        if (!cancelled) setGlobalDocs(res.documents);
      })
      .catch(() => {
        // Fallback smoothly to sidebar docs prop
      });
    return () => {
      cancelled = true;
    };
  }, [currentUserId]);

  const effectiveDocs = globalDocs ?? docs;
  const orgOptions = useMemo(() => buildOrgPathOptions(orgNodes), [orgNodes]);

  const allItems = useMemo<PaletteItem[]>(() => {
    const viewSwitchActions: PaletteItem[] = [
      ...(onSwitchToDrive && viewMode !== 'drive'
        ? [
            {
              id: 'act-switch-drive',
              group: '快捷操作' as const,
              title: '切换至文件空间',
              subtitle: '管理组织目录、权限与拖拽上传 · Alt+1',
              keywords: '切换 文件空间 目录 网盘 drive alt+1',
              icon: <HardDrive size={15} style={{ color: '#2563EB' }} />,
              badge: 'Alt+1',
              action: onSwitchToDrive,
            },
          ]
        : []),
      ...(onSwitchToWorkspace && viewMode !== 'workspace'
        ? [
            {
              id: 'act-switch-workspace',
              group: '快捷操作' as const,
              title: '切换至文档编辑工作台',
              subtitle: '返回正在编辑的文档或进入协同编辑视图 · Alt+2',
              keywords: '切换 文档编辑 工作台 编辑器 workspace editor alt+2',
              icon: <FileText size={15} className="icon-doc" />,
              badge: 'Alt+2',
              action: onSwitchToWorkspace,
            },
          ]
        : []),
    ];

    const actions: PaletteItem[] = [
      ...viewSwitchActions,
      {
        id: 'act-new-doc',
        group: '快捷操作',
        title: '新建 Word 协同文档',
        subtitle: 'A4 高保真排版 · 实时大纲 · .docx 导出',
        keywords: '新建 word doc 文档 富文本',
        icon: <FileText size={15} className="icon-doc" />,
        action: () => onCreateDoc('doc'),
      },
      {
        id: 'act-new-sheet',
        group: '快捷操作',
        title: '新建 Excel 协同表格',
        subtitle: '独立公式 Web Worker · 5万格流畅协同',
        keywords: '新建 excel sheet 表格 公式',
        icon: <FileSpreadsheet size={15} className="icon-sheet" />,
        action: () => onCreateDoc('sheet'),
      },
      {
        id: 'act-excel-tpl',
        group: '快捷操作',
        title: '打开 Excel 开源模板库（10 套精选）',
        subtitle: '预算看板 / 甘特图 / OKR / CRM / OEE / 薪资表',
        keywords: '模板 excel template 预算 甘特图 okr crm',
        icon: <LayoutTemplate size={15} style={{ color: '#059669' }} />,
        action: onOpenExcelTemplates,
      },
      {
        id: 'act-new-slide',
        group: '快捷操作',
        title: '新建 PPT 演示文稿',
        subtitle: '元素级无冲突协同 · 磁吸对齐 · F5 全屏放映',
        keywords: '新建 ppt slide 幻灯片 演示',
        icon: <Presentation size={15} className="icon-slide" />,
        action: () => onCreateDoc('slide'),
      },
      {
        id: 'act-new-pdf',
        group: '快捷操作',
        title: '新建 / 上传 PDF 批注文档',
        subtitle: '虚拟连续滚动 · 文本划选批注 · 双模式导出',
        keywords: '新建 pdf 版式 批注',
        icon: <FileType2 size={15} className="icon-pdf" />,
        action: () => onCreateDoc('pdf'),
      },
      {
        id: 'act-batch-upload',
        group: '快捷操作',
        title: '批量上传多格式本地文件',
        subtitle: '一次拖拽导入 .docx / .xlsx / .pptx / .pdf',
        keywords: '批量 上传 导入 upload batch',
        icon: <UploadCloud size={15} style={{ color: '#2563EB' }} />,
        action: onOpenBatchUpload,
      },
      {
        id: 'act-toggle-sidebar',
        group: '快捷操作',
        title: sidebarCollapsed ? '展开左侧组织导航栏' : '收起左侧导航进入沉浸全屏编辑',
        subtitle: '快捷键 Ctrl+\\',
        keywords: '侧边栏 折叠 展开 全屏 沉浸 sidebar',
        icon: <PanelLeft size={15} style={{ color: '#64748B' }} />,
        action: onToggleSidebar,
      },
      {
        id: 'act-toggle-theme',
        group: '快捷操作',
        title: theme === 'dark' ? '切换为明亮浅色外观' : '切换为护眼深色外观',
        subtitle: '即时切换全局工作台主题',
        keywords: '深色 浅色 暗黑 主题 护眼 theme dark light',
        icon: theme === 'dark' ? <Sun size={15} style={{ color: '#F59E0B' }} /> : <Moon size={15} style={{ color: '#6366F1' }} />,
        action: onToggleTheme,
      },
    ];

    const orgItems: PaletteItem[] = orgOptions.map((opt) => ({
      id: `org-${opt.id}`,
      group: '组织架构',
      title: opt.label,
      subtitle: '切换到此组织目录查看下属文档',
      keywords: `组织 部门 小组 目录 ${opt.label}`,
      icon: <Building2 size={15} style={{ color: '#3B82F6' }} />,
      badge: '组织',
      action: () => onSelectOrg(opt.id),
    }));

    const docItems: PaletteItem[] = effectiveDocs.map((d) => ({
      id: `doc-${d.id}`,
      group: '文档直达',
      title: d.title,
      subtitle:
        d.orgPath && d.orgPath.length > 0
          ? `${d.orgPath.join(' / ')} · 第 ${d.latestVersionNo} 版`
          : `未归类文档 · 第 ${d.latestVersionNo} 版`,
      keywords: `${d.title} ${DOC_TYPE_SHORT_LABELS[d.docType]} ${(d.orgPath ?? []).join(' ')}`,
      icon:
        d.docType === 'doc' ? (
          <FileText size={15} className="icon-doc" />
        ) : d.docType === 'sheet' ? (
          <FileSpreadsheet size={15} className="icon-sheet" />
        ) : d.docType === 'slide' ? (
          <Presentation size={15} className="icon-slide" />
        ) : (
          <FileType2 size={15} className="icon-pdf" />
        ),
      badge: d.isStarred ? `★ ${DOC_TYPE_SHORT_LABELS[d.docType]}` : DOC_TYPE_SHORT_LABELS[d.docType],
      action: () => onOpenDoc(d.id),
    }));

    return [...docItems, ...orgItems, ...actions];
  }, [
    effectiveDocs,
    orgOptions,
    theme,
    sidebarCollapsed,
    viewMode,
    onSwitchToDrive,
    onSwitchToWorkspace,
    onCreateDoc,
    onOpenExcelTemplates,
    onOpenBatchUpload,
    onToggleSidebar,
    onToggleTheme,
    onSelectOrg,
    onOpenDoc,
  ]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) {
      // Show top 6 recent docs + top 4 org nodes + all quick actions cleanly
      const topDocs = allItems.filter((i) => i.group === '文档直达').slice(0, 6);
      const topOrgs = allItems.filter((i) => i.group === '组织架构').slice(0, 4);
      const acts = allItems.filter((i) => i.group === '快捷操作');
      return [...acts.slice(0, 4), ...topDocs, ...topOrgs, ...acts.slice(4)];
    }
    const tokens = q.split(/\s+/).filter(Boolean);
    return allItems
      .filter((item) => {
        const hay = `${item.title} ${item.subtitle ?? ''} ${item.keywords}`.toLowerCase();
        return tokens.every((tok) => hay.includes(tok));
      })
      .slice(0, 30);
  }, [allItems, query]);

  useEffect(() => {
    setActiveIdx(0);
  }, [query]);

  useEffect(() => {
    inputRef.current?.focus();
  }, []);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        setActiveIdx((prev) => (filtered.length > 0 ? (prev + 1) % filtered.length : 0));
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setActiveIdx((prev) =>
          filtered.length > 0 ? (prev - 1 + filtered.length) % filtered.length : 0,
        );
      } else if (e.key === 'Enter' && filtered[activeIdx]) {
        e.preventDefault();
        filtered[activeIdx].action();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown, { capture: true });
    return () => window.removeEventListener('keydown', onKeyDown, { capture: true });
  }, [filtered, activeIdx, onClose]);

  useEffect(() => {
    const activeEl = listRef.current?.querySelector(`[data-palette-idx="${activeIdx}"]`);
    activeEl?.scrollIntoView({ block: 'nearest' });
  }, [activeIdx]);

  return (
    <div className="modal-backdrop palette-backdrop" role="presentation" onClick={onClose}>
      <div
        className="command-palette-card"
        role="dialog"
        aria-modal="true"
        aria-label="全局命令面板"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="command-palette-input-row">
          <Search size={17} className="palette-search-icon" />
          <input
            ref={inputRef}
            type="text"
            placeholder="输入文档名、组织部门或命令（如：预算、软件组、深色、新建）..."
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          <kbd className="palette-kbd">ESC</kbd>
          <button type="button" className="icon-btn" onClick={onClose} aria-label="关闭">
            <X size={15} />
          </button>
        </div>

        <div className="command-palette-list" ref={listRef}>
          {filtered.length === 0 ? (
            <div className="palette-empty">未找到匹配「{query}」的文档、部门或操作</div>
          ) : (
            filtered.map((item, idx) => {
              const prevGroup = idx > 0 ? filtered[idx - 1].group : null;
              const showGroupHeader = item.group !== prevGroup;
              return (
                <div key={item.id}>
                  {showGroupHeader && <div className="palette-group-title">{item.group}</div>}
                  <button
                    type="button"
                    data-palette-idx={idx}
                    className={`palette-item ${idx === activeIdx ? 'active' : ''}`}
                    onMouseEnter={() => setActiveIdx(idx)}
                    onClick={() => {
                      item.action();
                      onClose();
                    }}
                  >
                    <span className="palette-item-icon">{item.icon}</span>
                    <div className="palette-item-text">
                      <div className="palette-item-title">{item.title}</div>
                      {item.subtitle && <div className="palette-item-sub">{item.subtitle}</div>}
                    </div>
                    {item.badge && (
                      <span className="palette-item-badge">
                        {item.badge.startsWith('★') && (
                          <Star size={10} fill="#F59E0B" color="#F59E0B" style={{ marginRight: 2 }} />
                        )}
                        {item.badge.replace(/^★\s*/, '')}
                      </span>
                    )}
                    {idx === activeIdx && <CornerDownLeft size={13} className="palette-enter-hint" />}
                  </button>
                </div>
              );
            })
          )}
        </div>

        <div className="command-palette-footer">
          <span>
            <kbd>↑</kbd> <kbd>↓</kbd> 切换选择
          </span>
          <span>
            <kbd>Enter</kbd> 立即直达
          </span>
          <span>
            <kbd>Ctrl+K</kbd> 随时呼出全局指挥台
          </span>
        </div>
      </div>
    </div>
  );
}
