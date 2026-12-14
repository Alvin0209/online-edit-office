import { useCallback, useEffect, useRef, useState } from 'react';
import type { DocType, ExcelTemplateMeta } from '@online-office/shared-schema';
import {
  Copy,
  FileSpreadsheet,
  FileText,
  FileType2,
  FolderOpen,
  LayoutTemplate,
  Pencil,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  Search,
  ShieldCheck,
  Star,
  Trash2,
  UploadCloud,
} from 'lucide-react';
import { type DocListItem, type OpenDocResponse, type WorkspaceUser, api } from './api';
import { type BatchCreatedDoc, BatchUploadModal } from './components/BatchUploadModal';
import { CollaborativeWorkspace } from './components/CollaborativeWorkspace';
import { ConfirmModal } from './components/ConfirmModal';
import { CreateDocModal } from './components/CreateDocModal';
import { ExcelTemplatesModal } from './components/ExcelTemplatesModal';
import { DOC_TYPE_LABELS, DOC_TYPE_SHORT_LABELS, ROLE_LABELS } from './i18n';

type FilterTab = 'all' | 'starred' | DocType;

export function App() {
  const [users, setUsers] = useState<WorkspaceUser[]>([]);
  const [currentUserId, setCurrentUserId] = useState<string>(
    () => localStorage.getItem('office_demo_user') ?? '11111111-1111-4111-8111-111111111111',
  );
  const [scope, setScope] = useState<'active' | 'trash'>('active');
  const [filterTab, setFilterTab] = useState<FilterTab>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [docs, setDocs] = useState<DocListItem[]>([]);
  const [selectedDocId, setSelectedDocId] = useState<string | null>(null);
  const [activeSession, setActiveSession] = useState<OpenDocResponse | null>(null);
  const [globalBanner, setGlobalBanner] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);

  // Modals
  const [createModalType, setCreateModalType] = useState<DocType | null>(null);
  const [batchModalOpen, setBatchModalOpen] = useState(false);
  const [excelTemplatesOpen, setExcelTemplatesOpen] = useState(false);
  const [creating, setCreating] = useState(false);
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [confirmTarget, setConfirmTarget] = useState<{
    mode: 'soft_delete' | 'permanent_delete';
    doc: DocListItem;
  } | null>(null);
  const [confirmBusy, setConfirmBusy] = useState(false);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  // Global app-level shortcuts (Ctrl+Alt+N new suite, Ctrl+Shift+F focus search)
  useEffect(() => {
    const onAppKeyDown = (e: KeyboardEvent) => {
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) return;
      const key = e.key.toLowerCase();
      if (e.altKey && !e.shiftKey && key === 'n') {
        e.preventDefault();
        setCreateModalType('doc');
      } else if (e.altKey && !e.shiftKey && key === 'u') {
        e.preventDefault();
        setBatchModalOpen(true);
      } else if (e.shiftKey && !e.altKey && key === 'f') {
        e.preventDefault();
        searchInputRef.current?.focus();
        searchInputRef.current?.select();
      }
    };
    window.addEventListener('keydown', onAppKeyDown);
    return () => window.removeEventListener('keydown', onAppKeyDown);
  }, []);

  const loadDocs = useCallback(
    async (
      uid: string,
      opts?: { scope?: 'active' | 'trash'; filter?: FilterTab; q?: string },
    ) => {
      const targetScope = opts?.scope ?? scope;
      const targetFilter = opts?.filter ?? filterTab;
      const targetQuery = opts?.q ?? searchQuery;
      const res = await api.listDocs(uid, {
        scope: targetScope,
        docType:
          targetFilter !== 'all' && targetFilter !== 'starred' ? targetFilter : 'all',
        starred: targetFilter === 'starred',
        q: targetQuery,
      });
      setDocs(res.documents);
      return res.documents;
    },
    [scope, filterTab, searchQuery],
  );

  const openDocument = useCallback(async (uid: string, docId: string) => {
    setLoading(true);
    try {
      const session = await api.openDoc(uid, docId);
      setActiveSession(session);
      setSelectedDocId(docId);
    } catch (err) {
      setGlobalBanner(`打开文档失败：${(err as Error).message}`);
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    api
      .listUsers()
      .then((res) => setUsers(res.users))
      .catch((err) => setGlobalBanner(`无法连接后端服务：${(err as Error).message}`));
  }, []);

  useEffect(() => {
    localStorage.setItem('office_demo_user', currentUserId);
    const timer = setTimeout(() => {
      loadDocs(currentUserId, { scope, filter: filterTab, q: searchQuery })
        .then((list) => {
          if (scope === 'trash') {
            return;
          }
          if (selectedDocId && list.some((d) => d.id === selectedDocId)) {
            if (activeSession?.user.id !== currentUserId || activeSession?.document.id !== selectedDocId) {
              void openDocument(currentUserId, selectedDocId);
            }
          } else if (list.length > 0 && !activeSession) {
            void openDocument(currentUserId, list[0].id);
          } else if (list.length === 0 && filterTab === 'all' && !searchQuery) {
            setActiveSession(null);
            setSelectedDocId(null);
          }
        })
        .catch((err) => setGlobalBanner(`加载文档列表失败：${(err as Error).message}`));
    }, 120);
    return () => clearTimeout(timer);
  }, [currentUserId, scope, filterTab, searchQuery]);

  const handleCreateSubmit = async (payload: {
    title: string;
    docType: DocType;
    fileName?: string;
    fileBase64?: string;
    templateId?: string;
  }) => {
    setCreating(true);
    try {
      const created = await api.createDoc(currentUserId, payload);
      setCreateModalType(null);
      setExcelTemplatesOpen(false);
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      await loadDocs(currentUserId, { scope: 'active', filter: 'all', q: '' });
      await openDocument(currentUserId, created.id);
      setGlobalBanner(
        created.importSummary
          ? `已创建${DOC_TYPE_LABELS[created.docType]}「${created.title}」（${created.importSummary}）`
          : `已创建${DOC_TYPE_LABELS[created.docType]}「${created.title}」`,
      );
    } catch (err) {
      setGlobalBanner(`创建失败：${(err as Error).message}`);
    } finally {
      setCreating(false);
    }
  };

  const handleCreateFromExcelTemplate = async (
    tpl: ExcelTemplateMeta,
    customTitle: string,
  ) => {
    await handleCreateSubmit({
      title: customTitle || tpl.name,
      docType: 'sheet',
      templateId: tpl.id,
    });
  };

  const handleBatchComplete = useCallback(
    async (createdDocs: BatchCreatedDoc[]) => {
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      await loadDocs(currentUserId, { scope: 'active', filter: 'all', q: '' });
      setGlobalBanner(
        `批量上传完成：已成功导入 ${createdDocs.length} 份办公文档（${createdDocs
          .slice(0, 3)
          .map((d) => `「${d.title}」`)
          .join('、')}${createdDocs.length > 3 ? ' 等' : ''}）`,
      );
    },
    [currentUserId, loadDocs],
  );

  const handleSidebarRenameCommit = async (docId: string) => {
    const trimmed = renameDraft.trim();
    setRenamingId(null);
    if (!trimmed) return;
    await api.updateDoc(currentUserId, docId, { title: trimmed });
    await loadDocs(currentUserId);
    if (selectedDocId === docId) {
      await openDocument(currentUserId, docId);
    }
  };

  const handleSidebarStar = async (doc: DocListItem) => {
    await api.updateDoc(currentUserId, doc.id, { isStarred: !doc.isStarred });
    await loadDocs(currentUserId);
  };

  const handleSidebarDuplicate = async (doc: DocListItem) => {
    const copy = await api.duplicateDoc(currentUserId, doc.id);
    await loadDocs(currentUserId);
    await openDocument(currentUserId, copy.id);
    setGlobalBanner(`已复制生成「${copy.title}」`);
  };

  const handleRecoverDoc = async (doc: DocListItem) => {
    await api.recoverDoc(currentUserId, doc.id);
    await loadDocs(currentUserId, { scope: 'trash' });
    setGlobalBanner(`已从回收站恢复「${doc.title}」`);
  };

  const handleConfirmAction = async () => {
    if (!confirmTarget) return;
    setConfirmBusy(true);
    try {
      const { mode, doc } = confirmTarget;
      if (mode === 'soft_delete') {
        await api.deleteDoc(currentUserId, doc.id);
        setGlobalBanner(`「${doc.title}」已移入回收站`);
        if (selectedDocId === doc.id) {
          setActiveSession(null);
          setSelectedDocId(null);
        }
      } else {
        await api.permanentDeleteDoc(currentUserId, doc.id);
        setGlobalBanner(`已彻底删除「${doc.title}」`);
      }
      setConfirmTarget(null);
      await loadDocs(currentUserId);
    } catch (err) {
      setGlobalBanner(`操作失败：${(err as Error).message}`);
    } finally {
      setConfirmBusy(false);
    }
  };

  const handleEpochReload = useCallback(
    (msg: string) => {
      setGlobalBanner(msg);
      if (selectedDocId) {
        void loadDocs(currentUserId);
        void openDocument(currentUserId, selectedDocId);
      }
    },
    [currentUserId, selectedDocId, loadDocs, openDocument],
  );

  const handleDocDeletedFromEditor = useCallback(
    (deletedId: string) => {
      setGlobalBanner('文档已移入回收站，可在左侧回收站随时恢复。');
      if (selectedDocId === deletedId) {
        setActiveSession(null);
        setSelectedDocId(null);
      }
      void loadDocs(currentUserId);
    },
    [currentUserId, selectedDocId, loadDocs],
  );

  const handleDocMetaChanged = useCallback(() => {
    void loadDocs(currentUserId);
  }, [loadDocs, currentUserId]);

  const handleDocDuplicated = useCallback(
    (newId: string) => {
      void loadDocs(currentUserId);
      void openDocument(currentUserId, newId);
    },
    [loadDocs, openDocument, currentUserId],
  );

  const renderDocIcon = (type: DocType) => {
    if (type === 'doc') return <FileText size={15} className="icon-doc" />;
    if (type === 'sheet') return <FileSpreadsheet size={15} className="icon-sheet" />;
    if (type === 'slide') return <Presentation size={15} className="icon-slide" />;
    return <FileType2 size={15} className="icon-pdf" />;
  };

  return (
    <div className="app-shell">
      {/* 左侧全家桶文档导航栏 */}
      <aside className="sidebar">
        <div className="brand-header">
          <div className="brand-logo">
            <ShieldCheck size={20} />
            <span>云协办公</span>
          </div>
          <span className="license-pill">纯宽松协议</span>
        </div>

        <div className="user-switcher">
          <label>切换演示协作者身份（多标签可测多人协同）</label>
          <select
            value={currentUserId}
            onChange={(e) => setCurrentUserId(e.target.value)}
          >
            {users.map((u) => (
              <option key={u.id} value={u.id}>
                {u.name}
              </option>
            ))}
          </select>
        </div>

        {/* 新建全家桶入口 + 外部批量上传入口 + 快捷四按钮 */}
        <div className="sidebar-create-block">
          <div className="sidebar-primary-actions">
            <button
              className="btn btn-primary"
              onClick={() => setCreateModalType('doc')}
              title="新建 Word / Excel / PPT / PDF（Ctrl+Alt+N）"
            >
              <Plus size={15} />
              新建全家桶
            </button>
            <button
              className="btn btn-upload-batch"
              onClick={() => setBatchModalOpen(true)}
              title="批量上传 Word / Excel / PPT / PDF（Ctrl+Alt+U）"
            >
              <UploadCloud size={15} />
              批量上传
            </button>
          </div>
          <div className="quick-suite-row">
            <button title="新建 Word 文档" onClick={() => setCreateModalType('doc')}>
              <FileText size={14} className="icon-doc" /> Word
            </button>
            <button title="新建 Excel 表格" onClick={() => setCreateModalType('sheet')}>
              <FileSpreadsheet size={14} className="icon-sheet" /> Excel
            </button>
            <button title="新建 PPT 演示" onClick={() => setCreateModalType('slide')}>
              <Presentation size={14} className="icon-slide" /> PPT
            </button>
            <button title="新建 PDF 文档" onClick={() => setCreateModalType('pdf')}>
              <FileType2 size={14} className="icon-pdf" /> PDF
            </button>
          </div>
          <button
            className="btn-excel-templates-sidebar"
            onClick={() => setExcelTemplatesOpen(true)}
            title="浏览 10 套开源企业级带公式 Excel 模板"
          >
            <LayoutTemplate size={14} /> Excel 开源模板库（10 套）
          </button>
        </div>

        {/* 空间切换：文档列表 vs 回收站 */}
        <div className="scope-switch">
          <button
            className={scope === 'active' ? 'active' : ''}
            onClick={() => setScope('active')}
          >
            <FolderOpen size={14} /> 全部文档
          </button>
          <button
            className={scope === 'trash' ? 'active' : ''}
            onClick={() => setScope('trash')}
          >
            <Trash2 size={14} /> 回收站
          </button>
        </div>

        {/* 搜索框 */}
        <div className="sidebar-search">
          <Search size={14} />
          <input
            ref={searchInputRef}
            type="text"
            placeholder={scope === 'trash' ? '搜索回收站文档...' : '搜索文档标题（Ctrl+Shift+F）...'}
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
          />
        </div>

        {/* 分类筛选胶囊 */}
        {scope === 'active' && (
          <div className="filter-pills">
            {(
              [
                ['all', '全部'],
                ['starred', '收藏'],
                ['doc', 'Word'],
                ['sheet', 'Excel'],
                ['slide', 'PPT'],
                ['pdf', 'PDF'],
              ] as Array<[FilterTab, string]>
            ).map(([key, label]) => (
              <button
                key={key}
                className={filterTab === key ? 'active' : ''}
                onClick={() => setFilterTab(key)}
              >
                {label}
              </button>
            ))}
          </div>
        )}

        <div className="doc-list-header">
          <span>
            {scope === 'trash' ? `回收站（${docs.length}）` : `文档列表（${docs.length}）`}
          </span>
          <button
            className="icon-btn"
            title="刷新列表"
            onClick={() => void loadDocs(currentUserId)}
          >
            <RefreshCw size={14} />
          </button>
        </div>

        <div className="doc-list">
          {docs.map((d) => {
            const canManage = d.role === 'owner' || d.role === 'editor';
            return (
              <div
                key={d.id}
                className={`doc-item ${selectedDocId === d.id && scope === 'active' ? 'selected' : ''}`}
                onClick={() => {
                  if (scope === 'active' && renamingId !== d.id) {
                    void openDocument(currentUserId, d.id);
                  }
                }}
              >
                <div className="doc-item-top-row">
                  <div className="doc-item-title">
                    {renderDocIcon(d.docType)}
                    {renamingId === d.id ? (
                      <input
                        className="inline-rename-input"
                        autoFocus
                        value={renameDraft}
                        onClick={(e) => e.stopPropagation()}
                        onChange={(e) => setRenameDraft(e.target.value)}
                        onBlur={() => void handleSidebarRenameCommit(d.id)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') void handleSidebarRenameCommit(d.id);
                          if (e.key === 'Escape') setRenamingId(null);
                        }}
                      />
                    ) : (
                      <span className="truncate-title" title={d.title}>
                        {d.title}
                      </span>
                    )}
                  </div>

                  {/* 悬浮快捷操作 */}
                  <div className="doc-item-actions" onClick={(e) => e.stopPropagation()}>
                    {scope === 'active' ? (
                      <>
                        {canManage && (
                          <button
                            className={`mini-icon-btn ${d.isStarred ? 'starred' : ''}`}
                            title={d.isStarred ? '取消收藏' : '星标收藏'}
                            onClick={() => void handleSidebarStar(d)}
                          >
                            <Star size={12} fill={d.isStarred ? '#F59E0B' : 'none'} />
                          </button>
                        )}
                        {canManage && (
                          <button
                            className="mini-icon-btn"
                            title="重命名"
                            onClick={() => {
                              setRenamingId(d.id);
                              setRenameDraft(d.title);
                            }}
                          >
                            <Pencil size={12} />
                          </button>
                        )}
                        <button
                          className="mini-icon-btn"
                          title="复制副本"
                          onClick={() => void handleSidebarDuplicate(d)}
                        >
                          <Copy size={12} />
                        </button>
                        {canManage && (
                          <button
                            className="mini-icon-btn danger"
                            title="移入回收站"
                            onClick={() =>
                              setConfirmTarget({ mode: 'soft_delete', doc: d })
                            }
                          >
                            <Trash2 size={12} />
                          </button>
                        )}
                      </>
                    ) : (
                      <>
                        {canManage && (
                          <button
                            className="mini-icon-btn recover"
                            title="恢复文档"
                            onClick={() => void handleRecoverDoc(d)}
                          >
                            <RotateCcw size={12} />
                          </button>
                        )}
                        {d.role === 'owner' && (
                          <button
                            className="mini-icon-btn danger"
                            title="彻底删除"
                            onClick={() =>
                              setConfirmTarget({ mode: 'permanent_delete', doc: d })
                            }
                          >
                            <Trash2 size={12} />
                          </button>
                        )}
                      </>
                    )}
                  </div>
                </div>

                <div className="doc-item-meta">
                  <span className="meta-left-tags">
                    <span className={`mini-type type-${d.docType}`}>
                      {DOC_TYPE_SHORT_LABELS[d.docType]}
                    </span>
                    <span className={`mini-role role-${d.role}`}>
                      {ROLE_LABELS[d.role]}
                    </span>
                  </span>
                  <span>
                    第 {d.docEpoch} 纪元 · 第 {d.latestVersionNo} 版
                  </span>
                </div>
              </div>
            );
          })}
          {docs.length === 0 && (
            <div className="empty-hint">
              {scope === 'trash' ? '回收站为空' : '暂无匹配文件，点击上方按钮新建'}
            </div>
          )}
        </div>
      </aside>

      {/* 主工作区 */}
      <main className="main-stage">
        {globalBanner && (
          <div className="global-banner">
            <span>{globalBanner}</span>
            <button className="btn-link" onClick={() => setGlobalBanner(null)}>
              知道了
            </button>
          </div>
        )}

        {activeSession ? (
          <CollaborativeWorkspace
            key={`${activeSession.document.id}:${activeSession.document.docEpoch}:${activeSession.document.baseAssetId ?? ''}:${activeSession.user.id}`}
            session={activeSession}
            onEpochReloadRequired={handleEpochReload}
            onDocMetaChanged={handleDocMetaChanged}
            onDocDeleted={handleDocDeletedFromEditor}
            onDocDuplicated={handleDocDuplicated}
            onOpenExcelTemplates={() => setExcelTemplatesOpen(true)}
          />
        ) : (
          <div className="empty-stage">
            <h2>{loading ? '正在建立协同会话...' : '选择一个文件，或新建办公全家桶开始多人协同'}</h2>
            <p className="muted-text">
              已全面支持「Word 文档、Excel 表格、PPT 演示、PDF 文档」四大协同引擎，全部基于纯宽松开源协议构建。
            </p>
            <div className="empty-suite-actions">
              <button className="btn btn-primary" onClick={() => setCreateModalType('doc')}>
                <FileText size={16} /> 新建 Word 文档
              </button>
              <button className="btn btn-ghost" onClick={() => setCreateModalType('sheet')}>
                <FileSpreadsheet size={16} /> 新建 Excel 表格
              </button>
              <button className="btn btn-ghost" onClick={() => setCreateModalType('slide')}>
                <Presentation size={16} /> 新建 PPT 演示
              </button>
              <button className="btn btn-ghost" onClick={() => setCreateModalType('pdf')}>
                <FileType2 size={16} /> 新建 PDF 文档
              </button>
              <button className="btn btn-ghost" onClick={() => setBatchModalOpen(true)}>
                <UploadCloud size={16} /> 批量上传本地文件
              </button>
            </div>
          </div>
        )}
      </main>

      {createModalType && (
        <CreateDocModal
          initialType={createModalType}
          creating={creating}
          onClose={() => setCreateModalType(null)}
          onOpenExcelTemplates={() => setExcelTemplatesOpen(true)}
          onCreate={handleCreateSubmit}
        />
      )}

      {excelTemplatesOpen && (
        <ExcelTemplatesModal
          creating={creating}
          onClose={() => setExcelTemplatesOpen(false)}
          onSelectTemplate={handleCreateFromExcelTemplate}
        />
      )}

      {batchModalOpen && (
        <BatchUploadModal
          userId={currentUserId}
          onClose={() => setBatchModalOpen(false)}
          onBatchComplete={handleBatchComplete}
          onOpenDoc={(docId) => void openDocument(currentUserId, docId)}
        />
      )}

      {confirmTarget && (
        <ConfirmModal
          title={confirmTarget.mode === 'soft_delete' ? '确认移入回收站' : '确认彻底删除'}
          description={
            confirmTarget.mode === 'soft_delete'
              ? `确定要将「${confirmTarget.doc.title}」移入回收站吗？移入后可在回收站中恢复。`
              : `确定要彻底删除「${confirmTarget.doc.title}」吗？该操作会清除所有历史快照且不可恢复！`
          }
          confirmLabel={confirmTarget.mode === 'soft_delete' ? '移入回收站' : '确认彻底删除'}
          danger
          busy={confirmBusy}
          onCancel={() => setConfirmTarget(null)}
          onConfirm={() => void handleConfirmAction()}
        />
      )}
    </div>
  );
}
