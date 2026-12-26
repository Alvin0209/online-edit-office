import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { DocType } from '@online-office/shared-schema';
import {
  Command,
  FileSpreadsheet,
  FileText,
  FileType2,
  HardDrive,
  Moon,
  PanelLeftClose,
  PanelLeftOpen,
  Presentation,
  RotateCcw,
  Search,
  ShieldCheck,
  Sparkles,
  Sun,
} from 'lucide-react';
import type { WorkspaceUser } from '../api';
import { IS_DEMO_MODE } from '../demo/localDemoBackend';

export interface ActiveEditorSummary {
  id: string;
  title: string;
  docType: DocType;
}

export interface UnifiedTopbarProps {
  viewMode: 'drive' | 'workspace';
  sidebarCollapsed: boolean;
  onToggleSidebar: () => void;
  onSelectMode: (mode: 'drive' | 'workspace') => void;
  activeEditorDoc: ActiveEditorSummary | null;
  users: WorkspaceUser[];
  currentUserId: string;
  onSwitchUser: (userId: string) => void;
  theme: 'light' | 'dark';
  onToggleTheme: () => void;
  onOpenCommandPalette: () => void;
  onResetDemo?: () => Promise<void>;
  onWorkspacePortalRef: (el: HTMLDivElement | null) => void;
}

function renderWorkspaceTabIcon(docType?: DocType) {
  if (docType === 'sheet') return <FileSpreadsheet size={14} className="shell-tab-doc-icon sheet" />;
  if (docType === 'slide') return <Presentation size={14} className="shell-tab-doc-icon slide" />;
  if (docType === 'pdf') return <FileType2 size={14} className="shell-tab-doc-icon pdf" />;
  return <FileText size={14} className="shell-tab-doc-icon doc" />;
}

export function UnifiedTopbar({
  viewMode,
  sidebarCollapsed,
  onToggleSidebar,
  onSelectMode,
  activeEditorDoc,
  users,
  currentUserId,
  onSwitchUser,
  theme,
  onToggleTheme,
  onOpenCommandPalette,
  onResetDemo,
  onWorkspacePortalRef,
}: UnifiedTopbarProps) {
  const switcherRef = useRef<HTMLDivElement | null>(null);
  const driveTabRef = useRef<HTMLButtonElement | null>(null);
  const workspaceTabRef = useRef<HTMLButtonElement | null>(null);

  const [thumbPos, setThumbPos] = useState<{ left: number; width: number }>({ left: 0, width: 0 });
  const [thumbReady, setThumbReady] = useState(false);
  const [resettingDemo, setResettingDemo] = useState(false);
  const firstMeasuredRef = useRef(false);

  const measureThumb = useCallback(() => {
    const activeBtn = viewMode === 'drive' ? driveTabRef.current : workspaceTabRef.current;
    if (!activeBtn) return;
    const nextLeft = activeBtn.offsetLeft;
    const nextWidth = activeBtn.offsetWidth;
    if (nextWidth <= 0) return;

    setThumbPos((prev) =>
      prev.left === nextLeft && prev.width === nextWidth
        ? prev
        : { left: nextLeft, width: nextWidth },
    );
  }, [viewMode]);

  useLayoutEffect(() => {
    measureThumb();

    let raf1: number | null = null;
    let raf2: number | null = null;
    const armThumbTransition = () => {
      raf1 = window.requestAnimationFrame(() => {
        raf2 = window.requestAnimationFrame(() => {
          setThumbReady(true);
        });
      });
    };

    if (!firstMeasuredRef.current) {
      const activeBtn = viewMode === 'drive' ? driveTabRef.current : workspaceTabRef.current;
      if (activeBtn && activeBtn.offsetWidth > 0) {
        firstMeasuredRef.current = true;
        armThumbTransition();
      }
    }

    const container = switcherRef.current;
    const driveBtn = driveTabRef.current;
    const workspaceBtn = workspaceTabRef.current;
    let observer: ResizeObserver | null = null;

    if (typeof ResizeObserver !== 'undefined') {
      observer = new ResizeObserver(() => {
        measureThumb();
        if (!firstMeasuredRef.current) {
          const target = viewMode === 'drive' ? driveTabRef.current : workspaceTabRef.current;
          if (target && target.offsetWidth > 0) {
            firstMeasuredRef.current = true;
            armThumbTransition();
          }
        }
      });
      if (container) observer.observe(container);
      if (driveBtn) observer.observe(driveBtn);
      if (workspaceBtn) observer.observe(workspaceBtn);
    }

    return () => {
      if (raf1 !== null) window.cancelAnimationFrame(raf1);
      if (raf2 !== null) window.cancelAnimationFrame(raf2);
      observer?.disconnect();
    };
  }, [measureThumb, viewMode, activeEditorDoc?.id, activeEditorDoc?.docType]);

  // Re-measure once web fonts finish loading so pill width always matches text metrics
  useEffect(() => {
    let active = true;
    const fonts = (document as Document & { fonts?: { ready?: Promise<unknown> } }).fonts;
    if (fonts?.ready) {
      void fonts.ready.then(() => {
        if (active) measureThumb();
      });
    }
    return () => {
      active = false;
    };
  }, [measureThumb]);

  const handleSwitcherKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
      e.preventDefault();
      const nextMode = viewMode === 'drive' ? 'workspace' : 'drive';
      onSelectMode(nextMode);
      const nextEl = nextMode === 'drive' ? driveTabRef.current : workspaceTabRef.current;
      nextEl?.focus();
    }
  };

  const handleResetDemoClick = async () => {
    if (!onResetDemo || resettingDemo) return;
    setResettingDemo(true);
    try {
      await onResetDemo();
    } finally {
      setResettingDemo(false);
    }
  };

  const currentUser = users.find((u) => u.id === currentUserId);

  return (
    <header className="shell-topbar" data-view-mode={viewMode}>
      {/* Left Permanent Anchor */}
      <div className="shell-topbar-left">
        <button
          type="button"
          className="shell-icon-btn"
          onClick={onToggleSidebar}
          title="展开/收起左侧导航栏（Ctrl+\）"
          aria-label={sidebarCollapsed ? '展开左侧导航栏' : '收起左侧导航栏'}
          aria-expanded={!sidebarCollapsed}
        >
          {sidebarCollapsed ? <PanelLeftOpen size={16} /> : <PanelLeftClose size={16} />}
        </button>

        <div className="shell-brand">
          <span className="shell-brand-badge" aria-hidden="true">
            <ShieldCheck size={16} />
          </span>
          <span className="shell-brand-name">云协办公</span>
        </div>

        <div
          ref={switcherRef}
          className="shell-mode-switcher"
          role="tablist"
          aria-label="工作台视图切换"
          onKeyDown={handleSwitcherKeyDown}
        >
          <span
            className={`shell-mode-thumb ${thumbReady ? 'animated' : ''}`}
            style={{
              transform: `translate3d(${thumbPos.left}px, 0, 0)`,
              width: thumbPos.width,
              opacity: thumbPos.width > 0 ? 1 : 0,
            }}
            aria-hidden="true"
          />

          <button
            ref={driveTabRef}
            id="mode-tab-drive"
            type="button"
            role="tab"
            aria-selected={viewMode === 'drive'}
            tabIndex={viewMode === 'drive' ? 0 : -1}
            className={`shell-mode-tab ${viewMode === 'drive' ? 'active' : ''}`}
            title="文件空间：管理组织目录、权限与拖拽上传（Alt+1）"
            onClick={() => onSelectMode('drive')}
          >
            <HardDrive size={14} />
            <span>文件空间</span>
          </button>

          <button
            ref={workspaceTabRef}
            id="mode-tab-workspace"
            type="button"
            role="tab"
            aria-selected={viewMode === 'workspace'}
            tabIndex={viewMode === 'workspace' ? 0 : -1}
            className={`shell-mode-tab ${viewMode === 'workspace' ? 'active' : ''}`}
            title={
              activeEditorDoc
                ? `返回正在编辑的「${activeEditorDoc.title}」（Alt+2）`
                : '进入文档编辑工作台（Alt+2）'
            }
            onClick={() => onSelectMode('workspace')}
          >
            {renderWorkspaceTabIcon(activeEditorDoc?.docType)}
            <span>文档编辑</span>
            {viewMode === 'drive' && activeEditorDoc && (
              <span
                className="shell-mode-live-dot"
                data-doc-type={activeEditorDoc.docType}
                aria-hidden="true"
              />
            )}
          </button>
        </div>
      </div>

      {/* Center Contextual Zone */}
      <div className="shell-topbar-center">
        <div
          ref={onWorkspacePortalRef}
          className="shell-topbar-workspace-host"
          hidden={viewMode !== 'workspace' || !activeEditorDoc}
        />

        {viewMode === 'drive' && (
          <button
            type="button"
            className="shell-spotlight-btn"
            onClick={onOpenCommandPalette}
            title="全局极速搜索与命令面板（Ctrl+K）"
          >
            <Search size={14} />
            <span>搜索文档、组织或命令...</span>
            <kbd>⌘K</kbd>
          </button>
        )}

        {viewMode === 'workspace' && !activeEditorDoc && (
          <div className="shell-topbar-empty-hint">
            <Sparkles size={13} />
            <span>选择文档或新建办公全家桶开始实时协同</span>
          </div>
        )}
      </div>

      {/* Right Permanent Utilities */}
      <div className="shell-topbar-right">
        {viewMode === 'workspace' && (
          <button
            type="button"
            className="shell-icon-btn"
            onClick={onOpenCommandPalette}
            title="全局极速搜索与命令面板（Ctrl+K）"
            aria-label="全局极速搜索与命令面板"
          >
            <Command size={15} />
          </button>
        )}

        {IS_DEMO_MODE && onResetDemo && (
          <button
            type="button"
            className="shell-demo-pill"
            disabled={resettingDemo}
            onClick={() => void handleResetDemoClick()}
            title="重置在线演示空间、目录结构与预置示例文档"
          >
            <RotateCcw size={12} className={resettingDemo ? 'spin-icon' : undefined} />
            <span>在线演示 · 重置</span>
          </button>
        )}

        <div
          className="shell-user-select-wrap"
          title="切换协作者身份以体验不同组织与目录权限"
        >
          <span
            className="shell-user-dot"
            style={{ backgroundColor: currentUser?.avatar_color ?? '#2563EB' }}
            aria-hidden="true"
          />
          <select
            aria-label="切换协作者身份"
            value={currentUserId}
            onChange={(e) => onSwitchUser(e.target.value)}
          >
            {users.length === 0 ? (
              <option value={currentUserId}>加载协作者…</option>
            ) : (
              users.map((u) => (
                <option key={u.id} value={u.id}>
                  {u.name}
                </option>
              ))
            )}
          </select>
        </div>

        <button
          type="button"
          className="shell-icon-btn"
          onClick={onToggleTheme}
          title={theme === 'dark' ? '切换浅色外观' : '切换护眼深色外观'}
          aria-label={theme === 'dark' ? '切换浅色外观' : '切换深色外观'}
        >
          {theme === 'dark' ? <Sun size={16} /> : <Moon size={16} />}
        </button>
      </div>
    </header>
  );
}
