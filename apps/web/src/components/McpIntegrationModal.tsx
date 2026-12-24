import { useEffect, useMemo, useState } from 'react';
import type { OrgNodeDto } from '@online-office/shared-schema';
import {
  Check,
  Copy,
  FolderLock,
  KeyRound,
  Loader2,
  Lock,
  Plug,
  Plus,
  RefreshCw,
  ScrollText,
  ShieldAlert,
  ShieldCheck,
  Sparkles,
  Trash2,
  Wrench,
} from 'lucide-react';
import {
  type McpAuditLogItem,
  type McpCreateTokenResponse,
  type McpTokenItem,
  type McpToolsCatalogResponse,
  api,
} from '../api';
import { ModalShell } from './ModalShell';

interface McpIntegrationModalProps {
  userId: string;
  userName: string;
  onClose: () => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

const SCOPE_LABELS: Record<string, { label: string; desc: string; minRole: string }> = {
  read: {
    label: '只读检索',
    desc: '自检权限、读组织树、搜文档、读实时 Word/Excel/PPT/PDF 与评论',
    minRole: '只读',
  },
  'comment:write': {
    label: '评论与 PDF 批注',
    desc: '发表/回复/解决协同评论，添加 PDF 高亮与审阅便利贴',
    minRole: '评论者',
  },
  'sheet:write': {
    label: 'Excel 表格读写',
    desc: 'A1 写值/活公式、样式美化、嵌入式图表、条件格式、汇总新表',
    minRole: '编辑者',
  },
  'doc:write': {
    label: '文档/演示写与快照',
    desc: 'Word 批量块/表格编辑、PPT 增删改页、新建/重命名/移动文档与打快照',
    minRole: '编辑者',
  },
  'org:write': {
    label: '组织目录管理',
    desc: '在授权目录子树内新建、重命名、移动或删除部门/小组目录',
    minRole: '编辑者',
  },
  'preview:sign': {
    label: '水印预览签票',
    desc: '签发防篡改防下载的 URL iframe 预览链接',
    minRole: '编辑者',
  },
  admin: {
    label: '管理员 (所有者专属)',
    desc: '含协作者 ACL 授权/撤权与 Epoch 安全版本回滚',
    minRole: '所有者',
  },
};

const ROLE_LABELS: Record<string, string> = {
  owner: '所有者 (Owner)',
  editor: '编辑者 (Editor)',
  commenter: '评论者 (Commenter)',
  viewer: '只读成员 (Viewer)',
  none: '未授权成员',
};

const CATEGORY_LABELS: Record<string, string> = {
  workspace: '权限自检与组织治理',
  sheet: 'Excel 表格深度操控',
  suite: 'Word / PPT / PDF / 评论协同',
  snapshot_preview: '快照回滚与安全预览',
};

export function McpIntegrationModal({
  userId,
  userName,
  onClose,
  onNotify,
}: McpIntegrationModalProps) {
  const [tab, setTab] = useState<'tokens' | 'connect' | 'audit'>('tokens');
  const [tokens, setTokens] = useState<McpTokenItem[]>([]);
  const [auditLogs, setAuditLogs] = useState<McpAuditLogItem[]>([]);
  const [catalog, setCatalog] = useState<McpToolsCatalogResponse | null>(null);
  const [orgNodes, setOrgNodes] = useState<OrgNodeDto[]>([]);
  const [loading, setLoading] = useState(true);
  const [creating, setCreating] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const [newName, setNewName] = useState('');
  const [selectedScopes, setSelectedScopes] = useState<string[]>(['read']);
  const [selectedOrgIds, setSelectedOrgIds] = useState<string[]>([]);
  const [expiresInDays, setExpiresInDays] = useState<string>('90');
  const [justCreated, setJustCreated] = useState<McpCreateTokenResponse | null>(null);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const originUrl =
    typeof window !== 'undefined' ? window.location.origin : 'http://localhost:4120';
  const mcpHttpUrl = `${originUrl}/mcp`;

  const allowedScopeSet = useMemo(
    () => new Set(catalog?.userProfile?.allowedScopes ?? ['read']),
    [catalog],
  );

  const orgNameMap = useMemo(() => {
    const byId = new Map(orgNodes.map((n) => [n.id, n]));
    const fullPath = (id: string, depth = 0): string => {
      const node = byId.get(id);
      if (!node || depth > 8) return id.slice(0, 8);
      return node.parentId ? `${fullPath(node.parentId, depth + 1)} / ${node.name}` : node.name;
    };
    const out = new Map<string, string>();
    for (const n of orgNodes) out.set(n.id, fullPath(n.id));
    return out;
  }, [orgNodes]);

  const loadData = async () => {
    setLoading(true);
    setErrorMsg(null);
    try {
      const [tokRes, catRes, audRes, orgRes] = await Promise.all([
        api.listMcpTokens(userId),
        api.getMcpToolsCatalog(userId),
        api.listMcpAudit(userId),
        api.listOrgNodes(userId).catch(() => ({ nodes: [], allDocCount: 0, unassignedDocCount: 0 })),
      ]);
      setTokens(tokRes.tokens ?? []);
      setCatalog(catRes);
      setAuditLogs(audRes.logs ?? []);
      setOrgNodes(orgRes.nodes ?? []);

      // Clamp default selected scopes to the current user's effective permission ceiling
      const userAllowed = new Set(catRes.userProfile?.allowedScopes ?? ['read']);
      const preferredDefaults = ['read', 'comment:write', 'sheet:write', 'preview:sign'].filter((s) =>
        userAllowed.has(s),
      );
      setSelectedScopes((prev) => {
        const clamped = prev.filter((s) => userAllowed.has(s));
        if (clamped.length > 0 && prev.length > 1) return clamped;
        return preferredDefaults.length > 0 ? preferredDefaults : ['read'];
      });
    } catch (err) {
      setErrorMsg((err as Error).message || '加载 MCP 配置失败');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    setJustCreated(null);
    setSelectedOrgIds([]);
    void loadData();
  }, [userId]);

  const toggleScope = (scope: string) => {
    if (!allowedScopeSet.has(scope)) return;
    setSelectedScopes((prev) => {
      if (prev.includes(scope)) {
        const next = prev.filter((s) => s !== scope);
        return next.length > 0 ? next : ['read'];
      }
      return [...prev, scope];
    });
  };

  const toggleOrgSandbox = (orgId: string) => {
    setSelectedOrgIds((prev) =>
      prev.includes(orgId) ? prev.filter((id) => id !== orgId) : [...prev, orgId],
    );
  };

  const handleCreateToken = async () => {
    const trimmed = newName.trim();
    if (!trimmed || creating) return;
    setCreating(true);
    setErrorMsg(null);
    try {
      const created = await api.createMcpToken(userId, {
        name: trimmed,
        scopes: selectedScopes.filter((s) => allowedScopeSet.has(s)),
        expiresInDays: expiresInDays === 'never' ? null : Number(expiresInDays),
        allowedOrgNodeIds: selectedOrgIds.length > 0 ? selectedOrgIds : null,
      });
      setJustCreated(created);
      setNewName('');
      onNotify?.(`已生成最小权限 MCP 令牌「${created.name}」`, 'success');
      await loadData();
    } catch (err) {
      setErrorMsg((err as Error).message || '生成令牌失败');
    } finally {
      setCreating(false);
    }
  };

  const handleRevoke = async (id: string, name: string) => {
    try {
      await api.revokeMcpToken(userId, id);
      onNotify?.(`已吊销令牌「${name}」并立即终止关联会话`, 'info');
      await loadData();
    } catch (err) {
      setErrorMsg((err as Error).message || '吊销失败');
    }
  };

  const copyText = (key: string, text: string) => {
    void navigator.clipboard?.writeText(text).then(() => {
      setCopiedKey(key);
      window.setTimeout(() => setCopiedKey((cur) => (cur === key ? null : cur)), 1800);
      onNotify?.('已复制到剪贴板', 'success');
    });
  };

  const tokenPlaceholder = justCreated?.token || 'oo_mcp_替换为你的API令牌';
  const httpConfigSnippet = JSON.stringify(
    {
      mcpServers: {
        'online-edit-office': {
          url: mcpHttpUrl,
          transport: 'streamable-http',
          headers: {
            Authorization: `Bearer ${tokenPlaceholder}`,
          },
        },
      },
    },
    null,
    2,
  );

  const stdioConfigSnippet = JSON.stringify(
    {
      mcpServers: {
        'online-edit-office': {
          command: 'node',
          args: ['<仓库绝对路径>/apps/mcp/dist/index.js'],
          env: {
            OFFICE_API_URL: originUrl,
            OFFICE_API_TOKEN: tokenPlaceholder,
          },
        },
      },
    },
    null,
    2,
  );

  const highestRole = catalog?.userProfile?.highestRole ?? 'viewer';
  const highestRoleLabel = ROLE_LABELS[highestRole] ?? highestRole;

  return (
    <ModalShell
      title="MCP 服务、零越权令牌与外部 AI 强化配置"
      subtitle="严格遵循当前用户权限上限 + 逐文档 RBAC + 部门目录沙盒，安全赋能 Cursor / Claude / DeepSeek / Antigravity / Dify / Coze"
      headerIcon={<Plug size={18} color="#2563EB" />}
      className="modal-wide mcp-modal"
      onClose={onClose}
      headerActions={
        <button type="button" className="icon-btn" title="刷新" onClick={() => void loadData()}>
          <RefreshCw size={15} className={loading ? 'spin-icon' : ''} />
        </button>
      }
    >
      <div className="mcp-tabs" role="tablist">
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'tokens'}
          className={`mcp-tab-btn ${tab === 'tokens' ? 'active' : ''}`}
          onClick={() => setTab('tokens')}
        >
          <KeyRound size={14} /> API 令牌 & 目录沙盒（{tokens.filter((t) => !t.revokedAt).length}）
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'connect'}
          className={`mcp-tab-btn ${tab === 'connect' ? 'active' : ''}`}
          onClick={() => setTab('connect')}
        >
          <Wrench size={14} /> 一键接入、Skill 提示词 & 工具（{catalog?.tools.length ?? 24}）
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'audit'}
          className={`mcp-tab-btn ${tab === 'audit' ? 'active' : ''}`}
          onClick={() => setTab('audit')}
        >
          <ScrollText size={14} /> 安全与审计日志（{auditLogs.length}）
        </button>
      </div>

      {errorMsg && <div className="error-banner" style={{ marginBottom: 12 }}>{errorMsg}</div>}

      {tab === 'tokens' && (
        <div className="mcp-tab-panel">
          <div className="mcp-security-banner">
            <ShieldAlert size={15} color="#059669" />
            <div>
              <strong>防越权硬红线已启用：</strong>
              当前登录身份「{userName}」的工作区权限上限为 <code>{highestRoleLabel}</code>。
              令牌实际权限恒等于 <code>当前用户逐文档 RBAC ∩ 角色上限 ∩ 令牌 Scope ∩ 部门沙盒</code>，
              超出当前角色的 Scope 已自动锁定，即使后续被降权也会实时生效。
            </div>
          </div>

          <div className="mcp-create-card">
            <div className="mcp-section-head">
              <ShieldCheck size={15} color="#059669" />
              <span>以「{userName}」身份签发最小权限 MCP API 令牌</span>
            </div>
            <div className="mcp-form-row">
              <input
                type="text"
                className="text-input"
                placeholder="令牌名称，例如：Dify 财务报表 Agent / Cursor 研发助手"
                value={newName}
                onChange={(e) => setNewName(e.target.value)}
              />
              <select
                className="text-input mcp-expiry-select"
                value={expiresInDays}
                onChange={(e) => setExpiresInDays(e.target.value)}
              >
                <option value="7">有效期 7 天</option>
                <option value="30">有效期 30 天</option>
                <option value="90">有效期 90 天</option>
                <option value="365">有效期 1 年</option>
                <option value="never">永不过期</option>
              </select>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={creating || !newName.trim()}
                onClick={() => void handleCreateToken()}
              >
                {creating ? <Loader2 size={14} className="spin-icon" /> : <Plus size={14} />}
                生成令牌
              </button>
            </div>
            <div className="mcp-scope-grid">
              {Object.entries(SCOPE_LABELS).map(([scope, info]) => {
                const allowed = allowedScopeSet.has(scope);
                const checked = allowed && selectedScopes.includes(scope);
                return (
                  <label
                    key={scope}
                    className={`mcp-scope-chip ${checked ? 'checked' : ''} ${!allowed ? 'locked' : ''}`}
                    title={!allowed ? `当前角色（${highestRoleLabel}）无权签发此 Scope，最低需要「${info.minRole}」权限` : info.desc}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      disabled={!allowed}
                      onChange={() => toggleScope(scope)}
                    />
                    <div>
                      <strong>
                        {info.label}
                        {!allowed && (
                          <span className="mcp-scope-lock-tag">
                            <Lock size={10} /> 需{info.minRole}
                          </span>
                        )}
                      </strong>
                      <span>{info.desc}</span>
                    </div>
                  </label>
                );
              })}
            </div>

            {orgNodes.length > 0 && (
              <div className="mcp-sandbox-section">
                <div className="mcp-sandbox-head">
                  <FolderLock size={13} color="#2563EB" />
                  <span>
                    可选 · 部门目录沙盒隔离（留空 = 按当前用户自身全部权限；勾选后该 Token 仅能访问所选部门及其子目录）：
                  </span>
                  {selectedOrgIds.length > 0 && (
                    <button
                      type="button"
                      className="btn-link"
                      onClick={() => setSelectedOrgIds([])}
                    >
                      清空限制（已选 {selectedOrgIds.length}）
                    </button>
                  )}
                </div>
                <div className="mcp-sandbox-chips">
                  {orgNodes.map((node) => {
                    const active = selectedOrgIds.includes(node.id);
                    const pathText = orgNameMap.get(node.id) ?? node.name;
                    return (
                      <button
                        key={node.id}
                        type="button"
                        className={`mcp-sandbox-chip ${active ? 'active' : ''}`}
                        onClick={() => toggleOrgSandbox(node.id)}
                      >
                        {active && <Check size={11} />}
                        <span>{pathText}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {justCreated && (
            <div className="mcp-secret-banner">
              <div>
                <strong>🎉 令牌已生成（明文仅展示这一次，请立即复制保存）：</strong>
                <code className="mcp-secret-code">{justCreated.token}</code>
              </div>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                onClick={() => copyText('secret', justCreated.token)}
              >
                {copiedKey === 'secret' ? <Check size={14} /> : <Copy size={14} />}
                {copiedKey === 'secret' ? '已复制' : '复制令牌'}
              </button>
            </div>
          )}

          <div className="mcp-token-list">
            {loading && tokens.length === 0 ? (
              <div className="muted-text" style={{ padding: 16 }}>正在加载令牌列表...</div>
            ) : tokens.length === 0 ? (
              <div className="muted-text" style={{ padding: 16 }}>
                暂无 API 令牌。在上方输入名称并勾选所需权限范围即可签发。
              </div>
            ) : (
              tokens.map((tok) => (
                <div key={tok.id} className={`mcp-token-row ${tok.revokedAt ? 'revoked' : ''}`}>
                  <div className="mcp-token-meta">
                    <div className="mcp-token-title">
                      <strong>{tok.name}</strong>
                      <code>{tok.tokenPrefix}…</code>
                      {tok.revokedAt && <span className="badge danger">已吊销</span>}
                    </div>
                    <div className="mcp-token-scopes">
                      {tok.scopes.map((s) => (
                        <span key={s} className="badge">
                          {SCOPE_LABELS[s]?.label ?? s}
                        </span>
                      ))}
                      {tok.allowedOrgNodeIds && tok.allowedOrgNodeIds.length > 0 && (
                        <span className="badge subtle" title={tok.allowedOrgNodeIds.map((id) => orgNameMap.get(id) ?? id).join('；')}>
                          🔒 沙盒限定：{tok.allowedOrgNodeIds.map((id) => orgNameMap.get(id) ?? id.slice(0, 6)).join('、')}
                        </span>
                      )}
                    </div>
                    <div className="muted-text" style={{ fontSize: 11.5 }}>
                      创建于 {new Date(tok.createdAt).toLocaleString('zh-CN')}
                      {tok.lastUsedAt
                        ? ` · 最近使用 ${new Date(tok.lastUsedAt).toLocaleString('zh-CN')}`
                        : ' · 尚未使用'}
                      {tok.expiresAt
                        ? ` · 过期 ${new Date(tok.expiresAt).toLocaleDateString('zh-CN')}`
                        : ' · 长期有效'}
                    </div>
                  </div>
                  {!tok.revokedAt && (
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm danger-text"
                      onClick={() => void handleRevoke(tok.id, tok.name)}
                    >
                      <Trash2 size={13} /> 吊销
                    </button>
                  )}
                </div>
              ))
            )}
          </div>
        </div>
      )}

      {tab === 'connect' && (
        <div className="mcp-tab-panel">
          <div className="mcp-snippet-grid">
            <div className="mcp-snippet-box">
              <div className="mcp-snippet-head">
                <strong>方式 1：远程 Streamable HTTP（推荐 · Dify / Coze / n8n / Cursor）</strong>
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  onClick={() => copyText('http', httpConfigSnippet)}
                >
                  {copiedKey === 'http' ? <Check size={13} /> : <Copy size={13} />}
                  复制配置
                </button>
              </div>
              <div className="muted-text" style={{ fontSize: 12, marginBottom: 6 }}>
                端点地址：<code>{mcpHttpUrl}</code>（协议版本 <code>{catalog?.protocolVersion ?? '2025-03-26'}</code> · Fail-Closed 认证）
              </div>
              <pre className="mcp-code-block">{httpConfigSnippet}</pre>
            </div>

            <div className="mcp-snippet-box">
              <div className="mcp-snippet-head">
                <strong>方式 2：本地 Stdio 桥接（Claude Desktop / Antigravity / IDE）</strong>
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  onClick={() => copyText('stdio', stdioConfigSnippet)}
                >
                  {copiedKey === 'stdio' ? <Check size={13} /> : <Copy size={13} />}
                  复制配置
                </button>
              </div>
              <div className="muted-text" style={{ fontSize: 12, marginBottom: 6 }}>
                先执行 <code>npm run build:mcp</code>，再填入下方客户端配置文件（必填 <code>OFFICE_API_TOKEN</code>）：
              </div>
              <pre className="mcp-code-block">{stdioConfigSnippet}</pre>
            </div>
          </div>

          {catalog?.externalSystemPrompt && (
            <div className="mcp-snippet-box mcp-prompt-box">
              <div className="mcp-snippet-head">
                <strong style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
                  <Sparkles size={14} color="#7C3AED" />
                  外部 AI 模型强化系统提示词（Master Skill + 防越权红线 + 防提示词注入）
                </strong>
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  onClick={() => copyText('prompt', catalog.externalSystemPrompt ?? '')}
                >
                  {copiedKey === 'prompt' ? <Check size={13} /> : <Copy size={13} />}
                  {copiedKey === 'prompt' ? '已复制提示词' : '一键复制 System Prompt'}
                </button>
              </div>
              <div className="muted-text" style={{ fontSize: 12, marginBottom: 6 }}>
                直接粘贴到 DeepSeek / Dify / Coze / Cursor Rules / Claude Project / Custom GPT 的系统提示词中，也可在 MCP 客户端直接加载 Prompt <code>online_office_master_skill</code> 或 Resource <code>office://skill/guide</code>。
              </div>
              <pre className="mcp-code-block mcp-prompt-preview">
                {catalog.externalSystemPrompt.slice(0, 760)}
                {catalog.externalSystemPrompt.length > 760 ? '\n...\n（点击右上角「一键复制 System Prompt」获取完整强化版提示词）' : ''}
              </pre>
            </div>
          )}

          <div className="mcp-tools-catalog">
            <div className="mcp-section-head" style={{ marginBottom: 8 }}>
              <Wrench size={14} />
              <span>已暴露 {catalog?.tools.length ?? 24} 项 MCP 工具（含 MCP 2025-03-26 安全注解、实时 CRDT 同步与自动备份快照）</span>
            </div>
            <div className="mcp-tool-list">
              {(catalog?.tools ?? []).map((t) => {
                const isRo = t.annotations?.readOnlyHint;
                const isDestructive = t.annotations?.destructiveHint;
                return (
                  <div key={t.name} className="mcp-tool-item">
                    <div className="mcp-tool-item-head">
                      <code>{t.name}</code>
                      <span className="badge">{CATEGORY_LABELS[t.category] ?? t.category}</span>
                      <span className="badge subtle">scope: {t.requiredScope}</span>
                      {t.annotations && (
                        <span className={`badge ${isRo ? 'ok' : isDestructive ? 'danger' : 'subtle'}`}>
                          {isRo ? '只读安全' : isDestructive ? '写入/需确认' : '增量批注'}
                        </span>
                      )}
                    </div>
                    <p>{t.description}</p>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {tab === 'audit' && (
        <div className="mcp-tab-panel">
          {auditLogs.length === 0 ? (
            <div className="muted-text" style={{ padding: 20 }}>
              暂无 AI / MCP 调用记录。当外部 Agent 或站内 AI 助手调用工具（或触发越权拦截）时，全部轨迹与自动备份快照都会实时记录在此。
            </div>
          ) : (
            <div className="mcp-audit-list">
              {auditLogs.map((log) => (
                <div key={log.id} className="mcp-audit-row">
                  <div className="mcp-audit-top">
                    <code>{log.toolName}</code>
                    <span className={`badge ${log.status === 'ok' ? 'ok' : 'danger'}`}>
                      {log.status === 'denied' ? '🛡 越权拦截 (denied)' : log.status}
                    </span>
                    <span className="badge subtle">{log.source}</span>
                    <span className="muted-text" style={{ fontSize: 11.5 }}>
                      {log.latencyMs} ms · {new Date(log.createdAt).toLocaleString('zh-CN')}
                    </span>
                  </div>
                  {log.summary && <div className="mcp-audit-summary">{log.summary}</div>}
                  {log.backupSnapshotId && (
                    <div className="mcp-audit-backup">
                      🛡 已自动创建写前备份快照：<code>{log.backupSnapshotId.slice(0, 8)}…</code>
                    </div>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </ModalShell>
  );
}
