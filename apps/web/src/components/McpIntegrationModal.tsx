import { useEffect, useState } from 'react';
import {
  Check,
  Copy,
  KeyRound,
  Loader2,
  Plug,
  Plus,
  RefreshCw,
  ScrollText,
  ShieldCheck,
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

const SCOPE_LABELS: Record<string, { label: string; desc: string }> = {
  read: { label: '只读检索', desc: '读组织树、搜文档、读实时 Word/Excel/PPT/PDF' },
  'sheet:write': { label: 'Excel 表格读写', desc: 'A1 范围写值/公式、样式美化、插删行列、生成汇总新表' },
  'doc:write': { label: '文档/演示/批注写', desc: 'Word Markdown 编辑、PPT 增页、PDF 审阅批注、打快照' },
  'org:write': { label: '组织目录管理', desc: '新建、重命名、移动部门/小组文件夹' },
  'preview:sign': { label: '水印预览签票', desc: '签发防篡改防下载的 URL iframe 预览链接' },
  admin: { label: '管理员 (全部权限)', desc: '含协作者 ACL 授权/撤权与 Epoch 版本回滚' },
};

const CATEGORY_LABELS: Record<string, string> = {
  workspace: '组织与文档治理',
  sheet: 'Excel 表格深度操控',
  suite: 'Word / PPT / PDF 协同',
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
  const [loading, setLoading] = useState(true);
  const [creating, setCreating] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const [newName, setNewName] = useState('');
  const [selectedScopes, setSelectedScopes] = useState<string[]>(['read', 'sheet:write', 'preview:sign']);
  const [expiresInDays, setExpiresInDays] = useState<string>('90');
  const [justCreated, setJustCreated] = useState<McpCreateTokenResponse | null>(null);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const originUrl =
    typeof window !== 'undefined' ? window.location.origin : 'http://localhost:4120';
  const mcpHttpUrl = `${originUrl}/mcp`;

  const loadData = async () => {
    setLoading(true);
    setErrorMsg(null);
    try {
      const [tokRes, catRes, audRes] = await Promise.all([
        api.listMcpTokens(userId),
        api.getMcpToolsCatalog(userId),
        api.listMcpAudit(userId),
      ]);
      setTokens(tokRes.tokens ?? []);
      setCatalog(catRes);
      setAuditLogs(audRes.logs ?? []);
    } catch (err) {
      setErrorMsg((err as Error).message || '加载 MCP 配置失败');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void loadData();
  }, [userId]);

  const toggleScope = (scope: string) => {
    setSelectedScopes((prev) => {
      if (prev.includes(scope)) {
        const next = prev.filter((s) => s !== scope);
        return next.length > 0 ? next : ['read'];
      }
      return [...prev, scope];
    });
  };

  const handleCreateToken = async () => {
    const trimmed = newName.trim();
    if (!trimmed || creating) return;
    setCreating(true);
    setErrorMsg(null);
    try {
      const created = await api.createMcpToken(userId, {
        name: trimmed,
        scopes: selectedScopes,
        expiresInDays: expiresInDays === 'never' ? null : Number(expiresInDays),
      });
      setJustCreated(created);
      setNewName('');
      onNotify?.(`已生成 MCP 令牌「${created.name}」`, 'success');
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
      onNotify?.(`已吊销令牌「${name}」`, 'info');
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

  return (
    <ModalShell
      title="MCP 服务与开放 API 令牌"
      subtitle={`将当前工作台（含实时 Excel/Word/PPT/PDF 读写与安全水印预览）以标准 MCP 暴露给 Cursor / Claude / Antigravity / Dify / Coze`}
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
          <KeyRound size={14} /> API 令牌管理（{tokens.filter((t) => !t.revokedAt).length}）
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'connect'}
          className={`mcp-tab-btn ${tab === 'connect' ? 'active' : ''}`}
          onClick={() => setTab('connect')}
        >
          <Wrench size={14} /> 一键接入 & 工具目录（{catalog?.tools.length ?? 20}）
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'audit'}
          className={`mcp-tab-btn ${tab === 'audit' ? 'active' : ''}`}
          onClick={() => setTab('audit')}
        >
          <ScrollText size={14} /> AI / MCP 审计日志（{auditLogs.length}）
        </button>
      </div>

      {errorMsg && <div className="error-banner" style={{ marginBottom: 12 }}>{errorMsg}</div>}

      {tab === 'tokens' && (
        <div className="mcp-tab-panel">
          <div className="mcp-create-card">
            <div className="mcp-section-head">
              <ShieldCheck size={15} color="#059669" />
              <span>以「{userName}」身份签发 Scoped MCP API 令牌</span>
            </div>
            <div className="mcp-form-row">
              <input
                type="text"
                className="text-input"
                placeholder="令牌名称，例如：Dify 财务报表 Agent / Cursor 本地开发"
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
                const checked = selectedScopes.includes(scope);
                return (
                  <label key={scope} className={`mcp-scope-chip ${checked ? 'checked' : ''}`}>
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleScope(scope)}
                    />
                    <div>
                      <strong>{info.label}</strong>
                      <span>{info.desc}</span>
                    </div>
                  </label>
                );
              })}
            </div>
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
                端点地址：<code>{mcpHttpUrl}</code>（协议版本 <code>{catalog?.protocolVersion ?? '2025-03-26'}</code>）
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
                先执行 <code>npm run build:mcp</code>，再填入下方客户端配置文件：
              </div>
              <pre className="mcp-code-block">{stdioConfigSnippet}</pre>
            </div>
          </div>

          <div className="mcp-tools-catalog">
            <div className="mcp-section-head" style={{ marginBottom: 8 }}>
              <Wrench size={14} />
              <span>已暴露 MCP 工具目录（全部支持实时 Y.Doc 协同与自动备份快照）</span>
            </div>
            <div className="mcp-tool-list">
              {(catalog?.tools ?? []).map((t) => (
                <div key={t.name} className="mcp-tool-item">
                  <div className="mcp-tool-item-head">
                    <code>{t.name}</code>
                    <span className="badge">{CATEGORY_LABELS[t.category] ?? t.category}</span>
                    <span className="badge subtle">scope: {t.requiredScope}</span>
                  </div>
                  <p>{t.description}</p>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {tab === 'audit' && (
        <div className="mcp-tab-panel">
          {auditLogs.length === 0 ? (
            <div className="muted-text" style={{ padding: 20 }}>
              暂无 AI / MCP 调用记录。当外部 Agent 或右侧表格 AI 助手执行工具时，所有操作及自动备份快照会实时记录在此。
            </div>
          ) : (
            <div className="mcp-audit-list">
              {auditLogs.map((log) => (
                <div key={log.id} className="mcp-audit-row">
                  <div className="mcp-audit-top">
                    <code>{log.toolName}</code>
                    <span className={`badge ${log.status === 'ok' ? 'ok' : 'danger'}`}>
                      {log.status}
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
