import { useEffect, useState } from 'react';
import {
  type DocRole,
  type DocType,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlertTriangle,
  Bot,
  Check,
  Eraser,
  LayoutGrid,
  ListTree,
  Loader2,
  Sigma,
  Sparkles,
  Wand2,
  X,
} from 'lucide-react';
import { type AiStatusResponse, api } from '../api';

interface SmartTransformDrawerProps {
  ydoc: Y.Doc;
  docId: string;
  docType: DocType;
  docEpoch: number;
  role: DocRole;
  userId: string;
  onClose: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

interface PendingProposal {
  source: 'offline' | 'llm';
  title: string;
  summary: string;
  previewLines: string[];
  capturedEpoch: number;
  capturedStateHash: string;
  apply: () => string;
}

function computeDocFingerprint(ydoc: Y.Doc): string {
  const sv = Y.encodeStateVector(ydoc);
  let h = 2166136261;
  for (let i = 0; i < sv.length; i++) {
    h ^= sv[i];
    h = Math.imul(h, 16777619);
  }
  return `${sv.length}:${(h >>> 0).toString(36)}`;
}

function colLetters(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

/**
 * Enterprise-Safe Smart Transform & Opt-In AI Assistant Drawer:
 *  - Tier 0 (Always-On Offline Deterministic Transforms): ZERO external APIs, works air-gapped.
 *  - Tier 1 (Opt-In BYOK / Local Ollama Proposal): Calls `/api/ai/propose` strictly read-only.
 *  - EVERY edit follows: Preview Diff -> Stale-Epoch & Role Check -> Confirm -> Single Atomic Undoable CRDT Write.
 */
export function SmartTransformDrawer({
  ydoc,
  docId,
  docType,
  docEpoch,
  role,
  userId,
  onClose,
  onNotify,
}: SmartTransformDrawerProps) {
  const canEdit = role === 'owner' || role === 'editor';
  const [aiStatus, setAiStatus] = useState<AiStatusResponse | null>(null);
  const [instruction, setInstruction] = useState('');
  const [proposing, setProposing] = useState(false);
  const [proposal, setProposal] = useState<PendingProposal | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    let cancelled = false;
    void api
      .getAiStatus()
      .then((st) => {
        if (!cancelled) setAiStatus(st);
      })
      .catch(() => {
        if (!cancelled) {
          setAiStatus({ enabled: false, localOnly: true, providerHost: '', model: '' });
        }
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const buildWordTocProposal = () => {
    setErrorMsg(null);
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const headings: Array<{ level: number; text: string }> = [];
    for (let i = 0; i < frag.length; i++) {
      const node = frag.get(i);
      if (node instanceof Y.XmlElement && node.nodeName === 'heading') {
        let collected = '';
        for (let j = 0; j < node.length; j++) {
          const ch = node.get(j);
          if (ch instanceof Y.XmlText) collected += ch.toString();
        }
        const trimmed = collected.trim();
        if (trimmed) {
          headings.push({ level: Number(node.getAttribute('level') ?? 1), text: trimmed });
        }
      }
    }
    if (headings.length === 0) {
      setErrorMsg('当前文档未检测到 H1/H2/H3 标题，请先添加章节标题后再生成目录。');
      return;
    }

    const capturedStateHash = computeDocFingerprint(ydoc);
    setProposal({
      source: 'offline',
      title: '在文档顶部生成章节目录（TOC）',
      summary: `扫描到 ${headings.length} 个章节标题，将在文档开头插入结构化目录清单（支持 Ctrl+Z 一键撤销）`,
      previewLines: headings.slice(0, 12).map((h) => `${'  '.repeat(Math.max(0, h.level - 1))}• ${h.text}`),
      capturedEpoch: docEpoch,
      capturedStateHash,
      apply: () => {
        ydoc.transact(() => {
          const tocHeading = new Y.XmlElement('heading');
          tocHeading.setAttribute('level', 2 as unknown as string);
          tocHeading.insert(0, [new Y.XmlText('目录导航')]);

          const list = new Y.XmlElement('bulletList');
          const items = headings.map((h) => {
            const li = new Y.XmlElement('listItem');
            const p = new Y.XmlElement('paragraph');
            const prefix = h.level > 1 ? `${'　'.repeat(h.level - 1)}` : '';
            p.insert(0, [new Y.XmlText(`${prefix}${h.text}`)]);
            li.insert(0, [p]);
            return li;
          });
          list.insert(0, items);
          const hr = new Y.XmlElement('horizontalRule');
          frag.insert(0, [tocHeading, list, hr]);
        }, 'local-smart-transform');
        return `已在文档开头插入 ${headings.length} 条目录导航`;
      },
    });
  };

  const buildWordCleanupProposal = () => {
    setErrorMsg(null);
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const removableIndices: number[] = [];
    let consecutiveEmpty = 0;
    for (let i = 0; i < frag.length; i++) {
      const node = frag.get(i);
      if (node instanceof Y.XmlElement && node.nodeName === 'paragraph') {
        let txt = '';
        for (let j = 0; j < node.length; j++) {
          const ch = node.get(j);
          if (ch instanceof Y.XmlText) txt += ch.toString();
        }
        if (txt.trim().length === 0) {
          consecutiveEmpty++;
          if (consecutiveEmpty > 1) removableIndices.push(i);
        } else {
          consecutiveEmpty = 0;
        }
      } else {
        consecutiveEmpty = 0;
      }
    }
    if (removableIndices.length === 0) {
      setErrorMsg('当前文档排版整洁，未发现连续多余空行。');
      return;
    }

    const capturedStateHash = computeDocFingerprint(ydoc);
    setProposal({
      source: 'offline',
      title: '清理多余连续空行',
      summary: `检测到 ${removableIndices.length} 个多余连续空段落，清理后将保持段落紧凑清晰`,
      previewLines: [`将合并压缩 ${removableIndices.length} 处多余空白段落，保留所有正文、表格与图片。`],
      capturedEpoch: docEpoch,
      capturedStateHash,
      apply: () => {
        ydoc.transact(() => {
          for (let i = removableIndices.length - 1; i >= 0; i--) {
            const idx = removableIndices[i];
            if (idx < frag.length) frag.delete(idx, 1);
          }
        }, 'local-smart-transform');
        return `已清理 ${removableIndices.length} 处多余空行`;
      },
    });
  };

  const buildSheetTrimProposal = () => {
    setErrorMsg(null);
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sid = snap.activeSheetId && snap.sheets[snap.activeSheetId] ? snap.activeSheetId : snap.sheetOrder[0];
    const sheet = sid ? snap.sheets[sid] : undefined;
    if (!sheet) {
      setErrorMsg('未找到有效工作表');
      return;
    }

    const fixes: Array<{ row: number; col: number; before: string; after: string; cell: any }> = [];
    for (const [rStr, cols] of Object.entries(sheet.cellData)) {
      for (const [cStr, cell] of Object.entries(cols)) {
        if (!cell.f && typeof cell.v === 'string') {
          const cleaned = cell.v.replace(/^[\s\u00A0]+|[\s\u00A0]+$/g, '');
          if (cleaned !== cell.v) {
            fixes.push({
              row: Number(rStr),
              col: Number(cStr),
              before: cell.v,
              after: cleaned,
              cell: { ...cell, v: cleaned },
            });
          }
        }
      }
    }
    if (fixes.length === 0) {
      setErrorMsg(`工作表「${sheet.name}」所有文本单元格均无多余首尾空格。`);
      return;
    }

    const capturedStateHash = computeDocFingerprint(ydoc);
    setProposal({
      source: 'offline',
      title: `清洗「${sheet.name}」首尾空白字符`,
      summary: `检测到 ${fixes.length} 个单元格含多余空格或不可见换行空白，将保留原有单元格样式一次性清洗`,
      previewLines: fixes
        .slice(0, 10)
        .map((f) => `${colLetters(f.col)}${f.row + 1}: "${f.before}" → "${f.after}"`),
      capturedEpoch: docEpoch,
      capturedStateHash,
      apply: () => {
        model.setRangeCells(
          sid,
          fixes.map((f) => ({ row: f.row, col: f.col, cell: f.cell })),
          'local-smart-transform',
        );
        return `已清洗 ${fixes.length} 个单元格的首尾空白`;
      },
    });
  };

  const buildSheetSummaryFormulaProposal = () => {
    setErrorMsg(null);
    const model = new UniverYjsModel(ydoc);
    const snap = model.toWorkbookSnapshot();
    const sid = snap.activeSheetId && snap.sheets[snap.activeSheetId] ? snap.activeSheetId : snap.sheetOrder[0];
    const sheet = sid ? snap.sheets[sid] : undefined;
    if (!sheet) {
      setErrorMsg('未找到有效工作表');
      return;
    }

    const rows = Object.keys(sheet.cellData).map(Number).filter(Number.isFinite).sort((a, b) => a - b);
    if (rows.length < 2) {
      setErrorMsg('当前工作表数据行不足 2 行，暂无法生成列汇总公式。');
      return;
    }
    const startRow = rows[0] === 0 ? 1 : rows[0];
    const endRow = rows[rows.length - 1];
    const targetRow = endRow + 1;

    const numericCols = new Set<number>();
    for (const r of rows) {
      if (r < startRow) continue;
      for (const [cStr, cell] of Object.entries(sheet.cellData[r] ?? {})) {
        if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
          numericCols.add(Number(cStr));
        }
      }
    }
    const cols = Array.from(numericCols).sort((a, b) => a - b);
    if (cols.length === 0) {
      setErrorMsg('未检测到数值列，无法自动生成 SUM 汇总行。');
      return;
    }

    const updates: Array<{ row: number; col: number; cell: { v?: string | number; f?: string } }> = [
      { row: targetRow, col: 0, cell: { v: '合计' } },
      ...cols.map((c) => {
        const colRef = colLetters(c);
        return {
          row: targetRow,
          col: c,
          cell: { f: `=SUM(${colRef}${startRow + 1}:${colRef}${endRow + 1})` },
        };
      }),
    ];
    const capturedStateHash = computeDocFingerprint(ydoc);
    setProposal({
      source: 'offline',
      title: `为「${sheet.name}」追加动态 SUM 汇总行`,
      summary: `将在第 ${targetRow + 1} 行自动写入 ${cols.length} 个动态汇总公式（支持 Ctrl+Z 撤销）`,
      previewLines: updates.slice(0, 10).map((u) => `${colLetters(u.col)}${u.row + 1}: ${u.cell.f ?? u.cell.v}`),
      capturedEpoch: docEpoch,
      capturedStateHash,
      apply: () => {
        model.setRangeCells(sid, updates, 'local-smart-transform');
        return `已在第 ${targetRow + 1} 行追加 ${cols.length} 列 SUM 汇总公式`;
      },
    });
  };

  const buildSlideAlignProposal = () => {
    setErrorMsg(null);
    const model = new SlidesYjsModel(ydoc);
    const slides = model.listSlides();
    const first = slides[0];
    if (!first) {
      setErrorMsg('当前演示文稿暂无幻灯片');
      return;
    }
    const editableEls = first.elements.filter((e) => !e.fromMaster);
    if (editableEls.length < 2) {
      setErrorMsg('首页可排版元素不足 2 个，无需对齐。');
      return;
    }
    const targetX = Math.max(48, Math.round(Math.min(...editableEls.map((e) => e.x))));
    const capturedStateHash = computeDocFingerprint(ydoc);
    setProposal({
      source: 'offline',
      title: '左对齐首张幻灯片内容元素',
      summary: `将「${first.title || '第 1 页'}」中 ${editableEls.length} 个元素统一左对齐至 x=${targetX}px 基准线`,
      previewLines: editableEls.slice(0, 8).map((e) => `${e.type} (${Math.round(e.x)}px → ${targetX}px)`),
      capturedEpoch: docEpoch,
      capturedStateHash,
      apply: () => {
        ydoc.transact(() => {
          for (const el of editableEls) {
            model.updateElement(first.id, el.id, { x: targetX });
          }
        }, 'local-slide');
        return `已将 ${editableEls.length} 个元素对齐至 x=${targetX}px`;
      },
    });
  };

  const handleRequestLlmProposal = async () => {
    const trimmed = instruction.trim();
    if (!trimmed || proposing) return;
    setProposing(true);
    setErrorMsg(null);
    setProposal(null);
    try {
      const capturedStateHash = computeDocFingerprint(ydoc);
      const selectionText = extractPlainTextExcerpt(ydoc, 4000);
      const selectedCells =
        docType === 'sheet'
          ? (() => {
              const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
              const sid = snap.sheetOrder[0];
              const sheet = sid ? snap.sheets[sid] : undefined;
              if (!sheet) return [];
              const out: Array<{ row: number; col: number; v?: string | number | boolean | null; f?: string }> = [];
              for (const [rStr, cols] of Object.entries(sheet.cellData)) {
                for (const [cStr, cell] of Object.entries(cols)) {
                  out.push({
                    row: Number(rStr),
                    col: Number(cStr),
                    ...(cell.v !== undefined ? { v: cell.v } : {}),
                    ...(cell.f ? { f: cell.f } : {}),
                  });
                  if (out.length >= 80) return out;
                }
              }
              return out;
            })()
          : undefined;

      const res = await api.proposeAiTransform(userId, {
        docId,
        docType,
        instruction: trimmed,
        selectionText,
        selectedCells,
      });

      if (docType === 'sheet' && res.proposedCells && res.proposedCells.length > 0) {
        const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
        const sid = snap.sheetOrder[0] ?? 'sheet_01';
        setProposal({
          source: 'llm',
          title: 'AI 表格变更建议',
          summary: res.summary,
          previewLines: res.proposedCells
            .slice(0, 14)
            .map((c) => `${colLetters(c.col)}${c.row + 1} → ${c.f ?? String(c.v ?? '')}`),
          capturedEpoch: docEpoch,
          capturedStateHash,
          apply: () => {
            new UniverYjsModel(ydoc).setRangeCells(
              sid,
              res.proposedCells!.map((c) => ({
                row: c.row,
                col: c.col,
                cell: { ...(c.f ? { f: c.f } : {}), ...(c.v !== undefined ? { v: c.v } : {}) },
              })),
              'local-smart-transform',
            );
            return `已应用 AI 建议的 ${res.proposedCells!.length} 个单元格更新`;
          },
        });
      } else if (res.proposedText) {
        setProposal({
          source: 'llm',
          title: 'AI 文本改写 / 扩写建议',
          summary: res.summary,
          previewLines: res.proposedText.split('\n').slice(0, 14),
          capturedEpoch: docEpoch,
          capturedStateHash,
          apply: () => {
            if (docType === 'doc') {
              ydoc.transact(() => {
                const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
                const paras = res.proposedText!.split('\n').map((line) => {
                  const p = new Y.XmlElement('paragraph');
                  if (line) p.insert(0, [new Y.XmlText(line)]);
                  return p;
                });
                frag.insert(frag.length, paras);
              }, 'local-smart-transform');
              return '已将 AI 建议内容追加写入文档末尾（支持 Ctrl+Z 撤销）';
            }
            if (docType === 'slide') {
              const sm = new SlidesYjsModel(ydoc);
              const first = sm.listSlides()[0];
              if (first) {
                sm.addElement(first.id, {
                  type: 'card',
                  x: 80,
                  y: 320,
                  w: 780,
                  h: 160,
                  content: res.proposedText!,
                  bgColor: '#EFF6FF',
                  borderColor: '#BFDBFE',
                  borderWidth: 1,
                  borderRadius: 8,
                  textColor: '#1E3A8A',
                  fontSize: 15,
                });
              }
              return '已将 AI 建议内容作为卡片插入首页（支持 Ctrl+Z 撤销）';
            }
            return '已生成 AI 文本建议';
          },
        });
      } else {
        setErrorMsg(res.summary || 'AI 未生成可应用的变更项');
      }
    } catch (err) {
      setErrorMsg((err as Error).message || 'AI 请求失败');
    } finally {
      setProposing(false);
    }
  };

  const handleConfirmApply = () => {
    if (!proposal) return;
    if (!canEdit) {
      setErrorMsg('当前角色权限已降级为只读，拒绝写入文档。');
      return;
    }
    if (proposal.capturedEpoch !== docEpoch) {
      setErrorMsg('文档已发生版本回滚（纪元变更），请重新生成建议后再应用。');
      setProposal(null);
      return;
    }
    const currentHash = computeDocFingerprint(ydoc);
    if (currentHash !== proposal.capturedStateHash) {
      setErrorMsg('检测到文档在预览期间已被协作者修改，为防止覆盖冲突，请重新生成预览。');
      setProposal(null);
      return;
    }
    try {
      const msg = proposal.apply();
      setProposal(null);
      onNotify(msg, 'success');
    } catch (err) {
      setErrorMsg(`应用变更失败：${(err as Error).message}`);
    }
  };

  return (
    <aside className="side-drawer smart-transform-drawer" aria-label="智能助手与排版变换">
      <div className="drawer-header">
        <div className="drawer-title">
          <Sparkles size={16} color="#7C3AED" />
          <span>智能助手</span>
        </div>
        <button type="button" className="icon-btn" onClick={onClose} title="关闭抽屉">
          <X size={16} />
        </button>
      </div>

      <div className="drawer-body smart-drawer-body">
        {!canEdit && (
          <div className="info-banner">当前为只读/批注角色，仅编辑者与所有者可应用文档变换。</div>
        )}

        {/* Tier 0: Zero-LLM Deterministic Offline Transforms */}
        <section className="smart-section">
          <div className="smart-section-title">
            <Wand2 size={14} /> 离线确定性智能变换（无需大模型 · 即开即用）
          </div>
          <div className="smart-action-list">
            {docType === 'doc' && (
              <>
                <button
                  type="button"
                  className="smart-action-btn"
                  disabled={!canEdit}
                  onClick={buildWordTocProposal}
                >
                  <ListTree size={15} />
                  <div>
                    <strong>自动生成章节目录</strong>
                    <span>扫描全部 H1-H3 标题并插入顶部导航目录</span>
                  </div>
                </button>
                <button
                  type="button"
                  className="smart-action-btn"
                  disabled={!canEdit}
                  onClick={buildWordCleanupProposal}
                >
                  <Eraser size={15} />
                  <div>
                    <strong>一键清理多余空行</strong>
                    <span>压缩连续空白段落，保留全部样式与表格</span>
                  </div>
                </button>
              </>
            )}

            {docType === 'sheet' && (
              <>
                <button
                  type="button"
                  className="smart-action-btn"
                  disabled={!canEdit}
                  onClick={buildSheetTrimProposal}
                >
                  <Eraser size={15} />
                  <div>
                    <strong>批量清洗单元格首尾空白</strong>
                    <span>剔除复制粘贴带入的隐形空格，保留原样式</span>
                  </div>
                </button>
                <button
                  type="button"
                  className="smart-action-btn"
                  disabled={!canEdit}
                  onClick={buildSheetSummaryFormulaProposal}
                >
                  <Sigma size={15} />
                  <div>
                    <strong>自动追加列 SUM 汇总公式行</strong>
                    <span>识别所有数值列并在表尾生成动态求和公式</span>
                  </div>
                </button>
              </>
            )}

            {docType === 'slide' && (
              <button
                type="button"
                className="smart-action-btn"
                disabled={!canEdit}
                onClick={buildSlideAlignProposal}
              >
                <LayoutGrid size={15} />
                <div>
                  <strong>智能左对齐幻灯片元素</strong>
                  <span>将当前页内容卡片按统一网格基准线对齐</span>
                </div>
              </button>
            )}

            {docType === 'pdf' && (
              <p className="muted-text" style={{ margin: 0, fontSize: 12.5 }}>
                PDF 原文档不可篡改，支持在画布上使用高亮、墨迹与中文便利贴协同批注。
              </p>
            )}
          </div>
        </section>

        {/* Tier 1: Opt-In Local Ollama / BYOK Proposal */}
        <section className="smart-section">
          <div className="smart-section-title">
            <Bot size={14} /> 私有化 AI 建议（预览 → 确认 → 可撤销 CRDT 写入）
          </div>
          {aiStatus?.enabled ? (
            <div className="smart-ai-form">
              <div className="smart-ai-status ok">
                已接入模型：{aiStatus.model}（{aiStatus.providerHost}
                {aiStatus.localOnly ? ' · 内网隔离' : ''}）
              </div>
              <textarea
                className="text-input"
                rows={3}
                disabled={!canEdit || proposing}
                placeholder="输入指令，例如：提炼当前文档核心结论并生成 3 条行动项..."
                value={instruction}
                onChange={(e) => setInstruction(e.target.value)}
              />
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={!canEdit || proposing || !instruction.trim()}
                onClick={() => void handleRequestLlmProposal()}
              >
                {proposing ? <Loader2 size={14} className="spin-icon" /> : <Sparkles size={14} />}
                {proposing ? '正在生成修改建议...' : '生成只读预览建议'}
              </button>
            </div>
          ) : (
            <div className="smart-ai-disabled-card">
              <p>
                私有化大模型接口默认关闭（零外发风险）。如需接入本地 <strong>Ollama</strong> 或企业私有 OpenAI 兼容网关，在 <code>.env</code> 中配置：
              </p>
              <pre>{`AI_ENABLED=true\nAI_BASE_URL=http://127.0.0.1:11434/v1\nAI_MODEL=qwen2.5:7b`}</pre>
            </div>
          )}
        </section>

        {errorMsg && (
          <div className="error-banner" role="alert">
            <AlertTriangle size={15} />
            <span>{errorMsg}</span>
          </div>
        )}

        {/* Structured Diff Preview Card -> Explicit Confirm Gate */}
        {proposal && (
          <div className="smart-proposal-card">
            <div className="smart-proposal-head">
              <strong>{proposal.title}</strong>
              <span className="badge">{proposal.source === 'llm' ? 'AI 建议' : '确定性变换'}</span>
            </div>
            <p className="smart-proposal-summary">{proposal.summary}</p>
            <div className="smart-proposal-diff">
              {proposal.previewLines.map((line, i) => (
                <div key={i} className="smart-diff-line">
                  {line}
                </div>
              ))}
            </div>
            <div className="smart-proposal-actions">
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                onClick={() => setProposal(null)}
              >
                放弃
              </button>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={!canEdit}
                onClick={handleConfirmApply}
              >
                <Check size={14} /> 确认应用（支持 Ctrl+Z 撤销）
              </button>
            </div>
          </div>
        )}
      </div>
    </aside>
  );
}
