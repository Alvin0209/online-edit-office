import { useEffect, useState } from 'react';
import {
  type DocRole,
  type DocType,
  type SheetToolOperation,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  applySheetOperations,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlertTriangle,
  Bot,
  Check,
  ChevronDown,
  ChevronUp,
  Eraser,
  LayoutGrid,
  ListTree,
  Loader2,
  Lock,
  Plug,
  Settings2,
  Sigma,
  Sparkles,
  Wand2,
  X,
} from 'lucide-react';
import {
  type AiProviderConfig,
  type AiProviderPreset,
  type AiProviderProtocol,
  type AiStatusResponse,
  type SheetAgentTraceStep,
  api,
} from '../api';

interface SmartTransformDrawerProps {
  ydoc: Y.Doc;
  docId: string;
  docType: DocType;
  docEpoch: number;
  role: DocRole;
  userId: string;
  activeSheetSelection?: { sheetId: string; sheetName: string; rangeA1: string } | null;
  onOpenMcpModal?: () => void;
  onClose: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

interface PendingProposal {
  source: 'offline' | 'llm';
  title: string;
  summary: string;
  previewLines: string[];
  affectedRanges?: string[];
  isHighRisk?: boolean;
  capturedEpoch: number;
  capturedStateHash: string;
  apply: () => string;
}

const BYOK_STORAGE_KEY = 'online_office_ai_byok_config_v1';

const FALLBACK_PRESETS: AiProviderPreset[] = [
  {
    id: 'deepseek',
    label: 'DeepSeek',
    protocol: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    defaultModel: 'deepseek-chat',
    requiresKey: true,
    hint: '性价比高，表格公式与中文理解极强',
  },
  {
    id: 'qwen',
    label: '通义千问 (DashScope)',
    protocol: 'openai',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    defaultModel: 'qwen-plus',
    requiresKey: true,
    hint: '阿里云百炼 OpenAI 兼容接口',
  },
  {
    id: 'gemini',
    label: 'Google Gemini',
    protocol: 'openai',
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta/openai',
    defaultModel: 'gemini-2.5-flash',
    requiresKey: true,
    hint: '原生长上下文与精准工具调用',
  },
  {
    id: 'openai',
    label: 'OpenAI',
    protocol: 'openai',
    baseUrl: 'https://api.openai.com/v1',
    defaultModel: 'gpt-4o',
    requiresKey: true,
    hint: '标准 OpenAI 或兼容中转',
  },
  {
    id: 'anthropic',
    label: 'Anthropic Claude',
    protocol: 'anthropic',
    baseUrl: 'https://api.anthropic.com/v1',
    defaultModel: 'claude-sonnet-4-20250514',
    requiresKey: true,
    hint: '原生 Messages + Tool Use',
  },
  {
    id: 'ollama',
    label: '本地 Ollama / vLLM (内网)',
    protocol: 'openai',
    baseUrl: 'http://127.0.0.1:11434/v1',
    defaultModel: 'qwen2.5:14b',
    requiresKey: false,
    isLocal: true,
    hint: '数据不出本机/内网',
  },
];

const QUICK_SHEET_PROMPTS = [
  '为当前表格在表尾自动添加合计行与占比公式，并加粗表头居中冻结首行',
  '按分类列新建一张动态 SUMIF 汇总工作表，全部使用活公式不要硬编码',
  '检查并修复表格中的公式错误（#REF!/#DIV/0!），并美化表头背景色',
  '清理多余重复行，并按主要金额/数值列降序排列',
];

function computeDocFingerprint(ydoc: Y.Doc): string {
  const sv = Y.encodeStateVector(ydoc);
  let h = 2166136261;
  for (let i = 0; i < sv.length; i++) {
    h ^= sv[i];
    h = Math.imul(h, 16777619);
  }
  return `${sv.length}:${(h >>> 0).toString(36)}`;
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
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

interface SavedByokState {
  useCustom: boolean;
  presetId: string;
  protocol: AiProviderProtocol;
  baseUrl: string;
  model: string;
  apiKey: string;
}

function loadSavedByok(): SavedByokState {
  try {
    const raw = localStorage.getItem(BYOK_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<SavedByokState>;
      return {
        useCustom: Boolean(parsed.useCustom),
        presetId: parsed.presetId || 'deepseek',
        protocol: parsed.protocol || 'openai',
        baseUrl: parsed.baseUrl || 'https://api.deepseek.com/v1',
        model: parsed.model || 'deepseek-chat',
        apiKey: parsed.apiKey || '',
      };
    }
  } catch {
    // ignore storage errors
  }
  return {
    useCustom: true,
    presetId: 'deepseek',
    protocol: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    model: 'deepseek-chat',
    apiKey: '',
  };
}

/**
 * Enterprise-Safe Smart Transform & Multi-Model AI Spreadsheet Copilot Drawer:
 *  - Tier 0 (Always-On Offline Deterministic Transforms): ZERO external APIs, works air-gapped.
 *  - Tier 1 (Multi-Model BYOK / Local Ollama Spreadsheet ReAct Agent):
 *      Supports OpenAI / DeepSeek / Qwen / Gemini / Claude / Zhipu / Kimi / Ollama,
 *      A1 coordinate Tool Calling, Schema-Only privacy mode, SSE reasoning trace,
 *      Dry-Run Diff preview, Stale-Epoch guard, Auto-Backup snapshot & single-step Ctrl+Z undo.
 */
export function SmartTransformDrawer({
  ydoc,
  docId,
  docType,
  docEpoch,
  role,
  userId,
  activeSheetSelection,
  onOpenMcpModal,
  onClose,
  onNotify,
}: SmartTransformDrawerProps) {
  const canEdit = role === 'owner' || role === 'editor';
  const [aiStatus, setAiStatus] = useState<AiStatusResponse | null>(null);
  const [byok, setByok] = useState<SavedByokState>(() => loadSavedByok());
  const [showModelConfig, setShowModelConfig] = useState<boolean>(() => !loadSavedByok().apiKey);
  const [privacyMode, setPrivacyMode] = useState<'full' | 'schema_only'>('full');
  const [autoBackupOnHighRisk, setAutoBackupOnHighRisk] = useState(true);
  const [testingConn, setTestingConn] = useState(false);
  const [connBadge, setConnBadge] = useState<{ ok: boolean; text: string } | null>(null);

  const [instruction, setInstruction] = useState('');
  const [proposing, setProposing] = useState(false);
  const [traceSteps, setTraceSteps] = useState<SheetAgentTraceStep[]>([]);
  const [assistantReply, setAssistantReply] = useState<string | null>(null);
  const [proposal, setProposal] = useState<PendingProposal | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const presets = aiStatus?.presets && aiStatus.presets.length > 0 ? aiStatus.presets : FALLBACK_PRESETS;

  useEffect(() => {
    try {
      localStorage.setItem(BYOK_STORAGE_KEY, JSON.stringify(byok));
    } catch {
      // ignore
    }
  }, [byok]);

  useEffect(() => {
    let cancelled = false;
    void api
      .getAiStatus()
      .then((st) => {
        if (!cancelled) {
          setAiStatus(st);
          if (st.enabled && !loadSavedByok().apiKey) {
            setByok((prev) => ({ ...prev, useCustom: false }));
            setShowModelConfig(false);
          }
        }
      })
      .catch(() => {
        if (!cancelled) {
          setAiStatus({ enabled: false, localOnly: false, allowClientByok: true, providerHost: '', model: '' });
        }
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const getEffectiveProviderOverride = (): Partial<AiProviderConfig> | undefined => {
    if (!byok.useCustom) return undefined;
    if (!byok.baseUrl.trim() || !byok.model.trim()) return undefined;
    return {
      protocol: byok.protocol,
      baseUrl: byok.baseUrl.trim(),
      model: byok.model.trim(),
      apiKey: byok.apiKey.trim(),
    };
  };

  const handleSelectPreset = (presetId: string) => {
    if (presetId === '__server__') {
      setByok((prev) => ({ ...prev, useCustom: false, presetId }));
      setConnBadge(null);
      return;
    }
    const found = presets.find((p) => p.id === presetId);
    if (!found) return;
    setByok((prev) => ({
      ...prev,
      useCustom: true,
      presetId: found.id,
      protocol: found.protocol,
      baseUrl: found.baseUrl,
      model: found.defaultModel,
    }));
    setConnBadge(null);
  };

  const handleTestConnection = async () => {
    setTestingConn(true);
    setConnBadge(null);
    setErrorMsg(null);
    try {
      const res = await api.testAiConnection(userId, getEffectiveProviderOverride());
      setConnBadge({
        ok: true,
        text: `已连通 ${res.model}（${res.latencyMs}ms）`,
      });
      onNotify(`模型 ${res.model} 连通测试成功（${res.latencyMs}ms）`, 'success');
    } catch (err) {
      const msg = (err as Error).message || '连通测试失败';
      setConnBadge({ ok: false, text: msg });
    } finally {
      setTestingConn(false);
    }
  };

  // ==================== Tier 0 Offline Deterministic Transforms ====================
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
    const sid =
      activeSheetSelection?.sheetId && snap.sheets[activeSheetSelection.sheetId]
        ? activeSheetSelection.sheetId
        : snap.activeSheetId && snap.sheets[snap.activeSheetId]
          ? snap.activeSheetId
          : snap.sheetOrder[0];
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
    const sid =
      activeSheetSelection?.sheetId && snap.sheets[activeSheetSelection.sheetId]
        ? activeSheetSelection.sheetId
        : snap.activeSheetId && snap.sheets[snap.activeSheetId]
          ? snap.activeSheetId
          : snap.sheetOrder[0];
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

  // ==================== Tier 1 Multi-Model AI Execution ====================
  const handleRunSheetAgent = async () => {
    const trimmed = instruction.trim();
    if (!trimmed || proposing) return;
    setProposing(true);
    setErrorMsg(null);
    setProposal(null);
    setAssistantReply(null);
    setTraceSteps([]);

    try {
      const capturedStateHash = computeDocFingerprint(ydoc);
      const stateV2 = Y.encodeStateAsUpdateV2(ydoc);
      const yjsStateV2Base64 = stateV2.byteLength <= 4 * 1024 * 1024 ? uint8ToBase64(stateV2) : undefined;

      const res = await api.runSheetAgentStream(
        userId,
        {
          docId,
          instruction: trimmed,
          activeSheetName: activeSheetSelection?.sheetName,
          selectedRangeA1: activeSheetSelection
            ? `${activeSheetSelection.sheetName}!${activeSheetSelection.rangeA1}`
            : undefined,
          privacyMode,
          provider: getEffectiveProviderOverride(),
          yjsStateV2Base64,
        },
        (step) => {
          setTraceSteps((prev) => [...prev, step]);
        },
      );

      setAssistantReply(res.assistantMessage);

      if (res.operations && res.operations.length > 0) {
        const diff = res.diffPreview;
        const previewLines: string[] = [
          ...(diff?.summaryLines ?? []).map((l) => `• ${l}`),
          ...(diff?.cellDiffs ?? [])
            .slice(0, 12)
            .map((d) => `${d.sheetName}!${d.ref}: ${d.before} → ${d.after}`),
        ];
        const opsToApply: SheetToolOperation[] = res.operations;

        setProposal({
          source: 'llm',
          title: `AI 表格执行计划（${res.model}）`,
          summary: res.summary,
          previewLines: previewLines.length > 0 ? previewLines : [`共 ${opsToApply.length} 项结构化操作`],
          affectedRanges: diff?.affectedRanges,
          isHighRisk: diff?.isHighRisk,
          capturedEpoch: docEpoch,
          capturedStateHash,
          apply: () => {
            const applied = applySheetOperations(ydoc, opsToApply, {
              dryRun: false,
              origin: 'local-smart-transform',
            });
            return `已应用 ${applied.operationsApplied} 项表格操作（影响 ${applied.affectedCellCount} 格，支持 Ctrl+Z 撤销）`;
          },
        });
      }
    } catch (err) {
      setErrorMsg((err as Error).message || 'AI 表格代理执行失败');
    } finally {
      setProposing(false);
    }
  };

  const handleRequestLlmProposal = async () => {
    if (docType === 'sheet') {
      await handleRunSheetAgent();
      return;
    }
    const trimmed = instruction.trim();
    if (!trimmed || proposing) return;
    setProposing(true);
    setErrorMsg(null);
    setProposal(null);
    setAssistantReply(null);
    try {
      const capturedStateHash = computeDocFingerprint(ydoc);
      const selectionText = extractPlainTextExcerpt(ydoc, 4000);
      const res = await api.proposeAiTransform(userId, {
        docId,
        docType,
        instruction: trimmed,
        selectionText,
        provider: getEffectiveProviderOverride(),
      });

      if (res.proposedText) {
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

  const handleConfirmApply = async () => {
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
      if (proposal.isHighRisk && autoBackupOnHighRisk) {
        try {
          await api.createNamedSnapshot(userId, docId, `AI 批量操作前自动备份`, proposal.summary);
        } catch {
          // non-blocking if demo mode or transient error
        }
      }
      const msg = proposal.apply();
      setProposal(null);
      onNotify(msg, 'success');
    } catch (err) {
      setErrorMsg(`应用变更失败：${(err as Error).message}`);
    }
  };

  const activeModelSummary = byok.useCustom
    ? `${byok.model || '未填写模型'}（自定义 BYOK）`
    : aiStatus?.enabled
      ? `${aiStatus.model}（服务端默认）`
      : '请配置第三方模型';

  return (
    <aside className="side-drawer smart-transform-drawer" aria-label="智能助手与 AI 表格操盘手">
      <div className="drawer-header">
        <div className="drawer-title">
          <Sparkles size={16} color="#7C3AED" />
          <span>{docType === 'sheet' ? 'AI 表格操盘手' : '智能助手'}</span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
          {onOpenMcpModal && (
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              style={{ fontSize: 11.5, padding: '3px 7px' }}
              onClick={onOpenMcpModal}
              title="管理 MCP 服务与 API 令牌"
            >
              <Plug size={13} /> MCP
            </button>
          )}
          <button type="button" className="icon-btn" onClick={onClose} title="关闭抽屉">
            <X size={16} />
          </button>
        </div>
      </div>

      <div className="drawer-body smart-drawer-body">
        {!canEdit && (
          <div className="info-banner">当前为只读/批注角色，仅编辑者与所有者可应用文档变换。</div>
        )}

        {/* Multi-Model BYOK Third-Party AI Section */}
        <section className="smart-section">
          <div className="smart-section-head-row">
            <div className="smart-section-title">
              <Bot size={14} /> 第三方大模型接入（支持多步工具操表）
            </div>
            <button
              type="button"
              className="btn-link ai-config-toggle"
              onClick={() => setShowModelConfig((v) => !v)}
            >
              <Settings2 size={13} />
              {showModelConfig ? '收起模型设置' : '模型设置'}
              {showModelConfig ? <ChevronUp size={13} /> : <ChevronDown size={13} />}
            </button>
          </div>

          <div className="smart-ai-status ok" style={{ marginBottom: 8 }}>
            <span>当前引擎：{activeModelSummary}</span>
            {connBadge && (
              <span className={`ai-conn-pill ${connBadge.ok ? 'ok' : 'err'}`}>{connBadge.text}</span>
            )}
          </div>

          {showModelConfig && (
            <div className="ai-provider-panel">
              <label className="ai-field">
                <span>模型提供商预设</span>
                <select
                  className="text-input"
                  value={byok.useCustom ? byok.presetId : '__server__'}
                  onChange={(e) => handleSelectPreset(e.target.value)}
                >
                  {aiStatus?.enabled && (
                    <option value="__server__">服务端默认（{aiStatus.model}）</option>
                  )}
                  {presets.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.label} — {p.defaultModel}
                    </option>
                  ))}
                </select>
              </label>

              {byok.useCustom && (
                <>
                  <div className="ai-field-row">
                    <label className="ai-field" style={{ flex: 1 }}>
                      <span>协议格式</span>
                      <select
                        className="text-input"
                        value={byok.protocol}
                        onChange={(e) =>
                          setByok((prev) => ({
                            ...prev,
                            protocol: e.target.value as AiProviderProtocol,
                          }))
                        }
                      >
                        <option value="openai">OpenAI 兼容</option>
                        <option value="anthropic">Anthropic Claude</option>
                        <option value="gemini">Google Gemini 原生</option>
                      </select>
                    </label>
                    <label className="ai-field" style={{ flex: 1.4 }}>
                      <span>模型名称</span>
                      <input
                        type="text"
                        className="text-input"
                        value={byok.model}
                        placeholder="deepseek-chat / qwen-plus"
                        onChange={(e) => setByok((prev) => ({ ...prev, model: e.target.value }))}
                      />
                    </label>
                  </div>

                  <label className="ai-field">
                    <span>Base URL</span>
                    <input
                      type="text"
                      className="text-input"
                      value={byok.baseUrl}
                      placeholder="https://api.deepseek.com/v1"
                      onChange={(e) => setByok((prev) => ({ ...prev, baseUrl: e.target.value }))}
                    />
                  </label>

                  <label className="ai-field">
                    <span>API Key（本地 Ollama 可留空；仅存于当前浏览器）</span>
                    <input
                      type="password"
                      className="text-input"
                      value={byok.apiKey}
                      placeholder="sk-..."
                      onChange={(e) => setByok((prev) => ({ ...prev, apiKey: e.target.value }))}
                    />
                  </label>
                </>
              )}

              <div style={{ display: 'flex', gap: 6, justifyContent: 'space-between', alignItems: 'center' }}>
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  disabled={testingConn}
                  onClick={() => void handleTestConnection()}
                >
                  {testingConn ? <Loader2 size={13} className="spin-icon" /> : <Check size={13} />}
                  测试连通
                </button>
                {byok.apiKey && (
                  <button
                    type="button"
                    className="btn-link"
                    style={{ fontSize: 11.5 }}
                    onClick={() => setByok((prev) => ({ ...prev, apiKey: '' }))}
                  >
                    清空密钥
                  </button>
                )}
              </div>
            </div>
          )}

          {docType === 'sheet' && (
            <div className="ai-sheet-context-bar">
              <span className="badge">
                选区：{activeSheetSelection ? `${activeSheetSelection.sheetName}!${activeSheetSelection.rangeA1}` : '当前活动工作表'}
              </span>
              <label className="ai-privacy-toggle" title="开启后仅向模型发送表头列名和类型，不发送任何原始业务数据">
                <input
                  type="checkbox"
                  checked={privacyMode === 'schema_only'}
                  onChange={(e) => setPrivacyMode(e.target.checked ? 'schema_only' : 'full')}
                />
                <Lock size={11} />
                <span>仅传表头脱敏</span>
              </label>
            </div>
          )}

          {docType === 'sheet' && (
            <div className="ai-quick-prompts">
              {QUICK_SHEET_PROMPTS.map((q, idx) => (
                <button
                  key={idx}
                  type="button"
                  className="ai-quick-chip"
                  disabled={proposing}
                  onClick={() => setInstruction(q)}
                >
                  {q}
                </button>
              ))}
            </div>
          )}

          <div className="smart-ai-form">
            <textarea
              className="text-input"
              rows={3}
              disabled={!canEdit || proposing}
              placeholder={
                docType === 'sheet'
                  ? '用自然语言操控表格：例如「新增毛利率列并向下填充公式，将表头标蓝加粗、冻结首行，再按部门生成一张动态 SUMIF 汇总表」'
                  : '输入指令，例如：提炼当前文档核心结论并生成 3 条行动项...'
              }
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
              {proposing
                ? docType === 'sheet'
                  ? 'AI 正在探查表格并校验操作...'
                  : '正在生成修改建议...'
                : docType === 'sheet'
                  ? '执行 AI 规划与 Dry-Run 预览'
                  : '生成只读预览建议'}
            </button>
          </div>
        </section>

        {/* Live SSE Reasoning Trace */}
        {traceSteps.length > 0 && (
          <div className="ai-trace-box">
            <div className="ai-trace-title">AI 推理与工具调用轨迹</div>
            {traceSteps.map((s, idx) => (
              <div key={idx} className={`ai-trace-step ${s.kind}`}>
                <span className="ai-trace-dot" />
                <span>{s.summary}</span>
              </div>
            ))}
          </div>
        )}

        {assistantReply && (
          <div className="ai-reply-card">
            <strong>AI 回复：</strong>
            <div className="ai-reply-body">{assistantReply}</div>
          </div>
        )}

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
              <span className="badge">{proposal.source === 'llm' ? 'AI 规划' : '确定性变换'}</span>
            </div>
            <p className="smart-proposal-summary">{proposal.summary}</p>
            {proposal.affectedRanges && proposal.affectedRanges.length > 0 && (
              <div className="ai-range-chips">
                {proposal.affectedRanges.slice(0, 6).map((r) => (
                  <span key={r} className="badge subtle">
                    {r}
                  </span>
                ))}
              </div>
            )}
            <div className="smart-proposal-diff">
              {proposal.previewLines.map((line, i) => (
                <div key={i} className="smart-diff-line">
                  {line}
                </div>
              ))}
            </div>
            {proposal.isHighRisk && (
              <label className="ai-backup-check">
                <input
                  type="checkbox"
                  checked={autoBackupOnHighRisk}
                  onChange={(e) => setAutoBackupOnHighRisk(e.target.checked)}
                />
                <span>本次改动范围较大，应用前自动创建一个历史版本快照</span>
              </label>
            )}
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
                onClick={() => void handleConfirmApply()}
              >
                <Check size={14} /> 确认应用（支持 Ctrl+Z 撤销）
              </button>
            </div>
          </div>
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
                PDF 原文档不可篡改，支持在画布上使用高亮、墨迹与中文便利贴协同批注，也可通过 MCP 接口由外部 AI 自动落批注。
              </p>
            )}
          </div>
        </section>
      </div>
    </aside>
  );
}
