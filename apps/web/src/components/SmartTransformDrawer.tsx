import { useEffect, useState } from 'react';
import {
  type DocRole,
  type DocType,
  type PdfToolOperation,
  type SheetToolOperation,
  type SlideToolOperation,
  SlidesYjsModel,
  UniverYjsModel,
  type WordToolOperation,
  type WorkspaceToolAction,
  YDOC_ROOTS,
  applyPdfOperations,
  applySheetOperations,
  applySlideOperations,
  applyWordOperations,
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
  RotateCcw,
  Settings2,
  Sigma,
  Sparkles,
  Wand2,
  X,
  Zap,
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
  documentTitle: string;
  docEpoch: number;
  role: DocRole;
  userId: string;
  userName?: string;
  activeSheetSelection?: { sheetId: string; sheetName: string; rangeA1: string } | null;
  prefillPrompt?: string | null;
  onPrefillConsumed?: () => void;
  onDocumentTitleChanged?: (newTitle: string) => void;
  onWorkspaceMutated?: () => void;
  onOpenNewDoc?: (newDocId: string) => void;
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
  apply: () => Promise<string> | string;
}

interface ChatHistoryEntry {
  role: 'user' | 'assistant';
  content: string;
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

const QUICK_PROMPTS_BY_TYPE: Record<DocType, string[]> = {
  sheet: [
    '新建「经营可视化看板」工作表，用跨表活公式汇总核心指标，并插入柱状图、饼图与柱折组合图，最后自动适应列宽行高',
    '根据当前表格数据插入一张专业柱状图和一张占比环形图，并开启数值标签',
    '表头加粗标浅蓝居中、冻结表头行、给金额列加数据条条件格式，并自动适应列宽行高',
    '全面排查当前工作簿的公式错误（#VALUE!/#REF!/#DIV/0!）并修复为规范的数值活公式',
  ],
  doc: [
    '提炼全文核心要点，在文档开头插入执行摘要',
    '在末尾补充一份标准里程碑行动计划表格',
    '自动生成章节目录并清理全文多余空行',
    '润色并扩充当前文档的总结与风险控制章节',
  ],
  slide: [
    '新增一页「核心结论与下一步计划」总结幻灯片',
    '为第 1 页补充专业演讲者备注与亮点卡片',
    '基于现有幻灯片提炼 3 条管理层汇报要点并新增一页',
  ],
  pdf: [
    '在第 1 页顶部添加一条中文审阅便利贴，提醒核对关键条款',
    '总结当前已有的全部协同批注并列出待办事项',
  ],
};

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
 * Unified Full-Suite AI Copilot & Offline Smart Transform Drawer (v0.5.1):
 *  - Controls Excel (A1 ops + live Univer replay), Word, PPT, PDF, AND Workspace actions
 *    (rename document, move to org folder, create new doc, create snapshot, cross-doc reading).
 *  - Multi-turn chat memory, built-in domain Skill prompt, SSE reasoning trace, Dry-Run validation
 *    with self-correction, Schema-Only privacy toggle, optional auto-apply, and Ctrl+Z undo.
 */
export function SmartTransformDrawer({
  ydoc,
  docId,
  docType,
  documentTitle,
  docEpoch,
  role,
  userId,
  userName = '协作者',
  activeSheetSelection,
  prefillPrompt,
  onPrefillConsumed,
  onDocumentTitleChanged,
  onWorkspaceMutated,
  onOpenNewDoc,
  onOpenMcpModal,
  onClose,
  onNotify,
}: SmartTransformDrawerProps) {
  const canEdit = role === 'owner' || role === 'editor' || (docType === 'pdf' && role === 'commenter');
  const [aiStatus, setAiStatus] = useState<AiStatusResponse | null>(null);
  const [byok, setByok] = useState<SavedByokState>(() => loadSavedByok());
  const [showModelConfig, setShowModelConfig] = useState<boolean>(() => !loadSavedByok().apiKey);
  const [privacyMode, setPrivacyMode] = useState<'full' | 'schema_only'>('full');
  const [autoApply, setAutoApply] = useState(false);
  const [autoBackupOnHighRisk, setAutoBackupOnHighRisk] = useState(true);
  const [testingConn, setTestingConn] = useState(false);
  const [connBadge, setConnBadge] = useState<{ ok: boolean; text: string } | null>(null);

  const [instruction, setInstruction] = useState('');
  const [chatHistory, setChatHistory] = useState<ChatHistoryEntry[]>([]);
  const [proposing, setProposing] = useState(false);
  const [applying, setApplying] = useState(false);
  const [traceSteps, setTraceSteps] = useState<SheetAgentTraceStep[]>([]);
  const [assistantReply, setAssistantReply] = useState<string | null>(null);
  const [proposal, setProposal] = useState<PendingProposal | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const presets = aiStatus?.presets && aiStatus.presets.length > 0 ? aiStatus.presets : FALLBACK_PRESETS;

  // Reset conversation context when switching documents
  useEffect(() => {
    setChatHistory([]);
    setTraceSteps([]);
    setAssistantReply(null);
    setProposal(null);
    setErrorMsg(null);
  }, [docId]);

  // Accept prefilled prompt from toolbar quick actions (e.g. Formula Error Audit -> AI 1-click fix)
  useEffect(() => {
    if (prefillPrompt && prefillPrompt.trim()) {
      setInstruction(prefillPrompt.trim());
      onPrefillConsumed?.();
    }
  }, [prefillPrompt, onPrefillConsumed]);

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
      setConnBadge({ ok: true, text: `已连通 ${res.model}（${res.latencyMs}ms）` });
      onNotify(`模型 ${res.model} 连通测试成功（${res.latencyMs}ms）`, 'success');
    } catch (err) {
      setConnBadge({ ok: false, text: (err as Error).message || '连通测试失败' });
    } finally {
      setTestingConn(false);
    }
  };

  // ==================== Execute Workspace + Suite Plan ====================
  const executeStagedPlan = async (plan: {
    workspaceActions: WorkspaceToolAction[];
    sheetOps: SheetToolOperation[];
    wordOps: WordToolOperation[];
    slideOps: SlideToolOperation[];
    pdfOps: PdfToolOperation[];
    isHighRisk: boolean;
    summary: string;
  }): Promise<string> => {
    const doneMessages: string[] = [];

    if (plan.isHighRisk && autoBackupOnHighRisk) {
      try {
        await api.createNamedSnapshot(userId, docId, 'AI 批量操作前自动备份', plan.summary);
      } catch {
        // non-blocking
      }
    }

    // 1. Apply CRDT document operations locally (single undoable transaction -> instant live UI + collab broadcast!)
    if (plan.sheetOps.length > 0) {
      const res = applySheetOperations(ydoc, plan.sheetOps, {
        dryRun: false,
        origin: 'local-smart-transform',
      });
      doneMessages.push(res.summaryLines.join('；'));
    }
    if (plan.wordOps.length > 0) {
      const res = applyWordOperations(ydoc, plan.wordOps, {
        dryRun: false,
        origin: 'local-smart-transform',
      });
      doneMessages.push(res.summaryLines.join('；'));
    }
    if (plan.slideOps.length > 0) {
      const res = applySlideOperations(ydoc, plan.slideOps, {
        dryRun: false,
        origin: 'local-smart-transform',
      });
      doneMessages.push(res.summaryLines.join('；'));
    }
    if (plan.pdfOps.length > 0) {
      const res = applyPdfOperations(ydoc, plan.pdfOps, {
        authorId: userId,
        authorName: `${userName} (AI)`,
        dryRun: false,
        origin: 'local-smart-transform',
      });
      doneMessages.push(res.summaryLines.join('；'));
    }

    // 2. Apply Workspace REST actions (rename document, move to org folder, create new doc, create snapshot)
    let createdDocIdToOpen: string | null = null;
    for (const act of plan.workspaceActions) {
      if (act.action === 'rename_document') {
        await api.updateDoc(userId, docId, { title: act.title });
        ydoc.transact(() => {
          ydoc.getMap(YDOC_ROOTS.META).set('title', act.title);
        }, 'local-smart-transform');
        onDocumentTitleChanged?.(act.title);
        onWorkspaceMutated?.();
        doneMessages.push(`文件已重命名为「${act.title}」`);
      } else if (act.action === 'move_document') {
        await api.updateDoc(userId, docId, {
          parentFolderId: act.parentFolderId,
          forceMove: true,
        });
        onWorkspaceMutated?.();
        doneMessages.push(
          act.parentFolderId ? `已归档至「${act.orgName || '目标部门'}」` : '已设为未归类',
        );
      } else if (act.action === 'create_document') {
        const created = await api.createDoc(userId, {
          docType: act.docType,
          title: act.title,
          templateId: act.templateId,
          parentFolderId: act.parentFolderId ?? null,
        });
        createdDocIdToOpen = created.id;
        onWorkspaceMutated?.();
        doneMessages.push(`已新建文档「${created.title}」`);
      } else if (act.action === 'create_snapshot') {
        const snap = await api.createNamedSnapshot(userId, docId, act.label, act.description);
        doneMessages.push(`已创建快照 v${snap.versionNo}`);
      }
    }

    if (createdDocIdToOpen && onOpenNewDoc && plan.sheetOps.length === 0 && plan.wordOps.length === 0 && plan.slideOps.length === 0) {
      onOpenNewDoc(createdDocIdToOpen);
    }

    return doneMessages.length > 0 ? `已应用：${doneMessages.join('；')}` : '已完成 AI 操作';
  };

  // ==================== Unified Multi-Suite AI Agent Call ====================
  const handleRunAgent = async () => {
    const trimmed = instruction.trim();
    if (!trimmed || proposing) return;
    setProposing(true);
    setErrorMsg(null);
    setProposal(null);
    setAssistantReply(null);
    setTraceSteps([]);

    try {
      // Flush any buffered local Univer edits (32ms queue) before snapshotting
      window.dispatchEvent(new Event('office:flush-pending'));

      let stateV2 = Y.encodeStateAsUpdateV2(ydoc);
      // For spreadsheets, enrich a temporary isolated clone with Univer's live evaluated formula values
      // so DeepSeek sees exact calculated numbers AND real `#VALUE!`/`#DIV/0!` errors without mutating live CRDT!
      if (docType === 'sheet') {
        const evalDetail: {
          evaluatedCells?: Array<{ sheetId: string; row: number; col: number; v: string | number | boolean }>;
        } = {};
        window.dispatchEvent(new CustomEvent('office:collect-sheet-live-eval', { detail: evalDetail }));
        if (evalDetail.evaluatedCells && evalDetail.evaluatedCells.length > 0 && stateV2.byteLength <= 4 * 1024 * 1024) {
          const tempDoc = new Y.Doc();
          try {
            Y.applyUpdateV2(tempDoc, stateV2);
            const tempModel = new UniverYjsModel(tempDoc);
            const snap = tempModel.toWorkbookSnapshot();
            const bySheet = new Map<string, Array<{ row: number; col: number; cell: any }>>();
            for (const item of evalDetail.evaluatedCells) {
              const orig = snap.sheets[item.sheetId]?.cellData[item.row]?.[item.col];
              if (!orig || !orig.f) continue;
              let arr = bySheet.get(item.sheetId);
              if (!arr) {
                arr = [];
                bySheet.set(item.sheetId, arr);
              }
              arr.push({ row: item.row, col: item.col, cell: { ...orig, v: item.v } });
            }
            tempDoc.transact(() => {
              for (const [sid, updates] of bySheet.entries()) {
                tempModel.setRangeCells(sid, updates, 'ai-eval-inject');
              }
            }, 'ai-eval-inject');
            stateV2 = Y.encodeStateAsUpdateV2(tempDoc);
          } finally {
            tempDoc.destroy();
          }
        }
      }
      const yjsStateV2Base64 = stateV2.byteLength <= 4 * 1024 * 1024 ? uint8ToBase64(stateV2) : undefined;

      const res = await api.runSheetAgentStream(
        userId,
        {
          docId,
          docType,
          documentTitle,
          instruction: trimmed,
          history: chatHistory.slice(-6),
          activeSheetName: liveSheetName ?? activeSheetSelection?.sheetName,
          selectedRangeA1: activeSheetSelection
            ? `${liveSheetName ?? activeSheetSelection.sheetName}!${activeSheetSelection.rangeA1}`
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
      setChatHistory((prev) => [
        ...prev.slice(-8),
        { role: 'user', content: trimmed },
        { role: 'assistant', content: res.assistantMessage || res.summary },
      ]);
      setInstruction('');

      const sheetOps = res.operations ?? [];
      const wordOps = res.wordOperations ?? [];
      const slideOps = res.slideOperations ?? [];
      const pdfOps = res.pdfOperations ?? [];
      const workspaceActions = res.workspaceActions ?? [];
      const hasAnyChanges =
        sheetOps.length > 0 ||
        wordOps.length > 0 ||
        slideOps.length > 0 ||
        pdfOps.length > 0 ||
        workspaceActions.length > 0;

      if (hasAnyChanges) {
        const diff = res.diffPreview;
        const planData = {
          workspaceActions,
          sheetOps,
          wordOps,
          slideOps,
          pdfOps,
          isHighRisk: Boolean(res.isHighRisk || diff?.isHighRisk),
          summary: res.summary,
        };

        if (autoApply && !planData.isHighRisk) {
          const msg = await executeStagedPlan(planData);
          onNotify(msg, 'success');
        } else {
          const previewLines: string[] = [
            ...(res.summaryLines ?? diff?.summaryLines ?? []).map((l) => `• ${l}`),
            ...(diff?.cellDiffs ?? [])
              .slice(0, 12)
              .map((d) => `${d.sheetName}!${d.ref}: ${d.before} → ${d.after}`),
          ];
          setProposal({
            source: 'llm',
            title: `AI 执行计划（${res.model}）`,
            summary: res.summary,
            previewLines: previewLines.length > 0 ? previewLines : ['已规划结构化文档操作'],
            affectedRanges: diff?.affectedRanges,
            isHighRisk: planData.isHighRisk,
            capturedEpoch: docEpoch,
            apply: () => executeStagedPlan(planData),
          });
        }
      }
    } catch (err) {
      setErrorMsg((err as Error).message || 'AI 代理执行失败');
    } finally {
      setProposing(false);
    }
  };

  // ==================== Tier 0 Offline Deterministic Transforms ====================
  const buildWordTocProposal = () => {
    setErrorMsg(null);
    try {
      const dry = applyWordOperations(ydoc, [{ op: 'generate_toc' }], { dryRun: true });
      setProposal({
        source: 'offline',
        title: '在文档顶部生成章节目录（TOC）',
        summary: dry.summaryLines.join('；'),
        previewLines: dry.summaryLines,
        capturedEpoch: docEpoch,
        apply: () => {
          const res = applyWordOperations(ydoc, [{ op: 'generate_toc' }], {
            dryRun: false,
            origin: 'local-smart-transform',
          });
          return res.summaryLines.join('；');
        },
      });
    } catch (err) {
      setErrorMsg((err as Error).message);
    }
  };

  const buildWordCleanupProposal = () => {
    setErrorMsg(null);
    try {
      const dry = applyWordOperations(ydoc, [{ op: 'cleanup_empty_lines' }], { dryRun: true });
      if (dry.summaryLines[0]?.includes('清理 0 处')) {
        setErrorMsg('当前文档排版整洁，未发现连续多余空行。');
        return;
      }
      setProposal({
        source: 'offline',
        title: '清理多余连续空行',
        summary: dry.summaryLines.join('；'),
        previewLines: dry.summaryLines,
        capturedEpoch: docEpoch,
        apply: () => {
          const res = applyWordOperations(ydoc, [{ op: 'cleanup_empty_lines' }], {
            dryRun: false,
            origin: 'local-smart-transform',
          });
          return res.summaryLines.join('；');
        },
      });
    } catch (err) {
      setErrorMsg((err as Error).message);
    }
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

    setProposal({
      source: 'offline',
      title: `清洗「${sheet.name}」首尾空白字符`,
      summary: `检测到 ${fixes.length} 个单元格含多余空格，将保留原样式一次性清洗`,
      previewLines: fixes
        .slice(0, 10)
        .map((f) => `${colLetters(f.col)}${f.row + 1}: "${f.before}" → "${f.after}"`),
      capturedEpoch: docEpoch,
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
    setProposal({
      source: 'offline',
      title: `为「${sheet.name}」追加动态 SUM 汇总行`,
      summary: `将在第 ${targetRow + 1} 行自动写入 ${cols.length} 个动态汇总公式（支持 Ctrl+Z 撤销）`,
      previewLines: updates.slice(0, 10).map((u) => `${colLetters(u.col)}${u.row + 1}: ${u.cell.f ?? u.cell.v}`),
      capturedEpoch: docEpoch,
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
    setProposal({
      source: 'offline',
      title: '左对齐首张幻灯片内容元素',
      summary: `将「${first.title || '第 1 页'}」中 ${editableEls.length} 个元素统一左对齐至 x=${targetX}px 基准线`,
      previewLines: editableEls.slice(0, 8).map((e) => `${e.type} (${Math.round(e.x)}px → ${targetX}px)`),
      capturedEpoch: docEpoch,
      apply: () => {
        ydoc.transact(() => {
          for (const el of editableEls) {
            model.updateElement(first.id, el.id, { x: targetX });
          }
        }, 'local-smart-transform');
        return `已将 ${editableEls.length} 个元素对齐至 x=${targetX}px`;
      },
    });
  };

  const handleConfirmApply = async () => {
    if (!proposal || applying) return;
    if (!canEdit) {
      setErrorMsg('当前角色权限为只读，拒绝写入文档。');
      return;
    }
    if (proposal.capturedEpoch !== docEpoch) {
      setErrorMsg('文档已发生版本回滚（纪元变更），请重新生成建议后再应用。');
      setProposal(null);
      return;
    }
    setApplying(true);
    setErrorMsg(null);
    try {
      const msg = await proposal.apply();
      setProposal(null);
      onNotify(msg, 'success');
    } catch (err) {
      setErrorMsg(`应用变更失败：${(err as Error).message}`);
    } finally {
      setApplying(false);
    }
  };

  const activeModelSummary = byok.useCustom
    ? `${byok.model || '未填写模型'}（自定义 BYOK）`
    : aiStatus?.enabled
      ? `${aiStatus.model}（服务端默认）`
      : '请配置第三方模型';

  const suiteTitle =
    docType === 'sheet'
      ? 'AI 表格操盘手'
      : docType === 'doc'
        ? 'AI 文档助手'
        : docType === 'slide'
          ? 'AI 演示助手'
          : 'AI 审阅助手';

  const liveSheetName =
    docType === 'sheet'
      ? (() => {
          try {
            const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
            if (activeSheetSelection?.sheetId && snap.sheets[activeSheetSelection.sheetId]) {
              return snap.sheets[activeSheetSelection.sheetId].name;
            }
            const activeSid =
              snap.activeSheetId && snap.sheets[snap.activeSheetId]
                ? snap.activeSheetId
                : snap.sheetOrder[0];
            return activeSid ? snap.sheets[activeSid]?.name : activeSheetSelection?.sheetName;
          } catch {
            return activeSheetSelection?.sheetName;
          }
        })()
      : undefined;

  const quickPrompts = QUICK_PROMPTS_BY_TYPE[docType] ?? QUICK_PROMPTS_BY_TYPE.sheet;

  return (
    <aside className="side-drawer smart-transform-drawer" aria-label="AI 全家桶智能助手">
      <div className="drawer-header">
        <div className="drawer-title">
          <Sparkles size={16} color="#7C3AED" />
          <span>{suiteTitle}</span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
          {chatHistory.length > 0 && (
            <button
              type="button"
              className="icon-btn"
              onClick={() => {
                setChatHistory([]);
                setAssistantReply(null);
                setTraceSteps([]);
                setProposal(null);
              }}
              title="清空多轮对话记忆"
            >
              <RotateCcw size={14} />
            </button>
          )}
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
          <div className="info-banner">当前为只读角色，仅编辑者与所有者可应用文档变更。</div>
        )}

        {/* Multi-Model BYOK Third-Party AI Section */}
        <section className="smart-section">
          <div className="smart-section-head-row">
            <div className="smart-section-title">
              <Bot size={14} /> 第三方大模型接入（全文档 + 工作区控制）
            </div>
            <button
              type="button"
              className="btn-link ai-config-toggle"
              onClick={() => setShowModelConfig((v) => !v)}
            >
              <Settings2 size={13} />
              {showModelConfig ? '收起设置' : '模型设置'}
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

          <div className="ai-sheet-context-bar">
            {docType === 'sheet' ? (
              <span className="badge">
                {documentTitle} · {activeSheetSelection ? `${liveSheetName ?? activeSheetSelection.sheetName}!${activeSheetSelection.rangeA1}` : liveSheetName || '活动工作表'}
              </span>
            ) : (
              <span className="badge">当前文件：{documentTitle}</span>
            )}
            <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
              {docType === 'sheet' && (
                <label className="ai-privacy-toggle" title="仅发送表头与数据类型，不发送任何原始业务数字">
                  <input
                    type="checkbox"
                    checked={privacyMode === 'schema_only'}
                    onChange={(e) => setPrivacyMode(e.target.checked ? 'schema_only' : 'full')}
                  />
                  <Lock size={11} />
                  <span>仅传表头</span>
                </label>
              )}
              <label className="ai-privacy-toggle" title="开启后，非高危操作校验通过将直接自动生效（仍支持 Ctrl+Z 撤销）">
                <input
                  type="checkbox"
                  checked={autoApply}
                  onChange={(e) => setAutoApply(e.target.checked)}
                />
                <Zap size={11} />
                <span>自动应用</span>
              </label>
            </div>
          </div>

          <div className="ai-quick-prompts">
            {quickPrompts.map((q, idx) => (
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

          <div className="smart-ai-form">
            <textarea
              className="text-input"
              rows={3}
              disabled={!canEdit || proposing}
              placeholder={
                docType === 'sheet'
                  ? '输入任意自然语言指令（支持改文件名、重命名/新建工作表、写公式、美化样式、冻结窗格、归档部门等）'
                  : '输入自然语言指令（支持编辑正文/表格/PPT页面/PDF批注、重命名文件、归档部门或跨文档参考）'
              }
              value={instruction}
              onKeyDown={(e) => {
                if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                  e.preventDefault();
                  void handleRunAgent();
                }
              }}
              onChange={(e) => setInstruction(e.target.value)}
            />
            <button
              type="button"
              className="btn btn-primary btn-sm"
              disabled={!canEdit || proposing || !instruction.trim()}
              onClick={() => void handleRunAgent()}
            >
              {proposing ? <Loader2 size={14} className="spin-icon" /> : <Sparkles size={14} />}
              {proposing
                ? 'AI 正在探查文档并干跑校验...'
                : autoApply
                  ? '执行 AI 指令并自动应用（Ctrl+Enter）'
                  : '执行 AI 规划与 Dry-Run 预览（Ctrl+Enter）'}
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
            <strong>AI 回复{chatHistory.length > 2 ? `（已记住 ${Math.floor(chatHistory.length / 2)} 轮对话）` : ''}：</strong>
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
                disabled={applying}
                onClick={() => setProposal(null)}
              >
                放弃
              </button>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={!canEdit || applying}
                onClick={() => void handleConfirmApply()}
              >
                {applying ? <Loader2 size={14} className="spin-icon" /> : <Check size={14} />}
                {applying ? '正在应用...' : '确认应用（支持 Ctrl+Z 撤销）'}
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
                上方 AI 助手可直接向 PDF 任意页添加中文审阅便利贴、高亮批注，或把文件重命名与归档至对应部门。
              </p>
            )}
          </div>
        </section>
      </div>
    </aside>
  );
}
