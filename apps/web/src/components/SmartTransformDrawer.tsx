import { useEffect, useRef, useState } from 'react';
import {
  AI_EXPERT_NAMES,
  AI_EXPERTS_BY_DOC,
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
  preflightOfficeOperations,
  preflightYDocMutation,
} from '@online-office/shared-schema';
import * as Y from 'yjs';
import {
  AlertTriangle,
  ArrowUp,
  Blocks,
  ChevronRight,
  FolderOpen,
  ShieldCheck,
  Check,
  ChevronDown,
  Eraser,
  LayoutGrid,
  ListTree,
  Loader2,
  Lock,
  Plug,
  Maximize2,
  MessageSquareText,
  Minimize2,
  Trash2,
  Settings2,
  Sigma,
  Sparkles,
  Wand2,
  X,
} from 'lucide-react';
import {
  type AiExpertId,
  type AiMcpTool,
  type AiProviderConfig,
  type AiProviderPreset,
  type AiProviderProtocol,
  type AiStatusResponse,
  type SheetAgentTraceStep,
  api,
} from '../api';
import { DOC_TYPE_SHORT_LABELS, ROLE_LABELS } from '../i18n';
import { IS_DEMO_MODE } from '../demo/localDemoBackend';
import { EXPERTS, MCP_READ_TOOLS, readAssistantChoices } from './aiLibrary';
import { ExpertLibrary, ExpertSelection } from './ExpertLibrary';
import { ExpertAvatar } from './ExpertAvatar';
import {
  AssistantConversation,
  type AssistantTurn,
  modelHistory,
  rememberConversation,
  restoreConversation,
} from './AssistantConversation';
import './AiAssistant.css';

interface SmartTransformDrawerProps {
  ydoc: Y.Doc;
  docId: string;
  docType: DocType;
  documentTitle: string;
  orgPath: string[];
  docEpoch: number;
  role: DocRole;
  userId: string;
  userName?: string;
  activeSheetSelection?: { sheetId: string; sheetName: string; rangeA1: string } | null;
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
  appliedReply?: string;
  apply: (backup: boolean) => Promise<string> | string;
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

const ROLE_ACCESS: Record<DocRole, string> = {
  owner: '可编辑、评论和管理权限',
  editor: '可编辑和评论',
  commenter: '可查看和评论',
  viewer: '仅可查看',
};

type AssistantView = 'chat' | 'experts' | 'tools' | 'settings' | 'history';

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

/** Shared, non-modal assistant. All writes use the existing workspace and Yjs operations. */
export function SmartTransformDrawer({
  ydoc,
  docId,
  docType,
  documentTitle,
  orgPath,
  docEpoch,
  role,
  userId,
  userName = '协作者',
  activeSheetSelection,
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
  const [view, setView] = useState<AssistantView>('chat');
  const [expanded, setExpanded] = useState(false);
  const suiteId = AI_EXPERTS_BY_DOC[docType][0];
  const choiceKey = `online-office:assistant:${userId}:${docId}:${docEpoch}`;
  const [initial] = useState(() => readAssistantChoices(choiceKey, docType));
  const [selectedExperts, setSelectedExperts] = useState<AiExpertId[]>(initial.expertIds);
  const expertIds: AiExpertId[] = selectedExperts.length ? selectedExperts : [suiteId];
  const expertNames = expertIds.map((id) => AI_EXPERT_NAMES[id]).join('、');
  const [selectedTools, setSelectedTools] = useState<AiMcpTool[]>(initial.tools);
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const paneRef = useRef<HTMLElement>(null);
  const scrollRef = useRef<HTMLDivElement>(null);
  const followLatest = useRef(true);
  const controllerRef = useRef<AbortController | null>(null);
  const [privacyMode, setPrivacyMode] = useState<'full' | 'schema_only'>(initial.headersOnly ? 'schema_only' : 'full');
  const [autoApply, setAutoApply] = useState(false);
  const [autoBackupOnHighRisk, setAutoBackupOnHighRisk] = useState(true);
  const [testingConn, setTestingConn] = useState(false);
  const [connBadge, setConnBadge] = useState<{ ok: boolean; text: string } | null>(null);

  const [instruction, setInstruction] = useState('');
  const conversationKey = `${choiceKey}:${role}`;
  const [turns, setTurns] = useState<AssistantTurn[]>(() => restoreConversation(ydoc, conversationKey));
  const providerKey = byok.useCustom
    ? JSON.stringify([byok.protocol, byok.baseUrl.trim(), byok.model.trim()])
    : `server:${aiStatus?.model}`;
  const history = modelHistory(turns, providerKey);
  const [proposing, setProposing] = useState(false);
  const [applying, setApplying] = useState(false);
  const [proposal, setProposal] = useState<PendingProposal | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const presets = aiStatus?.presets && aiStatus.presets.length > 0 ? aiStatus.presets : FALLBACK_PRESETS;

  const busy = proposing || applying;
  const canRun = canEdit && !IS_DEMO_MODE;
  const enabledMcpTools = selectedTools.filter((id) =>
    canRun && !(id === 'office_read_doc' && privacyMode === 'schema_only'),
  );
  const updateLastTurn = (patch: Partial<AssistantTurn>) => {
    setTurns((prev) => prev.map((turn, i) => i === prev.length - 1 ? { ...turn, ...patch } : turn));
  };
  const excludePriorContext = () => {
    setTurns((prev) => prev.map((turn) => ({ ...turn, excluded: true })));
  };
  const discardProposal = () => {
    if (proposal?.source === 'llm') updateLastTurn({ status: 'discarded' });
    setProposal(null);
    setErrorMsg(null);
  };
  useEffect(() => {
    rememberConversation(ydoc, conversationKey, turns);
  }, [ydoc, conversationKey, turns]);

  // The workspace remounts for a different file, user, role or epoch.
  useEffect(() => {
    paneRef.current?.focus({ preventScroll: true });
    return () => controllerRef.current?.abort();
  }, []);

  useEffect(() => {
    try {
      sessionStorage.setItem(choiceKey, JSON.stringify({
        expertIds: selectedExperts, tools: selectedTools, headersOnly: privacyMode === 'schema_only',
      }));
    } catch {
      // Storage is optional. Keep the current in-memory choices.
    }
  }, [choiceKey, selectedExperts, selectedTools, privacyMode]);

  useEffect(() => {
    const scroller = scrollRef.current;
    if (scroller && view === 'chat' && (followLatest.current || errorMsg)) {
      scroller.scrollTop = scroller.scrollHeight;
    }
  }, [view, turns, proposal, errorMsg, expanded]);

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
          setByok((prev) => {
            if (st.allowClientByok === false || (st.enabled && !prev.apiKey && prev.presetId !== 'ollama')) {
              return { ...prev, useCustom: false };
            }
            if (!st.enabled && !prev.useCustom) return { ...prev, useCustom: true, presetId: 'deepseek' };
            return prev;
          });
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
  }, backup = autoBackupOnHighRisk): Promise<string> => {
    const doneMessages: string[] = [];

    // Revalidate the complete CRDT batch immediately before mutation. The API response is
    // advisory and the live document may have changed while the proposal was open.
    preflightOfficeOperations(
      ydoc,
      {
        sheetOps: plan.sheetOps,
        wordOps: plan.wordOps,
        slideOps: plan.slideOps,
        pdfOps: plan.pdfOps,
      },
      { authorId: userId, authorName: `${userName} (AI)` },
      'local-smart-transform-preflight',
    );

    if (plan.isHighRisk && backup) {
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
  const handleRunAgent = async (question = instruction) => {
    const trimmed = question.trim();
    if (!trimmed || busy || proposal || !canRun) return;
    if (!modelReady) {
      setInstruction(trimmed);
      setView('settings');
      return;
    }
    const controller = new AbortController();
    followLatest.current = true;
    setView('chat');
    controllerRef.current = controller;
    setProposing(true);
    setErrorMsg(null);
    if (question === instruction) setInstruction('');
    const steps: SheetAgentTraceStep[] = [];
    setTurns((prev) => [...prev.slice(-29), {
      question: trimmed, expert: expertNames, selection, status: 'running',
      reply: '', steps: [], provider: providerKey,
    }]);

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
          expertIds,
          enabledMcpTools,
          history,
          activeSheetName: liveSheetName,
          selectedRangeA1: selection || undefined,
          privacyMode,
          provider: getEffectiveProviderOverride(),
          yjsStateV2Base64,
        },
        (step) => {
          if (controller.signal.aborted) return;
          steps.push(step);
          updateLastTurn({ steps: [...steps] });
        },
        controller.signal,
      );
      if (controller.signal.aborted) return;

      updateLastTurn({
        reply: res.assistantMessage || res.summary,
        status: res.outcome === 'incomplete' ? 'incomplete' : 'answered',
        changes: res.summaryLines,
      });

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
        const charts = sheetOps.filter((op) => op.op === 'add_chart');
        const targets = new Set(charts.map((op) => op.sheetName));
        const location = targets.size === 1 && charts[0]?.sheetName ? `在「${charts[0].sheetName}」` : '';
        const chartNames = charts.map((chart) => `「${chart.title}」`).join('、');
        const appliedReply = charts.length
          ? `已${location}添加${charts.length > 1 ? ` ${charts.length} 张图表，分别为` : '图表'}${chartNames}。`
          : '已应用预览中的变更。';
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
          setApplying(true);
          const msg = await executeStagedPlan(planData);
          updateLastTurn({ status: 'applied', reply: appliedReply });
          onNotify(msg, 'success');
        } else {
          updateLastTurn({ status: 'pending' });
          const previewLines: string[] = [
            ...(res.summaryLines ?? diff?.summaryLines ?? []).map((l) => `• ${l}`),
            ...(diff?.cellDiffs ?? [])
              .slice(0, 12)
              .map((d) => `${d.sheetName}!${d.ref}: ${d.before} → ${d.after}`),
          ];
          setProposal({
            source: 'llm',
            title: '变更预览',
            summary: res.summary,
            appliedReply,
            previewLines: previewLines.length > 0 ? previewLines : ['已规划结构化文档操作'],
            affectedRanges: diff?.affectedRanges,
            isHighRisk: planData.isHighRisk,
            capturedEpoch: docEpoch,
            apply: (backup) => executeStagedPlan(planData, backup),
          });
        }
      }
    } catch (err) {
      if (!controller.signal.aborted) {
        updateLastTurn({ status: 'failed', reply: (err as Error).message || 'AI 助手请求失败' });
      }
    } finally {
      if (controller.signal.aborted) updateLastTurn({ status: 'stopped', reply: '已停止本次请求。' });
      controllerRef.current = null;
      setApplying(false);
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
          preflightOfficeOperations(
            ydoc,
            { sheetOps: [], wordOps: [{ op: 'generate_toc' }], slideOps: [], pdfOps: [] },
            { authorId: userId, authorName: `${userName} (AI)` },
            'local-smart-transform-preflight',
          );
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
          preflightOfficeOperations(
            ydoc,
            { sheetOps: [], wordOps: [{ op: 'cleanup_empty_lines' }], slideOps: [], pdfOps: [] },
            { authorId: userId, authorName: `${userName} (AI)` },
            'local-smart-transform-preflight',
          );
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
        const cells = fixes.map((f) => ({ row: f.row, col: f.col, cell: f.cell }));
        preflightYDocMutation(ydoc, (targetDoc) => {
          new UniverYjsModel(targetDoc).setRangeCells(sid, cells, 'local-smart-transform-preflight');
        });
        model.setRangeCells(sid, cells, 'local-smart-transform');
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
        preflightYDocMutation(ydoc, (targetDoc) => {
          new UniverYjsModel(targetDoc).setRangeCells(sid, updates, 'local-smart-transform-preflight');
        });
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
        preflightYDocMutation(ydoc, (targetDoc) => {
          const targetModel = new SlidesYjsModel(targetDoc);
          for (const el of editableEls) {
            targetModel.updateElement(first.id, el.id, { x: targetX });
          }
        });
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
      if (proposal.source === 'llm') updateLastTurn({ status: 'discarded' });
      setProposal(null);
      return;
    }
    setApplying(true);
    setErrorMsg(null);
    try {
      const msg = await proposal.apply(autoBackupOnHighRisk);
      if (proposal.source === 'llm') updateLastTurn({ status: 'applied', reply: proposal.appliedReply ?? msg });
      setProposal(null);
      onNotify(msg, 'success');
    } catch (err) {
      setErrorMsg(`应用变更失败：${(err as Error).message}`);
    } finally {
      setApplying(false);
    }
  };

  const modelReady = byok.useCustom
    ? aiStatus?.allowClientByok !== false && Boolean(byok.baseUrl.trim() && byok.model.trim()) &&
      (Boolean(byok.apiKey.trim()) || byok.presetId === 'ollama' || !presets.some((p) =>
        p.requiresKey && p.baseUrl === byok.baseUrl.trim(),
      ))
    : Boolean(aiStatus?.enabled);
  const modelName = IS_DEMO_MODE ? '离线演示' : modelReady
    ? (byok.useCustom ? byok.model : aiStatus?.model)
    : '配置模型';
  const folderPath = orgPath?.length ? orgPath.join(' / ') : '未归类文档';
  const permission = role === 'commenter' && docType === 'pdf' ? '可查看和添加批注' : ROLE_ACCESS[role];
  const suiteName = DOC_TYPE_SHORT_LABELS[docType];
  const liveSheetName = (() => {
    if (docType !== 'sheet') return undefined;
    const workbook = ydoc.getMap(YDOC_ROOTS.WORKBOOK);
    const sheets = workbook.get('sheets') as Y.Map<Y.Map<unknown>> | undefined;
    const order = workbook.get('sheetOrder') as Y.Array<string> | undefined;
    const sid = activeSheetSelection?.sheetId ?? String(workbook.get('activeSheetId') ?? order?.get(0) ?? '');
    const meta = sheets?.get(sid)?.get('meta') as Y.Map<string> | undefined;
    return meta?.get('name') ?? activeSheetSelection?.sheetName;
  })();
  const selection = docType === 'sheet' && activeSheetSelection && liveSheetName
    ? `${liveSheetName}!${activeSheetSelection.rangeA1}`
    : '';
  const switchView = (next: AssistantView) => {
    if (!selectedExperts.length) setSelectedExperts([suiteId]);
    followLatest.current = true;
    setView(next);
    if (next === 'chat') requestAnimationFrame(() => inputRef.current?.focus({ preventScroll: true }));
  };
  const clearConversation = () => {
    setTurns([]);
    setErrorMsg(null);
    setInstruction('');
    switchView('chat');
  };
  const locked = busy || Boolean(proposal);
  const prompts = expertIds.length === 1
    ? EXPERTS[expertIds[0]].prompts
    : expertIds.map((id) => EXPERTS[id].prompts[0]);
  const suggestions = canRun && (
    <div className="assistant-suggestions" aria-label="常用指令">
      {prompts.map(([label, prompt]) => (
        <button key={prompt} type="button" disabled={locked} title={prompt}
          onClick={() => {
            setInstruction(prompt);
            switchView('chat');
          }}>
          {label}<ChevronRight size={13} />
        </button>
      ))}
    </div>
  );

  return (
    <aside
      className="ai-assistant"
      data-expanded={expanded}
      data-view={view}
      ref={paneRef}
      tabIndex={-1}
      role="dialog"
      aria-label="AI 助手"
      onKeyDown={(e) => {
        if (e.key === 'Escape' && !e.nativeEvent.isComposing) {
          e.preventDefault();
          e.stopPropagation();
          if (view !== 'chat') switchView('chat');
          else if (!applying) onClose();
        }
      }}
    >
      <header className="assistant-header">
        <span className="assistant-mark"><Sparkles size={18} /></span>
        <strong>AI 助手</strong>
        <div className="assistant-actions">
          {canRun && <button type="button" className="assistant-model" onClick={() => switchView(view === 'settings' ? 'chat' : 'settings')}
            aria-label="模型设置" title={`模型设置 · ${modelName}`} aria-expanded={view === 'settings'} disabled={locked}>
            <Settings2 size={14} /><span>{modelName}</span><ChevronDown size={12} />
          </button>}
          <button type="button" className="icon-btn assistant-expand" onClick={() => setExpanded((val) => !val)}
            aria-label={expanded ? '还原窗口' : '放大窗口'} title={expanded ? '还原窗口' : '放大窗口'}>
            {expanded ? <Minimize2 size={16} /> : <Maximize2 size={16} />}
          </button>
          <button type="button" className="icon-btn" onClick={onClose} disabled={applying} aria-label="关闭 AI 助手" title="关闭 AI 助手">
            <X size={18} />
          </button>
        </div>
      </header>
      <div className="assistant-context">
        <div className="assistant-file">
          <span className="suite-chip" data-suite={suiteId}>{suiteName}</span>
          <strong title={documentTitle}>{documentTitle}</strong>
          {selection && <span className="assistant-range" title={selection}>{selection}</span>}
        </div>
        <div className="assistant-meta">
          <div className="assistant-location" title={`所在文件夹 · ${folderPath}`}>
            <FolderOpen size={14} /><b dir="auto">{orgPath?.at(-1) || folderPath}</b>
          </div>
          <div className="assistant-access" title={permission}>
            <ShieldCheck size={14} /><span>{ROLE_LABELS[role]}</span>
            <small>{permission}</small>
          </div>
        </div>
      </div>
      <nav className="assistant-nav" aria-label="AI 助手功能">
        <button type="button" aria-pressed={view === 'chat'} onClick={() => switchView('chat')}>
          <MessageSquareText size={15} />对话
        </button>
        <button type="button" aria-pressed={view === 'experts'} disabled={locked} onClick={() => switchView('experts')}>
          <Blocks size={15} />专家库{expertIds.length > 1 && <span className="assistant-count">{expertIds.length}</span>}
        </button>
        <button type="button" aria-pressed={view === 'tools'} disabled={locked} onClick={() => switchView('tools')}>
          <Plug size={15} />MCP 库<span className="assistant-count">{enabledMcpTools.length}</span>
        </button>
        {canRun && (
          <button type="button" className="assistant-history" aria-pressed={view === 'history'}
            onClick={() => switchView(view === 'history' ? 'chat' : 'history')} title="查看下一次请求会携带的历史问答">
            上下文<span className="assistant-count">{history.length / 2}</span>
          </button>
        )}
      </nav>
      <div className="assistant-scroll" key={view} ref={scrollRef}
        onScroll={(e) => {
          const el = e.currentTarget;
          if (view === 'chat') followLatest.current = el.scrollHeight - el.scrollTop - el.clientHeight < 36;
        }}>
        {view === 'history' && (
          <>
            <div className="assistant-section-title">
              <strong>将发送的历史问答 · {history.length / 2} 轮</strong>
              {turns.length > 0 && (
                <button type="button" className="btn-link assistant-clear" onClick={clearConversation} disabled={locked}>
                  <Trash2 size={13} />清空对话
                </button>
              )}
            </div>
            <p className="assistant-note">
              下次提问会带上当前文件信息和最近 4 轮有效问答，每条最多 1500 字。更改读取范围后，之前的问答仅供回看。
            </p>
            {!history.length && <p className="assistant-note">暂无可发送的历史问答。</p>}
            <div className="assistant-history-list">
              {history.map((message, i) => (
                <div key={i}>
                  <strong>{message.role === 'user' ? '我' : 'AI 助手'}</strong>
                  <div>{message.content}</div>
                </div>
              ))}
            </div>
          </>
        )}
        {view === 'chat' && !turns.length && !proposal && (
          <div className="assistant-welcome">
            <div className="expert-portraits">
              {expertIds.slice(0, 4).map((id) => <ExpertAvatar id={id} key={id} />)}
            </div>
            <strong>{expertIds.length === 1 ? expertNames : `${expertIds.length} 位专家协作`}</strong>
            <p>{expertIds.length === 1 ? EXPERTS[expertIds[0]].description : expertNames}</p>
            {suggestions}
          </div>
        )}
        {view === 'experts' && (
          <ExpertLibrary docType={docType} selected={selectedExperts} onChange={setSelectedExperts}
            headersOnly={docType === 'sheet' && privacyMode === 'schema_only'} />
        )}

        {view === 'tools' && (
          <>
            <div className="assistant-section-title">
              <strong>工作区读取工具</strong>
              <button type="button" className="btn-link" disabled={!canRun || busy}
                onClick={() => {
                  setSelectedTools(enabledMcpTools.length ? [] : MCP_READ_TOOLS.map((t) => t.id));
                  excludePriorContext();
                }}>
                {enabledMcpTools.length ? '全部关闭' : '全部开启'}
              </button>
            </div>
            <p className="assistant-note">按需允许模型查找其他资料。关闭所有工具后，助手仍可处理当前文件。更改选择后，旧问答将不再发送给模型。</p>
            <div className="assistant-experts">
              {MCP_READ_TOOLS.map(({ id, name, description, icon: Icon }) => {
                const restricted = privacyMode === 'schema_only' && id === 'office_read_doc';
                return (
                  <label className="expert-card tool-card" key={id} title={id}>
                    <span className="expert-icon"><Icon size={19} /></span>
                    <span className="expert-text">
                      <strong>{name}</strong>
                      <span>{restricted ? '仅传表头时，无法读取其他文件的正文。' : description}</span>
                    </span>
                    <input type="checkbox" role="switch" aria-label={name} disabled={busy || !canRun || restricted}
                      checked={enabledMcpTools.includes(id)}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        setSelectedTools((prev) => checked ? [...prev, id] : prev.filter((t) => t !== id));
                        excludePriorContext();
                      }} />
                  </label>
                );
              })}
            </div>
            {onOpenMcpModal && (
              <button className="assistant-mcp-link" type="button" onClick={onOpenMcpModal}>
                <Plug size={14} />管理 MCP 服务、令牌与审计<ChevronRight size={15} />
              </button>
            )}
          </>
        )}

        {view === 'settings' && (
          <>
            <div className="assistant-section-title">
              <strong>模型设置</strong>
              <button type="button" className="btn-link" onClick={() => switchView('chat')}>返回对话</button>
            </div>
            {aiStatus?.allowClientByok === false ? (
              <p className="assistant-note">{aiStatus.enabled ? '管理员已指定服务端模型。' : '管理员尚未启用模型服务。'}</p>
            ) : (
              <div className="ai-provider-panel" onChange={() => setConnBadge(null)}>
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
                      <span>API Key（保存在此浏览器，本地 Ollama 可留空）</span>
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
                    disabled={testingConn || !modelReady}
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
            {connBadge && (
              <span role="status" className={`ai-conn-pill ${connBadge.ok ? 'ok' : 'err'}`}>{connBadge.text}</span>
            )}
          </>
        )}
        {view === 'chat' && (
          <div className="assistant-results">
            {turns.length > 0 && (
              <AssistantConversation turns={turns} disabled={locked}
                onRetry={(question) => void handleRunAgent(question)} />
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
                  {proposal.source === 'offline' && <span className="badge">离线工具</span>}
                </div>
                {proposal.source === 'offline' && <p className="smart-proposal-summary">{proposal.summary}</p>}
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
                    onClick={discardProposal}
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
                    {applying ? '正在应用...' : '确认应用'}
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {(view === 'experts' || (view === 'chat' && !turns.length)) && docType !== 'pdf' && canEdit && !proposal && (
          <details className="assistant-offline" open={IS_DEMO_MODE}>
            <summary><Wand2 size={14} />离线工具<span>无需模型</span><ChevronDown size={14} /></summary>
            <fieldset className="smart-action-list" disabled={locked} onClick={() => switchView('chat')}>
              {docType === 'doc' && (
                <>
                  <button
                    type="button"
                    className="smart-action-btn"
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
                  onClick={buildSlideAlignProposal}
                >
                  <LayoutGrid size={15} />
                  <div>
                    <strong>智能左对齐幻灯片元素</strong>
                    <span>将第一页的内容元素沿网格左侧对齐</span>
                  </div>
                </button>
              )}
            </fieldset>
          </details>
        )}
      </div>
      {view === 'experts' ? (
        <ExpertSelection selected={selectedExperts} defaultId={suiteId} onChange={setSelectedExperts}
          onDone={() => switchView('chat')} />
      ) : !canRun ? (
        <div className="assistant-notice">
          <Lock size={14} />
          {IS_DEMO_MODE
            ? '静态演示未连接 AI 服务，完整功能需要部署后端。'
            : '当前文件权限不支持 AI 操作，请联系所有者申请编辑权限。'}
        </div>
      ) : view !== 'chat' ? (
        <footer className="assistant-settings-footer">
          <button className="btn btn-primary" type="button" onClick={() => switchView('chat')}>
            {view === 'settings' ? '完成设置' : '返回对话'}
          </button>
        </footer>
      ) : proposal ? null : (
        <footer className="assistant-composer">
          <div className="assistant-options">
            <button className="assistant-current-expert" type="button" onClick={() => switchView('experts')}
              title={expertNames} disabled={locked}>
              <Sparkles size={13} />{expertIds.length === 1 ? expertNames : `${expertIds.length} 位专家协作`}<ChevronDown size={12} />
            </button>
            {docType === 'sheet' && (
              <label title="仅向模型提供表头和表格结构，关闭跨文件正文读取，不再发送旧问答">
                <input type="checkbox" checked={privacyMode === 'schema_only'} disabled={locked}
                  onChange={(e) => {
                    setPrivacyMode(e.target.checked ? 'schema_only' : 'full');
                    excludePriorContext();
                  }} />仅传表头
              </label>
            )}
            <label title="自动应用通过预演的低风险操作，其他操作会先请求确认">
              <input type="checkbox" checked={autoApply} disabled={locked}
                onChange={(e) => setAutoApply(e.target.checked)} />自动应用
            </label>
          </div>
          <div className="assistant-prompt">
            <textarea
              ref={inputRef}
              rows={2}
              aria-label="输入任务"
              disabled={locked}
              placeholder={docType === 'pdf' ? '描述批注任务，或提供需要审阅的原文…' : turns.length ? '继续提问，或补充要求…' : '描述你想完成的工作…'}
              value={instruction}
              onKeyDown={(e) => {
                if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && !e.nativeEvent.isComposing) {
                  e.preventDefault();
                  void handleRunAgent();
                }
              }}
              onChange={(e) => setInstruction(e.target.value)}
            />
            <div>
              <span>{applying ? '正在应用…' : proposing ? '正在处理…' : !modelReady ? '请先配置模型' : autoApply ? '低风险操作自动应用 · Ctrl + Enter' : '修改前预览 · Ctrl + Enter'}</span>
              <button type="button" className="assistant-send"
                aria-label={proposing ? '停止生成' : modelReady ? '发送指令' : '去配置模型'}
                title={proposing ? '停止生成' : modelReady ? '发送指令 (Ctrl + Enter)' : '配置模型'}
                disabled={applying || (!proposing && modelReady && !instruction.trim())}
                onClick={() => {
                  if (proposing) controllerRef.current?.abort();
                  else if (!modelReady) switchView('settings');
                  else void handleRunAgent();
                }}>
                {proposing ? <span className="assistant-stop" /> : !modelReady ? <Settings2 size={16} /> : <ArrowUp size={18} />}
              </button>
            </div>
          </div>
        </footer>
      )}
    </aside>
  );
}
