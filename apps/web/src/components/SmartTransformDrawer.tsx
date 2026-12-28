import { useEffect, useMemo, useRef, useState } from 'react';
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
  Check,
  ChevronDown,
  ChevronRight,
  Eraser,
  Eye,
  EyeOff,
  FolderOpen,
  LayoutGrid,
  ListTree,
  Loader2,
  Lock,
  Maximize2,
  MessageSquareText,
  Minimize2,
  Plug,
  Plus,
  RefreshCw,
  Settings2,
  ShieldCheck,
  Sigma,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  Wand2,
  X,
} from 'lucide-react';
import {
  ApiError,
  type AiDiscoveredModel,
  type AiExpertId,
  type AiMcpTool,
  type AiModelPresetInfo,
  type AiProviderConfig,
  type AiProviderPreset,
  type AiProviderProtocol,
  type AiReasoningEffort,
  type AiStatusResponse,
  type SheetAgentTraceStep,
  api,
} from '../api';
import { DOC_TYPE_SHORT_LABELS, ROLE_LABELS } from '../i18n';
import { IS_DEMO_MODE } from '../demo/localDemoBackend';
import { EXPERTS, MCP_READ_TOOLS, readAssistantChoices } from './aiLibrary';
import type { WordSelectionTarget } from '../aiSelection';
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
import { normalizeAiSelection } from '../aiSelection';
import {
  LEGACY_BYOK_STORAGE_KEY,
  PROFILES_STORAGE_KEY,
  persistProfiles,
  publicEndpoint,
  readSessionCredentials,
  restoreCredentials,
  type SavedAiProfile,
  type SavedProfilesState,
} from '../aiProfileStorage';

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
  selectedText?: string | null;
  selectedSlide?: { slideIndex: number; elementId: string };
  selectedPdf?: { page: number; x: number; y: number };
  wordSelection?: WordSelectionTarget;
  onConsumeSelection?: () => void;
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
  capturedRevision: number;
  appliedReply?: string;
  apply: (backup: boolean) => Promise<string> | string;
}

const PROTOCOL_LABELS: Record<AiProviderProtocol, string> = {
  openai: 'OpenAI Chat',
  'openai-responses': 'OpenAI Responses',
  azure: 'Azure OpenAI',
  anthropic: 'Anthropic',
  gemini: 'Gemini 原生',
};

const FALLBACK_PRESETS: AiProviderPreset[] = [
  {
    id: 'deepseek',
    label: 'DeepSeek',
    protocol: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    defaultModel: 'deepseek-chat',
    requiresKey: true,
    hint: '性价比极高，表格公式、中文理解与推理能力出众',
    recommendedModels: [
      { id: 'deepseek-chat', label: 'DeepSeek-V3', contextWindow: 64_000, supportsReasoning: false, supportsTools: true },
      { id: 'deepseek-reasoner', label: 'DeepSeek-R1', contextWindow: 64_000, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'openai',
    label: 'OpenAI',
    protocol: 'openai',
    baseUrl: 'https://api.openai.com/v1',
    defaultModel: 'gpt-4.1',
    requiresKey: true,
    hint: '官方 OpenAI Chat / Responses 协议，原生支持 GPT-5 与 o3/o4 推理',
    recommendedModels: [
      { id: 'gpt-4.1', label: 'GPT-4.1', contextWindow: 1_047_576, supportsReasoning: false, supportsTools: true },
      { id: 'gpt-4o', label: 'GPT-4o', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
      { id: 'gpt-5', label: 'GPT-5', contextWindow: 400_000, supportsReasoning: true, supportsTools: true },
      { id: 'gpt-5-mini', label: 'GPT-5 mini', contextWindow: 400_000, supportsReasoning: true, supportsTools: true },
      { id: 'o4-mini', label: 'o4-mini', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
      { id: 'o3', label: 'o3', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'anthropic',
    label: 'Anthropic Claude',
    protocol: 'anthropic',
    baseUrl: 'https://api.anthropic.com/v1',
    defaultModel: 'claude-sonnet-4-20250514',
    requiresKey: true,
    hint: '原生 Messages 协议，内置 Prompt Caching 与 Extended Thinking',
    recommendedModels: [
      { id: 'claude-sonnet-4-20250514', label: 'Claude Sonnet 4', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
      { id: 'claude-opus-4-20250514', label: 'Claude Opus 4', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
      { id: 'claude-3-7-sonnet-20250219', label: 'Claude 3.7 Sonnet', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
      { id: 'claude-3-5-haiku-20241022', label: 'Claude 3.5 Haiku', contextWindow: 200_000, supportsReasoning: false, supportsTools: true },
    ],
  },
  {
    id: 'gemini',
    label: 'Google Gemini',
    protocol: 'gemini',
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta',
    defaultModel: 'gemini-2.5-flash',
    requiresKey: true,
    hint: '原生 Gemini 协议，1M 长上下文、原生思考签名与 x-goog-api-key 安全鉴权',
    recommendedModels: [
      { id: 'gemini-2.5-flash', label: 'Gemini 2.5 Flash', contextWindow: 1_048_576, supportsReasoning: true, supportsTools: true },
      { id: 'gemini-2.5-pro', label: 'Gemini 2.5 Pro', contextWindow: 1_048_576, supportsReasoning: true, supportsTools: true },
      { id: 'gemini-2.0-flash', label: 'Gemini 2.0 Flash', contextWindow: 1_048_576, supportsReasoning: false, supportsTools: true },
    ],
  },
  {
    id: 'qwen',
    label: '通义千问 (DashScope)',
    protocol: 'openai',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    defaultModel: 'qwen-plus',
    requiresKey: true,
    hint: '阿里云百炼 OpenAI 兼容接口，支持 Qwen-Plus / Qwen3 / QwQ 推理模型',
    recommendedModels: [
      { id: 'qwen-plus', label: 'Qwen-Plus', contextWindow: 131_072, supportsReasoning: false, supportsTools: true },
      { id: 'qwen-max', label: 'Qwen-Max', contextWindow: 32_768, supportsReasoning: false, supportsTools: true },
      { id: 'qwen3-235b-a22b', label: 'Qwen3 235B', contextWindow: 131_072, supportsReasoning: true, supportsTools: true },
      { id: 'qwq-plus', label: 'QwQ-Plus', contextWindow: 131_072, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'zhipu',
    label: '智谱 GLM',
    protocol: 'openai',
    baseUrl: 'https://open.bigmodel.cn/api/paas/v4',
    defaultModel: 'glm-4-plus',
    requiresKey: true,
    hint: '智谱开放平台 OpenAI 兼容接口，中文办公文档生成表现稳健',
    recommendedModels: [
      { id: 'glm-4-plus', label: 'GLM-4-Plus', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
      { id: 'glm-4.5', label: 'GLM-4.5', contextWindow: 128_000, supportsReasoning: true, supportsTools: true },
      { id: 'glm-z1-air', label: 'GLM-Z1-Air', contextWindow: 128_000, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'kimi',
    label: 'Moonshot Kimi',
    protocol: 'openai',
    baseUrl: 'https://api.moonshot.cn/v1',
    defaultModel: 'kimi-k2-0711-preview',
    requiresKey: true,
    hint: '月之暗面长上下文与 Kimi K2 工具调用接口',
    recommendedModels: [
      { id: 'kimi-k2-0711-preview', label: 'Kimi K2', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
      { id: 'kimi-k2-thinking', label: 'Kimi K2 Thinking', contextWindow: 128_000, supportsReasoning: true, supportsTools: true },
      { id: 'moonshot-v1-128k', label: 'Moonshot v1 128K', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
    ],
  },
  {
    id: 'openrouter',
    label: 'OpenRouter',
    protocol: 'openai',
    baseUrl: 'https://openrouter.ai/api/v1',
    defaultModel: 'anthropic/claude-sonnet-4',
    requiresKey: true,
    hint: '统一聚合 Claude / GPT / Gemini / DeepSeek 等数百款云端模型',
    recommendedModels: [
      { id: 'anthropic/claude-sonnet-4', label: 'Claude Sonnet 4', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
      { id: 'openai/gpt-4.1', label: 'GPT-4.1', contextWindow: 1_047_576, supportsReasoning: false, supportsTools: true },
      { id: 'google/gemini-2.5-pro', label: 'Gemini 2.5 Pro', contextWindow: 1_048_576, supportsReasoning: true, supportsTools: true },
      { id: 'deepseek/deepseek-r1', label: 'DeepSeek R1', contextWindow: 64_000, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'siliconflow',
    label: '硅基流动 (SiliconFlow)',
    protocol: 'openai',
    baseUrl: 'https://api.siliconflow.cn/v1',
    defaultModel: 'deepseek-ai/DeepSeek-V3',
    requiresKey: true,
    hint: '国内高速推理云，满血 DeepSeek-V3/R1 与 Qwen3 低延迟访问',
    recommendedModels: [
      { id: 'deepseek-ai/DeepSeek-V3', label: 'DeepSeek-V3', contextWindow: 64_000, supportsReasoning: false, supportsTools: true },
      { id: 'deepseek-ai/DeepSeek-R1', label: 'DeepSeek-R1', contextWindow: 64_000, supportsReasoning: true, supportsTools: true },
      { id: 'Qwen/Qwen3-235B-A22B', label: 'Qwen3 235B', contextWindow: 131_072, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'groq',
    label: 'Groq',
    protocol: 'openai',
    baseUrl: 'https://api.groq.com/openai/v1',
    defaultModel: 'llama-3.3-70b-versatile',
    requiresKey: true,
    hint: 'LPU 超低延迟推理，适合高频文档润色与快速问答',
    recommendedModels: [
      { id: 'llama-3.3-70b-versatile', label: 'Llama 3.3 70B', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
      { id: 'qwen-qwq-32b', label: 'Qwen QwQ 32B', contextWindow: 128_000, supportsReasoning: true, supportsTools: true },
      { id: 'deepseek-r1-distill-llama-70b', label: 'DeepSeek R1 70B', contextWindow: 128_000, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'azure',
    label: 'Azure OpenAI',
    protocol: 'azure',
    baseUrl: 'https://<resource>.openai.azure.com/openai/deployments/<deployment>',
    defaultModel: 'gpt-4o',
    requiresKey: true,
    defaultApiVersion: '2025-01-01-preview',
    hint: '企业级 Azure OpenAI，使用 api-key 请求头与 api-version 查询参数',
    recommendedModels: [
      { id: 'gpt-4o', label: 'gpt-4o', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
      { id: 'gpt-4.1', label: 'gpt-4.1', contextWindow: 1_047_576, supportsReasoning: false, supportsTools: true },
      { id: 'o4-mini', label: 'o4-mini', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
    ],
  },
  {
    id: 'ollama',
    label: '本地 Ollama / vLLM (内网)',
    protocol: 'openai',
    baseUrl: 'http://127.0.0.1:11434/v1',
    defaultModel: 'qwen2.5:14b',
    requiresKey: false,
    isLocal: true,
    hint: '100% 内网私有部署，数据不出本机/机房；不支持原生工具的模型将自动降级兼容',
    recommendedModels: [
      { id: 'qwen2.5:14b', label: 'Qwen 2.5 14B', contextWindow: 32_768, supportsReasoning: false, supportsTools: true },
      { id: 'qwen3:14b', label: 'Qwen 3 14B', contextWindow: 40_960, supportsReasoning: true, supportsTools: true },
      { id: 'deepseek-r1:14b', label: 'DeepSeek R1 14B', contextWindow: 64_000, supportsReasoning: true, supportsTools: false },
      { id: 'llama3.1:8b', label: 'Llama 3.1 8B', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
    ],
  },
  {
    id: 'lmstudio',
    label: 'LM Studio (本机)',
    protocol: 'openai',
    baseUrl: 'http://127.0.0.1:1234/v1',
    defaultModel: 'qwen2.5-14b-instruct',
    requiresKey: false,
    isLocal: true,
    hint: '本机 LM Studio Local Server（默认端口 1234），点击刷新自动获取已加载模型',
    recommendedModels: [
      { id: 'qwen2.5-14b-instruct', label: 'Qwen 2.5 14B', contextWindow: 32_768, supportsReasoning: false, supportsTools: true },
      { id: 'qwen3-14b', label: 'Qwen 3 14B', contextWindow: 40_960, supportsReasoning: true, supportsTools: true },
      { id: 'deepseek-r1-distill-qwen-14b', label: 'DeepSeek R1 14B', contextWindow: 64_000, supportsReasoning: true, supportsTools: false },
    ],
  },
  {
    id: 'custom',
    label: '自定义网关 / One-API / LiteLLM',
    protocol: 'openai',
    baseUrl: 'https://api.openai.com/v1',
    defaultModel: 'gpt-4o',
    requiresKey: false,
    hint: '适配 One-API、New-API、LiteLLM、vLLM、SGLang 等任意兼容网关与自定义请求头',
    recommendedModels: [
      { id: 'gpt-4o', label: 'gpt-4o', contextWindow: 128_000, supportsReasoning: false, supportsTools: true },
      { id: 'deepseek-chat', label: 'deepseek-chat', contextWindow: 64_000, supportsReasoning: false, supportsTools: true },
      { id: 'claude-sonnet-4-20250514', label: 'claude-sonnet-4', contextWindow: 200_000, supportsReasoning: true, supportsTools: true },
    ],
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

function makeProfileId(): string {
  return `prof_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

function createProfileFromPreset(preset: AiProviderPreset, id = makeProfileId()): SavedAiProfile {
  return {
    id,
    name: preset.label.split(' (')[0],
    presetId: preset.id,
    protocol: preset.protocol,
    baseUrl: preset.baseUrl,
    model: preset.defaultModel,
    apiKey: '',
    apiVersion: preset.defaultApiVersion ?? '',
    reasoningEffort: '',
    enablePromptCache: true,
    maxTokens: '',
    customHeadersText: '',
  };
}

function isLocalProviderUrl(baseUrl: string, preset?: AiProviderPreset): boolean {
  if (preset?.isLocal) return true;
  try {
    const host = new URL(baseUrl.trim()).hostname.toLowerCase().replace(/^\[|\]$/g, '');
    return (
      host === 'localhost' ||
      host.endsWith('.localhost') ||
      host === '::1' ||
      host === 'host.docker.internal' ||
      host.startsWith('127.') ||
      host.startsWith('10.') ||
      host.startsWith('192.168.') ||
      /^172\.(1[6-9]|2\d|3[0-1])\./.test(host)
    );
  } catch {
    return false;
  }
}

function formatContextTag(ctx?: number): string {
  if (!ctx || ctx < 100_000) return '';
  if (ctx >= 1_000_000) return '1M';
  return `${Math.round(ctx / 1000)}K`;
}

function parseCustomHeadersText(raw?: string): Record<string, string> | undefined {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) return undefined;
  if (trimmed.startsWith('{')) {
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        const out: Record<string, string> = {};
        for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
          if (typeof v === 'string' && k.trim() && v.trim()) out[k.trim()] = v.trim();
        }
        return Object.keys(out).length > 0 ? out : undefined;
      }
    } catch {
      return undefined;
    }
  }
  const out: Record<string, string> = {};
  for (const line of trimmed.split(/\r?\n/)) {
    const idx = line.indexOf(':');
    if (idx <= 0) continue;
    const key = line.slice(0, idx).trim();
    const val = line.slice(idx + 1).trim();
    if (key && val) out[key] = val;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

function profileToProviderConfig(profile: SavedAiProfile): Partial<AiProviderConfig> | undefined {
  const baseUrl = profile.baseUrl.trim();
  const model = profile.model.trim();
  if (!baseUrl || !model) return undefined;
  const maxTokensNum = profile.maxTokens?.trim() ? Number(profile.maxTokens.trim()) : undefined;
  const customHeaders = parseCustomHeadersText(profile.customHeadersText);
  return {
    protocol: profile.protocol,
    baseUrl,
    model,
    apiKey: profile.apiKey.trim(),
    ...(profile.apiVersion?.trim() ? { apiVersion: profile.apiVersion.trim() } : {}),
    ...(profile.reasoningEffort ? { reasoningEffort: profile.reasoningEffort } : {}),
    ...(typeof profile.enablePromptCache === 'boolean'
      ? { enablePromptCache: profile.enablePromptCache }
      : {}),
    ...(maxTokensNum && Number.isFinite(maxTokensNum) && maxTokensNum >= 64
      ? { maxTokens: Math.round(maxTokensNum) }
      : {}),
    ...(customHeaders ? { customHeaders } : {}),
  };
}

function isProfileReady(
  profile: SavedAiProfile | undefined,
  presets: AiProviderPreset[],
  allowClientByok?: boolean,
): boolean {
  if (!profile || allowClientByok === false) return false;
  const baseUrl = profile.baseUrl.trim();
  const model = profile.model.trim();
  if (!baseUrl || !model) return false;
  if (baseUrl.includes('<resource>') || baseUrl.includes('<deployment>')) return false;
  const preset = presets.find((p) => p.id === profile.presetId);
  if (profile.apiKey.trim()) return true;
  if (isLocalProviderUrl(baseUrl, preset)) return true;
  const matchingUrlPreset = presets.find((p) => p.requiresKey && p.baseUrl === baseUrl);
  return !preset?.requiresKey && !matchingUrlPreset;
}

function loadSavedProfiles(): SavedProfilesState {
  const sessionCredentials = readSessionCredentials();

  // 1. Load v2 multi-profile state
  try {
    const rawV2 = localStorage.getItem(PROFILES_STORAGE_KEY);
    if (rawV2) {
      const parsed = JSON.parse(rawV2) as Partial<SavedProfilesState>;
      if (parsed && Array.isArray(parsed.profiles) && parsed.profiles.length > 0) {
        const sessionOnlyKeys = Boolean(parsed.sessionOnlyKeys);
        const profiles = parsed.profiles.map((p) => ({
          id: p.id || makeProfileId(),
          name: p.name || p.model || '自定义模型',
          presetId: p.presetId || 'custom',
          protocol: (p.protocol || 'openai') as AiProviderProtocol,
          model: p.model || '',
          apiVersion: p.apiVersion || '',
          reasoningEffort: (p.reasoningEffort || '') as AiReasoningEffort | '',
          enablePromptCache: p.enablePromptCache !== false,
          maxTokens: p.maxTokens ? String(p.maxTokens) : '',
          ...(sessionOnlyKeys
            ? restoreCredentials(p, sessionCredentials[p.id])
            : { baseUrl: p.baseUrl || '', apiKey: p.apiKey || '', customHeadersText: p.customHeadersText || '' }),
        }));
        const activeValid =
          parsed.activeProfileId === '__server__' ||
          profiles.some((p) => p.id === parsed.activeProfileId);
        return {
          version: 2,
          activeProfileId: activeValid ? parsed.activeProfileId! : profiles[0].id,
          fallbackProfileId:
            parsed.fallbackProfileId && profiles.some((p) => p.id === parsed.fallbackProfileId)
              ? parsed.fallbackProfileId
              : '',
          sessionOnlyKeys,
          profiles,
        };
      }
    }
  } catch {
    // fall through to v1 migration
  }

  // 2. Auto-migrate legacy v1 single-slot config
  try {
    const rawV1 = localStorage.getItem(LEGACY_BYOK_STORAGE_KEY);
    if (rawV1) {
      const v1 = JSON.parse(rawV1) as {
        useCustom?: boolean;
        presetId?: string;
        protocol?: AiProviderProtocol;
        baseUrl?: string;
        model?: string;
        apiKey?: string;
      };
      const preset = FALLBACK_PRESETS.find((p) => p.id === v1.presetId) ?? FALLBACK_PRESETS[0];
      const migrated: SavedAiProfile = {
        id: 'prof_default',
        name: preset.label.split(' (')[0],
        presetId: v1.presetId && v1.presetId !== '__server__' ? v1.presetId : preset.id,
        protocol: v1.protocol || preset.protocol,
        baseUrl: v1.baseUrl || preset.baseUrl,
        model: v1.model || preset.defaultModel,
        apiKey: v1.apiKey || '',
        apiVersion: preset.defaultApiVersion ?? '',
        reasoningEffort: '',
        enablePromptCache: true,
        maxTokens: '',
        customHeadersText: '',
      };
      return {
        version: 2,
        activeProfileId: v1.useCustom === false ? '__server__' : migrated.id,
        fallbackProfileId: '',
        sessionOnlyKeys: false,
        profiles: [migrated],
      };
    }
  } catch {
    // ignore storage errors
  }

  const initialProfile = createProfileFromPreset(FALLBACK_PRESETS[0], 'prof_default');
  return {
    version: 2,
    activeProfileId: initialProfile.id,
    fallbackProfileId: '',
    sessionOnlyKeys: false,
    profiles: [initialProfile],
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
  selectedText,
  selectedSlide,
  selectedPdf,
  wordSelection,
  onConsumeSelection,
  onDocumentTitleChanged,
  onWorkspaceMutated,
  onOpenNewDoc,
  onOpenMcpModal,
  onClose,
  onNotify,
}: SmartTransformDrawerProps) {
  const canEdit = role === 'owner' || role === 'editor' || (docType === 'pdf' && role === 'commenter');
  const [aiStatus, setAiStatus] = useState<AiStatusResponse | null>(null);
  const [profileState, setProfileState] = useState<SavedProfilesState>(() => loadSavedProfiles());
  const [view, setView] = useState<AssistantView>('chat');
  const [expanded, setExpanded] = useState(false);
  const [switcherOpen, setSwitcherOpen] = useState(false);
  const [showApiKey, setShowApiKey] = useState(false);
  const [loadingModels, setLoadingModels] = useState(false);
  const [discoveredModels, setDiscoveredModels] = useState<AiDiscoveredModel[]>([]);
  const [modelsNote, setModelsNote] = useState<string | null>(null);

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
  const switcherRef = useRef<HTMLDivElement>(null);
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

  const presets = aiStatus?.presets && aiStatus.presets.length > 0 ? aiStatus.presets : FALLBACK_PRESETS;
  const usingServerDefault = profileState.activeProfileId === '__server__';
  const activeProfile = usingServerDefault
    ? undefined
    : profileState.profiles.find((p) => p.id === profileState.activeProfileId) ?? profileState.profiles[0];
  const activePreset = activeProfile
    ? presets.find((p) => p.id === activeProfile.presetId)
    : undefined;

  const providerKey = activeProfile
    ? JSON.stringify([activeProfile.id, activeProfile.protocol, publicEndpoint(activeProfile.baseUrl), activeProfile.model.trim()])
    : `server:${aiStatus?.model}`;
  const history = modelHistory(turns, providerKey);
  const [proposing, setProposing] = useState(false);
  const [applying, setApplying] = useState(false);
  const [proposal, setProposal] = useState<PendingProposal | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const aiContentRevision = useRef(0);

  const busy = proposing || applying;
  const canRun = canEdit && !IS_DEMO_MODE;
  const enabledMcpTools = selectedTools.filter(
    (id) => canRun && !(id === 'office_read_doc' && privacyMode === 'schema_only'),
  );

  const updateLastTurn = (patch: Partial<AssistantTurn> | ((prev: AssistantTurn) => Partial<AssistantTurn>)) => {
    setTurns((prev) =>
      prev.map((turn, i) => {
        if (i !== prev.length - 1) return turn;
        const delta = typeof patch === 'function' ? patch(turn) : patch;
        return { ...turn, ...delta };
      }),
    );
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

  useEffect(() => {
    const onTransaction = () => {
      aiContentRevision.current += 1;
    };
    ydoc.on('afterTransaction', onTransaction);
    return () => ydoc.off('afterTransaction', onTransaction);
  }, [ydoc]);

  // The workspace remounts for a different file, user, role or epoch.
  useEffect(() => {
    paneRef.current?.focus({ preventScroll: true });
    return () => controllerRef.current?.abort();
  }, []);

  // Close header model switcher when clicking outside
  useEffect(() => {
    if (!switcherOpen) return;
    const onPointerDown = (ev: MouseEvent) => {
      if (switcherRef.current && !switcherRef.current.contains(ev.target as Node)) {
        setSwitcherOpen(false);
      }
    };
    window.addEventListener('mousedown', onPointerDown);
    return () => window.removeEventListener('mousedown', onPointerDown);
  }, [switcherOpen]);

  useEffect(() => {
    try {
      sessionStorage.setItem(
        choiceKey,
        JSON.stringify({
          expertIds: selectedExperts,
          tools: selectedTools,
          headersOnly: privacyMode === 'schema_only',
        }),
      );
    } catch {
      // Storage is optional.
    }
  }, [choiceKey, selectedExperts, selectedTools, privacyMode]);

  useEffect(() => {
    const scroller = scrollRef.current;
    if (scroller && view === 'chat' && (followLatest.current || errorMsg)) {
      scroller.scrollTop = scroller.scrollHeight;
    }
  }, [view, turns, proposal, errorMsg, expanded]);

  useEffect(() => {
    persistProfiles(profileState);
  }, [profileState]);

  useEffect(() => {
    let cancelled = false;
    void api
      .getAiStatus()
      .then((st) => {
        if (!cancelled) {
          setAiStatus(st);
          const resolvedPresets = st.presets && st.presets.length > 0 ? st.presets : FALLBACK_PRESETS;
          setProfileState((prev) => {
            if (st.allowClientByok === false) {
              return { ...prev, activeProfileId: '__server__' };
            }
            if (st.enabled && prev.activeProfileId !== '__server__') {
              const cur = prev.profiles.find((p) => p.id === prev.activeProfileId);
              const curPreset = resolvedPresets.find((p) => p.id === cur?.presetId);
              if (cur && !cur.apiKey && !isLocalProviderUrl(cur.baseUrl, curPreset)) {
                return { ...prev, activeProfileId: '__server__' };
              }
            }
            if (!st.enabled && prev.activeProfileId === '__server__' && prev.profiles.length > 0) {
              return { ...prev, activeProfileId: prev.profiles[0].id };
            }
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

  const updateActiveProfile = (patch: Partial<SavedAiProfile>) => {
    if (!activeProfile) return;
    // A changed endpoint must not inherit credentials from the previous one.
    const reset = patch.baseUrl !== undefined && publicEndpoint(patch.baseUrl) !== publicEndpoint(activeProfile.baseUrl);
    if (reset) setShowApiKey(false);
    setProfileState((prev) => ({
      ...prev,
      profiles: prev.profiles.map((p) => p.id === activeProfile.id
        ? { ...p, ...patch, ...(reset ? { apiKey: '', customHeadersText: '' } : {}) }
        : p),
    }));
  };

  // Switch preset inside the active profile — strictly isolates API key to prevent cross-provider leakage!
  const handleChangeProfilePreset = (presetId: string) => {
    if (presetId === '__server__') {
      setProfileState((prev) => ({ ...prev, activeProfileId: '__server__' }));
      setConnBadge(null);
      setDiscoveredModels([]);
      setModelsNote(null);
      return;
    }
    const found = presets.find((p) => p.id === presetId);
    if (!found || !activeProfile) return;
    const prevPreset = presets.find((p) => p.id === activeProfile.presetId);
    const shouldReplaceName =
      !activeProfile.name.trim() ||
      activeProfile.name === prevPreset?.label.split(' (')[0] ||
      activeProfile.name === prevPreset?.label;
    updateActiveProfile({
      presetId: found.id,
      protocol: found.protocol,
      baseUrl: found.baseUrl,
      model: found.defaultModel,
      apiVersion: found.defaultApiVersion ?? '',
      // SECURITY: Never leak previous provider's API key onto a different preset!
      ...(found.id !== activeProfile.presetId ? { apiKey: '', customHeadersText: '' } : {}),
      ...(shouldReplaceName ? { name: found.label.split(' (')[0] } : {}),
    });
    setShowApiKey(false);
    setConnBadge(null);
    setDiscoveredModels([]);
    setModelsNote(null);
  };

  // Automatic URL adaptation when switching protocol format
  const handleChangeProfileProtocol = (nextProto: AiProviderProtocol) => {
    if (!activeProfile) return;
    let nextBaseUrl = activeProfile.baseUrl.trim();
    let nextModel = activeProfile.model;
    let nextApiVersion = activeProfile.apiVersion ?? '';

    if (nextProto === 'gemini') {
      if (nextBaseUrl.endsWith('/openai')) {
        nextBaseUrl = nextBaseUrl.slice(0, -'/openai'.length);
      } else if (!nextBaseUrl || (!activeProfile.apiKey.trim() && /api\.(openai|deepseek|anthropic|moonshot)\./i.test(nextBaseUrl))) {
        nextBaseUrl = 'https://generativelanguage.googleapis.com/v1beta';
        if (!/gemini/i.test(nextModel)) nextModel = 'gemini-2.5-flash';
      }
    } else if (nextProto === 'openai' || nextProto === 'openai-responses') {
      if (/generativelanguage\.googleapis\.com\/v1beta$/i.test(nextBaseUrl)) {
        nextBaseUrl = `${nextBaseUrl}/openai`;
      }
    } else if (nextProto === 'azure') {
      if (!nextApiVersion) nextApiVersion = '2025-01-01-preview';
    } else if (nextProto === 'anthropic') {
      if (!activeProfile.apiKey.trim() && /api\.(openai|deepseek|moonshot)\.|generativelanguage\.googleapis\.com/i.test(nextBaseUrl)) {
        nextBaseUrl = 'https://api.anthropic.com/v1';
        if (!/claude/i.test(nextModel)) nextModel = 'claude-sonnet-4-20250514';
      }
    }

    updateActiveProfile({
      protocol: nextProto,
      baseUrl: nextBaseUrl,
      model: nextModel,
      apiVersion: nextApiVersion,
    });
    setConnBadge(null);
    setDiscoveredModels([]);
    setModelsNote(null);
  };

  const handleAddProfile = () => {
    const usedIds = new Set(profileState.profiles.map((p) => p.presetId));
    const nextPreset = presets.find((p) => !usedIds.has(p.id)) ?? presets[0];
    const fresh = createProfileFromPreset(nextPreset);
    setProfileState((prev) => ({
      ...prev,
      activeProfileId: fresh.id,
      profiles: [...prev.profiles, fresh],
    }));
    setShowApiKey(false);
    setConnBadge(null);
    setDiscoveredModels([]);
    setModelsNote(null);
  };

  const handleDeleteProfile = (idToDelete: string) => {
    setProfileState((prev) => {
      if (prev.profiles.length <= 1) return prev;
      const remaining = prev.profiles.filter((p) => p.id !== idToDelete);
      const nextActive =
        prev.activeProfileId === idToDelete ? remaining[0].id : prev.activeProfileId;
      const nextFallback = prev.fallbackProfileId === idToDelete ? '' : prev.fallbackProfileId;
      return {
        ...prev,
        activeProfileId: nextActive,
        fallbackProfileId: nextFallback,
        profiles: remaining,
      };
    });
    setConnBadge(null);
    setDiscoveredModels([]);
    setModelsNote(null);
  };

  const getEffectiveProviderOverride = (): Partial<AiProviderConfig> | undefined => {
    if (usingServerDefault || !activeProfile) return undefined;
    return profileToProviderConfig(activeProfile);
  };

  const getFallbackProviderOverrides = (): Array<Partial<AiProviderConfig>> | undefined => {
    if (!profileState.fallbackProfileId || profileState.fallbackProfileId === profileState.activeProfileId) {
      return undefined;
    }
    const fbProfile = profileState.profiles.find((p) => p.id === profileState.fallbackProfileId);
    if (!fbProfile || !isProfileReady(fbProfile, presets, aiStatus?.allowClientByok)) return undefined;
    const cfg = profileToProviderConfig(fbProfile);
    return cfg ? [cfg] : undefined;
  };

  const handleRefreshModels = async () => {
    if (!activeProfile || loadingModels) return;
    const baseUrl = activeProfile.baseUrl.trim();
    if (!baseUrl) {
      setModelsNote('请先填写 Base URL 后再刷新模型列表。');
      return;
    }
    setLoadingModels(true);
    setModelsNote(null);
    try {
      const override: Partial<AiProviderConfig> = {
        protocol: activeProfile.protocol,
        baseUrl,
        model: activeProfile.model.trim(),
        apiKey: activeProfile.apiKey.trim(),
        ...(activeProfile.apiVersion?.trim() ? { apiVersion: activeProfile.apiVersion.trim() } : {}),
        ...(parseCustomHeadersText(activeProfile.customHeadersText)
          ? { customHeaders: parseCustomHeadersText(activeProfile.customHeadersText) }
          : {}),
      };
      const res = await api.listAiModels(userId, override);
      setDiscoveredModels(res.models);
      setModelsNote(
        res.note ||
          (res.models.length > 0
            ? `已从 ${res.host} 获取 ${res.models.length} 个可用模型`
            : `已连接 ${res.host}，未返回模型列表，请手动输入模型 ID`),
      );
    } catch (err) {
      const msg = (err as Error).message || '刷新模型列表失败';
      setModelsNote(msg);
      onNotify(msg, 'warning');
    } finally {
      setLoadingModels(false);
    }
  };

  const handleTestConnection = async () => {
    setTestingConn(true);
    setConnBadge(null);
    setErrorMsg(null);
    try {
      const res = await api.testAiConnection(userId, getEffectiveProviderOverride());
      const capHints: string[] = [];
      if (res.capabilities?.isReasoningModel) capHints.push('推理');
      if (res.capabilities?.supportsPromptCache) capHints.push('缓存');
      const capSuffix = capHints.length > 0 ? ` · ${capHints.join('/')}` : '';
      setConnBadge({ ok: true, text: `已连通 ${res.model}（${res.latencyMs}ms${capSuffix}）` });
      onNotify(`模型 ${res.model} 连通测试成功（${res.latencyMs}ms）`, 'success');
    } catch (err) {
      const e = err as ApiError;
      const hint = e instanceof ApiError && e.hint ? ` — ${e.hint}` : '';
      setConnBadge({ ok: false, text: `${e.message || '连通测试失败'}${hint}` });
    } finally {
      setTestingConn(false);
    }
  };

  const combinedModelOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: Array<AiModelPresetInfo & { fromLive?: boolean }> = [];
    for (const m of activePreset?.recommendedModels ?? []) {
      seen.add(m.id);
      list.push(m);
    }
    for (const d of discoveredModels) {
      if (seen.has(d.id)) continue;
      seen.add(d.id);
      list.push({
        id: d.id,
        label: d.label,
        contextWindow: d.contextWindow ?? 128_000,
        supportsReasoning: d.supportsReasoning,
        supportsTools: d.supportsTools,
        fromLive: true,
      });
    }
    return list;
  }, [activePreset, discoveredModels]);

  // ==================== Execute Workspace + Suite Plan ====================
  const executeStagedPlan = async (
    plan: {
      workspaceActions: WorkspaceToolAction[];
      sheetOps: SheetToolOperation[];
      wordOps: WordToolOperation[];
      slideOps: SlideToolOperation[];
      pdfOps: PdfToolOperation[];
      isHighRisk: boolean;
      summary: string;
    },
    backup = autoBackupOnHighRisk,
  ): Promise<string> => {
    const doneMessages: string[] = [];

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
        throw new Error('自动备份失败，未应用高风险变更。请检查连接后重试。');
      }
    }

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
          forceMove: false,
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

    if (
      createdDocIdToOpen &&
      onOpenNewDoc &&
      plan.sheetOps.length === 0 &&
      plan.wordOps.length === 0 &&
      plan.slideOps.length === 0
    ) {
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
    const requestSelectionText = privacyMode === 'full' ? selectedTextContext : '';
    followLatest.current = true;
    setSwitcherOpen(false);
    setView('chat');
    controllerRef.current = controller;
    setProposing(true);
    setErrorMsg(null);
    if (question === instruction) setInstruction('');
    const steps: SheetAgentTraceStep[] = [];
    let streamedText = '';
    let streamedTextTurn = 0;
    let streamedReasoning = '';
    let streamedReasoningTurn = 0;

    setTurns((prev) => [
      ...prev.slice(-29),
      {
        question: trimmed,
        expert: expertNames,
        selection,
        status: 'running',
        reply: '',
        reasoning: '',
        streamingReasoning: false,
        steps: [],
        modelName: activeProfile?.model || aiStatus?.model || undefined,
        provider: providerKey,
        sensitiveSelection: Boolean(requestSelectionText),
      },
    ]);

    try {
      window.dispatchEvent(new Event('office:flush-pending'));
      // Consume this explicit selection before sending. The local variable is
      // used by this request only, while the parent clears its state.
      onConsumeSelection?.();

      let stateV2 = Y.encodeStateAsUpdateV2(ydoc);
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
          selectionText: requestSelectionText || undefined,
          selectedSlide: requestSelectionText && docType === 'slide' ? selectedSlide : undefined,
          selectedPdf: requestSelectionText && docType === 'pdf' ? selectedPdf : undefined,
          selectionReadOnly: Boolean(requestSelectionText && docType === 'doc' && !wordSelection),
          privacyMode,
          provider: getEffectiveProviderOverride(),
          fallbackProviders: getFallbackProviderOverrides(),
          yjsStateV2Base64,
        },
        {
          onStep: (step) => {
            if (controller.signal.aborted) return;
            steps.push(step);
            updateLastTurn({ steps: [...steps] });
          },
          onReasoning: (delta, turn) => {
            if (controller.signal.aborted) return;
            if (streamedReasoning && turn !== streamedReasoningTurn) {
              streamedReasoning += `\n\n${delta}`;
            } else {
              streamedReasoning += delta;
            }
            streamedReasoningTurn = turn;
            updateLastTurn({ reasoning: streamedReasoning, streamingReasoning: true });
          },
          onToken: (delta, turn) => {
            if (controller.signal.aborted) return;
            if (turn !== streamedTextTurn) {
              streamedText = delta;
              streamedTextTurn = turn;
            } else {
              streamedText += delta;
            }
            updateLastTurn({ reply: streamedText, streamingReasoning: false });
          },
          onUsage: (usage) => {
            if (controller.signal.aborted) return;
            updateLastTurn({ usage });
          },
        },
        controller.signal,
      );
      if (controller.signal.aborted) return;

      updateLastTurn({
        reply: res.assistantMessage || res.summary,
        reasoning: res.reasoning || streamedReasoning || undefined,
        streamingReasoning: false,
        usage: res.usage,
        modelName: res.model,
        truncated: res.truncated,
        fallbackUsed: res.fallbackUsed,
        status: res.outcome === 'incomplete' ? 'incomplete' : 'answered',
        changes: res.summaryLines,
      });

      const sheetOps = res.operations ?? [];
      const wordOps = res.wordOperations ?? [];
      const slideOps = res.slideOperations ?? [];
      const pdfOps = res.pdfOperations ?? [];
      const workspaceActions = res.workspaceActions ?? [];
      const selectionReplacement = typeof res.selectionReplacement === 'string' ? res.selectionReplacement : '';
      const selectionOnly = Boolean(selectionReplacement && requestSelectionText && (
        wordSelection || selectedSlide || selectedPdf
      ));
      const hasAnyChanges =
        sheetOps.length > 0 ||
        wordOps.length > 0 ||
        slideOps.length > 0 ||
        pdfOps.length > 0 ||
        workspaceActions.length > 0 ||
        selectionOnly;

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
          workspaceActions: selectionOnly ? [] : workspaceActions,
          sheetOps,
          wordOps: selectionOnly ? [] : wordOps,
          slideOps: selectionOnly ? [] : slideOps,
          pdfOps: selectionOnly ? [] : pdfOps,
          isHighRisk: Boolean(res.isHighRisk || diff?.isHighRisk),
          summary: res.summary,
         };
         const applySelection = async () => {
           if (!selectionOnly) return '';
           if (wordSelection) {
             if (!wordSelection.isCurrent() || !wordSelection.replace(selectionReplacement)) {
               throw new Error('Word 选区已发生变化，请重新选择后再生成建议。');
             }
             return '已替换 Word 选区文字';
           }
           if (selectedSlide) {
             const slides = new SlidesYjsModel(ydoc).listSlides();
             const page = slides[selectedSlide.slideIndex - 1];
             const element = page?.elements.find((item) => item.id === selectedSlide.elementId);
             if (!page || !element) throw new Error('PPT 选区已发生变化，请重新选择后再生成建议。');
             new SlidesYjsModel(ydoc).updateElement(page.id, element.id, {
               content: selectionReplacement,
             }, 'local-smart-transform');
             return '已替换 PPT 选中文本';
           }
           if (selectedPdf) {
             applyPdfOperations(ydoc, [{
               op: 'add_note',
               page: selectedPdf.page,
               x: selectedPdf.x,
               y: selectedPdf.y,
               text: selectionReplacement,
             }], {
               authorId: userId,
               authorName: 'AI',
               dryRun: false,
               origin: 'local-smart-transform',
             });
             return '已在 PDF 选区旁添加便签';
           }
           throw new Error('选区已失效，请重新选择后再试。');
         };

        const safeAutoApply = autoApply &&
          !selectionOnly &&
          res.outcome === 'preview' &&
          !res.truncated &&
          !planData.isHighRisk &&
          workspaceActions.length === 0 &&
          /(?:添加|新增|插入|写入|生成|创建|改写|修复|替换|设置|美化|调整|填充|追加|绘制|排序|对齐|标注|高亮)|\b(?:add|insert|write|create|replace|format|update|append|align|highlight)\b/i.test(trimmed) &&
          !/(?:不要|无需|别改|不改|仅分析|只读|只需|只回答|如何|怎样|怎么|是否|能否|[?？]|do not|don't|read.only|how (?:to|can))/i.test(trimmed);
        if (safeAutoApply) {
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
            capturedRevision: aiContentRevision.current,
             apply: async (backup) => selectionOnly ? applySelection() : executeStagedPlan(planData, backup),
          });
        }
      }
    } catch (err) {
      if (!controller.signal.aborted) {
        const apiErr = err instanceof ApiError ? err : null;
        updateLastTurn({
          status: 'failed',
          streamingReasoning: false,
          reply: (err as Error).message || 'AI 助手请求失败',
          errorHint: apiErr?.hint,
          errorCode: apiErr?.code,
        });
      }
    } finally {
      if (controller.signal.aborted) {
        updateLastTurn({
          status: 'stopped',
          streamingReasoning: false,
          reply: streamedText || '已停止本次请求。',
        });
      }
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
        capturedRevision: aiContentRevision.current,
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
        capturedRevision: aiContentRevision.current,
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
      capturedRevision: aiContentRevision.current,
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
        capturedRevision: aiContentRevision.current,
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
        capturedRevision: aiContentRevision.current,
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
    if (proposal.capturedRevision !== aiContentRevision.current) {
      setErrorMsg('文档在生成预览后发生了协同编辑，请重新生成建议后再应用。');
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

  const modelReady = usingServerDefault
    ? Boolean(aiStatus?.enabled)
    : isProfileReady(activeProfile, presets, aiStatus?.allowClientByok);

  const modelName = IS_DEMO_MODE
    ? '离线演示'
    : modelReady
      ? usingServerDefault
        ? aiStatus?.model || '服务端默认'
        : activeProfile?.model || '配置模型'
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
  const selection =
    docType === 'sheet' && activeSheetSelection && liveSheetName
      ? `${liveSheetName}!${activeSheetSelection.rangeA1}`
      : '';
  const selectedTextContext =
    (docType === 'doc' || docType === 'slide') && typeof selectedText === 'string'
      ? normalizeAiSelection(selectedText) ?? ''
      : '';
  const switchView = (next: AssistantView) => {
    if (!selectedExperts.length) setSelectedExperts([suiteId]);
    setSwitcherOpen(false);
    followLatest.current = true;
    setView(next);
    if (next === 'chat') requestAnimationFrame(() => inputRef.current?.focus({ preventScroll: true }));
  };
  const clearConversation = () => {
    onConsumeSelection?.();
    setTurns([]);
    setErrorMsg(null);
    setInstruction('');
    switchView('chat');
  };
  const locked = busy || Boolean(proposal);
  const prompts =
    expertIds.length === 1
      ? EXPERTS[expertIds[0]].prompts
      : expertIds.map((id) => EXPERTS[id].prompts[0]);
  const suggestions = canRun && (
    <div className="assistant-suggestions" aria-label="常用指令">
      {prompts.map(([label, prompt]) => (
        <button
          key={prompt}
          type="button"
          disabled={locked}
          title={prompt}
          onClick={() => {
            setInstruction(prompt);
            switchView('chat');
          }}
        >
          {label}
          <ChevronRight size={13} />
        </button>
      ))}
    </div>
  );

  const otherFallbackProfiles = profileState.profiles.filter((p) => p.id !== activeProfile?.id);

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
          if (switcherOpen) setSwitcherOpen(false);
          else if (view !== 'chat') switchView('chat');
          else if (!applying) onClose();
        }
      }}
    >
      <header className="assistant-header">
        <span className="assistant-mark">
          <Sparkles size={18} />
        </span>
        <strong>AI 助手</strong>
        <div className="assistant-actions">
          {canRun && (
            <div className="assistant-switcher-wrap" ref={switcherRef}>
              <button
                type="button"
                className="assistant-model"
                onClick={() => setSwitcherOpen((open) => !open)}
                aria-label="切换模型或打开设置"
                title={`当前模型 · ${modelName}`}
                aria-expanded={switcherOpen || view === 'settings'}
                aria-haspopup="listbox"
                disabled={locked}
              >
                <span className={`assistant-model-dot${modelReady ? '' : ' is-warn'}`} />
                <span>{modelName}</span>
                <ChevronDown size={12} />
              </button>

              {switcherOpen && (
                <div className="assistant-switcher-popover" role="listbox" aria-label="快速切换模型方案">
                  <div className="assistant-switcher-heading">一键切换模型</div>
                  {aiStatus?.enabled && (
                    <button
                      type="button"
                      role="option"
                      aria-selected={usingServerDefault}
                      className="assistant-switcher-item"
                      onClick={() => {
                        setProfileState((prev) => ({ ...prev, activeProfileId: '__server__' }));
                        setConnBadge(null);
                        setSwitcherOpen(false);
                      }}
                    >
                      <span className="assistant-model-dot" />
                      <span className="assistant-switcher-info">
                        <strong>服务端默认</strong>
                        <span>{aiStatus.model}</span>
                      </span>
                      <span className="assistant-switcher-tag">内置</span>
                      {usingServerDefault && <Check size={14} />}
                    </button>
                  )}
                  {aiStatus?.allowClientByok !== false &&
                    profileState.profiles.map((prof) => {
                      const ready = isProfileReady(prof, presets, aiStatus?.allowClientByok);
                      const selected = !usingServerDefault && activeProfile?.id === prof.id;
                      const profPreset = presets.find((p) => p.id === prof.presetId);
                      const isLocal = isLocalProviderUrl(prof.baseUrl, profPreset);
                      return (
                        <button
                          key={prof.id}
                          type="button"
                          role="option"
                          aria-selected={selected}
                          className="assistant-switcher-item"
                          onClick={() => {
                            setProfileState((prev) => ({ ...prev, activeProfileId: prof.id }));
                            setConnBadge(null);
                            setDiscoveredModels([]);
                            setModelsNote(null);
                            setSwitcherOpen(false);
                            if (!ready) setView('settings');
                          }}
                        >
                          <span className={`assistant-model-dot${ready ? '' : ' is-warn'}`} />
                          <span className="assistant-switcher-info">
                            <strong>{prof.name || prof.model}</strong>
                            <span>{prof.model || '未填模型名'}</span>
                          </span>
                          <span className="assistant-switcher-tag">
                            {isLocal ? '本地' : PROTOCOL_LABELS[prof.protocol]}
                          </span>
                          {selected && <Check size={14} />}
                        </button>
                      );
                    })}
                  <div className="assistant-switcher-divider" />
                  <button
                    type="button"
                    className="assistant-switcher-manage"
                    onClick={() => switchView(view === 'settings' ? 'chat' : 'settings')}
                  >
                    <Settings2 size={13} />
                    {view === 'settings' ? '返回对话' : '模型配置与高级参数…'}
                  </button>
                </div>
              )}
            </div>
          )}
          <button
            type="button"
            className="icon-btn assistant-expand"
            onClick={() => setExpanded((val) => !val)}
            aria-label={expanded ? '还原窗口' : '放大窗口'}
            title={expanded ? '还原窗口' : '放大窗口'}
          >
            {expanded ? <Minimize2 size={16} /> : <Maximize2 size={16} />}
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={onClose}
            disabled={applying}
            aria-label="关闭 AI 助手"
            title="关闭 AI 助手"
          >
            <X size={18} />
          </button>
        </div>
      </header>
      <div className="assistant-context">
        <div className="assistant-file">
          <span className="suite-chip" data-suite={suiteId}>
            {suiteName}
          </span>
          <strong title={documentTitle}>{documentTitle}</strong>
          {selection && (
            <span className="assistant-range" title={selection}>
              {selection}
            </span>
          )}
        </div>
        {selectedTextContext && (
          <div className="assistant-selection">
            <span role="status">
              {privacyMode === 'full'
                ? `${selectedSlide ? `第 ${selectedSlide.slideIndex} 页 · ` : ''}已选 ${selectedTextContext.length.toLocaleString()} 字 · 仅本次发送`
                : '结构模式下不发送选区内容'}
            </span>
            <button
              type="button"
              className="icon-btn"
              aria-label="移除选中文本"
              title="移除选中文本"
              onClick={onConsumeSelection}
            >
              <X size={14} />
            </button>
          </div>
        )}
        <div className="assistant-meta">
          <div className="assistant-location" title={`所在文件夹 · ${folderPath}`}>
            <FolderOpen size={14} />
            <b dir="auto">{orgPath?.at(-1) || folderPath}</b>
          </div>
          <div className="assistant-access" title={permission}>
            <ShieldCheck size={14} />
            <span>{ROLE_LABELS[role]}</span>
            <small>{permission}</small>
          </div>
        </div>
      </div>
      <nav className="assistant-nav" aria-label="AI 助手功能">
        <button type="button" aria-pressed={view === 'chat'} onClick={() => switchView('chat')}>
          <MessageSquareText size={15} />
          对话
        </button>
        <button
          type="button"
          aria-pressed={view === 'experts'}
          disabled={locked}
          onClick={() => switchView('experts')}
        >
          <Blocks size={15} />
          专家库{expertIds.length > 1 && <span className="assistant-count">{expertIds.length}</span>}
        </button>
        <button
          type="button"
          aria-pressed={view === 'tools'}
          disabled={locked}
          onClick={() => switchView('tools')}
        >
          <Plug size={15} />
          MCP 库<span className="assistant-count">{enabledMcpTools.length}</span>
        </button>
        {canRun && (
          <button
            type="button"
            className="assistant-history"
            aria-pressed={view === 'history'}
            onClick={() => switchView(view === 'history' ? 'chat' : 'history')}
            title="查看下一次请求会携带的历史问答"
          >
            上下文<span className="assistant-count">{history.length / 2}</span>
          </button>
        )}
      </nav>
      <div
        className="assistant-scroll"
        key={view}
        ref={scrollRef}
        onScroll={(e) => {
          const el = e.currentTarget;
          if (view === 'chat') followLatest.current = el.scrollHeight - el.scrollTop - el.clientHeight < 36;
        }}
      >
        {view === 'history' && (
          <>
            <div className="assistant-section-title">
              <strong>将发送的历史问答 · {history.length / 2} 轮</strong>
              {turns.length > 0 && (
                <button
                  type="button"
                  className="btn-link assistant-clear"
                  onClick={clearConversation}
                  disabled={locked}
                >
                  <Trash2 size={13} />
                  清空对话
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
              {expertIds.slice(0, 4).map((id) => (
                <ExpertAvatar id={id} key={id} />
              ))}
            </div>
            <strong>{expertIds.length === 1 ? expertNames : `${expertIds.length} 位专家协作`}</strong>
            <p>{expertIds.length === 1 ? EXPERTS[expertIds[0]].description : expertNames}</p>
            {suggestions}
          </div>
        )}
        {view === 'experts' && (
          <ExpertLibrary
            docType={docType}
            selected={selectedExperts}
            onChange={setSelectedExperts}
            headersOnly={docType === 'sheet' && privacyMode === 'schema_only'}
          />
        )}

        {view === 'tools' && (
          <>
            <div className="assistant-section-title">
              <strong>工作区读取工具</strong>
              <button
                type="button"
                className="btn-link"
                disabled={!canRun || busy}
                onClick={() => {
                  setSelectedTools(enabledMcpTools.length ? [] : MCP_READ_TOOLS.map((t) => t.id));
                  excludePriorContext();
                }}
              >
                {enabledMcpTools.length ? '全部关闭' : '全部开启'}
              </button>
            </div>
            <p className="assistant-note">
              按需允许模型查找其他资料。关闭所有工具后，助手仍可处理当前文件。更改选择后，旧问答将不再发送给模型。
            </p>
            <div className="assistant-experts">
              {MCP_READ_TOOLS.map(({ id, name, description, icon: Icon }) => {
                const restricted = privacyMode === 'schema_only' && id === 'office_read_doc';
                return (
                  <label className="expert-card tool-card" key={id} title={id}>
                    <span className="expert-icon">
                      <Icon size={19} />
                    </span>
                    <span className="expert-text">
                      <strong>{name}</strong>
                      <span>{restricted ? '仅传表头时，无法读取其他文件的正文。' : description}</span>
                    </span>
                    <input
                      type="checkbox"
                      role="switch"
                      aria-label={name}
                      disabled={busy || !canRun || restricted}
                      checked={enabledMcpTools.includes(id)}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        setSelectedTools((prev) => (checked ? [...prev, id] : prev.filter((t) => t !== id)));
                        excludePriorContext();
                      }}
                    />
                  </label>
                );
              })}
            </div>
            {onOpenMcpModal && (
              <button className="assistant-mcp-link" type="button" onClick={onOpenMcpModal}>
                <Plug size={14} />
                管理 MCP 服务、令牌与审计
                <ChevronRight size={15} />
              </button>
            )}
          </>
        )}

        {view === 'settings' && (
          <>
            <div className="assistant-section-title">
              <strong>多模型配置中心</strong>
              <button type="button" className="btn-link" onClick={() => switchView('chat')}>
                返回对话
              </button>
            </div>

            {aiStatus?.allowClientByok === false ? (
              <p className="assistant-note">
                {aiStatus.enabled ? `管理员已指定服务端默认模型（${aiStatus.model}）。` : '管理员尚未启用模型服务。'}
              </p>
            ) : (
              <>
                <div className="ai-profile-bar" role="group" aria-label="已保存的模型方案">
                  {aiStatus?.enabled && (
                    <button
                      type="button"
                      className="ai-profile-chip"
                      aria-pressed={usingServerDefault}
                      onClick={() => handleChangeProfilePreset('__server__')}
                    >
                      <span className="assistant-model-dot" />
                      <span>服务端默认</span>
                    </button>
                  )}
                  {profileState.profiles.map((prof) => {
                    const selected = !usingServerDefault && activeProfile?.id === prof.id;
                    const ready = isProfileReady(prof, presets, aiStatus?.allowClientByok);
                    return (
                      <button
                        key={prof.id}
                        type="button"
                        className="ai-profile-chip"
                        aria-pressed={selected}
                        onClick={() => {
                          setProfileState((prev) => ({ ...prev, activeProfileId: prof.id }));
                          setShowApiKey(false);
                          setConnBadge(null);
                          setDiscoveredModels([]);
                          setModelsNote(null);
                        }}
                      >
                        <span className={`assistant-model-dot${ready ? '' : ' is-warn'}`} />
                        <span>{prof.name || prof.model || '未命名方案'}</span>
                      </button>
                    );
                  })}
                  <button
                    type="button"
                    className="ai-profile-chip is-add"
                    onClick={handleAddProfile}
                    title="新增独立配置方案（密钥彼此完全隔离）"
                  >
                    <Plus size={13} />
                    新增方案
                  </button>
                </div>

                <div className="ai-provider-panel" onChange={() => setConnBadge(null)}>
                  {usingServerDefault ? (
                    <p className="assistant-note" style={{ marginBottom: 0 }}>
                      当前使用服务端预置模型 <strong>{aiStatus?.model}</strong>（{aiStatus?.providerHost || '本地'}）。点击上方任意方案或「新增方案」即可配置自有 API Key。
                    </p>
                  ) : (
                    activeProfile && (
                      <>
                        <div className="ai-field-row">
                          <label className="ai-field" style={{ flex: 1 }}>
                            <span>方案名称</span>
                            <input
                              type="text"
                              className="text-input"
                              value={activeProfile.name}
                              placeholder="如 DeepSeek 主力 / Claude"
                              onChange={(e) => updateActiveProfile({ name: e.target.value })}
                            />
                          </label>
                          <label className="ai-field" style={{ flex: 1.2 }}>
                            <span>模型提供商预设</span>
                            <select
                              className="text-input"
                              value={activeProfile.presetId}
                              onChange={(e) => handleChangeProfilePreset(e.target.value)}
                            >
                              {presets.map((p) => (
                                <option key={p.id} value={p.id}>
                                  {p.label}
                                </option>
                              ))}
                            </select>
                          </label>
                        </div>

                        {activePreset?.hint && (
                          <p className="ai-preset-hint">{activePreset.hint}</p>
                        )}

                        <div className="ai-field-row">
                          <label className="ai-field" style={{ flex: 1 }}>
                            <span>协议格式</span>
                            <select
                              className="text-input"
                              value={activeProfile.protocol}
                              onChange={(e) =>
                                handleChangeProfileProtocol(e.target.value as AiProviderProtocol)
                              }
                            >
                              <option value="openai">OpenAI Chat 兼容</option>
                              <option value="openai-responses">OpenAI Responses (/responses)</option>
                              <option value="azure">Azure OpenAI</option>
                              <option value="anthropic">Anthropic Claude 原生</option>
                              <option value="gemini">Google Gemini 原生</option>
                            </select>
                          </label>
                          {activeProfile.protocol === 'azure' && (
                            <label className="ai-field" style={{ flex: 0.95 }}>
                              <span>API Version</span>
                              <input
                                type="text"
                                className="text-input"
                                value={activeProfile.apiVersion ?? ''}
                                placeholder="2025-01-01-preview"
                                onChange={(e) => updateActiveProfile({ apiVersion: e.target.value })}
                              />
                            </label>
                          )}
                        </div>

                        <label className="ai-field">
                          <span>Base URL</span>
                          <input
                            type="text"
                            className="text-input"
                            value={activeProfile.baseUrl}
                            placeholder={activePreset?.baseUrl || 'https://api.deepseek.com/v1'}
                            onChange={(e) => updateActiveProfile({ baseUrl: e.target.value })}
                          />
                        </label>

                        <div className="ai-field">
                          <span>
                            API Key（各方案独立隔离，
                            {isLocalProviderUrl(activeProfile.baseUrl, activePreset)
                              ? '本地服务可留空'
                              : '仅存本浏览器'}
                            ）
                          </span>
                          <div className="ai-key-input-wrap">
                            <input
                              type={showApiKey ? 'text' : 'password'}
                              className="text-input"
                              aria-label="API Key"
                              autoComplete="off"
                              value={activeProfile.apiKey}
                              placeholder={
                                isLocalProviderUrl(activeProfile.baseUrl, activePreset)
                                  ? '本地模型可留空'
                                  : 'sk-...'
                              }
                              onChange={(e) => updateActiveProfile({ apiKey: e.target.value })}
                            />
                            <button
                              type="button"
                              className="ai-key-eye"
                              aria-label={showApiKey ? '隐藏 API Key' : '显示 API Key'}
                              title={showApiKey ? '隐藏 API Key' : '显示 API Key'}
                              onClick={() => setShowApiKey((v) => !v)}
                            >
                              {showApiKey ? <EyeOff size={14} /> : <Eye size={14} />}
                            </button>
                          </div>
                        </div>

                        <div className="ai-field">
                          <span>模型名称（支持直接输入或点选推荐/实时拉取列表）</span>
                          <div className="ai-model-row">
                            <input
                              type="text"
                              className="text-input"
                              list={`ai-models-${activeProfile.id}`}
                              aria-label="模型名称"
                              value={activeProfile.model}
                              placeholder={activePreset?.defaultModel || 'deepseek-chat'}
                              onChange={(e) => updateActiveProfile({ model: e.target.value })}
                            />
                            <datalist id={`ai-models-${activeProfile.id}`}>
                              {combinedModelOptions.map((m) => (
                                <option key={m.id} value={m.id}>
                                  {m.label ? `${m.label} (${m.id})` : m.id}
                                </option>
                              ))}
                            </datalist>
                            <button
                              type="button"
                              className="ai-model-refresh"
                              disabled={loadingModels || !activeProfile.baseUrl.trim()}
                              onClick={() => void handleRefreshModels()}
                              title="向模型服务商拉取最新可用模型列表"
                            >
                              <RefreshCw size={12} className={loadingModels ? 'spin-icon' : undefined} />
                              刷新模型列表
                            </button>
                          </div>
                          {modelsNote && <span className="ai-models-status">{modelsNote}</span>}
                          {combinedModelOptions.length > 0 && (
                            <div className="ai-model-pills" role="group" aria-label="推荐与发现的模型">
                              {combinedModelOptions.slice(0, 16).map((m) => {
                                const ctxTag = formatContextTag(m.contextWindow);
                                return (
                                  <button
                                    key={m.id}
                                    type="button"
                                    className="ai-model-pill"
                                    aria-pressed={activeProfile.model === m.id}
                                    title={m.id}
                                    onClick={() => updateActiveProfile({ model: m.id })}
                                  >
                                    <span>{m.label || m.id}</span>
                                    {m.supportsReasoning && <em className="ai-cap-tag">推理</em>}
                                    {m.supportsTools && <em className="ai-cap-tag">工具</em>}
                                    {ctxTag && <em className="ai-cap-tag is-ctx">{ctxTag}</em>}
                                  </button>
                                );
                              })}
                            </div>
                          )}
                        </div>

                        <label className="ai-field">
                          <span>备用模型（主模型限流或故障时自动无缝切换）</span>
                          <select
                            className="text-input"
                            value={profileState.fallbackProfileId}
                            onChange={(e) =>
                              setProfileState((prev) => ({ ...prev, fallbackProfileId: e.target.value }))
                            }
                          >
                            <option value="">不启用备用切换</option>
                            {otherFallbackProfiles.map((fp) => {
                              const ready = isProfileReady(fp, presets, aiStatus?.allowClientByok);
                              return (
                                <option key={fp.id} value={fp.id} disabled={!ready}>
                                  {fp.name || fp.model} — {fp.model}
                                  {ready ? '' : '（未就绪）'}
                                </option>
                              );
                            })}
                          </select>
                        </label>

                        <label className="ai-security-toggle" title="API Key、自定义请求头及 URL 查询参数仅保存到当前标签页的会话存储">
                          <input
                            type="checkbox"
                            checked={profileState.sessionOnlyKeys}
                            onChange={(e) =>
                              setProfileState((prev) => ({
                                ...prev,
                                sessionOnlyKeys: e.target.checked,
                              }))
                            }
                          />
                          <span>仅当前会话保存 API Key、自定义请求头和 URL 查询参数</span>
                        </label>

                        <details className="ai-advanced-box">
                          <summary>
                            <SlidersHorizontal size={13} />
                            <span>高级参数</span>
                            <ChevronDown size={13} />
                          </summary>
                          <div className="ai-advanced-grid">
                            <div className="ai-field-row">
                              <label className="ai-field" style={{ flex: 1 }}>
                                <span>推理强度 (Reasoning Effort)</span>
                                <select
                                  className="text-input"
                                  value={activeProfile.reasoningEffort ?? ''}
                                  onChange={(e) =>
                                    updateActiveProfile({
                                      reasoningEffort: e.target.value as AiReasoningEffort | '',
                                    })
                                  }
                                >
                                  <option value="">模型默认</option>
                                  <option value="low">低（更快、省 Token）</option>
                                  <option value="medium">中（均衡推荐）</option>
                                  <option value="high">高（深度推理）</option>
                                </select>
                              </label>
                              <label className="ai-field" style={{ flex: 0.9 }}>
                                <span>最大输出 Token</span>
                                <input
                                  type="number"
                                  min={64}
                                  max={131072}
                                  className="text-input"
                                  value={activeProfile.maxTokens ?? ''}
                                  placeholder="自动"
                                  onChange={(e) => updateActiveProfile({ maxTokens: e.target.value })}
                                />
                              </label>
                            </div>

                            <label className="ai-security-toggle">
                              <input
                                type="checkbox"
                                checked={activeProfile.enablePromptCache !== false}
                                onChange={(e) =>
                                  updateActiveProfile({ enablePromptCache: e.target.checked })
                                }
                              />
                              <span>启用 Prompt Caching（Anthropic / 支持缓存的模型可显著降低多轮费用）</span>
                            </label>

                            <label className="ai-field">
                              <span>自定义 HTTP 请求头（每行 Key: Value 或 JSON）</span>
                              <textarea
                                value={activeProfile.customHeadersText ?? ''}
                                placeholder={'HTTP-Referer: https://office.example.com\nX-Title: Online Edit Office'}
                                onChange={(e) =>
                                  updateActiveProfile({ customHeadersText: e.target.value })
                                }
                              />
                            </label>
                          </div>
                        </details>
                      </>
                    )
                  )}

                  <div className="ai-profile-footer-row">
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm"
                      disabled={testingConn || !modelReady}
                      onClick={() => void handleTestConnection()}
                    >
                      {testingConn ? <Loader2 size={13} className="spin-icon" /> : <Check size={13} />}
                      测试连通
                    </button>
                    <div style={{ display: 'flex', gap: 10, alignItems: 'center' }}>
                      {activeProfile?.apiKey && (
                        <button
                          type="button"
                          className="btn-link"
                          style={{ fontSize: 11.5 }}
                          onClick={() => updateActiveProfile({ apiKey: '' })}
                        >
                          清空密钥
                        </button>
                      )}
                      {activeProfile && profileState.profiles.length > 1 && (
                        <button
                          type="button"
                          className="btn-link"
                          style={{ fontSize: 11.5, color: '#dc2626' }}
                          onClick={() => handleDeleteProfile(activeProfile.id)}
                        >
                          删除方案
                        </button>
                      )}
                    </div>
                  </div>
                </div>
              </>
            )}
            {connBadge && (
              <span role="status" className={`ai-conn-pill ${connBadge.ok ? 'ok' : 'err'}`}>
                {connBadge.text}
              </span>
            )}
          </>
        )}

        {view === 'chat' && (
          <div className="assistant-results">
            {turns.length > 0 && (
              <AssistantConversation
                turns={turns}
                disabled={locked}
                onRetry={(question) => void handleRunAgent(question)}
                onOpenSettings={() => switchView('settings')}
              />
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
            <summary>
              <Wand2 size={14} />
              离线工具<span>无需模型</span>
              <ChevronDown size={14} />
            </summary>
            <fieldset className="smart-action-list" disabled={locked} onClick={() => switchView('chat')}>
              {docType === 'doc' && (
                <>
                  <button type="button" className="smart-action-btn" onClick={buildWordTocProposal}>
                    <ListTree size={15} />
                    <div>
                      <strong>自动生成章节目录</strong>
                      <span>扫描全部 H1-H3 标题并插入顶部导航目录</span>
                    </div>
                  </button>
                  <button type="button" className="smart-action-btn" onClick={buildWordCleanupProposal}>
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
                  <button type="button" className="smart-action-btn" onClick={buildSheetTrimProposal}>
                    <Eraser size={15} />
                    <div>
                      <strong>批量清洗单元格首尾空白</strong>
                      <span>剔除复制粘贴带入的隐形空格，保留原样式</span>
                    </div>
                  </button>
                  <button type="button" className="smart-action-btn" onClick={buildSheetSummaryFormulaProposal}>
                    <Sigma size={15} />
                    <div>
                      <strong>自动追加列 SUM 汇总公式行</strong>
                      <span>识别所有数值列并在表尾生成动态求和公式</span>
                    </div>
                  </button>
                </>
              )}

              {docType === 'slide' && (
                <button type="button" className="smart-action-btn" onClick={buildSlideAlignProposal}>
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
        <ExpertSelection
          selected={selectedExperts}
          defaultId={suiteId}
          onChange={setSelectedExperts}
          onDone={() => switchView('chat')}
        />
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
            <button
              className="assistant-current-expert"
              type="button"
              onClick={() => switchView('experts')}
              title={expertNames}
              disabled={locked}
            >
              <Sparkles size={13} />
              {expertIds.length === 1 ? expertNames : `${expertIds.length} 位专家协作`}
              <ChevronDown size={12} />
            </button>
            {docType === 'sheet' && (
              <label title="仅向模型提供表头和表格结构，关闭跨文件正文读取，不再发送旧问答">
                <input
                  type="checkbox"
                  checked={privacyMode === 'schema_only'}
                  disabled={locked}
                  onChange={(e) => {
                    setPrivacyMode(e.target.checked ? 'schema_only' : 'full');
                    excludePriorContext();
                  }}
                />
                仅传表头
              </label>
            )}
            <label title="自动应用通过预演的低风险操作，其他操作会先请求确认">
              <input
                type="checkbox"
                checked={autoApply}
                disabled={locked}
                onChange={(e) => setAutoApply(e.target.checked)}
              />
              自动应用
            </label>
          </div>
          <div className="assistant-prompt">
            <textarea
              ref={inputRef}
              rows={2}
              aria-label="输入任务"
              disabled={locked}
              placeholder={
                docType === 'pdf'
                  ? '描述批注任务，或提供需要审阅的原文…'
                  : turns.length
                    ? '继续提问，或补充要求…'
                    : '描述你想完成的工作…'
              }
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
              <span>
                {applying
                  ? '正在应用…'
                  : proposing
                    ? '正在处理…'
                    : !modelReady
                      ? '请先配置模型'
                      : autoApply
                        ? '低风险操作自动应用 · Ctrl + Enter'
                        : '修改前预览 · Ctrl + Enter'}
              </span>
              <button
                type="button"
                className="assistant-send"
                aria-label={proposing ? '停止生成' : modelReady ? '发送指令' : '去配置模型'}
                title={proposing ? '停止生成' : modelReady ? '发送指令 (Ctrl + Enter)' : '配置模型'}
                disabled={applying || (!proposing && modelReady && !instruction.trim())}
                onClick={() => {
                  if (proposing) controllerRef.current?.abort();
                  else if (!modelReady) switchView('settings');
                  else void handleRunAgent();
                }}
              >
                {proposing ? (
                  <span className="assistant-stop" />
                ) : !modelReady ? (
                  <Settings2 size={16} />
                ) : (
                  <ArrowUp size={18} />
                )}
              </button>
            </div>
          </div>
        </footer>
      )}
    </aside>
  );
}
