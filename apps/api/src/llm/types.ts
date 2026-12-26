export type AiProviderProtocol =
  | 'openai'
  | 'openai-responses'
  | 'azure'
  | 'anthropic'
  | 'gemini';

export type AiReasoningEffort = 'low' | 'medium' | 'high';

export const VALID_AI_PROTOCOLS = new Set<AiProviderProtocol>([
  'openai',
  'openai-responses',
  'azure',
  'anthropic',
  'gemini',
]);

export interface AiModelPresetInfo {
  id: string;
  label?: string;
  contextWindow: number;
  maxOutputTokens?: number;
  supportsReasoning?: boolean;
  supportsTools?: boolean;
  inputPricePerMTok?: number;
  outputPricePerMTok?: number;
}

export interface AiProviderConfig {
  protocol: AiProviderProtocol;
  baseUrl: string;
  model: string;
  apiKey?: string;
  apiVersion?: string;
  reasoningEffort?: AiReasoningEffort;
  thinkingBudgetTokens?: number;
  maxTokens?: number;
  enablePromptCache?: boolean;
  customHeaders?: Record<string, string>;
}

export interface AiProviderPreset {
  id: string;
  label: string;
  protocol: AiProviderProtocol;
  baseUrl: string;
  defaultModel: string;
  requiresKey: boolean;
  isLocal?: boolean;
  defaultApiVersion?: string;
  hint: string;
  recommendedModels: readonly AiModelPresetInfo[];
}

export interface AiModelCapabilities {
  isReasoningModel: boolean;
  supportsReasoningEffort: boolean;
  supportsAnthropicThinking: boolean;
  supportsGeminiThinking: boolean;
  useMaxCompletionTokens: boolean;
  omitTemperature: boolean;
  systemRole: 'system' | 'developer';
  minTestTokens: number;
  defaultMaxTokens: number;
  supportsPromptCache: boolean;
  supportsStreamUsage: boolean;
  contextWindow: number;
  inputPricePerMTok?: number;
  outputPricePerMTok?: number;
  cachedInputPricePerMTok?: number;
}

export interface AiUsageMetrics {
  inputTokens: number;
  outputTokens: number;
  reasoningTokens?: number;
  cachedInputTokens?: number;
  cacheCreationTokens?: number;
  totalTokens: number;
  estimatedCostUsd?: number;
  durationMs?: number;
  turns?: number;
  model?: string;
  protocol?: AiProviderProtocol;
}

export interface LlmToolSchema {
  name: string;
  description: string;
  parameters: Record<string, unknown>;
}

export interface LlmToolCall {
  id: string;
  name: string;
  arguments: Record<string, unknown>;
  /** Gemini 2.5/3 thinking signature that must be echoed verbatim on multi-turn tool calls. */
  thoughtSignature?: string;
}

export interface LlmThinkingBlock {
  type: 'thinking' | 'redacted_thinking';
  thinking?: string;
  signature?: string;
  data?: string;
}

export type LlmMessage =
  | { role: 'system'; content: string }
  | { role: 'user'; content: string }
  | {
      role: 'assistant';
      content: string;
      reasoningContent?: string;
      thinkingBlocks?: LlmThinkingBlock[];
      toolCalls?: LlmToolCall[];
    }
  | { role: 'tool'; toolCallId: string; name: string; content: string };

export interface LlmTurnResult {
  text: string;
  reasoning?: string;
  thinkingBlocks?: LlmThinkingBlock[];
  toolCalls: LlmToolCall[];
  usage?: AiUsageMetrics;
  finishReason?: string;
  truncated?: boolean;
  usedTextToolFallback?: boolean;
}

export interface LlmStreamCallbacks {
  onReasoningDelta?: (delta: string) => void;
  onTextDelta?: (delta: string) => void;
}

export interface AiDiscoveredModel {
  id: string;
  label?: string;
  ownedBy?: string;
  contextWindow?: number;
  supportsReasoning?: boolean;
  supportsTools?: boolean;
}

export interface AiDiscoverModelsResult {
  models: AiDiscoveredModel[];
  source: 'live' | 'preset';
  note?: string;
}

export type LlmErrorCode =
  | 'AUTH_ERROR'
  | 'BILLING_ERROR'
  | 'PERMISSION_ERROR'
  | 'MODEL_NOT_FOUND'
  | 'RATE_LIMITED'
  | 'BAD_REQUEST'
  | 'CONTEXT_LENGTH'
  | 'TOOLS_UNSUPPORTED'
  | 'UPSTREAM_OVERLOADED'
  | 'NETWORK_ERROR'
  | 'TIMEOUT'
  | 'ABORTED'
  | 'SSRF_BLOCKED'
  | 'UNKNOWN';

export class LlmError extends Error {
  statusCode: number;
  code: LlmErrorCode;
  hint: string;
  upstreamStatus?: number;
  retryable: boolean;
  retryAfterMs?: number;

  constructor(params: {
    message: string;
    statusCode: number;
    code: LlmErrorCode;
    hint: string;
    upstreamStatus?: number;
    retryable?: boolean;
    retryAfterMs?: number;
  }) {
    super(params.message);
    this.name = 'LlmError';
    this.statusCode = params.statusCode;
    this.code = params.code;
    this.hint = params.hint;
    this.upstreamStatus = params.upstreamStatus;
    this.retryable = Boolean(params.retryable);
    this.retryAfterMs = params.retryAfterMs;
  }
}
