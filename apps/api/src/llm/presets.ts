import type {
  AiModelCapabilities,
  AiProviderPreset,
  AiProviderProtocol,
  AiUsageMetrics,
} from './types.js';

export const AI_PROVIDER_PRESETS: readonly AiProviderPreset[] = [
  {
    id: 'deepseek',
    label: 'DeepSeek',
    protocol: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    defaultModel: 'deepseek-chat',
    requiresKey: true,
    hint: '性价比极高，表格公式、中文理解与推理能力出众',
    recommendedModels: [
      {
        id: 'deepseek-chat',
        label: 'DeepSeek-V3 (Chat)',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.27,
        outputPricePerMTok: 1.1,
      },
      {
        id: 'deepseek-reasoner',
        label: 'DeepSeek-R1 (Reasoner)',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 0.55,
        outputPricePerMTok: 2.19,
      },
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
      {
        id: 'gpt-4.1',
        label: 'GPT-4.1',
        contextWindow: 1_047_576,
        maxOutputTokens: 32_768,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 2.0,
        outputPricePerMTok: 8.0,
      },
      {
        id: 'gpt-4o',
        label: 'GPT-4o',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 2.5,
        outputPricePerMTok: 10.0,
      },
      {
        id: 'gpt-5',
        label: 'GPT-5',
        contextWindow: 400_000,
        maxOutputTokens: 32_768,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 1.25,
        outputPricePerMTok: 10.0,
      },
      {
        id: 'gpt-5-mini',
        label: 'GPT-5 mini',
        contextWindow: 400_000,
        maxOutputTokens: 32_768,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 0.25,
        outputPricePerMTok: 2.0,
      },
      {
        id: 'o4-mini',
        label: 'o4-mini',
        contextWindow: 200_000,
        maxOutputTokens: 100_000,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 1.1,
        outputPricePerMTok: 4.4,
      },
      {
        id: 'o3',
        label: 'o3',
        contextWindow: 200_000,
        maxOutputTokens: 100_000,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 2.0,
        outputPricePerMTok: 8.0,
      },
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
      {
        id: 'claude-sonnet-4-20250514',
        label: 'Claude Sonnet 4',
        contextWindow: 200_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 3.0,
        outputPricePerMTok: 15.0,
      },
      {
        id: 'claude-opus-4-20250514',
        label: 'Claude Opus 4',
        contextWindow: 200_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 15.0,
        outputPricePerMTok: 75.0,
      },
      {
        id: 'claude-3-7-sonnet-20250219',
        label: 'Claude 3.7 Sonnet',
        contextWindow: 200_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 3.0,
        outputPricePerMTok: 15.0,
      },
      {
        id: 'claude-3-5-haiku-20241022',
        label: 'Claude 3.5 Haiku',
        contextWindow: 200_000,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.8,
        outputPricePerMTok: 4.0,
      },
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
      {
        id: 'gemini-2.5-flash',
        label: 'Gemini 2.5 Flash',
        contextWindow: 1_048_576,
        maxOutputTokens: 65_536,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 0.15,
        outputPricePerMTok: 0.6,
      },
      {
        id: 'gemini-2.5-pro',
        label: 'Gemini 2.5 Pro',
        contextWindow: 1_048_576,
        maxOutputTokens: 65_536,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 1.25,
        outputPricePerMTok: 10.0,
      },
      {
        id: 'gemini-2.0-flash',
        label: 'Gemini 2.0 Flash',
        contextWindow: 1_048_576,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.1,
        outputPricePerMTok: 0.4,
      },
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
      {
        id: 'qwen-plus',
        label: 'Qwen-Plus',
        contextWindow: 131_072,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.4,
        outputPricePerMTok: 1.2,
      },
      {
        id: 'qwen-max',
        label: 'Qwen-Max',
        contextWindow: 32_768,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 1.6,
        outputPricePerMTok: 6.4,
      },
      {
        id: 'qwen3-235b-a22b',
        label: 'Qwen3 235B',
        contextWindow: 131_072,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
      {
        id: 'qwq-plus',
        label: 'QwQ-Plus (推理)',
        contextWindow: 131_072,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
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
      {
        id: 'glm-4-plus',
        label: 'GLM-4-Plus',
        contextWindow: 128_000,
        maxOutputTokens: 4_096,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.7,
        outputPricePerMTok: 0.7,
      },
      {
        id: 'glm-4.5',
        label: 'GLM-4.5',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
      },
      {
        id: 'glm-z1-air',
        label: 'GLM-Z1-Air (推理)',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
      },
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
      {
        id: 'kimi-k2-0711-preview',
        label: 'Kimi K2',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.6,
        outputPricePerMTok: 2.5,
      },
      {
        id: 'kimi-k2-thinking',
        label: 'Kimi K2 Thinking',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 0.6,
        outputPricePerMTok: 2.5,
      },
      {
        id: 'moonshot-v1-128k',
        label: 'Moonshot v1 128K',
        contextWindow: 128_000,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
      },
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
      {
        id: 'anthropic/claude-sonnet-4',
        label: 'Claude Sonnet 4',
        contextWindow: 200_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 3.0,
        outputPricePerMTok: 15.0,
      },
      {
        id: 'openai/gpt-4.1',
        label: 'GPT-4.1',
        contextWindow: 1_047_576,
        maxOutputTokens: 32_768,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 2.0,
        outputPricePerMTok: 8.0,
      },
      {
        id: 'google/gemini-2.5-pro',
        label: 'Gemini 2.5 Pro',
        contextWindow: 1_048_576,
        maxOutputTokens: 65_536,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 1.25,
        outputPricePerMTok: 10.0,
      },
      {
        id: 'deepseek/deepseek-r1',
        label: 'DeepSeek R1',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 0.55,
        outputPricePerMTok: 2.19,
      },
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
      {
        id: 'deepseek-ai/DeepSeek-V3',
        label: 'DeepSeek-V3',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.27,
        outputPricePerMTok: 1.1,
      },
      {
        id: 'deepseek-ai/DeepSeek-R1',
        label: 'DeepSeek-R1',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 0.55,
        outputPricePerMTok: 2.19,
      },
      {
        id: 'Qwen/Qwen3-235B-A22B',
        label: 'Qwen3 235B',
        contextWindow: 131_072,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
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
      {
        id: 'llama-3.3-70b-versatile',
        label: 'Llama 3.3 70B',
        contextWindow: 128_000,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 0.59,
        outputPricePerMTok: 0.79,
      },
      {
        id: 'qwen-qwq-32b',
        label: 'Qwen QwQ 32B',
        contextWindow: 128_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
      {
        id: 'deepseek-r1-distill-llama-70b',
        label: 'DeepSeek R1 Distill 70B',
        contextWindow: 128_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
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
      {
        id: 'gpt-4o',
        label: 'gpt-4o (Deployment)',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 2.5,
        outputPricePerMTok: 10.0,
      },
      {
        id: 'gpt-4.1',
        label: 'gpt-4.1 (Deployment)',
        contextWindow: 1_047_576,
        maxOutputTokens: 32_768,
        supportsReasoning: false,
        supportsTools: true,
        inputPricePerMTok: 2.0,
        outputPricePerMTok: 8.0,
      },
      {
        id: 'o4-mini',
        label: 'o4-mini (Deployment)',
        contextWindow: 200_000,
        maxOutputTokens: 100_000,
        supportsReasoning: true,
        supportsTools: true,
        inputPricePerMTok: 1.1,
        outputPricePerMTok: 4.4,
      },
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
      {
        id: 'qwen2.5:14b',
        label: 'Qwen 2.5 14B',
        contextWindow: 32_768,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
      },
      {
        id: 'qwen3:14b',
        label: 'Qwen 3 14B',
        contextWindow: 40_960,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
      {
        id: 'deepseek-r1:14b',
        label: 'DeepSeek R1 14B',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: false,
      },
      {
        id: 'llama3.1:8b',
        label: 'Llama 3.1 8B',
        contextWindow: 128_000,
        maxOutputTokens: 4_096,
        supportsReasoning: false,
        supportsTools: true,
      },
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
      {
        id: 'qwen2.5-14b-instruct',
        label: 'Qwen 2.5 14B Instruct',
        contextWindow: 32_768,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
      },
      {
        id: 'qwen3-14b',
        label: 'Qwen 3 14B',
        contextWindow: 40_960,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: true,
      },
      {
        id: 'deepseek-r1-distill-qwen-14b',
        label: 'DeepSeek R1 Distill 14B',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: true,
        supportsTools: false,
      },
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
      {
        id: 'gpt-4o',
        label: 'gpt-4o',
        contextWindow: 128_000,
        maxOutputTokens: 16_384,
        supportsReasoning: false,
        supportsTools: true,
      },
      {
        id: 'deepseek-chat',
        label: 'deepseek-chat',
        contextWindow: 64_000,
        maxOutputTokens: 8_192,
        supportsReasoning: false,
        supportsTools: true,
      },
      {
        id: 'claude-sonnet-4-20250514',
        label: 'claude-sonnet-4',
        contextWindow: 200_000,
        maxOutputTokens: 16_384,
        supportsReasoning: true,
        supportsTools: true,
      },
    ],
  },
];

interface PricingRule {
  pattern: RegExp;
  input: number;
  output: number;
  cachedInput?: number;
  contextWindow?: number;
}

const PRICING_RULES: readonly PricingRule[] = [
  { pattern: /deepseek-reasoner|deepseek-r1(?!-distill)/i, input: 0.55, output: 2.19, cachedInput: 0.14, contextWindow: 64_000 },
  { pattern: /deepseek-chat|deepseek-v3/i, input: 0.27, output: 1.1, cachedInput: 0.07, contextWindow: 64_000 },
  { pattern: /^gpt-5-mini/i, input: 0.25, output: 2.0, cachedInput: 0.025, contextWindow: 400_000 },
  { pattern: /^gpt-5-nano/i, input: 0.05, output: 0.4, cachedInput: 0.005, contextWindow: 400_000 },
  { pattern: /^gpt-5/i, input: 1.25, output: 10.0, cachedInput: 0.125, contextWindow: 400_000 },
  { pattern: /^gpt-4\.1-mini/i, input: 0.4, output: 1.6, cachedInput: 0.1, contextWindow: 1_047_576 },
  { pattern: /^gpt-4\.1-nano/i, input: 0.1, output: 0.4, cachedInput: 0.025, contextWindow: 1_047_576 },
  { pattern: /^gpt-4\.1/i, input: 2.0, output: 8.0, cachedInput: 0.5, contextWindow: 1_047_576 },
  { pattern: /^gpt-4o-mini/i, input: 0.15, output: 0.6, cachedInput: 0.075, contextWindow: 128_000 },
  { pattern: /^gpt-4o/i, input: 2.5, output: 10.0, cachedInput: 1.25, contextWindow: 128_000 },
  { pattern: /^o4-mini|^o3-mini/i, input: 1.1, output: 4.4, cachedInput: 0.275, contextWindow: 200_000 },
  { pattern: /^o3(-|$)/i, input: 2.0, output: 8.0, cachedInput: 0.5, contextWindow: 200_000 },
  { pattern: /^o1(-|$)/i, input: 15.0, output: 60.0, cachedInput: 7.5, contextWindow: 200_000 },
  { pattern: /claude-(?:opus-4|4-opus)/i, input: 15.0, output: 75.0, cachedInput: 1.5, contextWindow: 200_000 },
  { pattern: /claude-(?:sonnet-4|4-sonnet|3[.-]7-sonnet|3[.-]5-sonnet)/i, input: 3.0, output: 15.0, cachedInput: 0.3, contextWindow: 200_000 },
  { pattern: /claude-(?:haiku-4|3[.-]5-haiku)/i, input: 0.8, output: 4.0, cachedInput: 0.08, contextWindow: 200_000 },
  { pattern: /gemini-2\.5-pro|gemini-3.*pro/i, input: 1.25, output: 10.0, cachedInput: 0.31, contextWindow: 1_048_576 },
  { pattern: /gemini-2\.5-flash|gemini-3.*flash/i, input: 0.15, output: 0.6, cachedInput: 0.0375, contextWindow: 1_048_576 },
  { pattern: /gemini-2\.0-flash/i, input: 0.1, output: 0.4, cachedInput: 0.025, contextWindow: 1_048_576 },
  { pattern: /^qwen-max/i, input: 1.6, output: 6.4, contextWindow: 32_768 },
  { pattern: /^qwen-plus/i, input: 0.4, output: 1.2, contextWindow: 131_072 },
  { pattern: /^qwen-turbo/i, input: 0.05, output: 0.2, contextWindow: 131_072 },
  { pattern: /^glm-4-plus/i, input: 0.7, output: 0.7, contextWindow: 128_000 },
  { pattern: /^kimi-k2/i, input: 0.6, output: 2.5, contextWindow: 128_000 },
  { pattern: /llama-3\.3-70b/i, input: 0.59, output: 0.79, contextWindow: 128_000 },
];

function extractBareModelName(model: string): string {
  const trimmed = model.trim().toLowerCase();
  const slashIdx = trimmed.lastIndexOf('/');
  return slashIdx >= 0 ? trimmed.slice(slashIdx + 1) : trimmed;
}

function isLikelyLocalBaseUrl(baseUrl: string): boolean {
  try {
    const host = new URL(baseUrl).hostname.toLowerCase().replace(/^\[|\]$/g, '');
    return (
      host === 'localhost' ||
      host.endsWith('.localhost') ||
      host === '::1' ||
      host.startsWith('127.') ||
      host.startsWith('10.') ||
      host.startsWith('192.168.') ||
      /^172\.(1[6-9]|2\d|3[0-1])\./.test(host)
    );
  } catch {
    return false;
  }
}

export function resolveModelCapabilities(
  protocol: AiProviderProtocol,
  baseUrl: string,
  model: string,
): AiModelCapabilities {
  const bare = extractBareModelName(model);
  const local = isLikelyLocalBaseUrl(baseUrl);

  const isOpenAiReasoning = /^o[134](-|$)|^gpt-5/i.test(bare);
  const isDeepSeekReasoning = /deepseek-reasoner|deepseek-r1/i.test(bare);
  const isQwenThinking = /^qwen3|^qwq/i.test(bare);
  const isKimiThinking = /kimi-k2.*thinking/i.test(bare);
  const isZhipuThinking = /^glm-z1/i.test(bare);
  const isClaudeThinking = /claude-(?:3[.-]7|4|sonnet-4|opus-4|haiku-4)/i.test(bare);
  const isGeminiThinking = /gemini-(?:2\.5|3)/i.test(bare);

  const isReasoningModel =
    isOpenAiReasoning ||
    isDeepSeekReasoning ||
    isQwenThinking ||
    isKimiThinking ||
    isZhipuThinking ||
    isGeminiThinking;

  const isOpenAiLike =
    protocol === 'openai' || protocol === 'openai-responses' || protocol === 'azure';

  const useMaxCompletionTokens = isOpenAiLike && isOpenAiReasoning;
  const omitTemperature =
    (isOpenAiLike && isOpenAiReasoning) || /deepseek-reasoner/i.test(bare);
  const systemRole: 'system' | 'developer' =
    isOpenAiLike && isOpenAiReasoning ? 'developer' : 'system';

  const supportsReasoningEffort = isOpenAiLike && isOpenAiReasoning;
  const supportsAnthropicThinking = protocol === 'anthropic' && isClaudeThinking;
  const supportsGeminiThinking = protocol === 'gemini' && isGeminiThinking;

  const supportsPromptCache =
    protocol === 'anthropic' ||
    protocol === 'gemini' ||
    isOpenAiReasoning ||
    /^gpt-4/i.test(bare) ||
    /deepseek/i.test(bare);

  const pricing = local ? undefined : PRICING_RULES.find((r) => r.pattern.test(bare));
  const presetMatch = AI_PROVIDER_PRESETS.flatMap((p) => p.recommendedModels).find(
    (m) => m.id.toLowerCase() === model.trim().toLowerCase() || extractBareModelName(m.id) === bare,
  );

  const defaultMaxTokens =
    protocol === 'anthropic'
      ? 8_192
      : isOpenAiReasoning || isKimiThinking || isGeminiThinking
        ? 16_384
        : 8_192;

  return {
    isReasoningModel: isReasoningModel || supportsAnthropicThinking,
    supportsReasoningEffort,
    supportsAnthropicThinking,
    supportsGeminiThinking,
    useMaxCompletionTokens,
    omitTemperature,
    systemRole,
    minTestTokens: isReasoningModel ? 256 : 32,
    defaultMaxTokens,
    supportsPromptCache,
    supportsStreamUsage: protocol === 'openai' || protocol === 'azure',
    contextWindow: presetMatch?.contextWindow ?? pricing?.contextWindow ?? 128_000,
    ...(pricing
      ? {
          inputPricePerMTok: pricing.input,
          outputPricePerMTok: pricing.output,
          cachedInputPricePerMTok: pricing.cachedInput,
        }
      : {}),
  };
}

export function estimateUsageCostUsd(
  usage: Pick<AiUsageMetrics, 'inputTokens' | 'outputTokens' | 'cachedInputTokens'>,
  caps: AiModelCapabilities,
): number | undefined {
  if (caps.inputPricePerMTok === undefined || caps.outputPricePerMTok === undefined) {
    return undefined;
  }
  const cached = Math.min(usage.inputTokens, usage.cachedInputTokens ?? 0);
  const uncachedInput = Math.max(0, usage.inputTokens - cached);
  const cachedPrice = caps.cachedInputPricePerMTok ?? caps.inputPricePerMTok * 0.25;
  const usd =
    (uncachedInput * caps.inputPricePerMTok +
      cached * cachedPrice +
      usage.outputTokens * caps.outputPricePerMTok) /
    1_000_000;
  return Math.round(usd * 1_000_000) / 1_000_000;
}
