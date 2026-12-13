import type { ConnectionMode, ProviderKind } from './types';

/** Vendor templates used to pre-fill the connector form. No secrets here. */
export interface ProviderPreset {
  id: string;
  label: string;
  kind: ProviderKind;
  baseUrl: string;
  defaultModel: string;
  /** Whether an API key is required (false for local servers like Ollama). */
  requiresKey: boolean;
  /** Suggested connection mode (vendors known to block browser CORS default to the proxy). */
  connectionMode?: ConnectionMode;
  /** Short setup hint shown under the form. */
  hint?: string;
  /** Where to obtain a key. */
  docsUrl?: string;
}

export const PROVIDER_PRESETS: ProviderPreset[] = [
  {
    id: 'openai',
    label: 'OpenAI',
    kind: 'openai-compatible',
    baseUrl: 'https://api.openai.com/v1',
    defaultModel: 'gpt-4o-mini',
    requiresKey: true,
    docsUrl: 'https://platform.openai.com/api-keys',
  },
  {
    id: 'anthropic',
    label: 'Anthropic Claude',
    kind: 'anthropic',
    baseUrl: 'https://api.anthropic.com',
    defaultModel: 'claude-sonnet-4-5',
    requiresKey: true,
    docsUrl: 'https://console.anthropic.com/settings/keys',
  },
  {
    id: 'gemini',
    label: 'Google Gemini',
    kind: 'gemini',
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta',
    defaultModel: 'gemini-2.5-flash',
    requiresKey: true,
    docsUrl: 'https://aistudio.google.com/apikey',
  },
  {
    id: 'deepseek',
    label: 'DeepSeek',
    kind: 'openai-compatible',
    baseUrl: 'https://api.deepseek.com/v1',
    defaultModel: 'deepseek-chat',
    requiresKey: true,
    docsUrl: 'https://platform.deepseek.com/api_keys',
  },
  {
    id: 'qwen',
    label: '阿里百炼 / 通义千问',
    kind: 'openai-compatible',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    defaultModel: 'qwen-plus',
    requiresKey: true,
    connectionMode: 'proxy',
    hint: 'DashScope OpenAI 兼容端点；国际站可改为 https://dashscope-intl.aliyuncs.com/compatible-mode/v1。浏览器直连常被 CORS 拦截，默认经本地代理。',
    docsUrl: 'https://bailian.console.aliyun.com/',
  },
  {
    id: 'openrouter',
    label: 'OpenRouter',
    kind: 'openai-compatible',
    baseUrl: 'https://openrouter.ai/api/v1',
    defaultModel: 'openai/gpt-4o-mini',
    requiresKey: true,
    docsUrl: 'https://openrouter.ai/keys',
  },
  {
    id: 'ollama',
    label: 'Ollama（本地）',
    kind: 'ollama',
    baseUrl: 'http://localhost:11434/v1',
    defaultModel: 'llama3.1',
    requiresKey: false,
    hint: '无需 API Key。直连需以 OLLAMA_ORIGINS=* 启动 Ollama，或改用本地代理。',
  },
  {
    id: 'custom',
    label: '自定义（OpenAI 兼容）',
    kind: 'openai-compatible',
    baseUrl: '',
    defaultModel: '',
    requiresKey: false,
    hint: '任何实现 /chat/completions 的网关：vLLM、LM Studio、Moonshot、智谱、硅基流动、One API 等。',
  },
];

export const PROVIDER_KIND_LABELS: Record<ProviderKind, string> = {
  'openai-compatible': 'OpenAI 兼容',
  anthropic: 'Anthropic Messages',
  gemini: 'Google Gemini',
  ollama: 'Ollama',
};

export function findPreset(id: string | undefined): ProviderPreset | undefined {
  return id ? PROVIDER_PRESETS.find((p) => p.id === id) : undefined;
}

/** Whether a protocol needs an API key to work. */
export function kindRequiresKey(kind: ProviderKind): boolean {
  return kind === 'anthropic' || kind === 'gemini';
}
