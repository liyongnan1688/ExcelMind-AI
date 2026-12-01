export interface LlmConfig {
  provider: string;
  baseUrl: string;
  apiKey: string;
  model: string;
  temperature?: number;
  maxTokens?: number;
  thinkingMode?: 'auto' | 'disabled' | 'budget';
  thinkingBudget?: number;
  systemPromptAddition: string;
}

export interface PresetProvider {
  id: string;
  name: string;
  baseUrl: string;
  model: string;
  description: string;
}

export const PRESET_PROVIDERS: PresetProvider[] = [
  {
    id: 'deepseek',
    name: 'DeepSeek 官方',
    baseUrl: 'https://api.deepseek.com/v1',
    model: 'deepseek-chat',
    description: '性价比高，代码生成能力强，推荐使用',
  },
  {
    id: 'aliyun-qwen',
    name: '阿里通义千问 (Qwen)',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    model: 'qwen-plus',
    description: '阿里云百炼兼容模式，响应速度快',
  },
  {
    id: 'zhipu-glm',
    name: '智谱 AI (GLM-4)',
    baseUrl: 'https://open.bigmodel.cn/api/paas/v4',
    model: 'glm-4-flash',
    description: 'GLM 官方接口，支持高并发',
  },
  {
    id: 'ollama',
    name: '本地 Ollama (私有化)',
    baseUrl: 'http://localhost:11434/v1',
    model: 'qwen2.5-coder:7b',
    description: '本地离线模型，保护企业核心数据',
  },
  {
    id: 'custom',
    name: '自定义 (OpenAI 兼容)',
    baseUrl: 'https://api.openai.com/v1',
    model: 'gpt-4o',
    description: '适配任何兼容 /v1/chat/completions 的接口',
  },
];

const CONFIG_STORAGE_KEY = 'excelmind_ai_llm_config';
const LEGACY_STORAGE_KEY = 'lee_excel_llm_config';

const DEFAULT_LLM_CONFIG: LlmConfig = {
  provider: 'deepseek',
  baseUrl: 'https://api.deepseek.com/v1',
  apiKey: '',
  model: 'deepseek-chat',
  maxTokens: undefined,
  thinkingMode: 'auto',
  thinkingBudget: undefined,
  systemPromptAddition: '',
};

export function loadLlmConfig(): LlmConfig {
  try {
    let raw = localStorage.getItem(CONFIG_STORAGE_KEY);
    if (!raw) {
      raw = localStorage.getItem(LEGACY_STORAGE_KEY);
    }
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return {
          ...DEFAULT_LLM_CONFIG,
          ...parsed,
          provider: typeof parsed.provider === 'string' && parsed.provider ? parsed.provider : DEFAULT_LLM_CONFIG.provider,
          baseUrl: typeof parsed.baseUrl === 'string' ? parsed.baseUrl : DEFAULT_LLM_CONFIG.baseUrl,
          apiKey: typeof parsed.apiKey === 'string' ? parsed.apiKey : DEFAULT_LLM_CONFIG.apiKey,
          model: typeof parsed.model === 'string' && parsed.model ? parsed.model : DEFAULT_LLM_CONFIG.model,
          thinkingMode: parsed.thinkingMode === 'on' || parsed.thinkingMode === 'off' || parsed.thinkingMode === 'auto'
            ? parsed.thinkingMode
            : DEFAULT_LLM_CONFIG.thinkingMode,
          systemPromptAddition: typeof parsed.systemPromptAddition === 'string' ? parsed.systemPromptAddition : '',
        };
      }
    }
  } catch (e) {
    console.error('Failed to load llm config:', e);
  }
  return { ...DEFAULT_LLM_CONFIG };
}

export function saveLlmConfig(config: LlmConfig): void {
  try {
    localStorage.setItem(CONFIG_STORAGE_KEY, JSON.stringify(config));
  } catch (e) {
    console.error('Failed to save llm config:', e);
  }
}
