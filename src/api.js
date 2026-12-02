/* Provider presets and direct API calls.

   An Office add-in runs inside a browser sandbox, so a deployed add-in must call
   the AI provider straight from the task pane: there is no server to act as a
   proxy. That only works when the provider allows cross-origin (CORS) requests.
   A blocked request surfaces as a TypeError, so it is re-thrown with
   err.code = "network" and the UI explains it.

   Two wire formats are supported:
   - "openai"    : POST {baseUrl}/chat/completions with a Bearer token
   - "anthropic" : POST {baseUrl}/v1/messages with x-api-key + anthropic-version */

(function () {
  const PROVIDERS = [
    {
      id: "openrouter",
      label: "OpenRouter",
      kind: "openai",
      baseUrl: "https://openrouter.ai/api/v1",
      models: [
        "openai/gpt-4o-mini",
        "openai/gpt-4o",
        "anthropic/claude-sonnet-4",
        "google/gemini-2.5-pro",
        "moonshotai/kimi-k2",
        "deepseek/deepseek-chat",
        "qwen/qwen-max",
      ],
      // OpenRouter uses these for attribution; they are optional.
      extraHeaders: {
        "HTTP-Referer": "https://github.com/",
        "X-Title": "Word AI Add-in",
      },
    },
    {
      id: "anthropic",
      label: "Anthropic (Claude)",
      kind: "anthropic",
      baseUrl: "https://api.anthropic.com",
      models: [
        "claude-sonnet-4-20250514",
        "claude-opus-4-20250514",
        "claude-3-7-sonnet-20250219",
        "claude-3-5-haiku-20241022",
      ],
    },
    {
      id: "openai",
      label: "OpenAI",
      kind: "openai",
      baseUrl: "https://api.openai.com/v1",
      models: ["gpt-4o-mini", "gpt-4o", "gpt-4.1-mini", "gpt-4.1", "o4-mini"],
    },
    {
      id: "deepseek",
      label: "DeepSeek",
      kind: "openai",
      baseUrl: "https://api.deepseek.com/v1",
      models: ["deepseek-chat", "deepseek-reasoner"],
    },
    {
      id: "moonshot",
      label: "Moonshot (Kimi)",
      kind: "openai",
      baseUrl: "https://api.moonshot.cn/v1",
      models: ["kimi-k2-0905-preview", "moonshot-v1-8k", "moonshot-v1-32k"],
    },
    {
      id: "zhipu",
      label: "Zhipu (GLM)",
      kind: "openai",
      baseUrl: "https://open.bigmodel.cn/api/paas/v4",
      models: ["glm-4-plus", "glm-4-flash"],
    },
    {
      id: "qwen",
      label: "Qwen (DashScope)",
      kind: "openai",
      baseUrl: "https://dashscope.aliyuncs.com/compatible-mode/v1",
      models: ["qwen-max", "qwen-plus", "qwen-turbo"],
    },
    {
      id: "custom",
      label: "Custom (OpenAI-compatible)",
      kind: "openai",
      baseUrl: "",
      models: [],
    },
  ];

  function getProvider(id) {
    return PROVIDERS.find((p) => p.id === id) || PROVIDERS[0];
  }

  function errorMessage(data) {
    const err = data && data.error;
    if (typeof err === "string") return err;
    if (err && typeof err.message === "string") return err.message;
    if (data && typeof data.message === "string") return data.message;
    return "";
  }

  async function post(url, headers, body) {
    let res;
    try {
      res = await fetch(url, {
        method: "POST",
        headers,
        body: JSON.stringify(body),
      });
    } catch (err) {
      const e = new Error("Network request failed");
      e.code = "network";
      throw e;
    }

    let data = null;
    try {
      data = await res.json();
    } catch {
      data = null;
    }

    if (!res.ok) {
      const e = new Error(errorMessage(data) || `HTTP ${res.status}`);
      e.code = "http";
      e.status = res.status;
      throw e;
    }
    if (!data) {
      throw new Error("Empty response from provider.");
    }
    return data;
  }

  function readContent(content) {
    if (typeof content === "string") return content;
    if (Array.isArray(content)) {
      return content
        .map((part) => (typeof part === "string" ? part : part && part.text) || "")
        .join("")
        .trim();
    }
    return "";
  }

  async function openaiChat(root, apiKey, model, messages, extraHeaders, maxTokens) {
    const body = { model, messages };
    if (maxTokens) body.max_tokens = maxTokens;

    const data = await post(
      `${root}/chat/completions`,
      {
        "Content-Type": "application/json",
        Authorization: `Bearer ${apiKey}`,
        ...(extraHeaders || {}),
      },
      body
    );

    const content = readContent(data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content);
    if (!content) throw new Error(errorMessage(data) || "No content in response.");
    return content;
  }

  async function anthropicChat(root, apiKey, model, messages, maxTokens) {
    const system = messages
      .filter((m) => m.role === "system")
      .map((m) => m.content)
      .join("\n\n");
    const rest = messages
      .filter((m) => m.role !== "system")
      .map((m) => ({ role: m.role, content: m.content }));

    const body = { model, max_tokens: maxTokens || 4096, messages: rest };
    if (system) body.system = system;

    const data = await post(
      `${root}/v1/messages`,
      {
        "Content-Type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true",
      },
      body
    );

    const text = (data.content || [])
      .filter((part) => part && part.type === "text")
      .map((part) => part.text)
      .join("\n")
      .trim();

    if (!text) throw new Error(errorMessage(data) || "No content in response.");
    return text;
  }

  async function chat({ providerId, baseUrl, apiKey, model, messages, maxTokens }) {
    const provider = getProvider(providerId);
    const root = (baseUrl || provider.baseUrl || "").replace(/\/+$/, "");

    if (!root) throw new Error("Missing API base URL.");
    if (!model) throw new Error("Missing model.");
    if (!apiKey) throw new Error("Missing API key.");

    if (provider.kind === "anthropic") {
      return anthropicChat(root, apiKey, model, messages, maxTokens);
    }
    return openaiChat(root, apiKey, model, messages, provider.extraHeaders, maxTokens);
  }

  window.API = { PROVIDERS, getProvider, chat };
})();
