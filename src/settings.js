UI.apply();

Office.onReady(() => {
  const d = window.AI_DEFAULTS || {};
  const providerSelect = document.getElementById("provider");
  const baseUrlInput = document.getElementById("base-url");
  const keyInput = document.getElementById("api-key");
  const modelInput = document.getElementById("model");
  const modelList = document.getElementById("model-options");

  API.PROVIDERS.forEach((p) => {
    const opt = document.createElement("option");
    opt.value = p.id;
    opt.textContent = p.label;
    providerSelect.appendChild(opt);
  });

  const savedProvider = API.getProvider(localStorage.getItem("ai_provider") || d.provider).id;
  providerSelect.value = savedProvider;
  baseUrlInput.value = localStorage.getItem("ai_base_url") || API.getProvider(savedProvider).baseUrl;
  keyInput.value = localStorage.getItem("ai_api_key") || "";
  modelInput.value =
    localStorage.getItem("ai_model") || d.model || API.getProvider(savedProvider).models[0] || "";

  renderModelOptions();

  providerSelect.addEventListener("change", () => {
    const provider = API.getProvider(providerSelect.value);
    baseUrlInput.value = provider.baseUrl;
    if (provider.models.length) modelInput.value = provider.models[0];
    renderModelOptions();
    setStatus(UI.t("providerStatus", { s: provider.label }));
  });

  const langSelect = document.getElementById("lang");
  langSelect.value = UI.getLang();
  langSelect.addEventListener("change", () => {
    UI.setLang(langSelect.value);
    renderThemes();
    setStatus(UI.t("languageStatus", { s: langSelect.value === "zh" ? "中文" : "English" }));
  });

  renderThemes();

  const colorInput = document.getElementById("custom-color");
  const hexInput = document.getElementById("custom-hex");
  colorInput.value = UI.getCustomColor();
  hexInput.value = UI.getCustomColor();

  colorInput.addEventListener("input", () => applyCustomColor(colorInput.value));
  colorInput.addEventListener("change", () => applyCustomColor(colorInput.value));
  hexInput.addEventListener("change", () => {
    const hex = UI.normalizeHex(hexInput.value);
    if (hex) {
      applyCustomColor(hex);
    } else {
      hexInput.value = UI.getCustomColor();
      setStatus(UI.t("customInvalid"));
    }
  });

  document.getElementById("save-btn").addEventListener("click", save);
  document.getElementById("test-btn").addEventListener("click", testConnection);

  function renderModelOptions() {
    const provider = API.getProvider(providerSelect.value);
    modelList.innerHTML = "";
    provider.models.forEach((m) => {
      const opt = document.createElement("option");
      opt.value = m;
      modelList.appendChild(opt);
    });
  }
});

function setStatus(text) {
  document.getElementById("status").textContent = text;
}

function renderThemes() {
  const list = document.getElementById("theme-list");
  const current = UI.getTheme();
  list.innerHTML = "";

  UI.THEMES.forEach(({ id, key }) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "theme-option" + (id === current ? " selected" : "");
    btn.title = UI.t(key);

    const swatch = document.createElement("span");
    swatch.className = "swatch";
    swatch.dataset.theme = id;
    if (id === "custom") swatch.style.background = UI.getCustomColor();

    const name = document.createElement("span");
    name.className = "name";
    name.textContent = UI.t(key);

    btn.append(swatch, name);
    btn.addEventListener("click", () => {
      UI.setTheme(id);
      renderThemes();
      setStatus(UI.t("themeStatus", { s: UI.t(key) }));
    });
    list.appendChild(btn);
  });
}

function applyCustomColor(value) {
  const hex = UI.normalizeHex(value);
  if (!hex) return;
  UI.setCustomColor(hex);

  const colorInput = document.getElementById("custom-color");
  const hexInput = document.getElementById("custom-hex");
  colorInput.value = hex;
  hexInput.value = hex;

  renderThemes();
  setStatus(UI.t("themeStatus", { s: `${UI.t("themeCustom")} ${hex}` }));
}

function save() {
  localStorage.setItem("ai_provider", document.getElementById("provider").value);
  localStorage.setItem("ai_base_url", document.getElementById("base-url").value.trim());
  localStorage.setItem("ai_api_key", document.getElementById("api-key").value.trim());
  localStorage.setItem("ai_model", document.getElementById("model").value.trim());
  setStatus(UI.t("saved"));
}

async function testConnection() {
  const providerId = document.getElementById("provider").value;
  const baseUrl = document.getElementById("base-url").value.trim();
  const apiKey = document.getElementById("api-key").value.trim();
  const model = document.getElementById("model").value.trim();

  if (!baseUrl || !apiKey || !model) {
    setStatus(UI.t("settingsFirst"));
    return;
  }

  const btn = document.getElementById("test-btn");
  btn.disabled = true;
  setStatus(UI.t("testing"));

  try {
    await API.chat({
      providerId,
      baseUrl,
      apiKey,
      model,
      messages: [{ role: "user", content: "Reply with the single word: OK" }],
      maxTokens: 16,
    });
    setStatus(UI.t("testOk"));
  } catch (err) {
    const msg = err && err.code === "network" ? UI.t("networkHint") : err.message;
    setStatus(UI.t("testFail", { msg }));
  } finally {
    btn.disabled = false;
  }
}
