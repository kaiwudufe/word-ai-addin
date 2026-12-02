UI.apply();

let lastQuickResponse = "";
let selectedText = "";

Office.onReady(() => {
  document.getElementById("replace-btn").addEventListener("click", () => insertResponse("replace"));
  document.getElementById("below-btn").addEventListener("click", () => insertResponse("below"));
  document.getElementById("dict-btn").addEventListener("click", lookupDictionary);

  document.querySelectorAll(".quick").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".quick").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      runAction(btn.dataset.action);
    });
  });

  initModelSelect();
  initVersionsInput();
  initStyleSelect();

  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, refreshSelection);
  refreshSelection();
});

/* ---------- Controls ---------- */

function initModelSelect() {
  const d = window.AI_DEFAULTS || {};
  const provider = API.getProvider(localStorage.getItem("ai_provider") || d.provider);
  const select = document.getElementById("model-select");
  const current = localStorage.getItem("ai_model") || d.model || provider.models[0] || "";

  const list = current && !provider.models.includes(current) ? [current, ...provider.models] : provider.models.slice();
  select.innerHTML = "";
  list.forEach((m) => {
    const opt = document.createElement("option");
    opt.value = m;
    opt.textContent = m;
    select.appendChild(opt);
  });
  if (current) select.value = current;

  select.addEventListener("change", () => {
    localStorage.setItem("ai_model", select.value);
    setStatus(UI.t("modelStatus", { m: select.value }));
  });
}

function getVersions() {
  const input = document.getElementById("versions-input");
  const n = parseInt(input.value, 10);
  return Number.isFinite(n) ? Math.min(10, Math.max(1, n)) : 3;
}

function initVersionsInput() {
  const input = document.getElementById("versions-input");
  const stored = parseInt(localStorage.getItem("ai_versions"), 10);
  input.value = Number.isFinite(stored) ? Math.min(10, Math.max(1, stored)) : 3;

  input.addEventListener("change", () => {
    const n = getVersions();
    input.value = n;
    localStorage.setItem("ai_versions", String(n));
    setStatus(UI.t("versionsStatus", { n }));
  });
}

// UI labels and the (always English) style wording sent to the model.
const STYLE_KEYS = {
  ordinary: "styleOrdinary",
  academic: "styleAcademic",
  social: "styleSocial",
};

const STYLE_PROMPT_NAMES = {
  ordinary: "Ordinary",
  academic: "Academic",
  social: "Social media",
};

const STYLE_INSTRUCTIONS = {
  ordinary:
    "Use plain, everyday language: clear, natural wording that any reader can follow without effort. Avoid stiff or technical phrasing unless the source requires it.",
  academic:
    "Use formal academic register suitable for a research paper: precise vocabulary, disciplined sentences, and an impersonal scholarly tone.",
  social:
    "Use a lively social-media voice: short sentences, conversational tone, and direct address to the reader. Emoji are allowed sparingly; no hashtags.",
};

function getStyle() {
  const select = document.getElementById("style-select");
  return STYLE_PROMPT_NAMES[select.value] ? select.value : "academic";
}

function styleLabel(key) {
  return UI.t(STYLE_KEYS[key] || STYLE_KEYS.academic);
}

function initStyleSelect() {
  const select = document.getElementById("style-select");
  const stored = localStorage.getItem("ai_style");
  if (STYLE_PROMPT_NAMES[stored]) select.value = stored;

  select.addEventListener("change", () => {
    localStorage.setItem("ai_style", select.value);
    setStatus(UI.t("styleStatus", { s: styleLabel(select.value) }));
  });
}

/* ---------- Status / log / selection ---------- */

function setStatus(text) {
  document.getElementById("status").textContent = text;
}

function addMessage(role, text) {
  const log = document.getElementById("chat-log");
  const div = document.createElement("div");
  div.className = `msg ${role}`;
  div.textContent = text;
  log.appendChild(div);
  log.scrollTop = log.scrollHeight;
}

function updateSelectionInfo() {
  const info = document.getElementById("selection-info");
  if (selectedText) {
    info.textContent = UI.t("chars", { n: selectedText.length });
    info.className = "selection-info has-selection";
  } else {
    info.textContent = UI.t("none");
    info.className = "selection-info";
  }
}

async function refreshSelection() {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();
      selectedText = (selection.text || "").trim();
      updateSelectionInfo();
    });
  } catch {
    selectedText = "";
    updateSelectionInfo();
  }
}

/* ---------- Settings / API ---------- */

function getSettings() {
  const d = window.AI_DEFAULTS || {};
  const providerId = localStorage.getItem("ai_provider") || d.provider || "openrouter";
  const provider = API.getProvider(providerId);
  const baseUrl = localStorage.getItem("ai_base_url") || provider.baseUrl || "";
  const apiKey = localStorage.getItem("ai_api_key") || "";
  const model = localStorage.getItem("ai_model") || d.model || provider.models[0] || "";
  return { providerId, provider, baseUrl, apiKey, model };
}

function checkSettings() {
  const { baseUrl, apiKey, model } = getSettings();
  if (!baseUrl || !apiKey || !model) {
    addMessage("error", UI.t("settingsFirst"));
    return false;
  }
  return true;
}

async function callChat(msgs) {
  const { providerId, baseUrl, apiKey, model } = getSettings();
  return API.chat({ providerId, baseUrl, apiKey, model, messages: msgs });
}

// Providers that block browser requests fail in fetch itself, not with an HTTP
// status, so a "network" error gets an actionable explanation.
function errorText(err) {
  return err && err.code === "network" ? UI.t("networkHint") : err.message;
}

/* ---------- Word insertion ---------- */

async function insertReplacingSelection(text) {
  await Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(text, Word.InsertLocation.replace);
    await context.sync();
  });
}

async function insertBelowSelection(text) {
  await Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(text + "\n\n", Word.InsertLocation.after);
    await context.sync();
  });
}

function setResponseButtons(enabled) {
  document.getElementById("replace-btn").disabled = !enabled;
  document.getElementById("below-btn").disabled = !enabled;
}

async function insertResponse(mode) {
  if (!lastQuickResponse) return;
  setResponseButtons(false);
  document.querySelectorAll(".quick").forEach((b) => b.classList.remove("active"));
  try {
    if (mode === "replace") {
      await insertReplacingSelection(lastQuickResponse);
      setStatus(UI.t("replaced"));
    } else {
      await insertBelowSelection(lastQuickResponse);
      setStatus(UI.t("inserted"));
    }
    selectedText = lastQuickResponse;
    updateSelectionInfo();
  } catch (err) {
    setStatus(UI.t("insertFailed", { msg: err.message }));
  }
}

/* ---------- Prompt building ---------- */

const ACTIONS = {
  en2zh: {
    label: "EN2CN",
    task: "Translate the text inside the <text> tag from English into fluent Chinese",
  },
  zh2en: {
    label: "CN2EN",
    task: "Translate the text inside the <text> tag from Chinese into fluent English",
  },
  "polish-en": {
    label: "Polish EN",
    task: "Polish the English text inside the <text> tag: fix grammar, spelling, and punctuation errors, and improve sentence structure for clarity and flow while preserving the original meaning",
  },
  "polish-cn": {
    label: "Polish CN",
    task: "Polish the Chinese text inside the <text> tag: fix grammar, spelling, typo, and punctuation errors, and improve sentence structure for clarity and flow while preserving the original meaning",
  },
};

// Applies the Versions count and the selected style to every function.
function buildPrompt(actionKey) {
  const action = ACTIONS[actionKey];
  const versions = getVersions();
  const style = getStyle();

  const count =
    versions === 1
      ? "Provide exactly 1 version. Output ONLY that version — no explanations, no labels, no quotation marks."
      : `Provide exactly ${versions} distinct versions, separated by blank lines. Output ONLY the ${versions} versions — no explanations, no labels, no numbering, and no quotation marks.`;

  return [
    "You are a professional editor and translator.",
    `${action.task}. Preserve all technical terms, citations, and references exactly as-is, and keep paragraph breaks and logical structure intact.`,
    `Style requested: ${STYLE_PROMPT_NAMES[style]}. ${STYLE_INSTRUCTIONS[style]}`,
    count,
  ].join("\n\n") + "\n\n<text>\n";
}

function buildDictPrompt(word) {
  const style = getStyle();
  return `You are a professional lexicographer. Provide a complete dictionary entry for the word inside the <word> tag.\n\nInclude:\n- Part of speech\n- Pronunciation (IPA)\n- Definitions listed in order of frequency, each with both English and Chinese explanation\n- Example sentences for each definition, in both English and Chinese, written in ${STYLE_PROMPT_NAMES[style].toLowerCase()} register (${STYLE_INSTRUCTIONS[style]})\n- Etymology (brief origin)\n- Variant forms (US/UK spelling differences)\n- Common collocations or phrases\n\nFormat with clear markdown headings. Output only the dictionary entry, no extra commentary.\n\n<word>\n${word}\n</word>`;
}

/* ---------- Actions ---------- */

function getSource() {
  return document.getElementById("prompt").value.trim() || selectedText;
}

async function runAction(actionKey) {
  if (!checkSettings()) return;

  const action = ACTIONS[actionKey];
  if (!action) return;

  const source = getSource();
  if (!source) {
    setStatus(UI.t("typeOrPaste"));
    return;
  }

  const versions = getVersions();
  addMessage("user", source);
  setStatus(UI.t("working"));
  setResponseButtons(false);

  try {
    const content = await callChat([
      { role: "user", content: buildPrompt(actionKey) + source + "\n</text>" },
    ]);
    lastQuickResponse = content;
    addMessage("assistant", content);
    setResponseButtons(true);
    setStatus(
      versions === 1
        ? UI.t("readyOne", { s: styleLabel(getStyle()) })
        : UI.t("readyMany", { n: versions, s: styleLabel(getStyle()) })
    );
  } catch (err) {
    addMessage("error", UI.t("error", { msg: errorText(err) }));
    setStatus("");
  }
}

async function lookupDictionary() {
  if (!checkSettings()) return;

  const word = getSource();
  if (!word) {
    setStatus(UI.t("typeWord"));
    return;
  }

  addMessage("user", `[${UI.t("dict")}] ${word}`);
  setStatus(UI.t("lookingUp"));
  setResponseButtons(false);

  try {
    const content = await callChat([{ role: "user", content: buildDictPrompt(word) }]);
    lastQuickResponse = content;
    addMessage("assistant", content);
    setResponseButtons(true);
    setStatus(UI.t("dictReady"));
  } catch (err) {
    addMessage("error", UI.t("error", { msg: errorText(err) }));
    setStatus("");
  }
}
