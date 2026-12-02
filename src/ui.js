/* Shared UI preferences for both panes: interface language + button colour theme.
   Stored in localStorage: ai_lang, ai_theme. */

(function () {
  const I18N = {
    en: {
      appTitle: "Kaiwu AI Assistant",
      model: "Model",
      modelTitle: "Active AI model",
      versions: "Versions",
      versionsTitle: "How many versions every function returns (1-10)",
      style: "Style",
      styleTitle: "Writing style applied to every function",
      styleOrdinary: "Ordinary",
      styleAcademic: "Academic",
      styleSocial: "Social media",
      none: "None",
      selectionTitle: "Currently selected text in Word",
      chars: "{n} ch",
      placeholder: "Type or paste text here, or select text in the document...",
      dict: "Dictionary",
      dictTitle: "Full dictionary entry for the word in the input box (or selection)",
      en2cn: "EN2CN",
      en2cnTitle: "Translate English to Chinese",
      cn2en: "CN2EN",
      cn2enTitle: "Translate Chinese to English",
      polishCn: "Polish CN",
      polishCnTitle: "Polish Chinese: grammar, wording, clarity",
      polishEn: "Polish EN",
      polishEnTitle: "Polish English: grammar, wording, clarity",
      replace: "Replace",
      replaceTitle: "Replace the selection (or the word at the cursor) with the response",
      insertBelow: "Insert Below",
      insertBelowTitle: "Insert the response below the selection",

      settingsTitle: "Settings",
      provider: "Provider",
      baseUrl: "API Base URL",
      apiKey: "API Key",
      language: "Interface language",
      buttonColor: "Button color",
      save: "Save",
      saved: "Saved. You can close this pane.",
      test: "Test",
      testing: "Testing...",
      testOk: "Connected. These settings work.",
      testFail: "Failed: {msg}",
      providerStatus: "Provider: {s}",
      networkHint:
        "Network request blocked. This provider probably does not allow browser (CORS) requests — use OpenRouter, or a custom gateway that does.",

      themeGraphite: "Graphite",
      themeOcean: "Ocean",
      themeViolet: "Violet",
      themeForest: "Forest",
      themeCrimson: "Crimson",
      themeCustom: "Custom",
      customColor: "Custom color",

      modelStatus: "Model: {m}",
      versionsStatus: "Versions: {n}",
      styleStatus: "Style: {s}",
      themeStatus: "Button color: {s}",
      languageStatus: "Language: {s}",
      customInvalid: "Enter a hex color such as #4B71B8.",

      settingsFirst: "Please configure your API settings first (click the Settings button in the ribbon).",
      typeOrPaste: "Type or paste text in the box, or select text in the document.",
      typeWord: "Type a word in the box or select a word in the document first.",
      working: "Working...",
      lookingUp: "Looking up...",
      readyOne: "Ready — 1 version, {s}.",
      readyMany: "Ready — {n} versions, {s}.",
      dictReady: "Dictionary entry ready.",
      replaced: "Replaced selection.",
      inserted: "Inserted below selection.",
      insertFailed: "Insert failed: {msg}",
      error: "Error: {msg}",
    },
    zh: {
      appTitle: "Kaiwu AI 助手",
      model: "模型",
      modelTitle: "当前使用的 AI 模型",
      versions: "版本",
      versionsTitle: "每个功能返回的版本数量（1-10）",
      style: "风格",
      styleTitle: "应用于所有功能的写作风格",
      styleOrdinary: "普通",
      styleAcademic: "学术",
      styleSocial: "社交媒体",
      none: "无",
      selectionTitle: "Word 中当前选中的文字",
      chars: "{n} 字",
      placeholder: "在此输入或粘贴文本，或在文档中选中文本…",
      dict: "词典",
      dictTitle: "查询输入框中的单词（或选中的单词）的完整词条",
      en2cn: "英译中",
      en2cnTitle: "英文翻译为中文",
      cn2en: "中译英",
      cn2enTitle: "中文翻译为英文",
      polishCn: "润色中文",
      polishCnTitle: "润色中文：语法、用词、通顺度",
      polishEn: "润色英文",
      polishEnTitle: "润色英文：语法、用词、通顺度",
      replace: "替换",
      replaceTitle: "用生成内容替换选中内容（或光标处文字）",
      insertBelow: "下方插入",
      insertBelowTitle: "在选中内容下方插入生成内容",

      settingsTitle: "设置",
      provider: "服务商",
      baseUrl: "API 地址",
      apiKey: "API 密钥",
      language: "界面语言",
      buttonColor: "按钮颜色",
      save: "保存",
      saved: "已保存，可以关闭此面板。",
      test: "测试",
      testing: "测试中…",
      testOk: "连接成功，这些设置可用。",
      testFail: "失败：{msg}",
      providerStatus: "服务商：{s}",
      networkHint:
        "网络请求被拦截。该服务商可能不允许浏览器直接请求（CORS）——请改用 OpenRouter，或支持浏览器请求的兼容网关。",

      themeGraphite: "石墨",
      themeOcean: "海蓝",
      themeViolet: "紫罗兰",
      themeForest: "森林绿",
      themeCrimson: "绯红",
      themeCustom: "自定义",
      customColor: "自定义颜色",

      modelStatus: "模型：{m}",
      versionsStatus: "版本数：{n}",
      styleStatus: "风格：{s}",
      themeStatus: "按钮颜色：{s}",
      languageStatus: "界面语言：{s}",
      customInvalid: "请输入十六进制颜色，例如 #4B71B8。",

      settingsFirst: "请先配置 API 设置（点击功能区中的“设置”按钮）。",
      typeOrPaste: "请在输入框中输入或粘贴文本，或在文档中选中文本。",
      typeWord: "请先在输入框中输入单词，或在文档中选中单词。",
      working: "处理中…",
      lookingUp: "查询中…",
      readyOne: "完成 — 1 个版本，{s}。",
      readyMany: "完成 — {n} 个版本，{s}。",
      dictReady: "词条已生成。",
      replaced: "已替换选中内容。",
      inserted: "已在下方插入。",
      insertFailed: "插入失败：{msg}",
      error: "错误：{msg}",
    },
  };

  // Theme ids must match the body[data-theme="..."] blocks in taskpane.css.
  // "custom" uses the user's own hex colour instead of a CSS block.
  const THEMES = [
    { id: "graphite", key: "themeGraphite" },
    { id: "ocean", key: "themeOcean" },
    { id: "violet", key: "themeViolet" },
    { id: "forest", key: "themeForest" },
    { id: "crimson", key: "themeCrimson" },
    { id: "custom", key: "themeCustom" },
  ];

  const DEFAULT_THEME = "graphite";
  const DEFAULT_CUSTOM = "#4B71B8";

  function getLang() {
    const stored = localStorage.getItem("ai_lang");
    return I18N[stored] ? stored : "en";
  }

  function t(key, vars) {
    const dict = I18N[getLang()] || I18N.en;
    let text = dict[key];
    if (text === undefined) text = I18N.en[key];
    if (text === undefined) return key;
    if (vars) {
      Object.keys(vars).forEach((k) => {
        text = text.split(`{${k}}`).join(String(vars[k]));
      });
    }
    return text;
  }

  function getTheme() {
    const stored = localStorage.getItem("ai_theme");
    return THEMES.some((x) => x.id === stored) ? stored : DEFAULT_THEME;
  }

  // Accepts "#4b71b8", "4B71B8" or "#4b7"; returns "#rrggbb" or null.
  function normalizeHex(value) {
    if (typeof value !== "string") return null;
    let hex = value.trim().replace(/^#/, "");
    if (/^[0-9a-fA-F]{3}$/.test(hex)) {
      hex = hex
        .split("")
        .map((c) => c + c)
        .join("");
    }
    if (!/^[0-9a-fA-F]{6}$/.test(hex)) return null;
    return "#" + hex.toLowerCase();
  }

  function getCustomColor() {
    return normalizeHex(localStorage.getItem("ai_theme_custom")) || DEFAULT_CUSTOM;
  }

  function shade(hex, factor) {
    const n = parseInt(hex.slice(1), 16);
    const parts = [n >> 16, (n >> 8) & 255, n & 255].map((c) =>
      Math.max(0, Math.min(255, Math.round(c * factor)))
    );
    return "#" + parts.map((c) => c.toString(16).padStart(2, "0")).join("");
  }

  function applyTheme(theme) {
    const body = document.body;
    body.style.removeProperty("--btn-bg");
    body.style.removeProperty("--btn-bg-hover");

    if (theme === "custom") {
      const hex = getCustomColor();
      body.dataset.theme = "custom";
      body.style.setProperty("--btn-bg", hex);
      body.style.setProperty("--btn-bg-hover", shade(hex, 0.88));
      return;
    }

    body.dataset.theme = THEMES.some((x) => x.id === theme) ? theme : DEFAULT_THEME;
  }

  function applyLanguage() {
    const lang = getLang();
    document.documentElement.lang = lang === "zh" ? "zh-CN" : "en";

    document.querySelectorAll("[data-i18n]").forEach((el) => {
      el.textContent = t(el.dataset.i18n);
    });
    document.querySelectorAll("[data-i18n-placeholder]").forEach((el) => {
      el.placeholder = t(el.dataset.i18nPlaceholder);
    });
    document.querySelectorAll("[data-i18n-title]").forEach((el) => {
      el.title = t(el.dataset.i18nTitle);
    });
  }

  function setLang(lang) {
    localStorage.setItem("ai_lang", I18N[lang] ? lang : "en");
    applyLanguage();
  }

  function setTheme(theme) {
    localStorage.setItem("ai_theme", theme);
    applyTheme(theme);
  }

  function setCustomColor(hex) {
    const color = normalizeHex(hex);
    if (!color) return;
    localStorage.setItem("ai_theme_custom", color);
    setTheme("custom");
  }

  function apply() {
    applyTheme(getTheme());
    applyLanguage();
  }

  window.UI = {
    t,
    getLang,
    setLang,
    getTheme,
    setTheme,
    getCustomColor,
    setCustomColor,
    normalizeHex,
    applyTheme,
    applyLanguage,
    apply,
    THEMES,
  };
})();
