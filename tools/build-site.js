// Bilingual install page + catalog builder for Kaiwu AI Assistant.
//   node tools/build-site.js
// Produces index.html (install page) and catalog/manifest.xml from manifest.xml.

const fs = require("fs");
const path = require("path");

const ROOT = path.join(__dirname, "..");
const manifest = fs.readFileSync(path.join(ROOT, "manifest.xml"), "utf8");
const REPO = (manifest.match(/<SupportUrl DefaultValue="([^"]+)"/) || [])[1];
const VERSION = (manifest.match(/<Version>([^<]+)<\/Version>/) || [])[1];
const RELEASE = `${REPO}/releases/latest/download/manifest.xml`;
// Four-part Office version -> cache-busting query ("1.1.1.0" -> "1.1.1").
const ASSET_VERSION = VERSION.split(".").slice(0, 3).join(".");

const steps = {
  en: [
    {
      h: "Word on the web (easiest)",
      body:
        "Open a document in Word on the web, then go to Home → Add-ins → More Add-ins → <b>Upload My Add-in</b> and choose the downloaded <code>manifest.xml</code>.",
    },
    {
      h: "Windows desktop",
      body:
        "Windows Word has no upload button in current builds. Install through a trusted catalog: copy <code>manifest.xml</code> into a <b>shared</b> folder (for example <code>\\\\YOUR-PC\\KaiwuAddin</code>), add that network path under File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs (tick <b>Show in Menu</b>), restart Word, then pick <b>Kaiwu AI Assistant</b> from the <b>Shared Folder</b> tab. A plain drive path such as <code>C:\\KaiwuAddin</code> is rejected.",
    },
    {
      h: "Mac desktop",
      body:
        "Put <code>manifest.xml</code> in <code>~/Library/Containers/com.microsoft.Word/Data/Documents/wef</code> (create the folder if missing), restart Word, then enable it in Home → Add-ins.",
    },
  ],
  zh: [
    {
      h: "Word 网页版（最简单）",
      body:
        "在 Word 网页版打开文档，依次点击 开始 → 加载项 → 更多加载项 → <b>上传我的加载项</b>，选择下载的 <code>manifest.xml</code>。",
    },
    {
      h: "Windows 桌面版",
      body:
        "当前版本的 Windows Word 已隐藏“上传加载项”按钮，需要通过受信任的加载项目录安装：把 <code>manifest.xml</code> 放入一个<b>共享</b>文件夹（例如 <code>\\\\你的电脑名\\KaiwuAddin</code>），在 文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录 中填入该网络路径并勾选 <b>在菜单中显示</b>，重启 Word 后在 <b>共享文件夹</b> 选项卡中选择 <b>Kaiwu AI Assistant</b>。直接用本地路径如 <code>C:\\KaiwuAddin</code> 会被拒绝。",
    },
    {
      h: "Mac 桌面版",
      body:
        "把 <code>manifest.xml</code> 放入 <code>~/Library/Containers/com.microsoft.Word/Data/Documents/wef</code>（没有该文件夹请新建），重启 Word，然后在 开始 → 加载项 中启用。",
    },
  ],
};

const providers = [
  ["OpenRouter", "✅", "One key for GPT, Claude, Kimi, Gemini, Qwen ／ 一个密钥使用多种模型"],
  ["Anthropic (Claude)", "✅", "Native key ／ 原生密钥"],
  ["OpenAI", "⚠️", "Usually blocked in browsers; use OpenRouter ／ 浏览器通常被拦截，请用 OpenRouter"],
  ["DeepSeek · Kimi · Zhipu · Qwen", "⚠️", "OpenAI-compatible; check with Test ／ 兼容接口，用“测试”按钮确认"],
  ["Custom endpoint", "⚠️", "Any OpenAI-compatible API with CORS ／ 任何支持跨域调用的兼容接口"],
];

const troubles = {
  en: [
    ["“ADD-IN ERROR” or a 404 page", "Wrong manifest URL, or the site is not published. Re-download manifest.xml from this page."],
    ["Add-in missing from Shared Folder", "Restart Word after adding the catalog, and tick <b>Show in Menu</b>."],
    ["“Sorry, the location you entered isn’t correct”", "The catalog box only accepts a network path (<code>\\\\PC\\folder</code>) or an <code>https://</code> URL — not <code>C:\\folder</code>."],
    ["“Network request blocked”", "The provider refuses browser requests. Use OpenRouter."],
    ["401 / 403", "Wrong key, or the key cannot access that model."],
    ["Stale interface after an update", "Close Word, delete <code>%LOCALAPPDATA%\\Microsoft\\Office\\16.0\\Wef\\webview2</code>, reopen."],
  ],
  zh: [
    ["显示“加载项错误”或 404 页面", "清单地址错误，或网站尚未发布。请从本页重新下载 manifest.xml。"],
    ["共享文件夹中看不到加载项", "添加目录后需要重启 Word，并勾选 <b>在菜单中显示</b>。"],
    ["提示“输入的位置不正确”", "该输入框只接受网络路径（<code>\\\\电脑名\\文件夹</code>）或 <code>https://</code> 网址，不接受 <code>C:\\文件夹</code>。"],
    ["提示“网络请求被拦截”", "该服务商不允许浏览器直接请求，请改用 OpenRouter。"],
    ["401 / 403", "密钥错误，或该密钥无权限使用此模型。"],
    ["更新后界面没有变化", "关闭 Word，删除 <code>%LOCALAPPDATA%\\Microsoft\\Office\\16.0\\Wef\\webview2</code>，再打开。"],
  ],
};

const escape = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

// The screenshots block stays hidden while the images are missing, so a fresh
// checkout never shows two broken-image icons.
const SHOTS_DIR = path.join(ROOT, "screenshots");
const SHOT_FILES = ["settings.png", "pane.png"];
const shotsPresent = SHOT_FILES.every((f) => fs.existsSync(path.join(SHOTS_DIR, f)));

const stepCards = (lang) =>
  steps[lang]
    .map((s, i) => `    <div class="card"><h2>${i + 1}. ${s.h}</h2><p>${s.body}</p></div>`)
    .join("\n");

const troubleTable = (lang) =>
  [
    `      <tr><th>${lang === "zh" ? "现象" : "Symptom"}</th><th>${lang === "zh" ? "处理" : "Fix"}</th></tr>`,
    ...troubles[lang].map(([a, b]) => `      <tr><td>${escape(a)}</td><td>${b}</td></tr>`),
  ].join("\n");

const html = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Kaiwu AI Assistant for Word — Install</title>
<style>
  :root { --bg:#f6f7f9; --card:#fff; --ink:#1a1a1a; --muted:#5b6472; --line:#e3e6ea; --accent:#3F6FB5; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif; background:var(--bg); color:var(--ink); line-height:1.6; }
  .wrap { max-width:860px; margin:0 auto; padding:40px 20px 80px; }
  header { text-align:center; margin-bottom:24px; }
  h1 { font-size:30px; margin:0 0 6px; letter-spacing:-.5px; }
  .sub { color:var(--muted); margin:0; }
  .lang { text-align:center; margin:18px 0 26px; }
  .lang button { font:inherit; padding:6px 16px; border:1px solid var(--line); background:#fff; color:var(--muted); cursor:pointer; }
  .lang button:first-child { border-radius:6px 0 0 6px; }
  .lang button:last-child { border-radius:0 6px 6px 0; border-left:0; }
  .lang button[aria-pressed="true"] { background:var(--accent); border-color:var(--accent); color:#fff; }
  .cta { display:flex; gap:12px; justify-content:center; flex-wrap:wrap; margin:0 0 28px; }
  .btn { display:inline-block; text-decoration:none; font-weight:600; padding:12px 22px; border-radius:6px; }
  .btn.primary { background:var(--accent); color:#fff; }
  .btn.secondary { background:#fff; color:var(--accent); border:1px solid var(--accent); }
  .card { background:var(--card); border:1px solid var(--line); border-radius:8px; padding:20px 22px; margin-bottom:14px; }
  .card h2 { font-size:17px; margin:0 0 8px; }
  .card p { margin:0; color:#333; }
  code { background:#eef1f5; padding:1px 5px; border-radius:4px; font-size:.92em; word-break:break-word; }
  table { width:100%; border-collapse:collapse; font-size:14px; }
  th,td { text-align:left; padding:8px 10px; border-bottom:1px solid var(--line); vertical-align:top; }
  th { color:var(--muted); font-weight:600; }
  details { margin-top:10px; }
  summary { cursor:pointer; color:var(--accent); font-weight:600; }
  footer { text-align:center; color:var(--muted); font-size:13px; margin-top:30px; }
  .note { font-size:13px; color:var(--muted); }
  .shot-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:16px; }
  figure { margin:0; }
  figure img { width:100%; height:auto; border:1px solid var(--line); border-radius:6px; display:block; background:#eef1f5; }
  figcaption { font-size:13px; color:var(--muted); margin-top:8px; }
  [hidden] { display:none !important; }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1 data-en="Kaiwu AI Assistant for Word" data-zh="Kaiwu AI Assistant · Word 加载项">Kaiwu AI Assistant for Word</h1>
    <p class="sub" data-en="Translate, polish, and look up words using your own AI provider." data-zh="使用你自己的 AI 服务，在 Word 中翻译、润色和查词。">Translate, polish, and look up words using your own AI provider.</p>
  </header>

  <div class="lang">
    <button id="btn-en" aria-pressed="true" onclick="setLang('en')">English</button><button id="btn-zh" aria-pressed="false" onclick="setLang('zh')">中文</button>
  </div>

  <div class="cta">
    <a class="btn primary" id="dl" href="${RELEASE}">Download manifest.xml ／ 下载 manifest.xml</a>
    <a class="btn secondary" href="${REPO}">GitHub</a>
  </div>

  <section id="sec-en">
${stepCards("en")}
  </section>

  <section id="sec-zh" hidden>
${stepCards("zh")}
  </section>

  <div class="card shots" id="shots"${shotsPresent ? "" : " hidden"}>
    <h2 data-en="What it looks like" data-zh="界面预览">What it looks like</h2>
    <div class="shot-grid">
      <figure>
        <img src="screenshots/settings.png?v=${ASSET_VERSION}" alt="Settings pane: provider, API key, model, language, button colours" loading="lazy">
        <figcaption data-en="Settings — provider, key, model, language and button colour." data-zh="设置面板：服务商、密钥、模型、界面语言与按钮颜色。">Settings — provider, key, model, language and button colour.</figcaption>
      </figure>
      <figure>
        <img src="screenshots/pane.png?v=${ASSET_VERSION}" alt="Writing pane: model, versions, style, Dictionary, EN2CN, CN2EN, Polish CN, Polish EN" loading="lazy">
        <figcaption data-en="Writing pane — versions, style, Dictionary, translate and polish actions." data-zh="写作面板：版本数、风格、词典、翻译与润色按钮。">Writing pane — versions, style, Dictionary, translate and polish actions.</figcaption>
      </figure>
    </div>
  </div>

  <div class="card">
    <h2 data-en="After installing" data-zh="安装之后">After installing</h2>
    <p data-en="Open Settings in the ribbon, choose a provider, paste your API key, press Test, then Save. Your key stays on your machine." data-zh="点击功能区的 Settings，选择服务商，粘贴 API 密钥，先按“测试”再按“保存”。密钥只保存在你自己的电脑上。">Open Settings in the ribbon, choose a provider, paste your API key, press Test, then Save. Your key stays on your machine.</p>
  </div>

  <div class="card">
    <h2 data-en="Supported providers" data-zh="支持的服务商">Supported providers</h2>
    <table>
${providers.map((p) => `      <tr><td><b>${escape(p[0])}</b></td><td>${p[1]}</td><td>${escape(p[2])}</td></tr>`).join("\n")}
    </table>
    <p class="note" data-en="✅ works directly from the browser · ⚠️ may be blocked by CORS; use OpenRouter or your own gateway" data-zh="✅ 可在浏览器中直接使用 · ⚠️ 可能被跨域拦截，请改用 OpenRouter 或自建网关">✅ works directly from the browser · ⚠️ may be blocked by CORS; use OpenRouter or your own gateway</p>
  </div>

  <details class="card">
    <summary id="tb-summary">Troubleshooting</summary>
    <table>
${troubleTable("en")}
    </table>
  </details>

  <details class="card">
    <summary id="tb-summary-zh">常见问题</summary>
    <table>
${troubleTable("zh")}
    </table>
  </details>

  <details class="card">
    <summary data-en="I run my own server — host this in a catalog folder" data-zh="我想自己托管 — 把文件放进目录供 Word 读取">I run my own server — host this in a catalog folder</summary>
    <p class="note" data-en="Put manifest.xml in any shared folder or web directory. Users register that path or URL as a trusted add-in catalog (File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs → paste the location → tick Show in Menu → restart Word), then install from the Shared Folder tab." data-zh="把 manifest.xml 放在任意共享文件夹或网址目录下。用户在 Word 的“信任中心 → 受信任的加载项目录”中填入该路径或网址并勾选“在菜单中显示”，重启 Word 后即可在“共享文件夹”选项卡中安装。">Put manifest.xml in any shared folder or web directory. Users register that path or URL as a trusted add-in catalog (File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs → paste the location → tick Show in Menu → restart Word), then install from the Shared Folder tab.</p>
  </details>

  <footer>
    <span data-en="Version ${ASSET_VERSION} · MIT License · No server, no account, your key stays local." data-zh="版本 ${ASSET_VERSION} · MIT 许可 · 没有服务器、无需账号，密钥仅保存在本地。">Version ${ASSET_VERSION} · MIT License · No server, no account, your key stays local.</span>
  </footer>
</div>
<script>
  function setLang(lang) {
    var zh = lang === "zh";
    document.getElementById("sec-en").hidden = zh;
    document.getElementById("sec-zh").hidden = !zh;
    document.getElementById("btn-en").setAttribute("aria-pressed", String(!zh));
    document.getElementById("btn-zh").setAttribute("aria-pressed", String(zh));
    document.documentElement.lang = zh ? "zh-CN" : "en";
    document.querySelectorAll("[data-" + lang + "]").forEach(function (el) {
      el.textContent = el.getAttribute("data-" + lang);
    });
    document.getElementById("tb-summary").textContent = zh ? "常见问题（English）" : "Troubleshooting";
    document.getElementById("tb-summary-zh").textContent = zh ? "常见问题" : "常见问题（中文）";
    try { localStorage.setItem("kaiwu.lang", lang); } catch (e) {}
  }
  function initLang() {
    var saved = null;
    try { saved = localStorage.getItem("kaiwu.lang"); } catch (e) {}
    if (!saved) saved = (navigator.language || "").toLowerCase().indexOf("zh") === 0 ? "zh" : "en";
    setLang(saved);
  }
  initLang();
</script>
</body>
</html>
`;

fs.writeFileSync(path.join(ROOT, "index.html"), html, "utf-8");
fs.mkdirSync(path.join(ROOT, "catalog"), { recursive: true });
fs.writeFileSync(path.join(ROOT, "catalog", "manifest.xml"), manifest, "utf-8");

console.log(
  shotsPresent
    ? "wrote index.html (screenshots: settings.png, pane.png)"
    : `wrote index.html (screenshots hidden: put ${SHOT_FILES.filter((f) =>
        !fs.existsSync(path.join(SHOTS_DIR, f))
      ).join(", ")} in screenshots/)`
);
console.log("wrote catalog/manifest.xml");
