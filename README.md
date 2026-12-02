# Kaiwu AI Assistant for Word

A Microsoft Word task pane add-in that translates, polishes, and explains text using **your own AI provider and API key**. Nothing passes through anyone else's server: the pane calls the provider directly from your browser sandbox.

**Features**

- **EN2CN / CN2EN** — translate academic or everyday text between English and Chinese
- **Polish EN / Polish CN** — fix grammar, wording, and flow
- **Dictionary** — IPA, parts of speech, English + Chinese definitions, examples, etymology, US/UK variants, collocations
- **1–10 response versions** per click, so you can pick the best wording
- **Style** — ordinary, academic, or social media, applied to every function
- **Replace** the selection or **Insert Below** it
- **Interface language** — English or 中文
- **Button colors** — five presets plus any custom hex color

## Install (2 minutes, no admin rights)

1. Download [`manifest.xml`](https://github.com/kaiwudufe/word-ai-addin/releases/latest) from the latest release.
2. Open Word → **Home** → **Add-ins** → **More Add-ins** → **My Add-ins** → **Upload My Add-in**.
3. Choose the downloaded `manifest.xml` and click **Upload**.
4. Click **Open AI Assistant** on the Home tab, then open **Settings** and paste your API key.

The same steps work in Word for Windows, Word for Mac, and Word on the web.

### Other installation methods

| Method | Use when |
|---|---|
| **Upload My Add-in** (above) | You just want it for yourself |
| **Shared folder catalog** — File → Options → Trust Center → Trusted Add-in Catalogs → add a synced folder containing `manifest.xml`, restart Word, then Insert → My Add-ins → Shared folder | A team with a shared drive |
| **Microsoft 365 admin center** — Settings → Integrated apps → Upload custom apps | Deploying to a whole organization |
| **AppSource** | Public store listing; requires a Microsoft Partner Center account and app validation |

## Configure a provider

Open **Settings** and pick a provider. The base URL and model list fill in automatically; the model field accepts any model name.

| Provider | Browser (CORS) support | Notes |
|---|---|---|
| **OpenRouter** *(default)* | ✅ | One key, hundreds of models — GPT, Claude, Kimi, Gemini, Qwen, DeepSeek |
| **Anthropic (Claude)** | ✅ | Native `x-api-key`; the add-in sends the required `anthropic-dangerous-direct-browser-access` header |
| **OpenAI** | ❌ usually blocked | Use OpenRouter, or an OpenAI-compatible gateway that allows browser requests |
| **DeepSeek / Moonshot (Kimi) / Zhipu / Qwen** | varies | OpenAI-compatible; verify with the **Test** button |
| **Custom (OpenAI-compatible)** | depends | Any endpoint that answers `POST {baseUrl}/chat/completions` with CORS enabled |

Click **Test** to send one small request and confirm the settings work before you rely on them.

> Local models (Ollama, LM Studio) generally will not work from the hosted pane: a page served over HTTPS cannot call `http://localhost` (mixed content).

## Privacy

- Your API key is stored only in the add-in's `localStorage` on your machine.
- Requests go straight from the task pane to the provider you configured. There is no intermediary server.
- The document text you select or type is sent to that provider only when you click an action button.
- Anyone with access to your Word profile can read the stored key; use a restricted key.

## Troubleshooting

| Symptom | Fix |
|---|---|
| "Network request blocked" | The provider refuses browser requests (CORS). Switch to OpenRouter or an OpenAI-compatible gateway |
| 401 / 403 | Key is wrong, expired, or lacks access to that model |
| 404 | Base URL is wrong — it usually ends in `/v1` |
| "Missing model" | Type a model name in Settings; model names change often |
| Buttons do nothing | Reopen the pane; the page may be cached — press Ctrl+F5 inside the pane |
| Ribbon button missing | The manifest is not loaded; repeat Upload My Add-in, then restart Word |

## Development

```bash
npm install
npm start                       # HTTPS dev server on https://localhost:9000
npx office-addin-debugging start manifest.local.xml
```

### Two builds, two identities

| File | Points at | Display name | Use |
|---|---|---|---|
| `manifest.xml` | `https://kaiwudufe.github.io/word-ai-addin` | Kaiwu AI Assistant | the version shared on GitHub |
| `manifest.local.xml` | `https://localhost:9000` | Kaiwu AI Assistant (Local) | your own machine, with live code |

They deliberately use **different add-in Ids**, so Word keeps them as two
separate add-ins instead of one replacing the other, and each build keeps its
own saved settings (API key, colours, language).

Both files are generated — edit `tools/build-manifests.js` and run
`npm run manifests` instead of hand-editing the XML. `server.js` is only a static
HTTPS server for local development; the pane has no backend.

Deployment: pushing to `main` runs `.github/workflows/pages.yml`, which publishes
`src/`, `assets/` and `manifest.xml` to GitHub Pages. Users who already installed
the add-in get updates automatically — only `manifest.xml` needs redistributing
when the manifest itself changes.

## Repository layout

```
src/            task pane, settings pane, api.js, ui.js
assets/         ribbon icons
manifest.xml    Office add-in manifest (points at GitHub Pages)
server.js       optional local HTTPS static server for development
.github/        GitHub Pages workflow
```

## License

MIT — see [LICENSE](LICENSE).
