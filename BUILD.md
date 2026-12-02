# Development notes

The user-facing documentation lives in [README.md](README.md). This file covers
how the add-in is put together and how to run it locally.

## How it works

There is **no backend**. The task pane is a static page that calls the AI
provider directly with `fetch`, using the key the user saved in the Settings
pane. That is what makes GitHub Pages hosting possible.

```
src/
  taskpane.html   chat pane markup (data-i18n attributes for translation)
  taskpane.js     Word integration, prompt building, actions
  settings.html   provider, key, model, language, colours
  settings.js     settings pane logic + connection test
  api.js          provider presets + OpenAI / Anthropic wire formats
  ui.js           translation dictionary, colour themes, prefs
  config.js       build-time defaults (no keys!)
  commands.html   Office.js command bootstrap
  taskpane.css    shared styles for both panes
```

Storage keys (all in the add-in's `localStorage`):

| Key | Meaning |
|---|---|
| `ai_provider` | provider id from `api.js` |
| `ai_base_url` | endpoint override |
| `ai_api_key` | user's API key |
| `ai_model` | model name |
| `ai_versions` | versions per click (1–10) |
| `ai_style` | `ordinary` \| `academic` \| `social` |
| `ai_lang` | `en` \| `zh` |
| `ai_theme` | `graphite` \| `ocean` \| `violet` \| `forest` \| `crimson` \| `custom` |
| `ai_theme_custom` | hex colour used when `ai_theme` is `custom` |

## Local development

```powershell
npm install
node gen-icons.js                 # only needed to regenerate assets/icon-*.png
npx office-addin-dev-certs install
npm start                         # https://localhost:9000/src/taskpane.html
npx office-addin-debugging start manifest.xml
```

While developing, point the `manifest.xml` URLs at `https://localhost:9000/...`
instead of GitHub Pages. Remember to restore the public URLs before committing —
`npm run validate` checks the manifest, but it cannot know your domain.

## Adding a provider

Append an entry to `PROVIDERS` in `src/api.js`:

```js
{
  id: "example",
  label: "Example AI",
  kind: "openai",            // or "anthropic"
  baseUrl: "https://api.example.com/v1",
  models: ["example-large", "example-small"],
}
```

`kind: "openai"` posts to `{baseUrl}/chat/completions` with a Bearer token;
`kind: "anthropic"` posts to `{baseUrl}/v1/messages` with `x-api-key`. Any
provider that blocks browser requests will surface as a network error with a
CORS explanation, which is why OpenRouter is the default.

## Adding a translation key

Add the key to **both** `en` and `zh` in `src/ui.js`, then use either
`UI.t("key")` in JavaScript or `data-i18n="key"` (also
`data-i18n-title` / `data-i18n-placeholder`) in HTML. Both dictionaries must
stay in sync; a missing key falls back to English.

## Adding a colour theme

1. Add a `body[data-theme="<id>"]` block in `src/taskpane.css` setting
   `--btn-bg` and `--btn-bg-hover`.
2. Add `{ id: "<id>", key: "theme<Id>" }` to `THEMES` in `src/ui.js`.
3. Add the `theme<Id>` label to both languages.
4. Add a `.theme-option .swatch[data-theme="<id>"]` rule for the settings swatch.

## Deploying

Push to `main`; `.github/workflows/pages.yml` publishes `src/`, `assets/` and
`manifest.xml` to GitHub Pages. Bump `<Version>` in `manifest.xml` when the
manifest itself changes, and add a cache-busting query to `taskpane.css` /
`taskpane.js` if Word serves a stale pane.
