# Architecture

## Project Map
- Entry points:
  `manifest.json`, `background.js`, `sidepanel/sidepanel.html`
- Main modules:
  `background.js` orchestrates steps, tabs, storage, proxy state, and message routing.
  `sidepanel/sidepanel.js` renders UI state and sends commands.
  `content/*.js` handle site-specific DOM automation.
  `data/names.js` provides random name/birthday helpers.
- Data/storage:
  `chrome.storage.session` for run state and ephemeral proxy auth.
  `chrome.storage.local` for saved accounts and persistent proxy settings.

## Conventions
- Build/test commands:
  No build step.
  `node --check background.js`
  `node --check sidepanel/sidepanel.js`
- Style/lint rules:
  Plain MV3 JavaScript, direct DOM APIs, concise comments, no bundler assumptions.
- Naming rules:
  Step orchestration stays numbered `1..9`.
  Content scripts report `CONTENT_SCRIPT_READY`, `STEP_COMPLETE`, or `STEP_ERROR`.

## Important Decisions
- The extension is loaded unpacked from the repo root.
- The side panel is the only operator UI.
- Runtime commands are queued until a content script reports ready.
- Proxy support is manual only and uses Chrome proxy settings with localhost bypass.
- Proxy password is cached in session storage only.
- Public IP `loc` uses Cloudflare trace semantics, matching the companion `codex-console-main` project.

## Known Risks
- DOM selectors in third-party pages are brittle and can break without warning.
- Proxy settings affect the active Chrome profile, not just this extension.
- Steps 6 to 8 depend on incognito access being enabled.
- Browser service worker state is ephemeral; persistent docs must carry cross-session context.

