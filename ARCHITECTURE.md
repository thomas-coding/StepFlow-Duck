# Architecture

## Project Map
- Entry points:
  `manifest.json`, `background.js`, `sidepanel/sidepanel.html`
- Main modules:
  `background.js` orchestrates steps, tabs, storage, proxy state, per-registration proxy preparation, message routing, Outlook polling, and runtime log fan-out.
  `sidepanel/sidepanel.js` renders UI state and sends commands.
  `content/*.js` handle site-specific DOM automation.
  `data/names.js` provides random name/birthday helpers.
  `lib/*.js` contains shared utilities for Outlook parsing, proxy/session logic, and message-channel detection.
  `scripts/outlook_local_helper.py` provides a localhost Outlook polling endpoint used to bypass extension-origin OAuth/CORS issues.
  `scripts/sidepanel_log_sink.py` persists side-panel logs to a local file for post-run inspection.
- Data/storage:
  `chrome.storage.session` for run state, proxy auth/runtime settings, current mail input, and Outlook mailbox runtime config.
  `chrome.storage.local` for saved accounts, persistent proxy settings, proxy runtime diagnostics, and the latest public-IP/proxy error state.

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
- Proxy settings are still entered manually in the side panel, but registration flows now prepare a runtime proxy session automatically before step 1.
- Proxy password is cached in session storage only, with template auth kept separate from the active runtime auth.
- Public IP `loc` uses Cloudflare trace semantics, matching the companion `codex-console-main` project.
- Outlook support is orchestrated from `background.js`; it prefers the local helper on `127.0.0.1:1458`, then falls back to browser-side Outlook REST / Graph HTTP APIs. QQ/163 remain browser-tab automation.
- Side-panel logs can also be mirrored to `sidepanel-runtime.log` through the local log sink on `127.0.0.1:1457`.

## Known Risks
- DOM selectors in third-party pages are brittle and can break without warning.
- Proxy settings affect the active Chrome profile, not just this extension.
- Non-IPRoyal proxies cannot force a new IP; the runtime logic can only detect reuse and surface it.
- Steps 6 to 8 depend on incognito access being enabled.
- Browser service worker state is ephemeral; persistent docs must carry cross-session context.
- Outlook mode still has no raw IMAP fallback inside the extension or helper; it relies on refresh-token based Microsoft HTTP APIs.
