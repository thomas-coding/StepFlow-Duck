# AGENT.md

## Start Here
- This repository is an unpacked Chrome extension. There is no build step.
- Read files in this order:
- `PROJECT_STATE.md`
- `ARCHITECTURE.md`
- `docs/knowledge/README.md`
- Then open only the topic doc you need.

## Layered Knowledge Base
- Layer 0: `AGENT.md`
  Purpose: entry point and reading order.
- Layer 1: `PROJECT_STATE.md`, `ARCHITECTURE.md`
  Purpose: current work state and stable structure.
- Layer 2: `docs/knowledge/*.md`
  Purpose: subsystem deep dives.

## Default Working Rules
- Work on `develop` unless the user explicitly asks otherwise.
- Keep the extension loadable from the repo root. `manifest.json` must stay valid.
- After changing code, refresh the unpacked extension in `chrome://extensions/`.
- Proxy support is manual only. Do not add automatic proxy rotation unless the user changes scope explicitly.
- Keep localhost callback traffic bypassed from proxy settings.
- Prefer compact docs. Update existing knowledge files instead of creating duplicates.

## Topic Routing
- Registration flow / step orchestration:
  Read `docs/knowledge/flow.md`
- Proxy panel / public IP check / scope semantics:
  Read `docs/knowledge/proxy.md`
- UI entry points and storage model:
  Read `ARCHITECTURE.md`

## Quick Checks
- `git status --short --branch`
- `node --check background.js`
- `node --check sidepanel/sidepanel.js`

## Source Of Truth
- User-facing usage: `README.md`
- Extension wiring: `manifest.json`
- Runtime orchestration: `background.js`
- Side panel UI: `sidepanel/sidepanel.html`, `sidepanel/sidepanel.js`, `sidepanel/sidepanel.css`

