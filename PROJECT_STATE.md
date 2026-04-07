# Project State

## Goal
- Primary objective: maintain the StepFlow Duck Chrome extension and keep future AI sessions resumable from compact repo docs instead of chat history.

## Current Status
- Branch: `develop`
- Last known base commit before this batch: `145a139 docs: add LINUX DO community acknowledgment`
- Working tree: modified, not yet committed
- Focus area: registration flow maintenance, including Outlook mailbox polling, runtime proxy rotation, and proxy failure hardening

## Done Recently
- Added Outlook mailbox parsing/validation utilities plus tests in `lib/` and `tests/`.
- Added local Outlook polling helper `scripts/outlook_local_helper.py`; `background.js` now prefers it on `http://127.0.0.1:1458` before falling back to browser fetch.
- Added local side-panel log sink `scripts/sidepanel_log_sink.py`; runtime logs can be persisted to `sidepanel-runtime.log` in the repo root.
- Hardened step orchestration around reload / closed-channel cases, birthday fill validation, and account save timing.
- Hardened proxy runtime state: stale exit IP is cleared on probe failure or `chrome.proxy.onProxyError`, step 1 re-prepares after proxy changes, and broken proxy prepare now fails early instead of continuing blindly.
- Added proxy failure recovery checks and prepare-time health gating for unstable proxies.

## In Progress
- Browser-side end-to-end validation after extension reload, especially for unstable proxy scenarios and Outlook helper availability.

## Blockers
- No code blocker in the repo.
- Real registration success still depends on third-party proxy quality, OpenAI page changes, and Chrome profile settings such as incognito access.

## Next Step
- Refresh the unpacked extension in Chrome, run one real Outlook + proxy flow, and inspect `sidepanel-runtime.log` if the network path still fails.

## Files To Read First
- `AGENT.md`
- `PROJECT_STATE.md`
- `ARCHITECTURE.md`
- `docs/knowledge/flow.md`
- `docs/knowledge/proxy.md`

## Notes
- Refresh the unpacked extension after code changes.
- Proxy override uses browser-level Chrome settings and affects the current Chrome profile, not just this extension.
- Proxy template settings stay persistent, but runtime session/auth lives in `chrome.storage.session` so service-worker restarts can keep the current registration proxy alive.
- Outlook input format is `email----password----client_id----refresh_token`.
- Local helper endpoint: `http://127.0.0.1:1458/outlook/poll`
- Local log sink endpoint: `http://127.0.0.1:1457/log`
- Keep this file short. Replace stale bullets instead of appending history.
