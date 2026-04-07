# Project State

## Goal
- Primary objective: maintain the StepFlow Duck Chrome extension and keep future AI sessions resumable from compact repo docs instead of chat history.

## Current Status
- Branch: `develop`
- Last commit: `145a139 docs: add LINUX DO community acknowledgment`
- Working tree: modified, not yet committed
- Focus area: layered knowledge base bootstrap, manual proxy panel hardening, and recent UI/runtime updates

## Done Recently
- Added manual proxy panel to the side panel UI.
- Added browser-level proxy apply/clear logic plus proxy auth handling.
- Hardened proxy auth so the password is session-only instead of stored in `chrome.storage.local`.
- Switched proxy location probe to Cloudflare trace `loc` semantics.
- Updated random name generation to common US-style names.

## In Progress
- Create durable AI-facing docs: `AGENT.md`, `PROJECT_STATE.md`, `ARCHITECTURE.md`, and focused subsystem notes.
- Prepare current work for commit and push on `develop`.

## Blockers
- No known code blocker yet.
- Remote push / branch creation still needs to be verified against current GitHub credentials.

## Next Step
- Review the new docs, run quick syntax checks, then commit and push `develop`.

## Files To Read First
- `AGENT.md`
- `PROJECT_STATE.md`
- `ARCHITECTURE.md`
- `docs/knowledge/flow.md`
- `docs/knowledge/proxy.md`

## Notes
- Refresh the unpacked extension after code changes.
- Proxy override uses browser-level Chrome settings and affects the current Chrome profile, not just this extension.
- Keep this file short. Replace stale bullets instead of appending history.

