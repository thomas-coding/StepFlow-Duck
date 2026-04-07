# Proxy Notes

## Scope
- Clicking `Apply` calls `chrome.proxy.settings.set(..., scope: 'regular')` in `background.js`.
- This affects the active Chrome profile's browser traffic, not only extension fetches.
- Localhost callback traffic is bypassed by default:
  `<local>`, `localhost`, `127.0.0.1`, `[::1]`

## UI Ownership
- Markup:
  `sidepanel/sidepanel.html`
- Behavior:
  `sidepanel/sidepanel.js`
- Runtime state and apply/clear logic:
  `background.js`

## Storage Rules
- Persistent settings in `chrome.storage.local`:
  scheme, host, port, username, bypass list, enabled flag
- Session-only auth in `chrome.storage.session`:
  proxy password snapshot for the current browser session
- The side panel never restores the proxy password field from persistent storage.

## Public IP / loc Probe
- `Check IP` uses a timeout-bound fetch path in `background.js`.
- `loc` follows Cloudflare trace semantics from `https://cloudflare.com/cdn-cgi/trace`, matching `codex-console-main`.
- Success logs include:
  public IP, `loc`, probe source, and latency.
- On failure, stale IP/loc values are cleared instead of being kept on screen.

## Current Product Boundaries
- Manual proxy only.
- No automatic proxy rotation.
- `Browser Default` means the extension is no longer overriding Chrome proxy settings; Chrome may still use system/PAC configuration.
