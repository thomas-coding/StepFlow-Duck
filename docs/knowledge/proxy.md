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
- Optional persistent auth in `chrome.storage.local`:
  proxy password snapshot only when the operator explicitly enables `Remember Pass`
- Session-only auth in `chrome.storage.session`:
  base proxy password template, active runtime proxy password, and the currently applied runtime proxy settings
- The side panel never restores the proxy password field from persistent storage.

## Public IP / loc Probe
- `Check IP` uses a timeout-bound fetch path in `background.js`.
- `loc` follows Cloudflare trace semantics from `https://cloudflare.com/cdn-cgi/trace`, matching `codex-console-main`.
- Success logs include:
  public IP, `loc`, probe source, and latency.
- On failure, stale IP/loc values are cleared instead of being kept on screen.
- `chrome.proxy.onProxyError` also clears the last shown public IP immediately, so the side panel does not keep a stale exit IP after tunnel/auth failures.
- After a proxy error, the background worker does one short self-check probe; if that succeeds, the UI state recovers automatically instead of being stuck in a stale error.

## Registration-Time Rotation
- The proxy panel is still the only place where operators enter proxy settings.
- Before each new registration flow starts at step 1, `background.js` prepares a runtime proxy for that flow:
  it keeps the saved proxy as the template, derives a fresh sticky session for `iproyal.com` style `_session-...` credentials, applies it, probes the public IP, and retries up to 4 times if the exit IP matches the previous registration.
- If an attempt cannot resolve the public IP, the runtime will also retry with a fresh sticky session when possible.
- The side panel continues to show the saved template proxy fields, while runtime session / exit IP / retry details are surfaced from `proxyRuntime`.
- `Browser Default` means the extension is no longer overriding Chrome proxy settings; Chrome may still use system/PAC configuration.
- Any proxy apply/clear or fatal proxy error invalidates the cached `registrationProxyPrepared` flag, so rerunning step 1 will prepare the proxy again.
- If proxy preparation cannot resolve an IP and the failure is recent, step 1 aborts early, clears the active browser proxy override, and avoids continuing with a broken tunnel.
