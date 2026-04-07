# Registration Flow

## Control Plane
- UI sends commands from `sidepanel/sidepanel.js`.
- `background.js` is the single orchestrator for tabs, step state, logs, and storage.
- Content scripts in `content/` execute site-specific DOM actions and report back via runtime messages.

## Step Ownership
- Step 1 and Step 9:
  `content/vps-panel.js`
- Step 2, Step 5, Step 6, Step 8:
  `content/signup-page.js`
- Step 3:
  `background.js` decides whether to use Duck mail or Outlook, then `content/signup-page.js`
- Step 4:
  `background.js` polls Outlook via the local helper on `127.0.0.1:1458` first, then Outlook REST API (Graph fallback), or `content/mail-163.js` / `content/qq-mail.js`, then back to `signup-page.js`
- Step 7:
  `background.js` polls Outlook via the local helper on `127.0.0.1:1458` first, then Outlook REST API (Graph fallback), or `content/mail-163.js` / `content/qq-mail.js`, then back to `signup-page.js`
- Duck email generation:
  `content/duck-email.js`

## State Model
- `chrome.storage.session`
  Current step statuses, OAuth URL, localhost callback URL, generated email/password, current mail input, Outlook mailbox runtime config, proxy runtime auth/settings, tab registry, logs.
- `chrome.storage.local`
  Saved accounts list, persistent proxy settings, proxy runtime diagnostics.
- Local file:
  `sidepanel-runtime.log` when `scripts/sidepanel_log_sink.py` is running on `127.0.0.1:1457`

## Important Runtime Patterns
- `background.js` waits on `STEP_COMPLETE` before moving to the next auto-run step.
- Commands may be queued until a content script sends `CONTENT_SCRIPT_READY`.
- Steps that trigger page navigation often report completion before the submit click to avoid losing the message channel.
- Steps 6 to 8 use an incognito window and require Chrome incognito access for the extension.
- `mailProvider=outlook` skips Duck email generation and polls Outlook from `background.js`, preferring the localhost helper before browser HTTP fallback.
- Step 1 now prepares the runtime proxy once per registration flow when proxy override is enabled, so retries inside the same flow keep the same exit IP/session.

## High-Risk Areas
- Third-party DOM selectors can break when OpenAI, QQ Mail, 163 Mail, DuckDuckGo, or the VPS panel changes.
- Outlook mode depends on a valid OAuth refresh token; the extension prefers Outlook REST and falls back to Graph, but still has no raw IMAP fallback.
- Step 8 is the most complex step:
  it retries around phone-page and error-page states, waits for a localhost redirect, then closes the incognito window.
