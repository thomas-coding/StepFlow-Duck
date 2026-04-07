# Registration Flow

## Control Plane
- UI sends commands from `sidepanel/sidepanel.js`.
- `background.js` is the single orchestrator for tabs, step state, logs, and storage.
- Content scripts in `content/` execute site-specific DOM actions and report back via runtime messages.

## Step Ownership
- Step 1 and Step 9:
  `content/vps-panel.js`
- Step 2, Step 3, Step 5, Step 6, Step 8:
  `content/signup-page.js`
- Step 4:
  `content/mail-163.js` or `content/qq-mail.js`, then back to `signup-page.js`
- Step 7:
  `content/mail-163.js` or `content/qq-mail.js`, then back to `signup-page.js`
- Duck email generation:
  `content/duck-email.js`

## State Model
- `chrome.storage.session`
  Current step statuses, OAuth URL, localhost callback URL, generated email/password, tab registry, logs.
- `chrome.storage.local`
  Saved accounts list, persistent proxy settings.

## Important Runtime Patterns
- `background.js` waits on `STEP_COMPLETE` before moving to the next auto-run step.
- Commands may be queued until a content script sends `CONTENT_SCRIPT_READY`.
- Steps that trigger page navigation often report completion before the submit click to avoid losing the message channel.
- Steps 6 to 8 use an incognito window and require Chrome incognito access for the extension.

## High-Risk Areas
- Third-party DOM selectors can break when OpenAI, QQ Mail, 163 Mail, DuckDuckGo, or the VPS panel changes.
- Step 8 is the most complex step:
  it retries around phone-page and error-page states, waits for a localhost redirect, then closes the incognito window.

