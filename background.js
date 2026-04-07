// background.js — Service Worker: orchestration, state, tab management, message routing

importScripts('data/names.js', 'lib/outlook-utils.js', 'lib/proxy-runtime.js', 'lib/proxy-health.js', 'lib/message-channel-utils.js');

const LOG_PREFIX = '[MultiPage:bg]';
const OutlookUtils = globalThis.StepFlowOutlookUtils;
const ProxyRuntime = globalThis.StepFlowProxyRuntime;
const ProxyHealth = globalThis.StepFlowProxyHealth;
const MessageChannelUtils = globalThis.StepFlowMessageChannelUtils;

// ============================================================
// State Management (chrome.storage.session)
// ============================================================

const DEFAULT_STATE = {
  currentStep: 0,
  stepStatuses: {
    1: 'pending', 2: 'pending', 3: 'pending', 4: 'pending', 5: 'pending',
    6: 'pending', 7: 'pending', 8: 'pending', 9: 'pending',
  },
  oauthUrl: null,
  email: null,
  mailInput: '',
  password: null,
  accounts: [], // { email, password, createdAt }
  lastEmailTimestamp: null,
  localhostUrl: null,
  flowStartTime: null,
  registrationProxyPrepared: false,
  accountSaved: false,
  incognitoWindowId: null,
  tabRegistry: {},
  logs: [],
  vpsUrl: '',
  mailProvider: '163', // 'qq', '163', or 'outlook'
  outlookMailbox: null,
};

const BASIC_EMAIL_REGEX = OutlookUtils.EMAIL_REGEX;
const OUTLOOK_REST_TOKEN_URL = 'https://login.live.com/oauth20_token.srf';
const OUTLOOK_GRAPH_TOKEN_URL = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
const OUTLOOK_GRAPH_SCOPE = 'https://graph.microsoft.com/.default';
const OUTLOOK_REST_API_BASE = 'https://outlook.office.com/api/v2.0';
const OUTLOOK_REST_FOLDERS = ['Inbox', 'JunkEmail', 'DeletedItems', 'Archive', 'Clutter'];
const OUTLOOK_GRAPH_API_BASE = 'https://graph.microsoft.com/v1.0';
const OUTLOOK_GRAPH_FOLDERS = ['inbox', 'junkemail', 'deleteditems', 'archive', 'clutter'];
const OUTLOOK_TOKEN_REFRESH_BUFFER_MS = 120000;
const OUTLOOK_EMAIL_SKEW_MS = 5000;
const outlookTokenCache = new Map();
const LOCAL_LOG_SINK_URL = 'http://127.0.0.1:1457/log';
const LOCAL_OUTLOOK_HELPER_URL = 'http://127.0.0.1:1458/outlook/poll';

const PROXY_SETTINGS_KEY = 'proxySettings';
const PROXY_RUNTIME_KEY = 'proxyRuntime';
const PROXY_ACTIVE_SETTINGS_KEY = 'proxyActiveSettings';
const PROXY_AUTH_SESSION_KEY = 'proxyAuthSession';
const PROXY_TEMPLATE_AUTH_SESSION_KEY = 'proxyTemplateAuthSession';
const PROXY_PERSISTENT_AUTH_KEY = 'proxyPersistentAuth';
const DEFAULT_PROXY_BYPASS_LIST = ['<local>', 'localhost', '127.0.0.1', '[::1]'];
const DEFAULT_PROXY_SETTINGS = {
  enabled: false,
  scheme: 'http',
  host: '',
  port: '',
  username: '',
  rememberPassword: false,
  bypassList: DEFAULT_PROXY_BYPASS_LIST.join(', '),
};
const DEFAULT_PROXY_RUNTIME = {
  active: false,
  statusText: 'Browser Default',
  detail: 'Extension proxy override disabled. Browser follows its default network settings.',
  publicIp: 'Unknown',
  publicLoc: '',
  publicPlace: '',
  ipSource: '',
  responseTimeMs: null,
  updatedAt: null,
  lastError: '',
  lastErrorAt: null,
  lastProxyError: '',
  lastProxyErrorAt: null,
  activeSessionId: '',
  activeProxyUsername: '',
  lastPrepareAttempts: 0,
  lastPrepareForcedReuse: false,
  lastRegistrationPublicIp: '',
};
const proxyAuthAttempts = new Map();
let proxyErrorRecoveryInFlight = false;
let lastLocalLogSinkWarningAt = 0;

async function getState() {
  const state = await chrome.storage.session.get(null);
  return { ...DEFAULT_STATE, ...state };
}

async function setState(updates) {
  console.log(LOG_PREFIX, 'storage.set:', JSON.stringify(updates).slice(0, 200));
  await chrome.storage.session.set(updates);
}

function normalizeMailProvider(provider) {
  if (provider === 'qq' || provider === '163' || provider === 'outlook') {
    return provider;
  }
  return '163';
}

function isOutlookMailProvider(provider) {
  return normalizeMailProvider(provider) === 'outlook';
}

function parseOutlookMailboxInput(rawInput) {
  return OutlookUtils.parseOutlookMailboxInput(rawInput);
}

function formatOutlookMailboxInput(mailbox) {
  return OutlookUtils.formatOutlookMailboxInput(mailbox);
}

function parsePlainEmail(rawInput) {
  const email = String(rawInput || '').trim();
  if (!email) return '';
  if (!BASIC_EMAIL_REGEX.test(email)) {
    throw new Error('Email must look like name@example.com.');
  }
  return email;
}

async function persistMailInput(rawInput, providerOverride) {
  const state = await getState();
  const provider = normalizeMailProvider(providerOverride || state.mailProvider);
  const raw = String(rawInput || '');
  const trimmed = raw.trim();

  if (!trimmed) {
    await setState({ mailInput: '', email: null, outlookMailbox: null });
    return { provider, email: null, cleared: true };
  }

  try {
    if (provider === 'outlook') {
      const mailbox = parseOutlookMailboxInput(raw);
      await setState({
        mailInput: raw,
        email: mailbox.email,
        outlookMailbox: mailbox,
      });
      return { provider, email: mailbox.email, outlookMailbox: mailbox };
    }

    const email = parsePlainEmail(trimmed);
    await setState({
      mailInput: email,
      email,
      outlookMailbox: null,
    });
    return { provider, email };
  } catch (err) {
    await setState({
      mailInput: raw,
      email: null,
      outlookMailbox: null,
    });
    throw err;
  }
}

async function hydrateMailInputForProvider(provider) {
  const state = await getState();
  const rawInput = state.mailInput || state.email || '';
  if (!rawInput) {
    await setState({ email: null, outlookMailbox: null });
    return;
  }

  try {
    await persistMailInput(rawInput, provider);
  } catch (_) {
    // Keep the raw input visible in the UI, but clear the parsed runtime fields.
  }
}

async function getOutlookMailbox(state) {
  if (!isOutlookMailProvider(state.mailProvider)) {
    return null;
  }

  let mailbox = state.outlookMailbox;
  if (!mailbox && state.mailInput) {
    mailbox = parseOutlookMailboxInput(state.mailInput);
    await setState({
      email: mailbox.email,
      outlookMailbox: mailbox,
    });
  }

  if (!mailbox || !mailbox.email || !mailbox.clientId || !mailbox.refreshToken) {
    throw new Error('No Outlook mailbox configured. Paste email----password----client_id----refresh_token in Side Panel first.');
  }

  return mailbox;
}

async function resetState() {
  console.log(LOG_PREFIX, 'Resetting all state');
  // Close incognito window if still open
  await closeIncognitoWindow();
  // Preserve settings and persistent data across resets
  const prev = await chrome.storage.session.get([
    'seenCodes',
    'tabRegistry',
    'vpsUrl',
    'mailProvider',
    'mailInput',
    'outlookMailbox',
    PROXY_ACTIVE_SETTINGS_KEY,
    PROXY_AUTH_SESSION_KEY,
    PROXY_TEMPLATE_AUTH_SESSION_KEY,
  ]);
  await chrome.storage.session.clear();
  await chrome.storage.session.set({
    ...DEFAULT_STATE,
    seenCodes: prev.seenCodes || [],
    accounts: [], // accounts now live in chrome.storage.local
    tabRegistry: prev.tabRegistry || {},
    vpsUrl: prev.vpsUrl || '',
    mailProvider: normalizeMailProvider(prev.mailProvider),
    mailInput: prev.mailInput || '',
    outlookMailbox: prev.outlookMailbox || null,
    [PROXY_ACTIVE_SETTINGS_KEY]: prev[PROXY_ACTIVE_SETTINGS_KEY] || null,
    [PROXY_AUTH_SESSION_KEY]: prev[PROXY_AUTH_SESSION_KEY] || null,
    [PROXY_TEMPLATE_AUTH_SESSION_KEY]: prev[PROXY_TEMPLATE_AUTH_SESSION_KEY] || null,
  });
}

// ============================================================
// Persistent Accounts (chrome.storage.local)
// ============================================================

async function getAccounts() {
  const data = await chrome.storage.local.get('accounts');
  return data.accounts || [];
}

async function saveAccount(account) {
  const accounts = await getAccounts();
  if (accounts.some(item => item.email === account.email)) {
    return accounts;
  }
  accounts.push(account);
  await chrome.storage.local.set({ accounts });
  // Broadcast to side panel
  chrome.runtime.sendMessage({
    type: 'ACCOUNT_ADDED',
    payload: account,
  }).catch(() => {});
  return accounts;
}

async function saveCompletedAccountIfNeeded() {
  const state = await getState();
  if (state.accountSaved || !state.email || !state.password) {
    return;
  }

  await saveAccount({
    email: state.email,
    password: state.password,
    createdAt: new Date().toISOString(),
    localhostUrl: state.localhostUrl || null,
  });
  await setState({ accountSaved: true });
}

async function deleteAccount(index) {
  const accounts = await getAccounts();
  if (index >= 0 && index < accounts.length) {
    accounts.splice(index, 1);
    await chrome.storage.local.set({ accounts });
  }
  return accounts;
}

async function clearAccounts() {
  await chrome.storage.local.set({ accounts: [] });
}

// ============================================================
// Outlook Graph Mail Helpers
// ============================================================

function getOutlookTokenCacheKey(mailbox, tokenType = 'rest') {
  return `${tokenType}::${mailbox.email.toLowerCase()}::${mailbox.clientId}`;
}

function getCachedOutlookToken(mailbox, tokenType = 'rest') {
  const cached = outlookTokenCache.get(getOutlookTokenCacheKey(mailbox, tokenType));
  if (!cached) return null;
  if ((cached.expiresAt - Date.now()) <= OUTLOOK_TOKEN_REFRESH_BUFFER_MS) {
    outlookTokenCache.delete(getOutlookTokenCacheKey(mailbox, tokenType));
    return null;
  }
  return cached.accessToken;
}

async function refreshOutlookAccessToken(mailbox, tokenType = 'rest') {
  const cachedToken = getCachedOutlookToken(mailbox, tokenType);
  if (cachedToken) {
    return cachedToken;
  }

  const body = new URLSearchParams({
    client_id: mailbox.clientId,
    refresh_token: mailbox.refreshToken,
    grant_type: 'refresh_token',
  });
  if (tokenType === 'graph') {
    body.set('scope', OUTLOOK_GRAPH_SCOPE);
  }

  const response = await fetch(tokenType === 'graph' ? OUTLOOK_GRAPH_TOKEN_URL : OUTLOOK_REST_TOKEN_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    },
    body,
  });

  let payload = null;
  try {
    payload = await response.json();
  } catch (_) {
    payload = null;
  }

  if (!response.ok) {
    const detail = payload?.error_description || payload?.error || `HTTP ${response.status}`;
    throw new Error(`Outlook token refresh failed: ${detail}`);
  }

  if (!payload?.access_token) {
    throw new Error('Outlook token refresh succeeded but no access_token was returned.');
  }

  const nextToken = {
    accessToken: payload.access_token,
    expiresAt: Date.now() + (Number(payload.expires_in) || 3600) * 1000,
  };
  outlookTokenCache.set(getOutlookTokenCacheKey(mailbox, tokenType), nextToken);

  if (payload.refresh_token && payload.refresh_token !== mailbox.refreshToken) {
    mailbox.refreshToken = payload.refresh_token;
    const state = await getState();
    const nextMailbox = {
      ...(state.outlookMailbox || mailbox),
      refreshToken: payload.refresh_token,
    };
    if (
      state.outlookMailbox
      && state.outlookMailbox.email === mailbox.email
      && state.outlookMailbox.clientId === mailbox.clientId
    ) {
      await setState({
        outlookMailbox: nextMailbox,
        mailInput: formatOutlookMailboxInput(nextMailbox),
      });
      chrome.runtime.sendMessage({
        type: 'DATA_UPDATED',
        payload: { mailInput: formatOutlookMailboxInput(nextMailbox) },
      }).catch(() => {});
    }
  }

  return nextToken.accessToken;
}

async function refreshOutlookRestAccessToken(mailbox) {
  return await refreshOutlookAccessToken(mailbox, 'rest');
}

async function refreshOutlookGraphAccessToken(mailbox) {
  return await refreshOutlookAccessToken(mailbox, 'graph');
}

function parseGraphMessageTimestamp(value) {
  const timestamp = Date.parse(String(value || ''));
  return Number.isFinite(timestamp) ? timestamp : 0;
}

function normalizeRestMessage(message) {
  return {
    apiMode: 'rest',
    id: message.Id || '',
    subject: message.Subject || '',
    sender: message.From?.EmailAddress?.Address || '',
    recipients: Array.isArray(message.ToRecipients)
      ? message.ToRecipients
        .map(recipient => recipient?.EmailAddress?.Address || '')
        .filter(Boolean)
      : [],
    body: message.Body?.Content || '',
    bodyPreview: message.BodyPreview || '',
    receivedTimestamp: parseGraphMessageTimestamp(message.ReceivedDateTime),
    isRead: Boolean(message.IsRead),
  };
}

function normalizeGraphMessage(message) {
  return {
    apiMode: 'graph',
    id: message.id || '',
    subject: message.subject || '',
    sender: message.from?.emailAddress?.address || '',
    recipients: Array.isArray(message.toRecipients)
      ? message.toRecipients
        .map(recipient => recipient?.emailAddress?.address || '')
        .filter(Boolean)
      : [],
    body: message.body?.content || '',
    bodyPreview: message.bodyPreview || '',
    receivedTimestamp: parseGraphMessageTimestamp(message.receivedDateTime),
    isRead: Boolean(message.isRead),
  };
}

async function fetchOutlookMessages(mailbox, options = {}) {
  try {
    return await fetchOutlookRestMessages(mailbox, options);
  } catch (restError) {
    try {
      return await fetchOutlookGraphMessages(mailbox, options);
    } catch (graphError) {
      throw graphError.message ? new Error(`${restError.message} | Fallback Graph failed: ${graphError.message}`) : restError;
    }
  }
}

async function fetchOutlookRestMessages(mailbox, options = {}) {
  const { onlyUnseen = true, count = 15 } = options;
  const accessToken = await refreshOutlookRestAccessToken(mailbox);
  const messages = [];
  const seenIds = new Set();
  let firstRestError = null;
  let successfulFolderReads = 0;

  for (const folder of OUTLOOK_REST_FOLDERS) {
    const params = new URLSearchParams({
      '$top': String(count),
      '$select': 'Id,Subject,From,ToRecipients,ReceivedDateTime,IsRead,BodyPreview,Body',
      '$orderby': 'ReceivedDateTime desc',
    });
    if (onlyUnseen) {
      params.set('$filter', 'IsRead eq false');
    }

    const response = await fetch(`${OUTLOOK_REST_API_BASE}/me/MailFolders('${folder}')/Messages?${params.toString()}`, {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        Accept: 'application/json',
        'X-AnchorMailbox': mailbox.email,
        Prefer: `outlook.body-content-type='text'`,
      },
    });

    if (response.status === 401) {
      outlookTokenCache.delete(getOutlookTokenCacheKey(mailbox, 'rest'));
      throw new Error('Outlook REST API returned 401. This mailbox or client_id cannot read mail through outlook.office.com.');
    }

    let payload = null;
    try {
      payload = await response.json();
    } catch (_) {
      payload = null;
    }

    if (!response.ok) {
      if (!firstRestError) {
        firstRestError = new Error(
          payload?.error?.message
            ? `Outlook REST API ${response.status}: ${payload.error.message}`
            : `Outlook REST API ${response.status} while reading folder ${folder}.`,
        );
      }
      continue;
    }

    successfulFolderReads += 1;

    for (const item of payload?.value || []) {
      const message = normalizeRestMessage(item);
      if (message.id && seenIds.has(message.id)) continue;
      if (message.id) seenIds.add(message.id);
      messages.push(message);
    }
  }

  if (!successfulFolderReads && firstRestError) {
    throw firstRestError;
  }

  return messages.sort((left, right) => (right.receivedTimestamp || 0) - (left.receivedTimestamp || 0));
}

async function fetchOutlookGraphMessages(mailbox, options = {}) {
  const { onlyUnseen = true, count = 15 } = options;
  const accessToken = await refreshOutlookGraphAccessToken(mailbox);
  const messages = [];
  const seenIds = new Set();
  let firstGraphError = null;
  let successfulFolderReads = 0;

  for (const folder of OUTLOOK_GRAPH_FOLDERS) {
    const params = new URLSearchParams({
      '$top': String(count),
      '$select': 'id,subject,from,toRecipients,receivedDateTime,isRead,bodyPreview,body',
      '$orderby': 'receivedDateTime desc',
    });
    if (onlyUnseen) {
      params.set('$filter', 'isRead eq false');
    }

    const response = await fetch(`${OUTLOOK_GRAPH_API_BASE}/me/mailFolders/${folder}/messages?${params.toString()}`, {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        Accept: 'application/json',
        Prefer: `outlook.body-content-type='text'`,
      },
    });

    if (response.status === 401) {
      outlookTokenCache.delete(getOutlookTokenCacheKey(mailbox, 'graph'));
      throw new Error('Outlook Graph API returned 401. This mailbox or client_id cannot read mail through Microsoft Graph.');
    }

    let payload = null;
    try {
      payload = await response.json();
    } catch (_) {
      payload = null;
    }

    if (!response.ok) {
      if (!firstGraphError) {
        firstGraphError = new Error(
          payload?.error?.message
            ? `Outlook Graph API ${response.status}: ${payload.error.message}`
            : `Outlook Graph API ${response.status} while reading folder ${folder}.`,
        );
      }
      continue;
    }

    successfulFolderReads += 1;

    for (const item of payload?.value || []) {
      const message = normalizeGraphMessage(item);
      if (message.id && seenIds.has(message.id)) continue;
      if (message.id) seenIds.add(message.id);
      messages.push(message);
    }
  }

  if (!successfulFolderReads && firstGraphError) {
    throw firstGraphError;
  }

  return messages.sort((left, right) => (right.receivedTimestamp || 0) - (left.receivedTimestamp || 0));
}

async function markOutlookMessageRead(mailbox, messageId, mode = 'rest') {
  if (!messageId) return;

  try {
    const accessToken = mode === 'graph'
      ? await refreshOutlookGraphAccessToken(mailbox)
      : await refreshOutlookRestAccessToken(mailbox);
    const baseUrl = mode === 'graph' ? OUTLOOK_GRAPH_API_BASE : OUTLOOK_REST_API_BASE;
    const messagePath = mode === 'graph'
      ? `/me/messages/${encodeURIComponent(messageId)}`
      : `/me/messages('${encodeURIComponent(messageId)}')`;
    const response = await fetch(`${baseUrl}${messagePath}`, {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
        ...(mode === 'rest' ? { 'X-AnchorMailbox': mailbox.email } : {}),
      },
      body: JSON.stringify(mode === 'graph' ? { isRead: true } : { IsRead: true }),
    });
    if (!response.ok && mode === 'rest') {
      throw new Error(`Outlook REST mark-read failed: HTTP ${response.status}`);
    }
  } catch (_) {
    // Best-effort only; unread state does not block the registration flow.
  }
}

function isOpenAiVerificationMessage(message) {
  return OutlookUtils.isOpenAiVerificationMessage(message);
}

function extractOutlookVerificationCode(message) {
  return OutlookUtils.extractOutlookVerificationCode(message);
}

function pickOutlookVerificationCandidate(messages, options = {}) {
  return OutlookUtils.pickOutlookVerificationCandidate(messages, options);
}

function isOutlookHelperUnavailableError(err) {
  const message = String(err?.message || err || '');
  return message.includes('Failed to fetch')
    || message.includes('NetworkError')
    || message.includes('ERR_CONNECTION_REFUSED')
    || message.includes('HTTP 404')
    || message.includes('HTTP 405');
}

async function pollOutlookVerificationCodeViaLocalHelper(state, step, options = {}) {
  const mailbox = await getOutlookMailbox(state);
  const {
    filterAfterTimestamp = 0,
    maxAttempts = 20,
    intervalMs = 3000,
    allowSeenAfter = 0,
  } = options;
  const minTimestamp = filterAfterTimestamp ? Math.max(0, filterAfterTimestamp - OUTLOOK_EMAIL_SKEW_MS) : 0;

  const response = await fetch(LOCAL_OUTLOOK_HELPER_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      mailbox,
      minTimestamp,
      maxAttempts,
      intervalMs,
      allowSeenAfter,
      count: 20,
    }),
    cache: 'no-store',
  });

  let payload = null;
  try {
    payload = await response.json();
  } catch (_) {
    payload = null;
  }

  if (!response.ok || payload?.error) {
    const detail = payload?.error || `HTTP ${response.status}`;
    throw new Error(`Local Outlook helper failed: ${detail}`);
  }

  if (payload?.refreshToken && payload.refreshToken !== mailbox.refreshToken) {
    const nextMailbox = {
      ...mailbox,
      refreshToken: payload.refreshToken,
    };
    await setState({
      outlookMailbox: nextMailbox,
      mailInput: formatOutlookMailboxInput(nextMailbox),
    });
    chrome.runtime.sendMessage({
      type: 'DATA_UPDATED',
      payload: { mailInput: formatOutlookMailboxInput(nextMailbox) },
    }).catch(() => {});
  }

  if (!payload?.code) {
    throw new Error('Local Outlook helper returned no verification code.');
  }

  return {
    ok: true,
    code: payload.code,
    emailTimestamp: payload.emailTimestamp || Date.now(),
    messageId: payload.messageId || '',
    source: payload.source || 'local_helper',
  };
}

async function pollOutlookVerificationCode(state, step, options = {}) {
  const mailbox = await getOutlookMailbox(state);
  const {
    filterAfterTimestamp = 0,
    maxAttempts = 20,
    intervalMs = 3000,
    allowSeenAfter = 0,
  } = options;
  const minTimestamp = filterAfterTimestamp ? Math.max(0, filterAfterTimestamp - OUTLOOK_EMAIL_SKEW_MS) : 0;
  let fallbackLogged = false;

  await addLog(`Step ${step}: Polling Outlook mailbox ${mailbox.email} via local helper...`);
  try {
    return await pollOutlookVerificationCodeViaLocalHelper(state, step, options);
  } catch (err) {
    if (!isOutlookHelperUnavailableError(err)) {
      throw err;
    }
    await addLog(`Step ${step}: Local Outlook helper unavailable, falling back to browser fetch (${err.message})`, 'warn');
  }

  await addLog(`Step ${step}: Polling Outlook mailbox ${mailbox.email} via browser fetch fallback...`, 'warn');

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    const allowFallback = Boolean(allowSeenAfter) && attempt >= allowSeenAfter;
    if (allowFallback && !fallbackLogged) {
      await addLog(`Step ${step}: No newer Outlook email yet, falling back to the latest matching message...`, 'warn');
      fallbackLogged = true;
    }

    const messages = await fetchOutlookMessages(mailbox, {
      onlyUnseen: attempt <= 3,
      count: 15,
    });
    const candidate = pickOutlookVerificationCandidate(messages, {
      minTimestamp,
      allowFallback,
    });

    if (candidate) {
      await markOutlookMessageRead(mailbox, candidate.id, candidate.apiMode || 'rest');
      return {
        ok: true,
        code: candidate.code,
        emailTimestamp: candidate.receivedTimestamp || Date.now(),
        messageId: candidate.id,
      };
    }

    if (attempt < maxAttempts) {
      await new Promise(resolve => setTimeout(resolve, intervalMs));
    }
  }

  throw new Error('No matching Outlook verification email found. Make sure the mailbox can access the local Outlook helper or Microsoft APIs and is receiving OpenAI mail.');
}

// ============================================================
// Proxy Settings (chrome.proxy + proxy auth)
// ============================================================

function normalizeProxyHost(host) {
  return String(host || '').trim();
}

function normalizeProxyPort(port) {
  const raw = String(port || '').trim();
  if (!raw) return null;
  const value = Number(raw);
  if (!Number.isInteger(value) || value < 1 || value > 65535) {
    throw new Error('Proxy port must be an integer between 1 and 65535.');
  }
  return value;
}

function normalizeProxyScheme(scheme) {
  return scheme === 'socks5' ? 'socks5' : 'http';
}

function normalizeBypassList(rawList) {
  const values = String(rawList || '')
    .split(/[\n,]/)
    .map(item => item.trim())
    .filter(Boolean);
  return [...new Set([...DEFAULT_PROXY_BYPASS_LIST, ...values])];
}

function normalizeProxySettings(settings = {}, fallback = DEFAULT_PROXY_SETTINGS) {
  const source = settings || {};
  const base = fallback || DEFAULT_PROXY_SETTINGS;
  return {
    ...base,
    ...source,
    enabled: source.enabled !== undefined ? Boolean(source.enabled) : Boolean(base.enabled),
    scheme: normalizeProxyScheme(source.scheme !== undefined ? source.scheme : base.scheme),
    host: normalizeProxyHost(source.host !== undefined ? source.host : base.host),
    port: String(source.port !== undefined ? source.port : base.port || '').trim(),
    username: String(source.username !== undefined ? source.username : base.username || ''),
    rememberPassword: source.rememberPassword !== undefined
      ? Boolean(source.rememberPassword)
      : Boolean(base.rememberPassword),
    bypassList: String(
      source.bypassList !== undefined
        ? source.bypassList
        : (base.bypassList || DEFAULT_PROXY_SETTINGS.bypassList)
    ),
  };
}

function formatProxyStatusText(settings) {
  const scheme = normalizeProxyScheme(settings?.scheme || 'http').toUpperCase();
  const host = normalizeProxyHost(settings?.host);
  const port = String(settings?.port || '').trim();
  return `${scheme} ${host}${port ? `:${port}` : ''}`.trim();
}

async function getStoredProxySettings() {
  const data = await chrome.storage.local.get(PROXY_SETTINGS_KEY);
  return normalizeProxySettings(data[PROXY_SETTINGS_KEY] || {}, DEFAULT_PROXY_SETTINGS);
}

async function saveStoredProxySettings(updates) {
  const current = await getStoredProxySettings();
  const next = normalizeProxySettings({ ...current, ...(updates || {}) }, current);
  await chrome.storage.local.set({ [PROXY_SETTINGS_KEY]: next });
  return next;
}

async function getActiveProxySettings() {
  const data = await chrome.storage.session.get(PROXY_ACTIVE_SETTINGS_KEY);
  const raw = data[PROXY_ACTIVE_SETTINGS_KEY];
  if (!raw) return null;
  return normalizeProxySettings(raw, { ...DEFAULT_PROXY_SETTINGS, enabled: true });
}

async function saveActiveProxySettings(settings) {
  const next = normalizeProxySettings({ ...(settings || {}), enabled: true }, { ...DEFAULT_PROXY_SETTINGS, enabled: true });
  await chrome.storage.session.set({ [PROXY_ACTIVE_SETTINGS_KEY]: next });
  return next;
}

async function clearActiveProxySettings() {
  await chrome.storage.session.remove(PROXY_ACTIVE_SETTINGS_KEY);
}

async function getProxySessionAuth() {
  const data = await chrome.storage.session.get(PROXY_AUTH_SESSION_KEY);
  return data[PROXY_AUTH_SESSION_KEY] || null;
}

async function getProxyTemplateAuth() {
  const data = await chrome.storage.session.get(PROXY_TEMPLATE_AUTH_SESSION_KEY);
  return data[PROXY_TEMPLATE_AUTH_SESSION_KEY] || null;
}

async function getPersistentProxyAuth() {
  const data = await chrome.storage.local.get(PROXY_PERSISTENT_AUTH_KEY);
  return data[PROXY_PERSISTENT_AUTH_KEY] || null;
}

async function saveProxySessionAuth(settings, password) {
  const secret = String(password || '');
  if (!secret) {
    await chrome.storage.session.remove(PROXY_AUTH_SESSION_KEY);
    return null;
  }

  const snapshot = {
    scheme: normalizeProxyScheme(settings.scheme),
    host: normalizeProxyHost(settings.host),
    port: String(settings.port || '').trim(),
    username: String(settings.username || ''),
    password: secret,
  };
  await chrome.storage.session.set({ [PROXY_AUTH_SESSION_KEY]: snapshot });
  return snapshot;
}

async function saveProxyTemplateAuth(settings, password) {
  const secret = String(password || '');
  if (!secret) {
    await chrome.storage.session.remove(PROXY_TEMPLATE_AUTH_SESSION_KEY);
    return null;
  }

  const snapshot = {
    scheme: normalizeProxyScheme(settings.scheme),
    host: normalizeProxyHost(settings.host),
    port: String(settings.port || '').trim(),
    username: String(settings.username || ''),
    password: secret,
  };
  await chrome.storage.session.set({ [PROXY_TEMPLATE_AUTH_SESSION_KEY]: snapshot });
  return snapshot;
}

async function savePersistentProxyAuth(settings, password) {
  const secret = String(password || '');
  if (!secret) {
    await chrome.storage.local.remove(PROXY_PERSISTENT_AUTH_KEY);
    return null;
  }

  const snapshot = {
    scheme: normalizeProxyScheme(settings.scheme),
    host: normalizeProxyHost(settings.host),
    port: String(settings.port || '').trim(),
    username: String(settings.username || ''),
    password: secret,
  };
  await chrome.storage.local.set({ [PROXY_PERSISTENT_AUTH_KEY]: snapshot });
  return snapshot;
}

function hasMatchingProxySessionAuth(settings, auth) {
  if (!auth || !auth.password) return false;
  return normalizeProxyScheme(auth.scheme) === normalizeProxyScheme(settings.scheme)
    && normalizeProxyHost(auth.host) === normalizeProxyHost(settings.host)
    && String(auth.port || '').trim() === String(settings.port || '').trim()
    && String(auth.username || '') === String(settings.username || '');
}

function hasMatchingProxyEndpoint(settings, auth) {
  if (!settings || !auth) return false;
  return normalizeProxyScheme(auth.scheme) === normalizeProxyScheme(settings.scheme)
    && normalizeProxyHost(auth.host) === normalizeProxyHost(settings.host)
    && String(auth.port || '').trim() === String(settings.port || '').trim();
}

async function getEffectiveProxySettings() {
  const active = await getActiveProxySettings();
  if (active?.enabled && active.host && active.port) {
    return active;
  }
  return await getStoredProxySettings();
}

async function getTemplateProxyPassword(settings) {
  const [templateAuth, persistentAuth] = await Promise.all([
    getProxyTemplateAuth(),
    getPersistentProxyAuth(),
  ]);

  if (hasMatchingProxySessionAuth(settings, templateAuth)) {
    return templateAuth.password;
  }
  if (settings?.rememberPassword && hasMatchingProxySessionAuth(settings, persistentAuth)) {
    return persistentAuth.password;
  }
  return '';
}

async function getProxyRuntime() {
  const data = await chrome.storage.local.get(PROXY_RUNTIME_KEY);
  return { ...DEFAULT_PROXY_RUNTIME, ...(data[PROXY_RUNTIME_KEY] || {}) };
}

async function saveProxyRuntime(updates) {
  const current = await getProxyRuntime();
  const next = { ...current, ...updates };
  await chrome.storage.local.set({ [PROXY_RUNTIME_KEY]: next });
  return next;
}

function describeBrowserProxyMode(browserMode, proxy) {
  switch (browserMode) {
    case 'fixed_servers': {
      const scheme = normalizeProxyScheme(proxy?.scheme || 'http').toUpperCase();
      const host = normalizeProxyHost(proxy?.host);
      const port = proxy?.port ? `:${proxy.port}` : '';
      return {
        active: true,
        statusText: `${scheme} ${host}${port}`.trim(),
        detail: `Manual proxy override active. Localhost bypassed: ${DEFAULT_PROXY_BYPASS_LIST.join(', ')}`,
      };
    }
    case 'direct':
      return {
        active: false,
        statusText: 'Direct',
        detail: 'Browser is explicitly using direct connections with no proxy.',
      };
    case 'auto_detect':
      return {
        active: false,
        statusText: 'Auto Detect',
        detail: 'Browser is auto-detecting proxy settings.',
      };
    case 'pac_script':
      return {
        active: false,
        statusText: 'PAC Script',
        detail: 'Browser is using a PAC script for proxy resolution.',
      };
    case 'system':
    default:
      return {
        active: false,
        statusText: 'Browser Default',
        detail: 'Extension proxy override disabled. Browser follows its default network settings.',
      };
  }
}

function buildChromeProxyConfig(settings) {
  const host = normalizeProxyHost(settings.host);
  const port = normalizeProxyPort(settings.port);
  if (!host) {
    throw new Error('Proxy host is required.');
  }
  if (!port) {
    throw new Error('Proxy port is required.');
  }

  return {
    mode: 'fixed_servers',
    rules: {
      singleProxy: {
        scheme: normalizeProxyScheme(settings.scheme),
        host,
        port,
      },
      bypassList: normalizeBypassList(settings.bypassList),
    },
  };
}

function getChromeProxyConfig() {
  return new Promise((resolve) => {
    chrome.proxy.settings.get({}, resolve);
  });
}

function setChromeProxyConfig(value) {
  return new Promise((resolve, reject) => {
    chrome.proxy.settings.set({ value, scope: 'regular' }, () => {
      const err = chrome.runtime.lastError;
      if (err) {
        reject(new Error(err.message));
      } else {
        resolve();
      }
    });
  });
}

function clearChromeProxyConfig() {
  return new Promise((resolve, reject) => {
    chrome.proxy.settings.clear({ scope: 'regular' }, () => {
      const err = chrome.runtime.lastError;
      if (err) {
        reject(new Error(err.message));
      } else {
        resolve();
      }
    });
  });
}

async function buildProxyState() {
  const [settings, activeSettings, runtime, proxyConfig, sessionAuth, templateAuth, persistentAuth] = await Promise.all([
    getStoredProxySettings(),
    getActiveProxySettings(),
    getProxyRuntime(),
    getChromeProxyConfig(),
    getProxySessionAuth(),
    getProxyTemplateAuth(),
    getPersistentProxyAuth(),
  ]);

  const browserMode = proxyConfig?.value?.mode || 'system';
  const actualProxy = proxyConfig?.value?.rules?.singleProxy || null;
  const modeInfo = describeBrowserProxyMode(browserMode, actualProxy);
  const effectiveSettings = activeSettings?.enabled ? activeSettings : settings;
  const authConfigured = hasMatchingProxySessionAuth(effectiveSettings, sessionAuth)
    || hasMatchingProxySessionAuth(settings, templateAuth)
    || (settings.rememberPassword && hasMatchingProxySessionAuth(settings, persistentAuth));

  return {
    settings: {
      ...settings,
      hasPassword: authConfigured,
      hasPersistentPassword: settings.rememberPassword && hasMatchingProxySessionAuth(settings, persistentAuth),
    },
    runtime: {
      ...runtime,
      activeProxyUsername: modeInfo.active ? (runtime.activeProxyUsername || activeSettings?.username || '') : '',
      active: modeInfo.active,
      statusText: modeInfo.statusText,
      detail: modeInfo.active ? (runtime.detail || modeInfo.detail) : modeInfo.detail,
      browserMode,
      levelOfControl: proxyConfig?.levelOfControl || 'unknown',
    },
  };
}

async function broadcastProxyState() {
  const state = await buildProxyState();
  chrome.runtime.sendMessage({
    type: 'PROXY_STATE_UPDATED',
    payload: state,
  }).catch(() => {});
  return state;
}

async function activateProxyOverride(settings, options = {}) {
  const currentSessionAuth = await getProxySessionAuth();
  const next = normalizeProxySettings({ ...(settings || {}), enabled: true }, { ...DEFAULT_PROXY_SETTINGS, enabled: true });
  const now = Date.now();

  await setChromeProxyConfig(buildChromeProxyConfig(next));
  await saveActiveProxySettings(next);

  if (Object.prototype.hasOwnProperty.call(options, 'password')) {
    await saveProxySessionAuth(next, options.password);
  } else if (!hasMatchingProxySessionAuth(next, currentSessionAuth)) {
    await saveProxySessionAuth(next, '');
  }

  await saveProxyRuntime({
    active: true,
    statusText: formatProxyStatusText(next),
    detail: options.detail || `Manual proxy active. Localhost bypassed: ${DEFAULT_PROXY_BYPASS_LIST.join(', ')}`,
    updatedAt: now,
    lastError: '',
    lastErrorAt: null,
    lastProxyError: '',
    lastProxyErrorAt: null,
    activeProxyUsername: next.username || '',
    ...(options.runtimeUpdates || {}),
  });

  if (options.logMessage) {
    await addLog(options.logMessage, options.logLevel || 'info');
  }

  return broadcastProxyState();
}

async function applyProxySettings(updates = {}, options = {}) {
  const persist = options.persist !== false;
  const logChange = options.log !== false;
  const current = await getStoredProxySettings();
  const [currentTemplateAuth, currentPersistentAuth] = await Promise.all([
    getProxyTemplateAuth(),
    getPersistentProxyAuth(),
  ]);
  const passwordProvided = Object.prototype.hasOwnProperty.call(updates, 'password');
  const next = normalizeProxySettings({ ...current, ...updates, enabled: true }, current);

  if (persist) {
    await saveStoredProxySettings(next);
  }

  if (passwordProvided) {
    await saveProxyTemplateAuth(next, updates.password);
    if (next.rememberPassword) {
      await savePersistentProxyAuth(next, updates.password);
    } else {
      await savePersistentProxyAuth(next, '');
    }
  } else if (!hasMatchingProxySessionAuth(next, currentTemplateAuth)) {
    await saveProxyTemplateAuth(next, '');
  }
  if (!next.rememberPassword) {
    await savePersistentProxyAuth(next, '');
  }

  const activationOptions = {
    detail: `Manual proxy active. Localhost bypassed: ${DEFAULT_PROXY_BYPASS_LIST.join(', ')}`,
    runtimeUpdates: {
      publicIp: 'Unknown',
      publicLoc: '',
      publicPlace: '',
      ipSource: '',
      responseTimeMs: null,
      activeSessionId: '',
      lastPrepareAttempts: 0,
      lastPrepareForcedReuse: false,
    },
  };
  if (passwordProvided) {
    activationOptions.password = updates.password;
  } else if (hasMatchingProxySessionAuth(next, currentTemplateAuth)) {
    activationOptions.password = currentTemplateAuth.password;
  } else if (next.rememberPassword && hasMatchingProxySessionAuth(next, currentPersistentAuth)) {
    activationOptions.password = currentPersistentAuth.password;
  }
  if (logChange) {
    activationOptions.logMessage = `Proxy enabled: ${formatProxyStatusText(next)}`;
  }

  await setState({ registrationProxyPrepared: false });
  return activateProxyOverride(next, activationOptions);
}

async function disableProxyOverride(options = {}) {
  const persist = options.persist !== false;
  const logChange = options.log !== false;
  const current = await getStoredProxySettings();

  await clearChromeProxyConfig();
  await clearActiveProxySettings();
  await saveProxySessionAuth(current, '');

  if (persist) {
    await chrome.storage.local.set({
      [PROXY_SETTINGS_KEY]: {
        ...current,
        enabled: false,
      },
    });
  }

  await saveProxyRuntime({
    active: false,
    statusText: 'Browser Default',
    detail: 'Extension proxy override cleared. Browser follows its default network settings.',
    ...ProxyHealth.getClearedProxyProbeState(),
    updatedAt: Date.now(),
    lastError: '',
    lastErrorAt: null,
    lastProxyError: '',
    lastProxyErrorAt: null,
    activeSessionId: '',
    activeProxyUsername: '',
    lastPrepareAttempts: 0,
    lastPrepareForcedReuse: false,
  });

  if (logChange) {
    await addLog('Proxy override cleared', 'info');
  }

  await setState({ registrationProxyPrepared: false });
  return broadcastProxyState();
}

async function clearActiveProxyOverrideForFailure(errorMessage, options = {}) {
  const [activeSettings, storedSettings, runtime] = await Promise.all([
    getActiveProxySettings(),
    getStoredProxySettings(),
    getProxyRuntime(),
  ]);
  const authSettings = activeSettings?.enabled ? activeSettings : storedSettings;
  const now = Date.now();
  const normalizedError = String(errorMessage || '').trim();
  const normalizedLastProxyError = String(options.lastProxyError || normalizedError).trim();

  await clearChromeProxyConfig();
  await clearActiveProxySettings();
  await saveProxySessionAuth(authSettings || DEFAULT_PROXY_SETTINGS, '');
  await saveProxyRuntime({
    active: false,
    statusText: 'Browser Default',
    detail: options.detail || 'Extension proxy override cleared after proxy failure. Browser follows its default network settings.',
    ...ProxyHealth.getClearedProxyProbeState(),
    updatedAt: now,
    lastError: normalizedError,
    lastErrorAt: normalizedError ? now : null,
    lastProxyError: normalizedLastProxyError,
    lastProxyErrorAt: normalizedLastProxyError ? now : null,
    activeSessionId: '',
    activeProxyUsername: '',
    lastPrepareAttempts: Number(options.lastPrepareAttempts || 0),
    lastPrepareForcedReuse: Boolean(options.lastPrepareForcedReuse),
    lastRegistrationPublicIp: String(options.lastRegistrationPublicIp || runtime.lastRegistrationPublicIp || '').trim(),
  });
  await setState({ registrationProxyPrepared: false });
  return broadcastProxyState();
}

async function fetchWithTimeout(url, timeoutMs) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, {
      cache: 'no-store',
      signal: controller.signal,
    });
  } finally {
    clearTimeout(timer);
  }
}

function parseCloudflareTrace(text) {
  const result = {};
  for (const line of String(text || '').split('\n')) {
    const idx = line.indexOf('=');
    if (idx <= 0) continue;
    const key = line.slice(0, idx).trim();
    const value = line.slice(idx + 1).trim();
    if (key) result[key] = value;
  }
  return result;
}

async function probePublicIp(timeoutMs = 8000, options = {}) {
  const logProbe = options.log !== false;
  const probes = [
    {
      name: 'cloudflare_trace',
      url: 'https://cloudflare.com/cdn-cgi/trace',
      parse: async (response) => {
        const data = parseCloudflareTrace(await response.text());
        return {
          ip: String(data.ip || '').trim(),
          loc: String(data.loc || '').trim(),
          place: '',
        };
      },
    },
    {
      name: 'ipify',
      url: 'https://api.ipify.org?format=json',
      parse: async (response) => ({ ip: (await response.json()).ip, loc: '', place: '' }),
    },
    {
      name: 'ipify64',
      url: 'https://api64.ipify.org?format=json',
      parse: async (response) => ({ ip: (await response.json()).ip, loc: '', place: '' }),
    },
    {
      name: 'icanhazip',
      url: 'https://ipv4.icanhazip.com',
      parse: async (response) => ({ ip: (await response.text()).trim(), loc: '', place: '' }),
    },
  ];
  const failures = [];

  for (const probe of probes) {
    const startedAt = Date.now();
    try {
      const response = await fetchWithTimeout(probe.url, timeoutMs);
      if (!response.ok) {
        throw new Error(`HTTP ${response.status}`);
      }
      const parsed = await probe.parse(response);
      const ip = String(parsed?.ip || '').trim();
      const loc = String(parsed?.loc || '').trim();
      const place = String(parsed?.place || '').trim();
      if (!ip) {
        throw new Error('empty response');
      }
      const result = {
        ip,
        loc,
        place,
        source: probe.name,
        responseTimeMs: Date.now() - startedAt,
        checkedAt: Date.now(),
      };
      await saveProxyRuntime({
        publicIp: result.ip,
        publicLoc: result.loc,
        publicPlace: result.place,
        ipSource: result.source,
        responseTimeMs: result.responseTimeMs,
        updatedAt: result.checkedAt,
        lastError: '',
        lastErrorAt: null,
        lastProxyError: '',
        lastProxyErrorAt: null,
      });
      if (logProbe) {
        const locationText = result.loc || result.place;
        await addLog(
          `Public IP probe: ${result.ip}${locationText ? ` (${locationText})` : ''} via ${probe.name} (${result.responseTimeMs}ms)`,
          'info'
        );
      }
      await broadcastProxyState();
      return result;
    } catch (err) {
      const message = err.name === 'AbortError'
        ? `timeout after ${timeoutMs}ms`
        : err.message;
      failures.push(`${probe.name}: ${message}`);
    }
  }

  const message = `Public IP probe failed (${failures.join('; ')})`;
  const now = Date.now();
  const currentRuntime = await getProxyRuntime();
  const stickyProxyError = ProxyHealth.shouldAbortProxyPreparation({
    ...currentRuntime,
    publicIp: 'Unknown',
  }, { now, maxAgeMs: 30000 })
    ? currentRuntime.lastProxyError
    : '';
  await saveProxyRuntime({
    ...ProxyHealth.getClearedProxyProbeState(),
    updatedAt: now,
    lastError: stickyProxyError || message,
    lastErrorAt: now,
  });
  if (logProbe) {
    await addLog(message, 'warn');
  }
  await broadcastProxyState();
  throw new Error(message);
}

function buildRegistrationProxyDetail(sessionId) {
  if (sessionId) {
    return `Registration proxy active. Sticky session: ${sessionId}. Localhost bypassed: ${DEFAULT_PROXY_BYPASS_LIST.join(', ')}`;
  }
  return `Registration proxy active. Localhost bypassed: ${DEFAULT_PROXY_BYPASS_LIST.join(', ')}`;
}

async function prepareRegistrationProxyWithIpCheck(maxAttempts = 4) {
  const [baseSettings, activeAuth, runtime] = await Promise.all([
    getStoredProxySettings(),
    getProxySessionAuth(),
    getProxyRuntime(),
  ]);
  const templatePassword = await getTemplateProxyPassword(baseSettings);

  if (!baseSettings.enabled || !baseSettings.host || !baseSettings.port) {
    await setState({ registrationProxyPrepared: false });
    return null;
  }

  let seedPassword = templatePassword;
  if (!seedPassword && hasMatchingProxyEndpoint(baseSettings, activeAuth)) {
    seedPassword = activeAuth.password;
  }

  if (baseSettings.username && !seedPassword) {
    throw new Error('Proxy password is not available. Re-enter it in the side panel, or enable Remember Pass before starting registration.');
  }

  let attempts = 0;
  let finalSettings = normalizeProxySettings(baseSettings, baseSettings);
  let finalPassword = seedPassword;
  let finalSessionId = '';
  let finalPublicIp = '';
  let forcedReuse = false;
  const previousIp = String(runtime.lastRegistrationPublicIp || '').trim();

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    attempts = attempt;

    let candidateSettings = normalizeProxySettings(baseSettings, baseSettings);
    let candidatePassword = seedPassword;
    let sessionId = '';

    if (ProxyRuntime?.prepareRuntimeProxyConfig) {
      const prepared = ProxyRuntime.prepareRuntimeProxyConfig({
        host: baseSettings.host,
        username: baseSettings.username,
        password: seedPassword,
      });
      if (prepared?.rewritten) {
        sessionId = prepared.sessionId || '';
        candidateSettings = normalizeProxySettings({
          ...baseSettings,
          username: prepared.username,
        }, baseSettings);
        candidatePassword = prepared.password;
      }
    }

    const activationOptions = {
      detail: buildRegistrationProxyDetail(sessionId),
      runtimeUpdates: {
        publicIp: 'Unknown',
        publicLoc: '',
        publicPlace: '',
        ipSource: '',
        responseTimeMs: null,
        activeSessionId: sessionId,
        lastPrepareAttempts: attempt,
        lastPrepareForcedReuse: false,
      },
    };
    if (candidatePassword) {
      activationOptions.password = candidatePassword;
    }
    await activateProxyOverride(candidateSettings, activationOptions);

    let publicIp = '';
    try {
      const probe = await probePublicIp(8000, { log: false });
      publicIp = String(probe?.ip || '').trim();
    } catch (_) {
      publicIp = '';
    }

    const attemptParts = [`[系统] 代理准备第 ${attempt}/${maxAttempts} 次`];
    if (sessionId) {
      attemptParts.push(`session=${sessionId}`);
    }
    attemptParts.push(`出口IP=${publicIp || '未知'}`);
    await addLog(attemptParts.join('，'), 'info');

    const sameAsPrevious = Boolean(publicIp && previousIp && publicIp === previousIp);
    const canRetry = Boolean(sessionId) && attempt < maxAttempts;
    const shouldRetryUnknownIp = Boolean(!publicIp && sessionId && attempt < maxAttempts);

    finalSettings = candidateSettings;
    finalPassword = candidatePassword;
    finalSessionId = sessionId;
    finalPublicIp = publicIp;
    forcedReuse = sameAsPrevious;

    if (sameAsPrevious && canRetry) {
      await addLog(`[警告] 当前出口 IP 与上一轮相同 (${publicIp})，继续切换新 session 重试`, 'warn');
      continue;
    }
    if (shouldRetryUnknownIp) {
      await addLog('[警告] 未能解析当前出口 IP，继续切换新 session 重试', 'warn');
      continue;
    }
    break;
  }

  const runtimeAfterPrepare = await getProxyRuntime();
  if (!finalPublicIp && ProxyHealth.shouldAbortProxyPreparation(runtimeAfterPrepare, { maxAgeMs: 30000, includeProbeFailures: true })) {
    const proxyError = ProxyHealth.normalizeProxyError(runtimeAfterPrepare.lastProxyError || runtimeAfterPrepare.lastError);
    const message = ProxyHealth.isPublicIpProbeFailure(proxyError)
      ? `Registration proxy failed the exit-IP health check (${proxyError}).`
      : `Registration proxy is unreachable (${proxyError || 'Unknown proxy error'}). Fix proxy host/port/auth or switch proxy before retrying.`;
    await clearActiveProxyOverrideForFailure(proxyError || message, {
      detail: 'Extension proxy override cleared after proxy prepare failed. Browser follows its default network settings.',
      lastProxyError: proxyError || message,
      lastPrepareAttempts: attempts,
      lastPrepareForcedReuse: forcedReuse,
      lastRegistrationPublicIp: previousIp,
    });
    await addLog(`[错误] ${message}`, 'error');
    await addLog('[系统] 已清除当前浏览器代理覆盖，避免继续使用故障代理', 'warn');
    throw new Error(message);
  }

  await saveProxyRuntime({
    active: true,
    statusText: formatProxyStatusText(finalSettings),
    detail: buildRegistrationProxyDetail(finalSessionId),
    updatedAt: Date.now(),
    lastError: '',
    lastErrorAt: null,
    lastProxyError: '',
    lastProxyErrorAt: null,
    activeSessionId: finalSessionId,
    activeProxyUsername: finalSettings.username || '',
    lastPrepareAttempts: attempts,
    lastPrepareForcedReuse: forcedReuse,
    lastRegistrationPublicIp: finalPublicIp || previousIp,
  });
  await broadcastProxyState();

  if (finalSessionId) {
    await addLog(`[系统] IPRoyal 粘性代理已切换新会话: ${finalSessionId}`, 'info');
  }
  if (finalPublicIp) {
    await addLog(`[系统] 当前真实出口 IP: ${finalPublicIp}`, 'info');
  } else {
    await addLog('[警告] 未能解析当前真实出口 IP，将继续使用当前代理', 'warn');
  }
  if (attempts > 1) {
    await addLog(`[系统] 为避免复用上一轮 IP，代理会话已重试 ${attempts} 次`, 'info');
  }
  if (forcedReuse && finalPublicIp) {
    await addLog(`[警告] 多次切换后仍复用上一轮出口 IP: ${finalPublicIp}`, 'warn');
  }

  await setState({ registrationProxyPrepared: true });
  return {
    settings: finalSettings,
    password: finalPassword,
    sessionId: finalSessionId,
    publicIp: finalPublicIp,
    attempts,
    forcedReuse,
  };
}

async function ensureRegistrationProxyPrepared(state) {
  if (state.registrationProxyPrepared) {
    return state;
  }

  const settings = await getStoredProxySettings();
  if (!settings.enabled || !settings.host || !settings.port) {
    return state;
  }

  await addLog('Step 1: Preparing registration proxy and checking exit IP...');
  await prepareRegistrationProxyWithIpCheck();
  return await getState();
}

async function initializeProxyOverride() {
  const [activeSettings, storedSettings, activeAuth, templateAuth, persistentAuth, runtime] = await Promise.all([
    getActiveProxySettings(),
    getStoredProxySettings(),
    getProxySessionAuth(),
    getProxyTemplateAuth(),
    getPersistentProxyAuth(),
    getProxyRuntime(),
  ]);

  const restoringActive = Boolean(activeSettings?.host && activeSettings?.port);
  const settings = restoringActive ? activeSettings : storedSettings;

  if (!settings.enabled || !settings.host || !settings.port) {
    return;
  }

  try {
    const activationOptions = {
      detail: restoringActive
        ? (runtime.detail || buildRegistrationProxyDetail(runtime.activeSessionId))
        : `Manual proxy active. Localhost bypassed: ${DEFAULT_PROXY_BYPASS_LIST.join(', ')}`,
      runtimeUpdates: restoringActive
        ? {
          activeSessionId: runtime.activeSessionId || '',
          activeProxyUsername: settings.username || '',
        }
        : {},
    };
    if (hasMatchingProxySessionAuth(settings, activeAuth)) {
      activationOptions.password = activeAuth.password;
    } else if (hasMatchingProxySessionAuth(settings, templateAuth)) {
      activationOptions.password = templateAuth.password;
    } else if (settings.rememberPassword && hasMatchingProxySessionAuth(settings, persistentAuth)) {
      activationOptions.password = persistentAuth.password;
    }
    await activateProxyOverride(settings, activationOptions);
  } catch (err) {
    await saveProxyRuntime({
      active: false,
      statusText: 'Proxy error',
      detail: 'Saved proxy settings could not be restored automatically.',
      updatedAt: Date.now(),
      lastError: err.message,
    });
    await broadcastProxyState();
  }
}

chrome.webRequest.onAuthRequired.addListener(
  (details, callback) => {
    (async () => {
      try {
        if (!details.isProxy) {
          callback({});
          return;
        }

        const settings = await getEffectiveProxySettings();
        const sessionAuth = await getProxySessionAuth();
        if (!settings.enabled || !settings.username || !hasMatchingProxySessionAuth(settings, sessionAuth)) {
          callback({});
          return;
        }

        const expectedHost = normalizeProxyHost(settings.host);
        const expectedPort = normalizeProxyPort(settings.port);
        const challengerHost = normalizeProxyHost(details.challenger?.host);
        const challengerPort = details.challenger?.port ? normalizeProxyPort(details.challenger.port) : null;

        if (expectedHost && challengerHost && expectedHost !== challengerHost) {
          callback({});
          return;
        }
        if (expectedPort && challengerPort && expectedPort !== challengerPort) {
          callback({});
          return;
        }

        const attempts = proxyAuthAttempts.get(details.requestId) || 0;
        if (attempts >= 1) {
          callback({});
          return;
        }

        proxyAuthAttempts.set(details.requestId, attempts + 1);
        callback({
          authCredentials: {
            username: settings.username,
            password: sessionAuth.password,
          },
        });
      } catch (err) {
        saveProxyRuntime({
          updatedAt: Date.now(),
          lastError: `Proxy auth handler error: ${err.message}`,
        }).catch(() => {});
        callback({});
      }
    })();
  },
  { urls: ['<all_urls>'] },
  ['asyncBlocking']
);

chrome.webRequest.onCompleted.addListener(
  ({ requestId }) => proxyAuthAttempts.delete(requestId),
  { urls: ['<all_urls>'] }
);

chrome.webRequest.onErrorOccurred.addListener(
  ({ requestId }) => proxyAuthAttempts.delete(requestId),
  { urls: ['<all_urls>'] }
);

if (chrome.proxy?.onProxyError) {
  chrome.proxy.onProxyError.addListener((details) => {
    if (proxyErrorRecoveryInFlight) {
      return;
    }
    const message = [details.error, details.details].filter(Boolean).join(': ') || 'Unknown proxy error';
    const now = Date.now();
    (async () => {
      const [state, runtime] = await Promise.all([getState(), getProxyRuntime()]);
      await saveProxyRuntime({
        ...runtime,
        ...ProxyHealth.getClearedProxyProbeState(),
        updatedAt: now,
        lastError: message,
        lastErrorAt: now,
        lastProxyError: message,
        lastProxyErrorAt: now,
      });
      await setState({ registrationProxyPrepared: false });
      await addLog(`Proxy error: ${message}`, 'warn');
      await broadcastProxyState();

      proxyErrorRecoveryInFlight = true;
      try {
        const probe = await probePublicIp(4000, { log: false });
        if (state.registrationProxyPrepared) {
          await setState({ registrationProxyPrepared: true });
        }
        const locationText = probe.loc || probe.place;
        await addLog(
          `Proxy error self-check recovered: ${probe.ip}${locationText ? ` (${locationText})` : ''}`,
          'info'
        );
      } catch (_) {
        // Keep the failed proxy state visible until the operator reapplies or clears it.
      } finally {
        proxyErrorRecoveryInFlight = false;
      }
    })().catch(() => {});
  });
}

/**
 * Generate a random password: 14 chars, mix of uppercase, lowercase, digits, symbols.
 */
function generatePassword() {
  const upper = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
  const lower = 'abcdefghjkmnpqrstuvwxyz';
  const digits = '23456789';
  const symbols = '!@#$%&*?';
  const all = upper + lower + digits + symbols;

  // Ensure at least one of each type
  let pw = '';
  pw += upper[Math.floor(Math.random() * upper.length)];
  pw += lower[Math.floor(Math.random() * lower.length)];
  pw += digits[Math.floor(Math.random() * digits.length)];
  pw += symbols[Math.floor(Math.random() * symbols.length)];

  // Fill remaining 10 chars
  for (let i = 0; i < 10; i++) {
    pw += all[Math.floor(Math.random() * all.length)];
  }

  // Shuffle
  return pw.split('').sort(() => Math.random() - 0.5).join('');
}

// ============================================================
// Tab Registry
// ============================================================

async function getTabRegistry() {
  const state = await getState();
  return state.tabRegistry || {};
}

async function registerTab(source, tabId) {
  const registry = await getTabRegistry();
  registry[source] = { tabId, ready: true };
  await setState({ tabRegistry: registry });
  console.log(LOG_PREFIX, `Tab registered: ${source} -> ${tabId}`);
}

async function setTabReadyState(source, ready) {
  const registry = await getTabRegistry();
  if (!registry[source]) return;
  registry[source] = {
    ...registry[source],
    ready: Boolean(ready),
  };
  await setState({ tabRegistry: registry });
}

async function isTabAlive(source) {
  const registry = await getTabRegistry();
  const entry = registry[source];
  if (!entry) return false;
  try {
    await chrome.tabs.get(entry.tabId);
    return true;
  } catch {
    // Tab no longer exists — clean up registry
    registry[source] = null;
    await setState({ tabRegistry: registry });
    return false;
  }
}

async function getTabId(source) {
  const registry = await getTabRegistry();
  return registry[source]?.tabId || null;
}

/**
 * Activate a tab AND focus its parent window to the foreground.
 */
async function focusTab(tabId) {
  const tab = await chrome.tabs.update(tabId, { active: true });
  if (tab.windowId) {
    await chrome.windows.update(tab.windowId, { focused: true });
  }
}

// ============================================================
// Command Queue (for content scripts not yet ready)
// ============================================================

const pendingCommands = new Map(); // source -> { message, resolve, reject, timer }

function queueCommand(source, message, timeout = 15000) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      pendingCommands.delete(source);
      const err = `Content script on ${source} did not respond in ${timeout / 1000}s. Try refreshing the tab and retry.`;
      console.error(LOG_PREFIX, err);
      reject(new Error(err));
    }, timeout);
    pendingCommands.set(source, { message, resolve, reject, timer });
    console.log(LOG_PREFIX, `Command queued for ${source} (waiting for ready)`);
  });
}

function flushCommand(source, tabId) {
  const pending = pendingCommands.get(source);
  if (pending) {
    clearTimeout(pending.timer);
    pendingCommands.delete(source);
    chrome.tabs.sendMessage(tabId, pending.message).then(pending.resolve).catch(pending.reject);
    console.log(LOG_PREFIX, `Flushed queued command to ${source} (tab ${tabId})`);
  }
}

// ============================================================
// Wait for content script READY signal (used after page navigation)
// ============================================================

const readyWaiters = new Map(); // source -> { resolve, timer }

function waitForContentScriptReady(source, timeoutMs = 20000) {
  // If already ready, resolve immediately
  return new Promise(async (resolve, reject) => {
    const registry = await getTabRegistry();
    if (registry[source]?.ready) {
      resolve();
      return;
    }

    const timer = setTimeout(() => {
      readyWaiters.delete(source);
      reject(new Error(`Content script on ${source} did not become ready within ${timeoutMs / 1000}s`));
    }, timeoutMs);

    readyWaiters.set(source, {
      resolve: () => { clearTimeout(timer); readyWaiters.delete(source); resolve(); },
    });
  });
}

function notifyContentScriptReady(source) {
  const waiter = readyWaiters.get(source);
  if (waiter) waiter.resolve();
}

// ============================================================
// Reuse or create tab
// ============================================================

async function reuseOrCreateTab(source, url, options = {}) {
  const alive = await isTabAlive(source);
  if (alive) {
    const tabId = await getTabId(source);

    // Mark as not ready BEFORE navigating — so READY signal from new page is captured correctly
    const registry = await getTabRegistry();
    if (registry[source]) registry[source].ready = false;
    await setState({ tabRegistry: registry });

    // Navigate existing tab to new URL
    await chrome.tabs.update(tabId, { url, active: true });
    console.log(LOG_PREFIX, `Reused tab ${source} (${tabId}), navigated to ${url.slice(0, 60)}`);

    // Wait for page load complete (with 30s timeout)
    await new Promise((resolve) => {
      const timer = setTimeout(() => { chrome.tabs.onUpdated.removeListener(listener); resolve(); }, 30000);
      const listener = (tid, info) => {
        if (tid === tabId && info.status === 'complete') {
          chrome.tabs.onUpdated.removeListener(listener);
          clearTimeout(timer);
          resolve();
        }
      };
      chrome.tabs.onUpdated.addListener(listener);
    });

    // If dynamic injection needed (VPS panel), re-inject after navigation
    if (options.inject) {
      await chrome.scripting.executeScript({
        target: { tabId },
        files: options.inject,
      });
    }

    // Wait a bit for content script to inject and send READY
    await new Promise(r => setTimeout(r, 500));

    return tabId;
  }

  // Create new tab
  const tab = await chrome.tabs.create({ url, active: true });
  console.log(LOG_PREFIX, `Created new tab ${source} (${tab.id})`);

  // If dynamic injection needed (VPS panel), inject scripts after load
  if (options.inject) {
    await new Promise((resolve) => {
      const timer = setTimeout(() => { chrome.tabs.onUpdated.removeListener(listener); resolve(); }, 30000);
      const listener = (tabId, info) => {
        if (tabId === tab.id && info.status === 'complete') {
          chrome.tabs.onUpdated.removeListener(listener);
          clearTimeout(timer);
          resolve();
        }
      };
      chrome.tabs.onUpdated.addListener(listener);
    });
    await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      files: options.inject,
    });
  }

  return tab.id;
}

// ============================================================
// Incognito Window Management
// ============================================================

async function createIncognitoTab(source, url) {
  // Check if extension is allowed in incognito mode
  const allowed = await chrome.extension.isAllowedIncognitoAccess();
  if (!allowed) {
    throw new Error('Extension not allowed in incognito mode. Please enable it in chrome://extensions → Details → "Allow in Incognito".');
  }

  // Close existing incognito window if any
  await closeIncognitoWindow();

  // Create new incognito window
  const win = await chrome.windows.create({ url, incognito: true });
  const tab = win.tabs[0];

  await setState({ incognitoWindowId: win.id });

  // Register the tab under the given source
  const registry = await getTabRegistry();
  registry[source] = { tabId: tab.id, ready: false };
  await setState({ tabRegistry: registry });

  console.log(LOG_PREFIX, `Created incognito window ${win.id}, tab ${source} (${tab.id})`);

  // Wait for page load
  await new Promise((resolve) => {
    const timer = setTimeout(() => { chrome.tabs.onUpdated.removeListener(listener); resolve(); }, 30000);
    const listener = (tabId, info) => {
      if (tabId === tab.id && info.status === 'complete') {
        chrome.tabs.onUpdated.removeListener(listener);
        clearTimeout(timer);
        resolve();
      }
    };
    chrome.tabs.onUpdated.addListener(listener);
  });

  await new Promise(r => setTimeout(r, 500));
  return tab.id;
}

async function closeIncognitoWindow() {
  const state = await getState();
  if (state.incognitoWindowId) {
    try {
      await chrome.windows.remove(state.incognitoWindowId);
      console.log(LOG_PREFIX, `Closed incognito window ${state.incognitoWindowId}`);
    } catch {
      // Window already closed — ignore
    }
    await setState({ incognitoWindowId: null });
  }
}

/**
 * Close all tabs in the tab registry (except mail tabs which preserve login session).
 * @param {Object} options
 * @param {boolean} options.keepMail - If true, keep mail tabs open (default false)
 */
async function closeAllRegisteredTabs(options = {}) {
  const { keepMail = false } = options;
  const registry = await getTabRegistry();
  for (const [source, entry] of Object.entries(registry)) {
    if (!entry || !entry.tabId) continue;
    if (keepMail && (source === 'mail-163' || source === 'qq-mail')) continue;
    try {
      await chrome.tabs.remove(entry.tabId);
      console.log(LOG_PREFIX, `Closed tab: ${source} (${entry.tabId})`);
    } catch {
      // Tab already closed
    }
  }
  // Clear registry (keep mail entries if requested)
  if (keepMail) {
    const mailSources = ['mail-163', 'qq-mail'];
    const newRegistry = {};
    for (const src of mailSources) {
      if (registry[src]) newRegistry[src] = registry[src];
    }
    await setState({ tabRegistry: newRegistry });
  } else {
    await setState({ tabRegistry: {} });
  }
}

/**
 * Activate a tab and bring its window to the foreground.
 */
async function focusTab(tabId) {
  const tab = await chrome.tabs.update(tabId, { active: true });
  if (tab.windowId) {
    await chrome.windows.update(tab.windowId, { focused: true });
  }
}

// ============================================================
// Send command to content script (with readiness check)
// ============================================================

async function sendToContentScript(source, message) {
  const registry = await getTabRegistry();
  const entry = registry[source];

  if (!entry || !entry.ready) {
    console.log(LOG_PREFIX, `${source} not ready, queuing command`);
    return queueCommand(source, message);
  }

  // Verify tab is still alive
  const alive = await isTabAlive(source);
  if (!alive) {
    // Tab was closed — queue the command, it will be sent when tab is reopened
    console.log(LOG_PREFIX, `${source} tab was closed, queuing command`);
    return queueCommand(source, message);
  }

  console.log(LOG_PREFIX, `Sending to ${source} (tab ${entry.tabId}):`, message.type);
  try {
    return await chrome.tabs.sendMessage(entry.tabId, message);
  } catch (err) {
    if (isClosedMessageChannelError(err)) {
      await setTabReadyState(source, false);
    }
    throw err;
  }
}

function isClosedMessageChannelError(err) {
  if (MessageChannelUtils?.isClosedMessageChannelError) {
    return MessageChannelUtils.isClosedMessageChannelError(err);
  }
  const message = String(err?.message || err || '');
  return message.includes('message channel closed before a response was received')
    || message.includes('message port closed before a response was received')
    || message.includes('Receiving end does not exist');
}

// ============================================================
// Logging
// ============================================================

async function forwardLogToLocalSink(entry) {
  try {
    await fetch(LOCAL_LOG_SINK_URL, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(entry),
      cache: 'no-store',
    });
  } catch (err) {
    const now = Date.now();
    if (now - lastLocalLogSinkWarningAt > 30000) {
      lastLocalLogSinkWarningAt = now;
      console.warn(LOG_PREFIX, 'Local log sink unavailable:', err?.message || err);
    }
  }
}

async function waitForFreshContentScriptReady(source, timeoutMs = 20000) {
  await setTabReadyState(source, false);
  await waitForContentScriptReady(source, timeoutMs);
}

async function addLog(message, level = 'info') {
  const state = await getState();
  const logs = state.logs || [];
  const entry = { message, level, timestamp: Date.now() };
  logs.push(entry);
  // Keep last 500 logs
  if (logs.length > 500) logs.splice(0, logs.length - 500);
  await setState({ logs });
  // Broadcast to side panel
  chrome.runtime.sendMessage({ type: 'LOG_ENTRY', payload: entry }).catch(() => {});
  forwardLogToLocalSink(entry);
}

// ============================================================
// Step Status Management
// ============================================================

async function setStepStatus(step, status) {
  const state = await getState();
  const statuses = { ...state.stepStatuses };
  statuses[step] = status;
  await setState({ stepStatuses: statuses, currentStep: step });
  // Broadcast to side panel
  chrome.runtime.sendMessage({
    type: 'STEP_STATUS_CHANGED',
    payload: { step, status },
  }).catch(() => {});
}

// ============================================================
// Message Handler (central router)
// ============================================================

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  console.log(LOG_PREFIX, `Received: ${message.type} from ${message.source || 'sidepanel'}`, message);

  handleMessage(message, sender).then(response => {
    sendResponse(response);
  }).catch(err => {
    console.error(LOG_PREFIX, 'Handler error:', err);
    sendResponse({ error: err.message });
  });

  return true; // async response
});

async function handleMessage(message, sender) {
  switch (message.type) {
    case 'CONTENT_SCRIPT_READY': {
      const tabId = sender.tab?.id;
      if (tabId && message.source) {
        await registerTab(message.source, tabId);
        flushCommand(message.source, tabId);
        notifyContentScriptReady(message.source);
        await addLog(`Content script ready: ${message.source} (tab ${tabId})`);
      }
      return { ok: true };
    }

    case 'LOG': {
      const { message: msg, level } = message.payload;
      await addLog(`[${message.source}] ${msg}`, level);
      return { ok: true };
    }

    case 'STEP_COMPLETE': {
      await setStepStatus(message.step, 'completed');
      await addLog(`Step ${message.step} completed`, 'ok');
      await handleStepData(message.step, message.payload);
      notifyStepComplete(message.step, message.payload);
      return { ok: true };
    }

    case 'STEP_ERROR': {
      await setStepStatus(message.step, 'failed');
      await addLog(`Step ${message.step} failed: ${message.error}`, 'error');
      notifyStepError(message.step, message.error);
      return { ok: true };
    }

    case 'GET_STATE': {
      return await getState();
    }

    case 'RESET': {
      await resetState();
      await addLog('Flow reset', 'info');
      return { ok: true };
    }

    case 'EXECUTE_STEP': {
      const step = message.payload.step;
      // Save email if provided (from side panel step 3)
      if (message.payload.email) {
        await persistMailInput(message.payload.email);
      }
      await executeStep(step);
      return { ok: true };
    }

    case 'AUTO_RUN': {
      const totalRuns = message.payload?.totalRuns || 1;
      autoRunLoop(totalRuns);  // fire-and-forget
      return { ok: true };
    }

    case 'RESUME_AUTO_RUN': {
      if (message.payload.email) {
        await persistMailInput(message.payload.email);
      }
      resumeAutoRun();  // fire-and-forget
      return { ok: true };
    }

    case 'SAVE_SETTING': {
      const updates = {};
      if (message.payload.vpsUrl !== undefined) updates.vpsUrl = message.payload.vpsUrl;
      if (message.payload.mailProvider !== undefined) {
        updates.mailProvider = normalizeMailProvider(message.payload.mailProvider);
      }
      await setState(updates);
      if (updates.mailProvider) {
        await hydrateMailInputForProvider(updates.mailProvider);
      }
      return { ok: true };
    }

    // Side panel data updates
    case 'SAVE_EMAIL': {
      const result = await persistMailInput(message.payload.email);
      return { ok: true, ...result };
    }

    case 'GET_PROXY_STATE': {
      return await buildProxyState();
    }

    case 'APPLY_PROXY': {
      const state = await applyProxySettings(message.payload || {});
      return { ok: true, state };
    }

    case 'CLEAR_PROXY': {
      const state = await disableProxyOverride();
      return { ok: true, state };
    }

    case 'CHECK_PUBLIC_IP': {
      const probe = await probePublicIp();
      const state = await buildProxyState();
      return { ok: true, probe, state };
    }

    case 'GET_ACCOUNTS': {
      return { accounts: await getAccounts() };
    }

    case 'DELETE_ACCOUNT': {
      const accounts = await deleteAccount(message.payload.index);
      return { ok: true, accounts };
    }

    case 'CLEAR_ACCOUNTS': {
      await clearAccounts();
      return { ok: true };
    }

    case 'AUTO_RUN_ACTION': {
      handleFailureAction(message.payload.action);
      return { ok: true };
    }

    default:
      console.warn(LOG_PREFIX, `Unknown message type: ${message.type}`);
      return { error: `Unknown message type: ${message.type}` };
  }
}

// ============================================================
// Step Data Handlers
// ============================================================

async function handleStepData(step, payload) {
  switch (step) {
    case 1:
      if (payload.oauthUrl) {
        await setState({ oauthUrl: payload.oauthUrl });
        // Broadcast OAuth URL to side panel
        chrome.runtime.sendMessage({
          type: 'DATA_UPDATED',
          payload: { oauthUrl: payload.oauthUrl },
        }).catch(() => {});
      }
      break;
    case 3:
      if (payload.email) await setState({ email: payload.email });
      break;
    case 4:
      if (payload.emailTimestamp) await setState({ lastEmailTimestamp: payload.emailTimestamp });
      break;
    case 8:
      if (payload.localhostUrl) {
        await setState({ localhostUrl: payload.localhostUrl });
        await saveCompletedAccountIfNeeded();
        chrome.runtime.sendMessage({
          type: 'DATA_UPDATED',
          payload: { localhostUrl: payload.localhostUrl },
        }).catch(() => {});
      }
      break;
  }
}

// ============================================================
// Step Completion Waiting
// ============================================================

// Map of step -> { resolve, reject } for waiting on step completion
const stepWaiters = new Map();

function waitForStepComplete(step, timeoutMs = 120000) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      stepWaiters.delete(step);
      reject(new Error(`Step ${step} timed out after ${timeoutMs / 1000}s`));
    }, timeoutMs);

    stepWaiters.set(step, {
      resolve: (data) => { clearTimeout(timer); stepWaiters.delete(step); resolve(data); },
      reject: (err) => { clearTimeout(timer); stepWaiters.delete(step); reject(err); },
    });
  });
}

function notifyStepComplete(step, payload) {
  const waiter = stepWaiters.get(step);
  if (waiter) waiter.resolve(payload);
}

function notifyStepError(step, error) {
  const waiter = stepWaiters.get(step);
  if (waiter) waiter.reject(new Error(error));
}

// ============================================================
// Step Execution
// ============================================================

async function executeStep(step) {
  console.log(LOG_PREFIX, `Executing step ${step}`);
  await setStepStatus(step, 'running');
  await addLog(`Step ${step} started`);

  let state = await getState();

  if (step === 1) {
    state = await ensureRegistrationProxyPrepared(state);
    if (!state.flowStartTime) {
      const flowStartTime = Date.now();
      await setState({ flowStartTime });
      state = { ...state, flowStartTime };
    }
  }

  try {
    switch (step) {
      case 1: await executeStep1(state); break;
      case 2: await executeStep2(state); break;
      case 3: await executeStep3(state); break;
      case 4: await executeStep4(state); break;
      case 5: await executeStep5(state); break;
      case 6: await executeStep6(state); break;
      case 7: await executeStep7(state); break;
      case 8: await executeStep8(state); break;
      case 9: await executeStep9(state); break;
      default:
        throw new Error(`Unknown step: ${step}`);
    }
  } catch (err) {
    await setStepStatus(step, 'failed');
    await addLog(`Step ${step} failed: ${err.message}`, 'error');
    notifyStepError(step, err.message);
  }
}

/**
 * Execute a step and wait for it to complete before returning.
 * @param {number} step
 * @param {number} delayAfter - ms to wait after completion (for page transitions)
 */
async function executeStepAndWait(step, delayAfter = 2000) {
  const promise = waitForStepComplete(step, 120000);
  await executeStep(step);
  await promise;
  // Extra delay for page transitions / DOM updates
  if (delayAfter > 0) {
    await new Promise(r => setTimeout(r, delayAfter));
  }
}

// ============================================================
// Auto Run Flow
// ============================================================

let autoRunActive = false;
let autoRunCurrentRun = 0;
let autoRunTotalRuns = 1;

// Outer loop: runs the full flow N times
async function autoRunLoop(totalRuns) {
  if (autoRunActive) {
    await addLog('Auto run already in progress', 'warn');
    return;
  }

  autoRunActive = true;
  autoRunTotalRuns = totalRuns;
  await setState({ autoRunning: true });

  const initialState = await getState();
  if (isOutlookMailProvider(initialState.mailProvider) && totalRuns > 1) {
    await addLog('Outlook mode currently supports one mailbox per auto run. Use run count 1 or switch back to Duck mail.', 'error');
    chrome.runtime.sendMessage({
      type: 'AUTO_RUN_STATUS',
      payload: { phase: 'stopped', currentRun: 0, totalRuns },
    }).catch(() => {});
    autoRunActive = false;
    await setState({ autoRunning: false });
    return;
  }

  let completedRuns = 0;
  let stoppedEarly = false;

  for (let run = 1; run <= totalRuns; run++) {
    autoRunCurrentRun = run;

    // Close all tabs from previous run (keep mail tab to preserve login session)
    await closeAllRegisteredTabs({ keepMail: true });

    // Reset everything at the start of each run (keep VPS/mail settings)
    const prevState = await getState();
    const keepSettings = {
      vpsUrl: prevState.vpsUrl,
      mailProvider: normalizeMailProvider(prevState.mailProvider),
      autoRunning: true,
    };
    if (isOutlookMailProvider(prevState.mailProvider)) {
      keepSettings.mailInput = prevState.mailInput || '';
      keepSettings.outlookMailbox = prevState.outlookMailbox || null;
    }
    await resetState();
    await setState(keepSettings);
    // Tell side panel to reset all UI
    chrome.runtime.sendMessage({ type: 'AUTO_RUN_RESET' }).catch(() => {});
    await new Promise(r => setTimeout(r, 500));

    await addLog(`=== Auto Run ${run}/${totalRuns} — Phase 1: Get OAuth link & open signup ===`, 'info');
    const status = (phase) => ({ type: 'AUTO_RUN_STATUS', payload: { phase, currentRun: run, totalRuns } });

    chrome.runtime.sendMessage(status('running')).catch(() => {});

    const steps = [1, 2, 3, 4, 5, 6, 7, 8, 9];
    let stopped = false;

    for (const step of steps) {
      if (step === 3) {
        await addLog(`=== Run ${run}/${totalRuns} — Phase 2: Register, verify, login, complete ===`, 'info');
        chrome.runtime.sendMessage(status('running')).catch(() => {});
      }

      let stepDone = false;
      while (!stepDone) {
        try {
          await executeStepAndWait(step, 2500);
          stepDone = true;
        } catch (err) {
          await addLog(`Run ${run}/${totalRuns} Step ${step} failed: ${err.message}`, 'error');

          // Pause and wait for user action (5 min timeout -> auto stop)
          const action = await waitForFailureAction(step, err.message);

          if (action === 'retry') {
            await addLog(`Step ${step}: User chose to retry`, 'info');
            chrome.runtime.sendMessage(status('running')).catch(() => {});
            // loop continues, retry the step
          } else if (action === 'skip') {
            await addLog(`Step ${step}: User chose to skip`, 'warn');
            await setStepStatus(step, 'completed');
            chrome.runtime.sendMessage(status('running')).catch(() => {});
            stepDone = true;
          } else {
            // 'stop' or timeout
            await addLog(`Auto run stopped by user (or timeout)`, 'warn');
            chrome.runtime.sendMessage(status('stopped')).catch(() => {});
            stopped = true;
            stepDone = true;
          }
        }
      }

      if (stopped) break;
    }

    if (stopped) {
      stoppedEarly = true;
      break;
    }
    completedRuns = run;
    await addLog(`=== Run ${run}/${totalRuns} COMPLETE! ===`, 'ok');
  }

  if (!stoppedEarly && completedRuns >= autoRunTotalRuns) {
    await addLog(`=== All ${autoRunTotalRuns} runs completed successfully ===`, 'ok');
  } else {
    await addLog(`=== Stopped after ${completedRuns}/${autoRunTotalRuns} runs ===`, 'warn');
  }
  chrome.runtime.sendMessage({
    type: 'AUTO_RUN_STATUS',
    payload: { phase: stoppedEarly ? 'stopped' : 'complete', currentRun: completedRuns, totalRuns: autoRunTotalRuns },
  }).catch(() => {});
  autoRunActive = false;
  await setState({ autoRunning: false });
}

// Promise-based pause/resume mechanism
let resumeResolver = null;

function waitForResume() {
  return new Promise((resolve) => {
    resumeResolver = resolve;
  });
}

async function resumeAutoRun() {
  const state = await getState();
  if (!state.email) {
    const message = isOutlookMailProvider(state.mailProvider)
      ? 'Cannot resume: no Outlook mailbox configured. Paste the Outlook account string in Side Panel first.'
      : 'Cannot resume: no email address. Paste email in Side Panel first.';
    await addLog(message, 'error');
    return;
  }
  if (resumeResolver) {
    resumeResolver();
    resumeResolver = null;
  }
}

// Promise-based failure intervention mechanism
let failureActionResolver = null;

function waitForFailureAction(step, errorMsg, timeoutMs = 300000) {
  return new Promise((resolve) => {
    const timer = setTimeout(() => {
      failureActionResolver = null;
      resolve('stop');
    }, timeoutMs);

    failureActionResolver = (action) => {
      clearTimeout(timer);
      failureActionResolver = null;
      resolve(action);
    };

    // Notify side panel to show intervention UI
    chrome.runtime.sendMessage({
      type: 'AUTO_RUN_PAUSED',
      payload: { step, error: errorMsg, timeoutMs },
    }).catch(() => {});
  });
}

function handleFailureAction(action) {
  if (failureActionResolver) {
    failureActionResolver(action);
  }
}

// ============================================================
// Step 1: Get OAuth Link (via vps-panel.js)
// ============================================================

async function executeStep1(state) {
  if (!state.vpsUrl) {
    throw new Error('No VPS URL configured. Enter VPS address in Side Panel first.');
  }
  await addLog(`Step 1: Opening VPS panel...`);
  await reuseOrCreateTab('vps-panel', state.vpsUrl, { inject: ['content/utils.js', 'content/vps-panel.js'] });

  await sendToContentScript('vps-panel', {
    type: 'EXECUTE_STEP',
    step: 1,
    source: 'background',
    payload: {},
  });
}

// ============================================================
// Step 2: Open Signup Page (Background opens tab, signup-page.js clicks Register)
// ============================================================

async function executeStep2(state) {
  if (!state.oauthUrl) {
    throw new Error('No OAuth URL. Complete step 1 first.');
  }
  await addLog(`Step 2: Opening auth URL...`);
  await reuseOrCreateTab('signup-page', state.oauthUrl);
  await addLog('Step 2: Waiting for auth page content script...');
  await waitForContentScriptReady('signup-page', 25000);

  await sendToContentScript('signup-page', {
    type: 'EXECUTE_STEP',
    step: 2,
    source: 'background',
    payload: {},
  });
}

// ============================================================
// Duck Email Auto-Generation
// ============================================================

async function generateDuckEmailAddress() {
  const DDG_URL = 'https://duckduckgo.com/email/settings/autofill';

  await addLog('Step 3: Opening DuckDuckGo Email Protection page...');
  await reuseOrCreateTab('duck-email', DDG_URL);

  // Wait for content script to be ready (critical for 2nd+ run after tab was closed)
  await addLog('Step 3: Waiting for DDG page to load...');
  await waitForContentScriptReady('duck-email', 20000);

  // Send generate command and wait for response
  const result = await sendToContentScript('duck-email', {
    type: 'GENERATE_DUCK_EMAIL',
    source: 'background',
    payload: {},
  });

  if (result && result.error) {
    throw new Error(result.error);
  }

  if (!result || !result.email) {
    throw new Error('No email returned from DDG page');
  }

  // Close DDG tab — no longer needed after getting the address
  const duckTabId = await getTabId('duck-email');
  if (duckTabId) {
    try {
      await chrome.tabs.remove(duckTabId);
      const registry = await getTabRegistry();
      registry['duck-email'] = null;
      await setState({ tabRegistry: registry });
      await addLog('Step 3: Closed DDG settings tab');
    } catch (_) { /* tab may already be closed */ }
  }

  return result.email;
}

// ============================================================
// Step 3: Fill Email & Password (via signup-page.js)
// ============================================================

async function resolveRegistrationEmail(state) {
  if (isOutlookMailProvider(state.mailProvider)) {
    try {
      const mailbox = await getOutlookMailbox(state);
      await setState({ email: mailbox.email });
      await addLog(`Step 3: Using Outlook mailbox ${mailbox.email} as the registration email.`);
      return mailbox.email;
    } catch (err) {
      await addLog(`Step 3: ${err.message}`, 'warn');
      chrome.runtime.sendMessage({
        type: 'AUTO_RUN_STATUS',
        payload: { phase: 'waiting_email', fallback: true },
      }).catch(() => {});
      await waitForResume();
      const refreshedState = await getState();
      const mailbox = await getOutlookMailbox(refreshedState);
      await setState({ email: mailbox.email });
      await addLog(`Step 3: Using Outlook mailbox ${mailbox.email} as the registration email.`, 'ok');
      return mailbox.email;
    }
  }

  let email = state.email;
  if (email) {
    return email;
  }

  try {
    email = await generateDuckEmailAddress();
    await setState({ email, mailInput: email });
    chrome.runtime.sendMessage({
      type: 'DATA_UPDATED',
      payload: { email, mailInput: email },
    }).catch(() => {});
    await addLog(`Step 3: Auto-generated duck email: ${email}`, 'ok');
    return email;
  } catch (err) {
    await addLog(`Step 3: Duck email auto-generation failed: ${err.message}. Falling back to manual mode.`, 'warn');
    chrome.runtime.sendMessage({
      type: 'AUTO_RUN_STATUS',
      payload: { phase: 'waiting_email', fallback: true },
    }).catch(() => {});
    await waitForResume();
    const refreshedState = await getState();
    if (!refreshedState.email) {
      throw new Error('No email address. Paste email in Side Panel first.');
    }
    return refreshedState.email;
  }
}

async function executeStep3(state) {
  const maxReloadRecoveryAttempts = 5;
  const reloadReadyBaseTimeoutMs = 20000;
  const reloadRetryIncrementMs = 1000;
  const email = await resolveRegistrationEmail(state);

  // Phase 2: Fill signup form
  const password = state.password || generatePassword();
  if (!state.password) {
    await setState({ password });
  }

  await addLog(`Step 3: Filling email ${email}, password generated (${password.length} chars)`);
  const command = {
    type: 'EXECUTE_STEP',
    step: 3,
    source: 'background',
    payload: { email, password },
  };

  try {
    const result = await sendToContentScript('signup-page', command);
    if (result?.error) {
      throw new Error(result.error);
    }
  } catch (err) {
    if (!isClosedMessageChannelError(err)) {
      throw err;
    }

    let lastReloadError = err;
    for (let attempt = 1; attempt <= maxReloadRecoveryAttempts; attempt++) {
      const readyTimeoutMs = reloadReadyBaseTimeoutMs + ((attempt - 1) * reloadRetryIncrementMs);
      await addLog(`Step 3: Signup page reloaded during recovery. Waiting for the form to come back and retrying (${attempt}/${maxReloadRecoveryAttempts})...`, 'warn');
      await waitForFreshContentScriptReady('signup-page', readyTimeoutMs);
      try {
        const retryResult = await sendToContentScript('signup-page', command);
        if (retryResult?.error) {
          throw new Error(retryResult.error);
        }
        return;
      } catch (retryErr) {
        if (!isClosedMessageChannelError(retryErr)) {
          throw retryErr;
        }
        lastReloadError = retryErr;
      }
    }
    throw lastReloadError;
  }
}

// ============================================================
// Step 4: Get Signup Verification Code (qq-mail.js polls, then fills in signup-page.js)
// ============================================================

function getMailConfig(state) {
  const provider = normalizeMailProvider(state.mailProvider);
  if (provider === '163') {
    return { source: 'mail-163', url: 'https://mail.163.com/js6/main.jsp?df=mail163_letter#module=mbox.ListModule%7C%7B%22fid%22%3A1%2C%22order%22%3A%22date%22%2C%22desc%22%3Atrue%7D', label: '163 Mail' };
  }
  return { source: 'qq-mail', url: 'https://wx.mail.qq.com/', label: 'QQ Mail' };
}

async function pollWebMailVerificationCode(state, step, options = {}) {
  const mail = getMailConfig(state);
  await addLog(`Step ${step}: Opening ${mail.label}...`);

  // For mail tabs, only create if not alive — don't navigate (preserves login session)
  const alive = await isTabAlive(mail.source);
  if (alive) {
    const tabId = await getTabId(mail.source);
    await focusTab(tabId);
  } else {
    await reuseOrCreateTab(mail.source, mail.url);
  }

  return await sendToContentScript(mail.source, {
    type: 'POLL_EMAIL',
    step,
    source: 'background',
    payload: options,
  });
}

async function pollVerificationCode(state, step, options = {}) {
  if (isOutlookMailProvider(state.mailProvider)) {
    return await pollOutlookVerificationCode(state, step, options);
  }
  return await pollWebMailVerificationCode(state, step, options);
}

async function executeStep4(state) {
  const result = await pollVerificationCode(state, 4, {
    filterAfterTimestamp: state.flowStartTime || 0,
    senderFilters: ['openai', 'noreply', 'verify', 'auth'],
    subjectFilters: ['verify', 'verification', 'code', '验证', 'confirm'],
    maxAttempts: 20,
    intervalMs: 3000,
  });

  if (result && result.error) {
    throw new Error(result.error);
  }

  if (result && result.code) {
    await setState({ lastEmailTimestamp: result.emailTimestamp });
    await addLog(`Step 4: Got verification code: ${result.code}`);

    // Switch to signup tab and fill code
    const signupTabId = await getTabId('signup-page');
    if (signupTabId) {
      await focusTab(signupTabId);
      await sendToContentScript('signup-page', {
        type: 'FILL_CODE',
        step: 4,
        source: 'background',
        payload: { code: result.code },
      });
    } else {
      throw new Error('Signup page tab was closed. Cannot fill verification code.');
    }
  }
}

// ============================================================
// Step 5: Fill Name & Birthday (via signup-page.js)
// ============================================================

async function executeStep5(state) {
  const { firstName, lastName } = generateRandomName();
  const { year, month, day } = generateRandomBirthday();

  await addLog(`Step 5: Generated name: ${firstName} ${lastName}, Birthday: ${year}-${month}-${day}`);

  await sendToContentScript('signup-page', {
    type: 'EXECUTE_STEP',
    step: 5,
    source: 'background',
    payload: { firstName, lastName, year, month, day },
  });
}

// ============================================================
// Step 6: Login ChatGPT (Background opens tab, chatgpt.js handles login)
// ============================================================

async function executeStep6(state) {
  if (!state.oauthUrl) {
    throw new Error('No OAuth URL. Complete step 1 first.');
  }
  if (!state.email) {
    throw new Error('No email. Complete step 3 first.');
  }

  await addLog(`Step 6: Opening OAuth URL in incognito window for login...`);
  // Close old signup-page tab (registration is done) and open incognito for login
  const oldSignupTabId = await getTabId('signup-page');
  if (oldSignupTabId) {
    try { await chrome.tabs.remove(oldSignupTabId); } catch {}
  }
  await createIncognitoTab('signup-page', state.oauthUrl);

  // Phase 1: fill email and submit
  // After email submit, the page may do a full navigation to a password page,
  // which kills the content script before sendResponse fires. Use a timeout race.
  try {
    await Promise.race([
      sendToContentScript('signup-page', {
        type: 'EXECUTE_STEP',
        step: 6,
        source: 'background',
        payload: { email: state.email, password: state.password },
      }),
      new Promise((_, reject) => setTimeout(() => reject(new Error('phase1_timeout')), 30000)),
    ]);
  } catch {
    // Content script died during page navigation — expected for two-page login flow
    await addLog('Step 6: Page navigated after email submit, waiting for password page...');
  }

  // Check if step 6 was already completed (email + password on same page)
  const stepState = await getState();
  if (stepState.stepStatuses?.[6] === 'completed') {
    return; // All done in one page
  }

  // Phase 2: password page — wait for new content script to be ready, then fill password
  await addLog('Step 6: Waiting for password page to load...');
  // Wait for the new content script on the password page to send READY
  await waitForFreshContentScriptReady('signup-page', 20000);

  // Send password fill command. After the content script fills the password and
  // clicks submit, the page navigates to the OTP page — which kills the content
  // script before sendResponse can fire. Use a timeout race so we don't hang.
  // The actual completion signal is reportComplete(6) from the content script,
  // which fires BEFORE the submit click.
  try {
    await Promise.race([
      sendToContentScript('signup-page', {
        type: 'EXECUTE_STEP',
        step: 6,
        source: 'background',
        payload: { email: state.email, password: state.password, phase: 'password' },
      }),
      new Promise((_, reject) => setTimeout(() => reject(new Error('phase2_timeout')), 30000)),
    ]);
  } catch {
    // Expected: content script dies after password submit (page navigates to OTP).
    // reportComplete(6) was already sent before the submit click, so step 6 is done.
    const st = await getState();
    if (st.stepStatuses?.[6] === 'completed') {
      await addLog('Step 6: Password submitted, page navigated to verification code page.');
    } else {
      throw new Error('Step 6 password phase failed: no completion signal received.');
    }
  }
}

// ============================================================
// Step 7: Get Login Verification Code (qq-mail.js polls, then fills in chatgpt.js)
// ============================================================

async function executeStep7(state) {
  const result = await pollVerificationCode(state, 7, {
    filterAfterTimestamp: state.lastEmailTimestamp || state.flowStartTime || 0,
    senderFilters: ['openai', 'noreply', 'verify', 'auth', 'chatgpt'],
    subjectFilters: ['verify', 'verification', 'code', '验证', 'confirm', 'login'],
    maxAttempts: 20,
    intervalMs: 3000,
  });

  if (result && result.error) {
    throw new Error(result.error);
  }

  if (result && result.code) {
    await addLog(`Step 7: Got login verification code: ${result.code}`);

    // Switch to signup/auth tab in incognito and bring it to front
    const signupTabId = await getTabId('signup-page');
    if (signupTabId) {
      await focusTab(signupTabId);
      await sendToContentScript('signup-page', {
        type: 'FILL_CODE',
        step: 7,
        source: 'background',
        payload: { code: result.code },
      });
    } else {
      throw new Error('Auth page tab was closed. Cannot fill verification code.');
    }
  }
}

// ============================================================
// Step 8: Complete OAuth (webNavigation listener + chatgpt.js navigates)
// ============================================================

let webNavListener = null;
const MAX_PHONE_PAGE_RETRIES = 3;

async function executeStep8(state) {
  if (!state.oauthUrl) {
    throw new Error('No OAuth URL. Complete step 1 first.');
  }

  await addLog('Step 8: Setting up localhost redirect listener...');

  // Register webNavigation listener (scoped to this step)
  return new Promise((resolve, reject) => {
    const timeout = setTimeout(() => {
      if (webNavListener) {
        chrome.webNavigation.onBeforeNavigate.removeListener(webNavListener);
        webNavListener = null;
      }
      setStepStatus(8, 'failed');
      addLog('Step 8: Localhost redirect not captured after 120s. Check if OAuth authorization completed.', 'error');
      reject(new Error('Localhost redirect not captured after 120s. Check if OAuth authorization completed.'));
    }, 120000);

    webNavListener = (details) => {
      if (details.url.startsWith('http://localhost')) {
        console.log(LOG_PREFIX, `Captured localhost redirect: ${details.url}`);
        chrome.webNavigation.onBeforeNavigate.removeListener(webNavListener);
        webNavListener = null;
        clearTimeout(timeout);

        (async () => {
          await handleStepData(8, { localhostUrl: details.url });
          await addLog(`Step 8: Captured localhost URL: ${details.url}`, 'ok');

          // Close incognito window — login flow is done
          await closeIncognitoWindow();
          await addLog('Step 8: Incognito window closed.');

          // Bring VPS panel to front so user can see step 9
          const vpsTabId = await getTabId('vps-panel');
          if (vpsTabId && await isTabAlive('vps-panel')) {
            await focusTab(vpsTabId);
          }

          await setStepStatus(8, 'completed');
          notifyStepComplete(8, { localhostUrl: details.url });
          resolve();
        })().catch(reject);
      }
    };

    chrome.webNavigation.onBeforeNavigate.addListener(webNavListener);

    // Try clicking "继续", with retry loop for phone page detection
    (async () => {
      try {
        for (let attempt = 1; attempt <= MAX_PHONE_PAGE_RETRIES; attempt++) {
          try {
            const signupTabId = await getTabId('signup-page');
            if (signupTabId) {
              await focusTab(signupTabId);
              await addLog('Step 8: Switching to auth page, clicking "继续" to complete OAuth...');
            } else {
              await createIncognitoTab('signup-page', state.oauthUrl);
              await addLog('Step 8: Auth tab reopened in incognito...');
            }

            const step8Result = await sendToContentScript('signup-page', {
              type: 'EXECUTE_STEP',
              step: 8,
              source: 'background',
              payload: {},
            });
            // sendToContentScript returns { error: ... } instead of throwing
            if (step8Result && step8Result.error) {
              throw new Error(step8Result.error);
            }
            // If no error, step 8 content script succeeded (redirect will be captured by listener)
            return;
          } catch (err) {
            const isRetryable = err.message === 'PHONE_PAGE_DETECTED' || err.message === 'ERROR_PAGE_DETECTED';
            if (isRetryable && attempt < MAX_PHONE_PAGE_RETRIES) {
              const reason = err.message === 'PHONE_PAGE_DETECTED' ? 'Phone page' : 'Error page (invalid_state)';
              await addLog(`Step 8: ${reason} detected (attempt ${attempt}/${MAX_PHONE_PAGE_RETRIES}). Re-opening OAuth to retry login...`, 'warn');
              await new Promise(r => setTimeout(r, 2000));

              // Re-open OAuth URL in incognito to start a fresh login session
              await createIncognitoTab('signup-page', state.oauthUrl);
              await new Promise(r => setTimeout(r, 2000));

              // Re-do login (step 6) — handle two-page flow
              await addLog('Step 8: Re-logging in (step 6)...');
              try {
                await Promise.race([
                  sendToContentScript('signup-page', {
                    type: 'EXECUTE_STEP',
                    step: 6,
                    source: 'background',
                    payload: { email: state.email, password: state.password },
                  }),
                  new Promise((_, reject) => setTimeout(() => reject(new Error('phase1_timeout')), 30000)),
                ]);
              } catch {
                // Content script died during page navigation — expected
              }
              await new Promise(r => setTimeout(r, 3000));

              // Check if page navigated to a separate password page
              const retryStepState = await getState();
              if (retryStepState.stepStatuses?.[6] !== 'completed') {
                await addLog('Step 8: Waiting for password page after retry login...');
                await waitForFreshContentScriptReady('signup-page', 20000);
                try {
                  await Promise.race([
                    sendToContentScript('signup-page', {
                      type: 'EXECUTE_STEP',
                      step: 6,
                      source: 'background',
                      payload: { email: state.email, password: state.password, phase: 'password' },
                    }),
                    new Promise((_, reject) => setTimeout(() => reject(new Error('phase2_timeout')), 30000)),
                  ]);
                } catch {
                  // Expected: page navigates after password submit
                }
                await new Promise(r => setTimeout(r, 3000));
              }

              // Re-do verification code if needed (step 7)
              await addLog('Step 8: Re-fetching login verification code (step 7)...');
              const result = await pollVerificationCode(state, 7, {
                filterAfterTimestamp: state.lastEmailTimestamp || state.flowStartTime || 0,
                senderFilters: ['openai', 'noreply', 'verify', 'auth', 'chatgpt'],
                subjectFilters: ['verify', 'verification', 'code', '验证', 'confirm', 'login'],
                maxAttempts: 10,
                intervalMs: 3000,
                allowSeenAfter: 5, // retry scenario: use the latest matching code after 5 attempts
              });

              if (result && result.code) {
                await addLog(`Step 8: Got retry verification code: ${result.code}`);
                const retryTabId = await getTabId('signup-page');
                if (retryTabId) {
                  await focusTab(retryTabId);
                  await sendToContentScript('signup-page', {
                    type: 'FILL_CODE',
                    step: 7,
                    source: 'background',
                    payload: { code: result.code },
                  });
                }
                await new Promise(r => setTimeout(r, 3000));
              }

              // Now retry step 8 (loop continues)
              await addLog(`Step 8: Retry attempt ${attempt + 1}...`);
              await new Promise(r => setTimeout(r, 2000));
            } else {
              throw err;
            }
          }
        }
      } catch (err) {
        clearTimeout(timeout);
        if (webNavListener) {
          chrome.webNavigation.onBeforeNavigate.removeListener(webNavListener);
          webNavListener = null;
        }
        reject(err);
      }
    })();
  });
}

// ============================================================
// Step 9: VPS Verify (via vps-panel.js)
// ============================================================

async function executeStep9(state) {
  if (!state.localhostUrl) {
    throw new Error('No localhost URL. Complete step 8 first.');
  }
  if (!state.vpsUrl) {
    throw new Error('VPS URL not set. Please enter VPS URL in the side panel.');
  }

  await addLog('Step 9: Opening VPS panel...');

  let tabId = await getTabId('vps-panel');
  const alive = tabId && await isTabAlive('vps-panel');

  if (!alive) {
    // Create new tab
    const tab = await chrome.tabs.create({ url: state.vpsUrl, active: true });
    tabId = tab.id;
    await new Promise(resolve => {
      const listener = (tid, info) => {
        if (tid === tabId && info.status === 'complete') {
          chrome.tabs.onUpdated.removeListener(listener);
          resolve();
        }
      };
      chrome.tabs.onUpdated.addListener(listener);
    });
  } else {
    await focusTab(tabId);
  }

  // Inject scripts directly and wait for them to be ready
  await chrome.scripting.executeScript({
    target: { tabId },
    files: ['content/utils.js', 'content/vps-panel.js'],
  });
  await new Promise(r => setTimeout(r, 1000));

  // Send command directly — bypass queue/ready mechanism
  await addLog(`Step 9: Filling callback URL...`);
  await chrome.tabs.sendMessage(tabId, {
    type: 'EXECUTE_STEP',
    step: 9,
    source: 'background',
    payload: { localhostUrl: state.localhostUrl },
  });

}

// ============================================================
// Open Side Panel on extension icon click
// ============================================================

initializeProxyOverride().catch(err => {
  console.error(LOG_PREFIX, 'Failed to initialize proxy override:', err);
});

chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true });
