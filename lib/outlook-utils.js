(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  root.StepFlowOutlookUtils = api;
}(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const EMAIL_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const SIMPLE_OTP_REGEX = /\b(\d{6})\b/;
  const SEMANTIC_OTP_REGEX = /(?:code\s+is|验证码[是为]?\s*[:：]?\s*)(\d{6})/i;
  const OPENAI_EMAIL_SENDERS = [
    'noreply@openai.com',
    'no-reply@openai.com',
    '@openai.com',
    '.openai.com',
  ];
  const OPENAI_VERIFICATION_KEYWORDS = [
    'verify your email',
    'verification code',
    '验证码',
    'your openai code',
    'code is',
    'one-time code',
  ];

  function collapseWrappedOutlookInput(rawInput) {
    return String(rawInput || '')
      .split(/\r?\n/)
      .map(line => line.trim())
      .filter(Boolean)
      .join('');
  }

  function parseOutlookMailboxInput(rawInput) {
    const normalized = collapseWrappedOutlookInput(rawInput);
    const parts = normalized.split('----');

    if (parts.length < 4) {
      throw new Error('Outlook format must be: email----password----client_id----refresh_token');
    }

    const email = String(parts[0] || '').trim().toLowerCase();
    const password = String(parts[1] || '').trim();
    const clientId = String(parts[2] || '').trim();
    const refreshToken = String(parts.slice(3).join('----') || '').trim();

    if (!EMAIL_REGEX.test(email)) {
      throw new Error(`Invalid Outlook email address: ${parts[0] || ''}`);
    }
    if (!password || !clientId || !refreshToken) {
      throw new Error('Outlook format must include email, password, client_id, and refresh_token.');
    }

    return {
      email,
      password,
      clientId,
      refreshToken,
      hasOAuth: true,
    };
  }

  function formatOutlookMailboxInput(mailbox) {
    const email = String(mailbox?.email || '').trim().toLowerCase();
    const password = String(mailbox?.password || '').trim();
    const clientId = String(mailbox?.clientId || '').trim();
    const refreshToken = String(mailbox?.refreshToken || '').trim();

    if (!email || !password || !clientId || !refreshToken) {
      throw new Error('Cannot format Outlook mailbox without email, password, clientId, and refreshToken.');
    }

    return `${email}----${password}----${clientId}----${refreshToken}`;
  }

  function isOpenAiVerificationMessage(message) {
    const sender = String(message?.sender || '').toLowerCase();
    if (!OPENAI_EMAIL_SENDERS.some(pattern => sender.includes(pattern))) {
      return false;
    }

    const combined = `${message?.subject || ''} ${message?.bodyPreview || ''} ${message?.body || ''}`.toLowerCase();
    return OPENAI_VERIFICATION_KEYWORDS.some(keyword => combined.includes(keyword));
  }

  function extractOutlookVerificationCode(message) {
    const subjectMatch = String(message?.subject || '').match(SIMPLE_OTP_REGEX);
    if (subjectMatch) {
      return subjectMatch[1];
    }

    const bodyText = `${message?.bodyPreview || ''}\n${message?.body || ''}`;
    const semanticMatch = bodyText.match(SEMANTIC_OTP_REGEX);
    if (semanticMatch) {
      return semanticMatch[1];
    }

    const fallbackMatch = bodyText.match(SIMPLE_OTP_REGEX);
    return fallbackMatch ? fallbackMatch[1] : null;
  }

  function pickOutlookVerificationCandidate(messages, options) {
    const settings = options || {};
    const minTimestamp = Number(settings.minTimestamp) || 0;
    const allowFallback = Boolean(settings.allowFallback);
    const candidates = [];

    for (const message of messages || []) {
      if (!isOpenAiVerificationMessage(message)) continue;
      const code = extractOutlookVerificationCode(message);
      if (!code) continue;
      candidates.push({ ...message, code });
    }

    const freshCandidate = candidates.find(candidate => (
      !minTimestamp
      || !candidate.receivedTimestamp
      || candidate.receivedTimestamp >= minTimestamp
    ));

    if (freshCandidate) {
      return freshCandidate;
    }

    return allowFallback ? (candidates[0] || null) : null;
  }

  return {
    EMAIL_REGEX,
    SIMPLE_OTP_REGEX,
    SEMANTIC_OTP_REGEX,
    OPENAI_EMAIL_SENDERS,
    OPENAI_VERIFICATION_KEYWORDS,
    collapseWrappedOutlookInput,
    parseOutlookMailboxInput,
    formatOutlookMailboxInput,
    isOpenAiVerificationMessage,
    extractOutlookVerificationCode,
    pickOutlookVerificationCandidate,
  };
}));
