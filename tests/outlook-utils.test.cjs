const test = require('node:test');
const assert = require('node:assert/strict');
const {
  collapseWrappedOutlookInput,
  parseOutlookMailboxInput,
  formatOutlookMailboxInput,
  isOpenAiVerificationMessage,
  extractOutlookVerificationCode,
  pickOutlookVerificationCandidate,
} = require('../lib/outlook-utils.js');

test('collapseWrappedOutlookInput removes arbitrary line wraps from pasted mailbox strings', () => {
  const raw = [
    'User@Hotmail.com----SecretPass----client-id-123----token-part-a',
    'token-part-b',
    'token-part-c',
  ].join('\n');

  assert.equal(
    collapseWrappedOutlookInput(raw),
    'User@Hotmail.com----SecretPass----client-id-123----token-part-atoken-part-btoken-part-c',
  );
});

test('parseOutlookMailboxInput normalizes email and preserves long refresh tokens', () => {
  const parsed = parseOutlookMailboxInput([
    'User@Hotmail.com----SecretPass----client-id-123----token-part-a',
    'token-part-b',
  ].join('\n'));

  assert.deepEqual(parsed, {
    email: 'user@hotmail.com',
    password: 'SecretPass',
    clientId: 'client-id-123',
    refreshToken: 'token-part-atoken-part-b',
    hasOAuth: true,
  });
});

test('formatOutlookMailboxInput round-trips a parsed mailbox object', () => {
  const formatted = formatOutlookMailboxInput({
    email: 'user@hotmail.com',
    password: 'SecretPass',
    clientId: 'client-id-123',
    refreshToken: 'token-part-a',
  });

  assert.equal(
    formatted,
    'user@hotmail.com----SecretPass----client-id-123----token-part-a',
  );
  assert.deepEqual(parseOutlookMailboxInput(formatted), {
    email: 'user@hotmail.com',
    password: 'SecretPass',
    clientId: 'client-id-123',
    refreshToken: 'token-part-a',
    hasOAuth: true,
  });
});

test('isOpenAiVerificationMessage accepts OpenAI senders with verification keywords', () => {
  assert.equal(
    isOpenAiVerificationMessage({
      sender: 'otp@tm1.openai.com',
      subject: 'Your OpenAI verification code',
      bodyPreview: '',
      body: '',
    }),
    true,
  );

  assert.equal(
    isOpenAiVerificationMessage({
      sender: 'noreply@example.com',
      subject: 'Your verification code',
      bodyPreview: '',
      body: '',
    }),
    false,
  );
});

test('extractOutlookVerificationCode prefers subject, then semantic body match, then numeric fallback', () => {
  assert.equal(
    extractOutlookVerificationCode({
      subject: 'Use 123456 to verify your email',
      bodyPreview: 'code is 654321',
      body: '',
    }),
    '123456',
  );

  assert.equal(
    extractOutlookVerificationCode({
      subject: 'OpenAI security update',
      bodyPreview: 'Your code is 654321',
      body: '',
    }),
    '654321',
  );

  assert.equal(
    extractOutlookVerificationCode({
      subject: 'OpenAI security update',
      bodyPreview: 'Reference number 111222',
      body: '',
    }),
    '111222',
  );
});

test('pickOutlookVerificationCandidate respects minTimestamp and only falls back when allowed', () => {
  const oldMessage = {
    id: 'old',
    sender: 'noreply@openai.com',
    subject: 'Your OpenAI verification code',
    bodyPreview: 'code is 111111',
    body: '',
    receivedTimestamp: 100,
  };
  const freshMessage = {
    id: 'fresh',
    sender: 'noreply@openai.com',
    subject: 'Your OpenAI verification code',
    bodyPreview: 'code is 222222',
    body: '',
    receivedTimestamp: 200,
  };

  assert.equal(
    pickOutlookVerificationCandidate([oldMessage, freshMessage], { minTimestamp: 150 }).code,
    '222222',
  );
  assert.equal(
    pickOutlookVerificationCandidate([oldMessage], { minTimestamp: 150, allowFallback: false }),
    null,
  );
  assert.equal(
    pickOutlookVerificationCandidate([oldMessage], { minTimestamp: 150, allowFallback: true }).code,
    '111111',
  );
});
