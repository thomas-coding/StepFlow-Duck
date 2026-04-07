const test = require('node:test');
const assert = require('node:assert/strict');
const {
  generateRuntimeSessionId,
  prepareRuntimeProxyConfig,
} = require('../lib/proxy-runtime.js');

test('generateRuntimeSessionId preserves the template character classes', () => {
  const generated = generateRuntimeSessionId('abCD09-x', (alphabet) => alphabet[0]);

  assert.equal(generated.length, 8);
  assert.match(generated[0], /[a-z]/);
  assert.match(generated[1], /[a-z]/);
  assert.match(generated[2], /[A-Z]/);
  assert.match(generated[3], /[A-Z]/);
  assert.match(generated[4], /\d/);
  assert.match(generated[5], /\d/);
  assert.match(generated[6], /[a-z0-9]/);
  assert.match(generated[7], /[a-z]/);
});

test('prepareRuntimeProxyConfig rewrites both username and password for IPRoyal sticky sessions', () => {
  const result = prepareRuntimeProxyConfig({
    host: 'geo.iproyal.com',
    username: 'customer-zone-us_session-Ab9z',
    password: 'pass_session-Ab9z',
  }, (alphabet) => alphabet[0]);

  assert.equal(result.rewritten, true);
  assert.equal(result.sessionId, 'Aa0a');
  assert.equal(result.username, 'customer-zone-us_session-Aa0a');
  assert.equal(result.password, 'pass_session-Aa0a');
});

test('prepareRuntimeProxyConfig can rewrite from password-only session tokens', () => {
  const result = prepareRuntimeProxyConfig({
    host: 'geo.iproyal.com',
    username: 'customer-zone-us',
    password: 'pass_session-A1b2',
  }, (alphabet) => alphabet[alphabet.length - 1]);

  assert.equal(result.rewritten, true);
  assert.equal(result.sessionId, 'Z9z9');
  assert.equal(result.username, 'customer-zone-us');
  assert.equal(result.password, 'pass_session-Z9z9');
});

test('prepareRuntimeProxyConfig leaves non-IPRoyal proxies unchanged', () => {
  const result = prepareRuntimeProxyConfig({
    host: 'proxy.example.com',
    username: 'customer-session-demo',
    password: 'secret',
  });

  assert.deepEqual(result, {
    rewritten: false,
    sessionId: null,
    username: 'customer-session-demo',
    password: 'secret',
  });
});
