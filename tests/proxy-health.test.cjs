const test = require('node:test');
const assert = require('node:assert/strict');
const {
  getClearedProxyProbeState,
  isFatalProxyError,
  isPublicIpProbeFailure,
  shouldAbortProxyPreparation,
} = require('../lib/proxy-health.js');

test('getClearedProxyProbeState resets the displayed public IP fields', () => {
  assert.deepEqual(getClearedProxyProbeState(), {
    publicIp: 'Unknown',
    publicLoc: '',
    publicPlace: '',
    ipSource: '',
    responseTimeMs: null,
  });
});

test('isFatalProxyError detects tunnel failures from chrome.proxy.onProxyError', () => {
  assert.equal(isFatalProxyError('net::ERR_TUNNEL_CONNECTION_FAILED'), true);
  assert.equal(isFatalProxyError({ error: 'net::ERR_PROXY_CONNECTION_FAILED' }), true);
  assert.equal(isFatalProxyError('timeout after 8000ms'), false);
});

test('isPublicIpProbeFailure detects recent exit-IP probe failures', () => {
  assert.equal(isPublicIpProbeFailure('Public IP probe failed (cloudflare_trace: timeout after 8000ms)'), true);
  assert.equal(isPublicIpProbeFailure('net::ERR_TUNNEL_CONNECTION_FAILED'), false);
});

test('shouldAbortProxyPreparation returns true when a recent fatal proxy error left the IP unknown', () => {
  const now = 1_700_000_000_000;

  assert.equal(shouldAbortProxyPreparation({
    publicIp: 'Unknown',
    lastProxyError: 'net::ERR_TUNNEL_CONNECTION_FAILED',
    lastProxyErrorAt: now - 2000,
  }, { now, maxAgeMs: 5000 }), true);
});

test('shouldAbortProxyPreparation ignores stale proxy errors and successful IP probes', () => {
  const now = 1_700_000_000_000;

  assert.equal(shouldAbortProxyPreparation({
    publicIp: 'Unknown',
    lastProxyError: 'net::ERR_TUNNEL_CONNECTION_FAILED',
    lastProxyErrorAt: now - 20000,
  }, { now, maxAgeMs: 5000 }), false);

  assert.equal(shouldAbortProxyPreparation({
    publicIp: '175.156.122.109',
    lastProxyError: 'net::ERR_TUNNEL_CONNECTION_FAILED',
    lastProxyErrorAt: now - 1000,
  }, { now, maxAgeMs: 5000 }), false);
});

test('shouldAbortProxyPreparation can treat a recent IP probe failure as fatal during prepare', () => {
  const now = 1_700_000_000_000;

  assert.equal(shouldAbortProxyPreparation({
    publicIp: 'Unknown',
    lastError: 'Public IP probe failed (cloudflare_trace: timeout after 8000ms)',
    lastErrorAt: now - 1000,
  }, { now, maxAgeMs: 5000, includeProbeFailures: true }), true);

  assert.equal(shouldAbortProxyPreparation({
    publicIp: 'Unknown',
    lastError: 'Public IP probe failed (cloudflare_trace: timeout after 8000ms)',
    lastErrorAt: now - 1000,
  }, { now, maxAgeMs: 5000, includeProbeFailures: false }), false);
});
