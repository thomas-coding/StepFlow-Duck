(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  root.StepFlowProxyHealth = api;
}(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const FATAL_PROXY_ERROR_PATTERNS = [
    /ERR_TUNNEL_CONNECTION_FAILED/i,
    /ERR_PROXY_CONNECTION_FAILED/i,
    /ERR_NO_SUPPORTED_PROXIES/i,
    /ERR_MANDATORY_PROXY_CONFIGURATION_FAILED/i,
    /ERR_SOCKS_CONNECTION_FAILED/i,
    /ERR_CONNECTION_CLOSED/i,
  ];

  function normalizeProxyError(input) {
    if (!input) return '';
    if (typeof input === 'string') {
      return input.trim();
    }
    const message = [input.error, input.details].filter(Boolean).join(': ').trim();
    return message || String(input).trim();
  }

  function getClearedProxyProbeState(extra = {}) {
    return {
      publicIp: 'Unknown',
      publicLoc: '',
      publicPlace: '',
      ipSource: '',
      responseTimeMs: null,
      ...extra,
    };
  }

  function isFatalProxyError(input) {
    const message = normalizeProxyError(input);
    return FATAL_PROXY_ERROR_PATTERNS.some((pattern) => pattern.test(message));
  }

  function isPublicIpProbeFailure(input) {
    const message = normalizeProxyError(input);
    return /^Public IP probe failed\b/i.test(message);
  }

  function shouldAbortProxyPreparation(runtime, options = {}) {
    const publicIp = String(runtime?.publicIp || '').trim();
    if (publicIp && publicIp.toLowerCase() !== 'unknown') {
      return false;
    }

    const message = normalizeProxyError(runtime?.lastProxyError || runtime?.lastError);
    const includeProbeFailures = Boolean(options.includeProbeFailures);
    if (!isFatalProxyError(message) && !(includeProbeFailures && isPublicIpProbeFailure(message))) {
      return false;
    }

    const maxAgeMs = Number(options.maxAgeMs || 15000);
    const now = Number(options.now || Date.now());
    const errorAt = Number(runtime?.lastProxyErrorAt || runtime?.lastErrorAt || 0);
    if (!errorAt) {
      return true;
    }

    return now - errorAt <= maxAgeMs;
  }

  return {
    FATAL_PROXY_ERROR_PATTERNS,
    normalizeProxyError,
    getClearedProxyProbeState,
    isFatalProxyError,
    isPublicIpProbeFailure,
    shouldAbortProxyPreparation,
  };
}));
