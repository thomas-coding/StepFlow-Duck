(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  root.StepFlowProxyRuntime = api;
}(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const IPROYAL_HOST_MARKER = 'iproyal.com';
  const IPROYAL_SESSION_PATTERN = /(?<prefix>_session-)(?<token>[^_@]+)/i;

  function randomInt(maxExclusive) {
    if (maxExclusive <= 0) return 0;
    const cryptoApi = typeof globalThis !== 'undefined' ? globalThis.crypto : null;
    if (cryptoApi?.getRandomValues) {
      const buffer = new Uint32Array(1);
      cryptoApi.getRandomValues(buffer);
      return buffer[0] % maxExclusive;
    }
    return Math.floor(Math.random() * maxExclusive);
  }

  function generateRuntimeSessionId(template, chooser) {
    const sample = String(template || '').trim() || 'session00';
    const choose = chooser || ((alphabet) => alphabet[randomInt(alphabet.length)]);
    const generated = [];

    for (const char of sample) {
      let alphabet = 'abcdefghijklmnopqrstuvwxyz0123456789';
      if (/\d/.test(char)) {
        alphabet = '0123456789';
      } else if (/[a-z]/.test(char)) {
        alphabet = 'abcdefghijklmnopqrstuvwxyz';
      } else if (/[A-Z]/.test(char)) {
        alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
      } else if (/[A-Za-z]/.test(char)) {
        alphabet = 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ';
      }
      generated.push(choose(alphabet));
    }

    return generated.join('');
  }

  function prepareRuntimeProxyConfig(config, chooser) {
    const host = String(config?.host || '').trim().toLowerCase();
    const username = String(config?.username || '');
    const password = String(config?.password || '');

    if (!host || !host.includes(IPROYAL_HOST_MARKER)) {
      return { rewritten: false, sessionId: null, username, password };
    }

    const usernameMatch = username.match(IPROYAL_SESSION_PATTERN);
    const passwordMatch = password.match(IPROYAL_SESSION_PATTERN);
    const match = usernameMatch || passwordMatch;
    if (!match?.groups?.token) {
      return { rewritten: false, sessionId: null, username, password };
    }

    const sessionId = generateRuntimeSessionId(match.groups.token, chooser);
    const replacement = `$<prefix>${sessionId}`;
    const nextUsername = username.replace(IPROYAL_SESSION_PATTERN, replacement);
    const nextPassword = password.replace(IPROYAL_SESSION_PATTERN, replacement);

    return {
      rewritten: nextUsername !== username || nextPassword !== password,
      sessionId,
      username: nextUsername,
      password: nextPassword,
    };
  }

  return {
    IPROYAL_HOST_MARKER,
    IPROYAL_SESSION_PATTERN,
    generateRuntimeSessionId,
    prepareRuntimeProxyConfig,
  };
}));
