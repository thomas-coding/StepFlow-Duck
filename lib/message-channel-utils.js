(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  root.StepFlowMessageChannelUtils = api;
 }(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const CLOSED_CHANNEL_PATTERNS = [
    'message channel closed before a response was received',
    'message port closed before a response was received',
    'receiving end does not exist',
  ];

  function isClosedMessageChannelErrorMessage(message) {
    const normalized = String(message || '').toLowerCase();
    return CLOSED_CHANNEL_PATTERNS.some(pattern => normalized.includes(pattern));
  }

  function isClosedMessageChannelError(err) {
    return isClosedMessageChannelErrorMessage(err?.message || err);
  }

  return {
    CLOSED_CHANNEL_PATTERNS,
    isClosedMessageChannelErrorMessage,
    isClosedMessageChannelError,
  };
}));
