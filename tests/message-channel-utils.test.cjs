const test = require('node:test');
const assert = require('node:assert/strict');
const {
  isClosedMessageChannelErrorMessage,
  isClosedMessageChannelError,
} = require('../lib/message-channel-utils.js');

test('isClosedMessageChannelErrorMessage matches known Chrome runtime disconnect variants', () => {
  assert.equal(
    isClosedMessageChannelErrorMessage('A listener indicated an asynchronous response by returning true, but the message channel closed before a response was received'),
    true,
  );
  assert.equal(
    isClosedMessageChannelErrorMessage('The message port closed before a response was received.'),
    true,
  );
  assert.equal(
    isClosedMessageChannelErrorMessage('Could not establish connection. Receiving end does not exist.'),
    true,
  );
});

test('isClosedMessageChannelError accepts Error objects and rejects unrelated failures', () => {
  assert.equal(
    isClosedMessageChannelError(new Error('Could not establish connection. Receiving end does not exist.')),
    true,
  );
  assert.equal(
    isClosedMessageChannelError(new Error('Timeout waiting for selector')),
    false,
  );
});
