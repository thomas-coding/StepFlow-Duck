const {
  parseOutlookMailboxInput,
} = require('../lib/outlook-utils.js');

const OUTLOOK_REST_TOKEN_URL = 'https://login.live.com/oauth20_token.srf';
const OUTLOOK_GRAPH_TOKEN_URL = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
const OUTLOOK_REST_API_BASE = 'https://outlook.office.com/api/v2.0';
const OUTLOOK_GRAPH_API_BASE = 'https://graph.microsoft.com/v1.0';
const OUTLOOK_GRAPH_SCOPE = 'https://graph.microsoft.com/.default';

async function refreshRestToken(mailbox) {
  const body = new URLSearchParams({
    client_id: mailbox.clientId,
    refresh_token: mailbox.refreshToken,
    grant_type: 'refresh_token',
  });

  const response = await fetch(OUTLOOK_REST_TOKEN_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    },
    body,
  });
  const payload = await response.json().catch(() => null);
  if (!response.ok || !payload?.access_token) {
    throw new Error(`REST token refresh failed: ${payload?.error_description || payload?.error || `HTTP ${response.status}`}`);
  }
  return payload.access_token;
}

async function refreshGraphToken(mailbox) {
  const body = new URLSearchParams({
    client_id: mailbox.clientId,
    refresh_token: mailbox.refreshToken,
    grant_type: 'refresh_token',
    scope: OUTLOOK_GRAPH_SCOPE,
  });

  const response = await fetch(OUTLOOK_GRAPH_TOKEN_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    },
    body,
  });
  const payload = await response.json().catch(() => null);
  if (!response.ok || !payload?.access_token) {
    throw new Error(`Graph token refresh failed: ${payload?.error_description || payload?.error || `HTTP ${response.status}`}`);
  }
  return payload.access_token;
}

async function restGet(accessToken, mailbox, path) {
  const response = await fetch(`${OUTLOOK_REST_API_BASE}${path}`, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: 'application/json',
      'X-AnchorMailbox': mailbox.email,
      Prefer: `outlook.body-content-type='text'`,
    },
  });
  const payload = await response.json().catch(() => null);
  return {
    ok: response.ok,
    status: response.status,
    payload,
  };
}

async function restPost(accessToken, mailbox, path, payload) {
  const response = await fetch(`${OUTLOOK_REST_API_BASE}${path}`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: 'application/json',
      'Content-Type': 'application/json',
      'X-AnchorMailbox': mailbox.email,
    },
    body: JSON.stringify(payload),
  });
  const responsePayload = await response.text();
  return {
    ok: response.ok,
    status: response.status,
    body: responsePayload,
  };
}

async function graphGet(accessToken, path) {
  const response = await fetch(`${OUTLOOK_GRAPH_API_BASE}${path}`, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: 'application/json',
      Prefer: `outlook.body-content-type='text'`,
    },
  });
  const payload = await response.json().catch(() => null);
  return {
    ok: response.ok,
    status: response.status,
    payload,
  };
}

async function main() {
  const rawInput = process.env.STEPFLOW_OUTLOOK_INPUT;
  if (!rawInput) {
    throw new Error('STEPFLOW_OUTLOOK_INPUT is required.');
  }

  const mailbox = parseOutlookMailboxInput(rawInput);
  const restToken = await refreshRestToken(mailbox);
  const graphToken = await refreshGraphToken(mailbox);

  const restInbox = await restGet(
    restToken,
    mailbox,
    "/me/MailFolders('Inbox')/Messages?$top=3&$select=Id,Subject,From,ReceivedDateTime,IsRead&$orderby=ReceivedDateTime desc",
  );
  const graphMe = await graphGet(graphToken, '/me?$select=displayName,userPrincipalName');

  console.log(JSON.stringify({
    mailbox: mailbox.email,
    restInboxStatus: restInbox.status,
    restInboxPreview: (restInbox.payload?.value || []).map(message => ({
      id: message.Id,
      subject: message.Subject,
      from: message.From?.EmailAddress?.Address || '',
      receivedDateTime: message.ReceivedDateTime || '',
      isRead: Boolean(message.IsRead),
    })),
    graphMeStatus: graphMe.status,
    graphMeError: graphMe.payload?.error?.message || '',
  }, null, 2));

  if (process.env.STEPFLOW_OUTLOOK_SEND_SELF_TEST === '1') {
    const subject = `StepFlow REST self test ${Date.now()}`;
    const sendResult = await restPost(restToken, mailbox, '/me/sendmail', {
      Message: {
        Subject: subject,
        Body: {
          ContentType: 'Text',
          Content: 'StepFlow Outlook REST sendMail probe',
        },
        ToRecipients: [
          {
            EmailAddress: { Address: mailbox.email },
          },
        ],
      },
      SaveToSentItems: true,
    });

    await new Promise(resolve => setTimeout(resolve, 5000));

    const sent = await restGet(
      restToken,
      mailbox,
      "/me/MailFolders('SentItems')/Messages?$top=5&$select=Id,Subject,ReceivedDateTime&$orderby=ReceivedDateTime desc",
    );
    const inboxAfterSend = await restGet(
      restToken,
      mailbox,
      "/me/MailFolders('Inbox')/Messages?$top=10&$select=Id,Subject,ReceivedDateTime&$orderby=ReceivedDateTime desc",
    );

    const sentMatch = (sent.payload?.value || []).find(message => message.Subject === subject);
    const inboxMatch = (inboxAfterSend.payload?.value || []).find(message => message.Subject === subject);

    console.log(JSON.stringify({
      selfSend: {
        subject,
        sendStatus: sendResult.status,
        sentFolderMatch: Boolean(sentMatch),
        inboxMatch: Boolean(inboxMatch),
      },
    }, null, 2));
  }
}

main().catch(err => {
  console.error(err.message);
  process.exitCode = 1;
});
