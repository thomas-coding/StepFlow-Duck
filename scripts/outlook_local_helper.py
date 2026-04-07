from __future__ import annotations

import email
import html
import imaplib
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from email.header import decode_header
from email.utils import parsedate_to_datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer


HOST = "127.0.0.1"
PORT = 1458
TOKEN_URL = "https://login.live.com/oauth20_token.srf"
TOKEN_REDIRECT_URI = "https://login.live.com/oauth20_desktop.srf"
IMAP_HOST = "outlook.office365.com"
IMAP_PORT = 993
TOKEN_REFRESH_BUFFER_SECONDS = 120
OUTLOOK_MAILBOXES = [
  "INBOX",
  "Junk",
  "Junk Email",
  "Junk E-mail",
  "Spam",
  "Deleted Items",
  "Trash",
  "Clutter",
  "Archive",
]
OPENAI_SENDERS = (
  "noreply@openai.com",
  "no-reply@openai.com",
  "@openai.com",
  ".openai.com",
)
OPENAI_KEYWORDS = (
  "verify your email",
  "verification code",
  "验证码",
  "your openai code",
  "code is",
  "one-time code",
)
SIMPLE_OTP_REGEX = re.compile(r"\b(\d{6})\b")
SEMANTIC_OTP_REGEX = re.compile(r"(?:code\s+is|验证码[是为]?\s*[:：]?\s*)(\d{6})", re.IGNORECASE)
HTML_TAG_REGEX = re.compile(r"<[^>]+>")
TOKEN_CACHE: dict[tuple[str, str], tuple[str, float, str]] = {}


def decode_header_value(value: str | None) -> str:
  parts = decode_header(value or "")
  decoded: list[str] = []
  for chunk, encoding in parts:
    if isinstance(chunk, bytes):
      for codec in [encoding, "utf-8", "latin-1"]:
        if not codec:
          continue
        try:
          decoded.append(chunk.decode(codec, errors="replace"))
          break
        except Exception:
          continue
      else:
        decoded.append(chunk.decode("utf-8", errors="replace"))
    else:
      decoded.append(chunk)
  return "".join(decoded).strip()


def extract_text_body(message: email.message.Message) -> str:
  parts: list[str] = []
  if message.is_multipart():
    for part in message.walk():
      if part.get_content_maintype() == "multipart":
        continue
      disposition = str(part.get("Content-Disposition") or "").lower()
      if "attachment" in disposition:
        continue
      payload = part.get_payload(decode=True)
      if payload is None:
        continue
      charset = part.get_content_charset() or "utf-8"
      try:
        text = payload.decode(charset, errors="replace")
      except Exception:
        text = payload.decode("utf-8", errors="replace")
      if part.get_content_type() == "text/html":
        text = html.unescape(HTML_TAG_REGEX.sub(" ", text))
      parts.append(text)
  else:
    payload = message.get_payload(decode=True)
    if payload is not None:
      charset = message.get_content_charset() or "utf-8"
      try:
        text = payload.decode(charset, errors="replace")
      except Exception:
        text = payload.decode("utf-8", errors="replace")
      if message.get_content_type() == "text/html":
        text = html.unescape(HTML_TAG_REGEX.sub(" ", text))
      parts.append(text)
    else:
      parts.append(str(message.get_payload() or ""))
  return "\n".join(part.strip() for part in parts if part and part.strip())


def extract_verification_code(subject: str, body: str) -> str | None:
  subject_match = SIMPLE_OTP_REGEX.search(subject or "")
  if subject_match:
    return subject_match.group(1)

  semantic_match = SEMANTIC_OTP_REGEX.search(body or "")
  if semantic_match:
    return semantic_match.group(1)

  fallback_match = SIMPLE_OTP_REGEX.search(body or "")
  return fallback_match.group(1) if fallback_match else None


def is_openai_message(sender: str, subject: str, body: str) -> bool:
  normalized_sender = (sender or "").lower()
  if not any(marker in normalized_sender for marker in OPENAI_SENDERS):
    return False

  combined = f"{subject or ''} {body or ''}".lower()
  return any(keyword in combined for keyword in OPENAI_KEYWORDS)


def refresh_ms_token(email_addr: str, client_id: str, refresh_token: str, timeout: int = 20) -> tuple[str, str]:
  cache_key = (email_addr.lower(), client_id)
  cached = TOKEN_CACHE.get(cache_key)
  if cached and time.time() < cached[1]:
    return cached[0], cached[2]

  body = urllib.parse.urlencode({
    "client_id": client_id,
    "refresh_token": refresh_token,
    "grant_type": "refresh_token",
    "redirect_uri": TOKEN_REDIRECT_URI,
  }).encode("utf-8")
  request = urllib.request.Request(
    TOKEN_URL,
    data=body,
    headers={
      "Content-Type": "application/x-www-form-urlencoded",
      "Accept": "application/json",
    },
    method="POST",
  )

  try:
    with urllib.request.urlopen(request, timeout=timeout) as response:
      payload = json.loads(response.read().decode("utf-8"))
  except urllib.error.HTTPError as exc:
    try:
      detail = exc.read().decode("utf-8", errors="replace")
    except Exception:
      detail = str(exc)
    raise RuntimeError(f"Outlook token refresh failed: HTTP {exc.code} {detail[:400]}") from exc
  except Exception as exc:
    raise RuntimeError(f"Outlook token refresh failed: {exc}") from exc

  access_token = str(payload.get("access_token") or "").strip()
  if not access_token:
    raise RuntimeError("Outlook token refresh succeeded but returned no access_token")

  next_refresh_token = str(payload.get("refresh_token") or refresh_token).strip()
  expires_in = int(payload.get("expires_in") or 3600)
  TOKEN_CACHE[cache_key] = (
    access_token,
    time.time() + max(60, expires_in - TOKEN_REFRESH_BUFFER_SECONDS),
    next_refresh_token,
  )
  return access_token, next_refresh_token


def build_xoauth2(email_addr: str, access_token: str) -> bytes:
  return f"user={email_addr}\x01auth=Bearer {access_token}\x01\x01".encode("utf-8")


def try_select_mailbox(conn: imaplib.IMAP4_SSL, mailbox: str) -> bool:
  candidates = [mailbox]
  if " " in mailbox:
    candidates.append(f'"{mailbox}"')
  for candidate in candidates:
    try:
      status, _ = conn.select(candidate, readonly=True)
      if status == "OK":
        return True
    except Exception:
      continue
  return False


def parse_imap_message(fetch_data: list[object], mailbox: str, mail_uid: bytes) -> dict | None:
  raw_bytes = b""
  for item in fetch_data:
    if isinstance(item, tuple) and len(item) >= 2 and isinstance(item[1], (bytes, bytearray)):
      raw_bytes = bytes(item[1])
      break
  if not raw_bytes:
    return None

  message = email.message_from_bytes(raw_bytes)
  subject = decode_header_value(message.get("Subject"))
  sender = decode_header_value(message.get("From"))
  body = extract_text_body(message)
  code = extract_verification_code(subject, body)
  if not code or not is_openai_message(sender, subject, body):
    return None

  timestamp_ms = 0
  date_header = decode_header_value(message.get("Date"))
  try:
    parsed_dt = parsedate_to_datetime(date_header)
    if parsed_dt is not None:
      timestamp_ms = int(parsed_dt.timestamp() * 1000)
  except Exception:
    timestamp_ms = 0

  return {
    "id": f"{mailbox}:{mail_uid.decode('utf-8', errors='ignore')}",
    "subject": subject,
    "sender": sender,
    "body": body,
    "code": code,
    "receivedTimestamp": timestamp_ms,
  }


def fetch_recent_messages(mailbox: dict, only_unseen: bool, fetch_count: int = 20, timeout: int = 20) -> tuple[list[dict], str]:
  email_addr = str(mailbox.get("email") or "").strip().lower()
  password = str(mailbox.get("password") or "")
  client_id = str(mailbox.get("clientId") or "").strip()
  refresh_token = str(mailbox.get("refreshToken") or "").strip()
  next_refresh_token = refresh_token
  conn: imaplib.IMAP4_SSL | None = None

  try:
    conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=timeout)
    auth_error: Exception | None = None

    if client_id and refresh_token:
      try:
        access_token, next_refresh_token = refresh_ms_token(email_addr, client_id, refresh_token, timeout=timeout)
        conn.authenticate("XOAUTH2", lambda _: build_xoauth2(email_addr, access_token))
      except Exception as exc:
        auth_error = exc

    if auth_error is not None:
      if password:
        try:
          conn.login(email_addr, password)
          auth_error = None
        except Exception as password_exc:
          raise RuntimeError(f"Outlook IMAP auth failed after OAuth fallback: {password_exc}") from password_exc
      else:
        raise RuntimeError(f"Outlook IMAP OAuth failed: {auth_error}") from auth_error

    messages: list[dict] = []
    seen_ids: set[str] = set()
    search_flag = "UNSEEN" if only_unseen else "ALL"
    for mailbox_name in OUTLOOK_MAILBOXES:
      if not try_select_mailbox(conn, mailbox_name):
        continue
      try:
        status, data = conn.search(None, search_flag)
      except Exception:
        continue
      if status != "OK" or not data or not data[0]:
        continue

      message_ids = data[0].split()
      for mail_uid in reversed(message_ids[-fetch_count:]):
        try:
          fetch_status, fetch_data = conn.fetch(mail_uid, "(RFC822)")
        except Exception:
          continue
        if fetch_status != "OK":
          continue
        parsed = parse_imap_message(fetch_data, mailbox_name, mail_uid)
        if not parsed:
          continue
        if parsed["id"] in seen_ids:
          continue
        seen_ids.add(parsed["id"])
        messages.append(parsed)

    messages.sort(key=lambda item: item.get("receivedTimestamp") or 0, reverse=True)
    return messages, next_refresh_token
  finally:
    if conn is not None:
      try:
        conn.logout()
      except Exception:
        pass


def pick_candidate(messages: list[dict], min_timestamp: int, allow_fallback: bool) -> dict | None:
  for message in messages:
    received_ts = int(message.get("receivedTimestamp") or 0)
    if not min_timestamp or not received_ts or received_ts >= min_timestamp:
      return message
  if allow_fallback:
    return messages[0] if messages else None
  return None


def poll_outlook_mailbox(payload: dict) -> dict:
  mailbox = payload.get("mailbox") or {}
  email_addr = str(mailbox.get("email") or "").strip().lower()
  client_id = str(mailbox.get("clientId") or "").strip()
  refresh_token = str(mailbox.get("refreshToken") or "").strip()
  if not email_addr or not client_id or not refresh_token:
    raise RuntimeError("Mailbox payload must include email, clientId, and refreshToken")

  min_timestamp = int(payload.get("minTimestamp") or 0)
  max_attempts = max(1, int(payload.get("maxAttempts") or 20))
  interval_ms = max(0, int(payload.get("intervalMs") or 3000))
  allow_seen_after = max(0, int(payload.get("allowSeenAfter") or 0))
  fetch_count = max(5, int(payload.get("count") or 20))
  last_error = ""
  latest_refresh_token = refresh_token

  for attempt in range(1, max_attempts + 1):
    allow_fallback = bool(allow_seen_after) and attempt >= allow_seen_after
    only_unseen = not allow_fallback and attempt <= 3

    try:
      messages, latest_refresh_token = fetch_recent_messages(
        {
          **mailbox,
          "refreshToken": latest_refresh_token,
        },
        only_unseen=only_unseen,
        fetch_count=fetch_count,
      )
      candidate = pick_candidate(messages, min_timestamp, allow_fallback)
      if candidate:
        return {
          "ok": True,
          "code": candidate["code"],
          "emailTimestamp": candidate.get("receivedTimestamp") or int(time.time() * 1000),
          "messageId": candidate["id"],
          "refreshToken": latest_refresh_token,
          "source": "imap_old_local_helper",
        }
      last_error = ""
    except Exception as exc:
      last_error = str(exc)

    if attempt < max_attempts:
      time.sleep(interval_ms / 1000.0)

  if last_error:
    raise RuntimeError(last_error)
  raise RuntimeError("No matching Outlook verification email found in Outlook IMAP folders")


class Handler(BaseHTTPRequestHandler):
  def send_json(self, status_code: int, payload: dict) -> None:
    body = json.dumps(payload).encode("utf-8")
    self.send_response(status_code)
    self.send_header("Content-Type", "application/json; charset=utf-8")
    self.send_header("Content-Length", str(len(body)))
    self.end_headers()
    self.wfile.write(body)

  def do_GET(self) -> None:
    if self.path != "/health":
      self.send_error(404)
      return
    self.send_json(200, {
      "ok": True,
      "service": "outlook-local-helper",
      "imap_host": IMAP_HOST,
      "token_url": TOKEN_URL,
      "time": datetime.now().isoformat(timespec="seconds"),
    })

  def do_POST(self) -> None:
    if self.path != "/outlook/poll":
      self.send_error(404)
      return

    content_length = int(self.headers.get("Content-Length", "0"))
    raw = self.rfile.read(content_length)
    try:
      payload = json.loads(raw.decode("utf-8"))
    except Exception:
      self.send_json(400, {"ok": False, "error": "invalid json"})
      return

    try:
      result = poll_outlook_mailbox(payload)
    except Exception as exc:
      self.send_json(500, {"ok": False, "error": str(exc)})
      return

    self.send_json(200, result)

  def log_message(self, format: str, *args) -> None:
    return


def main() -> None:
  server = ThreadingHTTPServer((HOST, PORT), Handler)
  print(f"outlook local helper listening on http://{HOST}:{PORT}")
  server.serve_forever()


if __name__ == "__main__":
  main()
