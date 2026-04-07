from __future__ import annotations

import json
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path


HOST = "127.0.0.1"
PORT = 1457
BASE_DIR = Path(__file__).resolve().parents[1]
LOG_FILE = BASE_DIR / "sidepanel-runtime.log"


def format_line(payload: dict) -> str:
  timestamp = payload.get("timestamp")
  try:
    dt = datetime.fromtimestamp(float(timestamp) / 1000.0, tz=timezone.utc).astimezone()
    time_text = dt.strftime("%Y-%m-%d %H:%M:%S")
  except Exception:
    time_text = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
  level = str(payload.get("level") or "info").upper()
  message = str(payload.get("message") or "")
  return f"[{time_text}] {level} {message}\n"


class Handler(BaseHTTPRequestHandler):
  def do_GET(self) -> None:
    if self.path != "/health":
      self.send_error(404)
      return
    body = json.dumps({
      "ok": True,
      "log_file": str(LOG_FILE),
    }).encode("utf-8")
    self.send_response(200)
    self.send_header("Content-Type", "application/json; charset=utf-8")
    self.send_header("Content-Length", str(len(body)))
    self.end_headers()
    self.wfile.write(body)

  def do_POST(self) -> None:
    if self.path != "/log":
      self.send_error(404)
      return

    content_length = int(self.headers.get("Content-Length", "0"))
    raw = self.rfile.read(content_length)
    try:
      payload = json.loads(raw.decode("utf-8"))
    except Exception:
      self.send_error(400, "invalid json")
      return

    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with LOG_FILE.open("a", encoding="utf-8") as fh:
      fh.write(format_line(payload))

    body = b'{"ok":true}'
    self.send_response(200)
    self.send_header("Content-Type", "application/json; charset=utf-8")
    self.send_header("Content-Length", str(len(body)))
    self.end_headers()
    self.wfile.write(body)

  def log_message(self, format: str, *args) -> None:
    return


def main() -> None:
  server = ThreadingHTTPServer((HOST, PORT), Handler)
  print(f"sidepanel log sink listening on http://{HOST}:{PORT}")
  print(f"writing to {LOG_FILE}")
  server.serve_forever()


if __name__ == "__main__":
  main()
