"""Local stand-in for the three outside services the workflow calls, so the demo runs
offline and without API keys. It speaks the same request/response shapes:

  POST /v1/messages                                   Claude Messages API (replays ai_answers.json)
  POST /v4/spreadsheets/<id>/values/<range>:append    Google Sheets values.append (writes sheet_log.csv)
  POST /slack/webhook                                 Slack incoming webhook (writes slack_messages.jsonl)

Usage: python server.py <answers.json> <out_dir> [port]
Nothing here is needed in production: point the Config node at the real services instead.
"""
import csv, json, re, sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ANSWERS = json.loads(Path(sys.argv[1]).read_text())
OUT = Path(sys.argv[2]); OUT.mkdir(parents=True, exist_ok=True)
PORT = int(sys.argv[3]) if len(sys.argv) > 3 else 8787
HEADER = ["received_at", "email_id", "status", "category", "priority", "confidence", "from", "company",
          "reference", "amount", "currency", "due_date", "summary", "next_action", "note"]
for f in ("sheet_log.csv", "slack_messages.jsonl", "requests.jsonl"):
    (OUT / f).unlink(missing_ok=True)
with open(OUT / "sheet_log.csv", "w", newline="") as fh:
    csv.writer(fh).writerow(HEADER)


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def reply(self, code, body):
        data = json.dumps(body).encode() if not isinstance(body, bytes) else body
        self.send_response(code)
        self.send_header("Content-Type", "application/json" if not isinstance(body, bytes) else "text/plain")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        body = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
        rec = {"path": self.path, "has_api_key": bool(self.headers.get("x-api-key"))}
        if self.path == "/v1/messages":
            text = body["messages"][0]["content"]
            m = re.search(r"Email-ID: (\S+)", text)
            ans = ANSWERS.get(m.group(1) if m else "", {})
            rec.update(email_id=m and m.group(1), model=body.get("model"))
            if not self.headers.get("x-api-key"):
                code, resp = 401, {"type": "error", "error": {"type": "authentication_error", "message": "x-api-key header is required"}}
            elif "_simulate_http_status" in ans:
                code = ans["_simulate_http_status"]
                resp = {"type": "error", "error": {"type": "overloaded_error", "message": "Overloaded"}}
            else:
                code, resp = 200, {"id": "msg_standin_" + (m.group(1) if m else "x"), "type": "message", "role": "assistant",
                                   "model": body.get("model"), "stop_reason": "end_turn",
                                   "content": [{"type": "text", "text": json.dumps(ans)}],
                                   "usage": {"input_tokens": len(text) // 4 + 420, "output_tokens": len(json.dumps(ans)) // 4}}
        elif re.match(r"^/v4/spreadsheets/[^/]+/values/[^/]+:append", self.path):
            rows = body.get("values", [])
            with open(OUT / "sheet_log.csv", "a", newline="") as fh:
                csv.writer(fh).writerows(rows)
            n = sum(1 for _ in open(OUT / "sheet_log.csv")) - 1
            code, resp = 200, {"spreadsheetId": "demo", "updates": {"updatedRange": f"Inbox!A{n + 1}:O{n + 1}", "updatedRows": len(rows)}}
        elif self.path == "/slack/webhook":
            with open(OUT / "slack_messages.jsonl", "a") as fh:
                fh.write(json.dumps(body, ensure_ascii=False) + "\n")
            code, resp = 200, b"ok"
        else:
            code, resp = 404, {"error": "unknown path"}
        rec["status"] = code
        with open(OUT / "requests.jsonl", "a") as fh:
            fh.write(json.dumps(rec) + "\n")
        self.reply(code, resp)


print(f"stand-in listening on http://127.0.0.1:{PORT}", flush=True)
ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
