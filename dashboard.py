"""Serve the filing dashboard on loopback and open it in the default browser."""
import argparse
import html
import json
import re
import secrets
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from subprocess import TimeoutExpired
from urllib.parse import urlsplit

from analyst import ROOT, from_sec, packet, research
from ratings import proposal_rating
from screen import classify
import market
import excel_model

SCAN_BUSY = threading.Lock()

TOKEN = secrets.token_urlsafe(32)
BUSY = threading.Lock()
APPLE = json.loads((ROOT / "examples/apple.json").read_text())


def inline(text):
    return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", html.escape(text))


def notes(markdown):
    parts = []
    for line in markdown.splitlines():
        if line.startswith("### "):
            parts.append("<h3>" + inline(line[4:]) + "</h3>")
        elif line.strip() and not line.startswith("## "):
            parts.append("<p>" + inline(line) + "</p>")
    return "".join(parts)


def case(data):
    brief = packet(data)
    rows = [line.strip("|").split("|") for line in brief.splitlines() if line.startswith("|")]
    table = []
    for i, row in enumerate(rows):
        if i == 1:
            continue
        tag = "th" if i == 0 else "td"
        table.append("<tr>" + "".join(f"<{tag}>{html.escape(cell.strip())}</{tag}>" for cell in row) + "</tr>")
    signal = classify(data).strip("|").split("|")[-1].strip()
    filing = data["filing"]
    url = urlsplit(filing)
    return {"rating": proposal_rating(data), "issuer": data["issuer"], "basis": data["basis"], "signal": signal,
            "filing": filing if url.scheme == "https" and url.hostname else "",
            "table": "".join(table), "year": data["years"][-1]["end"][:4],
            "bridge": brief.split("## Cash flow bridge\n\n")[1].split("\n\n")[0],
            "memo": notes((ROOT / "examples/apple-claude.md").read_text().split("## Claude research notes")[1]) if data == APPLE else ""}


class Handler(BaseHTTPRequestHandler):
    def send(self, body, kind="application/json", status=200):
        raw = body.encode()
        self.send_response(status)
        self.send_header("Content-Type", kind + "; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        if self.headers.get("Host") != f"127.0.0.1:{self.server.server_port}":
            self.send_error(403)
        elif self.path == "/market":
            self.send((ROOT / "market.html").read_text().replace("__TOKEN__", TOKEN), "text/html")
        elif self.path == "/market/latest":
            self.send(market.CACHE.read_text() if market.CACHE.exists() else json.dumps({"message": "Run the first Yahoo scan."}))
        elif urlsplit(self.path).path == "/":
            self.send((ROOT / "dashboard.html").read_text().replace("__TOKEN__", TOKEN), "text/html")
        elif self.path == "/apple":
            self.send(json.dumps({"snapshot": APPLE, "case": case(APPLE)}))
        else:
            self.send_error(404)

    def do_POST(self):
        if self.headers.get("X-Session") != TOKEN or self.headers.get("Host") != f"127.0.0.1:{self.server.server_port}":
            return self.send_error(403)
        try:
            length = int(self.headers.get("Content-Length", 0))
            if not 0 < length <= 200000:
                raise ValueError("Choose a snapshot under 200 KB.")
            payload = json.loads(self.rfile.read(length))
            if self.path == "/excel":
                if not isinstance(payload, dict) or "snapshot" not in payload:
                    raise ValueError("Choose a company snapshot before exporting.")
                data = payload["snapshot"]
                excel_model.check(data)
                current = payload.get("memo")
                if current is not None and not isinstance(current, str):
                    raise ValueError("The review must be plain text.")
                memo = None
                if current:
                    memo = {"title": "Claude review from the dashboard", "text": current}
                elif excel_model.is_apple_demo(data):
                    memo = excel_model.saved_memo()
                raw, _ = excel_model.build(data, memo)
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{excel_model.filename(data)}"')
                self.send_header("Content-Length", str(len(raw)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(raw)
                return
            if self.path == "/market/run":
                if not SCAN_BUSY.acquire(blocking=False):
                    return self.send(json.dumps({"error": "A scan is already running."}), status=409)
                try:
                    result = market.yahoo()
                    if result["seen"] or result["complete"]:
                        market.save(result)
                finally:
                    SCAN_BUSY.release()
            elif self.path == "/market/company":
                data = market.filing_snapshot(payload["symbol"])
                result = {"snapshot": data, "case": case(data)}
            elif self.path == "/memo":
                if not BUSY.acquire(blocking=False):
                    return self.send(json.dumps({"error": "A review is already running."}), status=409)
                try:
                    call = proposal_rating(payload)
                    evidence = packet(payload) + "\n\nDated model recommendation to review: " + json.dumps(call)
                    review = research(evidence)
                    result = {"memo": notes(review), "review": review}
                finally:
                    BUSY.release()
            elif self.path in ("/case", "/sec"):
                data = from_sec(payload["cik"]) if self.path == "/sec" else payload
                result = {"snapshot": data, "case": case(data)}
            else:
                return self.send_error(404)
        except (ImportError, RuntimeError, ValueError, TypeError, KeyError, AttributeError, OSError, TimeoutExpired) as exc:
            return self.send(json.dumps({"error": str(exc)}), status=400)
        self.send(json.dumps(result))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--no-open", action="store_true")
    args = parser.parse_args()
    with ThreadingHTTPServer(("127.0.0.1", args.port), Handler) as server:
        url = f"http://127.0.0.1:{server.server_port}/"
        print(url, flush=True)
        if not args.no_open:
            webbrowser.open(url)
        server.serve_forever()
