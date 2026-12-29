"""
Mail Swipe: review your "Review - Uncertain" Outlook mails one card at a time.
  swipe left  / ←  = move to Deleted Items (kept 30 days by Outlook)
  swipe right / →  = keep (removes the Review tag, optionally files it in a category)
  Z / Undo         = undo the last decision

Run:  python swipe_server.py          (real mailbox, PC + phone on the same Wi-Fi)
      python swipe_server.py --demo   (fake mails, touches nothing)
      python swipe_server.py --local  (this PC only)
Then open http://localhost:8765. On the PC, the phone button shows a QR code for your phone.
Phones need the secret key in that QR link; without it the server refuses everything.
"""
import json
import os
import secrets
import socket
import sys
import threading
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from urllib.parse import urlparse, parse_qs

ROOT = Path(__file__).resolve().parent
PAGE = ROOT / "swipe" / "index.html"
ICONS = {"/manifest.webmanifest": ("manifest.webmanifest", "application/manifest+json"),
         **{f"/icons/{n}.png": (f"icons/{n}.png", "image/png") for n in ("icon-192", "icon-512", "maskable-512", "apple-touch-icon")}}
PORT = int(os.environ.get("MAILSWIPE_PORT", 8765))  # a second copy (e.g. --demo) can run on another port
REVIEW = "Review - Uncertain"
CATEGORIES = ["Work & Applications", "Money & Government", "Orders & Receipts",
              "Accounts & Security", "Personal & Important", "Subscriptions & Services"]
SELECT = "id,subject,from,receivedDateTime,bodyPreview,webLink,categories,isRead,hasAttachments"
DEMO = "--demo" in sys.argv
LAN = "--local" not in sys.argv
TOKEN_FILE = ROOT / "data" / "swipe-key.txt"
LOCAL_IPS = ("127.0.0.1", "::1", "::ffff:127.0.0.1")


def load_key():
    """A random secret that phones need (stays the same, so a home-screen shortcut keeps working)."""
    TOKEN_FILE.parent.mkdir(exist_ok=True)
    if not TOKEN_FILE.exists():
        TOKEN_FILE.write_text(secrets.token_urlsafe(18), encoding="utf-8")
    return TOKEN_FILE.read_text(encoding="utf-8").strip()


def lan_ip():
    """The PC's address on the home network (no data is sent, this only asks Windows which route it would use)."""
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("192.168.1.1", 1))
            return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"


KEY = load_key()


# ------------------------------------------------------------------ backends
class GraphBackend:
    def __init__(self):
        import mailtool
        self.mt = mailtool
        self.g = mailtool.Graph()
        self.lock = threading.Lock()

    def queue(self):
        flt = f"categories/any(c:c eq '{REVIEW}')"
        msgs = list(self.g.pages("/me/mailFolders/inbox/messages",
                                 {"$filter": flt, "$select": SELECT, "$top": 200}))
        msgs.sort(key=lambda m: m["receivedDateTime"], reverse=True)
        return msgs

    def body(self, mid):
        r = self.g.s.get(f"{self.mt.GRAPH}/me/messages/{mid}",
                         params={"$select": "body"},
                         headers={"Prefer": 'outlook.body-content-type="text"'}, timeout=60)
        r.raise_for_status()
        return (r.json().get("body") or {}).get("content", "")

    def trash(self, m):
        with self.lock:
            r = self.g.call("POST", f"/me/messages/{m['id']}/move", json={"destinationId": "deleteditems"})
        self.mt.log_action({"action": "swipe-trash", "ok": True, "id": m["id"], "new_id": r.get("id"),
                            "sender": sender(m), "subject": m.get("subject")})
        return r.get("id")

    def restore(self, new_id, m):
        with self.lock:
            r = self.g.call("POST", f"/me/messages/{new_id}/move", json={"destinationId": "inbox"})
        self.mt.log_action({"action": "swipe-undo-trash", "ok": True, "id": new_id, "new_id": r.get("id"),
                            "sender": sender(m), "subject": m.get("subject")})
        return r.get("id")

    def set_categories(self, mid, cats, m, action):
        with self.lock:
            self.g.call("PATCH", f"/me/messages/{mid}", json={"categories": cats})
        self.mt.log_action({"action": action, "ok": True, "id": mid, "categories": cats,
                            "sender": sender(m), "subject": m.get("subject")})


class DemoBackend:
    def __init__(self):
        self.n = 0
        samples = [
            ("hello@example-shop.com", "Your order has shipped", "Good news! Your order #10423 is on its way and should arrive..."),
            ("news@example-games.com", "Weekend sale: up to 80% off", "Don't miss our biggest sale of the season, ending Sunday..."),
            ("noreply@example-jobs.com", "Your profile was created", "Welcome! Your profile is ready. You can now apply for..."),
            ("legal@example-bank.com", "We're updating our terms", "We are making changes to our terms and conditions starting..."),
            ("support@example-cloud.com", "Storage almost full", "You have used 95% of your storage. Upgrade or remove files..."),
        ]
        self.msgs = [{"id": f"demo{i}", "subject": s, "from": {"emailAddress": {"address": a, "name": a.split("@")[0]}},
                      "receivedDateTime": f"2025-0{i + 1}-1{i}T10:00:00Z", "bodyPreview": b, "webLink": "",
                      "categories": [REVIEW], "isRead": i % 2 == 0, "hasAttachments": False}
                     for i, (a, s, b) in enumerate(samples)]

    def queue(self):
        return [dict(m) for m in self.msgs]

    def body(self, mid):
        m = next((x for x in self.msgs if x["id"] == mid), None)
        return (m["bodyPreview"] + "\n\n(demo mail, full text would be here)") if m else ""

    def trash(self, m):
        self.n += 1
        return f"{m['id']}-trashed{self.n}"

    def restore(self, new_id, m):
        return m["id"]

    def set_categories(self, mid, cats, m, action):
        pass


def sender(m):
    return ((m.get("from") or {}).get("emailAddress") or {}).get("address", "")


backend = DemoBackend() if DEMO else GraphBackend()
history = []  # undo stack: (kind, message_dict, extra)


# ------------------------------------------------------------------ http
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send_json(self, obj, code=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def body_json(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n) or b"{}")

    # ---- access: this PC always, other devices only with the secret key (cookie set from the QR link)
    def is_local(self):
        return self.client_address[0] in LOCAL_IPS

    def allowed(self):
        if self.is_local():
            return True
        for part in (self.headers.get("Cookie") or "").split(";"):
            k, _, v = part.strip().partition("=")
            if k == "mailswipe" and secrets.compare_digest(v, KEY):
                return True
        return False

    def refuse(self):
        data = ("<meta name=viewport content='width=device-width'><body style='background:#14161a;color:#d9dde3;"
                "font:16px system-ui;padding:24px'><h3>Mail Swipe</h3>Scan the QR code from the PC "
                "(phone button at the top of the page) to open this.</body>").encode()
        self.send_response(403)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        if u.path == "/" and q.get("k") and secrets.compare_digest(q["k"][0], KEY):
            # phone opened the QR link: remember the key in a cookie for a year, drop it from the address bar
            self.send_response(303)
            self.send_header("Set-Cookie", f"mailswipe={KEY}; Max-Age=31536000; Path=/; SameSite=Lax; HttpOnly")
            self.send_header("Location", "/")
            self.end_headers()
            return
        if u.path in ICONS:  # only the app's own icon, so a home-screen shortcut can show it without the key
            name, kind = ICONS[u.path]
            data = (PAGE.parent / name).read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", kind)
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        if not self.allowed():
            return self.refuse()
        try:
            if u.path == "/api/phone":
                if not self.is_local():
                    return self.send_json({"error": "only on the PC"}, 403)
                ip = lan_ip()
                self.send_json({"lan": LAN, "url": f"http://{ip}:{PORT}/?k={KEY}", "ip": ip})
            elif u.path in ("/", "/index.html"):
                data = PAGE.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            elif u.path == "/api/queue":
                self.send_json({"demo": DEMO, "categories": CATEGORIES, "messages": backend.queue()})
            elif u.path == "/api/body":
                mid = parse_qs(u.query).get("id", [""])[0]
                self.send_json({"text": backend.body(mid)})
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as e:  # keep the app alive, show the error in the page
            self.send_json({"error": str(e)}, 500)

    def do_POST(self):
        u = urlparse(self.path)
        if not self.allowed():
            return self.refuse()
        try:
            req = self.body_json()
            if u.path == "/api/decide":
                m, action = req["message"], req["action"]
                prev = list(m.get("categories") or [])
                try:
                    if action == "trash":
                        new_id = backend.trash(m)
                        history.append(("trash", m, new_id))
                    elif action == "keep":
                        cats = [c for c in prev if c != REVIEW]
                        if req.get("category") and req["category"] not in cats:
                            cats.append(req["category"])
                        backend.set_categories(m["id"], cats, m, "swipe-keep")
                        history.append(("keep", m, prev))
                    else:
                        raise ValueError("unknown action")
                except RuntimeError as e:
                    # already moved from another device (PC vs phone each hold their own copy of the pile)
                    if "ErrorItemNotFound" in str(e) or "-> 404" in str(e):
                        self.send_json({"ok": True, "gone": True})
                        return
                    raise
                self.send_json({"ok": True})
            elif u.path == "/api/undo":
                if not history:
                    self.send_json({"ok": False, "error": "nothing to undo"})
                    return
                kind, m, extra = history.pop()
                if kind == "trash":
                    m = dict(m, id=backend.restore(extra, m))
                else:
                    backend.set_categories(m["id"], extra, m, "swipe-undo-keep")
                    m = dict(m, categories=extra)
                self.send_json({"ok": True, "message": m})
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as e:
            self.send_json({"ok": False, "error": str(e)}, 500)


def main():
    srv = ThreadingHTTPServer(("0.0.0.0" if LAN else "127.0.0.1", PORT), Handler)
    print(f"Mail Swipe {'(DEMO, touches nothing) ' if DEMO else ''}running on http://localhost:{PORT}", flush=True)
    if LAN:
        print(f"Phone (same Wi-Fi): open the page on this PC and tap the phone button for the QR code.", flush=True)
    srv.serve_forever()


if __name__ == "__main__":
    main()
