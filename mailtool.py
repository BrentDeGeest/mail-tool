"""
mailtool - fast, safe Outlook.com cleanup through Microsoft Graph.

Safety by design:
  * There is NO permanent-delete code in this file. "trash" = move to Deleted Items
    (Outlook empties that after 30 days, so mistakes can be undone until then).
  * Every change command is a DRY RUN unless you add --apply.
  * Every applied change is logged to data/actions-log.jsonl.

Commands (python mailtool.py <command> --help for details):
  login         sign in once in your browser (device code); token is cached locally
  whoami        show which mailbox is connected
  folders       list mail folders with item counts
  inventory     download subject/sender/date/category info for a folder (no bodies)
  senders       top senders from the inventory (find bulk clutter fast)
  find          pick messages from the inventory by sender/subject/date -> selection file
  trash         move a selection to Deleted Items (batched 20 per request)
  tag           add an Outlook category to a selection (keeps existing categories)
  review-queue  export the "Review - Uncertain" mails (for the swipe app)
"""
import argparse
import collections
import datetime as dt
import json
import re
import sys
import time
from pathlib import Path

import msal
import requests

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
CONFIG = ROOT / "config.json"
TOKEN_CACHE = ROOT / ".token-cache.json"
LOG = DATA / "actions-log.jsonl"
GRAPH = "https://graph.microsoft.com/v1.0"
SCOPES = ["Mail.ReadWrite", "User.Read"]
SELECT = "id,subject,from,receivedDateTime,isRead,categories,parentFolderId,hasAttachments"
REVIEW_CATEGORY = "Review - Uncertain"

sys.stdout.reconfigure(encoding="utf-8")


# ---------------------------------------------------------------- auth
def load_config():
    if not CONFIG.exists():
        sys.exit("config.json missing. Copy config.example.json to config.json and paste your client_id (see SETUP.md).")
    cfg = json.loads(CONFIG.read_text(encoding="utf-8"))
    if not cfg.get("client_id") or "PASTE" in cfg["client_id"]:
        sys.exit("Put your app's client_id in config.json (see SETUP.md).")
    return cfg


def get_app():
    cfg = load_config()
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE.exists():
        cache.deserialize(TOKEN_CACHE.read_text(encoding="utf-8"))
    app = msal.PublicClientApplication(
        cfg["client_id"],
        authority=f"https://login.microsoftonline.com/{cfg.get('authority', 'consumers')}",
        token_cache=cache,
    )
    return app, cache


def save_cache(cache):
    if cache.has_state_changed:
        TOKEN_CACHE.write_text(cache.serialize(), encoding="utf-8")


def get_token(interactive=False):
    app, cache = get_app()
    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if not result:
        if not interactive:
            sys.exit("Not signed in (or sign-in expired). Run: python mailtool.py login")
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            sys.exit(f"Could not start sign-in: {flow.get('error_description', flow)}")
        print(flow["message"], flush=True)
        result = app.acquire_token_by_device_flow(flow)
    save_cache(cache)
    if "access_token" not in result:
        sys.exit(f"Sign-in failed: {result.get('error')}: {result.get('error_description')}")
    return result["access_token"]


class Graph:
    def __init__(self):
        self.s = requests.Session()
        self.s.headers["Authorization"] = f"Bearer {get_token()}"

    def call(self, method, url, **kw):
        if url.startswith("/"):
            url = GRAPH + url
        for attempt in range(6):
            r = self.s.request(method, url, timeout=60, **kw)
            if r.status_code == 401 and attempt == 0:  # token expired (lives ~1h): refresh silently, retry
                self.s.headers["Authorization"] = f"Bearer {get_token()}"
                continue
            if r.status_code in (429, 503, 504):
                wait = int(r.headers.get("Retry-After", 2 ** attempt))
                print(f"  throttled, waiting {wait}s...", flush=True)
                time.sleep(wait)
                continue
            if r.status_code >= 400:
                raise RuntimeError(f"{method} {url} -> {r.status_code}: {r.text[:500]}")
            return r.json() if r.content else {}
        raise RuntimeError(f"Gave up after repeated throttling: {method} {url}")

    def pages(self, url, params=None):
        data = self.call("GET", url, params=params)
        while True:
            yield from data.get("value", [])
            nxt = data.get("@odata.nextLink")
            if not nxt:
                return
            data = self.call("GET", nxt)

    def batch(self, requests_list):
        """Send up to 20 sub-requests in one HTTP call; retries throttled ones."""
        pending = {str(i): r for i, r in enumerate(requests_list)}
        results = {}
        for attempt in range(6):
            if not pending:
                break
            body = {"requests": [dict(id=k, **v) for k, v in pending.items()]}
            resp = self.call("POST", "/$batch", json=body)
            retry_after = 0
            for item in resp.get("responses", []):
                if item["status"] in (429, 503, 504):
                    retry_after = max(retry_after, int((item.get("headers") or {}).get("Retry-After", 2 ** attempt)))
                    continue
                results[item["id"]] = item
                pending.pop(item["id"], None)
            if pending:
                print(f"  {len(pending)} throttled in batch, waiting {retry_after}s...", flush=True)
                time.sleep(retry_after or 2)
        for k in pending:
            results[k] = {"id": k, "status": 429, "body": {"error": "gave up after throttling"}}
        return [results[str(i)] for i in range(len(requests_list))]


# ---------------------------------------------------------------- helpers
def log_action(entry):
    DATA.mkdir(exist_ok=True)
    entry["at"] = dt.datetime.now().isoformat(timespec="seconds")
    with LOG.open("a", encoding="utf-8") as f:
        f.write(json.dumps(entry, ensure_ascii=False) + "\n")


def inventory_path(folder):
    return DATA / f"inventory-{folder.lower().replace(' ', '_')}.jsonl"


def load_inventory(folder):
    p = inventory_path(folder)
    if not p.exists():
        sys.exit(f"No inventory for '{folder}' yet. Run: python mailtool.py inventory --folder {folder}")
    return [json.loads(l) for l in p.open(encoding="utf-8-sig") if l.strip()]


def sender(m):
    return ((m.get("from") or {}).get("emailAddress") or {}).get("address", "").lower()


def chunks(seq, n):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


# ---------------------------------------------------------------- commands
def cmd_login(a):
    get_token(interactive=True)
    me = Graph().call("GET", "/me", params={"$select": "displayName,userPrincipalName,mail"})
    print(f"Signed in as {me.get('userPrincipalName') or me.get('mail')}")


def cmd_whoami(a):
    me = Graph().call("GET", "/me", params={"$select": "displayName,userPrincipalName,mail"})
    print(me.get("userPrincipalName") or me.get("mail"))


def cmd_folders(a):
    g = Graph()
    for f in g.pages("/me/mailFolders", {"$top": 100, "includeHiddenFolders": "false"}):
        print(f"{f['totalItemCount']:>7}  {f['unreadItemCount']:>6} unread  {f['displayName']}")


def cmd_inventory(a):
    g = Graph()
    DATA.mkdir(exist_ok=True)
    out = inventory_path(a.folder)
    n = 0
    start = time.time()
    with out.open("w", encoding="utf-8") as f:
        for m in g.pages(f"/me/mailFolders/{a.folder}/messages",
                         {"$select": SELECT, "$top": 1000, "$orderby": "receivedDateTime desc"}):
            f.write(json.dumps(m, ensure_ascii=False) + "\n")
            n += 1
            if n % 1000 == 0:
                print(f"  {n} messages...", flush=True)
    print(f"Saved {n} messages from '{a.folder}' to {out.name} in {time.time() - start:.0f}s")


def cmd_senders(a):
    inv = load_inventory(a.folder)
    if a.before:
        inv = [m for m in inv if m["receivedDateTime"] < a.before]
    counts = collections.Counter(sender(m) for m in inv)
    unread = collections.Counter(sender(m) for m in inv if not m.get("isRead"))
    sample = {}
    for m in inv:
        sample.setdefault(sender(m), m.get("subject") or "")
    print(f"{'count':>6} {'unread':>6}  sender  |  example subject")
    for s, c in counts.most_common(a.top):
        print(f"{c:>6} {unread[s]:>6}  {s}  |  {sample[s][:70]}")


def cmd_find(a):
    inv = load_inventory(a.folder)
    sel = []
    for m in inv:
        s, subj, when = sender(m), m.get("subject") or "", m["receivedDateTime"]
        if a.sender and not any(x.lower() == s for x in a.sender):
            continue
        if a.sender_contains and a.sender_contains.lower() not in s:
            continue
        if a.subject and not re.search(a.subject, subj, re.I):
            continue
        if a.not_subject and re.search(a.not_subject, subj, re.I):
            continue
        if a.before and when >= a.before:
            continue
        if a.after and when < a.after:
            continue
        if a.category and a.category not in (m.get("categories") or []):
            continue
        if not a.include_tagged and (m.get("categories") or []) and not a.category:
            continue  # already sorted by earlier passes: leave alone by default
        if a.read_only and not m.get("isRead"):
            continue
        sel.append(m)
    out = Path(a.out) if a.out else DATA / "selection.json"
    out.write_text(json.dumps({"folder": a.folder, "query": vars(a) | {"func": None}, "messages": sel},
                              ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{len(sel)} messages match -> {out.name}")
    subj_counts = collections.Counter((m.get("subject") or "")[:80] for m in sel)
    for subj, c in subj_counts.most_common(a.show):
        print(f"  {c:>4}x  {subj}")
    if len(subj_counts) > a.show:
        print(f"  ... and {len(subj_counts) - a.show} more different subjects")


def load_selection(path):
    p = Path(path) if path else DATA / "selection.json"
    if not p.exists():
        sys.exit(f"Selection {p} not found. Run 'find' first.")
    return json.loads(p.read_text(encoding="utf-8"))


def cmd_trash(a):
    sel = load_selection(a.selection)
    msgs = sel["messages"]
    if a.limit:
        msgs = msgs[:a.limit]
    print(f"{'WOULD MOVE' if not a.apply else 'Moving'} {len(msgs)} messages to Deleted Items.")
    if not a.apply:
        print("Dry run. Add --apply to really do it.")
        return
    g = Graph()
    ok = fail = 0
    for group in chunks(msgs, 20):
        reqs = [{"method": "POST", "url": f"/me/messages/{m['id']}/move",
                 "headers": {"Content-Type": "application/json"},
                 "body": {"destinationId": "deleteditems"}} for m in group]
        for m, r in zip(group, g.batch(reqs)):
            good = 200 <= r["status"] < 300
            ok += good
            fail += not good
            log_action({"action": "trash", "ok": good, "status": r["status"], "id": m["id"],
                        "new_id": (r.get("body") or {}).get("id"), "sender": sender(m),
                        "subject": m.get("subject"), "received": m["receivedDateTime"]})
        print(f"  {ok} moved, {fail} failed", flush=True)
    print(f"Done: {ok} moved to Deleted Items, {fail} failed. Logged to {LOG.name}.")


def cmd_tag(a):
    sel = load_selection(a.selection)
    msgs = sel["messages"]
    print(f"{'WOULD TAG' if not a.apply else 'Tagging'} {len(msgs)} messages with '{a.category}'.")
    if not a.apply:
        print("Dry run. Add --apply to really do it.")
        return
    g = Graph()
    ok = fail = 0
    for group in chunks(msgs, 20):
        reqs = []
        for m in group:
            cats = list(dict.fromkeys((m.get("categories") or []) + [a.category]))
            reqs.append({"method": "PATCH", "url": f"/me/messages/{m['id']}",
                         "headers": {"Content-Type": "application/json"},
                         "body": {"categories": cats}})
        for m, r in zip(group, g.batch(reqs)):
            good = 200 <= r["status"] < 300
            ok += good
            fail += not good
            log_action({"action": "tag", "category": a.category, "ok": good, "status": r["status"],
                        "id": m["id"], "sender": sender(m), "subject": m.get("subject")})
        print(f"  {ok} tagged, {fail} failed", flush=True)
    print(f"Done: {ok} tagged, {fail} failed.")


def cmd_review_queue(a):
    g = Graph()
    flt = f"categories/any(c:c eq '{REVIEW_CATEGORY}')"
    msgs = list(g.pages("/me/messages", {"$filter": flt, "$select": SELECT + ",bodyPreview", "$top": 200}))
    out = DATA / "review-queue.json"
    DATA.mkdir(exist_ok=True)
    out.write_text(json.dumps(msgs, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{len(msgs)} messages marked '{REVIEW_CATEGORY}' -> {out.name}")


# ---------------------------------------------------------------- cli
def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("login").set_defaults(func=cmd_login)
    sub.add_parser("whoami").set_defaults(func=cmd_whoami)
    sub.add_parser("folders").set_defaults(func=cmd_folders)

    s = sub.add_parser("inventory")
    s.add_argument("--folder", default="inbox", help="well-known name (inbox, deleteditems, junkemail, archive) or folder id")
    s.set_defaults(func=cmd_inventory)

    s = sub.add_parser("senders")
    s.add_argument("--folder", default="inbox")
    s.add_argument("--top", type=int, default=50)
    s.add_argument("--before", help="only count mail received before this date, e.g. 2025-01-01")
    s.set_defaults(func=cmd_senders)

    s = sub.add_parser("find")
    s.add_argument("--folder", default="inbox")
    s.add_argument("--sender", action="append", help="exact sender address (repeatable)")
    s.add_argument("--sender-contains", help="part of the sender address, e.g. 'gog.com'")
    s.add_argument("--subject", help="regex the subject must match (case-insensitive)")
    s.add_argument("--not-subject", help="regex the subject must NOT match, e.g. 'order|receipt|bestelling|factuur'")
    s.add_argument("--before", help="received before date, e.g. 2025-01-01")
    s.add_argument("--after", help="received on/after date")
    s.add_argument("--category", help="only messages that have this category")
    s.add_argument("--include-tagged", action="store_true", help="also include mail that already has categories")
    s.add_argument("--read-only", action="store_true", help="skip unread mail")
    s.add_argument("--show", type=int, default=25, help="how many distinct subjects to preview")
    s.add_argument("--out", help="selection file (default data/selection.json)")
    s.set_defaults(func=cmd_find)

    s = sub.add_parser("trash")
    s.add_argument("--selection")
    s.add_argument("--limit", type=int, help="only the first N (handy for a test run)")
    s.add_argument("--apply", action="store_true")
    s.set_defaults(func=cmd_trash)

    s = sub.add_parser("tag")
    s.add_argument("--selection")
    s.add_argument("--category", required=True)
    s.add_argument("--apply", action="store_true")
    s.set_defaults(func=cmd_tag)

    sub.add_parser("review-queue").set_defaults(func=cmd_review_queue)

    a = p.parse_args()
    a.func(a)


if __name__ == "__main__":
    main()
