"""Example rule file: turn an inventory into a trash selection (dry run).

Each rule maps a sender address to one of:
  ("trash_all",)            every mail from this sender is clutter
  ("trash_if", regex)       only mails whose subject matches the regex are clutter
  ("trash_unless", regex)   everything is clutter EXCEPT subjects matching the regex

Mails that already have a category, or that are newer than CUTOFF, are never touched.

Run:   python rules/example_rules.py
Then:  python mailtool.py trash --selection data/example.json            (dry run, shows samples)
       python mailtool.py trash --selection data/example.json --apply    (moves to Deleted Items)

Copy this file, replace the senders with your own (use `python mailtool.py senders`
to find your biggest senders) and always read the dry-run summary before applying.
"""
import collections
import json
import re
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
CUTOFF = "2026-01-01"  # leave recent mail alone
KEEP_WORDS = r"order|receipt|invoice|factuur|bestelling|account|password|security|contract"

RULES = {
    # pure marketing senders: everything goes
    "newsletter@example-shop.com": ("trash_all",),
    "digest@example-forum.com": ("trash_all",),
    # one sender, mixed mail: promos go, receipts and account mail stay
    "info@example-pizza.com": ("trash_unless", KEEP_WORDS),
    "noreply@example-games.com": ("trash_unless", KEEP_WORDS + r"|gift|refund|cloud save"),
    # notifications: only the noisy kind goes
    "notifications@example-social.com": ("trash_if", r"you have new|people you may know|trending"),
}


def sender(m):
    return ((m.get("from") or {}).get("emailAddress") or {}).get("address", "").lower()


def main():
    inv_file = ROOT / "data/inventory-inbox.jsonl"
    if not inv_file.exists():
        sys.exit("Run `python mailtool.py inventory` first.")
    inv = [json.loads(line) for line in open(inv_file, encoding="utf-8-sig") if line.strip()]

    trash, keep, per = [], collections.Counter(), collections.defaultdict(list)
    for m in inv:
        s = sender(m)
        if s not in RULES or m.get("categories") or m["receivedDateTime"] >= CUTOFF:
            continue
        kind, *arg = RULES[s]
        subject = m.get("subject") or ""
        hit = (kind == "trash_all"
               or (kind == "trash_if" and re.search(arg[0], subject, re.I))
               or (kind == "trash_unless" and not re.search(arg[0], subject, re.I)))
        if hit:
            trash.append(m)
            per[s].append(subject)
        else:
            keep[s] += 1

    out = ROOT / "data/example.json"
    out.write_text(json.dumps({"folder": "inbox", "messages": trash}, ensure_ascii=False), encoding="utf-8")
    print(f"Dry run: {len(trash)} to Deleted Items, {sum(keep.values())} kept -> {out}")
    for s in sorted(RULES, key=lambda x: -len(per[x])):
        sample = " || ".join(t[:40] for t, _ in collections.Counter(per[s]).most_common(2))
        print(f"{len(per[s]):5} go  {keep[s]:4} stay  {s[:40]:40} {sample}")


if __name__ == "__main__":
    main()
