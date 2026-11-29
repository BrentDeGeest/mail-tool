# Mail-Tool

Clean up and organise a large Outlook.com mailbox safely, using the Microsoft Graph API.

I had about 25,000 mails in my Outlook inbox, mostly newsletters, promotions and old notifications, mixed in with receipts, contracts and account mail I needed to keep. Cleaning that by hand was far too slow, so I built this tool together with AI coding agents (Claude Code and OpenAI Codex): I set the rules and checked every result, and the agents helped write and test the code.

**Result:** inbox went from **24,764 to 2,880 mails**, with nothing permanently deleted and the uncertain cases left for a human to decide.

<img src="docs/swipe-demo.jpg" alt="Mail Swipe review app in demo mode" width="300" align="right">

## Features

- **Inventory**: downloads only subject, sender, date and categories (no mail bodies) for fast local analysis.
- **Top senders**: finds the biggest sources of clutter in seconds.
- **Rules**: per sender, trash everything, trash only matching subjects, or trash everything *except* matching subjects (so a shop's promos go but its receipts stay).
- **Tagging**: sorts kept mail into Outlook categories (Work, Money & Government, Orders & Receipts, ...).
- **Mail Swipe**: a small web app to review uncertain mails one by one: swipe left to delete, right to keep. Works on a phone on the same Wi-Fi through a QR code with a secret key.

## Safety by design

The tool works on real, important mail, so mistakes had to be cheap:

- **No permanent delete.** There is no code that deletes permanently. "Trash" moves mail to Deleted Items, which Outlook keeps for 30 days.
- **Dry run first.** Every command that changes something only shows what it *would* do, unless you add `--apply`.
- **Human in the loop.** Mail that the rules aren't sure about gets a `Review - Uncertain` category instead of being deleted.
- **Audit log.** Every applied change is written to `data/actions-log.jsonl`.
- **Least privilege.** Only `Mail.ReadWrite` and `User.Read` permissions. It cannot send mail. Your password is only typed on Microsoft's own sign-in page.

## Getting started

Requires Python 3.10+ and a personal Microsoft account (Outlook.com / Hotmail / Live).

```bash
pip install -r requirements.txt
copy config.example.json config.json
python mailtool.py login        # sign in once with a device code on microsoft.com/link
python mailtool.py whoami
```

`config.example.json` uses Microsoft's public "Graph Command Line Tools" app, so no app registration is needed.

## Typical workflow

```bash
python mailtool.py inventory                         # scan the inbox (metadata only)
python mailtool.py senders --before 2025-01-01       # who sends the most old mail?
python mailtool.py find --sender news@example.com --not-subject "order|receipt|invoice"
python mailtool.py trash                             # dry run: shows what would move
python mailtool.py trash --apply                     # move to Deleted Items
python mailtool.py review-queue                      # export uncertain mails
python swipe_server.py                               # review them in the browser
```

For bigger clean-ups, write a rule file. See [`rules/example_rules.py`](rules/example_rules.py).

Try the review app without touching any mailbox:

```bash
python swipe_server.py --demo
```

## Project structure

| Path | What it does |
|---|---|
| `mailtool.py` | Command-line tool: sign-in, inventory, find, trash, tag |
| `swipe_server.py` + `swipe/` | Mail Swipe review web app (Python HTTP server + one HTML page) |
| `rules/example_rules.py` | Example of a rule-based clean-up round |
| `open-phone-access.example.ps1` | Optional: allow your phone to reach Mail Swipe on a private home network |

## What I learned

- Working with a real API (Microsoft Graph): OAuth device-code sign-in, paging, batching and rate limits (HTTP 429).
- Writing rules that are precise enough: one sender often sends both clutter and important mail, so filtering by subject matters.
- Directing AI agents on a real task: splitting the work, reviewing their output and adding safety checks before anything touches real data.

## License

[MIT](LICENSE)
