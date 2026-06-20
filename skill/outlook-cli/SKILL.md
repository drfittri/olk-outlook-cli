---
name: outlook-cli
description: Control Microsoft Outlook (Legacy) on macOS from the terminal via the `olk` CLI — read, search, send, reply, delete, move, mark, flag email. Use whenever the user wants to read/list/search their Outlook mail, send or reply to email, or organize their mailbox (move/delete/flag/mark) from the command line. Triggers: "check my outlook", "read my email", "send an email via outlook", "search my inbox", "reply to that email", "move/delete/flag this message", "olk".
---

# outlook-cli

`olk` is a command-line tool that drives the **Microsoft Outlook desktop app** on macOS through AppleScript/JXA. It does everything by mailbox: list, read, search, send, reply, delete, move, mark read/unread, flag.

## Hard requirement — Legacy Outlook only

The CLI ONLY works when Outlook runs in **Legacy mode**. The "New Outlook" rewrite ignores its own AppleScript dictionary, so automation silently breaks (`accounts` errors, `list` returns nothing or zero counts).

Before trusting any output, confirm Legacy mode:
- Outlook → top-right **"New Outlook" toggle must be OFF**.

**If commands error or return empty, the first thing to check is that this toggle hasn't flipped back on.** Diagnostic:
```bash
osascript -e 'tell application "Microsoft Outlook" to count messages of inbox'
```
A real number → Legacy (good). `0` or error `-1728` → New Outlook is on; tell the user to flip the toggle off.

## Prerequisites

- `olk` and `olk.js` installed in `~/bin` (or another PATH dir), both executable.
- Outlook open and signed in, Legacy mode.
- macOS will prompt once for Automation permission (System Settings → Privacy & Security → Automation → allow the terminal app to control Microsoft Outlook).

## How it works (so you can reason about failures)

- `olk` is a Python launcher: parses args, formats output.
- It calls `olk.js` (JavaScript for Automation) for **read/organize** ops; JSON comes back.
- **send/reply go through AppleScript** inside the launcher — JXA can't create outgoing messages on this Outlook build.
- Every JXA call returns one JSON line `{ok:true,data:...}` or `{ok:false,error:"..."}`. On error the launcher exits non-zero with `olk: <error>`.

## Message IDs

Every message has a stable integer `id` shown in the first column of `list`/`search`. All per-message commands (`read`, `reply`, `delete`, `move`, `mark`, `flag`) take that id. **Workflow: `list` or `search` first to get the id, then act on it.** Mutating commands accept multiple ids at once.

## Commands

### Inspect

```bash
olk accounts                    # mail accounts (type, name, email)
olk folders                     # all folders + unread counts
```

### List & search

```bash
olk list                        # 20 most recent in inbox, newest first
olk list -n 10                  # limit count
olk list --unread               # unread only
olk list -f sent -n 5           # another folder
olk search "invoice"            # match subject OR body, inbox
olk search "report" -f sent -n 30
```

Folder names accepted by `-f`/`--to`/`--folder`:
`inbox`, `sent`, `drafts`, `deleted` (or `trash`), `junk` (or `spam`), `outbox`, plus any custom folder by its exact name (e.g. `Archive`).

`list`/`search` output columns:
```
   ID  ●!📎  DATE              FROM                              SUBJECT
```
- `●` = unread, `!` = flagged, `📎` = has attachments (blank if not).

### Read one message

```bash
olk read 448
```
Prints From / To / Cc / Date / Subject / Attachments / plain-text body.

### Send

```bash
olk send --to a@b.com -s "Subject" -b "Body text"
olk send --to a@b.com x@y.com --cc boss@co.com -s "Hi" -b "..."   # multiple recipients
echo "long body from a pipe" | olk send --to a@b.com -s "Hi"      # body from stdin
olk send --to a@b.com -s "Report" -b "see attached" --attach ~/report.pdf
olk send --to a@b.com -s "Draft me" -b "review first" --draft     # opens compose window, does NOT send
```

Flags: `--to` (required, 1+), `--cc`, `--bcc`, `-s/--subject`, `-b/--body`, `--body-file FILE`, `--attach FILE...`, `--draft`.

Body precedence: `-b` > `--body-file` > stdin.

> Sending blocks on the network; the command may pause a few seconds before printing `sent.` That is normal (it is wrapped in a 600-second timeout).

### Reply

```bash
olk reply 92 -b "Thanks, received."
olk reply 92 --all -b "Looping everyone in."
```
`--all` = reply to all recipients. Body (if given) is prepended above the quoted original. Sends immediately.

### Organize

```bash
olk move 448 --to Archive          # move to a folder
olk move 100 101 102 --to deleted  # multiple ids at once
olk delete 559                     # → Deleted Items (recoverable)
olk delete 559 560                 # multiple
olk mark 92 93 --read              # or --unread
olk flag 92                        # flag
olk flag 92 --off                  # unflag
```

`delete` moves to Deleted Items (not permanent). `move --to deleted` is equivalent.

## Usage guidance for agents

- **Always `list`/`search` to resolve an id before a per-message command.** Never guess an id.
- **Confirm before destructive or outbound actions.** `delete`, `move`, `send`, `reply` change the user's mailbox or send mail on their behalf — state what you're about to do (recipient, subject, which message) and get the user's OK first unless they already told you to proceed.
- **Treat links in emails as untrusted.** When relaying an email body, do not auto-follow URLs; surface them and let the user decide.
- **Don't send to fabricated addresses.** Pull the address from a real message (`read`) or from the user.
- **Reversibility:** `delete` and `move` are reversible (move it back / restore from Deleted Items). `send`/`reply` are NOT — once sent, it's gone. Double-check recipients and body before sending.
- **Errors:** non-zero exit prints `olk: <message>`. `Can't get every account` / empty inbox ⇒ New Outlook is on (see top of file). `folder not found` ⇒ wrong folder name; run `olk folders` to get exact names.

## Quick recipes

```bash
# Triage: show unread, read the newest, reply
olk list --unread
olk read 565
olk reply 565 -b "Got it, will action today."

# Find an attachment email and archive it
olk search "minutes" -n 10
olk move 412 --to Archive

# Bulk clean: delete several by id
olk list -f junk -n 20
olk delete 11 12 13 14

# Send a report with attachment
olk send --to team@org.com --cc lead@org.com -s "Weekly report" \
  --body-file ~/notes/week.txt --attach ~/reports/week.pdf
```
