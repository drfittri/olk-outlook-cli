# olk — Microsoft Outlook CLI for macOS

Control the **Microsoft Outlook desktop app** on macOS from your terminal: read, list, search, send, reply, delete, move, mark read/unread, and flag email — all by mailbox.

`olk` talks to Outlook through macOS automation (AppleScript / JXA). No cloud setup, no Azure app registration, no API keys — it drives the app you already have signed in.

```text
$ olk list -n 3
   565 ●   2026-06-20 16:40 Jane Doe <jane@example.com>        Re: Weekly report
   562     2026-06-20 16:21 Build Bot <ci@example.com>          Pipeline passed
    92  !  2026-06-20 15:48 Team <team@example.com>             Lunch?
$ olk send --to jane@example.com -s "Thanks" -b "Got it."
sent.
```

---

## Requirements

- **macOS** (uses AppleEvents to control the Outlook app).
- **Microsoft Outlook** for Mac, signed in to your account.
- **Outlook in Legacy mode** (see below — this is mandatory).
- **python3** (preinstalled on macOS; `xcode-select --install` if missing).

---

## ⚠️ Step 1 — Switch Outlook to Legacy mode (required)

The modern **"New Outlook"** rewrite ignores its own AppleScript dictionary, so automation **silently fails** — `olk accounts` errors and `olk list` returns nothing.

1. Open **Microsoft Outlook**.
2. Top-right of the window: turn the **"New Outlook" toggle OFF**.
3. Outlook relaunches in Legacy (Classic) mode.

Verify Legacy mode is active:

```bash
osascript -e 'tell application "Microsoft Outlook" to count messages of inbox'
```

- A number (e.g. `141`) → Legacy mode, good to go.
- `0` or error `-1728` → still New Outlook; flip the toggle off and retry.

> If `olk` ever suddenly stops working, check this toggle first — an Outlook update can flip it back on.

---

## Step 2 — Install

```bash
git clone https://github.com/drfittri/olk-outlook-cli.git
cd olk-outlook-cli
./install.sh
```

`install.sh` copies `olk` and `olk.js` into `~/bin`, makes them executable, and adds `~/bin` to your `PATH` (in `~/.zshrc`). Open a new terminal afterwards (or `source ~/.zshrc`).

<details>
<summary>Manual install (no script)</summary>

```bash
mkdir -p ~/bin
cp bin/olk bin/olk.js ~/bin/
chmod +x ~/bin/olk ~/bin/olk.js
# add to PATH if needed:
echo 'export PATH="$HOME/bin:$PATH"' >> ~/.zshrc
source ~/.zshrc
```
</details>

---

## Step 3 — Grant Automation permission

The **first** `olk` command triggers a macOS prompt asking to let your terminal control "Microsoft Outlook" — click **OK**.

Manage it later under **System Settings → Privacy & Security → Automation**.

Verify everything:

```bash
olk accounts
olk list -n 5
```

---

## Commands

Run `olk -h` or `olk <command> -h` for full help.

### Inspect
```bash
olk accounts            # list mail accounts
olk folders             # list folders + unread counts
```

### List & search
```bash
olk list                # 20 most recent in inbox, newest first
olk list -n 10          # limit
olk list --unread       # unread only
olk list -f sent -n 5   # another folder
olk search "invoice"    # match subject OR body in inbox
olk search "report" -f sent -n 30
```

Output columns:
```
   ID  ●!📎  DATE              FROM                    SUBJECT
```
`●` unread · `!` flagged · `📎` has attachments.

**Folder names:** `inbox`, `sent`, `drafts`, `deleted` (`trash`), `junk` (`spam`), `outbox`, or any custom folder by its exact name (e.g. `Archive`).

### Read
```bash
olk read 448            # From/To/Cc/Date/Subject/Attachments/body
```

### Send
```bash
olk send --to a@b.com -s "Subject" -b "Body"
olk send --to a@b.com x@y.com --cc boss@co.com -s "Hi" -b "..."
echo "piped body" | olk send --to a@b.com -s "Hi"
olk send --to a@b.com -s "Report" -b "see attached" --attach ~/report.pdf
olk send --to a@b.com -s "Review" -b "draft" --draft   # opens compose window, does NOT send
```
Flags: `--to` (required, 1+), `--cc`, `--bcc`, `-s/--subject`, `-b/--body`, `--body-file FILE`, `--attach FILE...`, `--draft`.
Body precedence: `-b` > `--body-file` > stdin.

> Sending blocks on the network for a few seconds before printing `sent.` — normal.

### Reply
```bash
olk reply 92 -b "Thanks."
olk reply 92 --all -b "Looping everyone in."
```

### Organize
```bash
olk move 448 --to Archive
olk move 100 101 --to deleted     # multiple ids
olk delete 559                    # → Deleted Items (recoverable)
olk mark 92 93 --read             # or --unread
olk flag 92                       # flag
olk flag 92 --off                 # unflag
```

**Workflow:** `list`/`search` to get a message **ID**, then act on it. Per-message commands take one or more IDs.

---

## How it works

- `olk` (Python) parses arguments and formats output.
- It calls `olk.js` (JavaScript for Automation) for read/organize operations, which returns JSON.
- **send / reply** use AppleScript (this Outlook build can't create outgoing messages via JXA).
- Pure local automation — nothing leaves your machine except the mail you send.

---

## Use with Claude / AI agents

This repo ships an **agent skill** in [`skill/outlook-cli/`](skill/outlook-cli/). It teaches AI coding agents (e.g. Claude Code) how to drive `olk` safely.

Install for Claude Code:
```bash
cp -r skill/outlook-cli ~/.claude/skills/outlook-cli
```

---

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `olk: Can't get every account` or empty inbox / `count` returns `0` | New Outlook is on — switch to **Legacy mode** (Step 1). |
| `olk: command not found` | `~/bin` not on PATH — open a new terminal or `source ~/.zshrc`. |
| Prompt about controlling Outlook keeps reappearing / `-1743` not authorized | Allow the terminal under **System Settings → Privacy & Security → Automation**. |
| `olk: folder not found: X` | Wrong folder name — run `olk folders` for exact names. |
| `send` hangs then `AppleEvent timed out` | Network slow; it usually still sent — check **Sent Items**. |

---

## Uninstall

```bash
rm ~/bin/olk ~/bin/olk.js
# optional: remove the PATH line added to ~/.zshrc
```

---

## License

MIT — see [LICENSE](LICENSE). Provided as-is, no warranty. Not affiliated with Microsoft.
