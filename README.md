# Apple Mail and Calendar MCP server

```
git clone https://github.com/aquastar/apple-mail-cal-mcp ~/apple-mail-cal-mcp
```

Lets Claude Code, Claude Desktop, Codex or any MCP client read and search the mail and calendars already on your Mac, through Apple Mail and Apple Calendar. Works with every account Mail has (Exchange, Outlook, Gmail, iCloud, IMAP).

- No dependencies. Plain Python 3.9+ (the system `python3` on macOS is fine).
- Nothing leaves your Mac. Search reads Mail's own local index read-only. Message bodies come from the local `.emlx` files.
- Drafts never send by themselves. `mail_draft` opens a visible draft window and you press Send, or you tell the agent to send after you review it.

## Tools

| Tool | What it does |
|---|---|
| `mail_search` | Fast search over all accounts: keywords, sender, recipient, mailbox, date range, unread, flagged. Optional body fulltext via Spotlight |
| `mail_read` | Read up to 10 messages: headers, attachments, plain text body, quoted replies stripped |
| `mail_thread` | Whole conversation for a message |
| `mail_mailboxes` | List accounts, mailboxes and flag names |
| `mail_save_attachment` | Save attachments to `~/Downloads/Claude-Mail` |
| `mail_draft` | Open a new draft or a reply (reply all supported) in Mail. Never sends |
| `mail_send` | Send a draft opened by `mail_draft`, only after the user says so |
| `mail_action` | Mark read or unread, flag, archive, move, delete, junk |
| `mail_remind` | Create a reminder tied to a message |
| `cal_search_events` | Search Apple Calendar by words, calendar and date range, repeating events included |
| `cal_list_calendars` | List calendars with their account type |
| `cal_create_event` | Create an event with location, notes and alerts, after the user confirms |
| `mail_status` | Diagnostics |
| `getnote` | Optional, read only access to Get笔记 notes if its `getnote` CLI is installed. Ignore otherwise |

## Install

1. Put `server.py` and `mailtools.py` in a folder, for example `~/apple-mail-cal-mcp`.
2. Give your terminal (or Claude Desktop) **Full Disk Access** in System Settings > Privacy & Security, so it can read `~/Library/Mail`. The first draft or calendar call will also ask for Automation permission for Mail and Calendar. Allow it.
3. Recommended: `brew install ical-buddy`. Calendar searches then read the calendar database directly, which is much faster and includes every occurrence of repeating events. Without it the server falls back to AppleScript, where a repeating event only shows if its first occurrence is in the range. The app that runs the server needs Calendars access (Full Access) in System Settings > Privacy & Security. Creating events still goes through AppleScript.
4. Register it.

Claude Code:

```
claude mcp add --scope user apple-mail -- python3 ~/apple-mail-cal-mcp/server.py
```

Claude Desktop (`~/Library/Application Support/Claude/claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "apple-mail": { "command": "python3", "args": ["/Users/YOU/apple-mail-cal-mcp/server.py"] }
  }
}
```

Codex (`~/.codex/config.toml`):

```toml
[mcp_servers.apple-mail]
command = "python3"
args = ["/Users/YOU/apple-mail-cal-mcp/server.py"]
```

5. Ask "check that the apple-mail tools work" and the agent should call `mail_status`, which also says which calendar backend is in use.

## Options

| Environment variable | Default | Meaning |
|---|---|---|
| `APPLE_MAIL_ROOT` | `~/Library/Mail` | Where Mail keeps its data |
| `APPLE_MAIL_DOWNLOAD_DIR` | `~/Downloads/Claude-Mail` | Where attachments are saved |
| `APPLE_CAL_ALIASES` | none | Short calendar names, e.g. `work=Calendar,home=Family` |
| `APPLE_CAL_EXCLUDE` | none | Calendars left out of searches unless named, e.g. `US Holidays,Birthdays` |
| `APPLE_CAL_ICALBUDDY` | auto | Path to icalBuddy if it is not in a standard place |
| `APPLE_CAL_BACKEND` | auto | Set to `applescript` to ignore icalBuddy |

`my_addresses.txt` (optional, see `my_addresses.example.txt`) lists extra addresses of yours so the server can tell sent mail from received mail.

## Notes

- `mailtools.py` is hot reloaded when it changes, so edits apply without restarting the client.
- New Outlook for Mac is not scriptable. Use Apple Mail with the same accounts.
- macOS only.

MIT License.
