# Configuration reference

## Configuration

1. Get your Fastmail API token:
   - Log in to Fastmail web interface
   - Go to **Settings → Privacy & Security**, and in the **Connected apps & API tokens** section click **Manage API tokens**
   - Click **New API token**
   - Copy the generated token

2. Set environment variables:
   ```bash
   export FASTMAIL_API_TOKEN="your_api_token_here"
   # Optional: customize base URL (defaults to https://api.fastmail.com).
   # Only api.fastmail.com and www.fastmailusercontent.com are accepted, each with an
   # optional regional prefix as JMAP session discovery returns it. For a self-hosted
   # JMAP server also set FASTMAIL_ALLOW_UNSAFE_BASE_URL=true ("true" or "1" only); it
   # widens the host allowlist and nothing else, and HTTPS is still required.
   export FASTMAIL_BASE_URL="https://api.fastmail.com"
   # Optional: customize attachment download directory (defaults to ~/Downloads/fastmail-mcp/).
   # download_attachment paths are confined to this directory; set it to the root
   # you want attachments saved under to write there directly in one step.
   export FASTMAIL_DOWNLOAD_DIR="/path/to/your/downloads"
   # Optional (opt-in): enable attaching LOCAL files to outgoing mail. Unset, every such
   # attempt fails. Files are confined to this directory, resolved independently of
   # FASTMAIL_DOWNLOAD_DIR (see "Sending attachments" in docs/reference/email.md). Restart the server after setting it.
   export FASTMAIL_ATTACH_DIR="/path/to/attachable/files"
   # Optional (opt-in, separate from the one above): allow attaching content ALREADY in
   # the account (a blobId, or one part of an existing message). FASTMAIL_ATTACH_DIR does
   # not govern these. Only "true" or "1" enables it. Restart the server after setting it.
   # See the security note in "Sending attachments" in docs/reference/email.md.
   export FASTMAIL_ALLOW_BLOB_ATTACH="true"
   # Optional: IANA timezone (e.g. America/New_York) for email dates, verbose contact
   # times, and every calendar time: the times reads show, window dates, the zone a plain
   # time is read in on create, update and delete, and create's default zone. Defaults to the server host's zone.
   # If set, it must be a full IANA name (a region-qualifying slash, or UTC in any case);
   # a bare abbreviation, an alias or an unrecognised name stops the server from starting.
   export FASTMAIL_TIMEZONE="America/New_York"
   # Optional (opt-in, experimental): the snooze tools. They need a second setting,
   # FASTMAIL_WEB_COOKIE, which is a whole Fastmail web login rather than a scoped
   # token: read "Experimental: snooze" in docs/reference/tools.md before setting either. Left commented out
   # so that copying this block does not turn the tools on without their cookie.
   # export FASTMAIL_EXPERIMENTAL_SNOOZE="1"
   ```

3. Or put the same variables in a file. See [The settings file](#the-settings-file).

### The settings file

At startup the server reads `~/.fastmail-mcp/.env` (on Windows,
`%USERPROFILE%\.fastmail-mcp\.env`), if it exists:

```
FASTMAIL_API_TOKEN=your_api_token_here
FASTMAIL_TIMEZONE=America/New_York
```

- One `KEY=value` per line. Lines that are not `KEY=value` are ignored, and on some
  Node 20 releases they also stop the lines after them loading.
- Save it as UTF-8 without a byte-order mark. With a BOM the first line is lost,
  and a UTF-16 file (what `>` writes in Windows PowerShell 5.1) loads nothing,
  with no error. PowerShell 7 writes BOM-less UTF-8 by default.
- A variable already in the environment wins, even when it is blank. A client
  config that sets `FASTMAIL_API_TOKEN` to an empty string, or leaves a DXT
  `${user_config...}` placeholder in it, blocks the file's token.
- The file is read once, at startup. Restart the server after changing it.
- A missing file is fine. A file that exists but cannot be read stops the server
  with an error naming the path.
- It holds your API token, so make it readable only by you
  (`chmod 600 ~/.fastmail-mcp/.env`).

## Install as a Claude Desktop Extension (DXT)

You can install this server as a Desktop Extension for Claude Desktop using the packaged `.dxt` file.

1. Build and pack:
   ```bash
   npm run build
   npx @anthropic-ai/dxt pack
   ```
   This produces `fastmail-mcp.dxt` in the project root.

2. Install into Claude Desktop:
   - Open the `.dxt` file, or drag it into Claude Desktop
   - Fill in the settings it prompts for. These are the same settings the environment variables in [Setup](#configuration) carry, so the descriptions there apply; only the API token is required.

   | Prompt | Environment equivalent | Notes |
   |---|---|---|
   | Fastmail API Token | `FASTMAIL_API_TOKEN` | Required. Stored encrypted by Claude Desktop. |
   | Fastmail Base URL | `FASTMAIL_BASE_URL` | Leave as the default `https://api.fastmail.com` unless you run your own JMAP server. |
   | Attachment Download Directory | `FASTMAIL_DOWNLOAD_DIR` | Where `download_attachment` writes. Blank uses `~/Downloads/fastmail-mcp/`. |
   | Attachment Send Directory | `FASTMAIL_ATTACH_DIR` | Blank leaves **sending** attachments off entirely. Set it only if you want it. |
   | Allow Attaching Content Already In The Account | `FASTMAIL_ALLOW_BLOB_ATTACH` | A checkbox, **unchecked** by default. Ticking it lets outgoing mail attach a `blobId` or one part of an existing message. Separate gate from the send directory — see [Sending attachments](email.md#sending-attachments). |
   | Email Date Timezone | `FASTMAIL_TIMEZONE` | Blank uses the host's zone. Also governs verbose contact times (a card's `created` and `updated`, a note's `created`, an anniversary's `Timestamp` date), and every calendar time: the `start`, `end` and recurrence fields a read shows, calendar window dates, the zone a time with no `Z` or offset is read in on `create_calendar_event` and `update_calendar_event`, and in the `occurrence` of `get_calendar_event`, `update_calendar_event` and `delete_calendar_event`, and `create_calendar_event`'s default zone. `respond_to_calendar_event` judges in it whether an event has ended. On the task tools it is the zone a `due` with a time is put in where neither the call nor the task names one, and it decides which day is today when a repeating task due on a date is ticked. A value that is not a full IANA zone name stops the server from starting; see [Writing calendar times](calendar.md#writing-calendar-times) for the rule. |
   | CalDAV Username / CalDAV App Password | `FASTMAIL_CALDAV_USERNAME` / `FASTMAIL_CALDAV_PASSWORD` | Both needed for the calendar and task tools; without them those tools report themselves unavailable and the rest are unaffected. |
   | Calendar Organizer Display Name | `FASTMAIL_CALDAV_DISPLAY_NAME` | Blank falls back to the CalDAV username. |

   `FASTMAIL_ALLOW_UNSAFE_BASE_URL` is deliberately not offered here — it decides where your API token may be sent, so it stays an environment variable you set on purpose. The [snooze](tools.md#experimental-snooze) settings, `FASTMAIL_EXPERIMENTAL_SNOOZE` and `FASTMAIL_WEB_COOKIE`, are not offered either: the cookie is a whole Fastmail web login, so it goes in the environment or `~/.fastmail-mcp/.env`.

3. Use any of the tools (e.g. `list_emails`).

## CalDAV setup

1. Create an app-specific password on Fastmail:
   - Go to **Settings → Privacy & Security**, and in the **Connected apps & API tokens** section click **Manage app passwords and access**
   - Create a new app password (you can name it "CalDAV MCP" or similar)

2. Set the following environment variables:
   ```bash
   export FASTMAIL_CALDAV_USERNAME="your-email@fastmail.com"
   export FASTMAIL_CALDAV_PASSWORD="your-app-specific-password"
   # Optional: display name for ORGANIZER when creating events with participants
   export FASTMAIL_CALDAV_DISPLAY_NAME="Your Name"
   ```

When these variables are set, all calendar and task tools are available. When they are not set, those tools will return an error with setup instructions.

## Readable permission prompts in Claude Code

If you have Claude Code ask before it sends or deletes, its prompt shows only the tool's input, such as `emailId: "Sabc123"`. With this hook the prompt also shows the recipients, subject and opening words, or the item being deleted. Add it to `~/.claude/settings.json`, alongside your `ask` rules:

```json
{
  "hooks": {
    "PreToolUse": [
      {
        "matcher": "^mcp__fastmail__(send_draft|delete_email|bulk_delete|delete_contact|delete_calendar_event|respond_to_calendar_event|delete_task|set_email_memo|delete_mailbox)$",
        "hooks": [
          {
            "type": "mcp_tool",
            "server": "fastmail",
            "tool": "approval_preview",
            "input": { "tool": "${tool_name}", "input": "${tool_input}" },
            "timeout": 10
          }
        ]
      }
    ]
  }
}
```

`approval_preview` is a read-only lookup in this server. It turns the ID into the details shown in the prompt. It isn't in the tool list, because only the hook uses it.

Claude Code asks about every tool the `matcher` names, except a `create_calendar_event` or `update_calendar_event` call that emails nobody (below). So list the ones you want to be asked about, from the table below. Replace `fastmail` in `matcher` and `server` if you registered the server under another name.

| Tool | Added to the prompt |
|---|---|
| `send_draft` | to, cc, bcc, subject, attachments, from, reply-to, and the first 300 characters of the body's text |
| `delete_email`, `bulk_delete`, `move_email`, `bulk_move` | how many emails and where they go, then the sender, subject and date of the first five |
| `delete_contact`, `update_contact` | the contact's current name and email addresses |
| `create_calendar_event` | the calendar's name; the attendees, under "will email" unless `notify` is false; the repeat rule in words; the reminders it sets; and why the call would be refused, for a repeat rule or reminders the write would not take |
| `delete_calendar_event`, `update_calendar_event` | the current title and time of the event, or of the one occurrence it names, whether the call will email and why, what it does to each attendee, how many attendees the server cannot read, and whether the organizer is you |
| `respond_to_calendar_event` | the event's title and time, or which part of a repeating one, the answer being sent, how many occurrences keep an answer given to them alone, and the organizer, who would be emailed |
| `delete_task` | the task's title, its list, when it is due and how it repeats, whether deleting it may email people another app put on it, and whether its record also holds a calendar event or several task parts |
| `set_email_memo` | the message's sender, date and subject, each memo the call would remove (the first five, 300 characters each, and how many more), and the new memo's text or "clear the memo" |
| `delete_mailbox` | the mailbox's full path |

The tool looks the item up again before it acts, and refuses if the details you were shown no longer match. If the item cannot be looked up, the prompt says so. The hook only adds details and asks; it never approves a call. Keep the `ask` rules: they still prompt, without the details, if the hook cannot run.

### Asking about a calendar write only when it emails someone

For `create_calendar_event` and `update_calendar_event`, the hook asks when the call will email someone, or when it cannot tell (the event or calendar could not be looked up, an attendee is stored in a form the server cannot read, or the prompt shows the call as refused). When the call emails nobody, the hook adds the details and leaves the decision to your own rules: an `ask` rule still prompts, and an `allow` rule lets the call run.

Emailing nobody means: a new event with no attendees, with `notify` false, or whose only attendees are your own addresses; or a change that invites, updates or cancels no attendee. A change to a whole repeating event, or to an occurrence and every later one, always asks. A reminder by email goes only to you, so it does not count.

To be asked only when a calendar write emails someone, put the two tools on your `allow` list, take them off your `ask` list, and give them a hook entry of their own that blocks the call if the hook cannot run:

```json
{
  "permissions": {
    "allow": ["mcp__fastmail__create_calendar_event", "mcp__fastmail__update_calendar_event"]
  },
  "hooks": {
    "PreToolUse": [
      {
        "matcher": "^mcp__fastmail__(create_calendar_event|update_calendar_event)$",
        "hooks": [
          {
            "type": "mcp_tool",
            "server": "fastmail",
            "tool": "approval_preview",
            "input": { "tool": "${tool_name}", "input": "${tool_input}" },
            "timeout": 10,
            "onFailure": "block"
          }
        ]
      }
    ]
  }
}
```

`onFailure: "block"` matters here. With no `ask` rule behind it, Claude Code would otherwise let the call run whenever the hook failed. Name each tool in one hook entry only.

`delete_calendar_event`, `respond_to_calendar_event` and `delete_task` are always asked about.
