# m365-unread

A small PowerShell script for status bars. It prints one line:

| Mode | Prints |
| --- | --- |
| `teams` (default) | Number of Teams chats with unread messages |
| `mail` | Unread mail in your Outlook **Focused** inbox (`-AllInbox`: the whole inbox) |
| `meeting` | Your current or next meeting, e.g. `Standup in 12m`, `Now: Review, 25m left`, `1:1 at 14:30`; empty when nothing is in the next 24 h |

If you aren't signed in, it prints `sign in`. On a network or API error it prints
nothing and exits with code 1, so the bar can show a placeholder.

It was written for RSB's `text` widget, but any bar that runs a command and
shows its first line works.

Requires Windows PowerShell 5.1 (built into Windows). No modules to install.

## Sign in

Once, in a terminal:

```powershell
.\m365-unread.ps1 -Login        # browser sign-in
.\m365-unread.ps1 -DeviceCode   # or: device code, if a localhost redirect isn't possible
```

It asks for read-only, delegated access: `Chat.Read`, `Mail.ReadBasic`,
`Calendars.ReadBasic` (plus `offline_access`).

Only the refresh token is kept, encrypted with Windows DPAPI for the current
user, in `%USERPROFILE%\.m365-unread\token-<app id>.dat`. `-Logout` deletes it.

### Your own app registration

By default the script signs in as Microsoft's public client *Microsoft Graph
Command Line Tools*, so no setup is needed. If your organisation blocks that
app or requires its own, register one in Entra ID:

1. **App registrations → New registration**, single tenant.
2. **Authentication → Add a platform → Mobile and desktop applications**,
   redirect URI `http://localhost`.
3. **Authentication → Allow public client flows: Yes** (for `-DeviceCode`).
4. **API permissions → Microsoft Graph → Delegated**: `Chat.Read`,
   `Mail.ReadBasic`, `Calendars.ReadBasic`. Grant admin consent if your tenant
   requires it.

Then pass its IDs every time you run the script, including `-Login`:

```powershell
.\m365-unread.ps1 -Login -ClientId <application id> -Tenant <tenant id>
```

## RSB example

In `bar.toml` (adjust the path to wherever you saved the script):

```toml
[[bar]]
center = ["clock", "text#teams", "text#mail", "text#meeting"]

[widget."text#teams"]
exec = ["powershell.exe", "-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass",
        "-File", 'C:\path\to\m365-unread.ps1']
every = "60s"
format = "Teams {output}"
click = ["explorer.exe", "msteams:"]
class = "teams"

[widget."text#mail"]
exec = ["powershell.exe", "-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass",
        "-File", 'C:\path\to\m365-unread.ps1', "-Mode", "mail"]
every = "60s"
format = "Mail {output}"
class = "mail"

[widget."text#meeting"]
exec = ["powershell.exe", "-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass",
        "-File", 'C:\path\to\m365-unread.ps1', "-Mode", "meeting"]
every = "60s"
format = "{output}"   # empty: the widget hides
class = "meeting"
```

Add `"-ClientId", "<id>", "-Tenant", "<tenant>"` to each `exec` if you use your
own app registration.

## Notes

- Teams: a chat counts as unread when its last message is newer than your
  read marker, wasn't sent by you, is a real message (not a system event), and
  the chat isn't hidden. The 200 most recently active chats are checked.
- Meeting: skips all-day, cancelled, declined and "free" events. A meeting
  starting within 15 minutes is shown instead of the one you're in.

## License

MIT, see [LICENSE](LICENSE).
