# remote-mcp-assistant

A pair of independent MCP servers for giving an AI assistant (Claude Code/Desktop locally, or claude.ai in a browser) access to things that only exist on this PC:

- **Outlook** — read/write access to a Microsoft 365 / Outlook calendar (and draft-only email composition), via COM automation against the Outlook desktop app you're already signed into. No Azure app registration, no admin consent.
- **Filesystem** — read/write/create/delete access to a configured set of local folders, so the same remote-development/lesson-planning workflow available on Claude desktop is also available from claude.ai in a browser, reaching back onto this machine.

This is a fork of `outlook-calendar-mcp` — that project stays Outlook-only; this one adds the filesystem capability alongside it, as a second, fully independent MCP server (own port, own tunnel, own bearer token). Stopping/breaking one never affects the other.

## How it works

Each capability is its own MCP server under `src/`:

- `src/outlook/` — `index.js` (stdio), `httpServer.js` (remote HTTP, port 8787), `outlookService.js`, `tools.js`. Shells out to a compiled C# COM helper (`helper/`), same mechanism as `New-Object -ComObject Outlook.Application` in VBA/PowerShell.
- `src/filesystem/` — `index.js` (stdio), `httpServer.js` (remote HTTP, port 8788), `fsService.js`, `tools.js`. Pure Node `fs`, no helper process — confined to the folders listed in `.config.json`'s `filesystem.allowedRoots`.

Both share `src/config.js` for reading `.config.json` and generating/persisting per-capability bearer tokens.

The Outlook side only works:
- On Windows (the machine running this).
- With Outlook desktop installed, signed into the account whose calendar you want, and **running**. It deliberately does not auto-launch Outlook if it's closed — it shows a Windows toast and aborts instead, so a background MCP call never silently starts Outlook behind your back.

The filesystem side only works on folders you explicitly list — there is no default root and no way to escape the configured list (see "Filesystem access and security" below).

## 1. Build the Outlook helper

```
cd helper
dotnet build -c Release
```

This produces `helper/bin/Release/net8.0-windows10.0.19041.0/OutlookCalendarHelper.exe`, which `src/outlook/outlookService.js` calls directly. Rebuild after any change to `helper/Program.cs`. (Skip this if you only want the filesystem capability — it has no compiled helper.)

## 2. Install Node dependencies

```
npm install
```

## 3. Configure

`.config.json` (gitignored — copy `.config.example.json` to start):

```json
{
  "cacheTtlMinutes": 5,
  "filesystem": {
    "allowedRoots": [
      "C:/Users/you/Documents/Teaching",
      "E:/Projects"
    ]
  }
}
```

- `cacheTtlMinutes` — only used by the Outlook side; how long a fetched calendar window is reused before re-querying Outlook.
- `filesystem.allowedRoots` — the **only** folders the filesystem server can ever touch. Every filesystem tool call resolves its target path and verifies it falls inside one of these trees (following symlinks, so a symlink planted inside an allowed root can't point outside it) before touching disk. List specific project/teaching folders here, not a drive root — the smaller the scope, the smaller the blast radius if the bearer token ever leaks.

Bearer tokens (`outlookAuthToken`, `filesystemAuthToken`) are generated into this same file automatically on first run of each HTTP server — see "Remote access" below.

## 4. Register with Claude Code

```
claude mcp add outlook-calendar -- node "E:\remote-mcp-assistant\src\outlook\index.js"
claude mcp add filesystem-assistant -- node "E:\remote-mcp-assistant\src\filesystem\index.js"
```

(Adjust paths if running from a different machine — you'll need to rebuild the Outlook helper there too, and set your own `allowedRoots`.)

## Remote access for claude.ai (browser)

Everything in steps 1–4 above uses **stdio**: Claude Code/Desktop spawn the server as a local subprocess on your machine. claude.ai in a browser runs in Anthropic's cloud and has no access to your PC — it can only use a remote MCP server reachable over the public internet. So each capability is also exposed through a tunnel, as two **entirely independent** chains:

- `claude.ai → internet → Cloudflare quick tunnel → http://127.0.0.1:8787 → OutlookCalendarHelper.exe → Outlook`
- `claude.ai → internet → Cloudflare quick tunnel → http://127.0.0.1:8788 → fsService.js → your configured folders`

Both chains — the two Node HTTP servers and their two Cloudflare Tunnels — are managed automatically by the tray monitor (`helper/OutlookTrayMonitor/`, specifically `RemoteAccessManager`/`RemoteAccessGroup`), not by hand in a terminal. You need `cloudflared` installed once (`winget install Cloudflare.cloudflared`).

Each capability generates and persists its **own** bearer token into `.config.json` on first run (`outlookAuthToken`, `filesystemAuthToken`) — read them from there (the tray monitor hides its child processes' console output). Deliberately separate tokens: you can revoke filesystem access without breaking calendar access, and vice versa. **The filesystem token is the more sensitive of the two** — see the section below.

### Add the custom connectors in claude.ai

This needs **two** separate custom connectors in claude.ai → Settings → Plugins ("Connectors" in some accounts) → Add custom connector, one per capability:

| Connector | URL | Header |
|---|---|---|
| Outlook | `https://cal.simonrundell.com/mcp` (stable) | `Authorization: Bearer <outlookAuthToken>` |
| Filesystem | `https://cal.simonrundell.com/fs-mcp` (stable) | `Authorization: Bearer <filesystemAuthToken>` |

Both are served by the same Apache reverse proxy on the LAN (`192.168.0.118`, same box as the original calendar setup) — one hostname, two distinct paths, same pattern as the existing `/mcp` block but pointed at port 8788 instead of 8787:

```apache
ProxyPass /fs-mcp http://192.168.0.14:8788/mcp flushpackets=on
ProxyPassReverse /fs-mcp http://192.168.0.14:8788/mcp
```

Present in both `cal.simonrundell.com.conf` and `cal.simonrundell.com-le-ssl.conf`, alongside the existing `/mcp` block. The two paths are deliberately distinct even though they share a hostname — they carry different bearer tokens and different trust levels (read-only-ish calendar vs. filesystem CRUD), so nothing should ever conflate them.

The Cloudflare quick-tunnel path described above still works as a fallback and still auto-starts via the tray monitor, but the Apache path is the one actually in use — it doesn't rotate like the quick tunnel does.

### Filesystem access and security

Read this before enabling the filesystem connector. A leaked Outlook token lets someone read/write your calendar and draft (never send) email. A leaked **filesystem** token lets someone read, overwrite, or delete every file under every folder in `allowedRoots` — a much bigger blast radius on a home PC. Mitigations already built in:

- **Confinement**: every tool call is bounds-checked against `allowedRoots` before touching disk, including symlink-escape protection (`fsService.js`'s `_resolveInBounds`). There is no way to pass a path that resolves outside the configured list.
- **Separate token**: filesystem access can be revoked independently of Outlook access (delete `filesystemAuthToken` from `.config.json` and restart; a new one is generated next run).
- **Guarded deletes**: deleting a non-empty directory requires an explicit `recursive: true`; deleting an allowed root itself (or an ancestor of one) is refused outright.

What's **not** built in, by design — treat as your own responsibility: there's no undo/trash, no audit log of what a remote session changed, and no distinction between "Claude suggested this edit and I reviewed it" and "Claude wrote this file directly" — unlike the Outlook side's draft-only email tool, filesystem writes/deletes take effect immediately with no human-in-the-loop step. Scope `allowedRoots` to folders where that's an acceptable risk (project/teaching folders, not your whole Documents or a drive root), and only enable the filesystem connector when you're actually using it if you'd rather it not be reachable during idle periods.

### Why it auto-starts (a deliberate tradeoff)

Both remote-access pairs *do* start automatically every time you log in, alongside the Outlook monitor — convenience over the alternative of remembering to turn it on. Right-click the tray icon → **Stop Outlook remote access** / **Stop Filesystem remote access** to turn either off individually; it won't come back until you start it again or the tray monitor restarts.

### The URL changes on every restart

Without a Cloudflare account + your own domain, this uses a free **quick tunnel** per capability, each getting a new random `https://<three-random-words>.trycloudflare.com` address on every (re)start — including automatic restarts after a crash. The tray shows a toast naming which capability got a new URL. A **named tunnel** (Cloudflare account + domain) gives a permanent URL instead; `RemoteAccessManager.cs` would need updating to run `cloudflared tunnel run <name>` per capability if you set one up.

## Tray monitor

`helper/OutlookTrayMonitor/` is a separate, persistent app that sits in the system tray, watches whether Outlook is running, and manages both remote-access chains above via one `RemoteAccessGroup` per capability (`TrayApplicationContext.cs`).

Build it the same way:

```
cd helper/OutlookTrayMonitor
dotnet build -c Release
```

Then run `helper/OutlookTrayMonitor/bin/Release/net8.0-windows10.0.19041.0/OutlookTrayMonitor.exe` once. On first launch it:

- Creates a Startup-folder shortcut so it relaunches automatically on every login (idempotent).
- Shows a tray icon: grey (not yet checked), green (Outlook running), red (not running).
- Polls Outlook every 60 seconds by default; right-click → **Check interval** to change it (30s–10min).
- Right-click → **Launch Outlook** / **Check now**.
- Fires a toast only on the Outlook running→not-running transition.
- Starts both remote-access pairs (Outlook on 8787, Filesystem on 8788), each independently restarting after a 5-second delay if either of its two child processes exits unexpectedly.

The stdio MCP servers (Claude Code/Desktop) work independently of whether this is running — only the claude.ai/browser path depends on it.

## Tools exposed

### Outlook

- **list_events(startDate?, endDate?)** — events (recurring ones expanded) in a date range, default next 7 days.
- **search_events(query, startDate?, endDate?)** — events whose title/location match `query`, default next 90 days.
- **create_event(subject, startDate, endDate?, location?, body?, allDay?)** — creates a new appointment, returns it including its `id`.
- **update_event(id, subject?, startDate?, endDate?, location?, body?)** — changes only the fields provided on an existing event.
- **delete_event(id)** — permanently deletes an event. Irreversible through this tool.
- **compose_email_draft(to, subject, body)** — saves a draft to the Outlook Drafts folder. **Can never send** — see "Why email is draft-only" below.

### Filesystem

- **list_allowed_roots()** — the configured folder(s) this server can reach. Call first if unsure what's accessible.
- **list_directory(path)** — immediate contents (files/subfolders) of a directory.
- **read_file(path, encoding?)** — file contents (`utf-8` text by default, `base64` for binary).
- **write_file(path, content, encoding?)** — creates or overwrites a file, creating any missing parent folders.
- **create_directory(path)** — creates a directory (and missing parents).
- **delete_file(path)** — permanently deletes a single file. Irreversible through this tool.
- **delete_directory(path, recursive?)** — permanently deletes a directory; non-empty requires `recursive: true`.
- **move_path(sourcePath, destinationPath)** — moves/renames a file or directory.

All filesystem tools reject any path that resolves outside `allowedRoots`.

## Limitations

- `compose_email_draft` is drafts-only by design, not a missing feature — see "Why email is draft-only" below.
- Outlook: only sees the default calendar of the Outlook profile's default mail store; requires Outlook desktop (Windows only).
- Filesystem: no undo/trash and no audit log — see "Filesystem access and security" above. Confined strictly to `allowedRoots`, which must be configured before the filesystem server will even start.
- All `bin/`/`obj/` folders (both C# projects) are gitignored — rebuild with `dotnet build -c Release` on any machine you run this on.
- The HTTP/tunnel path (for claude.ai) only works while your PC, the relevant HTTP server, and its tunnel (or reverse proxy) are all running simultaneously — it's not an always-available cloud service.
- The quick tunnels' URLs are not stable across restarts, and Cloudflare gives no uptime guarantee for them.
- Within each capability, its write tools share that capability's bearer token with its read tools — e.g. the Outlook token covers both reading and creating/deleting events. The two capabilities do **not** share a token with each other.

## Why email is draft-only

There is no `send` parameter anywhere in this codebase, and `MailItem.Send()` is never called. This is deliberate, not a missing feature: an MCP tool reachable by a future chat session must not be able to transmit a real email to a real recipient without a human reviewing it first — there's no "unsend," and a general request like "give me email capability" doesn't amount to approving the content and recipient of some specific email sent later, possibly unsupervised. `compose_email_draft` always calls `MailItem.Save()`, which puts it in your Drafts folder exactly like clicking "Save" in Outlook — you still have to open it and click Send yourself.

## Licence

Released under [Creative Commons Attribution-NonCommercial-ShareAlike 4.0](https://creativecommons.org/licenses/by-nc-sa/4.0/). Share and adapt with credit, non-commercial use only, adaptations carry the same licence.
