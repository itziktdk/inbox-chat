# Inbox Chat

Your Outlook inbox visualized as a **Teams-style chat experience** — three-pane drill-down, threading, dark/light themes, RTL support, smart filters, multi-select, keyboard navigation, and an optional Microsoft Graph integration.

## Live demo

If GitHub Pages is enabled on this repo:
**https://itziktdk.github.io/inbox-chat/inbox-chat.html**

The Pages demo runs with sample data (`inbox-data.sample.json`). To see your real mail, run the Flask backend locally — see below.

## Features

- 📥 Inbox visualized as a Teams-style chat list — group by **Sender** or **@Domain**
- 🧵 Conversation threading (subject-normalized; handles `Re:` / `Fwd:` / `[EXTERNAL]` / `[חיצוני]`)
- 📅 Date dividers (Today · Yesterday · This week · Earlier this month · Older)
- 🌗 Light / Dark / contrast themes (auto-syncs to Teams theme when embedded)
- 🔍 Multi-token AND search, Ctrl+K to focus, live highlight
- 🎛️ Smart filters: Unread · High · Attachments · External · People (hides bots) · Today · Pinned
- ⭐ Pin VIP senders or domains — they float to top
- ✅ Multi-select with bulk Mark Read / Unread / Pin
- ⌨️ Keyboard nav (J/K/Enter/E/R/U/P/?/G+C/G+D — press `?` for the full cheat sheet)
- 🤖 Bot auto-detection (`noreply@`, `@notifications.*`, etc.)
- 🏷️ External sender badges
- ↻ Refresh button — local (re-read JSON) or live (Graph)
- ✉️ Mark as read — **Local mode** (no auth, default) or **Backend mode** (Graph `PATCH /me/messages`)
- ↩️ Reply / Forward — opens Outlook web with pre-filled compose (no auth needed)
- 🧱 Density toggle (comfortable / compact)
- 🌐 RTL auto-flip per message (Hebrew / Arabic)
- 📱 Responsive — collapses domain pane below 1100 px
- 🔌 **Teams personal app** — sideloadable `.zip` included in `teams-app/`

## Quick start (local)

```bash
git clone https://github.com/itziktdk/inbox-chat.git
cd inbox-chat
pip install msal flask pillow requests
# Copy the sample data so the app has something to render
cp inbox-data.sample.json inbox-data.json
python server.py
# Open http://localhost:8765
```

The Flask backend serves the static UI and (optionally) calls Microsoft Graph for Mark-as-Read and live refresh. **Default mode is Local-only — no Graph permissions needed.**

## Optional: live Graph integration

Open ⚙️ Settings → switch **Mark as Read mode** to **Microsoft Graph (live sync)**. A one-time device-code prompt appears using the well-known public client `Microsoft Graph Command Line Tools` (`14d82eec-204b-4c2f-b7e8-296a70dab67e`) requesting only `Mail.ReadWrite`. Token is cached locally at `~/.cache/inbox-app-token.json`. Requires that your tenant has consented to this multi-tenant first-party app.

## Run inside Microsoft Teams

See [`teams-app/README.md`](teams-app/README.md) for the full sideloading guide. Short version:

```bash
ngrok http 8765                        # get an HTTPS URL
cd teams-app
python package.py https://abc.ngrok.app    # builds inbox-chat-teams-app.zip
# Teams → Apps → Manage your apps → Upload a custom app → pick the .zip
```

## Project layout

```
.
├── inbox-chat.html             # The whole UI (single file, ~50 KB)
├── server.py                   # Flask backend (static + /api/mark-read + /api/refresh)
├── inbox-data.sample.json      # Sample data for the GitHub Pages demo
├── inbox-data.json             # YOUR mail cache — gitignored, never committed
└── teams-app/
    ├── manifest.template.json
    ├── package.py              # Build sideloadable .zip
    ├── make_icons.py
    ├── color.png  outline.png
    └── README.md               # Teams sideloading guide
```

## Privacy

The backend runs entirely on your machine. The only network call besides the Fluent icon CDN (cached in localStorage) is the optional Microsoft Graph integration, which uses your own token to talk to *your* mailbox. Nothing is sent anywhere else.

## License

MIT
