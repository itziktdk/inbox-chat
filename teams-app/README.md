# Inbox Chat — Teams app package

This folder contains everything needed to sideload the **Inbox Chat** experience as a personal app inside Microsoft Teams.

## What's here

| File | Purpose |
|---|---|
| `manifest.template.json` | App manifest with placeholders for your host URL |
| `color.png` | 192×192 brand icon (Teams purple envelope) |
| `outline.png` | 32×32 outline icon for the sidebar |
| `make_icons.py` | Regenerate icons (only needed if you tweak design) |
| `package.py` | Build the sideloadable `.zip` from the manifest + icons |
| `inbox-chat-teams-app.zip` | Sideloadable package (after running `package.py`) |

## Prerequisites

| What | Why | Workaround if blocked |
|---|---|---|
| **HTTPS public URL** that serves `inbox-chat.html` | Teams refuses to embed `http://localhost` or any non-HTTPS origin | Use **ngrok**, **Cloudflare Tunnel**, **Azure Static Web Apps**, or any HTTPS host |
| Tenant allows **custom app upload** ("sideloading") | Teams Admin Center → Teams apps → Setup policies → enable *Upload custom apps* | If blocked, your admin can package the same `.zip` and publish it to the org catalog |

You do **not** need an Azure AD app registration. The Teams app is purely a tab embedding the static HTML. Mark-as-read still uses the local-only mode by default.

## Quick start — local dev with ngrok

```powershell
# 1. Make sure the Flask backend is running locally on :8765
python C:\Users\ITZIKT~1\AppData\Local\Temp\inbox-app\server.py

# 2. Expose it via ngrok (free tier is fine)
#    Install ngrok once: choco install ngrok  OR  scoop install ngrok
ngrok http 8765

# Copy the https URL it prints, e.g. https://abc123.ngrok.app

# 3. Build the Teams package with that URL
cd "$env:USERPROFILE\OneDrive - Microsoft\Documents\Clawpilot\MyWorkspace\teams-app"
python package.py https://abc123.ngrok.app

# 4. Upload to Teams:
#    Teams → Apps → Manage your apps → Upload an app → Upload a custom app
#    Pick inbox-chat-teams-app.zip
#    Pin "Inbox Chat" to your sidebar
```

## Production hosting options

| Host | Cost | Notes |
|---|---|---|
| **Azure Static Web Apps** | Free tier | Upload the `MyWorkspace` folder; works if you stay in Local-only mode (no Flask backend needed for local mode if you pre-write `inbox-data.json`) |
| **Cloudflare Pages** | Free | Same as above |
| **GitHub Pages** | Free | Same |
| **Azure App Service (Linux)** | ~$13/mo | Needed if you want the Flask backend + Mark-as-Read live sync |

For pure local mode, **you don't even need Flask** — any static HTTPS host works. Just publish `inbox-chat.html` + `inbox-data.json` and the Mark-as-Read buttons will gracefully fail with a toast (or you can flip the front-end to read-only). Re-running with the backend gives you live `/api/mark-read`.

## What the Teams integration does

- Detects Teams via `microsoftTeams.app.initialize()` and adds `body.in-teams` class
- Hides our custom rail (Teams already provides its own)
- Syncs Teams theme (light/dark/contrast) → our theme automatically
- Listens for theme changes
- Calls `notifySuccess()` so Teams removes its loading spinner

## Limitations

- **Outlook iframe still blocked** — `Open in Outlook` opens OWA in a new browser tab, not inside Teams
- **Backend mode (Graph API)** works the same as standalone, but the device-code flow opens a browser window — fine for one-time setup
- **Mobile Teams** — works but cramped; the responsive breakpoint already handles it
