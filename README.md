# Team Notes — Outlook Add-in

Real-time shared notes and chat panel for emails in Microsoft Outlook. Staff can leave notes, @mention colleagues, and mark threads as resolved. All notes sync in real time via Firebase.

## Features

- **Shared notes per email** — each email gets its own chat thread, keyed by internet message ID
- **Real-time sync** — all staff see updates instantly via Firebase
- **@mentions** — type `@` to mention team members (AB, SR, JB, KL); mentioned notes are highlighted
- **Resolved threads** — mark conversations as resolved; any staff member can re-open
- **Offline-friendly** — shows "Connecting..." status when Firebase is unreachable; auto-reconnects
- **Persistent username** — enter your initials once, stored in localStorage

## File Structure

```
Outlook-chat-addin/
├── manifest.xml      ← Office Add-in manifest (sideload this)
├── taskpane.html     ← Main add-in UI
├── taskpane.js       ← All app logic (Firebase, notes, mentions)
├── taskpane.css      ← Styling
├── serve.js          ← Simple HTTPS dev server (Node.js)
├── assets/           ← Add-in icons
└── README.md         ← This file
```

## Setup & Sideloading (Windows Desktop Outlook)

### Step 1: Generate an SSL Certificate

Outlook requires HTTPS for add-ins. Generate a self-signed certificate.

**Option A — OpenSSL (if available):**
```bash
openssl req -x509 -newkey rsa:2048 -keyout key.pem -out cert.pem -days 365 -nodes -subj "/CN=localhost"
```

**Option B — PowerShell (no extra tools needed):**
```powershell
$cert = New-SelfSignedCertificate -DnsName "localhost" -CertStoreLocation "Cert:\CurrentUser\My" -FriendlyName "Localhost Dev" -NotAfter (Get-Date).AddYears(1)
$pwd = ConvertTo-SecureString -String "password" -Force -AsPlainText
$pfxPath = "$env:USERPROFILE\Desktop\localhost.pfx"
Export-PfxCertificate -Cert $cert -FilePath $pfxPath -Password $pwd

# Then convert to PEM (requires openssl) or use the Node.js pfx approach:
# Update serve.js to use pfx instead of key+cert if preferred.
```

**Option C — Use `mkcert` (easiest):**
```bash
# Install mkcert: https://github.com/FiloSottile/mkcert
mkcert -install
mkcert -key-file key.pem -cert-file cert.pem localhost
```

Place `cert.pem` and `key.pem` in the add-in root folder (same folder as `serve.js`).

### Step 2: Start the Dev Server

```bash
cd "path\to\Outlook-chat-addin"
node serve.js
```

You should see: `Team Notes dev server running at: https://localhost:3000/taskpane.html`

Open that URL in your browser **once** and accept the certificate warning.

### Step 3: Sideload in Outlook

1. Open **Outlook** (desktop, Windows)
2. Click any email to open/preview it
3. Go to **File → Manage Add-ins** (or **Home → Get Add-ins → My Add-ins**)
   - In newer Outlook: **...** (More) → **Get Add-ins** → **My add-ins** → **Custom add-ins**
4. Click **"Add a custom add-in"** → **"Add from file..."**
5. Browse to and select `manifest.xml` from this folder
6. Click **Install** when prompted

### Step 4: Use the Add-in

1. Open any email in Outlook
2. Look for the **"Team Notes"** button in the ribbon (on the **Message** tab)
3. Click it to open the side panel
4. Enter your initials on first use (e.g. "AB")
5. Start leaving notes!

## Deploying to Multiple Staff Computers

### Option A: Centralised Deployment (Recommended for Organisations)

1. Admin goes to **Microsoft 365 Admin Center** → **Settings** → **Integrated apps**
2. Click **Upload custom apps** and upload `manifest.xml`
3. Assign it to the relevant users/groups
4. The add-in appears automatically in everyone's Outlook

### Option B: Network Share Deployment

1. Host the `manifest.xml` on a shared network folder (e.g. `\\server\addins\manifest.xml`)
2. In **Exchange Admin Center** → **Organization** → **Add-ins**, upload the manifest
3. Set availability for all users

### Option C: Manual Sideload Per Computer

Follow Step 3 above on each computer. The dev server (Step 2) must be accessible from each machine — either run it centrally or deploy the files to a web server with HTTPS.

## Hosting in Production

For production use, host the HTML/CSS/JS files on any HTTPS web server:

1. Upload `taskpane.html`, `taskpane.js`, `taskpane.css`, and `assets/` to your web server
2. Update all URLs in `manifest.xml` from `https://localhost:3000/` to your server URL
3. Sideload or centrally deploy the updated manifest

## Inbox Badge / Unread Notes Indicator

The Office Add-in API for mail **does not support** modifying the inbox list view or adding badges to individual emails. This is a platform limitation — the add-in can only operate within its task pane. A possible workaround would be a separate Outlook plugin (VSTO) or a browser extension for Outlook Web, but these are outside the scope of this add-in.

## Updating the Team Members List

Edit the `TEAM_MEMBERS` array at the top of `taskpane.js`:

```javascript
var TEAM_MEMBERS = ["AB", "SR", "JB", "KL", "NEW_INITIALS"];
```

New users who enter their initials on first launch are also added to the local mention list automatically.

## Firebase Structure

```
/email-notes/{sanitisedMessageId}/
  ├── resolved: true/false
  └── notes/
      ├── {pushId}/
      │   ├── author: "AB"
      │   ├── text: "Waiting on invoice from provider"
      │   └── timestamp: 1234567890
      └── {pushId}/
          └── ...
```

## Troubleshooting

- **Add-in doesn't load:** Make sure `node serve.js` is running and you've accepted the certificate at `https://localhost:3000`
- **"Connecting..." message won't go away:** Check your internet connection and Firebase console for any outages
- **Notes not syncing:** Verify the Firebase Realtime Database rules allow read/write access
- **Manifest won't sideload:** Ensure the XML is valid and all URLs use `https://`
