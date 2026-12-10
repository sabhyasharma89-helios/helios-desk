# Helios Desk – one-time setup (about 15 minutes)

Helios Desk is a phone app (PWA) for your email matters. It signs in with your
Helios Global Microsoft account and keeps its data in your OneDrive folder
**Helios Tracker App**, which Claude's 10-minute sync already fills. The code holds
no client data and no secrets, so it can sit on a free public host.

## 1. Put the app online (GitHub Pages, free)

1. Sign in at github.com (create a free account if needed).
2. **New repository** → name it `helios-desk` → **Public** → Create.
3. **Add file → Upload files** → drag in *everything inside* this folder
   (index.html, app.js, config.js, sw.js, manifest.webmanifest, msal-browser.min.js,
   .nojekyll and the icons folder) → **Commit changes**.
4. **Settings → Pages** → Source: *Deploy from a branch* → Branch `main`, folder `/ (root)` → Save.
5. After a minute the address appears, e.g. `https://<your-github-name>.github.io/helios-desk/`.
   This is your app address; it must end with `/`.

## 2. Let the app sign in to Microsoft 365 (Microsoft Entra)

1. Go to **entra.microsoft.com** (as an admin of the heliosglobal.in tenant)
   → **Applications → App registrations → New registration**.
2. Name: `Helios Desk`. Supported accounts: *Accounts in this organizational directory only*.
3. Redirect URI: platform **Single-page application (SPA)**, value = your app address from step 1.5
   (for example `https://<your-github-name>.github.io/helios-desk/`) → **Register**.
4. On the overview page copy the **Application (client) ID**.
5. **API permissions → Add a permission → Microsoft Graph → Delegated** → tick
   `User.Read` and `Files.ReadWrite` → Add → **Grant admin consent** (optional but avoids a consent prompt).

The app can only touch your own OneDrive files, and only while you are signed in on your phone.

## 3. Install on your phone

1. Open your app address in **Chrome (Android)** or **Safari (iPhone)**.
2. Paste the client ID from step 2.4 when asked → **Sign in with Microsoft** → approve.
3. Add it to the home screen:
   - Android Chrome: menu ⋮ → **Install app**.
   - iPhone Safari: Share → **Add to Home Screen**.
4. Open it from the home-screen icon. Allow the microphone the first time you tap the mic.

## Using it

- **Today** – Claude's plan for the day: what matters, why, and the next step.
- **Clear my desk by voice** – it reads each matter aloud and you answer:
  `done` · `next` · `tomorrow` / `remind me Monday` · `give it to Ritu` · `urgent` ·
  `note …` · `tell Varun to …` · `Claude, draft …` · `stop`. You can combine:
  "done, and tell Vishal to file the GSTR-1 tomorrow".
- **Mic button** (anywhere) – name the matter and what to do: "mark the Retrotech one done",
  "Claude, draft the fee reminder to Kering". Anything that is not a simple command
  becomes an action point for Claude.
- **Claude tab** – action points you handed over and Claude's reports (drafts in your
  Outlook, calendar holds, answers, or a question back to you). Claude works on them
  in its 10-minute sync, up to 3 at a time. It never sends mail, pays, files or signs.
- Works offline: changes queue and upload when you are back online.

## If something is off

- "Could not reach OneDrive": sign out and in again (clear the site data), or check that
  `Files.ReadWrite` is granted on the app registration.
- Voice: Chrome on Android supports it fully. On iPhone, if the mic does nothing inside
  the installed app, use the keyboard's mic in the text boxes; everything else works the same.
- Change the client ID: clear the site data for the app address, then open it again.
