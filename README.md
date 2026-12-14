# Wearwell: iPhone wardrobe app

| File | Purpose |
|---|---|
| `index.html` | The whole app (UI, logic, icon embedded). Host it on GitHub Pages. |
| `Code.gs` | Apps Script backend: Google Sheet storage, Drive photo upload, token-protected sync endpoint. |
| `apple-touch-icon.png` (180px), `icon-512.png`, `logo.svg` | Logo files. Put `apple-touch-icon.png` next to `index.html` too. |

## Setup with GitHub Pages and a Google Sheet
1. Go to script.google.com and create a project. Paste `Code.gs` into it.
2. Run `setup()` and approve the permissions. It creates the "Wearwell Data" Sheet (Items, Logs, Combos) and a random sync token.
3. Run `showToken()` and copy the token from the execution log.
4. Deploy → New deployment → Web app. Execute as **Me**. Who has access: **Anyone**. Copy the URL ending in `/exec`.
5. Publish `index.html` on GitHub Pages and open it in Safari on your iPhone.
6. Tap the gear icon → **Google Sheet sync**. Paste the `/exec` URL and the token, then tap **Save & sync**.
7. Share → **Add to Home Screen**.

When updating an existing Apps Script backend, deploy a new version from **Deploy → Manage deployments → Edit → New version**. The archive state uses a new `archived` column, which the updated `Code.gs` adds to an existing Items sheet.

If the Sheet is empty and you already have data on the phone, the app offers to upload it. Otherwise the data in the Sheet is loaded.

## How sync works
- **Loading:** the app reads the Sheet with a script request and your token, every time it opens or comes back to the foreground.
- **Saving:** changes go into a queue stored on the phone and are posted to the Sheet. If you are offline, they send later. The app can't read the server's reply, so tap Refresh in Settings to confirm.
- **Photos:** a compressed photo is sent with the piece and `Code.gs` saves it to a Drive folder called "Wearwell Photos" (link-view access). The Sheet only stores the link.
- **Without a URL and token:** the app saves on the phone only.

## Security
- The token is stored in the browser's local storage on that device. Anyone with the token can read and change your Sheet data, so don't share it or commit it. Run `rotateToken()` to replace it.
- "Anyone" access is needed so GitHub Pages can reach the script. The built-in page is disabled by default and every read and write needs the token.
- Don't keep sensitive information in item names or notes.

## Optional: host the page from Apps Script instead
Run `enableHostedUi()`, add `index.html` to the project, and open the `/exec` URL. No URL or token is needed there. Run `installIcon()` for the Home Screen icon. Run `disableHostedUi()` to turn it back off.

## Features
- **Today:** greeting, today's outfit status, week count, day streak, "Need inspiration?" suggestions that favor pieces you haven't worn lately, a "Due for a wear" shelf, and an iPhone install tip.
- **Closet:** Two categories (Tops and Pants), search, 8 sort options, favorites, photo from camera or library (compressed), image URLs, color, brand, price, season and tags. You can edit, archive and restore, or delete pieces.
- **Combos:** save any set of pieces and wear it in one tap.
- **Log:** several pieces per outfit, mood, notes, grouped by month.
- **Insights:** outfits by weekday, a 5-week calendar, most worn, best cost per wear, closet value, never-worn count.
- **Settings:** sync status, Sheet connection, JSON export and import.
- Light theme only. On laptop screens (900px and wider) the tab bar becomes a left sidebar and sheets open as centered dialogs.
- iPhone polish: safe areas, a bottom tab bar, bottom sheets, 16px inputs (no zoom), and an offline cache with background sync.
