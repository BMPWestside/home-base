# Home Base

Family shopping lists, to-dos and trackers — a home-screen web app (PWA) on GitHub Pages, synced between phones through a small Google Apps Script web app that saves to your Google Drive.

## Sync backend (one-time, ~5 minutes)
1. <https://script.google.com> → **New project** → name it `Home Base sync`.
2. Replace `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and set your own `HOUSE_KEY`.
3. **Deploy → New deployment → Web app** · Execute as **Me** · Who has access **Anyone** → Deploy → authorise.
4. Copy the **Web app URL** (ends in `/exec`).
5. Open the app → welcome screen (or ⚙︎ → Sync) → paste the URL and key → **Connect**.
6. **Send invite link** to family. They open it → Share → **Add to Home Screen**.

The key is never stored in this repo — only in your Apps Script and on your phones.

## Updating the sync script (keeps the same link)
1. Open your **Home Base sync** project at <https://script.google.com>.
2. Select all of `Code.gs` and paste the new [`apps-script/Code.gs`](apps-script/Code.gs) over it — or [`Code-with-bill-reader.gs`](apps-script/Code-with-bill-reader.gs) if your copy reads bill emails. Put your own `HOUSE_KEY` back on line 10 if you had typed one in.
3. **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy.** Don't use *New deployment*: that makes a new link and the phones stop syncing.
4. Optional: run `backupNow` once from the editor to see the **Home Base backups** folder appear in Drive.

What the script does each day: one backup of your lists, reminders and list pictures into **Home Base backups** (newest 30 kept). To restore, open a backup in Drive, copy all the text, then in Home Base use ⚙︎ → Restore.
