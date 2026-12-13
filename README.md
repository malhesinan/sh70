# Shuwaikh 70 Ledger

Arabic expense ledger for the Shuwaikh 70 project: payments by category (date, amount, description), a summary of total spent by category, notes for amounts still owed on contracts, search and CSV export. Part of meshari.app.

- Live: https://sh70.meshari.app
- Files: `index.html` (the app) and `meshari-auth.js` (shared sign-in for all meshari.app apps, v1.1.0, unchanged copy). Keep them in the same folder.
- Icons: `apple-touch-icon.png` (iPhone Home Screen), `icon-192.png` / `icon-512.png` / `icon-maskable-512.png` + `manifest.webmanifest` (Android, installed app), `icon.svg` (browser tab).
- Data lives only in Supabase (project "Meshari Applications", table `sh70_records`; kinds `project` (id `main`: name, currency, categories), `entries`, `notes`), protected by row level security: only the owner's account, on a signed-in device, can read or write it. The publishable key in the code is meant to be public.
- A new device asks for email and password once; after that it opens without a password. Devices and sign-out are in the footer and in Settings (الإعدادات).
- No service worker. Changes from other devices arrive live (Supabase Realtime) and the whole ledger is re-read when the app comes back to the screen after 30 seconds away.
