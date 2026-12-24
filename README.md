# Shuwaikh 70 Ledger

Arabic expense ledger for the Shuwaikh 70 project: payments by category (date, amount, description), a summary of total spent by category, notes for amounts still owed on contracts, search, CSV export, and designed PDF and Excel reports. Part of meshari.app.

- Live: https://sh70.meshari.app
- Files: `index.html` (the app), `meshari-auth.js` (shared sign-in for all meshari.app apps, v1.2.2, unchanged copy) and `vendor/supabase-js-2.120.0.js` (the Supabase library that the sign-in file loads). Keep them together: the `vendor` folder sits beside `meshari-auth.js`.
- No code comes from an outside server: the Supabase library is this app's own file since 25 Dec 2026 (it used to be loaded from jsDelivr), like html2canvas. Where each file came from and how it was checked: `vendor/README.md`. Only the font still comes from Google Fonts.
- Reports (1.2.0): `sh70-reports.js` builds the PDF and Excel files on the device from the ledger on screen (nothing is uploaded). It is loaded only when a report is downloaded (footer → تنزيل تقرير). Excel: 5 right-to-left sheets (الملخص, التفصيل, الدفعات, شهري, العقود) with live formulas and a monthly chart. PDF: A4 pages drawn with `vendor/html2canvas.min.js` (html2canvas 1.4.1, MIT, see `vendor/html2canvas-LICENSE.txt`).
- Icons: `apple-touch-icon.png` (iPhone Home Screen), `icon-192.png` / `icon-512.png` / `icon-maskable-512.png` + `manifest.webmanifest` (Android, installed app), `icon.svg` (browser tab).
- Data lives only in Supabase (project "Meshari Applications", table `sh70_records`; kinds `project` (id `main`: name, currency, categories), `entries`, `notes`), protected by row level security: only the owner's account, on a signed-in device, can read or write it. The publishable key in the code is meant to be public.
- A new device asks for email and password once; after that it opens without a password. Devices and sign-out are in Settings (الإعدادات).
- No service worker. Changes from other devices arrive live (Supabase Realtime) and the whole ledger is re-read when the app comes back to the screen after 30 seconds away.
