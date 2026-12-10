# Launchbay co-invest desk

Distribute co-investment opportunities to investors from your own Outlook, and track opens, replies, interest and follow-ups.

- `public/` — the website (served to the browser)
- `worker.js`, `wrangler.jsonc` — Cloudflare Worker entry and settings (database, file storage)
- `functions/api/` — the site's API: shared data (D1), files (R2), open-tracking pixel, FundTrack import
- `functions/_config.js` — Microsoft app registration IDs
- `functions/_seed.json` — FundTrack investor export (server-side only, never served publicly)

Setup: see **SETUP.md**.
