# Drape60 cloud repo

Everything in one private GitHub repo, so every change is tracked and deploys automatically.

| Folder | What it is |
|---|---|
| apps/customer-site, store-site, admin-site | The three web apps (deployed with Cloudflare Pages) |
| backend/Code.gs | The Google Apps Script backend (copy and paste into Apps Script when it changes) |
| worker/ | Cloudflare Worker: the secure front door for the API (origin check, caching, rate limit) |
| neon/ | Database schema (schema.sql) and handy reports (queries.sql) |
| sync/ | Copies your Sheets data and history into Neon (runs on GitHub every hour) |
| .github/workflows | The automatic jobs: tests, hourly sync, Worker deploy |

Read SETUP-CLOUD.md first. Never commit passwords or keys. They go in GitHub Secrets.
