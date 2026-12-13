# Setup: Neon + Cloudflare + GitHub (step by step)

## What you are building
Phase 1 (this guide, no risk to your live app):
- Your Google Sheet and Apps Script stay the live system.
- A **Cloudflare Worker** becomes the secure front door for the API (blocks other websites, caches the catalogue, limits abuse).
- **GitHub** runs an hourly job that copies all your data and order history into **Neon Postgres**, so you have a fast, queryable history and reports.
- Your apps keep working exactly as before. To go back at any time, put the old Apps Script URL back in `API_URL`.

Later phases (move writes to Neon, Sheets becomes a read-only mirror) come after this works. Tell me when you are ready.

## Step 1. GitHub
1. Go to github.com and create a **private** repository named drape60.
2. Upload everything from this folder (GitHub > Add file > Upload files, or use git). Do not make it public.
3. Open the Actions tab and allow workflows.

## Step 2. Neon (database)
1. Sign up at neon.com (free plan, no card).
2. Create a project. Pick the region closest to your customers that is on offer.
3. On the project page press Connect, choose the pooled connection, and copy the connection string. It starts with `postgresql://`. Keep it private.
4. Open the SQL Editor, paste all of `neon/schema.sql`, and press Run. It is safe to run twice.

## Step 3. Add the export to your Apps Script
1. Paste the latest `backend/Code.gs` into Apps Script and save.
2. Project Settings > Script properties > add `SYNC_KEY` with a random string of at least 32 characters (use a password generator). Save it, you need it in Step 4.
3. Deploy > Manage deployments > pencil > New version > Deploy. Copy the Web app URL.

## Step 4. GitHub secrets
Repo > Settings > Secrets and variables > Actions > New repository secret. Add:
- `DATABASE_URL`: the Neon connection string
- `APPS_SCRIPT_URL`: your Apps Script Web app URL
- `SYNC_KEY`: the same string as the Script property

## Step 5. First sync
1. Actions tab > "Sync Sheets to Neon" > Run workflow.
2. When it turns green, open Neon > Tables. You should see stores, products, orders, order_events and more with your data.
3. Try the reports in `neon/queries.sql` in the SQL editor.
It then runs by itself every hour. Press Run workflow any time for an instant sync.

## Step 6. Cloudflare (secure front door)
1. Sign up at cloudflare.com (free) and add your domain. Follow its steps to point your domain's nameservers to Cloudflare.
2. Create an API token: My Profile > API Tokens > Create Token > use the "Edit Cloudflare Workers" template. Copy it. Also copy your Account ID from the dashboard home page.
3. In GitHub secrets add:
   - `CLOUDFLARE_API_TOKEN`
   - `CLOUDFLARE_ACCOUNT_ID`
   - `TOKEN_SECRET`: copy the value of the `TOKEN_SECRET` Script property from Apps Script (it exists after the first login on the new backend).
4. Edit `worker/wrangler.toml`: change `api.drape60fashion.online` to the address you want, and check the ALLOWED_ORIGINS list matches your sites exactly (https, no trailing slash).
5. Commit the change. The "Deploy API Worker" action runs the tests and publishes the Worker.
6. Open https://api.your-domain/health. It should show {"ok":1}.

## Step 7. Point the apps at the Worker
1. In `apps/customer-site/index.html`, `apps/store-site/store.html` and `apps/admin-site/admin.html`, replace the `API_URL` value with `https://api.your-domain/`.
2. Commit and upload the apps. Test: log in, browse, place an order.
3. Problems? Put the old Apps Script URL back. Nothing else changes.
4. Optional later: set `EDGE_AUTH = "1"` in wrangler.toml so the Worker rejects invalid logins before they reach Apps Script. Only do this after everyone has logged in again on the signed-token backend.

## Step 8. Deploy the apps from GitHub (Cloudflare Pages)
Create three Pages projects (Workers & Pages > Create > Pages > Connect to Git), each using this repo with no build command:
- Output directory `apps/customer-site` for your main domain
- Output directory `apps/store-site` for the store domain
- Output directory `apps/admin-site` for the admin domain
From now on every push to main updates the sites. The `_headers` files in each folder apply the security headers.

## Step 9. Protect the API
In the Cloudflare dashboard > Security > WAF > Rate limiting rules, add a rule for your API address, for example 100 requests per 10 seconds per IP, action Block. The free plan includes one rule. Also put the admin site behind Cloudflare Access so only you can open it.

## Costs and limits (check current numbers before relying on them)
- Neon free plan: about 100 compute hours a month per project, and the database sleeps after 5 idle minutes. An hourly sync wakes it for roughly 5 minutes each time. If compute runs at the smallest size, that is around 30 compute hours a month, so it fits.
- GitHub Actions: private repos get a monthly free allowance of minutes. An hourly sync uses about 720 minutes a month, so check Settings > Billing. Do not run it every 15 minutes on a private repo.
- Cloudflare Workers free: 100,000 requests a day.
- Do not put customer data in GitHub files. Only the database and Sheet hold it.

## Backups
- The Sheet: run `installBackupTrigger` in Apps Script once.
- Neon: keeps a short restore history on the free plan. Check your plan's window. Nightly exports to Cloudflare R2 can be added later.

## What is not changed yet
Orders and logins still go through Apps Script and Sheets. Neon is a copy used for history and reports. Moving the live writes to Neon is the next phase.
