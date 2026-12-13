# Drape60 security guide

Honest summary: no system can promise "zero threats". What this setup does is block the common attacks, protect data in transit and at rest, and give you tools to spot problems early. Please also have an independent security tester check it before a large launch.

## About SQL injection
Drape60 does not use SQL. Data lives in Google Sheets, so SQL injection cannot happen. The equivalent risks for a sheet are handled instead:
- Formula injection: any text starting with = + - @ is neutralised before it is saved.
- Script injection (XSS): angle brackets, quotes and backticks are removed from customer, store, order and ticket data before saving, and the apps escape text when showing it.
- Oversized or junk input: lengths are capped, and public endpoints are rate limited.

## Encryption
- In transit: all traffic uses HTTPS. The _headers files add HSTS so browsers always use it.
- At rest: Google encrypts Sheets and Drive files by default.
- Logins: tokens are signed with a secret that only the server knows. One-time codes are stored only as signed hashes, never in plain text.
- Secrets (admin key, Razorpay, AI key) live in Script properties on the server and never in the apps.
- Not done: encrypting individual cells. Apps Script has no built-in encryption, and it would stop you searching and reading the data in admin. Protect the Google account and Sheet instead (below).

## What was fixed in this update
1. A serious login flaw: a request could ask for a login code with the role "admin" and receive an admin session. Only customer, store and store-registration roles are now accepted, and sessions can only be created for known roles.
2. One-time codes now use secure random numbers, and a code is cancelled after 5 wrong tries.
3. The admin key is compared safely, failed attempts are logged, and the default key (change-me-123) is refused until you change it.
4. Prices for orders placed without online payment are now recalculated on the server, so nobody can change a price in the browser.
5. The open activity-logging endpoint now has limits so nobody can flood your sheet.
6. All free-text data is cleaned before it is saved (see above), and a few places in the customer app that showed product text unescaped are fixed.
7. Pages cannot be shown inside another site (clickjacking protection).

## Do this after deploying (about 10 minutes)
1. Set a long private ADMIN_KEY in Script properties (at least 10 characters).
2. Delete the TOKEN_SECRET property. It is recreated automatically, and this logs everyone out so any old or stolen logins stop working. Do this once, right after deploying this update.
3. In Apps Script, run installBackupTrigger once. It makes a daily backup copy of the Sheet in a Drive folder called Drape60 Backups and keeps the last 14.
4. Open the Google Sheet, press Share, and set General access to Restricted. Only you should be an editor.
5. Turn on 2-Step Verification for the Google account that owns the Sheet and Apps Script.
6. In Admin > Stores press Run security check. Fix anything marked with a warning.
7. Upload the _headers file from each site folder next to its HTML. They work on Netlify and Cloudflare Pages. GitHub Pages ignores them, so put Cloudflare (free) in front instead.
8. The Content-Security-Policy in _headers is in report-only mode. Open each site, check the browser console for violations, and when it is quiet change Content-Security-Policy-Report-Only to Content-Security-Policy.
9. Put the admin site behind Cloudflare Access or a host password, so only you can reach the page.

## Limits you should know
- Apps Script cannot block by IP address or check which website made a request. Cloudflare in front adds that, plus protection from floods of traffic.
- Login tokens are kept in the browser (localStorage). The XSS protections above reduce the risk, but a browser compromised by malware can still take them.
- Razorpay handles card data. Never collect or store card numbers yourself.
- Collect only the data you need, honour deletion requests, and keep your privacy policy up to date.
- If a key leaks (admin key, Razorpay, AI), replace it straight away in Script properties.
