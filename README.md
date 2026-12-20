# Cake order form → Google Sheet

Two pieces: `index.html` (the form) and `Code.gs` (a small Google script that writes each order as a new row).

## One-time setup (5 minutes)
1. Create a new Google Sheet (e.g. "CreamyCheers Orders"). Leave it empty.
2. In the sheet: **Extensions → Apps Script**. Delete the sample code, paste all of `Code.gs`, click Save.
   - Optional: put your email in `NOTIFY_EMAIL` to get a mail for every order.
3. **Deploy → New deployment → ⚙ Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Deploy, then allow the permissions when asked (Advanced → Go to project).
4. Copy the **Web app URL** (ends in `/exec`).
5. Open `index.html`, find `const ENDPOINT = "";` and paste the URL between the quotes.
6. Open `index.html`, submit a test order, and check the **Orders** tab appears with a new row.

## Sharing the form
Host `index.html` anywhere static (GitHub Pages, Netlify) or just send the file. If you change `Code.gs` later, use **Deploy → Manage deployments → Edit → New version** (the URL stays the same).

## Notes
- Rows get a `Status` column set to "New" – change it to Confirmed / Delivered etc. by hand.
- Bots are filtered by a hidden honeypot field; cell values starting with `= + - @` are neutralised so nobody can inject formulas.
- Customer data goes only to your Google Sheet. Don't commit a filled sheet or exported orders to a public repo.
