# Backend (Google Apps Script)

`Code.gs` is the copy of the script attached to the Granola Kid Google Sheet, kept in this repo for backup and review. GitHub doesn't deploy it. You paste it into Apps Script yourself.

## Deploying a change

1. **Set the PIN first (one time only).** In the Apps Script editor, go to ⚙️ Project Settings → Script Properties → Add script property. Set the name to `APP_PIN` and the value to your PIN. If this property is missing, the app shows "PIN isn't set up on the server".
2. Open `Code.gs` in the editor, select everything, and paste in the version from this repo.
3. Click **Deploy → Manage deployments**, then the ✏️ pencil on the existing deployment. Under **Version**, pick **New version**, then click **Deploy**.
   - Don't use "New deployment". That creates a new URL, and the app would stop working.
4. Open the app, unlock it, and add and delete a test expense.

## Invoice reading (Scan invoice or receipt)

The app's **Scan invoice or receipt** button sends the PDF or photo to this script, which asks Claude (Anthropic's API) to read it and sends the amounts back to the app. Nothing is saved until you tap Add.

**One-time setup:**
1. Create an API key at https://console.anthropic.com (Settings → API keys) and add a little credit under Billing. Each invoice costs about a cent or two.
2. In Apps Script, go to ⚙️ Project Settings → Script Properties → Add script property. Set the name to `ANTHROPIC_API_KEY` and paste the key as the value. Never put the key in the code or on GitHub.
3. Optional: add `INVOICE_MODEL` to use a different model. The default is `claude-sonnet-5-5`, and `claude-haiku-5-5` is cheaper.
4. Deploy a new version (see below). The first time, Google asks you to **authorize** the script to "connect to an external service". That's the call to Claude. Approve it.

**How tax is split:** GST and HST (from any province) count as claimable GST/HST. PST, QST and RST are not claimable, so they stay in the expense amount. Expense amount + claimable GST/HST always equals the invoice total.



- **PIN:** the PIN is read from Script Properties, so it never appears in GitHub.
- **Wrong-PIN limit:** after 10 wrong PINs within 15 minutes, all PIN attempts are refused until the 15 minutes pass. Apps Script can't tell callers apart, so this lockout applies to you too. That trade-off is what stops anyone guessing the PIN.
- **GST:** the backend saves 5% GST when the app sends "GST charged", $0 for "No GST", or the exact claimable amount from an invoice (between $0 and 15% of the amount). Older versions of the app that don't send a choice get 5%, the same as before.
- **Receipts on add:** a scanned invoice is attached to the new row as its receipt in the same save.
- **Row safety:** deleting, editing, paying and attaching receipts all check that the row still holds the expected transaction. If it doesn't, nothing changes and the app refreshes.
- **One change at a time:** a script lock stops two quick saves from writing to the same row.
- **Errors:** errors come back as JSON, so the app shows a message instead of a false "✓ Added".
- **Year:** "GST paid YTD" uses the current year automatically.

## Receipts

Uploaded receipts are shared as "anyone with the link can view", because the app displays them as images. The links are long and random, but anyone who has one can open the receipt.


## Shopify orders from Gmail

The backend checks this Google account's Gmail once a day (about 6 am) for Shopify order emails, and whenever you tap **Check Gmail for new orders** in the app. It reads each new one with the same Claude reader as the Scan button, and lists it in the app under **New Shopify orders**, where you tap **Add** or **Skip**. Nothing goes into Income until you tap Add.

- Orders already in Income are skipped, including order-number ranges like `#3170-3202`.
- Each email is read once and listed once, in a sheet called **Order Inbox** that is created automatically.
- Payouts, refunds and other Shopify emails are ignored.

**One-time setup**
1. Paste the new `Code.gs`, save, and deploy a **New version** (Deploy → Manage deployments → ✏️ → New version).
2. In the editor, pick **setupOrderImport** in the function menu and press **Run**. Allow Gmail access when Google asks. This also sets up the daily 6 am check.
3. To turn it off, run **stopOrderImport**.

The script reads the Gmail of the Google account that owns this Apps Script project. If Shopify emails go to a different account, forward them to this one, or set the Script Property `ORDER_GMAIL_QUERY` to match how they arrive (default: `from:shopify.com subject:(order) newer_than:30d`).


## Forwarded store orders and Made Fresh invoices

The same check also reads:
- **Bills you forward** from the Granola Kid Gmail to this account. Forwarded store orders are ignored: orders are entered in Shopify, and Shopify's confirmation is what gets imported.
- **Made Fresh invoices**, forwarded automatically by a Gmail filter in the Granola Kid account. They arrive as Co-Packing expenses with GST, with the invoice PDF attached.

Each one appears in the app under **New from Gmail** to Add or Skip. Numbers already in Income or Expenses are skipped. Set the Script Property `GRANOLA_KID_EMAIL` to the Granola Kid address, so that only forwards from it, plus Made Fresh's own emails, are ever read.


## Event sales

Shopify's order emails (from shopify.com or shopifyemail.com) cover website, POS and wholesale orders, as long as the staff notification recipient is set to **All** locations. In the app, **Add all** puts each day's DTC orders in as one Income line, e.g. `Shopify DTC #3210-3213 (3 orders)`. Wholesale orders and bills always stay separate.
