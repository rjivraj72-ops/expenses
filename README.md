# Granola Kid Finance

A phone-friendly finance tracker for The Granola Kid. It runs on GitHub Pages and reads and writes to a Google Sheet through a Google Apps Script web app.

## Pages

- `index.html`: Finance. Expenses, income, the Manager's Office (GST, reconciliation, profit, cash wave) and CSV/JSON export.
- `create-order.html`: Production Order.

## GST

New expenses get 5% GST by default (or the exact amount when scanned from an invoice). **Bank Fees** and **Debt Repayment** default to **No GST**. You can switch GST on or off for any single expense, both when you add it and when you edit it. Manager's Office → Data Checks flags:

- GST recorded on a fee, interest or loan payment
- $0 GST on a purchase (this is fine if the vendor didn't charge GST)

## Scan an invoice or receipt

Tap **Scan invoice or receipt** at the top of the add form. Choose a PDF or take a photo, and the app fills in the expense or income for you to check. Bills with several taxes (GST, PST, out-of-province HST) are split automatically: GST/HST is claimable, PST is part of the cost. The invoice is attached as the receipt when you save. See `backend/README.md` for the one-time API key setup.

You can also enter taxes by hand on any expense:
- **GST → Split taxes (GST / HST / PST):** enter the subtotal before tax, then each tax from the invoice. GST + HST is saved as claimable GST; PST is added to the expense amount (it can't be claimed back). Amount + GST always equals the invoice total.
- **GST → Exact amount:** type the claimable GST/HST yourself.

Data Checks flags any expense whose GST is more than 5.5% of its amount, which usually means PST was added into the GST. Tap it and use Split taxes to fix it.

## Screens

The app is tuned for iPhone, Mac and the **iPhone Duo** foldable:
- **Folded (cover screen) and Split View:** phone layout.
- **Unfolded upright:** wide single column, with fields side by side.
- **Unfolded sideways:** balances and stats in one row, a slim "This week" strip, and the add form beside your list. The add form scrolls on its own if it's taller than the screen. Production Order shows Add Customer Order on the left and Shopify, Order Window, Running Total and Send on the right.

## Making changes

1. Make changes on a branch, not on `main`.
2. Before you push, run `node scripts/check.mjs`. The **Checks** GitHub Action runs the same checks on every pull request.
3. When you ship, bump `APP_VERSION` near the top of the script in `index.html`. If you change `create-order.html`, bump its footer version and `ORDER_VERSION` in `index.html` together.
4. Merge the pull request. GitHub Pages publishes `main`.

## Backend

The Google Apps Script code is in `backend/Code.gs`. See `backend/README.md` for how to deploy it. GitHub doesn't deploy it automatically, so you paste it into Apps Script yourself.
