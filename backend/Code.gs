// Granola Kid Finance — Google Apps Script backend.
//
// The PIN is NOT stored in this file. In the Apps Script editor go to
// Project Settings → Script Properties and add:  APP_PIN = <your PIN>
// See backend/README.md for deploy steps.

const SS = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1YfY7Eqni5P_E5ILboDAw-BCPIPNTKhHThnIcvKrKrrQ/edit");
const GST_RATE = 0.05;

// Wrong-PIN protection: after MAX_PIN_FAILURES wrong PINs within LOCKOUT_SECONDS,
// every PIN attempt is refused until the window passes. Apps Script can't see who
// is calling, so the lockout applies to everyone (including you) — that's the
// trade-off for making guessing the PIN impractical.
const MAX_PIN_FAILURES = 10;
const LOCKOUT_SECONDS = 15 * 60;

function jsonOutput(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function moneyValue(value) {
  if (value === null || value === undefined || value === "") return 0;
  if (typeof value === "number") return value;
  const parsed = parseFloat(String(value).replace(/[^0-9.-]/g, ""));
  return isNaN(parsed) ? 0 : parsed;
}

function isPaid(value) {
  return String(value || "").trim().toLowerCase() === "yes";
}

function yearOf(value) {
  if (!value) return null;
  const date = value instanceof Date ? value : new Date(value);
  if (isNaN(date.getTime())) return null;
  return date.getFullYear();
}

function roundedMoney(value) {
  return Math.round(moneyValue(value) * 100) / 100;
}

// Claimable sales tax (GST, or HST from other provinces) saved with an expense.
// - gstExact: the exact claimable tax from an invoice (e.g. GST $5.50 + Ontario HST $5.15).
//   Must be between $0 and 15% of the amount (the highest HST rate).
// - otherwise gst > 0 means "GST charged" (5% worked out here) and 0 means "No GST".
// Older versions of the app don't send gst at all — they get 5% like before.
const MAX_TAX_RATE = 0.15;
function expenseGst(p, amount) {
  if (p.gstExact !== undefined && p.gstExact !== null && p.gstExact !== "") {
    const exact = roundedMoney(p.gstExact);
    if (exact < 0 || exact > roundedMoney(amount * MAX_TAX_RATE) + 0.01) throw new Error("gst_exact_out_of_range");
    return exact;
  }
  const charged = p.gst === undefined || p.gst === null || p.gst === "" ? true : moneyValue(p.gst) > 0;
  return charged ? roundedMoney(amount * GST_RATE) : 0;
}

// ---------- PIN ----------

function checkPin(pin) {
  const expected = PropertiesService.getScriptProperties().getProperty("APP_PIN");
  if (!expected) return "pin_not_configured";

  const cache = CacheService.getScriptCache();
  const failures = parseInt(cache.get("pin_failures") || "0", 10);
  if (failures >= MAX_PIN_FAILURES) return "locked";

  if (String(pin || "") === expected) return "";

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const current = parseInt(cache.get("pin_failures") || "0", 10);
    cache.put("pin_failures", String(current + 1), LOCKOUT_SECONDS);
  } finally {
    lock.releaseLock();
  }
  return "invalid_pin";
}

// ---------- Reading ----------

function getFolder() {
  const folders = DriveApp.getFoldersByName("Granola Kid Receipts");
  return folders.hasNext() ? folders.next() : DriveApp.createFolder("Granola Kid Receipts");
}

function getIncomeRows() {
  const sheet = SS.getSheetByName("Income");
  const data = sheet.getDataRange().getValues();
  data.shift();
  return data.map((r, i) => ({
    row: i + 2,
    date: r[0],
    source: r[1],
    customer: r[2],
    amount: r[3],
    paid: r[4],
    receipt: r[5],
    fulfilled: r[6] || "",
    signed: r[7] || ""
  }));
}

function getExpenseRows() {
  const sheet = SS.getSheetByName("Expenses");
  const data = sheet.getDataRange().getValues();
  data.shift();
  return data.map((r, i) => ({
    row: i + 2,
    date: r[0],
    description: r[1],
    category: r[2],
    amount: r[3],
    gst: r[4],
    total: r[5],
    paid: r[6],
    receipt: r[7]
  }));
}

function getOrderRows() {
  const sheet = SS.getSheetByName("Orders");
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  data.shift();
  return data.map((r, i) => ({
    row: i + 2,
    date: r[0],
    Naked: r[1],
    GoNuts: r[2],
    CocoYummy: r[3],
    CranCinnyBliss: r[4],
    DarkDreamy: r[5],
    BulkContainer: r[6]
  }));
}

function getFinanceSummary(incomeRows, expenseRows, capital) {
  const thisYear = new Date().getFullYear();

  const paidIncome = incomeRows.reduce((sum, row) => {
    return sum + (isPaid(row.paid) ? moneyValue(row.amount) : 0);
  }, 0);

  const paidExpenses = expenseRows.reduce((sum, row) => {
    if (!isPaid(row.paid)) return sum;
    const total = moneyValue(row.total);
    return sum + (total > 0 ? total : moneyValue(row.amount));
  }, 0);

  const gstPaidYtd = expenseRows.reduce((sum, row) => {
    if (!isPaid(row.paid)) return sum;
    if (yearOf(row.date) !== thisYear) return sum;
    return sum + moneyValue(row.gst);
  }, 0);

  return {
    cashBalance: roundedMoney(moneyValue(capital) + paidIncome - paidExpenses),
    gstPaidYtd: roundedMoney(gstPaidYtd)
  };
}

function buildPayload() {
  const settings = SS.getSheetByName("The Managers Office");
  const capital = settings.getRange("B1").getValue() || 0;
  const pricing = {
    dtcPrice: settings.getRange("B3").getValue() || 13.29,
    dtcCogs: settings.getRange("D3").getValue() || 5.50,
    wsPrice: settings.getRange("B4").getValue() || 9.30,
    wsCogs: settings.getRange("D4").getValue() || 5.42,
    bulkPrice: settings.getRange("B5").getValue() || 65.00,
    bulkCogs: settings.getRange("D5").getValue() || 44.70
  };

  let cashWave = [];
  const cwSheet = SS.getSheetByName("Cash Wave");
  if (cwSheet && cwSheet.getLastRow() > 1) {
    const cwData = cwSheet.getDataRange().getValues();
    cwData.shift();
    cashWave = cwData.map(function(r) {
      return { date: r[0], mff: r[1], wholesale: r[2], notes: r[3] };
    });
  }

  const income = getIncomeRows();
  const expense = getExpenseRows();
  const orders = getOrderRows();
  const summary = getFinanceSummary(income, expense, capital);

  return {
    income: income,
    expense: expense,
    capital: capital,
    pricing: pricing,
    cashWave: cashWave,
    orders: orders,
    gstPaidYtd: summary.gstPaidYtd,
    cashBalance: summary.cashBalance,
    summary: summary,
    features: ["signed", "unpay"]
  };
}

// ---------- Row safety ----------

// Deleting a row moves every row below it up by one. If the app is working from
// an older list, its row number can point at a different transaction. The app
// sends what it expects to find (amount + description/customer); refuse the
// change if the row doesn't match. Older app versions don't send `match`.
function rowMatches(sheet, p) {
  if (!p.match) return true;
  if (!p.row || p.row < 2 || p.row > sheet.getLastRow()) return false;
  const r = sheet.getRange(p.row, 1, 1, 4).getValues()[0];
  const sameAmount = Math.abs(moneyValue(r[3]) - moneyValue(p.match.amount)) < 0.005;
  const label = String((p.type === "income" ? r[2] : r[1]) || "").trim().toLowerCase();
  const sameLabel = label === String(p.match.label || "").trim().toLowerCase();
  return sameAmount && sameLabel;
}

// ---------- Endpoints ----------

// The app only uses POST. GET is kept so an old bookmark gets a clear answer,
// but it no longer accepts a PIN in the URL (URLs end up in browser history).
function doGet() {
  return jsonOutput({ error: "use_post" });
}

function doPost(e) {
  let p;
  try {
    p = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOutput({ error: "bad_request" });
  }

  const pinError = checkPin(p.pin);
  if (pinError) return jsonOutput({ error: pinError });

  if (p.action === "fetch") return jsonOutput(buildPayload());

  // Reading an invoice doesn't change the Sheet, so it doesn't wait for the write lock.
  if (p.action === "parseInvoice") {
    try {
      return jsonOutput(parseInvoice(p));
    } catch (err) {
      console.error(err);
      return jsonOutput({ error: "invoice_reader_failed: " + (err && err.message ? err.message : err) });
    }
  }

  // One change at a time, so two quick saves can't land on the same row.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return jsonOutput({ error: "busy_try_again" });
  }

  try {
    return jsonOutput(handleChange(p));
  } catch (err) {
    console.error(err);
    return jsonOutput({ error: "server_error: " + (err && err.message ? err.message : err) });
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function handleChange(p) {
  const sheetFor = type => SS.getSheetByName(type === "income" ? "Income" : "Expenses");

  if (p.action === "add") {
    if (p.type === "income") {
      const sheet = SS.getSheetByName("Income");
      const row = sheet.getLastRow() + 1;
      sheet.getRange(row, 1, 1, 7).setValues([[p.date, p.source, "", moneyValue(p.amount), p.paid, "", p.fulfilled || ""]]);
      sheet.getRange(row, 3).setNumberFormat("@").setValue(p.customer);
      if (p.receipt) saveReceipt(sheet, row, "income", p.receipt);
    } else {
      const amount = moneyValue(p.amount);
      const gst = expenseGst(p, amount);
      const total = roundedMoney(amount + gst);
      const expSheet = SS.getSheetByName("Expenses");
      expSheet.appendRow([p.date, p.description, p.category, amount, gst, total, p.paid, ""]);
      if (p.receipt) saveReceipt(expSheet, expSheet.getLastRow(), "expense", p.receipt);

      if (p.category && p.category.includes("Co-Packing")) {
        const cwSheet = SS.getSheetByName("Cash Wave");
        if (cwSheet) {
          const incSheet = SS.getSheetByName("Income");
          const incData = incSheet.getDataRange().getValues();
          incData.shift();
          const prodDate = new Date(p.date);
          const monEnd = new Date(prodDate);
          monEnd.setDate(monEnd.getDate() - (monEnd.getDay() + 6) % 7);
          const monStart = new Date(monEnd);
          monStart.setDate(monStart.getDate() - 7);
          let estWS = 0;
          incData.forEach(function(r) {
            const d = new Date(r[0]);
            if (d >= monStart && d < monEnd) estWS += moneyValue(r[3]);
          });
          cwSheet.appendRow([p.date, total, estWS, p.description]);
        }
      }
    }
    return { ok: true };
  }

  if (p.action === "setCapital") {
    SS.getSheetByName("The Managers Office").getRange("B1").setValue(moneyValue(p.amount));
    return { ok: true };
  }

  if (p.action === "order") {
    SS.getSheetByName("Orders").appendRow([
      p.date,
      p.Naked,
      p.GoNuts,
      p.CocoYummy,
      p.CranCinnyBliss,
      p.DarkDreamy,
      p.BulkContainer
    ]);
    return { ok: true };
  }

  // Everything below changes an existing row.
  if (!["delete", "pay", "unpay", "receipt", "edit"].includes(p.action)) return { error: "unknown_action" };
  const sheet = sheetFor(p.type);
  if (!rowMatches(sheet, p)) return { error: "row_changed" };

  if (p.action === "delete") {
    sheet.deleteRow(p.row);
    return { ok: true };
  }

  if (p.action === "pay" || p.action === "unpay") {
    sheet.getRange(p.row, p.type === "income" ? 5 : 7).setValue(p.action === "pay" ? "yes" : "no");
    return { ok: true };
  }

  if (p.action === "receipt") {
    const file = { data: p.data, mime: p.mime, filename: p.filename };
    // Wholesale: the signed delivery invoice goes in its own column (H), next to the scanned order (F).
    if (p.slot === "signed") {
      if (p.type !== "income") return { error: "bad_request" };
      if (!sheet.getRange(1, 8).getValue()) sheet.getRange(1, 8).setValue("Signed Invoice");
      const link = saveFile(file);
      sheet.getRange(p.row, 8).setValue(link);
      // Delivery day starts the Net 14 clock, unless a shipped date is already set.
      const shipDate = /^\d{4}-\d{2}-\d{2}$/.test(String(p.shipDate || "")) ? p.shipDate : "";
      if (shipDate && !sheet.getRange(p.row, 7).getValue()) sheet.getRange(p.row, 7).setValue(shipDate);
      return { ok: true, link: link };
    }
    const link = saveReceipt(sheet, p.row, p.type, file);
    return { ok: true, link: link };
  }

  // edit
  if (p.type === "income") {
    sheet.getRange(p.row, 1).setValue(p.date);
    sheet.getRange(p.row, 2).setValue(p.source);
    sheet.getRange(p.row, 3).setNumberFormat("@").setValue(p.customer);
    sheet.getRange(p.row, 4).setValue(moneyValue(p.amount));
    sheet.getRange(p.row, 5).setValue(p.paid);
    if (p.fulfilled !== undefined) sheet.getRange(p.row, 7).setValue(p.fulfilled);
  } else {
    const amount = moneyValue(p.amount);
    const gst = expenseGst(p, amount);
    const total = roundedMoney(amount + gst);
    sheet.getRange(p.row, 1, 1, 7).setValues([[p.date, p.description, p.category, amount, gst, total, p.paid]]);
  }
  return { ok: true };
}

// ---------- Receipts ----------

function saveFile(r) {
  const blob = Utilities.newBlob(Utilities.base64Decode(r.data), r.mime, r.filename);
  const file = getFolder().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/uc?id=" + file.getId();
}

function saveReceipt(sheet, row, type, r) {
  const link = saveFile(r);
  sheet.getRange(row, type === "income" ? 6 : 8).setValue(link);
  return link;
}

// ---------- Invoice reading (Claude API) ----------
//
// Setup: Project Settings → Script Properties → add ANTHROPIC_API_KEY.
// Optional: INVOICE_MODEL (defaults to claude-sonnet-5-5).
// The key stays here on the server; it is never sent to the app.

const INVOICE_MODEL_DEFAULT = "claude-sonnet-5-5";
const ANTHROPIC_VERSION = "2026-10-21";
const EXPENSE_CATEGORIES = ["Co-Packing", "Ingredients", "Bags & Boxes", "Shipping & Gas", "Tech & Office", "Ads & Promo", "Business Meal", "Bank Fees", "Debt Repayment"];
const INCOME_SOURCES = ["DTC", "Wholesale", "GST Refund"];
const MAX_INVOICE_BASE64 = 8 * 1024 * 1024;

const INVOICE_SCHEMA = {
  type: "object",
  additionalProperties: false,
  required: ["kind", "vendor_or_customer", "document_number", "date", "currency", "subtotal", "taxes", "total", "paid", "description", "expense_category", "income_source", "notes"],
  properties: {
    kind: { type: "string", enum: ["expense", "income"], description: "expense = a bill/receipt The Granola Kid pays; income = an invoice The Granola Kid issued or money paid to it" },
    vendor_or_customer: { type: "string", description: "Expense: who issued the bill. Income: the customer." },
    document_number: { type: "string", description: "Invoice/bill/order number, or empty string" },
    date: { type: "string", description: "Invoice or payment date as YYYY-MM-DD" },
    currency: { type: "string", description: "3-letter currency code, e.g. CAD" },
    subtotal: { type: "number", description: "Amount before all taxes" },
    taxes: {
      type: "array",
      description: "Every separate tax line exactly as printed (GST, HST, PST, QST, etc.)",
      items: {
        type: "object",
        additionalProperties: false,
        required: ["label", "rate_percent", "amount"],
        properties: {
          label: { type: "string", description: "Tax name as printed, e.g. 'CANADA GST/TPS (5.0%)' or 'BRITISH COLUMBIA PST (7.0%)'" },
          rate_percent: { type: "number", description: "Rate in percent, or 0 if not shown" },
          amount: { type: "number" }
        }
      }
    },
    total: { type: "number", description: "Final total including all taxes" },
    paid: { type: "boolean", description: "true if the document shows it was already paid (e.g. 'Paid on', 'Payment received', card charged)" },
    description: { type: "string", description: "Short description for a bookkeeping line, max 70 characters, e.g. 'Shopify bill #626623709: apps, shipping labels, subscription'" },
    expense_category: { type: "string", enum: EXPENSE_CATEGORIES, description: "Best category if this is an expense" },
    income_source: { type: "string", enum: INCOME_SOURCES, description: "Best source if this is income (Wholesale = store/retailer invoices)" },
    notes: { type: "string", description: "Anything the bookkeeper should double-check, or empty string" }
  }
};

const INVOICE_SYSTEM = "You read bills, receipts and invoices for The Granola Kid, a small granola business in North Vancouver, BC, Canada, registered for GST. " +
  "Extract the fields exactly as printed. Never invent numbers: if something is not on the document, use 0 or an empty string and say so in notes. " +
  "List every tax line separately, even when several provinces appear on one bill. " +
  "Retail customers buying through Shopify are DTC; stores and distributors such as IGA, Stong's Market and Fresh St. Market are Wholesale.";

// Which taxes can be claimed back as input tax credits by a BC GST registrant.
// GST and HST (any province) are claimable; PST, QST and RST are not — they are part of the cost.
function isClaimableTax(label) {
  const l = String(label || "").toUpperCase();
  if (/\b(PST|QST|TVQ|RST)\b/.test(l)) return false;
  return /\b(GST|HST|TPS|TVH)\b/.test(l);
}

function summariseInvoice(inv) {
  const taxes = (inv.taxes || []).map(t => ({ label: String(t.label || "Tax"), rate_percent: moneyValue(t.rate_percent), amount: roundedMoney(t.amount), claimable: isClaimableTax(t.label) }));
  const claimableTax = roundedMoney(taxes.filter(t => t.claimable).reduce((s, t) => s + t.amount, 0));
  const otherTax = roundedMoney(taxes.filter(t => !t.claimable).reduce((s, t) => s + t.amount, 0));
  const subtotal = roundedMoney(inv.subtotal);
  const total = roundedMoney(inv.total);
  const warnings = [];
  if (Math.abs(subtotal + claimableTax + otherTax - total) > 0.02) warnings.push("Subtotal plus taxes doesn't equal the total. Please check the amounts.");
  if (inv.currency && String(inv.currency).toUpperCase() !== "CAD") warnings.push("This invoice is in " + inv.currency + ", not CAD.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(inv.date || ""))) warnings.push("Couldn't read the date.");
  if (inv.notes) warnings.push(String(inv.notes));
  return {
    kind: inv.kind === "income" ? "income" : "expense",
    vendorOrCustomer: String(inv.vendor_or_customer || ""),
    documentNumber: String(inv.document_number || ""),
    date: /^\d{4}-\d{2}-\d{2}$/.test(String(inv.date || "")) ? inv.date : "",
    currency: String(inv.currency || "CAD").toUpperCase(),
    subtotal: subtotal,
    taxes: taxes,
    claimableTax: claimableTax,
    otherTax: otherTax,
    total: total,
    // Expense amount = everything except claimable tax, so amount + GST/HST = what was actually charged.
    expenseAmount: roundedMoney(total - claimableTax),
    paid: inv.paid === true,
    description: String(inv.description || "").slice(0, 90),
    expenseCategory: EXPENSE_CATEGORIES.indexOf(inv.expense_category) >= 0 ? inv.expense_category : "Tech & Office",
    incomeSource: INCOME_SOURCES.indexOf(inv.income_source) >= 0 ? inv.income_source : "Wholesale",
    warnings: warnings
  };
}

function parseInvoice(p) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty("ANTHROPIC_API_KEY");
  if (!key) return { error: "invoice_reader_not_configured" };
  const model = props.getProperty("INVOICE_MODEL") || INVOICE_MODEL_DEFAULT;

  const mime = String(p.mime || "").toLowerCase();
  const data = String(p.data || "");
  if (!data) return { error: "invoice_missing_file" };
  if (data.length > MAX_INVOICE_BASE64) return { error: "invoice_too_large" };

  let fileBlock;
  if (mime === "application/pdf") {
    fileBlock = { type: "document", source: { type: "base64", media_type: "application/pdf", data: data } };
  } else if (["image/jpeg", "image/png", "image/webp", "image/gif"].indexOf(mime) >= 0) {
    fileBlock = { type: "image", source: { type: "base64", media_type: mime, data: data } };
  } else {
    return { error: "invoice_unsupported_type" };
  }

  const body = {
    model: model,
    max_tokens: 4000,
    system: INVOICE_SYSTEM,
    messages: [{ role: "user", content: [fileBlock, { type: "text", text: "Extract this document for bookkeeping." }] }],
    output_config: { format: { type: "json_schema", schema: INVOICE_SCHEMA } }
  };

  const res = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
    method: "post",
    contentType: "application/json",
    headers: { "x-api-key": key, "anthropic-version": ANTHROPIC_VERSION },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  const status = res.getResponseCode();
  let json;
  try { json = JSON.parse(res.getContentText()); } catch (err) { json = {}; }
  if (status !== 200) {
    const msg = json && json.error && json.error.message ? json.error.message : "HTTP " + status;
    return { error: "invoice_reader_failed: " + msg };
  }
  if (json.stop_reason === "refusal") return { error: "invoice_reader_failed: the document couldn't be read" };
  const textBlock = (json.content || []).find(b => b.type === "text");
  if (!textBlock) return { error: "invoice_reader_failed: empty answer" };
  let inv;
  try { inv = JSON.parse(textBlock.text); } catch (err) { return { error: "invoice_reader_failed: unreadable answer" }; }
  return { ok: true, invoice: summariseInvoice(inv), model: model };
}
