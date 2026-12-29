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
  // Donations to a charity never carry GST.
  if (String(p.category || "").indexOf("Donations") >= 0) return 0;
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
    terms: parseInt(r[8], 10) > 0 ? parseInt(r[8], 10) : "",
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
    orderInbox: getInboxRows(),
    features: ["signed", "unpay", "inbox", "readDate"]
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

  // Remind with attachment: send back a file the app saved (signed invoice / order copy).
  // Only files in the app's own "Granola Kid Receipts" Drive folder are ever returned.
  if (p.action === "getFile") return jsonOutput(getAppFile(p.url));

  // "Check Gmail now" from the app. checkShopifyOrders takes its own lock.
  if (p.action === "checkOrders") {
    try {
      const r = checkShopifyOrders();
      if (r && r.skipped) return jsonOutput({ error: "busy_try_again" });
      return jsonOutput({ ok: true, result: r, orderInbox: getInboxRows() });
    } catch (err) {
      console.error(err);
      return jsonOutput({ error: "order_check_failed: " + (err && err.message ? err.message : err) });
    }
  }

  // Reading an invoice doesn't change the Sheet, so it doesn't wait for the write lock.
  if (p.action === "parseInvoice") {
    try {
      return jsonOutput(parseInvoice(p));
    } catch (err) {
      console.error(err);
      return jsonOutput({ error: "invoice_reader_failed: " + (err && err.message ? err.message : err) });
    }
  }

  // Proof of delivery: read the delivered date off a Shopify screenshot or signed invoice.
  // Read-only, so it doesn't wait for the write lock.
  if (p.action === "readDeliveryDate") {
    try {
      return jsonOutput(readDeliveryDate(p));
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
  if (!["delete", "pay", "unpay", "receipt", "edit", "inboxAdd", "inboxSkip", "inboxCombine"].includes(p.action)) return { error: "unknown_action" };
  if (p.action === "inboxAdd" || p.action === "inboxSkip") return handleInbox(p);
  if (p.action === "inboxCombine") return combineInbox(p);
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
      if (shipDate && (p.setShipDate === true || !sheet.getRange(p.row, 7).getValue())) sheet.getRange(p.row, 7).setValue(shipDate);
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
    if (p.terms !== undefined) setTerms(sheet, p.row, p.terms);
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
const EXPENSE_CATEGORIES = ["Co-Packing", "Ingredients", "Bags & Boxes", "Shipping & Gas", "Tech & Office", "Ads & Promo", "Business Meal", "Bank Fees", "Debt Repayment", "Donations"];
const INCOME_SOURCES = ["DTC", "Wholesale", "GST Refund"];
const MAX_INVOICE_BASE64 = 8 * 1024 * 1024;

const INVOICE_SCHEMA = {
  type: "object",
  additionalProperties: false,
  required: ["is_business_document", "kind", "vendor_or_customer", "document_number", "date", "currency", "subtotal", "taxes", "total", "paid", "description", "expense_category", "income_source", "notes"],
  properties: {
    is_business_document: { type: "boolean", description: "true if this is an order, invoice, bill or receipt involving The Granola Kid; false for anything else (newsletters, personal mail, chat)" },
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
  "Retail customers buying through Shopify are DTC; stores and distributors such as IGA, Stong's Market and Fresh St. Market are Wholesale. " +
  "A charitable donation receipt (e.g. from DSRF) is an expense in Donations, with no GST. An order a store sends to The Granola Kid is income (Wholesale), even before it is invoiced. Made Fresh Foods (MFF) is The Granola Kid's co-packer: its invoices are expenses in Co-Packing.";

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
    isBusinessDocument: inv.is_business_document !== false,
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

  return readDocument([fileBlock, { type: "text", text: "Extract this document for bookkeeping." }]);
}

// Sends content blocks (PDF / image / text) to the Claude reader and returns { ok, invoice } or { error }.
function readDocument(content) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty("ANTHROPIC_API_KEY");
  if (!key) return { error: "invoice_reader_not_configured" };
  const model = props.getProperty("INVOICE_MODEL") || INVOICE_MODEL_DEFAULT;
  const body = {
    model: model,
    max_tokens: 4000,
    system: INVOICE_SYSTEM,
    messages: [{ role: "user", content: content }],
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


// ---------- Delivered date from proof of delivery ----------
// The app sends the picture when "Signed / Delivered" is tapped; the date read here only
// fills in the "Delivered on" box. Nothing is saved until the person taps Save.
const DELIVERY_SCHEMA = {
  type: "object",
  additionalProperties: false,
  required: ["found", "delivered_date", "evidence"],
  properties: {
    found: { type: "boolean", description: "true only if a delivery date is visible" },
    delivered_date: { type: "string", description: "The delivered date as YYYY-MM-DD, or empty string" },
    evidence: { type: "string", description: "Short words showing where the date came from, e.g. 'Delivered Dec 27 (Canada Post tracking)', max 80 characters" }
  }
};

const DELIVERY_SYSTEM = "You read proof-of-delivery pictures for The Granola Kid, a granola business in North Vancouver, BC. " +
  "A picture is either a Shopify order screenshot with courier tracking, or a delivery invoice a store signed. " +
  "Find the date the order was delivered. On a Shopify screenshot use the date next to 'Delivered' (or 'Delivered on'); never the order date, 'Fulfilled', 'Shipped', 'In transit' or 'Label created' dates. " +
  "On a signed invoice use the date written by the signature or a 'Received' date; if only the invoice date is printed, use it and say so in evidence. " +
  "If the year is missing, use the most recent such date on or before today. If no delivery date is visible, set found to false and leave the date empty. Never guess.";

function fileBlockFor(mime, data) {
  mime = String(mime || "").toLowerCase();
  if (mime === "application/pdf") return { type: "document", source: { type: "base64", media_type: "application/pdf", data: data } };
  if (["image/jpeg", "image/png", "image/webp", "image/gif"].indexOf(mime) >= 0) return { type: "image", source: { type: "base64", media_type: mime, data: data } };
  return null;
}

// Sends one request to Claude with a JSON schema; returns { ok, data } or { error }.
function askClaudeJson(system, content, schema, maxTokens) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty("ANTHROPIC_API_KEY");
  if (!key) return { error: "invoice_reader_not_configured" };
  const model = props.getProperty("INVOICE_MODEL") || INVOICE_MODEL_DEFAULT;
  const res = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
    method: "post",
    contentType: "application/json",
    headers: { "x-api-key": key, "anthropic-version": ANTHROPIC_VERSION },
    payload: JSON.stringify({ model: model, max_tokens: maxTokens || 1000, system: system, messages: [{ role: "user", content: content }], output_config: { format: { type: "json_schema", schema: schema } } }),
    muteHttpExceptions: true
  });
  const status = res.getResponseCode();
  let json;
  try { json = JSON.parse(res.getContentText()); } catch (err) { json = {}; }
  if (status !== 200) return { error: "invoice_reader_failed: " + (json && json.error && json.error.message ? json.error.message : "HTTP " + status) };
  if (json.stop_reason === "refusal") return { error: "invoice_reader_failed: the picture couldn't be read" };
  const textBlock = (json.content || []).find(b => b.type === "text");
  if (!textBlock) return { error: "invoice_reader_failed: empty answer" };
  try { return { ok: true, data: JSON.parse(textBlock.text) }; } catch (err) { return { error: "invoice_reader_failed: unreadable answer" }; }
}

// A read date only counts if it's a real date, not in the future, and within the last 400 days.
function checkedDeliveryDate(read, today) {
  const s = String(read || "");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return "";
  const d = new Date(s + "T12:00:00Z"), t = new Date(today + "T12:00:00Z");
  if (isNaN(d.getTime()) || d.toISOString().slice(0, 10) !== s) return "";
  const days = (t - d) / 864e5;
  return days >= 0 && days <= 400 ? s : "";
}

function readDeliveryDate(p) {
  const data = String(p.data || "");
  if (!data) return { error: "invoice_missing_file" };
  if (data.length > MAX_INVOICE_BASE64) return { error: "invoice_too_large" };
  const block = fileBlockFor(p.mime, data);
  if (!block) return { error: "invoice_unsupported_type" };
  const today = Utilities.formatDate(new Date(), "America/Vancouver", "yyyy-MM-dd");
  const hint = "Today is " + today + "." + (p.customer ? " The order is for " + String(p.customer).slice(0, 80) + "." : "") + " When was it delivered?";
  const r = askClaudeJson(DELIVERY_SYSTEM, [block, { type: "text", text: hint }], DELIVERY_SCHEMA, 400);
  if (r.error) return r;
  const date = r.data && r.data.found ? checkedDeliveryDate(r.data.delivered_date, today) : "";
  return { ok: true, date: date, evidence: date ? String(r.data.evidence || "").slice(0, 100) : "" };
}

// =====================================================================
// Shopify orders from Gmail
// ---------------------------------------------------------------------
// Once a day (about 6 am), and whenever "Check Gmail now" is tapped in the app, checkShopifyOrders() looks in this Google account's Gmail
// for Shopify order emails, reads each new one with the same Claude reader the
// Scan button uses, and puts it in the "Order Inbox" sheet as "new". Nothing is
// added to Income until someone taps Add in the app, so a bad read never lands
// in the books. Orders already in Income or the inbox are never queued twice.
//
// One-time setup: in the Apps Script editor pick setupOrderImport and press Run,
// then allow Gmail access when Google asks. Change the search with the Script
// Property ORDER_GMAIL_QUERY if Shopify's emails come from somewhere else.
// =====================================================================

const INBOX_SHEET = "Order Inbox";
const INBOX_HEADERS = ["Received", "Order #", "Customer", "Source", "Amount", "Subtotal", "Shipping", "Taxes", "Paid", "Status", "Email", "Message ID", "Order date", "Notes", "Type", "Category", "GST", "Attachment", "Terms"];
const ORDER_GMAIL_QUERY_DEFAULT = 'from:(shopify.com OR shopifyemail.com) subject:(order) newer_than:30d';
const MAX_ORDER_READS_PER_RUN = 10;

function inboxSheet() {
  let sh = SS.getSheetByName(INBOX_SHEET);
  if (!sh) {
    sh = SS.insertSheet(INBOX_SHEET);
    sh.getRange(1, 1, 1, INBOX_HEADERS.length).setValues([INBOX_HEADERS]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange("B:B").setNumberFormat("@");
  } else if (sh.getRange(1, INBOX_HEADERS.length).getValue() !== INBOX_HEADERS[INBOX_HEADERS.length - 1]) {
    sh.getRange(1, 1, 1, INBOX_HEADERS.length).setValues([INBOX_HEADERS]).setFontWeight("bold");
  }
  return sh;
}

function getInboxRows() {
  const sh = SS.getSheetByName(INBOX_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, INBOX_HEADERS.length).getValues()
    .map((r, k) => ({ id: k + 2, received: r[0], orderNumber: String(r[1] || ""), customer: String(r[2] || ""), source: String(r[3] || ""), amount: moneyValue(r[4]), subtotal: moneyValue(r[5]), shipping: moneyValue(r[6]), taxes: String(r[7] || ""), paid: String(r[8] || "no"), status: String(r[9] || ""), email: String(r[10] || ""), orderDate: r[12], notes: String(r[13] || ""), type: r[14] === "expense" ? "expense" : "income", category: String(r[15] || ""), gst: moneyValue(r[16]), attachment: String(r[17] || ""), terms: parseInt(r[18], 10) > 0 ? parseInt(r[18], 10) : "" }))
    .filter(r => r.status === "new");
}

// Every order number already in Income (e.g. "#3203", "Stongs Market ##3203", or a range "#3170-3202").
function knownOrderNumbers() {
  const known = {};
  const inc = SS.getSheetByName("Income");
  if (inc && inc.getLastRow() > 1) {
    inc.getRange(2, 3, inc.getLastRow() - 1, 1).getValues().forEach(r => {
      const text = String(r[0] || "");
      const range = text.match(/#+\s*(\d{3,})\s*[-–]\s*#?(\d{3,})/);
      if (range) { const a = +range[1], b = +range[2]; if (b >= a && b - a < 500) for (let n = a; n <= b; n++) known[String(n)] = true; }
      (text.match(/\d{3,}/g) || []).forEach(n => { known[n] = true; });
    });
  }
  const sh = SS.getSheetByName(INBOX_SHEET);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().forEach(r => { if (r[0]) known[String(r[0])] = true; });
  return known;
}

// Every invoice number already in Expenses (e.g. "MadeFresh Foods BC inv #40898").
function knownExpenseNumbers() {
  const known = {};
  const ex = SS.getSheetByName("Expenses");
  if (ex && ex.getLastRow() > 1) ex.getRange(2, 2, ex.getLastRow() - 1, 1).getValues().forEach(r => { (String(r[0] || "").match(/\d{3,}/g) || []).forEach(n => { known[n] = true; }); });
  const sh = SS.getSheetByName(INBOX_SHEET);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 2, sh.getLastRow() - 1, 15).getValues().forEach(r => { if (r[0] && r[13] === "expense") known[String(r[0])] = true; });
  return known;
}

function seenMessageIds() {
  const seen = {};
  const sh = SS.getSheetByName(INBOX_SHEET);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 12, sh.getLastRow() - 1, 1).getValues().forEach(r => { if (r[0]) seen[String(r[0])] = true; });
  return seen;
}

const ORDER_SCHEMA = {
  type: "object",
  additionalProperties: false,
  required: ["is_order", "order_number", "customer_name", "company", "is_wholesale", "order_date", "subtotal", "shipping", "taxes", "total", "payment_status", "payment_terms_days", "notes"],
  properties: {
    is_order: { type: "boolean", description: "true only if this email announces a new order placed with The Granola Kid (not a refund, cancellation, payout, marketing or shipping update)" },
    order_number: { type: "string", description: "Order number digits only, e.g. 3203" },
    customer_name: { type: "string", description: "Person who placed the order" },
    company: { type: "string", description: "Business name from the order or addresses, or empty string" },
    is_wholesale: { type: "boolean", description: "true when the buyer is a store, café, market or other business (e.g. IGA, Stong's Market, Fresh St. Market), or the order is on invoice / net terms / payment pending; false for an individual shopper paying by card" },
    order_date: { type: "string", description: "YYYY-MM-DD" },
    subtotal: { type: "number" },
    shipping: { type: "number" },
    taxes: { type: "array", items: { type: "object", additionalProperties: false, required: ["label", "amount"], properties: { label: { type: "string" }, amount: { type: "number" } } } },
    total: { type: "number", description: "Order total including taxes and shipping" },
    payment_status: { type: "string", enum: ["paid", "pending", "unknown"] },
    payment_terms_days: { type: "integer", description: "Days to pay from the payment terms shown, e.g. 'Net 15' -> 15, 'Net 30' -> 30; 0 if paid by card or no terms are shown" },
    notes: { type: "string", description: "Anything to double-check, or empty string" }
  }
};

// A date read from an email can lack a year ("Dec 27"), and the reader may guess the wrong one.
// Dates in this year or last year (and not in the future) are kept. Otherwise, if moving the date
// to the year the email was sent (or the year before) puts it within 60 days, use that; if not,
// use the day the email was sent.
function sensibleDate(read, sent) {
  const sentYmd = fmtYmd(sent);
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(read || ""));
  if (!m) return sentYmd;
  const days = ymd => Math.round((new Date(ymd + "T12:00:00") - new Date(sentYmd + "T12:00:00")) / 86400000);
  if (Math.abs(days(m[0])) <= 60) return m[0];
  const year = +sentYmd.slice(0, 4);
  // A real older document (this year or last, not in the future) keeps its date.
  if ((+m[1] === year || +m[1] === year - 1) && days(m[0]) <= 7) return m[0];
  for (const y of [year, year - 1]) {
    const candidate = y + "-" + m[2] + "-" + m[3];
    if (Math.abs(days(candidate)) <= 60) return candidate;
  }
  return sentYmd;
}

function readOrderEmail(subject, body, sent) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty("ANTHROPIC_API_KEY");
  if (!key) throw new Error("invoice_reader_not_configured");
  const model = props.getProperty("INVOICE_MODEL") || INVOICE_MODEL_DEFAULT;
  const res = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
    method: "post",
    contentType: "application/json",
    headers: { "x-api-key": key, "anthropic-version": ANTHROPIC_VERSION },
    payload: JSON.stringify({
      model: model,
      max_tokens: 2000,
      system: "You read Shopify order notification emails for The Granola Kid, a small granola business in North Vancouver, BC. Extract the fields exactly as written. Never invent numbers: use 0 or an empty string when something isn't in the email.",
      messages: [{ role: "user", content: "This email was sent on " + (sent ? fmtYmd(sent) : "an unknown date") + ". If a date in it has no year, use the year the email was sent.\n\nSubject: " + subject + "\n\n" + String(body || "").slice(0, 15000) }],
      output_config: { format: { type: "json_schema", schema: ORDER_SCHEMA } }
    }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error("order_reader_failed: HTTP " + res.getResponseCode());
  const json = JSON.parse(res.getContentText());
  const textBlock = (json.content || []).find(b => b.type === "text");
  if (!textBlock) throw new Error("order_reader_failed: empty answer");
  return JSON.parse(textBlock.text);
}

function fmtYmd(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd"); }

function checkShopifyOrders() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { skipped: "busy" };
  const result = { queued: 0, alreadyKnown: 0, notOrders: 0, errors: [] };
  try {
    checkShopifyEmails(result);
    checkForwardedDocs(result);
  } finally {
    lock.releaseLock();
  }
  console.log(JSON.stringify(result));
  return result;
}

function checkShopifyEmails(result) {
  {
    const query = PropertiesService.getScriptProperties().getProperty("ORDER_GMAIL_QUERY") || ORDER_GMAIL_QUERY_DEFAULT;
    const known = knownOrderNumbers();
    const seen = seenMessageIds();
    const sh = inboxSheet();
    const threads = GmailApp.search(query, 0, 40);
    let reads = 0;
    const messages = [];
    threads.forEach(t => t.getMessages().forEach(m => messages.push({ m: m, t: t })));
    messages.sort((a, b) => a.m.getDate() - b.m.getDate());
    for (let k = 0; k < messages.length; k++) {
      const m = messages[k].m;
      const id = m.getId();
      if (seen[id]) continue;
      const subject = m.getSubject() || "";
      const quick = subject.match(/order\s*#?\s*(\d{3,})/i);
      if (quick && known[quick[1]]) { result.alreadyKnown++; continue; }
      if (reads >= MAX_ORDER_READS_PER_RUN) break;
      reads++;
      let o;
      try { o = readOrderEmail(subject, m.getPlainBody(), m.getDate()); }
      catch (err) { result.errors.push(String(err && err.message || err)); continue; }
      const num = String(o.order_number || (quick && quick[1]) || "").replace(/\D+/g, "");
      if (!o.is_order || !num) {
        // Remember non-order emails so they aren't read again.
        sh.appendRow([fmtYmd(m.getDate()), "", subject.slice(0, 80), "", "", "", "", "", "", "ignored", "", id, "", "Not an order email"]);
        seen[id] = true; result.notOrders++; continue;
      }
      if (known[num]) { result.alreadyKnown++; seen[id] = true; continue; }
      const who = (o.company || o.customer_name || "Shopify order").trim();
      const taxes = (o.taxes || []).map(t => t.label + " " + roundedMoney(t.amount).toFixed(2)).join("; ");
      // Shopify sends this email the moment the order is submitted, so that day is the order date.
      const orderDate = fmtYmd(m.getDate());
      sh.appendRow([fmtYmd(m.getDate()), num, who, o.is_wholesale ? "Wholesale" : "DTC", roundedMoney(o.total), roundedMoney(o.subtotal), roundedMoney(o.shipping), taxes,
        o.payment_status === "paid" ? "yes" : "no", "new", messages[k].t.getPermalink(), id, orderDate, String(o.notes || "").slice(0, 200),
        "income", "", 0, "", Math.max(0, Math.min(120, parseInt(o.payment_terms_days, 10) || 0)) || ""]);
      sh.getRange(sh.getLastRow(), 2).setNumberFormat("@").setValue(num);
      known[num] = true; seen[id] = true; result.queued++;
    }
  }
}

// ---------------------------------------------------------------------
// Forwarded store orders and Made Fresh invoices
// ---------------------------------------------------------------------
// Store orders: forward the store's email from the Granola Kid Gmail to this one.
// Made Fresh invoices: a Gmail filter in the Granola Kid account forwards them here.
// Each one is read (email text + any PDF or photo attached), the attachment is saved
// to Drive, and it waits in the Order Inbox as income (Wholesale) or an expense
// (e.g. Co-Packing) until someone taps Add in the app.
// Set the Script Property GRANOLA_KID_EMAIL to the Granola Kid address so only its forwards are read;
// or replace the whole search with DOC_GMAIL_QUERY.
const DOC_GMAIL_QUERY_DEFAULT = 'newer_than:30d -from:(shopify.com OR shopifyemail.com) (subject:(fwd OR fw) OR from:(madefreshfoods.com OR madefresh OR madefreshfoods OR "made fresh"))';
const MAX_ATTACHMENT_BYTES = 5 * 1024 * 1024;
const READABLE_TYPES = ["application/pdf", "image/jpeg", "image/png", "image/webp", "image/gif"];

function checkForwardedDocs(result) {
  const props = PropertiesService.getScriptProperties();
  // With GRANOLA_KID_EMAIL set, only forwards from that address (plus Made Fresh) are read,
  // so nothing else forwarded to this inbox is ever looked at.
  const gk = String(props.getProperty("GRANOLA_KID_EMAIL") || "").trim();
  const query = props.getProperty("DOC_GMAIL_QUERY") ||
    (gk ? 'newer_than:30d -from:(shopify.com OR shopifyemail.com) (from:' + gk + ' OR from:(madefreshfoods.com OR madefresh OR madefreshfoods OR "made fresh"))' : DOC_GMAIL_QUERY_DEFAULT);
  const knownIncome = knownOrderNumbers();
  const knownExpense = knownExpenseNumbers();
  const seen = seenMessageIds();
  const sh = inboxSheet();
  const messages = [];
  GmailApp.search(query, 0, 40).forEach(t => t.getMessages().forEach(m => messages.push({ m: m, t: t })));
  messages.sort((a, b) => a.m.getDate() - b.m.getDate());
  let reads = 0;
  for (let k = 0; k < messages.length; k++) {
    const m = messages[k].m, id = m.getId();
    if (seen[id]) continue;
    if (reads >= MAX_ORDER_READS_PER_RUN) break;
    reads++;
    const files = m.getAttachments({ includeInlineImages: false })
      .filter(a => READABLE_TYPES.indexOf(String(a.getContentType()).toLowerCase()) >= 0 && a.getSize() <= MAX_ATTACHMENT_BYTES)
      .slice(0, 3);
    const content = files.map(a => {
      const type = String(a.getContentType()).toLowerCase();
      const data = Utilities.base64Encode(a.getBytes());
      return type === "application/pdf"
        ? { type: "document", source: { type: "base64", media_type: "application/pdf", data: data } }
        : { type: "image", source: { type: "base64", media_type: type, data: data } };
    });
    content.push({ type: "text", text: "If a date has no year, use the year this email was sent (" + fmtYmd(m.getDate()) + ").\nEmail (may be forwarded)\nFrom: " + m.getFrom() + "\nSubject: " + m.getSubject() + "\nDate: " + m.getDate() +
      "\n\n" + String(m.getPlainBody() || "").slice(0, 12000) + "\n\nExtract the order or invoice in this email (and its attachments) for bookkeeping." });
    const res = readDocument(content);
    if (res.error) { result.errors.push(res.error); continue; }
    const inv = res.invoice;
    const num = String(inv.documentNumber || "").replace(/\D+/g, "");
    if (!inv.isBusinessDocument || !(inv.total > 0)) {
      sh.appendRow([fmtYmd(m.getDate()), "", String(m.getSubject() || "").slice(0, 80), "", "", "", "", "", "", "ignored", "", id, "", "Not an order or invoice"]);
      seen[id] = true; result.notOrders++; continue;
    }
    if (inv.kind === "income") {
      // Store orders are entered in Shopify, and its confirmation is what gets imported.
      // Reading the forwarded PO too would count the same order twice under two numbers.
      sh.appendRow([fmtYmd(m.getDate()), num, inv.vendorOrCustomer, "", "", "", "", "", "", "ignored", "", id, "", "Order: comes in through Shopify instead"]);
      seen[id] = true; result.notOrders++; continue;
    }
    const known = inv.kind === "income" ? knownIncome : knownExpense;
    if (num && known[num]) { result.alreadyKnown++; seen[id] = true; sh.appendRow([fmtYmd(m.getDate()), num, inv.vendorOrCustomer, "", "", "", "", "", "", "duplicate", "", id, "", "Already in the app"]); continue; }
    let attachment = "";
    if (files.length) { try { const a = files[0]; attachment = saveFile({ data: Utilities.base64Encode(a.getBytes()), mime: a.getContentType(), filename: (inv.kind === "income" ? "order_" : "invoice_") + (num || id) + "_" + a.getName() }); } catch (err) { result.errors.push("attachment: " + err); } }
    const who = inv.vendorOrCustomer || "Unknown";
    const label = inv.kind === "income" ? who : (who + (num ? " inv #" + num : "")).slice(0, 90);
    const taxes = (inv.taxes || []).map(t => t.label + " " + t.amount.toFixed(2)).join("; ");
    const amount = inv.kind === "income" ? inv.total : inv.expenseAmount;
    const category = inv.kind === "income" ? "" : inv.expenseCategory;
    sh.appendRow([fmtYmd(m.getDate()), num, label, inv.kind === "income" ? inv.incomeSource : category, amount, inv.subtotal, 0, taxes,
      inv.paid ? "yes" : "no", "new", messages[k].t.getPermalink(), id, sensibleDate(inv.date, m.getDate()), (inv.warnings || []).join(" ").slice(0, 200),
      inv.kind, category, inv.kind === "income" ? 0 : inv.claimableTax, attachment]);
    sh.getRange(sh.getLastRow(), 2).setNumberFormat("@").setValue(num);
    if (num) known[num] = true;
    seen[id] = true; result.queued++;
  }
}

// Run once from the editor: asks for Gmail permission, checks the inbox now, and
// schedules a daily check at about 6 am. Safe to run again (keeps a single schedule).
function setupOrderImport() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "checkShopifyOrders").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("checkShopifyOrders").timeBased().everyDays(1).atHour(6).create();
  inboxSheet();
  const r = checkShopifyOrders();
  console.log("Order import is on. First check: " + JSON.stringify(r));
}

function stopOrderImport() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "checkShopifyOrders").forEach(t => ScriptApp.deleteTrigger(t));
}

function handleInbox(p) {
  const sh = SS.getSheetByName(INBOX_SHEET);
  if (!sh || !p.id || p.id < 2 || p.id > sh.getLastRow()) return { error: "row_changed" };
  const r = sh.getRange(p.id, 1, 1, INBOX_HEADERS.length).getValues()[0];
  if (String(r[1]) !== String(p.orderNumber || "")) return { error: "row_changed" };
  if (r[9] !== "new") return { error: "already_handled" };
  if (p.action === "inboxSkip") { sh.getRange(p.id, 10).setValue("skipped"); return { ok: true }; }
  const attachment = String(r[17] || "");
  if (r[14] === "expense") {
    const CAT = { "Co-Packing": "📦 Co-Packing", "Ingredients": "🌾 Ingredients", "Bags & Boxes": "🏷️ Bags & Boxes", "Shipping & Gas": "🚚 Shipping & Gas", "Tech & Office": "💻 Tech & Office", "Ads & Promo": "📢 Ads & Promo", "Business Meal": "☕ Business Meal", "Bank Fees": "🏦 Bank Fees", "Debt Repayment": "💳 Debt Repayment", "Donations": "🎗️ Donations" };
    const cat = String(p.category || r[15] || "Co-Packing");
    const date = r[12] instanceof Date ? fmtYmd(r[12]) : String(r[12] || r[0] || "");
    const out = handleChange({ action: "add", type: "expense", date: date, description: String(r[2] || ""), category: CAT[cat] || cat, amount: moneyValue(r[4]), gstExact: moneyValue(r[16]), paid: p.paid === "yes" ? "yes" : "no" });
    if (out && out.error) return out;
    const ex = SS.getSheetByName("Expenses");
    if (attachment) ex.getRange(ex.getLastRow(), 8).setValue(attachment);
    sh.getRange(p.id, 10).setValue("added");
    return { ok: true, row: ex.getLastRow() };
  }
  const source = p.source === "Wholesale" ? "🏢 Wholesale" : "🛍️ DTC";
  const paid = p.paid === "yes" ? "yes" : "no";
  const orderDate = r[12] instanceof Date ? fmtYmd(r[12]) : String(r[12] || r[0] || "");
  const customer = String(r[2] || "").trim() + " #" + r[1];
  const inc = SS.getSheetByName("Income");
  const row = inc.getLastRow() + 1;
  inc.getRange(row, 1, 1, 7).setValues([[orderDate, source, "", moneyValue(r[4]), paid, "", ""]]);
  inc.getRange(row, 3).setNumberFormat("@").setValue(customer);
  if (attachment) inc.getRange(row, 6).setValue(attachment);
  const terms = parseInt(r[18], 10);
  if (p.source === "Wholesale" && terms > 0) setTerms(inc, row, terms);
  sh.getRange(p.id, 10).setValue("added");
  sh.getRange(p.id, 4).setValue(p.source === "Wholesale" ? "Wholesale" : "DTC");
  return { ok: true, row: row };
}


// "Add all" in the app: one Income line per day for DTC orders (e.g. a POS event),
// like "Shopify DTC #3170-3202". Every listed inbox row must still be new and match its order number.
function combineInbox(p) {
  const sh = SS.getSheetByName(INBOX_SHEET);
  const ids = Array.isArray(p.ids) ? p.ids : [], nums = Array.isArray(p.orderNumbers) ? p.orderNumbers : [];
  if (!sh || ids.length < 2 || ids.length !== nums.length) return { error: "bad_request" };
  const rows = ids.map((id, k) => {
    if (!id || id < 2 || id > sh.getLastRow()) return null;
    const r = sh.getRange(id, 1, 1, INBOX_HEADERS.length).getValues()[0];
    return String(r[1]) === String(nums[k]) && r[9] === "new" && r[14] !== "expense" ? { id: id, r: r } : null;
  });
  if (rows.some(x => !x)) return { error: "row_changed" };
  const numbers = rows.map(x => parseInt(x.r[1], 10)).filter(n => !isNaN(n)).sort((a, b) => a - b);
  const total = roundedMoney(rows.reduce((s, x) => s + moneyValue(x.r[4]), 0));
  const allPaid = rows.every(x => x.r[8] === "yes");
  const d = rows[0].r[12];
  const date = d instanceof Date ? fmtYmd(d) : String(d || rows[0].r[0] || "");
  const label = "Shopify DTC #" + numbers[0] + "-" + numbers[numbers.length - 1] + " (" + rows.length + " orders)";
  const inc = SS.getSheetByName("Income");
  const row = inc.getLastRow() + 1;
  inc.getRange(row, 1, 1, 7).setValues([[date, "🛍️ DTC", "", total, allPaid ? "yes" : "no", "", ""]]);
  inc.getRange(row, 3).setNumberFormat("@").setValue(label);
  rows.forEach(x => { sh.getRange(x.id, 10).setValue("added"); sh.getRange(x.id, 14).setValue("Combined into " + label); });
  return { ok: true, row: row, label: label, total: total };
}


const MAX_FILE_BYTES = 10 * 1024 * 1024;
function getAppFile(url) {
  const m = /[?&]id=([\w-]{20,})/.exec(String(url || "")) || /\/d\/([\w-]{20,})/.exec(String(url || ""));
  if (!m) return { error: "bad_request" };
  let file;
  try { file = DriveApp.getFileById(m[1]); } catch (err) { return { error: "file_not_found" }; }
  const folderId = getFolder().getId();
  const parents = file.getParents();
  let inAppFolder = false;
  while (parents.hasNext()) { if (parents.next().getId() === folderId) { inAppFolder = true; break; } }
  if (!inAppFolder) return { error: "file_not_found" };
  if (file.getSize() > MAX_FILE_BYTES) return { error: "file_too_big" };
  const blob = file.getBlob();
  return { ok: true, name: file.getName(), mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}


// Payment terms per order, in days (Income column I). Empty means the default (Net 14 for wholesale).
function setTerms(sheet, row, terms) {
  if (!sheet.getRange(1, 9).getValue()) sheet.getRange(1, 9).setValue("Terms (days)");
  const n = parseInt(terms, 10);
  sheet.getRange(row, 9).setValue(n > 0 && n <= 120 ? n : "");
}
