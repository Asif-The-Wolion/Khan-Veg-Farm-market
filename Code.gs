// ═══════════════════════════════════════════════════════════════════
//  Khan Veg Farm – Google Apps Script Backend
//  Paste this entire file into: script.google.com → New Project
//  Then: Deploy → New deployment → Web App → Anyone (no auth)
// ═══════════════════════════════════════════════════════════════════

const SPREADSHEET_ID = "1x-z_JdJlHVMOp3SDlDwRZcrz39OqkNYgR_LarPCqfv4"; // 🔧 Replace this

// ── Sheet names (must match exactly) ───────────────────────────────
const SHEET_ORDERS  = "Orders";
const SHEET_PRODUCE = "Produce";

// ───────────────────────────────────────────────────────────────────
//  GET handler – fetches available produce for the marketplace
// ───────────────────────────────────────────────────────────────────
function doGet(e) {
  const action = e.parameter.action;

  if (action === "getProduce") {
    return handleGetProduce();
  }

  // Default: health-check
  return jsonResponse({ status: "Khan Veg Farm API is live 🌿" });
}

// ───────────────────────────────────────────────────────────────────
//  POST handler – places orders and adds produce listings
// ───────────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action  = payload.action;

    if (action === "placeOrder") {
      return handlePlaceOrder(payload);
    }

    if (action === "addProduce") {
      return handleAddProduce(payload);
    }

    return jsonResponse({ status: "error", message: "Unknown action" });

  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

// ───────────────────────────────────────────────────────────────────
//  HANDLER: Fetch produce from "Produce" sheet
// ───────────────────────────────────────────────────────────────────
function handleGetProduce() {
  const sheet = getSheet(SHEET_PRODUCE);
  const data  = sheet.getDataRange().getValues();

  if (data.length <= 1) {
    return jsonResponse({ produce: [] });
  }

  const headers = data[0]; // Row 1 is headers
  const rows    = data.slice(1);

  const produce = rows
    .filter(row => row[0]) // skip empty rows
    .map((row, idx) => {
      const obj = {};
      headers.forEach((h, i) => obj[h.toString().toLowerCase().replace(/\s+/g, '_')] = row[i]);
      obj.id = obj.id || String(idx + 1);
      return obj;
    });

  return jsonResponse({ produce });
}

// ───────────────────────────────────────────────────────────────────
//  HANDLER: Write a new order to the "Orders" sheet
// ───────────────────────────────────────────────────────────────────
function handlePlaceOrder(p) {
  const sheet = getSheet(SHEET_ORDERS);

  sheet.appendRow([
    p.orderRef   || "",
    p.timestamp  || new Date().toLocaleString(),
    p.name       || "",
    p.phone      || "",
    p.address    || "",
    p.slot       || "",
    p.items      || "",
    p.subtotal   || 0,
    p.note       || "",
    "New"        // Status column – manually update to Confirmed / Delivered
  ]);

  // Optional: send a notification email (configure your email below)
  sendOrderNotification(p);

  return jsonResponse({ status: "ok", orderRef: p.orderRef });
}

// ───────────────────────────────────────────────────────────────────
//  HANDLER: Add a new produce listing to the "Produce" sheet
// ───────────────────────────────────────────────────────────────────
function handleAddProduce(p) {
  const sheet = getSheet(SHEET_PRODUCE);
  const newId = Utilities.getUuid().slice(0, 8).toUpperCase();

  sheet.appendRow([
    newId,          // ID
    p.name    || "",
    p.emoji   || "🥦",
    Number(p.price) || 0,
    Number(p.qty)   || 0,
    p.harvest || "",
    p.farm    || "",
    p.timestamp || new Date().toLocaleString()
  ]);

  return jsonResponse({ status: "ok", id: newId });
}

// ───────────────────────────────────────────────────────────────────
//  OPTIONAL: Email notification on new order
//  Replace "your@email.com" with your actual email
// ───────────────────────────────────────────────────────────────────
function sendOrderNotification(p) {
  try {
    const email   = "thewolion@gmail.com"; // 🔧 Replace with your email
    const subject = `🛒 New Order: ${p.orderRef} – ৳${p.subtotal}`;
    const body    = `
New order received on Khan Veg Farm!

Order Ref : ${p.orderRef}
Customer  : ${p.name}
Phone     : ${p.phone}
Address   : ${p.address}
Slot      : ${p.slot}
Items     : ${p.items}
Subtotal  : ৳${p.subtotal}
Note      : ${p.note || "—"}
Time      : ${p.timestamp}
`;
    MailApp.sendEmail(email, subject, body);
  } catch (err) {
    Logger.log("Email failed: " + err);
  }
}

// ───────────────────────────────────────────────────────────────────
//  UTIL: Get or create a sheet by name
// ───────────────────────────────────────────────────────────────────
function getSheet(name) {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  let   sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

// ───────────────────────────────────────────────────────────────────
//  UTIL: JSON response with CORS headers
// ───────────────────────────────────────────────────────────────────
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ───────────────────────────────────────────────────────────────────
//  SETUP FUNCTION – Run once manually to create sheet headers
//  In the Apps Script editor: select "setupSheets" → Run ▶
// ───────────────────────────────────────────────────────────────────
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // ── Orders sheet ──────────────────────────────────────
  let orders = ss.getSheetByName(SHEET_ORDERS);
  if (!orders) orders = ss.insertSheet(SHEET_ORDERS);
  orders.clearContents();
  orders.getRange(1, 1, 1, 10).setValues([[
    "Order Ref", "Timestamp", "Customer Name", "Phone",
    "Address", "Delivery Slot", "Items", "Subtotal (৳)", "Note", "Status"
  ]]);
  orders.getRange(1, 1, 1, 10)
    .setBackground("#1a4a1a").setFontColor("#ffffff").setFontWeight("bold");
  orders.setFrozenRows(1);

  // ── Produce sheet ─────────────────────────────────────
  let produce = ss.getSheetByName(SHEET_PRODUCE);
  if (!produce) produce = ss.insertSheet(SHEET_PRODUCE);
  produce.clearContents();
  produce.getRange(1, 1, 1, 8).setValues([[
    "ID", "Name", "Emoji", "Price", "Qty", "Harvest", "Farm", "Listed At"
  ]]);
  produce.getRange(1, 1, 1, 8)
    .setBackground("#2d7a2d").setFontColor("#ffffff").setFontWeight("bold");
  produce.setFrozenRows(1);

  // Add sample produce rows
  const sampleRows = [
    [generateId(), "Red Tomato",   "🍅", 55,  80,  "2025-01-20", "Khan Family Farm",   new Date().toLocaleString()],
    [generateId(), "Spinach",      "🥬", 30,  40,  "2025-01-19", "Rahim Agro",          new Date().toLocaleString()],
    [generateId(), "Potato",       "🥔", 28,  120, "2025-01-18", "Green Valley Farm",   new Date().toLocaleString()],
    [generateId(), "Green Chilli", "🌶️", 90,  20,  "2025-01-20", "Khan Family Farm",   new Date().toLocaleString()],
    [generateId(), "Eggplant",     "🍆", 45,  60,  "2025-01-19", "Rahim Agro",          new Date().toLocaleString()],
    [generateId(), "Coriander",    "🌿", 20,  30,  "2025-01-20", "Green Valley Farm",   new Date().toLocaleString()],
  ];
  produce.getRange(2, 1, sampleRows.length, 8).setValues(sampleRows);

  SpreadsheetApp.getUi().alert("✅ Setup complete! Both sheets are ready.");
}

function generateId() {
  return Utilities.getUuid().slice(0, 8).toUpperCase();
}
