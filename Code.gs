/**
 * Warehouse Inventory Scanner — Apps Script backend
 * ---------------------------------------------------
 * Bind this script to the "Warehouse Inventory Scanner" Google Sheet
 * (Extensions > Apps Script from inside the sheet). It:
 *   1. Creates three tabs: "Products", "Current Locations", and "History"
 *   2. Accepts Add/Remove scan events posted from the scanner web app (doPost)
 *   3. Tracks a quantity per product PER LOCATION (the same product can sit
 *      in several locations at once with different counts), and logs every
 *      add/remove to History
 *   4. Generates a new unique product code on request (doPost, op:
 *      'addProduct') so Steve never has to invent or track numbers by hand
 *      — see "AUTOMATIC PRODUCT CODES" below
 *   5. Flags low stock right on the "Products" tab — a live "Total On Hand"
 *      column plus a red highlight once it drops to or below a product's
 *      Restock Level — see "LOW-STOCK FLAGGING" below
 *   6. Moves stock between two locations as one atomic step (doPost, op:
 *      'moveStock') instead of a manual Remove-then-Add, so a move can't
 *      end up only half-done — see "MOVING STOCK" below
 *
 * WHERE LISTED (v18, 2026-12-16)
 * Products column I "Where Listed" holds the selling accounts an item is
 * posted on, as codes separated by ", " (e.g. "AE, AF"). The SKU itself
 * never changes. Codes live in LISTING_CODES below — add a new account there
 * (and in index.html's LISTING_CODES) to offer it in the app. Sales rows now
 * record which account sold the item (e.g. "April's eBay (AE)").
 *
 * PRICES AND SALES (v17, 2026-12-11)
 * Products gets three new columns: F Cost, G Asking Price, H Lot (all
 * optional, typed in Add New Product or on the product card). A new "Sales"
 * tab gets one row per sale (every Sold / Mark Sold): the sold price and
 * platform the seller typed, the item's cost at that moment, and a Profit
 * formula. Undoing a sale marks its Sales row "Undone" (never deleted).
 * Columns A–E of Products and every other tab are unchanged.
 *
 * MOVING STOCK (2026-10-12)
 * A move is still, underneath, a Remove at the old location and an Add at
 * the new one — there's no other way to represent "this left here and
 * arrived there." What changed is that the app now does both steps as a
 * single request (handleMoveStock_, under the same script lock as
 * everything else) instead of Steve manually doing a Remove scan and then
 * a separate Add scan — the old two-scan way was easy to get only half
 * done (he hit exactly this: an item ended up listed at both the old and
 * new location because only the Add half ever happened). Per Steve
 * (2026-10-12): if there's less at the origin than asked to move, move
 * whatever's actually there rather than rejecting the whole thing — same
 * spirit as a plain Remove's clamp-at-0 behavior below. Logged in History
 * as a "Move Out" row and a "Move In" row rather than a new column, so
 * this needed no schema change at all — see handleMoveStock_.
 *
 * LOW-STOCK FLAGGING (2026-10-01)
 * Most of what Steve sells is unique, one-off inventory he can't restock —
 * once it's sold, it's gone, and there's no "reorder point" for it. Some
 * items ARE restockable multi-unit products, though, and for those he wants
 * a heads-up when supply is getting low. So:
 *   - "Restock Level" (Products, column C) stays exactly what it's always
 *     been: a plain number Steve types in BY HAND, only for the items he
 *     actually restocks. Left blank (the default for everything else), it
 *     means "not a restockable item" and nothing is ever flagged for it —
 *     see the AND($C2<>"", ...) guard in applyRestockFormatting_ below.
 *   - "Total On Hand" (Products, column E, new) is a live formula, not
 *     something the script writes — SUMIF("'Current Locations'!A:A", <this
 *     product's code>, "'Current Locations'!D:D"), i.e. the sum of that
 *     product's Quantity across every location it currently sits in. Since
 *     a 0-quantity row gets deleted outright from Current Locations (see
 *     the data model note below), SUMIF naturally returns 0 once none are
 *     left anywhere — no special case needed. It updates itself the instant
 *     any phone scans a change; the backend never has to touch it after the
 *     row is first created.
 *   - A conditional-formatting rule on "Products" (applied by setupSheet,
 *     see applyRestockFormatting_) highlights the whole row in red the
 *     moment Total On Hand drops to or below Restock Level. That's the only
 *     notification Steve asked for — no in-app warning banner, no email —
 *     so this is deliberately just a Sheets-native visual flag, nothing
 *     more.
 *   - Run setupSheet again after deploying this (same as any time the
 *     sheet's shape changes) — it backfills the Total On Hand formula onto
 *     any product rows added before this feature existed (e.g. ones typed
 *     in by hand) and (re)installs the highlight rule.
 *
 * AUTOMATIC PRODUCT CODES (2026-10-01)
 * New codes are generated, not typed — tap "Add New Product" in the app,
 * type the name, and the server hands back the next code in the sequence:
 * PRODUCT_CODE_PREFIX ("P") + a zero-padded number (e.g. "P0001", "P0042").
 * See getNextProductCode_ / handleAddProduct_ below. This is purely about
 * how NEW codes are chosen going forward — the scanner's validation (does
 * this code exist in "Products"?) never cares about a code's shape, so any
 * product registered by hand before this feature existed stays valid.
 *
 * DATA MODEL (2026-09-30 redesign — read this before changing anything below)
 * A product code represents a PRODUCT TYPE, not one physical unit. Scanning
 * a product's QR code doesn't mean "this one thing is here" — it means "this
 * many units of this product are being added to / removed from this
 * location right now." So:
 *   - "Products" is the registry of product codes you've created. A code
 *     must be listed here, with a name, before the scanner will accept it —
 *     this is what stops a random QR code (a link, someone else's product
 *     barcode, anything) from silently getting recorded as if it were real
 *     inventory. Add a row here once per new product (Product Code + Name;
 *     leave Restock Level blank until that feature is built), print its QR
 *     label, and the scanner will recognize it from then on. Restock Level
 *     is optional and manual — see "LOW-STOCK FLAGGING" above — and Total
 *     On Hand is a live formula, not something you (or the scanner) set.
 *   - "Current Locations" is one row per (Product Code, Location) PAIR, with
 *     a running Quantity — but ONLY while that quantity is above 0. At the
 *     ledger level, moving stock is still just a Remove at the old location
 *     plus an Add at the new one (see "MOVING STOCK" above for how that's
 *     now done as one atomic app action instead of two manual scans). A
 *     quantity dropping to 0 deletes that row outright (per Steve,
 *     2026-10-01 — this reverses an earlier 2026-09-30 decision to keep
 *     0-quantity rows visible). This tab is meant to answer "where is this
 *     right now," so once there are none of a product at a location, that
 *     row has no reason to still be here.
 *   - "History" logs every Add/Remove/Move event with its quantity and the
 *     resulting new total at that location, for a full audit trail. A move
 *     logs as a paired "Move Out" + "Move In" row rather than its own
 *     column shape — see "MOVING STOCK" above.
 *
 * SETUP (one time):
 *   1. Extensions > Apps Script, delete any placeholder code, paste this whole file.
 *   2. In the toolbar function dropdown pick "setupSheet", click Run, approve
 *      the permission prompts (this is your own script touching your own sheet).
 *      It finishes in a couple of seconds — watch the "Execution log" panel at
 *      the bottom for "Setup complete", then go check the three tabs on the sheet.
 *      (There's deliberately no popup dialog here: Apps Script can only show
 *      those when a function is run from inside the Sheets UI itself, e.g. a
 *      custom menu — run from the editor's Run button, a popup call just hangs
 *      until Google kills the execution at the 6-minute limit.)
 *   3. Deploy > New deployment > select type "Web app".
 *      - Execute as: Me
 *      - Who has access: Anyone
 *      - Click Deploy, approve access again if asked.
 *   4. Copy the "Web app URL" it gives you (ends in /exec).
 *   5. Paste that URL into the scanner app's Settings screen (gear icon), once —
 *      every phone that opens the app link will pick it up automatically.
 *
 * If you ever change the code, you must Deploy > Manage deployments > edit
 * (pencil) > New version, or phones will keep hitting the old code.
 *
 * PRODUCT CODE COLUMNS ARE FORCED TO PLAIN TEXT ON PURPOSE.
 * Google Sheets auto-converts a purely-numeric string typed or written into a
 * normal cell into a real Number — which silently drops any leading zero
 * (e.g. "091926401" becomes 91926401). If that happens, a code that's
 * scanned again later (still with its leading zero, exactly as the QR
 * encodes it) will no longer text-match the stored value. Formatting the
 * Product Code columns as Plain Text ("@") before writing into them stops
 * Sheets from doing that conversion, so the full code (leading zeros and
 * all) is kept exactly as entered/scanned.
 *
 * "CURRENT LOCATIONS" QUANTITY COLUMN IS FORCED TO A PLAIN NUMBER, FOR A
 * SIMILAR REASON (2026-10-01). Column D used to hold a date ("Last Scanned
 * At") back when this tab had a different layout (see the 2026-09-30 data
 * model note above) — a cell keeps its number FORMAT even after its old
 * value is cleared out. So when this redesign started writing plain
 * quantities (0, 1, 2…) into that same column position, Sheets kept
 * displaying them using the leftover date format — "0" rendered as
 * "12/30/1899", the date equivalent of day zero — even though the
 * underlying number was always correct. `setNumberFormat('0')` is applied
 * to that cell on every write (alongside the Plain-Text formatting on
 * Product Code) so this can't happen again, the same way the leading-zero
 * fix above works. If you ever see a date instead of a number anywhere a
 * quantity should be, this is almost certainly why — reformat that column
 * as Number in the Sheet (Format > Number > Number); the data underneath is
 * fine, only the display was ever wrong.
 *
 * PRODUCT-LOCATIONS LOOKUP (2026-11-26)
 * New doGet action (?action=productLocations&code=P0005) that returns every
 * Current Locations row for one product code — just location + quantity,
 * nothing else. Added so the app's Move Stock flow can ask "where is this
 * currently recorded?" purely from scanning the product, instead of
 * requiring Steve to already know/scan the correct origin location first.
 * See getProductLocations_ below, and index.html's Move Stock flow.
 */

const PRODUCTS_SHEET_NAME = 'Products';
const CURRENT_SHEET_NAME = 'Current Locations';
const HISTORY_SHEET_NAME = 'History';

const PRODUCTS_HEADERS = ['Product Code', 'Name', 'Restock Level', 'Date Added', 'Total On Hand', 'Cost', 'Asking Price', 'Lot', 'Where Listed'];
// v18: selling accounts. Code → name. Order = order shown in the app.
const LISTING_CODES = { GE: "Aaron's eBay", AE: "April's eBay", AF: "April's Facebook", AV: "April's Vinted" };
const LISTED_COL = 9;
// v17: Sales tab — one row per sale. I (Profit) is a formula; K is "Undone" when the sale was undone.
const SALES_SHEET_NAME = 'Sales';
const SALES_HEADERS = ['Timestamp', 'Product Code', 'Product Name', 'Quantity', 'Sold From', 'Sale Price', 'Platform', 'Cost', 'Profit', 'Sold By', 'Status'];
const MONEY_FORMAT = '$#,##0.00';
const PLATFORMS = ["Aaron's eBay (GE)", "April's eBay (AE)", "April's Facebook (AF)", "April's Vinted (AV)", 'In person', 'Other'];
const CURRENT_HEADERS = ['Product Code', 'Product Name', 'Location', 'Quantity', 'Last Updated By', 'Last Updated At'];
const HISTORY_HEADERS = ['Timestamp', 'Product Code', 'Product Name', 'Action', 'Quantity', 'Location', 'New Total At Location', 'Scanned By'];

// SHIPPING LABELS (v7, 2026-11-28)
// "Sender Info" holds ONE row (row 2): the business's return address that
// every phone prints as the label's From block, editable from the app.
// "Shipments" is an append-only log, one row per label printed after a sale
// (or from Settings), recording who it went to. Both tabs are brand new —
// nothing about Products / Current Locations / History changes. Zip and
// Phone columns are forced to Plain Text so a zip like 02134 keeps its
// leading zero.
const SENDER_SHEET_NAME = 'Sender Info';
const SHIPMENTS_SHEET_NAME = 'Shipments';
const SENDER_HEADERS = ['Name', 'Address', 'City', 'State', 'Zip', 'Phone'];
const SHIPMENTS_HEADERS = ['Timestamp', 'Product Code', 'Product Name', 'Quantity', 'Sold From', 'Recipient Name', 'Address', 'City', 'State', 'Zip', 'Phone', 'Label Size', 'Printed By'];
const ADDRESS_FIELDS = ['name', 'address', 'city', 'state', 'zip', 'phone'];

// New product codes are auto-generated as this letter followed by a
// zero-padded number — e.g. "P0001", "P0042" — short and simple to retype
// by hand into a label maker, and visually distinct from location codes
// (which start with a single "L" — see LOCATION_PREFIX_RE in index.html).
// 4 digits (0001–9999) comfortably covers the "under 10,000 items" scale
// Steve described; if that's ever not enough, raising PRODUCT_CODE_DIGITS
// to 5 is a one-line change and doesn't invalidate any existing code
// (validation only checks the Products tab, never a fixed code length).
const PRODUCT_CODE_PREFIX = 'P';
const PRODUCT_CODE_DIGITS = 4;

// How many rows' worth of each Product Code column to pre-format as Plain
// Text during setup, so ordinary typing/pasting into the sheet also behaves
// (this matters most for the Products tab, where you type codes by hand).
// New rows written by doPost are always force-formatted individually too,
// so this is just a head start — it's fine if your product list grows past it.
const TEXT_FORMAT_ROW_BUFFER = 5000;

/**
 * Run this once by hand from the Apps Script editor to build the sheet.
 * Safe to re-run — it won't wipe existing data, but it DOES overwrite the
 * header row text/formatting on each tab to match the current schema above,
 * so if you're upgrading from an older version of this script, clear out
 * any old data rows that used a different column layout first.
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS, true);
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS, true);
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS, true);

  formatHeader_(products, PRODUCTS_HEADERS.length);
  formatHeader_(current, CURRENT_HEADERS.length);

  // v7 shipping-label tabs — created here too so they're tidy, but the app
  // also creates them on first use, so this step is optional for them.
  ensureShippingTabs_(ss, true);
  formatHeader_(history, HISTORY_HEADERS.length);

  // Force the Product Code columns to Plain Text so leading zeros never get
  // silently stripped by Sheets' automatic number detection. See the note
  // at the top of this file.
  products.getRange(2, 1, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');
  current.getRange(2, 1, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');
  history.getRange(2, 2, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');

  // Force the Quantity column to a plain Number so it never inherits a
  // leftover date/time format from this tab's old layout (or anything else
  // that might apply a format here later) and silently display 0 as
  // "12/30/1899". See the note at the top of this file. doPost also
  // force-formats this column on every individual write, so this is just a
  // head start covering every row up front, including ones no scan has
  // touched yet.
  current.getRange(2, 4, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('0');

  // Same defensive formatting for the new "Total On Hand" formula column —
  // it should always read as a plain number, never inherit something odd.
  products.getRange(2, 5, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('0');

  // v17: Cost + Asking Price as dollars, Lot as plain text.
  products.getRange(2, 6, TEXT_FORMAT_ROW_BUFFER, 2).setNumberFormat(MONEY_FORMAT);
  products.getRange(2, 8, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');
  products.getRange(2, LISTED_COL, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');
  ensureSalesTab_(ss, true);

  // Backfill the Total On Hand formula onto every existing product row —
  // this covers rows added before this feature existed (typed in by hand)
  // as well as ones added through the app, and is safe to re-run (it just
  // overwrites each cell with the same formula). New rows going forward get
  // this written once, directly, in handleAddProduct_.
  const productsLastRow = products.getLastRow();
  if (productsLastRow >= 2) {
    const formulas = [];
    for (let r = 2; r <= productsLastRow; r++) {
      formulas.push([totalOnHandFormula_(r)]);
    }
    products.getRange(2, 5, formulas.length, 1).setFormulas(formulas);
  }

  // Red-highlight any product row where Total On Hand has dropped to or
  // below its (manually-set) Restock Level. setConditionalFormatRules
  // REPLACES whatever rules were on the sheet before, so re-running this is
  // always safe — it never piles up duplicate rules. See "LOW-STOCK
  // FLAGGING" at the top of this file.
  applyRestockFormatting_(products);

  // v11: show locations with their "L" (display only) and protect the
  // Total On Hand formulas with a warning.
  applyLocationDisplay_(ss);
  applyFormulaProtection_(products);

  products.setColumnWidths(1, 1, 140);
  products.setColumnWidths(2, 1, 220);
  products.setColumnWidths(3, 1, 120);
  products.setColumnWidths(4, 1, 140);
  products.setColumnWidths(5, 1, 130);
  products.setColumnWidths(6, 2, 110);
  products.setColumnWidths(8, 1, 140);
  products.setColumnWidths(LISTED_COL, 1, 140);

  current.setColumnWidths(1, 1, 140);
  current.setColumnWidths(2, 1, 200);
  current.setColumnWidths(3, 1, 180);
  current.setColumnWidths(4, 1, 100);
  current.setColumnWidths(5, 1, 140);
  current.setColumnWidths(6, 1, 160);

  history.setColumnWidths(1, 1, 160);
  history.setColumnWidths(2, 1, 140);
  history.setColumnWidths(3, 1, 200);
  history.setColumnWidths(4, 1, 90);
  history.setColumnWidths(5, 1, 90);
  history.setColumnWidths(6, 1, 180);
  history.setColumnWidths(7, 1, 160);
  history.setColumnWidths(8, 1, 140);

  // Remove the default empty "Sheet1" if it's still there and untouched.
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  // No popup here on purpose — SpreadsheetApp.getUi() only works when a
  // function is run from inside the Sheets UI (e.g. a custom menu). Run from
  // the Apps Script editor's own Run button, a ui.alert() call just hangs
  // until the execution is killed at the 6-minute limit. Logger.log shows up
  // in the editor's "Execution log" panel instead, safely, every time.
  Logger.log('Setup complete (v17). Products now has Cost, Asking Price and Lot columns, and the Sales tab is ready.');
}

/**
 * Gets or creates a sheet, and always (re)writes its header row to match
 * `headers` — even on a sheet that already has data below it. This is safe
 * (row 1 is just column titles) and ensures the header reflects the current
 * schema if this script's column layout ever changes again later.
 */
function getOrCreateSheet_(ss, name, headers, forceHeaders) {
  // SPEED (v9, 2026-12-04): this used to rewrite the header row and freeze
  // row 1 on EVERY call — i.e. 2 sheet writes per tab on every scan and on
  // every phone's 6-second activity refresh, all competing with real scans.
  // Now headers are only written when the tab is first created, or when
  // setupSheet() asks for it explicitly (forceHeaders = true).
  let sheet = ss.getSheetByName(name);
  let created = false;
  if (!sheet) {
    sheet = ss.insertSheet(name);
    created = true;
  }
  if (created || forceHeaders) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * SPEED (v9): reads just the first `numCols` columns of a tab, only as far
 * down as there's data — instead of getDataRange(), which for Products also
 * pulled in the Total On Hand formula column (forcing Sheets to finish
 * recalculating every SUMIF before the script could continue).
 */
function readCols_(sheet, numCols) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];
  return sheet.getRange(1, 1, lastRow, numCols).getValues();
}

function formatHeader_(sheet, numCols) {
  const range = sheet.getRange(1, 1, 1, numCols);
  range.setFontWeight('bold').setBackground('#1f2933').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

/**
 * The "Total On Hand" formula for a given Products row: the live sum of
 * that row's Product Code (column A) across every row in "Current
 * Locations", matched against that tab's Quantity column. A plain SUMIF —
 * no IFERROR needed, since SUMIF already returns 0 (not an error) when
 * nothing matches, which is exactly "none of this product anywhere."
 */
function totalOnHandFormula_(row) {
  return "=SUMIF('" + CURRENT_SHEET_NAME + "'!$A:$A,A" + row + ",'" + CURRENT_SHEET_NAME + "'!$D:$D)";
}

/**
 * Installs the single conditional-format rule that is the whole of the
 * "low stock" notification Steve asked for: highlight a Products row red
 * when Restock Level is set (not blank — blank means "not a restockable
 * item, never flag it") AND Total On Hand has fallen to or below it.
 * setConditionalFormatRules replaces this sheet's whole rule list, so
 * calling this again (e.g. every time setupSheet runs) is always safe.
 */
function applyRestockFormatting_(products) {
  const range = products.getRange(2, 1, TEXT_FORMAT_ROW_BUFFER, PRODUCTS_HEADERS.length);
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($C2<>"", $E2<=$C2)')
    .setBackground('#f8d7da')
    .setRanges([range])
    .build();
  products.setConditionalFormatRules([rule]);
}

/**
 * Visit the /exec URL in a browser with no parameters to confirm the
 * deployment is live — shows plain text.
 * Add ?action=recent (optionally &limit=25) to get the most recent History
 * rows as JSON instead — this is what the scanner app polls to show a
 * shared "live activity" feed across every phone, since GitHub Pages has
 * no direct line to Claude's own real-time store.
 * Add ?action=recentProducts (optionally &limit=10) to get the most
 * recently registered Products rows — used by the app's "Add New Product"
 * screen to show confirmation of what was just created without switching
 * over to the Sheet.
 * Add ?action=productLocations&code=P0005 to get every Current Locations
 * row for that one product code (just location + quantity) — used by the
 * app's Move Stock flow to find where a product is currently recorded
 * without requiring an origin location to already be scanned/active.
 */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  // v20: once the lock is on, every action needs the access code.
  if (action) {
    const access = checkAccess_(e.parameter.key);
    if (!access.ok) return jsonOutput_(access);
  }
  if (action === 'recent') {
    return jsonOutput_({ ok: true, recent: getRecentHistory_(e) });
  }
  if (action === 'recentProducts') {
    return jsonOutput_({ ok: true, products: getRecentProducts_(e) });
  }
  if (action === 'searchProducts') {
    return jsonOutput_(searchProducts_(e));
  }
  if (action === 'productInfo') {
    return jsonOutput_(getProductInfo_(e));
  }
  if (action === 'pinStatus') {
    return jsonOutput_({ ok: true, pinSet: !!PropertiesService.getScriptProperties().getProperty(UNDO_PIN_PROP) });
  }
  if (action === 'productLocations') {
    return jsonOutput_({ ok: true, locations: getProductLocations_(e), listedOn: getListedOn_(String((e.parameter.code) || '').trim()) });
  }
  if (action === 'senderInfo') {
    return jsonOutput_({ ok: true, sender: getSenderInfo_() });
  }
  return ContentService
    .createTextOutput('Warehouse Scanner backend is running.')
    .setMimeType(ContentService.MimeType.TEXT);
}

function getRecentHistory_(e) {
  const limit = Math.min(50, Math.max(1, parseInt((e && e.parameter && e.parameter.limit) || '25', 10) || 25));
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);
  const lastRow = history.getLastRow();
  if (lastRow < 2) return [];
  const startRow = Math.max(2, lastRow - limit + 1);
  const numRows = lastRow - startRow + 1;
  const values = history.getRange(startRow, 1, numRows, HISTORY_HEADERS.length).getValues();
  const rows = values.map(function(r) {
    return {
      timestamp: r[0] instanceof Date ? r[0].getTime() : r[0],
      productCode: String(r[1] || ''),
      productName: String(r[2] || ''),
      action: String(r[3] || ''),
      quantity: r[4],
      location: String(r[5] || ''),
      newTotal: r[6],
      scannedBy: String(r[7] || '')
    };
  });
  rows.reverse(); // newest first
  return rows;
}

function getRecentProducts_(e) {
  const limit = Math.min(50, Math.max(1, parseInt((e && e.parameter && e.parameter.limit) || '10', 10) || 10));
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const lastRow = products.getLastRow();
  if (lastRow < 2) return [];
  const startRow = Math.max(2, lastRow - limit + 1);
  const numRows = lastRow - startRow + 1;
  const values = products.getRange(startRow, 1, numRows, PRODUCTS_HEADERS.length).getValues();
  const rows = values.map(function(r) {
    return {
      productCode: String(r[0] || ''),
      name: String(r[1] || ''),
      restockLevel: r[2],
      dateAdded: r[3] instanceof Date ? r[3].getTime() : r[3]
    };
  });
  rows.reverse(); // newest first
  return rows;
}

/**
 * Returns every "Current Locations" row for one product code, as a plain
 * array of { location, quantity } — nothing else. Used by the app's Move
 * Stock flow (2026-11-26) to figure out, purely from scanning the product,
 * whether it's currently recorded nowhere, in exactly one spot (the normal
 * case — auto-pick it as the move's origin, no prompt needed), or split
 * across more than one location at once (rare — let the person on the
 * phone pick which one, right there, instead of guessing). Order isn't
 * guaranteed to mean anything in particular; the app sorts/displays as
 * needed.
 */
function getProductLocations_(e) {
  const productCode = String((e && e.parameter && e.parameter.code) || '').trim();
  if (!productCode) return [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS);
  const currentData = readCols_(current, 4);
  const rows = [];
  for (let i = 1; i < currentData.length; i++) {
    const cellCode = String(currentData[i][0]).trim();
    if (codesMatch_(cellCode, productCode)) {
      const qty = Number(currentData[i][3]) || 0;
      if (qty > 0) {
        rows.push({ location: String(currentData[i][2] || ''), quantity: qty });
      }
    }
  }
  return rows;
}

/**
 * True only for a string made up entirely of digits (no letters, spaces, or
 * punctuation) — used to decide when it's safe to compare two codes with
 * their leading zeros ignored (see stripLeadingZeros_ below).
 */
function isNumericId_(s) {
  return /^\d+$/.test(s);
}

/** "091926401" -> "91926401". Only meaningful for isNumericId_ strings. */
function stripLeadingZeros_(s) {
  const stripped = s.replace(/^0+/, '');
  return stripped === '' ? '0' : stripped;
}

/**
 * Compares two codes for equality the forgiving way: exact text match first,
 * and — only when both are purely numeric — also equal once leading zeros
 * are ignored. This lets the sheet "self-heal" a code that lost a leading
 * zero to Sheets' old auto-number behavior, by still recognizing it as the
 * same code on the next scan.
 */
function codesMatch_(a, b) {
  if (a === b) return true;
  return isNumericId_(a) && isNumericId_(b) && stripLeadingZeros_(a) === stripLeadingZeros_(b);
}

/**
 * Looks up a product code in the "Products" tab. Returns { rowIndex, name,
 * restockLevel } if found (rowIndex is 1-indexed, for use with getRange),
 * or null if the code isn't registered.
 */
function findProduct_(productsData, productCode) {
  for (let i = 1; i < productsData.length; i++) {
    const cellCode = String(productsData[i][0]).trim();
    if (codesMatch_(cellCode, productCode)) {
      return {
        rowIndex: i + 1,
        name: String(productsData[i][1] || ''),
        restockLevel: productsData[i][2]
      };
    }
  }
  return null;
}

/**
 * Looks up the existing "Current Locations" row for a (productCode,
 * location) PAIR — not just the product code alone, since the same product
 * can have separate rows (and separate quantities) at different locations.
 * Returns { rowIndex, quantity } if found, or null if this product has no
 * row yet at this specific location.
 */
function findCurrentRow_(currentData, productCode, location) {
  for (let i = 1; i < currentData.length; i++) {
    const cellCode = String(currentData[i][0]).trim();
    const cellLocation = String(currentData[i][2] || '').trim();
    if (codesMatch_(cellCode, productCode) && cellLocation === location) {
      return { rowIndex: i + 1, quantity: Number(currentData[i][3]) || 0 };
    }
  }
  return null;
}

/**
 * Every POST is JSON with an "op" field saying what kind of request it is:
 *   - op: 'addProduct'  → handleAddProduct_  (generate + register a new code)
 *   - op: 'moveStock'   → handleMoveStock_   (Remove at one location, Add at
 *     another, as a single atomic step — see "MOVING STOCK" at the top)
 *   - op: 'scanEvent', or no op at all (older clients never sent one) →
 *     handleScanEvent_ (the plain Add/Remove-stock flow)
 * All three run under the same script lock, so two phones can never be
 * handed the same generated product code, corrupt each other's quantity
 * update, or race a move against a plain scan of the same row.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const body = JSON.parse(e.postData.contents);
    const access = checkAccess_(body.key);
    if (!access.ok) return jsonOutput_(access);
    const op = String(body.op || 'scanEvent').trim();
    if (op === 'addProduct') {
      return handleAddProduct_(body);
    }
    if (op === 'moveStock') {
      return handleMoveStock_(body);
    }
    if (op === 'locationScan') {
      return handleLocationScan_(body);
    }
    if (op === 'setPin') {
      return handleSetPin_(body);
    }
    if (op === 'setQuantity') {
      return handleSetQuantity_(body);
    }
    if (op === 'undo') {
      return handleUndo_(body);
    }
    if (op === 'smartScan') {
      return handleSmartScan_(body);
    }
    if (op === 'saveSender') {
      return handleSaveSender_(body);
    }
    if (op === 'logShipment') {
      return handleLogShipment_(body);
    }
    if (op === 'setProductInfo') {
      return handleSetProductInfo_(body);
    }
    return handleScanEvent_(body);
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Receives { op: 'addProduct', name: string, scannedBy, timestamp }.
 * Generates the next unique product code (see getNextProductCode_) and
 * registers it in "Products" with the given name. Runs inside doPost's
 * script lock, so the same code is never handed out twice even if two
 * phones tap "Add New Product" at nearly the same moment.
 */
function handleAddProduct_(body) {
  const name = String(body.name || '').trim();
  if (!name) {
    return jsonOutput_({ ok: false, error: 'name_required', message: 'Enter a product name first.' });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const productsData = readCols_(products, 3);
  const productCode = getNextProductCode_(productsData);
  const timestamp = body.timestamp ? new Date(body.timestamp) : new Date();

  const cost = parseMoney_(body.cost);
  const asking = parseMoney_(body.askingPrice);
  if (cost === null || asking === null) {
    return jsonOutput_({ ok: false, error: 'bad_price', message: 'Prices must be numbers, like 12.50.' });
  }
  const lot = String(body.lot || '').trim();
  const listed = parseListedOn_(body.listedOn);
  if (listed === null) {
    return jsonOutput_({ ok: false, error: 'bad_listing', message: 'Unknown "Where Listed" code.' });
  }
  ensureListedHeader_(products);

  const newRow = products.getLastRow() + 1;
  products.getRange(newRow, 1).setNumberFormat('@'); // plain text — keep leading zeros
  products.getRange(newRow, 5).setNumberFormat('0');
  products.getRange(newRow, 6, 1, 2).setNumberFormat(MONEY_FORMAT);
  products.getRange(newRow, 8).setNumberFormat('@');
  products.getRange(newRow, 1, 1, 4).setValues([[productCode, name, '', timestamp]]);
  products.getRange(newRow, 5).setFormula(totalOnHandFormula_(newRow));
  if (cost !== '' || asking !== '' || lot || listed) {
    products.getRange(newRow, LISTED_COL).setNumberFormat('@');
    products.getRange(newRow, 6, 1, 4).setValues([[cost, asking, lot, listed]]);
  }

  return jsonOutput_({ ok: true, productCode: productCode, name: name, cost: cost, askingPrice: asking, lot: lot, listedOn: listed });
}

/**
 * Finds the next unused product code: PRODUCT_CODE_PREFIX followed by a
 * zero-padded number one higher than the highest existing code using that
 * same prefix. Codes that don't match the pattern (e.g. ones registered by
 * hand before this feature existed, with no "P" prefix) are simply ignored
 * when finding the highest number — never cause an error, and stay valid
 * forever since acceptance only ever checks Products-tab membership, not
 * code shape. Starts at P0001 if nothing matching the pattern exists yet.
 */
function getNextProductCode_(productsData) {
  const pattern = new RegExp('^' + PRODUCT_CODE_PREFIX + '(\\d+)$', 'i');
  let maxNum = 0;
  for (let i = 1; i < productsData.length; i++) {
    const code = String(productsData[i][0] || '').trim();
    const m = pattern.exec(code);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  const next = maxNum + 1;
  const padded = String(next).padStart(PRODUCT_CODE_DIGITS, '0');
  return PRODUCT_CODE_PREFIX + padded;
}

/**
 * Receives one Add/Remove scan event as JSON:
 *   { productCode: string, location: string, action: 'add'|'remove',
 *     quantity: number, scannedBy: string, timestamp: number }
 * Validates the product code is registered in "Products", then updates (or
 * creates) that product's quantity row at that location in "Current
 * Locations", and appends an entry to "History".
 */
function handleScanEvent_(body) {
  const productCode = String(body.productCode || '').trim();
  const location = String(body.location || '').trim();
  const action = String(body.action || '').trim().toLowerCase();
  const quantity = Math.floor(Number(body.quantity));
  const scannedBy = String(body.scannedBy || '').trim();
  const timestamp = body.timestamp ? new Date(body.timestamp) : new Date();

  if (!productCode || !location) {
    return jsonOutput_({ ok: false, error: 'productCode and location are required' });
  }
  if (action !== 'add' && action !== 'remove') {
    return jsonOutput_({ ok: false, error: 'action must be "add" or "remove"' });
  }
  if (!Number.isFinite(quantity) || quantity <= 0) {
    return jsonOutput_({ ok: false, error: 'quantity must be a positive number' });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS);
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);

  const productsData = readCols_(products, 3);
  const product = findProduct_(productsData, productCode);
  if (!product) {
    return jsonOutput_({
      ok: false,
      error: 'unknown_product',
      message: 'That code isn\'t a registered product yet — add it to the "Products" tab first.'
    });
  }

  const currentData = readCols_(current, 4);
  const existingRow = findCurrentRow_(currentData, productCode, location);
  const previousQuantity = existingRow ? existingRow.quantity : 0;
  const delta = action === 'add' ? quantity : -quantity;
  // Removing more than is on hand clamps at 0 rather than going negative.
  const newQuantity = Math.max(0, previousQuantity + delta);

  if (newQuantity > 0) {
    writeCurrentRow_(current, existingRow, productCode, product.name, location, newQuantity, scannedBy, timestamp);
  } else if (existingRow) {
    // Hit 0 — this (Product Code, Location) pair is no longer "currently"
    // anywhere, so the row is deleted outright rather than left showing a
    // 0 (per Steve, 2026-10-01 — reverses the earlier 2026-09-30 decision
    // to keep 0-quantity rows visible). History below still gets its own
    // row for this event regardless, so the full record of where this
    // product was and when it left is never lost — only the "current
    // snapshot" view loses the row.
    current.deleteRow(existingRow.rowIndex);
  }
  // (If there's no existingRow AND newQuantity is 0 — e.g. a Remove was sent
  // for a product/location that was never added — there's nothing to delete
  // and nothing to write; History still logs the attempt.)

  appendHistoryRow_(history, timestamp, productCode, product.name, action === 'add' ? 'Add' : 'Remove', quantity, location, newQuantity, scannedBy);

  // v17: every Sold is also a sale. (A phone can send sale:false to opt out;
  // none does today.) Price/platform are optional — blank is fine.
  let saleLogged = false;
  if (action === 'remove' && body.sale !== false) {
    appendSaleRow_(ss, product, productCode, quantity, location, body.salePrice, body.platform, scannedBy, timestamp);
    saleLogged = true;
  }

  return jsonOutput_({ ok: true, productName: product.name, newQuantity: newQuantity, saleLogged: saleLogged });
}

/**
 * Writes (or creates) a Current Locations row for (productCode, location)
 * with the given quantity, applying the same format guards every write in
 * this file uses — Plain Text on Product Code (leading zeros), plain
 * Number on Quantity (no leftover date formatting). See the top-of-file
 * notes for why both exist. `existingRow` is whatever findCurrentRow_
 * returned — pass null/falsy to create a brand-new row instead.
 */
function writeCurrentRow_(current, existingRow, productCode, productName, location, quantity, scannedBy, timestamp) {
  const rowIndex = existingRow ? existingRow.rowIndex : current.getLastRow() + 1;
  current.getRange(rowIndex, 1).setNumberFormat('@');
  current.getRange(rowIndex, 4).setNumberFormat('0');
  current.getRange(rowIndex, 3).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  current.getRange(rowIndex, 1, 1, 6)
    .setValues([[productCode, productName, location, quantity, scannedBy, timestamp]]);
}

/**
 * Appends one row to History (Add, Remove, Move Out, or Move In), applying
 * the same Plain-Text guard on Product Code every write in this file uses.
 */
function appendHistoryRow_(history, timestamp, productCode, productName, action, quantity, location, newQuantity, scannedBy) {
  const newHistRow = history.getLastRow() + 1;
  history.getRange(newHistRow, 2).setNumberFormat('@');
  history.getRange(newHistRow, 6).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  history.getRange(newHistRow, 1, 1, 8).setValues([[
    timestamp, productCode, productName, action, quantity, location, newQuantity, scannedBy
  ]]);
}

/**
 * Receives { op: 'moveStock', productCode, fromLocation, toLocation,
 * quantity, scannedBy, timestamp }. See "MOVING STOCK" at the top of this
 * file for the full story — in short, this does a Remove at fromLocation
 * and an Add at toLocation as one atomic step (same script lock as every
 * other op), so a move can't end up only half-done the way two separate
 * manual scans could.
 *
 * If fewer units are actually at fromLocation than requested, the move is
 * clamped to however many ARE there (same clamp-at-0 spirit as a plain
 * Remove above) rather than rejected outright — the response reports
 * movedQuantity so the app can tell Steve exactly how many moved.
 */
function handleMoveStock_(body) {
  const productCode = String(body.productCode || '').trim();
  const fromLocation = String(body.fromLocation || '').trim();
  const toLocation = String(body.toLocation || '').trim();
  const requestedQuantity = Math.floor(Number(body.quantity));
  const scannedBy = String(body.scannedBy || '').trim();
  const timestamp = body.timestamp ? new Date(body.timestamp) : new Date();

  if (!productCode || !fromLocation || !toLocation) {
    return jsonOutput_({ ok: false, error: 'productCode, fromLocation and toLocation are required' });
  }
  if (fromLocation === toLocation) {
    return jsonOutput_({
      ok: false,
      error: 'same_location',
      message: 'That\'s the same location — scan a different one to move stock to.'
    });
  }
  if (!Number.isFinite(requestedQuantity) || requestedQuantity <= 0) {
    return jsonOutput_({ ok: false, error: 'quantity must be a positive number' });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS);
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);

  const productsData = readCols_(products, 3);
  const product = findProduct_(productsData, productCode);
  if (!product) {
    return jsonOutput_({
      ok: false,
      error: 'unknown_product',
      message: 'That code isn\'t a registered product yet — add it to the "Products" tab first.'
    });
  }

  const currentData = readCols_(current, 4);
  const originRow = findCurrentRow_(currentData, productCode, fromLocation);
  const availableAtOrigin = originRow ? originRow.quantity : 0;
  if (availableAtOrigin <= 0) {
    return jsonOutput_({
      ok: false,
      error: 'nothing_to_move',
      message: 'That product isn\'t currently at ' + fromLocation + ' — nothing to move.'
    });
  }

  // Clamp to what's actually there rather than rejecting the whole move —
  // see the doc comment above.
  const movedQuantity = Math.min(requestedQuantity, availableAtOrigin);
  const newOriginQuantity = availableAtOrigin - movedQuantity;

  if (newOriginQuantity > 0) {
    writeCurrentRow_(current, originRow, productCode, product.name, fromLocation, newOriginQuantity, scannedBy, timestamp);
  } else {
    current.deleteRow(originRow.rowIndex);
  }
  appendHistoryRow_(history, timestamp, productCode, product.name, 'Move Out', movedQuantity, fromLocation, newOriginQuantity, scannedBy);

  // Re-read Current Locations fresh before touching the destination row —
  // deleteRow() above shifts every row below it up by one, so any rowIndex
  // found before that delete could now point at the wrong row.
  const currentDataAfterOrigin = readCols_(current, 4);
  const destRow = findCurrentRow_(currentDataAfterOrigin, productCode, toLocation);
  const previousDestQuantity = destRow ? destRow.quantity : 0;
  const newDestQuantity = previousDestQuantity + movedQuantity;
  writeCurrentRow_(current, destRow, productCode, product.name, toLocation, newDestQuantity, scannedBy, timestamp);
  appendHistoryRow_(history, timestamp, productCode, product.name, 'Move In', movedQuantity, toLocation, newDestQuantity, scannedBy);

  return jsonOutput_({
    ok: true,
    productName: product.name,
    movedQuantity: movedQuantity,
    requestedQuantity: requestedQuantity,
    fromLocation: fromLocation,
    toLocation: toLocation,
    newOriginQuantity: newOriginQuantity,
    newDestQuantity: newDestQuantity
  });
}

/**
 * Creates (if missing) and formats the two shipping-label tabs. Safe to call
 * any number of times. Only formats the header on first creation, or when
 * called from setupSheet.
 */
function ensureShippingTabs_(ss, fromSetup) {
  const isNewSender = !ss.getSheetByName(SENDER_SHEET_NAME);
  const isNewShip = !ss.getSheetByName(SHIPMENTS_SHEET_NAME);
  const sender = getOrCreateSheet_(ss, SENDER_SHEET_NAME, SENDER_HEADERS, fromSetup);
  const ship = getOrCreateSheet_(ss, SHIPMENTS_SHEET_NAME, SHIPMENTS_HEADERS, fromSetup);
  if (isNewSender || fromSetup) formatHeader_(sender, SENDER_HEADERS.length);
  if (isNewShip || fromSetup) formatHeader_(ship, SHIPMENTS_HEADERS.length);
  if (isNewSender) {
    sender.getRange(2, 5, 1, 2).setNumberFormat('@'); // Zip, Phone as text
    sender.setColumnWidths(1, SENDER_HEADERS.length, 150);
  }
  if (isNewShip) {
    ship.getRange(2, 2, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');   // Product Code
    ship.getRange(2, 10, TEXT_FORMAT_ROW_BUFFER, 2).setNumberFormat('@');  // Zip, Phone
    ship.setColumnWidths(1, SHIPMENTS_HEADERS.length, 130);
  }
  return { sender: sender, shipments: ship };
}

function cleanAddress_(obj) {
  const out = {};
  ADDRESS_FIELDS.forEach(function(k){ out[k] = String((obj && obj[k]) || '').trim(); });
  return out;
}

/** Returns the saved From address as {name,address,city,state,zip,phone}. */
function getSenderInfo_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sender = ss.getSheetByName(SENDER_SHEET_NAME);
  if (!sender || sender.getLastRow() < 2) return cleanAddress_({});
  const r = sender.getRange(2, 1, 1, SENDER_HEADERS.length).getDisplayValues()[0];
  return { name: r[0], address: r[1], city: r[2], state: r[3], zip: r[4], phone: r[5] };
}

/** Receives { op:'saveSender', sender:{...} } and overwrites row 2 of Sender Info. */
function handleSaveSender_(body) {
  const a = cleanAddress_(body.sender);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tabs = ensureShippingTabs_(ss);
  tabs.sender.getRange(2, 5, 1, 2).setNumberFormat('@');
  tabs.sender.getRange(2, 1, 1, 6).setValues([[a.name, a.address, a.city, a.state, a.zip, a.phone]]);
  return jsonOutput_({ ok: true, sender: a });
}

/**
 * Receives { op:'logShipment', productCode, productName, quantity,
 * soldFrom, recipient:{...}, labelSize, printedBy, timestamp } and appends
 * one row to Shipments. Never touches inventory — the sale itself was
 * already recorded by the normal Sold (scanEvent remove) request.
 */
function handleLogShipment_(body) {
  const r = cleanAddress_(body.recipient);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tabs = ensureShippingTabs_(ss);
  const row = tabs.shipments.getLastRow() + 1;
  tabs.shipments.getRange(row, 2).setNumberFormat('@');
  tabs.shipments.getRange(row, 5).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  tabs.shipments.getRange(row, 10, 1, 2).setNumberFormat('@');
  tabs.shipments.getRange(row, 1, 1, SHIPMENTS_HEADERS.length).setValues([[
    body.timestamp ? new Date(body.timestamp) : new Date(),
    String(body.productCode || ''), String(body.productName || ''),
    body.quantity ? Number(body.quantity) : '', String(body.soldFrom || ''),
    r.name, r.address, r.city, r.state, r.zip, r.phone,
    String(body.labelSize || ''), String(body.printedBy || '')
  ]]);
  return jsonOutput_({ ok: true });
}

/**
 * SPEED (v9, 2026-12-04): one round trip for the app's "smart scan" (scan a
 * product after Scan Location). Before, the phone did a lookup request and
 * then one moveStock request per shelf the product was on — 2+ trips to
 * Google of ~1-2 s each. This does the lookup AND any moves in a single
 * locked request, with exactly the same Sheet results as before:
 *   - unknown code           → { ok:false, error:'unknown_product' }
 *   - recorded nowhere       → { ok:true, result:'new' }  (app then asks how
 *                              many and sends a normal scanEvent Add)
 *   - only at this location  → { ok:true, result:'here', quantity }  (nothing written)
 *   - on any other shelf     → moves ALL of it here, logging a Move Out +
 *                              Move In History pair per source shelf →
 *                              { ok:true, result:'moved', moved:[{from,quantity}], newQuantity }
 * Receives { op:'smartScan', productCode, location, scannedBy, timestamp }.
 */
function handleSmartScan_(body) {
  const productCode = String(body.productCode || '').trim();
  const here = String(body.location || '').trim();
  const scannedBy = String(body.scannedBy || '').trim();
  const timestamp = body.timestamp ? new Date(body.timestamp) : new Date();
  if (!productCode || !here) {
    return jsonOutput_({ ok: false, error: 'productCode and location are required' });
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const product = findProduct_(readCols_(products, 3), productCode);
  if (!product) {
    return jsonOutput_({
      ok: false, error: 'unknown_product',
      message: 'That code isn\'t a registered product yet — add it to the "Products" tab first.'
    });
  }
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS);
  const currentData = readCols_(current, 4);
  let hereRow = null;
  const others = []; // { rowIndex, location, quantity }
  for (let i = 1; i < currentData.length; i++) {
    if (!codesMatch_(String(currentData[i][0]).trim(), productCode)) continue;
    const qty = Number(currentData[i][3]) || 0;
    if (qty <= 0) continue;
    const loc = String(currentData[i][2] || '').trim();
    if (loc === here) hereRow = { rowIndex: i + 1, quantity: qty };
    else others.push({ rowIndex: i + 1, location: loc, quantity: qty });
  }
  if (!others.length && !hereRow) {
    return jsonOutput_({ ok: true, result: 'new', productName: product.name });
  }
  if (!others.length) {
    return jsonOutput_({ ok: true, result: 'here', productName: product.name, quantity: hereRow.quantity });
  }

  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);
  others.sort(function(a, b){ return b.quantity - a.quantity; });
  let destQty = hereRow ? hereRow.quantity : 0;
  const historyRows = [];
  others.forEach(function(o){
    historyRows.push([timestamp, productCode, product.name, 'Move Out', o.quantity, o.location, 0, scannedBy]);
    destQty += o.quantity;
    historyRows.push([timestamp, productCode, product.name, 'Move In', o.quantity, here, destQty, scannedBy]);
  });

  // Update/create the destination row FIRST (its row number is still valid),
  // then delete the emptied source rows from the bottom up so earlier
  // deletions never shift a row we still need to delete.
  writeCurrentRow_(current, hereRow, productCode, product.name, here, destQty, scannedBy, timestamp);
  others.map(function(o){ return o.rowIndex; })
    .sort(function(a, b){ return b - a; })
    .forEach(function(r){ current.deleteRow(r); });

  // All History rows in one write instead of one write per row.
  const startRow = history.getLastRow() + 1;
  history.getRange(startRow, 2, historyRows.length, 1).setNumberFormat('@');
  history.getRange(startRow, 6, historyRows.length, 1).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  history.getRange(startRow, 1, historyRows.length, 8).setValues(historyRows);

  return jsonOutput_({
    ok: true, result: 'moved', productName: product.name,
    moved: others.map(function(o){ return { from: o.location, quantity: o.quantity }; }),
    newQuantity: destQty
  });
}

// ============================================================
// HISTORY ARCHIVE (v10, 2026-12-04)
// ============================================================
// Google Sheets caps a spreadsheet at a fixed number of cells (blank cells
// count too), and History grows by 1–2 rows on every scan. So once a month,
// rows older than ARCHIVE_KEEP_DAYS are MOVED from History into a separate
// spreadsheet, "Optimus History Archive", in the same Google Drive. Nothing
// is ever thrown away: rows are copied to the archive first, the copy is
// checked, and only then are they removed from History.
// Nothing else reads History except the app's live-activity list (last 25
// rows), so inventory, Current Locations and Total On Hand are unaffected.
//
// ONE-TIME SETUP: in the Apps Script editor pick "installMonthlyArchive" in
// the function dropdown → Run → approve the permission prompt. To archive
// right away (any time), pick "archiveHistoryNow" → Run.
const ARCHIVE_KEEP_DAYS = 90;

// LOCATION DISPLAY (v11, 2026-12-04): Steve wants locations to SHOW with
// their "L" in the Sheet ("L R2W"), matching the printed labels. This is a
// display format only — the stored value stays "R2W", exactly as the app
// has always saved and compared it, so no existing row changes and scans
// keep matching. Four sections (positive;negative;zero;text) so a purely
// numeric location like "1" shows as "L 1" too.
const LOCATION_DISPLAY_FORMAT = '"L "0;"L "-0;"L "0;"L "@';
// FORMULA PROTECTION (v11): Products' Total On Hand column (E) gets a
// warning-only protection — anyone editing it by hand (owner included) gets
// an "are you sure?" pop-up. The script itself is unaffected. Plus a
// monthly self-repair (repairTotalOnHandFormulas_) that restores any
// missing/overwritten formula.
const FORMULA_PROTECTION_DESC = 'Optimus: Total On Hand formulas (edit with care)';
const ARCHIVE_SPREADSHEET_NAME = 'Optimus History Archive';
const ARCHIVE_SHEET_NAME = 'Archived History';
const ARCHIVE_ID_PROP = 'HISTORY_ARCHIVE_ID';

/** Run once by hand: schedules archiveHistory_ for the 1st of every month (~2 am). */
function installMonthlyArchive() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'archiveHistoryScheduled') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('archiveHistoryScheduled').timeBased().onMonthDay(1).atHour(2).create();
  const result = archiveHistory_();
  Logger.log('Monthly archive scheduled (1st of each month, ~2am). ' + result.message);
}

/** Run by hand any time to archive right now. */
function archiveHistoryNow() {
  Logger.log(archiveHistory_().message);
  Logger.log(repairTotalOnHandFormulas_().message);
}

/** What the monthly schedule calls. */
function archiveHistoryScheduled() {
  archiveHistory_();
  repairTotalOnHandFormulas_();
}

/** Run by hand any time: restores any missing/overwritten Total On Hand formula. */
function repairFormulasNow() {
  Logger.log(repairTotalOnHandFormulas_().message);
}

/**
 * Puts the Total On Hand formula back on any Products row where it's
 * missing or was typed over (e.g. P0021, found blank on 2026-12-04).
 * Only touches column E cells that are wrong; everything else is left alone.
 */
function repairTotalOnHandFormulas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = ss.getSheetByName(PRODUCTS_SHEET_NAME);
  if (!products || products.getLastRow() < 2) return { fixed: 0, message: 'No products yet.' };
  const lastRow = products.getLastRow();
  const codes = products.getRange(2, 1, lastRow - 1, 1).getValues();
  const formulas = products.getRange(2, 5, lastRow - 1, 1).getFormulas();
  const fixedCodes = [];
  for (let i = 0; i < formulas.length; i++) {
    if (String(codes[i][0] || '').trim() === '') continue; // blank row
    const row = i + 2;
    const want = totalOnHandFormula_(row);
    if (String(formulas[i][0]).replace(/\s/g, '') !== want.replace(/\s/g, '')) {
      products.getRange(row, 5).setFormula(want);
      fixedCodes.push(String(codes[i][0]));
    }
  }
  return { fixed: fixedCodes.length, message: fixedCodes.length ? ('Repaired Total On Hand formula for: ' + fixedCodes.join(', ')) : 'All Total On Hand formulas are fine.' };
}

/** Display-only "L " in front of every location column (see LOCATION_DISPLAY_FORMAT). */
function applyLocationDisplay_(ss) {
  const targets = [[CURRENT_SHEET_NAME, 3], [HISTORY_SHEET_NAME, 6], [SHIPMENTS_SHEET_NAME, 5], [SALES_SHEET_NAME, 5]];
  targets.forEach(function(t) {
    const sh = ss.getSheetByName(t[0]);
    if (!sh) return;
    const rows = Math.max(sh.getMaxRows() - 1, 1);
    sh.getRange(2, t[1], rows, 1).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  });
  try {
    const id = PropertiesService.getScriptProperties().getProperty(ARCHIVE_ID_PROP);
    if (id) {
      const a = SpreadsheetApp.openById(id).getSheetByName(ARCHIVE_SHEET_NAME);
      if (a) a.getRange(2, 6, Math.max(a.getMaxRows() - 1, 1), 1).setNumberFormat(LOCATION_DISPLAY_FORMAT);
    }
  } catch (e) { /* archive not created yet — fine */ }
}

/** Warning-only protection on Products column E (replaced, never duplicated, on re-run). */
function applyFormulaProtection_(products) {
  products.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function(pr) {
    if (pr.getDescription() === FORMULA_PROTECTION_DESC) pr.remove();
  });
  const range = products.getRange(2, 5, Math.max(products.getMaxRows() - 1, 1), 1);
  range.protect().setDescription(FORMULA_PROTECTION_DESC).setWarningOnly(true);
}

/** Finds (or creates, the first time) the archive spreadsheet + tab. */
function getArchiveSheet_() {
  const props = PropertiesService.getScriptProperties();
  let archiveSs = null;
  const id = props.getProperty(ARCHIVE_ID_PROP);
  if (id) {
    try { archiveSs = SpreadsheetApp.openById(id); } catch (e) { archiveSs = null; }
  }
  if (!archiveSs) {
    archiveSs = SpreadsheetApp.create(ARCHIVE_SPREADSHEET_NAME);
    props.setProperty(ARCHIVE_ID_PROP, archiveSs.getId());
  }
  let sheet = archiveSs.getSheetByName(ARCHIVE_SHEET_NAME);
  if (!sheet) {
    sheet = archiveSs.getSheets()[0];
    sheet.setName(ARCHIVE_SHEET_NAME);
    sheet.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]);
    formatHeader_(sheet, HISTORY_HEADERS.length);
    sheet.setFrozenRows(1);
    trimColumns_(sheet, HISTORY_HEADERS.length);
  }
  return { spreadsheet: archiveSs, sheet: sheet };
}

/** Deletes empty columns past `keep` — blank cells still count toward Google's cell cap. */
function trimColumns_(sheet, keep) {
  const max = sheet.getMaxColumns();
  if (max <= keep) return;
  // Never delete a column that has anything in it (e.g. one Steve added by
  // hand) — only trims when every extra column is completely blank.
  const lastRow = Math.max(1, sheet.getLastRow());
  const extra = sheet.getRange(1, keep + 1, lastRow, max - keep).getValues();
  const anyData = extra.some(function(r){ return r.some(function(v){ return v !== '' && v !== null; }); });
  if (!anyData) sheet.deleteColumns(keep + 1, max - keep);
}

function archiveHistory_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // same lock scans use, so a scan never lands mid-archive
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);
    trimColumns_(history, HISTORY_HEADERS.length);

    const lastRow = history.getLastRow();
    if (lastRow < 2) return { moved: 0, message: 'History is empty — nothing to archive.' };
    const cutoff = new Date(Date.now() - ARCHIVE_KEEP_DAYS * 24 * 60 * 60 * 1000);

    // History is append-only, so old rows are at the top. Count how many
    // rows from row 2 down are older than the cutoff, stopping at the first
    // recent one (never archives anything below a recent row).
    const stamps = history.getRange(2, 1, lastRow - 1, 1).getValues();
    let count = 0;
    for (let i = 0; i < stamps.length; i++) {
      const t = stamps[i][0];
      const d = t instanceof Date ? t : new Date(t);
      if (isNaN(d.getTime()) || d >= cutoff) break;
      count++;
    }
    const archive = getArchiveSheet_();
    const url = archive.spreadsheet.getUrl();
    if (!count) return { moved: 0, message: 'Nothing older than ' + ARCHIVE_KEEP_DAYS + ' days. Archive: ' + url };

    const rows = history.getRange(2, 1, count, HISTORY_HEADERS.length).getValues();
    const before = archive.sheet.getLastRow();
    const start = before + 1;
    archive.sheet.getRange(start, 2, count, 1).setNumberFormat('@'); // keep product codes as text
    archive.sheet.getRange(start, 6, count, 1).setNumberFormat(LOCATION_DISPLAY_FORMAT);
    archive.sheet.getRange(start, 1, count, HISTORY_HEADERS.length).setValues(rows);
    SpreadsheetApp.flush();

    // Only remove from History once the copy is confirmed in the archive.
    if (archive.sheet.getLastRow() !== before + count) {
      return { moved: 0, message: 'Archive copy could not be confirmed — History left untouched. Archive: ' + url };
    }
    history.deleteRows(2, count);
    return { moved: count, message: 'Moved ' + count + ' History rows older than ' + ARCHIVE_KEEP_DAYS + ' days to the archive: ' + url };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// UNDO (v12, 2026-12-04)
// ============================================================
// Steve wanted the simplest possible way to fix a mistake from the phone:
// tap a line in Live activity → Undo. History is NEVER rewritten: the
// original row only gets " (undone)" added to its Action text so everyone
// can see it was reversed, and the reversal itself is logged as new
// "Undo ..." rows. Inventory changes go through the same Current Locations
// logic as normal scans. Only scans from the last UNDO_WINDOW_HOURS can be
// undone, and a scan can only be undone once.
const UNDO_WINDOW_HOURS = 24; // (v12 rule — replaced in v13 by the location-scan rule below)
const LAST_LOCATION_SCAN_PROP = 'LAST_LOCATION_SCAN_AT';
const UNDO_PIN_PROP = 'UNDO_PIN';
const UNDONE_SUFFIX = ' (undone)';

/**
 * Adds `delta` (can be negative) to one product's quantity at one location
 * in Current Locations — creating, updating, or deleting the row exactly
 * like a normal scan would. Never goes below 0. Returns the amount actually
 * applied and the new quantity.
 */
function adjustCurrent_(current, productCode, productName, location, delta, scannedBy, timestamp) {
  const data = readCols_(current, 4);
  const row = findCurrentRow_(data, productCode, location);
  const before = row ? row.quantity : 0;
  const after = Math.max(0, before + delta);
  if (after > 0) {
    writeCurrentRow_(current, row, productCode, productName, location, after, scannedBy, timestamp);
  } else if (row) {
    current.deleteRow(row.rowIndex);
  }
  return { applied: after - before, newQuantity: after };
}

/**
 * Receives { op:'undo', productCode, action, location, quantity, timestamp, scannedBy }
 * describing a Live activity line. Finds that History row (newest match,
 * same product/action/location/quantity, timestamp within 15 s), and
 * reverses it:
 *   Add      → removes those units from that location again
 *   Remove   → (a Sold) puts those units back at that location
 *   Move In / Move Out → moves the units back from where they went to
 *              where they came from (both rows of the pair are marked)
 */
function handleUndo_(body) {
  const productCode = String(body.productCode || '').trim();
  const action = String(body.action || '').trim().toLowerCase();
  const location = String(body.location || '').trim();
  const quantity = Number(body.quantity) || 0;
  const when = Number(body.timestamp) || 0;
  const scannedBy = String(body.scannedBy || '').trim();
  const now = new Date();
  if (!productCode || !action || !location || !when) {
    return jsonOutput_({ ok: false, error: 'bad_request', message: 'Could not tell which scan to undo.' });
  }
  if (['add', 'remove', 'move in', 'move out'].indexOf(action) === -1) {
    return jsonOutput_({ ok: false, error: 'not_undoable', message: 'That line can\'t be undone.' });
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);
  const lastRow = history.getLastRow();
  if (lastRow < 2) return jsonOutput_({ ok: false, error: 'not_found', message: 'Could not find that scan in History.' });

  // Only look at the most recent rows — undo is for recent mistakes.
  const scan = Math.min(lastRow - 1, 2000);
  const startRow = lastRow - scan + 1;
  const rows = history.getRange(startRow, 1, scan, 8).getValues();
  function ms(v) { return v instanceof Date ? v.getTime() : new Date(v).getTime(); }
  let idx = -1;
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const a = String(r[3] || '').trim().toLowerCase();
    if (a.replace(UNDONE_SUFFIX, '') !== action) continue;
    if (!codesMatch_(String(r[1]).trim(), productCode)) continue;
    if (String(r[5] || '').trim() !== location) continue;
    if (Number(r[4]) !== quantity) continue;
    if (Math.abs(ms(r[0]) - when) > 15000) continue;
    idx = i;
    break;
  }
  if (idx === -1) return jsonOutput_({ ok: false, error: 'not_found', message: 'Could not find that scan in History — it may still be saving. Try again in a few seconds.' });
  const orig = rows[idx];
  if (String(orig[3]).toLowerCase().indexOf(UNDONE_SUFFIX) !== -1) {
    return jsonOutput_({ ok: false, error: 'already_undone', message: 'That scan was already undone.' });
  }
  // v13 rules (Steve, 2026-12-04): Undo only works until the next
  // location scan (by anyone). The person who made the scan can undo it
  // freely; anyone else needs the 4-digit PIN.
  const lastLoc = Number(PropertiesService.getScriptProperties().getProperty(LAST_LOCATION_SCAN_PROP)) || 0;
  if (lastLoc && lastLoc > ms(orig[0])) {
    return jsonOutput_({ ok: false, error: 'window_closed', message: 'Undo is closed for this scan — a new location has been scanned since. Use Fix quantity (needs the PIN) or scan the item again.' });
  }
  const madeBy = String(orig[7] || '').trim();
  if (madeBy.toLowerCase() !== scannedBy.toLowerCase()) {
    const pinCheck = checkPin_(body.pin);
    if (!pinCheck.ok) return jsonOutput_(pinCheck);
  }
  const productName = String(orig[2] || '');
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS);
  const newRows = [];
  const marks = [startRow + idx];
  let summary = '';

  if (action === 'add' || action === 'remove') {
    const delta = action === 'add' ? -quantity : quantity;
    const res = adjustCurrent_(current, productCode, productName, location, delta, scannedBy, now);
    const label = action === 'add' ? 'Undo Add' : 'Undo Sold';
    newRows.push([now, productCode, productName, label, Math.abs(res.applied), location, res.newQuantity, scannedBy]);
    if (action === 'remove') markSaleUndone_(ss, productCode, location, quantity, ms(orig[0]));
    summary = action === 'add'
      ? ('Undid add: removed ' + Math.abs(res.applied) + ' ' + (productName || productCode) + ' from ' + location + ' — now ' + res.newQuantity + ' there.')
      : ('Undid sale: put ' + res.applied + ' ' + (productName || productCode) + ' back at ' + location + ' — now ' + res.newQuantity + ' there.');
  } else {
    // Find the other half of the move pair (same product, quantity, time).
    const partnerAction = action === 'move in' ? 'move out' : 'move in';
    let pIdx = -1;
    const near = [idx - 1, idx + 1, idx - 2, idx + 2];
    for (let k = 0; k < near.length; k++) {
      const j = near[k];
      if (j < 0 || j >= rows.length) continue;
      const r = rows[j];
      if (String(r[3] || '').trim().toLowerCase() !== partnerAction) continue;
      if (!codesMatch_(String(r[1]).trim(), productCode) || Number(r[4]) !== quantity) continue;
      if (Math.abs(ms(r[0]) - ms(orig[0])) > 15000) continue;
      pIdx = j; break;
    }
    if (pIdx === -1) return jsonOutput_({ ok: false, error: 'not_found', message: 'Could not find both halves of that move.' });
    marks.push(startRow + pIdx);
    const fromLoc = action === 'move out' ? location : String(rows[pIdx][5] || '').trim(); // where it came from
    const toLoc = action === 'move in' ? location : String(rows[pIdx][5] || '').trim();   // where it went
    const out = adjustCurrent_(current, productCode, productName, toLoc, -quantity, scannedBy, now);
    const back = adjustCurrent_(current, productCode, productName, fromLoc, -out.applied, scannedBy, now);
    newRows.push([now, productCode, productName, 'Undo Move Out', -out.applied, toLoc, out.newQuantity, scannedBy]);
    newRows.push([now, productCode, productName, 'Undo Move In', back.applied, fromLoc, back.newQuantity, scannedBy]);
    summary = 'Undid move: ' + back.applied + ' ' + (productName || productCode) + ' moved back from ' + toLoc + ' to ' + fromLoc + '.';
  }

  marks.forEach(function(r) {
    const cell = history.getRange(r, 4);
    cell.setValues([[String(cell.getValues()[0][0]) + UNDONE_SUFFIX]]);
  });
  const at = history.getLastRow() + 1;
  history.getRange(at, 2, newRows.length, 1).setNumberFormat('@');
  history.getRange(at, 6, newRows.length, 1).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  history.getRange(at, 1, newRows.length, 8).setValues(newRows);
  return jsonOutput_({ ok: true, message: summary });
}

// ============================================================
// v13 (2026-12-04): PIN, location-scan undo window, product card, Fix quantity
// ============================================================

/** Phones report every Scan Location here; it closes the Undo window for earlier scans. */
function handleLocationScan_(body) {
  const t = Number(body.timestamp) || Date.now();
  const props = PropertiesService.getScriptProperties();
  const prev = Number(props.getProperty(LAST_LOCATION_SCAN_PROP)) || 0;
  if (t > prev) props.setProperty(LAST_LOCATION_SCAN_PROP, String(t));
  return jsonOutput_({ ok: true });
}

/** { ok:true } if `pin` matches the saved 4-digit PIN, else an error object. */
function checkPin_(pin) {
  const saved = PropertiesService.getScriptProperties().getProperty(UNDO_PIN_PROP);
  if (!saved) return { ok: false, error: 'no_pin', message: 'No PIN has been set yet — set one in Settings → Undo & Fix PIN.' };
  if (!pin) return { ok: false, error: 'pin_required', message: 'This needs the 4-digit PIN.' };
  if (String(pin).trim() !== saved) return { ok: false, error: 'bad_pin', message: 'That PIN is not right.' };
  return { ok: true };
}

/**
 * { op:'setPin', currentPin, newPin }. The first time, no current PIN is
 * needed. After that, the current PIN is required to change it. If it's
 * ever forgotten, the Sheet owner runs resetUndoPin() in the Apps Script
 * editor and sets a new one from the app.
 */
function handleSetPin_(body) {
  // v14 (Steve): ONE shared PIN. It can only be set when none exists —
  // once set, the PIN boxes disappear from every phone's Settings, and the
  // PIN is emailed to the Sheet owner (admin). To change/replace it, the
  // admin runs resetUndoPin() in the Apps Script editor, then anyone sets
  // a new one from the app.
  const newPin = String(body.newPin || '').trim();
  if (!/^\d{4}$/.test(newPin)) return jsonOutput_({ ok: false, error: 'bad_format', message: 'The PIN must be exactly 4 digits.' });
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(UNDO_PIN_PROP)) {
    return jsonOutput_({ ok: false, error: 'pin_already_set', message: 'A PIN is already set. If it\'s forgotten, ask the admin — it was emailed to them.' });
  }
  props.setProperty(UNDO_PIN_PROP, newPin);
  const mailed = emailPinToAdmin_(newPin, String(body.scannedBy || '').trim());
  return jsonOutput_({ ok: true, mailed: mailed, message: mailed ? 'PIN saved and emailed to the admin.' : 'PIN saved.' });
}

/** Emails the PIN to the Sheet owner. Returns false (never throws) if email isn't allowed yet. */
function emailPinToAdmin_(pin, setBy) {
  try {
    const to = Session.getEffectiveUser().getEmail();
    if (!to) return false;
    MailApp.sendEmail(to, 'Optimus — Undo & Fix PIN',
      'The Optimus Undo & Fix PIN is: ' + pin + '\n\n' +
      (setBy ? 'Set from the app by: ' + setBy + '\n' : '') +
      'Set on: ' + new Date() + '\n\n' +
      'Keep this email. If the PIN ever needs to change: open the Apps Script editor, choose "resetUndoPin" in the function list and click Run, then set a new PIN in the app (Settings → Undo & Fix PIN). The new PIN will be emailed to you too.');
    return true;
  } catch (e) {
    return false;
  }
}

/** Run by hand: emails you the current PIN (also approves the email permission the first time). */
function emailCurrentPin() {
  const pin = PropertiesService.getScriptProperties().getProperty(UNDO_PIN_PROP);
  if (!pin) { Logger.log('No PIN is set yet. Set one in the app: Settings → Undo & Fix PIN.'); return; }
  Logger.log(emailPinToAdmin_(pin, '') ? 'Emailed the current PIN to ' + Session.getEffectiveUser().getEmail() : 'Could not send the email.');
}

/** Run by hand in the Apps Script editor to clear the PIN so a new one can be set from the app. */
function resetUndoPin() {
  PropertiesService.getScriptProperties().deleteProperty(UNDO_PIN_PROP);
  Logger.log('PIN cleared. Set a new one from the app: Settings → Undo & Fix PIN.');
}

/**
 * GET ?action=productInfo&code=P0005 → the product card: name, where it is
 * now, and its recent History (newest first, up to 40 rows; rows older than
 * 90 days live in the "Optimus History Archive" spreadsheet).
 */
function getProductInfo_(e) {
  const code = String((e && e.parameter && e.parameter.code) || '').trim();
  if (!code) return { ok: false, error: 'bad_request', message: 'No product code.' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const product = findProduct_(readCols_(getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS), 3), code);
  if (!product) return { ok: false, error: 'unknown_product', message: code + ' isn\'t a registered product.' };
  const locations = getProductLocations_({ parameter: { code: code } });
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);
  const last = history.getLastRow();
  const out = [];
  if (last >= 2) {
    const n = Math.min(last - 1, 5000);
    const rows = history.getRange(last - n + 1, 1, n, 8).getValues();
    for (let i = rows.length - 1; i >= 0 && out.length < 100; i--) {
      const r = rows[i];
      if (!codesMatch_(String(r[1]).trim(), code)) continue;
      out.push({
        timestamp: r[0] instanceof Date ? r[0].getTime() : r[0],
        action: String(r[3] || ''), quantity: r[4], location: String(r[5] || ''),
        newTotal: r[6], scannedBy: String(r[7] || '')
      });
    }
  }
  const extra = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS).getRange(product.rowIndex, 6, 1, 4).getValues()[0];
  return {
    ok: true, productCode: code, name: product.name, locations: locations, history: out,
    cost: moneyOut_(extra[0]), askingPrice: moneyOut_(extra[1]), lot: String(extra[2] || ''),
    sales: getProductSales_(ss, code, 20), platforms: PLATFORMS,
    listedOn: String(extra[3] || ''), listingCodes: LISTING_CODES
  };
}

/**
 * { op:'setQuantity', productCode, location, quantity, pin, scannedBy } —
 * "Fix quantity" on the product card. Always needs the PIN. Sets the count
 * at one location to exactly `quantity` (0 removes the row) and logs a
 * "Correction" row in History showing the change (e.g. -1).
 */
function handleSetQuantity_(body) {
  const pinCheck = checkPin_(body.pin);
  if (!pinCheck.ok) return jsonOutput_(pinCheck);
  const productCode = String(body.productCode || '').trim();
  const location = String(body.location || '').trim();
  const target = Math.floor(Number(body.quantity));
  const scannedBy = String(body.scannedBy || '').trim();
  if (!productCode || !location || !Number.isFinite(target) || target < 0) {
    return jsonOutput_({ ok: false, error: 'bad_request', message: 'Enter a quantity of 0 or more.' });
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const product = findProduct_(readCols_(getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS), 3), productCode);
  if (!product) return jsonOutput_({ ok: false, error: 'unknown_product', message: productCode + ' isn\'t a registered product.' });
  const current = getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS);
  const row = findCurrentRow_(readCols_(current, 4), productCode, location);
  const before = row ? row.quantity : 0;
  if (before === target) return jsonOutput_({ ok: true, message: 'No change — it already says ' + target + '.', newQuantity: target });
  const now = new Date();
  const res = adjustCurrent_(current, productCode, product.name, location, target - before, scannedBy, now);
  const history = getOrCreateSheet_(ss, HISTORY_SHEET_NAME, HISTORY_HEADERS);
  appendHistoryRow_(history, now, productCode, product.name, 'Correction', res.applied, location, res.newQuantity, scannedBy);
  return jsonOutput_({ ok: true, message: 'Fixed: ' + (product.name || productCode) + ' at ' + location + ' changed from ' + before + ' to ' + res.newQuantity + '.', newQuantity: res.newQuantity });
}

/**
 * v15 (2026-12-05): GET ?action=searchProducts&q=... — find products by SKU
 * or by words in the description (every word must appear, any order, not
 * case-sensitive), OR everything on a shelf when q is a location code
 * ("L 2D3" / "L2D3"). Returns up to 50 matches, each with where it is now.
 * Exact SKU matches come first.
 */
function searchProducts_(e) {
  const raw = String((e && e.parameter && e.parameter.q) || '').trim();
  if (!raw) return { ok: true, query: raw, results: [] };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const productsSheet = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const products = readCols_(productsSheet, 2);
  const listedCol = products.length ? productsSheet.getRange(1, LISTED_COL, products.length, 1).getValues() : [];
  const current = readCols_(getOrCreateSheet_(ss, CURRENT_SHEET_NAME, CURRENT_HEADERS), 4);
  // v18: a listing code on its own ("AE") → everything listed there.
  const listingQuery = LISTING_CODES.hasOwnProperty(raw.toUpperCase()) ? raw.toUpperCase() : '';

  // Where every product is right now: code → [{location, quantity}]
  const where = {};
  for (let i = 1; i < current.length; i++) {
    const code = String(current[i][0] || '').trim();
    const qty = Number(current[i][3]) || 0;
    if (!code || qty <= 0) continue;
    const key = code.toUpperCase();
    (where[key] = where[key] || []).push({ location: String(current[i][2] || '').trim(), quantity: qty });
  }

  // A location code ("L 2D3", "L-2D3", "l2d3") → everything on that shelf.
  const locMatch = /^L(?![a-zA-Z])[\s:._-]*(.+)$/i.exec(raw);
  const shelf = locMatch ? locMatch[1].trim().toUpperCase() : '';
  const tokens = raw.toLowerCase().split(/\s+/).filter(function(t){ return t; });

  const results = [];
  for (let i = 1; i < products.length; i++) {
    const code = String(products[i][0] || '').trim();
    if (!code) continue;
    const name = String(products[i][1] || '');
    const locs = where[code.toUpperCase()] || [];
    const listedOn = String((listedCol[i] && listedCol[i][0]) || '');
    let hit = false, exact = false;
    if (listingQuery) {
      if (listedCodes_(listedOn).indexOf(listingQuery) !== -1) results.push({ productCode: code, name: name, locations: locs, exact: false, listedOn: listedOn });
      continue;
    }
    if (shelf && locs.some(function(l){ return l.location.toUpperCase() === shelf; })) hit = true;
    if (!hit) {
      const hay = (code + ' ' + name).toLowerCase();
      hit = tokens.every(function(t){ return hay.indexOf(t) !== -1; });
      exact = hit && codesMatch_(code.toUpperCase(), raw.toUpperCase());
    }
    if (hit) results.push({ productCode: code, name: name, locations: locs, exact: exact, listedOn: listedOn });
  }
  results.sort(function(a, b){
    if (a.exact !== b.exact) return a.exact ? -1 : 1;
    return a.productCode < b.productCode ? -1 : (a.productCode > b.productCode ? 1 : 0);
  });
  const total = results.length;
  return { ok: true, query: raw, shelf: shelf || '', listing: listingQuery, total: total, results: results.slice(0, 50) };
}

// ============================================================
// v17 (2026-12-11): prices, lots and the Sales tab
// ============================================================

/** '' for blank, a number for "12.5" / "$1,200.00", null if it isn't a number or is negative. */
function parseMoney_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number') return (isFinite(v) && v >= 0) ? Math.round(v * 100) / 100 : null;
  const t = String(v).replace(/[$,\s]/g, '');
  if (!t) return '';
  if (!/^\d*\.?\d+$/.test(t) && !/^\d+\.$/.test(t)) return null;
  const n = Number(t);
  return (isFinite(n) && n >= 0) ? Math.round(n * 100) / 100 : null;
}

/** A sheet cell → number or '' (for sending to the app). */
function moneyOut_(v) {
  if (v === '' || v === null || v === undefined) return '';
  const n = Number(v);
  return isFinite(n) ? n : '';
}

/**
 * v18: "AE, af" / ["AE","AF"] → "AE, AF" (known codes, LISTING_CODES order,
 * no repeats). '' when nothing was sent; null if any code is unknown.
 */
function parseListedOn_(v) {
  if (v === undefined || v === null) return '';
  const parts = (Array.isArray(v) ? v : String(v).split(/[\s,;]+/))
    .map(function(x){ return String(x || '').trim().toUpperCase(); })
    .filter(function(x){ return x; });
  for (let i = 0; i < parts.length; i++) {
    if (!LISTING_CODES.hasOwnProperty(parts[i])) return null;
  }
  return Object.keys(LISTING_CODES).filter(function(c){ return parts.indexOf(c) !== -1; }).join(', ');
}

/** "AE, AF" → ['AE','AF'] */
function listedCodes_(s) {
  return String(s || '').toUpperCase().split(/[\s,;]+/).filter(function(x){ return x; });
}

/** Writes the "Where Listed" header the first time it's needed (no setupSheet run required). */
function ensureListedHeader_(products) {
  const h = products.getRange(1, LISTED_COL);
  if (String(h.getValues()[0][0] || '').trim() !== 'Where Listed') {
    h.setValues([['Where Listed']]);
    h.setFontWeight('bold').setBackground('#1f2933').setFontColor('#ffffff');
  }
}

/** The "Where Listed" codes for one product ('' if none / unknown product). */
function getListedOn_(code) {
  if (!code) return '';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const product = findProduct_(readCols_(products, 3), code);
  if (!product) return '';
  return String(products.getRange(product.rowIndex, LISTED_COL).getValues()[0][0] || '');
}

/** Creates (if missing) and formats the Sales tab. */
function ensureSalesTab_(ss, fromSetup) {
  const isNew = !ss.getSheetByName(SALES_SHEET_NAME);
  const sales = getOrCreateSheet_(ss, SALES_SHEET_NAME, SALES_HEADERS, fromSetup);
  if (isNew || fromSetup) {
    formatHeader_(sales, SALES_HEADERS.length);
    sales.getRange(2, 2, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat('@');                    // Product Code
    sales.getRange(2, 5, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat(LOCATION_DISPLAY_FORMAT);  // Sold From
    sales.getRange(2, 6, TEXT_FORMAT_ROW_BUFFER, 1).setNumberFormat(MONEY_FORMAT);             // Sale Price
    sales.getRange(2, 8, TEXT_FORMAT_ROW_BUFFER, 2).setNumberFormat(MONEY_FORMAT);             // Cost, Profit
    sales.setColumnWidths(1, SALES_HEADERS.length, 120);
    sales.setColumnWidths(3, 1, 220);
  }
  return sales;
}

/**
 * Appends one Sales row. Cost = the product's Cost (each) × quantity at the
 * moment of the sale, so later cost edits don't rewrite old profits.
 */
function appendSaleRow_(ss, product, productCode, quantity, location, salePrice, platform, soldBy, timestamp) {
  const sales = ensureSalesTab_(ss);
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const unitCost = moneyOut_(products.getRange(product.rowIndex, 6).getValue());
  const cost = unitCost === '' ? '' : Math.round(unitCost * quantity * 100) / 100;
  let price = parseMoney_(salePrice);
  if (price === null) price = '';
  let plat = String(platform || '').trim();
  if (plat.length > 40) plat = plat.slice(0, 40);
  const row = sales.getLastRow() + 1;
  sales.getRange(row, 2).setNumberFormat('@');
  sales.getRange(row, 5).setNumberFormat(LOCATION_DISPLAY_FORMAT);
  sales.getRange(row, 6).setNumberFormat(MONEY_FORMAT);
  sales.getRange(row, 8, 1, 2).setNumberFormat(MONEY_FORMAT);
  sales.getRange(row, 1, 1, 8).setValues([[timestamp, productCode, product.name, quantity, location, price, plat, cost]]);
  sales.getRange(row, 9).setFormula('=IF(OR(F' + row + '="",H' + row + '=""),"",F' + row + '-H' + row + ')');
  sales.getRange(row, 10, 1, 2).setValues([[soldBy, '']]);
  return row;
}

/** Undo of a Sold: mark the matching Sales row (same code/location/qty, within 15 s) "Undone". */
function markSaleUndone_(ss, productCode, location, quantity, whenMs) {
  const sales = ss.getSheetByName(SALES_SHEET_NAME);
  if (!sales) return false;
  const last = sales.getLastRow();
  if (last < 2) return false;
  const n = Math.min(last - 1, 500);
  const start = last - n + 1;
  const rows = sales.getRange(start, 1, n, SALES_HEADERS.length).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (String(r[10] || '').trim()) continue;
    if (!codesMatch_(String(r[1]).trim(), productCode)) continue;
    if (String(r[4] || '').trim() !== location) continue;
    if (Number(r[3]) !== Number(quantity)) continue;
    const t = r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime();
    if (Math.abs(t - whenMs) > 15000) continue;
    sales.getRange(start + i, 11).setValue('Undone');
    return true;
  }
  return false;
}

/** The latest `limit` sales of one product, newest first (for the product card). */
function getProductSales_(ss, code, limit) {
  const sales = ss.getSheetByName(SALES_SHEET_NAME);
  const out = [];
  if (!sales || sales.getLastRow() < 2) return out;
  const last = sales.getLastRow();
  const n = Math.min(last - 1, 5000);
  const rows = sales.getRange(last - n + 1, 1, n, SALES_HEADERS.length).getValues();
  for (let i = rows.length - 1; i >= 0 && out.length < limit; i--) {
    const r = rows[i];
    if (!codesMatch_(String(r[1]).trim(), code)) continue;
    out.push({
      timestamp: r[0] instanceof Date ? r[0].getTime() : r[0],
      quantity: r[3], location: String(r[4] || ''), salePrice: moneyOut_(r[5]),
      platform: String(r[6] || ''), cost: moneyOut_(r[7]),
      profit: (moneyOut_(r[5]) !== '' && moneyOut_(r[7]) !== '') ? Math.round((r[5] - r[7]) * 100) / 100 : '',
      soldBy: String(r[9] || ''), status: String(r[10] || '')
    });
  }
  return out;
}

/**
 * { op:'setProductInfo', productCode, cost?, askingPrice?, lot? } — the
 * product card's price editor. No PIN (prices aren't inventory counts).
 * Only fields that are sent are changed; an empty string clears one.
 */
function handleSetProductInfo_(body) {
  const productCode = String(body.productCode || '').trim();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const products = getOrCreateSheet_(ss, PRODUCTS_SHEET_NAME, PRODUCTS_HEADERS);
  const product = findProduct_(readCols_(products, 3), productCode);
  if (!product) return jsonOutput_({ ok: false, error: 'unknown_product', message: productCode + ' isn\'t a registered product.' });
  const range = products.getRange(product.rowIndex, 6, 1, 4);
  const vals = range.getValues()[0];
  if (body.cost !== undefined) {
    const c = parseMoney_(body.cost);
    if (c === null) return jsonOutput_({ ok: false, error: 'bad_price', message: 'Cost must be a number, like 12.50.' });
    vals[0] = c;
  }
  if (body.askingPrice !== undefined) {
    const a = parseMoney_(body.askingPrice);
    if (a === null) return jsonOutput_({ ok: false, error: 'bad_price', message: 'Asking price must be a number, like 25.' });
    vals[1] = a;
  }
  if (body.lot !== undefined) vals[2] = String(body.lot || '').trim();
  if (body.listedOn !== undefined) {
    const l = parseListedOn_(body.listedOn);
    if (l === null) return jsonOutput_({ ok: false, error: 'bad_listing', message: 'Unknown "Where Listed" code.' });
    vals[3] = l;
    ensureListedHeader_(products);
  }
  products.getRange(product.rowIndex, 6, 1, 2).setNumberFormat(MONEY_FORMAT);
  products.getRange(product.rowIndex, 8, 1, 2).setNumberFormat('@');
  range.setValues([vals]);
  return jsonOutput_({ ok: true, message: 'Saved prices for ' + (product.name || productCode) + '.',
    cost: moneyOut_(vals[0]), askingPrice: moneyOut_(vals[1]), lot: String(vals[2] || ''), listedOn: String(vals[3] || '') });
}

// ============================================================
// ACCESS CODE (v20, 2026-12-29)
// ============================================================
// The web app address is public (the app's code is on a public GitHub
// repository), so without this anyone who finds it could read products and
// the sender address and add scans. With the lock on, every request must
// carry the access code. The code lives ONLY in Script Properties and in
// each phone's own storage: never in the code, never in the Sheet.
//
// The lock is OFF until you run turnOnAccessLock() by hand, so deploying
// this version changes nothing by itself.
//   turnOnAccessLock()   makes a new code, saves it, emails it to you.
//                        Run it again to change the code (every phone
//                        then needs the new one).
//   emailAccessCode()    emails you the current code again.
//   turnOffAccessLock()  removes the lock (the app works without a code).
const ACCESS_KEY_PROP = 'ACCESS_KEY';
const ACCESS_KEY_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // no 0/O, 1/I/L

/** { ok:true } if the lock is off or `key` matches, else an error object. */
function checkAccess_(key) {
  const saved = PropertiesService.getScriptProperties().getProperty(ACCESS_KEY_PROP);
  if (!saved) return { ok: true };
  const given = String(key || '').trim().toUpperCase();
  if (!given) return { ok: false, error: 'key_required', message: 'This phone needs the access code. Type it in Settings.' };
  if (given !== saved) return { ok: false, error: 'bad_key', message: 'That access code is not right. Check it in Settings.' };
  return { ok: true };
}

/** Run by hand: turns the lock on (or changes the code) and emails the code to you. */
function turnOnAccessLock() {
  let code = '';
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  for (let i = 0; i < 10; i++) {
    code += ACCESS_KEY_ALPHABET.charAt((bytes[i] & 0xff) % ACCESS_KEY_ALPHABET.length);
  }
  PropertiesService.getScriptProperties().setProperty(ACCESS_KEY_PROP, code);
  Logger.log('The lock is ON. ' + (emailAccessCode_(code) ? 'The access code was emailed to you.' : 'Could not send the email: run emailAccessCode to try again.'));
}

/** Run by hand: emails you the current access code. */
function emailAccessCode() {
  const code = PropertiesService.getScriptProperties().getProperty(ACCESS_KEY_PROP);
  if (!code) { Logger.log('The lock is off. Run turnOnAccessLock to turn it on.'); return; }
  Logger.log(emailAccessCode_(code) ? 'Emailed the access code to ' + Session.getEffectiveUser().getEmail() : 'Could not send the email.');
}

/** Run by hand: removes the lock. */
function turnOffAccessLock() {
  PropertiesService.getScriptProperties().deleteProperty(ACCESS_KEY_PROP);
  Logger.log('The lock is OFF. The app works without an access code.');
}

function emailAccessCode_(code) {
  try {
    const to = Session.getEffectiveUser().getEmail();
    if (!to) return false;
    MailApp.sendEmail(to, 'Optimus access code',
      'The Optimus access code is: ' + code + '\n\n' +
      'Set on: ' + new Date() + '\n\n' +
      'Each phone types it once: open Optimus, Settings, Access code. Share it only with the team, in person or by text, and never put it in a document.\n\n' +
      'To change it, open the Apps Script editor, choose "turnOnAccessLock" in the function list and click Run. Every phone then needs the new code.');
    return true;
  } catch (e) {
    return false;
  }
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
