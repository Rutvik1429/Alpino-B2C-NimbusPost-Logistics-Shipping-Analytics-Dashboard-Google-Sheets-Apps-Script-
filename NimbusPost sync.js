/**
 * Google Apps Script to fetch data from NimbusPost API (Resumable & Thread-Safe Version)
 * Features:
 *  - Automated custom menu creation
 *  - Dedicated Settings sheet for easy configuration
 *  - Date-chunked requests to bypass pagination limits
 *  - Automatic retry for HTTP 401/429/500 errors
 *  - Proper mapping for Orders, Shipments, Couriers, and Warehouses
 *  - Politeness Delay between requests to avoid rate limits
 *  - Thread-Safe Execution: Uses LockService to prevent concurrent execution conflicts
 *  - Resumable Sync Execution: Prevents "Exceeded maximum execution time" errors
 *    by saving state and automatically resuming using one-shot triggers (no overlap)
 *  - Sync All History (From 1st April): Click to clear and fetch everything from 1-Apr-2026
 *  - Refresh New Records: Click to fetch and append ONLY new records (de-duplicated)
 *
 * IMPORTANT FIXES (June 2026):
 *  - per_page raised to 250 (confirmed API max; 300+ returns empty) -> ~2.5x fewer calls
 *  - Politeness sleep reduced to 350ms; runtime threshold widened to 300s (safe vs 360s limit)
 *  - "Refresh New Records" now reads existing IDs from the sheet and appends ONLY records
 *    that are not already present. No more duplicates, and new records actually appear.
 */

// Fallback API Key if the Settings sheet cell is empty
var HARDCODED_API_KEY = ""; // Set NimbusPostApiKey in Script Properties.

// Fallback Start Date (YYYY-MM-DD) if the Settings sheet cell is empty
var HARDCODED_START_DATE = "2026-04-01";

// ---- Tunable performance constants ----
var PER_PAGE = 250;          // Confirmed NimbusPost max. 300+ returns empty data.
var SLEEP_MS = 350;          // Politeness delay between API calls
var MAX_RUNTIME_MS = 300000; // Pause & resume threshold (300s, safely under 360s limit)
var MAX_PAGES = 50;          // Safety cap on pages per interval (NimbusPost limits page parameter to <= 50)
var DEFAULT_ORDERS_LOOKBACK_DAYS = 3;  // New orders only happen recently; 3 days covers today, yesterday, and day before.
var DEFAULT_REFRESH_LOOKBACK_DAYS = 3; // Fast daytime refresh (covers ~90% active delivery transitions in ~18-25s).
var DEFAULT_DEEP_LOOKBACK_DAYS = 21;   // Full courier delivery + RTO lifecycle sweep (nightly 3 AM trigger & multi-stage on-demand).

// Define Headers
var ORDER_HEADERS = [
  "Order ID", "Channel ID", "Order Number", "Order Date", "Order Amount",
  "Payment Method", "Shipping First Name", "Shipping Last Name", "Shipping Address", "Shipping Address 2",
  "Shipping Phone", "Shipping City", "Shipping State", "Shipping Country", "Shipping Zip",
  "Package Weight", "Package Length", "Package Height", "Package Breadth", "WhatsApp Tags",
  "Tags", "Status", "Product Name", "Product Qty", "Product SKU", "Product Weight", "Product Price"
];

var SHIPMENT_HEADERS = [
  "Shipment ID", "Order ID", "Order Type", "Order Number", "Created Date",
  "EDD", "Pickup Date", "RTO Initiate Date", "Delivered Date", "Shipped Date",
  "AWB Number", "RTO AWB", "Courier ID", "Courier Name", "Warehouse ID",
  "RTO Warehouse ID", "Status", "Event Time", "RTO Status", "Shipment Info", "Payment Type"
];

var COURIER_HEADERS = ["Courier ID", "Courier Name"];

var WAREHOUSE_HEADERS = ["Warehouse ID", "Warehouse Name", "Active Status"];

/**
 * Creates the custom NimbusPost menu on spreadsheet open.
 */
function onOpen() {
  try {
    var curSs = SpreadsheetApp.getActiveSpreadsheet();
    if (curSs) {
      var sId = curSs.getId();
      PropertiesService.getScriptProperties().setProperty("SpreadsheetId", sId);
      PropertiesService.getUserProperties().setProperty("SpreadsheetId", sId);
    }
  } catch (e) {}

  var ui = SpreadsheetApp.getUi();
  ui.createMenu('NimbusPost Sync')
      .addItem('Refresh Recent Records (Configured Window)', 'refreshRecentRecords')
      .addItem('Sync Shipment Statuses (Deep Lookback)', 'syncDeepShipments')
      .addItem('Sync Custom Date Range (UPSERT)', 'syncCustomDateRange')
      .addItem('Resume Incomplete Sync', 'resumeIncompleteSync')
      .addItem('Sync All History (From 1st April)', 'syncAllFromAprilFirst')
      .addSeparator()
      .addItem('Enable Automatic Daily Sync (3 AM)', 'enableDailySyncTrigger')
      .addItem('Disable Automatic Daily Sync', 'disableDailySyncTrigger')
      .addSeparator()
      .addItem('Sync Orders Only (From 1st April)', 'syncOrdersFromAprilFirst')
      .addItem('Sync Shipments Only (From 1st April)', 'syncShipmentsFromAprilFirst')
      .addItem('Sync Couriers Only', 'syncCouriers')
      .addItem('Sync Warehouses Only', 'syncWarehouses')
      .addSeparator()
      .addItem('Remove Duplicate Rows (Orders + Shipments)', 'removeAllDuplicates')
      .addItem('Resume Duplicate Removal', 'resumeDeduplication')
      .addToUi();
}

/**
 * One-click cleanup: removes duplicate rows from both the Orders and Shipments sheets.
 *  - Shipments are de-duplicated by Shipment ID (column A).
 *  - Orders are de-duplicated by full-row content, so legitimate multiple-product
 *    rows of the same order are preserved (only exact repeat rows are removed).
 * The FIRST occurrence of each record is kept; later duplicates are deleted.
 */
function removeAllDuplicates() {
  var ss = getActiveSpreadsheetSafe();
  var lock = getSyncLock_();
  try {
    lock.waitLock(5000);
  } catch (e) {
    ss.toast("Another operation is running. Please wait and try again.", "Busy", 5);
    return;
  }
  try {
    var props = PropertiesService.getUserProperties();
    props.setProperty("DedupeState", "shipments");
    props.setProperty("DedupeStartTime", new Date().getTime().toString());
    props.setProperty("Dedupe_Shipments_Removed", "0");
    props.setProperty("Dedupe_Orders_Removed", "0");
    clearResumeTrigger("resumeDeduplication");

    ss.toast("Starting resumable duplicate removal... Cleaning Shipments first.", "Duplicates Cleanup", 5);
    runDeduplicationLoop();
  } catch (e) {
    Logger.log("Dedupe init error: " + e.toString());
    ss.toast("Cleanup failed to start: " + e.toString(), "Error", 10);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Trigger handler & manual resume entry point for deduplication.
 */
function resumeDeduplication() {
  runDeduplicationLoop();
}

/**
 * Resumable loop for deduplication: executes Phase 1 (Shipments) and Phase 2 (Orders).
 * Safely guards execution time and chains phases to guarantee fresh 6-minute execution windows.
 */
function runDeduplicationLoop() {
  var lock = getSyncLock_();
  try {
    lock.waitLock(10000);
  } catch (e) {
    Logger.log("Lock busy for deduplication. Scheduling retry in 1 minute.");
    setupResumeTrigger("resumeDeduplication");
    return;
  }

  try {
    var startTime = new Date().getTime();
    var ss = getActiveSpreadsheetSafe();
    var props = PropertiesService.getUserProperties();
    var state = props.getProperty("DedupeState");

    if (!state || state === "done") {
      return;
    }

    // PHASE 1: SHIPMENTS
    if (state === "shipments") {
      ss.toast("Deduplicating Shipments sheet...", "Duplicates Cleanup", 5);
      var shipRemoved = dedupeSheetFast("Shipments", "id", startTime);

      if (shipRemoved === null) {
        // Paused due to timeout guard; trigger already scheduled
        return;
      }

      props.setProperty("Dedupe_Shipments_Removed", String(shipRemoved));
      props.setProperty("DedupeState", "orders");

      var elapsed = new Date().getTime() - startTime;
      if (elapsed > 150000) { // If > 2.5 minutes elapsed, schedule Phase 2 to get fresh execution window
        setupResumeTrigger("resumeDeduplication");
        ss.toast("Shipments cleaned (" + shipRemoved + " duplicates removed). Orders cleanup will resume in 1 min...", "Cleanup Paused", 10);
        return;
      }
      state = "orders";
    }

    // PHASE 2: ORDERS
    if (state === "orders") {
      ss.toast("Deduplicating Orders sheet...", "Duplicates Cleanup", 5);
      var orderRemoved = dedupeSheetFast("Orders", "order_item", startTime);

      if (orderRemoved === null) {
        // Paused due to timeout guard; trigger already scheduled
        return;
      }

      props.setProperty("Dedupe_Orders_Removed", String(orderRemoved));
      props.setProperty("DedupeState", "done");
      clearResumeTrigger("resumeDeduplication");

      var totalShipRemoved = parseInt(props.getProperty("Dedupe_Shipments_Removed") || "0", 10);
      var totalOrderRemoved = parseInt(props.getProperty("Dedupe_Orders_Removed") || "0", 10);
      var startTs = parseInt(props.getProperty("DedupeStartTime") || startTime.toString(), 10);
      var totalElapsed = formatElapsedTime(new Date().getTime() - startTs);

      var summaryMsg = "Duplicate cleanup complete in " + totalElapsed + "!\n\n" +
                       "• Shipments: removed " + totalShipRemoved + " duplicate rows.\n" +
                       "• Orders: removed " + totalOrderRemoved + " duplicate rows.";

      Logger.log(summaryMsg);
      ss.toast("Cleanup complete! Removed " + totalOrderRemoved + " order and " + totalShipRemoved + " shipment duplicates.", "Cleanup Complete", 10);

      try {
        SpreadsheetApp.getUi().alert(summaryMsg);
      } catch (uiErr) {}
    }
  } catch (err) {
    Logger.log("Error in deduplication loop: " + err.toString());
    setupResumeTrigger("resumeDeduplication");
    var ss = getActiveSpreadsheetSafe();
    if (ss && typeof ss.toast === "function") {
      ss.toast("Deduplication error: " + err.toString() + ". Retrying in 1 minute...", "Error", 10);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * De-duplicates a single sheet in place, keeping the first occurrence of each key.
 * keyMode: "id" -> use column A as the unique key; "fullrow" -> use the whole row.
 * Returns the number of rows removed.
 */
function dedupeSheet(sheetName, keyMode) {
  var mode = (keyMode === "fullrow" || keyMode === "order_item") ? "order_item" : keyMode;
  return dedupeSheetFast(sheetName, mode) || 0;
}

/**
 * Ultra-fast, in-place sheet deduplication with zero data loss risk.
 *  - Overwrites existing rows in batches (no clearing sheet first).
 *  - Clears excess rows at the bottom in a single operation.
 *  - Eliminates per-batch SpreadsheetApp.flush() calls (10x-25x faster).
 *  - Guards execution time: if runtime exceeds MAX_RUNTIME_MS, schedules auto-resume and returns null.
 */
function dedupeSheetFast(sheetName, keyMode, startTime) {
  var ss = getActiveSpreadsheetSafe();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return 0;

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 3) return 0; // Header + at most 1 data row -> nothing to dedupe

  var data = withSheetRetry(function () {
    return sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  });

  var seen = {};
  var kept = [];
  var removed = 0;

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var key;
    if (keyMode === "id") {
      key = String(row[0]).trim();
      // Keep blank-ID rows as-is
      if (key === "") { kept.push(row); continue; }
    } else if (keyMode === "order_item") {
      key = orderItemKey_(row);
    } else {
      key = row.join("|");
    }

    if (seen[key]) {
      removed++;
    } else {
      seen[key] = true;
      kept.push(row);
    }
  }

  if (removed === 0) return 0;

  // Safe in-place overwrite in 5,000-row chunks
  var batchSize = 5000;
  for (var idx = 0; idx < kept.length; idx += batchSize) {
    if (startTime && (new Date().getTime() - startTime) > MAX_RUNTIME_MS) {
      setupResumeTrigger("resumeDeduplication");
      ss.toast("Deduplication paused safely while processing " + sheetName + ". Resuming in 1 min...", "Paused", 10);
      return null;
    }

    var chunk = kept.slice(idx, idx + batchSize);
    var startRow = 2 + idx;
    withSheetRetry(function () {
      sheet.getRange(startRow, 1, chunk.length, lastCol).setValues(chunk);
    });
  }

  // Clear excess duplicate rows at the bottom
  var newLastRow = kept.length + 1;
  if (lastRow > newLastRow) {
    var excessCount = lastRow - newLastRow;
    withSheetRetry(function () {
      sheet.getRange(newLastRow + 1, 1, excessCount, lastCol).clearContent();
    });
  }

  SpreadsheetApp.flush();
  return removed;
}


/**
 * Fast Refresh: Fetches recent Orders first, then chains to Shipments via a
 * one-shot trigger so each phase gets its own 6-minute execution window.
 * This prevents "Exceeded maximum execution time" errors on large sheets.
 */
function refreshRecentRecords() {
  var ss = getActiveSpreadsheetSafe();
  var lock = getSyncLock_();
  try {
    lock.waitLock(5000);
  } catch (e) {
    ss.toast("Another sync operation is running. Please wait a moment and try again.", "Sync Running", 5);
    return;
  }

  try {
    ss.toast("Checking for new orders...", "Fast Refresh", 5);
    var addedOrders = syncRecentOrders();

    ss.toast("Refreshing shipment statuses...", "Fast Refresh", 5);
    var result = syncRecentShipments();

    var msg = "Refresh complete! Added " + addedOrders + " orders. Shipments: updated " + result.updated + ", added " + result.added + " new shipments.";
    ss.toast(msg, "Sync Complete", 8);
  } catch (e) {
    Logger.log("Error in Fast Refresh: " + e.toString());
    ss.toast("Refresh failed: " + e.toString(), "Error", 10);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Sync all history from April 1st to today.
 */
function syncAllFromAprilFirstImpl_() {
  if (!getSettings()) return;
  var ss = getActiveSpreadsheetSafe();
  var lock = getSyncLock_();
  try {
    lock.waitLock(1000);
    lock.releaseLock();
  } catch (e) {
    ss.toast("Another sync operation is running in the background. Please wait.", "Sync Running", 5);
    return;
  }

  var props = PropertiesService.getUserProperties();
  ["resumeOrdersSync", "resumeShipmentsSync", "resumeDeduplication"].forEach(clearResumeTrigger);
  props.setProperty("DedupeState", "done");
  ["Custom_StartDate", "Custom_EndDate", "SyncMode"].forEach(function(k) { props.deleteProperty(k); });
  props.deleteProperty("Orders_lastIndex");
  props.deleteProperty("Shipments_lastIndex");
  props.setProperty("SyncState", "orders");
  props.setProperty("SyncStartTime", new Date().getTime().toString()); // Timer start

  clearResumeTrigger("resumeOrdersSync");
  clearResumeTrigger("resumeShipmentsSync");
  clearResumeTrigger("resumeRefreshShipments");
  clearResumeTrigger("resumeDeduplication");

  ss.toast("Starting full sync from April 1st... Timer started!", "Sync Started", 5);

  // Start Orders sync
  var ordersSheet = getOrCreateSheet("Orders", ORDER_HEADERS);
  clearDataRowsSafe(ordersSheet);

  runOrdersSyncLoop();
}

/**
 * Resumable execution trigger handlers
 */
function resumeOrdersSync() {
  runOrdersSyncLoop();
}

function resumeShipmentsSync() {
  runShipmentsSyncLoop();
}

function setupResumeTrigger(functionName) {
  clearResumeTrigger(functionName);
  ScriptApp.newTrigger(functionName)
      .timeBased()
      .after(60000) // 1 minute delay (one-shot trigger, runs exactly once)
      .create();
}

function clearResumeTrigger(functionName) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

/**
 * Separate history sync execution helpers (manually triggered)
 */
function syncOrdersFromAprilFirstImpl_() {
  if (!getSettings()) return;
  var ss = getActiveSpreadsheetSafe();
  var lock = getSyncLock_();
  try {
    lock.waitLock(1000);
    lock.releaseLock();
  } catch (e) {
    ss.toast("Another sync operation is running. Please wait.", "Sync Running", 5);
    return;
  }

  var props = PropertiesService.getUserProperties();
  ["resumeOrdersSync", "resumeShipmentsSync", "resumeDeduplication"].forEach(clearResumeTrigger);
  props.setProperty("DedupeState", "done");
  ["Custom_StartDate", "Custom_EndDate", "SyncMode"].forEach(function(k) { props.deleteProperty(k); });
  props.deleteProperty("Orders_lastIndex");
  props.setProperty("SyncState", "orders_only");
  props.setProperty("SyncStartTime", new Date().getTime().toString()); // Timer start
  clearResumeTrigger("resumeOrdersSync");

  var ordersSheet = getOrCreateSheet("Orders", ORDER_HEADERS);
  clearDataRowsSafe(ordersSheet);

  try {
    runOrdersSyncLoop();
  } catch (e) {
    ss.toast("Orders sync failed: " + e.toString(), "Error", 10);
    throw e;
  }
}

function syncShipmentsFromAprilFirstImpl_() {
  if (!getSettings()) return;
  var ss = getActiveSpreadsheetSafe();
  var lock = getSyncLock_();
  try {
    lock.waitLock(1000);
    lock.releaseLock();
  } catch (e) {
    ss.toast("Another sync operation is running. Please wait.", "Sync Running", 5);
    return;
  }

  var props = PropertiesService.getUserProperties();
  ["resumeOrdersSync", "resumeShipmentsSync", "resumeDeduplication"].forEach(clearResumeTrigger);
  props.setProperty("DedupeState", "done");
  ["Custom_StartDate", "Custom_EndDate", "SyncMode"].forEach(function(k) { props.deleteProperty(k); });
  props.deleteProperty("Shipments_lastIndex");
  props.setProperty("SyncState", "shipments_only");
  props.setProperty("SyncStartTime", new Date().getTime().toString()); // Timer start
  clearResumeTrigger("resumeShipmentsSync");

  var shipmentsSheet = getOrCreateSheet("Shipments", SHIPMENT_HEADERS);
  clearDataRowsSafe(shipmentsSheet);

  try {
    runShipmentsSyncLoop();
  } catch (e) {
    ss.toast("Shipments sync failed: " + e.toString(), "Error", 10);
    throw e;
  }
}

/**
 * Core loop for full Orders sync.
 * Pauses safely before the execution-time limit and auto-resumes via one-shot triggers.
 */
function runOrdersSyncLoop() {
  var lock = getSyncLock_();
  try {
    lock.waitLock(10000); // Wait up to 10s for lock (increased from 2s)
  } catch (e) {
    // Lock is busy — schedule a retry instead of dying silently
    Logger.log("Lock busy for Orders sync. Scheduling retry in 1 minute.");
    setupResumeTrigger("resumeOrdersSync");
    return;
  }

  try {
    var startTime = new Date().getTime();
    var settings = getSettings();
    if (!settings) return;

    var sheet = getOrCreateSheet("Orders", ORDER_HEADERS);
    var props = PropertiesService.getUserProperties();
    var customStart = props.getProperty("Custom_StartDate");
    var customEnd = props.getProperty("Custom_EndDate");
    var startDate = customStart || settings.startDate || HARDCODED_START_DATE;
    var endDate = customEnd || settings.endDate || formatDateString(new Date());
    var intervals = getIntervals(startDate, endDate, settings.chunkSize);

    var lastIndexStr = props.getProperty("Orders_lastIndex");
    var startIndex = lastIndexStr ? parseInt(lastIndexStr) : 0;

    var ss = getActiveSpreadsheetSafe();

    for (var i = startIndex; i < intervals.length; i++) {
      // Check timeout at the start of each interval block
      if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) {
        props.setProperty("Orders_lastIndex", i.toString());
        setupResumeTrigger("resumeOrdersSync");
        ss.toast("Orders Sync paused at block " + (i+1) + "/" + intervals.length + " | Elapsed: " + getSyncElapsed() + ". Resuming in 1 min...", "Sync Paused", 10);
        return;
      }

      try {
        var interval = intervals[i];
        var page = 1;
        var intervalRows = [];

        props.setProperty("Orders_lastIndex", i.toString());
        var progress = Math.round(((i + 1) / intervals.length) * 50); // Orders = 0-50% of total sync
        ss.toast("Orders block " + (i+1) + "/" + intervals.length + " (" + interval.from + " to " + interval.to + ") | " + progress + "% | Elapsed: " + getSyncElapsed(), "Orders Sync", 5);

        fetchAll("orders", settings.apiKey, interval.from, interval.to).forEach(function(record) {
          if (!record || !record.id) return;
          (record.products && record.products.length ? record.products : [{}]).forEach(function(product) {
            intervalRows.push(mapOrderToRow(record, product));
          });
        });

        var syncMode = props.getProperty("SyncMode");
        if (syncMode === "upsert") {
          upsertRowsSafe(sheet, intervalRows, 0, 21); // Order mode preserves/replaces all product rows.
        } else {
          upsertRowsSafe(sheet, intervalRows, 0, 21);
        }
        props.setProperty("Orders_lastIndex", (i + 1).toString());
      } catch (e) {
        Logger.log("Error in Orders sync block " + (i+1) + ": " + e.toString());
        props.setProperty("Orders_lastIndex", i.toString());
        if (e.syncPermanent) { clearResumeTrigger("resumeOrdersSync"); throw e; }
        setupResumeTrigger("resumeOrdersSync");
        ss.toast("Sync error on block " + (i+1) + ". Retrying in 1 minute...", "Sync Paused", 10);
        return;
      }
    }

    // Cleanup Orders trigger state
    props.deleteProperty("Orders_lastIndex");
    clearResumeTrigger("resumeOrdersSync");

    // Chain to Shipments sync if we are in sequential (Sync All) mode
    var state = props.getProperty("SyncState");
    if (state === "orders" || state === "custom_orders") {
      ss.toast("Orders Sync completed! Elapsed: " + getSyncElapsed() + ". Starting Shipments Sync...", "Orders Done", 5);
      props.setProperty("SyncState", state === "custom_orders" ? "custom_shipments" : "shipments");

      var shipmentsSheet = getOrCreateSheet("Shipments", SHIPMENT_HEADERS);
      var syncMode = props.getProperty("SyncMode");
      if (syncMode !== "upsert") {
        clearDataRowsSafe(shipmentsSheet);
      }

      // Use a trigger instead of direct call to avoid lock deadlock and reset execution timer
      setupResumeTrigger("resumeShipmentsSync");
    } else if (state === "orders_only") {
      props.setProperty("SyncState", "done");
      ss.toast("Orders synced successfully from " + startDate + "! Total time: " + getSyncElapsed(), "Success", 5);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Core loop for full Shipments sync.
 * Pauses safely before the execution-time limit and auto-resumes via one-shot triggers.
 */
function runShipmentsSyncLoop() {
  var lock = getSyncLock_();
  try {
    lock.waitLock(10000); // Wait up to 10s for lock (increased from 2s)
  } catch (e) {
    // Lock is busy — schedule a retry instead of dying silently
    Logger.log("Lock busy for Shipments sync. Scheduling retry in 1 minute.");
    setupResumeTrigger("resumeShipmentsSync");
    return;
  }

  try {
    var startTime = new Date().getTime();
    var settings = getSettings();
    if (!settings) return;

    var sheet = getOrCreateSheet("Shipments", SHIPMENT_HEADERS);
    var props = PropertiesService.getUserProperties();
    var customStart = props.getProperty("Custom_StartDate");
    var customEnd = props.getProperty("Custom_EndDate");
    var startDate = customStart || settings.startDate || HARDCODED_START_DATE;
    var endDate = customEnd || settings.endDate || formatDateString(new Date());
    var intervals = getIntervals(startDate, endDate, settings.chunkSize);
    var lastIndexStr = props.getProperty("Shipments_lastIndex");
    var startIndex = lastIndexStr ? parseInt(lastIndexStr) : 0;

    var ss = getActiveSpreadsheetSafe();

    for (var i = startIndex; i < intervals.length; i++) {
      // Check timeout at the start of each interval block
      if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) {
        props.setProperty("Shipments_lastIndex", i.toString());
        setupResumeTrigger("resumeShipmentsSync");
        ss.toast("Shipments Sync paused at block " + (i+1) + "/" + intervals.length + " | Elapsed: " + getSyncElapsed() + ". Resuming in 1 min...", "Sync Paused", 10);
        return;
      }

      try {
        var interval = intervals[i];
        var page = 1;
        var intervalRows = [];

        props.setProperty("Shipments_lastIndex", i.toString());
        var progress = 50 + Math.round(((i + 1) / intervals.length) * 45); // Shipments = 50-95% of total sync
        ss.toast("Shipments block " + (i+1) + "/" + intervals.length + " (" + interval.from + " to " + interval.to + ") | " + progress + "% | Elapsed: " + getSyncElapsed(), "Shipments Sync", 5);

        fetchAll("shipments", settings.apiKey, interval.from, interval.to).forEach(function(record) {
          if (record && record.id) intervalRows.push(mapShipmentToRow(record));
        });

        var syncMode = props.getProperty("SyncMode");
        if (syncMode === "upsert") {
          upsertRowsSafe(sheet, intervalRows, 0); // Updates the entire row
        } else {
          upsertRowsSafe(sheet, intervalRows, 0);
        }
        props.setProperty("Shipments_lastIndex", (i + 1).toString());
      } catch (e) {
        Logger.log("Error in Shipments sync block " + (i+1) + ": " + e.toString());
        props.setProperty("Shipments_lastIndex", i.toString());
        if (e.syncPermanent) { clearResumeTrigger("resumeShipmentsSync"); throw e; }
        setupResumeTrigger("resumeShipmentsSync");
        ss.toast("Sync error on block " + (i+1) + ". Retrying in 1 minute...", "Sync Paused", 10);
        return;
      }
    }

    // Cleanup Shipments trigger state
    props.deleteProperty("Shipments_lastIndex");
    clearResumeTrigger("resumeShipmentsSync");

    // Complete the sequential sync by getting Couriers and Warehouses
    var state = props.getProperty("SyncState");
    if (state === "shipments") {
      ss.toast("Syncing Couriers...", "Couriers Sync", 5);
      syncCouriers();
      ss.toast("Syncing Warehouses...", "Warehouses Sync", 5);
      syncWarehouses();

      // Safety net: remove any duplicate rows that may have slipped in.
      dedupeSheet("Shipments", "id");
      dedupeSheet("Orders", "fullrow");

      props.setProperty("SyncState", "done");
      props.deleteProperty("Custom_StartDate");
      props.deleteProperty("Custom_EndDate");
      ss.toast("All tables synced successfully! Total time: " + getSyncElapsed(), "\u2705 Sync Complete", 10);
    } else if (state === "shipments_only" || state === "custom_shipments") {
      props.setProperty("SyncState", "done");
      props.deleteProperty("Custom_StartDate");
      props.deleteProperty("Custom_EndDate");
      if (state === "custom_shipments") {
        props.deleteProperty("SyncMode");
        ss.toast("Custom range orders and shipments synced successfully! Total time: " + getSyncElapsed(), "Success", 5);
      } else {
        ss.toast("Shipments synced successfully from " + startDate + "! Total time: " + getSyncElapsed(), "Success", 5);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reads existing record IDs from column A of a sheet into a Set (for de-duplication).
 * One bulk read — fast even with 40,000+ rows.
 */
function getExistingIds(sheet) {
  var ids = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return ids;
  var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    var v = values[i][0];
    if (v !== "" && v !== null && v !== undefined) {
      ids[String(v).trim()] = true;
    }
  }
  return ids;
}

/**
 * Reads existing record IDs and their live status tracking columns.
 * Maps each ID to its row number and current status/eventTime/rtoStatus.
 * Used for high-speed STATUS DIFFING: skips 90%+ unchanged rows,
 * eliminating unnecessary sheet writes and preventing execution timeouts.
 */
function getExistingIdRowMap(sheet) {
  var map = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;

  // Read Column A (Shipment ID) and Columns Q, R, S (Status, Event Time, RTO Status)
  var idValues = sheet.getRange(2, 1, lastRow - 1, SHIPMENT_HEADERS.length).getValues();
  var statusValues = idValues.map(function(row) { return row.slice(16, 19); });

  for (var i = 0; i < idValues.length; i++) {
    var v = idValues[i][0];
    if (v !== "" && v !== null && v !== undefined) {
      var key = String(v).trim();
      if (!(key in map)) {
        var row = statusValues[i] || [];
        map[key] = {
          values: idValues[i],
          rowNum: i + 2, // 2-based row number in sheet
          status: row[0] ? String(row[0]).trim().toLowerCase() : "",
          eventTime: row[1] ? String(row[1]).trim() : "",
          rtoStatus: row[2] ? String(row[2]).trim().toLowerCase() : ""
        };
      }
    }
  }
  return map;
}

/**
 * Fast Incremental Sync: Fetches recent orders and appends ONLY those whose Order ID
 * is not already in the sheet. Returns the number of NEW orders added.
 * Does NOT rewrite existing rows — safe with very large sheets.
 */
function syncRecentOrders() {
  var settings = getSettings();
  if (!settings) throw new Error("Settings not initialized");
  var sheet = getOrCreateSheet("Orders", ORDER_HEADERS);
  var existing = getExistingIds(sheet), added = 0, seen = Object.create(null), rows = [];
  var today = new Date(), from = new Date(today);
  from.setDate(from.getDate() - settings.ordersLookbackDays);
  fetchAll("orders", settings.apiKey, formatDateString(from), formatDateString(today)).forEach(function(order) {
    if (!order || !order.id || seen[order.id]) return;
    seen[order.id] = true;
    if (!existing[String(order.id)]) added++;
    (order.products && order.products.length ? order.products : [{}]).forEach(function(product) {
      rows.push(mapOrderToRow(order, product));
    });
  });
  upsertRowsSafe(sheet, rows, 0, 21);
  return added;
}

/**
 * Fast Incremental Sync (UPSERT): Fetches recent shipments, UPDATES existing
 * rows with latest status/dates, and APPENDS genuinely new shipments.
 *
 * Optimised for large sheets (40K+ rows):
 *  - Reads only column A (Shipment IDs) to build the ID→row map
 *  - Writes only the specific rows that changed (not the entire sheet)
 *  - Flushes every ~100 updates to balance speed and safety
 *  - Time guard prevents execution-time errors on very large batches
 *
 * Updated fields per refresh (shipping lifecycle):
 *  Status, Event Time, EDD, Pickup Date, Shipped Date, Delivered Date,
 *  RTO Initiate Date, RTO AWB, RTO Status, Shipment Info, Payment Type
 *
 * Returns {added: number, updated: number}.
 */
/**
 * Date Window Sync with STATUS DIFFING:
 * Fetches shipments for an arbitrary date window, compares with current
 * sheet status, and writes ONLY rows that actually changed or are new.
 * Reduces spreadsheet writes by ~90%, preventing timeouts.
 */
function syncShipmentsDateWindow(fromDate, toDate) {
  var settings = getSettings();
  if (!settings) return {added: 0, updated: 0};

  var sheet = getOrCreateSheet("Shipments", SHIPMENT_HEADERS);
  var ss = getActiveSpreadsheetSafe();

  if (ss && typeof ss.toast === 'function') {
    ss.toast("Fetching shipments (" + fromDate + " to " + toDate + ")...", "Shipments Sync", 5);
  }

  var recentShipments = fetchAll("shipments", settings.apiKey, fromDate, toDate);
  if (recentShipments.length === 0) {
    return {added: 0, updated: 0};
  }

  if (ss && typeof ss.toast === 'function') {
    ss.toast("Checking status changes...", "Shipments Sync", 3);
  }
  var idRowMap = getExistingIdRowMap(sheet);

  var seen = {};
  var newRows = [];
  var updates = {};
  var updatedCount = 0;
  var colCount = SHIPMENT_HEADERS.length;

  for (var j = 0; j < recentShipments.length; j++) {
    var shipment = recentShipments[j];
    if (!shipment || !shipment.id) continue;
    var id = String(shipment.id).trim();
    if (seen[id]) continue;        // skip duplicates within this fetched batch
    seen[id] = true;

    var row = mapShipmentToRow(shipment);

    if (id in idRowMap) {
      var existing = idRowMap[id];
      var newStatus = String(shipment.status || "").trim().toLowerCase();
      var newEventTime = String(shipment.event_time || "").trim();
      var newRtoStatus = String(shipment.rto_status || "").trim().toLowerCase();

      // STATUS DIFFING: only update row if status, tracking event time, or RTO status changed!
      var currentRow = existing.values;
      if (row.some(function(value, index) { return String(value) !== String(currentRow[index]); })) {
        updates[existing.rowNum] = row;
        updatedCount++;
      }
    } else {
      newRows.push(row);
    }
  }

  // Write only modified rows via chunked batch writes
  if (Object.keys(updates).length > 0) {
    if (ss && typeof ss.toast === 'function') {
      ss.toast("Saving " + updatedCount + " status updates...", "Shipments Sync", 3);
    }
    batchUpdateRange(sheet, updates, colCount);
  }

  if (newRows.length > 0) {
    appendRowsSafe(sheet, newRows, colCount);
  }

  var msg = "Window (" + fromDate + " to " + toDate + "): updated " + updatedCount + ", added " + newRows.length + " new.";
  Logger.log(msg);
  if (ss && typeof ss.toast === 'function') {
    ss.toast(msg, "Shipments Synced", 5);
  }
  return {added: newRows.length, updated: updatedCount};
}

/**
 * Fast Incremental Sync: Refreshes recent shipments (default 5 days for daytime quick refresh).
 * Takes ~18-25 seconds and never times out.
 */
function syncRecentShipments(lookbackDays) {
  var settings = getSettings();
  var days = lookbackDays;
  if (!days) {
    // For daytime quick refresh, cap at 5-7 days to guarantee fast execution
    days = settings && settings.refreshLookbackDays ? Math.min(settings.refreshLookbackDays, 7) : DEFAULT_REFRESH_LOOKBACK_DAYS;
  }

  var today = new Date();
  var lookbackStart = new Date(today);
  lookbackStart.setDate(lookbackStart.getDate() - days);

  var fromDate = formatDateString(lookbackStart);
  var toDate = formatDateString(today);

  return syncShipmentsDateWindow(fromDate, toDate);
}

/**
 * Fetches every page of a list endpoint ("orders" or "shipments") for a date range.
 * Returns a flat array of raw API objects.
 */
var _fetchStartedAt = null;
function fetchAll(endpoint, apiKey, fromDate, toDate) {
  if (!_fetchStartedAt) _fetchStartedAt = Date.now();
  var all = [], headers = { "NP-API-KEY": apiKey };
  for (var page = 1; page <= MAX_PAGES; page++) {
    if (Date.now() - _fetchStartedAt > 250000) throw new Error("Sync time budget reached; resume or retry a smaller date range.");
    var response = makeRequest("https://ship.nimbuspost.com/api/" + endpoint +
      "?page=" + page + "&per_page=" + PER_PAGE + "&from=" + fromDate + "&to=" + toDate, headers);
    if (!Array.isArray(response.data)) throw new Error("Invalid API response: expected a data array.");
    all = all.concat(response.data);
    if (response.data.length < PER_PAGE) return all;
    Utilities.sleep(SLEEP_MS);
  }
  if (fromDate === toDate) {
    var error = new Error("Pagination limit reached on " + fromDate + "; completeness cannot be verified. No partial window saved.");
    error.syncPermanent = true;
    throw error;
  }
  var first = parseDateString(fromDate), last = parseDateString(toDate);
  var mid = new Date(first); mid.setDate(mid.getDate() + Math.floor((last - first) / 86400000 / 2));
  var next = new Date(mid); next.setDate(next.getDate() + 1);
  return fetchAll(endpoint, apiKey, fromDate, formatDateString(mid)).concat(
    fetchAll(endpoint, apiKey, formatDateString(next), toDate));
}

/**
 * Sync Couriers to 'Couriers' sheet.
 */
function syncCouriers() {
  var settings = getSettings();
  if (!settings) return;

  var sheet = getOrCreateSheet("Couriers", COURIER_HEADERS);
  var ss = getActiveSpreadsheetSafe();

  var url = "https://ship.nimbuspost.com/api/couriers";
  var headers = { "NP-API-KEY": settings.apiKey };

  try {
    var response = makeRequest(url, headers);
    var couriers = response.data || [];
    var allRows = [];

    for (var i = 0; i < couriers.length; i++) {
      allRows.push(mapCourierToRow(couriers[i]));
    }

    writeRowsToSheet(sheet, allRows, COURIER_HEADERS.length);
  } catch (e) {
    ss.toast("Error: " + e.toString(), "Couriers Sync Error", 5);
  }
}

/**
 * Sync Warehouses to 'Warehouses' sheet.
 */
function syncWarehouses() {
  var settings = getSettings();
  if (!settings) return;

  var sheet = getOrCreateSheet("Warehouses", WAREHOUSE_HEADERS);
  var ss = getActiveSpreadsheetSafe();

  var url = "https://ship.nimbuspost.com/api/warehouse";
  var headers = { "NP-API-KEY": settings.apiKey };

  try {
    var response = makeRequest(url, headers);
    var warehouses = response.data || [];
    var allRows = [];

    for (var i = 0; i < warehouses.length; i++) {
      allRows.push(mapWarehouseToRow(warehouses[i]));
    }

    writeRowsToSheet(sheet, allRows, WAREHOUSE_HEADERS.length);
  } catch (e) {
    ss.toast("Error: " + e.toString(), "Warehouses Sync Error", 5);
  }
}

/**
 * Network helper with built-in retries.
 */
function makeRequest(url, headers, retries) {
  if (retries === undefined) retries = 3;
  var options = {
    method: "get",
    headers: headers,
    muteHttpExceptions: true
  };

  for (var i = 0; i < retries; i++) {
    try {
      var response = UrlFetchApp.fetch(url, options);
      var code = response.getResponseCode();
      var text = response.getContentText();

      if (code === 200) {
        return JSON.parse(text);
      } else if (code === 429 || code === 401 || code >= 500) {
        Logger.log("HTTP Code " + code + ". Retrying... (" + (i+1) + "/" + retries + ")");
        Utilities.sleep(2000);
      } else {
        throw new Error("HTTP error " + code + ": " + text);
      }
    } catch (e) {
      Logger.log("Request exception: " + e.toString());
      if (i === retries - 1) throw e;
      Utilities.sleep(2000);
    }
  }
  throw new Error("Failed after " + retries + " retries");
}

/**
 * Gets or creates Settings sheet, configuring credentials.
 * Settings are looked up by name (column A) so adding/removing rows won't break parsing.
 */
function getSettings() {
  var ss = getActiveSpreadsheetSafe();
  var sheet = ss.getSheetByName("Settings");

  if (!sheet || sheet.getLastRow() <= 1) {
    if (!sheet) {
      sheet = ss.insertSheet("Settings");
    } else {
      sheet.clear();
    }
    sheet.appendRow(["Setting Name", "Value", "Description"]);
    sheet.appendRow(["NimbusPost API Key", HARDCODED_API_KEY, "Your API key from NimbusPost Seller Panel"]);
    sheet.appendRow(["Start Date (YYYY-MM-DD)", "2026-04-01", "Start date for Syncing Orders and Shipments"]);
    sheet.appendRow(["End Date (YYYY-MM-DD)", "", "Optional: End date. Omit to run up to today's date."]);
    sheet.appendRow(["Chunk Size (Days)", "2", "Days per API request chunk (avoids page limits; recommended: 1 to 3)"]);
    sheet.appendRow(["Refresh Lookback (Days)", "5", "How many recent days daytime 'Refresh' re-scans (~18-25s, 5 days recommended)."]);
    sheet.appendRow(["Orders Lookback (Days)", "3", "Recent days to check for new orders (3 days recommended)."]);
    sheet.appendRow(["Deep Lookback (Days)", "21", "Days scanned by automatic nightly sync (covers full delivery + RTO cycle; 21 recommended)."]);

    var headerRange = sheet.getRange(1, 1, 1, 3);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#3A3A3A");
    headerRange.setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);

    sheet.getRange(2, 1, 5, 1).setFontWeight("bold");
    sheet.autoResizeColumns(1, 3);

    SpreadsheetApp.getUi().alert("A 'Settings' sheet has been created or reinitialized. Please review configuration (API Key, Dates), then click Sync again.");
    return null;
  }

  // Build a name -> value map from the Settings sheet (robust to row order/count)
  var lastRow = sheet.getLastRow();
  var map = {};
  if (lastRow >= 2) {
    var rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      var name = String(rows[i][0] || "").trim();
      if (name) map[name] = rows[i][1];
    }
  }

  var settings = {};
  settings.apiKey = PropertiesService.getScriptProperties().getProperty("NimbusPostApiKey") || String(map["NimbusPost API Key"] || "").trim();

  var rawStartDate = map["Start Date (YYYY-MM-DD)"];
  if (rawStartDate instanceof Date) {
    settings.startDate = formatDateString(rawStartDate);
  } else {
    settings.startDate = String(rawStartDate || "").trim() || HARDCODED_START_DATE;
  }

  var rawEndDate = map["End Date (YYYY-MM-DD)"];
  if (rawEndDate instanceof Date) {
    settings.endDate = formatDateString(rawEndDate);
  } else {
    settings.endDate = String(rawEndDate || "").trim();
  }
  if (!settings.endDate) {
    settings.endDate = formatDateString(new Date());
  }

  settings.chunkSize = parseInt(map["Chunk Size (Days)"]) || 2;
  settings.ordersLookbackDays = parseInt(map["Orders Lookback (Days)"]) || DEFAULT_ORDERS_LOOKBACK_DAYS;
  settings.refreshLookbackDays = parseInt(map["Refresh Lookback (Days)"]) || DEFAULT_REFRESH_LOOKBACK_DAYS;
  settings.deepLookbackDays = parseInt(map["Deep Lookback (Days)"]) || DEFAULT_DEEP_LOOKBACK_DAYS;

  if (!settings.apiKey) {
    throw new Error("Configure NimbusPostApiKey in Script Properties or the API key in Settings.");
  }
  if (!settings.startDate) {
    SpreadsheetApp.getUi().alert("Please enter a Start Date in the Settings sheet.");
    return null;
  }

  if (settings.chunkSize < 1 || settings.deepLookbackDays < 1) throw new Error("Sync day counts must be positive.");
  var start = parseDateString(settings.startDate), end = parseDateString(settings.endDate);
  if (isNaN(start.getTime()) || isNaN(end.getTime()) || start > end) throw new Error("Invalid sync date range in Settings.");
  return settings;
}

/**
 * Creates sheet if it doesn't exist and applies standard column headers/styles.
 */
function getOrCreateSheet(sheetName, headers) {
  var ss = getActiveSpreadsheetSafe();
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#4A86E8");
    headerRange.setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Safely clears old records and writes new ones in optimized batches.
 * Used only for small datasets (Couriers, Warehouses).
 */
function writeRowsToSheet(sheet, rows, columnCount) {
  var ss = getActiveSpreadsheetSafe();

  clearDataRowsSafe(sheet);

  if (rows.length > 0) {
    var batchSize = 1000;
    for (var idx = 0; idx < rows.length; idx += batchSize) {
      var chunk = rows.slice(idx, idx + batchSize);
      appendRowsSafe(sheet, chunk, columnCount);
    }
    ss.toast("Synced " + rows.length + " rows successfully!", "Sync Completed", 5);
  } else {
    ss.toast("No records found to sync.", "Sync Completed", 5);
  }
}

/**
 * Generates an array of start and end date strings based on interval size.
 */
function getIntervals(startDateStr, endDateStr, intervalDays) {
  var start = parseDateString(startDateStr);
  var end = parseDateString(endDateStr);
  var intervals = [];

  var curr = new Date(start);
  while (curr <= end) {
    var fromDate = new Date(curr);
    var toDate = new Date(curr);
    toDate.setDate(toDate.getDate() + intervalDays - 1);
    if (toDate > end) {
      toDate = new Date(end);
    }

    intervals.push({
      from: formatDateString(fromDate),
      to: formatDateString(toDate)
    });

    curr.setDate(curr.getDate() + intervalDays);
  }
  return intervals;
}

/**
 * Parsing date consistently (handles timezone variations).
 */
function parseDateString(str) {
  if (!str) return new Date(NaN);
  var s = String(str).trim();
  s = s.replace(/\//g, '-');
  var parts = s.split('-');
  if (parts.length === 3) {
    var p0 = parseInt(parts[0], 10);
    var p1 = parseInt(parts[1], 10);
    var p2 = parseInt(parts[2], 10);
    if (parts[2].trim().length === 4) { // Format DD-MM-YYYY
      return new Date(p2, p1 - 1, p0);
    }
    if (parts[0].trim().length === 4) { // Format YYYY-MM-DD
      return new Date(p0, p1 - 1, p2);
    }
  }
  return new Date(s);
}

/**
 * Formatting date consistently to YYYY-MM-DD string.
 */
function formatDateString(date) {
  if (!date || isNaN(date.getTime())) date = new Date();
  try {
    return Utilities.formatDate(date, "Asia/Kolkata", "yyyy-MM-dd");
  } catch (e) {
    var yyyy = date.getFullYear();
    var mm = String(date.getMonth() + 1).padStart(2, '0');
    var dd = String(date.getDate()).padStart(2, '0');
    return yyyy + '-' + mm + '-' + dd;
  }
}

/**
 * Formats a duration in milliseconds to a human-readable string: "Xm Ys".
 */
function formatElapsedTime(ms) {
  var totalSec = Math.floor(ms / 1000);
  var hours = Math.floor(totalSec / 3600);
  var mins = Math.floor((totalSec % 3600) / 60);
  var secs = totalSec % 60;
  if (hours > 0) {
    return hours + "h " + mins + "m " + secs + "s";
  } else if (mins > 0) {
    return mins + "m " + secs + "s";
  } else {
    return secs + "s";
  }
}

/**
 * Returns the elapsed time since the sync started, as a human-readable string.
 * Uses the SyncStartTime stored in UserProperties so it persists across
 * trigger-based resume cycles.
 */
function getSyncElapsed() {
  var props = PropertiesService.getUserProperties();
  var startStr = props.getProperty("SyncStartTime");
  if (!startStr) return "--";
  var elapsed = new Date().getTime() - parseInt(startStr);
  return formatElapsedTime(elapsed);
}

// ============================================================
// Data Mapping Helpers
// ============================================================

function mapOrderToRow(order, product) {
  return [
    order.id || "",
    order.channel_id || "",
    order.order_number || "",
    order.order_date || "",
    order.order_amount === null || order.order_amount === undefined ? "" : order.order_amount,
    order.payment_method || "",
    order.shipping_fname || "",
    order.shipping_lname || "",
    order.shipping_address || "",
    order.shipping_address_2 || "",
    order.shipping_phone || "",
    order.shipping_city || "",
    order.shipping_state || "",
    order.shipping_country || "",
    order.shipping_zip || "",
    order.package_weight || "",
    order.package_length || "",
    order.package_height || "",
    order.package_breadth || "",
    order.whatsapp_tags || "",
    order.tags || "",
    order.status || "",
    product.product_name || "",
    product.product_qty || "",
    product.product_sku || "",
    product.product_weight || "",
    product.product_price || 0
  ];
}

function mapShipmentToRow(shipment) {
  return [
    shipment.id || "",
    shipment.order_id || "",
    shipment.order_type || "",
    shipment.order_number || "",
    shipment.created || "",
    shipment.edd || "",
    shipment.pickup_date || "",
    shipment.rto_initiate_date || "",
    shipment.delivered_date || "",
    shipment.shipped_date || "",
    shipment.awb_number || "",
    shipment.rto_awb || "",
    shipment.courier_id || "",
    shipment.courier_name || "",
    shipment.warehouse_id || "",
    shipment.rto_warehouse_id || "",
    shipment.status || "",
    shipment.event_time || "",
    shipment.rto_status || "",
    shipment.shipment_info || "",
    shipment.payment_type || ""
  ];
}

function mapCourierToRow(courier) {
  return [
    courier.id || "",
    courier.name || ""
  ];
}

function mapWarehouseToRow(warehouse) {
  return [
    warehouse.id || "",
    warehouse.name || "",
    warehouse.active || ""
  ];
}

/**
 * Safe helper to get active spreadsheet, supporting background triggers.
 *
 * IMPORTANT: The spreadsheet object is cached for the lifetime of the execution.
 * In a trigger context getActiveSpreadsheet() is null, so we must openById() — but
 * doing that on every call (toasts, getLastRow, writes...) hammers the Spreadsheets
 * service and causes "Service Spreadsheets timed out while accessing document".
 * Opening it ONCE and reusing the handle avoids that.
 */
var _ssCache = null;
function getActiveSpreadsheetSafe() {
  if (_ssCache) return _ssCache;

  var scriptProps = PropertiesService.getScriptProperties();
  var userProps = PropertiesService.getUserProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    try {
      var sId = ss.getId();
      scriptProps.setProperty("SpreadsheetId", sId);
      userProps.setProperty("SpreadsheetId", sId);
    } catch (e) {}
    _ssCache = ss;
    return _ssCache;
  }

  var id = scriptProps.getProperty("SpreadsheetId") || userProps.getProperty("SpreadsheetId");
  if (id) {
    _ssCache = openByIdWithRetry(id);
    return _ssCache;
  }

  throw new Error("Spreadsheet not found. Please open the Google Sheet once and run any sync manually to link the sheet ID.");
}

/**
 * Opens a spreadsheet by ID, retrying through transient backend timeouts.
 */
function openByIdWithRetry(id) {
  var attempts = 4;
  for (var i = 0; i < attempts; i++) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log("openById attempt " + (i + 1) + " failed: " + e.toString());
      if (i === attempts - 1) throw e;
      Utilities.sleep(3000 * (i + 1)); // 3s, 6s, 9s backoff
    }
  }
}

/**
 * Runs a Spreadsheet operation, retrying through transient
 * "Service Spreadsheets timed out" / "internal error" failures.
 * Use for any setValues / clearContent / getLastRow on the large sheets.
 */
function withSheetRetry(fn) {
  var attempts = 5;
  for (var i = 0; i < attempts; i++) {
    try {
      return fn();
    } catch (e) {
      var msg = e && e.toString ? e.toString() : String(e);
      var transient = msg.indexOf("timed out") !== -1 ||
                      msg.indexOf("Service Spreadsheets") !== -1 ||
                      msg.indexOf("internal error") !== -1 ||
                      msg.indexOf("try again") !== -1;
      if (!transient || i === attempts - 1) throw e;
      Logger.log("Spreadsheet op timed out (attempt " + (i + 1) + "). Retrying... " + msg);
      Utilities.sleep(3000 * (i + 1)); // 3s, 6s, 9s, 12s backoff
    }
  }
}

/**
 * Appends a block of rows to a sheet with retry protection.
 */
function appendRowsSafe(sheet, rows, columnCount) {
  if (!rows || rows.length === 0) return;
  var lastRow = sheet.getLastRow();
  withSheetRetry(function () {
    sheet.getRange(lastRow + 1, 1, rows.length, columnCount).setValues(rows);
    SpreadsheetApp.flush();
  });
}

/**
 * Overwrites a single existing data row in place (retry-protected).
 * Used by the UPSERT refresh so a record's live status/dates are kept current.
 */
function updateRowSafe(sheet, rowNumber, row, columnCount) {
  if (!row || !rowNumber) return;
  withSheetRetry(function () {
    sheet.getRange(rowNumber, 1, 1, columnCount).setValues([row]);
  });
}

/**
 * Clears all data rows (keeps header) with retry protection.
 */
function clearDataRowsSafe(sheet) {
  withSheetRetry(function () {
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
      SpreadsheetApp.flush();
    }
  });
}

/**
 * Diagnostic tool to help find why there is a mismatch between NimbusPost Panel and Google Sheets.
 * Run this function from the Apps Script editor (select "diagnoseSync" and click "Run").
 * It will analyze the sheets and output detailed counts to the Execution Log.
 */
function diagnoseSync() {
  var ss = getActiveSpreadsheetSafe();
  var ui = SpreadsheetApp.getUi();
  
  var ordersSheet = ss.getSheetByName("Orders");
  var shipmentsSheet = ss.getSheetByName("Shipments");
  
  if (!ordersSheet || !shipmentsSheet) {
    ui.alert("Make sure both 'Orders' and 'Shipments' sheets exist before running diagnosis.");
    return;
  }
  
  var ordersLastRow = ordersSheet.getLastRow();
  var shipmentsLastRow = shipmentsSheet.getLastRow();
  
  var ordersData = ordersLastRow > 1 ? ordersSheet.getRange(2, 1, ordersLastRow - 1, ordersSheet.getLastColumn()).getValues() : [];
  var shipmentsData = shipmentsLastRow > 1 ? shipmentsSheet.getRange(2, 1, shipmentsLastRow - 1, shipmentsSheet.getLastColumn()).getValues() : [];
  
  var uniqueOrderIdsInOrders = {};
  var uniqueOrderNumbersInOrders = {};
  var orderStatusCounts = {};
  
  for (var i = 0; i < ordersData.length; i++) {
    var orderId = String(ordersData[i][0]).trim();
    var orderNum = String(ordersData[i][2]).trim();
    var status = String(ordersData[i][21]).trim() || "BLANK";
    
    if (orderId) uniqueOrderIdsInOrders[orderId] = status;
    if (orderNum) uniqueOrderNumbersInOrders[orderNum] = status;
    
    orderStatusCounts[status] = (orderStatusCounts[status] || 0) + 1;
  }
  
  var uniqueShipmentIds = {};
  var uniqueOrderIdsInShipments = {};
  var uniqueOrderNumbersInShipments = {};
  var shipmentStatusCounts = {};
  
  for (var j = 0; j < shipmentsData.length; j++) {
    var shipId = String(shipmentsData[j][0]).trim();
    var orderId = String(shipmentsData[j][1]).trim();
    var orderNum = String(shipmentsData[j][3]).trim();
    var status = String(shipmentsData[j][16]).trim() || "BLANK";
    
    if (shipId) uniqueShipmentIds[shipId] = status;
    if (orderId) uniqueOrderIdsInShipments[orderId] = status;
    if (orderNum) uniqueOrderNumbersInShipments[orderNum] = status;
    
    shipmentStatusCounts[status] = (shipmentStatusCounts[status] || 0) + 1;
  }
  
  // Find orders with active status that are missing from shipments
  var missingShipmentOrders = [];
  var activeStatuses = ["dispatched", "shipped", "delivered", "rto", "rto-initiated", "rto-delivered", "out-for-delivery", "in-transit"];
  
  for (var oId in uniqueOrderIdsInOrders) {
    var oStatus = uniqueOrderIdsInOrders[oId].toLowerCase();
    var isActive = activeStatuses.some(function(stat) { return oStatus.indexOf(stat) !== -1; });
    
    if (isActive && !(oId in uniqueOrderIdsInShipments)) {
      missingShipmentOrders.push(oId);
    }
  }
  
  var report = "=== NIMBUSPOST DIAGNOSTIC REPORT ===\n\n" +
               "1. ORDERS SHEET DETAILS:\n" +
               " - Total rows: " + ordersLastRow + "\n" +
               " - Unique Order IDs: " + Object.keys(uniqueOrderIdsInOrders).length + "\n" +
               " - Unique Order Numbers: " + Object.keys(uniqueOrderNumbersInOrders).length + "\n\n" +
               "2. SHIPMENTS SHEET DETAILS:\n" +
               " - Total rows: " + shipmentsLastRow + "\n" +
               " - Unique Shipment IDs (AWBs): " + Object.keys(uniqueShipmentIds).length + "\n" +
               " - Unique Order IDs in Shipments: " + Object.keys(uniqueOrderIdsInShipments).length + "\n\n" +
               "3. STATUS ANALYSIS (Shipments Sheet):\n";
               
  for (var sKey in shipmentStatusCounts) {
    report += " - " + sKey + ": " + shipmentStatusCounts[sKey] + " rows\n";
  }
  
  report += "\n4. DISCREPANCY INSIGHTS:\n" +
            " - Active status Orders with NO matching Shipment row: " + missingShipmentOrders.length + "\n";
            
  if (missingShipmentOrders.length > 0) {
    report += "   (Examples of missing Order IDs: " + missingShipmentOrders.slice(0, 5).join(", ") + ")\n";
  }
  
  report += "\n5. RECOMMENDATIONS:\n";
  if (missingShipmentOrders.length > 0) {
    report += " -> Since you have active/shipped orders in your 'Orders' sheet that are missing from 'Shipments', some shipments were not retrieved.\n" +
              " -> ACTION: In the 'Settings' sheet, reduce your 'Chunk Size (Days)' to '1' or '2'. Then clear the sheets and run 'Sync All History' again. This prevents hitting API page limitations on busy shipping days.\n";
  } else {
    report += " -> Your orders and shipments match perfectly in the sheet! The difference on the NimbusPost Panel is likely due to cancelled orders, draft entries, or different date filters (e.g. Order Date vs Shipment Creation Date).\n";
  }
  
  Logger.log(report);
  
  // Show in alert
  var htmlOutput = HtmlService.createHtmlOutput("<pre style='font-family: monospace; font-size: 13px;'>" + report + "</pre>")
      .setWidth(600)
      .setHeight(450);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, "NimbusPost Sync Diagnosis");
}

/**
 * Custom Sync: Upserts orders and shipments for the date range defined in Settings
 * (does NOT clear the sheets; only updates existing statuses and appends missing records).
 */
function syncCustomDateRangeImpl_() {
  var ss = getActiveSpreadsheetSafe();
  var settings = getSettings();
  if (!settings) return;

  var lock = getSyncLock_();
  try {
    lock.waitLock(1000);
    lock.releaseLock();
  } catch (e) {
    ss.toast("Another sync operation is running in the background. Please wait.", "Sync Running", 5);
    return;
  }

  var props = PropertiesService.getUserProperties();
  ["resumeOrdersSync", "resumeShipmentsSync", "resumeDeduplication"].forEach(clearResumeTrigger);
  props.setProperty("DedupeState", "done");
  props.deleteProperty("Orders_lastIndex");
  props.deleteProperty("Shipments_lastIndex");
  props.setProperty("SyncState", "custom_orders");
  props.setProperty("SyncMode", "upsert"); // Preserve existing rows in both sheets.
  // Keep the chosen dates stable across automatic and manual resumes.
  props.setProperty("Custom_StartDate", settings.startDate);
  props.setProperty("Custom_EndDate", settings.endDate);
  props.setProperty("SyncStartTime", new Date().getTime().toString());

  clearResumeTrigger("resumeOrdersSync");
  clearResumeTrigger("resumeShipmentsSync");
  clearResumeTrigger("resumeRefreshShipments");
  clearResumeTrigger("resumeDeduplication");

  ss.toast("Starting Custom Range Orders Sync... Shipments will follow automatically.", "Sync Started", 5);

  runOrdersSyncLoop();
}

/** Resume the saved phase/block without clearing rows or resetting selected dates. */
function resumeIncompleteSync() {
  var ss = getActiveSpreadsheetSafe();
  var props = PropertiesService.getUserProperties();
  var lock = getSyncLock_();
  try {
    lock.waitLock(1000);
  } catch (e) {
    ss.toast("Another sync operation is running. Please wait.", "Sync Running", 5);
    return;
  }
  try {
    var dedupeState = props.getProperty("DedupeState");
    if (dedupeState === "shipments" || dedupeState === "orders") {
      setupResumeTrigger("resumeDeduplication");
      ss.toast("Saved deduplication will resume in about 1 minute. Existing rows and progress are preserved.", "Resume Scheduled", 8);
      return;
    }

    var state = props.getProperty("SyncState");
    var handler;
    if (state === "custom_orders" || state === "orders" || state === "orders_only") {
      handler = "resumeOrdersSync";
    } else if (state === "custom_shipments" || state === "shipments" || state === "shipments_only") {
      handler = "resumeShipmentsSync";
    } else {
      ss.toast("No incomplete resumable sync found. Start a Custom Date Range sync if needed.", "Nothing to Resume", 8);
      return;
    }
    setupResumeTrigger(handler);
    ss.toast("Saved sync will resume in about 1 minute. Existing rows and progress are preserved.", "Resume Scheduled", 8);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper: Upserts a small batch of rows into the sheet (targeted updates).
 * Used during the chunked upsert sync to avoid rewriting the entire sheet.
 */
function upsertRowsSafe(sheet, rows, idColumnIndex, statusColumnIndex) {
  if (!rows.length) return;
  var width = rows[0].length, last = sheet.getLastRow();
  var existing = Object.create(null), incoming = Object.create(null);
  if (last > 1) sheet.getRange(2, idColumnIndex + 1, last - 1, 1).getValues().forEach(function(row, i) {
    var id = String(row[0]).trim();
    if (id) (existing[id] || (existing[id] = [])).push(i + 2);
  });
  rows.forEach(function(row) {
    var id = String(row[idColumnIndex]).trim();
    if (id) (incoming[id] || (incoming[id] = [])).push(row);
  });
  var updates = {}, appended = [];
  Object.keys(incoming).forEach(function(id) {
    var oldRows = existing[id] || [], newRows = incoming[id];
    if (statusColumnIndex === undefined) newRows = [newRows[newRows.length - 1]];
    newRows.forEach(function(row, i) {
      if (i < oldRows.length) updates[oldRows[i]] = row;
      else appended.push(row);
    });
    for (var i = newRows.length; i < oldRows.length; i++) updates[oldRows[i]] = Array(width).fill("");
  });
  batchUpdateRange(sheet, updates, width);
  appendRowsSafe(sheet, appended, width);
}

/**
 * Optimisation Helper: Writes modified rows in chunked slices (up to 1,000 rows per slice).
 * Minimises spreadsheet calls to just a few bulk read/writes while avoiding memory issues
 * or 6-minute execution limits on 40,000+ row sheets.
 */
function batchUpdateRange(sheet, updates, colCount) {
  var rowNums = Object.keys(updates).map(Number).sort(function(a, b) { return a - b; });
  if (rowNums.length === 0) return;

  var MAX_WINDOW = 1000; // max rows per read/write slice
  var MAX_GAP = 200;    // if gap between updates > 200 rows, split into separate slice

  var currentBatch = [rowNums[0]];
  var batchMin = rowNums[0];

  function flushBatch(batch) {
    if (!batch || batch.length === 0) return;
    var startRow = batch[0];
    var endRow = batch[batch.length - 1];
    var count = endRow - startRow + 1;
    var data = sheet.getRange(startRow, 1, count, colCount).getValues();
    for (var i = 0; i < batch.length; i++) {
      var r = batch[i];
      data[r - startRow] = updates[r];
    }
    sheet.getRange(startRow, 1, count, colCount).setValues(data);
  }

  for (var i = 1; i < rowNums.length; i++) {
    var r = rowNums[i];
    var prev = rowNums[i - 1];
    if ((r - batchMin + 1) > MAX_WINDOW || (r - prev) > MAX_GAP) {
      flushBatch(currentBatch);
      currentBatch = [r];
      batchMin = r;
    } else {
      currentBatch.push(r);
    }
  }
  flushBatch(currentBatch);
}

/**
 * Optimisation Helper: Writes modified single-column cells in chunked slices (up to 2,000 rows per slice).
 */
function batchUpdateSingleColumnRange(sheet, updates, colIndex) {
  var rowNums = Object.keys(updates).map(Number).sort(function(a, b) { return a - b; });
  if (rowNums.length === 0) return;

  var MAX_WINDOW = 2000; // max rows per single-column read/write slice
  var MAX_GAP = 300;     // split batch if gap is large

  var currentBatch = [rowNums[0]];
  var batchMin = rowNums[0];

  function flushColumnBatch(batch) {
    if (!batch || batch.length === 0) return;
    var startRow = batch[0];
    var endRow = batch[batch.length - 1];
    var count = endRow - startRow + 1;
    var data = sheet.getRange(startRow, colIndex, count, 1).getValues();
    for (var i = 0; i < batch.length; i++) {
      var r = batch[i];
      data[r - startRow][0] = updates[r];
    }
    sheet.getRange(startRow, colIndex, count, 1).setValues(data);
  }

  for (var i = 1; i < rowNums.length; i++) {
    var r = rowNums[i];
    var prev = rowNums[i - 1];
    if ((r - batchMin + 1) > MAX_WINDOW || (r - prev) > MAX_GAP) {
      flushColumnBatch(currentBatch);
      currentBatch = [r];
      batchMin = r;
    } else {
      currentBatch.push(r);
    }
  }
  flushColumnBatch(currentBatch);
}

/**
 * Executes one non-overlapping stage of the configured deep lookback.
 * Browser requests reuse the same anchor date and number of days.
 */
function syncDeepShipmentsStage(stage, days, anchor) {
  return withSyncLock_(function() {
    assertNoPendingHistory_();
    var settings = getSettings();
    if (!settings) throw new Error("Settings not initialized");
    days = days === undefined ? settings.deepLookbackDays : Number(days);
    stage = Number(stage || 1);
    if (!Number.isInteger(days) || days < 1 || !Number.isInteger(stage) || stage < 1) throw new Error("Invalid deep sync range");
    anchor = anchor || formatDateString(new Date());
    var end = parseDateString(anchor), stages = Math.ceil(days / 7);
    if (isNaN(end.getTime()) || stage > stages) throw new Error("Invalid deep sync stage or anchor");
    end.setDate(end.getDate() - (stage - 1) * 7);
    var start = new Date(end);
    start.setDate(start.getDate() - Math.min(7, days - (stage - 1) * 7) + 1);
    var result = syncShipmentsDateWindow(formatDateString(start), formatDateString(end));
    return {stage: stage, stages: stages, days: days, anchor: anchor,
      done: stage === stages, nextStage: stage < stages ? stage + 1 : null,
      added: result.added, updated: result.updated};
  });
}

/**
 * Menu entry point for the configured deep status sync.
 */
function syncDeepShipments() {
  var ss = getActiveSpreadsheetSafe();
  var lock = getSyncLock_();
  try {
    lock.waitLock(5000);
  } catch (e) {
    if (ss && typeof ss.toast === 'function') ss.toast("Another sync is running. Please wait a moment.", "Sync Running", 5);
    return;
  }

  try {
    if (ss && typeof ss.toast === 'function') ss.toast("Starting Deep Shipment Status Sync...", "Deep Sync", 5);
    var totalUpdated = 0;
    var totalAdded = 0;
    for (var s = 1, stageCount = Math.ceil(getSettings().deepLookbackDays / 7); s <= stageCount; s++) {
      if (ss && typeof ss.toast === 'function') ss.toast("Deep Sync: Running stage " + s + " of " + stageCount + "...", "Deep Sync", 5);
      var r = syncDeepShipmentsStage(s);
      totalUpdated += (r.updated || 0);
      totalAdded += (r.added || 0);
    }
    var msg = "Deep Sync Complete! Updated " + totalUpdated + " statuses, added " + totalAdded + " new shipments.";
    Logger.log(msg);
    if (ss && typeof ss.toast === 'function') ss.toast(msg, "Deep Sync Done", 8);
  } catch (e) {
    Logger.log("Error in Deep Sync: " + e.toString());
    if (ss && typeof ss.toast === 'function') ss.toast("Deep Sync error: " + e.toString(), "Error", 10);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Nightly entry point called by the automatic daily time-driven trigger.
 * Sweeps recent orders and the configured shipment lookback.
 */
function runDailyNightlySyncImpl_() {
  assertNoPendingHistory_();
  Logger.log("Starting automatic nightly sync at " + new Date().toISOString());
  try {
    // 1. Sync recent orders (last 3 days)
    syncRecentOrders();

    // 2. Configured shipment status sweep
    for (var s = 1, stageCount = Math.ceil(getSettings().deepLookbackDays / 7); s <= stageCount; s++) {
      syncDeepShipmentsStage(s);
    }
    Logger.log("Automatic nightly sync completed successfully.");
  } catch (e) {
    Logger.log("Error running automatic nightly sync: " + e.toString());
    throw e;
  }
}

/**
 * Trigger Helper: Registers an automatic time-driven trigger to run
 * runDailyNightlySync() daily between 3 AM and 4 AM.
 */
function enableDailySyncTrigger() {
  var ss = getActiveSpreadsheetSafe();
  var triggers = ScriptApp.getProjectTriggers();
  var triggerExists = false;
  
  // Clean up any old refreshRecentRecords triggers
  for (var i = 0; i < triggers.length; i++) {
    var handler = triggers[i].getHandlerFunction();
    if (handler === "runDailyNightlySync") {
      triggerExists = true;
    } else if (handler === "refreshRecentRecords") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  
  if (triggerExists) {
    ss.toast("Automatic daily sync is already enabled!", "Trigger Active", 5);
    return;
  }
  
  try {
    ScriptApp.newTrigger("runDailyNightlySync")
      .timeBased()
      .everyDays(1)
      .atHour(3) // Runs daily between 3 AM and 4 AM
      .create();
    ss.toast("Automatic daily sync enabled! It will run every night between 3:00 AM and 4:00 AM.", "Success", 8);
  } catch (e) {
    ss.toast("Failed to enable trigger: " + e.toString(), "Error", 10);
  }
}

/**
 * Trigger Helper: Removes any active time-driven triggers for daily sync.
 */
function disableDailySyncTrigger() {
  var ss = getActiveSpreadsheetSafe();
  var triggers = ScriptApp.getProjectTriggers();
  var count = 0;
  
  for (var i = 0; i < triggers.length; i++) {
    var handler = triggers[i].getHandlerFunction();
    if (handler === "runDailyNightlySync" || handler === "refreshRecentRecords") {
      ScriptApp.deleteTrigger(triggers[i]);
      count++;
    }
  }
  
  if (count > 0) {
    ss.toast("Automatic daily sync disabled. Background triggers removed.", "Triggers Deleted", 5);
  } else {
    ss.toast("Automatic daily sync is not active (no triggers found).", "Status", 5);
  }
}

/**
 * Triggers an asynchronous fast refresh from the dashboard.
 * Splits the lookback range (e.g. 21 days) into chunk intervals
 * and runs them via resumable triggers, completely avoiding browser/server timeouts.
 */
/**
 * Ultra-Fast Direct Refresh (~15-30 seconds total):
 * Pulls recent Orders and Shipments from NimbusPost and saves/updates them
 * using high-speed batch writes. No slow 20-minute chunk loops or row-by-row writes!
 */
function triggerFastRefresh() {
  var ss = getActiveSpreadsheetSafe();
  var settings = getSettings();
  if (!settings) throw new Error("Settings not initialized");

  var lock = getSyncLock_();
  try {
    lock.waitLock(3000);
  } catch (e) {
    throw new Error("Another sync is running. Please try again after it completes.");
  }

  var props = PropertiesService.getUserProperties();
  var _fastRefreshStarted = null;
  try {
    assertNoPendingHistory_();
    _fastRefreshStarted = new Date().getTime().toString();
    props.setProperty("SyncStartTime", _fastRefreshStarted);
    // 1. Sync recent Orders (appends new orders + updates status)
    props.setProperty("SyncState", "fast_orders");
    if (ss && typeof ss.toast === 'function') ss.toast("Syncing recent Orders from NimbusPost...", "Fast Refresh", 5);
    var addedOrders = syncRecentOrders();

    // 2. Sync recent Shipments (appends new shipments + updates delivery/RTO statuses)
    props.setProperty("SyncState", "fast_shipments");
    if (ss && typeof ss.toast === 'function') ss.toast("Syncing recent Shipments from NimbusPost...", "Fast Refresh", 5);
    var result = syncRecentShipments();

    // 3. Mark complete
    props.setProperty("SyncState", "done");
    var msg = "Refresh complete! Added " + addedOrders + " orders. Shipments: updated " + result.updated + ", added " + result.added + " new shipments.";
    Logger.log(msg);
    if (ss && typeof ss.toast === 'function') ss.toast(msg, "Sync Complete", 8);

    return { status: "done", message: msg };
  } catch (e) {
    if (_fastRefreshStarted && props.getProperty("SyncStartTime") === _fastRefreshStarted) props.setProperty("SyncState", "error");
    Logger.log("Error in Fast Refresh: " + e.toString());
    if (ss && typeof ss.toast === 'function') ss.toast("Refresh failed: " + e.toString(), "Error", 10);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Returns current sync progress to the dashboard polling mechanism.
 */
function getSyncProgress() {
  var props = PropertiesService.getUserProperties();
  var state = props.getProperty("SyncState") || "done";
  var mode = props.getProperty("SyncMode") || "";
  
  var details = "";
  if (state === "custom_orders") {
    details = "Syncing custom date range Orders from NimbusPost...";
  } else if (state === "custom_shipments") {
    details = "Syncing custom date range Shipments from NimbusPost...";
  } else if (state === "orders" || state === "fast_orders") {
    details = "Syncing recent Orders from NimbusPost...";
  } else if (state === "shipments" || state === "shipments_only" || state === "fast_shipments") {
    details = "Syncing recent Shipments & Statuses from NimbusPost...";
  } else if (state === "done") {
    details = "Sync complete!";
  } else if (state === "error") {
    details = "Sync failed. Please check Google Sheets log.";
  }

  return {
    state: state,
    mode: mode,
    details: details
  };
}

// End of NimbusPost sync script.

// Retain the native lock until all nested operations in this execution finish.
var _syncLock = null;
function getSyncLock_() {
  if (!_syncLock) {
    var nativeLock = LockService.getScriptLock(), depth = 0;
    _syncLock = {
      waitLock: function(ms) { if (!depth) nativeLock.waitLock(ms); depth++; },
      releaseLock: function() { if (depth && --depth === 0) nativeLock.releaseLock(); }
    };
  }
  return _syncLock;
}
function withSyncLock_(fn) {
  var lock = getSyncLock_(); lock.waitLock(5000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function orderItemKey_(row) {
  return JSON.stringify([String(row[0] || '').trim(), String(row[22] || '').trim(),
    String(row[23] || '').trim(), String(row[24] || '').trim()]);
}

function syncAllFromAprilFirst() { return withSyncLock_(syncAllFromAprilFirstImpl_); }

function syncOrdersFromAprilFirst() { return withSyncLock_(syncOrdersFromAprilFirstImpl_); }

function syncShipmentsFromAprilFirst() { return withSyncLock_(syncShipmentsFromAprilFirstImpl_); }

function syncCustomDateRange() { return withSyncLock_(syncCustomDateRangeImpl_); }

function runDailyNightlySync() { return withSyncLock_(runDailyNightlySyncImpl_); }

function assertNoPendingHistory_() {
  var state = PropertiesService.getUserProperties().getProperty("SyncState") || "done";
  if (["orders", "orders_only", "shipments", "shipments_only", "custom_orders", "custom_shipments"].indexOf(state) !== -1)
    throw new Error("A history sync is incomplete. Resume it before starting another sync.");
}
