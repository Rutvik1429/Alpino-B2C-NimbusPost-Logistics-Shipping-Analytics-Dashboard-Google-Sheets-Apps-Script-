// 1. Web App Server Entry Point - Serves the Dashboard HTML file
function doGet() {
  return HtmlService.createTemplateFromFile('Dashboard')
      .evaluate()
      .setTitle('Alpino – Nimbus Shipping Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 2. Fetch all raw datasets from Google Sheets in a single request for fast client-side rendering
//    De-duplicates as it reads so the dashboard's counts/revenue stay accurate even if the
//    underlying sheet still contains duplicate rows:
//      - Shipments are de-duplicated by Shipment ID (Column A).
//      - Orders use the sync engine's shared Order ID + product name + quantity + SKU key.
function getRawData() {
  try {
    var ss = getActiveSpreadsheetSafe();
    if (!ss) {
      throw new Error("Cannot find active spreadsheet. Ensure the Apps Script project is container-bound to your Google Sheet.");
    }

    var orders = [];
    var shipments = [];
    var warehouses = [];
    var ordersDupes = 0;
    var shipmentsDupes = 0;

    // Fetch Orders (skip repeated order items using the shared identity)
    var ordersSheet = getSheetByNameCaseInsensitive(ss, "Orders");
    if (ordersSheet && ordersSheet.getLastRow() > 1 && ordersSheet.getLastColumn() > 0) {
      var vals = ordersSheet.getRange(2, 1, ordersSheet.getLastRow() - 1, ordersSheet.getLastColumn()).getValues();
      var seenOrderRows = {};
      for (var i = 0; i < vals.length; i++) {
        var orderNum = String(vals[i][2] || "").trim();
        if (!orderNum) continue; // Skip blank rows
        var rowKey = orderItemKey_(vals[i]); // Same product identity as sync and cleanup, including SKU.
        if (seenOrderRows[rowKey]) { ordersDupes++; continue; }
        seenOrderRows[rowKey] = true;
        orders.push([
          orderNum,
          formatCellDate(vals[i][3]),
          parseMoney_(vals[i][4]),
          String(vals[i][5] || ""),
          String(vals[i][6] || ""),
          String(vals[i][7] || ""),
          String(vals[i][11] || ""),
          String(vals[i][12] || ""),
          String(vals[i][21] || ""),
          parseFloat(vals[i][23]) || 0,
          parseFloat(vals[i][26]) || 0,
          String(vals[i][0] || "") // Order ID (Column A) at index 11
        ]);
      }
    }

    // Fetch Shipments (skip rows whose Shipment ID was already seen)
    var shipmentsSheet = getSheetByNameCaseInsensitive(ss, "Shipments");
    if (shipmentsSheet && shipmentsSheet.getLastRow() > 1 && shipmentsSheet.getLastColumn() > 0) {
      var numShipRows = shipmentsSheet.getLastRow();
      var numShipCols = shipmentsSheet.getLastColumn();
      var allShipVals = shipmentsSheet.getRange(1, 1, numShipRows, numShipCols).getValues();
      var shipHeaders = allShipVals[0];

      var colShipOrderNum = -1, colShipCreated = -1, colShipAwb = -1, colShipCourier = -1;
      var colShipWarehouse = -1, colShipStatus = -1, colShipInfo = -1, colShipPayType = -1;
      var colShipOrderId = -1, colShipId = -1;

      for (var sc = 0; sc < shipHeaders.length; sc++) {
        var sh = String(shipHeaders[sc] || "").toLowerCase().trim();
        if (colShipId === -1 && (sh === "shipment id" || sh === "shipment_id")) colShipId = sc;
        else if (colShipOrderId === -1 && (sh === "order id" || sh === "order_id")) colShipOrderId = sc;
        else if (colShipOrderNum === -1 && (sh === "order number" || sh === "order no" || sh === "order_number")) colShipOrderNum = sc;
        else if (colShipCreated === -1 && (sh.indexOf("created") !== -1 || sh.indexOf("order date") !== -1)) colShipCreated = sc;
        else if (colShipAwb === -1 && (sh.indexOf("awb") !== -1 || sh.indexOf("tracking") !== -1 || sh.indexOf("waybill") !== -1)) colShipAwb = sc;
        else if (colShipCourier === -1 && (sh.indexOf("courier name") !== -1 || sh === "courier")) colShipCourier = sc;
        else if (colShipWarehouse === -1 && (sh.indexOf("warehouse id") !== -1 || sh === "warehouse")) colShipWarehouse = sc;
        else if (colShipStatus === -1 && (sh === "status" || sh === "shipment status")) colShipStatus = sc;
        else if (colShipInfo === -1 && (sh.indexOf("shipment info") !== -1 || sh.indexOf("info") !== -1)) colShipInfo = sc;
        else if (colShipPayType === -1 && (sh.indexOf("payment type") !== -1 || sh.indexOf("payment method") !== -1)) colShipPayType = sc;
      }

      // Default fallbacks to standard 21-column schema:
      if (colShipId === -1) colShipId = 0;
      if (colShipOrderId === -1) colShipOrderId = 1;
      if (colShipOrderNum === -1) colShipOrderNum = 3;
      if (colShipCreated === -1) colShipCreated = 4;
      if (colShipAwb === -1) colShipAwb = 10;
      if (colShipCourier === -1) colShipCourier = 13;
      if (colShipWarehouse === -1) colShipWarehouse = 14;
      if (colShipStatus === -1) colShipStatus = 16;
      if (colShipInfo === -1) colShipInfo = 19;
      if (colShipPayType === -1) colShipPayType = 20;

      var seenShipmentIds = {};
      for (var i = 1; i < allShipVals.length; i++) {
        var orderNum = String(allShipVals[i][colShipOrderNum] || "").trim();
        if (!orderNum) continue; // Skip blank rows
        var sId = String(allShipVals[i][colShipId] || "").trim();
        if (sId) {
          if (seenShipmentIds[sId]) { shipmentsDupes++; continue; }
          seenShipmentIds[sId] = true;
        }
        shipments.push([
          orderNum,
          formatCellDate(allShipVals[i][colShipCreated]),
          normalizeAWB(allShipVals[i][colShipAwb]),
          String(allShipVals[i][colShipCourier] || ""),
          String(allShipVals[i][colShipWarehouse] || ""),
          String(allShipVals[i][colShipStatus] || ""),
          String(allShipVals[i][colShipInfo] || ""),
          String(allShipVals[i][colShipPayType] || ""),
          String(allShipVals[i][colShipOrderId] || ""),
          sId
        ]);
      }
    }

    // Fetch Warehouses
    var warehousesSheet = getSheetByNameCaseInsensitive(ss, "Warehouses");
    if (warehousesSheet && warehousesSheet.getLastRow() > 1 && warehousesSheet.getLastColumn() > 0) {
      var vals = warehousesSheet.getRange(2, 1, warehousesSheet.getLastRow() - 1, warehousesSheet.getLastColumn()).getValues();
      for (var i = 0; i < vals.length; i++) {
        var wId = String(vals[i][0] || "").trim();
        if (!wId) continue;
        warehouses.push([
          wId,
          String(vals[i][1] || "")
        ]);
      }
    }

    // Fetch Shipment Charges (auto-detects single or multiple monthly charges sheets and dynamic columns)
    var charges = [];
    var chargeSheets = findChargesSheets(ss);
    var seenChargesKeys = {};

    for (var sIdx = 0; sIdx < chargeSheets.length; sIdx++) {
      var cSheet = chargeSheets[sIdx];
      if (!cSheet) continue;
      var numRows = cSheet.getLastRow();
      var numCols = cSheet.getLastColumn();
      if (numRows <= 1 || numCols <= 0) continue;

      var allVals = cSheet.getRange(1, 1, numRows, numCols).getValues();
      if (allVals.length <= 1) continue;

      var headers = allVals[0];
      var colAwb = -1, colOrderId = -1, colShipId = -1, colTotal = -1, colSub = -1, colCod = -1, colRto = -1;

      // Detect columns by header names with high precision
      for (var c = 0; c < headers.length; c++) {
        var h = String(headers[c] || "").toLowerCase().trim();
        if (!h) continue;

        // Ignore weight, qty, product columns from matching total charges
        if (h.indexOf("weight") !== -1 || h.indexOf("qty") !== -1 || h.indexOf("quantity") !== -1) continue;

        // 1. AWB / Tracking
        if (colAwb === -1 && (
            h.indexOf("awb") !== -1 ||
            h.indexOf("waybill") !== -1 ||
            h.indexOf("tracking") !== -1 ||
            h.indexOf("docket") !== -1 ||
            h.indexOf("barcode") !== -1 ||
            h.indexOf("consignment") !== -1 ||
            h.indexOf("airway") !== -1 ||
            h.indexOf("lr no") !== -1 ||
            h.indexOf("lr_no") !== -1 ||
            h.indexOf("cn no") !== -1 ||
            h.indexOf("cn_no") !== -1
        )) {
          colAwb = c;
        }
        // 2. Shipment ID
        else if (colShipId === -1 && (h.indexOf("shipment id") !== -1 || h.indexOf("shipment_id") !== -1 || h.indexOf("shipment no") !== -1 || h.indexOf("np id") !== -1 || h === "shipment id" || h === "shipment")) {
          colShipId = c;
        }
        // 3. Order ID / Order Number
        else if (colOrderId === -1 && (h.indexOf("order id") !== -1 || h.indexOf("order_id") !== -1 || h.indexOf("order no") !== -1 || h.indexOf("order num") !== -1 || h.indexOf("order #") !== -1 || h.indexOf("invoice no") !== -1 || h.indexOf("ref no") !== -1 || (h.indexOf("order") !== -1 && h.indexOf("type") === -1 && h.indexOf("date") === -1))) {
          colOrderId = c;
        }
        // 4. Grand Total / Total Charge / Invoice Amount (Check BEFORE Sub Total so "Total Freight" or "Grand Total" is priority)
        else if (colTotal === -1 && (h.indexOf("grand") !== -1 || h.indexOf("total charge") !== -1 || h.indexOf("shipping charge") !== -1 || h.indexOf("shipment charge") !== -1 || h.indexOf("courier charge") !== -1 || h.indexOf("total freight") !== -1 || h.indexOf("net amount") !== -1 || h.indexOf("billing") !== -1 || (h.indexOf("total") !== -1 && h.indexOf("order") === -1 && h.indexOf("cod") === -1 && h.indexOf("rto") === -1 && h.indexOf("sub") === -1 && h.indexOf("qty") === -1 && h.indexOf("item") === -1))) {
          colTotal = c;
        }
        // 5. RTO Freight / Charges
        else if (colRto === -1 && h.indexOf("rto") !== -1) {
          colRto = c;
        }
        // 6. COD Charges
        else if (colCod === -1 && h.indexOf("cod") !== -1) {
          colCod = c;
        }
        // 7. Sub Total / Forward Freight
        else if (colSub === -1 && (h.indexOf("sub") !== -1 || (h.indexOf("freight") !== -1 && h.indexOf("rto") === -1))) {
          colSub = c;
        }
      }

      // Secondary fallback for total charge column
      if (colTotal === -1 && colSub === -1) {
        for (var c = 0; c < headers.length; c++) {
          var h = String(headers[c] || "").toLowerCase().trim();
          if (h.indexOf("invoice") !== -1 || h.indexOf("net amount") !== -1 || h.indexOf("total") !== -1 || h.indexOf("charge") !== -1 || h.indexOf("amount") !== -1) {
            if (c !== colSub && c !== colCod && c !== colRto && c !== colOrderId && c !== colAwb) {
              colTotal = c;
              break;
            }
          }
        }
      }

      // Fallback: If colAwb was not found by header names, scan data rows for AWB-like values (8-22 alphanumeric digits)
      if (colAwb === -1) {
        for (var c = 0; c < headers.length; c++) {
          if (c === colTotal || c === colSub || c === colCod || c === colRto || c === colOrderId || c === colShipId) continue;
          var matchesPattern = 0;
          var checkRows = Math.min(allVals.length, 10);
          for (var r = 1; r < checkRows; r++) {
            var cleanVal = normalizeAWB(allVals[r][c]);
            if (/^[A-Za-z0-9]{8,22}$/.test(cleanVal) && !/^\d{4}[-/]\d{2}/.test(cleanVal)) {
              matchesPattern++;
            }
          }
          if (matchesPattern >= Math.max(1, checkRows - 2)) {
            colAwb = c;
            break;
          }
        }
      }

      // Unknown layouts must not assign unrelated columns as IDs or amounts.
      if (colAwb === -1 && colOrderId === -1 && colShipId === -1) continue;
      if (colTotal === -1 && colSub === -1 && colCod === -1 && colRto === -1) continue;

      for (var i = 1; i < allVals.length; i++) {
        var awb = colAwb !== -1 ? normalizeAWB(allVals[i][colAwb]) : "";
        var orderId = colOrderId !== -1 ? String(allVals[i][colOrderId] || "").trim() : "";
        var shipId = colShipId !== -1 ? String(allVals[i][colShipId] || "").trim() : "";

        if (!awb && !orderId && !shipId) continue;

        var uniqueKey = JSON.stringify([awb, orderId, shipId, allVals[i]]);
        if (seenChargesKeys[uniqueKey]) continue;
        seenChargesKeys[uniqueKey] = true;

        // Preserve raw signed values as entered in sheet without Math.abs()
        var total = colTotal !== -1 ? parseMoney_(allVals[i][colTotal]) : null;
        var sub = colSub !== -1 ? (parseMoney_(allVals[i][colSub]) || 0) : 0;
        var cod = colCod !== -1 ? (parseMoney_(allVals[i][colCod]) || 0) : 0;
        var rto = colRto !== -1 ? (parseMoney_(allVals[i][colRto]) || 0) : 0;

        charges.push([
          awb,
          total,
          sub,
          cod,
          rto,
          orderId,
          shipId
        ]);
      }
    }

    return {
      shipments: shipments,
      orders: orders,
      warehouses: warehouses,
      charges: charges,
      dupes: { orders: ordersDupes, shipments: shipmentsDupes }
    };
  } catch (err) {
    Logger.log("getRawData fatal error: " + (err.stack || err.toString()));
    throw new Error(err.message || err.toString());
  }
}

// Helper: Safely parses dates from Google Sheets (handles both Date objects and strings)
function formatCellDate(val) {
  if (val instanceof Date) {
    try {
      return Utilities.formatDate(val, "Asia/Kolkata", "yyyy-MM-dd");
    } catch (e) {
      var yyyy = val.getFullYear();
      var mm = String(val.getMonth() + 1).padStart(2, '0');
      var dd = String(val.getDate()).padStart(2, '0');
      return yyyy + '-' + mm + '-' + dd;
    }
  }
  if (typeof val === 'string' && val.trim() !== '') {
    var s = val.trim();
    // Strip time portion if present (e.g. "2026-08-12 14:13:47" -> "2026-08-12")
    var spaceIdx = s.indexOf(' ');
    if (spaceIdx > 0) {
      s = s.substring(0, spaceIdx);
    }
    var tIdx = s.indexOf('T'); // Handle ISO string format
    if (tIdx > 0) {
      s = s.substring(0, tIdx);
    }

    // Replace all slashes with dashes to normalize separator
    s = s.replace(/\//g, '-');
    var parts = s.split('-');
    if (parts.length === 3) {
      var p0 = parts[0].trim();
      var p1 = parts[1].trim();
      var p2 = parts[2].trim();
      
      // Ensure zero padding for month and day
      if (p0.length === 1) p0 = '0' + p0;
      if (p1.length === 1) p1 = '0' + p1;
      if (p2.length === 1) p2 = '0' + p2;

      if (p2.length === 4) { // Format was DD-MM-YYYY
        return p2 + '-' + p1 + '-' + p0;
      }
      if (p0.length === 4) { // Format was YYYY-MM-DD
        return p0 + '-' + p1 + '-' + p2;
      }
    }
  }
  return "";
}

// Helper: Finds a sheet case-insensitively and trims whitespace
function getSheetByNameCaseInsensitive(ss, name) {
  var sheets = ss.getSheets();
  var target = name.toLowerCase().trim();
  for (var i = 0; i < sheets.length; i++) {
    var sheetName = sheets[i].getName().toLowerCase().trim();
    if (sheetName === target) {
      return sheets[i];
    }
  }
  return null;
}

// Helper: Normalizes AWB numbers across ALL data types (Number, Text, Float, Decimals, Scientific notation, Commas, Spaces, Quotes)
function normalizeAWB(val) {
  if (val === null || val === undefined) return "";
  
  // Fast-path: 99% of AWBs are already clean standard strings
  if (typeof val === 'string') {
    var trimmed = val.trim();
    if (!trimmed) return "";
    if (/^[A-Za-z0-9]+$/.test(trimmed)) return trimmed.toUpperCase();
  }

  // 1. If it's a number, handle precision safely
  if (typeof val === 'number') {
    if (!isNaN(val) && isFinite(val)) {
      if (Math.floor(val) === val) {
        val = val.toFixed(0);
      } else {
        val = String(val);
      }
    } else {
      return "";
    }
  }

  // 2. Convert to string and remove all whitespace, non-breaking spaces (\u00A0), zero-width characters, tabs, newlines
  var s = String(val).replace(/[\s\u00A0\u200B\uFEFF\r\n\t]+/g, "").trim();
  if (!s) return "";

  // 3. Remove surrounding quotes or apostrophes (e.g. '143719240075810 or "143719240075810")
  s = s.replace(/^['"`]+|['"`]+$/g, "");

  // 4. Remove commas (e.g. 143,719,240,075,810 -> 143719240075810)
  s = s.replace(/,/g, "");

  // 5. Handle scientific notation (e.g. 1.53619e+14 or 1.53619240075810E+14)
  if (/^[-+]?\d+(\.\d+)?[eE][-+]?\d+$/.test(s)) {
    var num = Number(s);
    if (!isNaN(num) && isFinite(num)) {
      s = num.toFixed(0);
    }
  }

  // 6. Remove trailing decimal zeros (e.g. 143719240075810.0, .00, .000)
  if (s.indexOf('.') !== -1) {
    var parts = s.split('.');
    if (/^0*$/.test(parts[1])) {
      s = parts[0];
    }
  }

  // 7. Uppercase standard letters (e.g. DEL123, BLUEDART456)
  return s.toUpperCase();
}

// Helper: Discovers sheets containing shipment charges (supports exact names, monthly tabs, or general charge sheets)
function findChargesSheets(ss) {
  var matched = [];
  var matchedNames = {};
  var ignoredNames = ["orders", "shipments", "warehouses", "couriers", "settings", "dashboard"];

  // Fast check: direct lookup for standard "Shipment Charges" sheet
  var direct = getSheetByNameCaseInsensitive(ss, "Shipment Charges");
  if (direct) {
    matched.push(direct);
    matchedNames[direct.getName()] = true;
  }

  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sheet = sheets[i];
    var name = sheet.getName().toLowerCase().trim();
    if (ignoredNames.indexOf(name) !== -1 || matchedNames[sheet.getName()]) continue;

    // Check sheet name for charge indicators (charges, august charges, courier billing, etc.)
    if (
      name.indexOf("charge") !== -1 ||
      name.indexOf("shipping") !== -1 ||
      name.indexOf("freight") !== -1 ||
      name.indexOf("billing") !== -1 ||
      name.indexOf("invoice") !== -1 ||
      name.indexOf("courier") !== -1
    ) {
      matchedNames[sheet.getName()] = true;
      matched.push(sheet);
    }
  }
  return matched;
}

/**
 * Diagnostic tool to inspect how charges are being read and matched.
 * Run this function from Apps Script Editor (select 'diagnoseCharges' and click 'Run').
 * View the results in the Execution Log (Ctrl + Enter).
 */
function diagnoseCharges() {
  var ss = getActiveSpreadsheetSafe();
  Logger.log("=== DIAGNOSE CHARGES START ===");

  var sheets = findChargesSheets(ss);
  Logger.log("Found " + sheets.length + " charges sheet(s):");
  for (var i = 0; i < sheets.length; i++) {
    Logger.log("  - Sheet Name: '" + sheets[i].getName() + "' (Rows: " + sheets[i].getLastRow() + ", Cols: " + sheets[i].getLastColumn() + ")");
    if (sheets[i].getLastRow() > 0) {
      var h = sheets[i].getRange(1, 1, 1, sheets[i].getLastColumn()).getValues()[0];
      Logger.log("    Headers: " + JSON.stringify(h));
    }
  }

  if (sheets.length === 0) {
    Logger.log("ERROR: No charges sheet found! Available sheets in workbook:");
    var all = ss.getSheets();
    for (var j = 0; j < all.length; j++) {
      Logger.log("  * " + all[j].getName());
    }
    return;
  }

  var rawData = getRawData();
  Logger.log("Total Shipments loaded in memory: " + rawData.shipments.length);
  Logger.log("Total Charges parsed from sheet(s): " + rawData.charges.length);

  if (rawData.charges.length > 0) {
    Logger.log("First 3 Parsed Charges:");
    for (var k = 0; k < Math.min(rawData.charges.length, 3); k++) {
      Logger.log("  [" + (k + 1) + "] AWB: '" + rawData.charges[k][0] + "' | Total: ₹" + rawData.charges[k][1] + " | Freight: ₹" + rawData.charges[k][2] + " | OrderID: '" + rawData.charges[k][5] + "'");
    }
  }

  if (rawData.shipments.length > 0) {
    Logger.log("First 3 Shipments:");
    for (var m = 0; m < Math.min(rawData.shipments.length, 3); m++) {
      Logger.log("  [" + (m + 1) + "] AWB: '" + rawData.shipments[m][2] + "' | Created: " + rawData.shipments[m][1] + " | OrderNum: " + rawData.shipments[m][0]);
    }
  }

  // Check matching rate (supports exact AWB and stripped-leading-zero AWB)
  var chargeMapAwb = {};
  var chargeMapOrd = {};
  var chargeMapShip = {};
  for (var c = 0; c < rawData.charges.length; c++) {
    var item = rawData.charges[c];
    var awb = item[0];
    if (awb) {
      chargeMapAwb[awb] = item;
      var strp = awb.replace(/^0+/, "");
      if (strp && strp !== awb) chargeMapAwb[strp] = item;
    }
    if (item[5]) chargeMapOrd[item[5].toLowerCase()] = item;
    if (item[6]) chargeMapShip[item[6]] = item;
  }

  var matchedCount = 0;
  var totalChargeSum = 0;
  var augustShipmentsCount = 0;
  var augustMatchedCount = 0;
  var augustChargesSum = 0;

  for (var s = 0; s < rawData.shipments.length; s++) {
    var ship = rawData.shipments[s];
    var created = String(ship[1] || "");
    var awb = ship[2];
    var awbStrp = awb ? awb.replace(/^0+/, "") : "";
    var ordId = String(ship[8] || "").toLowerCase();
    var ordNum = String(ship[0] || "").toLowerCase();
    var shipId = String(ship[9] || "");
    var isAugust = (created >= "2026-08-01" && created <= "2026-08-31");
    if (isAugust) augustShipmentsCount++;

    var match = (awb && chargeMapAwb[awb]) ||
                (awbStrp && chargeMapAwb[awbStrp]) ||
                (shipId && chargeMapShip[shipId]) ||
                (ordId && chargeMapOrd[ordId]) ||
                (ordNum && chargeMapOrd[ordNum]);

    if (match) {
      matchedCount++;
      var chg = parseFloat(match[1]) || 0;
      totalChargeSum += chg;

      if (isAugust) {
        augustMatchedCount++;
        augustChargesSum += chg;
      }
    }
  }

  Logger.log("--- DATA TYPE INSPECTION ---");
  var shipSheet = getSheetByNameCaseInsensitive(ss, "Shipments");
  if (shipSheet && shipSheet.getLastRow() > 1) {
    var rawShipAwb = shipSheet.getRange(2, 11).getValue();
    Logger.log("  Shipments Row 2 AWB: '" + rawShipAwb + "' | Raw Type: " + typeof rawShipAwb + " -> Normalized: '" + normalizeAWB(rawShipAwb) + "'");
  }
  if (sheets.length > 0 && sheets[0].getLastRow() > 1) {
    var rawChargeAwb = sheets[0].getRange(2, 1).getValue();
    Logger.log("  Charges Row 2 AWB: '" + rawChargeAwb + "' | Raw Type: " + typeof rawChargeAwb + " -> Normalized: '" + normalizeAWB(rawChargeAwb) + "'");
  }

  Logger.log("--- ALL TIME MATCH RESULTS ---");
  Logger.log("  Shipments Matched with Charges: " + matchedCount + " out of " + rawData.shipments.length);
  Logger.log("  Total Charges Sum: ₹" + totalChargeSum.toFixed(2));
  Logger.log("--- AUGUST (2026-08-01 to 2026-08-31) BREAKDOWN ---");
  Logger.log("  Total Shipments Created in August: " + augustShipmentsCount);
  Logger.log("  August Shipments Matched with Charges: " + augustMatchedCount);
  Logger.log("  August Matched Charges Sum: ₹" + augustChargesSum.toFixed(2));
  Logger.log("=== DIAGNOSE CHARGES END ===");
}

/** Read-only diagnostic for any date range selected in the Settings sheet. */
function diagnoseOrders() {
  var ss = getActiveSpreadsheetSafe();
  var settingsSheet = getSheetByNameCaseInsensitive(ss, "Settings");
  if (!settingsSheet || settingsSheet.getLastRow() < 2) throw new Error("Settings sheet is missing.");
  var settings = Object.create(null);
  settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues().forEach(function(row) {
    settings[String(row[0]).trim()] = row[1];
  });
  var from = formatCellDate(settings["Start Date (YYYY-MM-DD)"]);
  var rawEnd = settings["End Date (YYYY-MM-DD)"];
  var to = rawEnd ? formatCellDate(rawEnd) : formatDateString(new Date());
  if (!from || !to || from > to) throw new Error("Enter a valid Start Date and End Date in Settings.");
  var sheet = getSheetByNameCaseInsensitive(ss, "Orders");
  if (!sheet || sheet.getLastRow() < 2) throw new Error("Orders sheet is empty or missing.");
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  var report = summarizeOrderRange_(rows, from, to);
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * Read-only comparison for the reported October 2026 discrepancy.
 * Run from the Apps Script editor and copy the summary from the execution log.
 * No API calls, sheet writes, customer details or credentials are logged.
 */
function diagnoseOctoberOrders() {
  var ss = getActiveSpreadsheetSafe();
  var sheet = getSheetByNameCaseInsensitive(ss, "Orders");
  if (!sheet || sheet.getLastRow() < 2) throw new Error("Orders sheet is empty or missing.");
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  var report = summarizeOrderMonth_(rows, "2026-10");
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

function summarizeOrderMonth_(rows, month) {
  return summarizeOrderRange_(rows, month + "-01", month + "-31");
}

function summarizeOrderRange_(rows, from, to) {
  var ids = new Set(), numbers = new Set(), channelNumbers = new Set();
  var dashboardKeys = new Set(), itemKeys = new Set();
  var numberIds = Object.create(null), statuses = Object.create(null), channels = Object.create(null);
  var rowCount = 0, invalidDates = 0, blankNumbers = 0, invalidIds = 0;
  var duplicateItems = 0, unkeyedRows = 0;
  function valid(value) { return value && value !== "0" && value !== "null" && value !== "undefined"; }
  rows.forEach(function(row) {
    if (!row.some(function(value) { return value !== "" && value !== null; })) return;
    var number = String(row[2] || "").trim().toLowerCase();
    // Match getRawData: product deduplication precedes the browser date filter.
    var itemKey = orderItemKey_(row);
    var repeated = number && itemKeys.has(itemKey);
    if (number) itemKeys.add(itemKey);
    var date = formatCellDate(row[3]);
    if (!date) { invalidDates++; return; }
    if (date < from || date > to) return;
    rowCount++;
    var id = String(row[0] || "").trim().toLowerCase();
    var channel = String(row[1] || "").trim();
    if (valid(id)) ids.add(id); else invalidIds++;
    if (!number) { blankNumbers++; return; } // Dashboard also excludes these rows.
    numbers.add(number);
    channelNumbers.add(JSON.stringify([channel, number]));
    if (!numberIds[number]) numberIds[number] = new Set();
    if (valid(id)) numberIds[number].add(id);
    if (repeated) { duplicateItems++; return; }
    var key = valid(id) ? id : (valid(number) ? number : "");
    if (key && dashboardKeys.has(key)) return;
    if (key) dashboardKeys.add(key); else unkeyedRows++;
    var status = String(row[21] || "(blank)").trim();
    statuses[status] = (statuses[status] || 0) + 1;
    channels[channel || "(blank)"] = (channels[channel || "(blank)"] || 0) + 1;
  });
  var multiIdNumbers = Object.keys(numberIds).filter(function(number) { return numberIds[number].size > 1; });
  return {
    from: from,
    to: to,
    scope: "Orders sheet, Order Date, all couriers/payments/statuses/warehouses; not the live browser filters or cache",
    sheetProductRows: rowCount,
    distinctOrderIds: ids.size,
    distinctOrderNumbers: numbers.size,
    distinctChannelAndOrderNumbers: channelNumbers.size,
    expectedDashboardTotalWithDateFilterOnly: dashboardKeys.size + unkeyedRows,
    repeatedProductKeys: duplicateItems,
    orderNumbersWithMultipleOrderIds: multiIdNumbers.length,
    extraIdsWithinThoseOrderNumbers: multiIdNumbers.reduce(function(sum, number) { return sum + numberIds[number].size - 1; }, 0),
    rowsWithInvalidOrderId: invalidIds,
    rowsExcludedForBlankOrderNumber: blankNumbers,
    rowsWithUnparsedDateAcrossEntireSheet: invalidDates,
    countedOrdersBySheetStatus: statuses,
    countedOrdersByChannelId: channels,
    note: "Sheet status is shown before the dashboard's shipment-status enrichment. Repeated numbers can be legitimate across channels; do not merge them automatically."
  };
}

/**
 * Read-only status & RTO comparison diagnostic for September 2026.
 * Run from the Apps Script editor and copy the JSON output from the Execution Log.
 * No API calls, sheet writes, customer details, or credentials are logged.
 */
function diagnoseSeptemberComparison() {
  var report = summarizeStatusComparison_("2026-09-01", "2026-09-30");
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

/** Read-only status & RTO comparison diagnostic using Start Date / End Date from Settings. */
function diagnoseSettingsComparison() {
  var ss = getActiveSpreadsheetSafe();
  var settingsSheet = getSheetByNameCaseInsensitive(ss, "Settings");
  if (!settingsSheet || settingsSheet.getLastRow() < 2) throw new Error("Settings sheet is missing.");
  var settings = Object.create(null);
  settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues().forEach(function(row) {
    settings[String(row[0]).trim()] = row[1];
  });
  var from = formatCellDate(settings["Start Date (YYYY-MM-DD)"]);
  var rawEnd = settings["End Date (YYYY-MM-DD)"];
  var to = rawEnd ? formatCellDate(rawEnd) : formatDateString(new Date());
  if (!from || !to || from > to) throw new Error("Enter a valid Start Date and End Date in Settings.");
  var report = summarizeStatusComparison_(from, to);
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

function summarizeStatusComparison_(from, to) {
  var ss = getActiveSpreadsheetSafe();
  var ordersSheet = getSheetByNameCaseInsensitive(ss, "Orders");
  var shipmentsSheet = getSheetByNameCaseInsensitive(ss, "Shipments");
  if (!ordersSheet || ordersSheet.getLastRow() < 2) throw new Error("Orders sheet is empty or missing.");
  if (!shipmentsSheet || shipmentsSheet.getLastRow() < 2) throw new Error("Shipments sheet is empty or missing.");

  function validId(val) {
    if (!val) return false;
    var s = String(val).trim().toLowerCase();
    return s !== "" && s !== "undefined" && s !== "null" && s !== "0";
  }

  function validRto(val) {
    if (!val) return false;
    var s = String(val).trim().toLowerCase();
    return s !== "" && s !== "0" && s !== "null" && s !== "undefined" && s !== "none" && s !== "na" && s !== "n/a" && s !== "-";
  }

  function groupStatus(s) {
    s = String(s || "").toLowerCase().trim().replace(/[-_]/g, " ").replace(/\s+/g, " ");
    if (s.indexOf("cancel") !== -1 || s.indexOf("void") !== -1 || s.indexOf("delete") !== -1 || s.indexOf("reject") !== -1) return "Cancelled";
    if (s.indexOf("rto") !== -1 || s.indexOf("return") !== -1) return "RTO";
    if (/\b(undelivered|ndr|failed|exception|lost|damaged)\b/.test(s) || s.indexOf("not delivered") !== -1 || s.indexOf("delivery attempted") !== -1) return "Delivery Exception";
    if (s === "delivered" || s === "delivery done" || s === "shipment delivered") return "Delivered";
    if (s.indexOf("out for delivery") !== -1 || s.indexOf("ofd") !== -1) return "Out for Delivery";
    if (s.indexOf("transit") !== -1 || s.indexOf("reached") !== -1 || s.indexOf("rad") !== -1) return "In Transit";
    if (s.indexOf("picked") !== -1 || s.indexOf("dispatch") !== -1 || s.indexOf("shipped") !== -1 || s.indexOf("collect") !== -1) return "Picked Up";
    return "Pending Pickup";
  }

  function inc(obj, key) {
    var k = key || "(blank)";
    obj[k] = (obj[k] || 0) + 1;
  }

  // 1. Read & deduplicate Orders identically to getRawData() + applyFilters()
  var orderVals = ordersSheet.getRange(2, 1, ordersSheet.getLastRow() - 1, ordersSheet.getLastColumn()).getValues();
  var seenOrderItems = Object.create(null);
  var seenOrderKeys = Object.create(null);
  var ordersInRange = [];
  var allOrdersById = Object.create(null);
  var allOrdersByNum = Object.create(null);

  for (var i = 0; i < orderVals.length; i++) {
    var row = orderVals[i];
    var orderNum = String(row[2] || "").trim();
    if (!orderNum) continue;
    var itemKey = orderItemKey_(row);
    if (seenOrderItems[itemKey]) continue;
    seenOrderItems[itemKey] = true;

    var orderDate = formatCellDate(row[3]);
    var orderId = String(row[0] || "").trim();
    var orderStatus = String(row[21] || "").trim();
    var idKey = validId(orderId) ? orderId.toLowerCase() : "";
    var numKey = validId(orderNum) ? orderNum.toLowerCase() : "";

    var rec = {
      order_id: orderId,
      order_number: orderNum,
      order_date: orderDate,
      status: orderStatus
    };
    if (idKey) allOrdersById[idKey] = rec;
    if (numKey) allOrdersByNum[numKey] = rec;

    if (!orderDate || orderDate < from || orderDate > to) continue;
    var uniqKey = idKey || numKey;
    if (uniqKey) {
      if (seenOrderKeys[uniqKey]) continue;
      seenOrderKeys[uniqKey] = true;
    }
    ordersInRange.push(rec);
  }

  // 2. Read & deduplicate Shipments identically to getRawData(), plus RTO Status & RTO Initiate Date
  var shipVals = shipmentsSheet.getRange(1, 1, shipmentsSheet.getLastRow(), shipmentsSheet.getLastColumn()).getValues();
  var headers = shipVals[0];
  var colId = -1, colOrdId = -1, colOrdNum = -1, colCreated = -1, colStatus = -1, colRtoStatus = -1, colRtoDate = -1;
  for (var c = 0; c < headers.length; c++) {
    var h = String(headers[c] || "").toLowerCase().trim();
    if (colId === -1 && (h === "shipment id" || h === "shipment_id")) colId = c;
    else if (colOrdId === -1 && (h === "order id" || h === "order_id")) colOrdId = c;
    else if (colOrdNum === -1 && (h === "order number" || h === "order no" || h === "order_number")) colOrdNum = c;
    else if (colCreated === -1 && (h.indexOf("created") !== -1 || h.indexOf("order date") !== -1)) colCreated = c;
    else if (colRtoDate === -1 && h.indexOf("rto initiate") !== -1) colRtoDate = c;
    else if (colStatus === -1 && (h === "status" || h === "shipment status")) colStatus = c;
    else if (colRtoStatus === -1 && h === "rto status") colRtoStatus = c;
  }
  if (colId === -1) colId = 0;
  if (colOrdId === -1) colOrdId = 1;
  if (colOrdNum === -1) colOrdNum = 3;
  if (colCreated === -1) colCreated = 4;
  if (colRtoDate === -1) colRtoDate = 7;
  if (colStatus === -1) colStatus = 16;
  if (colRtoStatus === -1) colRtoStatus = 18;

  var seenShipIds = Object.create(null);
  var shipmentsById = Object.create(null);
  var shipmentsByNum = Object.create(null);
  var shipmentListsById = Object.create(null);
  var shipmentListsByNum = Object.create(null);

  var shipmentsInRangeCount = 0;
  var shipmentsFromOrdersOutsideRange = 0;
  var shipmentsWithoutOrderRow = 0;
  var shipmentGroupedByCreated = Object.create(null);
  var shipmentRawStatusByCreated = Object.create(null);
  var rtoFlaggedByCreated = Object.create(null);

  for (var j = 1; j < shipVals.length; j++) {
    var sr = shipVals[j];
    var sOrdNum = String(sr[colOrdNum] || "").trim();
    if (!sOrdNum) continue;
    var sId = String(sr[colId] || "").trim();
    if (sId) {
      if (seenShipIds[sId]) continue;
      seenShipIds[sId] = true;
    }

    var sOrdId = String(sr[colOrdId] || "").trim();
    var sCreated = formatCellDate(sr[colCreated]);
    var sStatus = String(sr[colStatus] || "").trim();
    var sRtoStatus = colRtoStatus < sr.length ? String(sr[colRtoStatus] || "").trim() : "";
    var sRtoDate = colRtoDate < sr.length ? formatCellDate(sr[colRtoDate]) : "";

    var sIdKey = validId(sOrdId) ? sOrdId.toLowerCase() : "";
    var sNumKey = validId(sOrdNum) ? sOrdNum.toLowerCase() : "";
    var linkedOrder = (sIdKey && allOrdersById[sIdKey]) || (sNumKey && allOrdersByNum[sNumKey]) || null;

    var shipRec = {
      shipment_id: sId,
      order_id: sOrdId,
      order_number: sOrdNum,
      created: sCreated,
      status: sStatus,
      rto_status: sRtoStatus,
      rto_date: sRtoDate
    };

    if (sIdKey) {
      shipmentsById[sIdKey] = shipRec;
      (shipmentListsById[sIdKey] || (shipmentListsById[sIdKey] = [])).push(shipRec);
    }
    if (sNumKey) {
      shipmentsByNum[sNumKey] = shipRec;
      (shipmentListsByNum[sNumKey] || (shipmentListsByNum[sNumKey] = [])).push(shipRec);
    }

    if (sCreated && sCreated >= from && sCreated <= to) {
      shipmentsInRangeCount++;
      if (!linkedOrder) shipmentsWithoutOrderRow++;
      else if (linkedOrder.order_date < from || linkedOrder.order_date > to) shipmentsFromOrdersOutsideRange++;

      var effectiveStatus = sStatus;
      if (linkedOrder) {
        var oLow = linkedOrder.status.toLowerCase();
        var sLow = sStatus.toLowerCase();
        if (oLow.indexOf("cancel") !== -1 || oLow.indexOf("void") !== -1 || sLow.indexOf("cancel") !== -1 || sLow.indexOf("void") !== -1) {
          effectiveStatus = "Cancelled";
        }
      }
      inc(shipmentGroupedByCreated, groupStatus(effectiveStatus));
      inc(shipmentRawStatusByCreated, (sStatus || "(blank)") + " | rto_status=" + (sRtoStatus || "(blank)"));
      if ((validRto(sRtoStatus) || sRtoDate) && groupStatus(effectiveStatus) !== "RTO") {
        inc(rtoFlaggedByCreated, (sStatus || "(blank)") + " | rto_status=" + (sRtoStatus || "(blank)"));
      }
    }
  }

  // 3. Compare Order-Date basis (mirrors enrichData for rawOrders)
  var ordersWithShipment = 0;
  var ordersWithoutShipment = 0;
  var ordersWithMultipleShipments = 0;
  var ordersShippedOutsideRange = 0;
  var orderGroupedCurrentEnrich = Object.create(null);
  var orderGroupedWithRtoCol = Object.create(null);
  var rawOrdersWithoutShipment = Object.create(null);
  var rawOrderVsShipExceptions = Object.create(null);

  for (var k = 0; k < ordersInRange.length; k++) {
    var o = ordersInRange[k];
    var oIdKey = validId(o.order_id) ? o.order_id.toLowerCase() : "";
    var oNumKey = validId(o.order_number) ? o.order_number.toLowerCase() : "";
    var s = (oIdKey && shipmentsById[oIdKey]) || (oNumKey && shipmentsByNum[oNumKey]) || null;
    var sList = (oIdKey && shipmentListsById[oIdKey]) || (oNumKey && shipmentListsByNum[oNumKey]) || [];
    if (sList.length > 1) ordersWithMultipleShipments++;

    var resolved = o.status;
    var resolvedWithRto = o.status;
    if (s) {
      ordersWithShipment++;
      if (s.created && (s.created < from || s.created > to)) ordersShippedOutsideRange++;
      var oStat = o.status.toLowerCase();
      var sStat = s.status.toLowerCase();
      if (oStat.indexOf("cancel") !== -1 || oStat.indexOf("void") !== -1 || sStat.indexOf("cancel") !== -1 || sStat.indexOf("void") !== -1) {
        resolved = "Cancelled";
        resolvedWithRto = "Cancelled";
      } else {
        if (s.status) resolved = s.status;
        if (validRto(s.rto_status) || s.rto_date) resolvedWithRto = validRto(s.rto_status) ? ("RTO - " + s.rto_status) : "RTO";
        else if (s.status) resolvedWithRto = s.status;
      }
      var grpCur = groupStatus(resolved);
      if (grpCur === "Delivery Exception") {
        inc(rawOrderVsShipExceptions, "order=" + (o.status || "(blank)") + " | ship=" + (s.status || "(blank)") + " | rto=" + (s.rto_status || "(blank)"));
      }
    } else {
      ordersWithoutShipment++;
      inc(rawOrdersWithoutShipment, o.status || "(blank)");
    }

    inc(orderGroupedCurrentEnrich, groupStatus(resolved));
    inc(orderGroupedWithRtoCol, groupStatus(resolvedWithRto));
  }

  return {
    from: from,
    to: to,
    ordersBasis: {
      totalOrdersInRange: ordersInRange.length,
      ordersWithShipment: ordersWithShipment,
      ordersWithoutShipment: ordersWithoutShipment,
      ordersWithMultipleShipments: ordersWithMultipleShipments,
      ordersShippedOutsideRange: ordersShippedOutsideRange,
      groupedCounts_CurrentEnrichLogic: orderGroupedCurrentEnrich,
      groupedCounts_IncludingRtoStatusCol: orderGroupedWithRtoCol,
      rawOrderStatuses_WhenNoShipment: rawOrdersWithoutShipment,
      deliveryExceptionsDetail: rawOrderVsShipExceptions
    },
    shipmentsCreatedBasis: {
      totalShipmentsCreatedInRange: shipmentsInRangeCount,
      shipmentsFromOrdersOutsideRange: shipmentsFromOrdersOutsideRange,
      shipmentsWithoutOrderRow: shipmentsWithoutOrderRow,
      groupedCounts_ByCreatedDate: shipmentGroupedByCreated,
      rawStatusAndRto_ByCreatedDate: shipmentRawStatusByCreated,
      shipmentsWithRtoFieldNotCountedAsRto: rtoFlaggedByCreated
    }
  };
}

/** Formats standard AWB columns as plain text. */
function formatAwbColumnsAsText() {
  var ss = getActiveSpreadsheetSafe();
  var shipSheet = getSheetByNameCaseInsensitive(ss, "Shipments");
  if (shipSheet && shipSheet.getLastRow() > 1) {
    shipSheet.getRange(2, 11, shipSheet.getLastRow() - 1, 1).setNumberFormat("@");
    Logger.log("Shipments sheet Column K (AWB) formatted as Plain Text (@)");
  }
  var chargeSheets = findChargesSheets(ss);
  for (var i = 0; i < chargeSheets.length; i++) {
    var cSheet = chargeSheets[i];
    if (cSheet.getLastRow() > 1) {
      cSheet.getRange(2, 1, cSheet.getLastRow() - 1, 1).setNumberFormat("@");
      Logger.log("Sheet '" + cSheet.getName() + "' Column A (AWB) formatted as Plain Text (@)");
    }
  }
  Logger.log("Formatting complete.");
}


function parseMoney_(value) {
  if (value === null || value === undefined || String(value).trim() === '') return null;
  var number = Number(String(value).replace(/[,₹\s]/g, ''));
  return isFinite(number) ? number : null;
}
