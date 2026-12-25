/**
 * ============================================================================
 * HomeStock — Google Apps Script 2-Way Multi-Phone Sync Backend
 * Personal Google Drive Account: simarpal1994@gmail.com
 * ============================================================================
 *
 * 2-MINUTE SETUP INSTRUCTIONS:
 * 1. Signed into Google as simarpal1994@gmail.com, upload "Home_Inventory_Master.xlsx"
 *    to Google Drive -> Open with Google Sheets -> File -> Save as Google Sheets
 *    (OR open https://sheets.new and name it "Home_Inventory_Master").
 * 2. In the top menu, click: Extensions -> Apps Script.
 * 3. Delete any default code in Code.gs and PASTE this entire file.
 * 4. Click Save (floppy disk icon).
 * 5. Click Deploy (top right) -> New deployment:
 *    - Select type (gear icon): Web app
 *    - Description: HomeStock Household Sync API
 *    - Execute as: Me (simarpal1994@gmail.com)
 *    - Who has access: Anyone
 * 6. Click Deploy, authorize permissions, and COPY the Web App URL (ends in /exec).
 * 7. Open your HomeStock app -> Drive Sync tab -> paste the URL -> Test & Save!
 *    Then scan the generated QR code with the second phone to pair it in 2 seconds.
 */

var INVENTORY_HEADERS = [
  'Item ID',
  'Item Name',
  'Icon',
  'Category',
  'Location',
  'Current Qty',
  'Unit',
  'Open Status',
  'Min Threshold',
  'Target Par',
  'Stock Status',
  'Pin To Shop',
  'In Cart',
  'Preferred Store',
  'Target Price ($)',
  'Brand / Notes',
  'Barcode',
  'Expiry Date',
  'Updated At'
];

var SHOPPING_HEADERS = [
  'Priority',
  'Item Name',
  'Category',
  'Location',
  'Current Qty',
  'Target Par',
  'Suggested Buy Qty',
  'Unit',
  'Preferred Store',
  'Target Price ($)',
  'Est. Subtotal ($)',
  'In Cart',
  'Brand / Notes'
];

var ACTIVITY_HEADERS = [
  'Log ID',
  'Timestamp',
  'Action',
  'Item Name',
  'Previous Qty',
  'Change',
  'New Qty',
  'Location',
  'Notes'
];

var META_HEADERS = [
  'Categories',
  'Locations',
  'Stores',
  'Units',
  'Sync Revision'
];

var OPEN_LABELS_TO_CODE = {
  'all sealed': 'sealed',
  'sealed': 'sealed',
  '1 open (full)': 'full',
  '1 open (mostly full)': 'full',
  'open: full': 'full',
  'full': 'full',
  '1 open (~half)': 'half',
  '1 open (~half left)': 'half',
  'open: ~half': 'half',
  'half': 'half',
  '1 open (nearly empty)': 'low',
  '1 open (nearly out)': 'low',
  'open: nearly out': 'low',
  'low': 'low'
};

var CODE_TO_OPEN_LABEL = {
  'sealed': 'All Sealed',
  'full': '1 Open (Full)',
  'half': '1 Open (~Half)',
  'low': '1 Open (Nearly Empty)'
};

function getTargetSpreadsheet(explicitId) {
  var ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss;
  } catch (e) {}

  if (explicitId && String(explicitId).length > 20) {
    try {
      ss = SpreadsheetApp.openById(String(explicitId));
      if (ss) return ss;
    } catch (e) {}
  }

  try {
    var files = DriveApp.getFilesByName('Home_Inventory_Master');
    while (files.hasNext()) {
      var f = files.next();
      if (f.getMimeType() === MimeType.GOOGLE_SHEETS) {
        return SpreadsheetApp.open(f);
      }
    }
  } catch (e) {}

  return null;
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'ping';
  var ss = getTargetSpreadsheet(e && e.parameter ? e.parameter.spreadsheetId : null);

  if (!ss) {
    return jsonOut({
      status: 'error',
      message: 'Could not locate Home_Inventory_Master Google Sheet. Paste Code.gs inside Extensions -> Apps Script of your Google Sheet.'
    });
  }

  ensureWorkbookStructure(ss);

  if (action === 'ping') {
    var invSheet = ss.getSheetByName('Inventory');
    var count = Math.max(0, invSheet.getLastRow() - 1);
    var rev = detectManualSheetEditsAndGetRevision(ss);
    return jsonOut({
      status: 'success',
      sheetName: ss.getName(),
      itemCount: count,
      revision: rev,
      message: 'Connected to "' + ss.getName() + '" (' + count + ' items)',
      timestamp: new Date().toISOString()
    });
  }

  if (action === 'pull') {
    var sinceRev = Number((e && e.parameter && e.parameter.sinceRevision) || 0);
    var currentRev = detectManualSheetEditsAndGetRevision(ss);

    if (sinceRev > 0 && sinceRev === currentRev) {
      return jsonOut({
        status: 'success',
        unchanged: true,
        sheetName: ss.getName(),
        revision: currentRev
      });
    }

    var snapshot = buildSnapshot(ss, currentRev);
    return jsonOut({
      status: 'success',
      unchanged: false,
      sheetName: ss.getName(),
      snapshot: snapshot
    });
  }

  return jsonOut({ status: 'error', message: 'Unsupported GET action: ' + action });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(12000);
  } catch (lockErr) {
    return jsonOut({
      status: 'error',
      message: 'Spreadsheet is busy syncing another change — will retry automatically.'
    });
  }

  try {
    var body = (e && e.postData && e.postData.contents) ? JSON.parse(e.postData.contents) : {};
    var ss = getTargetSpreadsheet(body.spreadsheetId);
    if (!ss) {
      return jsonOut({ status: 'error', message: 'Spreadsheet not found in Google Drive.' });
    }

    ensureWorkbookStructure(ss);

    // Reconcile any direct manual edits made in Google Sheets before applying incoming phone ops
    detectManualSheetEditsAndGetRevision(ss);

    var ops = Array.isArray(body.ops) ? body.ops : [];
    var processedIds = getProcessedOpIds();
    var items = readInventoryItems(ss);
    var meta = readMeta(ss);
    var newActivities = [];
    var mutated = false;

    for (var i = 0; i < ops.length; i++) {
      var op = ops[i];
      if (!op || !op.type) continue;
      if (op.opId && processedIds.indexOf(op.opId) !== -1) {
        continue; // Idempotent retry guard: already applied!
      }

      var result = applySingleOperation(op, items, meta, newActivities);
      items = result.items;
      meta = result.meta;
      if (result.changed) mutated = true;

      if (op.opId) {
        processedIds.push(op.opId);
      }
    }

    var nextRev = getCurrentRevision();
    if (mutated || ops.length > 0) {
      nextRev = bumpRevision();
      writeInventoryItems(ss, items);
      writeShoppingListView(ss, items);
      writeMeta(ss, meta, nextRev);
      if (newActivities.length > 0) {
        appendActivityRows(ss, newActivities);
      }
      saveSheetFingerprint(ss);
      saveProcessedOpIds(processedIds);

      if (body.autoMirrorXlsx !== false) {
        maybeMirrorXlsxInDrive(ss);
      }
    }

    var snapshot = buildSnapshot(ss, nextRev);
    return jsonOut({
      status: 'success',
      revision: nextRev,
      snapshot: snapshot
    });
  } catch (err) {
    return jsonOut({
      status: 'error',
      message: err.toString()
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

/* ============================================================================
 * Atomic Operation Processor
 * ============================================================================ */

function applySingleOperation(op, items, meta, newActivities) {
  var now = op.ts || new Date().toISOString();
  var changed = false;

  if (op.type === 'FULL_SEED') {
    if (Array.isArray(op.items)) {
      items = op.items.map(normalizeServerItem);
      changed = true;
    }
    if (op.meta) {
      meta = mergeMeta(meta, op.meta);
      changed = true;
    }
    newActivities.push({
      id: 'act_' + Utilities.getUuid().slice(0, 8),
      ts: now,
      action: 'Synced Catalog',
      itemName: items.length + ' household supplies',
      prevQty: '',
      delta: items.length,
      newQty: items.length,
      location: 'Google Drive',
      note: 'Full inventory synchronized'
    });
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'UPSERT_META' && op.meta) {
    meta = mergeMeta(meta, op.meta);
    return { items: items, meta: meta, changed: true };
  }

  if (op.type === 'ADJUST_QTY') {
    var idx = findItemIndex(items, op.itemId);
    if (idx >= 0) {
      var prev = items[idx];
      var prevQty = Number(prev.qty) || 0;
      var nextQty = round2(Math.max(0, prevQty + (Number(op.delta) || 0)));
      var actualDelta = round2(nextQty - prevQty);
      items[idx].qty = nextQty;
      items[idx].openStatus = nextQty <= 0 ? 'sealed' : (op.openStatus || prev.openStatus);
      if (op.inCart !== undefined) items[idx].inCart = Boolean(op.inCart);
      if (op.pinnedToShop !== undefined) items[idx].pinnedToShop = Boolean(op.pinnedToShop);
      items[idx].updatedAt = now;

      newActivities.push({
        id: 'act_' + Utilities.getUuid().slice(0, 8),
        ts: now,
        action: actualDelta >= 0 ? 'Restocked / Added' : 'Used / Consumed',
        itemName: items[idx].name,
        prevQty: prevQty,
        delta: actualDelta,
        newQty: nextQty,
        location: items[idx].location,
        note: op.note || ''
      });
      changed = true;
    }
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'SET_QTY') {
    var idxSet = findItemIndex(items, op.itemId);
    if (idxSet >= 0) {
      var prevItem = items[idxSet];
      var pQty = Number(prevItem.qty) || 0;
      var nQty = round2(Math.max(0, Number(op.qty) || 0));
      items[idxSet].qty = nQty;
      items[idxSet].openStatus = nQty <= 0 ? 'sealed' : (op.openStatus || prevItem.openStatus);
      items[idxSet].updatedAt = now;

      newActivities.push({
        id: 'act_' + Utilities.getUuid().slice(0, 8),
        ts: now,
        action: 'Set Quantity',
        itemName: prevItem.name,
        prevQty: pQty,
        delta: round2(nQty - pQty),
        newQty: nQty,
        location: prevItem.location,
        note: op.note || ''
      });
      changed = true;
    }
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'SET_OPEN_STATUS') {
    var idxOpen = findItemIndex(items, op.itemId);
    if (idxOpen >= 0) {
      items[idxOpen].openStatus = op.openStatus || 'sealed';
      items[idxOpen].updatedAt = now;
      changed = true;
    }
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'UPSERT_ITEM' && op.item) {
    var incoming = normalizeServerItem(op.item);
    var idxUp = findItemIndex(items, incoming.id);
    if (idxUp >= 0) {
      var oldQty = items[idxUp].qty;
      items[idxUp] = incoming;
      newActivities.push({
        id: 'act_' + Utilities.getUuid().slice(0, 8),
        ts: now,
        action: 'Updated Item',
        itemName: incoming.name,
        prevQty: oldQty,
        delta: round2(incoming.qty - oldQty),
        newQty: incoming.qty,
        location: incoming.location,
        note: incoming.notes || ''
      });
    } else {
      items.unshift(incoming);
      newActivities.push({
        id: 'act_' + Utilities.getUuid().slice(0, 8),
        ts: now,
        action: 'Added New Item',
        itemName: incoming.name,
        prevQty: 0,
        delta: incoming.qty,
        newQty: incoming.qty,
        location: incoming.location,
        note: incoming.category
      });
    }
    meta = mergeItemFieldsIntoMeta(meta, incoming);
    return { items: items, meta: meta, changed: true };
  }

  if (op.type === 'DELETE_ITEM') {
    var idxDel = findItemIndex(items, op.itemId);
    if (idxDel >= 0) {
      var removed = items.splice(idxDel, 1)[0];
      newActivities.push({
        id: 'act_' + Utilities.getUuid().slice(0, 8),
        ts: now,
        action: 'Deleted Item',
        itemName: removed.name,
        prevQty: removed.qty,
        delta: -removed.qty,
        newQty: 0,
        location: removed.location,
        note: 'Removed from inventory'
      });
      changed = true;
    }
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'TOGGLE_SHOP_PIN') {
    var idxPin = findItemIndex(items, op.itemId);
    if (idxPin >= 0) {
      items[idxPin].pinnedToShop = Boolean(op.pinnedToShop);
      if (op.inCart !== undefined) items[idxPin].inCart = Boolean(op.inCart);
      items[idxPin].updatedAt = now;
      changed = true;
    }
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'TOGGLE_IN_CART') {
    var idxCart = findItemIndex(items, op.itemId);
    if (idxCart >= 0) {
      items[idxCart].inCart = Boolean(op.inCart);
      if (op.buyQtyOverride !== undefined) items[idxCart].buyQtyOverride = op.buyQtyOverride;
      items[idxCart].updatedAt = now;
      changed = true;
    }
    return { items: items, meta: meta, changed: changed };
  }

  if (op.type === 'COMPLETE_SHOP' && Array.isArray(op.restocks)) {
    for (var r = 0; r < op.restocks.length; r++) {
      var entry = op.restocks[r];
      var idxShop = findItemIndex(items, entry.itemId);
      if (idxShop >= 0) {
        var addQty = round2(Number(entry.addQty) || 0);
        if (addQty <= 0) continue;
        var beforeQty = Number(items[idxShop].qty) || 0;
        var afterQty = round2(beforeQty + addQty);
        items[idxShop].qty = afterQty;
        items[idxShop].inCart = false;
        items[idxShop].pinnedToShop = false;
        items[idxShop].buyQtyOverride = null;
        if (beforeQty <= 0) items[idxShop].openStatus = 'sealed';
        items[idxShop].updatedAt = now;

        newActivities.push({
          id: 'act_' + Utilities.getUuid().slice(0, 8),
          ts: now,
          action: 'Shop Restock',
          itemName: items[idxShop].name,
          prevQty: beforeQty,
          delta: addQty,
          newQty: afterQty,
          location: items[idxShop].location,
          note: 'Bought +' + addQty + ' ' + items[idxShop].unit
        });
        changed = true;
      }
    }
    return { items: items, meta: meta, changed: changed };
  }

  return { items: items, meta: meta, changed: changed };
}

/* ============================================================================
 * Direct Spreadsheet Manual Edit Detection & Normalization
 * ============================================================================ */

function detectManualSheetEditsAndGetRevision(ss) {
  var props = PropertiesService.getScriptProperties();
  var savedFp = props.getProperty('SHEET_FINGERPRINT') || '';
  var currentFp = computeSheetFingerprint(ss);
  var rev = getCurrentRevision();

  if (currentFp !== savedFp) {
    // Normalize any newly typed rows in Inventory (e.g. missing Item ID or Stock Status)
    var items = readInventoryItems(ss);
    var meta = readMeta(ss);
    for (var i = 0; i < items.length; i++) {
      meta = mergeItemFieldsIntoMeta(meta, items[i]);
    }
    rev = bumpRevision();
    writeInventoryItems(ss, items);
    writeShoppingListView(ss, items);
    writeMeta(ss, meta, rev);
    saveSheetFingerprint(ss);
  }

  return rev;
}

function computeSheetFingerprint(ss) {
  var inv = ss.getSheetByName('Inventory');
  if (!inv || inv.getLastRow() <= 1) return 'EMPTY';
  var vals = inv.getRange(2, 1, inv.getLastRow() - 1, INVENTORY_HEADERS.length).getDisplayValues();
  var raw = JSON.stringify(vals);
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(digest);
}

function saveSheetFingerprint(ss) {
  var fp = computeSheetFingerprint(ss);
  PropertiesService.getScriptProperties().setProperty('SHEET_FINGERPRINT', fp);
}

function getCurrentRevision() {
  var r = Number(PropertiesService.getScriptProperties().getProperty('SYNC_REVISION') || 1);
  return r > 0 ? r : 1;
}

function bumpRevision() {
  var next = getCurrentRevision() + 1;
  PropertiesService.getScriptProperties().setProperty('SYNC_REVISION', String(next));
  return next;
}

function getProcessedOpIds() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty('PROCESSED_OPS');
    return raw ? JSON.parse(raw) : [];
  } catch (e) {
    return [];
  }
}

function saveProcessedOpIds(list) {
  var trimmed = list.slice(-160);
  PropertiesService.getScriptProperties().setProperty('PROCESSED_OPS', JSON.stringify(trimmed));
}

/* ============================================================================
 * Sheet Readers & Writers
 * ============================================================================ */

function ensureWorkbookStructure(ss) {
  var specs = [
    { name: 'Inventory', headers: INVENTORY_HEADERS, color: '#0d9488' },
    { name: 'Shopping_List', headers: SHOPPING_HEADERS, color: '#0284c7' },
    { name: 'Activity_Log', headers: ACTIVITY_HEADERS, color: '#334155' },
    { name: 'Settings_Meta', headers: META_HEADERS, color: '#475569' }
  ];

  for (var i = 0; i < specs.length; i++) {
    var sp = specs[i];
    var sh = ss.getSheetByName(sp.name);
    if (!sh) {
      sh = ss.insertSheet(sp.name);
      sh.getRange(1, 1, 1, sp.headers.length).setValues([sp.headers]);
      styleHeaderRow(sh, sp.headers.length, sp.color);
      if (sp.name === 'Inventory') {
        applyInventoryConditionalFormatting(sh);
      }
    } else if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, sp.headers.length).setValues([sp.headers]);
      styleHeaderRow(sh, sp.headers.length, sp.color);
    }
  }

  var blankSheet1 = ss.getSheetByName('Sheet1');
  if (blankSheet1 && ss.getSheets().length > 1 && blankSheet1.getLastRow() <= 1) {
    try {
      ss.deleteSheet(blankSheet1);
    } catch (e) {}
  }
}

function styleHeaderRow(sheet, colCount, bgHex) {
  var range = sheet.getRange(1, 1, 1, colCount);
  range.setFontWeight('bold');
  range.setBackground(bgHex);
  range.setFontColor('#ffffff');
  range.setVerticalAlignment('middle');
  sheet.setFrozenRows(1);
}

function applyInventoryConditionalFormatting(sheet) {
  try {
    var statusRange = sheet.getRange('K2:K500');
    var rules = [
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo('OUT OF STOCK')
        .setBackground('#fee2e2')
        .setFontColor('#b91c1c')
        .setBold(true)
        .setRanges([statusRange])
        .build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo('RUNNING LOW')
        .setBackground('#fef3c7')
        .setFontColor('#b45309')
        .setBold(true)
        .setRanges([statusRange])
        .build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo('STOCKED')
        .setBackground('#d1fae5')
        .setFontColor('#047857')
        .setBold(true)
        .setRanges([statusRange])
        .build()
    ];
    sheet.setConditionalFormatRules(rules);
  } catch (e) {}
}

function readInventoryItems(ss) {
  var sh = ss.getSheetByName('Inventory');
  if (!sh || sh.getLastRow() <= 1) return [];

  var data = sh.getRange(2, 1, sh.getLastRow() - 1, INVENTORY_HEADERS.length).getValues();
  var items = [];

  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    var name = String(row[1] || '').trim();
    if (!name) continue; // skip blank spreadsheet rows

    var id = String(row[0] || '').trim();
    if (!id) {
      id = 'itm_sheet_' + name.toLowerCase().replace(/[^a-z0-9]+/g, '_').slice(0, 22) + '_' + (r + 2);
    }

    var openRaw = String(row[7] || 'sealed').trim().toLowerCase();
    var openCode = OPEN_LABELS_TO_CODE[openRaw] || 'sealed';

    var expiryVal = row[17];
    if (expiryVal instanceof Date) {
      expiryVal = Utilities.formatDate(expiryVal, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    } else {
      expiryVal = String(expiryVal || '').trim().slice(0, 10);
    }

    var updatedVal = row[18];
    if (updatedVal instanceof Date) {
      updatedVal = updatedVal.toISOString();
    } else {
      updatedVal = String(updatedVal || new Date().toISOString());
    }

    items.push(
      normalizeServerItem({
        id: id,
        name: name,
        icon: String(row[2] || '📦').trim() || '📦',
        category: String(row[3] || 'Kitchen & Dishwashing').trim(),
        location: String(row[4] || 'Kitchen Pantry').trim(),
        qty: Number(row[5]) || 0,
        unit: String(row[6] || 'packs').trim(),
        openStatus: openCode,
        minQty: row[8] !== '' && row[8] !== null ? Number(row[8]) : 1,
        targetQty: row[9] !== '' && row[9] !== null ? Number(row[9]) : 2,
        pinnedToShop: parseBoolServer(row[11]),
        inCart: parseBoolServer(row[12]),
        store: String(row[13] || 'Any Store').trim(),
        targetPrice: row[14] !== '' && Number(row[14]) > 0 ? Number(row[14]) : '',
        notes: String(row[15] || '').trim(),
        barcode: String(row[16] || '').trim(),
        expiryDate: expiryVal,
        updatedAt: updatedVal
      })
    );
  }

  return items;
}

function writeInventoryItems(ss, items) {
  var sh = ss.getSheetByName('Inventory');
  var existingRows = sh.getLastRow();
  if (existingRows > 1) {
    sh.getRange(2, 1, existingRows - 1, INVENTORY_HEADERS.length).clearContent();
  }

  if (!items.length) return;

  var rows = items.map(function (it) {
    var status = computeStatusServer(it);
    var statusText = status === 'OUT' ? 'OUT OF STOCK' : status === 'LOW' ? 'RUNNING LOW' : 'STOCKED';
    return [
      it.id,
      it.name,
      it.icon || '📦',
      it.category,
      it.location,
      Number(it.qty) || 0,
      it.unit,
      CODE_TO_OPEN_LABEL[it.openStatus] || 'All Sealed',
      Number(it.minQty),
      Number(it.targetQty),
      statusText,
      it.pinnedToShop ? 'TRUE' : 'FALSE',
      it.inCart ? 'TRUE' : 'FALSE',
      it.store || 'Any Store',
      it.targetPrice !== '' && Number(it.targetPrice) > 0 ? Number(it.targetPrice) : '',
      it.notes || '',
      it.barcode || '',
      it.expiryDate || '',
      it.updatedAt || new Date().toISOString()
    ];
  });

  sh.getRange(2, 1, rows.length, INVENTORY_HEADERS.length).setValues(rows);
}

function writeShoppingListView(ss, items) {
  var sh = ss.getSheetByName('Shopping_List');
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, SHOPPING_HEADERS.length).clearContent();
  }

  var shopRows = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    var st = computeStatusServer(it);
    if (st === 'OK' && !it.pinnedToShop && !it.inCart) continue;

    var buyQty = Math.max(1, Math.ceil((Math.max(Number(it.targetQty) || 2, (Number(it.minQty) || 1) + 1) - (Number(it.qty) || 0)) * 2) / 2);
    if (it.buyQtyOverride && Number(it.buyQtyOverride) > 0) {
      buyQty = Number(it.buyQtyOverride);
    }
    var price = Number(it.targetPrice) || 0;

    shopRows.push([
      st === 'OUT' ? '1 - URGENT (OUT)' : st === 'LOW' ? '2 - LOW STOCK' : '3 - PINNED / SALE',
      it.name,
      it.category,
      it.location,
      Number(it.qty) || 0,
      Number(it.targetQty) || 2,
      buyQty,
      it.unit,
      it.store || 'Any Store',
      price > 0 ? price : '',
      price > 0 ? round2(price * buyQty) : '',
      it.inCart ? 'YES' : 'NO',
      it.notes || ''
    ]);
  }

  shopRows.sort(function (a, b) {
    return String(a[0]).localeCompare(String(b[0])) || String(a[1]).localeCompare(String(b[1]));
  });

  if (shopRows.length > 0) {
    sh.getRange(2, 1, shopRows.length, SHOPPING_HEADERS.length).setValues(shopRows);
  }
}

function appendActivityRows(ss, activities) {
  var sh = ss.getSheetByName('Activity_Log');
  var rows = activities.map(function (a) {
    return [
      a.id || ('act_' + Utilities.getUuid().slice(0, 8)),
      a.ts || new Date().toISOString(),
      a.action || 'Updated',
      a.itemName || '',
      a.prevQty !== undefined ? a.prevQty : '',
      a.delta !== undefined ? a.delta : '',
      a.newQty !== undefined ? a.newQty : '',
      a.location || '',
      a.note || ''
    ];
  });
  var startRow = sh.getLastRow() + 1;
  sh.getRange(startRow, 1, rows.length, ACTIVITY_HEADERS.length).setValues(rows);
}

function readRecentActivity(ss) {
  var sh = ss.getSheetByName('Activity_Log');
  if (!sh || sh.getLastRow() <= 1) return [];
  var total = sh.getLastRow() - 1;
  var take = Math.min(80, total);
  var startRow = sh.getLastRow() - take + 1;
  var data = sh.getRange(startRow, 1, take, ACTIVITY_HEADERS.length).getValues();
  var out = [];
  for (var i = data.length - 1; i >= 0; i--) {
    var r = data[i];
    out.push({
      id: String(r[0] || ''),
      ts: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ''),
      action: String(r[2] || ''),
      itemName: String(r[3] || ''),
      prevQty: r[4],
      delta: r[5],
      newQty: r[6],
      location: String(r[7] || ''),
      note: String(r[8] || '')
    });
  }
  return out;
}

function readMeta(ss) {
  var sh = ss.getSheetByName('Settings_Meta');
  var meta = { categories: [], locations: [], stores: [], units: [] };
  if (!sh || sh.getLastRow() <= 1) return meta;
  var data = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0]) meta.categories.push(String(data[i][0]).trim());
    if (data[i][1]) meta.locations.push(String(data[i][1]).trim());
    if (data[i][2]) meta.stores.push(String(data[i][2]).trim());
    if (data[i][3]) meta.units.push(String(data[i][3]).trim());
  }
  return meta;
}

function writeMeta(ss, meta, revision) {
  var sh = ss.getSheetByName('Settings_Meta');
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, META_HEADERS.length).clearContent();
  }
  var maxLen = Math.max(
    meta.categories.length,
    meta.locations.length,
    meta.stores.length,
    meta.units.length,
    1
  );
  var rows = [];
  for (var i = 0; i < maxLen; i++) {
    rows.push([
      meta.categories[i] || '',
      meta.locations[i] || '',
      meta.stores[i] || '',
      meta.units[i] || '',
      i === 0 ? revision : ''
    ]);
  }
  sh.getRange(2, 1, rows.length, META_HEADERS.length).setValues(rows);
}

function buildSnapshot(ss, revision) {
  return {
    sheetName: ss.getName(),
    revision: revision,
    items: readInventoryItems(ss),
    meta: readMeta(ss),
    activity: readRecentActivity(ss)
  };
}

/* ============================================================================
 * Optional Automatic .xlsx Excel File Mirror in Google Drive
 * ============================================================================ */

function maybeMirrorXlsxInDrive(ss) {
  try {
    var props = PropertiesService.getScriptProperties();
    var lastExportMs = Number(props.getProperty('LAST_XLSX_MIRROR_MS') || 0);
    var nowMs = new Date().getTime();
    // Throttle .xlsx binary mirror updates to at most once every 45 seconds
    if (nowMs - lastExportMs < 45000) return;

    var ssId = ss.getId();
    var url = 'https://docs.google.com/spreadsheets/d/' + ssId + '/export?format=xlsx';
    var token = ScriptApp.getOAuthToken();
    var response = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) return;

    var xlsxFileName = ss.getName().replace(/\.xlsx$/i, '') + '.xlsx';
    var blob = response.getBlob().setName(xlsxFileName);
    var ssFile = DriveApp.getFileById(ssId);
    var parents = ssFile.getParents();
    var folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

    var existing = folder.getFilesByName(xlsxFileName);
    if (existing.hasNext()) {
      var oldFile = existing.next();
      oldFile.setTrashed(true);
    }
    folder.createFile(blob);
    props.setProperty('LAST_XLSX_MIRROR_MS', String(nowMs));
  } catch (e) {
    // Non-critical optional mirror; primary Google Sheet sync already succeeded
  }
}

/* ============================================================================
 * Helpers
 * ============================================================================ */

function normalizeServerItem(raw) {
  var qty = round2(Math.max(0, Number(raw.qty) || 0));
  var minQty = round2(Math.max(0, Number(raw.minQty !== undefined ? raw.minQty : 1)));
  var targetQty = round2(Math.max(minQty + 1, Number(raw.targetQty) || (minQty + 1)));
  return {
    id: String(raw.id || ('itm_' + Utilities.getUuid().slice(0, 8))),
    name: String(raw.name || 'Unnamed Item').trim(),
    icon: String(raw.icon || '📦').trim() || '📦',
    category: String(raw.category || 'Kitchen & Dishwashing').trim(),
    location: String(raw.location || 'Kitchen Pantry').trim(),
    qty: qty,
    unit: String(raw.unit || 'packs').trim(),
    openStatus: qty <= 0 ? 'sealed' : (raw.openStatus || 'sealed'),
    minQty: minQty,
    targetQty: targetQty,
    pinnedToShop: Boolean(raw.pinnedToShop),
    inCart: Boolean(raw.inCart),
    buyQtyOverride: raw.buyQtyOverride ? round2(Number(raw.buyQtyOverride)) : null,
    store: String(raw.store || 'Any Store').trim(),
    targetPrice: raw.targetPrice !== '' && raw.targetPrice !== null && Number(raw.targetPrice) > 0 ? round2(Number(raw.targetPrice)) : '',
    notes: String(raw.notes || '').trim(),
    barcode: String(raw.barcode || '').trim(),
    expiryDate: String(raw.expiryDate || '').trim().slice(0, 10),
    updatedAt: String(raw.updatedAt || new Date().toISOString())
  };
}

function computeStatusServer(item) {
  var q = Number(item.qty) || 0;
  var m = Number(item.minQty !== undefined ? item.minQty : 1);
  if (q <= 0) return 'OUT';
  if (q <= m) return 'LOW';
  return 'OK';
}

function findItemIndex(items, id) {
  for (var i = 0; i < items.length; i++) {
    if (String(items[i].id) === String(id)) return i;
  }
  return -1;
}

function mergeMeta(a, b) {
  return {
    categories: uniqueStrings((a.categories || []).concat(b.categories || [])),
    locations: uniqueStrings((a.locations || []).concat(b.locations || [])),
    stores: uniqueStrings((a.stores || []).concat(b.stores || [])),
    units: uniqueStrings((a.units || []).concat(b.units || []))
  };
}

function mergeItemFieldsIntoMeta(meta, item) {
  return mergeMeta(meta, {
    categories: item.category ? [item.category] : [],
    locations: item.location ? [item.location] : [],
    stores: item.store ? [item.store] : [],
    units: item.unit ? [item.unit] : []
  });
}

function uniqueStrings(arr) {
  var seen = {};
  var out = [];
  for (var i = 0; i < arr.length; i++) {
    var v = String(arr[i] || '').trim();
    if (!v) continue;
    var k = v.toLowerCase();
    if (!seen[k]) {
      seen[k] = true;
      out.push(v);
    }
  }
  return out;
}

function parseBoolServer(val) {
  if (typeof val === 'boolean') return val;
  var s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1';
}

function round2(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
