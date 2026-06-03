// ============================================================
//  EquipTrack — Google Apps Script Backend (v11)
//
//  SHEET STRUCTURE
//  - "Inventory 2026"  → source of truth for what items exist
//                        READ ONLY — script never touches this
//  - "Equipment"       → deployment tracking (managed by script)
//  - "ActivityLog"     → auto-generated log of all changes
//  - "Events"          → event registry (auto-managed)
//  - "Event_Items"     → equipment-per-event (auto-managed)
//
//  SYNC BEHAVIOUR
//  - When a new MHP-xxx row appears in Inventory 2026,
//    Equipment gets a matching row with status "Available"
//  - Inventory 2026 status (WORKING/LOSS/DAMAGE/SOLD) is
//    completely separate — never read or written by this script
//  - Equipment status (Available/Deployed/Maintenance/Retired)
//    is owned entirely by EquipTrack
//
//  SETUP
//  1. Paste into Extensions → Apps Script → Save
//  2. Run setupSheets() once manually
//  3. Deploy → New Deployment → Web App
//     Execute as: Me | Who has access: Anyone → Deploy → Authorize
//  4. Triggers → Add Trigger → onSheetEdit → On edit → Save
//  5. Paste the Web App URL into EquipTrack setup screen
//
// ============================================================

var SHEET_SOURCE    = 'INVENTORY 2026';   // read-only source
var SHEET_EQ        = 'Equipment';
var SHEET_LOG       = 'ActivityLog';
var SHEET_EVENTS    = 'Events';
var SHEET_EVT_ITEMS = 'Event_Items';

// ── Inventory 2026 column indices (0-based) ───────────────────
var INV_NEW_TAG   = 0;   // NEW TAG      (MHP-xxx)
var INV_OLD_TAG   = 1;   // OLD Asset Tag
var INV_NAME      = 2;   // Asset Name
var INV_SERIAL    = 3;   // Serial
var INV_MODEL     = 4;   // Model
var INV_CATEGORY  = 7;   // Category
var INV_NOTES     = 21;  // NOTES
var INV_BU        = 22;  // BUSINESS UNIT
var INV_LOCATION  = 23;  // Location

// ── Bootstrap ─────────────────────────────────────────────────

function getOrCreate(name, headers) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length)
         .setFontWeight('bold')
         .setBackground('#1e3a5f')
         .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function eqSheet() {
  return getOrCreate(SHEET_EQ, [
    'New Tag', 'Asset Tag', 'Category', 'Item Name',
    'Description', 'Serial', 'Status', 'Assigned To/Event',
    'Location', 'Notes', 'CreatedAt', 'UpdatedAt'
  ]);
}

function logSheet() {
  return getOrCreate(SHEET_LOG, [
    'Timestamp', 'New Tag', 'Item Name', 'Action', 'Details'
  ]);
}

function eventsSheet() {
  return getOrCreate(SHEET_EVENTS, [
    'Event ID', 'Event Name', 'PIC', 'Date', 'Slug', 'Status', 'Created'
  ]);
}

function evtItemsSheet() {
  return getOrCreate(SHEET_EVT_ITEMS, [
    'Event ID', 'Asset Tag', 'Asset Name', 'Status'
  ]);
}

// ── First-time setup ──────────────────────────────────────────

function setupSheets() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET_SOURCE)) {
    SpreadsheetApp.getUi().alert('Sheet "Inventory 2026" not found. Rename the tab to exactly "Inventory 2026" and try again.');
    return;
  }
  eqSheet();
  logSheet();
  eventsSheet();
  evtItemsSheet();
  SpreadsheetApp.getUi().alert('Sheets created.\n\nNow run initialSync() to pull items from Inventory 2026.');
}

// Run this once after setupSheets() to pull all existing Inventory 2026 rows into Equipment.
function initialSync() {
  var count = syncInventoryToEquipment();
  SpreadsheetApp.getUi().alert('Done! ' + count + ' items added to Equipment.\n\nNext: Triggers → Add Trigger → onSheetEdit → On edit');
}

// ── Helpers ───────────────────────────────────────────────────

function ts() {
  return Utilities.formatDate(
    new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a'
  );
}

function addLog(tag, itemName, action, details) {
  var s = logSheet();
  s.insertRowAfter(1);
  s.getRange(2, 1, 1, 5).setValues([[ts(), tag, itemName, action, details]]);
}

function ok(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function fail(msg) { return ok({ error: msg }); }

// ── onEdit Trigger ────────────────────────────────────────────
// Fires when any cell in the spreadsheet is edited.
// Only acts on Inventory 2026 edits — checks for new MHP rows.

// Run this once from the Apps Script editor to install the trigger.
// It will ask for authorization on first run — approve it.
function createTrigger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach(function(t) {
    var fn = t.getHandlerFunction();
    if (fn === 'onInventoryEdit' || fn === 'onInventoryChange') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onInventoryEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('onInventoryChange').forSpreadsheet(ss).onChange().create();
  SpreadsheetApp.getUi().alert('Triggers installed. Inventory 2026 will now sync to Equipment on edits and row deletions.');
}

function onInventoryEdit(e) {
  if (!e || !e.range) return;
  if (e.range.getSheet().getName() !== SHEET_SOURCE) return;
  if (e.range.getRow() <= 1) return;
  syncInventoryToEquipment();
}

// Fires on structural changes (row insert/delete). onChange has no sheet info
// so we always run a full sync — adds new rows and removes deleted ones.
function onInventoryChange(e) {
  if (!e) return;
  var type = e.changeType || '';
  if (type !== 'REMOVE_ROW' && type !== 'INSERT_ROW') return;
  syncInventoryToEquipment();
  syncRemovals();
}

// ── Inventory 2026 → Equipment sync ──────────────────────────
// Adds any MHP-xxx rows in Inventory 2026 that don't exist yet
// in Equipment. Never modifies Inventory 2026.

function syncInventoryToEquipment() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var inv = ss.getSheetByName(SHEET_SOURCE);
  var eq  = eqSheet();
  if (!inv) return 0;

  var invData = inv.getDataRange().getValues();
  var eqData  = eq.getDataRange().getValues();
  var now = ts();

  // Build set of tags already in Equipment
  var existing = {};
  for (var e = 1; e < eqData.length; e++) {
    existing[String(eqData[e][0]).trim()] = true;
  }

  var toAppend = [];
  var toLog    = [];

  for (var i = 1; i < invData.length; i++) {
    var r   = invData[i];
    var tag      = String(r[INV_NEW_TAG] || '').trim();
    var itemName = String(r[INV_NAME]   || '').trim();
    if (!tag || !itemName) continue;  // skip empty or partial rows
    if (existing[tag]) continue;
    var oldTag   = String(r[INV_OLD_TAG]  || '').trim();
    var serial   = String(r[INV_SERIAL]   || '').trim();
    var model    = String(r[INV_MODEL]    || '').trim();
    var category = String(r[INV_CATEGORY] || '').trim();
    var notes    = String(r[INV_NOTES]    || '').trim();
    var location = String(r[INV_LOCATION] || '').trim();
    var bu       = String(r[INV_BU]       || '').trim();

    toAppend.push([
      tag, oldTag, category, itemName,
      model, serial, 'Available',
      bu, location, notes, now, now
    ]);
    toLog.push([now, tag, itemName, 'Auto-synced', 'Added from Inventory 2026']);
    existing[tag] = true;
  }

  if (toAppend.length > 0) {
    // Batch write Equipment rows — one API call
    eq.getRange(eq.getLastRow() + 1, 1, toAppend.length, 12).setValues(toAppend);
    // Batch write log entries — one API call instead of N insertRowAfter calls
    var log = logSheet();
    log.insertRowsBefore(2, toLog.length);
    log.getRange(2, 1, toLog.length, 5).setValues(toLog);
  }

  return toAppend.length;
}

// Removes Equipment rows whose MHP tag no longer exists in INVENTORY 2026.
function syncRemovals() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var inv = ss.getSheetByName(SHEET_SOURCE);
  var eq  = ss.getSheetByName(SHEET_EQ);
  if (!inv || !eq || eq.getLastRow() <= 1) return 0;

  var invData = inv.getDataRange().getValues();
  var invTags = {};
  for (var i = 1; i < invData.length; i++) {
    var t = String(invData[i][INV_NEW_TAG] || '').trim();
    if (t) invTags[t] = true;
  }

  var eqData  = eq.getDataRange().getValues();
  var removed = 0;
  for (var r = eqData.length - 1; r >= 1; r--) {
    var eqTag = String(eqData[r][0] || '').trim();
    if (eqTag && !invTags[eqTag]) {
      eq.deleteRow(r + 1);
      removed++;
    }
  }
  return removed;
}

// ── Web App Router ────────────────────────────────────────────

function doGet(e) {
  try {
    var p      = e.parameter || {};
    var action = p.action    || '';
    var body   = {};
    if (p.payload) {
      try { body = JSON.parse(decodeURIComponent(p.payload)); } catch(ex) {}
    }

    if (action === 'ping')                       return ok({ pong: true, time: ts() });
    if (action === 'getAll')                     return handleGetAll();
    if (action === 'updateItem')                 return handleUpdate(body);
    if (action === 'deleteItem')                 return handleDelete(body);
    if (action === 'updateStatus')               return handleStatus(body);
    if (action === 'addLog')                     return handleLog(body);
    if (action === 'syncNow')                    return handleSyncNow();
    if (action === 'checkInventoryAvailability') return handleCheckAvailability(body);
    if (action === 'createEvent')                return handleCreateEvent(body);
    if (action === 'getEventData')               return handleGetEventData(body);
    if (action === 'updateEventItemStatus')      return handleUpdateEventItemStatus(body);
    if (action === 'closeEvent')                 return handleCloseEvent(body);
    if (action === 'addEventItems')              return handleAddEventItems(body);
    if (action === 'removeEventItem')            return handleRemoveEventItem(body);

    return fail('Unknown action: ' + action);
  } catch (ex) {
    return fail('Script error: ' + ex.message);
  }
}

function doPost(e) { return doGet(e); }

// ── syncNow ───────────────────────────────────────────────────

function handleSyncNow() {
  var count = syncInventoryToEquipment();
  return ok({ success: true, synced: count || 0 });
}

// ── getAll ────────────────────────────────────────────────────
// Equipment cols (0-based): 0=NewTag 1=AssetTag 2=Category 3=ItemName
// 4=Description 5=Serial 6=Status 7=Assigned 8=Location 9=Notes 10=CreatedAt 11=UpdatedAt

function handleGetAll() {
  var items = eqSheet().getDataRange().getValues().slice(1)
    .filter(function(r) { return String(r[0]).trim() !== ''; })
    .map(function(r) {
      return {
        newTag:      String(r[0]  || ''),
        assetTag:    String(r[1]  || ''),
        category:    String(r[2]  || ''),
        itemName:    String(r[3]  || ''),
        description: String(r[4]  || ''),
        serial:      String(r[5]  || ''),
        status:      String(r[6]  || 'Available'),
        assigned:    String(r[7]  || ''),
        location:    String(r[8]  || ''),
        notes:       String(r[9]  || ''),
        createdAt:   String(r[10] || ''),
        updatedAt:   String(r[11] || '')
      };
    });

  var logs = logSheet().getDataRange().getValues().slice(1)
    .filter(function(r) { return r[0] !== ''; })
    .map(function(r) {
      return {
        timestamp: String(r[0] || ''),
        newTag:    String(r[1] || ''),
        itemName:  String(r[2] || ''),
        action:    String(r[3] || ''),
        details:   String(r[4] || '')
      };
    });

  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  var events  = [];
  if (evSheet && evSheet.getLastRow() > 1) {
    var evData = evSheet.getDataRange().getValues();
    for (var i = 1; i < evData.length; i++) {
      if (!evData[i][0]) continue;
      events.push({
        eventId:   String(evData[i][0] || ''),
        eventName: String(evData[i][1] || ''),
        pic:       String(evData[i][2] || ''),
        date:      String(evData[i][3] || ''),
        slug:      String(evData[i][4] || ''),
        status:    String(evData[i][5] || 'Planning'),
        created:   String(evData[i][6] || '')
      });
    }
  }

  return ok({ equipment: items, log: logs, events: events });
}

// ── updateItem ────────────────────────────────────────────────

function handleUpdate(b) {
  var s = eqSheet(), d = s.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (d[i][0] === b.newTag) {
      s.getRange(i+1, 2, 1, 10).setValues([[
        b.assetTag    !== undefined ? b.assetTag    : d[i][1],
        b.category    !== undefined ? b.category    : d[i][2],
        b.itemName    !== undefined ? b.itemName    : d[i][3],
        b.description !== undefined ? b.description : d[i][4],
        b.serial      !== undefined ? b.serial      : d[i][5],
        b.status      !== undefined ? b.status      : d[i][6],
        b.assigned    !== undefined ? b.assigned    : d[i][7],
        b.location    !== undefined ? b.location    : d[i][8],
        b.notes       !== undefined ? b.notes       : d[i][9],
        ts()
      ]]);
      addLog(b.newTag, b.itemName||d[i][3], 'Edited',
        'Status: '+(b.status||d[i][6])+', Location: '+(b.location||d[i][8]||'—'));
      return ok({ success: true });
    }
  }
  return fail('Not found: ' + b.newTag);
}

// ── deleteItem ────────────────────────────────────────────────

function handleDelete(b) {
  var s = eqSheet(), d = s.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (d[i][0] === b.newTag) {
      var name = d[i][3];
      s.deleteRow(i + 1);
      addLog(b.newTag, name, 'Deleted', 'Removed from Equipment');
      return ok({ success: true });
    }
  }
  return fail('Not found: ' + b.newTag);
}

// ── updateStatus ──────────────────────────────────────────────

function handleStatus(b) {
  var s = eqSheet(), d = s.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (d[i][0] === b.newTag) {
      var old = d[i][6];
      s.getRange(i+1, 7, 1, 6).setValues([[
        b.status   !== undefined ? b.status   : d[i][6],
        b.assigned !== undefined ? b.assigned : d[i][7],
        b.location !== undefined ? b.location : d[i][8],
        b.notes    !== undefined
          ? (d[i][9] ? d[i][9]+'\n'+b.notes : b.notes)
          : d[i][9],
        d[i][10], ts()
      ]]);
      addLog(b.newTag, d[i][3], 'Status Update',
        old+' → '+b.status+'. Location: '+(b.location||d[i][8]||'—')+
        (b.notes ? '. '+b.notes : ''));
      return ok({ success: true });
    }
  }
  return fail('Not found: ' + b.newTag);
}

// ── addLog ────────────────────────────────────────────────────

function handleLog(b) {
  addLog(b.newTag||'', b.itemName||'', b.action||'', b.details||'');
  return ok({ success: true });
}

// ── checkInventoryAvailability ────────────────────────────────

function handleCheckAvailability(b) {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var eq  = ss.getSheetByName(SHEET_EQ);
  var evi = ss.getSheetByName(SHEET_EVT_ITEMS);
  if (!eq) return fail('Equipment sheet not found.');

  // Build set of tags already reserved in an active event
  var reserved = {};
  if (evi && evi.getLastRow() > 1) {
    var eiData = evi.getDataRange().getValues();
    for (var i = 1; i < eiData.length; i++) {
      if ((eiData[i][3] || '').toLowerCase() !== 'returned') {
        reserved[String(eiData[i][1])] = true;
      }
    }
  }

  var eqData     = eq.getDataRange().getValues();
  var searchName = (b.assetName || '').toLowerCase().trim();
  var available  = [];

  for (var r = 1; r < eqData.length; r++) {
    var itemName = String(eqData[r][3] || '').toLowerCase().trim();
    var status   = String(eqData[r][6] || '').trim();
    var tag      = String(eqData[r][0] || '').trim(); // MHP-xxx is col 0 (New Tag)
    if (itemName === searchName && status === 'Available' && !reserved[tag]) {
      available.push(tag);
    }
  }

  var qty = Math.max(1, parseInt(b.qty) || 1);
  return ok({
    available:    available.length,
    assigned:     available.slice(0, qty),
    allAvailable: available
  });
}

// ── createEvent ───────────────────────────────────────────────

function handleCreateEvent(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = eventsSheet();
  var eiSheet = evtItemsSheet();
  var eq      = ss.getSheetByName(SHEET_EQ);
  var evt     = b.event || {};
  var items   = b.items || [];

  if (!evt.eventName) return fail('Event Name is required.');
  if (!evt.slug)      return fail('Slug is required.');

  if (evSheet.getLastRow() > 1) {
    var existing = evSheet.getDataRange().getValues();
    for (var i = 1; i < existing.length; i++) {
      if (String(existing[i][4]) === evt.slug) {
        return fail('Slug "' + evt.slug + '" is already in use.');
      }
    }
  }

  var eventId = 'EVT-' + Date.now();
  var now     = ts();
  evSheet.appendRow([eventId, evt.eventName, evt.pic||'', evt.date||'', evt.slug, 'Planning', now]);

  var eqData = eq ? eq.getDataRange().getValues() : [];
  items.forEach(function(item) {
    var tag       = String(item.assetTag  || '');
    var assetName = String(item.assetName || '');
    eiSheet.appendRow([eventId, tag, assetName, 'Reserved']);

    for (var r = 1; r < eqData.length; r++) {
      if (String(eqData[r][0]).trim() === tag) {   // match on New Tag (col 0)
        eq.getRange(r+1, 7).setValue('Deployed');
        eq.getRange(r+1, 8).setValue(evt.eventName);
        eq.getRange(r+1, 12).setValue(now);
        break;
      }
    }
    addLog(tag, assetName, 'Reserved', 'Reserved for event: ' + evt.eventName);
  });

  return ok({ success: true, eventId: eventId });
}

// ── getEventData ──────────────────────────────────────────────

function handleGetEventData(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!evSheet) return fail('Events sheet not found. Run setupSheets() first.');

  var slug     = String(b.slug || '').trim();
  var evData   = evSheet.getDataRange().getValues();
  var eventRow = null, eventId = '';
  for (var i = 1; i < evData.length; i++) {
    if (String(evData[i][4]) === slug) {
      eventRow = evData[i];
      eventId  = String(evData[i][0]);
      break;
    }
  }
  if (!eventRow) return fail('Event "' + slug + '" not found.');

  var event = {
    eventId:   eventId,
    eventName: String(eventRow[1] || ''),
    pic:       String(eventRow[2] || ''),
    date:      String(eventRow[3] || ''),
    slug:      String(eventRow[4] || ''),
    status:    String(eventRow[5] || 'Planning'),
    created:   String(eventRow[6] || '')
  };

  // Build Equipment lookup by New Tag (col 0 = MHP-xxx)
  var eqMap = {};
  if (eq && eq.getLastRow() > 1) {
    var eqData = eq.getDataRange().getValues();
    for (var r = 1; r < eqData.length; r++) {
      var t = String(eqData[r][0]);
      eqMap[t] = {
        itemName: String(eqData[r][3] || ''),
        serial:   String(eqData[r][5] || '')
      };
    }
  }

  var items = [];
  if (eiSheet && eiSheet.getLastRow() > 1) {
    var eiData = eiSheet.getDataRange().getValues();
    for (var j = 1; j < eiData.length; j++) {
      if (String(eiData[j][0]) !== eventId) continue;
      var tag       = String(eiData[j][1]);
      var assetName = String(eiData[j][2]);
      var itemSt    = String(eiData[j][3] || 'Reserved');
      var eqInfo    = eqMap[tag] || {};
      items.push({
        assetTag:  tag,
        assetName: assetName,
        itemName:  eqInfo.itemName || assetName,
        serial:    eqInfo.serial   || '',
        status:    itemSt
      });
    }
  }

  return ok({ event: event, items: items });
}

// ── updateEventItemStatus ─────────────────────────────────────

function handleUpdateEventItemStatus(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  if (!eiSheet || !evSheet) return fail('Events sheets not found.');

  var eventId   = String(b.eventId   || '');
  var tag       = String(b.assetTag  || '');
  var newStatus = String(b.newStatus || '');

  var eiData  = eiSheet.getDataRange().getValues();
  var updated = false;
  for (var i = 1; i < eiData.length; i++) {
    if (String(eiData[i][0]) === eventId && String(eiData[i][1]) === tag) {
      eiSheet.getRange(i+1, 4).setValue(newStatus);
      eiData[i][3] = newStatus;
      addLog(tag, eiData[i][2], 'Event Item ' + newStatus, 'Event: ' + eventId);
      updated = true;
      break;
    }
  }
  if (!updated) return fail('Event item not found.');

  var allItems = eiData.slice(1).filter(function(r) { return String(r[0]) === eventId; });
  var statuses = allItems.map(function(r) { return (r[3] || 'Reserved').toLowerCase(); });
  var evStatus = 'Planning';
  if (statuses.every(function(s) { return s === 'returned'; })) {
    evStatus = 'Closing';
  } else if (statuses.some(function(s) { return s === 'loaded' || s === 'returned'; })) {
    evStatus = 'Deployed';
  }

  var evData = evSheet.getDataRange().getValues();
  for (var j = 1; j < evData.length; j++) {
    if (String(evData[j][0]) === eventId) {
      evSheet.getRange(j+1, 6).setValue(evStatus);
      break;
    }
  }

  return ok({ success: true, eventStatus: evStatus });
}

// ── addEventItems ─────────────────────────────────────────────

function handleAddEventItems(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!eiSheet) return fail('Event_Items sheet not found.');

  var eventId   = String(b.eventId   || '');
  var eventName = String(b.eventName || '');
  var newItems  = b.items || [];
  if (!eventId || !newItems.length) return fail('eventId and items are required.');

  var eqData = eq ? eq.getDataRange().getValues() : [];
  var now    = ts();

  newItems.forEach(function(item) {
    var tag       = String(item.assetTag  || '');
    var assetName = String(item.assetName || '');
    eiSheet.appendRow([eventId, tag, assetName, 'Reserved']);

    for (var r = 1; r < eqData.length; r++) {
      if (String(eqData[r][0]).trim() === tag) {
        eq.getRange(r+1, 7).setValue('Deployed');
        eq.getRange(r+1, 8).setValue(eventName);
        eq.getRange(r+1, 12).setValue(now);
        break;
      }
    }
    addLog(tag, assetName, 'Reserved', 'Added to event: ' + eventName);
  });

  return ok({ success: true, added: newItems.length });
}

// ── removeEventItem ───────────────────────────────────────────

function handleRemoveEventItem(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!eiSheet) return fail('Event_Items sheet not found.');

  var eventId = String(b.eventId  || '');
  var tag     = String(b.assetTag || '');

  var eiData  = eiSheet.getDataRange().getValues();
  var removed = false;
  for (var i = eiData.length - 1; i >= 1; i--) {
    if (String(eiData[i][0]) === eventId && String(eiData[i][1]) === tag) {
      var itemStatus = String(eiData[i][3] || 'Reserved');
      if (itemStatus !== 'Reserved') {
        return fail('Only Reserved items can be removed. This item is ' + itemStatus + '.');
      }
      var assetName = String(eiData[i][2]);
      eiSheet.deleteRow(i + 1);

      if (eq) {
        var eqData = eq.getDataRange().getValues();
        var now    = ts();
        for (var r = 1; r < eqData.length; r++) {
          if (String(eqData[r][0]).trim() === tag) {
            eq.getRange(r+1, 7).setValue('Available');
            eq.getRange(r+1, 8).setValue('');
            eq.getRange(r+1, 12).setValue(now);
            break;
          }
        }
      }
      addLog(tag, assetName, 'Removed from Event', 'Removed from event: ' + eventId);
      removed = true;
      break;
    }
  }

  if (!removed) return fail('Item not found in this event.');
  return ok({ success: true });
}

// ── closeEvent ────────────────────────────────────────────────

function handleCloseEvent(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!evSheet || !eiSheet) return fail('Events sheets not found.');

  var eventId = String(b.eventId || '');

  var evData    = evSheet.getDataRange().getValues();
  var eventName = '';
  for (var i = 1; i < evData.length; i++) {
    if (String(evData[i][0]) === eventId) {
      evSheet.getRange(i+1, 6).setValue('Closed');
      eventName = String(evData[i][1]);
      break;
    }
  }

  var tagsToFree = [];
  var eiData = eiSheet.getDataRange().getValues();
  for (var j = 1; j < eiData.length; j++) {
    if (String(eiData[j][0]) === eventId) {
      eiSheet.getRange(j+1, 4).setValue('Returned');
      tagsToFree.push(String(eiData[j][1]));
    }
  }

  if (eq && tagsToFree.length > 0) {
    var eqData = eq.getDataRange().getValues();
    var now    = ts();
    for (var r = 1; r < eqData.length; r++) {
      if (tagsToFree.indexOf(String(eqData[r][0])) >= 0) {
        eq.getRange(r+1, 7).setValue('Available');
        eq.getRange(r+1, 8).setValue('');
        eq.getRange(r+1, 12).setValue(now);
        addLog(String(eqData[r][0]), String(eqData[r][3]), 'Returned',
          'Event closed: ' + eventName);
      }
    }
  }

  return ok({ success: true });
}
