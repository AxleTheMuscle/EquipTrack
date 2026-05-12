// ============================================================
//  EquipTrack — Google Apps Script Backend (v10 - Events)
//
//  WHAT'S NEW in v10:
//  - Events sheet: registry of all events/projects
//  - Event_Items sheet: junction table linking events to equipment
//  - New actions: checkInventoryAvailability, createEvent,
//    getEventData, updateEventItemStatus, closeEvent,
//    addEventItems, removeEventItem
//  - getAll now returns events list with status
//
//  SHEET STRUCTURE:
//  - "Master"       → add/edit raw equipment data freely
//  - "Equipment"    → managed by script (don't edit manually)
//  - "ActivityLog"  → auto-generated log of all changes
//  - "Events"       → event registry (auto-managed)
//  - "Event_Items"  → equipment-per-event (auto-managed)
//
//  SETUP STEPS:
//  1. Paste this code into Extensions → Apps Script → Save
//  2. Run setupMasterSheet() once manually (click ▶ Run button)
//  3. Deploy → New Deployment → Web App
//     Execute as: Me | Who has access: Anyone → Deploy → Authorize
//  4. Set up the trigger:
//     Clock icon (Triggers) → Add Trigger
//     Function: onSheetEdit | Event: From spreadsheet | On edit → Save
//  5. Copy the Web App URL into EquipTrack setup screen.
//
// ============================================================

var SHEET_MASTER    = 'Master';
var SHEET_EQ        = 'Equipment';
var SHEET_LOG       = 'ActivityLog';
var SHEET_EVENTS    = 'Events';
var SHEET_EVT_ITEMS = 'Event_Items';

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

function masterSheet() {
  return getOrCreate(SHEET_MASTER, [
    'Asset Tag', 'Category', 'Item Name', 'Description',
    'Serial', 'Status', 'Assigned To/Event', 'Location', 'Notes',
    'New Tag', 'Synced At'
  ]);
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
// Run once manually from the Apps Script editor.

function setupMasterSheet() {
  masterSheet();
  eqSheet();
  logSheet();
  eventsSheet();
  evtItemsSheet();

  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var msh = ss.getSheetByName(SHEET_MASTER);

  msh.getRange('J1:K1')
     .setBackground('#2d4a2d')
     .setFontColor('#90ee90')
     .setFontWeight('bold');

  msh.getRange('A1').setNote(
    'Fill in columns A–I for each equipment item.\n' +
    'Columns J (New Tag) and K (Synced At) are filled automatically.\n' +
    'Do NOT edit the Equipment, ActivityLog, Events, or Event_Items sheets directly.'
  );

  try {
    var eqProt  = ss.getSheetByName(SHEET_EQ).protect();
    var logProt = ss.getSheetByName(SHEET_LOG).protect();
    eqProt.setDescription('Managed by EquipTrack script');
    logProt.setDescription('Managed by EquipTrack script');
    eqProt.setWarningOnly(true);
    logProt.setWarningOnly(true);
  } catch(e) {}

  SpreadsheetApp.getUi().alert(
    'EquipTrack setup complete!\n\n' +
    '✓ Master sheet ready — add your equipment here\n' +
    '✓ Events & Event_Items sheets created\n' +
    '✓ Equipment & Log sheets protected\n\n' +
    'Next: Set up the onEdit trigger\n' +
    'Triggers icon → Add Trigger → onSheetEdit → On edit'
  );
}

// ── Helpers ───────────────────────────────────────────────────

function genTag(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return 'NT-001';
  var nums = data.slice(1).map(function(r) {
    var m = String(r[0]).match(/NT-(\d+)/);
    return m ? parseInt(m[1], 10) : 0;
  });
  return 'NT-' + String(Math.max.apply(null, nums) + 1).padStart(3, '0');
}

function ts() {
  return Utilities.formatDate(
    new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a'
  );
}

function addLog(newTag, itemName, action, details) {
  var s = logSheet();
  s.insertRowAfter(1);
  s.getRange(2, 1, 1, 5).setValues([[ts(), newTag, itemName, action, details]]);
}

function ok(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function fail(msg) { return ok({ error: msg }); }

function buildExistingSerials(sheetData) {
  var ex = {};
  sheetData.slice(1).forEach(function(r) {
    if (!String(r[0]).match(/^NT-\d+/)) return;
    var s = String(r[5] || '').toLowerCase().trim();
    if (s) ex[s] = true;
  });
  return ex;
}

function colIdx(ref) {
  if (ref === null || ref === undefined || ref === '') return -1;
  var s = String(ref).toUpperCase().trim();
  if (/^\d+$/.test(s)) return parseInt(s, 10) - 1;
  var n = 0;
  for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}

// ── onEdit Trigger ────────────────────────────────────────────

function onSheetEdit(e) {
  try {
    var sheet = e.range.getSheet();
    if (sheet.getName() !== SHEET_MASTER) return;
    var editedRow = e.range.getRow();
    if (editedRow <= 1) return;
    syncMasterToEquipment();
  } catch(err) {
    console.error('onSheetEdit error: ' + err.message);
  }
}

// ── Master → Equipment sync ───────────────────────────────────

function syncMasterToEquipment() {
  var ss     = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_MASTER);
  var eq     = eqSheet();
  if (!master) return;

  var masterData = master.getDataRange().getValues();
  var eqData     = eq.getDataRange().getValues();
  var exSerials  = buildExistingSerials(eqData);
  var STATUSES   = ['Available', 'Deployed', 'Maintenance', 'Retired'];
  var now        = ts();
  var toAppend   = [];
  var taggedRows = [];

  for (var i = 1; i < masterData.length; i++) {
    var r        = masterData[i];
    var itemName = String(r[2] || '').trim();
    var newTag   = String(r[9] || '').trim();
    if (!itemName || newTag.match(/^NT-\d+/)) continue;

    var assetTag    = String(r[0] || '').trim();
    var category    = String(r[1] || '').trim();
    var description = String(r[3] || '').trim();
    var serial      = String(r[4] || '').trim();
    var rawStatus   = String(r[5] || '').trim();
    var assigned    = String(r[6] || '').trim();
    var location    = String(r[7] || '').trim();
    var notes       = String(r[8] || '').trim();

    if (serial && exSerials[serial.toLowerCase()]) continue;

    var status = STATUSES.filter(function(s) {
      return s.toLowerCase() === rawStatus.toLowerCase();
    })[0] || 'Available';

    var tag = genTag(eq);

    toAppend.push([
      tag, assetTag, category, itemName,
      description, serial, status,
      assigned, location, notes, now, now
    ]);
    taggedRows.push({ row: i + 1, tag: tag });
    addLog(tag, itemName, 'Auto-synced',
      'Added from Master sheet. Category: ' + (category || '—') + ', Status: ' + status);
    if (serial) exSerials[serial.toLowerCase()] = true;
  }

  if (toAppend.length > 0) {
    var lastRow = eq.getLastRow();
    eq.getRange(lastRow + 1, 1, toAppend.length, 12).setValues(toAppend);
  }

  taggedRows.forEach(function(tr) {
    master.getRange(tr.row, 10, 1, 2).setValues([[tr.tag, now]]);
    master.getRange(tr.row, 1, 1, master.getLastColumn()).setBackground('#1a2e1a');
  });

  return toAppend.length;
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
    if (action === 'addItem')                    return handleAdd(body);
    if (action === 'updateItem')                 return handleUpdate(body);
    if (action === 'deleteItem')                 return handleDelete(body);
    if (action === 'updateStatus')               return handleStatus(body);
    if (action === 'addLog')                     return handleLog(body);
    if (action === 'getTabs')                    return handleGetTabs(body);
    if (action === 'previewImport')              return handlePreview(body);
    if (action === 'confirmImport')              return handleConfirm(body);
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
  var count = syncMasterToEquipment();
  return ok({ success: true, synced: count || 0 });
}

// ── getAll ────────────────────────────────────────────────────
// Equipment columns (0-based): 0=NewTag 1=AssetTag 2=Category 3=ItemName
// 4=Description 5=Serial 6=Status 7=Assigned 8=Location 9=Notes 10=CreatedAt 11=UpdatedAt

function handleGetAll() {
  var items = eqSheet().getDataRange().getValues().slice(1)
    .filter(function(r) { return String(r[0]).match(/^NT-/); })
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

  // Events columns: 0=EventID 1=EventName 2=PIC 3=Date 4=Slug 5=Status 6=Created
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

// ── addItem ───────────────────────────────────────────────────

function handleAdd(b) {
  var eq  = eqSheet();
  var tag = genTag(eq);
  var now = ts();

  eq.appendRow([
    tag, b.assetTag||'', b.category||'', b.itemName||'',
    b.description||'', b.serial||'', b.status||'Available',
    b.assigned||'', b.location||'', b.notes||'', now, now
  ]);

  var master = masterSheet();
  var mRow   = [
    b.assetTag||'', b.category||'', b.itemName||'', b.description||'',
    b.serial||'', b.status||'Available', b.assigned||'', b.location||'',
    b.notes||'', tag, now
  ];
  master.appendRow(mRow);
  master.getRange(master.getLastRow(), 1, 1, master.getLastColumn())
        .setBackground('#1a2e1a');

  addLog(tag, b.itemName, 'Added',
    'Category: ' + (b.category||'—') + ', Status: ' + (b.status||'Available'));
  return ok({ success: true, newTag: tag });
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
      syncUpdateToMaster(b.newTag, b);
      addLog(b.newTag, b.itemName||d[i][3], 'Edited',
        'Status: '+(b.status||d[i][6])+', Location: '+(b.location||d[i][8]||'—'));
      return ok({ success: true });
    }
  }
  return fail('Not found: ' + b.newTag);
}

function syncUpdateToMaster(newTag, b) {
  try {
    var ss     = SpreadsheetApp.getActiveSpreadsheet();
    var master = ss.getSheetByName(SHEET_MASTER);
    if (!master) return;
    var data = master.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][9]).trim() === newTag) {
        master.getRange(i+1, 1, 1, 9).setValues([[
          b.assetTag    !== undefined ? b.assetTag    : data[i][0],
          b.category    !== undefined ? b.category    : data[i][1],
          b.itemName    !== undefined ? b.itemName    : data[i][2],
          b.description !== undefined ? b.description : data[i][3],
          b.serial      !== undefined ? b.serial      : data[i][4],
          b.status      !== undefined ? b.status      : data[i][5],
          b.assigned    !== undefined ? b.assigned    : data[i][6],
          b.location    !== undefined ? b.location    : data[i][7],
          b.notes       !== undefined ? b.notes       : data[i][8]
        ]]);
        master.getRange(i+1, 11).setValue(ts());
        break;
      }
    }
  } catch(e) {}
}

// ── deleteItem ────────────────────────────────────────────────

function handleDelete(b) {
  var s = eqSheet(), d = s.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (d[i][0] === b.newTag) {
      var name = d[i][3];
      s.deleteRow(i + 1);
      try {
        var ss     = SpreadsheetApp.getActiveSpreadsheet();
        var master = ss.getSheetByName(SHEET_MASTER);
        if (master) {
          var md = master.getDataRange().getValues();
          for (var j = 1; j < md.length; j++) {
            if (String(md[j][9]).trim() === b.newTag) {
              master.getRange(j+1, 1, 1, master.getLastColumn())
                    .setBackground('#2e1a1a');
              break;
            }
          }
        }
      } catch(e) {}
      addLog(b.newTag, name, 'Deleted', 'Removed from inventory');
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
      syncUpdateToMaster(b.newTag, b);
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

// ── getTabs ───────────────────────────────────────────────────

function handleGetTabs(b) {
  var sheetId = b.sheetId || '';
  if (!sheetId) return fail('No Sheet ID provided.');
  var src;
  try { src = SpreadsheetApp.openById(sheetId); }
  catch(e) { return fail('Cannot open that Google Sheet. Set sharing to "Anyone with the link can view".'); }
  var tabs = src.getSheets().map(function(sheet) {
    var data    = sheet.getDataRange().getValues();
    var preview = data.slice(0, 3).map(function(row) {
      return row.map(function(cell) { return String(cell); });
    });
    return {
      name:    sheet.getName(),
      rows:    Math.max(0, sheet.getLastRow()-1),
      cols:    sheet.getLastColumn(),
      preview: preview
    };
  });
  return ok({ tabs: tabs });
}

// ── previewImport ─────────────────────────────────────────────

function handlePreview(b) {
  var sheetId   = b.sheetId   || '';
  var tabName   = b.tabName   || '';
  var colMap    = b.colMap    || {};
  var hasHeader = b.hasHeader !== false;

  if (!sheetId)         return fail('No Sheet ID provided.');
  if (!colMap.itemName) return fail('Item Name column mapping is required.');

  var src;
  try { src = SpreadsheetApp.openById(sheetId); }
  catch(e) { return fail('Cannot open that Google Sheet.'); }

  var tab = null;
  if (tabName) {
    tab = src.getSheetByName(tabName);
    if (!tab) {
      var all = src.getSheets();
      for (var s = 0; s < all.length; s++) {
        if (all[s].getName().toLowerCase() === tabName.toLowerCase()) { tab = all[s]; break; }
      }
    }
    if (!tab) {
      var names = src.getSheets().map(function(sh){ return '"'+sh.getName()+'"'; }).join(', ');
      return fail('Tab "'+tabName+'" not found. Available: '+names);
    }
  } else {
    tab = src.getSheets()[0];
  }

  var sourceRows = tab.getDataRange().getValues();
  var startRow   = hasHeader ? 1 : 0;
  var idx = {
    assetTag:    colIdx(colMap.assetTag),
    category:    colIdx(colMap.category),
    itemName:    colIdx(colMap.itemName),
    description: colIdx(colMap.description),
    serial:      colIdx(colMap.serial),
    status:      colIdx(colMap.status),
    assigned:    colIdx(colMap.assigned),
    location:    colIdx(colMap.location),
    notes:       colIdx(colMap.notes)
  };

  var exSerials = buildExistingSerials(eqSheet().getDataRange().getValues());
  var STATUSES  = ['Available','Deployed','Maintenance','Retired'];
  var toImport  = [], toSkip = [], totalSource = 0;

  for (var i = startRow; i < sourceRows.length; i++) {
    var row  = sourceRows[i];
    var name = idx.itemName >= 0 ? String(row[idx.itemName]||'').trim() : '';
    if (!name) continue;
    totalSource++;
    var serial = idx.serial >= 0 ? String(row[idx.serial]||'').trim() : '';
    var rec = {
      assetTag:    idx.assetTag    >= 0 ? String(row[idx.assetTag]   ||'').trim() : '',
      category:    idx.category    >= 0 ? String(row[idx.category]   ||'').trim() : '',
      itemName:    name,
      description: idx.description >= 0 ? String(row[idx.description]||'').trim() : '',
      serial:      serial,
      assigned:    idx.assigned    >= 0 ? String(row[idx.assigned]   ||'').trim() : '',
      location:    idx.location    >= 0 ? String(row[idx.location]   ||'').trim() : '',
      notes:       idx.notes       >= 0 ? String(row[idx.notes]      ||'').trim() : '',
      sourceRow:   i + 1
    };
    var rawSt = idx.status >= 0 ? String(row[idx.status]||'').trim() : '';
    rec.status = STATUSES.filter(function(st){
      return st.toLowerCase() === rawSt.toLowerCase();
    })[0] || 'Available';
    if (serial && exSerials[serial.toLowerCase()]) {
      rec.skipReason = 'Serial "'+serial+'" already exists';
      toSkip.push(rec);
    } else {
      toImport.push(rec);
      if (serial) exSerials[serial.toLowerCase()] = true;
    }
  }
  return ok({ toImport: toImport, toSkip: toSkip, totalSource: totalSource, tabUsed: tab.getName() });
}

// ── confirmImport ─────────────────────────────────────────────

function handleConfirm(b) {
  var rows = b.rows || [];
  if (!rows.length) return ok({ success: true, imported: 0, skipped: 0 });

  var eq        = eqSheet();
  var master    = masterSheet();
  var exSerials = buildExistingSerials(eq.getDataRange().getValues());
  var imported  = 0, skipped = 0;
  var now       = ts();
  var eqRows    = [], masterRows = [];

  rows.forEach(function(item) {
    var name   = String(item.itemName||'').trim();
    var serial = String(item.serial  ||'').trim();
    if (!name) { skipped++; return; }
    if (serial && exSerials[serial.toLowerCase()]) { skipped++; return; }

    var tag = genTag(eq);
    eqRows.push([
      tag, item.assetTag||'', item.category||'', name,
      item.description||'', serial, item.status||'Available',
      item.assigned||'', item.location||'', item.notes||'', now, now
    ]);
    masterRows.push([
      item.assetTag||'', item.category||'', name, item.description||'',
      serial, item.status||'Available', item.assigned||'', item.location||'',
      item.notes||'', tag, now
    ]);
    addLog(tag, name, 'Imported',
      'Bulk import. Category: '+(item.category||'—')+', Status: '+(item.status||'Available'));
    if (serial) exSerials[serial.toLowerCase()] = true;
    imported++;
  });

  if (eqRows.length > 0) {
    eq.getRange(eq.getLastRow()+1, 1, eqRows.length, 12).setValues(eqRows);
    var mLast = master.getLastRow();
    master.getRange(mLast+1, 1, masterRows.length, 11).setValues(masterRows);
    master.getRange(mLast+1, 1, masterRows.length, master.getLastColumn())
          .setBackground('#1a2e1a');
  }

  return ok({ success: true, imported: imported, skipped: skipped });
}

// ── checkInventoryAvailability ────────────────────────────────
// Finds available items by exact Item Name match (case-insensitive).
// Excludes any item already reserved in an active (non-Returned) event.
// Returns: { available: N, assigned: [NT-xxx, ...], allAvailable: [...] }

function handleCheckAvailability(b) {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var eq  = ss.getSheetByName(SHEET_EQ);
  var evi = ss.getSheetByName(SHEET_EVT_ITEMS);
  if (!eq) return fail('Equipment sheet not found.');

  // Build set of Asset Tags already in active event items
  // Event_Items cols: 0=EventID 1=AssetTag 2=AssetName 3=Status
  var reserved = {};
  if (evi && evi.getLastRow() > 1) {
    var eiData = evi.getDataRange().getValues();
    for (var i = 1; i < eiData.length; i++) {
      if ((eiData[i][3] || '').toLowerCase() !== 'returned') {
        reserved[String(eiData[i][1])] = true;
      }
    }
  }

  // Find Equipment rows matching the asset name and Available status
  // Equipment cols: 0=NewTag 1=AssetTag 2=Category 3=ItemName 4=Desc 5=Serial 6=Status
  var eqData     = eq.getDataRange().getValues();
  var searchName = (b.assetName || '').toLowerCase().trim();
  var available  = [];

  for (var r = 1; r < eqData.length; r++) {
    var itemName = String(eqData[r][3] || '').toLowerCase().trim();
    var status   = String(eqData[r][6] || '').trim();
    var assetTag = String(eqData[r][1] || '').trim();
    if (itemName === searchName && status === 'Available' && !reserved[assetTag]) {
      available.push(assetTag);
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
// Creates the event, populates Event_Items, marks Equipment as Deployed.
// body.event  = { eventName, pic, date, slug }
// body.items  = [{ assetTag: 'MHP-xxx', assetName: 'Tripod' }, ...]
//   Note: "assetTag" in the items array contains Asset Tag values (MHP-xxx).

function handleCreateEvent(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = eventsSheet();
  var eiSheet = evtItemsSheet();
  var eq      = ss.getSheetByName(SHEET_EQ);
  var evt     = b.event || {};
  var items   = b.items || [];

  if (!evt.eventName) return fail('Event Name is required.');
  if (!evt.slug)      return fail('Slug is required.');

  // Enforce slug uniqueness
  if (evSheet.getLastRow() > 1) {
    var existing = evSheet.getDataRange().getValues();
    for (var i = 1; i < existing.length; i++) {
      if (String(existing[i][4]) === evt.slug) {
        return fail('Slug "' + evt.slug + '" is already in use. Try a different Event Name.');
      }
    }
  }

  var eventId = 'EVT-' + Date.now();
  var now     = ts();
  // Events cols: EventID | EventName | PIC | Date | Slug | Status | Created
  evSheet.appendRow([eventId, evt.eventName, evt.pic||'', evt.date||'', evt.slug, 'Planning', now]);

  // Add items to Event_Items and update Equipment
  var eqData = eq ? eq.getDataRange().getValues() : [];
  items.forEach(function(item) {
    var assetTag  = String(item.assetTag  || ''); // frontend sends MHP-xxx as assetTag
    var assetName = String(item.assetName || '');

    // Event_Items cols: EventID | AssetTag | AssetName | Status
    eiSheet.appendRow([eventId, assetTag, assetName, 'Reserved']);

    // Mark Equipment as Deployed, assign to event
    for (var r = 1; r < eqData.length; r++) {
      if (String(eqData[r][1]).trim() === assetTag) {
        eq.getRange(r+1, 7).setValue('Deployed');       // col G = Status
        eq.getRange(r+1, 8).setValue(evt.eventName);    // col H = Assigned To/Event
        eq.getRange(r+1, 12).setValue(now);             // col L = UpdatedAt
        syncUpdateToMaster(String(eqData[r][0]), { status: 'Deployed', assigned: evt.eventName });
        break;
      }
    }
    addLog(assetTag, assetName, 'Reserved', 'Reserved for event: ' + evt.eventName);
  });

  return ok({ success: true, eventId: eventId });
}

// ── getEventData ──────────────────────────────────────────────
// Returns event details + enriched items list for the Mother Page.
// body.slug = event slug string

function handleGetEventData(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!evSheet) return fail('Events sheet not found. Run setupMasterSheet() first.');

  var slug    = String(b.slug || '').trim();
  var evData  = evSheet.getDataRange().getValues();
  // Events cols: 0=EventID 1=EventName 2=PIC 3=Date 4=Slug 5=Status 6=Created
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

  // Build Equipment lookup map: assetTag (MHP-xxx) → { itemName, serial }
  var eqMap = {};
  if (eq && eq.getLastRow() > 1) {
    var eqData = eq.getDataRange().getValues();
    // cols: 0=NewTag 1=AssetTag 3=ItemName 5=Serial
    for (var r = 1; r < eqData.length; r++) {
      var at = String(eqData[r][1]);
      eqMap[at] = {
        itemName: String(eqData[r][3] || ''),
        serial:   String(eqData[r][5] || '')
      };
    }
  }

  // Collect event items and enrich with Equipment data
  var items = [];
  if (eiSheet && eiSheet.getLastRow() > 1) {
    var eiData = eiSheet.getDataRange().getValues();
    // Event_Items cols: 0=EventID 1=AssetTag 2=AssetName 3=Status
    for (var j = 1; j < eiData.length; j++) {
      if (String(eiData[j][0]) !== eventId) continue;
      var assetTag  = String(eiData[j][1]);
      var assetName = String(eiData[j][2]);
      var itemSt    = String(eiData[j][3] || 'Reserved');
      var eqInfo    = eqMap[assetTag] || {};
      items.push({
        assetTag:  assetTag,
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
// Toggles one item's status (Reserved → Loaded → Returned).
// Also re-derives and updates the event's overall status.
// body = { eventId, assetTag (MHP-xxx), newStatus }

function handleUpdateEventItemStatus(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  if (!eiSheet || !evSheet) return fail('Events sheets not found.');

  var eventId   = String(b.eventId   || '');
  var assetTag  = String(b.assetTag  || ''); // Asset Tag (MHP-xxx)
  var newStatus = String(b.newStatus || '');

  // Update the item row
  var eiData  = eiSheet.getDataRange().getValues();
  // Event_Items cols: 0=EventID 1=AssetTag 2=AssetName 3=Status
  var updated = false;
  for (var i = 1; i < eiData.length; i++) {
    if (String(eiData[i][0]) === eventId && String(eiData[i][1]) === assetTag) {
      eiSheet.getRange(i+1, 4).setValue(newStatus); // col D = Status
      eiData[i][3] = newStatus;
      addLog(assetTag, eiData[i][2], 'Event Item ' + newStatus, 'Event: ' + eventId);
      updated = true;
      break;
    }
  }
  if (!updated) return fail('Event item not found.');

  // Derive new event status from all items
  var allItems = eiData.slice(1).filter(function(r) { return String(r[0]) === eventId; });
  var statuses = allItems.map(function(r) { return (r[3] || 'Reserved').toLowerCase(); });
  var evStatus = 'Planning';
  if (statuses.every(function(s) { return s === 'returned'; })) {
    evStatus = 'Closing';
  } else if (statuses.some(function(s) { return s === 'loaded' || s === 'returned'; })) {
    evStatus = 'Deployed';
  }

  // Update Events sheet status (col 6 = Status, 1-indexed)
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
// Adds items to an existing event from the dashboard.
// body = { eventId, items: [{assetTag: 'MHP-xxx', assetName}], eventName }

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
    var assetTag  = String(item.assetTag  || '');
    var assetName = String(item.assetName || '');
    eiSheet.appendRow([eventId, assetTag, assetName, 'Reserved']);

    for (var r = 1; r < eqData.length; r++) {
      if (String(eqData[r][1]).trim() === assetTag) {
        eq.getRange(r+1, 7).setValue('Deployed');
        eq.getRange(r+1, 8).setValue(eventName);
        eq.getRange(r+1, 12).setValue(now);
        syncUpdateToMaster(String(eqData[r][0]), { status: 'Deployed', assigned: eventName });
        break;
      }
    }
    addLog(assetTag, assetName, 'Reserved', 'Added to event: ' + eventName);
  });

  return ok({ success: true, added: newItems.length });
}

// ── removeEventItem ───────────────────────────────────────────
// Removes a Reserved item from an event and restores it to Available.
// body = { eventId, assetTag }

function handleRemoveEventItem(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!eiSheet) return fail('Event_Items sheet not found.');

  var eventId  = String(b.eventId  || '');
  var assetTag = String(b.assetTag || '');

  var eiData = eiSheet.getDataRange().getValues();
  // Event_Items cols: 0=EventID 1=AssetTag 2=AssetName 3=Status
  var removed = false;
  for (var i = eiData.length - 1; i >= 1; i--) {
    if (String(eiData[i][0]) === eventId && String(eiData[i][1]) === assetTag) {
      var itemStatus = String(eiData[i][3] || 'Reserved');
      if (itemStatus !== 'Reserved') {
        return fail('Only Reserved items can be removed. This item is ' + itemStatus + '.');
      }
      var assetName = String(eiData[i][2]);
      eiSheet.deleteRow(i + 1);

      // Restore Equipment to Available
      if (eq) {
        var eqData = eq.getDataRange().getValues();
        var now    = ts();
        for (var r = 1; r < eqData.length; r++) {
          if (String(eqData[r][1]).trim() === assetTag) {
            eq.getRange(r+1, 7).setValue('Available');
            eq.getRange(r+1, 8).setValue('');
            eq.getRange(r+1, 12).setValue(now);
            syncUpdateToMaster(String(eqData[r][0]), { status: 'Available', assigned: '' });
            break;
          }
        }
      }
      addLog(assetTag, assetName, 'Removed from Event', 'Removed from event: ' + eventId);
      removed = true;
      break;
    }
  }

  if (!removed) return fail('Item not found in this event.');
  return ok({ success: true });
}

// ── closeEvent ────────────────────────────────────────────────
// Marks event as Closed, all items as Returned, restores Equipment to Available.
// body = { eventId }

function handleCloseEvent(b) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var evSheet = ss.getSheetByName(SHEET_EVENTS);
  var eiSheet = ss.getSheetByName(SHEET_EVT_ITEMS);
  var eq      = ss.getSheetByName(SHEET_EQ);
  if (!evSheet || !eiSheet) return fail('Events sheets not found.');

  var eventId = String(b.eventId || '');

  // Mark event as Closed in Events sheet
  var evData    = evSheet.getDataRange().getValues();
  var eventName = '';
  for (var i = 1; i < evData.length; i++) {
    if (String(evData[i][0]) === eventId) {
      evSheet.getRange(i+1, 6).setValue('Closed'); // col F = Status
      eventName = String(evData[i][1]);
      break;
    }
  }

  // Set all Event_Items to Returned and collect Asset Tags
  var tagsToFree = [];
  var eiData = eiSheet.getDataRange().getValues();
  // Event_Items cols: 0=EventID 1=AssetTag 2=AssetName 3=Status
  for (var j = 1; j < eiData.length; j++) {
    if (String(eiData[j][0]) === eventId) {
      eiSheet.getRange(j+1, 4).setValue('Returned');
      tagsToFree.push(String(eiData[j][1]));
    }
  }

  // Restore Equipment to Available and clear assignment
  if (eq && tagsToFree.length > 0) {
    var eqData = eq.getDataRange().getValues();
    var now    = ts();
    // Equipment cols: 0=NewTag 1=AssetTag 3=ItemName 6(G)=Status 7(H)=Assigned 11(L)=UpdatedAt
    for (var r = 1; r < eqData.length; r++) {
      if (tagsToFree.indexOf(String(eqData[r][1])) >= 0) {
        eq.getRange(r+1, 7).setValue('Available'); // Status
        eq.getRange(r+1, 8).setValue('');          // Assigned To/Event
        eq.getRange(r+1, 12).setValue(now);        // UpdatedAt
        syncUpdateToMaster(String(eqData[r][0]), { status: 'Available', assigned: '' });
        addLog(String(eqData[r][1]), String(eqData[r][3]), 'Returned',
          'Event closed: ' + eventName);
      }
    }
  }

  return ok({ success: true });
}
