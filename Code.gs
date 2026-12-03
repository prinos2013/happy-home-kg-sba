/**
 * Prinesther Happy Home Preparatory School — Nursery & KG Report Card Cloud Sync Backend (v1)
 * Smart Multi-Device Merge + Concurrency Lock
 * Paste into Google Sheets -> Extensions -> Apps Script -> Deploy -> Manage deployments -> Edit -> New Version
 * Execute as: Me | Who has access: Anyone
 */

function readDbFromSheet_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return null;
  var chunkCount = Number(sheet.getRange(1, 2).getValue() || 1);
  if (chunkCount < 1) return null;
  var values = sheet.getRange(2, 1, chunkCount, 1).getValues();
  var jsonStr = values.map(function(r) { return r[0]; }).join('');
  if (!jsonStr) return null;
  return JSON.parse(jsonStr);
}

function writeDbToSheet_(sheet, dbObj) {
  var jsonStr = JSON.stringify(dbObj);
  var chunkSize = 45000; // Google Sheets single-cell limit is 50,000 chars
  var chunks = [];
  for (var i = 0; i < jsonStr.length; i += chunkSize) {
    chunks.push([jsonStr.substring(i, i + chunkSize)]);
  }
  sheet.clear();
  sheet.getRange(1, 1).setValue(new Date().toISOString());
  sheet.getRange(1, 2).setValue(chunks.length);
  if (chunks.length > 0) {
    sheet.getRange(2, 1, chunks.length, 1).setValues(chunks);
  }
}

function mergeDbs_(existing, incoming) {
  if (!existing) return incoming;
  if (!incoming) return existing;

  var merged = {
    selectedClass: incoming.selectedClass || existing.selectedClass || 'Nursery 1',
    selectedStudentId: incoming.selectedStudentId || existing.selectedStudentId || null,
    updatedAt: Math.max(Number(existing.updatedAt || 0), Number(incoming.updatedAt || 0), Date.now()),
    classConfigs: {},
    deletedStudentIds: {},
    students: []
  };

  // 1. Merge classConfigs per class (newer updatedAt wins)
  var allClasses = {};
  var exCfg = existing.classConfigs || {};
  var inCfg = incoming.classConfigs || {};
  Object.keys(exCfg).forEach(function(k) { allClasses[k] = true; });
  Object.keys(inCfg).forEach(function(k) { allClasses[k] = true; });
  Object.keys(allClasses).forEach(function(cls) {
    var a = exCfg[cls];
    var b = inCfg[cls];
    if (a && !b) merged.classConfigs[cls] = a;
    else if (!a && b) merged.classConfigs[cls] = b;
    else {
      var ta = Number(a.updatedAt || 0);
      var tb = Number(b.updatedAt || 0);
      merged.classConfigs[cls] = (tb >= ta) ? b : a;
    }
  });

  // 2. Merge deletedStudentIds tombstones
  var exDel = existing.deletedStudentIds || {};
  var inDel = incoming.deletedStudentIds || {};
  Object.keys(exDel).forEach(function(id) {
    merged.deletedStudentIds[id] = Number(exDel[id] || 0);
  });
  Object.keys(inDel).forEach(function(id) {
    merged.deletedStudentIds[id] = Math.max(Number(merged.deletedStudentIds[id] || 0), Number(inDel[id] || 0));
  });

  // 3. Merge students by ID (newer updatedAt wins; respect deletions)
  var stuMap = {};
  (existing.students || []).forEach(function(s) {
    if (s && s.id) stuMap[s.id] = s;
  });
  (incoming.students || []).forEach(function(s) {
    if (!s || !s.id) return;
    if (!stuMap[s.id]) {
      stuMap[s.id] = s;
    } else {
      var ta = Number(stuMap[s.id].updatedAt || 0);
      var tb = Number(s.updatedAt || 0);
      if (tb >= ta) stuMap[s.id] = s;
    }
  });

  Object.keys(stuMap).forEach(function(id) {
    var s = stuMap[id];
    var delTs = Number(merged.deletedStudentIds[id] || 0);
    var stuTs = Number(s.updatedAt || 0);
    if (!delTs || stuTs > delTs) {
      merged.students.push(s);
    }
  });

  return merged;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var payload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('REPORT_CARDS_KG_DB');
    if (!sheet) {
      sheet = ss.insertSheet('REPORT_CARDS_KG_DB');
    }
    if (payload.action === 'SYNC_DB' && payload.db) {
      var existing = readDbFromSheet_(sheet);
      var merged = mergeDbs_(existing, payload.db);
      writeDbToSheet_(sheet, merged);
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        updatedAt: merged.updatedAt,
        db: merged
      })).setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('REPORT_CARDS_KG_DB');
    var parsed = readDbFromSheet_(sheet);
    if (!parsed) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'empty', db: null }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    var updatedAt = sheet.getRange(1, 1).getValue();
    return ContentService.createTextOutput(JSON.stringify({
      status: 'success',
      updatedAt: updatedAt,
      db: parsed
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
