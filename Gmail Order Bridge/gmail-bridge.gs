var GMAIL_LOOKUP_SHEET_ID = "16QFzXPUkxvpTHwSSAtjRAeKYb5YdrQPhUrBWInygASE";
var GMAIL_LOOKUP_TAB = "Lookup";
var GMAIL_SYNC_WEEKS = 4;
var GMAIL_INCREMENTAL_OVERLAP_MS = 24 * 60 * 60 * 1000;
var GMAIL_SYNC_PROPERTY_KEY = "GMAIL_LAST_SYNC_MS";

function getGmailSyncCutoff_() {
  var cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - GMAIL_SYNC_WEEKS * 7);
  cutoff.setHours(0, 0, 0, 0);
  return cutoff;
}

function getGmailSyncAfterQuery_(afterDate) {
  return Utilities.formatDate(afterDate, "Europe/Berlin", "yyyy/MM/dd");
}

function fetchGmailThreadsSince_(query, cutoff, seenThreads, maxPages) {
  var threads = [];
  var start = 0;
  var pageSize = 100;
  var pageLimit = maxPages || 15;

  for (var page = 0; page < pageLimit; page++) {
    var batch = GmailApp.search(query, start, pageSize);
    if (!batch || batch.length === 0) break;

    var allOlder = true;
    for (var i = 0; i < batch.length; i++) {
      var thread = batch[i];
      var tid = thread.getId();
      if (seenThreads[tid]) continue;

      var newestDate = thread.getLastMessageDate();
      if (newestDate.getTime() < cutoff.getTime()) continue;

      allOlder = false;
      seenThreads[tid] = true;
      threads.push(thread);
    }

    if (batch.length < pageSize) break;
    if (allOlder) break;
    start += pageSize;
  }

  return threads;
}

function getOrCreateLookupSheet_() {
  var ss = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
  var sheet = ss.getSheetByName(GMAIL_LOOKUP_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(GMAIL_LOOKUP_TAB);
  }
  if (sheet.getLastRow() < 1 || String(sheet.getRange(1, 1).getValue() || "") !== "SearchKey") {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, 4).setValues([["SearchKey", "StockID", "Subject", "MessageDate"]]);
    sheet.getRange(1, 6).setValue("LastSync");
  }
  return sheet;
}

function getLastSyncTime_(sheet) {
  var cellVal = sheet.getRange(1, 7).getValue();
  if (cellVal instanceof Date && !isNaN(cellVal.getTime())) return cellVal;
  var props = PropertiesService.getScriptProperties().getProperty(GMAIL_SYNC_PROPERTY_KEY);
  if (props) {
    var parsed = new Date(Number(props));
    if (!isNaN(parsed.getTime())) return parsed;
  }
  return null;
}

function readExistingLookupRows_(sheet) {
  var rowMap = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return rowMap;

  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  for (var i = 0; i < data.length; i++) {
    var searchKey = String(data[i][0] || "");
    var stockId = String(data[i][1] || "");
    if (!searchKey || !stockId) continue;

    var msgDate = data[i][3];
    var msgTime = msgDate instanceof Date ? msgDate.getTime() : 0;
    var mapKey = searchKey + "|" + stockId;
    rowMap[mapKey] = {
      searchKey: searchKey,
      stockId: stockId,
      subject: data[i][2],
      msgDate: msgDate,
      msgTime: msgTime
    };
  }
  return rowMap;
}

function extractStockIdFromText_(text) {
  var t = String(text || "");
  var m = t.match(/STOCK[\s_-]*ID\s*[:.]?\s*([A-Z]{2}\d{3,})/i);
  if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
  m = t.match(/\/([A-Z]{2}\d{4,})\b/);
  if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
  m = t.match(/\b([A-Z]{2}\d{4,})\s+HEMAU\b/i);
  if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
  m = t.match(/Ext\.?\s*Beleg(?:nr|nummer)?\.?[:\s]+([A-Z]{2,3}\d{4,8})\b/i);
  if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
  m = t.match(/Ihre\s*Referenz[:\s]+([A-Z]{2,3}[-]?\d{4,8})\b/i);
  if (m && m[1]) {
    var ref = String(m[1]).replace(/[\s-]+/g, "").toUpperCase();
    if (/^[A-Z]{2,3}\d{4,8}$/.test(ref)) return ref;
  }
  return "";
}

function extractSearchKeysFromText_(text) {
  var keys = {};
  var subjectText = String(text || "");
  var i;

  var trackRe = /\b(\d{8,}[A-Z][A-Z0-9]{3,})\b/gi;
  var tm;
  while ((tm = trackRe.exec(subjectText))) {
    var track = String(tm[1] || "").replace(/\s+/g, "").toUpperCase();
    if (track.length >= 16 && track.length <= 40) keys[track] = true;
  }

  var longNums = subjectText.match(/\b\d{18,28}\b/g) || [];
  for (i = 0; i < longNums.length; i++) keys[String(longNums[i])] = true;

  var nums = subjectText.match(/\b\d{7,14}\b/g) || [];
  for (i = 0; i < nums.length; i++) {
    var n = String(nums[i] || "");
    if (!n || n.length < 7) continue;
    keys[n] = true;
    var n0 = n.replace(/^0+/, "");
    if (n0.length >= 6) keys[n0] = true;
  }

  var n4All = subjectText.match(/N4P\d{4,}/gi) || [];
  for (i = 0; i < n4All.length; i++) {
    var n4 = String(n4All[i] || "").replace(/\s+/g, "").toUpperCase();
    keys[n4] = true;
    var n4n = n4.replace(/^N4P/, "");
    if (n4n.length >= 4) keys[n4n] = true;
  }

  var vk = subjectText.match(/VK-?(AU|LI)\d{6,}/gi) || [];
  for (i = 0; i < vk.length; i++) {
    var vkFull = String(vk[i] || "").replace(/\s+/g, "").toUpperCase();
    keys[vkFull] = true;
    var vkNum = vkFull.replace(/^VK-?(AU|LI)/, "");
    if (vkNum.length >= 6) keys[vkNum] = true;
  }

  var compactHay = subjectText.replace(/\s+/g, "").toUpperCase();
  var upsRe = /1Z[A-Z0-9]{16}/g;
  var um;
  while ((um = upsRe.exec(compactHay))) keys[um[0]] = true;

  var ir = subjectText.match(/Ihre\s*Referenz[:\s]+([A-Z]{2,3}[-]?\d{4,8})/i);
  if (ir && ir[1]) {
    var irn = String(ir[1]).replace(/[\s-]+/g, "").toUpperCase();
    if (/^[A-Z]{2,3}\d{4,8}$/.test(irn)) keys[irn] = true;
  }
  var eb = subjectText.match(/Ext\.?\s*Beleg(?:nr|nummer)?\.?[:\s]+([A-Z]{2,3}\d{4,8})/i);
  if (eb && eb[1]) keys[String(eb[1]).replace(/\s+/g, "").toUpperCase()] = true;

  return Object.keys(keys);
}

function extractSearchKeysFromSubject_(subject) {
  var keys = {};
  var subjectText = String(subject || "");
  var subjectNorm = subjectText.replace(/\s+/g, "").toUpperCase();
  if (!subjectNorm) return [];

  var n4Match = subjectText.match(/N4PARTS\s*:\s*(N4P\d+)/i);
  if (n4Match && n4Match[1]) {
    var n4Full = String(n4Match[1]).replace(/\s+/g, "").toUpperCase();
    keys[n4Full] = true;
    var n4Num = n4Full.replace(/^N4P/i, "");
    if (n4Num.length >= 4) keys[n4Num] = true;
  }

  var vkSub = subjectText.match(/VK-?(AU|LI)\d{6,}/gi) || [];
  var v;
  for (v = 0; v < vkSub.length; v++) {
    var vkFull = String(vkSub[v] || "").replace(/\s+/g, "").toUpperCase();
    if (vkFull.length >= 4 && vkFull.length <= 40) keys[vkFull] = true;
  }

  var parts = subjectText.split("---");
  if (parts.length > 0) {
    var orderNum = String(parts[0]).replace(/\s+/g, "").toUpperCase();
    if (orderNum.length >= 4 && orderNum.length <= 40) keys[orderNum] = true;
  }

  return Object.keys(keys);
}

function addKeysToRowMap_(rowMap, keys, stockId, subject, msgDate) {
  if (!stockId || !keys || !keys.length) return;
  var msgTime = msgDate && msgDate.getTime ? msgDate.getTime() : 0;
  var seenKey = {};
  var k;
  for (k = 0; k < keys.length; k++) {
    var searchKey = String(keys[k] || "").replace(/\s+/g, "").toUpperCase();
    if (!searchKey || searchKey.length < 4 || searchKey.length > 48 || seenKey[searchKey]) continue;
    seenKey[searchKey] = true;
    var mapKey = searchKey + "|" + stockId;
    if (!rowMap[mapKey] || msgTime > rowMap[mapKey].msgTime) {
      rowMap[mapKey] = {
        searchKey: searchKey,
        stockId: stockId,
        subject: subject,
        msgDate: msgDate,
        msgTime: msgTime
      };
    }
  }
}

function resolveStockIdFromRowMap_(rowMap, keys) {
  if (!keys || !keys.length) return "";
  var sorted = keys.slice().sort(function(a, b) {
    return String(b || "").length - String(a || "").length;
  });
  var i;
  for (i = 0; i < sorted.length; i++) {
    var q = String(sorted[i] || "").replace(/\s+/g, "").toUpperCase();
    if (!q || q.length < 6) continue;
    if (/^\d{8,}[A-Z]/.test(q) && q.length >= 16) continue;
    var q0 = q.replace(/^N4P/, "").replace(/^0+/, "");
    var mk;
    for (mk in rowMap) {
      if (!Object.prototype.hasOwnProperty.call(rowMap, mk)) continue;
      var item = rowMap[mk];
      var sk = String(item.searchKey || "").replace(/\s+/g, "").toUpperCase();
      if (!sk) continue;
      if (sk === q) return item.stockId;
      var sk0 = sk.replace(/^N4P/, "").replace(/^0+/, "");
      if (q0 && sk0 && q0 === sk0 && q0.length >= 6) return item.stockId;
    }
  }
  return "";
}

function looksLikeNoraMail_(subject, body) {
  var h = String(subject || "").toUpperCase() + " " + String(body || "").toUpperCase();
  return /TEILESERVICE|NORA|VK-AU|VK-LI|UNSERE LIEFERUNG/.test(h);
}

function attachmentTextFromMessage_(msg, ocrBudget) {
  var text = "";
  if (!ocrBudget || ocrBudget.left <= 0) return text;
  try {
    var atts = msg.getAttachments() || [];
    var i;
    for (i = 0; i < atts.length && ocrBudget.left > 0; i++) {
      var name = String(atts[i].getName() || "").toLowerCase();
      var ct = String(atts[i].getContentType() || "").toLowerCase();
      if (name.indexOf(".pdf") === -1 && ct.indexOf("pdf") === -1) continue;
      ocrBudget.left--;
      try {
        var extracted = pzOcrPdfText_(atts[i].copyBlob());
        if (extracted) text += "\n" + extracted;
      } catch (e) {}
    }
  } catch (e2) {}
  return text.substring(0, 20000);
}

function addThreadToRowMap_(thread, cutoff, rowMap, pending, ocrBudget) {
  var messages = thread.getMessages();
  for (var m = messages.length - 1; m >= 0; m--) {
    var msgDate = messages[m].getDate();
    if (msgDate.getTime() < cutoff.getTime()) continue;

    var subject = String(messages[m].getSubject() || "");
    var stockId = extractStockIdFromText_(subject);
    var body = "";
    try {
      body = String(messages[m].getPlainBody() || "").substring(0, 12000);
    } catch (e) {
      body = "";
    }
    try {
      var html = String(messages[m].getBody() || "").replace(/<[^>]+>/g, " ");
      if (html) body += "\n" + html.substring(0, 8000);
    } catch (e2) {}
    if (!stockId) stockId = extractStockIdFromText_(body);

    if (looksLikeNoraMail_(subject, body)) {
      body += "\n" + attachmentTextFromMessage_(messages[m], ocrBudget);
      if (!stockId) stockId = extractStockIdFromText_(body);
    }

    var keys = extractSearchKeysFromSubject_(subject);
    var extra = extractSearchKeysFromText_(subject + "\n" + body);
    var merged = keys.concat(extra);
    if (!stockId) {
      if (pending && merged.length) pending.push({ keys: merged, subject: subject, msgDate: msgDate });
      continue;
    }
    addKeysToRowMap_(rowMap, merged, stockId, subject, msgDate);
  }
}

function rowMapToSortedRows_(rowMap, cutoff) {
  var rows = [];
  var cutoffTime = cutoff.getTime();
  for (var mk in rowMap) {
    if (!Object.prototype.hasOwnProperty.call(rowMap, mk)) continue;
    var item = rowMap[mk];
    if (item.msgTime < cutoffTime) continue;
    rows.push([item.searchKey, item.stockId, item.subject, item.msgDate]);
  }
  rows.sort(function(a, b) {
    var da = a[3] instanceof Date ? a[3].getTime() : 0;
    var db = b[3] instanceof Date ? b[3].getTime() : 0;
    return db - da;
  });
  return rows;
}

function collectGmailLookupRows_(existingRowMap, incrementalSince) {
  var rowMap = existingRowMap || {};
  var cutoff = getGmailSyncCutoff_();
  var isIncremental = incrementalSince instanceof Date && !isNaN(incrementalSince.getTime());
  var searchAfter = cutoff;

  if (isIncremental) {
    searchAfter = new Date(incrementalSince.getTime() - GMAIL_INCREMENTAL_OVERLAP_MS);
    if (searchAfter.getTime() < cutoff.getTime()) searchAfter = cutoff;
  }

  var afterQuery = getGmailSyncAfterQuery_(searchAfter);
  var query = "(STOCK_ID OR label:N4P OR from:gettygo.com OR from:gettygo.de OR STELLANTIS OR DISTRIGO OR NEXIVE OR from:teileservice.de OR \"Unsere Lieferung\" OR UPS OR Sendungsverfolgung) after:" + afterQuery;
  var maxPages = isIncremental ? 5 : 15;
  var seenThreads = {};
  var threads = fetchGmailThreadsSince_(query, cutoff, seenThreads, maxPages);
  var pending = [];
  var ocrBudget = { left: isIncremental ? 8 : 24 };

  for (var t = 0; t < threads.length; t++) {
    addThreadToRowMap_(threads[t], cutoff, rowMap, pending, ocrBudget);
  }

  var extraQuery = "(nexive OR Sendungsnr OR Sendungsnummer OR \"&YOU\" OR NORA OR teileservice OR UPS OR Sendungsverfolgung) after:" + afterQuery;
  var extraThreads = fetchGmailThreadsSince_(extraQuery, cutoff, seenThreads, isIncremental ? 2 : 6);
  for (t = 0; t < extraThreads.length; t++) {
    addThreadToRowMap_(extraThreads[t], cutoff, rowMap, pending, ocrBudget);
  }

  for (var p = 0; p < pending.length; p++) {
    var sid = resolveStockIdFromRowMap_(rowMap, pending[p].keys);
    if (!sid) continue;
    addKeysToRowMap_(rowMap, pending[p].keys, sid, pending[p].subject, pending[p].msgDate);
  }

  return rowMapToSortedRows_(rowMap, cutoff);
}

function isGmailQuotaError_(error) {
  return String(error && error.message ? error.message : error).indexOf("too many times") !== -1;
}

function writeLookupRows_(sheet, rows, syncedAt) {
  var dataStartRow = 2;
  var lastRow = sheet.getLastRow();
  if (lastRow >= dataStartRow) {
    sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, 4).clearContent();
  }
  if (rows.length) {
    sheet.getRange(dataStartRow, 1, rows.length, 4).setValues(rows);
  }
  sheet.getRange(1, 7).setValue(syncedAt);
  PropertiesService.getScriptProperties().setProperty(GMAIL_SYNC_PROPERTY_KEY, String(syncedAt.getTime()));
  SpreadsheetApp.flush();
}

function syncGmailOrdersToSheet() {
  var sheet = getOrCreateLookupSheet_();
  var lastSync = getLastSyncTime_(sheet);
  var existingRowMap = readExistingLookupRows_(sheet);

  try {
    var rows = collectGmailLookupRows_(existingRowMap, lastSync);
  } catch (e) {
    if (isGmailQuotaError_(e)) {
      return {
        success: false,
        error: "Gmail-Tageslimit erreicht",
        message: String(e.message || e),
        rows: sheet.getLastRow() > 1 ? sheet.getLastRow() - 1 : 0
      };
    }
    throw e;
  }

  var syncedAt = new Date();
  writeLookupRows_(sheet, rows, syncedAt);
  return { success: true, rows: rows.length, syncedAt: syncedAt.toISOString(), incremental: !!lastSync };
}

function syncGmailOrdersFull() {
  var sheet = getOrCreateLookupSheet_();
  try {
    var rows = collectGmailLookupRows_({}, null);
  } catch (e) {
    if (isGmailQuotaError_(e)) {
      return {
        success: false,
        error: "Gmail-Tageslimit erreicht",
        message: String(e.message || e)
      };
    }
    throw e;
  }

  var syncedAt = new Date();
  writeLookupRows_(sheet, rows, syncedAt);
  return { success: true, rows: rows.length, syncedAt: syncedAt.toISOString(), full: true };
}

function installGmailSyncTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "syncGmailOrdersToSheet") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("syncGmailOrdersToSheet").timeBased().everyMinutes(15).create();
  return { success: true, message: "Trigger alle 15 Minuten aktiv" };
}

function testSearchOrder() {
  Logger.log(JSON.stringify(searchOrderInGmail_("2611233477"), null, 2));
}

function searchOrderInGmail_(query) {
  query = String(query || "").replace(/\s+/g, "").toUpperCase();
  if (!query) return { found: false, message: "Keine Suchanfrage" };

  var cleanQuery = query.replace(/^N4P/i, "");
  if (!cleanQuery || cleanQuery.length < 4) {
    return { found: false, message: "Suchanfrage zu kurz (min. 4 Zeichen)" };
  }
  var zeroQuery = cleanQuery.replace(/^0+/, "");

  var searchTerms = ['"' + cleanQuery + '"'];
  if (query !== cleanQuery) searchTerms.push('"' + query + '"');
  if (zeroQuery && zeroQuery !== cleanQuery && zeroQuery.length >= 6) searchTerms.push('"' + zeroQuery + '"');
  searchTerms.push("N4PARTS:N4P" + cleanQuery);
  if (query.indexOf("N4P") === 0) searchTerms.push("N4PARTS:" + query);

  var threads = [];
  var seen = {};
  for (var s = 0; s < searchTerms.length; s++) {
    var batch = GmailApp.search(searchTerms[s], 0, 15);
    for (var i = 0; i < batch.length; i++) {
      var tid = batch[i].getId();
      if (seen[tid]) continue;
      seen[tid] = true;
      threads.push(batch[i]);
    }
  }

  var best = null;
  var read = 0;
  for (var t = 0; t < threads.length && read < 12; t++) {
    var messages = threads[t].getMessages();
    for (var m = messages.length - 1; m >= 0 && read < 12; m--) {
      read++;
      var subject = String(messages[m].getSubject() || "");
      var body = "";
      try {
        body = String(messages[m].getPlainBody() || "").substring(0, 12000);
      } catch (e) {
        body = "";
      }
      var hayNorm = (subject + "\n" + body).replace(/\s+/g, "").toUpperCase();
      if (hayNorm.indexOf(cleanQuery) === -1 && hayNorm.indexOf(query) === -1 && !(zeroQuery && hayNorm.indexOf(zeroQuery) !== -1)) continue;

      var stockId = extractStockIdFromText_(subject + "\n" + body);
      if (!stockId) continue;

      var hit = {
        found: true,
        stockId: stockId,
        message: "Gefunden via Gmail",
        subject: subject,
        date: messages[m].getDate().getTime()
      };
      if (!best || hit.date > best.date) best = hit;
    }
  }

  if (best) {
    return {
      found: true,
      stockId: best.stockId,
      message: best.message + ": " + String(best.subject).substring(0, 100),
      source: "gmail"
    };
  }

  return { found: false, message: "Bestellnummer '" + query + "' nicht in Gmail gefunden." };
}

function testSyncNow() {
  Logger.log(JSON.stringify(syncGmailOrdersToSheet(), null, 2));
}

function testSyncFull() {
  Logger.log(JSON.stringify(syncGmailOrdersFull(), null, 2));
}

var PACKZETTEL_TAB = "Packzettel";
var PACKZETTEL_DRIVE_FOLDER = "WMS Belege Archiv";
var PACKZETTEL_SYNC_WEEKS = 1;
var PACKZETTEL_SHARE_ANYONE = true;
var PACKZETTEL_MAX_TEXT = 45000;
var PACKZETTEL_MAX_DOCS_PER_RUN = 150;
var PACKZETTEL_TIME_BUDGET_MS = 1200000;
var PACKZETTEL_ENABLE_OCR = true;
var PACKZETTEL_SYNC_PROPERTY_KEY = "PACKZETTEL_LAST_SYNC_MS";
var PACKZETTEL_QUERY =
  '(from:noreply@n4.parts OR from:gettygo.com OR from:gettygo.de OR from:alfah.de OR from:teileservice.de OR filename:Details.pdf OR subject:Packzettel OR subject:"Auftragsbestätigung" OR subject:"Unsere Lieferung") -from:noreply@wm.de -subject:"Online Bestellung" -subject:"Rückgabeantrag"';

function pzGetSyncCutoff_() {
  var cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - PACKZETTEL_SYNC_WEEKS * 7);
  cutoff.setHours(0, 0, 0, 0);
  return cutoff;
}

function pzGetOrCreateFolder_() {
  var it = DriveApp.getFoldersByName(PACKZETTEL_DRIVE_FOLDER);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(PACKZETTEL_DRIVE_FOLDER);
}

function pzGetOrCreateSheet_() {
  var ss = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
  var sheet = ss.getSheetByName(PACKZETTEL_TAB);
  if (!sheet) sheet = ss.insertSheet(PACKZETTEL_TAB);
  var header = [
    "MessageDate", "Source", "Kind", "OrderNumber", "ReferenceNumber",
    "StockID", "Kennzeichen", "OrderDate", "Subject", "DriveFileId",
    "PreviewUrl", "DownloadUrl", "BodyHtml", "RawText", "DedupKey"
  ];
  var firstCell = String(sheet.getRange(1, 1).getValue() || "");
  if (sheet.getLastRow() < 1 || firstCell !== "MessageDate") {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.getRange(1, header.length + 2).setValue("LastSync");
  }
  return sheet;
}

function pzReadExistingKeys_(sheet) {
  var keys = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return keys;
  var col = sheet.getRange(2, 15, lastRow - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) {
    var k = String(col[i][0] || "").trim();
    if (k) keys[k] = true;
  }
  return keys;
}

function pzExtractField_(text, patterns) {
  var t = String(text || "");
  for (var i = 0; i < patterns.length; i++) {
    var m = t.match(patterns[i]);
    if (m && m[1]) return String(m[1]).replace(/\s+/g, " ").trim();
  }
  return "";
}

function pzIsLabelToken_(v) {
  return /^(Referenznummer|Referenz|Kundenname|Kennzeichen|Bestellnummer|Bestelldatum|Datum|Name|NA)$/i.test(String(v || "").trim());
}

function pzExtractOrderNumber_(text) {
  var t = String(text || "");
  var v = pzExtractField_(t, [
    /Online\s+Bestellung\s+([0-9]{5,})/i,
    /Bestellung\s*\(\s*Nr\.?\s*([0-9]{5,})\s*\)/i,
    /Bestellung\s*Nr\.?\s*([0-9]{5,})/i,
    /Bestellnummer[:\s]+([0-9]{5,})/i,
    /Lieferscheinnummer[:\s]+([0-9]{5,})/i,
    /Auftragsbest(?:ä|ae?)tigung\s*#\s*([0-9]{5,})/i,
    /Bestellung\s*#\s*([0-9]{5,})/i
  ]);
  if (v) return v.replace(/\s+/g, "");
  var m = t.match(/(N4P\s?\d{5,})/i);
  if (m && m[1]) return m[1].replace(/\s+/g, "");
  m = t.match(/(VK-?(?:AU|LI)\d{6,})/i);
  if (m && m[1]) return m[1].replace(/\s+/g, "").toUpperCase();
  return "";
}

function pzIsRejectedRef_(v) {
  return /^(PDE|RDE)/i.test(String(v || "").trim());
}

function pzIsWorkshopStockId_(v) {
  var s = String(v || "").replace(/[\s-]+/g, "").toUpperCase();
  if (!/^[A-Z]{2,3}\d{3,8}$/.test(s)) return "";
  if (/^N4P/.test(s) || pzIsRejectedRef_(s)) return "";
  return s;
}

function pzTakeWorkshopRef_(raw) {
  if (pzIsLabelToken_(raw)) return "";
  return pzIsWorkshopStockId_(raw);
}

function pzExtractReference_(text, orderNumber) {
  var t = String(text || "");
  var order = String(orderNumber || "").toUpperCase().replace(/\s+/g, "");
  var patterns = [
    /Ihre\s*Referenz[:\s]+([A-Z]{2,3}[-]?\d{3,8})(?!\d)/i,
    /Ext\.?\s*Beleg(?:nr|nummer)?\.?[:\s]+([A-Z]{2,3}\d{3,8})(?!\d)/i,
    /Kunden-?Referenz[:\s]+([A-Z]{2,3}\d{3,8})(?!\d)/i,
    /Referenznummer[:\s]*[\r\n: ]+([A-Z]{2,3}\d{3,8})(?!\d)/i,
    /N4P\s?\d{5,}\s+([A-Z]{2,3}\d{3,8})(?!\d)/i,
    /Kommission[:\s]+([A-Z]{2,3}\d{3,8})(?!\d)/i,
    /Kennzeichen[:\s]+([A-Z]{2,3}\d{3,8})(?!\d)/i,
    /Bemerkung[:\s]+([A-Z]{2,3}\d{3,8})(?!\d)/i
  ];
  var i;
  for (i = 0; i < patterns.length; i++) {
    var m = t.match(patterns[i]);
    var id = m && m[1] ? pzTakeWorkshopRef_(m[1]) : "";
    if (id) return id;
  }

  var n4 = t.match(/(N4P\s?\d{5,})/i);
  if (n4 && n4[1]) {
    var cand = n4[1].replace(/\s+/g, "").toUpperCase();
    if (cand !== order) return cand;
  }

  return "";
}

function pzExtractKennzeichen_(text) {
  return pzExtractField_(text, [
    /Kennzeichen[:\s]+([A-ZÄÖÜ]{1,3}[- ][A-Z]{1,2}[- ]?\d{1,4})\b/i
  ]);
}

function pzExtractOrderDate_(text) {
  return pzExtractField_(text, [
    /Bestelldatum[:\s]+(\d{1,2}\.\d{1,2}\.\d{2,4})/i,
    /vom\s+(\d{1,2}\.\d{1,2}\.\d{2,4})/i,
    /Bestelldatum[:\s]+(\d{1,2}\.\s*[A-Za-zÄÖÜäöü]+\s+\d{4})/i,
    /\bDatum[:\s]+(\d{1,2}\.\d{1,2}\.\d{2,4})/i
  ]);
}

function pzExtractStockId_(text) {
  var t = String(text || "");
  var m = t.match(/STOCK_?ID\s*[:\-]?\s*([A-Z]{2}\d{3,})/i);
  if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
  m = t.match(/\b([A-Z]{2}\d{4,})\s+HEMAU\b/i);
  if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
  m = t.match(/Ext\.?\s*Beleg(?:nr|nummer)?\.?[:\s]+([A-Z]{2,3}\d{4,8})\b/i);
  if (m && m[1] && !pzIsRejectedRef_(m[1]) && !/^N4P/i.test(m[1])) {
    return String(m[1]).replace(/\s+/g, "").toUpperCase();
  }
  m = t.match(/Ihre\s*Referenz[:\s]+([A-Z]{2,3}[-]?\d{4,8})\b/i);
  if (m && m[1]) {
    var ir = String(m[1]).replace(/[\s-]+/g, "").toUpperCase();
    if (/^[A-Z]{2,3}\d{4,8}$/.test(ir) && !pzIsRejectedRef_(ir) && !/^N4P/i.test(ir)) return ir;
  }
  m = t.match(/Kommission[:\s]+([A-Z]{2,3}\d{3,})\b/i);
  if (m && m[1] && !pzIsRejectedRef_(m[1]) && !/^N4P/i.test(m[1])) {
    return String(m[1]).replace(/\s+/g, "").toUpperCase();
  }
  return "";
}

function pzDeriveStockFromRef_(stockId, reference) {
  var stock = pzIsWorkshopStockId_(stockId);
  if (stock) return stock;
  var ref = pzIsWorkshopStockId_(reference);
  if (ref) return ref;
  return "";
}

function pzDriveConvertToDoc_(blob) {
  var stamp = "pz_ocr_temp_" + Date.now();
  if (Drive.Files && typeof Drive.Files.create === "function") {
    var resourceV3 = { name: stamp, mimeType: "application/vnd.google-apps.document" };
    return Drive.Files.create(resourceV3, blob, { ocrLanguage: "de" });
  }
  var resourceV2 = { title: stamp, mimeType: "application/vnd.google-apps.document" };
  return Drive.Files.insert(resourceV2, blob, { ocr: true, ocrLanguage: "de", convert: true });
}

function pzDriveRemove_(fileId) {
  try {
    if (Drive.Files && typeof Drive.Files.remove === "function") {
      Drive.Files.remove(fileId);
    } else if (Drive.Files && typeof Drive.Files.trash === "function") {
      Drive.Files.trash(fileId);
    }
  } catch (e) {}
}

function pzOcrPdfText_(blob) {
  if (typeof Drive === "undefined" || !Drive.Files) return "";
  var docId = null;
  try {
    var inserted = pzDriveConvertToDoc_(blob);
    docId = inserted.id;
  } catch (e) {
    return "";
  }

  var text = "";
  try {
    text = DocumentApp.openById(docId).getBody().getText();
  } catch (readErr) {
    text = "";
  }

  if (!text) {
    try {
      var url = "https://www.googleapis.com/drive/v3/files/" + docId + "/export?mimeType=text%2Fplain";
      var resp = UrlFetchApp.fetch(url, {
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() === 200) text = resp.getContentText();
    } catch (expErr) {
      text = text || "";
    }
  }

  pzDriveRemove_(docId);
  return text || "";
}

function pzShareFile_(file) {
  try {
    if (PACKZETTEL_SHARE_ANYONE) {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } else {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    }
  } catch (e) {}
}

function pzSafeFileName_(name, messageId) {
  var base = String(name || "Beleg.pdf").replace(/[\\/:*?"<>|]+/g, "_").trim();
  if (!base) base = "Beleg.pdf";
  base = base.replace(/\.pdf$/i, "");
  var idTag = String(messageId || "").slice(-10);
  return base + "__" + idTag + ".pdf";
}

function pzAddN4pLookupFromText_(map, text, stockId) {
  var sid = pzIsWorkshopStockId_(stockId);
  if (!map || !sid) return;
  function put(key) {
    var k = String(key || "").replace(/\s+/g, "").toUpperCase();
    if (!k || k.length < 5) return;
    if (!map[k]) map[k] = sid;
  }
  var t = String(text || "");
  var n4s = t.match(/N4P\s?\d{4,}/gi) || [];
  for (var i = 0; i < n4s.length; i++) {
    var full = String(n4s[i]).replace(/\s+/g, "").toUpperCase();
    put(full);
    put(full.replace(/^N4P/, ""));
  }
  var banRe = /\b(?:gettygo(?:\s+gmbh)?|[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+)\s*[-–—]\s*([A-Z0-9]{6,})\s*[-–—]\s*(\d{6,})/ig;
  var bm;
  while ((bm = banRe.exec(t))) {
    var o1 = String(bm[1] || "").replace(/\s+/g, "").toUpperCase();
    var o2 = String(bm[2] || "").replace(/\s+/g, "").toUpperCase();
    put(o1);
    var o1z = o1.replace(/^0+/, "");
    if (o1z.length >= 6) put(o1z);
    put(o2);
    var o2z = o2.replace(/^0+/, "");
    if (o2z.length >= 6) put(o2z);
  }
}

function pzBuildN4pStockLookup_(sheet) {
  var map = {};
  if (sheet && sheet.getLastRow() >= 2) {
    var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
    for (var i = 0; i < vals.length; i++) {
      var r = vals[i];
      var sid = pzIsWorkshopStockId_(r[5]) || pzIsWorkshopStockId_(r[4]);
      if (!sid) continue;
      pzAddN4pLookupFromText_(map, [r[3], r[4], r[8], r[13]].join("\n"), sid);
    }
  }
  try {
    var lookupSheet = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID).getSheetByName(GMAIL_LOOKUP_TAB);
    if (lookupSheet && lookupSheet.getLastRow() >= 2) {
      var lvals = lookupSheet.getRange(2, 1, lookupSheet.getLastRow() - 1, 2).getValues();
      for (var j = 0; j < lvals.length; j++) {
        var sk = String(lvals[j][0] || "").replace(/\s+/g, "").toUpperCase();
        var lsid = pzIsWorkshopStockId_(lvals[j][1]);
        if (sk.length >= 5 && lsid && !map[sk]) map[sk] = lsid;
      }
    }
  } catch (e) {}
  return map;
}

function pzResolveStockViaN4pLookup_(haystack, order, ref, lookup) {
  if (!lookup) return "";
  var text = [order, ref, haystack].join("\n");
  var n4s = text.match(/N4P\s?\d{4,}/gi) || [];
  var i;
  for (i = 0; i < n4s.length; i++) {
    var k = String(n4s[i]).replace(/\s+/g, "").toUpperCase();
    if (lookup[k]) return lookup[k];
    var k2 = k.replace(/^N4P/, "");
    if (lookup[k2]) return lookup[k2];
  }
  var nums = text.match(/\b\d{7,14}\b/g) || [];
  for (i = 0; i < nums.length; i++) {
    var n = String(nums[i]);
    if (lookup[n]) return lookup[n];
    var n0 = n.replace(/^0+/, "");
    if (n0.length >= 6 && lookup[n0]) return lookup[n0];
  }
  return "";
}

function pzBuildRowFromPdf_(folder, message, attachment, sender, subject, msgDate, dedupKey, n4pLookup) {
  var blob = attachment.copyBlob();
  var fileName = pzSafeFileName_(attachment.getName(), message.getId());
  var file;
  var existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) {
    file = existing.next();
  } else {
    file = folder.createFile(blob).setName(fileName);
    pzShareFile_(file);
  }
  var fileId = file.getId();

  var ocrText = PACKZETTEL_ENABLE_OCR ? pzOcrPdfText_(blob) : "";
  var haystack = ocrText + "\n" + subject + "\n" + (message.getPlainBody ? message.getPlainBody() : "");

  var previewUrl = "https://drive.google.com/file/d/" + fileId + "/preview";
  var downloadUrl = "https://drive.google.com/uc?export=download&id=" + fileId;

  var order = pzExtractOrderNumber_(haystack);
  var ref = pzExtractReference_(haystack, order);
  var stock = pzDeriveStockFromRef_(pzExtractStockId_(haystack), ref);
  if (!stock && n4pLookup) {
    stock = pzResolveStockViaN4pLookup_(haystack, order, ref, n4pLookup);
  }
  if (stock && n4pLookup && String(sender || "") === "n4.parts") {
    pzAddN4pLookupFromText_(n4pLookup, haystack, stock);
  }

  return [
    msgDate,
    sender,
    "pdf",
    order,
    ref,
    stock,
    pzExtractKennzeichen_(haystack),
    pzExtractOrderDate_(haystack),
    subject,
    fileId,
    previewUrl,
    downloadUrl,
    "",
    ocrText ? ocrText.substring(0, PACKZETTEL_MAX_TEXT) : "",
    dedupKey
  ];
}

function pzIsWmOrderMail_(sender, subject) {
  if (String(sender || "") !== "wm.de") return false;
  return /online\s+bestellung/i.test(String(subject || ""));
}

function pzCleanMailHtml_(html) {
  var h = String(html || "");
  h = h.replace(/<head[\s\S]*?<\/head>/gi, "");
  h = h.replace(/<style[\s\S]*?<\/style>/gi, "");
  h = h.replace(/<script[\s\S]*?<\/script>/gi, "");
  h = h.replace(/<!--[\s\S]*?-->/g, "");
  h = h.replace(/<img[^>]*>/gi, "");
  h = h.replace(/<(\/?)(table|thead|tbody|tr|td|th|br|p|div|b|strong)\b[^>]*>/gi, "<$1$2>");
  h = h.replace(/<(?!\/?(table|thead|tbody|tr|td|th|br|p|div|b|strong)\b)[^>]+>/gi, "");
  h = h.replace(/&nbsp;/gi, " ").replace(/[ \t]+/g, " ").replace(/\n\s*\n+/g, "\n");
  var css = "<style>body{font-family:Arial,sans-serif;font-size:13px;color:#111;padding:14px;}table{border-collapse:collapse;}td,th{border:1px solid #ccc;padding:4px 8px;vertical-align:top;text-align:left;}</style>";
  return css + h.trim();
}

function pzBuildRowFromWmMail_(message, sender, subject, msgDate, dedupKey) {
  var html = "";
  try { html = message.getBody() || ""; } catch (e) { html = ""; }
  var plain = "";
  try { plain = message.getPlainBody() || ""; } catch (e2) { plain = ""; }
  var cleaned = pzCleanMailHtml_(html);
  if (!cleaned && !plain) return null;
  var haystack = subject + "\n" + plain;
  var order = pzExtractOrderNumber_(haystack);
  var ref = pzExtractReference_(haystack, order);
  var stock = pzDeriveStockFromRef_(pzExtractStockId_(haystack), ref);
  return [
    msgDate,
    sender,
    "wm-order",
    order,
    ref,
    stock,
    pzExtractKennzeichen_(haystack),
    pzExtractOrderDate_(haystack),
    subject,
    "",
    "",
    "",
    cleaned.substring(0, PACKZETTEL_MAX_TEXT),
    plain.substring(0, PACKZETTEL_MAX_TEXT),
    dedupKey
  ];
}

function pzIsExcludedMessage_(sender, subject) {
  if (String(sender || "") === "wm.de") return true;
  var s = String(subject || "").toLowerCase();
  if (s.indexOf("online bestellung") !== -1) return true;
  if (s.indexOf("rückgabeantrag") !== -1 || s.indexOf("rueckgabeantrag") !== -1) return true;
  return false;
}

function pzSenderLabel_(fromRaw) {
  var f = String(fromRaw || "").toLowerCase();
  if (f.indexOf("n4.parts") !== -1) return "n4.parts";
  if (f.indexOf("gettygo") !== -1) return "gettygo.com";
  if (f.indexOf("wm.de") !== -1) return "wm.de";
  if (f.indexOf("alfah") !== -1) return "alfah.de";
  var m = String(fromRaw || "").match(/@([^>\s]+)/);
  return m ? m[1] : String(fromRaw || "").trim();
}

function pzCollectRows_(sheet, existingKeys, incrementalSince) {
  var cutoff = pzGetSyncCutoff_();
  var isIncremental = incrementalSince instanceof Date && !isNaN(incrementalSince.getTime());
  var searchAfter = cutoff;
  if (isIncremental) {
    searchAfter = new Date(incrementalSince.getTime() - GMAIL_INCREMENTAL_OVERLAP_MS);
    if (searchAfter.getTime() < cutoff.getTime()) searchAfter = cutoff;
  }
  var afterQuery = getGmailSyncAfterQuery_(searchAfter);
  var seenThreads = {};
  var queries = [
    "from:noreply@n4.parts has:attachment after:" + afterQuery,
    "(from:gettygo.com OR from:gettygo.de) has:attachment after:" + afterQuery,
    "from:alfah.de has:attachment after:" + afterQuery,
    "from:wm.de subject:\"Online Bestellung\" after:" + afterQuery,
    PACKZETTEL_QUERY + " after:" + afterQuery
  ];
  var threads = [];
  for (var qi = 0; qi < queries.length; qi++) {
    var found = fetchGmailThreadsSince_(queries[qi], cutoff, seenThreads, qi < 4 ? 10 : (isIncremental ? 8 : 15));
    for (var ti = 0; ti < found.length; ti++) threads.push(found[ti]);
  }

  var folder = pzGetOrCreateFolder_();
  var n4pLookup = pzBuildN4pStockLookup_(sheet);
  var buffer = [];
  var processed = 0;
  var added = 0;
  var startMs = Date.now();
  var reachedLimit = false;

  function budgetLeft() {
    if (processed >= PACKZETTEL_MAX_DOCS_PER_RUN) return false;
    if (Date.now() - startMs > PACKZETTEL_TIME_BUDGET_MS) return false;
    return true;
  }
  function flush() {
    if (buffer.length) {
      pzAppendRows_(sheet, buffer);
      added += buffer.length;
      buffer = [];
    }
  }

  for (var t = 0; t < threads.length && budgetLeft(); t++) {
    var messages = threads[t].getMessages();
    for (var m = 0; m < messages.length; m++) {
      if (!budgetLeft()) { reachedLimit = true; break; }
      var message = messages[m];
      var msgDate = message.getDate();
      if (msgDate.getTime() < cutoff.getTime()) continue;

      var subject = String(message.getSubject() || "");
      var sender = pzSenderLabel_(message.getFrom());
      var messageId = message.getId();
      if (pzIsWmOrderMail_(sender, subject)) {
        var wmKey = messageId + "|wm-order";
        if (existingKeys[wmKey]) continue;
        try {
          var wmRow = pzBuildRowFromWmMail_(message, sender, subject, msgDate, wmKey);
          if (wmRow) {
            buffer.push(wmRow);
            existingKeys[wmKey] = true;
            processed++;
          }
        } catch (wmErr) {}
        if (buffer.length >= 8) flush();
        continue;
      }
      if (pzIsExcludedMessage_(sender, subject)) continue;
      var attachments = [];
      try {
        attachments = message.getAttachments() || [];
      } catch (attErr) {
        attachments = [];
      }
      var pdfs = [];
      for (var a = 0; a < attachments.length; a++) {
        var ct = String(attachments[a].getContentType() || "").toLowerCase();
        var an = String(attachments[a].getName() || "").toLowerCase();
        if (ct.indexOf("pdf") !== -1 || an.indexOf(".pdf") !== -1) pdfs.push(attachments[a]);
      }

      if (pdfs.length) {
        for (var p = 0; p < pdfs.length; p++) {
          if (!budgetLeft()) { reachedLimit = true; break; }
          var dk = messageId + "|" + (pdfs[p].getName() || ("pdf" + p));
          if (existingKeys[dk]) continue;
          try {
            buffer.push(pzBuildRowFromPdf_(folder, message, pdfs[p], sender, subject, msgDate, dk, n4pLookup));
            existingKeys[dk] = true;
            processed++;
          } catch (rowErr) {
            continue;
          }
          if (buffer.length >= 8) flush();
        }
      }
    }
  }

  flush();
  return { added: added, reachedLimit: reachedLimit };
}

function pzAppendRows_(sheet, rows) {
  if (rows.length) {
    var startRow = Math.max(2, sheet.getLastRow() + 1);
    sheet.getRange(startRow, 1, rows.length, 15).setValues(rows);
  }
  SpreadsheetApp.flush();
}

function pzSetLastSync_(sheet, syncedAt) {
  sheet.getRange(1, 17).setValue(syncedAt);
  PropertiesService.getScriptProperties().setProperty(PACKZETTEL_SYNC_PROPERTY_KEY, String(syncedAt.getTime()));
  SpreadsheetApp.flush();
}

function pzGetLastSync_(sheet) {
  var cellVal = sheet.getRange(1, 17).getValue();
  if (cellVal instanceof Date && !isNaN(cellVal.getTime())) return cellVal;
  var props = PropertiesService.getScriptProperties().getProperty(PACKZETTEL_SYNC_PROPERTY_KEY);
  if (props) {
    var parsed = new Date(Number(props));
    if (!isNaN(parsed.getTime())) return parsed;
  }
  return null;
}

function syncPackzettelToSheet() {
  var sheet = pzGetOrCreateSheet_();
  var lastSync = pzGetLastSync_(sheet);
  var existingKeys = pzReadExistingKeys_(sheet);

  try {
    var result = pzCollectRows_(sheet, existingKeys, lastSync);
  } catch (e) {
    if (isGmailQuotaError_(e)) {
      return { success: false, error: "Gmail-Tageslimit erreicht", message: String(e.message || e) };
    }
    throw e;
  }

  var partial = !!result.reachedLimit;
  if (!partial) pzSetLastSync_(sheet, new Date());
  var retried = { ocred: 0, remaining: 0 };
  try { retried = pzRetryEmptyOcr_(sheet, 10, 90000); } catch (retryErr) {}
  return { success: true, added: result.added, partial: partial, incremental: !!lastSync, ocrRetried: retried.ocred, ocrRemaining: retried.remaining };
}

function pzRetryEmptyOcr_(sheet, maxDocs, budgetMs) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2 || !PACKZETTEL_ENABLE_OCR) return { ocred: 0, remaining: 0 };
  var n = lastRow - 1;
  var values = sheet.getRange(2, 1, n, 15).getValues();
  var startMs = Date.now();
  var ocred = 0;
  var remaining = 0;
  var n4pLookup = pzBuildN4pStockLookup_(sheet);
  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    if (String(row[2] || "") !== "pdf") continue;
    if (String(row[13] || "").trim()) continue;
    var fileId = String(row[9] || "").trim();
    if (!fileId) continue;
    if (ocred >= maxDocs || Date.now() - startMs > budgetMs) {
      remaining++;
      continue;
    }
    var text = "";
    try {
      text = pzOcrPdfText_(DriveApp.getFileById(fileId).getBlob());
    } catch (e) {
      text = "";
    }
    if (!text) {
      remaining++;
      continue;
    }
    ocred++;
    var haystack = text + "\n" + String(row[8] || "");
    var order = pzExtractOrderNumber_(haystack) || String(row[3] || "");
    var ref = pzExtractReference_(haystack, order);
    var stock = pzDeriveStockFromRef_(pzExtractStockId_(haystack), ref) || pzResolveStockViaN4pLookup_(haystack, order, ref, n4pLookup);
    var sheetRow = i + 2;
    sheet.getRange(sheetRow, 4, 1, 5).setValues([[
      order,
      ref || row[4],
      stock || row[5],
      pzExtractKennzeichen_(haystack) || row[6],
      pzExtractOrderDate_(haystack) || row[7]
    ]]);
    sheet.getRange(sheetRow, 14).setValue(text.substring(0, PACKZETTEL_MAX_TEXT));
  }
  if (ocred) SpreadsheetApp.flush();
  return { ocred: ocred, remaining: remaining };
}

function syncPackzettelFull() {
  var sheet = pzGetOrCreateSheet_();
  var existingKeys = pzReadExistingKeys_(sheet);
  var result = pzCollectRows_(sheet, existingKeys, null);
  var partial = !!result.reachedLimit;
  if (!partial) pzSetLastSync_(sheet, new Date());
  return { success: true, added: result.added, partial: partial, full: true };
}

function reprocessPackzettelMissing() {
  var sheet = pzGetOrCreateSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: true, updated: 0, ocred: 0, remaining: 0 };

  var n = lastRow - 1;
  var values = sheet.getRange(2, 1, n, 15).getValues();
  var extractBlock = sheet.getRange(2, 4, n, 5).getValues();
  var rawBlock = sheet.getRange(2, 14, n, 1).getValues();

  var startMs = Date.now();
  var updated = 0;
  var ocred = 0;
  var remaining = 0;

  var n4pLookup = pzBuildN4pStockLookup_(sheet);
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var kind = String(row[2] || "");
    if (kind !== "pdf") continue;

    var text = String(row[13] || "");
    var fileId = String(row[9] || "").trim();

    if (!text && fileId) {
      if (ocred >= PACKZETTEL_MAX_DOCS_PER_RUN || (Date.now() - startMs > PACKZETTEL_TIME_BUDGET_MS)) {
        remaining++;
        continue;
      }
      try {
        text = pzOcrPdfText_(DriveApp.getFileById(fileId).getBlob());
      } catch (e) {
        text = "";
      }
      if (text) {
        ocred++;
        rawBlock[i][0] = text.substring(0, PACKZETTEL_MAX_TEXT);
      } else {
        remaining++;
        continue;
      }
    }

    if (!text) continue;

    var haystack = text + "\n" + String(row[8] || "");
    var order = pzExtractOrderNumber_(haystack);
    var ref = pzExtractReference_(haystack, order);
    var stock = pzDeriveStockFromRef_(pzExtractStockId_(haystack), ref) || pzResolveStockViaN4pLookup_(haystack, order, ref, n4pLookup);
    if (stock && String(row[1] || "") === "n4.parts") {
      pzAddN4pLookupFromText_(n4pLookup, haystack, stock);
    }
    var kennz = pzExtractKennzeichen_(haystack);
    var oDate = pzExtractOrderDate_(haystack);

    extractBlock[i][0] = order;
    extractBlock[i][1] = ref;
    extractBlock[i][2] = stock;
    extractBlock[i][3] = kennz;
    extractBlock[i][4] = oDate;
    updated++;
  }

  sheet.getRange(2, 4, n, 5).setValues(extractBlock);
  sheet.getRange(2, 14, n, 1).setValues(rawBlock);
  SpreadsheetApp.flush();
  return { success: true, updated: updated, ocred: ocred, remaining: remaining };
}

function backfillWmOrders() {
  var sheet = pzGetOrCreateSheet_();
  var existingKeys = pzReadExistingKeys_(sheet);
  var cutoff = pzGetSyncCutoff_();
  var query = "from:wm.de subject:\"Online Bestellung\" after:" + getGmailSyncAfterQuery_(cutoff);
  var threads = fetchGmailThreadsSince_(query, cutoff, {}, 10);
  var rows = [];
  var startMs = Date.now();
  var stopped = false;
  for (var t = 0; t < threads.length; t++) {
    if (Date.now() - startMs > 240000) { stopped = true; break; }
    var messages = threads[t].getMessages();
    for (var m = 0; m < messages.length; m++) {
      var message = messages[m];
      var msgDate = message.getDate();
      if (msgDate.getTime() < cutoff.getTime()) continue;
      var subject = String(message.getSubject() || "");
      var sender = pzSenderLabel_(message.getFrom());
      if (!pzIsWmOrderMail_(sender, subject)) continue;
      var key = message.getId() + "|wm-order";
      if (existingKeys[key]) continue;
      try {
        var row = pzBuildRowFromWmMail_(message, sender, subject, msgDate, key);
        if (row) {
          rows.push(row);
          existingKeys[key] = true;
        }
      } catch (e) {}
    }
  }
  pzAppendRows_(sheet, rows);
  SpreadsheetApp.flush();
  return { success: true, added: rows.length, threads: threads.length, partial: stopped };
}

function testBackfillWmOrders() {
  Logger.log(JSON.stringify(backfillWmOrders(), null, 2));
}

function backfillGettygoOrders() {
  var sheet = pzGetOrCreateSheet_();
  var existingKeys = pzReadExistingKeys_(sheet);
  var cutoff = pzGetSyncCutoff_();
  var query = "(from:gettygo.com OR from:gettygo.de) has:attachment after:" + getGmailSyncAfterQuery_(cutoff);
  var threads = fetchGmailThreadsSince_(query, cutoff, {}, 10);
  var folder = pzGetOrCreateFolder_();
  var n4pLookup = pzBuildN4pStockLookup_(sheet);
  var rows = [];
  var startMs = Date.now();
  var stopped = false;
  for (var t = 0; t < threads.length; t++) {
    if (Date.now() - startMs > 240000) { stopped = true; break; }
    var messages = threads[t].getMessages();
    for (var m = 0; m < messages.length; m++) {
      var message = messages[m];
      var msgDate = message.getDate();
      if (msgDate.getTime() < cutoff.getTime()) continue;
      var subject = String(message.getSubject() || "");
      var sender = pzSenderLabel_(message.getFrom());
      if (sender !== "gettygo.com") continue;
      var atts = [];
      try { atts = message.getAttachments() || []; } catch (e) { atts = []; }
      for (var a = 0; a < atts.length; a++) {
        var ct = String(atts[a].getContentType() || "").toLowerCase();
        var an = String(atts[a].getName() || "").toLowerCase();
        if (ct.indexOf("pdf") === -1 && an.indexOf(".pdf") === -1) continue;
        var dk = message.getId() + "|" + (atts[a].getName() || ("pdf" + a));
        if (existingKeys[dk]) continue;
        try {
          var row = pzBuildRowFromPdf_(folder, message, atts[a], sender, subject, msgDate, dk, n4pLookup);
          if (row) {
            rows.push(row);
            existingKeys[dk] = true;
          }
        } catch (err) {}
      }
    }
  }
  pzAppendRows_(sheet, rows);
  SpreadsheetApp.flush();
  return { success: true, added: rows.length, threads: threads.length, partial: stopped };
}

function testBackfillGettygoOrders() {
  Logger.log(JSON.stringify(backfillGettygoOrders(), null, 2));
}

function testReprocessPackzettel() {
  Logger.log(JSON.stringify(reprocessPackzettelMissing(), null, 2));
}

function cleanupPackzettelWmRows() {
  var sheet = pzGetOrCreateSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: true, removed: 0, kept: 0, trashedFiles: 0 };

  var n = lastRow - 1;
  var values = sheet.getRange(2, 1, n, 15).getValues();
  var keep = [];
  var removed = 0;
  var trashedFiles = 0;

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var sender = String(row[1] || "").trim();
    var subject = String(row[8] || "");
    if (String(row[2] || "") === "wm-order" || !pzIsExcludedMessage_(sender, subject)) {
      keep.push(row);
      continue;
    }
    removed++;
    var fileId = String(row[9] || "").trim();
    if (fileId) {
      try {
        DriveApp.getFileById(fileId).setTrashed(true);
        trashedFiles++;
      } catch (e) {}
    }
  }

  if (removed) {
    sheet.getRange(2, 1, n, 15).clearContent();
    if (keep.length) {
      sheet.getRange(2, 1, keep.length, 15).setValues(keep);
    }
    SpreadsheetApp.flush();
  }
  return { success: true, removed: removed, kept: keep.length, trashedFiles: trashedFiles };
}

function testCleanupPackzettelWmRows() {
  Logger.log(JSON.stringify(cleanupPackzettelWmRows(), null, 2));
}

function installPackzettelSyncTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "syncPackzettelToSheet") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("syncPackzettelToSheet").timeBased().everyMinutes(30).create();
  return { success: true, message: "Packzettel-Trigger alle 30 Minuten aktiv" };
}

function testPackzettelSyncNow() {
  Logger.log(JSON.stringify(syncPackzettelToSheet(), null, 2));
}

function testPackzettelOcr() {
  var out = {
    driveAdvancedServiceAvailable: (typeof Drive !== "undefined" && !!Drive.Files),
    foundPdf: false,
    attachment: "",
    insertOk: false,
    docAppTextLength: 0,
    exportTextLength: 0,
    finalTextLength: 0,
    orderNumber: "",
    referenceNumber: "",
    stockId: "",
    kennzeichen: "",
    error: "",
    textPreview: ""
  };

  var query = 'from:noreply@n4.parts subject:Packzettel has:attachment newer_than:14d';
  var threads = GmailApp.search(query, 0, 10);
  if (!threads.length) {
    query = PACKZETTEL_QUERY + " has:attachment newer_than:14d";
    threads = GmailApp.search(query, 0, 10);
  }

  var blob = null;
  for (var t = 0; t < threads.length && !blob; t++) {
    var messages = threads[t].getMessages();
    for (var m = 0; m < messages.length && !blob; m++) {
      var atts = messages[m].getAttachments() || [];
      for (var a = 0; a < atts.length; a++) {
        var ct = String(atts[a].getContentType() || "").toLowerCase();
        var an = String(atts[a].getName() || "").toLowerCase();
        if (ct.indexOf("pdf") === -1 && an.indexOf(".pdf") === -1) continue;
        blob = atts[a].copyBlob();
        out.foundPdf = true;
        out.attachment = atts[a].getName();
        break;
      }
    }
  }

  if (!blob) {
    Logger.log(JSON.stringify(out, null, 2));
    return out;
  }

  if (!out.driveAdvancedServiceAvailable) {
    out.error = "Drive advanced service NOT enabled (Dienste/Services + -> Drive API).";
    Logger.log(JSON.stringify(out, null, 2));
    return out;
  }

  var docId = null;
  try {
    var inserted = pzDriveConvertToDoc_(blob);
    docId = inserted.id;
    out.insertOk = true;
  } catch (e) {
    out.error = "Drive convert failed: " + e.message;
    Logger.log(JSON.stringify(out, null, 2));
    return out;
  }

  var text = "";
  try {
    text = DocumentApp.openById(docId).getBody().getText();
    out.docAppTextLength = text.length;
  } catch (readErr) {
    out.error = "DocumentApp read failed: " + readErr.message;
  }

  if (!text) {
    try {
      var url = "https://www.googleapis.com/drive/v3/files/" + docId + "/export?mimeType=text%2Fplain";
      var resp = UrlFetchApp.fetch(url, {
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() === 200) {
        text = resp.getContentText();
        out.exportTextLength = text.length;
      } else {
        out.error = (out.error ? out.error + " | " : "") + "export HTTP " + resp.getResponseCode();
      }
    } catch (expErr) {
      out.error = (out.error ? out.error + " | " : "") + "export failed: " + expErr.message;
    }
  }

  pzDriveRemove_(docId);

  out.finalTextLength = text.length;
  out.orderNumber = pzExtractOrderNumber_(text);
  out.referenceNumber = pzExtractReference_(text, out.orderNumber);
  out.stockId = pzDeriveStockFromRef_(pzExtractStockId_(text), out.referenceNumber);
  out.kennzeichen = pzExtractKennzeichen_(text);
  out.textPreview = text.substring(0, 400);

  Logger.log(JSON.stringify(out, null, 2));
  return out;
}
