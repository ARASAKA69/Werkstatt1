var BL_VERSION = "1.2.0";
var BL_SHEET_ID = "1H-iQQNsvvZr5gkaUrgV1Xzj9pGonYFTW73XpTEPxKKQ";
var BL_SOURCE_SHEET = "Bestellungen";
var BL_ARCHIVE_SHEET = "ARCHIVE";
var BL_STATUS_COL = 7;
var BL_DATA_START_COL = 2;
var BL_DATA_END_COL = 8;
var BL_DATA_START_ROW = 5;
var BL_HEADER_ROW = 4;

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("Bestellungen")
      .addItem("Gelieferte jetzt archivieren", "moveAllGeliefertToArchive")
      .addItem("Auto-Archiv Trigger installieren", "installBestellungenArchiveOnEditTrigger")
      .addToUi();
  } catch (err) {}
}

function handleBestellungenGeliefertEdit_(e) {
  if (!e || !e.range) return;

  var startCol = e.range.getColumn();
  var endCol = e.range.getLastColumn();
  if (endCol < BL_STATUS_COL || startCol > BL_STATUS_COL) return;

  var startRow = e.range.getRow();
  var endRow = e.range.getLastRow();
  if (endRow < BL_DATA_START_ROW) return;

  if (startRow === endRow && startCol === endCol && typeof e.value === "string") {
    var raw = e.value.trim();
    if (raw.charAt(0) !== "=" && !isGeliefertStatus_(raw)) return;
  }

  var sheet = e.range.getSheet();
  if (sheet.getName() !== BL_SOURCE_SHEET) return;

  var ss = e.source || sheet.getParent();
  archiveAllGeliefertRows_(ss, sheet, 30000);
}

function archiveAllGeliefertRows_(ss, sourceSheet, lockWaitMs) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(lockWaitMs || 30000)) return 0;

  try {
    ss = ss || getBestellungenSpreadsheet_();
    var source = sourceSheet || ss.getSheetByName(BL_SOURCE_SHEET);
    var archive = ss.getSheetByName(BL_ARCHIVE_SHEET);
    if (!source || !archive) return 0;

    var lastRow = source.getLastRow();
    if (lastRow < BL_DATA_START_ROW) return 0;

    var numCols = BL_DATA_END_COL - BL_DATA_START_COL + 1;
    var numRows = lastRow - BL_DATA_START_ROW + 1;
    var statusOffset = BL_STATUS_COL - BL_DATA_START_COL;
    var values = source.getRange(BL_DATA_START_ROW, BL_DATA_START_COL, numRows, numCols).getValues();

    var rowsToArchive = [];
    var rowsToDelete = [];
    var nonEmptyCount = 0;

    for (var i = 0; i < values.length; i++) {
      var rowValues = values[i];
      if (isBestellungenRowEmpty_(rowValues)) continue;
      nonEmptyCount++;
      if (!isGeliefertStatus_(rowValues[statusOffset])) continue;
      if (!hasBestellungenOrderData_(rowValues, statusOffset)) continue;
      rowsToArchive.push(rowValues);
      rowsToDelete.push(BL_DATA_START_ROW + i);
    }

    if (rowsToArchive.length === 0) return 0;

    var targetRow = getBestellungenArchiveAppendRow_(archive, numCols);
    var neededLastRow = targetRow + rowsToArchive.length - 1;
    var maxRows = archive.getMaxRows();
    if (neededLastRow > maxRows) {
      archive.insertRowsAfter(maxRows, neededLastRow - maxRows);
    }

    archive.getRange(targetRow, BL_DATA_START_COL, rowsToArchive.length, numCols).setValues(rowsToArchive);

    var keepFirstRow = nonEmptyCount === rowsToDelete.length && rowsToDelete[0] === BL_DATA_START_ROW;
    if (keepFirstRow) {
      source.getRange(BL_DATA_START_ROW, BL_DATA_START_COL, 1, numCols).clearContent();
      rowsToDelete.shift();
    }

    deleteBestellungenRowsBatched_(source, rowsToDelete);
    SpreadsheetApp.flush();
    return rowsToArchive.length;
  } finally {
    lock.releaseLock();
  }
}

function deleteBestellungenRowsBatched_(sheet, sortedRowsAsc) {
  if (!sortedRowsAsc || sortedRowsAsc.length === 0) return;
  var idx = sortedRowsAsc.length - 1;
  while (idx >= 0) {
    var runEnd = sortedRowsAsc[idx];
    var runStart = runEnd;
    while (idx > 0 && sortedRowsAsc[idx - 1] === runStart - 1) {
      idx--;
      runStart = sortedRowsAsc[idx];
    }
    sheet.deleteRows(runStart, runEnd - runStart + 1);
    idx--;
  }
}

function getBestellungenArchiveAppendRow_(archiveSheet, numCols) {
  var lastRow = archiveSheet.getLastRow();
  if (lastRow < BL_DATA_START_ROW) return BL_DATA_START_ROW;
  var numRows = lastRow - BL_DATA_START_ROW + 1;
  var values = archiveSheet.getRange(BL_DATA_START_ROW, BL_DATA_START_COL, numRows, numCols).getValues();
  for (var i = values.length - 1; i >= 0; i--) {
    if (!isBestellungenRowEmpty_(values[i])) return BL_DATA_START_ROW + i + 1;
  }
  return BL_DATA_START_ROW;
}

function isBestellungenRowEmpty_(rowValues) {
  for (var i = 0; i < rowValues.length; i++) {
    if (String(rowValues[i] == null ? "" : rowValues[i]).trim() !== "") return false;
  }
  return true;
}

function hasBestellungenOrderData_(rowValues, statusOffset) {
  for (var i = 0; i < rowValues.length; i++) {
    if (i === statusOffset) continue;
    if (String(rowValues[i] == null ? "" : rowValues[i]).trim() !== "") return true;
  }
  return false;
}

function isGeliefertStatus_(value) {
  return normBestellungenStatus_(value) === "geliefert";
}

function normBestellungenStatus_(val) {
  return String(val == null ? "" : val)
    .replace(/\u00a0/g, " ")
    .replace(/[\u200b-\u200d\ufeff]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function getBestellungenSpreadsheet_() {
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (err) {}
  return SpreadsheetApp.openById(BL_SHEET_ID);
}

function moveAllGeliefertToArchive() {
  var ss = getBestellungenSpreadsheet_();
  var moved = archiveAllGeliefertRows_(ss, null, 120000);
  try {
    ss.toast(
      moved > 0
        ? moved + " gelieferte Bestellung(en) ins ARCHIVE verschoben."
        : "Keine gelieferten Bestellungen gefunden.",
      "Bestellungen",
      4
    );
  } catch (err) {}
  return moved;
}

function installBestellungenArchiveOnEditTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    var fn = triggers[i].getHandlerFunction();
    if (fn === "onEditBestellungenArchive" || fn === "onEdit") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("onEditBestellungenArchive")
    .forSpreadsheet(BL_SHEET_ID)
    .onEdit()
    .create();
  try {
    SpreadsheetApp.getUi().alert(
      "Bestellungen-Archiv Trigger installiert.\nNur noch ein Trigger aktiv (kein Doppel-Archiv mehr)."
    );
  } catch (err) {}
}

function onEditBestellungenArchive(e) {
  handleBestellungenGeliefertEdit_(e);
}
