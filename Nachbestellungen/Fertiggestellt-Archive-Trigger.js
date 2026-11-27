const FERTIG_ARCHIVE_MAIN_ID = "1VGCAHUbOPgsInQICA1GnrtKg1EPK1d1zWB-GkLi6iVE";
const FERTIG_ARCHIVE_STATUSES = {
  fertiggestellt: true,
  b2a1: true
};
const FERTIG_ARCHIVE_LOCK_MS = 240000;
const FERTIG_ARCHIVE_LOCK_ATTEMPTS = 2;
const FERTIG_ARCHIVE_RETRY_PAUSE_MS = 10000;
const FERTIG_ARCHIVE_DEFERRED_FN = "archiveFertiggestelltRowsDeferred";
const FERTIG_ARCHIVE_DEFERRED_DELAY_MS = 1200000;
const FERTIG_ARCHIVE_CONTINUE_DELAY_MS = 120000;
const FERTIG_ARCHIVE_TIME_BUDGET_MS = 240000;
const FERTIG_ARCHIVE_TRIGGER_FN = "archiveFertiggestelltRows";
const FERTIG_ARCHIVE_TRIGGER_TZ = "Europe/Berlin";
const FERTIG_ARCHIVE_TRIGGER_HOUR = 22;
const FERTIG_ARCHIVE_TRIGGER_MINUTE = 0;

function normFertigHeader_(s) {
  return String(s || "")
    .trim()
    .toLowerCase()
    .replace(/\u00a0/g, " ")
    .replace(/[\u200b-\u200d\ufeff]/g, "")
    .replace(/\s+/g, " ");
}

function fertigStatusNorm_(val) {
  if (val == null || val === "") return "";
  if (Object.prototype.toString.call(val) === "[object Date]") return "";
  if (typeof val === "object") {
    try {
      const t = String(val);
      if (t && t !== "[object Object]") return normFertigHeader_(t);
    } catch (e) {}
    return "";
  }
  return normFertigHeader_(val);
}

function isFertiggestelltStatus_(value, displayValue) {
  const a = fertigStatusNorm_(value);
  const b = fertigStatusNorm_(displayValue);
  if (a && FERTIG_ARCHIVE_STATUSES[a]) return true;
  if (b && FERTIG_ARCHIVE_STATUSES[b]) return true;
  return false;
}

function fertigSheetRowRange_(sheet, row, lastCol) {
  return sheet.getRange(row, 1, 1, lastCol);
}

function getFertigArchiveSpreadsheet_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(FERTIG_ARCHIVE_MAIN_ID);
}

function findColInHeaderRow_(headerValues, names, fallbackCol) {
  for (let c = 0; c < headerValues.length; c++) {
    const h = normFertigHeader_(headerValues[c]);
    if (names.indexOf(h) !== -1) return c + 1;
  }
  return fallbackCol;
}

function findStatusColInHeaderRow_(headerValues) {
  return findColInHeaderRow_(headerValues, ["status"], 11);
}

function getFertigEntryIdCol_(sheet, headerValues) {
  if (typeof getEntryIdCol === "function") {
    try {
      const col = getEntryIdCol(sheet);
      if (col > 0) return col;
    } catch (e) {}
  }
  if (headerValues) {
    const found = findColInHeaderRow_(headerValues, ["entryid", "entry id", "entry_id", "entry-id"], 0);
    if (found > 0) return found;
  }
  const name = sheet ? sheet.getName() : "";
  if (name === "Nachbestellung" || name === "Dashboard") return 15;
  return 27;
}

function nachbestellungFertigBounds_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const lastRow = sheet.getLastRow();
  const scanRows = Math.min(40, Math.max(1, lastRow));
  let headerRow = 1;
  let statusCol = 11;
  let stockCol = 2;
  let headerVals = null;
  let found = false;
  for (let r = 1; r <= scanRows; r++) {
    const row = fertigSheetRowRange_(sheet, r, lastCol).getValues()[0];
    let hasStatus = false;
    let hasStock = false;
    let rowStatusCol = 11;
    let rowStockCol = 2;
    for (let c = 0; c < row.length; c++) {
      const n = normFertigHeader_(row[c]);
      if (n === "status") {
        hasStatus = true;
        rowStatusCol = c + 1;
      }
      if (n === "stock id") {
        hasStock = true;
        rowStockCol = c + 1;
      }
    }
    if (hasStatus && hasStock) {
      headerRow = r;
      statusCol = rowStatusCol;
      stockCol = rowStockCol;
      headerVals = row;
      found = true;
      break;
    }
  }
  const dataStart = found ? headerRow + 1 : 2;
  const dataEnd = lastRow;
  if (dataEnd < dataStart) return null;
  const entryIdCol = getFertigEntryIdCol_(sheet, headerVals);
  return {
    dataStart: dataStart,
    dataEnd: dataEnd,
    statusCol: statusCol,
    stockCol: stockCol,
    entryIdCol: entryIdCol,
    headerRow: headerRow
  };
}

function inputExitFertigBounds_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headerRow = 2;
  let statusCol = 11;
  let stockCol = 2;
  let hdr = null;
  if (sheet.getLastRow() >= headerRow) {
    hdr = fertigSheetRowRange_(sheet, headerRow, lastCol).getValues()[0];
    statusCol = findStatusColInHeaderRow_(hdr);
    stockCol = findColInHeaderRow_(hdr, ["stock id"], 2);
  }
  const dataStart = 3;
  const last = sheet.getLastRow();
  if (last < dataStart) return null;
  const entryIdCol = getFertigEntryIdCol_(sheet, hdr);
  return {
    dataStart: dataStart,
    dataEnd: last,
    statusCol: statusCol,
    stockCol: stockCol,
    entryIdCol: entryIdCol,
    headerRow: headerRow
  };
}

function dashboardFertigBounds_(sheet) {
  if (!sheet) return null;
  const lastRow = sheet.getLastRow();
  if (typeof getDashboardLayout === "function") {
    try {
      const lo = getDashboardLayout(sheet);
      if (lastRow < lo.dataStartRow) return null;
      return {
        dataStart: lo.dataStartRow,
        dataEnd: lastRow,
        statusCol: lo.cols.status,
        stockCol: lo.cols.stockId,
        entryIdCol: lo.cols.entryId,
        headerRow: lo.headerRow
      };
    } catch (e) {}
  }
  return nachbestellungFertigBounds_(sheet);
}

function ensureFertigArchiveSheet_(ss, sourceName, archiveName, headerRow) {
  let archive = ss.getSheetByName(archiveName);
  if (archive) return archive;
  const source = ss.getSheetByName(sourceName);
  archive = ss.insertSheet(archiveName);
  if (!source) return archive;
  const lastCol = Math.max(1, source.getLastColumn());
  const hr = headerRow > 0 ? headerRow : 1;
  fertigSheetRowRange_(source, hr, lastCol).copyTo(fertigSheetRowRange_(archive, 1, lastCol));
  return archive;
}

function collectFertiggestelltRows_(sheet, bounds) {
  const numRows = bounds.dataEnd - bounds.dataStart + 1;
  if (numRows <= 0) return [];
  const statusRange = sheet.getRange(bounds.dataStart, bounds.statusCol, numRows, 1);
  const values = statusRange.getValues();
  const displays = statusRange.getDisplayValues();
  const rows = [];
  for (let i = 0; i < numRows; i++) {
    if (!isFertiggestelltStatus_(values[i][0], displays[i][0])) continue;
    rows.push(bounds.dataStart + i);
  }
  return rows;
}

function collectFertiggestelltEntries_(sheet, bounds) {
  const numRows = bounds.dataEnd - bounds.dataStart + 1;
  if (numRows <= 0) return [];
  const statusRange = sheet.getRange(bounds.dataStart, bounds.statusCol, numRows, 1);
  const values = statusRange.getValues();
  const displays = statusRange.getDisplayValues();
  const stockCol = bounds.stockCol || 2;
  const eidCol = bounds.entryIdCol || 0;
  const maxCol = sheet.getMaxColumns();
  const stocks = stockCol <= maxCol ? sheet.getRange(bounds.dataStart, stockCol, numRows, 1).getValues() : null;
  const eids = eidCol > 0 && eidCol <= maxCol ? sheet.getRange(bounds.dataStart, eidCol, numRows, 1).getValues() : null;
  const entries = [];
  for (let i = 0; i < numRows; i++) {
    if (!isFertiggestelltStatus_(values[i][0], displays[i][0])) continue;
    entries.push({
      row: bounds.dataStart + i,
      stockId: stocks ? String(stocks[i][0] || "").trim() : "",
      entryId: eids ? String(eids[i][0] || "").trim() : ""
    });
  }
  return entries;
}

function deleteFertigRowSafe_(sheet, row) {
  if (typeof archiveDeleteRowSafe_ === "function") {
    archiveDeleteRowSafe_(sheet, row);
    return;
  }
  if (sheet.getMaxRows() <= sheet.getFrozenRows() + 1) {
    sheet.insertRowAfter(sheet.getMaxRows());
  }
  sheet.deleteRow(row);
}

function moveFertiggestelltRowsOnSheet_(ss, sourceName, archiveName, boundsFn, deadlineMs) {
  const sheet = ss.getSheetByName(sourceName);
  if (!sheet) return { moved: 0, hasMore: false };
  const bounds = boundsFn(sheet);
  if (!bounds) return { moved: 0, hasMore: false };
  const archive = ensureFertigArchiveSheet_(ss, sourceName, archiveName, bounds.headerRow);
  const lastCol = Math.max(1, sheet.getLastColumn());
  const toMove = collectFertiggestelltRows_(sheet, bounds);
  let moved = 0;
  let hasMore = false;
  for (let i = toMove.length - 1; i >= 0; i--) {
    if (deadlineMs && Date.now() >= deadlineMs) {
      hasMore = true;
      break;
    }
    const row = toMove[i];
    try {
      if (typeof archiveCopyFormattedRowToBottom === "function") {
        archiveCopyFormattedRowToBottom(sheet, row, archive, lastCol);
      } else {
        const destRow = archive.getLastRow() + 1;
        fertigSheetRowRange_(sheet, row, lastCol).copyTo(fertigSheetRowRange_(archive, destRow, lastCol));
      }
      deleteFertigRowSafe_(sheet, row);
      moved++;
    } catch (e) {
      try {
        if (typeof logDebug === "function") {
          logDebug("moveFertiggestelltRowsOnSheet_ " + sourceName + " row " + row + ": " + e);
        }
      } catch (e2) {}
    }
  }
  return { moved: moved, hasMore: hasMore };
}

function acquireFertigArchiveLock_() {
  for (let attempt = 1; attempt <= FERTIG_ARCHIVE_LOCK_ATTEMPTS; attempt++) {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(FERTIG_ARCHIVE_LOCK_MS);
      return { lock: lock, attempt: attempt };
    } catch (e) {
      try {
        if (typeof logDebug === "function") {
          logDebug(
            "archiveFertiggestelltRows: Lock-Versuch " +
              attempt +
              "/" +
              FERTIG_ARCHIVE_LOCK_ATTEMPTS +
              " nach " +
              FERTIG_ARCHIVE_LOCK_MS +
              "ms fehlgeschlagen"
          );
        }
      } catch (e2) {}
      if (attempt < FERTIG_ARCHIVE_LOCK_ATTEMPTS) {
        Utilities.sleep(FERTIG_ARCHIVE_RETRY_PAUSE_MS);
      }
    }
  }
  return null;
}

function removeFertigDeferredTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === FERTIG_ARCHIVE_DEFERRED_FN) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

function scheduleFertigArchiveDeferred_(delayMs, force) {
  try {
    const props = PropertiesService.getScriptProperties();
    if (!force && props.getProperty("fertigArchiveDeferred")) return false;
    removeFertigDeferredTriggers_();
    const waitMs = delayMs != null && delayMs > 0 ? delayMs : FERTIG_ARCHIVE_DEFERRED_DELAY_MS;
    props.setProperty("fertigArchiveDeferred", String(Date.now()));
    ScriptApp.newTrigger(FERTIG_ARCHIVE_DEFERRED_FN)
      .timeBased()
      .after(waitMs)
      .create();
    if (typeof logDebug === "function") {
      logDebug(
        "archiveFertiggestelltRows: Nachhol-Trigger in " + Math.round(waitMs / 60000) + " Min geplant"
      );
    }
    return true;
  } catch (e) {
    return false;
  }
}

function archiveFertiggestelltRowsDeferred() {
  removeFertigDeferredTriggers_();
  try {
    PropertiesService.getScriptProperties().deleteProperty("fertigArchiveDeferred");
  } catch (e) {}
  return archiveFertiggestelltRows({ deferred: true });
}

function archiveFertiggestelltRows(options) {
  options = options || {};
  const acquired = acquireFertigArchiveLock_();
  const lock = acquired ? acquired.lock : null;
  if (!lock) {
    if (!options.deferred && !options.manual) {
      scheduleFertigArchiveDeferred_(FERTIG_ARCHIVE_DEFERRED_DELAY_MS, false);
    }
    try {
      if (typeof logDebug === "function") {
        logDebug("archiveFertiggestelltRows: LOCK nicht frei – Lauf übersprungen (Cleanup/Queue/Sync aktiv?)");
      }
    } catch (e) {}
    return { ok: false, fehler: "Lock nicht frei – anderer Script-Lauf aktiv. Kurz warten und runFertiggestelltArchiveNow erneut ausführen." };
  }
  const runStart = Date.now();
  const deadlineMs = runStart + FERTIG_ARCHIVE_TIME_BUDGET_MS;
  let hasMore = false;
  let continued = false;
  try {
    const ss = getFertigArchiveSpreadsheet_();
    if (!ss) return { ok: false, fehler: "Hauptmappe nicht erreichbar." };
    let nbMoved = 0;
    let exitMoved = 0;
    let dashMoved = 0;
    let qcMoved = 0;
    let meMoved = 0;
    let laMoved = 0;

    if (typeof archiveEntry === "function") {
      const seenEids = {};
      const byEid = [];
      const sources = [
        { name: "Nachbestellung", boundsFn: nachbestellungFertigBounds_ },
        { name: "Input Exit", boundsFn: inputExitFertigBounds_ },
        { name: "Dashboard", boundsFn: dashboardFertigBounds_ }
      ];
      for (let s = 0; s < sources.length; s++) {
        const sh = ss.getSheetByName(sources[s].name);
        if (!sh) continue;
        const b = sources[s].boundsFn(sh);
        if (!b) continue;
        const found = collectFertiggestelltEntries_(sh, b);
        for (let i = 0; i < found.length; i++) {
          const eid = found[i].entryId;
          if (!eid) continue;
          if (seenEids[eid]) {
            if (!seenEids[eid].stockId && found[i].stockId) seenEids[eid].stockId = found[i].stockId;
            continue;
          }
          const item = { entryId: eid, stockId: found[i].stockId };
          seenEids[eid] = item;
          byEid.push(item);
        }
      }
      if (typeof archiveEntriesBatchByIds_ === "function") {
        const chunkSize = typeof ARCHIVE_BATCH_CHUNK_SIZE === "number" && ARCHIVE_BATCH_CHUNK_SIZE > 0 ? ARCHIVE_BATCH_CHUNK_SIZE : 40;
        for (let k = 0; k < byEid.length; k += chunkSize) {
          if (Date.now() >= deadlineMs) {
            hasMore = true;
            break;
          }
          const chunk = byEid.slice(k, k + chunkSize);
          try {
            const detail = archiveEntriesBatchByIds_(ss, chunk);
            if (detail) {
              nbMoved += detail.nbMoved || 0;
              exitMoved += detail.inputExitMoved || 0;
              dashMoved += detail.dashboardMoved || 0;
              qcMoved += detail.inputQCMoved || 0;
              meMoved += detail.inputMeMoved || 0;
              laMoved += detail.inputLaMoved || 0;
            }
            try { SpreadsheetApp.flush(); } catch (eFlChunk) {}
          } catch (eBatch) {
            try {
              if (typeof logDebug === "function") {
                logDebug("archiveFertiggestelltRows batch k=" + k + ": " + eBatch);
              }
            } catch (eLogB) {}
          }
        }
      } else {
        for (let k = 0; k < byEid.length; k++) {
          if (Date.now() >= deadlineMs) {
            hasMore = true;
            break;
          }
          try {
            const detail = archiveEntry(byEid[k].stockId, byEid[k].entryId, { returnDetails: true, skipFlush: true });
            if (detail) {
              nbMoved += detail.nbMoved || 0;
              exitMoved += detail.inputExitMoved || 0;
              dashMoved += detail.dashboardMoved || 0;
              qcMoved += detail.inputQCMoved || 0;
              meMoved += detail.inputMeMoved || 0;
              laMoved += detail.inputLaMoved || 0;
            }
          } catch (eArch) {
            try {
              if (typeof logDebug === "function") {
                logDebug("archiveFertiggestelltRows entryId=" + byEid[k].entryId + ": " + eArch);
              }
            } catch (eLog) {}
          }
        }
      }
    }

    if (!hasMore) {
      const nbRes = moveFertiggestelltRowsOnSheet_(ss, "Nachbestellung", "Nachbestellung_Archiv", nachbestellungFertigBounds_, deadlineMs);
      nbMoved += nbRes.moved;
      if (nbRes.hasMore) hasMore = true;
    }
    if (!hasMore) {
      const exRes = moveFertiggestelltRowsOnSheet_(ss, "Input Exit", "Input Exit_Archiv", inputExitFertigBounds_, deadlineMs);
      exitMoved += exRes.moved;
      if (exRes.hasMore) hasMore = true;
    }
    if (!hasMore) {
      const dashRes = moveFertiggestelltRowsOnSheet_(ss, "Dashboard", "Dashboard_Archiv", dashboardFertigBounds_, deadlineMs);
      dashMoved += dashRes.moved;
      if (dashRes.hasMore) hasMore = true;
    }

    try {
      SpreadsheetApp.flush();
    } catch (eFl) {}

    const total = nbMoved + exitMoved + dashMoved + qcMoved + meMoved + laMoved;
    if (hasMore && (total > 0 || !options.deferred)) {
      continued = scheduleFertigArchiveDeferred_(FERTIG_ARCHIVE_CONTINUE_DELAY_MS, true);
    }

    try {
      if (typeof logDebug === "function") {
        logDebug(
          "archiveFertiggestelltRows: NB=" + nbMoved +
            " Exit=" + exitMoved +
            " Dashboard=" + dashMoved +
            " QC=" + qcMoved +
            " ME=" + meMoved +
            " LA=" + laMoved +
            " total=" + total +
            (hasMore ? " (Zeitlimit erreicht, Fortsetzung=" + continued + ")" : "")
        );
      }
    } catch (e) {}
    return {
      ok: true,
      nbMoved: nbMoved,
      exitMoved: exitMoved,
      dashMoved: dashMoved,
      qcMoved: qcMoved,
      meMoved: meMoved,
      laMoved: laMoved,
      total: total,
      hasMore: hasMore,
      continued: continued
    };
  } catch (err) {
    return { ok: false, fehler: String(err && err.message ? err.message : err) };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

function installFertiggestelltArchiveTrigger_(silent) {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === FERTIG_ARCHIVE_TRIGGER_FN) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger(FERTIG_ARCHIVE_TRIGGER_FN)
    .timeBased()
    .everyDays(1)
    .atHour(FERTIG_ARCHIVE_TRIGGER_HOUR)
    .nearMinute(FERTIG_ARCHIVE_TRIGGER_MINUTE)
    .inTimezone(FERTIG_ARCHIVE_TRIGGER_TZ)
    .create();
  try {
    PropertiesService.getScriptProperties().setProperty(
      "fertigArchiveTriggerCfg",
      FERTIG_ARCHIVE_TRIGGER_HOUR + ":" + FERTIG_ARCHIVE_TRIGGER_MINUTE + "@" + FERTIG_ARCHIVE_TRIGGER_TZ
    );
  } catch (eCfg) {}
  if (silent) return;
  try {
    SpreadsheetApp.getUi().alert(
      "Archiv-Trigger installiert (Status: Fertiggestellt, B2A1).\n" +
        "Läuft täglich um ca. " +
        FERTIG_ARCHIVE_TRIGGER_HOUR +
        ":" +
        (FERTIG_ARCHIVE_TRIGGER_MINUTE < 10 ? "0" : "") +
        FERTIG_ARCHIVE_TRIGGER_MINUTE +
        " Uhr (" +
        FERTIG_ARCHIVE_TRIGGER_TZ +
        ")."
    );
  } catch (e) {}
}

function installFertiggestelltArchiveTrigger() {
  installFertiggestelltArchiveTrigger_(false);
}

function uninstallFertiggestelltArchiveTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === FERTIG_ARCHIVE_TRIGGER_FN) {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  try {
    SpreadsheetApp.getUi().alert(
      removed > 0
        ? "Fertiggestellt-Archiv Trigger entfernt (" + removed + ")."
        : "Kein Fertiggestellt-Archiv Trigger gefunden."
    );
  } catch (e) {}
}

function runFertiggestelltArchiveNow() {
  const res = archiveFertiggestelltRows({ manual: true });
  try {
    if (res && res.ok) {
      const inputsOther = (res.qcMoved || 0) + (res.meMoved || 0) + (res.laMoved || 0);
      SpreadsheetApp.getUi().alert(
        "Archivierung " + (res.hasMore ? "Teil-Durchlauf fertig." : "fertig.") + "\n" +
          "Dashboard: " + (res.dashMoved || 0) + " Zeilen\n" +
          "Nachbestellung: " + (res.nbMoved || 0) + " Zeilen\n" +
          "Input Exit: " + (res.exitMoved || 0) + " Zeilen\n" +
          "Inputs (QC/ME/LA): " + inputsOther + " Zeilen\n" +
          "(Status: Fertiggestellt oder B2A1, alle Tabs per EntryID)" +
          (res.hasMore && res.continued ? "\n\nRest wird automatisch in ca. 2 Min weiter archiviert." : "")
      );
    } else {
      SpreadsheetApp.getUi().alert((res && res.fehler) || "Archivierung hat nicht geklappt.");
    }
  } catch (e) {}
  return res;
}

function ensureFertiggestelltArchiveTrigger_() {
  const cfgKey = "fertigArchiveTriggerCfg";
  const cfgWant =
    FERTIG_ARCHIVE_TRIGGER_HOUR + ":" + FERTIG_ARCHIVE_TRIGGER_MINUTE + "@" + FERTIG_ARCHIVE_TRIGGER_TZ;
  let cfgHave = "";
  try {
    cfgHave = PropertiesService.getScriptProperties().getProperty(cfgKey) || "";
  } catch (e) {}
  const triggers = ScriptApp.getProjectTriggers();
  let hasMain = false;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === FERTIG_ARCHIVE_TRIGGER_FN) hasMain = true;
  }
  if (hasMain && cfgHave === cfgWant) return;
  installFertiggestelltArchiveTrigger_(true);
  try {
    PropertiesService.getScriptProperties().setProperty(cfgKey, cfgWant);
  } catch (e2) {}
}
