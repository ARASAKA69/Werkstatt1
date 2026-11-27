const EXIT_ARCH_MAIN_ID = "1VGCAHUbOPgsInQICA1GnrtKg1EPK1d1zWB-GkLi6iVE";
const EXIT_ARCH_INPUT_SHEET = "Input Exit";
const EXIT_ARCH_INPUT_ARCHIVE = "Input Exit_Archiv";
const EXIT_ARCH_NB_SHEET = "Nachbestellung";
const EXIT_ARCH_NB_ARCHIVE = "Nachbestellung_Archiv";
const EXIT_ARCH_DASH_SHEET = "Dashboard";
const EXIT_ARCH_DASH_ARCHIVE = "Dashboard_Archiv";
const EXIT_ARCH_STATUS_VALUE = "Fertiggestellt";
const EXIT_ARCH_LOCK_WAIT_MS = 30000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile("ExitArchive_HUD")
    .setTitle("Exit Check · Carol Archiv")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function exitArchOpenSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("ExitArchive_HUD")
    .setTitle("Exit Check · Carol Archiv")
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

function exitArchGetSpreadsheet_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(EXIT_ARCH_MAIN_ID);
}

function exitArchNormHeader_(v) {
  return String(v == null ? "" : v)
    .trim()
    .toLowerCase()
    .replace(/\u00a0/g, " ")
    .replace(/[\u200b-\u200d\ufeff]/g, "")
    .replace(/\s+/g, " ");
}

function exitArchNormCompact_(v) {
  return exitArchNormHeader_(v).replace(/[^a-z0-9äöüß]/g, "");
}

function exitArchNormStock_(v) {
  return String(v == null ? "" : v).trim().toUpperCase().replace(/\s+/g, "");
}

function exitArchNormText_(v) {
  return String(v == null ? "" : v).trim().toLowerCase().replace(/\s+/g, " ");
}

function exitArchLooksLikeUuid_(v) {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(v == null ? "" : v).trim());
}

function exitArchFindHeaderCol_(hdr, exactList, containsList, fallbackCol) {
  if (hdr && hdr.length) {
    for (let c = 0; c < hdr.length; c++) {
      const h = exitArchNormHeader_(hdr[c]);
      const hc = exitArchNormCompact_(hdr[c]);
      if (exactList && (exactList.indexOf(h) !== -1 || exactList.indexOf(hc) !== -1)) {
        return c + 1;
      }
    }
    if (containsList && containsList.length) {
      for (let c = 0; c < hdr.length; c++) {
        const h = exitArchNormHeader_(hdr[c]);
        const hc = exitArchNormCompact_(hdr[c]);
        for (let k = 0; k < containsList.length; k++) {
          const needle = containsList[k];
          if (h.indexOf(needle) !== -1 || hc.indexOf(needle) !== -1) {
            return c + 1;
          }
        }
      }
    }
  }
  return fallbackCol;
}

function exitArchDetectEntryIdCol_(sheet, headerRow, fallbackCol) {
  if (typeof getEntryIdCol === "function") {
    try {
      const col = getEntryIdCol(sheet);
      if (col > 0 && col <= sheet.getMaxColumns()) return col;
    } catch (e) {}
  }
  const lastCol = Math.max(1, sheet.getLastColumn());
  const scanRows = Math.min(Math.max(headerRow || 2, 5), sheet.getLastRow());
  if (scanRows >= 1) {
    const hdrGrid = sheet.getRange(1, 1, scanRows, lastCol).getValues();
    for (let r = 0; r < hdrGrid.length; r++) {
      for (let c = 0; c < hdrGrid[r].length; c++) {
        const hc = exitArchNormCompact_(hdrGrid[r][c]);
        if (hc === "entryid" || hc.indexOf("entryid") !== -1) return c + 1;
      }
    }
  }
  const lastRow = sheet.getLastRow();
  const dataStart = (headerRow || 2) + 1;
  if (lastRow >= dataStart) {
    const sampleRows = Math.min(30, lastRow - dataStart + 1);
    const startR = Math.max(dataStart, lastRow - sampleRows + 1);
    const grid = sheet.getRange(startR, 1, lastRow - startR + 1, lastCol).getValues();
    let bestCol = 0;
    let bestHits = 0;
    for (let c = 0; c < lastCol; c++) {
      let hits = 0;
      for (let r = 0; r < grid.length; r++) {
        if (exitArchLooksLikeUuid_(grid[r][c])) hits++;
      }
      if (hits > bestHits) {
        bestHits = hits;
        bestCol = c + 1;
      }
    }
    if (bestCol > 0) return bestCol;
  }
  return fallbackCol;
}

function exitArchGetInputExitLayout_(sheet) {
  const headerRow = 2;
  const dataStartRow = 3;
  const lastCol = Math.max(1, sheet.getLastColumn());
  const hdr = sheet.getLastRow() >= headerRow ? sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0] : [];
  return {
    headerRow: headerRow,
    dataStartRow: dataStartRow,
    lastCol: lastCol,
    datumCol: exitArchFindHeaderCol_(hdr, ["datum", "date"], [], 1),
    stockCol: exitArchFindHeaderCol_(hdr, ["stock id", "stockid"], ["stockid"], 2),
    etDiagCol: exitArchFindHeaderCol_(hdr, ["et/diagnose", "etdiagnose"], ["diagnose"], 3),
    grundCol: exitArchFindHeaderCol_(hdr, ["grund", "ersatzteil"], [], 4),
    artCol: exitArchFindHeaderCol_(hdr, ["art der nachbestellung", "artdernachbestellung"], ["nachbestellung"], 5),
    bearbeiterCol: exitArchFindHeaderCol_(hdr, ["bearbeiter", "besteller"], [], 6),
    statusCol: exitArchFindHeaderCol_(hdr, ["status"], [], 11),
    statusDateCol: exitArchFindHeaderCol_(hdr, ["statusänderung", "statusanderung", "statusaenderung"], ["statusänderung", "statusaenderung"], 12),
    entryIdCol: exitArchDetectEntryIdCol_(sheet, headerRow, 27)
  };
}

function exitArchGetNbLayout_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const maxScan = Math.min(8, Math.max(1, sheet.getLastRow()));
  let headerRow = 3;
  let hdr = [];
  for (let r = 1; r <= maxScan; r++) {
    const row = sheet.getRange(r, 1, 1, lastCol).getValues()[0];
    let hasStock = false;
    let hasStatus = false;
    for (let c = 0; c < row.length; c++) {
      const hc = exitArchNormCompact_(row[c]);
      if (hc === "stockid") hasStock = true;
      if (hc === "status") hasStatus = true;
    }
    if (hasStock && hasStatus) {
      headerRow = r;
      hdr = row;
      break;
    }
  }
  return {
    headerRow: headerRow,
    dataStartRow: headerRow + 1,
    lastCol: lastCol,
    stockCol: exitArchFindHeaderCol_(hdr, ["stock id", "stockid"], ["stockid"], 2),
    statusCol: exitArchFindHeaderCol_(hdr, ["status"], [], 11),
    statusDateCol: exitArchFindHeaderCol_(hdr, ["statusänderung", "statusanderung", "statusaenderung"], ["statusänderung", "statusaenderung"], 12),
    entryIdCol: exitArchDetectEntryIdCol_(sheet, headerRow, 15)
  };
}

function exitArchParseDateMs_(val, disp) {
  if (val instanceof Date && !isNaN(val.getTime())) return val.getTime();
  const s = String(disp || val || "").trim();
  if (!s) return 0;
  const m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})/);
  if (m) {
    let y = parseInt(m[3], 10);
    if (y < 100) y += 2000;
    const d = new Date(y, parseInt(m[2], 10) - 1, parseInt(m[1], 10));
    if (!isNaN(d.getTime())) return d.getTime();
  }
  const parsed = Date.parse(s);
  return isNaN(parsed) ? 0 : parsed;
}

function exitArchFormatDate_(val, disp) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const dd = String(val.getDate()).padStart(2, "0");
    const mm = String(val.getMonth() + 1).padStart(2, "0");
    const yy = val.getFullYear();
    return dd + "." + mm + "." + yy;
  }
  const s = String(disp || val || "").trim();
  const m = s.match(/^(\d{1,2}\.\d{1,2}\.\d{2,4})/);
  return m ? m[1] : s;
}

function exitArchRowSig_(stockId, datumStr, grund) {
  return exitArchNormStock_(stockId) + "|" + exitArchNormText_(datumStr) + "|" + exitArchNormText_(grund).slice(0, 120);
}

function exitArchLoadInputExit() {
  try {
    const ss = exitArchGetSpreadsheet_();
    if (!ss) return { ok: false, error: "Hauptmappe nicht erreichbar." };
    const sheet = ss.getSheetByName(EXIT_ARCH_INPUT_SHEET);
    if (!sheet) return { ok: false, error: "Tab 'Input Exit' nicht gefunden." };

    const lo = exitArchGetInputExitLayout_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < lo.dataStartRow) {
      return { ok: true, totalRows: 0, uniqueStocks: 0, alreadyFertigRows: 0, stocks: [] };
    }

    const numRows = lastRow - lo.dataStartRow + 1;
    const maxCol = Math.max(lo.lastCol, lo.entryIdCol, lo.statusDateCol);
    const readCols = Math.min(maxCol, sheet.getMaxColumns());
    const range = sheet.getRange(lo.dataStartRow, 1, numRows, readCols);
    const vals = range.getValues();
    const disps = range.getDisplayValues();

    const byStock = {};
    const stocks = [];
    let totalRows = 0;
    let alreadyFertigRows = 0;

    for (let i = 0; i < vals.length; i++) {
      const rowNum = lo.dataStartRow + i;
      const stockId = exitArchNormStock_(vals[i][lo.stockCol - 1]);
      if (!stockId) continue;

      const datumRaw = vals[i][lo.datumCol - 1];
      const datumDisp = disps[i][lo.datumCol - 1];
      const datumStr = exitArchFormatDate_(datumRaw, datumDisp);
      const datumMs = exitArchParseDateMs_(datumRaw, datumDisp);
      const etDiag = String(disps[i][lo.etDiagCol - 1] || vals[i][lo.etDiagCol - 1] || "").trim();
      const grund = String(disps[i][lo.grundCol - 1] || vals[i][lo.grundCol - 1] || "").trim();
      const bearbeiter = String(disps[i][lo.bearbeiterCol - 1] || vals[i][lo.bearbeiterCol - 1] || "").trim();
      const status = String(disps[i][lo.statusCol - 1] || vals[i][lo.statusCol - 1] || "").trim();
      const entryId = lo.entryIdCol <= readCols ? String(vals[i][lo.entryIdCol - 1] || "").trim() : "";

      const isAlreadyFertig = exitArchNormHeader_(status) === "fertiggestellt";
      if (isAlreadyFertig) alreadyFertigRows++;
      totalRows++;

      const rowObj = {
        row: rowNum,
        stockId: stockId,
        datum: datumStr,
        datumMs: datumMs,
        etDiag: etDiag,
        grund: grund.slice(0, 140),
        bearbeiter: bearbeiter,
        status: status,
        entryId: entryId,
        sig: exitArchRowSig_(stockId, datumStr, grund),
        alreadyFertig: isAlreadyFertig
      };

      if (!byStock[stockId]) {
        byStock[stockId] = {
          stockId: stockId,
          rows: [],
          oldestDatum: datumStr,
          oldestDatumMs: datumMs,
          newestDatum: datumStr,
          newestDatumMs: datumMs,
          statuses: [],
          alreadyFertigCount: 0
        };
        stocks.push(byStock[stockId]);
      }

      const grp = byStock[stockId];
      grp.rows.push(rowObj);
      if (isAlreadyFertig) grp.alreadyFertigCount++;
      if (status && grp.statuses.indexOf(status) === -1) grp.statuses.push(status);
      if (datumMs > 0) {
        if (!grp.oldestDatumMs || datumMs < grp.oldestDatumMs) {
          grp.oldestDatumMs = datumMs;
          grp.oldestDatum = datumStr;
        }
        if (!grp.newestDatumMs || datumMs > grp.newestDatumMs) {
          grp.newestDatumMs = datumMs;
          grp.newestDatum = datumStr;
        }
      }
    }

    return {
      ok: true,
      totalRows: totalRows,
      uniqueStocks: stocks.length,
      alreadyFertigRows: alreadyFertigRows,
      stocks: stocks
    };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function exitArchEnsureArchiveSheet_(ss, sourceSheet, archiveName, headerRow) {
  let archive = ss.getSheetByName(archiveName);
  const srcCols = Math.max(1, sourceSheet.getLastColumn());
  if (!archive) {
    archive = ss.insertSheet(archiveName);
    if (archive.getMaxColumns() < srcCols) {
      archive.insertColumnsAfter(archive.getMaxColumns(), srcCols - archive.getMaxColumns());
    }
    const hr = headerRow > 0 ? headerRow : 1;
    if (sourceSheet.getLastRow() >= hr) {
      sourceSheet.getRange(hr, 1, 1, srcCols).copyTo(archive.getRange(1, 1, 1, srcCols));
    }
  } else if (archive.getMaxColumns() < srcCols) {
    archive.insertColumnsAfter(archive.getMaxColumns(), srcCols - archive.getMaxColumns());
  }
  return archive;
}

function exitArchBuildContiguousBlocks_(sortedRows) {
  const blocks = [];
  if (!sortedRows || !sortedRows.length) return blocks;
  let start = sortedRows[0];
  let count = 1;
  for (let i = 1; i < sortedRows.length; i++) {
    if (sortedRows[i] === start + count) {
      count++;
    } else {
      blocks.push({ start: start, count: count });
      start = sortedRows[i];
      count = 1;
    }
  }
  blocks.push({ start: start, count: count });
  return blocks;
}

function exitArchCopyAndDeleteRows_(sourceSheet, archiveSheet, sortedRows, copyWidth) {
  if (!sortedRows || !sortedRows.length) return 0;
  const width = Math.max(1, copyWidth || sourceSheet.getLastColumn());
  if (archiveSheet.getMaxColumns() < width) {
    archiveSheet.insertColumnsAfter(archiveSheet.getMaxColumns(), width - archiveSheet.getMaxColumns());
  }
  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  const copiedBlocks = [];
  let destRow = Math.max(archiveSheet.getLastRow() + 1, archiveSheet.getLastRow() >= 1 ? 2 : 1);
  let moved = 0;

  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];
    const needRows = destRow + blk.count - 1;
    if (archiveSheet.getMaxRows() < needRows) {
      archiveSheet.insertRowsAfter(archiveSheet.getMaxRows(), needRows - archiveSheet.getMaxRows());
    }
    sourceSheet.getRange(blk.start, 1, blk.count, width).copyTo(archiveSheet.getRange(destRow, 1, blk.count, width));
    destRow += blk.count;
    copiedBlocks.push(blk);
    moved += blk.count;
  }

  const frozen = sourceSheet.getFrozenRows();
  const maxRows = sourceSheet.getMaxRows();
  if (maxRows - moved <= frozen) {
    sourceSheet.insertRowsAfter(maxRows, moved - (maxRows - frozen) + 1);
  }

  for (let d = copiedBlocks.length - 1; d >= 0; d--) {
    const blk = copiedBlocks[d];
    sourceSheet.deleteRows(blk.start, blk.count);
  }

  return moved;
}

function exitArchApplyStatusToBlocks_(sheet, sortedRows, statusCol, statusDateCol, statusValue, nowDate) {
  if (!sortedRows || !sortedRows.length) return;
  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  const adjacent = statusDateCol === statusCol + 1;
  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];
    if (adjacent) {
      const pair = [];
      for (let i = 0; i < blk.count; i++) pair.push([statusValue, nowDate]);
      sheet.getRange(blk.start, statusCol, blk.count, 2).setValues(pair);
    } else {
      const sArr = [];
      const dArr = [];
      for (let i = 0; i < blk.count; i++) {
        sArr.push([statusValue]);
        dArr.push([nowDate]);
      }
      sheet.getRange(blk.start, statusCol, blk.count, 1).setValues(sArr);
      if (statusDateCol > 0 && statusDateCol <= sheet.getMaxColumns()) {
        sheet.getRange(blk.start, statusDateCol, blk.count, 1).setValues(dArr);
      }
    }
  }
}

function exitArchArchiveBatch(payload) {
  payload = payload || {};
  const rawTargets = Array.isArray(payload.targets) ? payload.targets : [];
  const alsoArchiveNb = payload.alsoArchiveNb !== false;
  if (!rawTargets.length) {
    return { ok: true, exitMoved: 0, nbMoved: 0, dashMoved: 0, archivedStockIds: [], missingTargets: 0 };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(EXIT_ARCH_LOCK_WAIT_MS)) {
    return { ok: false, error: "Script-Lock aktiv (anderer Prozess läuft). Bitte kurz warten und erneut klicken." };
  }

  try {
    const ss = exitArchGetSpreadsheet_();
    if (!ss) return { ok: false, error: "Hauptmappe nicht erreichbar." };
    const exitSheet = ss.getSheetByName(EXIT_ARCH_INPUT_SHEET);
    if (!exitSheet) return { ok: false, error: "Tab 'Input Exit' nicht gefunden." };

    const lo = exitArchGetInputExitLayout_(exitSheet);
    const lastRow = exitSheet.getLastRow();
    if (lastRow < lo.dataStartRow) {
      return { ok: true, exitMoved: 0, nbMoved: 0, dashMoved: 0, archivedStockIds: [], missingTargets: rawTargets.length };
    }

    const wantedEntryIds = {};
    const wantedSigs = {};
    const wantedStocksAll = {};

    for (let i = 0; i < rawTargets.length; i++) {
      const t = rawTargets[i];
      if (!t) continue;
      const eid = String(t.entryId || "").trim();
      const sig = String(t.sig || "").trim();
      const sid = exitArchNormStock_(t.stockId);
      if (eid) wantedEntryIds[eid] = true;
      if (sig) wantedSigs[sig] = true;
      if (!eid && !sig && sid) wantedStocksAll[sid] = true;
    }

    const numRows = lastRow - lo.dataStartRow + 1;
    const readCols = Math.min(Math.max(lo.lastCol, lo.entryIdCol, lo.statusDateCol), exitSheet.getMaxColumns());
    const range = exitSheet.getRange(lo.dataStartRow, 1, numRows, readCols);
    const vals = range.getValues();
    const disps = range.getDisplayValues();

    const matchedExitRows = [];
    const matchedEntryIds = {};
    const archivedStockSet = {};

    for (let i = 0; i < vals.length; i++) {
      const rowNum = lo.dataStartRow + i;
      const stockId = exitArchNormStock_(vals[i][lo.stockCol - 1]);
      if (!stockId) continue;

      const entryId = lo.entryIdCol <= readCols ? String(vals[i][lo.entryIdCol - 1] || "").trim() : "";
      const datumStr = exitArchFormatDate_(vals[i][lo.datumCol - 1], disps[i][lo.datumCol - 1]);
      const grund = String(disps[i][lo.grundCol - 1] || vals[i][lo.grundCol - 1] || "").trim();
      const sig = exitArchRowSig_(stockId, datumStr, grund);

      const hit =
        (entryId && wantedEntryIds[entryId]) ||
        (sig && wantedSigs[sig]) ||
        wantedStocksAll[stockId];

      if (!hit) continue;

      matchedExitRows.push(rowNum);
      if (entryId) matchedEntryIds[entryId] = true;
      archivedStockSet[stockId] = true;
    }

    if (!matchedExitRows.length) {
      return {
        ok: true,
        exitMoved: 0,
        nbMoved: 0,
        dashMoved: 0,
        archivedStockIds: [],
        missingTargets: rawTargets.length
      };
    }

    const now = new Date();
    exitArchApplyStatusToBlocks_(exitSheet, matchedExitRows, lo.statusCol, lo.statusDateCol, EXIT_ARCH_STATUS_VALUE, now);

    let nbSheet = null;
    let nbLo = null;
    const matchedNbRows = [];
    const eidList = Object.keys(matchedEntryIds);

    if (alsoArchiveNb && eidList.length) {
      nbSheet = ss.getSheetByName(EXIT_ARCH_NB_SHEET);
      if (nbSheet && nbSheet.getLastRow() >= 2) {
        nbLo = exitArchGetNbLayout_(nbSheet);
        if (nbSheet.getLastRow() >= nbLo.dataStartRow && nbLo.entryIdCol <= nbSheet.getMaxColumns()) {
          const nbCount = nbSheet.getLastRow() - nbLo.dataStartRow + 1;
          const nbEids = nbSheet.getRange(nbLo.dataStartRow, nbLo.entryIdCol, nbCount, 1).getValues();
          for (let i = 0; i < nbEids.length; i++) {
            const eid = String(nbEids[i][0] || "").trim();
            if (eid && matchedEntryIds[eid]) {
              matchedNbRows.push(nbLo.dataStartRow + i);
            }
          }
          if (matchedNbRows.length) {
            exitArchApplyStatusToBlocks_(nbSheet, matchedNbRows, nbLo.statusCol, nbLo.statusDateCol, EXIT_ARCH_STATUS_VALUE, now);
          }
        }
      }
    }

    SpreadsheetApp.flush();

    const exitArchive = exitArchEnsureArchiveSheet_(ss, exitSheet, EXIT_ARCH_INPUT_ARCHIVE, lo.headerRow);
    const exitMoved = exitArchCopyAndDeleteRows_(exitSheet, exitArchive, matchedExitRows, exitSheet.getLastColumn());

    let nbMoved = 0;
    if (nbSheet && nbLo && matchedNbRows.length) {
      const nbArchive = exitArchEnsureArchiveSheet_(ss, nbSheet, EXIT_ARCH_NB_ARCHIVE, nbLo.headerRow);
      nbMoved = exitArchCopyAndDeleteRows_(nbSheet, nbArchive, matchedNbRows, nbSheet.getLastColumn());
    }

    let dashMoved = 0;
    if (eidList.length) {
      const dashSheet = ss.getSheetByName(EXIT_ARCH_DASH_SHEET);
      if (dashSheet && dashSheet.getLastRow() >= 2) {
        let dashStart = 2;
        let dashHeaderRow = 1;
        let dashEidCol = 15;
        let dashWidth = dashSheet.getLastColumn();
        if (typeof getDashboardLayout === "function") {
          try {
            const dlo = getDashboardLayout(dashSheet);
            dashStart = dlo.dataStartRow;
            dashHeaderRow = dlo.headerRow;
            dashEidCol = dlo.cols.entryId;
            dashWidth = Math.max(dlo.lastCol || 0, dashSheet.getLastColumn());
          } catch (eDlo) {}
        } else {
          const dLastCol = Math.max(1, dashSheet.getLastColumn());
          const dScan = Math.min(8, Math.max(1, dashSheet.getLastRow()));
          for (let r = 1; r <= dScan; r++) {
            const dRow = dashSheet.getRange(r, 1, 1, dLastCol).getValues()[0];
            let hasStock = false;
            let hasStatus = false;
            for (let c = 0; c < dRow.length; c++) {
              const hc = exitArchNormCompact_(dRow[c]);
              if (hc === "stockid") hasStock = true;
              if (hc === "status") hasStatus = true;
            }
            if (hasStock && hasStatus) {
              dashHeaderRow = r;
              dashStart = r + 1;
              break;
            }
          }
          dashEidCol = exitArchDetectEntryIdCol_(dashSheet, dashHeaderRow, 15);
        }
        if (dashSheet.getLastRow() >= dashStart && dashEidCol <= dashSheet.getMaxColumns()) {
          const dCount = dashSheet.getLastRow() - dashStart + 1;
          const dEids = dashSheet.getRange(dashStart, dashEidCol, dCount, 1).getValues();
          const matchedDashRows = [];
          for (let i = 0; i < dEids.length; i++) {
            const eid = String(dEids[i][0] || "").trim();
            if (eid && matchedEntryIds[eid]) matchedDashRows.push(dashStart + i);
          }
          if (matchedDashRows.length) {
            const dashArchive = exitArchEnsureArchiveSheet_(ss, dashSheet, EXIT_ARCH_DASH_ARCHIVE, dashHeaderRow);
            dashMoved = exitArchCopyAndDeleteRows_(dashSheet, dashArchive, matchedDashRows, dashWidth);
          }
        }
      }
    }

    SpreadsheetApp.flush();

    try {
      if (typeof logDebug === "function") {
        logDebug(
          "exitArchArchiveBatch: InputExit=" + exitMoved +
            " NB=" + nbMoved +
            " Dash=" + dashMoved +
            " stocks=" + Object.keys(archivedStockSet).length +
            " (direct, no EventQueue)"
        );
      }
    } catch (eLog) {}

    return {
      ok: true,
      exitMoved: exitMoved,
      nbMoved: nbMoved,
      dashMoved: dashMoved,
      archivedStockIds: Object.keys(archivedStockSet),
      missingTargets: Math.max(0, rawTargets.length - exitMoved)
    };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}
