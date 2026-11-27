const EXIT_ARCH_MAIN_ID = "1VGCAHUbOPgsInQICA1GnrtKg1EPK1d1zWB-GkLi6iVE";
const EXIT_ARCH_INPUT_SHEET = "Input Exit";
const EXIT_ARCH_INPUT_ARCHIVE = "Input Exit_Archiv";
const EXIT_ARCH_NB_SHEET = "Nachbestellung";
const EXIT_ARCH_NB_ARCHIVE = "Nachbestellung_Archiv";
const EXIT_ARCH_DASH_SHEET = "Dashboard";
const EXIT_ARCH_DASH_ARCHIVE = "Dashboard_Archiv";
const EXIT_ARCH_STATUS_VALUE = "Fertiggestellt";
const EXIT_ARCH_STATUS_B2A1 = "B2A1";
const EXIT_ARCH_LOCK_WAIT_MS = 12000;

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
  const grid = sheet.getRange(1, 1, maxScan, lastCol).getValues();
  let headerRow = 3;
  let hdr = [];
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r];
    let hasStock = false;
    let hasStatus = false;
    for (let c = 0; c < row.length; c++) {
      const hc = exitArchNormCompact_(row[c]);
      if (hc === "stockid") hasStock = true;
      if (hc === "status") hasStatus = true;
    }
    if (hasStock && hasStatus) {
      headerRow = r + 1;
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

function exitArchVerifyBlockStillMatches_(sheet, blkStart, blkCount, expectedKeyCol, expectedKeysByRow, normalizeFn) {
  if (!expectedKeyCol || expectedKeyCol > sheet.getMaxColumns()) return true;
  const live = sheet.getRange(blkStart, expectedKeyCol, blkCount, 1).getValues();
  for (let i = 0; i < blkCount; i++) {
    const rNo = blkStart + i;
    const want = expectedKeysByRow[rNo];
    if (!want) continue;
    const got = normalizeFn ? normalizeFn(live[i][0]) : String(live[i][0] || "").trim();
    if (got !== want) return false;
  }
  return true;
}

function exitArchFitRowWidth_(rowArr, width) {
  const out = rowArr ? rowArr.slice(0, width) : [];
  while (out.length < width) out.push("");
  return out;
}

function exitArchPatchRowStatus_(rowArr, rowNo, patchStatus) {
  if (!patchStatus) return rowArr;
  const st = (patchStatus.rowStatusMap && patchStatus.rowStatusMap[rowNo]) || patchStatus.fallbackStatus;
  if (patchStatus.statusCol > 0 && patchStatus.statusCol <= rowArr.length && st) {
    rowArr[patchStatus.statusCol - 1] = st;
  }
  if (patchStatus.statusDateCol > 0 && patchStatus.statusDateCol <= rowArr.length && patchStatus.nowDate) {
    rowArr[patchStatus.statusDateCol - 1] = patchStatus.nowDate;
  }
  return rowArr;
}

function exitArchMoveRowsWithValues_(sourceSheet, archiveSheet, sortedRows, copyWidth, verifyCol, expectedKeysByRow, verifyNormFn, rowValuesByRow, patchStatus) {
  if (!sortedRows || !sortedRows.length) return { moved: 0, movedRows: [], blockedRows: [], shiftedRows: [] };
  const width = Math.max(1, copyWidth || sourceSheet.getLastColumn());
  if (archiveSheet.getMaxColumns() < width) {
    archiveSheet.insertColumnsAfter(archiveSheet.getMaxColumns(), width - archiveSheet.getMaxColumns());
  }

  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  const movedRows = [];
  const blockedRows = [];
  const shiftedRows = [];

  const archLastRow = archiveSheet.getLastRow();
  let nextDestRow = Math.max(archLastRow + 1, archLastRow >= 1 ? 2 : 1);
  let archMaxRows = archiveSheet.getMaxRows();
  const totalNeeded = nextDestRow + sortedRows.length - 1;
  if (archMaxRows < totalNeeded) {
    archiveSheet.insertRowsAfter(archMaxRows, totalNeeded - archMaxRows);
    archMaxRows = totalNeeded;
  }

  const frozen = sourceSheet.getFrozenRows();
  let srcMaxRows = sourceSheet.getMaxRows();

  for (let d = blocks.length - 1; d >= 0; d--) {
    const blk = blocks[d];
    if (verifyCol && expectedKeysByRow) {
      const okLive = exitArchVerifyBlockStillMatches_(sourceSheet, blk.start, blk.count, verifyCol, expectedKeysByRow, verifyNormFn);
      if (!okLive) {
        for (let r = blk.start; r < blk.start + blk.count; r++) shiftedRows.push(r);
        continue;
      }
    }

    let blkVals = null;
    if (rowValuesByRow) {
      blkVals = [];
      for (let i = 0; i < blk.count; i++) {
        const rNo = blk.start + i;
        blkVals.push(exitArchPatchRowStatus_(exitArchFitRowWidth_(rowValuesByRow[rNo], width), rNo, patchStatus));
      }
    } else {
      const rawBlk = sourceSheet.getRange(blk.start, 1, blk.count, width).getValues();
      blkVals = [];
      for (let i = 0; i < rawBlk.length; i++) {
        const rNo = blk.start + i;
        blkVals.push(exitArchPatchRowStatus_(exitArchFitRowWidth_(rawBlk[i], width), rNo, patchStatus));
      }
    }

    const destRow = nextDestRow;
    if (archMaxRows < destRow + blk.count - 1) {
      const addA = destRow + blk.count - 1 - archMaxRows;
      archiveSheet.insertRowsAfter(archMaxRows, addA);
      archMaxRows += addA;
    }
    archiveSheet.getRange(destRow, 1, blk.count, width).setValues(blkVals);

    if (srcMaxRows - blk.count <= frozen) {
      const addS = blk.count - (srcMaxRows - frozen) + 1;
      sourceSheet.insertRowsAfter(srcMaxRows, addS);
      srcMaxRows += addS;
    }

    let deletedBlock = false;
    try {
      sourceSheet.deleteRows(blk.start, blk.count);
      deletedBlock = true;
      srcMaxRows -= blk.count;
      nextDestRow += blk.count;
    } catch (eDel) {
      try {
        archiveSheet.deleteRows(destRow, blk.count);
        archMaxRows -= blk.count;
      } catch (eRb) {}
    }

    if (deletedBlock) {
      for (let r = blk.start; r < blk.start + blk.count; r++) movedRows.push(r);
    } else if (blk.count === 1) {
      blockedRows.push(blk.start);
    } else {
      for (let r = blk.start + blk.count - 1; r >= blk.start; r--) {
        if (verifyCol && expectedKeysByRow) {
          const okOne = exitArchVerifyBlockStillMatches_(sourceSheet, r, 1, verifyCol, expectedKeysByRow, verifyNormFn);
          if (!okOne) {
            shiftedRows.push(r);
            continue;
          }
        }
        const oneDest = nextDestRow;
        if (archMaxRows < oneDest) {
          archiveSheet.insertRowsAfter(archMaxRows, 1);
          archMaxRows++;
        }
        const oneIdx = r - blk.start;
        archiveSheet.getRange(oneDest, 1, 1, width).setValues([blkVals[oneIdx]]);
        if (srcMaxRows - 1 <= frozen) {
          sourceSheet.insertRowsAfter(srcMaxRows, 2);
          srcMaxRows += 2;
        }
        try {
          sourceSheet.deleteRow(r);
          srcMaxRows--;
          nextDestRow++;
          movedRows.push(r);
        } catch (eOne) {
          try {
            archiveSheet.deleteRow(oneDest);
            archMaxRows--;
          } catch (eRbOne) {}
          blockedRows.push(r);
        }
      }
    }
  }

  return { moved: movedRows.length, movedRows: movedRows, blockedRows: blockedRows, shiftedRows: shiftedRows };
}

function exitArchApplyStatusToBlocks_(sheet, sortedRows, statusCol, statusDateCol, rowStatusMap, fallbackStatus, nowDate) {
  if (!sortedRows || !sortedRows.length) return;
  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  const adjacent = statusDateCol === statusCol + 1;
  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];
    if (adjacent) {
      const pair = [];
      for (let i = 0; i < blk.count; i++) {
        const rNo = blk.start + i;
        pair.push([(rowStatusMap && rowStatusMap[rNo]) || fallbackStatus, nowDate]);
      }
      sheet.getRange(blk.start, statusCol, blk.count, 2).setValues(pair);
    } else {
      const sArr = [];
      const dArr = [];
      for (let i = 0; i < blk.count; i++) {
        const rNo = blk.start + i;
        sArr.push([(rowStatusMap && rowStatusMap[rNo]) || fallbackStatus]);
        dArr.push([nowDate]);
      }
      sheet.getRange(blk.start, statusCol, blk.count, 1).setValues(sArr);
      if (statusDateCol > 0 && statusDateCol <= sheet.getMaxColumns()) {
        sheet.getRange(blk.start, statusDateCol, blk.count, 1).setValues(dArr);
      }
    }
  }
}

function exitArchDescribeProtections_(sheet, maxRangeInspect) {
  if (!sheet) return [];
  const cap = maxRangeInspect > 0 ? maxRangeInspect : 30;
  const out = [];
  try {
    const sp = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET) || [];
    for (let i = 0; i < sp.length; i++) {
      const p = sp[i];
      let editors = [];
      try { editors = (p.getEditors() || []).map(function (u) { return u.getEmail(); }); } catch (eEd) {}
      let unprot = [];
      try { unprot = (p.getUnprotectedRanges() || []).map(function (r) { return r.getA1Notation(); }); } catch (eU) {}
      out.push({
        type: "SHEET",
        sheet: sheet.getName(),
        range: "GANZES BLATT",
        canEdit: !!p.canEdit(),
        warningOnly: !!p.isWarningOnly(),
        description: String(p.getDescription() || ""),
        unprotected: unprot,
        editors: editors
      });
    }
  } catch (e1) {}
  try {
    const rp = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE) || [];
    const lim = Math.min(rp.length, cap);
    for (let i = 0; i < lim; i++) {
      const p = rp[i];
      let a1 = "";
      try { a1 = p.getRange().getA1Notation(); } catch (eA1) {}
      out.push({
        type: "RANGE",
        sheet: sheet.getName(),
        range: a1 || "?",
        canEdit: !!p.canEdit(),
        warningOnly: !!p.isWarningOnly(),
        description: String(p.getDescription() || ""),
        unprotected: [],
        editors: []
      });
    }
    if (rp.length > lim) {
      out.push({
        type: "RANGE_SUMMARY",
        sheet: sheet.getName(),
        range: "+" + (rp.length - lim) + " weitere Bereiche (gesamt " + rp.length + ")",
        canEdit: true,
        warningOnly: true,
        description: "Stichprobe gekürzt für Geschwindigkeit",
        unprotected: [],
        editors: []
      });
    }
  } catch (e2) {}
  return out;
}

function exitArchFormatProtectionHint_(sheet) {
  if (!sheet) return "";
  const parts = [];
  try {
    const sp = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET) || [];
    for (let i = 0; i < sp.length && i < 3; i++) {
      const p = sp[i];
      if (p.isWarningOnly()) continue;
      parts.push("SHEET (canEdit=" + (!!p.canEdit()) + ")");
    }
  } catch (e1) {}
  try {
    const rp = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE) || [];
    if (rp.length) parts.push("RANGE x" + rp.length);
  } catch (e2) {}
  return parts.length ? (" | Schutz auf '" + sheet.getName() + "': " + parts.join("; ")) : "";
}

function exitArchCheckProtections() {
  try {
    const ss = exitArchGetSpreadsheet_();
    if (!ss) return { ok: false, error: "Hauptmappe nicht erreichbar." };
    let me = "";
    try { me = Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || ""; } catch (eU) {}
    let owner = "";
    try { owner = ss.getOwner() ? ss.getOwner().getEmail() : ""; } catch (eOw) {}
    const names = [
      EXIT_ARCH_INPUT_SHEET,
      EXIT_ARCH_INPUT_ARCHIVE,
      EXIT_ARCH_NB_SHEET,
      EXIT_ARCH_NB_ARCHIVE,
      EXIT_ARCH_DASH_SHEET,
      EXIT_ARCH_DASH_ARCHIVE
    ];
    const report = [];
    for (let i = 0; i < names.length; i++) {
      const sh = ss.getSheetByName(names[i]);
      if (!sh) {
        report.push({ sheet: names[i], exists: false, protections: [] });
        continue;
      }
      report.push({
        sheet: names[i],
        exists: true,
        protections: exitArchDescribeProtections_(sh)
      });
    }
    return { ok: true, user: me, owner: owner, report: report };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function exitArchRunStep_(stepLabel, sheetForDiag, fn) {
  try {
    return fn();
  } catch (err) {
    const baseMsg = String(err && err.message ? err.message : err);
    const hint = sheetForDiag ? exitArchFormatProtectionHint_(sheetForDiag) : "";
    let me = "";
    try { me = Session.getEffectiveUser().getEmail() || ""; } catch (eU) {}
    const userTag = me ? (" [Ausgeführt als: " + me + "]") : "";
    throw new Error("[" + stepLabel + "] " + baseMsg + userTag + hint);
  }
}

function exitArchArchiveBatch(payload) {
  const tStart = Date.now();
  payload = payload || {};
  const rawTargets = Array.isArray(payload.targets) ? payload.targets : [];
  const alsoArchiveNb = payload.alsoArchiveNb !== false;
  if (!rawTargets.length) {
    return { ok: true, exitMoved: 0, nbMoved: 0, dashMoved: 0, archivedStockIds: [], missingTargets: 0 };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(EXIT_ARCH_LOCK_WAIT_MS)) {
    return { ok: false, error: "Script-Lock aktiv (anderer Prozess läuft noch — evtl. in Apps Script unter Ausführungen beenden). Bitte kurz warten." };
  }
  const tLock = Date.now();

  try {
    const ss = exitArchGetSpreadsheet_();
    if (!ss) return { ok: false, error: "Hauptmappe nicht erreichbar." };
    const exitSheet = ss.getSheetByName(EXIT_ARCH_INPUT_SHEET);
    if (!exitSheet) return { ok: false, error: "Tab 'Input Exit' nicht gefunden." };
    const tOpen = Date.now();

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
      const stVal = String(t.targetStatus || "").trim() === EXIT_ARCH_STATUS_B2A1 ? EXIT_ARCH_STATUS_B2A1 : EXIT_ARCH_STATUS_VALUE;
      if (eid) wantedEntryIds[eid] = stVal;
      if (sig) wantedSigs[sig] = stVal;
      if (!eid && !sig && sid) wantedStocksAll[sid] = stVal;
    }

    const numRows = lastRow - lo.dataStartRow + 1;
    const readCols = Math.min(Math.max(lo.lastCol, lo.entryIdCol, lo.statusDateCol), exitSheet.getMaxColumns());
    const vals = exitSheet.getRange(lo.dataStartRow, 1, numRows, readCols).getValues();
    const tReadExit = Date.now();

    const now = new Date();
    const matchedExitRows = [];
    const exitRowStatusMap = {};
    const exitRowInfo = {};
    const exitRowValsByRow = {};

    for (let i = 0; i < vals.length; i++) {
      const rowNum = lo.dataStartRow + i;
      const stockId = exitArchNormStock_(vals[i][lo.stockCol - 1]);
      if (!stockId) continue;

      const entryId = lo.entryIdCol <= readCols ? String(vals[i][lo.entryIdCol - 1] || "").trim() : "";
      let targetStatus = (entryId && wantedEntryIds[entryId]) || wantedStocksAll[stockId] || "";
      if (!targetStatus) {
        const datumStr = exitArchFormatDate_(vals[i][lo.datumCol - 1], "");
        const grund = String(vals[i][lo.grundCol - 1] || "").trim();
        const sig = exitArchRowSig_(stockId, datumStr, grund);
        if (sig && wantedSigs[sig]) targetStatus = wantedSigs[sig];
      }

      if (!targetStatus) continue;

      matchedExitRows.push(rowNum);
      exitRowStatusMap[rowNum] = targetStatus;
      exitRowInfo[rowNum] = { stockId: stockId, entryId: entryId, targetStatus: targetStatus };
      exitRowValsByRow[rowNum] = vals[i];
    }

    if (!matchedExitRows.length) {
      return {
        ok: true,
        exitMoved: 0,
        statusOnlyCount: 0,
        nbMoved: 0,
        dashMoved: 0,
        archivedStockIds: [],
        statusOnlyStockIds: [],
        missingTargets: rawTargets.length
      };
    }

    const exitVerifyByRow = {};
    for (let i = 0; i < matchedExitRows.length; i++) {
      const rNo = matchedExitRows[i];
      exitVerifyByRow[rNo] = exitRowInfo[rNo].stockId;
    }

    const exitArchive = exitArchRunStep_("Input Exit_Archiv · Blatt prüfen/erstellen", null, function () {
      return exitArchEnsureArchiveSheet_(ss, exitSheet, EXIT_ARCH_INPUT_ARCHIVE, lo.headerRow);
    });
    const exitRes = exitArchMoveRowsWithValues_(
      exitSheet,
      exitArchive,
      matchedExitRows,
      readCols,
      lo.stockCol,
      exitVerifyByRow,
      exitArchNormStock_,
      exitRowValsByRow,
      {
        statusCol: lo.statusCol,
        statusDateCol: lo.statusDateCol,
        rowStatusMap: exitRowStatusMap,
        fallbackStatus: EXIT_ARCH_STATUS_VALUE,
        nowDate: now
      }
    );
    const exitMoved = exitRes.moved;

    if (exitRes.blockedRows.length) {
      const sortedBlockedExit = exitRes.blockedRows.slice().sort(function (a, b) { return a - b; });
      exitArchRunStep_("Input Exit · Status setzen (geschützte Zeilen)", exitSheet, function () {
        exitArchApplyStatusToBlocks_(exitSheet, sortedBlockedExit, lo.statusCol, lo.statusDateCol, exitRowStatusMap, EXIT_ARCH_STATUS_VALUE, now);
      });
    }
    const tMoveExit = Date.now();

    const movedEntryIds = {};
    const allStatusEntryIds = {};
    const movedStockSet = {};
    const statusOnlyStockSet = {};

    for (let i = 0; i < exitRes.movedRows.length; i++) {
      const info = exitRowInfo[exitRes.movedRows[i]] || {};
      if (info.entryId) {
        movedEntryIds[info.entryId] = info.targetStatus || EXIT_ARCH_STATUS_VALUE;
        allStatusEntryIds[info.entryId] = info.targetStatus || EXIT_ARCH_STATUS_VALUE;
      }
      if (info.stockId) movedStockSet[info.stockId] = true;
    }
    for (let i = 0; i < exitRes.blockedRows.length; i++) {
      const info = exitRowInfo[exitRes.blockedRows[i]] || {};
      if (info.entryId) allStatusEntryIds[info.entryId] = info.targetStatus || EXIT_ARCH_STATUS_VALUE;
      if (info.stockId) statusOnlyStockSet[info.stockId] = true;
    }

    let nbMoved = 0;
    const allEidKeys = Object.keys(allStatusEntryIds);
    if (alsoArchiveNb && allEidKeys.length) {
      const nbSheet = ss.getSheetByName(EXIT_ARCH_NB_SHEET);
      if (nbSheet && nbSheet.getLastRow() >= 2) {
        const nbLo = exitArchGetNbLayout_(nbSheet);
        if (nbSheet.getLastRow() >= nbLo.dataStartRow && nbLo.entryIdCol <= nbSheet.getMaxColumns()) {
          const nbCount = nbSheet.getLastRow() - nbLo.dataStartRow + 1;
          const nbEids = nbSheet.getRange(nbLo.dataStartRow, nbLo.entryIdCol, nbCount, 1).getValues();
          const movableNbRows = [];
          const statusOnlyNbRows = [];
          const nbRowStatusMap = {};
          const nbVerifyByRow = {};

          for (let i = 0; i < nbEids.length; i++) {
            const eid = String(nbEids[i][0] || "").trim();
            if (!eid || !allStatusEntryIds[eid]) continue;
            const nbRowNo = nbLo.dataStartRow + i;
            nbRowStatusMap[nbRowNo] = allStatusEntryIds[eid];
            nbVerifyByRow[nbRowNo] = eid;
            if (movedEntryIds[eid]) movableNbRows.push(nbRowNo);
            else statusOnlyNbRows.push(nbRowNo);
          }

          let nbBlocked = [];
          if (movableNbRows.length) {
            const nbArchive = exitArchRunStep_("Nachbestellung_Archiv · Blatt prüfen/erstellen", null, function () {
              return exitArchEnsureArchiveSheet_(ss, nbSheet, EXIT_ARCH_NB_ARCHIVE, nbLo.headerRow);
            });
            const nbWidth = Math.min(Math.max(nbLo.lastCol, nbLo.entryIdCol, nbLo.statusDateCol), nbSheet.getMaxColumns());
            const nbRes = exitArchMoveRowsWithValues_(
              nbSheet,
              nbArchive,
              movableNbRows,
              nbWidth,
              nbLo.entryIdCol,
              nbVerifyByRow,
              null,
              null,
              {
                statusCol: nbLo.statusCol,
                statusDateCol: nbLo.statusDateCol,
                rowStatusMap: nbRowStatusMap,
                fallbackStatus: EXIT_ARCH_STATUS_VALUE,
                nowDate: now
              }
            );
            nbMoved = nbRes.moved;
            nbBlocked = nbRes.blockedRows || [];
          }

          const stayNbRows = statusOnlyNbRows.concat(nbBlocked);
          if (stayNbRows.length) {
            stayNbRows.sort(function (a, b) { return a - b; });
            exitArchRunStep_("Nachbestellung · Status setzen", nbSheet, function () {
              exitArchApplyStatusToBlocks_(nbSheet, stayNbRows, nbLo.statusCol, nbLo.statusDateCol, nbRowStatusMap, EXIT_ARCH_STATUS_VALUE, now);
            });
          }
        }
      }
    }
    const tNb = Date.now();

    let dashMoved = 0;
    const movableEidList = Object.keys(movedEntryIds);
    if (movableEidList.length) {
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
          const dGrid = dashSheet.getRange(1, 1, dScan, dLastCol).getValues();
          for (let r = 0; r < dGrid.length; r++) {
            const dRow = dGrid[r];
            let hasStock = false;
            let hasStatus = false;
            for (let c = 0; c < dRow.length; c++) {
              const hc = exitArchNormCompact_(dRow[c]);
              if (hc === "stockid") hasStock = true;
              if (hc === "status") hasStatus = true;
            }
            if (hasStock && hasStatus) {
              dashHeaderRow = r + 1;
              dashStart = r + 2;
              break;
            }
          }
          dashEidCol = exitArchDetectEntryIdCol_(dashSheet, dashHeaderRow, 15);
        }
        if (dashSheet.getLastRow() >= dashStart && dashEidCol <= dashSheet.getMaxColumns()) {
          const dCount = dashSheet.getLastRow() - dashStart + 1;
          const dEids = dashSheet.getRange(dashStart, dashEidCol, dCount, 1).getValues();
          const matchedDashRows = [];
          const dashVerifyByRow = {};
          for (let i = 0; i < dEids.length; i++) {
            const eid = String(dEids[i][0] || "").trim();
            if (eid && movedEntryIds[eid]) {
              const dRowNo = dashStart + i;
              matchedDashRows.push(dRowNo);
              dashVerifyByRow[dRowNo] = eid;
            }
          }
          if (matchedDashRows.length) {
            const dashArchive = exitArchRunStep_("Dashboard_Archiv · Blatt prüfen/erstellen", null, function () {
              return exitArchEnsureArchiveSheet_(ss, dashSheet, EXIT_ARCH_DASH_ARCHIVE, dashHeaderRow);
            });
            const dashRes = exitArchMoveRowsWithValues_(
              dashSheet,
              dashArchive,
              matchedDashRows,
              Math.min(dashWidth, dashSheet.getMaxColumns()),
              dashEidCol,
              dashVerifyByRow,
              null,
              null,
              null
            );
            dashMoved = dashRes.moved;
          }
        }
      }
    }
    const tDash = Date.now();

    let ownerEmail = "";
    if (exitRes.blockedRows.length) {
      try { ownerEmail = ss.getOwner() ? ss.getOwner().getEmail() : ""; } catch (eOw) {}
    }

    const timings = {
      lockMs: tLock - tStart,
      openMs: tOpen - tLock,
      readExitMs: tReadExit - tOpen,
      moveExitMs: tMoveExit - tReadExit,
      nbMs: tNb - tMoveExit,
      dashMs: tDash - tNb,
      totalMs: tDash - tStart
    };

    try {
      if (typeof logDebug === "function") {
        logDebug(
          "exitArchArchiveBatch: InputExit=" + exitMoved +
            " statusOnlyBlocked=" + exitRes.blockedRows.length +
            " NB=" + nbMoved +
            " Dash=" + dashMoved +
            " totalMs=" + timings.totalMs
        );
      }
    } catch (eLog) {}

    return {
      ok: true,
      exitMoved: exitMoved,
      statusOnlyCount: exitRes.blockedRows.length,
      nbMoved: nbMoved,
      dashMoved: dashMoved,
      archivedStockIds: Object.keys(movedStockSet),
      statusOnlyStockIds: Object.keys(statusOnlyStockSet),
      ownerEmail: ownerEmail,
      missingTargets: Math.max(0, rawTargets.length - matchedExitRows.length),
      timings: timings
    };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}
