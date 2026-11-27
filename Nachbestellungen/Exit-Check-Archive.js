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
const EXIT_ARCH_PROGRESS_KEY = "exitArchProgress_v1";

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

function exitArchDetectEntryIdCol_(sheet, headerRow, fallbackCol, preloadedGrid) {
  if (typeof getEntryIdCol === "function") {
    try {
      const col = getEntryIdCol(sheet);
      if (col > 0 && col <= sheet.getMaxColumns()) return col;
    } catch (e) {}
  }
  const lastCol = Math.max(1, sheet.getLastColumn());
  const hdrGrid = preloadedGrid && preloadedGrid.length
    ? preloadedGrid
    : (function () {
        const scanRows = Math.min(Math.max(headerRow || 2, 5), sheet.getLastRow());
        return scanRows >= 1 ? sheet.getRange(1, 1, scanRows, lastCol).getValues() : [];
      })();
  for (let r = 0; r < hdrGrid.length; r++) {
    for (let c = 0; c < hdrGrid[r].length; c++) {
      const hc = exitArchNormCompact_(hdrGrid[r][c]);
      if (hc === "entryid" || hc.indexOf("entryid") !== -1) return c + 1;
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
  const scanRows = Math.min(Math.max(headerRow, 5), Math.max(1, sheet.getLastRow()));
  const grid = sheet.getRange(1, 1, scanRows, lastCol).getValues();
  const hdr = grid.length >= headerRow ? grid[headerRow - 1] : [];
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
    entryIdCol: exitArchDetectEntryIdCol_(sheet, headerRow, 27, grid)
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
    entryIdCol: exitArchDetectEntryIdCol_(sheet, headerRow, 15, grid)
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

function exitArchReadSheetMeta_(sheet) {
  return {
    sheetId: sheet.getSheetId(),
    lastRow: sheet.getLastRow(),
    maxRows: sheet.getMaxRows(),
    maxCols: sheet.getMaxColumns(),
    frozen: sheet.getFrozenRows()
  };
}

function exitArchIsAuthError_(msg) {
  return /UrlFetchApp|external_request|erforderliche Berechtigung|permission|Authorization|not authorized|Advanced Service|Sheets is not defined/i.test(String(msg || ""));
}

function exitArchIsProtectedError_(msg) {
  return /protected|geschützt|edit a protected/i.test(String(msg || ""));
}

function exitArchAuthorizeApis() {
  SpreadsheetApp.openById(EXIT_ARCH_MAIN_ID).getName();
  let adv = "off";
  if (typeof Sheets !== "undefined" && Sheets.Spreadsheets) {
    Sheets.Spreadsheets.get(EXIT_ARCH_MAIN_ID, { fields: "spreadsheetId" });
    adv = "on";
  }
  const resp = UrlFetchApp.fetch(
    "https://sheets.googleapis.com/v4/spreadsheets/" + encodeURIComponent(EXIT_ARCH_MAIN_ID) + "?fields=spreadsheetId",
    {
      method: "get",
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    }
  );
  return {
    ok: resp.getResponseCode() >= 200 && resp.getResponseCode() < 300,
    advancedSheets: adv,
    http: resp.getResponseCode(),
    body: String(resp.getContentText() || "").slice(0, 120)
  };
}

function exitArchCallSheetsBatchUpdate_(ssId, requests) {
  if (!requests || !requests.length) return { ok: true, mode: "none" };
  if (typeof Sheets !== "undefined" && Sheets.Spreadsheets && typeof Sheets.Spreadsheets.batchUpdate === "function") {
    try {
      Sheets.Spreadsheets.batchUpdate({ requests: requests }, ssId);
      return { ok: true, mode: "adv" };
    } catch (eAdv) {
      const msg = String(eAdv && eAdv.message ? eAdv.message : eAdv);
      return {
        ok: false,
        mode: "adv",
        isProtected: exitArchIsProtectedError_(msg),
        isAuthError: exitArchIsAuthError_(msg),
        error: msg
      };
    }
  }
  try {
    const url = "https://sheets.googleapis.com/v4/spreadsheets/" + encodeURIComponent(ssId) + ":batchUpdate";
    const resp = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      payload: JSON.stringify({ requests: requests }),
      muteHttpExceptions: true
    });
    const code = resp.getResponseCode();
    if (code >= 200 && code < 300) {
      return { ok: true, mode: "rest" };
    }
    const body = String(resp.getContentText() || "");
    return {
      ok: false,
      mode: "rest",
      code: code,
      isProtected: code === 400 && exitArchIsProtectedError_(body),
      isAuthError: code === 401 || code === 403 || exitArchIsAuthError_(body),
      error: "HTTP " + code + ": " + body.slice(0, 220)
    };
  } catch (eFetch) {
    const msg = String(eFetch && eFetch.message ? eFetch.message : eFetch);
    return {
      ok: false,
      mode: "rest",
      isProtected: false,
      isAuthError: exitArchIsAuthError_(msg),
      error: msg
    };
  }
}

function exitArchDeleteSourceRowsOnly_(sourceSheet, srcMeta, sortedRows) {
  if (!sortedRows || !sortedRows.length) return { moved: 0, movedRows: [], blockedRows: [] };
  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  const movedRows = [];
  const blockedRows = [];

  if (srcMeta.maxRows - sortedRows.length <= srcMeta.frozen) {
    const add = sortedRows.length - (srcMeta.maxRows - srcMeta.frozen) + 1;
    sourceSheet.insertRowsAfter(srcMeta.maxRows, add);
    srcMeta.maxRows += add;
  }

  for (let d = blocks.length - 1; d >= 0; d--) {
    const blk = blocks[d];
    try {
      sourceSheet.deleteRows(blk.start, blk.count);
      srcMeta.maxRows -= blk.count;
      for (let r = blk.start; r < blk.start + blk.count; r++) movedRows.push(r);
    } catch (eDel) {
      if (blk.count === 1) {
        blockedRows.push(blk.start);
      } else {
        for (let r = blk.start + blk.count - 1; r >= blk.start; r--) {
          try {
            sourceSheet.deleteRow(r);
            srcMeta.maxRows--;
            movedRows.push(r);
          } catch (eOne) {
            blockedRows.push(r);
          }
        }
      }
    }
  }
  return { moved: movedRows.length, movedRows: movedRows, blockedRows: blockedRows };
}

function exitArchBuildDeleteRequests_(srcMeta, sortedRows) {
  const reqs = [];
  let addedRows = 0;
  if (!sortedRows || !sortedRows.length) return { requests: reqs, addedRows: 0 };
  if (srcMeta.maxRows - sortedRows.length <= srcMeta.frozen) {
    addedRows = sortedRows.length - (srcMeta.maxRows - srcMeta.frozen) + 1;
    reqs.push({
      appendDimension: {
        sheetId: srcMeta.sheetId,
        dimension: "ROWS",
        length: addedRows
      }
    });
  }
  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  for (let d = blocks.length - 1; d >= 0; d--) {
    const blk = blocks[d];
    reqs.push({
      deleteDimension: {
        range: {
          sheetId: srcMeta.sheetId,
          dimension: "ROWS",
          startIndex: blk.start - 1,
          endIndex: blk.start - 1 + blk.count
        }
      }
    });
  }
  return { requests: reqs, addedRows: addedRows };
}

function exitArchProgressReset_(jobId) {
  try {
    CacheService.getScriptCache().put(
      EXIT_ARCH_PROGRESS_KEY,
      JSON.stringify({ jobId: String(jobId || ""), lines: [], step: "start", t0: Date.now() }),
      600
    );
  } catch (e) {}
}

function exitArchProgressPush_(jobId, msg) {
  try {
    const cache = CacheService.getScriptCache();
    const raw = cache.get(EXIT_ARCH_PROGRESS_KEY);
    let obj = { jobId: String(jobId || ""), lines: [], t0: Date.now(), step: "" };
    if (raw) {
      try { obj = JSON.parse(raw); } catch (eParse) {}
    }
    if (jobId && obj.jobId && obj.jobId !== String(jobId)) {
      obj = { jobId: String(jobId), lines: [], t0: Date.now(), step: "" };
    }
    const elapsed = ((Date.now() - (obj.t0 || Date.now())) / 1000).toFixed(1);
    const line = { t: elapsed, msg: String(msg || "") };
    if (!obj.lines) obj.lines = [];
    obj.lines.push(line);
    if (obj.lines.length > 100) obj.lines = obj.lines.slice(-100);
    obj.step = line.msg;
    obj.jobId = String(jobId || obj.jobId || "");
    cache.put(EXIT_ARCH_PROGRESS_KEY, JSON.stringify(obj), 600);
    try { console.log("[exitArch +" + elapsed + "s] " + line.msg); } catch (eC) {}
  } catch (e) {}
}

function exitArchGetProgress(jobId) {
  try {
    const raw = CacheService.getScriptCache().get(EXIT_ARCH_PROGRESS_KEY);
    if (!raw) return { ok: true, lines: [], step: "", jobId: "" };
    const obj = JSON.parse(raw);
    if (jobId && obj.jobId && obj.jobId !== String(jobId)) {
      return { ok: true, lines: [], step: "", jobId: obj.jobId || "" };
    }
    return {
      ok: true,
      lines: obj.lines || [],
      step: obj.step || "",
      jobId: obj.jobId || "",
      elapsedMs: obj.t0 ? Date.now() - obj.t0 : 0
    };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err), lines: [] };
  }
}

function exitArchClearValidationsSafe_(range) {
  if (!range) return;
  try { range.clearDataValidations(); } catch (eClr) {}
}

function exitArchSetArchiveValues_(archiveSheet, destRow, count, width, values) {
  const dest = archiveSheet.getRange(destRow, 1, count, width);
  exitArchClearValidationsSafe_(dest);
  try {
    dest.setValues(values);
  } catch (eVal) {
    const msg = String(eVal && eVal.message ? eVal.message : eVal);
    if (!/validier|validation|ungültig|invalid/i.test(msg)) throw eVal;
    for (let c = 1; c <= width; c++) {
      exitArchClearValidationsSafe_(archiveSheet.getRange(destRow, c, count, 1));
    }
    exitArchClearValidationsSafe_(dest);
    dest.setValues(values);
  }
  return dest;
}

function exitArchAppendRowsToArchive_(archiveMeta, sortedRows, copyWidth, rowValuesByRow, patchStatus) {
  const width = Math.max(1, copyWidth);
  const archiveSheet = archiveMeta.sheet;
  if (archiveMeta.maxCols < width) {
    archiveSheet.insertColumnsAfter(archiveMeta.maxCols, width - archiveMeta.maxCols);
    archiveMeta.maxCols = width;
  }
  const destRow = archiveMeta.nextDestRow;
  const count = sortedRows.length;
  const needRows = destRow + count - 1;
  if (archiveMeta.maxRows < needRows) {
    archiveSheet.insertRowsAfter(archiveMeta.maxRows, needRows - archiveMeta.maxRows);
    archiveMeta.maxRows = needRows;
  }
  const allVals = [];
  for (let i = 0; i < count; i++) {
    const rNo = sortedRows[i];
    allVals.push(exitArchPatchRowStatus_(exitArchFitRowWidth_(rowValuesByRow[rNo], width), rNo, patchStatus));
  }
  exitArchSetArchiveValues_(archiveSheet, destRow, count, width, allVals);
  return { destRow: destRow, count: count };
}

function exitArchRollbackArchiveRows_(archiveMeta, destRow, count) {
  if (!archiveMeta || !count) return;
  try {
    archiveMeta.sheet.deleteRows(destRow, count);
    archiveMeta.maxRows -= count;
    SpreadsheetApp.flush();
  } catch (eRb) {}
}

function exitArchMoveSheetFast_(ssId, sourceSheet, srcMeta, archiveMeta, sortedRows, copyWidth, rowValuesByRow, patchStatus, apiInfo) {
  if (!sortedRows || !sortedRows.length) return { moved: 0, movedRows: [], blockedRows: [] };
  const app = exitArchAppendRowsToArchive_(archiveMeta, sortedRows, copyWidth, rowValuesByRow, patchStatus);
  SpreadsheetApp.flush();

  const built = exitArchBuildDeleteRequests_(srcMeta, sortedRows);
  const res = exitArchCallSheetsBatchUpdate_(ssId, built.requests);

  if (res.ok) {
    if (apiInfo) apiInfo.mode = res.mode;
    archiveMeta.nextDestRow += app.count;
    srcMeta.maxRows += built.addedRows - sortedRows.length;
    return { moved: sortedRows.length, movedRows: sortedRows.slice(), blockedRows: [] };
  }

  exitArchRollbackArchiveRows_(archiveMeta, app.destRow, app.count);

  if (res.isProtected) {
    if (apiInfo) apiInfo.mode = res.mode;
    if (sortedRows.length === 1) {
      return { moved: 0, movedRows: [], blockedRows: [sortedRows[0]] };
    }
    const mid = Math.floor(sortedRows.length / 2);
    const bottomHalf = sortedRows.slice(mid);
    const topHalf = sortedRows.slice(0, mid);
    const botRes = exitArchMoveSheetFast_(ssId, sourceSheet, srcMeta, archiveMeta, bottomHalf, copyWidth, rowValuesByRow, patchStatus, apiInfo);
    const topRes = exitArchMoveSheetFast_(ssId, sourceSheet, srcMeta, archiveMeta, topHalf, copyWidth, rowValuesByRow, patchStatus, apiInfo);
    return {
      moved: botRes.moved + topRes.moved,
      movedRows: topRes.movedRows.concat(botRes.movedRows),
      blockedRows: topRes.blockedRows.concat(botRes.blockedRows)
    };
  }

  if (apiInfo) {
    apiInfo.mode = "fallback";
    apiInfo.fallbackReason = res.error || "api_error";
  }
  return exitArchWriteAndDeletePreloaded_(sourceSheet, srcMeta, archiveMeta, sortedRows, copyWidth, rowValuesByRow, patchStatus);
}

function exitArchPrepareArchiveMeta_(ss, sourceSheet, archiveName, headerRow, minCols) {
  const archive = exitArchEnsureArchiveSheet_(ss, sourceSheet, archiveName, headerRow);
  const lastRow = archive.getLastRow();
  let maxCols = archive.getMaxColumns();
  if (minCols > maxCols) {
    archive.insertColumnsAfter(maxCols, minCols - maxCols);
    maxCols = minCols;
  }
  return {
    sheet: archive,
    sheetId: archive.getSheetId(),
    nextDestRow: Math.max(lastRow + 1, lastRow >= 1 ? 2 : 1),
    maxRows: archive.getMaxRows(),
    maxCols: maxCols
  };
}

function exitArchCommitDeletesBatch_(ssId, deleteJobs) {
  const requests = [];
  const metas = [];
  for (let i = 0; i < deleteJobs.length; i++) {
    const job = deleteJobs[i];
    if (!job || !job.rows || !job.rows.length || !job.srcMeta) continue;
    const built = exitArchBuildDeleteRequests_(job.srcMeta, job.rows);
    for (let r = 0; r < built.requests.length; r++) requests.push(built.requests[r]);
    metas.push({ srcMeta: job.srcMeta, rows: job.rows, addedRows: built.addedRows });
  }
  if (!requests.length) return { ok: true, mode: "none" };
  const res = exitArchCallSheetsBatchUpdate_(ssId, requests);
  if (res.ok) {
    for (let i = 0; i < metas.length; i++) {
      metas[i].srcMeta.maxRows += metas[i].addedRows - metas[i].rows.length;
    }
  }
  return res;
}

function exitArchReadMatchedRowValues_(sheet, sortedRows, width) {
  const out = {};
  if (!sortedRows || !sortedRows.length) return out;
  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];
    const grid = sheet.getRange(blk.start, 1, blk.count, width).getValues();
    for (let i = 0; i < grid.length; i++) {
      out[blk.start + i] = grid[i];
    }
  }
  return out;
}

function exitArchWriteAndDeletePreloaded_(sourceSheet, srcMeta, archiveMeta, sortedRows, copyWidth, rowValuesByRow, patchStatus) {
  if (!sortedRows || !sortedRows.length) return { moved: 0, movedRows: [], blockedRows: [] };
  const width = Math.max(1, copyWidth);
  const archiveSheet = archiveMeta.sheet;
  if (archiveMeta.maxCols < width) {
    archiveSheet.insertColumnsAfter(archiveMeta.maxCols, width - archiveMeta.maxCols);
    archiveMeta.maxCols = width;
  }
  const totalNeeded = archiveMeta.nextDestRow + sortedRows.length - 1;
  if (archiveMeta.maxRows < totalNeeded) {
    archiveSheet.insertRowsAfter(archiveMeta.maxRows, totalNeeded - archiveMeta.maxRows);
    archiveMeta.maxRows = totalNeeded;
  }

  const blocks = exitArchBuildContiguousBlocks_(sortedRows);
  const movedRows = [];
  const blockedRows = [];

  for (let d = blocks.length - 1; d >= 0; d--) {
    const blk = blocks[d];
    const blkVals = [];
    for (let i = 0; i < blk.count; i++) {
      const rNo = blk.start + i;
      blkVals.push(exitArchPatchRowStatus_(exitArchFitRowWidth_(rowValuesByRow[rNo], width), rNo, patchStatus));
    }

    const destRow = archiveMeta.nextDestRow;
    if (archiveMeta.maxRows < destRow + blk.count - 1) {
      const addA = destRow + blk.count - 1 - archiveMeta.maxRows;
      archiveSheet.insertRowsAfter(archiveMeta.maxRows, addA);
      archiveMeta.maxRows += addA;
    }
    exitArchSetArchiveValues_(archiveSheet, destRow, blk.count, width, blkVals);

    if (srcMeta.maxRows - blk.count <= srcMeta.frozen) {
      const addS = blk.count - (srcMeta.maxRows - srcMeta.frozen) + 1;
      sourceSheet.insertRowsAfter(srcMeta.maxRows, addS);
      srcMeta.maxRows += addS;
    }

    let deletedBlock = false;
    try {
      sourceSheet.deleteRows(blk.start, blk.count);
      deletedBlock = true;
      srcMeta.maxRows -= blk.count;
      archiveMeta.nextDestRow += blk.count;
    } catch (eDel) {
      try {
        archiveSheet.deleteRows(destRow, blk.count);
        archiveMeta.maxRows -= blk.count;
      } catch (eRb) {}
    }

    if (deletedBlock) {
      for (let r = blk.start; r < blk.start + blk.count; r++) movedRows.push(r);
    } else if (blk.count === 1) {
      blockedRows.push(blk.start);
    } else {
      for (let r = blk.start + blk.count - 1; r >= blk.start; r--) {
        const oneDest = archiveMeta.nextDestRow;
        if (archiveMeta.maxRows < oneDest) {
          archiveSheet.insertRowsAfter(archiveMeta.maxRows, 1);
          archiveMeta.maxRows++;
        }
        exitArchSetArchiveValues_(archiveSheet, oneDest, 1, width, [blkVals[r - blk.start]]);
        if (srcMeta.maxRows - 1 <= srcMeta.frozen) {
          sourceSheet.insertRowsAfter(srcMeta.maxRows, 2);
          srcMeta.maxRows += 2;
        }
        try {
          sourceSheet.deleteRow(r);
          srcMeta.maxRows--;
          archiveMeta.nextDestRow++;
          movedRows.push(r);
        } catch (eOne) {
          try {
            archiveSheet.deleteRow(oneDest);
            archiveMeta.maxRows--;
          } catch (eRbOne) {}
          blockedRows.push(r);
        }
      }
    }
  }

  return { moved: movedRows.length, movedRows: movedRows, blockedRows: blockedRows };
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
  const jobId = String(payload.jobId || ("job_" + tStart));
  exitArchProgressReset_(jobId);
  exitArchProgressPush_(jobId, "Batch start · targets=" + rawTargets.length + " · alsoNb=" + alsoArchiveNb);
  if (!rawTargets.length) {
    exitArchProgressPush_(jobId, "Keine Targets — fertig");
    return { ok: true, exitMoved: 0, nbMoved: 0, dashMoved: 0, archivedStockIds: [], missingTargets: 0, jobId: jobId };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(EXIT_ARCH_LOCK_WAIT_MS)) {
    exitArchProgressPush_(jobId, "Script-Lock blockiert");
    return { ok: false, error: "Script-Lock aktiv (anderer Prozess läuft noch — evtl. in Apps Script unter Ausführungen beenden). Bitte kurz warten.", jobId: jobId };
  }
  const tLock = Date.now();
  exitArchProgressPush_(jobId, "Lock ok (" + (tLock - tStart) + "ms)");

  try {
    const ss = exitArchGetSpreadsheet_();
    if (!ss) return { ok: false, error: "Hauptmappe nicht erreichbar.", jobId: jobId };
    const ssId = ss.getId();
    const exitSheet = ss.getSheetByName(EXIT_ARCH_INPUT_SHEET);
    if (!exitSheet) return { ok: false, error: "Tab 'Input Exit' nicht gefunden.", jobId: jobId };
    const tOpen = Date.now();
    exitArchProgressPush_(jobId, "Spreadsheet offen (" + (tOpen - tLock) + "ms)");

    const lo = exitArchGetInputExitLayout_(exitSheet);
    const exitMeta = exitArchReadSheetMeta_(exitSheet);
    exitArchProgressPush_(jobId, "Input Exit Layout · rows=" + exitMeta.lastRow + " cols=" + exitMeta.maxCols);
    if (exitMeta.lastRow < lo.dataStartRow) {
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

    const numRows = exitMeta.lastRow - lo.dataStartRow + 1;
    const readCols = Math.min(Math.max(lo.lastCol, lo.entryIdCol, lo.statusDateCol), exitMeta.maxCols);
    const vals = exitSheet.getRange(lo.dataStartRow, 1, numRows, readCols).getValues();

    const now = new Date();
    const matchedExitRows = [];
    const exitRowStatusMap = {};
    const exitRowInfo = {};
    const exitRowValsByRow = {};
    const matchedEntryIds = {};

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
      if (entryId) matchedEntryIds[entryId] = targetStatus;
    }
    const tReadExit = Date.now();
    exitArchProgressPush_(jobId, "Input Exit gelesen · matched=" + matchedExitRows.length + " (" + (tReadExit - tOpen) + "ms)");

    if (!matchedExitRows.length) {
      exitArchProgressPush_(jobId, "Keine Matching-Zeilen in Input Exit");
      return {
        ok: true,
        exitMoved: 0,
        statusOnlyCount: 0,
        nbMoved: 0,
        dashMoved: 0,
        archivedStockIds: [],
        statusOnlyStockIds: [],
        missingTargets: rawTargets.length,
        jobId: jobId
      };
    }

    const matchedEidKeys = Object.keys(matchedEntryIds);

    let nbSheet = null;
    let nbLo = null;
    let nbMeta = null;
    let nbWidth = 0;
    const matchedNbRows = [];
    const nbRowEidMap = {};
    const nbRowStatusMap = {};
    let nbRowValsByRow = {};

    if (alsoArchiveNb && matchedEidKeys.length) {
      nbSheet = ss.getSheetByName(EXIT_ARCH_NB_SHEET);
      if (nbSheet && nbSheet.getLastRow() >= 2) {
        nbLo = exitArchGetNbLayout_(nbSheet);
        nbMeta = exitArchReadSheetMeta_(nbSheet);
        if (nbMeta.lastRow >= nbLo.dataStartRow && nbLo.entryIdCol <= nbMeta.maxCols) {
          const nbCount = nbMeta.lastRow - nbLo.dataStartRow + 1;
          const nbEids = nbSheet.getRange(nbLo.dataStartRow, nbLo.entryIdCol, nbCount, 1).getValues();
          for (let i = 0; i < nbEids.length; i++) {
            const eid = String(nbEids[i][0] || "").trim();
            if (!eid || !matchedEntryIds[eid]) continue;
            const nbRowNo = nbLo.dataStartRow + i;
            matchedNbRows.push(nbRowNo);
            nbRowEidMap[nbRowNo] = eid;
            nbRowStatusMap[nbRowNo] = matchedEntryIds[eid];
          }
          if (matchedNbRows.length) {
            nbWidth = Math.min(Math.max(nbLo.lastCol, nbLo.entryIdCol, nbLo.statusDateCol), nbMeta.maxCols);
            nbRowValsByRow = exitArchReadMatchedRowValues_(nbSheet, matchedNbRows, nbWidth);
          }
        }
      }
    }
    const tReadNb = Date.now();
    exitArchProgressPush_(jobId, "Nachbestellung gelesen · matched=" + matchedNbRows.length + " (" + (tReadNb - tReadExit) + "ms)");

    let dashSheet = null;
    let dashHeaderRow = 1;
    let dashMeta = null;
    let dashWidth = 0;
    const matchedDashRows = [];
    const dashRowEidMap = {};
    let dashRowValsByRow = {};

    if (matchedEidKeys.length) {
      dashSheet = ss.getSheetByName(EXIT_ARCH_DASH_SHEET);
      if (dashSheet && dashSheet.getLastRow() >= 2) {
        let dashStart = 2;
        let dashEidCol = 15;
        dashWidth = dashSheet.getLastColumn();
        if (typeof getDashboardLayout === "function") {
          try {
            const dlo = getDashboardLayout(dashSheet);
            dashStart = dlo.dataStartRow;
            dashHeaderRow = dlo.headerRow;
            dashEidCol = dlo.cols.entryId;
            dashWidth = Math.max(dlo.lastCol || 0, dashWidth);
          } catch (eDlo) {}
        } else {
          const dLastCol = Math.max(1, dashWidth);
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
          dashEidCol = exitArchDetectEntryIdCol_(dashSheet, dashHeaderRow, 15, dGrid);
        }
        dashMeta = exitArchReadSheetMeta_(dashSheet);
        if (dashMeta.lastRow >= dashStart && dashEidCol <= dashMeta.maxCols) {
          const dCount = dashMeta.lastRow - dashStart + 1;
          const dEids = dashSheet.getRange(dashStart, dashEidCol, dCount, 1).getValues();
          for (let i = 0; i < dEids.length; i++) {
            const eid = String(dEids[i][0] || "").trim();
            if (!eid || !matchedEntryIds[eid]) continue;
            const dRowNo = dashStart + i;
            matchedDashRows.push(dRowNo);
            dashRowEidMap[dRowNo] = eid;
          }
          if (matchedDashRows.length) {
            dashWidth = Math.min(dashWidth, dashMeta.maxCols);
            dashRowValsByRow = exitArchReadMatchedRowValues_(dashSheet, matchedDashRows, dashWidth);
          }
        }
      }
    }
    const tReadDash = Date.now();
    exitArchProgressPush_(jobId, "Dashboard gelesen · matched=" + matchedDashRows.length + " (" + (tReadDash - tReadNb) + "ms)");

    exitArchProgressPush_(jobId, "Bereite Archiv-Tabs vor…");
    const exitArchMeta = exitArchRunStep_("Input Exit_Archiv · Blatt prüfen/erstellen", null, function () {
      return exitArchPrepareArchiveMeta_(ss, exitSheet, EXIT_ARCH_INPUT_ARCHIVE, lo.headerRow, readCols);
    });
    exitArchProgressPush_(jobId, "Input Exit_Archiv bereit · nextRow=" + exitArchMeta.nextDestRow);
    const nbArchMeta = matchedNbRows.length
      ? exitArchRunStep_("Nachbestellung_Archiv · Blatt prüfen/erstellen", null, function () {
          return exitArchPrepareArchiveMeta_(ss, nbSheet, EXIT_ARCH_NB_ARCHIVE, nbLo.headerRow, nbWidth);
        })
      : null;
    if (nbArchMeta) exitArchProgressPush_(jobId, "Nachbestellung_Archiv bereit · nextRow=" + nbArchMeta.nextDestRow);
    const dashArchMeta = matchedDashRows.length
      ? exitArchRunStep_("Dashboard_Archiv · Blatt prüfen/erstellen", null, function () {
          return exitArchPrepareArchiveMeta_(ss, dashSheet, EXIT_ARCH_DASH_ARCHIVE, dashHeaderRow, dashWidth);
        })
      : null;
    if (dashArchMeta) exitArchProgressPush_(jobId, "Dashboard_Archiv bereit · nextRow=" + dashArchMeta.nextDestRow);

    const exitPatch = {
      statusCol: lo.statusCol,
      statusDateCol: lo.statusDateCol,
      rowStatusMap: exitRowStatusMap,
      fallbackStatus: EXIT_ARCH_STATUS_VALUE,
      nowDate: now
    };
    const nbPatch = nbLo
      ? {
          statusCol: nbLo.statusCol,
          statusDateCol: nbLo.statusDateCol,
          rowStatusMap: nbRowStatusMap,
          fallbackStatus: EXIT_ARCH_STATUS_VALUE,
          nowDate: now
        }
      : null;

    exitArchProgressPush_(jobId, "Append Input Exit_Archiv · " + matchedExitRows.length + " Zeilen…");
    const exitApp = exitArchAppendRowsToArchive_(exitArchMeta, matchedExitRows, readCols, exitRowValsByRow, exitPatch);
    exitArchProgressPush_(jobId, "Append Exit ok → Archiv-Zeile " + exitApp.destRow);
    const nbApp = matchedNbRows.length && nbArchMeta
      ? (function () {
          exitArchProgressPush_(jobId, "Append Nachbestellung_Archiv · " + matchedNbRows.length + " Zeilen…");
          return exitArchAppendRowsToArchive_(nbArchMeta, matchedNbRows, nbWidth, nbRowValsByRow, nbPatch);
        })()
      : null;
    if (nbApp) exitArchProgressPush_(jobId, "Append NB ok → Archiv-Zeile " + nbApp.destRow);
    const dashApp = matchedDashRows.length && dashArchMeta
      ? (function () {
          exitArchProgressPush_(jobId, "Append Dashboard_Archiv · " + matchedDashRows.length + " Zeilen…");
          return exitArchAppendRowsToArchive_(dashArchMeta, matchedDashRows, dashWidth, dashRowValsByRow, null);
        })()
      : null;
    if (dashApp) exitArchProgressPush_(jobId, "Append Dash ok → Archiv-Zeile " + dashApp.destRow);
    exitArchProgressPush_(jobId, "flush()…");
    SpreadsheetApp.flush();
    const tAppend = Date.now();
    exitArchProgressPush_(jobId, "Append+flush fertig (" + (tAppend - tReadDash) + "ms)");

    const deleteJobs = [{ srcMeta: exitMeta, rows: matchedExitRows }];
    if (matchedNbRows.length && nbMeta) deleteJobs.push({ srcMeta: nbMeta, rows: matchedNbRows });
    if (matchedDashRows.length && dashMeta) deleteJobs.push({ srcMeta: dashMeta, rows: matchedDashRows });

    const apiInfo = { mode: "none", fallbackReason: "" };
    exitArchProgressPush_(jobId, "Sheets API batchDelete · jobs=" + deleteJobs.length + "…");
    const delRes = exitArchCommitDeletesBatch_(ssId, deleteJobs);
    exitArchProgressPush_(jobId, "Delete-Ergebnis · ok=" + !!delRes.ok + " mode=" + (delRes.mode || "?") + (delRes.error ? (" err=" + String(delRes.error).slice(0, 120)) : ""));
    let exitRes = { moved: 0, movedRows: [], blockedRows: [] };
    let nbMoved = 0;
    let dashMoved = 0;
    let nbBlocked = [];

    if (delRes.ok) {
      apiInfo.mode = delRes.mode || "api";
      exitArchMeta.nextDestRow += exitApp.count;
      exitRes = { moved: matchedExitRows.length, movedRows: matchedExitRows.slice(), blockedRows: [] };
      if (nbApp && matchedNbRows.length) {
        nbArchMeta.nextDestRow += nbApp.count;
        nbMoved = matchedNbRows.length;
      }
      if (dashApp && matchedDashRows.length) {
        dashArchMeta.nextDestRow += dashApp.count;
        dashMoved = matchedDashRows.length;
      }
    } else if (delRes.isProtected) {
      exitArchProgressPush_(jobId, "Delete geschützt → Rollback Archiv-Appends + Split…");
      exitArchRollbackArchiveRows_(exitArchMeta, exitApp.destRow, exitApp.count);
      if (nbApp) exitArchRollbackArchiveRows_(nbArchMeta, nbApp.destRow, nbApp.count);
      if (dashApp) exitArchRollbackArchiveRows_(dashArchMeta, dashApp.destRow, dashApp.count);

      apiInfo.mode = (delRes.mode || "api") + "+split";
      exitArchProgressPush_(jobId, "Fallback Split (Schutz)…");
      exitRes = exitArchMoveSheetFast_(ssId, exitSheet, exitMeta, exitArchMeta, matchedExitRows, readCols, exitRowValsByRow, exitPatch, apiInfo);

      const movedEntryIdsTmp = {};
      for (let i = 0; i < exitRes.movedRows.length; i++) {
        const info = exitRowInfo[exitRes.movedRows[i]] || {};
        if (info.entryId) movedEntryIdsTmp[info.entryId] = true;
      }

      if (matchedNbRows.length && nbSheet && nbArchMeta) {
        const movableNbRows = [];
        for (let i = 0; i < matchedNbRows.length; i++) {
          const rNo = matchedNbRows[i];
          if (movedEntryIdsTmp[nbRowEidMap[rNo]]) movableNbRows.push(rNo);
          else nbBlocked.push(rNo);
        }
        if (movableNbRows.length) {
          const nbRes = exitArchMoveSheetFast_(ssId, nbSheet, nbMeta, nbArchMeta, movableNbRows, nbWidth, nbRowValsByRow, nbPatch, apiInfo);
          nbMoved = nbRes.moved;
          nbBlocked = nbBlocked.concat(nbRes.blockedRows || []);
        }
      }

      if (matchedDashRows.length && dashSheet && dashArchMeta) {
        const movableDashRows = [];
        for (let i = 0; i < matchedDashRows.length; i++) {
          const rNo = matchedDashRows[i];
          if (movedEntryIdsTmp[dashRowEidMap[rNo]]) movableDashRows.push(rNo);
        }
        if (movableDashRows.length) {
          const dashRes = exitArchMoveSheetFast_(ssId, dashSheet, dashMeta, dashArchMeta, movableDashRows, dashWidth, dashRowValsByRow, null, apiInfo);
          dashMoved = dashRes.moved;
        }
      }
    } else {
      apiInfo.mode = "ss_delete";
      apiInfo.fallbackReason = delRes.error || "api_error";
      exitArchProgressPush_(
        jobId,
        "API nicht verfügbar (" +
          String(delRes.error || "").slice(0, 80) +
          ") → behalte Archiv-Appends, lösche nur Quellen via SpreadsheetApp…"
      );
      exitArchMeta.nextDestRow += exitApp.count;
      if (nbApp) nbArchMeta.nextDestRow += nbApp.count;
      if (dashApp) dashArchMeta.nextDestRow += dashApp.count;

      exitArchProgressPush_(jobId, "SpreadsheetApp delete Input Exit · " + matchedExitRows.length + "…");
      exitRes = exitArchDeleteSourceRowsOnly_(exitSheet, exitMeta, matchedExitRows);
      exitArchProgressPush_(jobId, "Exit delete · moved=" + exitRes.moved + " blocked=" + exitRes.blockedRows.length);

      if (exitRes.blockedRows.length) {
        const archIdx = [];
        for (let b = 0; b < exitRes.blockedRows.length; b++) {
          const ix = matchedExitRows.indexOf(exitRes.blockedRows[b]);
          if (ix >= 0) archIdx.push(ix);
        }
        archIdx.sort(function (a, b) { return b - a; });
        for (let a = 0; a < archIdx.length; a++) {
          try {
            exitArchMeta.sheet.deleteRow(exitApp.destRow + archIdx[a]);
            exitArchMeta.maxRows--;
            exitArchMeta.nextDestRow--;
          } catch (eRbBlk) {}
        }
      }

      const movedEntryIdsTmp = {};
      for (let i = 0; i < exitRes.movedRows.length; i++) {
        const info = exitRowInfo[exitRes.movedRows[i]] || {};
        if (info.entryId) movedEntryIdsTmp[info.entryId] = true;
      }

      if (matchedNbRows.length && nbSheet && nbMeta) {
        const movableNbRows = [];
        for (let i = 0; i < matchedNbRows.length; i++) {
          const rNo = matchedNbRows[i];
          if (movedEntryIdsTmp[nbRowEidMap[rNo]]) movableNbRows.push(rNo);
          else nbBlocked.push(rNo);
        }
        if (movableNbRows.length) {
          exitArchProgressPush_(jobId, "SpreadsheetApp delete Nachbestellung · " + movableNbRows.length + "…");
          const nbRes = exitArchDeleteSourceRowsOnly_(nbSheet, nbMeta, movableNbRows);
          nbMoved = nbRes.moved;
          nbBlocked = nbBlocked.concat(nbRes.blockedRows || []);
          exitArchProgressPush_(jobId, "NB delete · moved=" + nbRes.moved + " blocked=" + (nbRes.blockedRows || []).length);
        }
      }

      if (matchedDashRows.length && dashSheet && dashMeta) {
        const movableDashRows = [];
        for (let i = 0; i < matchedDashRows.length; i++) {
          const rNo = matchedDashRows[i];
          if (movedEntryIdsTmp[dashRowEidMap[rNo]]) movableDashRows.push(rNo);
        }
        if (movableDashRows.length) {
          exitArchProgressPush_(jobId, "SpreadsheetApp delete Dashboard · " + movableDashRows.length + "…");
          const dashRes = exitArchDeleteSourceRowsOnly_(dashSheet, dashMeta, movableDashRows);
          dashMoved = dashRes.moved;
          exitArchProgressPush_(jobId, "Dash delete · moved=" + dashRes.moved);
        }
      }
    }
    const tDelete = Date.now();
    exitArchProgressPush_(jobId, "Deletes fertig (" + (tDelete - tAppend) + "ms) · Exit=" + exitRes.moved + " NB=" + nbMoved + " Dash=" + dashMoved);

    if (exitRes.blockedRows.length) {
      const sortedBlockedExit = exitRes.blockedRows.slice().sort(function (a, b) { return a - b; });
      exitArchProgressPush_(jobId, "Status-Only Exit · " + sortedBlockedExit.length + " geschützte Zeilen");
      exitArchRunStep_("Input Exit · Status setzen (geschützte Zeilen)", exitSheet, function () {
        exitArchApplyStatusToBlocks_(exitSheet, sortedBlockedExit, lo.statusCol, lo.statusDateCol, exitRowStatusMap, EXIT_ARCH_STATUS_VALUE, now);
      });
    }
    if (nbBlocked.length && nbSheet && nbLo) {
      nbBlocked.sort(function (a, b) { return a - b; });
      exitArchProgressPush_(jobId, "Status-Only NB · " + nbBlocked.length + " Zeilen");
      exitArchRunStep_("Nachbestellung · Status setzen", nbSheet, function () {
        exitArchApplyStatusToBlocks_(nbSheet, nbBlocked, nbLo.statusCol, nbLo.statusDateCol, nbRowStatusMap, EXIT_ARCH_STATUS_VALUE, now);
      });
    }
    const tStatus = Date.now();

    const exitMoved = exitRes.moved;
    const movedStockSet = {};
    const statusOnlyStockSet = {};
    for (let i = 0; i < exitRes.movedRows.length; i++) {
      const info = exitRowInfo[exitRes.movedRows[i]] || {};
      if (info.stockId) movedStockSet[info.stockId] = true;
    }
    for (let i = 0; i < exitRes.blockedRows.length; i++) {
      const info = exitRowInfo[exitRes.blockedRows[i]] || {};
      if (info.stockId) statusOnlyStockSet[info.stockId] = true;
    }

    let ownerEmail = "";
    if (exitRes.blockedRows.length) {
      try { ownerEmail = ss.getOwner() ? ss.getOwner().getEmail() : ""; } catch (eOw) {}
    }

    const timings = {
      lockMs: tLock - tStart,
      openMs: tOpen - tLock,
      readExitMs: tReadExit - tOpen,
      readNbMs: tReadNb - tReadExit,
      readDashMs: tReadDash - tReadNb,
      appendMs: tAppend - tReadDash,
      deleteMs: tDelete - tAppend,
      statusMs: tStatus - tDelete,
      writeExitMs: tAppend - tReadDash,
      writeNbMs: tDelete - tAppend,
      writeDashMs: tStatus - tDelete,
      totalMs: tStatus - tStart,
      apiMode: apiInfo.mode || "",
      apiFallback: apiInfo.fallbackReason || ""
    };

    exitArchProgressPush_(jobId, "FERTIG total=" + (timings.totalMs / 1000).toFixed(1) + "s api=" + timings.apiMode);

    let progressLines = [];
    try {
      const prog = exitArchGetProgress(jobId);
      progressLines = (prog && prog.lines) || [];
    } catch (eProg) {}

    try {
      if (typeof logDebug === "function") {
        logDebug(
          "exitArchArchiveBatch: InputExit=" + exitMoved +
            " statusOnlyBlocked=" + exitRes.blockedRows.length +
            " NB=" + nbMoved +
            " Dash=" + dashMoved +
            " api=" + timings.apiMode +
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
      timings: timings,
      jobId: jobId,
      progressLines: progressLines
    };
  } catch (err) {
    const errMsg = String(err && err.message ? err.message : err);
    try { exitArchProgressPush_(jobId, "FEHLER: " + errMsg.slice(0, 200)); } catch (eP) {}
    return { ok: false, error: errMsg, jobId: jobId };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}
