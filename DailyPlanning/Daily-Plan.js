var DPL_SOURCE_FILE_ID = '13Oh7gDT8NAul2s0cwQUeaGwMcS3B2MYu0QOdFNMhXzM';

var DPL_SOURCE_SHEET = 'Refurbishment List';

var DPL_SOURCE_SHEET_FALLBACK = 'Refurbisment List';

var DPL_TAGESLISTE_FILE_ID = '1PuCLw8UmDjB_pBo_jCZ9rmSD3GJQESHzPoBVu_--MRo';

var DPL_TAGESLISTE_SHEET = 'Tagesliste';

var DPL_CACHE_TTL = 21600;

var DPL_REFRESH_MINUTES = 5;

var DPL_MAP_CHUNK_KEY = 'DPL_MAP_V3_';

var DPL_MAP_COUNT_KEY = 'DPL_MAP_COUNT_V3';

var DPL_LAST_REFRESH_KEY = 'DPL_LAST_REFRESH_V3';

var DPL_LAST_ROW_CACHE_KEY = 'DPL_LAST_STOCK_ROW_V1';

var DPL_ARCHIVE_CF_GUARD_KEY = 'DPL_ARCHIVE_CF_GUARD_V1';

var DPL_ARCHIVE_TABS = [
  'Tagesliste_Archiv',
  'Alte Fahrzeuge TAGESLISTE bis 01.07.2026',
  'Alte Fahrzeuge LACK bis 06.08.2026',
  'Alte Fahrzeuge DELLE bis 06.08.2026',
  'Archiv Nachbestellungen'
];

var DPL_RETIRED_FORMULA_TABS = [
  'Nachbestellungen'
];

var DPL_MAX_CHUNK = 85000;

var DPL_MEM_MAP_ = null;

var DPL_NOINFO_COLOR = '#FF9900';

var DPL_CAROL_GREEN_COLOR = '#6aa84f';

var DPL_NACHBESTELL_BLUE_COLOR = '#3d85c6';

var DPL_QUEUE_CACHE_KEY = 'DPL_CAROL_QUEUE_V2';

var DPL_BRIDGE_STATUS_KEY = 'DPL_CAROL_BRIDGE_STATUS_V2';

var DPL_CAROL_SEARCH_BASE = 'https://carol.autohero.com/en-GB/refurbishment?rsv=';

var DPL_STOCK_ALIASES = ['stockid'];

var DPL_STOCK_FALLBACK = 1;

var DPL_SOURCE_FIELDS = [
  { key: 'carol', aliases: ['carollink', 'carol'], fallback: 2 },
  { key: 'marke', aliases: ['markemodel', 'markemodell', 'markeundmodel', 'markeundmodell'], fallback: 12 },
  { key: 'hsn', aliases: ['hsntsn'], fallback: 13 },
  { key: 'mechanik', aliases: ['mechanik'], fallback: 14 },
  { key: 'lack', aliases: ['lack'], fallback: 15 },
  { key: 'delle', aliases: ['delle'], fallback: 16 },
  { key: 'wss', aliases: ['wss'], fallback: 17 },
  { key: 'reifen', aliases: ['reifen'], fallback: 18 }
];

function dplNormalizeStockId(v) {

  return String(v == null ? '' : v).replace(/[\s\u00A0\u200B\u200C\u200D\uFEFF]+/g, '').toUpperCase();

}

function dplLooksLikeStockId(v) {

  return /^[A-Z]{2}\d{4,8}$/.test(dplNormalizeStockId(v));

}

function dplFormatDateCell_(val) {

  if (val === null || val === undefined || val === '') return '';

  if (val instanceof Date || Object.prototype.toString.call(val) === '[object Date]') {

    if (isNaN(val.getTime())) return '';

    return Utilities.formatDate(val, 'Europe/Berlin', 'dd.MM.yyyy');

  }

  var raw = String(val || '').trim();

  var m = raw.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/);

  if (m) {

    var dd = ('0' + parseInt(m[1], 10)).slice(-2);

    var mm = ('0' + parseInt(m[2], 10)).slice(-2);

    var yyyy = m[3].length === 2 ? ('20' + m[3]) : m[3];

    return dd + '.' + mm + '.' + yyyy;

  }

  var iso = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);

  if (iso) {

    return iso[3] + '.' + iso[2] + '.' + iso[1];

  }

  return '';

}

function dplParseDateMs_(dateStr) {

  var s = String(dateStr || '').trim();

  var m = s.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);

  if (!m) return 0;

  var d = new Date(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10), 0, 0, 0, 0);

  return isNaN(d.getTime()) ? 0 : d.getTime();

}

function dplTodayMidnightMs_() {

  var nowStr = Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy');

  return dplParseDateMs_(nowStr);

}

function dplGetTageslisteSpreadsheet_() {

  try {

    var active = SpreadsheetApp.getActiveSpreadsheet();

    if (active) return active;

  } catch (e) {}

  return SpreadsheetApp.openById(DPL_TAGESLISTE_FILE_ID);

}

function dplGetTageslisteSheet_(ss) {

  var targetSs = ss || dplGetTageslisteSpreadsheet_();

  if (!targetSs) return null;

  return targetSs.getSheetByName(DPL_TAGESLISTE_SHEET);

}

function dplHeaderKey_(v) {

  return String(v == null ? '' : v).toLowerCase().replace(/ä/g, 'ae').replace(/ö/g, 'oe').replace(/ü/g, 'ue').replace(/ß/g, 'ss').replace(/[^a-z0-9]/g, '');

}

function dplFindHeaderCol_(headerRow, aliases) {

  var i;

  var a;

  var key;

  if (!headerRow) return -1;

  for (i = 0; i < headerRow.length; i++) {

    key = dplHeaderKey_(headerRow[i]);

    if (!key) continue;

    for (a = 0; a < aliases.length; a++) {

      if (key === aliases[a]) return i;

    }

  }

  return -1;

}

function dplFindSourceHeaderRow_(data) {

  var limit = Math.min(data.length, 30);

  var best = -1;

  var bestScore = 0;

  var r;

  var c;

  var key;

  var score;

  var hasStock;

  for (r = 0; r < limit; r++) {

    score = 0;

    hasStock = false;

    for (c = 0; c < data[r].length; c++) {

      key = dplHeaderKey_(data[r][c]);

      if (!key) continue;

      if (key === 'stockid') {

        score += 5;

        hasStock = true;

      }

      if (key === 'carollink' || key === 'carol') score += 3;

      if (key === 'markemodel' || key === 'markemodell' || key.indexOf('marke') === 0) score += 2;

      if (key === 'mechanik' || key === 'lack' || key === 'delle' || key === 'wss' || key === 'reifen' || key === 'hsntsn') score += 1;

    }

    if (hasStock && score > bestScore) {

      bestScore = score;

      best = r;

    }

  }

  return best;

}

function dplResolveSourceCols_(headerRow) {

  var stockCol = dplFindHeaderCol_(headerRow, DPL_STOCK_ALIASES);

  if (stockCol < 0) stockCol = DPL_STOCK_FALLBACK;

  var fields = [];

  var i;

  var col;

  for (i = 0; i < DPL_SOURCE_FIELDS.length; i++) {

    col = dplFindHeaderCol_(headerRow, DPL_SOURCE_FIELDS[i].aliases);

    if (col < 0) col = DPL_SOURCE_FIELDS[i].fallback;

    fields.push({ key: DPL_SOURCE_FIELDS[i].key, col: col });

  }

  return { stockCol: stockCol, fields: fields };

}

function dplGetSourceSheet_(ss) {

  var sh = ss.getSheetByName(DPL_SOURCE_SHEET);

  if (sh) return sh;

  sh = ss.getSheetByName(DPL_SOURCE_SHEET_FALLBACK);

  if (sh) return sh;

  throw new Error('Tab "' + DPL_SOURCE_SHEET + '" nicht gefunden');

}

function dplCarolCellValue_(val, formula) {

  var direct = String(val == null ? '' : val).trim();

  if (/^https?:\/\//i.test(direct)) return direct;

  var fromFormula = dplExtractUrlFromCellParts_(val, formula, '');

  return fromFormula || direct;

}

function dplBuildMap() {

  var sourceSs = SpreadsheetApp.openById(DPL_SOURCE_FILE_ID);

  var sourceSh = dplGetSourceSheet_(sourceSs);

  var lastRow = sourceSh.getLastRow();

  var lastCol = sourceSh.getLastColumn();

  if (lastRow < 1 || lastCol < 1) return {};

  var probeRows = Math.min(lastRow, 30);

  var probeData = sourceSh.getRange(1, 1, probeRows, lastCol).getValues();

  var headerIdx = dplFindSourceHeaderRow_(probeData);

  var headerRow = headerIdx >= 0 ? probeData[headerIdx] : null;

  var cols = dplResolveSourceCols_(headerRow);

  var start = headerIdx >= 0 ? headerIdx + 1 : 0;

  var dataRows = lastRow - start;

  if (dataRows < 1) return {};

  var maxColIdx = cols.stockCol;

  var carolCol = -1;

  var f;

  for (f = 0; f < cols.fields.length; f++) {

    if (cols.fields[f].col > maxColIdx) maxColIdx = cols.fields[f].col;

    if (cols.fields[f].key === 'carol') carolCol = cols.fields[f].col;

  }

  var readCols = Math.min(lastCol, maxColIdx + 1);

  var sourceData = sourceSh.getRange(start + 1, 1, dataRows, readCols).getValues();

  var carolFormulas = [];

  if (carolCol >= 0) {

    carolFormulas = sourceSh.getRange(start + 1, carolCol + 1, dataRows, 1).getFormulas();

  }

  var byNorm = {};

  var i;

  for (i = 0; i < sourceData.length; i++) {

    var row = sourceData[i];

    var keyNorm = dplNormalizeStockId(cols.stockCol < row.length ? row[cols.stockCol] : '');

    if (!keyNorm || !dplLooksLikeStockId(keyNorm)) continue;

    var vals = [];

    for (f = 0; f < cols.fields.length; f++) {

      var col = cols.fields[f].col;

      var cell = col >= 0 && col < row.length ? row[col] : '';

      if (cols.fields[f].key === 'carol') {

        var formula = carolFormulas[i] ? carolFormulas[i][0] : '';

        vals.push(dplCarolCellValue_(cell, formula));

      } else {

        vals.push(cell == null ? '' : cell);

      }

    }

    byNorm[keyNorm] = vals;

  }

  console.log('Refurbishment map: ' + Object.keys(byNorm).length + ' stock ids from "' + sourceSh.getName() + '", header row ' + (headerIdx + 1));

  return byNorm;

}

function dplStoreMap(byNorm) {

  var cache = CacheService.getScriptCache();

  var json = JSON.stringify(byNorm);

  var payload = json;

  try {

    var gz = Utilities.gzip(Utilities.newBlob(json, 'application/json'));

    payload = 'GZ:' + Utilities.base64Encode(gz.getBytes());

  } catch (eGz) {

    payload = json;

  }

  var count = 0;

  var batch = {};

  var batchKeys = 0;

  var pos;

  for (pos = 0; pos < payload.length; pos += DPL_MAX_CHUNK) {

    batch[DPL_MAP_CHUNK_KEY + count] = payload.substring(pos, pos + DPL_MAX_CHUNK);

    count++;

    batchKeys++;

    if (batchKeys >= 8) {

      cache.putAll(batch, DPL_CACHE_TTL);

      batch = {};

      batchKeys = 0;

    }

  }

  if (count === 0) {

    batch[DPL_MAP_CHUNK_KEY + '0'] = '{}';

    count = 1;

  }

  batch[DPL_MAP_COUNT_KEY] = String(count);

  batch[DPL_LAST_REFRESH_KEY] = String(Date.now());

  cache.putAll(batch, DPL_CACHE_TTL);

  DPL_MEM_MAP_ = byNorm;

}

function dplReadMap() {

  if (DPL_MEM_MAP_) return DPL_MEM_MAP_;

  var cache = CacheService.getScriptCache();

  var countStr = cache.get(DPL_MAP_COUNT_KEY);

  if (!countStr) return null;

  var count = parseInt(countStr, 10);

  if (!count || count < 1) return null;

  var keys = [];

  var i;

  for (i = 0; i < count; i++) keys.push(DPL_MAP_CHUNK_KEY + i);

  var got = cache.getAll(keys);

  var parts = [];

  for (i = 0; i < count; i++) {

    var part = got[DPL_MAP_CHUNK_KEY + i];

    if (part == null) return null;

    parts.push(part);

  }

  var payload = parts.join('');

  try {

    var json = payload;

    if (payload.indexOf('GZ:') === 0) {

      var rawBytes = Utilities.base64Decode(payload.substring(3));

      json = Utilities.ungzip(Utilities.newBlob(rawBytes, 'application/x-gzip')).getDataAsString();

    }

    DPL_MEM_MAP_ = JSON.parse(json);

    return DPL_MEM_MAP_;

  } catch (err) {

    return null;

  }

}

function dplGetMap(allowBuild) {

  var map = dplReadMap();

  if (map) return map;

  if (allowBuild === false) return {};

  var lock = LockService.getScriptLock();

  var locked = false;

  try {

    locked = lock.tryLock(8000);

    if (locked) {

      map = dplReadMap();

      if (map) return map;

    }

    map = dplBuildMap();

    dplStoreMap(map);

    return map;

  } catch (err) {

    console.error('Cache empty and cannot build from source here (no permission); relying on scheduled refresh: ' + err);

    return {};

  } finally {

    if (locked) lock.releaseLock();

  }

}

function dplGuardArchiveCfHourly_() {

  try {

    var cache = CacheService.getScriptCache();

    if (cache.get(DPL_ARCHIVE_CF_GUARD_KEY) === '1') return;

    cache.put(DPL_ARCHIVE_CF_GUARD_KEY, '1', 3600);

    var ss = dplGetTageslisteSpreadsheet_();

    var sh = ss.getSheetByName('Tagesliste_Archiv');

    if (!sh) return;

    var rules = sh.getConditionalFormatRules();

    if (rules && rules.length > 0) {

      sh.clearConditionalFormatRules();

      console.log('Hourly guard cleared ' + rules.length + ' CF rules on Tagesliste_Archiv');

    }

  } catch (err) {

    console.error('dplGuardArchiveCfHourly_: ' + err);

  }

}

function dplRefreshCache() {

  var map = dplBuildMap();

  dplStoreMap(map);

  console.log('Refurbishment cache refreshed: ' + Object.keys(map).length + ' entries');

  dplGuardArchiveCfHourly_();

}

function dplRememberLastStockRow_(rowNum) {

  if (!rowNum || rowNum < 2) return;

  try {

    var cache = CacheService.getScriptCache();

    var prev = parseInt(cache.get(DPL_LAST_ROW_CACHE_KEY) || '0', 10);

    if (rowNum >= prev) {

      cache.put(DPL_LAST_ROW_CACHE_KEY, String(rowNum), 600);

    }

  } catch (e) {}

}

function dplFillRow(sh, row, vals, preserveExistingGreen) {

  var isNbX = String(sh.getRange(row, 2).getValue() || '').trim().toLowerCase() === 'x';

  var defaultColFBg = isNbX ? DPL_NACHBESTELL_BLUE_COLOR : null;

  var curFBg = '';

  var keepGreen = false;

  if (preserveExistingGreen) {

    curFBg = String(sh.getRange(row, 6).getBackground() || '');

    if (dplIsGreenHex_(curFBg)) keepGreen = true;

  }

  var wantFBg = keepGreen ? curFBg : defaultColFBg;

  if (vals && vals.length) {

    var pad = vals.slice(0, 8);

    while (pad.length < 8) pad.push('');

    sh.getRange(row, 6, 1, 8).setValues([pad]);

    sh.getRange(row, 5, 1, 2).setBackgrounds([[null, wantFBg]]);

  } else {

    sh.getRange(row, 6, 1, 8).clearContent();

    sh.getRange(row, 5, 1, 2).setBackgrounds([[DPL_NOINFO_COLOR, wantFBg]]);

  }

}

function dplProcessSingleRowCore(ss, sheetName, row) {

  var t0 = Date.now();

  var sh = ss.getSheetByName(sheetName);

  if (!sh || row < 2) return;

  var blockTop = row >= 3 ? row - 1 : row;

  var numMetaRows = row - blockTop + 1;

  var afVals = sh.getRange(blockTop, 1, numMetaRows, 6).getValues();

  var tRead = Date.now();

  var curIdx = row - blockTop;

  var input = String(afVals[curIdx][4] == null ? '' : afVals[curIdx][4]).trim();

  if (!input) {

    sh.getRange(row, 6, 1, 8).clearContent();

    sh.getRange(row, 5, 1, 2).setBackground(null);

    console.log('dplSingle row=' + row + ' cleared read=' + (tRead - t0) + 'ms total=' + (Date.now() - t0) + 'ms');

    return;

  }

  if (row >= 3) {

    if ((afVals[1][0] === '' || afVals[1][0] == null) && afVals[0][0] !== '' && afVals[0][0] != null) {

      sh.getRange(row, 1).setValue(afVals[0][0]);

    }

    if ((afVals[1][2] === '' || afVals[1][2] == null) && afVals[0][2] !== '' && afVals[0][2] != null) {

      sh.getRange(row, 3).setValue(afVals[0][2]);

    }

  }

  var norm = dplNormalizeStockId(input);

  if (dplLooksLikeStockId(norm)) dplRememberLastStockRow_(row);

  var map = dplGetMap(true);

  var vals = map[norm];

  var isNbX = String(afVals[curIdx][1] || '').trim().toLowerCase() === 'x';

  var curFBg = String(sh.getRange(row, 6).getBackground() || '');

  var wantFBg = dplIsGreenHex_(curFBg) ? curFBg : (isNbX ? DPL_NACHBESTELL_BLUE_COLOR : null);

  if (vals && vals.length) {

    var pad = vals.slice(0, 8);

    while (pad.length < 8) pad.push('');

    sh.getRange(row, 6, 1, 8).setValues([pad]);

    sh.getRange(row, 5, 1, 2).setBackgrounds([[null, wantFBg]]);

  } else {

    sh.getRange(row, 6, 1, 8).clearContent();

    sh.getRange(row, 5, 1, 2).setBackgrounds([[DPL_NOINFO_COLOR, wantFBg]]);

  }

  console.log('dplSingle row=' + row + ' sid=' + norm + ' found=' + !!(vals && vals.length) + ' read=' + (tRead - t0) + 'ms total=' + (Date.now() - t0) + 'ms');

}

function dplProcessDownwardCore(ss, sheetName, startRow) {

  var t0 = Date.now();

  console.log('dplDownward start row=' + startRow);

  var sh = ss.getSheetByName(sheetName);

  if (!sh || startRow < 2) return;

  var lastRow = sh.getLastRow();

  if (lastRow < startRow) return;

  var rows = [];

  var chunkRows = 250;

  var curStart = startRow;

  var doneColE = false;

  var i;

  while (curStart <= lastRow && !doneColE) {

    var take = Math.min(chunkRows, lastRow - curStart + 1);

    var colE = sh.getRange(curStart, 5, take, 1).getValues();

    for (i = 0; i < colE.length; i++) {

      var inputRaw = colE[i][0] != null ? String(colE[i][0]).trim() : '';

      if (!inputRaw) {

        doneColE = true;

        break;

      }

      rows.push({ row: curStart + i, norm: dplNormalizeStockId(inputRaw) });

    }

    curStart += take;

  }

  var tReadE = Date.now();

  if (!rows.length) return;

  var lastMetaRow = rows[rows.length - 1].row;

  dplRememberLastStockRow_(lastMetaRow);

  var blockTop = startRow >= 3 ? startRow - 1 : startRow;

  var acVals = sh.getRange(blockTop, 1, lastMetaRow - blockTop + 1, 3).getValues();

  var aChanged = false;

  var cChanged = false;

  for (i = 0; i < rows.length; i++) {

    var r = rows[i].row;

    if (r < 3) continue;

    var ai = r - blockTop;

    if ((acVals[ai][0] === '' || acVals[ai][0] == null) && acVals[ai - 1][0] !== '' && acVals[ai - 1][0] != null) {

      acVals[ai][0] = acVals[ai - 1][0];

      aChanged = true;

    }

    if ((acVals[ai][2] === '' || acVals[ai][2] == null) && acVals[ai - 1][2] !== '' && acVals[ai - 1][2] != null) {

      acVals[ai][2] = acVals[ai - 1][2];

      cChanged = true;

    }

  }

  var rr;

  if (aChanged) {

    var aColumn = [];

    for (rr = startRow; rr <= lastMetaRow; rr++) {

      aColumn.push([acVals[rr - blockTop][0]]);

    }

    sh.getRange(startRow, 1, aColumn.length, 1).setValues(aColumn);

  }

  if (cChanged) {

    var cColumn = [];

    for (rr = startRow; rr <= lastMetaRow; rr++) {

      cColumn.push([acVals[rr - blockTop][2]]);

    }

    sh.getRange(startRow, 3, cColumn.length, 1).setValues(cColumn);

  }

  var existingFBgs = sh.getRange(startRow, 6, rows.length, 1).getBackgrounds();

  var map = dplGetMap(true);

  var out = [];

  var efBg = [];

  for (i = 0; i < rows.length; i++) {

    var vals = map[rows[i].norm];

    var rowBVal = String(acVals[rows[i].row - blockTop][1] || '').trim().toLowerCase();

    var curFBg = existingFBgs[i] ? String(existingFBgs[i][0] || '') : '';

    var wantFBg = dplIsGreenHex_(curFBg) ? curFBg : (rowBVal === 'x' ? DPL_NACHBESTELL_BLUE_COLOR : null);

    if (vals && vals.length) {

      var pad = vals.slice(0, 8);

      while (pad.length < 8) pad.push('');

      out.push(pad);

      efBg.push([null, wantFBg]);

    } else {

      out.push(['', '', '', '', '', '', '', '']);

      efBg.push([DPL_NOINFO_COLOR, wantFBg]);

    }

  }

  sh.getRange(startRow, 6, out.length, 8).setValues(out);

  sh.getRange(startRow, 5, efBg.length, 2).setBackgrounds(efBg);

  console.log('dplDownward done rows=' + rows.length + ' readE=' + (tReadE - t0) + 'ms total=' + (Date.now() - t0) + 'ms');

}

function dplProcessSingleRow(ss, sheetName, row) {

  try {

    dplProcessSingleRowCore(ss, sheetName, row);

  } catch (err) {

    console.error('dplProcessSingleRow row ' + row + ': ' + err);

  }

}

function dplProcessDownward(ss, sheetName, startRow) {

  var lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) return;

  try {

    dplProcessDownwardCore(ss, sheetName, startRow);

  } catch (err) {

    console.error('dplProcessDownward startRow ' + startRow + ': ' + err);

  } finally {

    lock.releaseLock();

  }

}

function dplProcessDownFromSelection() {

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sh = ss.getActiveSheet();

  var name = sh.getName();

  if (name !== DPL_TAGESLISTE_SHEET) return;

  var row = ss.getActiveRange().getRow();

  if (row < 2) return;

  dplProcessDownward(ss, name, row);

}

function dplOpenCarolHud() {

  var t = HtmlService.createTemplateFromFile('Tagesliste_HUD');

  t.viewMode = 'dialog';

  t.webAppUrl = dplGetWebAppUrl_();

  var html = t.evaluate()
    .setTitle('Tagesliste · Carol Herausgegeben HUD')
    .setWidth(940)
    .setHeight(710);

  SpreadsheetApp.getUi().showModelessDialog(html, 'Tagesliste · Carol Herausgegeben HUD');

}

function dplOpenCarolSidebar() {

  var t = HtmlService.createTemplateFromFile('Tagesliste_HUD');

  t.viewMode = 'sidebar';

  t.webAppUrl = dplGetWebAppUrl_();

  var html = t.evaluate()
    .setTitle('Carol Herausgegeben HUD');

  SpreadsheetApp.getUi().showSidebar(html);

}

function dplGetWebAppUrl_() {

  try {

    return String(ScriptApp.getService().getUrl() || '');

  } catch (e) {

    return '';

  }

}

function doGet(e) {

  e = e || {};

  var p = e.parameter || {};

  var action = String(p.action || p.page || '').toLowerCase();

  if (action === 'ping') {

    return dplJsonOut_({ success: true, ts: Date.now() });

  }

  if (action === 'queue') {

    return dplJsonOut_(dplGetQueueState());

  }

  if (action === 'markresult' || action === 'markgreen') {

    return dplJsonOut_(dplMarkCarolResult(
      p.stockId || p.sid || '',
      p.status || 'ok',
      p.message || '',
      p.rows ? String(p.rows).split(',') : [],
      p.dateStr || p.date || ''
    ));

  }

  var t = HtmlService.createTemplateFromFile('Tagesliste_HUD');

  t.viewMode = 'webapp';

  t.webAppUrl = dplGetWebAppUrl_();

  return t.evaluate()
    .setTitle('Tagesliste · Carol Herausgegeben HUD')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');

}

function doPost(e) {

  try {

    var body = {};

    try {

      body = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    } catch (err) {

      body = {};

    }

    var action = String(body.action || (e && e.parameter && e.parameter.action) || '').toLowerCase();

    if (action === 'queue') {

      if (body.bridgeHeartbeat) {

        try {

          CacheService.getScriptCache().put(DPL_BRIDGE_STATUS_KEY, JSON.stringify({
            busy: !!body.busy,
            currentSid: String(body.currentSid || ''),
            stepText: String(body.stepText || ''),
            ts: Date.now()
          }), 60);

        } catch (eHb) {}

      }

      return dplJsonOut_(dplGetQueueState());

    }

    if (action === 'heartbeat') {

      try {

        CacheService.getScriptCache().put(DPL_BRIDGE_STATUS_KEY, JSON.stringify({
          busy: !!body.busy,
          currentSid: String(body.currentSid || ''),
          stepText: String(body.stepText || ''),
          ts: Date.now()
        }), 60);

      } catch (eHb2) {}

      return dplJsonOut_(dplGetQueueState());

    }

    if (action === 'preparebatch') {

      return dplJsonOut_(dplPrepareCarolBatch(body.stockIds || body.raw || ''));

    }

    if (action === 'clearqueue' || action === 'stopall') {

      return dplJsonOut_(dplClearCarolQueue());

    }

    if (action === 'markresultsbatch') {

      return dplJsonOut_(dplMarkCarolResultsBatch(body.entries || body.results || []));

    }

    if (action === 'markresult' || action === 'markgreen') {

      return dplJsonOut_(dplMarkCarolResult(
        body.stockId || body.sid || '',
        body.status || 'ok',
        body.message || '',
        body.rows || [],
        body.targetDate || body.dateStr || ''
      ));

    }

    return dplJsonOut_({ success: false, message: 'Unbekannte Aktion' });

  } catch (err2) {

    return dplJsonOut_({ success: false, message: String(err2.message || err2) });

  }

}

function dplJsonOut_(obj) {

  return ContentService.createTextOutput(JSON.stringify(obj || {}))
    .setMimeType(ContentService.MimeType.JSON);

}

function dplIsGreenHex_(hex) {

  var h = String(hex || '').trim().toLowerCase();

  return h === '#6aa84f' || h === '#34a853' || h === '#56d364' || h === '#b6fcb6' || h === '#00ff66' || h === '#93c47d';

}

var DPL_CF_UNBLOCKED_KEY = 'DPL_CF_COL_F_UNBLOCKED_V2';

function dplEnsureColFUnblockedFromConditionalFormat_(sh) {

  if (!sh) return false;

  try {

    var cache = CacheService.getScriptCache();

    if (cache.get(DPL_CF_UNBLOCKED_KEY) === '1') return false;

    var rules = sh.getConditionalFormatRules();

    if (!rules || !rules.length) {

      cache.put(DPL_CF_UNBLOCKED_KEY, '1', 21600);

      return false;

    }

    var changed = false;

    var newRules = [];

    for (var i = 0; i < rules.length; i++) {

      var rule = rules[i];

      var ranges = rule.getRanges();

      var newRanges = [];

      var ruleChanged = false;

      for (var r = 0; r < ranges.length; r++) {

        var rng = ranges[r];

        var startCol = rng.getColumn();

        var endCol = rng.getLastColumn();

        var startRow = rng.getRow();

        var numRows = rng.getNumRows();

        if (startCol <= 6 && endCol >= 6 && !(startCol === 6 && endCol === 6)) {

          ruleChanged = true;

          changed = true;

          if (startCol <= 5) {

            newRanges.push(sh.getRange(startRow, startCol, numRows, 5 - startCol + 1));

          }

          if (endCol >= 7) {

            newRanges.push(sh.getRange(startRow, 7, numRows, endCol - 7 + 1));

          }

        } else {

          newRanges.push(rng);

        }

      }

      if (ruleChanged) {

        if (newRanges.length > 0) {

          newRules.push(rule.copy().setRanges(newRanges).build());

        }

      } else {

        newRules.push(rule);

      }

    }

    if (changed) {

      sh.setConditionalFormatRules(newRules);

    }

    cache.put(DPL_CF_UNBLOCKED_KEY, '1', 21600);

    return changed;

  } catch (err) {

    console.error('dplEnsureColFUnblockedFromConditionalFormat_: ' + err);

    return false;

  }

}

function dplParseStockIdList_(rawInput) {

  var list = [];

  var seen = {};

  if (Array.isArray(rawInput)) {

    for (var i = 0; i < rawInput.length; i++) {

      var s = dplNormalizeStockId(rawInput[i]);

      if (dplLooksLikeStockId(s) && !seen[s]) {

        seen[s] = true;

        list.push(s);

      }

    }

    return list;

  }

  var text = String(rawInput == null ? '' : rawInput).toUpperCase();

  var matches = text.match(/\b[A-Z]{2}\d{4,8}\b/g) || [];

  for (var m = 0; m < matches.length; m++) {

    var sid = dplNormalizeStockId(matches[m]);

    if (dplLooksLikeStockId(sid) && !seen[sid]) {

      seen[sid] = true;

      list.push(sid);

    }

  }

  return list;

}

function dplExtractUrlFromCellParts_(val, formula, richUrl) {

  if (richUrl && /^https?:\/\//i.test(String(richUrl).trim())) {

    return String(richUrl).trim();

  }

  var f = String(formula || '').trim();

  if (f) {

    var m = f.match(/HYPERLINK\s*\(\s*"([^"]+)"/i) || f.match(/HYPERLINK\s*\(\s*'([^']+)'/i);

    if (m && m[1]) return String(m[1]).trim();

  }

  var v = String(val || '').trim();

  if (/^https?:\/\//i.test(v)) return v;

  return '';

}

function dplFindLastStockRow_(sh) {

  var sheetLast = sh.getLastRow();

  if (sheetLast < 2) return 0;

  var cache = CacheService.getScriptCache();

  var hintStr = '';

  try {

    hintStr = cache.get(DPL_LAST_ROW_CACHE_KEY) || '';

  } catch (e0) {}

  var hint = parseInt(hintStr, 10);

  if (hint >= 2 && hint <= sheetLast) {

    var winStart = Math.max(2, hint - 50);

    var winEnd = Math.min(sheetLast, hint + 400);

    var winVals = sh.getRange(winStart, 5, winEnd - winStart + 1, 1).getValues();

    var foundInWin = 0;

    for (var w = winVals.length - 1; w >= 0; w--) {

      var wv = winVals[w][0];

      if (wv !== '' && wv !== null && dplLooksLikeStockId(wv)) {

        foundInWin = winStart + w;

        break;

      }

    }

    if (foundInWin > 0) {

      while (foundInWin >= winEnd - 5 && winEnd < sheetLast) {

        var nextStart = winEnd + 1;

        var nextEnd = Math.min(sheetLast, nextStart + 400);

        var nextVals = sh.getRange(nextStart, 5, nextEnd - nextStart + 1, 1).getValues();

        var foundNext = 0;

        for (var nw = nextVals.length - 1; nw >= 0; nw--) {

          var nwv = nextVals[nw][0];

          if (nwv !== '' && nwv !== null && dplLooksLikeStockId(nwv)) {

            foundNext = nextStart + nw;

            break;

          }

        }

        winEnd = nextEnd;

        if (foundNext > 0) {

          foundInWin = foundNext;

        } else {

          break;

        }

      }

      try {

        cache.put(DPL_LAST_ROW_CACHE_KEY, String(foundInWin), 600);

      } catch (e1) {}

      return foundInWin;

    }

  }

  var tailSize = Math.min(sheetLast - 1, 450);

  var tailStart = sheetLast - tailSize + 1;

  var tailColE = sh.getRange(tailStart, 5, tailSize, 1).getValues();

  for (var t = tailColE.length - 1; t >= 0; t--) {

    var tv = tailColE[t][0];

    if (tv !== '' && tv !== null && dplLooksLikeStockId(tv)) {

      var resTail = tailStart + t;

      try {

        cache.put(DPL_LAST_ROW_CACHE_KEY, String(resTail), 600);

      } catch (e2) {}

      return resTail;

    }

  }

  var cursorEnd = tailStart - 1;

  var chunkSize = 2500;

  while (cursorEnd >= 2) {

    var cursorStart = Math.max(2, cursorEnd - chunkSize + 1);

    var colE = sh.getRange(cursorStart, 5, cursorEnd - cursorStart + 1, 1).getValues();

    for (var i = colE.length - 1; i >= 0; i--) {

      var v = colE[i][0];

      if (v !== '' && v !== null && dplLooksLikeStockId(v)) {

        var resChunk = cursorStart + i;

        try {

          cache.put(DPL_LAST_ROW_CACHE_KEY, String(resChunk), 600);

        } catch (e3) {}

        return resChunk;

      }

    }

    cursorEnd = cursorStart - 1;

  }

  return 0;

}

function dplScanRecentTageslisteRows_(sh, windowRows) {

  var lastStockRow = dplFindLastStockRow_(sh);

  if (lastStockRow < 2) {

    return { rows: [], activeDates: [], todayDateStr: '' };

  }

  var count = Math.min(lastStockRow - 1, windowRows || 220);

  var startRow = Math.max(2, lastStockRow - count + 1);

  var numRows = lastStockRow - startRow + 1;

  var values = sh.getRange(startRow, 1, numRows, 7).getValues();

  var formulasF = sh.getRange(startRow, 6, numRows, 1).getFormulas();

  var bgsF = sh.getRange(startRow, 6, numRows, 1).getBackgrounds();

  var carryDate = '';

  var parsedRows = [];

  var datesOrder = [];

  var dateSeen = {};

  for (var i = 0; i < values.length; i++) {

    var rowNum = startRow + i;

    var rawDateStr = dplFormatDateCell_(values[i][0]);

    if (rawDateStr) {

      carryDate = rawDateStr;

    }

    var isNbRow = String(values[i][1] || '').trim().toLowerCase() === 'x';

    var bgCell = bgsF[i] ? String(bgsF[i][0] || '') : '';

    var isGreen = dplIsGreenHex_(bgCell);

    var sid = dplNormalizeStockId(values[i][4]);

    if (!sid || !dplLooksLikeStockId(sid)) continue;

    var rowDate = rawDateStr || carryDate || '';

    var rowDateMs = dplParseDateMs_(rowDate);

    if (rowDate && !dateSeen[rowDate]) {

      dateSeen[rowDate] = true;

      datesOrder.push(rowDate);

    }

    var urlCell = dplExtractUrlFromCellParts_(values[i][5], formulasF[i] ? formulasF[i][0] : '', '');

    var modelCell = String(values[i][6] || '').trim();

    parsedRows.push({
      row: rowNum,
      dateStr: rowDate,
      dateMs: rowDateMs,
      isNb: isNbRow,
      schicht: String(values[i][2] || '').trim(),
      stockId: sid,
      carolUrl: urlCell,
      model: modelCell,
      isGreen: isGreen,
      bgF: bgCell
    });

  }

  var todayMs = dplTodayMidnightMs_();

  var activeDateSet = {};

  var activeDates = [];

  for (var d = 0; d < datesOrder.length; d++) {

    var ds = datesOrder[d];

    var dms = dplParseDateMs_(ds);

    if (dms >= todayMs) {

      activeDateSet[ds] = true;

      activeDates.push(ds);

    }

  }

  if (activeDates.length === 0 && datesOrder.length > 0) {

    var tail = datesOrder.slice(-2);

    for (var t = 0; t < tail.length; t++) {

      activeDateSet[tail[t]] = true;

      activeDates.push(tail[t]);

    }

  }

  for (var r = 0; r < parsedRows.length; r++) {

    var pr = parsedRows[r];

    pr.isCurrentOrNextDay = !!(pr.dateStr && activeDateSet[pr.dateStr]);

  }

  return {
    rows: parsedRows,
    activeDates: activeDates,
    allRecentDates: datesOrder.slice(-6),
    todayDateStr: Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy')
  };

}

function dplReadQueueStore_() {

  try {

    var raw = CacheService.getScriptCache().get(DPL_QUEUE_CACHE_KEY);

    if (raw) return JSON.parse(raw);

  } catch (e1) {}

  try {

    var rawProp = PropertiesService.getScriptProperties().getProperty(DPL_QUEUE_CACHE_KEY);

    if (rawProp) return JSON.parse(rawProp);

  } catch (e2) {}

  return { batchId: '', activeDates: [], items: [] };

}

function dplWriteQueueStore_(qObj) {

  var str = JSON.stringify(qObj || { batchId: '', activeDates: [], items: [] });

  try {

    CacheService.getScriptCache().put(DPL_QUEUE_CACHE_KEY, str, 21600);

  } catch (e1) {}

  try {

    PropertiesService.getScriptProperties().setProperty(DPL_QUEUE_CACHE_KEY, str);

  } catch (e2) {}

}

function dplClearCarolQueue() {

  var empty = { batchId: '', activeDates: [], items: [], updatedAt: Date.now() };

  dplWriteQueueStore_(empty);

  return { success: true, items: [] };

}

function dplPrepareCarolBatch(rawInput) {

  try {

    var stockIds = dplParseStockIdList_(rawInput);

    if (!stockIds.length) {

      return { success: false, message: 'Keine gültigen Stock-IDs erkannt.', items: [] };

    }

    var ss = dplGetTageslisteSpreadsheet_();

    var sh = dplGetTageslisteSheet_(ss);

    if (!sh) {

      return { success: false, message: 'Tab "Tagesliste" nicht gefunden.', items: [] };

    }

    var scan = dplScanRecentTageslisteRows_(sh, 220);

    var parsedRows = scan.rows;

    var bySidActive = {};

    var bySidAny = {};

    for (var i = 0; i < parsedRows.length; i++) {

      var rObj = parsedRows[i];

      var sidCell = rObj.stockId;

      if (!bySidAny[sidCell]) bySidAny[sidCell] = [];

      bySidAny[sidCell].push(rObj);

      if (!rObj.isCurrentOrNextDay) continue;

      if (!bySidActive[sidCell]) {

        bySidActive[sidCell] = [];

      }

      bySidActive[sidCell].push(rObj);

    }

    var map = null;

    var items = [];

    var pendingFillByRow = {};

    var batchId = 'TL_' + Date.now();

    for (var k = 0; k < stockIds.length; k++) {

      var sid = stockIds[k];

      var candidates = bySidActive[sid] || bySidAny[sid] || [];

      var chosenRows = [];

      if (candidates.length > 0) {

        var ungreened = candidates.filter(function(c) { return !c.isGreen; });

        var pool = ungreened.length > 0 ? ungreened : candidates;

        var newestDate = pool[pool.length - 1].dateStr;

        for (var cIdx = 0; cIdx < pool.length; cIdx++) {

          if (pool[cIdx].dateStr === newestDate) {

            chosenRows.push(pool[cIdx]);

          }

        }

      }

      var rowNumbers = [];

      var sheetCarolUrl = '';

      var sheetModel = '';

      var itemDate = '';

      var allGreen = chosenRows.length > 0;

      for (var cr = 0; cr < chosenRows.length; cr++) {

        var cRow = chosenRows[cr];

        rowNumbers.push(cRow.row);

        if (!itemDate && cRow.dateStr) itemDate = cRow.dateStr;

        if (!sheetCarolUrl && cRow.carolUrl) sheetCarolUrl = cRow.carolUrl;

        if (!sheetModel && cRow.model) sheetModel = cRow.model;

        if (!cRow.isGreen) allGreen = false;

      }

      var mapUrl = '';

      var mapModel = '';

      if (!sheetCarolUrl) {

        if (!map) map = dplReadMap() || {};

        var mapVals = map[sid] || null;

        mapUrl = (mapVals && mapVals[0] && /^https?:\/\//i.test(String(mapVals[0]).trim())) ? String(mapVals[0]).trim() : '';

        mapModel = (mapVals && mapVals[1]) ? String(mapVals[1]).trim() : '';

        if (chosenRows.length > 0 && mapVals && mapVals.length) {

          for (var rIdx = 0; rIdx < chosenRows.length; rIdx++) {

            var fRow = chosenRows[rIdx];

            if (!pendingFillByRow[fRow.row]) {

              pendingFillByRow[fRow.row] = {
                row: fRow.row,
                vals: mapVals,
                isNb: fRow.isNb,
                isGreen: fRow.isGreen,
                bgF: fRow.bgF || ''
              };

            }

          }

          sheetCarolUrl = mapUrl;

          sheetModel = sheetModel || mapModel;

        }

      }

      var finalUrl = sheetCarolUrl || mapUrl || (DPL_CAROL_SEARCH_BASE + encodeURIComponent(sid));

      var finalModel = sheetModel || mapModel || '';

      items.push({
        stockId: sid,
        dateStr: itemDate || '',
        carolUrl: finalUrl,
        model: finalModel,
        rows: rowNumbers,
        row: rowNumbers.length ? rowNumbers[rowNumbers.length - 1] : 0,
        inSheet: rowNumbers.length > 0,
        alreadyGreen: allGreen,
        status: 'pending',
        stepText: 'In Warteschlange'
      });

    }

    var fillRows = Object.keys(pendingFillByRow).map(function(rk) { return pendingFillByRow[rk]; });

    if (fillRows.length > 0) {

      fillRows.sort(function(a, b) { return a.row - b.row; });

      var runStartIdx = 0;

      while (runStartIdx < fillRows.length) {

        var runEndIdx = runStartIdx;

        while (runEndIdx + 1 < fillRows.length && fillRows[runEndIdx + 1].row === fillRows[runEndIdx].row + 1) {

          runEndIdx++;

        }

        var runLen = runEndIdx - runStartIdx + 1;

        var startR = fillRows[runStartIdx].row;

        var outVals = [];

        var outBgs = [];

        for (var rf = runStartIdx; rf <= runEndIdx; rf++) {

          var itemFill = fillRows[rf];

          var padFill = itemFill.vals.slice(0, 8);

          while (padFill.length < 8) padFill.push('');

          outVals.push(padFill);

          var wantF = itemFill.isGreen ? itemFill.bgF : (itemFill.isNb ? DPL_NACHBESTELL_BLUE_COLOR : null);

          outBgs.push([null, wantF]);

        }

        sh.getRange(startR, 6, runLen, 8).setValues(outVals);

        sh.getRange(startR, 5, runLen, 2).setBackgrounds(outBgs);

        runStartIdx = runEndIdx + 1;

      }

    }

    return {
      success: true,
      batchId: batchId,
      activeDates: scan.activeDates,
      items: items
    };

  } catch (err) {

    return {
      success: false,
      message: String(err.message || err),
      items: []
    };

  }

}

function dplResolveTargetRowsFromScan_(scan, sid, wantDate) {

  var matchedRows = {};

  var rowList = [];

  var candidates = [];

  for (var i = 0; i < scan.rows.length; i++) {

    var rEntry = scan.rows[i];

    if (rEntry.stockId !== sid) continue;

    if (!rEntry.isCurrentOrNextDay) continue;

    if (wantDate && rEntry.dateStr !== wantDate) continue;

    candidates.push(rEntry);

  }

  if (candidates.length === 0) {

    for (var fb = 0; fb < scan.rows.length; fb++) {

      if (scan.rows[fb].stockId === sid) {

        candidates.push(scan.rows[fb]);

      }

    }

  }

  if (candidates.length > 0) {

    var ungreen = candidates.filter(function(c) { return !c.isGreen; });

    var usePool = ungreen.length > 0 ? ungreen : candidates;

    var newestDay = usePool[usePool.length - 1].dateStr;

    for (var u = 0; u < usePool.length; u++) {

      if (usePool[u].dateStr === newestDay && !matchedRows[usePool[u].row]) {

        matchedRows[usePool[u].row] = true;

        rowList.push(usePool[u].row);

      }

    }

  }

  return rowList;

}

function dplMarkCarolResult(stockId, status, detailMsg, targetRows, targetDateInput) {

  var batchRes = dplMarkCarolResultsBatch([{
    stockId: stockId,
    status: status,
    message: detailMsg,
    rows: targetRows,
    targetDate: targetDateInput
  }]);

  if (batchRes && batchRes.results && batchRes.results.length) {

    return batchRes.results[0];

  }

  return {
    success: false,
    stockId: stockId,
    message: (batchRes && batchRes.message) || 'Fehler beim Markieren'
  };

}

function dplMarkCarolResultsBatch(entries) {

  try {

    if (!Array.isArray(entries) || entries.length === 0) {

      return { success: true, results: [] };

    }

    var results = [];

    var actionable = [];

    var needsSheet = false;

    for (var i = 0; i < entries.length; i++) {

      var ent = entries[i] || {};

      var sid = dplNormalizeStockId(ent.stockId || ent.sid || '');

      if (!sid) {

        results.push({ success: false, stockId: '', message: 'Keine Stock-ID' });

        continue;

      }

      var mode = String(ent.status || 'ok').toLowerCase();

      var isKeep = mode === 'keep' || mode === 'skip';

      var isOk = mode === 'ok' || mode === 'done';

      var msg = String(ent.message || ent.detailMsg || '');

      if (isKeep) {

        results.push({
          success: true,
          stockId: sid,
          status: 'keep',
          updatedRows: [],
          message: msg
        });

        continue;

      }

      var matchedRows = {};

      var rowList = [];

      var rawRows = ent.rows;

      if (Array.isArray(rawRows) && rawRows.length > 0) {

        for (var t = 0; t < rawRows.length; t++) {

          var tr = parseInt(rawRows[t], 10);

          if (tr >= 2 && !matchedRows[tr]) {

            matchedRows[tr] = true;

            rowList.push(tr);

          }

        }

      }

      var resObj = {
        success: true,
        stockId: sid,
        dateStr: dplFormatDateCell_(ent.targetDate || ent.dateStr || ''),
        status: isOk ? 'done' : 'error',
        updatedRows: rowList,
        message: msg
      };

      results.push(resObj);

      actionable.push({
        sid: sid,
        isOk: isOk,
        wantDate: resObj.dateStr,
        rowList: rowList,
        resObj: resObj
      });

      needsSheet = true;

    }

    if (!needsSheet) {

      return { success: true, results: results };

    }

    var ss = dplGetTageslisteSpreadsheet_();

    var sh = dplGetTageslisteSheet_(ss);

    if (!sh) {

      return { success: false, message: 'Tab "Tagesliste" nicht gefunden', results: [] };

    }

    var scan = null;

    var greenSeen = {};

    var greenA1 = [];

    var errorRows = [];

    var errSeen = {};

    for (var a = 0; a < actionable.length; a++) {

      var act = actionable[a];

      if (act.rowList.length === 0) {

        if (!scan) scan = dplScanRecentTageslisteRows_(sh, 800);

        act.rowList = dplResolveTargetRowsFromScan_(scan, act.sid, act.wantDate);

        act.resObj.updatedRows = act.rowList;

      }

      for (var r = 0; r < act.rowList.length; r++) {

        var rn = act.rowList[r];

        if (act.isOk) {

          if (!greenSeen[rn]) {

            greenSeen[rn] = true;

            greenA1.push('F' + rn);

          }

        } else if (!errSeen[rn]) {

          errSeen[rn] = true;

          errorRows.push(rn);

        }

      }

    }

    if (greenA1.length > 0 || errorRows.length > 0) {

      dplEnsureColFUnblockedFromConditionalFormat_(sh);

    }

    if (greenA1.length > 0) {

      sh.getRangeList(greenA1).setBackground(DPL_CAROL_GREEN_COLOR);

    }

    for (var eIdx = 0; eIdx < errorRows.length; eIdx++) {

      var er = errorRows[eIdx];

      var curBg = String(sh.getRange(er, 6).getBackground() || '');

      if (dplIsGreenHex_(curBg)) continue;

      var hasX = String(sh.getRange(er, 2).getValue() || '').trim().toLowerCase() === 'x';

      sh.getRange(er, 6).setBackground(hasX ? DPL_NACHBESTELL_BLUE_COLOR : null);

    }

    return { success: true, results: results };

  } catch (err) {

    return {
      success: false,
      message: String(err.message || err),
      results: []
    };

  }

}

function dplGetRecentUnmarkedFromSheet() {

  try {

    var ss = dplGetTageslisteSpreadsheet_();

    var sh = dplGetTageslisteSheet_(ss);

    if (!sh) return { success: false, message: 'Tab "Tagesliste" nicht gefunden', stockIds: [], items: [], activeDates: [] };

    var scan = dplScanRecentTageslisteRows_(sh, 800);

    var dayItems = [];

    var seen = {};

    var stockIds = [];

    for (var i = 0; i < scan.rows.length; i++) {

      var rObj = scan.rows[i];

      if (!rObj.isCurrentOrNextDay) continue;

      if (rObj.isGreen) continue;

      dayItems.push(rObj);

      if (!seen[rObj.stockId]) {

        seen[rObj.stockId] = true;

        stockIds.push(rObj.stockId);

      }

    }

    return {
      success: true,
      activeDates: scan.activeDates,
      stockIds: stockIds,
      items: dayItems
    };

  } catch (err) {

    return {
      success: false,
      message: String(err.message || err),
      stockIds: [],
      items: [],
      activeDates: []
    };

  }

}

function dplGetQueueState() {

  try {

    var parsed = dplReadQueueStore_();

    var items = (parsed && Array.isArray(parsed.items)) ? parsed.items : [];

    var pendingItems = items.filter(function(it) {
      return it && (it.status === 'pending' || it.status === 'running');
    });

    var bridgeStatus = null;

    try {

      var rawHb = CacheService.getScriptCache().get(DPL_BRIDGE_STATUS_KEY);

      if (rawHb) bridgeStatus = JSON.parse(rawHb);

    } catch (eHb) {}

    return {
      success: true,
      batchId: (parsed && parsed.batchId) || '',
      activeDates: (parsed && parsed.activeDates) || [],
      createdAt: (parsed && parsed.createdAt) || 0,
      updatedAt: (parsed && parsed.updatedAt) || 0,
      items: items,
      pendingCount: pendingItems.length,
      nextItem: pendingItems.length ? pendingItems[0] : null,
      bridgeStatus: bridgeStatus
    };

  } catch (err) {

    return { success: false, message: String(err.message || err), items: [], pendingCount: 0, nextItem: null };

  }

}

function onOpen() {

  SpreadsheetApp.getUi().createMenu('Daily Planning')
    .addItem('🚀 Carol Herausgegeben HUD öffnen', 'dplOpenCarolHud')
    .addItem('📌 Carol HUD als Seitenleiste', 'dplOpenCarolSidebar')
    .addSeparator()
    .addItem('Ab dieser Zeile nach unten verarbeiten', 'dplProcessDownFromSelection')
    .addToUi();

}

function dplIsDuplicateEdit_(row, col, numRows, numCols, val) {

  try {

    var cache = CacheService.getScriptCache();

    var vPart = val === undefined || val === null ? '' : String(val).trim().slice(0, 40);

    var key = 'DPL_ED_' + row + '_' + col + '_' + numRows + '_' + numCols + '_' + vPart;

    var lock = LockService.getDocumentLock();

    var locked = lock ? lock.tryLock(250) : false;

    try {

      if (cache.get(key) === '1') return true;

      cache.put(key, '1', 2);

      return false;

    } finally {

      if (locked) lock.releaseLock();

    }

  } catch (err) {

    return false;

  }

}

function dplCleanupLegacyEditTriggers_(e) {

  try {

    if (!e || e.authMode !== ScriptApp.AuthMode.FULL) return;

    var triggers = ScriptApp.getProjectTriggers();

    for (var i = 0; i < triggers.length; i++) {

      var fn = triggers[i].getHandlerFunction();

      if (fn === 'onEdit' || fn === 'dplOnEdit') {

        ScriptApp.deleteTrigger(triggers[i]);

      }

    }

  } catch (err) {}

}

function dplEditHandlerV2(e) {

  if (!e || !e.range) return;

  var row = e.range.getRow();

  if (row < 2) return;

  var col = e.range.getColumn();

  var numCols = e.range.getNumColumns ? e.range.getNumColumns() : 1;

  var endCol = col + numCols - 1;

  var touchesColB = col <= 2 && endCol >= 2;

  var touchesColE = col <= 5 && endCol >= 5;

  if (!touchesColB && !touchesColE) return;

  var sheet = e.range.getSheet();

  if (sheet.getName() !== DPL_TAGESLISTE_SHEET) return;

  var numRows = e.range.getNumRows ? e.range.getNumRows() : 1;

  if (dplIsDuplicateEdit_(row, col, numRows, numCols, e.value)) return;

  if (touchesColB) {

    var bVals = sheet.getRange(row, 2, numRows, 1).getValues();

    var fBgs = sheet.getRange(row, 6, numRows, 1).getBackgrounds();

    var bgChanged = false;

    for (var rOff = 0; rOff < numRows; rOff++) {

      var bVal = String(bVals[rOff][0] || '').trim().toLowerCase();

      var curFBg = String(fBgs[rOff][0] || '').toLowerCase();

      if (bVal === 'x' && !dplIsGreenHex_(curFBg)) {

        if (curFBg !== DPL_NACHBESTELL_BLUE_COLOR) {

          fBgs[rOff][0] = DPL_NACHBESTELL_BLUE_COLOR;

          bgChanged = true;

        }

      } else if (bVal !== 'x' && curFBg === DPL_NACHBESTELL_BLUE_COLOR) {

        fBgs[rOff][0] = null;

        bgChanged = true;

      }

    }

    if (bgChanged) {

      dplEnsureColFUnblockedFromConditionalFormat_(sheet);

      sheet.getRange(row, 6, numRows, 1).setBackgrounds(fBgs);

    }

  }

  if (!touchesColE) return;

  if (numRows > 1) {

    dplProcessDownward(e.source, DPL_TAGESLISTE_SHEET, row);

    return;

  }

  dplProcessSingleRow(e.source, DPL_TAGESLISTE_SHEET, row);

}

function onEdit(e) {

  dplCleanupLegacyEditTriggers_(e);

}

function dplOnEdit(e) {

  dplCleanupLegacyEditTriggers_(e);

}

function dplInstallTrigger() {

  var ss = dplGetTageslisteSpreadsheet_();

  var triggers = ScriptApp.getProjectTriggers();

  var i;

  for (i = 0; i < triggers.length; i++) {

    var fn = triggers[i].getHandlerFunction();

    if (fn === 'dplOnEdit' || fn === 'dplRefreshCache' || fn === 'onEdit' || fn === 'dplEditHandlerV2' || fn === 'dplDailyArchiveCleanup') {

      ScriptApp.deleteTrigger(triggers[i]);

    }

  }

  ScriptApp.newTrigger('dplEditHandlerV2')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ScriptApp.newTrigger('dplRefreshCache')
    .timeBased()
    .everyMinutes(DPL_REFRESH_MINUTES)
    .create();

  ScriptApp.newTrigger('dplDailyArchiveCleanup')
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .inTimezone('Europe/Berlin')
    .create();

  dplRefreshCache();

}

function dplFreezeHeavyFormulasOnSheet_(sh, heavyRe, hyperlinkRe) {

  var frozen = 0;

  var lastR = sh.getLastRow();

  var lastC = sh.getLastColumn();

  if (lastR < 1 || lastC < 1) return 0;

  var step = 4000;

  for (var r0 = 1; r0 <= lastR; r0 += step) {

    var take = Math.min(step, lastR - r0 + 1);

    var fGrid = sh.getRange(r0, 1, take, lastC).getFormulas();

    var dirtyCols = {};

    var hasDirty = false;

    var r;

    var c;

    for (r = 0; r < fGrid.length; r++) {

      var fRow = fGrid[r];

      for (c = 0; c < fRow.length; c++) {

        var fStr = fRow[c];

        if (fStr && !hyperlinkRe.test(fStr) && heavyRe.test(fStr)) {

          dirtyCols[c] = true;

          hasDirty = true;

        }

      }

    }

    if (!hasDirty) continue;

    var vGrid = sh.getRange(r0, 1, take, lastC).getValues();

    var colKeys = Object.keys(dirtyCols);

    for (var ck = 0; ck < colKeys.length; ck++) {

      var colIdx = parseInt(colKeys[ck], 10);

      var colOut = [];

      for (r = 0; r < fGrid.length; r++) {

        var cellF = fGrid[r][colIdx];

        if (cellF && !hyperlinkRe.test(cellF) && heavyRe.test(cellF)) {

          colOut.push([vGrid[r][colIdx]]);

          frozen++;

        } else if (cellF) {

          colOut.push([cellF]);

        } else {

          colOut.push([vGrid[r][colIdx]]);

        }

      }

      sh.getRange(r0, colIdx + 1, take, 1).setValues(colOut);

    }

  }

  return frozen;

}

function dplFreezeResolvedColCLinks_(sh) {

  var lastR = sh.getLastRow();

  if (lastR < 2) return 0;

  var rng = sh.getRange(2, 3, lastR - 1, 1);

  var formulas = rng.getFormulas();

  var values = rng.getValues();

  var frozen = 0;

  var out = [];

  for (var r = 0; r < formulas.length; r++) {

    var f = formulas[r][0];

    var v = values[r][0];

    if (f && /\bVLOOKUP\s*\(/i.test(f) && /^https?:\/\//i.test(String(v == null ? '' : v).trim())) {

      out.push([String(v).trim()]);

      frozen++;

    } else if (f) {

      out.push([f]);

    } else {

      out.push([v]);

    }

  }

  if (frozen > 0) {

    rng.setValues(out);

  }

  return frozen;

}

function dplFreezeStampedNowColJ_(sh) {

  var lastR = sh.getLastRow();

  if (lastR < 2) return 0;

  var frozen = 0;

  var step = 5000;

  for (var r0 = 2; r0 <= lastR; r0 += step) {

    var take = Math.min(step, lastR - r0 + 1);

    var rng = sh.getRange(r0, 10, take, 1);

    var formulas = rng.getFormulas();

    var hasNow = false;

    var r;

    for (r = 0; r < formulas.length; r++) {

      if (formulas[r][0] && /\bNOW\s*\(/i.test(formulas[r][0])) {

        hasNow = true;

        break;

      }

    }

    if (!hasNow) continue;

    var values = rng.getValues();

    var chunkFrozen = 0;

    var out = [];

    for (r = 0; r < formulas.length; r++) {

      var f = formulas[r][0];

      var v = values[r][0];

      var isStamped = false;

      if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]') {

        isStamped = !isNaN(v.getTime());

      } else if (typeof v === 'number' && !isNaN(v) && v > 0) {

        isStamped = true;

      } else if (typeof v === 'string') {

        var vs = v.trim();

        isStamped = !!vs && vs.charAt(0) !== '#';

      }

      if (f && /\bNOW\s*\(/i.test(f) && isStamped) {

        out.push([v]);

        chunkFrozen++;

      } else if (f) {

        out.push([f]);

      } else {

        out.push([v]);

      }

    }

    if (chunkFrozen > 0) {

      rng.setValues(out);

      frozen += chunkFrozen;

    }

  }

  return frozen;

}

function dplFixTageslisteBrokenCf_(ss) {

  var sh = dplGetTageslisteSheet_(ss);

  if (!sh) return 0;

  var rules = sh.getConditionalFormatRules();

  if (!rules || !rules.length) return 0;

  var fixed = 0;

  var nextRules = [];

  for (var i = 0; i < rules.length; i++) {

    var rule = rules[i];

    var bc = rule.getBooleanCondition();

    if (bc && String(bc.getCriteriaType()) === 'CUSTOM_FORMULA') {

      var vals = bc.getCriteriaValues();

      var f = vals && vals.length ? String(vals[0] || '') : '';

      var m = f.match(/^=\s*N(\d+)\s*:\s*N\d+\s*=\s*TRUE\s*$/i);

      if (m) {

        nextRules.push(rule.copy().whenFormulaSatisfied('=N' + m[1] + '=TRUE').build());

        fixed++;

        continue;

      }

    }

    nextRules.push(rule);

  }

  if (fixed > 0) {

    sh.setConditionalFormatRules(nextRules);

  }

  return fixed;

}

function dplDailyArchiveCleanup() {

  var tStart = Date.now();

  var ss = dplGetTageslisteSpreadsheet_();

  var heavyRe = /\b(IMPORTRANGE|IMPORTXML|IMPORTHTML|IMPORTDATA|GOOGLEFINANCE|INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|QUERY|FILTER|COUNTIFS|COUNTIF|VLOOKUP|HLOOKUP|XLOOKUP|SUMIFS|SUMIF|ARRAYFORMULA|INDEX|MATCH)\s*\(/i;

  var hyperlinkRe = /^=\s*HYPERLINK\s*\(/i;

  var totalCfCleared = 0;

  var totalFrozen = 0;

  var t;

  for (t = 0; t < DPL_ARCHIVE_TABS.length; t++) {

    var tabName = DPL_ARCHIVE_TABS[t];

    var tTab = Date.now();

    try {

      var sh = ss.getSheetByName(tabName);

      if (!sh) continue;

      var cfCleared = 0;

      try {

        var rules = sh.getConditionalFormatRules();

        cfCleared = rules ? rules.length : 0;

        if (cfCleared > 0) {

          sh.clearConditionalFormatRules();

        }

      } catch (eCf) {}

      totalCfCleared += cfCleared;

      var frozen = dplFreezeHeavyFormulasOnSheet_(sh, heavyRe, hyperlinkRe);

      totalFrozen += frozen;

      console.log('ARCHIVE CLEAN [' + tabName + '] cfCleared=' + cfCleared + ' formulasFrozen=' + frozen + ' (' + (Date.now() - tTab) + 'ms)');

    } catch (err) {

      console.error('ARCHIVE CLEAN ERR [' + tabName + ']: ' + err);

    }

  }

  for (t = 0; t < DPL_RETIRED_FORMULA_TABS.length; t++) {

    var retName = DPL_RETIRED_FORMULA_TABS[t];

    var tRet = Date.now();

    try {

      var shRet = ss.getSheetByName(retName);

      if (!shRet) continue;

      var retFrozen = dplFreezeHeavyFormulasOnSheet_(shRet, heavyRe, hyperlinkRe);

      totalFrozen += retFrozen;

      console.log('RETIRED CLEAN [' + retName + '] formulasFrozen=' + retFrozen + ' (' + (Date.now() - tRet) + 'ms)');

    } catch (errRet) {

      console.error('RETIRED CLEAN ERR [' + retName + ']: ' + errRet);

    }

  }

  try {

    var shClaim = ss.getSheetByName('Claim Repair');

    if (shClaim) {

      var tCl = Date.now();

      var clFrozen = dplFreezeResolvedColCLinks_(shClaim);

      totalFrozen += clFrozen;

      console.log('RESOLVED LINKS CLEAN [Claim Repair] formulasFrozen=' + clFrozen + ' (' + (Date.now() - tCl) + 'ms)');

    }

  } catch (errCl) {

    console.error('CLAIM CLEAN ERR: ' + errCl);

  }

  try {

    var shTrack = ss.getSheetByName('Stock ID extern Tracking');

    if (shTrack) {

      var tTr = Date.now();

      var trFrozen = dplFreezeStampedNowColJ_(shTrack);

      totalFrozen += trFrozen;

      console.log('STAMPED NOW CLEAN [Stock ID extern Tracking] formulasFrozen=' + trFrozen + ' (' + (Date.now() - tTr) + 'ms)');

    }

  } catch (errTr) {

    console.error('TRACK CLEAN ERR: ' + errTr);

  }

  try {

    var cfFixed = dplFixTageslisteBrokenCf_(ss);

    if (cfFixed > 0) {

      console.log('TAGESLISTE CF FIXED: ' + cfFixed + ' rule(s)');

    }

  } catch (errCfFix) {

    console.error('TAGESLISTE CF FIX ERR: ' + errCfFix);

  }

  console.log('ARCHIVE CLEAN DONE totalCfCleared=' + totalCfCleared + ' totalFormulasFrozen=' + totalFrozen + ' (' + (Date.now() - tStart) + 'ms)');

}

function dplCleanArchiveCF() {

  dplDailyArchiveCleanup();

}

function dplAuditSheet() {

  var tStart = Date.now();

  var ss = dplGetTageslisteSpreadsheet_();

  console.log('AUDIT FILE: ' + ss.getName() + ' (' + ss.getId() + ')');

  try {

    console.log('AUDIT RECALC: ' + String(ss.getRecalculationInterval()) + ' | iterative=' + ss.isIterativeCalculationEnabled());

  } catch (eRec) {

    console.log('AUDIT RECALC ERR: ' + eRec);

  }

  var sheets = ss.getSheets();

  var totalCells = 0;

  var sIdx;

  console.log('AUDIT TABS COUNT: ' + sheets.length);

  for (sIdx = 0; sIdx < sheets.length; sIdx++) {

    var sh = sheets[sIdx];

    var maxR = sh.getMaxRows();

    var maxC = sh.getMaxColumns();

    var lastR = sh.getLastRow();

    var lastC = sh.getLastColumn();

    var cells = maxR * maxC;

    totalCells += cells;

    console.log('TAB #' + (sIdx + 1) + ' [' + sh.getName() + '] hidden=' + sh.isSheetHidden() + ' max=' + maxR + 'x' + maxC + ' (' + cells + ' cells) last=' + lastR + 'x' + lastC);

  }

  console.log('AUDIT TOTAL ALLOCATED CELLS: ' + totalCells + ' (' + (Date.now() - tStart) + 'ms)');

  for (sIdx = 0; sIdx < sheets.length; sIdx++) {

    var shCf = sheets[sIdx];

    var tCf = Date.now();

    var rules = [];

    try { rules = shCf.getConditionalFormatRules(); } catch (eCf) { console.log('CF ERR [' + shCf.getName() + ']: ' + eCf); }

    var cfCount = rules ? rules.length : 0;

    if (cfCount > 0) {

      console.log('CF [' + shCf.getName() + '] count=' + cfCount + ' (' + (Date.now() - tCf) + 'ms)');

      var limit = Math.min(cfCount, 10);

      for (var ri = 0; ri < limit; ri++) {

        var rule = rules[ri];

        var bc = rule.getBooleanCondition();

        var rngStr = rule.getRanges().map(function(rg) { return rg.getA1Notation(); }).join(',');

        if (bc) {

          var cType = String(bc.getCriteriaType());

          var cVals = bc.getCriteriaValues();

          var valStr = cVals && cVals.length ? String(cVals[0]) : '';

          console.log('  CF #' + (ri + 1) + ' ' + cType + ' [' + rngStr + '] => ' + valStr);

        }

      }

    }

  }

  var heavyRe = /\b(IMPORTRANGE|IMPORTXML|IMPORTHTML|IMPORTDATA|GOOGLEFINANCE|INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|QUERY|FILTER|COUNTIFS|COUNTIF|VLOOKUP|HLOOKUP|XLOOKUP|SUMIFS|SUMIF|ARRAYFORMULA|INDEX|MATCH)\s*\(/gi;

  for (sIdx = 0; sIdx < sheets.length; sIdx++) {

    if (Date.now() - tStart > 150000) {

      console.log('AUDIT TIME BUDGET REACHED at tab #' + (sIdx + 1));

      break;

    }

    var shF = sheets[sIdx];

    var lR = shF.getLastRow();

    var lC = shF.getLastColumn();

    if (lR < 1 || lC < 1) continue;

    var tTab = Date.now();

    var formulaCells = 0;

    var fnCounts = {};

    var samples = [];

    var sampleSeen = {};

    try {

      var step = 5000;

      for (var r0 = 1; r0 <= lR; r0 += step) {

        var take = Math.min(step, lR - r0 + 1);

        var fGrid = shF.getRange(r0, 1, take, lC).getFormulas();

        for (var r = 0; r < fGrid.length; r++) {

          var fRow = fGrid[r];

          for (var c = 0; c < fRow.length; c++) {

            var fStr = fRow[c];

            if (!fStr) continue;

            formulaCells++;

            heavyRe.lastIndex = 0;

            var m;

            var hitHeavy = false;

            while ((m = heavyRe.exec(fStr)) !== null) {

              var fnName = String(m[1]).toUpperCase();

              fnCounts[fnName] = (fnCounts[fnName] || 0) + 1;

              hitHeavy = true;

            }

            if (hitHeavy && samples.length < 6) {

              var normF = fStr.replace(/\d+/g, 'N').slice(0, 120);

              if (!sampleSeen[normF]) {

                sampleSeen[normF] = true;

                samples.push('R' + (r0 + r) + 'C' + (c + 1) + ': ' + fStr.slice(0, 160));

              }

            }

          }

        }

      }

      if (formulaCells > 0) {

        console.log('FORMULAS [' + shF.getName() + '] cells=' + formulaCells + ' scan=' + (Date.now() - tTab) + 'ms funcs=' + JSON.stringify(fnCounts));

        for (var si = 0; si < samples.length; si++) {

          console.log('  SAMPLE ' + samples[si]);

        }

      }

    } catch (eScan) {

      console.log('FORMULAS [' + shF.getName() + '] ERR: ' + eScan);

    }

  }

  console.log('AUDIT COMPLETE total=' + (Date.now() - tStart) + 'ms');

}
