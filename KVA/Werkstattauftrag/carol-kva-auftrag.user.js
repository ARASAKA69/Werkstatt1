// ==UserScript==
// @name         Carol KVA Werkstattauftrag Automation
// @namespace    arasaka-kva
// @version      1.8.1
// @description  In-Carol KVA HUD: Vollautomatischer 1:1 Carol Abgleich
// @match        *://carol.autohero.com/*
// @grant        GM_xmlhttpRequest
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        unsafeWindow
// @connect      script.google.com
// @connect      script.googleusercontent.com
// @run-at       document-start
// ==/UserScript==

(function () {
  'use strict';

  var VER = '1.8.1';
  if (window.__kvaCarolHudVer) return;
  window.__kvaCarolHudVer = VER;

  var DEFAULT_WEB_APP_URL = '';
  var BRIDGE_SECRET = 'ARASAKA69';
  var STORE_URL_KEY = 'kva_wa_webapp_url_v1';
  var STORE_ORDERER_KEY = 'kva_wa_orderer_v1';
  var STORE_SHEET_KEY = 'kva_wa_sheet_id_v1';
  var STORE_SHEET_NAME_KEY = 'kva_wa_sheet_name_v1';
  var STORE_RUN_LOG_KEY = 'kva_wa_run_log_v1';
  var STORE_META_KEY = 'kva_wa_meta_cache_v3';
  var STORE_CATALOG_KEY = 'kva_wa_carol_codes_v1';
  var STORE_LABELS_KEY = 'kva_wa_carol_labels_v1';
  var STORE_TEAM_KEY = 'kva_wa_carol_team_v1';
  var STORE_AUTO_PARTS_KEY = 'kva_wa_auto_parts_sid';

  var FALLBACK_META = {
    workItems: [
      { row: 11, label: 'Inspektion' },
      { row: 12, label: 'Motorölwechsel inkl. Filterersatz' },
      { row: 14, label: 'passendenes Motorenöl' },
      { row: 15, label: 'Bremsflüssigkeit wechseln' },
      { row: 16, label: 'Innenraum Filter ersetzen' },
      { row: 17, label: 'Luftfilter (Motor) ersetzen' },
      { row: 18, label: 'Luftfilter Hochvoltbatterie ersetzen' },
      { row: 19, label: 'Kraftstofffilter ersetzen' },
      { row: 20, label: 'Zündkerzenwechsel' },
      { row: 21, label: 'Schlüsselbatterie ersetzen' },
      { row: 22, label: 'Getriebeöl ersetzen' },
      { row: 23, label: 'Haldex Öl ersetzen' },
      { row: 24, label: 'Differnzialölwechsel' },
      { row: 25, label: 'Schiebe-/Panoramadach warten' },
      { row: 26, label: 'Keilriemen ersetzen' },
      { row: 27, label: 'Kühlflüssigkeitswechsel' },
      { row: 28, label: 'Zahnriemen ersetzen' }
    ],
    oils: [
      { row: 29, label: '7000 AV 0W-20', nr: '1' },
      { row: 30, label: '7000 VO 0W-20', nr: '2' },
      { row: 31, label: '7000 CP 0W-30', nr: '3' },
      { row: 32, label: '7000 FJ 0W-30', nr: '4' },
      { row: 33, label: '7000 LL 0W-30', nr: '5' },
      { row: 34, label: '5000 FR 5W-20', nr: '6' },
      { row: 35, label: '5000 AV 5W-30', nr: '7' },
      { row: 36, label: '5000 XS 5W-30', nr: '8' },
      { row: 37, label: '5000 CP 5W-30', nr: '9' },
      { row: 38, label: '5000 DM 5W-30', nr: '10' },
      { row: 39, label: '3000 FR 5W-30', nr: '11' },
      { row: 40, label: '3000 E 5W-40', nr: '12' },
      { row: 41, label: 'Öl wird mitgeliefert', nr: '' }
    ],
    dItems: [
      { row: 2, label: 'Batterie laden und prüfen' },
      { row: 3, label: 'Batterie ersetzen' },
      { row: 4, label: 'Radsatz-Wechsel' },
      { row: 5, label: 'Reifen vorne rechts erneuern' },
      { row: 6, label: 'Reifen vorne links erneuern' },
      { row: 7, label: 'Reifen hinten rechts erneuern' },
      { row: 8, label: 'Reifen hinten links erneuern' },
      { row: 9, label: 'Bremsscheiben und -beläge vorne ersetzen' },
      { row: 10, label: 'Bremsscheiben und -beläge hinten ersetzen' },
      { row: 11, label: 'Antenne ersetzen' },
      { row: 12, label: 'Ozonbehandlung' },
      { row: 13, label: 'Diagnose' },
      { row: 14, label: 'Ölverlust' },
      { row: 15, label: 'Smart Repair Windschutzscheibe' },
      { row: 16, label: 'Fehlerspeicher löschen' },
      { row: 17, label: 'Scheibenwischer links' },
      { row: 18, label: 'Scheibewischer rechts' },
      { row: 19, label: 'Heckwischer' },
      { row: 20, label: 'Marderschutz entfernen' },
      { row: 21, label: 'Windschutzscheibe ersetzen' },
      { row: 22, label: 'Moterhaubendämpfer' },
      { row: 38, label: 'Differnzialöl Bestellung' },
      { row: 39, label: 'Hinterachsdifferenzial Öl' },
      { row: 40, label: 'Differnzial Öl' },
      { row: 41, label: 'Sperrdifferenzial Öl' }
    ],
    actions: [
      { nr: 1, label: 'ganzes Bauteil lackieren' },
      { nr: 2, label: 'Beilackieren' },
      { nr: 3, label: 'Delle drücken' },
      { nr: 4, label: 'Andere (Spaltmaß einstellen)' },
      { nr: 5, label: 'Andere (Reparatur)' },
      { nr: 6, label: 'Polieren gesamtes Fahrzeug' }
    ],
    parts: [
      { side: 1, row: 2, label: 'A-Säule links' },
      { side: 1, row: 3, label: 'A-Säule rechts' },
      { side: 1, row: 4, label: 'Anhängerkupplung' },
      { side: 1, row: 5, label: 'Antenne' },
      { side: 1, row: 6, label: 'Auspuffrohr' },
      { side: 1, row: 7, label: 'Außenspiegel links' },
      { side: 1, row: 8, label: 'Außenspiegel rechts' },
      { side: 1, row: 9, label: 'Außenspiegelgehäuse links' },
      { side: 1, row: 10, label: 'Außenspiegelgehäuse rechts' },
      { side: 1, row: 11, label: 'B-Säule links' },
      { side: 1, row: 12, label: 'B-Säule rechts' },
      { side: 1, row: 13, label: 'Blinker hinten links' },
      { side: 1, row: 14, label: 'Blinker hinten rechts' },
      { side: 1, row: 15, label: 'Blinker linke Seite' },
      { side: 1, row: 16, label: 'Blinker rechts Seite' },
      { side: 1, row: 17, label: 'Blinker vorne links' },
      { side: 1, row: 18, label: 'Blinker vorne rechts' },
      { side: 1, row: 19, label: 'C-Säule links' },
      { side: 1, row: 20, label: 'C-Säule rechts' },
      { side: 1, row: 21, label: 'Cabrioverdeck' },
      { side: 1, row: 22, label: 'Cabrioverdeck Fenster' },
      { side: 1, row: 23, label: 'D-Säule links' },
      { side: 1, row: 24, label: 'D-Säule rechts' },
      { side: 1, row: 25, label: 'Dach' },
      { side: 1, row: 26, label: 'Dachreling' },
      { side: 1, row: 27, label: 'Dachträger' },
      { side: 1, row: 28, label: 'Diffusor' },
      { side: 1, row: 29, label: 'Drittes Bremslicht hinten' },
      { side: 1, row: 30, label: 'Fensterrahmen hinten' },
      { side: 1, row: 31, label: 'Frensterrahmen vorne' },
      { side: 1, row: 32, label: 'Frontspoiler' },
      { side: 1, row: 33, label: 'Hardtop' },
      { side: 1, row: 34, label: 'Heckklappe' },
      { side: 1, row: 35, label: 'Heckspoiler' },
      { side: 1, row: 36, label: 'Heckteil' },
      { side: 1, row: 37, label: 'Heckwischer' },
      { side: 1, row: 38, label: 'Kamera' },
      { side: 1, row: 39, label: 'Kotflügel hinten links' },
      { side: 1, row: 40, label: 'Kotflügel hinten rechts' },
      { side: 1, row: 41, label: 'Kotflügel vorne links' },
      { side: 1, row: 42, label: 'Kotflügel vorne rechts' },
      { side: 2, row: 2, label: 'Kühler' },
      { side: 2, row: 3, label: 'Kuhlergrill' },
      { side: 2, row: 4, label: 'Licht hinten links' },
      { side: 2, row: 5, label: 'Licht hinten rechts' },
      { side: 2, row: 6, label: 'Motorhaube' },
      { side: 2, row: 7, label: 'Nebelscheinwerfer vorne links' },
      { side: 2, row: 8, label: 'Nebelscheinwerfer vorne rechts' },
      { side: 2, row: 9, label: 'Nebelschlussleuchte hinten links' },
      { side: 2, row: 10, label: 'Nebelschlussleuchte hinten rechts' },
      { side: 2, row: 11, label: 'Nummernschild - hinten' },
      { side: 2, row: 12, label: 'Nummernschild - vorne' },
      { side: 2, row: 13, label: 'Panoramadach' },
      { side: 2, row: 14, label: 'Parksensoren hinten' },
      { side: 2, row: 15, label: 'Parksensoren vorne' },
      { side: 2, row: 16, label: 'Scheibe hinten' },
      { side: 2, row: 17, label: 'Scheibe vorne links' },
      { side: 2, row: 18, label: 'Scheibe vorne rechts' },
      { side: 2, row: 19, label: 'Scheibenwischer links' },
      { side: 2, row: 20, label: 'Scheibenwischer rechts' },
      { side: 2, row: 21, label: 'Scheinwerfer links' },
      { side: 2, row: 22, label: 'Scheinwerfer rechts' },
      { side: 2, row: 23, label: 'Schiebedach' },
      { side: 2, row: 24, label: 'Seitenscheibe hinten links' },
      { side: 2, row: 25, label: 'Seitenscheibe hinten rechts' },
      { side: 2, row: 26, label: 'Seitenschweller links' },
      { side: 2, row: 27, label: 'Seitenschweller rechts' },
      { side: 2, row: 28, label: 'Stoßsstange hinten' },
      { side: 2, row: 29, label: 'Stoßstange vorne' },
      { side: 2, row: 30, label: 'Tankdeckel links' },
      { side: 2, row: 31, label: 'Tankdeckel rechts' },
      { side: 2, row: 32, label: 'Tür hinten links' },
      { side: 2, row: 33, label: 'Tür hinten rechts' },
      { side: 2, row: 34, label: 'Tür vorne links' },
      { side: 2, row: 35, label: 'Tür vorne rechts' },
      { side: 2, row: 36, label: 'Türgriff hinten links' },
      { side: 2, row: 37, label: 'Türgriff hinten rechts' },
      { side: 2, row: 38, label: 'Türgriff vorne links' },
      { side: 2, row: 39, label: 'Türgriff vorne rechts' },
      { side: 2, row: 40, label: 'Türscheibe hinten links' },
      { side: 2, row: 41, label: 'Türscheibe hinten rechts' },
      { side: 2, row: 42, label: 'Windschutzscheibe' }
    ]
  };

  var state = {
    open: false,
    showSettings: false,
    meta: FALLBACK_META,
    sheetValidation: { status: 'idle', sheetId: '', sheetName: '', error: '' },
    stockId: '',
    modell: '',
    vin: '',
    erstzulassung: '',
    getriebe: '',
    km: '',
    kba: '',
    huStatus: 'unknown',
    nach: 'nein',
    nachDatum: '',
    carolItems: [],
    workSel: {},
    dSel: {},
    autoWork: {},
    autoD: {},
    oilRow: 0,
    liters: '',
    bodyWorks: [],
    freeMech: ['', '', '', '', '', ''],
    freeParts: ['', '', '', '', '', ''],
    autoUploadPdf: true,
    autoOrderParts: true,
    runUebertrag: false,
    orderReifenSeng: false,
    orderN4Parts: false,
    runLog: null,
    statusMode: '',
    statusMsg: '',
    busy: false,
    refId: '',
    scanId: 0,
    scanning: false,
    loadedStock: '',
    diagnostic: null,
    warnings: [],
    unmatched: []
  };

  function getStored(key, defVal) {
    try {
      if (typeof GM_getValue === 'function') {
        var v = GM_getValue(key, '');
        if (v) return v;
      }
    } catch (e) {}
    try {
      return localStorage.getItem(key) || defVal || '';
    } catch (e2) {
      return defVal || '';
    }
  }

  function setStored(key, val) {
    try {
      if (typeof GM_setValue === 'function') GM_setValue(key, val);
    } catch (e) {}
    try {
      localStorage.setItem(key, val);
    } catch (e2) {}
  }

  function extractSheetId(raw) {
    var s = String(raw || '').trim();
    if (!s) return '';
    var m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{20,80})/);
    if (m) return m[1];
    if (/^[a-zA-Z0-9_-]{20,80}$/.test(s)) return s;
    return '';
  }

  function getWebAppUrl() {
    return String(getStored(STORE_URL_KEY, DEFAULT_WEB_APP_URL) || '').trim();
  }

  function getOrderer() {
    return String(getStored(STORE_ORDERER_KEY, '') || '').trim();
  }

  function getPersonalSheetRaw() {
    return String(getStored(STORE_SHEET_KEY, '') || '').trim();
  }

  function getPersonalSheetId() {
    return extractSheetId(getPersonalSheetRaw());
  }

  function getPersonalSheetName() {
    if (state.sheetValidation && state.sheetValidation.status === 'ok' && state.sheetValidation.sheetName) {
      return state.sheetValidation.sheetName;
    }
    return String(getStored(STORE_SHEET_NAME_KEY, '') || '').trim();
  }

  function profileMissing() {
    return !getWebAppUrl() || !getOrderer() || !getPersonalSheetId();
  }

  function profileReady() {
    var sheetId = getPersonalSheetId();
    return !!getWebAppUrl() && !!getOrderer() && !!sheetId
      && state.sheetValidation.status === 'ok'
      && state.sheetValidation.sheetId === sheetId;
  }

  function effectiveRunUebertrag() {
    return !!(state.runUebertrag || state.orderReifenSeng || state.orderN4Parts);
  }

  function loadCachedMeta(sheetId) {
    var id = sheetId || getPersonalSheetId();
    if (!id) return null;
    try {
      var raw = getStored(STORE_META_KEY + '_' + id, '');
      if (!raw) return null;
      var parsed = JSON.parse(raw);
      if (parsed && parsed.workItems && parsed.dItems && parsed.parts && parsed.parts.length >= 40) return parsed;
    } catch (e) {}
    return null;
  }

  state.meta = loadCachedMeta() || FALLBACK_META;

  function nowTimeStamp() {
    var d = new Date();
    function pad(n) { return n < 10 ? '0' + n : String(n); }
    return pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
  }

  function buildRunSteps(opts) {
    var steps = [
      { id: 'sheet_pdf', label: 'Werkstattauftrag & PDF erstellen', status: 'pending', time: '', detail: '' },
      { id: 'drive', label: 'PDF im Google Drive speichern', status: 'pending', time: '', detail: '' }
    ];
    if (opts.runUebertrag) {
      steps.push({ id: 'nachtrag', label: 'Übertrag ins Nachtrag-Sheet', status: 'pending', time: '', detail: '' });
    }
    if (opts.orderReifenSeng) {
      steps.push({ id: 'seng', label: 'Reifen bei Reifen Seng eintragen', status: 'pending', time: '', detail: '' });
    }
    if (opts.orderN4Parts) {
      steps.push({ id: 'n4parts', label: 'N4Parts-Warenkorb automatisch bestellen', status: 'pending', time: '', detail: '' });
    }
    if (opts.autoUploadPdf) {
      steps.push({ id: 'carol_pdf', label: 'PDF in Carol hochladen', status: 'pending', time: '', detail: '' });
    }
    if (opts.autoOrderParts) {
      steps.push({ id: 'carol_parts', label: 'Ersatzteile auf Bestellt & abschließen', status: 'pending', time: '', detail: '' });
    }
    return steps;
  }

  function calcRunProgress(run) {
    var steps = (run && Array.isArray(run.steps)) ? run.steps : [];
    var total = steps.length;
    var done = 0;
    var ok = 0;
    var err = 0;
    var open = 0;
    var running = 0;
    steps.forEach(function (s) {
      if (s.status === 'ok') { done++; ok++; }
      else if (s.status === 'err') { done++; err++; }
      else if (s.status === 'open') { done++; open++; }
      else if (s.status === 'running') { running++; }
    });
    return {
      total: total,
      done: done,
      ok: ok,
      err: err,
      open: open,
      running: running,
      percent: total ? Math.round((done / total) * 100) : 0
    };
  }

  function evaluateRunOutcome(run) {
    var steps = (run && Array.isArray(run.steps)) ? run.steps : [];
    if (!steps.length) return { overall: 'open', summary: 'Keine Schritte geplant.' };
    var hasRunning = steps.some(function (s) { return s.status === 'running' || s.status === 'pending'; });
    if (hasRunning) return { overall: 'running', summary: 'Verarbeitung läuft…' };
    var failed = steps.filter(function (s) { return s.status === 'err'; });
    var opened = steps.filter(function (s) { return s.status === 'open'; });
    if (failed.length) {
      var errText = failed.map(function (s) { return s.label + ': ' + (s.detail || 'Fehler'); }).join(' | ');
      if (opened.length) {
        errText += ' | Offen: ' + opened.map(function (s) { return s.label; }).join(', ');
      }
      return { overall: 'err', summary: errText };
    }
    if (opened.length) {
      var openText = opened.map(function (s) { return s.label + ': ' + (s.detail || 'Offen'); }).join(' | ');
      return { overall: 'open', summary: 'Nicht vollständig abgeschlossen – ' + openText };
    }
    var pdfStep = steps.find(function (s) { return s.id === 'sheet_pdf'; });
    var partsStep = steps.find(function (s) { return s.id === 'carol_parts'; });
    var okText = 'Fertig! ' + ((pdfStep && pdfStep.detail) || (run.stockId + '.pdf')) + ' im Drive gespeichert';
    if (steps.some(function (s) { return s.id === 'nachtrag'; })) okText += ', Nachtrag übertragen';
    if (steps.some(function (s) { return s.id === 'carol_pdf'; })) okText += ', in Carol hochgeladen';
    if (partsStep) okText += ' & ' + (partsStep.detail || 'Nachautorisierung abgeschlossen');
    return { overall: 'ok', summary: okText + '.' };
  }

  function updateRunStep(run, stepId, status, detail) {
    if (!run || !Array.isArray(run.steps)) return;
    var step = run.steps.find(function (s) { return s.id === stepId; });
    if (!step) return;
    step.status = status;
    step.time = nowTimeStamp();
    if (detail !== undefined) step.detail = String(detail || '');
  }

  function formatRunLog(run) {
    if (!run) return '';
    var p = calcRunProgress(run);
    var statusMap = { ok: 'OK', err: 'FEHLER', open: 'OFFEN', running: 'LAEUFT', pending: 'WARTEND' };
    var lines = [
      'KVA Werkstattauftrag v' + VER,
      'Stock-ID: ' + (run.stockId || '-'),
      'Besteller: ' + (run.orderer || '-'),
      'Ziel-Sheet: ' + (run.sheetName || run.sheetId || '-'),
      'Start: ' + (run.startedAt || '-') + (run.finishedAt ? ' | Ende: ' + run.finishedAt : ''),
      'Fortschritt: ' + p.done + '/' + p.total + ' (' + p.percent + '%) | Gesamt: ' + (statusMap[run.overall] || run.overall || '-'),
      ''
    ];
    (run.steps || []).forEach(function (s) {
      lines.push('[' + (s.time || '--:--:--') + '] [' + (statusMap[s.status] || s.status) + '] ' + s.label + (s.detail ? ' — ' + s.detail : ''));
    });
    if (run.summary) {
      lines.push('');
      lines.push('Ergebnis: ' + run.summary);
    }
    return lines.join('\n');
  }

  function readRunLogStore() {
    try {
      var raw = getStored(STORE_RUN_LOG_KEY, '');
      if (!raw) return {};
      var parsed = JSON.parse(raw);
      return (parsed && typeof parsed === 'object') ? parsed : {};
    } catch (e) {
      return {};
    }
  }

  function saveRunLog(run) {
    if (!run || !run.refId) return;
    try {
      var store = readRunLogStore();
      store[run.refId] = run;
      var keys = Object.keys(store);
      if (keys.length > 25) {
        keys.sort(function (a, b) {
          return Number((store[a] && store[a].updatedAt) || 0) - Number((store[b] && store[b].updatedAt) || 0);
        });
        while (keys.length > 25) {
          delete store[keys.shift()];
        }
      }
      setStored(STORE_RUN_LOG_KEY, JSON.stringify(store));
    } catch (e) {}
  }

  function loadRunLog(refId) {
    if (!refId) return null;
    var store = readRunLogStore();
    var run = store[refId];
    if (!run || !Array.isArray(run.steps)) return null;
    var mutated = false;
    run.steps.forEach(function (s) {
      if (s.status === 'running') {
        s.status = 'open';
        s.time = s.time || nowTimeStamp();
        s.detail = (s.detail ? s.detail + ' · ' : '') + 'Durch Seiten-Reload unterbrochen';
        mutated = true;
      }
    });
    if (mutated) {
      var res = evaluateRunOutcome(run);
      run.overall = res.overall;
      run.summary = res.summary;
      run.updatedAt = Date.now();
      saveRunLog(run);
    }
    return run;
  }

  function buildPreStartSummary() {
    var options = [];
    if (state.autoUploadPdf) options.push('PDF-Upload Carol');
    if (state.autoOrderParts) options.push('Ersatzteile -> Bestellt');
    if (effectiveRunUebertrag()) {
      options.push((state.orderReifenSeng || state.orderN4Parts) ? 'Nachtrag-Übertrag (auto)' : 'Nachtrag-Übertrag');
    }
    if (state.orderReifenSeng) options.push('Reifen Seng');
    if (state.orderN4Parts) options.push('N4Parts-Warenkorb');
    var workCount = Object.keys(state.workSel || {}).length;
    var mechCount = Object.keys(state.dSel || {}).length;
    var bodyCount = (state.bodyWorks || []).length;
    var freeCount = (state.freeMech || []).filter(Boolean).length + (state.freeParts || []).filter(Boolean).length;
    return {
      stockId: state.stockId || '',
      orderer: getOrderer(),
      sheetId: getPersonalSheetId(),
      sheetName: state.sheetValidation.status === 'ok' ? state.sheetValidation.sheetName : '',
      sheetStatus: state.sheetValidation.status,
      sheetError: state.sheetValidation.error || '',
      options: options,
      carolCount: (state.carolItems || []).length,
      workCount: workCount,
      mechCount: mechCount,
      bodyCount: bodyCount,
      freeCount: freeCount,
      totalSelected: workCount + mechCount + bodyCount + freeCount
    };
  }

  function strVal(v) {
    if (typeof v === 'string') return v.trim();
    if (v && typeof v === 'object' && typeof v.name === 'string') return v.name.trim();
    return '';
  }

  function cleanModelString(raw) {
    var s = String(raw || '').replace(/\s+/g, ' ').trim();
    s = s.replace(/Refurbishment\s*n[°ºo.]?.*$/i, '').trim();
    s = s.replace(/\bVIN\s*:.*$/i, '').trim();
    s = s.replace(/\b[A-HJ-NPR-Z0-9]{17}\b.*$/i, '').trim();
    return s;
  }

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function normTxt(s) {
    return String(s || '').toLowerCase()
      .replace(/ä/g, 'ae').replace(/ö/g, 'oe').replace(/ü/g, 'ue').replace(/ß/g, 'ss')
      .replace(/stossstange/g, 'stossstange')
      .replace(/stosstange/g, 'stossstange')
      .replace(/frensterrahmen/g, 'fensterrahmen')
      .replace(/kuhlergrill/g, 'kuehlergrill')
      .replace(/differnzial/g, 'differenzial')
      .replace(/scheibewischer/g, 'scheibenwischer')
      .replace(/moterhauben/g, 'motorhauben')
      .replace(/passendenes/g, 'passendes')
      .replace(/[^a-z0-9]+/g, ' ').trim();
  }

  function collapseDoubleConsonants(s) {
    return normTxt(s).replace(/sss/g, 'ss');
  }

  function hasWord(hay, word) {
    return new RegExp('\\b' + String(word).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b').test(hay || '');
  }

  function hasPhrase(hay, phrase) {
    return (' ' + collapseDoubleConsonants(hay) + ' ').indexOf(' ' + collapseDoubleConsonants(phrase) + ' ') !== -1;
  }

  function getPageTextWithoutDrawer() {
    if (!document.body) return '';
    var dr = document.getElementById('kva-drawer');
    var fab = document.getElementById('kva-fab');
    var prevDr = dr ? dr.style.display : '';
    var prevFab = fab ? fab.style.display : '';
    if (dr) dr.style.display = 'none';
    if (fab) fab.style.display = 'none';
    var txt = String(document.body.innerText || '');
    if (dr) dr.style.display = prevDr;
    if (fab) fab.style.display = prevFab;
    return txt;
  }

  var FICHTEL_PARTNER = 'kfz dellentechnik reinhold fichtel';

  function servicePartnerKey(text) {
    var name = String(text || '').normalize('NFC').replace(/ć/gi, 'c');
    return normTxt(name).replace(/\bworkshop hemau\b/g, '').trim().replace(/\s+/g, ' ');
  }

  function closedServiceGroups() {
    var groups = new Map();
    var show = /^(?:zeige alle services|alle services (?:anzeigen|zeigen|einblenden)|show all services)$/i;
    var controls = document.querySelectorAll('button, a, [role="button"], [aria-expanded="false"], summary, span, div, h2, h3, h4, p');
    for (var el of controls) {
      var raw = el.textContent || '';
      var heading = raw.length < 180 && /[-–—]\s*Workshop Hemau/i.test(raw);
      var collapsed = el.getAttribute('aria-expanded') === 'false' || el.matches('details:not([open]) > summary');
      var explicit = [el.getAttribute('aria-label'), el.getAttribute('title'), raw].some(function (label) {
        return label && label.length < 80 && show.test(label.replace(/\s+/g, ' ').trim());
      });
      if (!collapsed && !explicit && !heading) continue;
      if (el.closest('#kva-drawer, #kva-fab, [aria-expanded="true"][role="button"]') || el.disabled || el.getAttribute('aria-expanded') === 'true') continue;
      if (!explicit && !el.getClientRects().length) continue;
      if (!collapsed && !explicit && getComputedStyle(el).cursor !== 'pointer') continue;
      for (var section = el; section && section !== document.body; section = section.parentElement) {
        var text = String(section.innerText || '').trim();
        var headers = text.match(/[-–—]\s*Workshop Hemau(?![a-z])/gi);
        if (!headers) continue;
        if (headers.length !== 1) break;
        var name = text.split(/[-–—]\s*Workshop Hemau(?![a-z])/i)[0].trim().split(/\n/).pop();
        if (!allowedPartner(name) || /alle services (?:verbergen|ausblenden)|hide all services|reparaturstandort und -partner/i.test(text)) break;
        if (!explicit && !heading && !/\d+\s+services?\s*\|/i.test(text)) break;
        var key = servicePartnerKey(name);
        var priority = explicit ? 3 : collapsed ? 2 : 1;
        if (!groups.has(key) || priority >= groups.get(key).priority) {
          groups.set(key, { el: el, collapsed: collapsed || explicit, priority: priority });
        }
        break;
      }
    }
    return groups;
  }

  function pageServiceGroups() {
    var lines = getPageTextWithoutDrawer().split(/\n/).map(function (line) { return line.trim(); });
    var groups = [];
    lines.forEach(function (line, index) {
      if (line.length > 180 || !/[-–—]\s*Workshop Hemau(?![a-z])/i.test(line)) return;
      var name = line.split(/[-–—]\s*Workshop Hemau(?![a-z])/i)[0].trim();
      if (!name) return;
      var count = '';
      lines.slice(index, index + 4).some(function (next) {
        var match = next.match(/(\d+)\s+services?\s*\|/i);
        if (match) count = match[1];
        return !!match;
      });
      groups.push(diagnosticPartner(name) + (allowedPartner(name) ? '' : ' (ausgelassen)') + (count ? ': ' + count + ' Services' : ''));
    });
    return groups;
  }

  async function readServiceGroups(page, scanId, refId, diagnostic) {
    var clicked = new Set();
    var active = function () { return state.scanId === scanId && kvaCurrentRefurbishmentId() === refId; };
    while (active()) {
      var next = Array.from(closedServiceGroups()).find(function (pair) {
        return !clicked.has(pair[0]) && (pair[1].collapsed || !page.items.some(function (row) {
          return row.partner && servicePartnerKey(row.partner) === pair[0];
        }));
      });
      if (!next) break;
      var key = next[0];
      clicked.add(key);
      next[1].el.click();
      var previous = '';
      var cards = [];
      for (var attempt = 0; attempt < 16; attempt++) {
        await sleep(150);
        if (!active()) return;
        var current = scrapeCarolDom();
        if ((page.stockId && current.stockId !== page.stockId) || (page.vin && current.vin !== page.vin)) {
          throw new Error('Fahrzeugwechsel beim Öffnen der Services. Bitte neu einlesen.');
        }
        cards = current.items.filter(function (row) { return row.partner && servicePartnerKey(row.partner) === key; });
        var signature = JSON.stringify(cards);
        if (cards.length && signature === previous) break;
        previous = signature;
      }
      diagnostic.geoeffnet.push(diagnosticPartner(key) + ': ' + cards.length + (cards.length === 1 ? ' Position' : ' Positionen'));
      if (cards.length) {
        page.items = page.items.filter(function (row) { return !row.partner || servicePartnerKey(row.partner) !== key; }).concat(cards);
      } else {
        state.warnings.push('Keine passenden Servicekarten gelesen: ' + key + '. Bitte in Carol prüfen.');
      }
    }
  }

  function normalizeGermanDate(raw) {
    var s = String(raw || '').trim();
    if (!s || s === '-' || s === '–') return '';
    if (/^\d{2}\.\d{2}\.\d{4}$/.test(s)) return s;
    var months = {
      jan: '01', januar: '01', january: '01',
      feb: '02', februar: '02', february: '02',
      maer: '03', mar: '03', maerz: '03', mrz: '03', march: '03',
      apr: '04', april: '04',
      mai: '05', may: '05',
      jun: '06', juni: '06', june: '06',
      jul: '07', juli: '07', july: '07',
      aug: '08', august: '08',
      sep: '09', sept: '09', september: '09',
      okt: '10', oktober: '10', oct: '10', october: '10',
      nov: '11', november: '11',
      dez: '12', dezember: '12', dec: '12', december: '12'
    };
    var m = s.match(/(\d{1,2})\.?\s*([A-Za-zÄÖÜäöü]+)\.?\s*(\d{4})/);
    if (m) {
      var day = ('0' + m[1]).slice(-2);
      var monKey = m[2].toLowerCase().replace(/ä/g, 'ae').replace(/ö/g, 'oe').replace(/ü/g, 'ue');
      var mon = months[monKey] || months[monKey.slice(0, 3)];
      if (mon) return day + '.' + mon + '.' + m[3];
    }
    var mNum = s.match(/(\d{1,2})[./-](\d{1,2})[./-](\d{4})/);
    if (mNum) {
      return ('0' + mNum[1]).slice(-2) + '.' + ('0' + mNum[2]).slice(-2) + '.' + mNum[3];
    }
    return s;
  }

  function scrapeCarolDom() {
    var dr = document.getElementById('kva-drawer');
    var bodyText = getPageTextWithoutDrawer();
    var out = {
      stockId: '',
      modell: '',
      vin: '',
      erstzulassung: '',
      getriebe: '',
      km: '',
      huStatus: 'unknown',
      huDueDate: '',
      huDoneDate: '',
      items: []
    };

    var headings = document.querySelectorAll('h1, h2, h3, [class*="title"], [class*="Title"], [class*="Header"]');
    for (var i = 0; i < headings.length; i++) {
      if (dr && dr.contains(headings[i])) continue;
      var hTxt = String(headings[i].innerText || headings[i].textContent || '').split(/\n/)[0].trim();
      var m = hTxt.match(/\b([A-Z]{2}\d{4,8})\s*[-–]\s*(.+)$/);
      if (m) {
        out.stockId = m[1].toUpperCase();
        out.modell = cleanModelString(m[2]);
        break;
      }
    }
    if (!out.stockId) {
      var mSid = bodyText.match(/\b([A-Z]{2}\d{5,8})\s*[-–]\s*([^\n\r]+)/);
      if (mSid) {
        out.stockId = mSid[1].toUpperCase();
        out.modell = cleanModelString(mSid[2]);
      }
    }

    var mVin = bodyText.match(/VIN[:\s]*([A-HJ-NPR-Z0-9]{17})/i);
    if (mVin) out.vin = mVin[1].toUpperCase();

    var mKm = bodyText.match(/Laufleistung[\s\n:]*([\d.,]+)\s*KM/i) || bodyText.match(/Mileage[\s\n:]*([\d.,]+)\s*KM/i);
    if (mKm) out.km = mKm[1].replace(/[.,\s]/g, '');

    var mGetr = bodyText.match(/Getriebeart[\s\n:]*([^\n\r]+)/i) || bodyText.match(/Transmission[\s\n:]*([^\n\r]+)/i);
    if (mGetr) out.getriebe = mGetr[1].trim();

    var mEz = bodyText.match(/Datum\s+Erstzulassung[\s\n:]*([^\n\r]+)/i) || bodyText.match(/First\s+registration[\s\n:]*([^\n\r]+)/i);
    if (mEz) out.erstzulassung = normalizeGermanDate(mEz[1].trim());

    var mHuDue = bodyText.match(/Hauptuntersuchung\s*\(HU\)\s*Fällig\s*Am[\s\n:]*([^\n\r]+)/i)
      || bodyText.match(/HU\s+Fällig\s+Am[\s\n:]*([^\n\r]+)/i)
      || bodyText.match(/Main\s+inspection\s*\(HU\)\s*due\s*on[\s\n:]*([^\n\r]+)/i);
    if (mHuDue) out.huDueDate = normalizeGermanDate(mHuDue[1].trim());

    var mHuDone = bodyText.match(/Hauptuntersuchung\s*\(HU\)\s*Durchgeführt\s*Am[\s\n:]*([^\n\r]+)/i)
      || bodyText.match(/Main\s+inspection\s*\(HU\)\s*performed\s*on[\s\n:]*([^\n\r]+)/i);
    if (mHuDone) out.huDoneDate = normalizeGermanDate(mHuDone[1].trim());

    if (/HU(?:\s+Bericht)?\s+nicht\s+bestanden|HU\s+failed|Nachuntersuchung\s+erforderlich/i.test(bodyText)) {
      out.huStatus = 'failed';
    } else if (/HU\s+bestanden|HU\s+passed|HU\s+Bericht\s+Verfügbar[\s\n:]*Ja/i.test(bodyText)) {
      out.huStatus = 'passed';
    }

    function addStructuredItem(entry) {
      if (!entry || !entry.partner || !entry.service) return;
      if (isDiagnosis(entry.service)) {
        out.items.push(entry);
        return;
      }
      if (excludedPosition(entry)) {
        if (/^in anderer dienstleistung enthalten$/i.test(entry.service) && !excludedPosition({ service: 'Wartung', component: entry.component, damage: entry.damage })
            && /\bbei wartung hinzugefügt\b/i.test(entry.comment || '')) {
          out.items.push({ service: 'Wartungshinweis', partner: entry.partner, status: entry.status, workNote: entry.comment, comment: entry.comment });
        }
        return;
      }
      entry.cardComment = entry.comment;
      out.items.push(entry);
      (entry.children || []).forEach(function (service) {
        out.items.push({ service: service, partner: entry.partner, status: entry.status });
      });
    }

    var tables = document.querySelectorAll('table');
    for (var tb = 0; tb < tables.length; tb++) {
      if (dr && dr.contains(tables[tb])) continue;
      var tblText = String(tables[tb].innerText || '');
      if (/image\.jpg|obd-bericht|hu\s+bericht|dokument\s+hochladen/i.test(tblText) && !/ersatzteilkosten/i.test(tblText)) {
        continue;
      }
      var headers = Array.from(tables[tb].querySelectorAll('th')).map(function (th) {
        return String(th.innerText || '').trim().toLowerCase();
      });
      var serviceCol = headers.findIndex(function (h) { return /^(leistung|service|dienstleistung)$/.test(h); });
      var commentCol = headers.findIndex(function (h) { return /^(kommentar|comment)$/.test(h); });
      var statusCol = headers.indexOf('status');
      if (serviceCol < 0 || commentCol < 0 || statusCol < 0) continue;

      var rows = tables[tb].querySelectorAll('tbody tr');
      for (var r = 0; r < rows.length; r++) {
        var cells = rows[r].querySelectorAll('td');
        if (!cells[serviceCol] || !cells[commentCol] || !cells[statusCol]) continue;
        out.items.push({
          service: strVal(cells[serviceCol].innerText),
          comment: strVal(cells[commentCol].innerText),
          spareStatus: strVal(cells[statusCol].innerText),
          spare: true
        });
      }
    }

    var tokenLines = bodyText
      .split(/\r?\n|\t+/)
      .map(function (l) { return l.replace(/\s+/g, ' ').trim(); })
      .filter(Boolean);

    var labelMap = {
      'schadenstyp': 'damage',
      'damage type': 'damage',
      'fahrzeugkomponente': 'component',
      'vehicle component': 'component',
      'dienstleistung': 'service',
      'service': 'service',
      'teildienstleistung': 'subservice',
      'teildienstleistungen': 'subservice',
      'sub-service': 'subservice',
      'sub-services': 'subservice',
      'kosten': 'cost',
      'cost': 'cost',
      'reparaturstandort und -partner': 'partner',
      'repair location and partner': 'partner',
      'kommentar': 'comment',
      'comment': 'comment'
    };

    function getLabelType(str) {
      var low = String(str || '').toLowerCase().replace(/\s+/g, ' ').trim();
      return labelMap[low] || '';
    }

    var currentCard = null;
    for (var idx = 0; idx < tokenLines.length; idx++) {
      var tok = tokenLines[idx];
      var lType = getLabelType(tok);

      if (/^(beauftragt|commissioned|ordered|assigned)$/i.test(tok)) {
        addStructuredItem(currentCard);
        currentCard = { status: tok, children: [] };
        continue;
      }

      if (/^(abgelehnt|storniert|nicht beauftragt|declined|cancelled|imperfections?)$/i.test(tok)) {
        currentCard = null;
      }
      if (lType && currentCard) {
        if (currentCard[lType]) {
          addStructuredItem(currentCard);
          currentCard = null;
          continue;
        }
        if (lType === 'subservice') {
          while (idx + 1 < tokenLines.length) {
            var subTok = tokenLines[idx + 1];
            if (getLabelType(subTok) || /^(beauftragt|commissioned|ordered|assigned|vom\s+system\s+erstellt|total\s+supporting|räder|dokumente)$/i.test(subTok) || /^\d+\s+service\s*\||[-–—]\s*Workshop Hemau$/i.test(subTok)) {
              break;
            }
            currentCard.children.push(subTok);
            idx++;
          }
          continue;
        }
        var val = (idx + 1 < tokenLines.length) ? tokenLines[idx + 1] : '';
        if (val && !getLabelType(val) && !/^beauftragt$/i.test(val) && !/^\d+\s+service\s*\|/i.test(val)) {
          currentCard[lType] = val;
          if (lType === 'comment') {
            addStructuredItem(currentCard);
            currentCard = null;
          }
          idx++;
        }
      }
    }
    addStructuredItem(currentCard);

    return out;
  }

  function findExactSheetPart(componentText, allText) {
    var parts = (state.meta && state.meta.parts) || FALLBACK_META.parts;
    var compNorm = collapseDoubleConsonants(componentText);
    var allNorm = collapseDoubleConsonants(allText);

    if (compNorm) {
      for (var i = 0; i < parts.length; i++) {
        if (collapseDoubleConsonants(parts[i].label) === compNorm) return parts[i];
      }
      return null;
    }

    var bestFromAll = null;
    var bestAllLen = 0;
    for (var k = 0; k < parts.length; k++) {
      var pkNorm = collapseDoubleConsonants(parts[k].label);
      if (pkNorm.length >= 5 && hasPhrase(allNorm, pkNorm)) {
        if (pkNorm.length > bestAllLen) {
          bestAllLen = pkNorm.length;
          bestFromAll = parts[k];
        }
      }
    }
    return bestFromAll;
  }

  function detectBodyActionNrs(serviceText, damageText, commentText) {
    var srv = collapseDoubleConsonants(serviceText);
    var combined = collapseDoubleConsonants([serviceText, damageText].join(' '));
    var acts = [];

    if (hasPhrase(srv, 'ganzes bauteil lackieren') || hasPhrase(combined, 'ganzes bauteil lackieren')) {
      acts.push(1);
    } else if (hasWord(srv, 'beilackieren') || hasWord(combined, 'beilackieren') || hasPhrase(combined, 'smart repair')) {
      acts.push(2);
    } else if (hasWord(srv, 'lackieren') || hasWord(srv, 'lackierung')) {
      acts.push(1);
    }

    if (hasPhrase(srv, 'delle druecken') || hasWord(srv, 'delle') || hasPhrase(combined, 'delle druecken')) {
      if (acts.indexOf(3) === -1) acts.push(3);
    }
    if (hasWord(srv, 'spaltmass') || hasWord(combined, 'spaltmass')) {
      if (acts.indexOf(4) === -1) acts.push(4);
    }
    if (hasPhrase(srv, 'polieren gesamtes fahrzeug') || hasWord(srv, 'polieren') || hasWord(srv, 'polierung')) {
      if (acts.indexOf(6) === -1) acts.push(6);
    }
    var paintRepair = (acts.includes(1) || acts.includes(2)) && (
      /^\+\s*rep(?:aratur)?\.?$/i.test(strVal(commentText))
      || /^(?:bitte )?instandsetzen (?:und )?lackieren$/.test(normTxt(commentText))
    );
    if (paintRepair || (!acts.length && (hasWord(srv, 'reparieren') || hasWord(srv, 'reparatur') || hasWord(srv, 'instandsetzen')))) {
      acts.push(5);
    }
    return acts;
  }

  function addOrMergeAutoBodyWork(part, actionNrs) {
    if (!part || !actionNrs || !actionNrs.length) return;
    var metaActions = (state.meta && state.meta.actions) || FALLBACK_META.actions;
    var existingIdx = -1;
    for (var i = 0; i < state.bodyWorks.length; i++) {
      if (state.bodyWorks[i].side === part.side && state.bodyWorks[i].row === part.row) {
        existingIdx = i;
        break;
      }
    }
    var mergedActs = existingIdx >= 0 ? state.bodyWorks[existingIdx].actions.slice() : [];
    actionNrs.forEach(function (nr) {
      if (mergedActs.indexOf(nr) === -1) mergedActs.push(nr);
    });
    mergedActs.sort();
    var actionLabels = [];
    metaActions.forEach(function (a) {
      if (mergedActs.indexOf(a.nr) !== -1) actionLabels.push(a.label);
    });
    var item = {
      side: part.side,
      row: part.row,
      label: part.label,
      actions: mergedActs,
      actionLabels: actionLabels,
      auto: true
    };
    if (existingIdx >= 0) state.bodyWorks[existingIdx] = item;
    else state.bodyWorks.push(item);
  }

  function expandText(s) {
    var n = ' ' + collapseDoubleConsonants(s) + ' ';
    n = n.replace(/\bernuern\b/g, ' erneuern ');
    n = n.replace(/\bwss\b/g, ' windschutzscheibe ');
    n = n.replace(/\bern\b/g, ' ersetzen ');
    n = n.replace(/\bva\b/g, ' vorne ');
    n = n.replace(/\bha\b/g, ' hinten ');
    n = n.replace(/\bvl\b/g, ' vorne links ');
    n = n.replace(/\bvr\b/g, ' vorne rechts ');
    n = n.replace(/\bhl\b/g, ' hinten links ');
    n = n.replace(/\bhr\b/g, ' hinten rechts ');
    n = n.replace(/\breplace\s+front\s+right\s+tire\b/g, ' reifen vorne rechts erneuern ');
    n = n.replace(/\breplace\s+front\s+left\s+tire\b/g, ' reifen vorne links erneuern ');
    n = n.replace(/\breplace\s+rear\s+right\s+tire\b/g, ' reifen hinten rechts erneuern ');
    n = n.replace(/\breplace\s+rear\s+left\s+tire\b/g, ' reifen hinten links erneuern ');
    n = n.replace(/\breplace\s+rear\s+brake\s+axle\s+disks\s+and\s+pads\b/g, ' bremsscheiben und belaege hinten ersetzen ');
    n = n.replace(/\breplace\s+front\s+brake\s+axle\s+disks\s+and\s+pads\b/g, ' bremsscheiben und belaege vorne ersetzen ');
    n = n.replace(/\bengine oil (?:including filter )?change\b/g, ' motoroelwechsel inkl filterersatz ');
    n = n.replace(/\binterior\s+filter\s+change\b/g, ' innenraum filter ersetzen ');
    return n.replace(/\s+/g, ' ').trim();
  }

  var KVA_DETAILS_QUERY = `query refurbishmentDetails($id: UUID!) {
    refurbishmentDetails(id: $id) {
      id
      vehicle { stockNumber vin make model subModel }
      spareParts {
        damageSpareParts { refurbishmentServiceId serviceName comment part type status }
        vehicleServiceSpareParts { refurbishmentServiceId serviceName comment status }
        serviceWorkSpareParts { refurbishmentServiceId serviceName comment status }
      }
    }
  }`;

  var CAROL_WORK_ROWS = {
    ENGINE_OIL_INCLUDING_FILTER_CHANGE: 12,
    BRAKE_FLUID_CHANGE: 15,
    INTERIOR_FILTER_CHANGE: 16,
    ENGINE_AIR_FILTER_CHANGE: 17,
    FUEL_FILTER_CHANGE: 19,
    SPARK_PLUG_CHANGE: 20,
    GEARBOX_OIL_CHANGE: 22,
    V_BELT_CHANGE: 26,
    COOLING_FLUID_CHANGE: 27,
    CAM_BELT_CHANGE: 28
  };
  var CAROL_LABELS = new Map([
    ['REPLACE_FRONT_RIGHT_TIRE', 'Reifen vorne rechts erneuern'],
    ['REPLACE_FRONT_LEFT_TIRE', 'Reifen vorne links erneuern'],
    ['REPLACE_REAR_RIGHT_TIRE', 'Reifen hinten rechts erneuern'],
    ['REPLACE_REAR_LEFT_TIRE', 'Reifen hinten links erneuern'],
    ['REPLACE_FRONT_BRAKE_AXLE_DISKS_AND_PADS', 'Bremsscheiben und -beläge vorne ersetzen'],
    ['REPLACE_REAR_BRAKE_AXLE_DISKS_AND_PADS', 'Bremsscheiben und -beläge hinten ersetzen'],
    ['FULL_PANEL_REPAINT', 'ganzes Bauteil lackieren'],
    ['SPOT_REPAIR_PARTIAL_REPAINT', 'Beilackieren'],
    ['PAINTLESS_DENT_REPAIR', 'Delle drücken'],
    ['left-mirror-housing', 'Außenspiegelgehäuse links'],
    ['right-mirror-housing', 'Außenspiegelgehäuse rechts'],
    ['SERVICE_WORK', 'Wartung'],
    ['REPLACE', 'Ersetzen'],
    ['REPAIR', 'Reparieren'],
    ['OTHER', 'Andere'],
    ['WHEELS_SWITCH', 'Radsatz-Wechsel'],
    ['front-left-fender', 'Kotflügel vorne links'],
    ['front-right-fender', 'Kotflügel vorne rechts'],
    ['rear-left-fender', 'Kotflügel hinten links'],
    ['rear-right-fender', 'Kotflügel hinten rechts'],
    ['rear-wiper', 'Heckwischer'],
    ['rear-left-door', 'Tür hinten links'],
    ['rear-right-door', 'Tür hinten rechts'],
    ['front-left-door', 'Tür vorne links'],
    ['front-right-door', 'Tür vorne rechts'],
    ['damage-underbody-unterboden-steering-steeringAndTrackRods', 'Lenkung und Spurstangen'],
    ['damage-underbody-unterboden-exhaust-frontSilencer', 'Schalldämpfer vorne'],
    ['damage-underbody-unterboden-rearSilencer', 'Schalldämpfer hinten'],
    ['damage-interior-interior-upholstery-headlining', 'Dachhimmel'],
    ['damage-interior-interior-upholstery-steeringWheel', 'Lenkrad'],
    ['damage-engine-aggregate-engine', 'Motor'],
    ['damage-type-aggregate-oilLoss', 'Ölverlust'],
    ['damage-type-auxilliaryEquipment-noPower', 'keine Leistung'],
    ['damage-type-upholstery-damaged', 'Beschädigt'],
    ['damage-type-upholstery-worn', 'Verschlissen'],
    ['damage-type-exhaust-missingParts', 'Fehlteil'],
    ['damage-engine-auxilliaryEquipment-battery', 'Batterie']
  ]);
  var MAINTENANCE_LABELS = new Set();
  Object.keys(CAROL_WORK_ROWS).forEach(function (code) {
    var work = FALLBACK_META.workItems.find(function (item) { return item.row === CAROL_WORK_ROWS[code]; });
    CAROL_LABELS.set(code, work.label);
    MAINTENANCE_LABELS.add(expandText(work.label));
  });

  function carolLabel(value, serviceOnly) {
    var text = strVal(value);
    var mirror = normTxt(text).match(/^(?:aussenspiegel ?gehaeuse|spiegelgehaeuse|spiegelkappe|aussenspiegelkappe) (links|rechts)$/);
    if (mirror) return 'Außenspiegelgehäuse ' + mirror[1];
    if (/^dellen? (?:druecken|entfernen|ausdruecken)$/.test(normTxt(text))) return 'Delle drücken';
    if (CAROL_LABELS.has(text)) return CAROL_LABELS.get(text);
    if (serviceOnly) return text;
    if (teamLabels.has(text)) return teamLabels.get(text) || text;
    return learnedLabelMap().get(text) || text;
  }

  var learnedLabels = null;
  var teamLabels = new Map();
  var teamTasks = new Map();
  var teamStatus = 'Noch nicht abgeglichen';
  var teamSync = null;
  var teamSyncRef = '';

  function codeLike(value) {
    return /^[a-z][a-zA-Z0-9]*(?:-[a-zA-Z0-9]+)+$/.test(value || '');
  }

  function germanLabel(value) {
    return typeof value === 'string' && /^[A-Za-zÄÖÜäöüß][A-Za-zÄÖÜäöüß0-9 ()\/+-]{1,79}$/.test(value)
      && !/\b(?:vin|stock|uuid|id|api[ -]?key)\b/i.test(value)
      && !codeLike(value) && diagnosticLabel(value) === value;
  }

  function dictionaryCode(code) {
    return typeof code === 'string' && codeLike(code) && diagnosticLabel(code) === code
      && !CAROL_LABELS.has(code) && !/(?:^|-)(?:vin|stock|uuid|id|api-key)(?:-|$)/i.test(code);
  }

  function applyTeamDictionary(data) {
    if (!data || !Array.isArray(data.labels) || !Array.isArray(data.tasks) || data.labels.length + data.tasks.length > 3000) return false;
    var labels = new Map();
    var tasks = new Map();
    data.labels.forEach(function (pair) {
      if (!Array.isArray(pair) || !dictionaryCode(pair[0])) return;
      labels.set(pair[0], germanLabel(pair[1]) && sameSides(pair[0], pair[1]) ? pair[1] : '');
    });
    data.tasks.forEach(function (pair) {
      if (!Array.isArray(pair) || !germanLabel(pair[0]) || (pair[1] !== '' && !/^[BE]\d{1,2}$/.test(pair[1]))) return;
      var key = normTxt(pair[0]);
      tasks.set(key, tasks.has(key) && tasks.get(key) !== pair[1] ? '' : pair[1]);
    });
    teamLabels = labels;
    teamTasks = tasks;
    return true;
  }

  function loadTeamDictionary() {
    try {
      if (typeof GM_getValue === 'function' && applyTeamDictionary(JSON.parse(GM_getValue(STORE_TEAM_KEY, 'null')))) {
        teamStatus = 'Lokale Kopie der Team-Datenbank';
      }
    } catch (e) {}
  }

  function syncTeamDictionary() {
    var refId = kvaCurrentRefurbishmentId();
    if (teamSync) {
      if (teamSyncRef === refId) return teamSync;
      return teamSync.then(function () {
        if (refId === kvaCurrentRefurbishmentId()) return syncTeamDictionary();
      });
    }
    var url = getWebAppUrl();
    if (!url) {
      teamStatus = 'Nur lokal – Web-App-URL fehlt';
      return Promise.resolve();
    }
    updateCodeCatalog([]);
    var local = learnedLabelMap(true);
    var terms = new Map(local);
    teamLabels.forEach(function (label, code) {
      if (observedCodes.has(code) || local.has(code)) terms.set(code, label);
    });
    var pending = Array.from(terms).filter(function (pair) {
      return dictionaryCode(pair[0]) && germanLabel(pair[1]) && sameSides(pair[0], pair[1]);
    });
    var catalog = Array.from(observedCodes, function (code) { return [code, CAROL_LABELS.get(code) || '']; });
    teamSyncRef = refId;
    teamStatus = 'Abgleich läuft …';
    teamSync = new Promise(function (resolve) {
      callBackend({ action: 'meta', carolDictionary: pending, carolCatalog: catalog }, resolve, 12000);
    }).then(function (res) {
      if (url !== getWebAppUrl()) return;
      var data = res && res.carolDictionary;
      if (!res || !res.success || !applyTeamDictionary(data)) {
        var reasons = { header: 'Spaltenüberschriften prüfen', sheet: 'Tab Datenbank prüfen', busy: 'Backend belegt',
          limit: 'Zeilenlimit erreicht', access: 'Schreibzugriff auf Datenbank prüfen' };
        teamStatus = 'Nur lokal – ' + (res && res.success ? 'Backend auf v1.7.10 aktualisieren' : reasons[res && res.reason] || 'Abgleich fehlgeschlagen');
        return;
      }
      teamStatus = Number.isInteger(data.catalogSize) ? data.catalogSize + ' Codes im Sheet' : 'Katalog braucht Backend v1.7.10';
      teamStatus += ', ' + teamLabels.size + ' Team-Begriffe, ' + teamTasks.size + ' Regeln, ' + data.added + ' neu';
      if (data.updated) teamStatus += ', ' + data.updated + ' ergänzt';
      if (data.skipped) teamStatus += ', ' + data.skipped + ' übersprungen';
      try {
        GM_setValue(STORE_TEAM_KEY, JSON.stringify({ labels: Array.from(teamLabels), tasks: Array.from(teamTasks) }));
        var local = learnedLabelMap(true);
        var before = local.size;
        teamLabels.forEach(function (_, code) { local.delete(code); });
        if (before !== local.size) saveLearnedLabels();
      } catch (e) { teamStatus += ' – nur Sitzung'; }
    }).catch(function () {
      teamStatus = 'Nur lokal – Abgleich fehlgeschlagen';
    }).finally(function () { teamSync = null; });
    return teamSync;
  }

  function learnedLabelMap(refresh) {
    if (learnedLabels && !refresh) return learnedLabels;
    if (!learnedLabels) learnedLabels = new Map();
    try {
      var stored = typeof GM_getValue === 'function' ? JSON.parse(GM_getValue(STORE_LABELS_KEY, '{}')) : {};
      Object.keys(stored || {}).slice(0, 1000).forEach(function (code) {
        if (dictionaryCode(code) && germanLabel(stored[code])) learnedLabels.set(code, stored[code]);
      });
    } catch (e) {}
    return learnedLabels;
  }

  function saveLearnedLabels() {
    try {
      if (typeof GM_setValue === 'function') GM_setValue(STORE_LABELS_KEY, JSON.stringify(Object.fromEntries(learnedLabelMap())));
    } catch (e) {}
  }

  function learnLabel(code, label) {
    var map = learnedLabelMap();
    if (!dictionaryCode(code) || teamLabels.has(code) || map.has(code) || !germanLabel(label) || map.size >= 1000) return;
    map.set(code, label);
    saveLearnedLabels();
  }

  function sameSides(code, label) {
    var parts = code.split(/[-_]|(?=[A-Z])/).map(function (part) { return part.toLowerCase(); });
    var text = normTxt(label);
    return [
      [['left'], /\blinks\b/], [['right'], /\brechts\b/],
      [['front'], /\b(?:vorne?|front)/], [['rear', 'back'], /\b(?:hinten|heck)/]
    ].every(function (side) {
      return !side[0].some(function (word) { return parts.indexOf(word) >= 0; }) || side[1].test(text);
    });
  }

  function normalizePosition(entry) {
    var service = carolLabel(entry.service, true);
    var spareService = carolLabel(entry.spareService, true);
    if (/^(?:spot[ -]?repair|teil(?:lackierung|lackieren))\b/i.test(service) && !/windschutzscheibe/i.test(entry.component)) service = 'Beilackieren';
    if (service === 'Wartung' && spareService) service = spareService;
    entry.service = service || spareService;
    entry.spareService = spareService;
    entry.component = carolLabel(entry.component);
    entry.damage = carolLabel(entry.damage);
    return entry;
  }

  function knownMaintenance(entry) {
    return MAINTENANCE_LABELS.has(expandText(entry.service));
  }

  function joinComments() {
    var values = [];
    Array.from(arguments).map(strVal).join(' · ').split(/\s*·\s*/).forEach(function (v) {
      v = v.replace(/\s+/g, ' ').trim();
      if (!v || /^(-|–|keine kommentare verfügbar\.?|no comments available\.?)$/i.test(v)) return;
      var key = v.toLowerCase();
      if (values.some(function (old) { return (old.toLowerCase() + ' ').startsWith(key + ' '); })) return;
      values = values.filter(function (old) { return !key.startsWith(old.toLowerCase() + ' '); });
      values.push(v);
    });
    return values.join(' · ');
  }

  function diagnosticLabel(value) {
    var text = strVal(value).replace(/\s+/g, ' ');
    if (!text) return '';
    if (text === CAROL_LABELS.get('ENGINE_OIL_INCLUDING_FILTER_CHANGE')) return text;
    if (!/^[a-zäöüß][a-zäöüß0-9 _()+/&-]{0,119}$/i.test(text)
        || /\d{4}|(?:^|[^a-z])(?:token|bearer|authorization|secret|password|https?|cookie|api_?key)(?:[^a-z]|$)/i.test(text)
        || /[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}/i.test(text)
        || /\b(?=[a-z0-9]*\d)[a-z0-9]{17,}\b/i.test(text)) return '[ausgeblendet]';
    return text;
  }

  function positionTrace(entry, source) {
    var trace = { quelle: source, ergebnis: 'Ungeprüft' };
    ['service', 'spareService', 'component', 'damage', 'type', 'area', 'subArea', 'entityType', 'spareGroup', 'valueState'].forEach(function (field) {
      var label = diagnosticLabel(entry[field]);
      if (label) trace[field] = label;
    });
    return trace;
  }

  function traceResult(entry, result) {
    if (entry.trace) entry.trace.ergebnis = result;
  }

  function diagnosticPartner(partner) {
    var key = servicePartnerKey(partner);
    if (!key) return 'unbekannt';
    if (key === FICHTEL_PARTNER) return 'KFZ-Dellentechnik';
    if (allowedPartner(partner)) return key;
    if (/\bgt(?:ue|u)\b/.test(key)) return 'GTÜ';
    return key === 'autohero hemau' ? 'Autohero Hemau' : 'anderer Partner';
  }

  var observedCodes = new Set();

  function updateCodeCatalog(rows) {
    var stored = [];
    var persistent = typeof GM_getValue === 'function' && typeof GM_setValue === 'function';
    try {
      if (persistent) stored = JSON.parse(GM_getValue(STORE_CATALOG_KEY, '[]'));
    } catch (e) { persistent = false; }
    if (!Array.isArray(stored)) stored = [];
    var codes = new Set();
    function add(value) {
      if (typeof value === 'string' && diagnosticLabel(value) === value
          && !/(?:^|[-_])(?:vin|stock|uuid|id|api[-_]?key)(?:[-_]|$)/i.test(value)
          && /^(?:[A-Z][A-Z0-9_]+|[a-z][a-zA-Z0-9]*(?:-[a-zA-Z0-9]+)+)$/.test(value)) codes.add(value);
    }
    stored.forEach(add);
    observedCodes.forEach(add);
    rows.forEach(function (row) {
      if (!row.quelle.startsWith('API')) return;
      [row.service, row.spareService, row.component, row.damage, row.type, row.area, row.subArea].forEach(add);
    });
    var list = Array.from(codes).slice(-3000);
    observedCodes = new Set(list);
    if (!persistent) return false;
    try {
      if (JSON.stringify(stored) !== JSON.stringify(list)) GM_setValue(STORE_CATALOG_KEY, JSON.stringify(list));
      return true;
    } catch (e) {
      return false;
    }
  }

  function finishDiagnostic(diagnostic, api, visible) {
    var partners = new Map();
    var rows = api.concat(visible).map(function (entry) {
      var trace = entry.trace;
      if (!trace) return null;
      if (entry.partnerId) {
        if (!partners.has(entry.partnerId)) partners.set(entry.partnerId, 'P' + (partners.size + 1));
        trace.gruppe = partners.get(entry.partnerId);
      }
      trace.partner = diagnosticPartner(entry.partner);
      trace.status = diagnosticLabel(entry.status) || (entry.confirmed ? 'CONFIRMED' : 'unbekannt');
      if (entry.spareStatus) trace.teilestatus = diagnosticLabel(entry.spareStatus);
      var label = [diagnosticLabel(entry.component), diagnosticLabel(entry.service)].filter(Boolean).join(' ');
      if (label) trace.zuordnung = label;
      return trace;
    }).filter(Boolean);
    diagnostic.positionen = rows;
    diagnostic.katalogLokal = updateCodeCatalog(rows);
  }

  function diagnosticText() {
    if (!state.diagnostic || state.refId !== kvaCurrentRefurbishmentId()) return 'Bitte den aktuellen Carol-Auftrag neu einlesen.';
    var rows = state.diagnostic.positionen;
    var open = rows.filter(function (row) { return row.ergebnis.startsWith('Prüfen:'); });
    var report = [
      'KVA Carol-Diagnose v' + VER + ' | ' + state.diagnostic.zeit,
      'API: ' + state.diagnostic.api,
      'API-Datentypen: ' + JSON.stringify(state.diagnostic.typen),
      'Automatisch geöffnet: ' + (state.diagnostic.geoeffnet.join(', ') || 'keine Partnerbereiche'),
      'Partnerbereiche auf der Seite: ' + ((state.diagnostic.bereiche || []).join(', ') || 'keine gefunden'),
      'Team-Datenbank: ' + teamStatus,
      'Einlesen: ' + state.diagnostic.status,
      'Gruppen P1, P2 … gelten nur innerhalb dieses Berichts.',
      'Offene Zuordnungen (' + open.length + '):'
    ];
    open.forEach(function (row) { report.push(JSON.stringify(row)); });
    report.push('Weitere Positionen (API und sichtbare Karten):');
    rows.forEach(function (row) {
      if (!row.ergebnis.startsWith('Prüfen:')) report.push(JSON.stringify(row));
    });
    var codes = Array.from(observedCodes).sort();
    report.push('Beobachtete API-Codes (' + codes.length + ', ' + (state.diagnostic.katalogLokal ? 'lokal' : 'Sitzung') + '):');
    var learned = learnedLabelMap();
    codes.forEach(function (code) {
      if (CAROL_LABELS.has(code)) report.push(code + ' → ' + CAROL_LABELS.get(code));
      else if (teamLabels.has(code)) report.push(code + ' → ' + (teamLabels.get(code) || 'deaktiviert') + ' (Team)');
      else if (learned.has(code)) report.push(code + ' → ' + learned.get(code) + ' (gelernt)');
      else report.push(code);
    });
    return report.join('\n');
  }

  function readCarolPositions(details, check, diagnostic) {
    var positions = new Map();
    var spareParts = details && details.spareParts;
    ['damageSpareParts', 'vehicleServiceSpareParts', 'serviceWorkSpareParts'].forEach(function (group) {
      ((spareParts && spareParts[group]) || []).forEach(function (row) {
        if (!row) return;
        var id = row.refurbishmentServiceId || row;
        var entry = positions.get(id) || { id: row.refurbishmentServiceId, spare: true };
        entry.spareGroup = group;
        entry.spareService = strVal(row.serviceName) || entry.spareService;
        entry.service = entry.spareService;
        entry.component = strVal(row.part) || entry.component;
        entry.damage = strVal(row.type) || entry.damage;
        entry.comment = joinComments(entry.comment, row.comment);
        entry.spareStatus = row.status;
        positions.set(id, entry);
      });
    });
    ((check && check.items) || []).forEach(function (item) {
      if (!item || !item.entityId) return;
      var entry = positions.get(item.entityId) || { id: item.entityId };
      entry.entityType = item.entityType;
      if (!/^(SERVICE|DAMAGE|VEHICLE_SERVICE|SERVICE_WORK)$/.test(item.entityType)) {
        if (/IMPERFECTION/i.test(item.entityType)) {
          entry.excluded = true;
          positions.set(item.entityId, entry);
        }
        return;
      }
      positions.set(item.entityId, entry);
      var value = kvaEffectiveVal(item);
      if (!value || !value.payload) return;
      var p = value.payload;
      if (diagnostic) {
        var kind = diagnosticLabel(p.payloadType) || 'unbekannt';
        diagnostic.typen[kind] = (diagnostic.typen[kind] || 0) + 1;
      }
      if (p.payloadType === 'DAMAGE_CANCELLATION') {
        if (p.cancelReason && value.state !== 'DECLINED') entry.excluded = true;
        return;
      }
      if (/^(DECLINED|CANCELLED|REJECTED)$/.test(value.state)) entry.excluded = true;
      if (p.payloadType === 'VEHICLE_SERVICE_NAME' || p.payloadType === 'DAMAGE_SERVICE_NAME') {
        entry.service = strVal(p.name) || entry.service;
        entry.type = p.type;
        entry.valueState = value.state;
        entry.confirmed = value.state === 'CONFIRMED';
      } else if (p.payloadType === 'DAMAGE_TYPE') {
        entry.area = p.area;
        entry.subArea = p.subArea;
        entry.component = strVal(p.partName) || entry.component;
        entry.damage = strVal(p.typeName) || entry.damage;
        if (/imperfection/i.test([p.area, p.subArea].join(' '))) entry.excluded = true;
      } else if (p.payloadType === 'PARTNER_WORKSHOP_CONNECTION') {
        entry.partnerId = p.id;
      } else if (p.payloadType === 'SERVICE_STATE') {
        entry.status = p.serviceState;
      } else if (p.payloadType === 'SERVICE_COMMENT') {
        entry.serviceComment = strVal(p.comment);
        entry.comment = joinComments(entry.comment, p.comment);
      } else if (p.payloadType === 'EC_COMMON_PAYLOAD' && p.sparePart) {
        entry.spare = true;
        entry.comment = joinComments(entry.comment, p.sparePart.comment);
        entry.spareStatus = p.sparePart.status;
      }
    });
    return Array.from(positions.values(), function (entry) {
      entry.trace = positionTrace(entry, 'API');
      return normalizePosition(entry);
    });
  }

  function positionKey(entry) {
    if (isDiagnosis(entry.service)) return 'diagnose|' + normTxt(entry.serviceComment || entry.comment);
    if (entry.service === 'Andere' && !entry.component) return 'andere|' + normTxt(workText(entry));
    return [expandText(entry.service), expandText(entry.component), normTxt(entry.workNote)].join('|');
  }

  function mergeDamageSpareParts(api) {
    return api.filter(function (part) {
      if (part.spareGroup !== 'damageSpareParts' || part.entityType || !part.service || !part.component || !part.damage || excludedPosition(part)) return true;
      var matches = api.filter(function (entry) {
        return entry.entityType === 'DAMAGE' && entry.service === part.service
          && entry.component === part.component && entry.damage === part.damage;
      });
      if (matches.length !== 1) return true;
      var entry = matches[0];
      if (!entry.confirmed || excludedPosition(entry) || !commissionedPosition(entry)) return true;
      entry.comment = joinComments(entry.comment, part.comment);
      entry.spareStatus = entry.spareStatus || part.spareStatus;
      if (entry.trace) entry.trace.quelle += ' + Ersatzteil zum Schaden';
      traceResult(part, 'Mit bestätigtem Schaden zusammengeführt');
      return false;
    });
  }

  function mergeRow(entry, row) {
    if (entry.trace) entry.trace.quelle += ' + ' + row.trace.quelle;
    entry.partner = entry.partner || row.partner;
    entry.status = entry.status || row.status;
    if (!entry.damage && row.damage) entry.damage = row.damage;
    if (row.cardComment) entry.cardComment = row.cardComment;
    if (row.children) entry.children = row.children;
    entry.spare = entry.spare || row.spare;
    entry.spareStatus = entry.spareStatus || row.spareStatus;
    entry.comment = joinComments(entry.comment, row.comment);
  }

  function learnFromCards(merged, newCards, fromCard) {
    var openApi = merged.filter(function (entry) {
      return entry.entityType === 'DAMAGE' && entry.confirmed && !fromCard.has(entry)
        && codeLike(entry.component) && !excludedPosition(entry);
    });
    newCards.forEach(function (row) {
      var cards = newCards.filter(function (other) { return other.service === row.service; });
      var apis = openApi.filter(function (entry) { return entry.service === row.service; });
      if (cards.length !== 1 || apis.length !== 1) return;
      var entry = apis[0];
      var code = entry.component;
      if (!commissionedPosition(entry) || !sameSides(code, row.component)
          || (entry.partner && servicePartnerKey(entry.partner) !== servicePartnerKey(row.partner))) return;
      learnLabel(code, row.component);
      if (codeLike(entry.damage) && row.damage) {
        learnLabel(entry.damage, row.damage);
        entry.damage = row.damage;
      }
      entry.component = row.component;
      mergeRow(entry, row);
      traceResult(row, learnedLabelMap().has(code) ? 'Zusammengeführt, gelernt: ' + diagnosticLabel(code) : 'Zusammengeführt');
      merged.splice(merged.indexOf(row), 1);
    });
  }

  function mergeVisiblePositions(api, visible, warnings) {
    var merged = mergeDamageSpareParts(api);
    var cards = visible.filter(function (row) { return !row.spare; });
    var parts = visible.filter(function (row) { return row.spare; });
    var newCards = [];
    var fromCard = new Set();
    function review(row, reason) {
      traceResult(row, 'Prüfen: ' + reason);
      var message = [row.component, row.service].filter(Boolean).join(' ') + ': ' + reason + ' – bitte in Carol prüfen.';
      if (warnings && !warnings.includes(message)) warnings.push(message);
    }
    cards.concat(parts).forEach(function (row) {
      row.trace = positionTrace(row, row.spare ? 'Ersatzteiltabelle' : 'Servicekarte');
      normalizePosition(row);
      var key = positionKey(row);
      var matches = merged.filter(function (item) {
        return positionKey(item) === key || (row.spare && row.service !== 'Andere' && item.spareService && expandText(item.spareService) === expandText(row.service));
      });
      if (!matches.length) {
        if (row.service === 'Andere' && !row.component && api.some(function (item) {
          return item.service === 'Andere' && !item.component && !workText(item)
            && (excludedPosition(item) || !commissionedPosition(item));
        })) {
          return review(row, 'keine eindeutige Freigabe');
        }
        merged.push(row);
        if (!row.spare && row.component && allowedPartner(row.partner, row.service) && commissionedPosition(row) && !excludedPosition(row)) newCards.push(row);
        return;
      }
      if (matches.length !== 1) {
        if (!row.spare && row.partner && matches.every(function (item) {
          return !item.partner && !excludedPosition(item) && (!requiresConfirmation(item) || commissionedPosition(item));
        })) {
          matches.forEach(function (item) {
            item.coveredByCard = true;
            traceResult(item, 'Durch Servicekarte abgedeckt');
          });
          merged.push(row);
        } else {
          review(row, 'mehrere mögliche Treffer');
        }
        return;
      }
      var entry = matches[0];
      if (entry.partner && row.partner && allowedPartner(entry.partner, entry.service) !== allowedPartner(row.partner, row.service)) {
        entry.excluded = true;
        return review(row, 'widersprüchliche Partner');
      }
      traceResult(row, 'Zusammengeführt');
      if (!row.spare) fromCard.add(entry);
      mergeRow(entry, row);
    });
    learnFromCards(merged, newCards, fromCard);
    var linkedPartners = new Map();
    merged.forEach(function (entry) {
      if (!entry.partnerId || !entry.partner || excludedPosition(entry)) return;
      var previous = linkedPartners.get(entry.partnerId);
      if (previous === null || (previous && servicePartnerKey(previous) !== servicePartnerKey(entry.partner))) {
        linkedPartners.set(entry.partnerId, null);
      } else {
        linkedPartners.set(entry.partnerId, entry.partner);
      }
    });
    merged.forEach(function (entry) {
      if (!entry.partner && entry.partnerId) {
        entry.partner = linkedPartners.get(entry.partnerId);
        if (entry.trace && entry.partner) entry.trace.quelle += ' + Partnergruppe';
      }
    });
    return merged.filter(function (entry) { return !entry.coveredByCard; });
  }

  function allowedPartner(raw, service) {
    var name = servicePartnerKey(raw);
    if (name === FICHTEL_PARTNER) return service === undefined || service === 'Delle drücken';
    return /^(?:autohero hemau )?(?:mechanik|lack (?:und )?dell(?:e|en)|lack|dell(?:e|en))$/.test(name)
      || /^team matijevic gbr$/.test(name);
  }

  function isDiagnosis(value) {
    return /^(diagnose|diagnosis|diagnostics?)$/.test(normTxt(value));
  }

  function shortNote(value) {
    var text = joinComments(value);
    if (!text || text.length > 150 || /^[=+@-]/.test(text) || !/[a-zäöüß]{3}/i.test(text)) return '';
    if (/\b(?:[PBCU][0-9A-F]{4}(?:[0-9A-F]{2})?|DTCs?|OBD2?|Fehlercodes?|open circuit|short circuit|fault code|present fault|sporadic fault)\b/i.test(text)) return '';
    if (/^(?:siehe )?(?:bericht|protokoll|diagnose|dokument|anhang)$/.test(normTxt(text))) return '';
    return text;
  }

  function diagnosisWork(entry) {
    if (!allowedPartner(entry.partner, entry.service)) return null;
    var raw = strVal(entry.cardComment || entry.serviceComment || entry.comment).replace(/^EQA\s*:\s*/i, '');
    var fixMemory = /^fehlerspeicher (?:pruefen (?:u|und) beheben|auslesen(?: (?:u|und) (?:pruefen|loeschen|beheben))?)(?: siehe obd bericht)?$/.test(normTxt(raw));
    var text = fixMemory ? 'Fehlerspeicher löschen' : shortNote(raw);
    if (!text) return null;
    if (/^HU-Mangel\s+["„].+["“]\s+Diagnose durchführen\.?$/i.test(text)) {
      text = text.replace(/Diagnose durchführen\.?$/i, 'prüfen');
    }
    var fields = Object.assign({}, entry, { service: 'Mechanikhinweis', comment: text });
    if (isDiagnosis(fields.type)) fields.type = '';
    if (isDiagnosis(fields.spareService)) fields.spareService = '';
    if (excludedPosition(fields)) return null;
    fields.component = '';
    fields.damage = '';
    var normalized = normTxt(text);
    if (/\bfehlerspeicher\b/.test(normalized)) {
      if (/\b(nicht|kein\w*|leer|geloescht)\b/.test(normalized)) return null;
      if (!/\bneu bewerten\b/.test(normalized) && /\b(loeschen|auslesen|fehlermeldungen im fehlerspeicher)\b/.test(normalized)) {
        fields.service = 'Fehlerspeicher löschen';
        fields.comment = '';
        return fields;
      }
    }
    fields.workNote = text;
    return fields;
  }

  function excludedPosition(entry) {
    var label = [entry.service, entry.spareService, entry.component, entry.damage, entry.type].join(' ');
    var text = normTxt(label);
    return entry.excluded || !text
      || /\.(pdf|jpg|jpeg|png|webp|gif|bmp|heic|docx?|xlsx?)\b/i.test(label)
      || /\b(imperfections?|diagnos\w*|hu|hauptuntersuchung|nachuntersuchung|main inspection|reinspection|re inspection|gtue|gtu|aussenreinigung|innenreinigung|fahrzeugreinigung|aufbereitung|fotos?|photos?|cleaning|marketing bilder|dokumente?|documents?|obd bericht|service nachweis|service buch|zulassungsbescheinigung)\b/.test(text)
      || /\b(in anderer dienstleistung enthalten|included in another service|part of other service|post vehicle inspection|car inspection|general check)\b/.test(text)
      || /\b(declined|rejected|cancelled|canceled|storniert|abgelehnt|nicht beauftragt|not commissioned|not assigned)\b/.test(normTxt([entry.status, entry.spareStatus].join(' ')));
  }

  function requiresConfirmation(entry) {
    return isRepair(entry.service) || entry.service === 'Andere' || servicePartnerKey(entry.partner) === FICHTEL_PARTNER;
  }

  function commissionedPosition(entry) {
    if (requiresConfirmation(entry) && entry.valueState && entry.valueState !== 'CONFIRMED') return false;
    if (entry.status) return /^(?:service )?(beauftragt|commissioned|assigned|ordered|authorized|approved|confirmed)$/.test(normTxt(entry.status));
    return entry.confirmed || (entry.spare && !requiresConfirmation(entry));
  }

  function collectOilLiters(liters, text) {
    var re = /\b(\d{1,2}(?:[.,]\d{1,2})?)\s*(?:litres?|liters?|ltr|l)\b/gi;
    var match;
    while ((match = re.exec(text))) {
      var amount = Number(match[1].replace(',', '.'));
      if (amount > 0) liters.add(amount);
    }
  }

  function selectCarolPositions(entries, warnings) {
    var selected = [];
    var liters = new Set();
    var seen = new Map();
    var reviews = new Set();
    var missingPartner = false;
    entries.forEach(function (entry) {
      if (isDiagnosis(entry.service)) {
        traceResult(entry, 'Diagnose gefiltert');
        entry = diagnosisWork(entry);
        if (!entry) return;
      }
      if (excludedPosition(entry)) return traceResult(entry, entry.excluded ? 'Abgelehnt, storniert oder ausgeschlossen' : 'Service- oder Statusfilter');
      normalizePosition(entry);
      var label = [entry.component, entry.service].filter(Boolean).join(' ');
      if (!label) return traceResult(entry, 'Keine Arbeitsposition');
      if (entry.service === 'Andere') {
        var task = workText(entry);
        if ((!entry.component && !entry.partner) || /^ABE\b/i.test(task)) return traceResult(entry, 'Keine Arbeitsposition');
        entry.workNote = shortNote(task);
        if (normTxt(entry.component) === 'kuehlfluessigkeitsstand'
            && /^(?:add coolant|kuehlmittel (?:auf|nach)fuellen)$/.test(normTxt(task))) {
          entry.workNote = 'Kühlmittel auffüllen';
        }
      }
      var core = expandText(label);
      var tire = entry.spare && /\breifen (vorne|hinten) (links|rechts) (erneuern|ersetzen)\b/.test(core);
      var maintenance = entry.spare && knownMaintenance(entry)
        && (entry.confirmed || /^(bestellt|angeliefert|(?:spare parts? )?(?:ordered|delivered))$/.test(normTxt(entry.spareStatus)));
      if (entry.partner && !allowedPartner(entry.partner, entry.service)) return traceResult(entry, 'Partner oder Dienstleistung ausgeschlossen');
      var commissioned = commissionedPosition(entry);
      var oilInfo = /^(wartung|maintenance)$/.test(core) && (
        /\b(motoroel\w*|motorenoel|engine oil|viskositaet)\b/.test(normTxt(entry.comment))
        || /\b\d{1,2}\s*w\s*[-–]?\s*\d{2}\b/i.test(entry.comment)
        || (entry.children || []).some(function (service) { return /\b(motoroelwechsel|oelwechsel)\b/.test(expandText(service)); })
      );
      if (/^(wartung|maintenance)$/.test(core) && !oilInfo) return traceResult(entry, 'Wartung über Teildienstleistungen');
      if (!commissioned || (!entry.partner && !tire && !maintenance)) {
        if (!entry.partner) missingPartner = true;
        traceResult(entry, 'Prüfen: ' + (!commissioned ? 'Status offen' : 'Partner fehlt'));
        var pending = entry.valueState && !entry.confirmed ? entry.valueState : entry.status;
        reviews.add(label + (commissioned ? '' : ' (Status: ' + (pending || 'unbekannt') + ')'));
        return;
      }
      entry.title = label;
      entry.comment = joinComments(entry.comment);
      if (/\b(motoroel\w*|motorenoel|oelwechsel|engine oil)\b/.test(core) || oilInfo) {
        collectOilLiters(liters, entry.comment);
      }
      var key = positionKey(entry) + '|' + normTxt(entry.damage);
      if (seen.has(key)) {
        traceResult(entry, 'Doppelte Position');
        var existing = seen.get(key);
        existing.comment = joinComments(existing.comment, entry.comment);
      } else {
        seen.set(key, entry);
        selected.push(entry);
      }
    });
    entries.forEach(function (main) {
      if (main.service !== 'Wartung' || main.valueState !== 'DECLINED' || !main.cardComment
          || !allowedPartner(main.partner, main.service) || !commissionedPosition(main)) return;
      var confirmedOil = selected.some(function (child) {
        return child.confirmed && child.service === CAROL_LABELS.get('ENGINE_OIL_INCLUDING_FILTER_CHANGE')
          && servicePartnerKey(child.partner) === servicePartnerKey(main.partner)
          && (main.children || []).includes(child.service);
      });
      if (confirmedOil) collectOilLiters(liters, main.cardComment);
    });
    if (reviews.size) warnings.push((missingPartner ? 'Partner unbekannt oder Status offen' : 'Status offen') + ' – bitte prüfen: ' + Array.from(reviews).join(' · '));
    var amounts = Array.from(liters, function (n) { return n.toFixed(2).replace('.', ','); });
    if (amounts.length > 1) warnings.push('Unterschiedliche Motorölmengen: ' + amounts.join(' / ') + ' L. Füllmenge manuell eintragen.');
    return { items: selected, liters: amounts.length === 1 ? amounts[0] : '', missingPartner: missingPartner };
  }

  function isRepair(service) {
    return /^(reparieren|repair|instandsetzen)$/i.test(service);
  }

  function workText(entry) {
    var raw = joinComments(entry.workNote || entry.cardComment || entry.serviceComment || entry.comment);
    raw = raw.replace(/\s*\/\/\s*(?:EQA\s*:\s*)?ABE\b.*$/i, '').replace(/\s+KBA\s*[:#-]?\s*\d{5}\.?\s*$/i, '');
    raw = raw.split(/\bEQA\s*:\s*/i).pop();
    return raw.split(/\s*·\s*|\s+\/\/|\s+[-–]\s+|\b(?:etn|oe(?:m)?|lieferant|versand|bestellt|n4p\w*|art(?:ikel)?[. -]?nr|teilenummer|preis|kosten)\b|\b\d{5,}\b|\b\d+(?:[.,]\d+)?\s*(?:€|EUR\b)/i)[0]
      .replace(/[,;:\s-]+$/, '').trim();
  }

  function mechanicalNote(entry) {
    function readable(value) {
      var text = strVal(value);
      if (codeLike(text) || text.includes('_') || /^[A-Z0-9]+$/.test(text) || diagnosticLabel(text) !== text) return '';
      return shortNote(text);
    }
    var part = readable(entry.component);
    if (isRepair(entry.service)) return part ? part + ' reparieren' : '';
    var replace = /^(ersetzen|replace)$/i.test(entry.service);
    if (replace || entry.workNote) {
      var note = shortNote(workText(entry));
      if (note && !/\bdiagnose\b/i.test(note) && !codeLike(note) && !/^[A-Z0-9_]+$/.test(note)) {
        if (part && /^(?:prüfen|einstellen|befestigen|reinigen|nachstellen|erneuern|ersetzen|reparieren)$/i.test(note)) {
          return part + ' ' + note.toLowerCase();
        }
        return note;
      }
      return replace && part ? part + ' ersetzen' : '';
    }
    if (entry.service === 'Andere' || (entry.component && !part)) return '';
    var service = readable(entry.service);
    if (!service || (!part && /^(?:prüfen|einstellen|befestigen|reinigen|erneuern|lackieren|beilackieren|delle drücken)$/i.test(service))) return '';
    if (!part || hasPhrase(service, part)) return service;
    return shortNote(part + ' ' + service.charAt(0).toLowerCase() + service.slice(1));
  }

  function sheetWorkKey(text) {
    return expandText(text)
      .replace(/^(?:motorolwechsel|oelwechsel|motoroelwechsel)(?: inkl filterersatz)?$/, 'motoroelwechsel inkl filterersatz')
      .replace(/^(?:innenraum ?filter|pollenfilter)(?: ersetzen| wechseln)?$/, 'innenraum filter ersetzen')
      .replace(/^luftfilter(?: motor)?(?: ersetzen| wechseln)?$/, 'luftfilter motor ersetzen')
      .replace(/^luftfilter hochvolt(?:batterie)?(?: ersetzen| wechseln)?$/, 'luftfilter hochvoltbatterie ersetzen')
      .replace(/^(kraftstofffilter|schluesselbatterie|getriebeoel|keilriemen|zahnriemen)(?: wechseln| erneuern)?$/, '$1 ersetzen')
      .replace(/^(antenne|windschutzscheibe|batterie) (?:wechseln|erneuern)$/, '$1 ersetzen')
      .replace(/^bremsfluessigkeit(?: ersetzen)?$/, 'bremsfluessigkeit wechseln')
      .replace(/^zuendkerzen(?: ersetzen| wechseln)?$/, 'zuendkerzenwechsel')
      .replace(/^kuehl(?:fluessigkeit|mittel)(?:wechsel| wechseln| ersetzen)$/, 'kuehlfluessigkeitswechsel')
      .replace(/^haldex ?oel(?: wechseln| ersetzen)?$/, 'haldex oel ersetzen')
      .replace(/^differenzial ?oel (?:wechseln|ersetzen)$/, 'differenzialoelwechsel')
      .replace(/^(?:schiebedach|panoramadach) warten$/, 'schiebe panoramadach warten')
      .replace(/^(?:radsatz|radsatz wechseln|raederwechsel|raeder wechseln)$/, 'radsatz wechsel')
      .replace(/^(reifen (?:vorne|hinten) (?:links|rechts))(?: ersetzen| wechseln)?$/, '$1 erneuern')
      .replace(/^bremsscheiben(?: und belaege)? (vorne|hinten)(?: ersetzen| erneuern| wechseln)?$/, 'bremsscheiben und belaege $1 ersetzen')
      .replace(/^(scheibenwischer (?:links|rechts)|heckwischer|motorhaubendaempfer) (?:ersetzen|erneuern|wechseln)$/, '$1')
      .replace(/^windschutzscheibe smart repair$/, 'smart repair windschutzscheibe')
      .replace(/^ozon$/, 'ozonbehandlung')
      .replace(/^batterie (?:nach)?laden(?: und (?:erneut )?pruefen)?$/, 'batterie laden und pruefen')
      .replace(/^(?:(?:getriebe|motor|differenzial|hinterachs\w*|antriebs\w*) )?(?:getriebe|motor)?oelverlust(?: (?:pruefen|beheben|abdichten|reparieren|instandsetzen|beseitigen))*$/, 'oelverlust');
  }

  function autoMatchItems(items) {
    state.workSel = {};
    state.dSel = {};
    state.autoWork = {};
    state.autoD = {};
    state.bodyWorks = [];
    state.freeMech = ['', '', '', '', '', ''];
    state.freeParts = ['', '', '', '', '', ''];

    var meta = state.meta || FALLBACK_META;
    state.unmatched = [];
    var workItems = meta.workItems.filter(function (item) { return item.row !== 10 && item.row !== 13; });
    var dItems = meta.dItems.filter(function (item) { return item.row !== 13; });
    var actions = new Set((meta.actions || FALLBACK_META.actions).map(function (action) { return action.nr; }));

    var fields = new Map();
    function indexField(item, column) {
      var key = sheetWorkKey(item.label);
      fields.set(key, fields.has(key) ? null : column + item.row);
    }
    workItems.forEach(function (item) { indexField(item, 'B'); });
    dItems.forEach(function (item) { indexField(item, 'E'); });

    items.forEach(function (entry) {
      if (/^(wartung|maintenance)$/i.test(entry.service)) return traceResult(entry, 'Wartung / Ölangaben');
      var coreText = [entry.component, entry.service].filter(Boolean).join(' ');
      var key = sheetWorkKey(coreText);
      var target;

      if (entry.service === 'Andere' && entry.workNote) {
        var task = normTxt(entry.workNote);
        key = sheetWorkKey(entry.workNote);
        if (!entry.component && teamTasks.has(task)) {
          target = teamTasks.get(task);
          if (!target || !(target.startsWith('B') ? workItems : dItems).some(function (item) { return item.row === Number(target.slice(1)); })) {
            state.unmatched.push('Team-Regel für „Andere“ prüfen: ' + entry.workNote);
            return traceResult(entry, 'Prüfen: ungültige oder widersprüchliche Team-Regel');
          }
        }
        if (/^(?:(?:please )?(?:change|replace) (?:the )?(?:key ?fob battery|battery (?:from|in|of|for) (?:the )?key ?fob)|(?:bitte )?schluesselbatterie (?:wechseln|ersetzen|erneuern))$/.test(task)) {
          key = 'schluesselbatterie ersetzen';
        } else if (/^(?:(?:please )?remove (?:the )?rat ?trap|(?:bitte )?marderschutz entfernen)$/.test(task)) {
          key = 'marderschutz entfernen';
        }
      }

      if (normTxt(entry.component) === 'batterie' && /^(?:Andere|Reparieren)$/i.test(entry.service)) {
        var instruction = normTxt(workText(entry));
        var noPowerRepair = isRepair(entry.service) && normTxt(entry.damage) === 'keine leistung'
          && !joinComments(entry.cardComment, entry.serviceComment, entry.comment);
        if (noPowerRepair || /^(?:(?:please )?(?:re)?charge (?:the )?battery|(?:batterie )?(?:nach)?laden(?: und (?:erneut )?pruefen)?)$/.test(instruction)) {
          key = 'batterie laden und pruefen';
        } else if (/^(?:batterie )?(?:ersetzen|erneuern)$/.test(instruction)) {
          key = 'batterie ersetzen';
        }
      }
      var damageNorm = normTxt(entry.damage);
      var oilLossWork = /(?:^| )(?:getriebe|motor)?oelverlust\b/.test(damageNorm)
        || /(?:^| )(?:getriebe|motor)?oelverlust\b/.test(normTxt(entry.workNote))
        || (/\bgetriebe\b/.test(normTxt(entry.component)) && /\boelverlust\b/.test(normTxt([entry.damage, entry.workNote, entry.service].join(' '))));
      if (oilLossWork && !/\b(?:ersetzen|wechseln|erneuern)\b/.test(normTxt(entry.service))) key = 'oelverlust';
      var field = target || fields.get(key) || fields.get(sheetWorkKey(entry.service));
      if (field) {
        var work = field.startsWith('B');
        var row = Number(field.slice(1));
        (work ? state.workSel : state.dSel)[row] = true;
        (work ? state.autoWork : state.autoD)[row] = true;
        return traceResult(entry, field + (target ? ' (Team-Regel)' : ''));
      }

      var bodyComment = entry.cardComment || entry.serviceComment || (!entry.spare && entry.comment);
      var bodyService = entry.service || entry.title;
      if (entry.component && entry.service === 'Andere'
          && /^(?:spaltmass einstellen|delle druecken|beilackieren|ganzes bauteil lackieren|reparieren|instandsetzen)$/.test(normTxt(entry.workNote))) {
        bodyService = entry.workNote;
      }
      var bodyActs = key === 'smart repair windschutzscheibe' ? [] : detectBodyActionNrs(bodyService, entry.damage, bodyComment);
      if (!bodyActs.length && entry.component && /^(ersetzen|replace)$/i.test(entry.service)) bodyActs.push(5);
      if (bodyActs.length && bodyActs.every(function (nr) { return actions.has(nr); })) {
        var matchedPart = findExactSheetPart(entry.component, coreText);
        if (matchedPart) {
          addOrMergeAutoBodyWork(matchedPart, bodyActs);
          return traceResult(entry, 'Karosserie ' + matchedPart.side + ':' + matchedPart.row + ' Aktionen ' + bodyActs.join(','));
        }
      }

      if (allowedPartner(entry.partner, entry.service) && commissionedPosition(entry)
          && (!entry.valueState || entry.valueState === 'CONFIRMED') && (entry.status || entry.confirmed)) {
        var note = mechanicalNote(entry);
        if (note) {
          if (state.freeMech.some(function (line) { return normTxt(line) === normTxt(note); })) return traceResult(entry, 'Doppelter Freitext');
          var slot = state.freeMech.indexOf('');
          if (slot < 0) {
            traceResult(entry, 'Prüfen: Freitext voll');
            state.unmatched.push('Sonstige Mechanik voll – bitte ergänzen: ' + note);
            return;
          }
          state.freeMech[slot] = note;
          return traceResult(entry, 'D' + (24 + slot));
        }
      }
      traceResult(entry, 'Prüfen: kein Werkstattfeld');
      state.unmatched.push('Keine Zuordnung: ' + entry.title + ' – bitte manuell prüfen.');
    });

    if (state.workSel[12] && workItems.some(function (item) { return item.row === 14; })) {
      state.workSel[14] = true;
      state.autoWork[14] = true;
    }

  }

  function clearVehicle(refId) {
    var dialog = document.getElementById('kva-diagnostic');
    if (dialog) dialog.close();
    state.diagnostic = null;
    state.scanId++;
    var savedRun = loadRunLog(refId);
    Object.assign(state, {
      refId: refId, scanning: false, loadedStock: '', stockId: '', modell: '', vin: '',
      erstzulassung: '', getriebe: '', km: '', kba: '', huStatus: 'unknown', huDueDate: '',
      huDoneDate: '', nach: 'nein', nachDatum: '', liters: '', oilRow: 0,
      carolItems: [], warnings: [], _orderedParts: 0,
      runLog: savedRun,
      statusMode: savedRun ? (savedRun.overall === 'ok' ? 'ok' : (savedRun.overall === 'running' ? 'wait' : 'err')) : '',
      statusMsg: savedRun ? (savedRun.summary || '') : ''
    });
    autoMatchItems([]);
  }

  async function scanAndPopulateFromCarol(force) {
    var refId = kvaCurrentRefurbishmentId();
    if (state.busy || (!force && state.refId === refId && (state.scanning || state.loadedStock))) return;
    clearVehicle(refId);
    if (!refId) {
      state.warnings.push('Bitte einen Carol-Auftrag öffnen.');
      renderHud();
      return;
    }
    var scanId = state.scanId;
    var diagnostic = {
      zeit: new Date().toISOString(), api: 'ausstehend', status: 'läuft', positionen: [], katalogLokal: false,
      geoeffnet: [], typen: Object.create(null)
    };
    state.diagnostic = diagnostic;
    state.scanning = true;
    renderHud();
    try {
      var results = await Promise.allSettled([
        kvaGqlOne('refurbishmentDetails', KVA_DETAILS_QUERY, { id: refId }, 'de-DE'),
        kvaGqlOne('entryCheckPostAuthorization', KVA_ENTRY_CHECK_QUERY, { refurbishmentId: refId }, 'de-DE'),
        syncTeamDictionary()
      ]);
      if (state.scanId !== scanId || kvaCurrentRefurbishmentId() !== refId) return;
      var details = results[0].value && results[0].value.refurbishmentDetails;
      var check = results[1].value && results[1].value.entryCheckPostAuthorization;
      diagnostic.api = ['refurbishmentDetails', 'entryCheckPostAuthorization'].map(function (name, i) {
        return name + ': ' + (results[i].status === 'rejected' ? 'Fehler' : (i === 0 ? details : check) ? 'OK' : 'leer');
      }).join(' | ');
      var vehicle = details && details.vehicle;
      var page = scrapeCarolDom();
      if (details && details.id !== refId) throw new Error('Carol meldet einen anderen Auftrag.');
      var stock = strVal(vehicle && vehicle.stockNumber).toUpperCase();
      var vin = strVal(vehicle && vehicle.vin).toUpperCase();
      if ((stock && page.stockId && stock !== page.stockId) || (vin && page.vin && vin !== page.vin)) {
        throw new Error('Fahrzeugwechsel erkannt. Nach dem Laden bitte neu einlesen.');
      }
      if (!stock && !vin) throw new Error('Carol-API: Fahrzeug nicht bestätigt. Bitte neu einlesen.');
      if (!(stock && page.stockId === stock) && !(vin && page.vin === vin)) {
        state.warnings.push('Carol-Seite noch nicht zugeordnet. HU und weitere Fahrzeugdaten bitte neu einlesen.');
        page = { items: [] };
      } else {
        await readServiceGroups(page, scanId, refId, diagnostic);
        if (state.scanId !== scanId || kvaCurrentRefurbishmentId() !== refId) return;
      }
      if (!check || !Array.isArray(check.items)) state.warnings.push('Nachautorisierung nicht verfügbar. Arbeiten ohne Ersatzteil bitte prüfen.');
      var api = readCarolPositions(details, check, diagnostic);
      var visible = page.items.filter(function (row) {
        return !row.spare || !details.spareParts || (knownMaintenance(row) && /^(bestellt|angeliefert|ordered|delivered)$/i.test(row.spareStatus));
      });
      var previousCount = learnedLabelMap().size;
      var previousCodes = observedCodes;
      var merged = mergeVisiblePositions(api, visible, state.warnings);
      var parsed = selectCarolPositions(merged, state.warnings);
      if (parsed.missingPartner) state.warnings.push('Bei fehlenden Positionen den betreffenden Partner in Carol öffnen und „Neu einlesen“ wählen.');
      state.stockId = stock || page.stockId || '';
      state.vin = vin || page.vin || '';
      state.modell = cleanModelString([vehicle.make, vehicle.model, vehicle.subModel].map(strVal).filter(Boolean).join(' ')) || page.modell || '';
      state.erstzulassung = page.erstzulassung || '';
      state.getriebe = page.getriebe || '';
      state.km = page.km || '';
      state.huStatus = page.huStatus || 'unknown';
      state.huDueDate = page.huDueDate || '';
      state.huDoneDate = page.huDoneDate || '';
      state.nach = state.huStatus === 'failed' ? 'ja' : 'nein';
      state.nachDatum = state.huDueDate;
      state.carolItems = parsed.items;
      state.liters = parsed.liters;
      autoMatchItems(parsed.items);
      state.loadedStock = state.stockId;
      var notices = state.warnings.length + state.unmatched.length;
      diagnostic.status = parsed.items.length + ' erkannt, ' + notices + (notices === 1 ? ' Hinweis' : ' Hinweise');
      if (state.workSel[12]) diagnostic.status += ' | Motoröl B13: ' + (parsed.liters ? parsed.liters + ' L' : 'bitte prüfen');
      try {
        diagnostic.bereiche = pageServiceGroups();
        finishDiagnostic(diagnostic, api, visible);
      } catch (err) {
        diagnostic.status += ' – Diagnose unvollständig';
      }
      if (learnedLabelMap().size > previousCount || Array.from(observedCodes).some(function (code) { return !previousCodes.has(code); })) {
        await syncTeamDictionary();
      }
    } catch (err) {
      diagnostic.status = 'fehlgeschlagen';
      if (state.scanId === scanId) state.warnings.push('Einlesen fehlgeschlagen: ' + err.message);
    } finally {
      if (state.scanId === scanId) {
        state.scanning = false;
        renderHud();
      }
    }
  }

  function currentVehicleReady() {
    return !state.scanning && !!state.loadedStock && state.stockId === state.loadedStock
      && state.refId === kvaCurrentRefurbishmentId();
  }

  function assertCurrentVehicle(stockId) {
    if (!currentVehicleReady() || stockId !== state.loadedStock) {
      throw new Error('Carol-Auftrag nicht mehr eindeutig. Bitte neu einlesen.');
    }
  }

  function callBackend(payload, cb, timeout) {
    var url = getWebAppUrl();
    if (!url) {
      cb({ success: false, message: 'Bitte zuerst die Apps Script Web-App URL in den Einstellungen (⚙) hinterlegen.' });
      return;
    }
    var isTeamSync = payload && payload.action === 'meta' && payload.carolDictionary !== undefined;
    if (!isTeamSync) {
      var sid = extractSheetId(payload && payload.sheetId) || getPersonalSheetId();
      if (!sid) {
        cb({ success: false, code: 'invalid_sheet', message: 'Bitte zuerst ein gültiges persönliches Werkstattauftrag-Sheet in den Einstellungen (⚙) hinterlegen.' });
        return;
      }
      payload.sheetId = sid;
    }
    payload.secret = BRIDGE_SECRET;
    var done = false;
    function finish(res) {
      if (done) return;
      done = true;
      cb(res);
    }
    GM_xmlhttpRequest({
      method: 'POST',
      url: url,
      timeout: timeout > 0 ? timeout : 90000,
      ontimeout: function () { finish({ success: false, message: 'Zeitüberschreitung' }); },
      onabort: function () { finish({ success: false, message: 'Abgebrochen' }); },
      data: JSON.stringify(payload),
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      onload: function (res) {
        try {
          var parsed = JSON.parse(res.responseText);
          finish(parsed);
        } catch (e) {
          finish({ success: false, message: 'Ungültige Server-Antwort (HTTP ' + res.status + ')' });
        }
      },
      onerror: function () {
        finish({ success: false, message: 'Netzwerkfehler beim Aufruf des Apps Script Backends' });
      }
    });
  }

  function validatePersonalSheet(force, cb) {
    var url = getWebAppUrl();
    var rawSheet = getPersonalSheetRaw();
    var sheetId = extractSheetId(rawSheet);
    if (!url) {
      state.sheetValidation = { status: 'error', sheetId: '', sheetName: '', error: 'Web-App URL fehlt in den Einstellungen (⚙).' };
      renderHud();
      if (cb) cb(false);
      return;
    }
    if (!sheetId) {
      state.sheetValidation = {
        status: 'error',
        sheetId: '',
        sheetName: '',
        error: rawSheet ? 'Ungültiger Google-Sheets-Link oder ungültige Sheet-ID.' : 'Persönliches Werkstattauftrag-Sheet fehlt in den Einstellungen (⚙).'
      };
      renderHud();
      if (cb) cb(false);
      return;
    }
    var cached = loadCachedMeta(sheetId);
    if (cached) state.meta = cached;
    state.sheetValidation = {
      status: 'checking',
      sheetId: sheetId,
      sheetName: String(getStored(STORE_SHEET_NAME_KEY, '') || '').trim(),
      error: ''
    };
    renderHud();
    callBackend({ action: force ? 'validateSheet' : 'meta', force: !!force, sheetId: sheetId }, function (res) {
      if (url !== getWebAppUrl() || sheetId !== getPersonalSheetId()) {
        if (cb) cb(false, res);
        return;
      }
      if (res && res.success && res.workItems) {
        if (!res.sheetId || res.sheetId !== sheetId) {
          state.sheetValidation = {
            status: 'error',
            sheetId: sheetId,
            sheetName: '',
            error: !res.sheetId
              ? 'Backend auf v1.8.0 aktualisieren – persönliches Sheet wird noch nicht bestätigt.'
              : 'Zurückgegebenes Sheet stimmt nicht mit dem persönlichen Sheet überein.'
          };
          renderHud();
          if (cb) cb(false, res);
          return;
        }
        state.meta = res;
        setStored(STORE_META_KEY + '_' + sheetId, JSON.stringify(res));
        setStored(STORE_SHEET_NAME_KEY, res.sheetName || '');
        state.sheetValidation = {
          status: 'ok',
          sheetId: res.sheetId,
          sheetName: res.sheetName || res.sheetId,
          error: ''
        };
        if (state.open && state.loadedStock) syncInputsFromDom();
        if (!state.open && state.carolItems.length) {
          autoMatchItems(state.carolItems);
        }
        renderHud();
        if (cb) cb(true, res);
      } else {
        state.sheetValidation = {
          status: 'error',
          sheetId: sheetId,
          sheetName: '',
          error: (res && res.message) || 'Persönliches Sheet konnte nicht geprüft werden.'
        };
        renderHud();
        if (cb) cb(false, res);
      }
    }, 30000);
  }

  function fetchBackendMeta(force, cb) {
    validatePersonalSheet(!!force, cb);
  }

  function b64ToUint8Array(b64) {
    var bin = atob(b64);
    var len = bin.length;
    var bytes = new Uint8Array(len);
    for (var i = 0; i < len; i++) {
      bytes[i] = bin.charCodeAt(i);
    }
    return bytes;
  }

  function setNativeValue(el, value) {
    if (!el) return;
    var proto = Object.getPrototypeOf(el);
    var desc = Object.getOwnPropertyDescriptor(proto, 'value');
    if (desc && desc.set) {
      desc.set.call(el, value);
    } else {
      el.value = value;
    }
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function findButtonByText(regex) {
    var dr = document.getElementById('kva-drawer');
    var els = Array.from(document.querySelectorAll('button, a, [role="button"]'));
    for (var i = 0; i < els.length; i++) {
      if (dr && dr.contains(els[i])) continue;
      var t = String(els[i].textContent || '').replace(/\s+/g, ' ').trim();
      if (regex.test(t)) return els[i];
    }
    return null;
  }

  function waitForElement(finderFn, timeoutMs) {
    return new Promise(function (resolve) {
      var start = Date.now();
      var timer = setInterval(function () {
        var el = finderFn();
        if (el) {
          clearInterval(timer);
          resolve(el);
          return;
        }
        if (Date.now() - start >= timeoutMs) {
          clearInterval(timer);
          resolve(null);
        }
      }, 220);
    });
  }

  function sleep(ms) {
    return new Promise(function (r) { setTimeout(r, ms); });
  }

  async function selectDropdownOption(modalRoot, targetRegex) {
    var selects = modalRoot.querySelectorAll('select');
    for (var s = 0; s < selects.length; s++) {
      var opts = selects[s].options;
      for (var o = 0; o < opts.length; o++) {
        if (targetRegex.test(String(opts[o].text || '').trim())) {
          setNativeValue(selects[s], opts[o].value);
          return true;
        }
      }
    }

    var triggers = modalRoot.querySelectorAll('[role="combobox"], [aria-haspopup="listbox"], [class*="select"], [class*="Select"], [class*="dropdown"], [class*="Dropdown"]');
    for (var t = 0; t < triggers.length; t++) {
      triggers[t].click();
      await sleep(250);
      var allOptions = document.querySelectorAll('[role="option"], li, [class*="option"], [class*="Option"]');
      for (var k = 0; k < allOptions.length; k++) {
        var txt = String(allOptions[k].textContent || '').trim();
        if (targetRegex.test(txt)) {
          allOptions[k].click();
          await sleep(180);
          return true;
        }
      }
    }
    return false;
  }

  async function autoUploadPdfInCarol(pdfB64, fileName, stockId) {
    assertCurrentVehicle(stockId);
    setHudStatus('wait', 'Öffne Carol Dokumenten-Upload für ' + fileName + '…');
    var openUploadBtn = findButtonByText(/dokument\s+hochladen|upload\s+document/i);
    if (!openUploadBtn) {
      throw new Error('Button "Dokument hochladen" auf der Carol-Seite nicht gefunden.');
    }
    openUploadBtn.scrollIntoView({ block: 'center' });
    openUploadBtn.click();

    var fileInput = await waitForElement(function () {
      return document.querySelector('input[type="file"]');
    }, 6000);

    if (!fileInput) {
      throw new Error('Upload-Modal (Datei-Input) hat sich nicht geöffnet.');
    }

    var modal = fileInput.closest('[role="dialog"], [class*="modal"], [class*="Modal"], form') || document.body;
    await sleep(300);

    assertCurrentVehicle(stockId);
    await selectDropdownOption(modal, /^(andere|other)$/i);
    assertCurrentVehicle(stockId);

    var textInputs = modal.querySelectorAll('input[type="text"], input:not([type]), textarea');
    for (var i = 0; i < textInputs.length; i++) {
      var inp = textInputs[i];
      if (inp.type === 'file' || inp.type === 'hidden') continue;
      setNativeValue(inp, 'Werkstattauftrag');
      break;
    }

    var pdfBytes = b64ToUint8Array(pdfB64);
    var fileObj = new File([pdfBytes], fileName, { type: 'application/pdf', lastModified: Date.now() });
    var dt = new DataTransfer();
    dt.items.add(fileObj);
    fileInput.files = dt.files;
    fileInput.dispatchEvent(new Event('input', { bubbles: true }));
    fileInput.dispatchEvent(new Event('change', { bubbles: true }));

    var dropZone = modal.querySelector('[class*="drop"], [class*="Drop"], [class*="upload"], [class*="Upload"]');
    if (dropZone) {
      try {
        var dropEv = new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt });
        dropZone.dispatchEvent(dropEv);
      } catch (eDrop) {}
    }

    await sleep(650);

    var submitBtn = null;
    var modalBtns = modal.querySelectorAll('button, [role="button"]');
    for (var b = 0; b < modalBtns.length; b++) {
      var bTxt = String(modalBtns[b].textContent || '').trim();
      if (/^(hochladen|upload)$/i.test(bTxt)) {
        submitBtn = modalBtns[b];
        break;
      }
    }
    if (!submitBtn) {
      submitBtn = findButtonByText(/^(hochladen|upload)$/i);
    }
    if (!submitBtn) {
      throw new Error('Button "Hochladen" im Modal nicht gefunden.');
    }
    assertCurrentVehicle(stockId);
    submitBtn.click();
    await sleep(1200);
    return true;
  }

  var KVA_ORDERED_STATUS = 'SPARE_PARTS_ORDERED';
  var kvaWorkshopIds = null;
  var kvaRefreshInFlight = null;
  var KVA_ENTRY_CHECK_QUERY = 'query entryCheckPostAuthorization($refurbishmentId: UUID!) {'
    + ' entryCheckPostAuthorization(refurbishmentId: $refurbishmentId) {'
    + ' id state'
    + ' items { id entityId entityType verified'
    + ' values { id sourceType state'
    + ' originalValue { payloadType'
    + ' ... on DamageTypePayload { area subArea partName typeName isSecondaryWheel isImportedFromCat isPA3Damage attribute1Name attribute1Value attribute2Name attribute2Value quantity }'
    + ' ... on DamageImagePayload { imageUrl }'
    + ' ... on DamageServiceNamePayload { name type }'
    + ' ... on VehicleServiceNamePayload { name type }'
    + ' ... on ServiceBudgetPayload { budgetMinorUnits consumableCostMinorUnits sparePartCostMinorUnits laborRateMinorUnits laborTimeHours }'
    + ' ... on ServiceCommentPayload { comment }'
    + ' ... on DamageCancellationPayload { cancelReason cancelComment }'
    + ' ... on ServiceStatePayload { serviceState }'
    + ' ... on PartnerWorkshopConnectionPayload { id }'
    + ' ... on EcCommonPayload { sparePart { status comment lastStatusUpdatedOn } }'
    + ' }'
    + ' proposedValue { payloadType'
    + ' ... on DamageTypePayload { area subArea partName typeName isSecondaryWheel isImportedFromCat isPA3Damage attribute1Name attribute1Value attribute2Name attribute2Value quantity }'
    + ' ... on DamageImagePayload { imageUrl }'
    + ' ... on DamageServiceNamePayload { name type }'
    + ' ... on VehicleServiceNamePayload { name type }'
    + ' ... on ServiceBudgetPayload { budgetMinorUnits consumableCostMinorUnits sparePartCostMinorUnits laborRateMinorUnits laborTimeHours }'
    + ' ... on ServiceCommentPayload { comment }'
    + ' ... on DamageCancellationPayload { cancelReason cancelComment }'
    + ' ... on ServiceStatePayload { serviceState }'
    + ' ... on PartnerWorkshopConnectionPayload { id }'
    + ' ... on EcCommonPayload { sparePart { status comment lastStatusUpdatedOn } }'
    + ' } } } } }';

  function kvaReadAuth() {
    try {
      var raw = localStorage.getItem('authData');
      if (!raw) return null;
      var parsed = JSON.parse(raw);
      if (!parsed || typeof parsed !== 'object') return null;
      return parsed;
    } catch (e) {
      return null;
    }
  }

  function kvaWriteAuth(auth) {
    localStorage.setItem('authData', JSON.stringify(auth));
  }

  function kvaDecodeJwt(token) {
    var part = String(token || '').split('.')[1];
    if (!part) return null;
    try {
      var b64 = part.replace(/-/g, '+').replace(/_/g, '/');
      var pad = b64 + '==='.slice((b64.length + 3) % 4);
      var json = atob(pad);
      try { return JSON.parse(decodeURIComponent(escape(json))); } catch (e2) { return JSON.parse(json); }
    } catch (e) {
      return null;
    }
  }

  function kvaTokenStillValid(token, skewMs) {
    var payload = kvaDecodeJwt(token);
    if (!payload || !payload.exp) return !!token;
    return (Number(payload.exp) * 1000) > (Date.now() + (skewMs || 0));
  }

  async function kvaRefreshAuth() {
    if (kvaRefreshInFlight) return kvaRefreshInFlight;
    kvaRefreshInFlight = (async function () {
      var cur = kvaReadAuth();
      if (!cur || !cur.refresh_token) throw new Error('Carol Login abgelaufen, bitte neu anmelden');
      var body = new URLSearchParams();
      body.set('client_id', 'refurbishment');
      body.set('grant_type', 'refresh_token');
      body.set('refresh_token', cur.refresh_token);
      var headers = { 'Content-Type': 'application/x-www-form-urlencoded', 'Accept': 'application/json' };
      if (cur.access_token) headers.authorization = 'Bearer ' + cur.access_token;
      var res = await fetch('/api/v1/auth/oauth/token', { method: 'POST', headers: headers, body: body.toString() });
      var data = null;
      try { data = await res.json(); } catch (e) { data = null; }
      var tokenObj = (data && data.access_token) ? data : (data && data.result && data.result.access_token ? data.result : null);
      if (!res.ok || !tokenObj) throw new Error('Carol Token konnte nicht erneuert werden, bitte neu anmelden');
      var next = Object.assign({}, cur, tokenObj);
      if (!next.refresh_token) next.refresh_token = cur.refresh_token;
      kvaWriteAuth(next);
      return next;
    })();
    try {
      return await kvaRefreshInFlight;
    } finally {
      kvaRefreshInFlight = null;
    }
  }

  async function kvaEnsureFreshLogin() {
    var auth = kvaReadAuth();
    if (!auth || !auth.access_token) throw new Error('Nicht in Carol eingeloggt');
    if (kvaTokenStillValid(auth.access_token, 90000)) return auth.access_token;
    var next = await kvaRefreshAuth();
    return next.access_token;
  }

  function kvaAssertGql(arr) {
    if (!Array.isArray(arr)) throw new Error('Carol API Antwort ungültig');
    var msgs = [];
    var i;
    var j;
    for (i = 0; i < arr.length; i++) {
      var row = arr[i];
      if (row && Array.isArray(row.errors) && row.errors.length) {
        for (j = 0; j < row.errors.length; j++) msgs.push((row.errors[j] && row.errors[j].message) || 'GraphQL Fehler');
      }
    }
    if (msgs.length) throw new Error(msgs.join('; '));
    return arr;
  }

  async function kvaGqlBatch(ops, retried, language) {
    var token = await kvaEnsureFreshLogin();
    var pageWin = (typeof unsafeWindow !== 'undefined' && unsafeWindow) || window;
    var version = (pageWin.REACT_CFG && pageWin.REACT_CFG.VITE_INFO_VERSION) || 'v4.32.1';
    var res = await fetch('/api/v1/refurbishment-aggregation/graphql', {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        'accept-language': language || 'en-GB',
        'x-carol-frontend-version': version,
        'authorization': 'Bearer ' + token
      },
      body: JSON.stringify(ops)
    });
    if (res.status === 401 && !retried) {
      await kvaRefreshAuth();
      return kvaGqlBatch(ops, true, language);
    }
    if (!res.ok) throw new Error('Carol API HTTP ' + res.status);
    return kvaAssertGql(await res.json());
  }

  async function kvaGqlOne(operationName, query, variables, language) {
    var arr = await kvaGqlBatch([{ operationName: operationName, variables: variables, query: query }], false, language);
    return arr[0] && arr[0].data;
  }

  function kvaCurrentRefurbishmentId() {
    var m = location.pathname.match(/\/refurbishment\/([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i);
    return m ? m[1] : '';
  }

  async function kvaUserWorkshops(fields) {
    var auth = kvaReadAuth();
    var payload = kvaDecodeJwt(auth && auth.access_token);
    var userId = payload && (payload.user_uuid || payload.userUuid || payload.sub);
    if (!userId) throw new Error('Carol Benutzer konnte nicht gelesen werden');
    var data = await kvaGqlOne(
      'user',
      'query user($id: UUID!) { user(id: $id) { userPartnerWorkshopConnections { ' + fields + ' } } }',
      { id: userId }
    );
    return (data && data.user && data.user.userPartnerWorkshopConnections) || [];
  }

  async function kvaLoadWorkshopIds() {
    if (kvaWorkshopIds && kvaWorkshopIds.length) return kvaWorkshopIds;
    var conns = await kvaUserWorkshops('mainWorkshop { branchId }');
    var ids = [];
    var i;
    for (i = 0; i < conns.length; i++) {
      var branchNum = Number(conns[i] && conns[i].mainWorkshop && conns[i].mainWorkshop.branchId);
      if (isFinite(branchNum) && branchNum > 0 && ids.indexOf(branchNum) === -1) ids.push(branchNum);
    }
    if (!ids.length) throw new Error('Keine Carol Werkstatt am Login gefunden');
    kvaWorkshopIds = ids;
    return ids;
  }

  async function kvaResolveRefurbishmentId(stockId) {
    var direct = kvaCurrentRefurbishmentId();
    if (direct) return direct;
    var sid = String(stockId || '').trim().toUpperCase();
    if (!sid) throw new Error('Carol Auftrag auf dieser Seite nicht erkannt');
    var workshops = await kvaLoadWorkshopIds();
    var ov = await kvaGqlOne(
      'refurbishmentOverview',
      'query refurbishmentOverview($page: Int!, $pageSize: Int!, $filter: RefurbishmentOverviewFilter!) { refurbishmentOverview(page: $page, pageSize: $pageSize, filter: $filter) { items { id } } }',
      { page: 0, pageSize: 5, filter: { stockNumbers: [sid], mainWorkshopIds: workshops } }
    );
    var item = ov && ov.refurbishmentOverview && ov.refurbishmentOverview.items && ov.refurbishmentOverview.items[0];
    if (!item || !item.id) throw new Error('Auftrag in Carol nicht gefunden');
    return item.id;
  }

  function kvaEffectiveVal(item) {
    var vals = item.values || [];
    var pa = vals.find(function (v) { return v.sourceType === 'POST_AUTHORIZATION' && v.proposedValue; });
    if (pa) return { payload: pa.proposedValue, state: pa.state };
    var auth = vals.find(function (v) { return v.sourceType === 'AUTHORIZATION' && v.proposedValue; });
    if (auth) return { payload: auth.proposedValue, state: auth.state };
    var ecVal = vals.find(function (v) { return v.sourceType === 'ENTRY_CHECK'; });
    if (ecVal) {
      if (item.verified && ecVal.proposedValue) return { payload: ecVal.proposedValue, state: ecVal.state };
      if (ecVal.originalValue) return { payload: ecVal.originalValue, state: ecVal.state };
      if (ecVal.proposedValue) return { payload: ecVal.proposedValue, state: ecVal.state };
    }
    return null;
  }

  function kvaCleanProposed(payload, spareStatus) {
    if (!payload) return null;
    var pt = payload.payloadType;
    if (pt === 'VEHICLE_SERVICE_NAME' || pt === 'DAMAGE_SERVICE_NAME') return { payloadType: pt, name: payload.name, type: payload.type };
    if (pt === 'SERVICE_BUDGET') {
      var budget = { payloadType: pt, budgetMinorUnits: payload.budgetMinorUnits };
      if (payload.consumableCostMinorUnits !== undefined && payload.consumableCostMinorUnits !== null) {
        budget.consumableCostMinorUnits = payload.consumableCostMinorUnits;
        budget.sparePartCostMinorUnits = payload.sparePartCostMinorUnits;
        budget.laborTimeHours = payload.laborTimeHours;
        budget.laborRateMinorUnits = payload.laborRateMinorUnits;
      }
      return budget;
    }
    if (pt === 'SERVICE_COMMENT') return { payloadType: pt, comment: payload.comment == null ? null : payload.comment };
    if (pt === 'SERVICE_STATE') return { payloadType: pt, serviceState: payload.serviceState };
    if (pt === 'PARTNER_WORKSHOP_CONNECTION') return { payloadType: pt, id: payload.id };
    if (pt === 'DAMAGE_TYPE') {
      var base = { payloadType: pt, area: payload.area, subArea: payload.subArea, partName: payload.partName, typeName: payload.typeName, isSecondaryWheel: payload.isSecondaryWheel };
      if (payload.isPA3Damage) {
        base.isPA3Damage = true;
        base.quantity = payload.quantity;
        if (payload.attribute1Name) { base.attribute1Name = payload.attribute1Name; base.attribute1Value = payload.attribute1Value; }
        if (payload.attribute2Name) { base.attribute2Name = payload.attribute2Name; base.attribute2Value = payload.attribute2Value; }
      }
      return base;
    }
    if (pt === 'DAMAGE_IMAGE') return { payloadType: pt, imageUrl: payload.imageUrl == null ? null : payload.imageUrl };
    if (pt === 'DAMAGE_CANCELLATION') return { payloadType: pt, cancelComment: payload.cancelComment == null ? null : payload.cancelComment, cancelReason: payload.cancelReason == null ? null : payload.cancelReason };
    if (pt === 'EC_COMMON_PAYLOAD') {
      return {
        payloadType: pt,
        sparePart: payload.sparePart ? {
          status: spareStatus || payload.sparePart.status,
          comment: payload.sparePart.comment == null ? null : payload.sparePart.comment,
          lastStatusUpdateOn: null
        } : null
      };
    }
    return null;
  }

  function kvaSparePastOrder(status) {
    var s = String(status || '').toUpperCase();
    return s === 'SPARE_PARTS_ORDERED' || s === 'ORDERED'
      || s === 'SPARE_PARTS_DELIVERED' || s === 'DELIVERED'
      || s === 'SPARE_PARTS_HANDED_OUT' || s === 'HANDED_OUT';
  }

  async function autoSetPartsOrderedInCarol(stockId) {
    assertCurrentVehicle(stockId);
    setHudStatus('wait', 'Setze Ersatzteile per Carol-API auf Bestellt…');
    var refId = await kvaResolveRefurbishmentId(stockId);
    var pa = await kvaGqlOne('entryCheckPostAuthorization', KVA_ENTRY_CHECK_QUERY, { refurbishmentId: refId });
    var ec = pa && pa.entryCheckPostAuthorization;
    if (!ec || !ec.id) throw new Error('Nachautorisierung ist auf diesem Auftrag nicht offen');
    var byEntity = {};
    var items = ec.items || [];
    var i;
    for (i = 0; i < items.length; i++) {
      var item = items[i];
      if (!item || !item.entityId) continue;
      if (item.entityType !== 'SERVICE' && item.entityType !== 'DAMAGE') continue;
      if (!byEntity[item.entityId]) byEntity[item.entityId] = [];
      byEntity[item.entityId].push(item);
    }
    var updateBatches = [];
    var createBatches = [];
    var spareCount = 0;
    var changedCount = 0;
    Object.keys(byEntity).forEach(function (entityId) {
      var entityItems = byEntity[entityId];
      var effMap = {};
      var n;
      for (n = 0; n < entityItems.length; n++) {
        var eff = kvaEffectiveVal(entityItems[n]);
        if (eff && eff.payload && eff.payload.payloadType) effMap[eff.payload.payloadType] = { item: entityItems[n], payload: eff.payload, state: eff.state };
      }
      var ecCommon = effMap.EC_COMMON_PAYLOAD;
      if (!ecCommon || !ecCommon.payload.sparePart) return;
      var declined = false;
      Object.keys(effMap).forEach(function (pt) {
        var info = effMap[pt];
        if (info.state === 'DECLINED' && info.payload.payloadType !== 'DAMAGE_CANCELLATION') declined = true;
      });
      if (declined) return;
      spareCount++;
      if (kvaSparePastOrder(ecCommon.payload.sparePart.status)) return;
      changedCount++;
      var hasPostAuth = false;
      for (n = 0; n < entityItems.length; n++) {
        var vals = entityItems[n].values || [];
        var v;
        for (v = 0; v < vals.length; v++) {
          var pv = vals[v].proposedValue;
          if (vals[v].sourceType === 'POST_AUTHORIZATION' && pv && pv.payloadType !== 'DAMAGE_CUSTOMER_DISPLAY') hasPostAuth = true;
        }
      }
      if (hasPostAuth) {
        var updates = [];
        Object.keys(effMap).forEach(function (pt) {
          if (pt === 'DAMAGE_CUSTOMER_DISPLAY') return;
          var info = effMap[pt];
          var paVal = (info.item.values || []).find(function (row) { return row.sourceType === 'POST_AUTHORIZATION'; });
          var proposedValue = kvaCleanProposed(info.payload, KVA_ORDERED_STATUS);
          if (paVal && proposedValue) updates.push({ id: paVal.id, value: { state: 'CONFIRMED', proposedValue: proposedValue } });
        });
        if (updates.length) updateBatches.push(updates);
      } else {
        var creates = [];
        Object.keys(effMap).forEach(function (pt) {
          if (pt === 'DAMAGE_CUSTOMER_DISPLAY') return;
          var info = effMap[pt];
          var proposedValue = kvaCleanProposed(info.payload, KVA_ORDERED_STATUS);
          if (proposedValue) creates.push({ entryCheckItemId: info.item.id, sourceType: 'POST_AUTHORIZATION', state: 'CONFIRMED', proposedValue: proposedValue });
        });
        if (creates.length) createBatches.push(creates);
      }
    });
    if (!spareCount) throw new Error('Keine Ersatzteile auf diesem Auftrag');
    assertCurrentVehicle(stockId);
    if (updateBatches.length) {
      await kvaGqlBatch(updateBatches.map(function (inputs) {
        return {
          operationName: 'updateEntryCheckItemValues',
          variables: { inputs: inputs },
          query: 'mutation updateEntryCheckItemValues($inputs: [EntryCheckItemValueUpdateEntryInput!]!) { updateEntryCheckItemValues(inputs: $inputs) { id state } }'
        };
      }), false);
    }
    if (createBatches.length) {
      assertCurrentVehicle(stockId);
      await kvaGqlBatch(createBatches.map(function (inputs) {
        return {
          operationName: 'createEntryCheckItemValues',
          variables: { inputs: inputs },
          query: 'mutation createEntryCheckItemValues($inputs: [EntryCheckItemValueCreateInput!]!) { createEntryCheckItemValues(inputs: $inputs) { id state } }'
        };
      }), false);
    }
    assertCurrentVehicle(stockId);
    setHudStatus('wait', 'Schließe die Nachautorisierung ab…');
    await kvaGqlOne(
      'postAuthorizeEntryCheck',
      'mutation postAuthorizeEntryCheck($id: UUID!) { postAuthorizeEntryCheck(id: $id) { id state refurbishment { id state } } }',
      { id: ec.id }
    );
    try { sessionStorage.removeItem(STORE_AUTO_PARTS_KEY); } catch (e2) {}
    return changedCount;
  }

  function isOilMitgeliefert(oilRow) {
    return Number(oilRow) === 41;
  }

  function isSpecificOilSelected() {
    return Number(state.oilRow) >= 29 && Number(state.oilRow) <= 40;
  }

  function isOilLitersRequired() {
    return isSpecificOilSelected();
  }

  function hasValidLiters() {
    var raw = String(state.liters || '').replace(',', '.').trim();
    return /^\d{1,2}(?:\.\d{1,2})?$/.test(raw) && Number(raw) > 0;
  }

  async function runFullAutomation() {
    if (state.busy) return;
    syncInputsFromDom();

    if (!profileReady()) {
      state.showSettings = true;
      renderHud();
      var cfgErr = !getWebAppUrl()
        ? 'Web-App URL fehlt – bitte zuerst in den Einstellungen (⚙) eintragen.'
        : !getOrderer()
          ? 'Bestellername fehlt – bitte zuerst in den Einstellungen (⚙) eintragen.'
          : !getPersonalSheetId()
            ? 'Persönliches Werkstattauftrag-Sheet fehlt oder Link ist ungültig – bitte in ⚙ prüfen.'
            : (state.sheetValidation.error || 'Persönliches Sheet wurde noch nicht erfolgreich geprüft – bitte in ⚙ prüfen.');
      setHudStatus('err', cfgErr);
      return;
    }

    if (!currentVehicleReady()) {
      setHudStatus('err', 'Bitte den aktuellen Carol-Auftrag neu einlesen.');
      return;
    }
    if (!state.stockId || !state.modell || !state.vin) {
      setHudStatus('err', 'Stock ID, Modell und VIN sind Pflichtfelder.');
      return;
    }

    var oilChangeChecked = !!(state.workSel[12] || state.workSel[14]);
    if (oilChangeChecked && !(Number(state.oilRow) >= 29 && Number(state.oilRow) <= 41)) {
      var oilEl = document.getElementById('kva-in-oil');
      if (oilEl) {
        oilEl.style.borderColor = '#f85149';
        oilEl.focus();
      }
      setHudStatus('err', '⚠️ Motorölwechsel ist ausgewählt – bitte zuerst ein Öl auswählen!');
      return;
    }

    if ((isOilLitersRequired() || state.liters) && !hasValidLiters()) {
      var litEl = document.getElementById('kva-in-lit');
      if (litEl) {
        litEl.style.borderColor = '#f85149';
        litEl.focus();
      }
      setHudStatus('err', '⚠️ Bitte Füllmenge (Liter) eintragen! Ohne Füllmenge erscheint #N/A auf dem Werkstattauftrag.');
      return;
    }

    if (state.nach === 'ja' && !state.nachDatum) {
      var ndEl = document.getElementById('kva-in-nachdatum');
      if (ndEl) {
        ndEl.style.borderColor = '#f85149';
        ndEl.focus();
      }
      setHudStatus('err', '⚠️ Nachuntersuchung Ja ist aktiv – bitte das Nachuntersuchungs-Datum eintragen!');
      return;
    }

    var runUeb = effectiveRunUebertrag();
    var sheetId = getPersonalSheetId();
    var orderer = getOrderer();
    var run = {
      refId: state.refId,
      stockId: state.stockId,
      orderer: orderer,
      sheetId: sheetId,
      sheetName: state.sheetValidation.sheetName || sheetId,
      startedAt: nowTimeStamp(),
      finishedAt: '',
      updatedAt: Date.now(),
      overall: 'running',
      summary: 'Verarbeitung läuft…',
      steps: buildRunSteps({
        runUebertrag: runUeb,
        orderReifenSeng: state.orderReifenSeng,
        orderN4Parts: state.orderN4Parts,
        autoUploadPdf: state.autoUploadPdf,
        autoOrderParts: state.autoOrderParts
      })
    };
    updateRunStep(run, 'sheet_pdf', 'running', 'Schreibe persönliches Sheet & exportiere PDF…');
    updateRunStep(run, 'drive', 'running', 'Warte auf PDF-Export…');
    if (runUeb) updateRunStep(run, 'nachtrag', 'running', 'Wird im Backend ausgeführt…');
    state.runLog = run;
    saveRunLog(run);

    state.busy = true;
    state._runPromise = null;
    renderHud();
    setHudStatus('wait', 'Erstelle Reparaturauftrag im persönlichen Sheet & speichere ' + state.stockId + '.pdf im Drive…');

    var payload = {
      action: 'create',
      sheetId: sheetId,
      orderer: orderer,
      stockId: state.stockId,
      modell: state.modell,
      vin: state.vin,
      erstzulassung: state.erstzulassung,
      getriebe: state.getriebe,
      km: state.km,
      kba: state.kba,
      workRows: Object.keys(state.workSel).map(Number),
      dRows: Object.keys(state.dSel).map(Number),
      oilRow: Number(state.oilRow) || 0,
      liters: state.liters,
      freeMech: state.freeMech.filter(Boolean),
      freeParts: state.freeParts.filter(Boolean),
      bodyWorks: state.bodyWorks.map(function (b) {
        return { side: b.side, row: b.row, actions: b.actions, label: b.label || '' };
      }),
      nach: state.nach,
      nachDatum: state.nachDatum,
      runUebertrag: runUeb,
      orderReifenSeng: !!state.orderReifenSeng,
      orderN4Parts: !!state.orderN4Parts
    };

    callBackend(payload, function (res) {
      state._runPromise = (async function () {
        if (!res || !res.success) {
          updateRunStep(run, 'sheet_pdf', 'err', (res && res.message) || 'Backend-Fehler');
          run.steps.forEach(function (s) {
            if (s.status === 'pending' || s.status === 'running') {
              updateRunStep(run, s.id, 'open', 'Nicht ausgeführt wegen Vorfehler');
            }
          });
          var failOutcome = evaluateRunOutcome(run);
          run.overall = failOutcome.overall;
          run.summary = 'Backend-Fehler: ' + ((res && res.message) || 'Unbekannt');
          run.finishedAt = nowTimeStamp();
          run.updatedAt = Date.now();
          saveRunLog(run);
          state.busy = false;
          renderHud();
          setHudStatus('err', run.summary);
          return;
        }

        if (res.sheetName) run.sheetName = res.sheetName;
        updateRunStep(run, 'sheet_pdf', 'ok', res.fileName || (payload.stockId + '.pdf'));

        if (res.driveSaved === false) {
          updateRunStep(run, 'drive', 'err', 'Drive-Upload fehlgeschlagen' + (res.driveError ? ': ' + res.driveError : ''));
        } else {
          updateRunStep(run, 'drive', 'ok', (res.fileName || (payload.stockId + '.pdf')) + ' im Drive gespeichert');
        }

        if (runUeb) {
          if (res.uebertrag && res.uebertrag.success) {
            updateRunStep(run, 'nachtrag', 'ok', res.uebertrag.message || ('Zeile ' + res.uebertrag.row));
          } else {
            updateRunStep(run, 'nachtrag', 'err', 'Übertrag fehlgeschlagen' + (res.uebertrag && res.uebertrag.message ? ': ' + res.uebertrag.message : ''));
          }
        }

        if (state.orderReifenSeng) {
          updateRunStep(run, 'seng', 'open', 'Reifen-Seng-Automation folgt in v1.9.0 – bitte manuell prüfen');
        }

        if (state.orderN4Parts) {
          updateRunStep(run, 'n4parts', 'open', 'N4Parts-Warenkorb-Automation folgt in v2.0.0 – bitte manuell prüfen');
        }

        run.updatedAt = Date.now();
        saveRunLog(run);
        renderHud();

        if (state.autoUploadPdf) {
          updateRunStep(run, 'carol_pdf', 'running', 'Lade ' + res.fileName + ' in Carol hoch…');
          run.updatedAt = Date.now();
          saveRunLog(run);
          renderHud();
          setHudStatus('wait', 'Lade ' + res.fileName + ' automatisch in Carol hoch…');
          try {
            if (!res.pdfB64) throw new Error('Keine PDF-Daten vom Backend erhalten');
            await autoUploadPdfInCarol(res.pdfB64, res.fileName, payload.stockId);
            updateRunStep(run, 'carol_pdf', 'ok', res.fileName + ' in Carol hochgeladen');
          } catch (uploadErr) {
            updateRunStep(run, 'carol_pdf', 'err', (uploadErr && uploadErr.message) || String(uploadErr));
          }
          run.updatedAt = Date.now();
          saveRunLog(run);
          renderHud();
        }

        if (state.autoOrderParts) {
          updateRunStep(run, 'carol_parts', 'running', 'Setze Ersatzteile per API auf Bestellt…');
          run.updatedAt = Date.now();
          saveRunLog(run);
          renderHud();
          setHudStatus('wait', 'Setze Ersatzteile per API auf Bestellt und schließe ab…');
          try {
            var ordered = await autoSetPartsOrderedInCarol(payload.stockId);
            state._orderedParts = ordered;
            updateRunStep(
              run,
              'carol_parts',
              'ok',
              ordered ? (ordered + ' Ersatzteil(e) auf Bestellt gesetzt') : 'Nachautorisierung abgeschlossen'
            );
          } catch (partsErr) {
            updateRunStep(run, 'carol_parts', 'err', (partsErr && partsErr.message) || String(partsErr));
          }
          run.updatedAt = Date.now();
          saveRunLog(run);
          renderHud();
        }

        var outcome = evaluateRunOutcome(run);
        run.overall = outcome.overall;
        run.summary = outcome.summary;
        run.finishedAt = nowTimeStamp();
        run.updatedAt = Date.now();
        saveRunLog(run);

        state.busy = false;
        renderHud();
        setHudStatus(run.overall === 'ok' ? 'ok' : 'err', run.summary);
      })();
    }, 120000);
  }

  function openDiagnostic() {
    if (state.scanning || state.busy || document.getElementById('kva-diagnostic')) return;
    var dialog = document.createElement('dialog');
    dialog.id = 'kva-diagnostic';
    dialog.setAttribute('aria-labelledby', 'kva-diagnostic-title');
    dialog.innerHTML = '<div class="kva-head"><strong id="kva-diagnostic-title" class="kva-title">⚡ Carol-Diagnose</strong>'
      + '<button type="button" class="kva-ibtn" id="kva-debug-close" aria-label="Schließen">✕</button></div>'
      + '<p><a href="https://docs.google.com/spreadsheets/d/150-h_CCq6itCwKTirLPef3rG4mUsAfQbgEjrVasF3ZU/edit#gid=0" target="_blank" rel="noopener noreferrer" style="color:#79c0ff">Team-Datenbank öffnen</a> · Bericht ohne Fahrzeugdaten, Kommentare oder Anmeldedaten.</p>'
      + '<textarea aria-label="Diagnosebericht" readonly spellcheck="false"></textarea>'
      + '<div class="kva-debug-actions"><span role="status" aria-live="polite"></span>'
      + '<button type="button" class="kva-ibtn" id="kva-debug-sync">Team abgleichen</button>'
      + '<button type="button" class="kva-ibtn" id="kva-debug-reset">Lokal löschen</button>'
      + '<button type="button" class="kva-ibtn" id="kva-debug-copy">Alles kopieren</button></div>';
    var text = dialog.querySelector('textarea');
    var status = dialog.querySelector('[role="status"]');
    text.value = diagnosticText();
    dialog.querySelector('#kva-debug-close').addEventListener('click', function () { dialog.close(); });
    dialog.addEventListener('close', function () { dialog.remove(); }, { once: true });
    dialog.querySelector('#kva-debug-sync').addEventListener('click', async function () {
      this.disabled = true;
      status.textContent = 'Abgleich läuft …';
      await syncTeamDictionary();
      this.disabled = false;
      text.value = diagnosticText();
      status.textContent = teamStatus + '. Auftrag ggf. neu einlesen.';
    });
    dialog.querySelector('#kva-debug-reset').addEventListener('click', function () {
      if (!window.confirm('Nur lokal gelernte, noch nicht übernommene Begriffe löschen? Die Team-Datenbank bleibt unverändert.')) return;
      learnedLabelMap().clear();
      saveLearnedLabels();
      text.value = diagnosticText();
      status.textContent = 'Lokale Begriffe gelöscht. Bitte neu einlesen.';
    });
    dialog.querySelector('#kva-debug-copy').addEventListener('click', async function () {
      if (state.refId !== kvaCurrentRefurbishmentId()) {
        dialog.close();
        return;
      }
      try {
        await navigator.clipboard.writeText(text.value);
        status.textContent = 'Bericht kopiert.';
      } catch (err) {
        text.focus();
        text.select();
        status.textContent = 'Text markiert – mit Strg+C kopieren.';
      }
    });
    document.body.appendChild(dialog);
    dialog.showModal();
  }

  function injectStyles() {
    if (document.getElementById('kva-carol-hud-styles')) return;
    var st = document.createElement('style');
    st.id = 'kva-carol-hud-styles';
    st.textContent = ''
      + '#kva-fab{position:fixed;bottom:20px;right:20px;z-index:2147483640;display:flex;align-items:center;gap:8px;'
      + 'padding:11px 18px;border-radius:999px;background:linear-gradient(180deg,#f2cc60 0%,#e3b341 100%);'
      + 'color:#0d1117;font:700 13.5px/1 "Segoe UI",system-ui,sans-serif;border:1px solid #f2cc60;'
      + 'box-shadow:0 8px 26px rgba(0,0,0,.45);cursor:pointer;user-select:none;}'
      + '#kva-fab:hover{filter:brightness(1.06);transform:translateY(-1px);}'
      + '#kva-drawer{position:fixed;top:0;right:0;bottom:0;width:560px;max-width:96vw;z-index:2147483645;'
      + 'background:#0c1017;color:#eef2f7;border-left:1px solid #283246;box-shadow:-12px 0 38px rgba(0,0,0,.55);'
      + 'font:13px/1.4 "Segoe UI",system-ui,sans-serif;display:none;flex-direction:column;}'
      + '#kva-drawer.open{display:flex;}'
      + '.kva-head{display:flex;align-items:center;gap:10px;padding:12px 16px;background:#121824;border-bottom:1px solid #283246;}'
      + '.kva-title{font-size:15px;font-weight:800;color:#f2cc60;letter-spacing:.3px;flex:1;}'
      + '#kva-btn-debug{font:inherit;background:transparent;color:inherit;cursor:pointer;border:1px solid transparent;border-radius:6px;padding:4px;margin:-4px 0 -4px -4px;}'
      + '#kva-btn-debug:hover,#kva-btn-debug:focus-visible{border-color:#f2cc60;background:#283246;}'
      + '#kva-btn-debug:disabled{opacity:.55;cursor:wait;}'
      + '#kva-diagnostic{width:min(850px,94vw);max-height:92vh;margin:auto;padding:0;background:#0c1017;color:#eef2f7;border:1px solid #394860;border-radius:12px;font:13px/1.5 "Segoe UI",system-ui,sans-serif;}'
      + '#kva-diagnostic::backdrop{background:rgba(0,0,0,.65);}'
      + '#kva-diagnostic p{margin:12px 16px;color:#b4c2d6;}'
      + '#kva-diagnostic textarea{display:block;box-sizing:border-box;width:calc(100% - 32px);height:55vh;margin:0 16px;padding:12px;border:1px solid #283246;border-radius:8px;color:#deebff;background:#090c11;resize:vertical;font:12px/1.6 Consolas,monospace;}'
      + '#kva-diagnostic .kva-debug-actions{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;padding:14px 16px;color:#f2cc60;}'
      + '#kva-diagnostic .kva-debug-actions span{flex:1;}'
      + '#kva-debug-sync,#kva-debug-reset{padding:9px 12px;white-space:nowrap;}'
      + '#kva-debug-copy{background:#f2cc60;color:#0d1117;padding:9px 16px;white-space:nowrap;}'
      + '.kva-ibtn{background:#1b2333;border:1px solid #2d3a52;color:#eef2f7;border-radius:7px;padding:5px 10px;font-size:12px;font-weight:600;cursor:pointer;}'
      + '.kva-ibtn:hover{border-color:#f2cc60;color:#f2cc60;}'
      + '.kva-body{flex:1;overflow-y:auto;padding:14px 16px 24px;}'
      + '.kva-sec{background:#121824;border:1px solid #232d40;border-radius:10px;padding:12px;margin-bottom:12px;}'
      + '.kva-sec h4{margin:0 0 8px;font-size:11.5px;text-transform:uppercase;letter-spacing:.8px;color:#f2cc60;display:flex;justify-content:space-between;align-items:center;}'
      + '.kva-grid2{display:grid;grid-template-columns:1fr 1fr;gap:8px;}'
      + '.kva-grid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;}'
      + '.kva-fld label{display:block;font-size:11px;color:#93a1b5;margin-bottom:3px;}'
      + '.kva-fld input,.kva-fld select{width:100%;background:#090c11;border:1px solid #283246;color:#eef2f7;border-radius:6px;padding:6px 8px;font-size:12.5px;outline:none;}'
      + '.kva-fld input:focus,.kva-fld select:focus{border-color:#f2cc60;}'
      + '.kva-chks{display:grid;grid-template-columns:1fr 1fr;gap:4px 8px;max-height:210px;overflow-y:auto;padding-right:4px;}'
      + '.kva-chk{display:flex;align-items:center;gap:6px;padding:4px 6px;border-radius:6px;font-size:12px;cursor:pointer;border:1px solid transparent;user-select:none;}'
      + '.kva-chk:hover{background:#1a2232;}'
      + '.kva-chk.on{background:rgba(242,204,96,.12);border-color:rgba(242,204,96,.35);}'
      + '.kva-chk.auto{background:rgba(63,185,80,.14);border-color:rgba(63,185,80,.45);}'
      + '.kva-chk input{accent-color:#f2cc60;width:14px;height:14px;margin:0;cursor:pointer;}'
      + '.kva-pill{font-size:10px;padding:1px 6px;border-radius:99px;background:rgba(63,185,80,.2);color:#56d364;margin-left:auto;font-weight:700;}'
      + '.kva-pill.err{background:rgba(248,81,73,.2);color:#f85149;}'
      + '.kva-items{list-style:none;margin:0;padding:0;max-height:130px;overflow-y:auto;}'
      + '.kva-items li{padding:5px 7px;border-bottom:1px dashed #232d40;font-size:12px;}'
      + '.kva-items li:last-child{border-bottom:0;}'
      + '.kva-bw-list{list-style:none;margin:8px 0 0;padding:0;}'
      + '.kva-bw-list li{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:6px 8px;border-radius:6px;background:#171f2e;border:1px solid #283246;margin-bottom:5px;font-size:12px;}'
      + '.kva-bw-list li.auto{border-color:rgba(63,185,80,.55);background:rgba(63,185,80,.1);}'
      + '.kva-bw-del{background:transparent;border:0;color:#f85149;font-size:16px;cursor:pointer;line-height:1;}'
      + '.kva-foot{padding:12px 16px;background:#121824;border-top:1px solid #283246;display:flex;flex-direction:column;gap:8px;}'
      + '.kva-cta{width:100%;padding:11px 14px;border-radius:9px;border:none;background:linear-gradient(180deg,#f2cc60 0%,#e3b341 100%);color:#0d1117;font-weight:800;font-size:13.5px;cursor:pointer;}'
      + '.kva-cta:disabled{opacity:.5;cursor:not-allowed;}'
      + '.kva-status{padding:8px 10px;border-radius:7px;font-size:12px;display:none;}'
      + '.kva-status.show{display:block;}'
      + '.kva-status.wait{background:rgba(88,166,255,.14);border:1px solid rgba(88,166,255,.4);color:#58a6ff;}'
      + '.kva-status.ok{background:rgba(63,185,80,.14);border:1px solid rgba(63,185,80,.4);color:#56d364;}'
      + '.kva-status.err{background:rgba(248,81,73,.14);border:1px solid rgba(248,81,73,.4);color:#f85149;}'
      + '.kva-profile-bar{display:flex;flex-wrap:wrap;align-items:center;gap:6px 12px;padding:8px 16px;background:#0f1520;border-bottom:1px solid #232d40;font-size:11.5px;color:#b4c2d6;}'
      + '.kva-profile-bar b{color:#eef2f7;}'
      + '.kva-pill.warn{background:rgba(242,204,96,.2);color:#f2cc60;}'
      + '.kva-pill.wait{background:rgba(88,166,255,.2);color:#58a6ff;}'
      + '.kva-sum-grid{display:grid;grid-template-columns:110px 1fr;gap:4px 8px;font-size:12px;}'
      + '.kva-sum-grid dt{color:#93a1b5;margin:0;}'
      + '.kva-sum-grid dd{color:#eef2f7;margin:0;word-break:break-word;}'
      + '.kva-prog-track{height:8px;border-radius:99px;background:#1b2333;overflow:hidden;border:1px solid #283246;margin:6px 0 8px;}'
      + '.kva-prog-fill{height:100%;background:linear-gradient(90deg,#56d364 0%,#3fb950 100%);transition:width .2s ease;}'
      + '.kva-prog-fill.err{background:linear-gradient(90deg,#f85149 0%,#da3633 100%);}'
      + '.kva-prog-fill.open{background:linear-gradient(90deg,#f2cc60 0%,#d29922 100%);}'
      + '.kva-prog-fill.running{background:linear-gradient(90deg,#58a6ff 0%,#1f6feb 100%);}'
      + '.kva-log-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:4px;}'
      + '.kva-log-list li{display:flex;align-items:flex-start;gap:6px;padding:5px 7px;border-radius:6px;background:#0e141f;border:1px solid #232d40;font-size:11.5px;}'
      + '.kva-log-time{font-family:Consolas,monospace;color:#93a1b5;white-space:nowrap;}'
      + '.kva-log-badge{font-size:10px;font-weight:700;padding:1px 6px;border-radius:99px;white-space:nowrap;}'
      + '.kva-log-badge.ok{background:rgba(63,185,80,.2);color:#56d364;}'
      + '.kva-log-badge.err{background:rgba(248,81,73,.2);color:#f85149;}'
      + '.kva-log-badge.open{background:rgba(242,204,96,.2);color:#f2cc60;}'
      + '.kva-log-badge.running{background:rgba(88,166,255,.2);color:#58a6ff;}'
      + '.kva-log-badge.pending{background:#1b2333;color:#93a1b5;}'
      + '.kva-chk.locked{opacity:.85;}';
    (document.head || document.documentElement).appendChild(st);
  }

  function ensureDom() {
    if (!document.body) return;
    injectStyles();
    if (!document.getElementById('kva-fab')) {
      var fab = document.createElement('button');
      fab.id = 'kva-fab';
      fab.type = 'button';
      fab.innerHTML = '<span>⚡ KVA Auftrag</span>';
      fab.addEventListener('click', function () {
        if (state.open) syncInputsFromDom();
        state.open = !state.open;
        if (state.open) {
          if (profileMissing()) state.showSettings = true;
          else if (state.sheetValidation.status === 'idle') validatePersonalSheet(false);
          scanAndPopulateFromCarol(false);
        }
        renderHud();
      });
      document.body.appendChild(fab);
    }
    if (!document.getElementById('kva-drawer')) {
      var dr = document.createElement('aside');
      dr.id = 'kva-drawer';
      document.body.appendChild(dr);
      renderHud();
    }
  }

  function setHudStatus(mode, msg) {
    state.statusMode = mode || '';
    state.statusMsg = msg || '';
    var el = document.getElementById('kva-status-box');
    if (!el) return;
    if (!mode) {
      el.className = 'kva-status';
      el.textContent = '';
      return;
    }
    el.className = 'kva-status show ' + mode;
    el.textContent = msg;
  }

  function syncInputsFromDom() {
    var getVal = function (id, fallback) {
      var el = document.getElementById(id);
      return el ? el.value.trim() : fallback;
    };
    state.stockId = getVal('kva-in-sid', state.stockId).toUpperCase();
    state.modell = cleanModelString(getVal('kva-in-mod', state.modell));
    state.vin = getVal('kva-in-vin', state.vin).toUpperCase();
    state.erstzulassung = getVal('kva-in-ez', state.erstzulassung);
    state.getriebe = getVal('kva-in-getr', state.getriebe);
    state.km = getVal('kva-in-km', state.km);
    state.oilRow = parseInt(getVal('kva-in-oil', state.oilRow), 10) || 0;
    state.liters = getVal('kva-in-lit', state.liters);
    state.nachDatum = getVal('kva-in-nachdatum', state.nachDatum);
    for (var i = 0; i < 6; i++) {
      var fmEl = document.getElementById('kva-fm-' + i);
      if (fmEl) state.freeMech[i] = fmEl.value.trim();
      var fpEl = document.getElementById('kva-fp-' + i);
      if (fpEl) state.freeParts[i] = fpEl.value.trim();
    }
  }

  function renderHud() {
    var dr = document.getElementById('kva-drawer');
    if (!dr) return;
    dr.classList.toggle('open', !!state.open);
    if (!state.open) return;

    var prevBody = dr.querySelector ? dr.querySelector('.kva-body') : null;
    var prevScrollTop = prevBody ? prevBody.scrollTop : 0;
    var prevChkScrolls = dr.querySelectorAll ? Array.prototype.map.call(dr.querySelectorAll('.kva-chks'), function (el) { return el.scrollTop; }) : [];

    var meta = state.meta || FALLBACK_META;
    var url = getWebAppUrl();
    var orderer = getOrderer();
    var sheetRaw = getPersonalSheetRaw();
    var sheetId = getPersonalSheetId();
    var sv = state.sheetValidation || { status: 'idle', sheetId: '', sheetName: '', error: '' };
    var ready = profileReady();
    var summary = buildPreStartSummary();
    var runUeb = effectiveRunUebertrag();
    var uebLocked = !!(state.orderReifenSeng || state.orderN4Parts);

    var profileSheetBadge = '';
    if (sv.status === 'ok' && sv.sheetId === sheetId) {
      profileSheetBadge = '<span class="kva-pill">GEPRÜFT</span>';
    } else if (sv.status === 'checking') {
      profileSheetBadge = '<span class="kva-pill wait">PRÜFE…</span>';
    } else {
      profileSheetBadge = '<span class="kva-pill err">PRÜFUNG ERFORDERLICH</span>';
    }

    var profileSheetText = sv.status === 'ok' && sv.sheetId === sheetId
      ? esc(sv.sheetName || sheetId)
      : (sv.status === 'checking'
        ? esc(sv.sheetName || sheetId || '…')
        : '<span style="color:#f85149;">' + esc(sv.error || (sheetId ? 'Noch nicht geprüft' : 'Kein persönliches Sheet hinterlegt')) + '</span>');

    var profileBarHtml = '<div class="kva-profile-bar" id="kva-profile-bar">'
      + '<span>Besteller: <b>' + esc(orderer || 'Nicht hinterlegt') + '</b></span>'
      + '<span>Ziel-Sheet: <b>' + profileSheetText + '</b></span>'
      + profileSheetBadge
      + '</div>';

    var huBadgeHtml = '';
    if (state.huStatus === 'failed') {
      huBadgeHtml = '<span class="kva-pill err">HU NICHT BESTANDEN ✕</span>';
    } else if (state.huStatus === 'passed') {
      huBadgeHtml = '<span class="kva-pill">HU BESTANDEN ✓</span>';
    }

    var notices = state.warnings.concat(state.unmatched);
    var noticeHtml = notices.length ? '<div class="kva-sec" style="color:#f2cc60;" role="alert">'
      + notices.map(esc).join('<br>') + '</div>' : '';
    var carolListHtml = '';
    if (state.carolItems.length) {
      carolListHtml = '<ul class="kva-items">' + state.carolItems.map(function (it) {
        return '<li><b>' + esc(it.title) + '</b>' + (it.comment ? (' <span style="color:#93a1b5;">— ' + esc(it.comment) + '</span>') : '') + '</li>';
      }).join('') + '</ul>';
    } else {
      carolListHtml = '<div style="color:#93a1b5;font-size:12px;">' + (state.scanning ? 'Lese Carol-Daten…' : 'Keine passenden Positionen erkannt.') + '</div>';
    }

    var workHtml = (meta.workItems || []).filter(function (it) { return it.row !== 10; }).map(function (it) {
      var on = !!state.workSel[it.row];
      var isAuto = !!state.autoWork[it.row];
      return '<label class="kva-chk' + (on ? ' on' : '') + (isAuto ? ' auto' : '') + '">'
        + '<input type="checkbox" data-kind="work" data-row="' + it.row + '"' + (on ? ' checked' : '') + '>'
        + '<span>' + esc(it.label) + '</span>'
        + (isAuto ? '<span class="kva-pill">AUTO</span>' : '')
        + '</label>';
    }).join('');

    var dHtml = (meta.dItems || []).filter(function (it) { return it.row !== 13; }).map(function (it) {
      var on = !!state.dSel[it.row];
      var isAuto = !!state.autoD[it.row];
      return '<label class="kva-chk' + (on ? ' on' : '') + (isAuto ? ' auto' : '') + '">'
        + '<input type="checkbox" data-kind="d" data-row="' + it.row + '"' + (on ? ' checked' : '') + '>'
        + '<span>' + esc(it.label) + '</span>'
        + (isAuto ? '<span class="kva-pill">AUTO</span>' : '')
        + '</label>';
    }).join('');

    var partOpts = '<option value="">— Bauteil wählen —</option>' + (meta.parts || []).map(function (p) {
      return '<option value="' + p.side + ':' + p.row + '">' + esc(p.label) + '</option>';
    }).join('');

    var actChecks = (meta.actions || FALLBACK_META.actions).map(function (a) {
      return '<label class="kva-chk"><input type="checkbox" class="kva-bw-act-cb" value="' + a.nr + '"><span>' + esc(a.nr + ' · ' + a.label) + '</span></label>';
    }).join('');

    var bwListHtml = '';
    if (state.bodyWorks.length) {
      bwListHtml = '<ul class="kva-bw-list">' + state.bodyWorks.map(function (bw, idx) {
        return '<li class="' + (bw.auto ? 'auto' : '') + '">'
          + '<span><b>' + esc((bw.actionLabels || []).join(', ')) + '</b> <span style="color:#f2cc60;">→ ' + esc(bw.label) + '</span></span>'
          + '<span style="display:flex;align-items:center;gap:6px;">'
          + (bw.auto ? '<span class="kva-pill">AUTO</span>' : '')
          + '<button type="button" class="kva-bw-del" data-bw-del="' + idx + '" title="Entfernen">×</button>'
          + '</span></li>';
      }).join('') + '</ul>';
    } else {
      bwListHtml = '<div style="color:#93a1b5;font-size:12px;">Keine Karosserie-/Lack-/Dellen-Arbeiten in Carol beauftragt.</div>';
    }

    var oilOpts = '<option value="0">— Kein Öl ausgewählt —</option>' + (meta.oils || []).map(function (o) {
      var sel = Number(state.oilRow) === Number(o.row) ? ' selected' : '';
      var prefix = o.nr ? ('Öl Nr. ' + String(o.nr).replace(/^Öl\s*Nr\.?\s*/i, '') + ' · ') : '';
      return '<option value="' + o.row + '"' + sel + '>' + esc(prefix + o.label) + '</option>';
    }).join('');

    var settingsHtml = '';
    if (state.showSettings || profileMissing() || sv.status === 'error') {
      settingsHtml = '<div class="kva-sec" style="border-color:#f2cc60;" id="kva-settings-sec">'
        + '<h4><span>Profil &amp; persönliches Werkstattauftrag-Sheet</span></h4>'
        + '<div class="kva-fld" style="margin-bottom:8px;">'
        + '<label>Bestellername (pro Browserprofil)</label>'
        + '<input type="text" id="kva-cfg-orderer" value="' + esc(orderer) + '" placeholder="z. B. Max Mustermann">'
        + '</div>'
        + '<div class="kva-fld" style="margin-bottom:10px;">'
        + '<label>Persönliches Werkstattauftrag-Sheet (Google-Sheets-Link oder Sheet-ID · Tabs Input &amp; Reparaturauftrag)</label>'
        + '<input type="text" id="kva-cfg-sheet" value="' + esc(sheetRaw) + '" placeholder="https://docs.google.com/spreadsheets/d/.../edit">'
        + '</div>'
        + '<h4 style="margin-top:8px;"><span>Backend-Verbindung (separat)</span></h4>'
        + '<div class="kva-fld" style="margin-bottom:10px;">'
        + '<label>Apps Script Web-App URL</label>'
        + '<input type="text" id="kva-cfg-url" value="' + esc(url) + '" placeholder="https://script.google.com/macros/s/.../exec">'
        + '</div>'
        + (sv.status === 'error' && sv.error ? '<div style="margin-bottom:8px;padding:6px 9px;border-radius:6px;background:rgba(248,81,73,.14);border:1px solid rgba(248,81,73,.45);color:#f85149;font-size:11.5px;">' + esc(sv.error) + '</div>' : '')
        + '<div style="display:flex;gap:6px;">'
        + '<button type="button" class="kva-ibtn" id="kva-cfg-save" style="flex:1;background:#f2cc60;color:#0d1117;border-color:#f2cc60;">Speichern &amp; Sheet prüfen</button>'
        + '<button type="button" class="kva-ibtn" id="kva-cfg-check">Erneut prüfen</button>'
        + '</div></div>';
    }

    var summaryHtml = '<div class="kva-sec" id="kva-summary-sec">'
      + '<h4><span>Zusammenfassung vor dem Start</span></h4>'
      + '<dl class="kva-sum-grid">'
      + '<dt>Stock-ID</dt><dd><b>' + esc(summary.stockId || '—') + '</b></dd>'
      + '<dt>Besteller</dt><dd>' + (summary.orderer ? esc(summary.orderer) : '<span style="color:#f85149;">Fehlt (⚙)</span>') + '</dd>'
      + '<dt>Ziel-Sheet</dt><dd>' + (summary.sheetName ? esc(summary.sheetName) : '<span style="color:#f85149;">' + esc(summary.sheetError || 'Nicht geprüft') + '</span>') + '</dd>'
      + '<dt>Aktive Optionen</dt><dd>' + esc(summary.options.length ? summary.options.join(' · ') : 'Nur Sheet & PDF') + '</dd>'
      + '<dt>Positionen</dt><dd>' + summary.carolCount + ' aus Carol · Ausgewählt: '
      + 'Wartung ' + summary.workCount + ' · Mechanik ' + summary.mechCount + ' · Karosserie ' + summary.bodyCount + ' · Freitext ' + summary.freeCount
      + '</dd>'
      + '</dl>'
      + '</div>';

    var runLogHtml = '';
    if (state.runLog && Array.isArray(state.runLog.steps)) {
      var prog = calcRunProgress(state.runLog);
      var fillClass = state.runLog.overall === 'err' ? ' err'
        : state.runLog.overall === 'open' ? ' open'
          : state.runLog.overall === 'running' ? ' running' : '';
      var badgeText = { ok: 'OK', err: 'FEHLER', open: 'OFFEN', running: 'LÄUFT', pending: 'WARTET' };
      runLogHtml = '<div class="kva-sec" id="kva-runlog-sec">'
        + '<h4><span>Fortschritt &amp; Ablauf-Log (' + prog.done + '/' + prog.total + ' · ' + prog.percent + '%)</span>'
        + '<button type="button" class="kva-ibtn" id="kva-btn-copy-log" style="padding:2px 8px;font-size:11px;">Log kopieren</button></h4>'
        + '<div class="kva-prog-track"><div class="kva-prog-fill' + fillClass + '" style="width:' + prog.percent + '%;"></div></div>'
        + '<ul class="kva-log-list">'
        + state.runLog.steps.map(function (step) {
          return '<li>'
            + '<span class="kva-log-time">' + esc(step.time || '--:--:--') + '</span>'
            + '<span class="kva-log-badge ' + esc(step.status) + '">' + esc(badgeText[step.status] || step.status) + '</span>'
            + '<span><b>' + esc(step.label) + '</b>' + (step.detail ? ('<br><span style="color:#b4c2d6;">' + esc(step.detail) + '</span>') : '') + '</span>'
            + '</li>';
        }).join('')
        + '</ul>'
        + '</div>';
    }

    var statusClass = state.statusMode ? ('kva-status show ' + state.statusMode) : 'kva-status';

    dr.innerHTML = ''
      + '<div class="kva-head">'
      + '<div class="kva-title"><button type="button" id="kva-btn-debug" title="Carol-Diagnose öffnen" aria-label="Carol-Diagnose öffnen" aria-haspopup="dialog"' + (state.scanning || state.busy ? ' disabled' : '') + '>⚡</button> KVA Werkstattauftrag <span style="font-size:11px;color:#93a1b5;font-weight:500;">v' + VER + '</span></div>'
      + '<button type="button" class="kva-ibtn" id="kva-btn-rescan"' + (state.busy ? ' disabled' : '') + '>↻ Neu einlesen</button>'
      + '<button type="button" class="kva-ibtn" id="kva-btn-cfg" title="Einstellungen">⚙</button>'
      + '<button type="button" class="kva-ibtn" id="kva-btn-close">✕</button>'
      + '</div>'
      + profileBarHtml
      + '<div class="kva-body">'
      + settingsHtml
      + '<div id="kva-status-box" class="' + statusClass + '">' + esc(state.statusMsg) + '</div>'
      + noticeHtml
      + '<div class="kva-sec">'
      + '<h4><span>Fahrzeugdaten (aus Carol)</span>' + huBadgeHtml + '</h4>'
      + '<div class="kva-grid3" style="margin-bottom:8px;">'
      + '<div class="kva-fld"><label>Stock ID</label><input id="kva-in-sid" readonly value="' + esc(state.stockId) + '"></div>'
      + '<div class="kva-fld" style="grid-column:span 2;"><label>Modell</label><input id="kva-in-mod" value="' + esc(state.modell) + '"></div>'
      + '</div>'
      + '<div class="kva-grid3">'
      + '<div class="kva-fld"><label>VIN</label><input id="kva-in-vin" value="' + esc(state.vin) + '"></div>'
      + '<div class="kva-fld"><label>KM-Stand</label><input id="kva-in-km" value="' + esc(state.km) + '"></div>'
      + '<div class="kva-fld"><label>Getriebe</label><input id="kva-in-getr" value="' + esc(state.getriebe) + '"></div>'
      + '</div>'
      + '<input type="hidden" id="kva-in-ez" value="' + esc(state.erstzulassung) + '">'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Erkannte Carol-Positionen (' + state.carolItems.length + ')</span></h4>'
      + carolListHtml
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Karosserie, Lack &amp; Delle (Automatisch aus Carol · ' + state.bodyWorks.length + ')</span></h4>'
      + bwListHtml
      + '<details style="margin-top:8px;">'
      + '<summary style="cursor:pointer;color:#93a1b5;font-size:11.5px;user-select:none;">+ Optional manuell Bauteil hinzufügen</summary>'
      + '<div style="margin-top:8px;">'
      + '<div class="kva-grid2" style="margin-bottom:6px;">'
      + '<div class="kva-fld"><select id="kva-bw-part">' + partOpts + '</select></div>'
      + '<button type="button" class="kva-ibtn" id="kva-bw-add">+ Hinzufügen</button>'
      + '</div>'
      + '<div class="kva-chks" style="max-height:95px;">' + actChecks + '</div>'
      + '</div>'
      + '</details>'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Mechanik &amp; Zusatzarbeiten</span></h4>'
      + '<div class="kva-chks">' + dHtml + '</div>'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Wartung &amp; Service</span><button type="button" class="kva-ibtn" id="kva-btn-srvpkg" style="padding:2px 8px;font-size:11px;">+ Service Paket</button></h4>'
      + '<div class="kva-chks">' + workHtml + '</div>'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Öl Nr. &amp; Nachuntersuchung</span>'
      + (state.huDueDate ? ('<span class="kva-pill' + (state.huStatus === 'failed' ? ' err' : '') + '">HU Fällig: ' + esc(state.huDueDate) + '</span>') : '')
      + '</h4>'
      + '<div class="kva-grid2" style="margin-bottom:8px;">'
      + '<div class="kva-fld"><label>Öl (für G9:G12)' + ((state.workSel[12] || state.workSel[14]) ? ' <b style="color:#f2cc60;">* bei Ölwechsel</b>' : '') + '</label><select id="kva-in-oil">' + oilOpts + '</select></div>'
      + '<div class="kva-fld"><label id="kva-lbl-lit">Füllmenge (Liter)' + (isOilLitersRequired() ? ' <b style="color:#f85149;">* PFLICHT</b>' : '') + '</label>'
      + '<input id="kva-in-lit" value="' + esc(state.liters) + '" placeholder="' + (isOilLitersRequired() ? 'PFLICHT (z.B. 4,5)' : 'z.B. 4,5') + '"'
      + (isOilLitersRequired() && !hasValidLiters() ? ' style="border-color:#f85149;background:rgba(248,81,73,.08);"' : '') + '></div>'
      + '</div>'
      + (isOilLitersRequired() && !hasValidLiters()
        ? '<div style="margin-bottom:8px;padding:6px 9px;border-radius:6px;background:rgba(248,81,73,.14);border:1px solid rgba(248,81,73,.45);color:#f85149;font-size:11.5px;font-weight:600;">⚠️ Öl ausgewählt: Bitte Füllmenge (Liter) eintragen, sonst erscheint #N/A auf dem Werkstattauftrag!</div>'
        : '')
      + '<div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;font-size:12px;">'
      + '<span>GTÜ Nachuntersuchung:</span>'
      + '<label class="kva-chk"><input type="radio" name="kva-nach" value="nein"' + (state.nach === 'nein' ? ' checked' : '') + '><span>Nein</span></label>'
      + '<label class="kva-chk"><input type="radio" name="kva-nach" value="ja"' + (state.nach === 'ja' ? ' checked' : '') + '><span>Ja, bis:</span></label>'
      + '<input type="text" id="kva-in-nachdatum" value="' + esc(state.nachDatum) + '" placeholder="TT.MM.JJJJ" style="width:110px;background:#090c11;border:1px solid ' + (state.nach === 'ja' && !state.nachDatum ? '#f85149' : '#283246') + ';color:#eef2f7;border-radius:6px;padding:4px 7px;font-size:12px;">'
      + '<label class="kva-chk"><input type="radio" name="kva-nach" value=""' + (state.nach === '' ? ' checked' : '') + '><span>Aus</span></label>'
      + '</div>'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Sonstige Mechanik / Freitext (6 Zeilen · D24:D29)</span></h4>'
      + '<div class="kva-fld" style="display:flex;flex-direction:column;gap:5px;">'
      + '<input id="kva-fm-0" placeholder="Sonstige Mechanik 1 (D24)" value="' + esc(state.freeMech[0] || '') + '">'
      + '<input id="kva-fm-1" placeholder="Sonstige Mechanik 2 (D25)" value="' + esc(state.freeMech[1] || '') + '">'
      + '<input id="kva-fm-2" placeholder="Sonstige Mechanik 3 (D26)" value="' + esc(state.freeMech[2] || '') + '">'
      + '<input id="kva-fm-3" placeholder="Sonstige Mechanik 4 (D27)" value="' + esc(state.freeMech[3] || '') + '">'
      + '<input id="kva-fm-4" placeholder="Sonstige Mechanik 5 (D28)" value="' + esc(state.freeMech[4] || '') + '">'
      + '<input id="kva-fm-5" placeholder="Sonstige Mechanik 6 (D29)" value="' + esc(state.freeMech[5] || '') + '">'
      + '</div>'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Sonstige- u. OE-Teile / Freitext (6 Zeilen · D31:D36)</span></h4>'
      + '<div class="kva-fld" style="display:flex;flex-direction:column;gap:5px;">'
      + '<input id="kva-fp-0" placeholder="Sonstige / OE-Teile 1 (D31)" value="' + esc(state.freeParts[0] || '') + '">'
      + '<input id="kva-fp-1" placeholder="Sonstige / OE-Teile 2 (D32)" value="' + esc(state.freeParts[1] || '') + '">'
      + '<input id="kva-fp-2" placeholder="Sonstige / OE-Teile 3 (D33)" value="' + esc(state.freeParts[2] || '') + '">'
      + '<input id="kva-fp-3" placeholder="Sonstige / OE-Teile 4 (D34)" value="' + esc(state.freeParts[3] || '') + '">'
      + '<input id="kva-fp-4" placeholder="Sonstige / OE-Teile 5 (D35)" value="' + esc(state.freeParts[4] || '') + '">'
      + '<input id="kva-fp-5" placeholder="Sonstige / OE-Teile 6 (D36)" value="' + esc(state.freeParts[5] || '') + '">'
      + '</div>'
      + '</div>'
      + '<div class="kva-sec">'
      + '<h4><span>Automatisierungs-Schritte</span></h4>'
      + '<label class="kva-chk"><input type="checkbox" id="kva-opt-upload"' + (state.autoUploadPdf ? ' checked' : '') + '><span>PDF (<b id="kva-fn-lbl">' + esc((state.stockId || 'STOCK') + '.pdf') + '</b>) automatisch in Carol unter Dokumente hochladen</span></label>'
      + '<label class="kva-chk"><input type="checkbox" id="kva-opt-parts"' + (state.autoOrderParts ? ' checked' : '') + '><span>Ersatzteile in Nachautorisierung automatisch auf "Bestellt" setzen &amp; abschließen</span></label>'
      + '<label class="kva-chk' + (uebLocked ? ' locked' : '') + '"><input type="checkbox" id="kva-opt-ueb"' + (runUeb ? ' checked' : '') + (uebLocked ? ' disabled' : '') + '><span>Übertrag (Nachtrag-Sheet) direkt mit ausführen' + (uebLocked ? ' <i style="color:#f2cc60;">(automatisch aktiv)</i>' : '') + '</span></label>'
      + '<label class="kva-chk"><input type="checkbox" id="kva-opt-seng"' + (state.orderReifenSeng ? ' checked' : '') + '><span>Reifen bei Reifen Seng eintragen</span></label>'
      + '<label class="kva-chk"><input type="checkbox" id="kva-opt-n4parts"' + (state.orderN4Parts ? ' checked' : '') + '><span>N4Parts-Warenkorb automatisch bestellen</span></label>'
      + '</div>'
      + summaryHtml
      + runLogHtml
      + '</div>'
      + '<div class="kva-foot">'
      + '<button type="button" class="kva-cta" id="kva-btn-run"' + (state.busy || !currentVehicleReady() || !ready ? ' disabled' : '') + '>'
      + (state.busy ? '⏳ Verarbeitung läuft…' : (!ready ? '⚠ Bitte zuerst Profil & persönliches Sheet in ⚙ prüfen' : '🚀 Auftrag erstellen, PDF in Carol hochladen & Abschließen'))
      + '</button>'
      + '<div style="display:flex;gap:6px;">'
      + '<button type="button" class="kva-ibtn" id="kva-btn-only-parts" style="flex:1;"' + (state.busy || !currentVehicleReady() ? ' disabled' : '') + '>📦 Nur Ersatzteile -> Bestellt</button>'
      + '<button type="button" class="kva-ibtn" id="kva-btn-reset-sheet"' + (state.busy || !ready ? ' disabled' : '') + '>Sheet Reset</button>'
      + '</div>'
      + '</div>';

    var nextBody = dr.querySelector ? dr.querySelector('.kva-body') : null;
    if (nextBody && prevScrollTop > 0) nextBody.scrollTop = prevScrollTop;
    if (dr.querySelectorAll && prevChkScrolls.length) {
      Array.prototype.forEach.call(dr.querySelectorAll('.kva-chks'), function (el, idx) {
        if (prevChkScrolls[idx] > 0) el.scrollTop = prevChkScrolls[idx];
      });
    }

    bindHudEvents();
  }

  function bindHudEvents() {
    document.getElementById('kva-btn-debug').addEventListener('click', openDiagnostic);
    var closeBtn = document.getElementById('kva-btn-close');
    if (closeBtn) closeBtn.addEventListener('click', function () { syncInputsFromDom(); state.open = false; renderHud(); });

    var rescanBtn = document.getElementById('kva-btn-rescan');
    if (rescanBtn) rescanBtn.addEventListener('click', function () {
      scanAndPopulateFromCarol(true);
    });

    var cfgBtn = document.getElementById('kva-btn-cfg');
    if (cfgBtn) cfgBtn.addEventListener('click', function () {
      syncInputsFromDom();
      state.showSettings = !state.showSettings;
      renderHud();
      if (state.showSettings) {
        var b = document.querySelector && document.querySelector('#kva-drawer .kva-body');
        if (b) b.scrollTop = 0;
      }
    });

    var cfgSave = document.getElementById('kva-cfg-save');
    if (cfgSave) cfgSave.addEventListener('click', function () {
      var ordererVal = String((document.getElementById('kva-cfg-orderer') || {}).value || '').trim();
      var sheetVal = String((document.getElementById('kva-cfg-sheet') || {}).value || '').trim();
      var urlVal = String((document.getElementById('kva-cfg-url') || {}).value || '').trim();
      var prevSheetId = getPersonalSheetId();
      setStored(STORE_ORDERER_KEY, ordererVal);
      setStored(STORE_SHEET_KEY, sheetVal);
      setStored(STORE_URL_KEY, urlVal);
      if (extractSheetId(sheetVal) !== prevSheetId) {
        setStored(STORE_SHEET_NAME_KEY, '');
      }
      if (!ordererVal) {
        state.showSettings = true;
        renderHud();
        setHudStatus('err', 'Bitte zuerst deinen Bestellernamen eintragen.');
        return;
      }
      setHudStatus('wait', 'Prüfe persönliches Werkstattauftrag-Sheet…');
      validatePersonalSheet(true, function (ok, res) {
        if (ok) {
          state.showSettings = false;
          syncTeamDictionary();
          renderHud();
          setHudStatus('ok', 'Profil gespeichert & Sheet geprüft: ' + ((res && res.sheetName) || getPersonalSheetId()));
        } else {
          state.showSettings = true;
          renderHud();
          setHudStatus('err', (state.sheetValidation && state.sheetValidation.error) || 'Persönliches Sheet ungültig.');
        }
      });
    });

    var cfgCheck = document.getElementById('kva-cfg-check');
    if (cfgCheck) cfgCheck.addEventListener('click', function () {
      setHudStatus('wait', 'Prüfe persönliches Werkstattauftrag-Sheet…');
      validatePersonalSheet(true, function (ok, res) {
        if (ok) setHudStatus('ok', 'Sheet erfolgreich geprüft: ' + ((res && res.sheetName) || getPersonalSheetId()));
        else setHudStatus('err', (state.sheetValidation && state.sheetValidation.error) || 'Sheet-Prüfung fehlgeschlagen.');
      });
    });

    var srvPkg = document.getElementById('kva-btn-srvpkg');
    if (srvPkg) srvPkg.addEventListener('click', function () {
      syncInputsFromDom();
      (state.meta.workItems || []).forEach(function (it) {
        var l = it.label.toLowerCase();
        if (l.indexOf('motorölwechsel') !== -1 || l.indexOf('innenraum') !== -1 || l.indexOf('luftfilter (motor)') !== -1) {
          state.workSel[it.row] = true;
        }
      });
      renderHud();
    });

    var bwAdd = document.getElementById('kva-bw-add');
    if (bwAdd) bwAdd.addEventListener('click', function () {
      syncInputsFromDom();
      var partVal = document.getElementById('kva-bw-part').value;
      if (!partVal) return;
      var sp = partVal.split(':');
      var side = parseInt(sp[0], 10);
      var row = parseInt(sp[1], 10);
      var partObj = null;
      ((state.meta && state.meta.parts) || FALLBACK_META.parts).forEach(function (p) {
        if (p.side === side && p.row === row) partObj = p;
      });
      if (!partObj) return;
      var acts = [];
      document.querySelectorAll('.kva-bw-act-cb:checked').forEach(function (cb) {
        acts.push(parseInt(cb.value, 10));
      });
      if (!acts.length) return;
      addOrMergeAutoBodyWork(partObj, acts);
      state.bodyWorks[state.bodyWorks.length - 1].auto = false;
      renderHud();
    });

    var dr = document.getElementById('kva-drawer');
    dr.querySelectorAll('[data-bw-del]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        syncInputsFromDom();
        var idx = parseInt(btn.getAttribute('data-bw-del'), 10);
        state.bodyWorks.splice(idx, 1);
        renderHud();
      });
    });

    dr.querySelectorAll('input[data-kind]').forEach(function (cb) {
      cb.addEventListener('change', function () {
        syncInputsFromDom();
        var kind = cb.getAttribute('data-kind');
        var row = Number(cb.getAttribute('data-row'));
        var map = kind === 'work' ? state.workSel : state.dSel;
        if (cb.checked) map[row] = true;
        else delete map[row];
        cb.parentElement.classList.toggle('on', cb.checked);
        if (kind === 'work' && (row === 12 || row === 14)) {
          renderHud();
        }
      });
    });

    var oilSelectEl = document.getElementById('kva-in-oil');
    if (oilSelectEl) {
      oilSelectEl.addEventListener('change', function () {
        syncInputsFromDom();
        if (Number(state.oilRow) >= 29 && Number(state.oilRow) <= 41) {
          state.workSel[14] = true;
        }
        renderHud();
        if (isOilLitersRequired() && !hasValidLiters()) {
          var litInput = document.getElementById('kva-in-lit');
          if (litInput) litInput.focus();
        }
      });
    }

    var litInputEl = document.getElementById('kva-in-lit');
    if (litInputEl) {
      litInputEl.addEventListener('input', function () {
        state.liters = litInputEl.value.trim();
        if (hasValidLiters()) {
          litInputEl.style.borderColor = '#283246';
          litInputEl.style.background = '#090c11';
        }
      });
    }

    dr.querySelectorAll('input[name="kva-nach"]').forEach(function (rb) {
      rb.addEventListener('change', function () {
        syncInputsFromDom();
        if (rb.checked) {
          state.nach = rb.value;
          if (state.nach === 'ja' && !state.nachDatum && state.huDueDate) {
            state.nachDatum = state.huDueDate;
          }
          renderHud();
        }
      });
    });

    var optUpload = document.getElementById('kva-opt-upload');
    if (optUpload) optUpload.addEventListener('change', function () {
      syncInputsFromDom();
      state.autoUploadPdf = optUpload.checked;
      renderHud();
    });

    var optParts = document.getElementById('kva-opt-parts');
    if (optParts) optParts.addEventListener('change', function () {
      syncInputsFromDom();
      state.autoOrderParts = optParts.checked;
      renderHud();
    });

    var optUeb = document.getElementById('kva-opt-ueb');
    if (optUeb) optUeb.addEventListener('change', function () {
      syncInputsFromDom();
      state.runUebertrag = optUeb.checked;
      renderHud();
    });

    var optSeng = document.getElementById('kva-opt-seng');
    if (optSeng) optSeng.addEventListener('change', function () {
      syncInputsFromDom();
      state.orderReifenSeng = optSeng.checked;
      renderHud();
    });

    var optN4 = document.getElementById('kva-opt-n4parts');
    if (optN4) optN4.addEventListener('change', function () {
      syncInputsFromDom();
      state.orderN4Parts = optN4.checked;
      renderHud();
    });

    var copyLogBtn = document.getElementById('kva-btn-copy-log');
    if (copyLogBtn) copyLogBtn.addEventListener('click', async function () {
      var text = formatRunLog(state.runLog);
      if (!text) return;
      try {
        await navigator.clipboard.writeText(text);
        setHudStatus('ok', 'Ablauf-Log in die Zwischenablage kopiert.');
      } catch (err) {
        try {
          var ta = document.createElement('textarea');
          ta.value = text;
          document.body.appendChild(ta);
          ta.select();
          document.execCommand('copy');
          ta.remove();
          setHudStatus('ok', 'Ablauf-Log kopiert.');
        } catch (err2) {
          setHudStatus('err', 'Konnte Log nicht automatisch kopieren.');
        }
      }
    });

    var runBtn = document.getElementById('kva-btn-run');
    if (runBtn) runBtn.addEventListener('click', runFullAutomation);

    var onlyPartsBtn = document.getElementById('kva-btn-only-parts');
    if (onlyPartsBtn) onlyPartsBtn.addEventListener('click', function () {
      if (state.busy) return;
      state.busy = true;
      renderHud();
      autoSetPartsOrderedInCarol(state.stockId).then(function (n) {
        state.busy = false;
        renderHud();
        setHudStatus('ok', n ? n + ' Ersatzteil(e) auf Bestellt gesetzt und abgeschlossen.' : 'Ersatzteile waren schon Bestellt. Nachautorisierung abgeschlossen.');
      }).catch(function (err) {
        state.busy = false;
        renderHud();
        setHudStatus('err', (err && err.message) || String(err));
      });
    });

    var resetSheetBtn = document.getElementById('kva-btn-reset-sheet');
    if (resetSheetBtn) resetSheetBtn.addEventListener('click', function () {
      if (!profileReady()) {
        state.showSettings = true;
        renderHud();
        setHudStatus('err', 'Sheet Reset gesperrt: Bitte zuerst persönliches Sheet in ⚙ prüfen.');
        return;
      }
      setHudStatus('wait', 'Setze persönliches Google Sheet zurück…');
      callBackend({ action: 'reset', sheetId: getPersonalSheetId() }, function (res) {
        if (res && res.success) setHudStatus('ok', 'Sheet "' + (res.sheetName || getPersonalSheetId()) + '" wurde zurückgesetzt.');
        else setHudStatus('err', (res && res.message) || 'Fehler beim Reset.');
      }, 30000);
    });
  }

  function checkPendingAutoPartsSession() {
    try {
      var pendingSid = sessionStorage.getItem(STORE_AUTO_PARTS_KEY);
      if (!state.busy && currentVehicleReady() && pendingSid === state.loadedStock && /nachautorisierung/i.test(getPageTextWithoutDrawer())) {
        sessionStorage.removeItem(STORE_AUTO_PARTS_KEY);
        setTimeout(function () {
          if (!state.busy && currentVehicleReady() && pendingSid === state.loadedStock) {
            autoSetPartsOrderedInCarol(pendingSid).catch(function (err) { setHudStatus('err', err.message); });
          }
        }, 700);
      }
    } catch (e) {}
  }

  function handleVehicleChange() {
    var refId = kvaCurrentRefurbishmentId();
    if (state.refId === refId || state.busy) return;
    if (state.open) return scanAndPopulateFromCarol(false);
    clearVehicle(refId);
    if (refId) return syncTeamDictionary();
  }

  function boot() {
    if (!document.body) {
      setTimeout(boot, 250);
      return;
    }
    ensureDom();
    loadTeamDictionary();
    if (getWebAppUrl() && getPersonalSheetId()) validatePersonalSheet(false);
    handleVehicleChange();
    if (!kvaCurrentRefurbishmentId()) syncTeamDictionary();

    setInterval(function () {
      ensureDom();
      handleVehicleChange();
      checkPendingAutoPartsSession();
    }, 500);
  }

  boot();
})();
