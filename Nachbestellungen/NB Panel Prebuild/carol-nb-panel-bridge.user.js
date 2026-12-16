// ==UserScript==
// @name         Carol <-> NB Panel API Bridge
// @namespace    https://carol.autohero.com/
// @version      1.0.5
// @description  Stellt Fahrzeugdaten (Fahrzeugname, VIN, Carol-Status, Position) aus Carol live im NB Panel bereit
// @match        *://carol.autohero.com/*
// @match        *://script.google.com/*
// @match        *://*.googleusercontent.com/*
// @run-at       document-start
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @grant        unsafeWindow
// ==/UserScript==

(function () {
  'use strict';

  var BRIDGE_VERSION = '1.0.5';
  var KEY_HB = 'nbp_carol_hb_v1';
  var KEY_PING = 'nbp_carol_ping_v1';
  var KEY_REQ = 'nbp_carol_req_v1';
  var KEY_RES = 'nbp_carol_res_v1';
  var KEY_CACHE = 'nbp_carol_cache_v1';
  var KEY_LOGS = 'nbp_carol_logs_v1';
  var KEY_CMD = 'nbp_carol_cmd_v1';
  var KEY_CAPTURED_Q = 'nbp_carol_captured_q_v2';
  var KEY_BUILT_Q = 'nbp_carol_built_q_v5';
  var HB_ALIVE_MS = 180000;
  var CACHE_TTL_MS = 5 * 60 * 1000;
  var MAX_CACHE_ITEMS = 300;
  var MAX_RES_ITEMS = 40;
  var MAX_LOG_ITEMS = 160;

  var IS_CAROL = /(^|\.)carol\.autohero\.com$/i.test(location.hostname);
  var TAB_ID = 't_' + Math.random().toString(36).slice(2) + '_' + Date.now();

  var DE_MONTHS = ['Jan.', 'Feb.', 'März', 'Apr.', 'Mai', 'Juni', 'Juli', 'Aug.', 'Sept.', 'Okt.', 'Nov.', 'Dez.'];

  function gmRead(key, fallback) {
    try {
      var raw = GM_getValue(key, '');
      if (!raw) return fallback;
      return typeof raw === 'string' ? JSON.parse(raw) : raw;
    } catch (e) {
      return fallback;
    }
  }

  function gmWrite(key, val) {
    try {
      GM_setValue(key, JSON.stringify(val));
    } catch (e) {}
  }

  function pushLog(level, src, msg, detail) {
    try {
      var arr = gmRead(KEY_LOGS, []);
      if (!Array.isArray(arr)) arr = [];
      var detStr = '';
      if (detail != null && detail !== '') {
        detStr = typeof detail === 'string' ? detail : JSON.stringify(detail);
        if (detStr.length > 1800) detStr = detStr.slice(0, 1800) + '…';
      }
      arr.push({
        id: 'b_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7),
        ts: Date.now(),
        level: level || 'info',
        src: src || (IS_CAROL ? 'CAROL' : 'BRIDGE'),
        msg: String(msg || ''),
        detail: detStr
      });
      if (arr.length > MAX_LOG_ITEMS) arr = arr.slice(arr.length - MAX_LOG_ITEMS);
      gmWrite(KEY_LOGS, arr);
    } catch (e) {}
  }

  function normStock(v) {
    return String(v || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  }

  function getHb() {
    return gmRead(KEY_HB, null);
  }

  function isCarolAlive() {
    var hb = getHb();
    return !!(hb && !hb.closed && hb.ts && (Date.now() - hb.ts) < HB_ALIVE_MS);
  }

  function formatDeDate(val) {
    if (!val) return '';
    var d = null;
    if (val instanceof Date) d = val;
    else if (typeof val === 'number') d = new Date(val > 1e12 ? val : val * 1000);
    else {
      var s = String(val).trim();
      if (!s) return '';
      if (/^\d{1,2}\.\s*[A-Za-zÄÖÜäöü.]+\s+\d{4}$/.test(s)) return s;
      var parsed = Date.parse(s);
      if (!isNaN(parsed)) d = new Date(parsed);
    }
    if (!d || isNaN(d.getTime())) return '';
    return d.getDate() + '. ' + DE_MONTHS[d.getMonth()] + ' ' + d.getFullYear();
  }

  function strVal(v) {
    if (v == null) return '';
    if (typeof v === 'string') return v.trim();
    if (typeof v === 'number') return String(v);
    if (typeof v === 'object') {
      var ks = ['displayName', 'branchName', 'workshopName', 'locationName', 'label', 'name', 'title', 'city', 'value', 'text', 'description', 'code'];
      for (var i = 0; i < ks.length; i++) {
        if (typeof v[ks[i]] === 'string' && v[ks[i]].trim()) return v[ks[i]].trim();
      }
    }
    return '';
  }

  function prettifyEnum(s) {
    var raw = String(s || '').trim();
    if (!raw) return '';
    if (!/^[A-Z0-9_]+$/.test(raw)) return raw;
    return raw.toLowerCase().split('_').filter(Boolean).map(function (w) {
      if (w === 'b2a1') return 'B2A1';
      if (w === 'hu') return 'HU';
      if (w === 'qc') return 'QC';
      return w.charAt(0).toUpperCase() + w.slice(1);
    }).join(' ');
  }

  var STATE_MAP = {
    IN_REFURBISHMENT: { label: 'Aufbereitung', tone: 'orange' },
    REFURBISHMENT: { label: 'Aufbereitung', tone: 'orange' },
    REFURBISHMENT_STARTED: { label: 'Aufbereitung', tone: 'orange' },
    IN_PROGRESS: { label: 'Aufbereitung', tone: 'orange' },
    READY_FOR_REFURBISHMENT: { label: 'Bereit zur Aufbereitung', tone: 'blue' },
    OPEN: { label: 'Offen', tone: 'blue' },
    NEW: { label: 'Neu', tone: 'blue' },
    CREATED: { label: 'Angelegt', tone: 'blue' },
    TO_DO: { label: 'Offen', tone: 'blue' },
    ENTRY_CHECK: { label: 'Eingangscheck', tone: 'blue' },
    IN_ENTRY_CHECK: { label: 'Eingangscheck', tone: 'blue' },
    READY_FOR_ENTRY_CHECK: { label: 'Bereit für Eingangscheck', tone: 'blue' },
    EXIT_CHECK: { label: 'Exit Check', tone: 'purple' },
    IN_EXIT_CHECK: { label: 'Exit Check', tone: 'purple' },
    READY_FOR_EXIT_CHECK: { label: 'Bereit für Exit Check', tone: 'purple' },
    COMPLETED: { label: 'Fertiggestellt', tone: 'green' },
    REFURBISHMENT_COMPLETED: { label: 'Fertiggestellt', tone: 'green' },
    FINISHED: { label: 'Fertiggestellt', tone: 'green' },
    DONE: { label: 'Fertiggestellt', tone: 'green' },
    RETAIL_READY: { label: 'Retail Ready', tone: 'green' },
    B2A1: { label: 'B2A1', tone: 'red' },
    BACK_TO_AUTO1: { label: 'B2A1', tone: 'red' },
    RETURN_TO_AUTO1: { label: 'B2A1', tone: 'red' },
    FLAG_FOR_RETURN_TO_AUTO1: { label: 'B2A1', tone: 'red' },
    FLAGGED_FOR_RETURN_TO_AUTO1: { label: 'B2A1', tone: 'red' },
    RETURNED_TO_AUTO1: { label: 'B2A1', tone: 'red' },
    FLAGGED_FOR_RETURN: { label: 'B2A1', tone: 'red' },
    FLAGGED_AS_B2A1: { label: 'B2A1', tone: 'red' },
    CANCELLED: { label: 'Abgebrochen', tone: 'red' },
    CANCELED: { label: 'Abgebrochen', tone: 'red' },
    ON_HOLD: { label: 'Pausiert', tone: 'yellow' },
    PAUSED: { label: 'Pausiert', tone: 'yellow' },
    BLOCKED: { label: 'Blockiert', tone: 'red' },
    IN_TRANSIT: { label: 'In Zulieferung', tone: 'gray' },
    PENDING_ARRIVAL: { label: 'In Zulieferung', tone: 'gray' },
    ARRIVED: { label: 'Angekommen', tone: 'blue' }
  };

  var POSITION_MAP = {
    RETAIL_READY: 'Retail Ready',
    IN_WORKSHOP: 'Workshop',
    WORKSHOP: 'Workshop',
    MECHANICS: 'Mechanik',
    BODY_AND_PAINT: 'Lack & Karosserie',
    SMART_REPAIR: 'Smart Repair',
    PHOTO_BOOTH: 'Fotokabine',
    PARKING: 'Parkplatz',
    COMPOUND: 'Platz',
    WAITING_FOR_PARTS: 'Warten auf Teile',
    EXIT_CHECK: 'Exit Check',
    ENTRY_CHECK: 'Eingangscheck',
    QUALITY_CHECK: 'Qualitätskontrolle',
    COST_CALCULATION: 'Kostenkalkulation',
    IN_TRANSIT: 'In Transport',
    EXTERNAL_WORKSHOP: 'Externe Werkstatt',
    EXTERNAL: 'Extern',
    B2A1: 'B2A1',
    BACK_TO_AUTO1: 'B2A1'
  };

  var SPARE_STATUS_MAP = {
    SPARE_PARTS_NOT_ORDERED: { label: 'Nicht bestellt', tone: 'red' },
    NOT_ORDERED: { label: 'Nicht bestellt', tone: 'red' },
    NO_SPARE_PARTS_ORDERED: { label: 'Nicht bestellt', tone: 'red' },
    NO_SPARE_PART_ORDERED: { label: 'Nicht bestellt', tone: 'red' },
    UNORDERED: { label: 'Nicht bestellt', tone: 'red' },
    SPARE_PARTS_ORDERED: { label: 'Bestellt', tone: 'yellow' },
    ORDERED: { label: 'Bestellt', tone: 'yellow' },
    SPARE_PARTS_PARTIALLY_DELIVERED: { label: 'Teilweise geliefert', tone: 'orange' },
    PARTIALLY_DELIVERED: { label: 'Teilweise geliefert', tone: 'orange' },
    SPARE_PARTS_DELIVERED: { label: 'Geliefert', tone: 'blue' },
    DELIVERED: { label: 'Geliefert', tone: 'blue' },
    SPARE_PARTS_HANDED_OUT: { label: 'Ausgegeben', tone: 'green' },
    HANDED_OUT: { label: 'Ausgegeben', tone: 'green' },
    SPARE_PARTS_CANCELLED: { label: 'Storniert', tone: 'gray' },
    CANCELLED: { label: 'Storniert', tone: 'gray' },
    CANCELED: { label: 'Storniert', tone: 'gray' },
    SPARE_PARTS_NOT_REQUIRED: { label: 'Nicht benötigt', tone: 'gray' },
    NOT_REQUIRED: { label: 'Nicht benötigt', tone: 'gray' },
    NOT_NEEDED: { label: 'Nicht benötigt', tone: 'gray' }
  };

  function mapSpareStatus(rawStatus) {
    var s = String(rawStatus || '').trim();
    if (!s) return { label: 'Offen', tone: 'gray' };
    var key = s.toUpperCase().replace(/[\s-]+/g, '_');
    if (SPARE_STATUS_MAP[key]) return SPARE_STATUS_MAP[key];
    return { label: prettifyEnum(s), tone: 'gray' };
  }

  function cleanCarolComment(val) {
    var s = String(val == null ? '' : val).replace(/\s+/g, ' ').trim();
    if (!s || s === '-' || s === '–') return '';
    if (/^keine\s+kommentare\s+verfügbar\.?$/i.test(s)) return '';
    if (/^no\s+comments\s+available\.?$/i.test(s)) return '';
    return s;
  }

  function mapState(rawState) {
    var s = String(rawState || '').trim();
    if (!s) return { label: '', tone: 'gray' };
    var key = s.toUpperCase().replace(/[\s-]+/g, '_');
    if (STATE_MAP[key]) return STATE_MAP[key];
    var low = s.toLowerCase();
    if (low.indexOf('aufbereitung') >= 0) return { label: s, tone: 'orange' };
    if (low.indexOf('fertig') >= 0 || low.indexOf('abgeschlossen') >= 0) return { label: s, tone: 'green' };
    if (low.indexOf('b2a1') >= 0 || low.indexOf('abbruch') >= 0 || low.indexOf('abgebrochen') >= 0) return { label: s, tone: 'red' };
    if (low.indexOf('exit') >= 0) return { label: s, tone: 'purple' };
    return { label: prettifyEnum(s), tone: 'gray' };
  }

  function mapPosition(rawPos) {
    var s = strVal(rawPos);
    if (!s) return '';
    var key = s.toUpperCase().replace(/[\s-]+/g, '_');
    if (POSITION_MAP[key]) return POSITION_MAP[key];
    return prettifyEnum(s);
  }

  function readCachedCar(stockId) {
    var sid = normStock(stockId);
    if (!sid) return null;
    var map = gmRead(KEY_CACHE, {});
    var entry = map && map[sid];
    if (!entry || !entry.data || !entry.ts) return null;
    if ((Date.now() - entry.ts) > CACHE_TTL_MS) return null;
    return entry.data;
  }

  function spareListHasCosts(list) {
    if (!Array.isArray(list)) return false;
    for (var i = 0; i < list.length; i++) {
      if (list[i] && list[i].costMinorUnits != null) return true;
    }
    return false;
  }

  function writeCachedCar(data) {
    if (!data || !data.stockId) return;
    var sid = normStock(data.stockId);
    if (!sid) return;
    var map = gmRead(KEY_CACHE, {});
    if (!map || typeof map !== 'object') map = {};
    var prev = map[sid] && map[sid].data ? map[sid].data : {};
    var merged = {
      stockId: sid,
      refurbId: data.refurbId || prev.refurbId || '',
      refurbNumber: data.refurbNumber || prev.refurbNumber || '',
      carName: data.carName || prev.carName || '',
      vin: data.vin || prev.vin || '',
      state: data.state || prev.state || '',
      stateLabel: data.stateLabel || prev.stateLabel || '',
      stateTone: data.stateTone || prev.stateTone || 'gray',
      subBadge: data.subBadge || prev.subBadge || '',
      subBadges: (data.subBadges && data.subBadges.length) ? data.subBadges : (prev.subBadges || []),
      isB2a1: typeof data.isB2a1 === 'boolean' ? data.isB2a1 : !!prev.isB2a1,
      position: data.position || prev.position || '',
      mainWorkshop: data.mainWorkshop || prev.mainWorkshop || '',
      currentLocation: data.currentLocation || prev.currentLocation || '',
      currencyCode: data.currencyCode || prev.currencyCode || 'EUR',
      spareParts: Array.isArray(data.spareParts)
        ? ((data.hasPa || spareListHasCosts(data.spareParts) || !spareListHasCosts(prev.spareParts)) ? data.spareParts : prev.spareParts)
        : (Array.isArray(prev.spareParts) ? prev.spareParts : null),
      hasPa: !!(data.hasPa || prev.hasPa),
      carolUrl: data.carolUrl || prev.carolUrl || '',
      fetchedAt: Date.now()
    };
    map[sid] = { data: merged, ts: Date.now() };
    var keys = Object.keys(map);
    if (keys.length > MAX_CACHE_ITEMS) {
      keys.sort(function (a, b) { return (map[a].ts || 0) - (map[b].ts || 0); });
      for (var i = 0; i < keys.length - MAX_CACHE_ITEMS; i++) delete map[keys[i]];
    }
    gmWrite(KEY_CACHE, map);
    return merged;
  }

  if (!IS_CAROL) {
    var pendingReqs = {};
    var lastSentStatusKey = '';
    var lastWakeTs = 0;

    function wakeCarol(force) {
      var now = Date.now();
      if (!force && (now - lastWakeTs) < 8000) return;
      lastWakeTs = now;
      gmWrite(KEY_PING, { id: 'p_' + now + '_' + Math.random().toString(36).slice(2, 6), ts: now });
    }

    function currentStatusPayload() {
      var hb = getHb();
      var alive = !!(hb && !hb.closed && hb.ts && (Date.now() - hb.ts) < HB_ALIVE_MS);
      var cacheMap = gmRead(KEY_CACHE, {});
      var cacheCount = cacheMap && typeof cacheMap === 'object' ? Object.keys(cacheMap).length : 0;
      return {
        source: 'nbp-carol-bridge',
        type: 'status',
        version: BRIDGE_VERSION,
        installed: true,
        carolAlive: alive,
        carolUrl: (hb && hb.url) || '',
        carolVersion: (hb && hb.version) || '',
        hbAgeMs: (hb && hb.ts) ? Math.max(0, Date.now() - hb.ts) : null,
        authOk: !!(hb && hb.authOk),
        hasAuth: !!(hb && hb.hasAuth),
        workshops: (hb && Array.isArray(hb.workshops)) ? hb.workshops : [],
        cacheCount: cacheCount
      };
    }

    function postToFrameTree(win, payload, depth) {
      if (!win || depth > 4) return;
      try { win.postMessage(payload, '*'); } catch (e0) {}
      try {
        for (var i = 0; i < win.frames.length; i++) {
          postToFrameTree(win.frames[i], payload, depth + 1);
        }
      } catch (e1) {}
    }

    function sendToPage(payload, targetWin) {
      if (targetWin) {
        try { targetWin.postMessage(payload, '*'); } catch (e0) {}
        return;
      }
      postToFrameTree(window, payload, 0);
    }

    function pushStatus(force, targetWin) {
      var st = currentStatusPayload();
      var key = [st.carolAlive, st.authOk, st.hasAuth, st.cacheCount, st.carolVersion, st.workshops.join(',')].join('|');
      if (!force && lastSentStatusKey === key) return;
      lastSentStatusKey = key;
      sendToPage(st, targetWin);
    }

    function pushLogsToPage(targetWin) {
      var logs = gmRead(KEY_LOGS, []);
      if (!Array.isArray(logs)) logs = [];
      sendToPage({
        source: 'nbp-carol-bridge',
        type: 'logs',
        logs: logs
      }, targetWin);
    }

    function deliverResponses(resMap) {
      if (!resMap || typeof resMap !== 'object') return;
      var ids = Object.keys(pendingReqs);
      for (var i = 0; i < ids.length; i++) {
        var reqId = ids[i];
        var res = resMap[reqId];
        if (!res) continue;
        var targetWin = pendingReqs[reqId] && pendingReqs[reqId].sourceWin;
        delete pendingReqs[reqId];
        sendToPage({
          source: 'nbp-carol-bridge',
          type: 'response',
          reqId: reqId,
          stockId: res.stockId,
          ok: !!res.ok,
          data: res.data || null,
          error: res.error || ''
        }, targetWin);
      }
    }

    window.addEventListener('message', function (e) {
      var msg = e.data;
      if (!msg || msg.source !== 'nbp-hud') return;
      if (msg.type === 'ping') {
        wakeCarol(true);
        pushStatus(true, e.source);
        pushLogsToPage(e.source);
        return;
      }
      if (msg.type === 'get_logs') {
        wakeCarol(false);
        pushStatus(true, e.source);
        pushLogsToPage(e.source);
        return;
      }
      if (msg.type === 'clear_logs') {
        gmWrite(KEY_LOGS, []);
        pushLogsToPage(e.source);
        return;
      }
      if (msg.type === 'clear_cache') {
        var prevCmd = gmRead(KEY_CMD, null);
        if (!prevCmd || (Date.now() - (prevCmd.ts || 0)) > 500) {
          gmWrite(KEY_CACHE, {});
          gmWrite(KEY_BUILT_Q, null);
          gmWrite(KEY_CAPTURED_Q, null);
          gmWrite(KEY_CMD, { id: 'cmd_' + Date.now(), cmd: 'clear_cache', ts: Date.now() });
          pushLog('info', 'BRIDGE', 'Bridge-Cache und gespeicherte Queries geleert');
        }
        pushStatus(true, e.source);
        pushLogsToPage(e.source);
        return;
      }
      if (msg.type === 'lookup') {
        var sid = normStock(msg.stockId);
        var reqId = String(msg.reqId || ('r_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7)));
        if (pendingReqs[reqId]) return;
        var existingReq = gmRead(KEY_REQ, null);
        if (existingReq && existingReq.id === reqId) return;
        if (!sid) {
          pushLog('warn', 'BRIDGE', 'Lookup abgelehnt: Ungültige Stock ID', String(msg.stockId || ''));
          sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: '', ok: false, error: 'Ungültige Stock ID' }, e.source);
          return;
        }
        if (!msg.force) {
          var cached = readCachedCar(sid);
          if (cached && cached.vin && cached.stateLabel && cached.position && (cached.mainWorkshop || cached.currentLocation) && Array.isArray(cached.spareParts)) {
            gmWrite(KEY_REQ, { id: reqId, stockId: sid, cached: true, ts: Date.now() });
            pushLog('ok', 'BRIDGE', 'Cache-Treffer für ' + sid, (cached.carName || '-') + ' · VIN ' + cached.vin + ' · ' + cached.stateLabel + ' · ' + cached.position);
            sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: true, data: cached, fromBridgeCache: true }, e.source);
            return;
          }
        }
        var reqStartTs = Date.now();
        var wasAlive = isCarolAlive();
        if (!wasAlive) wakeCarol(true);
        pendingReqs[reqId] = { stockId: sid, ts: reqStartTs, sourceWin: e.source };
        gmWrite(KEY_REQ, { id: reqId, stockId: sid, force: !!msg.force, ts: reqStartTs });
        pushLog('info', 'BRIDGE', 'Sende Lookup an Carol-Tab: ' + sid + (msg.force ? ' (force)' : ''), 'reqId=' + reqId);
        if (!wasAlive) {
          setTimeout(function () {
            if (!pendingReqs[reqId]) return;
            var hbNow = getHb();
            var woke = !!(hbNow && !hbNow.closed && hbNow.ts && hbNow.ts >= reqStartTs - 1000);
            if (woke) return;
            var tw = pendingReqs[reqId].sourceWin;
            delete pendingReqs[reqId];
            var stale = readCachedCar(sid);
            if (stale) {
              pushLog('warn', 'BRIDGE', 'Kein Carol-Tab aktiv — liefere Cache für ' + sid);
              sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: true, data: stale, fromBridgeCache: true }, tw);
            } else {
              pushLog('err', 'BRIDGE', 'Lookup fehlgeschlagen (' + sid + '): Kein offener Carol-Tab gefunden');
              sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: false, error: 'Kein offener Carol-Tab gefunden' }, tw);
            }
          }, 3000);
        }
        setTimeout(function () {
          if (!pendingReqs[reqId]) return;
          var tw = pendingReqs[reqId].sourceWin;
          delete pendingReqs[reqId];
          pushLog('err', 'BRIDGE', 'Zeitüberschreitung (18s) für ' + sid, 'reqId=' + reqId);
          sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: false, error: 'Zeitüberschreitung bei Carol-Abfrage' }, tw);
        }, 18000);
      }
    });

    if (typeof GM_addValueChangeListener === 'function') {
      GM_addValueChangeListener(KEY_RES, function (name, oldVal, newVal) {
        try {
          var parsed = typeof newVal === 'string' ? JSON.parse(newVal) : newVal;
          deliverResponses(parsed);
        } catch (e) {}
      });
      GM_addValueChangeListener(KEY_HB, function () {
        pushStatus(false);
      });
      GM_addValueChangeListener(KEY_LOGS, function () {
        pushLogsToPage();
      });
    }

    setInterval(function () {
      var hb = getHb();
      if (hb && !hb.closed && hb.ts && (Date.now() - hb.ts) > 25000) {
        wakeCarol(false);
      }
      pushStatus(false);
      if (Object.keys(pendingReqs).length) {
        deliverResponses(gmRead(KEY_RES, {}));
      }
    }, 3000);

    setTimeout(function () {
      wakeCarol(false);
      pushStatus(true);
      pushLogsToPage();
    }, 300);
    return;
  }

  var AUTH_STORAGE_KEY = 'authData';
  var TOKEN_URL = '/api/v1/auth/oauth/token';
  var GQL_URL = '/api/v1/refurbishment-aggregation/graphql';
  var TOKEN_SKEW_MS = 90000;
  var authRefreshPromise = null;
  var handledReqIds = {};
  var cachedHealedDetailsQuery = null;
  var workshopIdsCache = null;

  var pageWin = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;

  var OV_QUERY = 'query refurbishmentOverview($page: Int!, $pageSize: Int!, $filter: RefurbishmentOverviewFilter!) { refurbishmentOverview(page: $page, pageSize: $pageSize, filter: $filter) { items { id state vehicle { stockNumber } } } }';
  var DET_QUERY = 'query refurbishmentDetails($id: UUID!) { refurbishmentDetails(id: $id) { id refId state retailReady carPosition lastStateUpdatedOn createdOn currencyCode daysInCurrentState daysSincePreparationStarted completedReason cancelReason beautyShotsTakenOn refurbishmentType location { id name } vehicleLocation { id name } partner { id name } currentPartnerWorkshopConnection { mainWorkshop { branchId name } } spareParts { damageSpareParts { refurbishmentServiceId serviceName comment part type status } vehicleServiceSpareParts { refurbishmentServiceId serviceName comment status } serviceWorkSpareParts { refurbishmentServiceId serviceName comment status } } vehicle { stockNumber vin make model subModel } } }';
  var MIN_DET_QUERY = 'query refurbishmentDetails($id: UUID!) { refurbishmentDetails(id: $id) { id refId state retailReady carPosition lastStateUpdatedOn createdOn vehicle { stockNumber vin make model subModel } } }';
  var PA_QUERY = 'query entryCheckPostAuthorization($refurbishmentId: UUID!) { entryCheckPostAuthorization(refurbishmentId: $refurbishmentId) { id state items { id entityId entityType verified values { id sourceType state originalValue { payloadType ... on DamageTypePayload { area subArea partName typeName } ... on DamageServiceNamePayload { name type } ... on VehicleServiceNamePayload { name type } ... on ServiceBudgetPayload { budgetMinorUnits consumableCostMinorUnits sparePartCostMinorUnits } ... on ServiceCommentPayload { comment } ... on EcCommonPayload { sparePart { status comment lastStatusUpdatedOn } } } proposedValue { payloadType ... on DamageTypePayload { area subArea partName typeName } ... on DamageServiceNamePayload { name type } ... on VehicleServiceNamePayload { name type } ... on ServiceBudgetPayload { budgetMinorUnits consumableCostMinorUnits sparePartCostMinorUnits } ... on ServiceCommentPayload { comment } ... on EcCommonPayload { sparePart { status comment lastStatusUpdatedOn } } } } } } }';

  function readAuthData() {
    try {
      var raw = localStorage.getItem(AUTH_STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (e) {
      return null;
    }
  }

  function decodeJwtPayload(token) {
    try {
      var parts = String(token || '').split('.');
      if (parts.length < 2) return null;
      var payload = parts[1].replace(/-/g, '+').replace(/_/g, '/');
      while (payload.length % 4) payload += '=';
      var bin = atob(payload);
      try {
        return JSON.parse(decodeURIComponent(escape(bin)));
      } catch (e2) {
        return JSON.parse(bin);
      }
    } catch (e) {
      return null;
    }
  }

  function isTokenFresh(auth) {
    if (!auth || !auth.access_token) return false;
    var payload = decodeJwtPayload(auth.access_token);
    if (!payload || typeof payload.exp !== 'number') return true;
    return (payload.exp * 1000 - Date.now()) > TOKEN_SKEW_MS;
  }

  var nativeFetch = pageWin.fetch ? pageWin.fetch.bind(pageWin) : window.fetch.bind(window);

  async function refreshAuthToken(auth) {
    if (!auth || !auth.refresh_token) return auth && auth.access_token ? auth.access_token : null;
    if (authRefreshPromise) return authRefreshPromise;
    authRefreshPromise = (async function () {
      try {
        pushLog('info', 'CAROL', 'Erneuere Carol Access-Token…');
        var body = new URLSearchParams();
        body.set('grant_type', 'refresh_token');
        body.set('client_id', 'refurbishment');
        body.set('refresh_token', auth.refresh_token);
        var headers = {
          'Content-Type': 'application/x-www-form-urlencoded',
          'Accept': 'application/json'
        };
        if (auth.access_token) headers.authorization = 'Bearer ' + auth.access_token;
        var res = await nativeFetch(TOKEN_URL, {
          method: 'POST',
          headers: headers,
          body: body.toString(),
          credentials: 'include'
        });
        var data = null;
        try { data = await res.json(); } catch (e) {}
        var tokenObj = (data && data.access_token) ? data : (data && data.result && data.result.access_token ? data.result : null);
        if (!res.ok || !tokenObj) {
          pushLog('err', 'CAROL', 'Token-Refresh fehlgeschlagen (HTTP ' + res.status + ')');
          return auth.access_token || null;
        }
        var merged = Object.assign({}, auth, tokenObj);
        if (!merged.refresh_token) merged.refresh_token = auth.refresh_token;
        try { localStorage.setItem(AUTH_STORAGE_KEY, JSON.stringify(merged)); } catch (e) {}
        pushLog('ok', 'CAROL', 'Carol Access-Token erneuert');
        return merged.access_token;
      } catch (e) {
        pushLog('err', 'CAROL', 'Token-Refresh Ausnahme', String(e && e.message ? e.message : e));
        return auth.access_token || null;
      } finally {
        authRefreshPromise = null;
      }
    })();
    return authRefreshPromise;
  }

  async function getAccessToken(forceRefresh) {
    var auth = readAuthData();
    if (!auth || !auth.access_token) return null;
    if (!forceRefresh && isTokenFresh(auth)) return auth.access_token;
    return await refreshAuthToken(auth);
  }

  function frontendVersion() {
    try {
      return (pageWin.REACT_CFG && pageWin.REACT_CFG.VITE_INFO_VERSION) || 'v4.32.1';
    } catch (e) {
      return 'v4.32.1';
    }
  }

  async function gqlRaw(operationName, query, variables) {
    var t0 = Date.now();
    var token = await getAccessToken(false);
    if (!token) {
      return { status: 0, ok: false, json: null, error: 'Nicht in Carol eingeloggt (kein authData Token)', ms: 0 };
    }
    var headers = {
      'content-type': 'application/json',
      'accept-language': 'de-DE,de;q=0.9',
      'x-carol-frontend-version': frontendVersion(),
      'authorization': 'Bearer ' + token
    };
    var payload = JSON.stringify([{ operationName: operationName, variables: variables || {}, query: query }]);
    var res = await nativeFetch(GQL_URL, {
      method: 'POST',
      headers: headers,
      body: payload,
      credentials: 'include'
    });
    if (res.status === 401) {
      pushLog('warn', 'CAROL', 'GQL ' + operationName + ' HTTP 401 — versuche Token-Refresh');
      var fresh = await getAccessToken(true);
      if (fresh) {
        headers.authorization = 'Bearer ' + fresh;
        res = await nativeFetch(GQL_URL, {
          method: 'POST',
          headers: headers,
          body: payload,
          credentials: 'include'
        });
      }
    }
    var rawText = '';
    var json = null;
    try {
      rawText = await res.text();
      json = rawText ? JSON.parse(rawText) : null;
    } catch (e) {}
    var body = Array.isArray(json) ? (json[0] || null) : json;
    var ms = Date.now() - t0;
    return { status: res.status, ok: res.ok, json: body, rawText: rawText, ms: ms };
  }

  function gqlErrorMessages(body) {
    var errs = (body && Array.isArray(body.errors)) ? body.errors : [];
    var out = [];
    for (var i = 0; i < errs.length; i++) {
      var m = String(errs[i] && errs[i].message || '');
      if (m) out.push(m);
    }
    return out;
  }

  async function loadWorkshopIds() {
    if (workshopIdsCache && workshopIdsCache.length) return workshopIdsCache;
    var auth = readAuthData();
    var payload = decodeJwtPayload(auth && auth.access_token);
    var userId = payload && (payload.user_uuid || payload.userUuid || payload.sub);
    if (!userId) {
      pushLog('warn', 'CAROL', 'Keine user_uuid im Carol-JWT gefunden');
      return [];
    }
    var r = await gqlRaw(
      'user',
      'query user($id: UUID!) { user(id: $id) { userPartnerWorkshopConnections { mainWorkshop { branchId } } } }',
      { id: userId }
    );
    var conns = (r && r.json && r.json.data && r.json.data.user && r.json.data.user.userPartnerWorkshopConnections) || [];
    var ids = [];
    for (var i = 0; i < conns.length; i++) {
      var branchNum = Number(conns[i] && conns[i].mainWorkshop && conns[i].mainWorkshop.branchId);
      if (isFinite(branchNum) && branchNum > 0 && ids.indexOf(branchNum) === -1) ids.push(branchNum);
    }
    if (ids.length) {
      workshopIdsCache = ids;
      pushLog('ok', 'CAROL', 'Workshop-IDs geladen: ' + ids.join(', '), 'HTTP ' + r.status + ' · ' + r.ms + 'ms');
      beat();
    } else {
      var em = gqlErrorMessages(r && r.json);
      pushLog('warn', 'CAROL', 'Keine Workshop-IDs erhalten (HTTP ' + r.status + ')', em.join(' | ') || (r.rawText || '').slice(0, 300));
    }
    return ids;
  }

  function stripEmptyBlocks(q) {
    var cur = q;
    var prev = '';
    while (prev !== cur) {
      prev = cur;
      cur = cur.replace(/\b\w+\s*\{\s*\}/g, '');
    }
    return cur.replace(/\s+/g, ' ').trim();
  }

  function findBlockRange(query, blockName) {
    var escaped = blockName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    var re = new RegExp('\\b' + escaped + '\\s*\\{', 'g');
    var m = re.exec(query);
    if (!m) return null;
    var openIdx = query.indexOf('{', m.index);
    if (openIdx < 0) return null;
    var depth = 0;
    for (var i = openIdx; i < query.length; i++) {
      if (query[i] === '{') depth++;
      else if (query[i] === '}') {
        depth--;
        if (depth === 0) return { start: m.index, open: openIdx, close: i };
      }
    }
    return null;
  }

  function stripSubselection(query, fieldName) {
    if (!fieldName) return query;
    var range = findBlockRange(query, fieldName);
    if (!range) return query;
    return stripEmptyBlocks(query.slice(0, range.open) + ' ' + query.slice(range.close + 1));
  }

  function pruneQueryField(query, fieldName, parentField) {
    if (!fieldName) return query;
    var escaped = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    if (parentField && parentField !== 'refurbishmentDetails' && parentField !== 'refurbishmentOverview' && parentField !== 'items') {
      var range = findBlockRange(query, parentField);
      if (range) {
        var inner = query.slice(range.open + 1, range.close);
        var nextInner = inner.replace(new RegExp('\\b' + escaped + '\\s*\\{[^{}]*\\}', 'g'), '');
        nextInner = nextInner.replace(new RegExp('\\b' + escaped + '\\b', 'g'), '');
        if (nextInner !== inner) {
          return stripEmptyBlocks(query.slice(0, range.open + 1) + nextInner + query.slice(range.close));
        }
      }
    }
    var next = query.replace(new RegExp('\\b' + escaped + '\\s*\\{[^{}]*\\}', 'g'), '');
    next = next.replace(new RegExp('\\b' + escaped + '\\b', 'g'), '');
    return stripEmptyBlocks(next);
  }

  function expandObjectField(query, fieldName) {
    if (!fieldName) return query;
    var escaped = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return query.replace(new RegExp('\\b' + escaped + '\\b(?!\\s*\\{)'), fieldName + ' { id name branchName title label city }');
  }

  async function gqlSelfHealing(opName, query, variables) {
    var cur = query;
    var lastStatus = 0;
    var lastErrors = [];
    var lastRaw = '';
    var pruned = [];
    for (var attempt = 0; attempt < 12; attempt++) {
      var r = await gqlRaw(opName, cur, variables);
      lastStatus = r.status;
      lastRaw = r.rawText || '';
      if (r.error) {
        return { data: null, query: cur, status: r.status, errors: [r.error], rawText: lastRaw, pruned: pruned };
      }
      var j = r && r.json;
      var errs = gqlErrorMessages(j);
      lastErrors = errs;
      if (j && j.data && !errs.length) {
        return { data: j.data, query: cur, status: r.status, errors: [], rawText: lastRaw, pruned: pruned, ms: r.ms };
      }
      if (j && j.data && Object.keys(j.data).some(function (k) { return j.data[k] != null; })) {
        return { data: j.data, query: cur, status: r.status, errors: errs, rawText: lastRaw, pruned: pruned, ms: r.ms };
      }
      if (!errs.length) break;
      var changed = false;
      for (var i = 0; i < errs.length; i++) {
        var msg = errs[i];
        var mPath = msg.match(/FieldUndefined@\[([^\]]+)\]/i);
        var parentField = '';
        if (mPath && mPath[1]) {
          var segs = mPath[1].split('/');
          if (segs.length >= 2) parentField = segs[segs.length - 2];
        }
        var mUnknown = msg.match(/Cannot query field "([^"]+)"/i)
          || msg.match(/Field "([^"]+)" is not defined/i)
          || msg.match(/Field '([^']+)' in type '[^']+' is undefined/i)
          || msg.match(/Field '([^']+)' doesn't exist/i);
        if (mUnknown) {
          var next1 = pruneQueryField(cur, mUnknown[1], parentField);
          if (next1 !== cur) { cur = next1; pruned.push(parentField ? (parentField + '.' + mUnknown[1]) : mUnknown[1]); changed = true; }
          continue;
        }
        var mSub = msg.match(/Field "([^"]+)" of type "[^"]+" must have a selection of subfields/i)
          || msg.match(/SubselectionRequired@\[[^\]]*\/([^\/\]]+)\]/i)
          || msg.match(/Field '([^']+)' .*must have a subselection/i);
        if (mSub) {
          var next2 = expandObjectField(cur, mSub[1]);
          if (next2 !== cur) { cur = next2; changed = true; }
          continue;
        }
        var mNoSub = msg.match(/Field "([^"]+)" must not have a selection/i)
          || msg.match(/SubselectionNotAllowed@\[[^\]]*\/([^\/\]]+)\]/i);
        if (mNoSub) {
          var next3 = stripSubselection(cur, mNoSub[1]);
          if (next3 !== cur) { cur = next3; changed = true; }
        }
      }
      if (!changed) break;
    }
    return { data: null, query: cur, status: lastStatus, errors: lastErrors, rawText: lastRaw, pruned: pruned };
  }

  function getDetailsQuery() {
    var captured = gmRead(KEY_CAPTURED_Q, null);
    if (captured && captured.query && /refurbishmentDetails/.test(captured.query)) {
      return { source: 'captured', operationName: captured.operationName || 'refurbishmentDetails', query: captured.query };
    }
    if (cachedHealedDetailsQuery && cachedHealedDetailsQuery.query) return cachedHealedDetailsQuery;
    var cachedBuilt = gmRead(KEY_BUILT_Q, null);
    if (cachedBuilt && cachedBuilt.query) {
      cachedHealedDetailsQuery = cachedBuilt;
      return cachedBuilt;
    }
    return { source: 'builtin', operationName: 'refurbishmentDetails', query: DET_QUERY };
  }

  function collectKeyValues(node, out, path, depth) {
    if (!node || typeof node !== 'object' || depth > 5) return;
    if (Array.isArray(node)) {
      for (var i = 0; i < Math.min(node.length, 15); i++) {
        collectKeyValues(node[i], out, path, depth + 1);
      }
      return;
    }
    var keys = Object.keys(node);
    for (var k = 0; k < keys.length; k++) {
      var key = keys[k];
      var val = node[key];
      if (val == null) continue;
      var fullKey = path ? path + '.' + key : key;
      if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
        out.push({ key: key, path: fullKey, val: val });
      } else if (typeof val === 'object' && !Array.isArray(val)) {
        var sv = strVal(val);
        if (sv) out.push({ key: key, path: fullKey, val: sv });
        collectKeyValues(val, out, fullKey, depth + 1);
      }
    }
  }

  function findFirstValue(kvs, regexList) {
    for (var r = 0; r < regexList.length; r++) {
      var re = regexList[r];
      for (var i = 0; i < kvs.length; i++) {
        if (re.test(kvs[i].key) || re.test(kvs[i].path)) {
          var v = kvs[i].val;
          if (typeof v === 'string' && v.trim()) return v.trim();
          if (typeof v === 'number') return v;
        }
      }
    }
    return '';
  }

  function findFirstBool(kvs, regexList) {
    for (var r = 0; r < regexList.length; r++) {
      var re = regexList[r];
      for (var i = 0; i < kvs.length; i++) {
        if ((re.test(kvs[i].key) || re.test(kvs[i].path)) && kvs[i].val === true) return true;
      }
    }
    return false;
  }

  function buildCarName(root) {
    var veh = (root && (root.vehicle || root.car)) || root || {};
    var full = strVal(veh.fullName) || strVal(veh.title) || strVal(veh.displayName) || strVal(veh.vehicleName) || strVal(veh.carName);
    if (full) {
      full = full.replace(/^[A-Z]{2}\d{4,}\s*[-–]\s*/i, '').trim();
      if (full) return full;
    }
    var make = strVal(veh.make) || strVal(veh.brand) || strVal(veh.manufacturer);
    var model = strVal(veh.model) || strVal(veh.modelName) || strVal(veh.series);
    var sub = strVal(veh.subModel) || strVal(veh.modelVariant) || strVal(veh.variant) || strVal(veh.trim) || strVal(veh.engineType) || strVal(veh.fuelType);
    var parts = [];
    if (make) parts.push(make);
    if (model && (!make || model.toLowerCase().indexOf(make.toLowerCase()) < 0)) parts.push(model);
    else if (model && make && model.toLowerCase().indexOf(make.toLowerCase()) >= 0) parts = [model];
    if (sub && parts.join(' ').toLowerCase().indexOf(sub.toLowerCase()) < 0) parts.push(sub);
    return parts.join(' ').trim();
  }

  function paEffectiveVal(item) {
    var vals = (item && item.values) || [];
    var i;
    for (i = 0; i < vals.length; i++) {
      if (vals[i] && vals[i].sourceType === 'POST_AUTHORIZATION' && vals[i].proposedValue) {
        return { payload: vals[i].proposedValue, state: vals[i].state };
      }
    }
    for (i = 0; i < vals.length; i++) {
      if (vals[i] && vals[i].sourceType === 'AUTHORIZATION' && vals[i].proposedValue) {
        return { payload: vals[i].proposedValue, state: vals[i].state };
      }
    }
    for (i = 0; i < vals.length; i++) {
      var ecVal = vals[i];
      if (ecVal && ecVal.sourceType === 'ENTRY_CHECK') {
        if (item.verified && ecVal.proposedValue) return { payload: ecVal.proposedValue, state: ecVal.state };
        if (ecVal.originalValue) return { payload: ecVal.originalValue, state: ecVal.state };
        if (ecVal.proposedValue) return { payload: ecVal.proposedValue, state: ecVal.state };
      }
    }
    return null;
  }

  function joinUniqueComments(list) {
    var out = [];
    var seen = {};
    for (var i = 0; i < list.length; i++) {
      var c = cleanCarolComment(list[i]);
      if (!c) continue;
      var k = c.toLowerCase();
      if (seen[k]) continue;
      var covered = false;
      for (var j = 0; j < out.length; j++) {
        if (out[j].toLowerCase().indexOf(k) >= 0) { covered = true; break; }
      }
      if (covered) continue;
      seen[k] = true;
      out.push(c);
    }
    return out.join(' · ');
  }

  function extractSpareParts(detObj, paObj) {
    var detSpare = detObj && detObj.spareParts;
    var detRows = [];
    var detById = {};
    var groups = [
      { key: 'damageSpareParts', cat: 'Schaden' },
      { key: 'vehicleServiceSpareParts', cat: 'Fahrzeugservice' },
      { key: 'serviceWorkSpareParts', cat: 'Wartung' }
    ];
    for (var g = 0; g < groups.length; g++) {
      var arr = (detSpare && Array.isArray(detSpare[groups[g].key])) ? detSpare[groups[g].key] : [];
      for (var a = 0; a < arr.length; a++) {
        var row = arr[a];
        if (!row) continue;
        var entry = {
          id: String(row.refurbishmentServiceId || ''),
          service: String(row.serviceName || '').trim(),
          part: String(row.part || '').trim(),
          type: String(row.type || '').trim(),
          comment: cleanCarolComment(row.comment),
          status: String(row.status || '').trim(),
          category: groups[g].cat
        };
        detRows.push(entry);
        if (entry.id && !detById[entry.id]) detById[entry.id] = entry;
      }
    }

    var result = [];
    var usedIds = {};
    var paItems = (paObj && Array.isArray(paObj.items)) ? paObj.items : [];
    if (paItems.length) {
      var byEntity = {};
      var entityOrder = [];
      for (var i = 0; i < paItems.length; i++) {
        var it = paItems[i];
        if (!it || !it.entityId) continue;
        if (!byEntity[it.entityId]) {
          byEntity[it.entityId] = [];
          entityOrder.push(it.entityId);
        }
        byEntity[it.entityId].push(it);
      }
      for (var e = 0; e < entityOrder.length; e++) {
        var entityId = entityOrder[e];
        var eItems = byEntity[entityId];
        var effMap = {};
        for (var n = 0; n < eItems.length; n++) {
          var eff = paEffectiveVal(eItems[n]);
          if (eff && eff.payload && eff.payload.payloadType) {
            effMap[eff.payload.payloadType] = eff;
          }
        }
        var ecCommon = effMap.EC_COMMON_PAYLOAD;
        if (!ecCommon || !ecCommon.payload || !ecCommon.payload.sparePart) continue;
        var declined = false;
        var ptKeys = Object.keys(effMap);
        for (var p = 0; p < ptKeys.length; p++) {
          var pt = ptKeys[p];
          if (effMap[pt].state === 'DECLINED' && pt !== 'DAMAGE_CANCELLATION') {
            declined = true;
            break;
          }
        }
        if (declined) continue;
        var detMatch = detById[entityId] || null;
        var nameEff = effMap.VEHICLE_SERVICE_NAME || effMap.DAMAGE_SERVICE_NAME;
        var dmgEff = effMap.DAMAGE_TYPE;
        var srvCommentEff = effMap.SERVICE_COMMENT;
        var budgetEff = effMap.SERVICE_BUDGET;
        var sp = ecCommon.payload.sparePart;
        var serviceName = (nameEff && nameEff.payload && nameEff.payload.name ? String(nameEff.payload.name).trim() : '')
          || (detMatch ? detMatch.service : '');
        var partBits = [];
        if (dmgEff && dmgEff.payload) {
          if (dmgEff.payload.partName) partBits.push(String(dmgEff.payload.partName).trim());
          if (dmgEff.payload.typeName) partBits.push(String(dmgEff.payload.typeName).trim());
        } else if (detMatch && detMatch.part) {
          partBits.push(detMatch.part);
        }
        var partLabel = partBits.filter(Boolean).join(' · ');
        if (!serviceName && partLabel) {
          serviceName = partLabel;
          partLabel = '';
        }
        var comment = joinUniqueComments([
          sp.comment,
          srvCommentEff && srvCommentEff.payload ? srvCommentEff.payload.comment : '',
          detMatch ? detMatch.comment : ''
        ]);
        var rawStatus = String(sp.status || (detMatch ? detMatch.status : '') || '').trim();
        var mappedSt = mapSpareStatus(rawStatus);
        var costVal = (budgetEff && budgetEff.payload && budgetEff.payload.sparePartCostMinorUnits != null && !isNaN(Number(budgetEff.payload.sparePartCostMinorUnits)))
          ? Number(budgetEff.payload.sparePartCostMinorUnits)
          : null;
        usedIds[entityId] = true;
        result.push({
          id: entityId,
          service: serviceName || 'Ersatzteil',
          part: partLabel,
          comment: comment,
          status: rawStatus,
          statusLabel: mappedSt.label,
          statusTone: mappedSt.tone,
          costMinorUnits: costVal,
          lastStatusUpdatedOn: sp.lastStatusUpdatedOn || '',
          category: detMatch ? detMatch.category : (dmgEff ? 'Schaden' : 'Service')
        });
      }
    }

    for (var d = 0; d < detRows.length; d++) {
      var dr = detRows[d];
      if (dr.id && usedIds[dr.id]) continue;
      var dup = false;
      for (var r = 0; r < result.length; r++) {
        if (result[r].service && dr.service && result[r].service.toLowerCase() === dr.service.toLowerCase() && result[r].comment === dr.comment) {
          dup = true;
          break;
        }
      }
      if (dup) continue;
      var stMap = mapSpareStatus(dr.status);
      result.push({
        id: dr.id,
        service: dr.service || dr.part || 'Ersatzteil',
        part: (dr.service && dr.part && dr.service !== dr.part) ? dr.part : '',
        comment: dr.comment,
        status: dr.status,
        statusLabel: stMap.label,
        statusTone: stMap.tone,
        costMinorUnits: null,
        lastStatusUpdatedOn: '',
        category: dr.category
      });
    }

    return result;
  }

  function extractCarData(det, ovItem, fallbackStockId, paObj) {
    var merged = Object.assign({}, ovItem || {}, det || {});
    if (ovItem && ovItem.vehicle && det && det.vehicle) {
      merged.vehicle = Object.assign({}, ovItem.vehicle, det.vehicle);
    }
    var kvs = [];
    collectKeyValues(merged, kvs, '', 0);

    var stockId = normStock(
      (merged.vehicle && (merged.vehicle.stockNumber || merged.vehicle.stockId)) ||
      merged.stockNumber ||
      merged.stockId ||
      findFirstValue(kvs, [/^stockNumber$/i, /^stockId$/i, /^stock_number$/i]) ||
      fallbackStockId
    );
    var refurbId = String(merged.id || (ovItem && ovItem.id) || '').trim();
    var refurbNumber = strVal(merged.refId) || strVal(merged.refurbishmentNumber) || String(findFirstValue(kvs, [/^refId$/i, /^refurbishmentNumber$/i, /^refurbNumber$/i]) || '');
    var vin = String(
      (merged.vehicle && merged.vehicle.vin) ||
      merged.vin ||
      findFirstValue(kvs, [/^vin$/i, /vehicle\.vin$/i]) ||
      ''
    ).trim().toUpperCase();
    if (vin && !/^[A-HJ-NPR-Z0-9]{11,17}$/i.test(vin)) vin = '';

    var carName = buildCarName(merged) || buildCarName(ovItem || {});

    var rawState = strVal(merged.state) || strVal(merged.status) || strVal(merged.refurbishmentState) ||
      String(findFirstValue(kvs, [/^state$/i, /^refurbishmentState$/i, /^status$/i]) || '');
    var mappedState = mapState(rawState);

    var rta = merged.returnToAuto1;
    var rtaTruthy = false;
    var rtaDate = '';
    if (rta === true) {
      rtaTruthy = true;
    } else if (typeof rta === 'string' && rta.trim() && !/^(false|none|no|null)$/i.test(rta.trim())) {
      rtaTruthy = true;
      rtaDate = formatDeDate(rta) ? rta : '';
    } else if (rta && typeof rta === 'object') {
      var rtaKeys = Object.keys(rta).filter(function (k) { return k !== '__typename' && rta[k] != null && rta[k] !== '' && rta[k] !== false; });
      if (rtaKeys.length) {
        rtaTruthy = true;
        rtaDate = rta.markedOn || rta.createdOn || rta.updatedOn || rta.date || rta.timestamp || '';
      }
    }

    var b2a1DateRaw = rtaDate || findFirstValue(kvs, [
      /b2a1.*(at|on|date|time)/i,
      /(marked|flagged).*b2a1/i,
      /returnToAuto1\.(markedOn|createdOn|updatedOn|date)/i,
      /(return|back).*auto1.*(at|on|date|time)/i
    ]);
    var b2a1Bool = rtaTruthy || findFirstBool(kvs, [/b2a1/i, /backToAuto1/i, /returnToAuto1/i, /flaggedForReturn/i]);
    var isB2a1 = !!(b2a1DateRaw || b2a1Bool || /B2A1|RETURN_TO_AUTO1|BACK_TO_AUTO1|FLAGGED_FOR_RETURN/i.test(rawState));

    var lastStateDateRaw = merged.lastStateUpdatedOn || findFirstValue(kvs, [/^lastStateUpdatedOn$/i]);
    var startDateRaw = findFirstValue(kvs, [
      /^refurbishmentStarted(At|On|Date)?$/i,
      /^started(At|On|Date)?$/i,
      /^startDate$/i,
      /^createdOn$/i,
      /^createdAt$/i
    ]);
    var completedDateRaw = findFirstValue(kvs, [
      /^refurbishmentCompleted(At|On|Date)?$/i,
      /^completed(At|On|Date)?$/i,
      /^finished(At|On|Date)?$/i
    ]);

    var subBadges = [];
    if (isB2a1) {
      var b2d = formatDeDate(b2a1DateRaw || lastStateDateRaw);
      subBadges.push({ text: b2d ? ('Als B2A1 markiert am ' + b2d) : 'Als B2A1 markiert', tone: 'b2a1' });
    }
    if (mappedState.tone === 'green') {
      var cd = formatDeDate(completedDateRaw || lastStateDateRaw);
      if (cd) subBadges.push({ text: 'Fertiggestellt am ' + cd, tone: 'green' });
    } else if (mappedState.tone === 'orange') {
      var sd = formatDeDate(lastStateDateRaw || startDateRaw);
      if (sd) subBadges.push({ text: 'Refurbishment begonnen am ' + sd, tone: 'blue' });
    } else if (lastStateDateRaw && !isB2a1) {
      var ld = formatDeDate(lastStateDateRaw);
      if (ld) subBadges.push({ text: (mappedState.label || 'Status') + ' am ' + ld, tone: 'blue' });
    }

    var rawPos = strVal(merged.carPosition) || findFirstValue(kvs, [
      /^carPosition$/i,
      /^vehiclePosition$/i,
      /^parkingPosition$/i,
      /^compoundPosition$/i,
      /^yardPosition$/i,
      /^currentPosition$/i,
      /^position$/i,
      /vehicle\.position$/i,
      /vehicle\.vehiclePosition$/i,
      /^retailStatus$/i,
      /^vehicleLocationStatus$/i
    ]);
    var position = mapPosition(rawPos) || (merged.retailReady === true ? 'Retail Ready' : '');

    var mainWorkshop = strVal(merged.currentPartnerWorkshopConnection && merged.currentPartnerWorkshopConnection.mainWorkshop)
      || strVal(merged.mainWorkshop)
      || strVal(merged.partner)
      || strVal(merged.workshop)
      || String(findFirstValue(kvs, [/currentPartnerWorkshopConnection\.mainWorkshop\.name$/i, /mainWorkshop\.name$/i, /^mainWorkshop$/i, /^productionCenter$/i, /^primaryLocation$/i, /^workshop$/i]) || '');
    var currentLocation = strVal(merged.vehicleLocation)
      || strVal(merged.location)
      || strVal(merged.currentLocation)
      || String(findFirstValue(kvs, [/^vehicleLocation$/i, /^currentLocation$/i, /^location$/i]) || '');

    var carolUrl = refurbId
      ? ('https://carol.autohero.com/de-DE/refurbishment/' + refurbId)
      : ('https://carol.autohero.com/de-DE/refurbishment?rsv=' + encodeURIComponent(stockId));

    return {
      stockId: stockId,
      refurbId: refurbId,
      refurbNumber: refurbNumber,
      carName: carName,
      vin: vin,
      state: rawState,
      stateLabel: mappedState.label,
      stateTone: mappedState.tone,
      subBadge: subBadges.length ? subBadges[0].text : '',
      subBadges: subBadges,
      isB2a1: isB2a1,
      position: position,
      mainWorkshop: mainWorkshop,
      currentLocation: currentLocation,
      currencyCode: strVal(merged.currencyCode) || 'EUR',
      spareParts: extractSpareParts(det, paObj),
      hasPa: !!paObj,
      carolUrl: carolUrl,
      fetchedAt: Date.now()
    };
  }

  async function queryOverviewForStock(sid, workshops) {
    var filter = { stockNumbers: [sid] };
    if (workshops && workshops.length) filter.mainWorkshopIds = workshops;
    var res = await gqlSelfHealing('refurbishmentOverview', OV_QUERY, {
      page: 0,
      pageSize: 20,
      filter: filter
    });
    var items = res && res.data && res.data.refurbishmentOverview && res.data.refurbishmentOverview.items;
    pushLog(
      (items && items.length) ? 'ok' : (res.errors && res.errors.length ? 'warn' : 'info'),
      'CAROL',
      'refurbishmentOverview (' + sid + '): ' + (items ? items.length + ' Treffer' : 'keine Daten') + ' · HTTP ' + res.status + (res.ms ? ' · ' + res.ms + 'ms' : ''),
      'filter=' + JSON.stringify(filter) +
      (res.errors && res.errors.length ? ' · errors=' + res.errors.join(' | ') : '')
    );
    return { items: items || [], res: res };
  }

  async function lookupCarInCarol(stockId) {
    var sid = normStock(stockId);
    if (!sid) throw new Error('Ungültige Stock ID');

    pushLog('info', 'CAROL', 'Lookup gestartet: ' + sid);

    var workshops = await loadWorkshopIds();
    var q1 = await queryOverviewForStock(sid, workshops);
    var items = q1.items;
    var lastRes = q1.res;

    if (!items.length && workshops.length) {
      pushLog('info', 'CAROL', 'Kein Treffer mit mainWorkshopIds — wiederhole Suche global für ' + sid);
      var q2 = await queryOverviewForStock(sid, []);
      items = q2.items;
      lastRes = q2.res;
    }

    if (!items.length) {
      if (lastRes && lastRes.status === 0 && lastRes.errors && lastRes.errors.length) {
        throw new Error(lastRes.errors[0]);
      }
      if (lastRes && lastRes.status && lastRes.status !== 200) {
        throw new Error('Carol API HTTP ' + lastRes.status + (lastRes.errors && lastRes.errors.length ? ': ' + lastRes.errors[0] : ''));
      }
      if (lastRes && lastRes.errors && lastRes.errors.length) {
        throw new Error('Carol GraphQL Fehler: ' + lastRes.errors[0]);
      }
      throw new Error('Stock ID ' + sid + ' nicht in Carol gefunden');
    }

    var item = items[0];
    for (var i = 0; i < items.length; i++) {
      var itSid = normStock(items[i] && items[i].vehicle && items[i].vehicle.stockNumber);
      if (itSid === sid) { item = items[i]; break; }
    }

    var detData = null;
    var paData = null;
    if (item && item.id) {
      var detSpec = getDetailsQuery();
      var both = await Promise.all([
        gqlSelfHealing('refurbishmentDetails', detSpec.query, { id: item.id }),
        gqlRaw('entryCheckPostAuthorization', PA_QUERY, { refurbishmentId: item.id }).catch(function () { return null; })
      ]);
      var detRes = both[0];
      var paRes = both[1];
      if (paRes && paRes.json && paRes.json.data && paRes.json.data.entryCheckPostAuthorization) {
        paData = paRes.json.data.entryCheckPostAuthorization;
      }
      if (detRes && detRes.data && detRes.data.refurbishmentDetails) {
        detData = detRes.data.refurbishmentDetails;
        if (detSpec.source === 'builtin' && detRes.query) {
          cachedHealedDetailsQuery = { source: 'healed', operationName: 'refurbishmentDetails', query: detRes.query };
          gmWrite(KEY_BUILT_Q, cachedHealedDetailsQuery);
        }
        pushLog(
          'ok',
          'CAROL',
          'refurbishmentDetails (' + sid + ') geladen · HTTP ' + detRes.status + (detRes.ms ? ' · ' + detRes.ms + 'ms' : ''),
          'src=' + detSpec.source +
          ' · refId=' + (detData.refId || '-') +
          ' · state=' + (detData.state || '-') +
          ' · carPosition=' + (detData.carPosition || '-') +
          ' · retailReady=' + String(detData.retailReady) +
          ' · lastStateUpdatedOn=' + (detData.lastStateUpdatedOn || '-') +
          ' · pa=' + (paData && paData.items ? paData.items.length + ' items' : 'none') +
          (detRes.pruned && detRes.pruned.length ? ' · pruned=' + detRes.pruned.join(',') : '')
        );
      } else {
        pushLog(
          'warn',
          'CAROL',
          'refurbishmentDetails fehlgeschlagen (' + sid + ') · HTTP ' + (detRes ? detRes.status : 0) + ' — versuche Minimal-Details',
          (detRes && detRes.errors && detRes.errors.length) ? detRes.errors.join(' | ') : ''
        );
        var minDet = await gqlSelfHealing('refurbishmentDetails', MIN_DET_QUERY, { id: item.id });
        if (minDet && minDet.data && minDet.data.refurbishmentDetails) {
          detData = minDet.data.refurbishmentDetails;
          pushLog('ok', 'CAROL', 'Minimal-Details geladen (' + sid + ')');
        }
      }
    }

    var info = extractCarData(detData, item, sid, paData);
    var saved = writeCachedCar(info);
    pushLog(
      'ok',
      'CAROL',
      'Lookup erfolgreich: ' + sid + (info.carName ? ' · ' + info.carName : ''),
      'VIN=' + (info.vin || '-') + ' · Ref=' + (info.refurbNumber || '-') + ' · Status=' + (info.stateLabel || info.state || '-') + ' · Pos=' + (info.position || '-') + ' · Standort=' + (info.mainWorkshop || info.currentLocation || '-') + ' · Ersatzteile=' + (info.spareParts ? info.spareParts.length : 0)
    );
    return saved || info;
  }

  function storeResponse(reqId, stockId, ok, data, error) {
    var map = gmRead(KEY_RES, {});
    if (!map || typeof map !== 'object') map = {};
    map[reqId] = { id: reqId, stockId: stockId, ok: !!ok, data: data || null, error: error || '', ts: Date.now() };
    var keys = Object.keys(map);
    if (keys.length > MAX_RES_ITEMS) {
      keys.sort(function (a, b) { return (map[a].ts || 0) - (map[b].ts || 0); });
      for (var i = 0; i < keys.length - MAX_RES_ITEMS; i++) delete map[keys[i]];
    }
    gmWrite(KEY_RES, map);
  }

  async function processRequest(req) {
    if (!req || !req.id || !req.stockId) return;
    if (req.cached || req.offline) return;
    if (handledReqIds[req.id]) return;
    if ((Date.now() - (req.ts || 0)) > 20000) return;
    var hb = getHb();
    if (hb && !hb.closed && hb.tabId && hb.tabId !== TAB_ID && (Date.now() - hb.ts) < 9000) return;
    handledReqIds[req.id] = true;
    beat(true);

    var sid = normStock(req.stockId);
    try {
      if (!req.force) {
        var cached = readCachedCar(sid);
        if (cached && cached.vin && cached.stateLabel && cached.position && (cached.mainWorkshop || cached.currentLocation) && Array.isArray(cached.spareParts)) {
          pushLog('ok', 'CAROL', 'Cache-Treffer (Carol-Tab) für ' + sid);
          storeResponse(req.id, sid, true, cached, '');
          return;
        }
      }
      var data = await lookupCarInCarol(sid);
      storeResponse(req.id, sid, true, data, '');
    } catch (err) {
      var msg = String(err && err.message ? err.message : err);
      pushLog('err', 'CAROL', 'Lookup Fehler (' + sid + '): ' + msg);
      storeResponse(req.id, sid, false, null, msg);
    }
  }

  function scrapeCurrentCarolDom() {
    try {
      var mUrl = location.pathname.match(/\/refurbishment\/([0-9a-f-]{36})/i);
      if (!mUrl || !document.body) return;
      var text = document.body.innerText || '';
      if (!text || text.length < 40) return;
      var stockId = '';
      var carName = '';
      var headings = document.querySelectorAll('h1, h2, h3, [class*="title"], [class*="Title"]');
      for (var i = 0; i < headings.length; i++) {
        var t = String(headings[i].textContent || '').replace(/\s+/g, ' ').trim();
        var mh = t.match(/^([A-Z]{2}\d{4,})\s*[-–]\s*(.+)$/);
        if (mh) {
          stockId = mh[1].toUpperCase();
          carName = mh[2].trim();
          break;
        }
      }
      if (!stockId) {
        var ms = text.match(/\b([A-Z]{2}\d{5,})\b\s*[-–]\s*([^\n]+)/);
        if (ms) { stockId = ms[1].toUpperCase(); carName = ms[2].trim(); }
      }
      if (!stockId) return;

      var vin = '';
      var mVin = text.match(/VIN\s*:\s*([A-HJ-NPR-Z0-9]{11,17})/i);
      if (mVin) vin = mVin[1].toUpperCase();

      var refurbNumber = '';
      var mRef = text.match(/Refurbishment\s*n[°ºo.]?\s*:\s*([A-Z0-9-]+)/i);
      if (mRef) refurbNumber = mRef[1].trim();

      var position = '';
      var mPos = text.match(/Position des Fahrzeugs\s*:\s*([^\n]+)/i) || text.match(/Vehicle position\s*:\s*([^\n]+)/i);
      if (mPos) position = mPos[1].trim();

      var mainWorkshop = '';
      var mWs = text.match(/Hauptstandort\s*:\s*([^\n]+)/i);
      if (mWs) mainWorkshop = mWs[1].trim();

      var subBadges = [];
      var isB2a1 = false;
      var mB2 = text.match(/Als B2A1 markiert[^\n]*/i);
      if (mB2) { isB2a1 = true; subBadges.push({ text: mB2[0].trim(), tone: 'b2a1' }); }
      var mBeg = text.match(/Refurbishment begonnen[^\n]*/i);
      if (mBeg) subBadges.push({ text: mBeg[0].trim(), tone: 'blue' });
      var mFin = text.match(/Fertiggestellt\s+(?:on|am)\s+[^\n]*/i) || text.match(/Refurbishment abgeschlossen[^\n]*/i);
      if (mFin) subBadges.push({ text: mFin[0].trim(), tone: 'green' });

      var stateLabel = '';
      var stateTone = 'gray';
      var lines = text.split('\n').map(function (x) { return x.trim(); }).filter(Boolean);
      for (var l = 0; l < Math.min(lines.length, 30); l++) {
        if (/^(Aufbereitung|Fertiggestellt|Eingangscheck|Exit Check|Bereit zur Aufbereitung|Abgebrochen|In Zulieferung)$/i.test(lines[l])) {
          stateLabel = lines[l];
          stateTone = mapState(stateLabel).tone;
          break;
        }
      }

      writeCachedCar({
        stockId: stockId,
        refurbId: mUrl[1],
        refurbNumber: refurbNumber,
        carName: carName,
        vin: vin,
        stateLabel: stateLabel,
        stateTone: stateTone,
        subBadge: subBadges.length ? subBadges[0].text : '',
        subBadges: subBadges,
        isB2a1: isB2a1,
        position: position,
        mainWorkshop: mainWorkshop,
        carolUrl: location.href
      });
    } catch (e) {}
  }

  function installFetchCapture() {
    try {
      var orig = pageWin.fetch;
      if (!orig || orig.__nbpHooked) return;
      var wrapped = function (input, init) {
        var url = typeof input === 'string' ? input : (input && input.url ? input.url : '');
        var reqBody = init && typeof init.body === 'string' ? init.body : '';
        var p = orig.apply(this, arguments);
        if (url.indexOf('/refurbishment-aggregation/graphql') >= 0) {
          try {
            if (reqBody && reqBody.indexOf('refurbishmentDetails') >= 0) {
              var parsedReq = JSON.parse(reqBody);
              var reqArr = Array.isArray(parsedReq) ? parsedReq : [parsedReq];
              for (var q = 0; q < reqArr.length; q++) {
                var op = reqArr[q];
                if (op && op.query && /refurbishmentDetails/.test(op.query) && op.query.indexOf('mutation') < 0 && /vehicle|state|refId/i.test(op.query)) {
                  gmWrite(KEY_CAPTURED_Q, {
                    operationName: op.operationName || 'refurbishmentDetails',
                    query: op.query
                  });
                  break;
                }
              }
            }
          } catch (e1) {}
          p.then(function (resp) {
            try {
              resp.clone().json().then(function (j) {
                var arr = Array.isArray(j) ? j : [j];
                for (var k = 0; k < arr.length; k++) {
                  var row = arr[k];
                  if (row && row.data && row.data.refurbishmentDetails) {
                    var info = extractCarData(row.data.refurbishmentDetails, null, '');
                    if (info && info.stockId) writeCachedCar(info);
                  }
                }
              }).catch(function () {});
            } catch (e2) {}
          }).catch(function () {});
        }
        return p;
      };
      wrapped.__nbpHooked = true;
      pageWin.fetch = wrapped;
    } catch (e) {}
  }

  installFetchCapture();

  function beat(force) {
    var cur = getHb();
    var auth = readAuthData();
    if (force || !cur || cur.closed || cur.tabId === TAB_ID || (Date.now() - (cur.ts || 0)) > 8000 || !document.hidden) {
      gmWrite(KEY_HB, {
        tabId: TAB_ID,
        ts: Date.now(),
        closed: false,
        url: location.href,
        version: BRIDGE_VERSION,
        hasAuth: !!(auth && auth.access_token),
        authOk: isTokenFresh(auth),
        workshops: workshopIdsCache || []
      });
    }
  }

  function markClosed() {
    var cur = getHb();
    if (cur && cur.tabId === TAB_ID) {
      gmWrite(KEY_HB, {
        tabId: TAB_ID,
        ts: 0,
        closed: true,
        url: location.href,
        version: BRIDGE_VERSION
      });
    }
  }

  beat(true);
  setInterval(function () { beat(false); }, 4000);
  setInterval(scrapeCurrentCarolDom, 3500);
  document.addEventListener('visibilitychange', function () {
    if (!document.hidden) beat(true);
  });
  window.addEventListener('pagehide', markClosed);
  window.addEventListener('beforeunload', markClosed);

  if (typeof GM_addValueChangeListener === 'function') {
    GM_addValueChangeListener(KEY_PING, function () {
      beat(true);
    });
    GM_addValueChangeListener(KEY_REQ, function (name, oldVal, newVal) {
      try {
        var parsed = typeof newVal === 'string' ? JSON.parse(newVal) : newVal;
        processRequest(parsed);
      } catch (e) {}
    });
    GM_addValueChangeListener(KEY_CMD, function (name, oldVal, newVal) {
      try {
        var cmd = typeof newVal === 'string' ? JSON.parse(newVal) : newVal;
        if (cmd && cmd.cmd === 'clear_cache') {
          cachedHealedDetailsQuery = null;
          workshopIdsCache = null;
          handledReqIds = {};
          pushLog('info', 'CAROL', 'In-Memory-Cache im Carol-Tab zurückgesetzt');
          beat(true);
        }
      } catch (e) {}
    });
  }

  setTimeout(function () {
    var pending = gmRead(KEY_REQ, null);
    if (pending) processRequest(pending);
    scrapeCurrentCarolDom();
  }, 1000);
})();
