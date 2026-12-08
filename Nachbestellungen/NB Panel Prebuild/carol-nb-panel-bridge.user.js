// ==UserScript==
// @name         Carol <-> NB Panel API Bridge
// @namespace    https://carol.autohero.com/
// @version      1.0.1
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

  var BRIDGE_VERSION = '1.0.1';
  var KEY_HB = 'nbp_carol_hb_v1';
  var KEY_REQ = 'nbp_carol_req_v1';
  var KEY_RES = 'nbp_carol_res_v1';
  var KEY_CACHE = 'nbp_carol_cache_v1';
  var KEY_LOGS = 'nbp_carol_logs_v1';
  var KEY_CMD = 'nbp_carol_cmd_v1';
  var KEY_CAPTURED_Q = 'nbp_carol_captured_q_v2';
  var KEY_BUILT_Q = 'nbp_carol_built_q_v2';
  var KEY_OV_Q = 'nbp_carol_ov_q_v2';
  var HB_ALIVE_MS = 16000;
  var CACHE_TTL_MS = 20 * 60 * 1000;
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
    return !!(hb && hb.ts && (Date.now() - hb.ts) < HB_ALIVE_MS);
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
      var ks = ['displayName', 'label', 'name', 'title', 'value', 'text', 'description', 'code'];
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
    IN_TRANSIT: 'In Transport',
    EXTERNAL_WORKSHOP: 'Externe Werkstatt',
    EXTERNAL: 'Extern',
    B2A1: 'B2A1',
    BACK_TO_AUTO1: 'B2A1'
  };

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

    function currentStatusPayload() {
      var hb = getHb();
      var alive = !!(hb && hb.ts && (Date.now() - hb.ts) < HB_ALIVE_MS);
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
      if (targetWin && targetWin !== window) {
        try { targetWin.postMessage(payload, '*'); } catch (e0) {}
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
        pushStatus(true, e.source);
        pushLogsToPage(e.source);
        return;
      }
      if (msg.type === 'get_logs') {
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
        gmWrite(KEY_CACHE, {});
        gmWrite(KEY_BUILT_Q, null);
        gmWrite(KEY_OV_Q, null);
        gmWrite(KEY_CAPTURED_Q, null);
        gmWrite(KEY_CMD, { id: 'cmd_' + Date.now(), cmd: 'clear_cache', ts: Date.now() });
        pushLog('info', 'BRIDGE', 'Bridge-Cache und gespeicherte Queries geleert');
        pushStatus(true, e.source);
        pushLogsToPage(e.source);
        return;
      }
      if (msg.type === 'lookup') {
        var sid = normStock(msg.stockId);
        var reqId = String(msg.reqId || ('r_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7)));
        if (pendingReqs[reqId]) return;
        if (!sid) {
          pushLog('warn', 'BRIDGE', 'Lookup abgelehnt: Ungültige Stock ID', String(msg.stockId || ''));
          sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: '', ok: false, error: 'Ungültige Stock ID' }, e.source);
          return;
        }
        if (!msg.force) {
          var cached = readCachedCar(sid);
          if (cached && cached.vin && cached.stateLabel) {
            pushLog('ok', 'BRIDGE', 'Cache-Treffer für ' + sid, (cached.carName || '-') + ' · VIN ' + cached.vin + ' · ' + cached.stateLabel);
            sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: true, data: cached, fromBridgeCache: true }, e.source);
            return;
          }
        }
        if (!isCarolAlive()) {
          var stale = readCachedCar(sid);
          if (stale) {
            pushLog('warn', 'BRIDGE', 'Kein Carol-Tab aktiv — liefere Cache für ' + sid);
            sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: true, data: stale, fromBridgeCache: true }, e.source);
          } else {
            pushLog('err', 'BRIDGE', 'Lookup fehlgeschlagen (' + sid + '): Kein offener Carol-Tab gefunden');
            sendToPage({ source: 'nbp-carol-bridge', type: 'response', reqId: reqId, stockId: sid, ok: false, error: 'Kein offener Carol-Tab gefunden' }, e.source);
          }
          return;
        }
        pendingReqs[reqId] = { stockId: sid, ts: Date.now(), sourceWin: e.source };
        var existingReq = gmRead(KEY_REQ, null);
        if (!existingReq || existingReq.id !== reqId) {
          pushLog('info', 'BRIDGE', 'Sende Lookup an Carol-Tab: ' + sid + (msg.force ? ' (force)' : ''), 'reqId=' + reqId);
          gmWrite(KEY_REQ, { id: reqId, stockId: sid, force: !!msg.force, ts: Date.now() });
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
      pushStatus(false);
      if (Object.keys(pendingReqs).length) {
        deliverResponses(gmRead(KEY_RES, {}));
      }
    }, 3000);

    setTimeout(function () {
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
  var introspectedDetailsQuery = null;
  var introspectedOverviewQuery = null;
  var workshopIdsCache = null;

  var pageWin = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;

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

  function unwrapType(t) {
    var cur = t;
    while (cur && (cur.kind === 'NON_NULL' || cur.kind === 'LIST')) cur = cur.ofType;
    return cur || null;
  }

  function isScalarKind(kind) {
    return kind === 'SCALAR' || kind === 'ENUM';
  }

  async function introspectType(typeName) {
    var r = await gqlRaw(
      'IntrospectType',
      'query IntrospectType($name: String!) { __type(name: $name) { name kind fields { name args { name } type { kind name ofType { kind name ofType { kind name ofType { kind name } } } } } } }',
      { name: typeName }
    );
    return r && r.json && r.json.data && r.json.data.__type ? r.json.data.__type : null;
  }

  var INTERESTING_SUBOBJ_RE = /^(vehicle|car|location|position|vehiclePosition|parkingPosition|workshop|mainWorkshop|currentWorkshop|productionCenter|currentLocation|status|state|b2a1|backToAuto1|returnToAuto1|refurbishment|logistics|transport|meta|details|summary|header|info|flags|badges|timeline|timestamps|dates)$/i;
  var SKIP_FIELD_RE = /^(damages|services|spareParts|photos|images|attachments|documents|comments|notes|logs|events|history|tasks|workOrders|entryCheck|exitCheck|invoices|quotes|offers|approvals|messages|notifications|paint|checklist|inspections|repairSteps|permissions|actions)$/i;

  async function buildSelectionForType(typeName, depth, visited) {
    if (!typeName || depth > 2 || visited[typeName]) return '';
    visited[typeName] = true;
    var t = await introspectType(typeName);
    if (!t || !t.fields || !t.fields.length) return '';
    var parts = [];
    for (var i = 0; i < t.fields.length; i++) {
      var f = t.fields[i];
      if (!f || !f.name) continue;
      if (f.args && f.args.length > 0) continue;
      if (SKIP_FIELD_RE.test(f.name)) continue;
      var base = unwrapType(f.type);
      if (!base) continue;
      if (isScalarKind(base.kind)) {
        parts.push(f.name);
      } else if (base.kind === 'OBJECT' && base.name && depth < 2) {
        if (depth === 0 || INTERESTING_SUBOBJ_RE.test(f.name) || /position|location|workshop|vehicle|b2a1|return|status|state|brand|make|model/i.test(f.name)) {
          var sub = await buildSelectionForType(base.name, depth + 1, Object.assign({}, visited));
          if (sub) parts.push(f.name + ' { ' + sub + ' }');
        }
      }
    }
    return parts.join(' ');
  }

  async function getDetailsQuery() {
    var captured = gmRead(KEY_CAPTURED_Q, null);
    if (captured && captured.query && /refurbishmentDetails/.test(captured.query)) {
      return { source: 'captured', operationName: captured.operationName || 'refurbishmentDetails', query: captured.query };
    }
    if (introspectedDetailsQuery) return introspectedDetailsQuery;
    var cachedBuilt = gmRead(KEY_BUILT_Q, null);
    if (cachedBuilt && cachedBuilt.query) {
      introspectedDetailsQuery = cachedBuilt;
      return cachedBuilt;
    }
    try {
      var qType = await introspectType('Query');
      if (qType && qType.fields) {
        var df = null;
        for (var i = 0; i < qType.fields.length; i++) {
          if (qType.fields[i].name === 'refurbishmentDetails') { df = qType.fields[i]; break; }
        }
        if (df) {
          var ret = unwrapType(df.type);
          if (ret && ret.name) {
            var sel = await buildSelectionForType(ret.name, 0, {});
            if (sel) {
              var built = {
                source: 'introspected',
                operationName: 'refurbishmentDetails',
                query: 'query refurbishmentDetails($id: UUID!) { refurbishmentDetails(id: $id) { ' + sel + ' } }'
              };
              introspectedDetailsQuery = built;
              gmWrite(KEY_BUILT_Q, built);
              pushLog('ok', 'CAROL', 'Details-Query per Introspection erstellt (' + ret.name + ')');
              return built;
            }
          }
        }
      }
    } catch (e) {}
    return null;
  }

  async function getOverviewQuery() {
    if (introspectedOverviewQuery) return introspectedOverviewQuery;
    var cached = gmRead(KEY_OV_Q, null);
    if (cached && cached.query) {
      introspectedOverviewQuery = cached;
      return cached;
    }
    try {
      var qType = await introspectType('Query');
      if (qType && qType.fields) {
        var of = null;
        for (var i = 0; i < qType.fields.length; i++) {
          if (qType.fields[i].name === 'refurbishmentOverview') { of = qType.fields[i]; break; }
        }
        if (of) {
          var ret = unwrapType(of.type);
          if (ret && ret.name) {
            var retType = await introspectType(ret.name);
            var itemsField = retType && retType.fields ? retType.fields.filter(function (x) { return x.name === 'items'; })[0] : null;
            var itemBase = itemsField ? unwrapType(itemsField.type) : null;
            if (itemBase && itemBase.name) {
              var sel = await buildSelectionForType(itemBase.name, 0, {});
              if (sel) {
                var built = {
                  source: 'introspected',
                  operationName: 'refurbishmentOverview',
                  query: 'query refurbishmentOverview($page: Int!, $pageSize: Int!, $filter: RefurbishmentOverviewFilter!) { refurbishmentOverview(page: $page, pageSize: $pageSize, filter: $filter) { items { ' + sel + ' } } }'
                };
                introspectedOverviewQuery = built;
                gmWrite(KEY_OV_Q, built);
                pushLog('ok', 'CAROL', 'Overview-Query per Introspection erstellt (' + itemBase.name + ')');
                return built;
              }
            }
          }
        }
      }
    } catch (e) {}
    return null;
  }

  function pruneQueryField(query, fieldName) {
    if (!fieldName) return query;
    var escaped = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    var next = query.replace(new RegExp('\\b' + escaped + '\\s*\\{[^{}]*\\}', 'g'), '');
    next = next.replace(new RegExp('\\b' + escaped + '\\b', 'g'), '');
    var prev = '';
    while (prev !== next) {
      prev = next;
      next = next.replace(/\b\w+\s*\{\s*\}/g, '');
    }
    return next.replace(/\s+/g, ' ').trim();
  }

  function expandObjectField(query, fieldName) {
    if (!fieldName) return query;
    var escaped = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return query.replace(new RegExp('\\b' + escaped + '\\b(?!\\s*\\{)'), fieldName + ' { name }');
  }

  async function gqlSelfHealing(opName, query, variables) {
    var cur = query;
    var lastStatus = 0;
    var lastErrors = [];
    var lastRaw = '';
    var pruned = [];
    for (var attempt = 0; attempt < 10; attempt++) {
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
        var mUnknown = msg.match(/Cannot query field "([^"]+)"/i) || msg.match(/Field "([^"]+)" is not defined/i) || msg.match(/Field '([^']+)' doesn't exist/i) || msg.match(/FieldUndefined:.*Field '([^']+)'/i);
        if (mUnknown) {
          var next1 = pruneQueryField(cur, mUnknown[1]);
          if (next1 !== cur) { cur = next1; pruned.push(mUnknown[1]); changed = true; }
          continue;
        }
        var mSub = msg.match(/Field "([^"]+)" of type "[^"]+" must have a selection of subfields/i) || msg.match(/SubselectionRequired:.*Field '([^']+)'/i);
        if (mSub) {
          var next2 = expandObjectField(cur, mSub[1]);
          if (next2 !== cur) { cur = next2; changed = true; }
          continue;
        }
        var mNoSub = msg.match(/Field "([^"]+)" must not have a selection/i) || msg.match(/SubselectionNotAllowed:.*Field '([^']+)'/i);
        if (mNoSub) {
          var next3 = pruneQueryField(cur, mNoSub[1]);
          if (next3 !== cur) { cur = next3; pruned.push(mNoSub[1]); changed = true; }
        }
      }
      if (!changed) break;
    }
    return { data: null, query: cur, status: lastStatus, errors: lastErrors, rawText: lastRaw, pruned: pruned };
  }

  var MIN_OV_QUERY = 'query refurbishmentOverview($page: Int!, $pageSize: Int!, $filter: RefurbishmentOverviewFilter!) { refurbishmentOverview(page: $page, pageSize: $pageSize, filter: $filter) { items { id state vehicle { stockNumber } } } }';
  var FALLBACK_OV_QUERY = 'query refurbishmentOverview($page: Int!, $pageSize: Int!, $filter: RefurbishmentOverviewFilter!) { refurbishmentOverview(page: $page, pageSize: $pageSize, filter: $filter) { items { id state refurbishmentNumber startedAt createdAt updatedAt completedAt b2a1MarkedAt flaggedAsB2a1At vehiclePosition position vehicle { stockNumber vin make brand model subModel variant title fullName position vehiclePosition location currentLocation } } } }';
  var FALLBACK_DET_QUERY = 'query refurbishmentDetails($id: UUID!) { refurbishmentDetails(id: $id) { id state status refurbishmentNumber startedAt refurbishmentStartedAt startedOn createdAt completedAt finishedAt updatedAt b2a1 isB2a1 b2a1MarkedAt flaggedAsB2a1At markedAsB2a1At markedAsB2a1On returnToAuto1At backToAuto1At flaggedForReturnAt vehiclePosition position parkingPosition locationPosition retailStatus mainWorkshop workshop currentLocation vehicle { stockNumber vin make brand manufacturer model modelName subModel variant trim title fullName position vehiclePosition location currentLocation } } }';
  var MIN_DET_QUERY = 'query refurbishmentDetails($id: UUID!) { refurbishmentDetails(id: $id) { id state vehicle { stockNumber vin make model } } }';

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

  function extractCarData(det, ovItem, fallbackStockId) {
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
    var refurbNumber = strVal(merged.refurbishmentNumber) || String(findFirstValue(kvs, [/^refurbishmentNumber$/i, /^refurbNumber$/i]) || '');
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

    var b2a1DateRaw = findFirstValue(kvs, [
      /b2a1.*(at|on|date|time)/i,
      /(marked|flagged).*b2a1/i,
      /(return|back).*auto1.*(at|on|date|time)/i,
      /(marked|flagged).*return.*(at|on|date|time)/i
    ]);
    var b2a1Bool = findFirstBool(kvs, [/b2a1/i, /backToAuto1/i, /returnToAuto1/i, /flaggedForReturn/i]);
    var isB2a1 = !!(b2a1DateRaw || b2a1Bool || /B2A1|RETURN_TO_AUTO1|BACK_TO_AUTO1|FLAGGED_FOR_RETURN/i.test(rawState));

    var startDateRaw = findFirstValue(kvs, [
      /^refurbishmentStarted(At|On|Date)?$/i,
      /^started(At|On|Date)?$/i,
      /^startDate$/i,
      /^inRefurbishmentSince$/i,
      /^begun(At|On)?$/i,
      /^createdAt$/i
    ]);
    var completedDateRaw = findFirstValue(kvs, [
      /^refurbishmentCompleted(At|On|Date)?$/i,
      /^completed(At|On|Date)?$/i,
      /^finished(At|On|Date)?$/i
    ]);

    var subBadges = [];
    if (isB2a1) {
      var b2d = formatDeDate(b2a1DateRaw);
      subBadges.push({ text: b2d ? ('Als B2A1 markiert on ' + b2d) : 'Als B2A1 markiert', tone: 'b2a1' });
    }
    if (mappedState.tone === 'green' && completedDateRaw) {
      var cd = formatDeDate(completedDateRaw);
      if (cd) subBadges.push({ text: 'Fertiggestellt am ' + cd, tone: 'green' });
    }
    if (startDateRaw && (!isB2a1 || subBadges.length === 0)) {
      var sd = formatDeDate(startDateRaw);
      if (sd) subBadges.push({ text: 'Refurbishment begonnen on ' + sd, tone: 'blue' });
    } else if (startDateRaw && isB2a1) {
      var sd2 = formatDeDate(startDateRaw);
      if (sd2) subBadges.push({ text: 'Refurbishment begonnen on ' + sd2, tone: 'blue' });
    }

    var rawPos = findFirstValue(kvs, [
      /^vehiclePosition$/i,
      /^carPosition$/i,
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
    var position = mapPosition(rawPos);

    var mainWorkshop = strVal(merged.mainWorkshop) || strVal(merged.workshop) ||
      String(findFirstValue(kvs, [/^mainWorkshop$/i, /^productionCenter$/i, /^primaryLocation$/i, /^workshop$/i]) || '');
    var currentLocation = strVal(merged.currentLocation) ||
      String(findFirstValue(kvs, [/^currentLocation$/i, /^currentVehicleLocation$/i, /vehicle\.currentLocation$/i, /^location$/i]) || '');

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
      carolUrl: carolUrl,
      fetchedAt: Date.now()
    };
  }

  async function queryOverviewForStock(sid, ovQuery, workshops) {
    var filter = { stockNumbers: [sid] };
    if (workshops && workshops.length) filter.mainWorkshopIds = workshops;
    var res = await gqlSelfHealing('refurbishmentOverview', ovQuery, {
      page: 0,
      pageSize: 20,
      filter: filter
    });
    var items = res && res.data && res.data.refurbishmentOverview && res.data.refurbishmentOverview.items;
    pushLog(
      (items && items.length) ? 'ok' : (res.errors && res.errors.length ? 'warn' : 'info'),
      'CAROL',
      'refurbishmentOverview (' + sid + '): ' + (items ? items.length + ' Treffer' : 'keine Daten') + ' · HTTP ' + res.status,
      'filter=' + JSON.stringify(filter) +
      (res.pruned && res.pruned.length ? ' · pruned=' + res.pruned.join(',') : '') +
      (res.errors && res.errors.length ? ' · errors=' + res.errors.join(' | ') : '')
    );
    return { items: items || [], res: res };
  }

  async function lookupCarInCarol(stockId) {
    var sid = normStock(stockId);
    if (!sid) throw new Error('Ungültige Stock ID');

    pushLog('info', 'CAROL', 'Lookup gestartet: ' + sid);

    var workshops = await loadWorkshopIds();
    var ovBuilt = await getOverviewQuery();
    var ovQuery = ovBuilt ? ovBuilt.query : FALLBACK_OV_QUERY;

    var q1 = await queryOverviewForStock(sid, ovQuery, workshops);
    var items = q1.items;
    var lastRes = q1.res;

    if (!items.length && workshops.length) {
      pushLog('info', 'CAROL', 'Kein Treffer mit mainWorkshopIds — wiederhole Suche global für ' + sid);
      var q2 = await queryOverviewForStock(sid, ovQuery, []);
      items = q2.items;
      lastRes = q2.res;
    }

    if (!items.length && (ovQuery !== MIN_OV_QUERY)) {
      pushLog('warn', 'CAROL', 'Fallback auf Minimal-Overview-Query für ' + sid);
      var q3 = await queryOverviewForStock(sid, MIN_OV_QUERY, workshops);
      items = q3.items;
      lastRes = q3.res;
      if (!items.length && workshops.length) {
        var q4 = await queryOverviewForStock(sid, MIN_OV_QUERY, []);
        items = q4.items;
        lastRes = q4.res;
      }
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
    if (item && item.id) {
      var detBuilt = await getDetailsQuery();
      var detQuery = detBuilt ? detBuilt.query : FALLBACK_DET_QUERY;
      var detRes = await gqlSelfHealing('refurbishmentDetails', detQuery, { id: item.id });
      if (detRes && detRes.data && detRes.data.refurbishmentDetails) {
        detData = detRes.data.refurbishmentDetails;
        if (!detBuilt && detRes.query) {
          introspectedDetailsQuery = { source: 'healed', operationName: 'refurbishmentDetails', query: detRes.query };
          gmWrite(KEY_BUILT_Q, introspectedDetailsQuery);
        }
        pushLog(
          'ok',
          'CAROL',
          'refurbishmentDetails (' + sid + ') geladen · HTTP ' + detRes.status,
          'src=' + (detBuilt ? detBuilt.source : 'fallback') +
          ' · keys=' + Object.keys(detData).join(',') +
          (detData.vehicle ? ' · vehicle=' + Object.keys(detData.vehicle).join(',') : '') +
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

    var info = extractCarData(detData, item, sid);
    var saved = writeCachedCar(info);
    pushLog(
      'ok',
      'CAROL',
      'Lookup erfolgreich: ' + sid + (info.carName ? ' · ' + info.carName : ''),
      'VIN=' + (info.vin || '-') + ' · Status=' + (info.stateLabel || info.state || '-') + ' · Pos=' + (info.position || '-') + ' · refurbId=' + (info.refurbId || '-')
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
    if (handledReqIds[req.id]) return;
    if ((Date.now() - (req.ts || 0)) > 20000) return;
    var hb = getHb();
    if (hb && hb.tabId && hb.tabId !== TAB_ID && (Date.now() - hb.ts) < 9000) return;
    handledReqIds[req.id] = true;

    var sid = normStock(req.stockId);
    try {
      if (!req.force) {
        var cached = readCachedCar(sid);
        if (cached && cached.vin && cached.stateLabel && cached.position) {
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
      var mFin = text.match(/Refurbishment abgeschlossen[^\n]*/i);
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
                if (op && op.query && /refurbishmentDetails/.test(op.query) && op.query.indexOf('mutation') < 0 && /vehicle|state|refurbishmentNumber/i.test(op.query)) {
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

  function beat() {
    var cur = getHb();
    var auth = readAuthData();
    if (!cur || cur.tabId === TAB_ID || (Date.now() - (cur.ts || 0)) > 8000 || !document.hidden) {
      gmWrite(KEY_HB, {
        tabId: TAB_ID,
        ts: Date.now(),
        url: location.href,
        version: BRIDGE_VERSION,
        hasAuth: !!(auth && auth.access_token),
        authOk: isTokenFresh(auth),
        workshops: workshopIdsCache || []
      });
    }
  }

  beat();
  setInterval(beat, 4000);
  setInterval(scrapeCurrentCarolDom, 3500);

  if (typeof GM_addValueChangeListener === 'function') {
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
          introspectedDetailsQuery = null;
          introspectedOverviewQuery = null;
          workshopIdsCache = null;
          handledReqIds = {};
          pushLog('info', 'CAROL', 'In-Memory-Cache im Carol-Tab zurückgesetzt');
          beat();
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
