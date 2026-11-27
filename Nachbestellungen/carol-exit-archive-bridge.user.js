// ==UserScript==
// @name         Carol Exit Check Archive Bridge
// @namespace    http://tampermonkey.net/
// @version      1.0.4
// @description  Prüft Input Exit Stock-IDs in Carol Exit Check (API-Auto-Discovery + DOM-Fallback) für direkte Sheet-Archivierung
// @author       ARASAKA
// @match        *://carol.autohero.com/*
// @match        *://docs.google.com/spreadsheets/*
// @match        *://script.google.com/*
// @match        *://*.googleusercontent.com/*
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addValueChangeListener
// @grant        unsafeWindow
// @run-at       document-start
// ==/UserScript==

(function () {
    'use strict';

    const KEY_QUEUE = 'nb_exit_arch_queue_v1';
    const KEY_STATE = 'nb_exit_arch_state_v1';
    const KEY_EVENTS = 'nb_exit_arch_events_v1';
    const KEY_ABORT = 'nb_exit_arch_abort_v1';
    const KEY_HB = 'nb_exit_arch_hb_v1';
    const KEY_API_TPL = 'nb_exit_arch_api_tpl_v1';
    const KEY_LAST_RUN = 'nb_exit_arch_last_run_v1';
    const MSG_NET = '__exitArchNetCapture';
    const AUTH_STORAGE_KEY = 'authData';
    const TOKEN_URL = '/api/v1/auth/oauth/token';

    const isCarolHost = location.hostname.includes('carol.autohero.com');

    function readJson(key, fallback) {
        try {
            if (typeof GM_getValue === 'function') {
                const raw = GM_getValue(key, '');
                if (raw) return JSON.parse(raw);
            }
        } catch (e) {}
        return fallback;
    }

    function writeJson(key, val) {
        try {
            if (typeof GM_setValue === 'function') {
                GM_setValue(key, JSON.stringify(val));
            }
        } catch (e) {}
    }

    function normSid(v) {
        return String(v || '').trim().toUpperCase().replace(/\s+/g, '');
    }

    function escapeRegex(s) {
        return String(s || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    function isValidStockId(sid) {
        return /^[A-Z0-9]{4,14}$/.test(String(sid || ''));
    }

    if (!isCarolHost) {
        let lastEventCursor = 0;
        let lastStateTs = 0;
        let lastEnqueuedRunId = '';

        function postToFrameTree(win, payload, depth) {
            if (!win || depth > 5) return;
            try { win.postMessage(payload, '*'); } catch (e) {}
            try {
                for (let i = 0; i < win.frames.length; i++) {
                    postToFrameTree(win.frames[i], payload, depth + 1);
                }
            } catch (e2) {}
        }

        function forwardToHud() {
            const hb = readJson(KEY_HB, null);
            if (hb && (Date.now() - Number(hb.ts || 0)) < 20000) {
                postToFrameTree(window, {
                    source: 'carol-exit-archive-bridge',
                    type: 'heartbeat',
                    idle: !!hb.idle,
                    mode: hb.mode || '',
                    ts: hb.ts
                }, 0);
            }

            const st = readJson(KEY_STATE, null);
            if (st && Number(st.ts || 0) > lastStateTs && (Date.now() - Number(st.ts || 0)) < 30000) {
                lastStateTs = Number(st.ts || 0);
                postToFrameTree(window, {
                    source: 'carol-exit-archive-bridge',
                    type: 'state',
                    busy: !!st.busy,
                    done: !!st.done,
                    mode: st.mode || '',
                    currentSid: st.currentSid || '',
                    stepText: st.stepText || '',
                    ts: st.ts
                }, 0);
            }

            const evs = readJson(KEY_EVENTS, []);
            if (Array.isArray(evs) && evs.length) {
                for (let i = 0; i < evs.length; i++) {
                    const ev = evs[i];
                    if (!ev || !ev.stockId) continue;
                    if (Number(ev.ts || 0) <= lastEventCursor) continue;
                    postToFrameTree(window, {
                        source: 'carol-exit-archive-bridge',
                        type: 'item_result',
                        eventId: ev.eventId,
                        stockId: ev.stockId,
                        verdict: ev.verdict,
                        completedCount: ev.completedCount || 0,
                        totalCount: ev.totalCount || 0,
                        statusText: ev.statusText || '',
                        orderDate: ev.orderDate || '',
                        message: ev.message || '',
                        mode: ev.mode || '',
                        ts: ev.ts
                    }, 0);
                }
                lastEventCursor = evs.reduce((m, x) => Math.max(m, Number((x && x.ts) || 0)), lastEventCursor);
            }
        }

        window.addEventListener('message', (ev) => {
            const d = ev && ev.data;
            if (!d || d.source !== 'exit-archive-hud') return;

            if (d.cmd === 'ping') {
                forwardToHud();
                return;
            }

            if (d.cmd === 'stop_exit_jobs') {
                writeJson(KEY_ABORT, { ts: Date.now() });
                writeJson(KEY_QUEUE, []);
                writeJson(KEY_STATE, { busy: false, done: true, currentSid: '', stepText: 'Gestoppt', ts: Date.now() });
                return;
            }

            if (d.cmd === 'enqueue_exit_jobs') {
                const runId = String((d.payload && d.payload.runId) || '');
                const prevRun = readJson(KEY_LAST_RUN, { id: '' });
                if (runId && (runId === lastEnqueuedRunId || (prevRun && prevRun.id === runId))) return;
                if (runId) {
                    lastEnqueuedRunId = runId;
                    writeJson(KEY_LAST_RUN, { id: runId, ts: Date.now() });
                }
                const incoming = (d.payload && d.payload.jobs) || [];
                if (!incoming.length) return;
                const seen = {};
                const fresh = [];
                for (let i = 0; i < incoming.length; i++) {
                    const sid = normSid(incoming[i] && incoming[i].stockId);
                    if (!sid || seen[sid]) continue;
                    seen[sid] = true;
                    fresh.push({
                        stockId: sid,
                        oldestDatum: incoming[i].oldestDatum || '',
                        rowCount: incoming[i].rowCount || 1,
                        addedAt: Date.now()
                    });
                }
                writeJson(KEY_EVENTS, []);
                lastEventCursor = 0;
                writeJson(KEY_ABORT, { ts: 0 });
                writeJson(KEY_QUEUE, fresh);
            }
        });

        if (typeof GM_addValueChangeListener === 'function') {
            GM_addValueChangeListener(KEY_STATE, () => forwardToHud());
            GM_addValueChangeListener(KEY_EVENTS, () => forwardToHud());
            GM_addValueChangeListener(KEY_HB, () => forwardToHud());
        }
        setInterval(forwardToHud, 350);
        return;
    }

    if (location.href.includes('arasaka_auto=1')) return;

    function injectNetHook() {
        const src = '(function(){'
            + 'if(window.__exitArchHooked)return;window.__exitArchHooked=true;'
            + 'function emit(u,m,h,b,d){try{window.postMessage({' + MSG_NET + ':1,url:String(u||""),method:String(m||"GET"),headers:h||{},body:typeof b==="string"?b:"",data:d},"*");}catch(e){}}'
            + 'var of=window.fetch;'
            + 'window.fetch=function(input,init){'
            + 'var u=String(input&&input.url?input.url:input||"");'
            + 'var m=(init&&init.method)||(input&&input.method)||"GET";'
            + 'var b=(init&&typeof init.body==="string")?init.body:"";'
            + 'var h={};try{var rh=(init&&init.headers)||(input&&input.headers);if(rh&&typeof rh.forEach==="function"){rh.forEach(function(v,k){h[k]=v;});}else if(rh&&typeof rh==="object"){Object.keys(rh).forEach(function(k){h[k]=rh[k];});}}catch(e){}'
            + 'var p=of.apply(this,arguments);'
            + 'if(u.indexOf("/api/")!==-1||u.indexOf("exit")!==-1||u.indexOf("graphql")!==-1){'
            + 'p.then(function(r){try{if(r&&r.ok){r.clone().json().then(function(d){emit(u,m,h,b,d);}).catch(function(){});}}catch(e){}return r;});'
            + '}'
            + 'return p;};'
            + 'var ox=XMLHttpRequest.prototype.open;var os=XMLHttpRequest.prototype.send;var osh=XMLHttpRequest.prototype.setRequestHeader;'
            + 'XMLHttpRequest.prototype.open=function(m,u){this.__eaUrl=String(u||"");this.__eaMethod=String(m||"GET");this.__eaHeaders={};return ox.apply(this,arguments);};'
            + 'XMLHttpRequest.prototype.setRequestHeader=function(k,v){try{if(this.__eaHeaders)this.__eaHeaders[k]=v;}catch(e){}return osh.apply(this,arguments);};'
            + 'XMLHttpRequest.prototype.send=function(body){var x=this;var b=typeof body==="string"?body:"";'
            + 'if(String(x.__eaUrl||"").indexOf("/api/")!==-1||String(x.__eaUrl||"").indexOf("exit")!==-1||String(x.__eaUrl||"").indexOf("graphql")!==-1){'
            + 'x.addEventListener("load",function(){try{if(x.status>=200&&x.status<300){var d=JSON.parse(x.responseText);emit(x.__eaUrl,x.__eaMethod,x.__eaHeaders,b,d);}}catch(e){}});'
            + '}return os.apply(this,arguments);};'
            + '})();';
        try {
            const s = document.createElement('script');
            s.textContent = src;
            (document.head || document.documentElement).appendChild(s);
            s.remove();
        } catch (e) {}
        try {
            if (typeof unsafeWindow !== 'undefined' && !unsafeWindow.__exitArchHooked && unsafeWindow.eval) {
                unsafeWindow.eval(src);
            }
        } catch (e2) {}
    }

    injectNetHook();

    if (location.href.includes('exit_arch_worker=1') || location.pathname.includes('/exit-check')) {
        try {
            if (location.href.includes('exit_arch_worker=1')) {
                sessionStorage.setItem('nb_exit_arch_worker', '1');
            }
        } catch (e) {}
    }

    const recentCaptures = [];
    let workerBusy = false;
    let currentMode = '';
    let refreshInFlight = null;
    let hudEl = null;

    window.addEventListener('message', (ev) => {
        const d = ev && ev.data;
        if (!d || !d[MSG_NET]) return;
        recentCaptures.push({
            url: d.url || '',
            method: (d.method || 'GET').toUpperCase(),
            headers: d.headers || {},
            body: d.body || '',
            data: d.data,
            ts: Date.now()
        });
        while (recentCaptures.length > 30) recentCaptures.shift();
    });

    function sleep(ms) {
        return new Promise((r) => setTimeout(r, ms));
    }

    function isAbortActive(startedAt) {
        const ab = readJson(KEY_ABORT, { ts: 0 });
        return Number((ab && ab.ts) || 0) > startedAt;
    }

    function isWorkerTab() {
        try {
            if (sessionStorage.getItem('nb_exit_arch_worker') === '1') return true;
        } catch (e) {}
        if (location.pathname.includes('/exit-check')) return true;
        return false;
    }

    function readAuth() {
        try {
            const raw = localStorage.getItem(AUTH_STORAGE_KEY);
            return raw ? JSON.parse(raw) : null;
        } catch (e) {
            return null;
        }
    }

    function decodeJwt(token) {
        const part = String(token || '').split('.')[1];
        if (!part) return null;
        try {
            const b64 = part.replace(/-/g, '+').replace(/_/g, '/');
            const pad = b64 + '==='.slice((b64.length + 3) % 4);
            return JSON.parse(atob(pad));
        } catch (e) {
            return null;
        }
    }

    function tokenStillValid(token, skewMs) {
        const payload = decodeJwt(token);
        if (!payload || !payload.exp) return !!token;
        return (Number(payload.exp) * 1000) > (Date.now() + (skewMs || 0));
    }

    async function refreshAuth() {
        if (refreshInFlight) return refreshInFlight;
        refreshInFlight = (async () => {
            const cur = readAuth();
            if (!cur || !cur.refresh_token) throw new Error('Carol Login abgelaufen');
            const body = new URLSearchParams();
            body.set('client_id', 'refurbishment');
            body.set('grant_type', 'refresh_token');
            body.set('refresh_token', cur.refresh_token);
            const headers = { 'Content-Type': 'application/x-www-form-urlencoded', 'Accept': 'application/json' };
            if (cur.access_token) headers.authorization = 'Bearer ' + cur.access_token;
            const res = await fetch(TOKEN_URL, { method: 'POST', headers: headers, body: body.toString() });
            const data = await res.json().catch(() => null);
            const tokenObj = (data && data.access_token) ? data : (data && data.result && data.result.access_token ? data.result : null);
            if (!res.ok || !tokenObj) throw new Error('Carol Token-Refresh fehlgeschlagen');
            const next = Object.assign({}, cur, tokenObj);
            if (!next.refresh_token) next.refresh_token = cur.refresh_token;
            localStorage.setItem(AUTH_STORAGE_KEY, JSON.stringify(next));
            return next;
        })();
        try {
            return await refreshInFlight;
        } finally {
            refreshInFlight = null;
        }
    }

    async function getAccessToken() {
        const auth = readAuth();
        if (!auth || !auth.access_token) return '';
        if (tokenStillValid(auth.access_token, 60000)) return auth.access_token;
        try {
            const next = await refreshAuth();
            return next.access_token || '';
        } catch (e) {
            return auth.access_token || '';
        }
    }

    function postToOpenerTree(win, payload, depth) {
        if (!win || depth > 5) return;
        try { win.postMessage(payload, '*'); } catch (e) {}
        try {
            for (let i = 0; i < win.frames.length; i++) {
                postToOpenerTree(win.frames[i], payload, depth + 1);
            }
        } catch (e2) {}
    }

    function sendToOpener(payload) {
        try {
            if (window.opener && !window.opener.closed) {
                let root = window.opener;
                try { if (root.top) root = root.top; } catch (e) {}
                postToOpenerTree(root, payload, 0);
            }
        } catch (e2) {}
    }

    function sendHeartbeat() {
        if (!isWorkerTab()) return;
        const q = readJson(KEY_QUEUE, []);
        const idle = !workerBusy && (!Array.isArray(q) || q.length === 0);
        const ts = Date.now();
        writeJson(KEY_HB, { ts: ts, idle: idle, mode: currentMode });
        sendToOpener({ source: 'carol-exit-archive-bridge', type: 'heartbeat', idle: idle, mode: currentMode, ts: ts });
    }

    function publishState(busy, sid, stepText, done) {
        const payload = {
            busy: !!busy,
            done: !!done,
            mode: currentMode,
            currentSid: sid || '',
            stepText: stepText || '',
            ts: Date.now()
        };
        writeJson(KEY_STATE, payload);
        writeJson(KEY_HB, { ts: payload.ts, idle: !payload.busy, mode: currentMode });
        sendToOpener(Object.assign({ source: 'carol-exit-archive-bridge', type: 'state' }, payload));
        updateHud(sid || (done ? 'FERTIG' : 'BEREIT'), stepText || '');
    }

    function pushResult(stockId, result) {
        const ev = {
            eventId: stockId + '_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
            stockId: stockId,
            verdict: result.verdict || 'error',
            completedCount: result.completedCount || 0,
            totalCount: result.totalCount || 0,
            statusText: result.statusText || '',
            orderDate: result.orderDate || '',
            message: result.message || '',
            mode: currentMode,
            ts: Date.now()
        };
        const list = readJson(KEY_EVENTS, []);
        const next = Array.isArray(list) ? list.slice(-150) : [];
        next.push(ev);
        writeJson(KEY_EVENTS, next);
        sendToOpener(Object.assign({ source: 'carol-exit-archive-bridge', type: 'item_result' }, ev));
    }

    function ensureHud() {
        if (!document.body || !isWorkerTab()) return;
        if (!document.getElementById('ea-bridge-style')) {
            const st = document.createElement('style');
            st.id = 'ea-bridge-style';
            st.textContent = '#ea-bridge-hud{position:fixed;bottom:16px;left:16px;width:330px;background:rgba(10,15,23,.96);border:1.5px solid #00e5b8;border-radius:10px;color:#e6edf3;font:12.5px/1.35 "Segoe UI",sans-serif;z-index:999999;box-shadow:0 10px 28px rgba(0,0,0,.55);overflow:hidden;}'
                + '.ea-h{display:flex;justify-content:space-between;align-items:center;padding:8px 11px;background:rgba(0,229,184,.12);border-bottom:1px solid rgba(0,229,184,.25);font-weight:800;font-size:11.5px;color:#00e5b8;}'
                + '.ea-b{padding:9px 11px;}'
                + '.ea-sid{font-size:14px;font-weight:800;color:#fff;}'
                + '.ea-step{font-size:11.5px;color:#7dd3fc;margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}'
                + '.ea-stop{background:rgba(239,68,68,.2);border:1px solid #ef4444;color:#fca5a5;border-radius:5px;padding:2px 8px;font-size:10.5px;font-weight:700;cursor:pointer;}';
            document.head.appendChild(st);
        }
        if (!hudEl || !document.body.contains(hudEl)) {
            hudEl = document.createElement('div');
            hudEl.id = 'ea-bridge-hud';
            hudEl.innerHTML = '<div class="ea-h"><span>EXIT CHECK // ARCHIV BRIDGE</span><button type="button" class="ea-stop" id="ea-stop-btn">STOP</button></div>'
                + '<div class="ea-b"><div class="ea-sid" id="ea-sid-txt">BEREIT</div><div class="ea-step" id="ea-step-txt">Warte auf Stock-IDs vom Sheet-HUD</div></div>';
            document.body.appendChild(hudEl);
            const btn = hudEl.querySelector('#ea-stop-btn');
            if (btn) {
                btn.addEventListener('click', () => {
                    writeJson(KEY_ABORT, { ts: Date.now() });
                    writeJson(KEY_QUEUE, []);
                    publishState(false, 'GESTOPPT', 'Manuell gestoppt', true);
                });
            }
        }
    }

    function updateHud(sid, step) {
        ensureHud();
        if (!hudEl) return;
        const sEl = hudEl.querySelector('#ea-sid-txt');
        const tEl = hudEl.querySelector('#ea-step-txt');
        if (sEl) sEl.textContent = sid || 'BEREIT';
        if (tEl) tEl.textContent = step || '';
    }

    function isCompletedStatusStr(s) {
        const n = String(s || '').trim().toLowerCase().replace(/[\s_-]+/g, ' ');
        return n === 'completed' || n === 'complete' || n === 'done' || n === 'exit check completed' || n === 'abgeschlossen' || n === 'fertiggestellt';
    }

    function isCancelledStatusStr(s) {
        const n = String(s || '').trim().toLowerCase().replace(/[\s_-]+/g, ' ');
        return n === 'cancelled' || n === 'canceled' || n === 'order cancelled' || n === 'order canceled' || n === 'storniert';
    }

    function summarizeEntries(entries) {
        if (!entries || !entries.length) {
            return { verdict: 'not_found', completedCount: 0, totalCount: 0, statusText: '0 Treffer', orderDate: '' };
        }
        let comp = 0;
        let canc = 0;
        let active = 0;
        const statuses = [];
        let bestOrderDate = '';
        for (let i = 0; i < entries.length; i++) {
            const st = String(entries[i].status || '').trim();
            if (isCompletedStatusStr(st)) comp++;
            else if (isCancelledStatusStr(st)) canc++;
            else active++;
            if (st && statuses.indexOf(st) === -1) statuses.push(st);
            if (!bestOrderDate && entries[i].orderDate) bestOrderDate = entries[i].orderDate;
        }
        const total = entries.length;
        if (comp > 0 && active === 0) {
            const label = canc > 0 ? ('Completed (' + comp + ' Comp, ' + canc + ' Canc)') : 'Completed';
            return { verdict: 'completed', completedCount: comp, totalCount: total, statusText: label, orderDate: bestOrderDate };
        }
        if (comp === 0 && canc > 0 && active === 0) {
            const cLabel = total > 1 ? ('Cancelled → B2A1 (' + canc + '/' + total + ')') : 'Cancelled → B2A1';
            return { verdict: 'cancelled', completedCount: canc, totalCount: total, statusText: cLabel, orderDate: bestOrderDate };
        }
        if ((comp > 0 || canc > 0) && active > 0) {
            return { verdict: 'mixed', completedCount: comp, totalCount: total, statusText: statuses.join(' / '), orderDate: bestOrderDate };
        }
        return { verdict: 'active', completedCount: 0, totalCount: total, statusText: statuses.join(' / ') || 'Aktiv', orderDate: bestOrderDate };
    }

    function findStockInObj(obj, depth) {
        if (!obj || typeof obj !== 'object' || depth > 3) return '';
        const keys = ['stockNumber', 'stockId', 'stock_number', 'stock', 'adId', 'refurbishmentNumber'];
        for (let i = 0; i < keys.length; i++) {
            const v = obj[keys[i]];
            if (typeof v === 'string' && /^[A-Z]{2}\d{4,8}$/i.test(v.trim())) return normSid(v);
        }
        const nested = ['vehicle', 'car', 'refurbishment', 'entry', 'item'];
        for (let i = 0; i < nested.length; i++) {
            if (obj[nested[i]] && typeof obj[nested[i]] === 'object') {
                const sub = findStockInObj(obj[nested[i]], depth + 1);
                if (sub) return sub;
            }
        }
        return '';
    }

    function findStatusInObj(obj, depth) {
        if (!obj || typeof obj !== 'object' || depth > 2) return '';
        const keys = ['status', 'state', 'exitCheckStatus', 'exitCheckState', 'entryStatus', 'checkStatus', 'currentStatus', 'orderStatus', 'workflowStatus'];
        for (let i = 0; i < keys.length; i++) {
            const v = obj[keys[i]];
            if (typeof v === 'string' && v.trim().length >= 2 && v.trim().length <= 45) return v.trim();
            if (v && typeof v === 'object') {
                const sub = v.name || v.code || v.status || v.value || v.label;
                if (typeof sub === 'string' && sub.trim()) return sub.trim();
            }
        }
        return '';
    }

    function findDateInObj(obj) {
        if (!obj || typeof obj !== 'object') return '';
        const keys = ['orderDate', 'order_date', 'createdAt', 'created_at', 'plannedHandoverDate', 'completedAt'];
        for (let i = 0; i < keys.length; i++) {
            const v = obj[keys[i]];
            if (typeof v === 'string' && v.trim()) return v.trim().slice(0, 16);
        }
        return '';
    }

    function extractEntriesFromJson(json, expectedSid) {
        const hits = [];
        let sawEmptyListSignal = false;
        const visited = new Set();

        function walk(node, depth) {
            if (!node || typeof node !== 'object' || depth > 10 || visited.has(node)) return;
            visited.add(node);

            if (Array.isArray(node)) {
                if (node.length === 0) sawEmptyListSignal = true;
                for (let i = 0; i < node.length; i++) walk(node[i], depth + 1);
                return;
            }

            if (
                node.total === 0 ||
                node.totalCount === 0 ||
                node.totalElements === 0 ||
                node.count === 0 ||
                (Array.isArray(node.items) && node.items.length === 0) ||
                (Array.isArray(node.entries) && node.entries.length === 0) ||
                (Array.isArray(node.content) && node.content.length === 0) ||
                (Array.isArray(node.results) && node.results.length === 0) ||
                (Array.isArray(node.data) && node.data.length === 0)
            ) {
                sawEmptyListSignal = true;
            }

            const sid = findStockInObj(node, 0);
            const st = findStatusInObj(node, 0);
            if (sid && st && sid === expectedSid) {
                hits.push({
                    stockId: sid,
                    status: st,
                    orderDate: findDateInObj(node)
                });
                return;
            }

            const keys = Object.keys(node);
            for (let k = 0; k < keys.length; k++) walk(node[keys[k]], depth + 1);
        }

        walk(json, 0);
        if (hits.length) return { recognized: true, entries: hits };
        if (sawEmptyListSignal) return { recognized: true, entries: [] };
        return { recognized: false, entries: [] };
    }

    function parseDomForStock(expectedSid) {
        const bodyText = String((document.body && document.body.innerText) || '').replace(/\u00a0/g, ' ');
        const resMatch = bodyText.match(/Exit\s+Check\s+List\s*[\r\n\s]*(\d+)\s+result/i)
            || bodyText.match(/(\d+)\s+(?:results?|Ergebnisse|Treffer)\b/i);
        const reportedCount = resMatch ? parseInt(resMatch[1], 10) : -1;

        if (reportedCount === 0 || /no\s+(?:results?|entries)\s+found|keine\s+ergebnisse/i.test(bodyText)) {
            return { ready: true, summary: summarizeEntries([]) };
        }

        const stockRe = new RegExp('Stock:\\s*' + escapeRegex(expectedSid) + '(?![A-Z0-9])', 'i');
        const allNodes = document.querySelectorAll('div, li, article, section, tr');
        const cardCandidates = [];

        for (let i = 0; i < allNodes.length; i++) {
            const el = allNodes[i];
            const txt = String(el.innerText || '');
            if (txt.length < 40 || txt.length > 1800) continue;
            if (!stockRe.test(txt)) continue;
            if (!/VIN:/i.test(txt) && !/Order date:/i.test(txt) && !/Location:/i.test(txt)) continue;
            cardCandidates.push(el);
        }

        const leafInfoBoxes = cardCandidates.filter((el) => {
            for (let i = 0; i < cardCandidates.length; i++) {
                if (cardCandidates[i] !== el && el.contains(cardCandidates[i])) return false;
            }
            return true;
        });

        const fullCards = [];
        for (let i = 0; i < leafInfoBoxes.length; i++) {
            let cur = leafInfoBoxes[i];
            let best = cur;
            for (let up = 0; up < 12; up++) {
                const parent = cur.parentElement;
                if (!parent || parent === document.body || parent === document.documentElement) break;
                const tag = (parent.tagName || '').toUpperCase();
                if (tag === 'MAIN' || tag === 'BODY' || tag === 'HTML') break;
                const pTxt = String(parent.innerText || '');
                if (pTxt.length > 2600) break;
                const allStockMatches = pTxt.match(/Stock:\s*[A-Z]{2}\d{4,8}\b/gi) || [];
                if (allStockMatches.length !== 1) break;
                if (/Exit\s+Check\s+List/i.test(pTxt) || /Results\s+per\s+page/i.test(pTxt)) break;
                best = parent;
                cur = parent;
            }
            if (fullCards.indexOf(best) === -1) fullCards.push(best);
        }

        const entries = [];
        for (let i = 0; i < fullCards.length; i++) {
            const card = fullCards[i];
            const txt = String(card.innerText || '').replace(/\u00a0/g, ' ');
            const lines = txt.split(/\r?\n/).map((x) => x.trim()).filter(Boolean);

            let status = '';
            const statusPatterns = [
                /^(Completed|Abgeschlossen|Fertiggestellt)$/i,
                /^(Cancelled|Canceled|Order\s+cancelled|Order\s+canceled|Storniert)$/i,
                /^(In\s+Progress|Open|Pending|Waiting|Scheduled|Not\s+Started|Draft|To\s+Do|Failed|Rejected|Blocked|Ready|Started|Active|On\s+Hold|Offen|In\s+Bearbeitung|Paused|Delayed|Prepared|Ready\s+for\s+Handover|Handover\s+Ready)$/i
            ];
            for (let l = 0; l < lines.length; l++) {
                for (let p = 0; p < statusPatterns.length; p++) {
                    if (statusPatterns[p].test(lines[l])) {
                        status = lines[l];
                        break;
                    }
                }
                if (status) break;
            }
            if (!status) {
                const badges = card.querySelectorAll('[class*="badge" i], [class*="Badge" i], [class*="status" i], [class*="Status" i], [class*="chip" i], [class*="tag" i], [class*="pill" i], span, div');
                for (let b = 0; b < badges.length; b++) {
                    if (badges[b].children && badges[b].children.length > 0) continue;
                    const bt = String(badges[b].textContent || '').trim();
                    if (!bt || bt.length > 36) continue;
                    for (let p = 0; p < statusPatterns.length; p++) {
                        if (statusPatterns[p].test(bt)) {
                            status = bt;
                            break;
                        }
                    }
                    if (status) break;
                }
            }
            if (!status) {
                const mInline = txt.match(/\b(Completed|Cancelled|Canceled|In\s+Progress|Pending|Scheduled|Not\s+Started|Failed|Rejected|Open)\b/i);
                if (mInline) status = mInline[1];
            }

            const odMatch = txt.match(/Order\s+date:\s*([^\n]+)/i);
            const orderDate = odMatch ? odMatch[1].trim() : '';

            entries.push({
                stockId: expectedSid,
                status: status || 'Unbekannt',
                orderDate: orderDate
            });
        }

        if (entries.length > 0) {
            return { ready: true, summary: summarizeEntries(entries) };
        }
        if (reportedCount > 0) {
            const anyStockOnPage = /Stock:\s*[A-Z]{2}\d{4,8}\b/i.test(bodyText);
            if (anyStockOnPage && !stockRe.test(bodyText)) {
                return { ready: true, summary: summarizeEntries([]) };
            }
        }
        return { ready: false, summary: null };
    }

    function findMatchingApiTemplate(sid, sinceTs, domSummary) {
        const sidRe = new RegExp(escapeRegex(sid), 'i');
        for (let i = recentCaptures.length - 1; i >= 0; i--) {
            const c = recentCaptures[i];
            if (c.ts < sinceTs) continue;
            const inUrl = sidRe.test(c.url);
            const inBody = sidRe.test(c.body);
            if (!inUrl && !inBody) continue;
            const parsed = extractEntriesFromJson(c.data, sid);
            if (!parsed.recognized) continue;
            const apiSum = summarizeEntries(parsed.entries);
            if (domSummary && domSummary.totalCount > 0 && apiSum.verdict === domSummary.verdict && apiSum.totalCount === domSummary.totalCount) {
                const tpl = {
                    urlTpl: inUrl ? c.url.replace(new RegExp(escapeRegex(sid), 'gi'), '__SID__') : c.url,
                    method: c.method,
                    headers: Object.assign({}, c.headers),
                    bodyTpl: inBody ? c.body.replace(new RegExp(escapeRegex(sid), 'gi'), '__SID__') : c.body,
                    capturedAt: Date.now()
                };
                delete tpl.headers.authorization;
                delete tpl.headers.Authorization;
                delete tpl.headers['content-length'];
                delete tpl.headers['Content-Length'];
                writeJson(KEY_API_TPL, tpl);
                return tpl;
            }
        }
        return null;
    }

    async function queryViaApiTemplate(tpl, sid, retried) {
        const url = tpl.urlTpl.split('__SID__').join(encodeURIComponent(sid));
        const body = tpl.bodyTpl ? tpl.bodyTpl.split('__SID__').join(sid) : undefined;
        const headers = Object.assign({}, tpl.headers);
        const token = await getAccessToken();
        if (token) headers.authorization = 'Bearer ' + token;

        const opts = {
            method: tpl.method || 'GET',
            headers: headers,
            credentials: 'include'
        };
        if (opts.method !== 'GET' && opts.method !== 'HEAD' && body !== undefined) {
            opts.body = body;
        }

        const res = await fetch(url, opts);
        if (res.status === 401 && !retried) {
            await refreshAuth();
            return queryViaApiTemplate(tpl, sid, true);
        }
        if (!res.ok) throw new Error('HTTP ' + res.status);
        const json = await res.json();
        const parsed = extractEntriesFromJson(json, sid);
        if (!parsed.recognized) throw new Error('Unbekannte API-Antwort');
        return summarizeEntries(parsed.entries);
    }

    function setNativeInputValue(input, val) {
        const proto = window.HTMLInputElement && window.HTMLInputElement.prototype;
        const desc = proto ? Object.getOwnPropertyDescriptor(proto, 'value') : null;
        if (desc && desc.set) desc.set.call(input, val);
        else input.value = val;
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
    }

    function findExitFilterControls() {
        const buttons = Array.from(document.querySelectorAll('button'));
        const filterBtn = buttons.find((b) => /^filter$/i.test(String(b.textContent || '').trim()));
        if (!filterBtn) return null;
        const inputs = Array.from(document.querySelectorAll('input[type="text"], input:not([type])')).filter((inp) => {
            const rect = inp.getBoundingClientRect();
            return rect.width > 120 && rect.height > 20;
        });
        if (!inputs.length) return null;
        let bestInput = inputs[0];
        const btnRect = filterBtn.getBoundingClientRect();
        let bestDist = Infinity;
        for (let i = 0; i < inputs.length; i++) {
            const r = inputs[i].getBoundingClientRect();
            const dist = Math.abs(r.top - btnRect.top) * 4 + Math.abs(btnRect.left - r.right);
            if (dist < bestDist) {
                bestDist = dist;
                bestInput = inputs[i];
            }
        }
        return { input: bestInput, button: filterBtn };
    }

    async function waitForDomResult(sid, timeoutMs, prevTextSnapshot) {
        const start = Date.now();
        let sawChange = !prevTextSnapshot;
        let unknownSince = 0;
        while ((Date.now() - start) < timeoutMs) {
            const curText = String((document.body && document.body.innerText) || '');
            if (!sawChange && prevTextSnapshot && curText !== prevTextSnapshot) sawChange = true;
            if (sawChange) {
                const parsed = parseDomForStock(sid);
                if (parsed.ready) {
                    const isUnk = parsed.summary && parsed.summary.statusText === 'Unbekannt';
                    if (!isUnk) return parsed.summary;
                    if (!unknownSince) unknownSince = Date.now();
                    if ((Date.now() - unknownSince) >= 1200) return parsed.summary;
                }
            }
            await sleep(250);
        }
        const finalCheck = parseDomForStock(sid);
        if (finalCheck.ready) return finalCheck.summary;
        return null;
    }

    async function checkViaSpaOrNav(sid, startedAt) {
        const curQs = new URL(location.href).searchParams.get('vs') || '';
        const onExitList = location.pathname.includes('/exit-check/entries');

        if (onExitList && normSid(curQs) === sid) {
            const res = await waitForDomResult(sid, 12000, '');
            if (res) return res;
        }

        const ctrl = onExitList ? findExitFilterControls() : null;
        if (ctrl) {
            currentMode = 'spa';
            const prevSnap = String((document.body && document.body.innerText) || '');
            setNativeInputValue(ctrl.input, sid);
            await sleep(80);
            ctrl.button.click();
            await sleep(350);
            const res = await waitForDomResult(sid, 10000, prevSnap);
            if (res) return res;
        }

        if (isAbortActive(startedAt)) return null;
        currentMode = 'dom';
        location.href = 'https://carol.autohero.com/en-GB/exit-check/entries?vs=' + encodeURIComponent(sid) + '&exit_arch_worker=1';
        await sleep(15000);
        return null;
    }

    async function processQueue() {
        if (workerBusy || !isWorkerTab()) return;
        const queue = readJson(KEY_QUEUE, []);
        if (!Array.isArray(queue) || !queue.length) return;

        workerBusy = true;
        const startedAt = Date.now();
        let apiTpl = readJson(KEY_API_TPL, null);
        if (apiTpl && (Date.now() - Number(apiTpl.capturedAt || 0)) > 6 * 3600000) {
            apiTpl = null;
        }
        let apiConsecutiveErrors = 0;

        try {
            if (!location.pathname.includes('/exit-check/entries')) {
                const firstSid = normSid(queue[0].stockId);
                publishState(true, firstSid, 'Öffne Carol Exit Check…', false);
                location.href = 'https://carol.autohero.com/en-GB/exit-check/entries?vs=' + encodeURIComponent(firstSid) + '&exit_arch_worker=1';
                return;
            }

            while (true) {
                if (isAbortActive(startedAt)) {
                    writeJson(KEY_QUEUE, []);
                    publishState(false, 'GESTOPPT', 'Prüfung abgebrochen', true);
                    return;
                }

                const curQueue = readJson(KEY_QUEUE, []);
                if (!Array.isArray(curQueue) || !curQueue.length) {
                    publishState(false, 'FERTIG', 'Alle Stock-IDs geprüft', true);
                    return;
                }

                if (apiTpl && apiConsecutiveErrors < 3) {
                    currentMode = 'api';
                    const batch = curQueue.slice(0, 4);
                    const batchSids = batch.map((j) => normSid(j.stockId));
                    publishState(true, batchSids[0], 'API-Schnellprüfung (' + curQueue.length + ' übrig)…', false);

                    const results = await Promise.all(batchSids.map(async (sid) => {
                        if (!isValidStockId(sid)) {
                            return { ok: true, sid: sid, sum: { verdict: 'not_found', statusText: 'Ungültige ID', message: 'Ungültige Stock-ID übersprungen' } };
                        }
                        try {
                            const sum = await queryViaApiTemplate(apiTpl, sid, false);
                            return { ok: true, sid: sid, sum: sum };
                        } catch (err) {
                            return { ok: false, sid: sid, err: String(err && err.message ? err.message : err) };
                        }
                    }));

                    let anyFailed = false;
                    const doneSids = {};
                    for (let i = 0; i < results.length; i++) {
                        if (results[i].ok) {
                            apiConsecutiveErrors = 0;
                            doneSids[results[i].sid] = true;
                            pushResult(results[i].sid, results[i].sum);
                        } else {
                            anyFailed = true;
                            apiConsecutiveErrors++;
                        }
                    }

                    const remaining = readJson(KEY_QUEUE, []).filter((j) => !doneSids[normSid(j.stockId)]);
                    writeJson(KEY_QUEUE, remaining);

                    if (anyFailed && apiConsecutiveErrors >= 3) {
                        apiTpl = null;
                        writeJson(KEY_API_TPL, null);
                        currentMode = 'spa';
                    }
                    await sleep(120);
                    continue;
                }

                const job = curQueue[0];
                const sid = normSid(job.stockId);
                if (!isValidStockId(sid)) {
                    pushResult(sid, { verdict: 'not_found', statusText: 'Ungültige ID', message: 'Ungültige Stock-ID übersprungen' });
                    const remBad = readJson(KEY_QUEUE, []).filter((j) => normSid(j.stockId) !== sid);
                    writeJson(KEY_QUEUE, remBad);
                    continue;
                }
                publishState(true, sid, 'Prüfe ' + sid + ' (' + curQueue.length + ' übrig)…', false);

                try {
                    const probeStart = Date.now() - 4000;
                    const domSum = await checkViaSpaOrNav(sid, startedAt);
                    if (!domSum) {
                        if (isAbortActive(startedAt)) return;
                        pushResult(sid, { verdict: 'error', message: 'Timeout / Seite nicht lesbar' });
                    } else {
                        if (!apiTpl) {
                            const discovered = findMatchingApiTemplate(sid, probeStart, domSum);
                            if (discovered) {
                                apiTpl = discovered;
                                currentMode = 'api';
                            }
                        }
                        pushResult(sid, domSum);
                    }
                } catch (eJob) {
                    pushResult(sid, { verdict: 'error', message: String(eJob && eJob.message ? eJob.message : eJob) });
                }

                const remaining = readJson(KEY_QUEUE, []).filter((j) => normSid(j.stockId) !== sid);
                writeJson(KEY_QUEUE, remaining);
                await sleep(150);
            }
        } catch (err) {
            publishState(false, 'FEHLER', String(err && err.message ? err.message : err), true);
        } finally {
            workerBusy = false;
        }
    }

    if (typeof GM_addValueChangeListener === 'function') {
        GM_addValueChangeListener(KEY_QUEUE, () => {
            setTimeout(processQueue, 150);
        });
    }

    window.addEventListener('DOMContentLoaded', () => {
        ensureHud();
        sendHeartbeat();
        setTimeout(processQueue, 600);
    });

    setInterval(() => {
        if (document.body && isWorkerTab()) {
            ensureHud();
            sendHeartbeat();
            if (!workerBusy) {
                const q = readJson(KEY_QUEUE, []);
                if (Array.isArray(q) && q.length) processQueue();
            }
        }
    }, 1500);
})();
