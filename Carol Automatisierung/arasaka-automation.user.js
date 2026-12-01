// ==UserScript==
// @name Carol-Automation
// @namespace http://tampermonkey.net/
// @version 5.6
// @description ARASAKA v5.6 - Not-Ordered-Check (API + Details + DOM) vor Delivered, Delivered per API, Packzettel-Teile über Spare-Part-Kommentar
// @author ARASAKA
// @match        *://carol.autohero.com/*
// @updateURL https://github.com/ARASAKA69/Werkstatt1/raw/refs/heads/main/Carol%20Automatisierung/arasaka-automation.user.js
// @downloadURL https://github.com/ARASAKA69/Werkstatt1/raw/refs/heads/main/Carol%20Automatisierung/arasaka-automation.user.js
// @grant GM_setValue
// @grant GM_getValue
// @grant GM_registerMenuCommand
// @grant GM_xmlhttpRequest
// @grant window.close
// @grant window.focus
// @connect localhost
// ==/UserScript==

(function () {
    'use strict';

    const launchedAsAuto = window.location.href.includes('arasaka_auto=1');
    let abortMission = false;
    let hudElement = null;
    let isLocked = false;
    const speedMultiplier = GM_getValue('arasaka_speed', 1);
    const TOTAL_STEPS = 5;
    let hudLog = [];
    let currentStep = 0;
    let startTime = null;
    let timerInterval = null;

    GM_registerMenuCommand(
        `⚙️ ARASAKA Speed: ${speedMultiplier === 1 ? 'NORMAL' : speedMultiplier === 1.5 ? 'LANGSAM' : 'SEHR LANGSAM'}`,
        () => {
            const next = speedMultiplier === 1 ? 1.5 : speedMultiplier === 1.5 ? 2 : 1;
            const name = next === 1 ? 'NORMAL' : next === 1.5 ? 'LANGSAM' : 'SEHR LANGSAM';
            GM_setValue('arasaka_speed', next);
            alert(`ARASAKA Geschwindigkeit → ${name}\nSeite neu laden, damit die Änderung aktiv wird.`);
        }
    );

    function injectStyles() {
        if (document.getElementById('arasaka-styles')) return;
        const style = document.createElement('style');
        style.id = 'arasaka-styles';
        style.innerHTML = `
            @keyframes arasaka-fadein {
                from { opacity: 0; transform: translateY(16px); }
                to { opacity: 1; transform: translateY(0); }
            }
            @keyframes arasaka-pulse {
                0%, 100% { box-shadow: 0 0 14px var(--a-col, #00ffcc88); }
                50% { box-shadow: 0 0 28px var(--a-col, #00ffcccc); }
            }
            @keyframes arasaka-blink {
                0%, 100% { opacity: 1; } 50% { opacity: 0; }
            }
            @keyframes arasaka-scanline {
                from { background-position: 0 0; }
                to { background-position: 0 100%; }
            }
            #arasaka-hud {
                position: fixed;
                bottom: 28px;
                right: 28px;
                width: 360px;
                background: rgba(5, 8, 12, 0.96);
                color: #00ffcc;
                border: 1.5px solid #00ffcc;
                border-radius: 6px;
                font-family: 'Courier New', monospace;
                font-size: 14px;
                z-index: 999999;
                pointer-events: none;
                animation: arasaka-fadein 0.3s ease, arasaka-pulse 2.5s ease-in-out infinite;
                --a-col: #00ffcc88;
                overflow: hidden;
                user-select: none;
            }
            #arasaka-hud::after {
                content: '';
                position: absolute;
                inset: 0;
                background: repeating-linear-gradient(
                    0deg,
                    transparent,
                    transparent 3px,
                    rgba(0,255,204,0.02) 3px,
                    rgba(0,255,204,0.02) 4px
                );
                pointer-events: none;
            }
            .a-header {
                display: flex;
                justify-content: space-between;
                align-items: center;
                padding: 12px 16px 10px;
                border-bottom: 1px solid rgba(0,255,204,0.25);
                font-size: 14px;
                letter-spacing: 2px;
                font-weight: bold;
            }
            .a-timer { font-size: 13px; opacity: 0.7; letter-spacing: 1px; }
            .a-progress-wrap {
                padding: 10px 16px 6px;
            }
            .a-step-label {
                display: flex;
                justify-content: space-between;
                font-size: 12px;
                opacity: 0.6;
                margin-bottom: 4px;
                letter-spacing: 1px;
            }
            .a-bar-bg {
                height: 5px;
                background: rgba(0,255,204,0.1);
                border-radius: 3px;
                overflow: hidden;
            }
            .a-bar-fill {
                height: 100%;
                background: #00ffcc;
                border-radius: 3px;
                transition: width 0.4s ease;
            }
            .a-log {
                padding: 8px 16px 0;
                min-height: 54px;
            }
            .a-log-entry {
                font-size: 12px;
                opacity: 0.55;
                margin-bottom: 4px;
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }
            .a-log-entry::before { content: '✓ '; }
            .a-current {
                padding: 10px 16px 8px;
                font-size: 15px;
                border-top: 1px solid rgba(0,255,204,0.15);
                margin-top: 6px;
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }
            .a-cursor { animation: arasaka-blink 0.9s infinite; }
            .a-footer {
                padding: 6px 16px 10px;
                font-size: 12px;
                opacity: 0.35;
                letter-spacing: 1px;
            }
            #arasaka-confirm {
                position: fixed;
                inset: 0;
                background: rgba(0,0,0,0.7);
                z-index: 1000000;
                display: flex;
                align-items: center;
                justify-content: center;
                animation: arasaka-fadein 0.2s ease;
                pointer-events: all;
            }
            .a-dialog {
                background: rgba(5, 8, 12, 0.98);
                border: 1.5px solid #ffaa00;
                border-radius: 6px;
                padding: 24px 28px;
                font-family: 'Courier New', monospace;
                color: #ffaa00;
                max-width: 420px;
                width: 90%;
                box-shadow: 0 0 30px rgba(255,170,0,0.4);
            }
            .a-dialog-title {
                font-size: 13px;
                font-weight: bold;
                letter-spacing: 2px;
                margin-bottom: 12px;
            }
            .a-dialog-msg {
                font-size: 12px;
                line-height: 1.6;
                opacity: 0.85;
                margin-bottom: 20px;
                white-space: pre-wrap;
            }
            .a-dialog-btns { display: flex; gap: 10px; justify-content: flex-end; }
            .a-btn {
                padding: 7px 18px;
                font-family: 'Courier New', monospace;
                font-size: 12px;
                font-weight: bold;
                letter-spacing: 1px;
                border-radius: 3px;
                cursor: pointer;
                border: 1.5px solid currentColor;
                background: transparent;
                transition: background 0.15s;
            }
            .a-btn-ok { color: #00ffcc; }
            .a-btn-ok:hover { background: rgba(0,255,204,0.15); }
            .a-btn-cancel { color: #ff4444; }
            .a-btn-cancel:hover { background: rgba(255,68,68,0.15); }
            #arasaka-not-ordered-overlay {
                position: fixed;
                inset: 0;
                background: rgba(5, 8, 12, 0.86);
                z-index: 1000001;
                display: flex;
                align-items: center;
                justify-content: center;
                padding: 20px;
                animation: arasaka-fadein 0.2s ease;
                pointer-events: all;
            }
            .a-warn-box {
                background: #10090b;
                border: 2px solid #ff4444;
                border-radius: 10px;
                padding: 24px 26px;
                max-width: 540px;
                width: 100%;
                color: #ffe4e6;
                font-family: 'Segoe UI', Consolas, monospace;
                box-shadow: 0 0 40px rgba(255, 68, 68, 0.45);
            }
            .a-warn-title {
                font-size: 18px;
                font-weight: 800;
                color: #ff6b6b;
                letter-spacing: 0.6px;
                margin-bottom: 8px;
            }
            .a-warn-sub {
                font-size: 13.5px;
                color: #fca5a5;
                line-height: 1.45;
                margin-bottom: 14px;
            }
            .a-warn-list {
                margin: 0 0 18px;
                padding: 10px 14px;
                list-style: none;
                background: rgba(255, 68, 68, 0.1);
                border: 1px solid rgba(255, 68, 68, 0.35);
                border-radius: 7px;
                max-height: 220px;
                overflow-y: auto;
                font-size: 13px;
                line-height: 1.5;
            }
            .a-warn-list li {
                padding: 4px 0;
                border-bottom: 1px solid rgba(255, 255, 255, 0.08);
            }
            .a-warn-list li:last-child { border-bottom: none; }
        `;
        document.head.appendChild(style);
    }

    function createHUD() {
        if (hudElement) return;
        injectStyles();
        hudElement = document.createElement('div');
        hudElement.id = 'arasaka-hud';
        hudElement.innerHTML = buildHUDHTML('Initialisiere...', '#00ffcc', currentStep);
        document.body.appendChild(hudElement);

        startTime = Date.now();
        timerInterval = setInterval(() => {
            const elapsed = Math.floor((Date.now() - startTime) / 1000);
            const m = String(Math.floor(elapsed / 60)).padStart(2, '0');
            const s = String(elapsed % 60).padStart(2, '0');
            const el = document.querySelector('.a-timer');
            if (el) el.textContent = `${m}:${s}`;
        }, 1000);
    }

    function buildHUDHTML(action, color, step) {
        const displayStep = Math.min(step, TOTAL_STEPS);
        const pct = Math.min(100, Math.round((displayStep / TOTAL_STEPS) * 100));
        const logHTML = hudLog.slice(-3).map(t =>
            `<div class="a-log-entry">${t}</div>`
        ).join('');

        return `
            <div class="a-header" style="color:${color}; border-color: ${color}40;">
                <span>ARASAKA SYS //</span>
                <span class="a-timer">00:00</span>
            </div>
            <div class="a-progress-wrap">
                <div class="a-step-label" style="color:${color}">
                    <span>FORTSCHRITT</span>
                    <span>SCHRITT ${displayStep}/${TOTAL_STEPS}</span>
                </div>
                <div class="a-bar-bg">
                    <div class="a-bar-fill" style="width:${pct}%; background:${color};"></div>
                </div>
            </div>
            <div class="a-log" style="color:${color}">${logHTML}</div>
            <div class="a-current" style="color:${color}">
                ► ${action}<span class="a-cursor">_</span>
            </div>
            <div class="a-footer">[ALT+Y] START  ·  [ESC] ABBRUCH</div>
        `;
    }

    function updateHUD(text, color = '#00ffcc', advanceStep = false) {
        if (advanceStep && hudLog[hudLog.length - 1] !== text) {
            const prev = document.querySelector('.a-current');
            if (prev) {
                const prevText = prev.textContent.replace('► ', '').replace('_', '').trim();
                if (prevText && prevText !== text) hudLog.push(prevText);
            }
            currentStep++;
        }

        if (!hudElement) createHUD();

        hudElement.style.borderColor = color;
        hudElement.style.setProperty('--a-col', color + '88');

        const elapsed = document.querySelector('.a-timer')?.textContent || '00:00';

        hudElement.innerHTML = buildHUDHTML(text, color, currentStep);
        hudElement.style.borderColor = color;

        const timerEl = hudElement.querySelector('.a-timer');
        if (timerEl) timerEl.textContent = elapsed;
    }

    function removeHUD() {
        clearInterval(timerInterval);
        timerInterval = null;
        if (hudElement) {
            hudElement.style.animation = 'none';
            hudElement.style.transition = 'opacity 0.4s ease';
            hudElement.style.opacity = '0';
            setTimeout(() => { hudElement?.remove(); hudElement = null; }, 400);
        }
        hudLog = [];
        currentStep = 0;
        startTime = null;
    }

    function arasakaConfirm(message) {
        return new Promise((resolve) => {
            injectStyles();
            const overlay = document.createElement('div');
            overlay.id = 'arasaka-confirm';
            overlay.innerHTML = `
                <div class="a-dialog">
                    <div class="a-dialog-title">⚠ ARASAKA WARNUNG</div>
                    <div class="a-dialog-msg">${message}</div>
                    <div class="a-dialog-btns">
                        <button class="a-btn a-btn-cancel" id="a-btn-no">ABBRECHEN</button>
                        <button class="a-btn a-btn-ok"    id="a-btn-yes">RETTUNG STARTEN</button>
                    </div>
                </div>
            `;
            document.body.appendChild(overlay);

            document.getElementById('a-btn-yes').onclick = () => { overlay.remove(); resolve(true); };
            document.getElementById('a-btn-no').onclick = () => { overlay.remove(); resolve(false); };
        });
    }

    function playDing(type = 'success') {
        try {
            const ctx = new (window.AudioContext || window.webkitAudioContext)();
            const osc = ctx.createOscillator();
            const gain = ctx.createGain();
            osc.connect(gain);
            gain.connect(ctx.destination);
            if (type === 'success') {
                osc.type = 'sine';
                osc.frequency.setValueAtTime(880, ctx.currentTime);
                osc.frequency.exponentialRampToValueAtTime(1760, ctx.currentTime + 0.1);
                gain.gain.setValueAtTime(0.2, ctx.currentTime);
                gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.5);
                osc.start(); osc.stop(ctx.currentTime + 0.5);
            } else {
                osc.type = 'sawtooth';
                osc.frequency.setValueAtTime(150, ctx.currentTime);
                gain.gain.setValueAtTime(0.3, ctx.currentTime);
                gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.4);
                osc.start(); osc.stop(ctx.currentTime + 0.4);
            }
        } catch (e) {}
    }

    async function sleep(ms) {
        let t = 0;
        const target = ms * speedMultiplier;
        while (t < target) {
            if (abortMission) throw new Error('Abort');
            await new Promise(r => setTimeout(r, 100));
            t += 100;
        }
    }

    function getDeepestElementsByText(text) {
        const results = [];
        for (const el of document.querySelectorAll('*')) {
            if (['SCRIPT', 'STYLE', 'HTML', 'HEAD', 'BODY'].includes(el.tagName)) continue;
            if (el.textContent?.includes(text)) {
                const childHasText = Array.from(el.children).some(c => c.textContent?.includes(text));
                if (!childHasText) results.push(el);
            }
        }
        return results;
    }

    async function waitForElement(text, timeout = 10000, pickLast = false) {
        let passed = 0;
        const target = timeout * speedMultiplier;
        while (passed < target) {
            if (abortMission) throw new Error('Abort');
            const els = getDeepestElementsByText(text);
            if (els.length > 0) return pickLast ? els[els.length - 1] : els[0];
            await sleep(500);
            passed += 500;
        }
        return null;
    }

    const AUTH_STORAGE_KEY = 'authData';
    const TOKEN_URL = '/api/v1/auth/oauth/token';
    const DELIVERED_STATUS = 'SPARE_PARTS_DELIVERED';
    let workshopIdsCache = null;
    let refreshInFlight = null;

    function readAuth() {
        try {
            const raw = localStorage.getItem(AUTH_STORAGE_KEY);
            if (!raw) return null;
            const parsed = JSON.parse(raw);
            if (!parsed || typeof parsed !== 'object') return null;
            return parsed;
        } catch (e) {
            return null;
        }
    }

    function writeAuth(auth) {
        localStorage.setItem(AUTH_STORAGE_KEY, JSON.stringify(auth));
    }

    function decodeJwt(token) {
        const part = String(token || '').split('.')[1];
        if (!part) return null;
        try {
            const b64 = part.replace(/-/g, '+').replace(/_/g, '/');
            const pad = b64 + '==='.slice((b64.length + 3) % 4);
            const json = atob(pad);
            try {
                return JSON.parse(decodeURIComponent(escape(json)));
            } catch (e2) {
                return JSON.parse(json);
            }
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
            if (!cur || !cur.refresh_token) throw new Error('Carol Login abgelaufen, bitte neu anmelden');
            const body = new URLSearchParams();
            body.set('client_id', 'refurbishment');
            body.set('grant_type', 'refresh_token');
            body.set('refresh_token', cur.refresh_token);
            const headers = { 'Content-Type': 'application/x-www-form-urlencoded', 'Accept': 'application/json' };
            if (cur.access_token) headers.authorization = 'Bearer ' + cur.access_token;
            const res = await fetch(TOKEN_URL, { method: 'POST', headers: headers, body: body.toString() });
            let data = null;
            try { data = await res.json(); } catch (e) { data = null; }
            const tokenObj = (data && data.access_token) ? data : (data && data.result && data.result.access_token ? data.result : null);
            if (!res.ok || !tokenObj) throw new Error('Carol Token konnte nicht erneuert werden, bitte neu anmelden');
            const next = Object.assign({}, cur, tokenObj);
            if (!next.refresh_token) next.refresh_token = cur.refresh_token;
            writeAuth(next);
            return next;
        })();
        try {
            return await refreshInFlight;
        } finally {
            refreshInFlight = null;
        }
    }

    async function ensureFreshLogin() {
        const auth = readAuth();
        if (!auth || !auth.access_token) throw new Error('Nicht in Carol eingeloggt');
        if (tokenStillValid(auth.access_token, 90000)) return auth.access_token;
        const next = await refreshAuth();
        return next.access_token;
    }

    function assertGql(arr) {
        if (!Array.isArray(arr)) throw new Error('Carol API Antwort ungültig');
        const msgs = [];
        for (let i = 0; i < arr.length; i++) {
            const row = arr[i];
            if (row && Array.isArray(row.errors) && row.errors.length) {
                for (let j = 0; j < row.errors.length; j++) msgs.push((row.errors[j] && row.errors[j].message) || 'GraphQL Fehler');
            }
        }
        if (msgs.length) throw new Error(msgs.join('; '));
        return arr;
    }

    async function gqlBatch(ops, retried) {
        const token = await ensureFreshLogin();
        const version = (window.REACT_CFG && window.REACT_CFG.VITE_INFO_VERSION) || 'v4.32.1';
        const res = await fetch('/api/v1/refurbishment-aggregation/graphql', {
            method: 'POST',
            headers: {
                'content-type': 'application/json',
                'accept-language': 'en-GB',
                'x-carol-frontend-version': version,
                'authorization': 'Bearer ' + token
            },
            body: JSON.stringify(ops)
        });
        if (res.status === 401 && !retried) {
            await refreshAuth();
            return gqlBatch(ops, true);
        }
        if (!res.ok) throw new Error('Carol API HTTP ' + res.status);
        return assertGql(await res.json());
    }

    async function gqlOne(operationName, query, variables) {
        const arr = await gqlBatch([{ operationName: operationName, variables: variables, query: query }], false);
        return arr[0] && arr[0].data;
    }

    function currentRefurbishmentId() {
        const m = location.pathname.match(/\/refurbishment\/([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i);
        return m ? m[1] : '';
    }

    async function loadWorkshopIds() {
        if (workshopIdsCache && workshopIdsCache.length) return workshopIdsCache;
        const auth = readAuth();
        const payload = decodeJwt(auth && auth.access_token);
        const userId = payload && (payload.user_uuid || payload.userUuid || payload.sub);
        if (!userId) throw new Error('Carol Benutzer konnte nicht gelesen werden');
        const data = await gqlOne(
            'user',
            'query user($id: UUID!) { user(id: $id) { userPartnerWorkshopConnections { mainWorkshop { branchId } } } }',
            { id: userId }
        );
        const conns = (data && data.user && data.user.userPartnerWorkshopConnections) || [];
        const ids = [];
        for (let i = 0; i < conns.length; i++) {
            const branchNum = Number(conns[i] && conns[i].mainWorkshop && conns[i].mainWorkshop.branchId);
            if (Number.isFinite(branchNum) && branchNum > 0 && ids.indexOf(branchNum) === -1) ids.push(branchNum);
        }
        if (!ids.length) throw new Error('Keine Carol Werkstatt am Login gefunden');
        workshopIdsCache = ids;
        return ids;
    }

    function getEffectiveVal(item) {
        const vals = item.values || [];
        for (let i = vals.length - 1; i >= 0; i--) {
            if (vals[i] && vals[i].sourceType === 'POST_AUTHORIZATION' && vals[i].proposedValue) {
                return { payload: vals[i].proposedValue, state: vals[i].state };
            }
        }
        for (let i = vals.length - 1; i >= 0; i--) {
            if (vals[i] && vals[i].sourceType === 'POST_AUTHORIZATION' && vals[i].originalValue) {
                return { payload: vals[i].originalValue, state: vals[i].state };
            }
        }
        for (let i = vals.length - 1; i >= 0; i--) {
            if (vals[i] && vals[i].sourceType === 'AUTHORIZATION' && vals[i].proposedValue) {
                return { payload: vals[i].proposedValue, state: vals[i].state };
            }
        }
        for (let i = vals.length - 1; i >= 0; i--) {
            if (vals[i] && vals[i].sourceType === 'AUTHORIZATION' && vals[i].originalValue) {
                return { payload: vals[i].originalValue, state: vals[i].state };
            }
        }
        const ecVal = vals.find(v => v.sourceType === 'ENTRY_CHECK');
        if (ecVal) {
            if (item.verified && ecVal.proposedValue) return { payload: ecVal.proposedValue, state: ecVal.state };
            if (ecVal.originalValue) return { payload: ecVal.originalValue, state: ecVal.state };
            if (ecVal.proposedValue) return { payload: ecVal.proposedValue, state: ecVal.state };
        }
        return null;
    }

    function buildCleanProposed(payload, spareStatus) {
        if (!payload) return null;
        const pt = payload.payloadType;
        if (pt === 'VEHICLE_SERVICE_NAME' || pt === 'DAMAGE_SERVICE_NAME') return { payloadType: pt, name: payload.name, type: payload.type };
        if (pt === 'SERVICE_BUDGET') {
            const budget = { payloadType: pt, budgetMinorUnits: payload.budgetMinorUnits };
            if (payload.consumableCostMinorUnits !== undefined && payload.consumableCostMinorUnits !== null) {
                budget.consumableCostMinorUnits = payload.consumableCostMinorUnits;
                budget.sparePartCostMinorUnits = payload.sparePartCostMinorUnits;
                budget.laborTimeHours = payload.laborTimeHours;
                budget.laborRateMinorUnits = payload.laborRateMinorUnits;
            }
            return budget;
        }
        if (pt === 'SERVICE_COMMENT') return { payloadType: pt, comment: payload.comment ?? null };
        if (pt === 'SERVICE_STATE') return { payloadType: pt, serviceState: payload.serviceState };
        if (pt === 'PARTNER_WORKSHOP_CONNECTION') return { payloadType: pt, id: payload.id };
        if (pt === 'DAMAGE_TYPE') {
            const base = { payloadType: pt, area: payload.area, subArea: payload.subArea, partName: payload.partName, typeName: payload.typeName, isSecondaryWheel: payload.isSecondaryWheel };
            if (payload.isPA3Damage) {
                base.isPA3Damage = true;
                base.quantity = payload.quantity;
                if (payload.attribute1Name) { base.attribute1Name = payload.attribute1Name; base.attribute1Value = payload.attribute1Value; }
                if (payload.attribute2Name) { base.attribute2Name = payload.attribute2Name; base.attribute2Value = payload.attribute2Value; }
            }
            return base;
        }
        if (pt === 'DAMAGE_IMAGE') return { payloadType: pt, imageUrl: payload.imageUrl ?? null };
        if (pt === 'DAMAGE_CANCELLATION') return { payloadType: pt, cancelComment: payload.cancelComment ?? null, cancelReason: payload.cancelReason ?? null };
        if (pt === 'EC_COMMON_PAYLOAD') {
            return { payloadType: pt, sparePart: payload.sparePart ? { status: spareStatus || payload.sparePart.status, comment: payload.sparePart.comment ?? null, lastStatusUpdateOn: null } : null };
        }
        return null;
    }

    const ENTRY_CHECK_QUERY = `query entryCheckPostAuthorization($refurbishmentId: UUID!) {
      entryCheckPostAuthorization(refurbishmentId: $refurbishmentId) {
        id state
        items {
          id entityId entityType verified
          values {
            id sourceType state
            originalValue {
              payloadType
              ... on DamageTypePayload { area subArea partName typeName isSecondaryWheel isImportedFromCat isPA3Damage attribute1Name attribute1Value attribute2Name attribute2Value quantity }
              ... on DamageImagePayload { imageUrl }
              ... on DamageServiceNamePayload { name type }
              ... on VehicleServiceNamePayload { name type }
              ... on ServiceBudgetPayload { budgetMinorUnits consumableCostMinorUnits sparePartCostMinorUnits laborRateMinorUnits laborTimeHours }
              ... on ServiceCommentPayload { comment }
              ... on DamageCancellationPayload { cancelReason cancelComment }
              ... on ServiceStatePayload { serviceState }
              ... on PartnerWorkshopConnectionPayload { id }
              ... on EcCommonPayload { sparePart { status comment lastStatusUpdatedOn } }
            }
            proposedValue {
              payloadType
              ... on DamageTypePayload { area subArea partName typeName isSecondaryWheel isImportedFromCat isPA3Damage attribute1Name attribute1Value attribute2Name attribute2Value quantity }
              ... on DamageImagePayload { imageUrl }
              ... on DamageServiceNamePayload { name type }
              ... on VehicleServiceNamePayload { name type }
              ... on ServiceBudgetPayload { budgetMinorUnits consumableCostMinorUnits sparePartCostMinorUnits laborRateMinorUnits laborTimeHours }
              ... on ServiceCommentPayload { comment }
              ... on DamageCancellationPayload { cancelReason cancelComment }
              ... on ServiceStatePayload { serviceState }
              ... on PartnerWorkshopConnectionPayload { id }
              ... on EcCommonPayload { sparePart { status comment lastStatusUpdatedOn } }
            }
          }
        }
      }
    }`;

    async function resolveRefurbishmentId() {
        const direct = currentRefurbishmentId();
        if (direct) return direct;
        const sid = (new URLSearchParams(location.search).get('rsv') || '').trim().toUpperCase();
        if (!sid) throw new Error('Carol Auftrag auf dieser Seite nicht erkannt');
        const workshops = await loadWorkshopIds();
        const ov = await gqlOne(
            'refurbishmentOverview',
            `query refurbishmentOverview($page: Int!, $pageSize: Int!, $filter: RefurbishmentOverviewFilter!) {
              refurbishmentOverview(page: $page, pageSize: $pageSize, filter: $filter) { items { id } }
            }`,
            { page: 0, pageSize: 5, filter: { stockNumbers: [sid], mainWorkshopIds: workshops } }
        );
        const item = ov && ov.refurbishmentOverview && ov.refurbishmentOverview.items && ov.refurbishmentOverview.items[0];
        if (!item || !item.id) throw new Error('Auftrag in Carol nicht gefunden');
        return item.id;
    }

    function numberBlobs(raw) {
        const tokens = String(raw || '').toLowerCase().split(/[^a-z0-9äöüß]+/).filter(Boolean);
        const blobs = [];
        let buf = '';
        let digits = false;
        const flush = () => {
            const compact = compactCarolText(buf);
            if (digits && compact.length >= 5) blobs.push(compact);
            buf = '';
            digits = false;
        };
        for (let i = 0; i < tokens.length; i++) {
            const token = tokens[i];
            if (/\d/.test(token) || (buf && token.length <= 4)) {
                buf += token;
                if (/\d/.test(token)) digits = true;
            } else flush();
        }
        flush();
        return blobs;
    }

    function compactCarolText(value) {
        return String(value || '')
            .toLowerCase()
            .replace(/ä/g, 'a')
            .replace(/ö/g, 'o')
            .replace(/ü/g, 'u')
            .replace(/ß/g, 'ss')
            .replace(/[^a-z0-9]+/g, '');
    }

    const PART_MATCH_GROUPS = [
        ['olfilter', 'oilfilter', 'engineoil'],
        ['luftfilter', 'airfilter', 'engineair'],
        ['innenraum', 'innenraumfilter', 'innenraumluft', 'interiorfilter', 'pollenfilter', 'cabinfilter'],
        ['dichtring', 'olablass', 'olablassschraube', 'drainplug'],
        ['zundkerze', 'sparkplug'],
        ['bremsbelag', 'brakepad', 'bremsscheibe', 'brakedisc', 'brakedisk', 'brakeaxle'],
        ['bremsflussigkeit', 'brakefluid'],
        ['kraftstofffilter', 'fuelfilter', 'dieselfilter'],
        ['querlenker', 'controlarm', 'wishbone'],
        ['batterie', 'battery', 'starterbatterie']
    ];

    function partMatchesCarolRow(part, rowText) {
        const row = compactCarolText(rowText);
        if (!row) return false;
        const art = compactCarolText(part && (part.a || part.artnr));
        if (art.length >= 5 && row.indexOf(art) !== -1) return true;
        const nameRaw = String((part && (part.n || part.name)) || '');
        const blobs = numberBlobs(part && (part.a || part.artnr)).concat(numberBlobs(nameRaw));
        for (let b = 0; b < blobs.length; b++) {
            if (blobs[b].length >= 5 && row.indexOf(blobs[b]) !== -1) return true;
        }
        const name = compactCarolText(nameRaw);
        if (name.length >= 6 && row.indexOf(name) !== -1) return true;
        const words = nameRaw.toLowerCase().split(/[^a-z0-9äöüß]+/).filter(Boolean);
        for (let i = 0; i < words.length; i++) {
            const word = compactCarolText(words[i]);
            if (word.length < 6 || word === 'filter') continue;
            if (row.indexOf(word) !== -1) return true;
        }
        const hay = name + ' ' + words.map(compactCarolText).join(' ');
        for (let g = 0; g < PART_MATCH_GROUPS.length; g++) {
            const group = PART_MATCH_GROUPS[g];
            let partHit = false;
            let rowHit = false;
            for (let k = 0; k < group.length; k++) {
                if (hay.indexOf(group[k]) !== -1) partHit = true;
                if (row.indexOf(group[k]) !== -1) rowHit = true;
            }
            if (partHit && rowHit) return true;
        }
        return false;
    }

    function carolRowText(effMap) {
        const bits = [];
        effMap.forEach((info) => {
            const payload = (info && info.payload) || {};
            if (payload.name) bits.push(payload.name);
            if (payload.comment) bits.push(payload.comment);
            if (payload.sparePart && payload.sparePart.comment) bits.push(payload.sparePart.comment);
        });
        return bits.join(' ');
    }

    function readPartialParts() {
        if (location.href.indexOf('arasaka_partial=1') === -1) return null;
        const raw = new URLSearchParams(location.search).get('arasaka_parts') || '';
        if (!raw) return [];
        try {
            return JSON.parse(decodeURIComponent(escape(atob(raw))));
        } catch (e) {
            return [];
        }
    }

    async function loadSparePartRows(refId) {
        const data = await gqlOne(
            'refurbishmentDetails',
            `query refurbishmentDetails($id: UUID!) {
              refurbishmentDetails(id: $id) {
                spareParts {
                  damageSpareParts { refurbishmentServiceId serviceName comment part type }
                  vehicleServiceSpareParts { refurbishmentServiceId serviceName comment }
                  serviceWorkSpareParts { refurbishmentServiceId serviceName comment }
                }
              }
            }`,
            { id: refId }
        );
        const spare = data && data.refurbishmentDetails && data.refurbishmentDetails.spareParts;
        const rows = [];
        ['damageSpareParts', 'vehicleServiceSpareParts', 'serviceWorkSpareParts'].forEach((key) => {
            const list = (spare && spare[key]) || [];
            for (let i = 0; i < list.length; i++) if (list[i]) rows.push(list[i]);
        });
        return rows;
    }

    function spareRowExtra(rows, entityId, serviceName) {
        const want = compactCarolText(serviceName);
        const bits = [];
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i];
            const idHit = !!(entityId && row.refurbishmentServiceId === entityId);
            const nameHit = !!(want && compactCarolText(row.serviceName) === want);
            if (!idHit && !nameHit) continue;
            if (row.serviceName) bits.push(row.serviceName);
            if (row.comment) bits.push(row.comment);
            if (row.part) bits.push(row.part);
            if (row.type) bits.push(row.type);
        }
        return bits.join(' ');
    }

    function isNotOrderedSpareStatus(status) {
        const s = String(status || '').trim().toUpperCase();
        if (!s) return true;
        if (s.indexOf('NOT_ORDERED') !== -1 || s.indexOf('NOT ORDERED') !== -1 || s.indexOf('UNORDERED') !== -1 || s === 'NO_SPARE_PARTS_ORDERED' || s === 'NO_SPARE_PART_ORDERED') return true;
        if (s === 'SPARE_PARTS_ORDERED' || s === 'ORDERED'
            || s === 'SPARE_PARTS_DELIVERED' || s === 'DELIVERED'
            || s === 'SPARE_PARTS_HANDED_OUT' || s === 'HANDED_OUT'
            || s === 'SPARE_PARTS_IN_STOCK' || s === 'IN_STOCK'
            || s === 'SPARE_PARTS_NOT_NEEDED' || s === 'NOT_NEEDED' || s === 'NO_SPARE_PARTS_NEEDED') {
            return false;
        }
        return true;
    }

    function collectDomNotOrderedParts(refId) {
        const found = [];
        try {
            if (!refId || location.pathname.toLowerCase().indexOf(String(refId).toLowerCase()) === -1) return found;
            const selects = document.querySelectorAll('select');
            for (let i = 0; i < selects.length; i++) {
                const sel = selects[i];
                const opt = sel.options && sel.options[sel.selectedIndex];
                const txt = String((opt && opt.text) || sel.value || '').trim();
                const lc = txt.toLowerCase();
                if (lc === 'not ordered' || lc.indexOf('not ordered') !== -1 || lc === 'nicht bestellt') {
                    const row = sel.closest('tr') || sel.closest('[role="row"]') || sel.parentElement;
                    const label = row ? String(row.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 90) : 'Spare Part (Not ordered)';
                    found.push(label || 'Spare Part (Not ordered)');
                }
            }
        } catch (e) {}
        return found;
    }

    function mergeUniqueParts(lists) {
        const out = [];
        const seen = {};
        for (let i = 0; i < lists.length; i++) {
            const arr = lists[i] || [];
            for (let j = 0; j < arr.length; j++) {
                const v = String(arr[j] || '').trim();
                if (!v) continue;
                const k = v.toLowerCase();
                if (!seen[k]) {
                    seen[k] = true;
                    out.push(v);
                }
            }
        }
        return out;
    }

    function describeSpareEntity(effMap) {
        const svc = effMap.get('VEHICLE_SERVICE_NAME') || effMap.get('DAMAGE_SERVICE_NAME');
        const dmg = effMap.get('DAMAGE_TYPE');
        const ecCommon = effMap.get('EC_COMMON_PAYLOAD');
        const name = (svc && svc.payload && svc.payload.name)
            || (dmg && dmg.payload && [dmg.payload.partName, dmg.payload.typeName].filter(Boolean).join(' - '))
            || 'Unbekanntes Teil';
        const comment = (ecCommon && ecCommon.payload && ecCommon.payload.sparePart && ecCommon.payload.sparePart.comment) || '';
        return comment ? (name + ' (' + comment + ')') : name;
    }

    function escapeHtml(s) {
        return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    }

    function resolveStockIdFromUrl() {
        const params = new URLSearchParams(location.search);
        const direct = (params.get('arasaka_stock') || params.get('rsv') || '').trim().toUpperCase();
        if (direct) return direct;
        return '';
    }

    async function loadSparePartStatusRows(refId) {
        let data = null;
        try {
            data = await gqlOne(
                'refurbishmentDetails',
                `query refurbishmentDetails($id: UUID!) {
                  refurbishmentDetails(id: $id) {
                    vehicle { stockNumber }
                    spareParts {
                      damageSpareParts { status serviceName comment }
                      vehicleServiceSpareParts { status serviceName comment }
                      serviceWorkSpareParts { status serviceName comment }
                    }
                  }
                }`,
                { id: refId }
            );
        } catch (e) {
            data = await gqlOne(
                'refurbishmentDetails',
                `query refurbishmentDetails($id: UUID!) {
                  refurbishmentDetails(id: $id) {
                    vehicle { stockNumber }
                    spareParts {
                      vehicleServiceSpareParts { status serviceName }
                      serviceWorkSpareParts { status serviceName }
                    }
                  }
                }`,
                { id: refId }
            );
        }
        const details = data && data.refurbishmentDetails;
        const spare = details && details.spareParts;
        const rows = [];
        ['damageSpareParts', 'vehicleServiceSpareParts', 'serviceWorkSpareParts'].forEach((key) => {
            const list = (spare && spare[key]) || [];
            for (let i = 0; i < list.length; i++) if (list[i]) rows.push(list[i]);
        });
        const stockNumber = String((details && details.vehicle && details.vehicle.stockNumber) || '').trim().toUpperCase();
        return { rows: rows, stockNumber: stockNumber };
    }

    function collectNotOrderedFromEc(ec) {
        const notOrdered = [];
        if (!ec || !Array.isArray(ec.items)) return notOrdered;
        const byEntity = new Map();
        for (let i = 0; i < ec.items.length; i++) {
            const item = ec.items[i];
            if (!item || !item.entityId) continue;
            if (!byEntity.has(item.entityId)) byEntity.set(item.entityId, []);
            byEntity.get(item.entityId).push(item);
        }
        byEntity.forEach((entityItems) => {
            const effMap = new Map();
            for (let i = 0; i < entityItems.length; i++) {
                const eff = getEffectiveVal(entityItems[i]);
                if (eff && eff.payload && eff.payload.payloadType) effMap.set(eff.payload.payloadType, { item: entityItems[i], payload: eff.payload, state: eff.state });
            }
            const ecCommon = effMap.get('EC_COMMON_PAYLOAD');
            if (!ecCommon || !ecCommon.payload.sparePart) return;
            let declined = false;
            effMap.forEach((info) => {
                if (info.state === 'DECLINED' && info.payload.payloadType !== 'DAMAGE_CANCELLATION') declined = true;
            });
            if (declined) return;
            if (isNotOrderedSpareStatus(ecCommon.payload.sparePart.status)) {
                notOrdered.push(describeSpareEntity(effMap));
            }
        });
        return notOrdered;
    }

    async function checkSparePartsForNotOrdered() {
        const refId = await resolveRefurbishmentId();
        let stockId = resolveStockIdFromUrl();
        const domNotOrdered = collectDomNotOrderedParts(refId);
        const detailNotOrdered = [];
        try {
            const detailInfo = await loadSparePartStatusRows(refId);
            if (!stockId && detailInfo.stockNumber) stockId = detailInfo.stockNumber;
            for (let i = 0; i < detailInfo.rows.length; i++) {
                const row = detailInfo.rows[i];
                if (isNotOrderedSpareStatus(row.status)) {
                    const label = row.serviceName || 'Unbekanntes Teil';
                    detailNotOrdered.push(row.comment ? (label + ' (' + row.comment + ')') : label);
                }
            }
        } catch (eDetail) {}
        const pa = await gqlOne('entryCheckPostAuthorization', ENTRY_CHECK_QUERY, { refurbishmentId: refId });
        const ec = pa && pa.entryCheckPostAuthorization;
        const ecNotOrdered = (ec && ec.id) ? collectNotOrderedFromEc(ec) : [];
        const notOrderedParts = mergeUniqueParts([detailNotOrdered, ecNotOrdered, domNotOrdered]);
        return { refId: refId, ec: ec, stockId: stockId, notOrderedParts: notOrderedParts };
    }

    function showNotOrderedWarning(parts, stockId) {
        injectStyles();
        const old = document.getElementById('arasaka-not-ordered-overlay');
        if (old) old.remove();
        const overlay = document.createElement('div');
        overlay.id = 'arasaka-not-ordered-overlay';
        const itemsHtml = (parts || []).map(p => '<li>• ' + escapeHtml(p) + '</li>').join('');
        overlay.innerHTML = `
            <div class="a-warn-box">
                <div class="a-warn-title">⛔ STOPP: TEILE IN CAROL NICHT BESTELLT${stockId ? (' · ' + escapeHtml(stockId)) : ''}</div>
                <div class="a-warn-sub">Mindestens ein Ersatzteil steht unter Spare Parts noch auf <strong>Not ordered</strong>. Auftrag wurde NICHT auf Delivered gestellt und NICHT gedruckt. Kiste im WMS ins LAGER einlagern (nicht auf Tagesliste)!</div>
                <ul class="a-warn-list">${itemsHtml}</ul>
                <div class="a-dialog-btns">
                    <button type="button" class="a-btn a-btn-cancel" id="a-no-close-tab">TAB SCHLIESSEN</button>
                    <button type="button" class="a-btn a-btn-ok" id="a-no-stay">HIER PRÜFEN</button>
                </div>
            </div>
        `;
        document.body.appendChild(overlay);
        const stayBtn = document.getElementById('a-no-stay');
        const closeBtn = document.getElementById('a-no-close-tab');
        if (stayBtn) stayBtn.onclick = () => overlay.remove();
        if (closeBtn) closeBtn.onclick = () => { overlay.remove(); closeCarolTabLikeCtrlW(); };
    }

    async function deliveredViaApi(onStep, onlyParts, preloaded) {
        if (abortMission) throw new Error('Abort');
        if (onStep) onStep('Lade Spare Parts…');
        const refId = (preloaded && preloaded.refId) ? preloaded.refId : await resolveRefurbishmentId();
        const spareRows = (onlyParts && onlyParts.length) ? await loadSparePartRows(refId) : [];
        let ec = (preloaded && preloaded.ec !== undefined) ? preloaded.ec : null;
        if (!ec) {
            const pa = await gqlOne('entryCheckPostAuthorization', ENTRY_CHECK_QUERY, { refurbishmentId: refId });
            ec = pa && pa.entryCheckPostAuthorization;
        }
        if (!ec || !ec.id) return { status: 'error', message: 'Post Authorization nicht verfügbar' };
        if (!onlyParts) {
            const notOrdered = collectNotOrderedFromEc(ec);
            if (notOrdered.length) {
                return { status: 'not_ordered', message: 'Teile nicht bestellt: ' + notOrdered.join(', '), notOrderedParts: notOrdered };
            }
        }
        const byEntity = new Map();
        const items = ec.items || [];
        for (let i = 0; i < items.length; i++) {
            const item = items[i];
            if (!item || !item.entityId) continue;
            if (item.entityType !== 'SERVICE' && item.entityType !== 'DAMAGE') continue;
            if (!byEntity.has(item.entityId)) byEntity.set(item.entityId, []);
            byEntity.get(item.entityId).push(item);
        }
        const updateBatches = [];
        const createBatches = [];
        let spareCount = 0;
        let matched = 0;
        let alreadyDone = 0;
        const matchedNames = [];
        byEntity.forEach((entityItems, entityId) => {
            const effMap = new Map();
            for (let i = 0; i < entityItems.length; i++) {
                const eff = getEffectiveVal(entityItems[i]);
                if (eff && eff.payload && eff.payload.payloadType) effMap.set(eff.payload.payloadType, { item: entityItems[i], payload: eff.payload, state: eff.state });
            }
            const ecCommon = effMap.get('EC_COMMON_PAYLOAD');
            if (!ecCommon || !ecCommon.payload.sparePart) return;
            let declined = false;
            effMap.forEach((info) => {
                if (info.state === 'DECLINED' && info.payload.payloadType !== 'DAMAGE_CANCELLATION') declined = true;
            });
            if (declined) return;
            if (onlyParts && onlyParts.length) {
                const nameInfo = effMap.get('VEHICLE_SERVICE_NAME') || effMap.get('DAMAGE_SERVICE_NAME');
                const serviceName = (nameInfo && nameInfo.payload && nameInfo.payload.name) || '';
                const rowText = carolRowText(effMap) + ' ' + spareRowExtra(spareRows, entityId, serviceName);
                let hit = false;
                for (let p = 0; p < onlyParts.length; p++) {
                    if (partMatchesCarolRow(onlyParts[p], rowText)) hit = true;
                }
                if (!hit) return;
                matched++;
                if (serviceName) matchedNames.push(serviceName);
            }
            spareCount++;
            const currentStatus = String(ecCommon.payload.sparePart.status || '');
            if (currentStatus === DELIVERED_STATUS || (onlyParts && (currentStatus === 'SPARE_PARTS_HANDED_OUT' || currentStatus === 'HANDED_OUT'))) {
                alreadyDone++;
                return;
            }
            let hasPostAuth = false;
            for (let i = 0; i < entityItems.length; i++) {
                const vals = entityItems[i].values || [];
                for (let v = 0; v < vals.length; v++) {
                    const pv = vals[v].proposedValue;
                    if (vals[v].sourceType === 'POST_AUTHORIZATION' && pv && pv.payloadType !== 'DAMAGE_CUSTOMER_DISPLAY') hasPostAuth = true;
                }
            }
            if (hasPostAuth) {
                const inputs = [];
                effMap.forEach((info, pt) => {
                    if (pt === 'DAMAGE_CUSTOMER_DISPLAY') return;
                    const paVal = (info.item.values || []).find(v => v.sourceType === 'POST_AUTHORIZATION');
                    const proposedValue = buildCleanProposed(info.payload, DELIVERED_STATUS);
                    if (paVal && proposedValue) inputs.push({ id: paVal.id, value: { state: 'CONFIRMED', proposedValue: proposedValue } });
                });
                if (inputs.length) updateBatches.push(inputs);
            } else {
                const inputs = [];
                effMap.forEach((info, pt) => {
                    if (pt === 'DAMAGE_CUSTOMER_DISPLAY') return;
                    const proposedValue = buildCleanProposed(info.payload, DELIVERED_STATUS);
                    if (proposedValue) inputs.push({ entryCheckItemId: info.item.id, sourceType: 'POST_AUTHORIZATION', state: 'CONFIRMED', proposedValue: proposedValue });
                });
                if (inputs.length) createBatches.push(inputs);
            }
        });
        if (onlyParts && onlyParts.length && !matched) {
            return { status: 'error', message: 'Keine passende Carol Spare-Part-Zeile für die ausgewählten Teile' };
        }
        if (!onlyParts && !spareCount) return { status: 'error', message: 'Keine Spare Parts auf diesem Auftrag' };
        if (abortMission) throw new Error('Abort');
        if (!(updateBatches.length || createBatches.length)) {
            if (onlyParts && alreadyDone) {
                return { status: 'ok', message: 'Passende Teile sind schon Delivered oder Handed out' };
            }
        }
            if (updateBatches.length || createBatches.length) {
            if (onStep) onStep(onlyParts ? 'Setze ausgewählte Teile auf Delivered…' : 'Setze alle Teile auf Delivered…');
            if (updateBatches.length) {
                await gqlBatch(updateBatches.map(inputs => ({
                    operationName: 'updateEntryCheckItemValues',
                    variables: { inputs: inputs },
                    query: 'mutation updateEntryCheckItemValues($inputs: [EntryCheckItemValueUpdateEntryInput!]!) { updateEntryCheckItemValues(inputs: $inputs) { id state } }'
                })), false);
            }
            if (createBatches.length) {
                await gqlBatch(createBatches.map(inputs => ({
                    operationName: 'createEntryCheckItemValues',
                    variables: { inputs: inputs },
                    query: 'mutation createEntryCheckItemValues($inputs: [EntryCheckItemValueCreateInput!]!) { createEntryCheckItemValues(inputs: $inputs) { id state } }'
                })), false);
            }
        }
        if (abortMission) throw new Error('Abort');
        if (onStep) onStep('Speichere (Submit)…');
        await gqlOne(
            'postAuthorizeEntryCheck',
            'mutation postAuthorizeEntryCheck($id: UUID!) { postAuthorizeEntryCheck(id: $id) { id state refurbishment { id state } } }',
            { id: ec.id }
        );
        return { status: 'ok', message: onlyParts && matchedNames.length ? ('Delivered: ' + matchedNames.join(', ')) : 'Delivered' };
    }

    async function startPartialDeliver(parts) {
        try {
            hudLog = [];
            currentStep = 0;
            createHUD();
            updateHUD('Teilweise Anlieferung…');
            const result = await deliveredViaApi((step) => updateHUD(step, '#ffff00', true), parts);
            if (!result || result.status !== 'ok') {
                updateHUD((result && result.message) || 'Delivered fehlgeschlagen', '#ff4444', true);
                playDing('error');
                setTimeout(removeHUD, 7000);
                return;
            }
            updateHUD(result.message || 'Ausgewählte Teile auf Delivered', '#00ff00', true);
            playDing('success');
            finishAndCloseTab();
        } catch (e) {
            if (e && e.message === 'Abort') updateHUD('ABBRUCH DURCH USER', '#ff4444');
            else updateHUD('SYSTEMFEHLER: ' + ((e && e.message) || e), '#ff4444');
            playDing('error');
            setTimeout(removeHUD, 5000);
        }
    }

    function forceClick(el) {
        if (!el) return;
        try {
            const orig = { outline: el.style.outline, shadow: el.style.boxShadow, trans: el.style.transition };
            el.style.transition = 'all 0.1s';
            el.style.outline = '2px solid #ff0000';
            el.style.boxShadow = '0 0 15px #ff0000';
            setTimeout(() => {
                if (el) { el.style.outline = orig.outline; el.style.boxShadow = orig.shadow; el.style.transition = orig.trans; }
            }, 400);
        } catch (e) {}
        el.click();
        if (el.parentElement) setTimeout(() => el.parentElement.click(), 50);
    }

    function extractPdfUrl(el) {
        if (el.tagName === 'A' && el.href) return el.href;
        const link = el.closest('a');
        if (link && link.href) return link.href;
        if (el.href) return el.href;
        const child = el.querySelector('a[href]');
        if (child) return child.href;
        return null;
    }

    function findWerkstattPdf() {
        for (const el of getDeepestElementsByText('Werkstattauftrag')) {
            const row = el.closest('tr') || el.closest('[role="row"]');
            if (!row) continue;
            const link = row.querySelector('a[href]');
            if (link?.href) return { url: link.href, element: link };
        }

        for (const link of document.querySelectorAll('a[href]')) {
            const row = link.closest('tr') || link.closest('[role="row"]');
            if (row?.textContent?.includes('Werkstattauftrag') && link.href.toLowerCase().includes('.pdf')) {
                return { url: link.href, element: link };
            }
        }

        for (const link of document.querySelectorAll('a[href*=".pdf"], a[href*="pdf"]')) {
            const row = link.closest('tr') || link.closest('[role="row"]');
            if (row?.textContent?.toLowerCase().includes('werkstatt')) {
                return { url: link.href, element: link };
            }
        }

        return null;
    }

    async function waitForWerkstattPdf(timeout = 3500) {
        let passed = 0;
        while (passed < timeout) {
            if (abortMission) throw new Error('Abort');
            const found = findWerkstattPdf();
            if (found) return found;
            await sleep(100);
            passed += 100;
        }
        return null;
    }

    function isBridgeUp() {
        return new Promise((resolve) => {
            GM_xmlhttpRequest({
                method: 'GET',
                url: 'http://localhost:9150/status',
                timeout: 1500,
                onload: () => resolve(true),
                onerror: () => resolve(false),
                ontimeout: () => resolve(false)
            });
        });
    }

    function sendToBridge(url) {
        return new Promise((resolve) => {
            GM_xmlhttpRequest({
                method: 'POST',
                url: 'http://localhost:9150/print',
                headers: { 'Content-Type': 'application/json' },
                data: JSON.stringify({ url: url, copies: 1 }),
                timeout: 60000,
                onload: r => {
                    try {
                        const res = JSON.parse(r.responseText);
                        resolve(res.success ? { ok: true, printer: res.printer } : { ok: false, error: res.message });
                    } catch { resolve({ ok: false, error: 'Parse error' }); }
                },
                onerror: () => resolve({ ok: false, error: 'Bridge nicht erreichbar' }),
                ontimeout: () => resolve({ ok: false, error: 'Timeout' })
            });
        });
    }

    function queuePrint(url) {
        sendToBridge(url).then((result) => {
            if (!result.ok && hudElement) {
                const cur = document.querySelector('.a-current');
                if (cur && !cur.textContent.includes('ABGESCHLOSSEN') && !cur.textContent.includes('ABBRUCH')) {
                    updateHUD(`Druck-Hinweis: ${result.error}`, '#ffaa00');
                }
            }
        });
    }

    async function sucheUndOeffnePdf({ removeHudOnComplete = true, fireAndForget = false } = {}) {
        updateHUD('Suche Werkstattauftrag...', '#ffff00', true);

        const pdf = await waitForWerkstattPdf(3500);

        if (pdf) {
            const pdfUrl = pdf.url || extractPdfUrl(pdf.element);
            if (pdfUrl) {
                if (fireAndForget) {
                    updateHUD('Druck gestartet...', '#00ff00', true);
                    queuePrint(pdfUrl);
                    playDing('success');
                } else {
                    const bridgeOk = await isBridgeUp();
                    if (bridgeOk) {
                        const result = await sendToBridge(pdfUrl);
                        if (result.ok) {
                            updateHUD(`PDF GEDRUCKT ─ ${result.printer}`, '#00ff00', true);
                            playDing('success');
                        } else {
                            updateHUD(`Druck fehlgeschlagen: ${result.error}`, '#ff4444', true);
                            playDing('error');
                            forceClick(pdf.element);
                            updateHUD('PDF GEÖFFNET ─ Bereit für STRG+P (Fallback)', '#ffaa00', true);
                        }
                    } else {
                        forceClick(pdf.element);
                        updateHUD('PDF GEÖFFNET ─ Bridge offline (STRG+P)', '#ffaa00', true);
                        playDing('error');
                    }
                }
            } else {
                forceClick(pdf.element);
                updateHUD('PDF GEÖFFNET ─ Bereit für STRG+P (kein Link)', '#ffaa00', true);
                playDing('success');
            }

            if (removeHudOnComplete) {
                setTimeout(removeHUD, 6000);
            }
        } else {
            updateHUD('Kein PDF/Auftrag gefunden!', '#ff4444', true);
            playDing('error');
            if (removeHudOnComplete) {
                setTimeout(removeHUD, 5000);
            }
        }
    }

    function postPayloadToWindowTree(win, payload, depth) {
        if (!win || depth > 4) return;
        try { win.postMessage(payload, '*'); } catch (e) {}
        try {
            for (let i = 0; i < win.frames.length; i++) {
                postPayloadToWindowTree(win.frames[i], payload, depth + 1);
            }
        } catch (e) {}
    }

    function notifyWmsPayload(payload) {
        const dispatchOnce = () => {
            try {
                if (window.opener && !window.opener.closed) {
                    try { window.opener.postMessage(payload, '*'); } catch (e0) {}
                    let root = window.opener;
                    try { if (root.top) root = root.top; } catch (e1) {}
                    postPayloadToWindowTree(root, payload, 0);
                }
            } catch (e) {}
        };
        dispatchOnce();
        let sent = 1;
        const timer = setInterval(() => {
            sent++;
            dispatchOnce();
            if (sent >= 8) clearInterval(timer);
        }, 300);
    }

    function makeWmsEventId(prefix, stockId) {
        return prefix + '_' + (stockId || 'X') + '_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    }

    function notifyWmsDone(stockId) {
        notifyWmsPayload({
            type: 'arasaka_carol_done',
            stockId: stockId || resolveStockIdFromUrl(),
            eventId: makeWmsEventId('done', stockId)
        });
    }

    function closeCarolTabLikeCtrlW() {
        try { window.close(); } catch (e) {}
        setTimeout(() => {
            try {
                const self = window.open('', '_self');
                if (self) self.close();
            } catch (e) {}
        }, 200);
        setTimeout(() => {
            try { window.close(); } catch (e) {}
        }, 500);
    }

    function showCloseTabPrompt() {
        const old = document.getElementById('arasaka-close-prompt');
        if (old) old.remove();

        const box = document.createElement('div');
        box.id = 'arasaka-close-prompt';
        box.style.cssText = [
            'position:fixed', 'top:50%', 'left:50%', 'transform:translate(-50%,-50%)',
            'background:rgba(10,10,10,0.96)', 'border:4px solid #00ff00',
            'box-shadow:0 0 40px rgba(0,255,0,0.7), inset 0 0 20px rgba(0,255,0,0.2)',
            'padding:50px 90px', 'border-radius:18px', 'z-index:9999999',
            'color:#00ff00', 'font-family:monospace', 'text-align:center', 'cursor:pointer'
        ].join(';');
        box.innerHTML = `
            <div style="font-size:32px;font-weight:bold;text-shadow:0 0 12px #00ff00;">AUFTRAG ABGESCHLOSSEN</div>
            <div style="font-size:18px;margin-top:24px;opacity:0.9;">ENTER drücken oder klicken</div>
            <div style="font-size:15px;margin-top:6px;opacity:0.6;">─ Tab wird geschlossen ─</div>
        `;
        document.body.appendChild(box);

        const doClose = (e) => {
            if (e) e.preventDefault();
            document.removeEventListener('keydown', onKey, true);
            box.remove();
            closeCarolTabLikeCtrlW();
        };
        const onKey = (e) => {
            if (e.key === 'Enter' || e.key === ' ') doClose(e);
        };
        box.addEventListener('click', doClose);
        document.addEventListener('keydown', onKey, true);
    }

    function findExactCloseButton() {
        const candidates = [];
        for (const el of document.querySelectorAll('button, [role="button"], a')) {
            const txt = (el.textContent || '').trim();
            if (txt === 'Close') candidates.push(el);
        }
        return candidates.length ? candidates[candidates.length - 1] : null;
    }

    async function clickSavedDialogClose(timeout = 10000) {
        let passed = 0;
        while (passed < timeout) {
            if (abortMission) throw new Error('Abort');
            const btn = findExactCloseButton();
            if (btn) {
                try {
                    btn.style.outline = '2px solid #00ff00';
                    btn.style.boxShadow = '0 0 15px #00ff00';
                } catch (e) {}
                btn.click();
                return true;
            }
            await sleep(250);
            passed += 250;
        }
        return false;
    }

    function finishAndCloseTab(stockId) {
        sessionStorage.removeItem('arasaka_close_after_done');
        notifyWmsDone(stockId);
        setTimeout(removeHUD, 1200);
        showCloseTabPrompt();
        setTimeout(closeCarolTabLikeCtrlW, 800);
    }

    async function startMacro(skipPrint = false) {
        let partsOkSent = false;
        let resolvedStockId = resolveStockIdFromUrl();
        try {
            hudLog = []; currentStep = 0;
            createHUD();
            updateHUD('Initialisiere...');

            updateHUD('Prüfe Spare Parts…', '#00ffcc', true);
            const check = await checkSparePartsForNotOrdered();
            if (check.stockId) resolvedStockId = check.stockId;
            if (abortMission) return;

            if (check.notOrderedParts.length > 0) {
                updateHUD('STOPP: ' + check.notOrderedParts.length + ' Teil(e) NICHT bestellt!', '#ff4444', true);
                playDing('error');
                if (launchedAsAuto) {
                    notifyWmsPayload({
                        type: 'arasaka_carol_not_ordered',
                        eventId: makeWmsEventId('not_ordered', resolvedStockId),
                        stockId: resolvedStockId,
                        parts: check.notOrderedParts,
                        count: check.notOrderedParts.length
                    });
                }
                showNotOrderedWarning(check.notOrderedParts, resolvedStockId);
                return;
            }

            partsOkSent = true;
            if (launchedAsAuto) {
                notifyWmsPayload({
                    type: 'arasaka_carol_parts_ok',
                    eventId: makeWmsEventId('parts_ok', resolvedStockId),
                    stockId: resolvedStockId
                });
            }

            if (!skipPrint) {
                await sucheUndOeffnePdf({ removeHudOnComplete: false, fireAndForget: true });
                if (abortMission) return;
            }

            const result = await deliveredViaApi((step) => updateHUD(step, '#00ffcc', true), null, { refId: check.refId, ec: check.ec });
            if (result && result.status === 'not_ordered') {
                updateHUD('STOPP: ' + (result.notOrderedParts ? result.notOrderedParts.length : 1) + ' Teil(e) NICHT bestellt!', '#ff4444', true);
                playDing('error');
                if (launchedAsAuto) {
                    notifyWmsPayload({
                        type: 'arasaka_carol_not_ordered',
                        eventId: makeWmsEventId('not_ordered', resolvedStockId),
                        stockId: resolvedStockId,
                        parts: result.notOrderedParts || [],
                        count: (result.notOrderedParts || []).length
                    });
                }
                showNotOrderedWarning(result.notOrderedParts || [], resolvedStockId);
                return;
            }
            if (!result || result.status !== 'ok') {
                updateHUD((result && result.message) || 'Delivered fehlgeschlagen', '#ff4444', true);
                playDing('error');
                setTimeout(removeHUD, 5000);
                return;
            }

            if (skipPrint) {
                updateHUD('NACHBESTELLUNG ABGESCHLOSSEN ─ Kein Druck', '#00ff00', true);
            } else {
                updateHUD('AUFTRAG ABGESCHLOSSEN', '#00ff00', true);
            }
            playDing('success');
            if (launchedAsAuto) {
                finishAndCloseTab(resolvedStockId);
            } else {
                setTimeout(removeHUD, 5000);
            }

        } catch (e) {
            sessionStorage.removeItem('arasaka_close_after_done');
            const errText = (e && e.message) ? e.message : String(e || 'Fehler');
            if (launchedAsAuto && !partsOkSent) {
                notifyWmsPayload({
                    type: 'arasaka_carol_error',
                    eventId: makeWmsEventId('err', resolvedStockId),
                    stockId: resolvedStockId,
                    message: errText
                });
            }
            if (errText === 'Abort') {
                updateHUD('ABBRUCH DURCH USER', '#ff4444');
            } else {
                updateHUD(`SYSTEMFEHLER: ${errText}`, '#ff4444');
            }
            playDing('error');
            setTimeout(removeHUD, 4000);
        }
    }

    const partialParts = readPartialParts();
    if (launchedAsAuto) {
        const noPrint = window.location.href.includes('arasaka_noprint=1');
        setTimeout(() => {
            if (isLocked) return;
            isLocked = true;
            abortMission = false;
            startMacro(noPrint).finally(() => { isLocked = false; });
        }, 800);
    } else if (sessionStorage.getItem('arasaka_close_after_done') === '1') {
        isLocked = true;
        playDing('success');
        finishAndCloseTab();
    } else if (location.href.indexOf('arasaka_partial=1') !== -1) {
        const beginPartial = () => {
            if (isLocked) return;
            isLocked = true;
            abortMission = false;
            const run = (partialParts && partialParts.length)
                ? startPartialDeliver(partialParts)
                : Promise.resolve().then(() => {
                    createHUD();
                    updateHUD('Keine Teile zum Setzen übergeben', '#ff4444', true);
                    playDing('error');
                });
            run.finally(() => { isLocked = false; });
        };
        if (location.href.indexOf('arasaka_hold=1') === -1) {
            setTimeout(beginPartial, 800);
        } else {
            window.addEventListener('message', (event) => {
                if (event.data && event.data.arasaka === 'partial-abort') {
                    abortMission = true;
                    window.close();
                }
            });
            try {
                if (window.opener && !window.opener.closed) window.opener.postMessage({ arasaka: 'partial-ready' }, '*');
            } catch (e) {}
            setTimeout(beginPartial, 800);
        }
    }

    document.addEventListener('keydown', (event) => {
        if (event.key === 'Escape') {
            abortMission = true;
            isLocked = false;
        }
        if (event.altKey && event.key.toLowerCase() === 'y') {
            event.preventDefault();
            if (isLocked) return;
            isLocked = true;
            abortMission = false;
            startMacro().finally(() => { isLocked = false; });
        }
    });

})();
