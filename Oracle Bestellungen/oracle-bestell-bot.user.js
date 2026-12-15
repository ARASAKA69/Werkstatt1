// ==UserScript==
// @name         Oracle Bestell Bot
// @namespace    http://tampermonkey.net/
// @version      1.0.6
// @description  Automatisiert Oracle Einkaufslisten-Suche, Warenkorb, Beschreibung/Begründung, Weiterleiten und POR-2011254 Reload-Retry
// @author       ARASAKA
// @match        *://*.oraclecloud.com/fscmUI/redwood/procurement/*
// @run-at       document-idle
// @updateURL    https://github.com/ARASAKA69/Werkstatt1/raw/refs/heads/main/Oracle%20Bestellungen/oracle-bestell-bot.user.js
// @downloadURL  https://github.com/ARASAKA69/Werkstatt1/raw/refs/heads/main/Oracle%20Bestellungen/oracle-bestell-bot.user.js
// @grant        GM_setValue
// @grant        GM_getValue
// ==/UserScript==

(function () {
    'use strict';

    var BOT_VERSION = '1.0.6';
    var HUD_ID = 'orc-bestell-bot';
    var STYLE_ID = 'orc-bestell-style';
    var RUN_KEY = 'orc_bestell_run_state';
    var FORM_KEY = 'orc_bestell_form';
    var LAST_KEY = 'orc_bestell_last';
    var COUNT_KEY = 'orc_bestell_count';
    var POS_KEY = 'orc_bestell_hud_pos';
    var MIN_KEY = 'orc_bestell_hud_min';
    var MAX_RUN_AGE_MS = 180000;
    var SHOPPING_LISTS_PATH = '/fscmUI/redwood/procurement/requisitions/tabbar/shopping/shopping-lists';
    var SHOPPING_CART_PATH = '/fscmUI/redwood/procurement/requisitions/tabbar/shopping/shoppingcart?tabSelected=tab_cart';
    var CHECK_FUNDS_RE = /POR-2011254|checkFunds|gültiges Belastungskonto/i;
    var SUCCESS_RE = /wurde weitergeleitet|erfolgreich weitergeleitet|anforderung\s+[a-z0-9-]+\s+wurde|has been submitted|requisition\s+[a-z0-9-]+\s+was submitted/i;
    var EMPTY_CART_RE = /ihr warenkorb ist leer|warenkorb ist leer|keine positionen im warenkorb|your cart is empty/i;

    var busy = false;
    var abortMission = false;
    var currentMessage = 'Einkaufsliste, Beschreibung & Begründung eingeben und starten.';
    var currentTone = 'neutral';
    var currentStepText = '';
    var lastUrl = location.href;

    function sleep(ms) {
        return new Promise(function (resolve) {
            setTimeout(resolve, ms);
        });
    }

    function gmGet(key, fallback) {
        try {
            if (typeof GM_getValue === 'function') {
                var val = GM_getValue(key, fallback);
                if (val !== undefined && val !== null) return val;
            }
        } catch (e) {}
        try {
            var local = localStorage.getItem(key);
            if (local !== null) return local;
        } catch (e2) {}
        return fallback;
    }

    function gmSet(key, value) {
        try {
            if (typeof GM_setValue === 'function') GM_setValue(key, value);
        } catch (e) {}
        try {
            localStorage.setItem(key, String(value));
        } catch (e2) {}
    }

    function loadJson(key, fallback) {
        try {
            var raw = gmGet(key, '');
            if (!raw) return fallback;
            var parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
            return parsed && typeof parsed === 'object' ? parsed : fallback;
        } catch (e) {
            return fallback;
        }
    }

    function saveJson(key, obj) {
        try {
            gmSet(key, JSON.stringify(obj));
        } catch (e) {}
    }

    function loadRunState() {
        try {
            var raw = sessionStorage.getItem(RUN_KEY);
            if (!raw) return null;
            var parsed = JSON.parse(raw);
            if (!parsed || typeof parsed !== 'object') return null;
            if (!parsed.ts || Date.now() - parsed.ts > MAX_RUN_AGE_MS) {
                sessionStorage.removeItem(RUN_KEY);
                return null;
            }
            return parsed;
        } catch (e) {
            return null;
        }
    }

    function saveRunState(state) {
        try {
            var next = Object.assign({}, state, { ts: Date.now() });
            sessionStorage.setItem(RUN_KEY, JSON.stringify(next));
        } catch (e) {}
    }

    function clearRunState() {
        try {
            sessionStorage.removeItem(RUN_KEY);
        } catch (e) {}
    }

    function loadForm() {
        var data = loadJson(FORM_KEY, {});
        return {
            product: String(data.product || ''),
            beschreibung: String(data.beschreibung || ''),
            begruendung: String(data.begruendung || '')
        };
    }

    function saveForm(form) {
        saveJson(FORM_KEY, {
            product: String(form.product || ''),
            beschreibung: String(form.beschreibung || ''),
            begruendung: String(form.begruendung || '')
        });
    }

    function loadCount() {
        var n = parseInt(String(gmGet(COUNT_KEY, '0')), 10);
        return isFinite(n) && n >= 0 ? n : 0;
    }

    function bumpCount() {
        var next = loadCount() + 1;
        gmSet(COUNT_KEY, String(next));
        return next;
    }

    function loadLast() {
        return loadJson(LAST_KEY, null);
    }

    function saveLast(entry) {
        saveJson(LAST_KEY, entry);
    }

    function hudEscape(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function normSpace(value) {
        return String(value == null ? '' : value).replace(/\s+/g, ' ').trim();
    }

    function textOf(el) {
        if (!el) return '';
        var direct = normSpace(el.innerText || el.textContent || '');
        if (direct) return direct;
        if (el.shadowRoot) {
            var shText = normSpace(deepVisibleText(el.shadowRoot));
            if (shText) return shText;
        }
        if (el.querySelectorAll) {
            var slots = el.querySelectorAll('slot');
            if (slots.length) {
                var slotParts = [];
                for (var i = 0; i < slots.length; i++) {
                    var assigned = slots[i].assignedNodes ? slots[i].assignedNodes({ flatten: true }) : [];
                    for (var j = 0; j < assigned.length; j++) {
                        var st = normSpace(assigned[j].textContent || '');
                        if (st) slotParts.push(st);
                    }
                }
                if (slotParts.length) return normSpace(slotParts.join(' '));
            }
        }
        return '';
    }

    function closestAcrossShadow(el, selector) {
        var chain = getHostChain(el, 16);
        for (var i = 0; i < chain.length; i++) {
            var node = chain[i];
            if (node && typeof node.matches === 'function') {
                try {
                    if (node.matches(selector)) return node;
                } catch (e) {}
            }
        }
        return null;
    }

    function isVbBinding(val) {
        return /^\s*(\[\[|\{\{)/.test(String(val || ''));
    }

    function buttonMeta(btn) {
        var parts = [];
        function push(v) {
            var s = normSpace(v);
            if (s && !isVbBinding(s) && parts.indexOf(s) === -1) parts.push(s);
        }
        push(textOf(btn));
        var chain = getHostChain(btn, 6);
        for (var i = 0; i < chain.length; i++) {
            var n = chain[i];
            if (!n) continue;
            if (typeof n.label === 'string') push(n.label);
            if (n.getAttribute) {
                push(n.getAttribute('aria-label'));
                push(n.getAttribute('title'));
                push(n.getAttribute('label'));
                push(n.getAttribute('data-oj-label'));
            }
            if (i > 0 && n.tagName && /^OJ-(C-|SP-)?BUTTON$/i.test(n.tagName)) {
                push(textOf(n));
            }
            if (i > 0 && n.tagName && !/^OJ-(C-|SP-)?BUTTON$/i.test(n.tagName) && !/^DIV|SPAN$/i.test(n.tagName)) break;
        }
        return parts.join(' ');
    }

    function isRequisitionsPage() {
        return /\/fscmUI\/redwood\/procurement\/requisitions/i.test(location.pathname);
    }

    function isShoppingListsPage() {
        return /\/shopping-lists(\/|$|\?)/i.test(location.pathname + location.search);
    }

    function isShoppingListDetailsPage() {
        return /\/shopping-list-details(\/|$|\?)/i.test(location.pathname + location.search);
    }

    function isShoppingCartPage() {
        return /\/shoppingcart(\/|$|\?)/i.test(location.pathname + location.search);
    }

    function pageLabel() {
        if (isShoppingListsPage()) return 'Einkaufslisten';
        if (isShoppingListDetailsPage()) return 'Einkaufslistendetails';
        if (isShoppingCartPage()) return 'Warenkorb';
        return 'Beschaffung';
    }

    function isInsideHud(el) {
        var node = el;
        var guard = 0;
        while (node && guard < 40) {
            if (node.id === HUD_ID) return true;
            if (node.parentElement) {
                node = node.parentElement;
            } else {
                var root = node.getRootNode ? node.getRootNode() : null;
                node = root && root.host ? root.host : null;
            }
            guard++;
        }
        return false;
    }

    function getHostChain(el, maxDepth) {
        var list = [];
        var node = el;
        var limit = maxDepth || 10;
        while (node && list.length < limit) {
            list.push(node);
            if (node.parentElement) {
                node = node.parentElement;
            } else {
                var root = node.getRootNode ? node.getRootNode() : null;
                node = root && root.host ? root.host : null;
            }
        }
        return list;
    }

    function deepQueryAll(selector, root) {
        var out = [];
        var seen = new Set();
        var visitedContainers = new Set();
        var start = root || document;

        function visit(container) {
            if (!container || !container.querySelectorAll || visitedContainers.has(container)) return;
            visitedContainers.add(container);
            var matches;
            try {
                matches = container.querySelectorAll(selector);
            } catch (e) {
                matches = [];
            }
            for (var i = 0; i < matches.length; i++) {
                var m = matches[i];
                if (!seen.has(m) && !isInsideHud(m)) {
                    seen.add(m);
                    out.push(m);
                }
            }
            var all = container.querySelectorAll('*');
            for (var j = 0; j < all.length; j++) {
                var node = all[j];
                if (node.id === HUD_ID) continue;
                if (node.shadowRoot) visit(node.shadowRoot);
                if (node.tagName === 'IFRAME') {
                    try {
                        if (node.contentDocument) visit(node.contentDocument);
                    } catch (e2) {}
                }
            }
        }

        visit(start);
        return out;
    }

    function deepVisibleText(root) {
        var chunks = [];
        var start = root || document.body;
        if (!start) return '';

        function walk(container) {
            if (!container) return;
            if (container.id === HUD_ID) return;
            var children = container.childNodes || [];
            for (var i = 0; i < children.length; i++) {
                var child = children[i];
                if (child.nodeType === 3) {
                    var t = normSpace(child.nodeValue);
                    if (t) chunks.push(t);
                } else if (child.nodeType === 1) {
                    if (child.id === HUD_ID || child.hidden) continue;
                    var tag = child.tagName;
                    if (tag === 'SCRIPT' || tag === 'STYLE' || tag === 'NOSCRIPT' || tag === 'TEMPLATE' || tag === 'SVG') continue;
                    if (child.style && (child.style.display === 'none' || child.style.visibility === 'hidden')) continue;
                    if (child.shadowRoot) walk(child.shadowRoot);
                    walk(child);
                }
            }
        }

        walk(start);
        return chunks.join(' ');
    }

    function fastPageText() {
        var light = document.body ? normSpace(document.body.innerText || '') : '';
        var shadowParts = [];
        var all = document.querySelectorAll('*');
        for (var i = 0; i < all.length; i++) {
            var n = all[i];
            if (n.id === HUD_ID) continue;
            if (n.shadowRoot) {
                var st = deepVisibleText(n.shadowRoot);
                if (st) shadowParts.push(st);
            }
        }
        return shadowParts.length ? light + ' ' + shadowParts.join(' ') : light;
    }

    function isVisible(el) {
        if (!el || !el.getBoundingClientRect || isInsideHud(el)) return false;
        var rect = el.getBoundingClientRect();
        if (rect.width < 2 || rect.height < 2) return false;
        var style = window.getComputedStyle(el);
        if (!style || style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') return false;
        return true;
    }

    function isDisabled(el) {
        if (!el) return true;
        var chain = getHostChain(el, 4);
        for (var i = 0; i < chain.length; i++) {
            var n = chain[i];
            if (i > 0 && n.tagName && !/^OJ-(C-|SP-)?(BUTTON|INPUT|TEXT-AREA|SELECT)/i.test(n.tagName)) break;
            if (typeof n.disabled === 'boolean') {
                if (n.disabled === true) return true;
            } else if (n.getAttribute) {
                var dAttr = n.getAttribute('disabled');
                if (dAttr !== null && !isVbBinding(dAttr)) {
                    var low = String(dAttr).trim().toLowerCase();
                    if (low === '' || low === 'true' || low === 'disabled') return true;
                }
            }
            if (n.getAttribute && String(n.getAttribute('aria-disabled') || '').toLowerCase() === 'true') return true;
            if (n.classList && n.classList.contains('oj-disabled')) return true;
        }
        return false;
    }

    function resolveClickableButton(el) {
        if (!el) return null;
        if (el.tagName === 'BUTTON' || el.tagName === 'A') return el;
        var inside = deepQueryAll('button, [role="button"], a', el.shadowRoot || el);
        for (var i = 0; i < inside.length; i++) {
            if (isVisible(inside[i]) && !isDisabled(inside[i])) return inside[i];
        }
        return el;
    }

    function triggerOjAction(el) {
        var targets = [];
        var upHost = closestAcrossShadow(el, 'oj-button, oj-c-button, oj-sp-button, oj-action-card, oj-c-action-card, oj-sp-card');
        if (upHost) targets.push(upHost);
        var downHosts = deepQueryAll('oj-action-card, oj-c-action-card, oj-sp-card, oj-button, oj-c-button, oj-sp-button', el);
        for (var i = 0; i < downHosts.length; i++) {
            if (targets.indexOf(downHosts[i]) === -1) targets.push(downHosts[i]);
        }
        var fired = false;
        for (var j = 0; j < targets.length; j++) {
            try {
                targets[j].dispatchEvent(new CustomEvent('ojAction', {
                    bubbles: true,
                    cancelable: true,
                    composed: true,
                    detail: { originalEvent: new MouseEvent('click', { bubbles: true, cancelable: true, composed: true, view: window, detail: 1 }) }
                }));
                fired = true;
            } catch (e) {}
        }
        return fired;
    }

    function deepElementAtPoint(x, y) {
        var el = document.elementFromPoint(x, y);
        var guard = 0;
        while (el && el.shadowRoot && guard < 10) {
            var inner = el.shadowRoot.elementFromPoint(x, y);
            if (!inner || inner === el) break;
            el = inner;
            guard++;
        }
        return el;
    }

    function firePointerEvent(el, type, rect) {
        var isUp = type === 'pointerup' || type === 'mouseup';
        var opts = {
            bubbles: true,
            cancelable: true,
            composed: true,
            view: window,
            detail: type === 'click' || isUp || type === 'mousedown' || type === 'pointerdown' ? 1 : 0,
            clientX: rect.left + rect.width / 2,
            clientY: rect.top + rect.height / 2,
            button: 0,
            buttons: isUp ? 0 : 1,
            pointerId: 1,
            pointerType: 'mouse',
            isPrimary: true
        };
        var Ctor = type.indexOf('pointer') === 0 && typeof PointerEvent === 'function' ? PointerEvent : MouseEvent;
        try {
            el.dispatchEvent(new Ctor(type, opts));
        } catch (e) {
            try {
                el.dispatchEvent(new MouseEvent(type, opts));
            } catch (e2) {}
        }
    }

    function fireClick(el) {
        if (!el) return;
        try {
            el.scrollIntoView({ block: 'center', inline: 'nearest' });
        } catch (e) {}
        var rect = el.getBoundingClientRect ? el.getBoundingClientRect() : { left: 0, top: 0, width: 0, height: 0 };
        try {
            if (typeof el.focus === 'function') el.focus({ preventScroll: true });
        } catch (e2) {}
        firePointerEvent(el, 'pointerdown', rect);
        firePointerEvent(el, 'mousedown', rect);
        firePointerEvent(el, 'pointerup', rect);
        firePointerEvent(el, 'mouseup', rect);
        if (typeof el.click === 'function') {
            try {
                el.click();
                return;
            } catch (e3) {}
        }
        firePointerEvent(el, 'click', rect);
    }

    function setFieldValue(input, value) {
        if (!input) return;
        var str = String(value == null ? '' : value);
        try {
            input.scrollIntoView({ block: 'center', inline: 'nearest' });
        } catch (e) {}
        try {
            input.focus({ preventScroll: true });
        } catch (e2) {
            try { input.focus(); } catch (e3) {}
        }
        var proto = input.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
        var desc = Object.getOwnPropertyDescriptor(proto, 'value');
        if (desc && desc.set) {
            desc.set.call(input, str);
        } else {
            input.value = str;
        }
        try {
            input.dispatchEvent(new InputEvent('input', { bubbles: true, composed: true, data: str, inputType: 'insertText' }));
        } catch (e4) {
            input.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
        }
        input.dispatchEvent(new Event('change', { bubbles: true, composed: true }));

        var chain = getHostChain(input, 6);
        for (var i = 1; i < chain.length; i++) {
            var host = chain[i];
            if (host && host.tagName && /^OJ-/i.test(host.tagName)) {
                try {
                    if ('rawValue' in host && host.rawValue !== str) host.rawValue = str;
                } catch (e5) {}
                try {
                    if ('value' in host && host.value !== str) host.value = str;
                } catch (e6) {}
                break;
            }
        }
    }

    function blurField(input) {
        if (!input) return;
        try {
            input.dispatchEvent(new Event('change', { bubbles: true, composed: true }));
        } catch (e) {}
        try {
            input.blur();
        } catch (e2) {}
        try {
            input.dispatchEvent(new FocusEvent('blur', { bubbles: false, composed: true }));
            input.dispatchEvent(new FocusEvent('focusout', { bubbles: true, composed: true }));
        } catch (e3) {}
    }

    function pressEnter(el) {
        if (!el) return;
        try { el.focus({ preventScroll: true }); } catch (e) {}
        var opts = {
            key: 'Enter',
            code: 'Enter',
            keyCode: 13,
            which: 13,
            bubbles: true,
            cancelable: true,
            composed: true
        };
        el.dispatchEvent(new KeyboardEvent('keydown', opts));
        el.dispatchEvent(new KeyboardEvent('keypress', opts));
        el.dispatchEvent(new KeyboardEvent('keyup', opts));
    }

    function triggerOjSearchAction(input, query) {
        var chain = getHostChain(input, 8);
        for (var i = 0; i < chain.length; i++) {
            var host = chain[i];
            if (!host || !host.tagName || !/^OJ-/i.test(host.tagName)) continue;
            if (/SEARCH|FILTER/i.test(host.tagName)) {
                try {
                    host.dispatchEvent(new CustomEvent('ojValueAction', {
                        bubbles: true,
                        composed: true,
                        detail: { value: query, itemContext: null, previousValue: '' }
                    }));
                } catch (e) {}
            }
        }
    }

    function getFieldLabels(el) {
        var parts = [];
        function add(v) {
            var s = normSpace(v);
            if (s && !isVbBinding(s) && parts.indexOf(s) === -1) parts.push(s);
        }
        if (!el) return parts;
        add(el.getAttribute && el.getAttribute('aria-label'));
        add(el.getAttribute && el.getAttribute('placeholder'));
        add(el.getAttribute && el.getAttribute('name'));
        add(el.getAttribute && el.getAttribute('title'));

        var root = el.getRootNode ? el.getRootNode() : document;
        var labelledBy = el.getAttribute && el.getAttribute('aria-labelledby');
        if (labelledBy) {
            labelledBy.split(/\s+/).forEach(function (id) {
                var lbl = (root && root.getElementById ? root.getElementById(id) : null) || document.getElementById(id);
                if (lbl) add(textOf(lbl));
            });
        }
        if (el.id) {
            var forLbl = (root && root.querySelector ? root.querySelector('label[for="' + CSS.escape(el.id) + '"]') : null)
                || document.querySelector('label[for="' + CSS.escape(el.id) + '"]');
            if (forLbl) add(textOf(forLbl));
        }

        var chain = getHostChain(el, 8);
        for (var i = 1; i < chain.length; i++) {
            var node = chain[i];
            if (!node || !node.getAttribute) continue;
            add(node.getAttribute('label-hint'));
            add(node.getAttribute('aria-label'));
            add(node.getAttribute('placeholder'));
            if (node.tagName && /^OJ-(C-)?(TEXT-AREA|INPUT-TEXT|INPUT-NUMBER|INPUT-SEARCH|LABEL-VALUE)/i.test(node.tagName)) {
                var innerLabel = node.querySelector && node.querySelector('label, oj-label, .oj-text-field-label');
                if (innerLabel) add(textOf(innerLabel));
                if (node.shadowRoot) {
                    var shLabel = node.shadowRoot.querySelector('label, .oj-text-field-label');
                    if (shLabel) add(textOf(shLabel));
                }
            }
        }
        return parts;
    }

    function isSearchInput(el) {
        if (!el) return false;
        if (el.type === 'search' || el.getAttribute('role') === 'searchbox') return true;
        var labels = getFieldLabels(el).join(' ');
        if (/suchen|search/i.test(labels)) return true;
        var chain = getHostChain(el, 6);
        for (var i = 0; i < chain.length; i++) {
            if (chain[i].tagName && /SEARCH/i.test(chain[i].tagName)) return true;
        }
        return false;
    }

    function hasActiveSpinner() {
        var spinners = deepQueryAll('oj-progress-circle, oj-c-progress-circle, .oj-busy');
        for (var i = 0; i < spinners.length; i++) {
            if (isVisible(spinners[i])) return true;
        }
        return false;
    }

    function findShoppingListsSearchInput() {
        var inputs = deepQueryAll('input');
        var best = null;
        var bestScore = -1;
        for (var i = 0; i < inputs.length; i++) {
            var inp = inputs[i];
            if (!isVisible(inp) || isDisabled(inp)) continue;
            if (/^(checkbox|radio|hidden|file|submit|button)$/i.test(inp.type || '')) continue;
            var labels = getFieldLabels(inp).join(' ');
            var score = 0;
            if (/nach einkaufslisten suchen/i.test(labels)) score += 100;
            else if (/einkaufslist/i.test(labels)) score += 60;
            else if (/suchen|search/i.test(labels)) score += 30;
            if (isSearchInput(inp)) score += 20;
            var rect = inp.getBoundingClientRect();
            if (rect.top > 80 && rect.top < 360) score += 15;
            if (score > bestScore) {
                bestScore = score;
                best = inp;
            }
        }
        return bestScore >= 20 ? best : null;
    }

    function readElementCountText() {
        var txt = fastPageText();
        var m = txt.match(/\b(\d+)\s+Elemente?\b/i);
        return m ? parseInt(m[1], 10) : null;
    }

    function findShoppingListCards() {
        var searchInp = findShoppingListsSearchInput();
        var minY = searchInp ? searchInp.getBoundingClientRect().bottom + 10 : 140;
        var maxY = window.innerHeight - 55;
        var candidates = [];

        var semantic = deepQueryAll('oj-c-action-card, oj-action-card, oj-sp-card, [role="listitem"], [role="option"], [role="gridcell"], [role="button"], .oj-listview-item, a');
        for (var i = 0; i < semantic.length; i++) {
            var el = semantic[i];
            if (!isVisible(el)) continue;
            var r = el.getBoundingClientRect();
            if (r.top < minY || r.bottom > maxY + 300) continue;
            if (r.width < 120 || r.width > 560 || r.height < 44 || r.height > 240) continue;
            var t = textOf(el);
            if (!t || t.length < 3 || t.length > 260) continue;
            if (/^(Einkaufsliste erstellen|\d+\s+Elemente?)$/i.test(t)) continue;
            candidates.push({ el: el, text: t, rect: r });
        }

        if (!candidates.length) {
            var allEls = deepQueryAll('div, li, article, section');
            for (var j = 0; j < allEls.length; j++) {
                var box = allEls[j];
                if (!isVisible(box)) continue;
                var br = box.getBoundingClientRect();
                if (br.top < minY || br.width < 140 || br.width > 480 || br.height < 50 || br.height > 200) continue;
                var bt = textOf(box);
                if (!bt || bt.length < 4 || bt.length > 220) continue;
                if (!/(Persönliche|Öffentliche|Personal|Public)/i.test(bt)) continue;
                candidates.push({ el: box, text: bt, rect: br });
            }
        }

        var filtered = [];
        for (var k = 0; k < candidates.length; k++) {
            var cur = candidates[k];
            var hasSmallerDuplicate = false;
            for (var m = 0; m < candidates.length; m++) {
                if (k === m) continue;
                var other = candidates[m];
                if (cur.el.contains(other.el) && other.text === cur.text) {
                    hasSmallerDuplicate = true;
                    break;
                }
            }
            if (!hasSmallerDuplicate) filtered.push(cur);
        }

        filtered.sort(function (a, b) {
            if (Math.abs(a.rect.top - b.rect.top) > 20) return a.rect.top - b.rect.top;
            return a.rect.left - b.rect.left;
        });

        var deduped = [];
        for (var d = 0; d < filtered.length; d++) {
            var item = filtered[d];
            var overlap = false;
            for (var p = 0; p < deduped.length; p++) {
                var prev = deduped[p];
                if (Math.abs(item.rect.left - prev.rect.left) < 12 && Math.abs(item.rect.top - prev.rect.top) < 12) {
                    overlap = true;
                    break;
                }
            }
            if (!overlap) deduped.push(item);
        }

        return deduped;
    }

    function cardMatchesQuery(cardText, query) {
        var hay = String(cardText || '').toLowerCase();
        var tokens = normSpace(query).toLowerCase().split(/\s+/).filter(Boolean);
        if (!tokens.length) return true;
        for (var i = 0; i < tokens.length; i++) {
            if (hay.indexOf(tokens[i]) === -1) return false;
        }
        return true;
    }

    function pickCardClickTarget(cardEl) {
        if (!cardEl) return null;
        var deepAction = deepQueryAll('oj-c-action-card, oj-action-card, oj-sp-card, a, button, [role="button"], [tabindex="0"]', cardEl);
        for (var i = 0; i < deepAction.length; i++) {
            if (isVisible(deepAction[i]) && !isDisabled(deepAction[i])) return deepAction[i];
        }
        var rect = cardEl.getBoundingClientRect();
        var atPoint = deepElementAtPoint(rect.left + Math.min(48, rect.width / 2), rect.top + Math.min(30, rect.height / 2));
        if (atPoint && !isInsideHud(atPoint)) return atPoint;
        return cardEl;
    }

    function findCartTab() {
        var candidates = deepQueryAll('a, button, [role="tab"], [role="button"], li, div, span');
        var best = null;
        var bestScore = -1;
        var minTop = window.innerHeight - 110;
        for (var i = 0; i < candidates.length; i++) {
            var el = candidates[i];
            if (!isVisible(el)) continue;
            var r = el.getBoundingClientRect();
            if (r.top < minTop || r.height > 80 || r.width > 300) continue;
            var t = textOf(el);
            if (!/warenkorb|cart/i.test(t)) continue;
            if (/selfservice|anforderungen/i.test(t)) continue;
            var score = 0;
            if (/^warenkorb(\s*\d+)?$/i.test(t)) score += 100;
            else score += 40;
            if (el.getAttribute('role') === 'tab' || el.tagName === 'A' || el.tagName === 'BUTTON' || el.tagName === 'LI') score += 30;
            if (score > bestScore) {
                bestScore = score;
                best = el;
            }
        }
        return best;
    }

    function readCartBadgeCount() {
        var tab = findCartTab();
        if (!tab) return 0;
        var t = textOf(tab);
        var m = t.match(/(\d+)/);
        return m ? parseInt(m[1], 10) : 0;
    }

    function findAddToCartButton() {
        var buttons = deepQueryAll('button, [role="button"], oj-button, oj-c-button');
        var best = null;
        var bestScore = -1;
        var maxBottom = window.innerHeight - 55;

        for (var i = 0; i < buttons.length; i++) {
            var btn = buttons[i];
            if (!isVisible(btn) || isDisabled(btn)) continue;
            var r = btn.getBoundingClientRect();
            if (r.top < 200 || r.bottom > maxBottom) continue;

            var combined = buttonMeta(btn);
            var html = (btn.innerHTML || '') + ' ' + (btn.className || '') + (btn.shadowRoot ? ' ' + (btn.shadowRoot.innerHTML || '') : '');
            var inRow = !!closestAcrossShadow(btn, 'tr, [role="row"], .oj-table-body-row, .oj-listview-item, oj-list-item-layout');
            var hasCartHint = /warenkorb|add to cart|cart/i.test(combined) || /cart/i.test(html);

            if (/löschen|bearbeiten|kartenansicht|tabellenansicht|einkaufsliste/i.test(combined)) continue;

            var score = 0;
            if (inRow && hasCartHint) score += 120;
            else if (hasCartHint && r.top > 280) score += 90;
            else if (inRow && r.width <= 64 && r.height <= 48 && r.left > window.innerWidth * 0.65) score += 80;
            else if (hasCartHint) score += 50;

            if (btn.tagName === 'BUTTON') score += 10;

            if (score > bestScore) {
                bestScore = score;
                best = btn;
            }
        }
        return bestScore >= 50 ? resolveClickableButton(best) : null;
    }

    function findCartHeaderField(target) {
        var exactRe = target === 'beschreibung' ? /^beschreibung$/i : /^begr[üu]ndung$/i;
        var partialRe = target === 'beschreibung' ? /beschreibung|description/i : /begr[üu]ndung|justification/i;

        var fields = deepQueryAll('textarea, input');
        var visibleTextareas = [];
        var best = null;
        var bestScore = -1;

        for (var i = 0; i < fields.length; i++) {
            var el = fields[i];
            if (!isVisible(el) || isDisabled(el)) continue;
            if (el.tagName === 'INPUT' && /^(checkbox|radio|hidden|file|submit|button|number)$/i.test(el.type || '')) continue;
            if (isSearchInput(el)) continue;

            var r = el.getBoundingClientRect();
            if (r.top < 80 || r.top > 520) continue;
            if (el.tagName === 'TEXTAREA') visibleTextareas.push({ el: el, rect: r });

            var labels = getFieldLabels(el);
            var score = 0;
            for (var j = 0; j < labels.length; j++) {
                if (exactRe.test(labels[j])) {
                    score = Math.max(score, 120);
                } else if (partialRe.test(labels[j]) && !/suchen|positionen/i.test(labels[j])) {
                    score = Math.max(score, 80);
                }
            }
            if (el.tagName === 'TEXTAREA') score += 20;
            if (target === 'beschreibung' && r.left < window.innerWidth * 0.45) score += 10;
            if (target === 'begruendung' && r.left >= window.innerWidth * 0.35) score += 10;

            if (score > bestScore && score >= 80) {
                bestScore = score;
                best = el;
            }
        }

        if (best) return best;

        if (visibleTextareas.length >= 2) {
            visibleTextareas.sort(function (a, b) { return a.rect.left - b.rect.left; });
            return target === 'beschreibung' ? visibleTextareas[0].el : visibleTextareas[1].el;
        }
        return null;
    }

    function findByExactVisibleText(pattern, maxTop) {
        var matches = [];
        var visited = new Set();

        function walk(container) {
            if (!container || visited.has(container)) return;
            visited.add(container);
            var nodes = container.childNodes || [];
            for (var i = 0; i < nodes.length; i++) {
                var child = nodes[i];
                if (child.nodeType === 3) {
                    var t = normSpace(child.nodeValue);
                    if (t && pattern.test(t) && child.parentElement && isVisible(child.parentElement)) {
                        var r = child.parentElement.getBoundingClientRect();
                        if (!maxTop || r.top <= maxTop) {
                            matches.push({ el: child.parentElement, rect: r });
                        }
                    }
                } else if (child.nodeType === 1) {
                    if (child.id === HUD_ID || child.hidden) continue;
                    var tag = child.tagName;
                    if (tag === 'SCRIPT' || tag === 'STYLE' || tag === 'NOSCRIPT' || tag === 'TEMPLATE') continue;
                    if (child.shadowRoot) walk(child.shadowRoot);
                    if (tag === 'IFRAME') {
                        try {
                            if (child.contentDocument && child.contentDocument.body) walk(child.contentDocument.body);
                        } catch (e) {}
                    }
                    walk(child);
                }
            }
        }

        walk(document.body);
        return matches;
    }

    function findWeiterleitenButton() {
        var buttons = deepQueryAll('button, [role="button"], oj-button, oj-c-button, oj-sp-button, a, [tabindex]');
        var best = null;
        var bestScore = -1;

        for (var i = 0; i < buttons.length; i++) {
            var btn = buttons[i];
            if (!isVisible(btn) || isDisabled(btn)) continue;
            var meta = buttonMeta(btn);
            if (!/(weiterleiten|submit)/i.test(meta)) continue;
            if (/nicht weiterleiten|abbrechen|cancel/i.test(meta)) continue;
            var r = btn.getBoundingClientRect();
            var score = 60;
            if (/^weiterleiten$/i.test(textOf(btn))) score += 30;
            if (r.top < 260) score += 40;
            if (r.left > window.innerWidth * 0.5) score += 20;
            if (btn.tagName === 'BUTTON') score += 25;
            if (score > bestScore) {
                bestScore = score;
                best = btn;
            }
        }
        if (best) return resolveClickableButton(best);

        var textHits = findByExactVisibleText(/^(weiterleiten|submit)$/i, 280);
        if (textHits.length) {
            textHits.sort(function (a, b) {
                if (Math.abs(a.rect.top - b.rect.top) > 30) return a.rect.top - b.rect.top;
                return b.rect.left - a.rect.left;
            });
            for (var j = 0; j < textHits.length; j++) {
                var hit = textHits[j].el;
                var clickable = closestAcrossShadow(hit, 'button, [role="button"], a, oj-button, oj-c-button, oj-sp-button, [tabindex]') || hit;
                if (isVisible(clickable) && !isDisabled(clickable)) {
                    return resolveClickableButton(clickable);
                }
            }
        }

        return null;
    }

    function logTopRightDebug() {
        try {
            var all = deepQueryAll('button, [role="button"], oj-button, oj-c-button, oj-sp-button, a, span');
            var info = [];
            for (var i = 0; i < all.length; i++) {
                var el = all[i];
                if (!isVisible(el)) continue;
                var r = el.getBoundingClientRect();
                if (r.top > 240 || r.left < window.innerWidth * 0.6) continue;
                info.push({
                    tag: el.tagName,
                    text: textOf(el).slice(0, 40),
                    meta: buttonMeta(el).slice(0, 60),
                    disabled: isDisabled(el),
                    top: Math.round(r.top),
                    left: Math.round(r.left)
                });
            }
            console.warn('[Oracle Bestell Bot] Top-right elements:', info);
        } catch (e) {}
    }

    function findRequisitionNumber() {
        var txt = fastPageText();
        var m = txt.match(/Anforderung\s+([A-Z0-9-]{4,})/i);
        return m ? m[1] : '';
    }

    function detectCheckFundsError() {
        var banners = deepQueryAll('oj-message-banner, oj-messages, oj-message, [role="alert"], .oj-message-banner, .oj-message-body, .oj-message-detail, .oj-message-summary');
        for (var i = 0; i < banners.length; i++) {
            if (!isVisible(banners[i])) continue;
            var t = textOf(banners[i]);
            if (CHECK_FUNDS_RE.test(t)) return t;
        }
        var fullText = fastPageText();
        if (CHECK_FUNDS_RE.test(fullText)) {
            var idx = fullText.search(CHECK_FUNDS_RE);
            return normSpace(fullText.slice(Math.max(0, idx - 80), idx + 140));
        }
        return '';
    }

    function detectOtherErrorBanner() {
        var banners = deepQueryAll('oj-message-banner, oj-message, [role="alert"], .oj-message-error, .oj-message-banner-error');
        for (var i = 0; i < banners.length; i++) {
            var el = banners[i];
            if (!isVisible(el)) continue;
            var t = textOf(el);
            if (!t || t.length < 6) continue;
            if (CHECK_FUNDS_RE.test(t)) continue;
            if (SUCCESS_RE.test(t)) continue;
            if (/gelöscht oder storniert|hinzugefügt/i.test(t)) continue;
            var isErr = /POR-\d+|fehler|error|ungültig|erforderlich|müssen|cannot|failed/i.test(t)
                || /error/i.test(el.className || '')
                || el.getAttribute('severity') === 'error';
            if (isErr) return t;
        }
        return '';
    }

    function detectSubmissionSuccess() {
        if (!isShoppingCartPage()) return true;
        var fullText = fastPageText();
        if (SUCCESS_RE.test(fullText)) return true;
        if (EMPTY_CART_RE.test(fullText)) return true;
        var count = readElementCountText();
        if (count === 0) return true;
        return false;
    }

    async function waitFor(fn, timeoutMs, intervalMs) {
        var end = Date.now() + (timeoutMs || 15000);
        var step = intervalMs || 200;
        while (Date.now() < end) {
            if (abortMission) throw new Error('ABORTED');
            var res = fn();
            if (res) return res;
            await sleep(step);
        }
        return null;
    }

    async function waitForIdle(timeoutMs) {
        var end = Date.now() + (timeoutMs || 8000);
        while (Date.now() < end) {
            if (abortMission) throw new Error('ABORTED');
            if (!hasActiveSpinner()) return true;
            await sleep(200);
        }
        return false;
    }

    function setStatus(message, tone, stepText) {
        currentMessage = message || '';
        currentTone = tone || (busy ? 'active' : 'neutral');
        if (stepText !== undefined) currentStepText = stepText;
        updateHudStatusOnly();
    }

    function readInputsFromHud() {
        var panel = document.getElementById(HUD_ID);
        if (!panel) return loadForm();
        var prod = panel.querySelector('#orc-product');
        var beschr = panel.querySelector('#orc-beschreibung');
        var begr = panel.querySelector('#orc-begruendung');
        var form = {
            product: prod ? normSpace(prod.value) : '',
            beschreibung: beschr ? String(beschr.value || '').trim() : '',
            begruendung: begr ? String(begr.value || '').trim() : ''
        };
        saveForm(form);
        return form;
    }

    function ensureStyles() {
        if (document.getElementById(STYLE_ID)) return;
        var style = document.createElement('style');
        style.id = STYLE_ID;
        style.textContent = ''
            + '#' + HUD_ID + '{position:fixed;z-index:2147483646;bottom:64px;right:18px;width:min(386px,calc(100vw - 24px));color:#c9d1d9;font-family:"Segoe UI",Arial,sans-serif;border-radius:20px;overflow:hidden;'
            + 'background:radial-gradient(circle at top left,rgba(249,115,22,.16),transparent 38%),linear-gradient(180deg,rgba(21,27,35,.98),rgba(13,17,23,.98));border:1px solid #2d3642;box-shadow:0 24px 56px rgba(0,0,0,.55);user-select:none}'
            + '#' + HUD_ID + ' *{box-sizing:border-box}'
            + '#' + HUD_ID + '[data-tone="active"]{border-color:rgba(249,115,22,.65)}'
            + '#' + HUD_ID + '[data-tone="done"]{border-color:rgba(86,211,100,.6)}'
            + '#' + HUD_ID + '[data-tone="error"]{border-color:rgba(248,81,73,.72)}'
            + '#' + HUD_ID + ' button{font-family:inherit;cursor:pointer}'
            + '#' + HUD_ID + ' .head{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:13px 14px 11px;cursor:move;border-bottom:1px solid #242d39}'
            + '#' + HUD_ID + ' .eyebrow{color:#8b949e;font-size:10px;font-weight:800;letter-spacing:1.3px;text-transform:uppercase}'
            + '#' + HUD_ID + ' .title{color:#f0f6fc;font-size:17px;font-weight:900;letter-spacing:.3px}'
            + '#' + HUD_ID + ' .title span{color:#f97316}'
            + '#' + HUD_ID + ' .tools{display:flex;gap:6px}'
            + '#' + HUD_ID + ' .icon{min-width:34px;height:32px;border-radius:10px;border:1px solid rgba(255,255,255,.12);background:rgba(13,17,23,.75);color:#c9d1d9;font-weight:900;font-size:14px}'
            + '#' + HUD_ID + ' .icon:hover{background:rgba(255,255,255,.1)}'
            + '#' + HUD_ID + '.min .body{display:none}'
            + '#' + HUD_ID + ' .body{padding:13px 14px 12px;max-height:calc(100vh - 140px);overflow-y:auto;overflow-x:hidden;overscroll-behavior:contain}'
            + '#' + HUD_ID + ' .status-row{display:flex;align-items:center;justify-content:space-between;gap:8px}'
            + '#' + HUD_ID + ' .badge{display:inline-flex;min-height:24px;align-items:center;padding:3px 10px;border-radius:999px;border:1.5px solid rgba(249,115,22,.5);color:#fb923c;font-size:10px;font-weight:900;letter-spacing:1px}'
            + '#' + HUD_ID + '[data-tone="done"] .badge{border-color:rgba(86,211,100,.55);color:#56d364}'
            + '#' + HUD_ID + '[data-tone="error"] .badge{border-color:rgba(248,81,73,.6);color:#f85149}'
            + '#' + HUD_ID + ' .step-pill{color:#8b949e;font-size:11px;font-weight:800}'
            + '#' + HUD_ID + ' .status{margin:7px 0 10px;color:#d7dee8;font-size:13px;font-weight:700;line-height:1.4;user-select:text}'
            + '#' + HUD_ID + ' .lbl-row{display:flex;align-items:center;justify-content:space-between;gap:6px;margin:8px 0 4px}'
            + '#' + HUD_ID + ' label{display:block;color:#8b949e;font-size:10px;font-weight:800;letter-spacing:.6px;text-transform:uppercase;margin:0}'
            + '#' + HUD_ID + ' .mini-btn{border:1px solid rgba(249,115,22,.35);background:rgba(249,115,22,.12);color:#fdba74;border-radius:7px;padding:2px 7px;font-size:10px;font-weight:800}'
            + '#' + HUD_ID + ' .mini-btn:hover{background:rgba(249,115,22,.24)}'
            + '#' + HUD_ID + ' input,#' + HUD_ID + ' textarea{width:100%;border:1px solid #303946;border-radius:11px;background:#0d1117;color:#f0f6fc;padding:8px 11px;font:700 13px "Segoe UI",Arial,sans-serif;user-select:text}'
            + '#' + HUD_ID + ' input{height:36px}'
            + '#' + HUD_ID + ' textarea{min-height:54px;resize:vertical;line-height:1.35}'
            + '#' + HUD_ID + ' input:focus,#' + HUD_ID + ' textarea:focus{outline:none;border-color:#f97316;box-shadow:0 0 0 3px rgba(249,115,22,.18)}'
            + '#' + HUD_ID + ' button.act,#' + HUD_ID + ' button.ghost,#' + HUD_ID + ' button.stop{width:100%;min-height:38px;border-radius:11px;padding:9px 12px;font-size:13px;font-weight:900;margin-top:9px}'
            + '#' + HUD_ID + ' button.act{border:none;background:#f97316;color:#140900}'
            + '#' + HUD_ID + ' button.act:hover{background:#fb923c}'
            + '#' + HUD_ID + ' button.act:disabled{opacity:.5;cursor:not-allowed}'
            + '#' + HUD_ID + ' button.ghost{border:1px solid rgba(255,255,255,.12);background:rgba(13,17,23,.82);color:#d7dee8}'
            + '#' + HUD_ID + ' button.ghost:hover{background:rgba(255,255,255,.08)}'
            + '#' + HUD_ID + ' button.stop{border:1px solid rgba(248,81,73,.55);background:rgba(248,81,73,.14);color:#fca5a5}'
            + '#' + HUD_ID + ' button.stop:hover{background:rgba(248,81,73,.25)}'
            + '#' + HUD_ID + ' .last{border:1px solid rgba(249,115,22,.28);border-radius:13px;padding:9px 11px;margin-top:10px;background:rgba(249,115,22,.07);font-size:12px;line-height:1.4}'
            + '#' + HUD_ID + ' .last em{display:block;color:#8b949e;font-style:normal;font-size:10px;font-weight:800;letter-spacing:1px;margin-bottom:2px}'
            + '#' + HUD_ID + ' .last b{color:#f0f6fc}'
            + '#' + HUD_ID + ' .foot{display:flex;justify-content:space-between;gap:10px;margin-top:11px;padding-top:9px;border-top:1px solid rgba(255,255,255,.07);color:#8b949e;font-size:11px;font-weight:800}'
            + '#' + HUD_ID + ' .credit{text-align:right;margin-top:3px;color:#6e7681;font-size:10px;font-weight:600}'
            + '@media print{#' + HUD_ID + '{display:none !important}}';
        document.documentElement.appendChild(style);
    }

    function applySavedPosition(panel) {
        var pos = loadJson(POS_KEY, null);
        if (!pos || typeof pos.left !== 'number' || typeof pos.top !== 'number') return;
        var maxLeft = Math.max(8, window.innerWidth - 120);
        var maxTop = Math.max(8, window.innerHeight - 80);
        var left = Math.min(Math.max(8, pos.left), maxLeft);
        var top = Math.min(Math.max(8, pos.top), maxTop);
        panel.style.left = left + 'px';
        panel.style.top = top + 'px';
        panel.style.right = 'auto';
        panel.style.bottom = 'auto';
    }

    function mountHud() {
        if (!isRequisitionsPage()) {
            var old = document.getElementById(HUD_ID);
            if (old) old.remove();
            return;
        }
        ensureStyles();
        if (document.getElementById(HUD_ID)) {
            updateHudStatusOnly();
            return;
        }

        var form = loadForm();
        var minimized = gmGet(MIN_KEY, '0') === '1';

        var panel = document.createElement('section');
        panel.id = HUD_ID;
        if (minimized) panel.classList.add('min');
        panel.innerHTML = ''
            + '<div class="head">'
            +   '<div>'
            +     '<div class="eyebrow" id="orc-page">ORACLE · ' + hudEscape(pageLabel()) + '</div>'
            +     '<div class="title">ORACLE <span>BESTELL</span> BOT v' + BOT_VERSION + '</div>'
            +   '</div>'
            +   '<div class="tools">'
            +     '<button type="button" class="icon" id="orc-min">' + (minimized ? '+' : '–') + '</button>'
            +   '</div>'
            + '</div>'
            + '<div class="body">'
            +   '<div class="status-row">'
            +     '<div class="badge" id="orc-badge">BEREIT</div>'
            +     '<div class="step-pill" id="orc-step"></div>'
            +   '</div>'
            +   '<div class="status" id="orc-status"></div>'
            +   '<div class="lbl-row"><label for="orc-product">Einkaufsliste</label></div>'
            +   '<input id="orc-product" type="text" placeholder="z.B. N109060" value="' + hudEscape(form.product) + '">'
            +   '<div class="lbl-row"><label for="orc-beschreibung">Beschreibung (links)</label></div>'
            +   '<textarea id="orc-beschreibung" placeholder="z.B. Oil für WH01">' + hudEscape(form.beschreibung) + '</textarea>'
            +   '<div class="lbl-row">'
            +     '<label for="orc-begruendung">Begründung (rechts)</label>'
            +     '<button type="button" class="mini-btn" id="orc-copy-beschr">= Beschr.</button>'
            +   '</div>'
            +   '<textarea id="orc-begruendung" placeholder="z.B. Oil für WH01">' + hudEscape(form.begruendung) + '</textarea>'
            +   '<button type="button" class="act" id="orc-start">Bestellung starten</button>'
            +   '<button type="button" class="ghost" id="orc-cart-only" style="display:none">Warenkorb ausfüllen &amp; Weiterleiten</button>'
            +   '<button type="button" class="stop" id="orc-stop" style="display:none">Stopp (ESC)</button>'
            +   '<div id="orc-last-wrap"></div>'
            +   '<div class="foot"><span id="orc-count">Bestellungen: ' + loadCount() + '</span><span>ESC Stop</span></div>'
            +   '<div class="credit">by Arasaka</div>'
            + '</div>';

        document.documentElement.appendChild(panel);
        applySavedPosition(panel);

        var drag = null;
        panel.addEventListener('pointerdown', function (event) {
            if (!event.target.closest('.head') || event.target.closest('button')) return;
            var rect = panel.getBoundingClientRect();
            drag = { dx: event.clientX - rect.left, dy: event.clientY - rect.top };
            panel.style.left = rect.left + 'px';
            panel.style.top = rect.top + 'px';
            panel.style.right = 'auto';
            panel.style.bottom = 'auto';
            function move(e) {
                if (!drag) return;
                var nextLeft = Math.min(Math.max(8, e.clientX - drag.dx), Math.max(8, window.innerWidth - 120));
                var nextTop = Math.min(Math.max(8, e.clientY - drag.dy), Math.max(8, window.innerHeight - 60));
                panel.style.left = nextLeft + 'px';
                panel.style.top = nextTop + 'px';
            }
            function up() {
                if (drag) {
                    var r = panel.getBoundingClientRect();
                    saveJson(POS_KEY, { left: Math.round(r.left), top: Math.round(r.top) });
                }
                drag = null;
                document.removeEventListener('pointermove', move);
            }
            document.addEventListener('pointermove', move);
            document.addEventListener('pointerup', up, { once: true });
        });

        panel.querySelector('#orc-min').addEventListener('click', function () {
            panel.classList.toggle('min');
            var isMin = panel.classList.contains('min');
            this.textContent = isMin ? '+' : '–';
            gmSet(MIN_KEY, isMin ? '1' : '0');
        });

        ['#orc-product', '#orc-beschreibung', '#orc-begruendung'].forEach(function (sel) {
            var field = panel.querySelector(sel);
            if (!field) return;
            field.addEventListener('input', function () {
                readInputsFromHud();
            });
        });

        panel.querySelector('#orc-product').addEventListener('keydown', function (event) {
            if (event.key === 'Enter' && !busy) {
                event.preventDefault();
                startFullOrder();
            }
        });

        panel.querySelector('#orc-copy-beschr').addEventListener('click', function () {
            var b = panel.querySelector('#orc-beschreibung');
            var g = panel.querySelector('#orc-begruendung');
            if (b && g) {
                g.value = b.value;
                readInputsFromHud();
            }
        });

        panel.querySelector('#orc-start').addEventListener('click', function () {
            startFullOrder();
        });

        panel.querySelector('#orc-cart-only').addEventListener('click', function () {
            startCartOnlyOrder();
        });

        panel.querySelector('#orc-stop').addEventListener('click', function () {
            stopBot('Abgebrochen.');
        });

        updateHudStatusOnly();
    }

    function updateHudStatusOnly() {
        var panel = document.getElementById(HUD_ID);
        if (!panel) return;
        var toneKey = currentTone === 'error' ? 'error' : currentTone === 'done' ? 'done' : busy ? 'active' : 'neutral';
        var badgeText = toneKey === 'error' ? 'FEHLER' : toneKey === 'done' ? 'OK' : toneKey === 'active' ? 'LÄUFT' : 'BEREIT';
        panel.setAttribute('data-tone', toneKey);

        var pageEl = panel.querySelector('#orc-page');
        if (pageEl) pageEl.textContent = 'ORACLE · ' + pageLabel();

        var badgeEl = panel.querySelector('#orc-badge');
        if (badgeEl) badgeEl.textContent = badgeText;

        var stepEl = panel.querySelector('#orc-step');
        if (stepEl) stepEl.textContent = currentStepText || '';

        var statusEl = panel.querySelector('#orc-status');
        if (statusEl) statusEl.textContent = currentMessage || '';

        var startBtn = panel.querySelector('#orc-start');
        var cartBtn = panel.querySelector('#orc-cart-only');
        var stopBtn = panel.querySelector('#orc-stop');
        if (startBtn) startBtn.disabled = busy;
        if (cartBtn) {
            cartBtn.style.display = !busy && isShoppingCartPage() ? 'block' : 'none';
            cartBtn.disabled = busy;
        }
        if (stopBtn) stopBtn.style.display = busy ? 'block' : 'none';

        var countEl = panel.querySelector('#orc-count');
        if (countEl) countEl.textContent = 'Bestellungen: ' + loadCount();

        var lastWrap = panel.querySelector('#orc-last-wrap');
        if (lastWrap) {
            var last = loadLast();
            if (last && (last.product || last.reqNr)) {
                lastWrap.innerHTML = '<div class="last"><em>ZULETZT BESTELLT</em>'
                    + '<div><b>' + hudEscape(last.product || 'Warenkorb') + '</b>'
                    + (last.reqNr ? ' · ' + hudEscape(last.reqNr) : '') + '</div>'
                    + (last.beschreibung ? '<div>' + hudEscape(last.beschreibung) + '</div>' : '')
                    + '</div>';
            } else {
                lastWrap.innerHTML = '';
            }
        }
    }

    function stopBot(reason) {
        abortMission = true;
        busy = false;
        clearRunState();
        setStatus(reason || 'Gestoppt.', 'neutral', '');
    }

    function findLiveMatchingCard(query) {
        var cards = findShoppingListCards();
        for (var i = 0; i < cards.length; i++) {
            if (cardMatchesQuery(cards[i].text, query)) return cards[i];
        }
        return null;
    }

    async function stepSearchAndSelect(run) {
        setStatus('Warte auf Einkaufslisten...', 'active', 'Schritt 2/8');
        await waitForIdle(15000);

        var searchInput = await waitFor(findShoppingListsSearchInput, 25000, 250);
        if (!searchInput) throw new Error('Suchfeld "Nach Einkaufslisten suchen" nicht gefunden.');

        await waitFor(function () {
            return !hasActiveSpinner() && (findShoppingListCards().length > 0 || readElementCountText() !== null);
        }, 20000, 250);
        await sleep(450);

        setStatus('Suche Einkaufsliste "' + run.product + '"...', 'active', 'Schritt 2/8');
        var beforeCount = readElementCountText();
        var beforeCards = findShoppingListCards();
        var beforeFirstText = beforeCards.length ? beforeCards[0].text : '';

        searchInput = findShoppingListsSearchInput() || searchInput;
        setFieldValue(searchInput, '');
        await sleep(180);
        setFieldValue(searchInput, run.product);
        await sleep(260);
        pressEnter(searchInput);

        setStatus('Warte auf Suchergebnis...', 'active', 'Schritt 3/8');
        await sleep(600);

        var searchStartedAt = Date.now();
        var fallbackTriggered = false;
        var matchedCard = await waitFor(function () {
            if (hasActiveSpinner()) return null;
            var countNow = readElementCountText();
            var cards = findShoppingListCards();
            var matches = cards.filter(function (c) { return cardMatchesQuery(c.text, run.product); });

            if (countNow === 0 && Date.now() - searchStartedAt > 1500) {
                return { empty: true };
            }

            if (matches.length) {
                var listChanged = (beforeCount !== null && countNow !== null && countNow !== beforeCount)
                    || cards.length !== beforeCards.length
                    || (cards.length > 0 && cards[0].text !== beforeFirstText);
                if (listChanged || matches.length === cards.length || Date.now() - searchStartedAt > 2500) {
                    return matches[0];
                }
            }

            if (!fallbackTriggered && Date.now() - searchStartedAt > 1800) {
                fallbackTriggered = true;
                var liveSearch = findShoppingListsSearchInput() || searchInput;
                triggerOjSearchAction(liveSearch, run.product);
                pressEnter(liveSearch);
            }
            return null;
        }, 25000, 300);

        if (!matchedCard) {
            matchedCard = findLiveMatchingCard(run.product);
        }

        if (!matchedCard || matchedCard.empty) {
            throw new Error('Keine Einkaufsliste für "' + run.product + '" gefunden.');
        }

        await sleep(500);
        await waitForIdle(10000);

        var liveCard = findLiveMatchingCard(run.product) || matchedCard;
        setStatus('Öffne "' + liveCard.text.slice(0, 48) + '"...', 'active', 'Schritt 3/8');
        run.phase = 'add_to_cart';
        saveRunState(run);

        var firstTarget = pickCardClickTarget(liveCard.el);
        try {
            console.info('[Oracle Bestell Bot] Opening card:', liveCard.el.tagName, '->', firstTarget && firstTarget.tagName);
        } catch (e) {}
        fireClick(firstTarget);

        var opened = await waitFor(isShoppingListDetailsPage, 3500, 200);
        if (!opened) {
            var retryCard = findLiveMatchingCard(run.product) || liveCard;
            var rect = retryCard.el.getBoundingClientRect();
            var hitEl = deepElementAtPoint(rect.left + rect.width / 2, rect.top + rect.height / 2);
            if (hitEl && !isInsideHud(hitEl)) {
                fireClick(hitEl);
            }
            triggerOjAction(retryCard.el);
            opened = await waitFor(isShoppingListDetailsPage, 4000, 200);
        }
        if (!opened) {
            var retryCard2 = findLiveMatchingCard(run.product) || liveCard;
            var focusTarget = pickCardClickTarget(retryCard2.el) || retryCard2.el;
            fireClick(retryCard2.el);
            pressEnter(focusTarget);
            opened = await waitFor(isShoppingListDetailsPage, 10000, 250);
        }
        if (!opened) throw new Error('Einkaufslistendetails wurden nicht geöffnet.');
    }

    async function stepAddToCart(run) {
        setStatus('Warte auf Einkaufslistendetails...', 'active', 'Schritt 4/8');
        await waitForIdle(15000);

        var addBtn = await waitFor(function () {
            if (hasActiveSpinner()) return null;
            return findAddToCartButton();
        }, 25000, 300);
        if (!addBtn) throw new Error('"In Warenkorb"-Button nicht gefunden.');

        await sleep(500);

        addBtn = findAddToCartButton() || addBtn;
        var prevCartCount = readCartBadgeCount();
        setStatus('Lege Artikel in den Warenkorb...', 'active', 'Schritt 4/8');
        fireClick(addBtn);

        await waitFor(function () {
            if (readCartBadgeCount() > prevCartCount) return true;
            var txt = fastPageText();
            if (/dem warenkorb hinzugefügt|in den warenkorb gelegt|added to cart/i.test(txt)) return true;
            return false;
        }, 15000, 300);

        await waitForIdle(8000);
        await sleep(650);

        setStatus('Öffne Warenkorb...', 'active', 'Schritt 5/8');
        run.phase = 'cart_fill_submit';
        saveRunState(run);

        var cartTab = await waitFor(findCartTab, 10000, 250);
        if (cartTab) {
            fireClick(cartTab);
            var reachedCart = await waitFor(isShoppingCartPage, 8000, 250);
            if (!reachedCart) {
                location.assign(location.origin + SHOPPING_CART_PATH);
                return;
            }
        } else {
            location.assign(location.origin + SHOPPING_CART_PATH);
            return;
        }
    }

    async function fillCartHeaderFields(run, onlyIfEmpty) {
        var needBeschr = !!run.beschreibung;
        var needBegr = !!run.begruendung;
        if (!needBeschr && !needBegr) return;

        var beschrEl = null;
        var begrEl = null;

        await waitFor(function () {
            if (hasActiveSpinner()) return false;
            if (needBeschr && !beschrEl) beschrEl = findCartHeaderField('beschreibung');
            if (needBegr && !begrEl) begrEl = findCartHeaderField('begruendung');
            return (!needBeschr || beschrEl) && (!needBegr || begrEl);
        }, 25000, 300);

        await sleep(450);

        if (needBeschr) {
            beschrEl = findCartHeaderField('beschreibung') || beschrEl;
            if (!beschrEl) throw new Error('Feld "Beschreibung" im Warenkorb nicht gefunden.');
            if (!onlyIfEmpty || !normSpace(beschrEl.value)) {
                setFieldValue(beschrEl, run.beschreibung);
                await sleep(180);
                blurField(beschrEl);
                await sleep(220);
            }
        }

        if (needBegr) {
            begrEl = findCartHeaderField('begruendung') || begrEl;
            if (!begrEl) throw new Error('Feld "Begründung" im Warenkorb nicht gefunden.');
            if (!onlyIfEmpty || !normSpace(begrEl.value)) {
                setFieldValue(begrEl, run.begruendung);
                await sleep(180);
                blurField(begrEl);
                await sleep(220);
            }
        }

        await waitForIdle(4000);
        await sleep(800);
    }

    async function stepSubmitAndWatch(run) {
        setStatus('Suche Weiterleiten-Button...', 'active', run.reloadCount > 0 ? 'Schritt 8/8' : 'Schritt 7/8');
        await waitForIdle(2500);

        var submitBtn = await waitFor(findWeiterleitenButton, 25000, 300);
        if (!submitBtn) {
            logTopRightDebug();
            throw new Error('Button "Weiterleiten" nicht gefunden.');
        }

        await sleep(300);
        submitBtn = findWeiterleitenButton() || submitBtn;

        var reqNr = findRequisitionNumber();
        if (reqNr) {
            run.reqNr = reqNr;
            saveRunState(run);
        }

        setStatus('Klicke Weiterleiten...', 'active', run.reloadCount > 0 ? 'Schritt 8/8' : 'Schritt 7/8');
        fireClick(submitBtn);
        setStatus('Prüfe Weiterleitung...', 'active', 'Schritt 8/8');

        var fallbackClickDone = false;
        var startWait = Date.now();
        var outcome = await waitFor(function () {
            var checkFundsErr = detectCheckFundsError();
            if (checkFundsErr) return { type: 'checkFunds', detail: checkFundsErr };

            if (Date.now() - startWait > 1000 && detectSubmissionSuccess()) {
                return { type: 'success' };
            }

            if (Date.now() - startWait > 1500) {
                var otherErr = detectOtherErrorBanner();
                if (otherErr) return { type: 'error', detail: otherErr };
            }

            if (!fallbackClickDone && Date.now() - startWait > 2500 && !hasActiveSpinner() && isShoppingCartPage()) {
                var stillBtn = findWeiterleitenButton();
                if (stillBtn && !isDisabled(stillBtn)) {
                    fallbackClickDone = true;
                    triggerOjAction(stillBtn);
                    fireClick(stillBtn);
                }
            }
            return null;
        }, 30000, 300);

        if (!outcome) {
            if (detectSubmissionSuccess()) {
                outcome = { type: 'success' };
            } else {
                throw new Error('Keine eindeutige Rückmeldung nach Weiterleiten erhalten.');
            }
        }

        if (outcome.type === 'checkFunds') {
            if ((run.reloadCount || 0) < 1) {
                run.reloadCount = (run.reloadCount || 0) + 1;
                run.phase = 'post_reload_submit';
                saveRunState(run);
                setStatus('POR-2011254 erkannt – lade Seite 1× neu & leite weiter...', 'active', 'Schritt 8/8');
                await sleep(450);
                location.reload();
                return 'reloading';
            }
            throw new Error('POR-2011254 weiterhin vorhanden nach Reload: ' + outcome.detail);
        }

        if (outcome.type === 'error') {
            throw new Error(outcome.detail);
        }

        clearRunState();
        bumpCount();
        saveLast({
            product: run.product,
            beschreibung: run.beschreibung,
            begruendung: run.begruendung,
            reqNr: run.reqNr || '',
            at: Date.now()
        });
        busy = false;
        setStatus('Bestellung weitergeleitet!' + (run.reqNr ? ' (' + run.reqNr + ')' : ''), 'done', 'Fertig');
        return 'done';
    }

    async function executeRun(run) {
        if (busy) return;
        busy = true;
        abortMission = false;
        updateHudStatusOnly();

        try {
            if (run.phase === 'go_shopping_lists') {
                if (!isShoppingListsPage()) {
                    setStatus('Öffne Einkaufslisten...', 'active', 'Schritt 1/8');
                    run.phase = 'search_list';
                    saveRunState(run);
                    location.assign(location.origin + SHOPPING_LISTS_PATH);
                    return;
                }
                run.phase = 'search_list';
                saveRunState(run);
            }

            if (run.phase === 'search_list') {
                if (!isShoppingListsPage()) {
                    saveRunState(run);
                    location.assign(location.origin + SHOPPING_LISTS_PATH);
                    return;
                }
                await stepSearchAndSelect(run);
            }

            if (run.phase === 'add_to_cart') {
                await stepAddToCart(run);
                if (!isShoppingCartPage()) return;
            }

            if (run.phase === 'cart_fill_submit') {
                setStatus('Fülle Beschreibung & Begründung...', 'active', 'Schritt 6/8');
                await waitForIdle(10000);
                await fillCartHeaderFields(run, false);
                var res1 = await stepSubmitAndWatch(run);
                if (res1 === 'reloading' || res1 === 'done') return;
            }

            if (run.phase === 'post_reload_submit') {
                setStatus('Seite neu geladen – warte auf Warenkorb...', 'active', 'Schritt 8/8');
                await waitFor(function () {
                    return isShoppingCartPage() && !hasActiveSpinner() && !!findWeiterleitenButton();
                }, 30000, 300);
                await sleep(800);
                await fillCartHeaderFields(run, true);
                var res2 = await stepSubmitAndWatch(run);
                if (res2 === 'reloading' || res2 === 'done') return;
            }
        } catch (err) {
            busy = false;
            clearRunState();
            if (err && err.message === 'ABORTED') {
                setStatus('Abgebrochen.', 'neutral', '');
                return;
            }
            setStatus(String((err && err.message) || err || 'Unbekannter Fehler'), 'error', 'Fehler');
        }
    }

    function startFullOrder() {
        if (busy) return;
        var form = readInputsFromHud();
        if (!form.product) {
            setStatus('Bitte zuerst eine Einkaufsliste eingeben.', 'error', '');
            var inp = document.querySelector('#' + HUD_ID + ' #orc-product');
            if (inp) inp.focus();
            return;
        }
        var run = {
            phase: isShoppingListsPage() ? 'search_list' : 'go_shopping_lists',
            product: form.product,
            beschreibung: form.beschreibung,
            begruendung: form.begruendung,
            reloadCount: 0,
            reqNr: ''
        };
        saveRunState(run);
        executeRun(run);
    }

    function startCartOnlyOrder() {
        if (busy) return;
        var form = readInputsFromHud();
        var run = {
            phase: 'cart_fill_submit',
            product: form.product || 'Warenkorb',
            beschreibung: form.beschreibung,
            begruendung: form.begruendung,
            reloadCount: 0,
            reqNr: ''
        };
        saveRunState(run);
        executeRun(run);
    }

    function resumePendingRunIfNeeded() {
        if (busy) return;
        var run = loadRunState();
        if (!run) return;
        if (run.phase === 'search_list' && isShoppingListsPage()) {
            executeRun(run);
            return;
        }
        if (run.phase === 'add_to_cart' && isShoppingListDetailsPage()) {
            executeRun(run);
            return;
        }
        if ((run.phase === 'cart_fill_submit' || run.phase === 'post_reload_submit') && isShoppingCartPage()) {
            executeRun(run);
        }
    }

    function onRouteChange() {
        mountHud();
        resumePendingRunIfNeeded();
    }

    function hookHistory() {
        ['pushState', 'replaceState'].forEach(function (method) {
            var orig = history[method];
            if (typeof orig !== 'function') return;
            history[method] = function () {
                var ret = orig.apply(this, arguments);
                setTimeout(onRouteChange, 150);
                return ret;
            };
        });
        window.addEventListener('popstate', function () {
            setTimeout(onRouteChange, 150);
        });
    }

    document.addEventListener('keydown', function (event) {
        if (event.key === 'Escape' && busy) {
            stopBot('Per ESC gestoppt.');
        }
    });

    hookHistory();
    mountHud();
    setTimeout(resumePendingRunIfNeeded, 600);

    setInterval(function () {
        if (location.href !== lastUrl) {
            lastUrl = location.href;
            onRouteChange();
            return;
        }
        if (isRequisitionsPage() && !document.getElementById(HUD_ID)) {
            mountHud();
        }
    }, 800);
})();
