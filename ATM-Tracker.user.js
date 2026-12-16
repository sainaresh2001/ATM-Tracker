// ==UserScript==
// @name         ATM Tracker
// @namespace    http://tampermonkey.net/
// @version      3.4
// @description  ATM Tracker + TaskPulse - production tracking, AHT reminder, pause-aware task timer, Ops Consistency
// @author       Sai Naresh
// @match        https://console.harmony.a2z.com/*
// @match        https://atm.harmony.a2z.com/*
// @match        *://*/*
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_deleteValue
// @grant        unsafeWindow
// @grant        GM_notification
// @grant        GM_openInTab
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// ==/UserScript==

    // Shared bridge: lets TaskPulse use the ATM Tracker timer + Ops Consistency data
    var ATM_BRIDGE = {};

    // ===== STORAGE SHIM: Tampermonkey storage instead of localStorage =====
    // Shadows the global localStorage for this whole script, so every existing
    // localStorage.getItem / setItem / removeItem call uses GM storage unchanged.
    // Old data in the site's real localStorage is copied over the first time it is read.
    var localStorage = (function () {
        var PREFIX = 'actdb:';
        var real = window.localStorage;
        return {
            getItem: function (k) {
                var v = GM_getValue(PREFIX + k, null);
                var empty = (v === null || v === undefined || v === '' || v === '[]' || v === '{}');
                if (empty) {
                    try {
                        var old = real.getItem(k);
                        if (old !== null && old !== '' && old !== '[]' && old !== '{}') {
                            GM_setValue(PREFIX + k, old);
                            return old;
                        }
                    } catch (e) {}
                    return (v === undefined) ? null : v;
                }
                return v;
            },
            setItem: function (k, v) { GM_setValue(PREFIX + k, String(v)); },
            removeItem: function (k) {
                GM_deleteValue(PREFIX + k);
                try { real.removeItem(k); } catch (e) {}
            }
        };
    })();

(function () {
    'use strict';
    // ATM Tracker runs only on Harmony pages (the script also matches all sites for TaskPulse reminders)
    if (!/(^|\.)harmony\.a2z\.com$/i.test(location.hostname)) return;

    // ===== CSP-SAFE STYLING (Chrome + Firefox) =====
    // The page CSP blocks inline style="" and onclick="". Firefox even drops them while parsing,
    // so every HTML string is converted BEFORE it is inserted (actH):
    //   style="..."   -> a generated CSS class (rules added through the CSSOM, which CSP allows)
    //   onclick="..." -> data-actclick="..." (bound as a real listener by actFixInline)
    function actSplitRules(css) {
        css = css.replace(/\/\*[\s\S]*?\*\//g, '');
        var out = [], depth = 0, start = 0;
        for (var i = 0; i < css.length; i++) {
            var ch = css.charAt(i);
            if (ch === '{') depth++;
            else if (ch === '}') {
                depth--;
                if (depth === 0) { out.push(css.slice(start, i + 1).trim()); start = i + 1; }
            }
        }
        return out.filter(Boolean);
    }

    var _actSheet = null;
    function actInjectCSS(cssText) {
        // 1) CSSOM on an empty <style>: allowed by CSP, works in Chrome and Firefox
        try {
            var st = document.getElementById('act-style');
            if (!st) {
                st = document.createElement('style');
                st.id = 'act-style';
                (document.head || document.documentElement).appendChild(st);
            }
            var sh = st.sheet;
            while (sh.cssRules.length) sh.deleteRule(0);
            var n = 0;
            actSplitRules(cssText).forEach(function (r) {
                try { sh.insertRule(r, sh.cssRules.length); n++; } catch (e) {}
            });
            if (n > 0) return;
        } catch (e) {}
        // 2) Constructable stylesheet
        try {
            if (!_actSheet) _actSheet = new CSSStyleSheet();
            _actSheet.replaceSync(cssText);
            if (document.adoptedStyleSheets.indexOf(_actSheet) === -1) {
                document.adoptedStyleSheets = document.adoptedStyleSheets.concat([_actSheet]);
            }
            return;
        } catch (e) {}
        // 3) Plain <style> as the last resort
        var s = document.createElement('style');
        s.textContent = cssText;
        (document.head || document.documentElement).appendChild(s);
    }

    // Splits "a:b;c:d" into declarations (ignores ; inside quotes or parentheses)
    function actParseStyle(str) {
        var out = [], cur = '', depth = 0, q = '';
        for (var i = 0; i < str.length; i++) {
            var ch = str.charAt(i);
            if (q) { if (ch === q) q = ''; cur += ch; continue; }
            if (ch === '"' || ch === "'") { q = ch; cur += ch; continue; }
            if (ch === '(') depth++;
            if (ch === ')') depth--;
            if (ch === ';' && depth === 0) { out.push(cur); cur = ''; continue; }
            cur += ch;
        }
        if (cur.trim()) out.push(cur);
        return out;
    }

    // Generated classes for inline styles
    var _actDynMap = {}, _actDynN = 0, _actDynSheet = null;
    function actDynSheet() {
        if (_actDynSheet) return _actDynSheet;
        try {
            var st = document.createElement('style');
            st.id = 'act-dyn-style';
            (document.head || document.documentElement).appendChild(st);
            if (st.sheet) { _actDynSheet = st.sheet; return _actDynSheet; }
        } catch (e) {}
        try {
            var cs = new CSSStyleSheet();
            document.adoptedStyleSheets = document.adoptedStyleSheets.concat([cs]);
            _actDynSheet = cs;
        } catch (e) {}
        return _actDynSheet;
    }
    function actStyleClass(st) {
        if (_actDynMap[st]) return _actDynMap[st];
        if (/[{}]/.test(st) || _actDynN > 4000) return null;
        var sh = actDynSheet();
        if (!sh) return null;
        var cls = 'actdyn' + (++_actDynN);
        try {
            // three :not(#id) raise specificity so the class wins over normal stylesheet rules (like inline did)
            sh.insertRule(':not(#_a):not(#_b):not(#_c) .' + cls + '.' + cls + '{' + st + '}', sh.cssRules.length);
        } catch (e) { return null; }
        _actDynMap[st] = cls;
        return cls;
    }

    // Converts style="" / onclick="" inside an HTML string (call before innerHTML)
    function actH(html) {
        if (typeof html !== 'string' || (html.indexOf('style') === -1 && html.indexOf('onclick') === -1)) return html;
        return html.replace(/<([a-zA-Z][\w:-]*)((?:[^>"']|"[^"]*"|'[^']*')*)>/g, function (tag, name, attrs) {
            var changed = false, cls = '';
            var sm = attrs.match(/\sstyle\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
            if (sm) {
                var st = (sm[1] !== undefined ? sm[1] : sm[2]).trim();
                cls = actStyleClass(st);
                if (cls) { attrs = attrs.replace(sm[0], ''); changed = true; }
            }
            var om = attrs.match(/\sonclick\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
            if (om) {
                attrs = attrs.replace(om[0], ' data-actclick="' + (om[1] !== undefined ? om[1] : om[2]).replace(/"/g, '&quot;') + '"');
                changed = true;
            }
            if (!changed) return tag;
            if (cls) {
                var cm = attrs.match(/\sclass\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
                if (cm) attrs = attrs.replace(cm[0], ' class="' + (cm[1] !== undefined ? cm[1] : cm[2]) + ' ' + cls + '"');
                else attrs += ' class="' + cls + '"';
            }
            return '<' + name + attrs + '>';
        });
    }

    // style.cssText replacement: falls back to per-property setProperty if the browser blocks cssText
    function actCss(el, css) {
        el.__actDone = 1;
        try { el.style.cssText = css; } catch (e) {}
        if (el.style.length === 0) {
            actParseStyle(css).forEach(function (d) {
                var i = d.indexOf(':');
                if (i < 1) return;
                var prop = d.slice(0, i).trim(), val = d.slice(i + 1).trim(), pri = '';
                if (/!important\s*$/i.test(val)) { pri = 'important'; val = val.replace(/\s*!important\s*$/i, ''); }
                try { el.style.setProperty(prop, val, pri); } catch (e) {}
            });
        }
    }

    // Runs an onclick="..." string without eval (inline handlers are blocked by CSP)
    function actRunInline(src, ev, el) {
        var m = src.match(/writeText\('([^']*)'\)/);
        if (m) {
            navigator.clipboard.writeText(m[1]);
            el.textContent = '\u2705';
            setTimeout(function () { el.textContent = '\uD83D\uDCCB'; }, 1000);
            return;
        }
        src.split(';').forEach(function (stmt) {
            stmt = stmt.trim();
            if (!stmt) return;
            if (stmt === 'event.stopPropagation()') { ev.stopPropagation(); return; }
            var c = stmt.match(/^(?:window\.)?([A-Za-z_$][\w$]*)\((.*)\)$/);
            if (!c || typeof window[c[1]] !== 'function') return;
            var args = c[2].trim() ? c[2].split(',').map(function (a) {
                a = a.trim();
                var q = a.match(/^'(.*)'$/);
                return q ? q[1] : (isNaN(a) ? a : Number(a));
            }) : [];
            window[c[1]].apply(window, args);
        });
    }

    // Safety net for nodes that were not created through actH
    function actFixInline(node) {
        if (!node || node.nodeType !== 1) return;
        var list = [node].concat([].slice.call(node.querySelectorAll('[style],[onclick],[data-actclick]')));
        list.forEach(function (el) {
            var st = el.getAttribute('style');
            if (st && !el.__actDone) {
                el.__actDone = 1;
                var cls = actStyleClass(st.trim());
                if (cls) el.classList.add(cls);
            }
            var on = el.getAttribute('data-actclick') || el.getAttribute('onclick');
            if (on && !el.__actClick) {
                el.__actClick = 1;
                el.removeAttribute('data-actclick');
                el.removeAttribute('onclick');
                el.addEventListener('click', function (ev) { actRunInline(on, ev, el); });
            }
        });
    }
    new MutationObserver(function (muts) {
        muts.forEach(function (m) {
            if (m.target === document.body || (m.target.closest && m.target.closest('[id^="act-"]'))) {
                m.addedNodes.forEach(actFixInline);
            }
        });
    }).observe(document.documentElement, { childList: true, subtree: true });


    var VERSION = '3';
    var STORE = 'act_data_v10';
    var BACKUP = 'act_backup_v10';
    var ACTIVE = 'act_active_v10';
    var SETT = 'act_settings_v10';
    var UI_ID = 'act-root-v10';
    // AHT (Average Handle Time) Constants
    var AHT_CREATED = 3.4;
    var AHT_EDITED = 2.7;
    var AHT_AUDITED = 1.1;
    var AHT_TENTPOLE_AUDIT = 3.3;
    var AHT_ZERO_CP = 0.5;
    var AHT_DEPTH_ADDING = 6;
    var AHT_PREPUBLISH = 2.5;



    // ★ Local (IST) date key yyyy-mm-dd - toISOString() is UTC and gave the wrong day before 5:30 AM IST
    function actTodayKey() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
    // ★ ADD THESE LINES RIGHT BELOW:
    var NPT_STORAGE_KEY = 'atm_tracker_npt';
    var SHIFT_STORAGE_KEY = 'atm_tracker_shift';
    var currentProdMin = 0; // stores today's prod min for NPT calculation
    function getTodayNPT() {
        var today = actTodayKey();
        var nptData = JSON.parse(localStorage.getItem(NPT_STORAGE_KEY) || '{}');
        return parseFloat(nptData[today]) || 0;
    }

    function saveTodayNPT(value) {
        var today = actTodayKey();
        var nptData = JSON.parse(localStorage.getItem(NPT_STORAGE_KEY) || '{}');
        nptData[today] = parseFloat(value) || 0;
        localStorage.setItem(NPT_STORAGE_KEY, JSON.stringify(nptData));
    }

    function getNPTForDate(dateStr) {
        var nptData = JSON.parse(localStorage.getItem(NPT_STORAGE_KEY) || '{}');
        return parseFloat(nptData[dateStr]) || 0;
    }

    function saveNPTForDate(dateStr, value) {
        var nptData = JSON.parse(localStorage.getItem(NPT_STORAGE_KEY) || '{}');
        nptData[dateStr] = parseFloat(value) || 0;
        localStorage.setItem(NPT_STORAGE_KEY, JSON.stringify(nptData));
    }

    var NPT_COMMENT_KEY = 'atm_tracker_npt_comment';

    function getTodayNPTComment() {
        var today = actTodayKey();
        var comments = JSON.parse(localStorage.getItem(NPT_COMMENT_KEY) || '{}');
        return comments[today] || '';
    }

    function saveTodayNPTComment(comment) {
        var today = actTodayKey();
        var comments = JSON.parse(localStorage.getItem(NPT_COMMENT_KEY) || '{}');
        comments[today] = comment || '';
        localStorage.setItem(NPT_COMMENT_KEY, JSON.stringify(comments));
    }

    function getNPTCommentForDate(dateStr) {
        var comments = JSON.parse(localStorage.getItem(NPT_COMMENT_KEY) || '{}');
        return comments[dateStr] || '';
    }

    function saveNPTCommentForDate(dateStr, comment) {
        var comments = JSON.parse(localStorage.getItem(NPT_COMMENT_KEY) || '{}');
        comments[dateStr] = comment || '';
        localStorage.setItem(NPT_COMMENT_KEY, JSON.stringify(comments));
    }

    function getTodayShift() {
        var today = actTodayKey();
        var data = JSON.parse(localStorage.getItem(SHIFT_STORAGE_KEY) || '{}');
        return data[today] || 480;
    }

    function saveTodayShift(val) {
        var today = actTodayKey();
        var data = JSON.parse(localStorage.getItem(SHIFT_STORAGE_KEY) || '{}');
        data[today] = val;
        localStorage.setItem(SHIFT_STORAGE_KEY, JSON.stringify(data));
    }

    function getShiftForDate(dateStr) {
        var data = JSON.parse(localStorage.getItem(SHIFT_STORAGE_KEY) || '{}');
        return data[dateStr] || 480;
    }

    function saveShiftForDate(dateStr, val) {
        var data = JSON.parse(localStorage.getItem(SHIFT_STORAGE_KEY) || '{}');
        data[dateStr] = val;
        localStorage.setItem(SHIFT_STORAGE_KEY, JSON.stringify(data));
    }

    function openShiftInput() {
        var current = getTodayShift();
        var hrs = current / 60;
        var input = prompt(
            '\u23F0 Set today\'s work hours:\n\n' +
            '\u2022 Enter 8 for full shift (480 min)\n' +
            '\u2022 Enter 7 for permission leave (420 min)\n' +
            '\u2022 Or enter custom hours (e.g. 6.5)\n\n' +
            'Current: ' + hrs + ' hrs (' + current + ' min)',
            hrs
        );
        if (input === null) return;
        var hours = parseFloat(input);
        if (isNaN(hours) || hours < 1 || hours > 12) {
            toast('\u274C Invalid input. Enter hours between 1 and 12', 'err');
            return;
        }
        var mins = Math.round(hours * 60);
        saveTodayShift(mins);
        toast('\u2705 Shift set to ' + hours + ' hrs (' + mins + ' min)', 'ok');
        refresh();
    }
    window.openShiftInput = openShiftInput;

    function showTicketSev2SubWF() {
        var existing = document.getElementById('ticket-sev2-subwf-container');
        if (existing) existing.remove();

        var currentWF = (_manualWF || detectWF() || '').toLowerCase();

        if (currentWF.indexOf('ticket') === -1 || currentWF.indexOf('sev') === -1) {
            _ticketSev2SubWF = '';
            removeSev2ButtonRow();
            return;
        }

        injectSev2ButtonRow();
    }


    function onTicketSev2SubWFChange(val) {
        _ticketSev2SubWF = val;
    }


    window.showTicketSev2SubWF = showTicketSev2SubWF;


    function checkSev2Reminder() {
        var currentWF = (_manualWF || detectWF() || '').toLowerCase();
        if (currentWF.indexOf('ticket') === -1 ||
            currentWF.indexOf('sev') === -1) return;
        return;   // ★ Gen V Audits button is optional - no reminder

        // ★ Reminder toast after Get Task — select before Submit
        toast('\u26A0\uFE0F Please select Sub-WF ' +
            '(Gen V Audits / Creations / SS Recheck) ' +
            'before clicking Submit Task!', 'warn');

        // ★ Flash buttons red to grab attention
        var allBtns = document.querySelectorAll('.sev2-row-btn');
        allBtns.forEach(function (btn) {
            btn.style.borderColor = '#f44336';
            btn.style.color = '#f44336';
            btn.style.background = '#ffebee';
        });

        // Reset flash after 3 seconds
        setTimeout(function () {
            allBtns.forEach(function (btn) {
                if (_ticketSev2SubWF !== btn.getAttribute('data-subwf')) {
                    btn.style.borderColor = '#4CAF50';
                    btn.style.color = '#4CAF50';
                    btn.style.background = '#fff';
                }
            });
        }, 3000);
    }
    window.checkSev2Reminder = checkSev2Reminder;




   // --- Steady State Recheck Comments ---
    var SEV2_SS_COMMENTS = [
        'Required max depth met - cue point added',
        'Required min depth met - cue point added',
        'Required min depth not met - cue point added',
        'Required min depth not met - no action',
        'Required max depth not met - no action',
        'Required max depth met - no action',
        'Required max depth met - cue point removed',
        'Incorrectly assigned',
        'Tech issue'
    ];


    // ── Remove & restore textarea to original position ──
    function removeSev2ButtonRow() {
        var row = document.getElementById('sev2-subwf-button-row');
        if (row) {
            var ta = row.querySelector('textarea');
            if (ta && row.parentElement) {
                row.parentElement.insertBefore(ta, row);
            }
            row.remove();
        }
    }

    // ============================================================
    // TICKET MGMT SEV2 — SUB-WORKFLOW BUTTONS (BESIDE COMMENTS)
    // ============================================================

    function injectSev2ButtonRow() {
        removeSev2ButtonRow();

        // Find the comments textarea on the page
        var textareas = document.querySelectorAll('textarea');
        var commentsTA = null;
        for (var i = 0; i < textareas.length; i++) {
            if (textareas[i].offsetParent !== null) {
                commentsTA = textareas[i];
                break;
            }
        }
        if (!commentsTA) return;

        var taParent = commentsTA.parentElement;
        if (!taParent) return;

        // Wrapper: flex row — textarea on left, buttons on right
        var wrapper = document.createElement('div');
        wrapper.id = 'sev2-subwf-button-row';
        actCss(wrapper, 'display:flex;align-items:flex-start;gap:10px;' +
            'position:relative;');

        // Move textarea inside wrapper
        taParent.insertBefore(wrapper, commentsTA);
        wrapper.appendChild(commentsTA);

        // Right side container for heading + button row
        var rightPanel = document.createElement('div');
        rightPanel.id = 'sev2-btn-group';
        actCss(rightPanel, 'display:flex;flex-direction:column;gap:6px;' +
            'flex-shrink:0;align-items:flex-start;');

        // Heading — bold, prominent
        var heading = document.createElement('span');
        actCss(heading, 'font-size:10px;font-weight:bold;color:#232f3e;' +
            'white-space:nowrap;margin-bottom:2px;' +
            'font-family:Arial,sans-serif;');
        heading.textContent = 'Sub-WF';
        heading.style.display = 'none';
        rightPanel.appendChild(heading);

        // Button row: horizontal, side by side
        var btnRow = document.createElement('div');
        actCss(btnRow, 'display:flex;flex-direction:row;gap:6px;');


        // ===== TOGGLE SWITCHES (ON/OFF) =====
        var subWFs = ['Gen V Audits', 'Creations', 'SS Recheck'];
        var subWFValues = ['Audits', 'Creations', 'Steady State Recheck'];

        function setToggleOn(toggle) {
            toggle.dataset.active = 'true';
            toggle.style.background = '#5FCC4F';
            toggle.style.borderColor = '#5FCC4F';
            var knob = toggle.querySelector('.sev2-toggle-knob');
            knob.style.left = '28px';
            var lbl = toggle.querySelector('.sev2-toggle-label');
            lbl.textContent = 'ON';
            lbl.style.right = '';
            lbl.style.left = '5px';
        }

        function setToggleOff(toggle) {
            toggle.dataset.active = 'false';
            toggle.style.background = '#E63946';
            toggle.style.borderColor = '#E63946';
            var knob = toggle.querySelector('.sev2-toggle-knob');
            knob.style.left = '2px';
            var lbl = toggle.querySelector('.sev2-toggle-label');
            lbl.textContent = 'OFF';
            lbl.style.left = '';
            lbl.style.right = '4px';
        }

        // ★ Only one button: Gen V Audits (Creations / SS Recheck buttons removed)
        var gv = document.createElement('div');
        gv.className = 'sev2-toggle sev2-gv-btn';
        gv.dataset.subwf = 'Audits';
        gv.title = 'Turn ON for Gen V Audits (3.5 min per audited CP). Leave OFF for normal ticket work.';
        actCss(gv, 'display:inline-flex;align-items:center;gap:6px;padding:4px 10px 4px 6px;' +
            'border-radius:14px;border:1px solid #c5cae9;background:#f5f6ff;color:#3949ab;' +
            'font-size:10px;font-weight:700;font-family:Arial,sans-serif;cursor:pointer;user-select:none;' +
            'box-shadow:0 1px 3px rgba(0,0,0,.12);transition:all .2s ease;white-space:nowrap;');
        var dot = document.createElement('span');
        dot.className = 'sev2-gv-dot';
        actCss(dot, 'width:12px;height:12px;border-radius:50%;border:2px solid #9fa8da;background:#fff;' +
            'box-sizing:border-box;transition:all .2s ease;');
        var gvTxt = document.createElement('span');
        gvTxt.textContent = 'Gen V Audits';
        gv.appendChild(dot);
        gv.appendChild(gvTxt);
        btnRow.appendChild(gv);
        gv.addEventListener('click', function (e) {
            e.preventDefault(); e.stopPropagation();
            handleSev2BtnClick(_ticketSev2SubWF === 'Audits' ? '' : 'Audits');
        });
        rightPanel.appendChild(btnRow);
        wrapper.appendChild(rightPanel);

        // Restore previous selection
        if (_ticketSev2SubWF) {
            handleSev2BtnClick(_ticketSev2SubWF, true);
        }
    }



    function handleSev2BtnClick(name, silent) {
        _ticketSev2SubWF = name || '';
        document.querySelectorAll('.sev2-gv-btn').forEach(function (b) {
            var on = _ticketSev2SubWF === 'Audits';
            b.dataset.active = on ? 'true' : 'false';
            b.style.background = on ? 'linear-gradient(135deg,#43a047,#2e7d32)' : '#f5f6ff';
            b.style.borderColor = on ? '#2e7d32' : '#c5cae9';
            b.style.color = on ? '#fff' : '#3949ab';
            var d = b.querySelector('.sev2-gv-dot');
            if (d) { d.style.background = on ? '#fff' : '#fff'; d.style.borderColor = on ? '#fff' : '#9fa8da'; d.style.boxShadow = on ? 'inset 0 0 0 3px #2e7d32' : 'none'; }
        });
        var dd = document.getElementById('sev2-ss-dropdown'); if (dd) dd.remove();
    }

    // --- Show dropdown beside Steady State Recheck button ---
    function showSSRecheckDropdown() {
        var existingDD = document.getElementById('sev2-ss-dropdown');
        if (existingDD) existingDD.remove();

        // Create dropdown
        var dropdown = document.createElement('div');
        dropdown.id = 'sev2-ss-dropdown';
        actCss(dropdown, 'position:absolute;top:100%;right:0;margin-top:4px;' +
            'background:#fff;border:1px solid #ccc;border-radius:8px;' +
            'box-shadow:0 4px 12px rgba(0,0,0,0.15);' +
            'padding:6px 0;z-index:9999;min-width:320px;max-width:400px;');

        // Dropdown title
        var ddTitle = document.createElement('div');
        actCss(ddTitle, 'padding:4px 10px 6px;font-size:10px;font-weight:bold;' +
            'color:#666;border-bottom:1px solid #eee;margin-bottom:4px;');
        ddTitle.textContent = '\uD83D\uDCDD Comments (click to copy):';
        dropdown.appendChild(ddTitle);

        // Comment items
        SEV2_SS_COMMENTS.forEach(function (comment) {
            var item = document.createElement('div');
            actCss(item, 'display:flex;align-items:center;justify-content:space-between;' +
                'padding:5px 10px;cursor:pointer;transition:background 0.1s;');

            item.addEventListener('mouseenter', function () {
                item.style.background = '#f5f5f5';
            });
            item.addEventListener('mouseleave', function () {
                item.style.background = '#fff';
            });

            var text = document.createElement('span');
            actCss(text, 'font-size:10px;color:#333;flex:1;margin-right:8px;');
            text.textContent = comment;

            var copyIcon = document.createElement('span');
            actCss(copyIcon, 'font-size:12px;cursor:pointer;padding:2px 6px;');
            copyIcon.textContent = '\uD83D\uDCCB';
            copyIcon.title = 'Copy';

            item.addEventListener('click', function () {
                navigator.clipboard.writeText(comment).then(function () {
                    copyIcon.textContent = '\u2705';
                    setTimeout(function () {
                        copyIcon.textContent = '\uD83D\uDCCB';
                    }, 1200);
                });
            });

            item.appendChild(text);
            item.appendChild(copyIcon);
            dropdown.appendChild(item);
        });

        // Append dropdown to the button row
        var row = document.getElementById('sev2-subwf-button-row');
        if (row) {
            row.appendChild(dropdown);
        }
    }

    // --- Close dropdown on outside click ---
    function closeSS_DD_Outside(e) {
        var dropdown = document.getElementById('sev2-ss-dropdown');
        var row = document.getElementById('sev2-subwf-button-row');
        if (dropdown && row && !row.contains(e.target)) {
            dropdown.remove();
            document.removeEventListener('click', closeSS_DD_Outside);
        }
    }

    // ── Auto-watch: inject/remove based on workflow ──
    (function watchForSev2Workflow() {
        setInterval(function () {
            var currentWF = (_manualWF || detectWF() || '').toLowerCase();
            var isSev2 = currentWF.indexOf('ticket') !== -1 &&
                currentWF.indexOf('sev') !== -1;
            var rowExists = !!document.getElementById('sev2-subwf-button-row');

            if (isSev2 && !rowExists) {
                injectSev2ButtonRow();
            } else if (!isSev2 && rowExists) {
                removeSev2ButtonRow();
                clearSev2SubWF();
            }
        }, 2000);
    })();

    window.removeSev2ButtonRow = removeSev2ButtonRow;
    window.injectSev2ButtonRow = injectSev2ButtonRow;
    window.handleSev2BtnClick = handleSev2BtnClick;
    window.showSSRecheckDropdown = showSSRecheckDropdown;

    // ============================================================
    // ★ CREATION BACKFILL — "DEPTH ADDING" TOGGLE (beside the Comments box,
    //   same place / same idea as the Sev 2 sub-workflow toggles)
    //   OFF → normal AHT   : created x 3.4 + edited x 2.7 + audited x 1.1
    //   ON  → depth AHT    : 6 min (+ edited x 2.7 + audited x 1.1)
    //   A live "How it's calculated" box shows the maths and can be copied to Comments.
    // ============================================================

    function removeBackfillDepthRow() {
        var row = document.getElementById('bf-depth-row');
        if (row) {
            var ta = row.querySelector('textarea');
            if (ta && row.parentElement) {
                row.parentElement.insertBefore(ta, row);
            }
            row.remove();
        }
    }

    // Reads the CP counts + task status that are currently on the page
    function bfLiveRec() {
        return {
            workflow: 'Creation Backfill',
            cp_audited: readField('# of cue points audited'),
            cp_edited: readField('# of cue points edited'),
            cp_created: readField('# of cue points created'),
            task_status: readDrop('Select Task Status') || readDrop('Task Status') ||
                         readDrop('Select Team Status') || readDrop('Team Status') || '',
            depth_adding: _bfDepthOn ? 'yes' : 'no'
        };
    }

    function bfRefreshCalc() {
        var box = document.getElementById('bf-depth-calc-text');
        if (!box) return;
        var note = backfillCalcNote(bfLiveRec());
        box.textContent = note;
        box.setAttribute('data-note', note);
    }

    function bfApplyToggleLook() {
        var t = document.getElementById('bf-depth-toggle');
        if (!t) return;
        var knob = t.querySelector('.bf-knob');
        var lbl = t.querySelector('.bf-lbl');
        var on = _bfDepthOn;
        t.setAttribute('data-active', on ? 'true' : 'false');
        t.style.background = on ? 'linear-gradient(135deg,#43e97b,#00a651)' : 'linear-gradient(135deg,#ef5350,#c62828)';
        t.style.boxShadow = on ? '0 2px 8px rgba(0,166,81,0.45)' : '0 2px 8px rgba(198,40,40,0.35)';
        if (knob) knob.style.left = on ? '67px' : '3px';
        if (lbl) {
            lbl.textContent = on ? 'ON' : 'OFF';
            lbl.style.left = on ? '11px' : '';
            lbl.style.right = on ? '' : '11px';
        }
        bfRefreshCalc();
    }

    function bfSetDepth(on) {
        _bfDepthOn = !!on;
        bfApplyToggleLook();
    }

    function injectBackfillDepthRow() {
        removeBackfillDepthRow();

        // Find the comments textarea (same way the Sev 2 toggles do)
        var textareas = document.querySelectorAll('textarea');
        var commentsTA = null;
        for (var i = 0; i < textareas.length; i++) {
            if (textareas[i].offsetParent !== null) { commentsTA = textareas[i]; break; }
        }
        if (!commentsTA || !commentsTA.parentElement) return;

        var wrapper = document.createElement('div');
        wrapper.id = 'bf-depth-row';
        actCss(wrapper, 'display:flex;align-items:flex-start;gap:12px;position:relative;');
        commentsTA.parentElement.insertBefore(wrapper, commentsTA);
        wrapper.appendChild(commentsTA);

        // ── Card ──
        var card = document.createElement('div');
        card.id = 'bf-depth-panel';
        actCss(card, 'display:flex;flex-direction:column;gap:6px;flex-shrink:0;width:178px;' +
            'padding:8px 10px;background:linear-gradient(135deg,#fffaf3,#fff3e0);' +
            'border:1px solid #ffcc80;border-radius:12px;' +
            'box-shadow:0 2px 10px rgba(255,152,0,0.18);font-family:Arial,sans-serif;');

        // Header: title + "6 min" badge
        var head = document.createElement('div');
        actCss(head, 'display:flex;align-items:center;justify-content:space-between;gap:8px;');
        var title = document.createElement('span');
        actCss(title, 'font-size:11px;font-weight:bold;color:#232f3e;white-space:nowrap;');
        title.textContent = '\uD83D\uDD3D Depth Adding';
        var badge = document.createElement('span');
        actCss(badge, 'font-size:9px;font-weight:bold;color:#e65100;background:#ffe0b2;' +
            'padding:2px 8px;border-radius:10px;white-space:nowrap;');
        badge.textContent = '6 min AHT';
        head.appendChild(title);
        head.appendChild(badge);

        // Toggle pill
        var toggle = document.createElement('div');
        toggle.id = 'bf-depth-toggle';
        toggle.title = 'Depth Adding ON = depth AHT (6 min). OFF = normal creation / edit / audit AHT.';
        actCss(toggle, 'position:relative;width:90px;height:25px;border-radius:13px;cursor:pointer;' +
            'user-select:none;overflow:hidden;transition:all 0.25s ease;' +
            'background:linear-gradient(135deg,#ef5350,#c62828);' +
            'box-shadow:0 2px 8px rgba(198,40,40,0.35);');
        var lbl = document.createElement('span');
        lbl.className = 'bf-lbl';
        actCss(lbl, 'position:absolute;top:0;line-height:25px;right:11px;font-size:9px;' +
            'font-weight:bold;color:#fff;letter-spacing:1px;pointer-events:none;transition:all 0.25s ease;');
        lbl.textContent = 'OFF';
        var knob = document.createElement('div');
        knob.className = 'bf-knob';
        actCss(knob, 'position:absolute;top:3px;left:3px;width:19px;height:19px;border-radius:50%;' +
            'background:#fff;box-shadow:0 1px 4px rgba(0,0,0,0.35);transition:all 0.25s ease;');
        toggle.appendChild(lbl);
        toggle.appendChild(knob);
        toggle.addEventListener('click', function (e) {
            e.preventDefault();
            e.stopPropagation();
            bfSetDepth(!_bfDepthOn);
        });

        card.appendChild(head);
        card.appendChild(toggle);
        wrapper.appendChild(card);

        bfApplyToggleLook();   // restores ON/OFF look + fills the calculation text
    }

    // ── Auto-watch: show the toggle only on Creation Backfill ──
    (function watchForBackfillWorkflow() {
        setInterval(function () {
            var currentWF = (_manualWF || detectWF() || '').toLowerCase();
            var isBF = currentWF.indexOf('backfill') !== -1;
            var rowExists = !!document.getElementById('bf-depth-row');
            // ★ Depth Adding toggle removed from the Backfill page
            if (rowExists) {
                removeBackfillDepthRow();
                _bfDepthOn = false;
            }
        }, 1500);
    })();

    window.injectBackfillDepthRow = injectBackfillDepthRow;
    window.removeBackfillDepthRow = removeBackfillDepthRow;
    window.bfSetDepth = bfSetDepth;






    // Task statuses that get 0.5 min (Zero CP tasks)

    // Task statuses that get 0.5 min (Zero CP tasks)
    var ZERO_CP_STATUSES = [
        'Already Worked',
        'Sleep / Fireplace / Meditation Titles',
        'Songs / Trailer / Test Title',
        'VAM - Redrived',
        'Partner Title',
        'Video Playback Issues',
        'Redelivery Needed',
        'Tech Issues',
        'Search Suppressed',
        'JP 3P Titles',
        'Incorrect VCID',
        'Short Title',
        'No CPs Published Due to Restrictions',
        'Access Error',
        '3P Title',
        'Autovend Recheck',
        'Territory Issues',
        'File is Perfect'
    ];

    // Statuses with NO AHT (0 minutes) - applies to ALL workflows
    var NO_AHT_STATUSES = [
        'Incomplete Information',
        'Incorrectly Picked',
        'Incorrectly Assigned'
    ];

    // Workflow-specific 0.5 min statuses (for Tentpole & Audit workflows)
    var TENTPOLE_CREATION_HALF_STATUSES = [
        'Creation paused - video asset missing',
        'Creation paused - Tech issue',
        'Skip task due to content type',
        'Creation Pause - Waiting for TP'
    ];

    var TENTPOLE_AUDIT_HALF_STATUSES = [
        'Audits on Pause - Waiting for Third Party',
        'Audits on Pause - Tech Issue',
        'Exclude Midroll - JP'
    ];

    var STEADY_STATE_AUDIT_HALF_STATUSES = [
        'Missing Cue Points',
        'Media Central Issue',
        'Video Asset Missing',
        'Originals / Partner Title - Do Not Work',
        'Pending'
    ];

    var SUPER_AUDIT_HALF_STATUSES = [
        'Missing Cue Points',
        'Media Central Issue',
        'Video Asset Missing'
    ];


    // ============================================================
    // ★ CREATION - STEADY STATE RECHECK  (AHT is based on the Submission Window option)
    //   Depth group  : CP created 0/1 -> 6 min ; more than 1 -> CP created x 3.4
    //   0.5 group    : CP created 0/1 -> 0.5 min ; more than 1 -> normal CP calculation
    //   No-AHT group : 0 min
    // ============================================================
    var SSR_DEPTH_OPTIONS = [
        'Required Max Depth Met - Cue Point Added',
        'Required Min Depth Met - Cue Point Added',
        'Required Min Depth Not Met - Cue Point Added',
        'Required Min Depth Not Met - No Action',
        'Required Max Depth Not Met - No Action'
    ];
    var SSR_HALF_OPTIONS = [
        'Required Max Depth Met - No Action',
        'Required Max Depth Met - Cue Point Removed',
        'JP / Partner Titles',
        'VAM- Video asset missing',
        'JP titles - Waiting for TP',
        'Skip task due to content type',
        'Tech Issues'
    ];
    var SSR_NO_AHT_OPTIONS = [
        'Incorrectly Picked',
        'Incorrectly Assigned',
        'Incomplete Information'
    ];

    // lower-case + tidy spaces around "-" and "/" so "VAM- Video" == "VAM - Video"
    function ssrNorm(t) {
        return (t || '').toLowerCase().replace(/\s+/g, ' ').replace(/\s*-\s*/g, '-').replace(/\s*\/\s*/g, '/').trim();
    }
    function ssrInList(list, text) {
        var n = ssrNorm(text);
        if (!n) return false;
        for (var i = 0; i < list.length; i++) { if (ssrNorm(list[i]) === n) return true; }
        return false;
    }
    function isSSRrec(rec) {
        var wf = ((rec && rec.workflow) || '').toLowerCase();
        return wf.indexOf('steady state recheck') !== -1 && wf.indexOf('ticket') === -1;
    }
    // 'depth' | 'half' | 'none' | ''  (looks at the Submission Window value, then the comments)
    function ssrGroup(rec) {
        var st = rec.task_status || '';
        if (ssrInList(SSR_DEPTH_OPTIONS, st)) return 'depth';
        if (ssrInList(SSR_HALF_OPTIONS, st)) return 'half';
        if (ssrInList(SSR_NO_AHT_OPTIONS, st)) return 'none';
        var c = ssrNorm(rec.comments);
        if (c) {
            var g = [['depth', SSR_DEPTH_OPTIONS], ['half', SSR_HALF_OPTIONS], ['none', SSR_NO_AHT_OPTIONS]];
            for (var gi = 0; gi < g.length; gi++) {
                for (var i = 0; i < g[gi][1].length; i++) {
                    if (g[gi][1][i] === 'Tech Issues') continue;   // too generic to match from free text
                    if (c.indexOf(ssrNorm(g[gi][1][i])) !== -1) return g[gi][0];
                }
            }
        }
        return '';
    }
    function ssrCounts(rec) {
        return { c: parseInt(rec.cp_created) || 0, e: parseInt(rec.cp_edited) || 0, a: parseInt(rec.cp_audited) || 0 };
    }
    // returns minutes, or null when the option is not a Steady State Recheck option
    function ssrCalc(rec) {
        var g = ssrGroup(rec);
        if (!g) return null;
        if (g === 'none') return 0;
        var n = ssrCounts(rec);
        if (g === 'depth') {
            var base = (n.c <= 1) ? AHT_DEPTH_ADDING : (n.c * AHT_CREATED);
            return base + (n.e * AHT_EDITED) + (n.a * AHT_AUDITED);
        }
        if (n.c <= 1 && n.e === 0 && n.a === 0) return AHT_ZERO_CP;
        return (n.c * AHT_CREATED) + (n.e * AHT_EDITED) + (n.a * AHT_AUDITED);
    }
    function ssrIsDepth(rec) {
        return isSSRrec(rec) && ssrGroup(rec) === 'depth' && ssrCounts(rec).c <= 1;
    }
    function ssrNote(rec) {
        var g = ssrGroup(rec), st = rec.task_status || '', n = ssrCounts(rec), X = ' \u00d7 ';
        var total = calcProdMin(rec);
        if (g === 'none') return 'No-AHT status (' + st + ') \u2192 0 min';
        if (g === 'half' && total === AHT_ZERO_CP) return '0.5 task (' + st + ') \u2192 0.5 min';
        var parts = [];
        if (g === 'depth' && n.c <= 1) parts.push('6 (depth)');
        else if (n.c) parts.push(bfNum(n.c * AHT_CREATED) + ' (' + n.c + ' created' + X + AHT_CREATED + ')');
        if (n.e) parts.push(bfNum(n.e * AHT_EDITED) + ' (' + n.e + ' edited' + X + AHT_EDITED + ')');
        if (n.a) parts.push(bfNum(n.a * AHT_AUDITED) + ' (' + n.a + ' audited' + X + AHT_AUDITED + ')');
        if (!parts.length) parts.push('0 (no CPs)');
        return (g === 'depth' && n.c <= 1 ? 'Depth Adding' : 'Steady State Recheck') + ' \u2192 ' + parts.join(' + ') + ' = ' + bfNum(total) + ' min';
    }


    function getData() {
        try {
            var d = JSON.parse(localStorage.getItem(STORE) || '[]');
            if (!d.length) {
                var b = JSON.parse(localStorage.getItem(BACKUP) || '[]');
                if (b.length) { localStorage.setItem(STORE, JSON.stringify(b)); return b; }
            }
            return d;
        } catch (e) { return []; }
    }
    function save(d) { var j = JSON.stringify(d); localStorage.setItem(STORE, j); localStorage.setItem(BACKUP, j); }
    function getAct() { try { return JSON.parse(localStorage.getItem(ACTIVE) || 'null'); } catch (e) { return null; } }
    function setAct(v) { localStorage.setItem(ACTIVE, JSON.stringify(v)); }
    function clrAct() { localStorage.removeItem(ACTIVE); }
    // ★ Pause-aware task time: paused time is NOT counted
    function actElapsedMs(a) {
        if (!a || !a.ts) return 0;
        var end = a.paused ? (a.pauseStart || Date.now()) : Date.now();
        return Math.max(0, end - a.ts - (a.pausedTotal || 0));
    }
    function actSetPaused(p) {
        var a = getAct(); if (!a || !a.ts) return false;
        if (p && !a.paused) { a.paused = true; a.pauseStart = Date.now(); }
        else if (!p && a.paused) { a.pausedTotal = (a.pausedTotal || 0) + (Date.now() - (a.pauseStart || Date.now())); a.paused = false; a.pauseStart = 0; }
        else return false;
        setAct(a); return true;
    }
    function getS(k, def) { try { var s = JSON.parse(localStorage.getItem(SETT) || '{}'); return s[k] !== undefined ? s[k] : def; } catch (e) { return def; } }
    function setS(k, v) { try { var s = JSON.parse(localStorage.getItem(SETT) || '{}'); s[k] = v; localStorage.setItem(SETT, JSON.stringify(s)); } catch (e) {} }

    // Migrate from ALL possible old keys
    (function () {
        var OLD_KEYS = ['act_data_v17', 'act_backup_v17', 'act_data_v16', 'act_backup_v16',
            'act_data_v15', 'act_backup_v15', 'act_data_v9', 'act_backup_v9',
            'cuetrack_data', 'cuetrack_backup', 'atm7_data', 'atm7_backup',
            'atm_tracker_data_v6', 'atm_tracker_backup_v6', 'atm_tracker_data_v7',
            'harmony_atm_tracker_v5', 'actData', 'atm_tracker_data',
            'act_records', 'cueTrackPro_records'];
        var cur = getData();
        var ids = {};
        cur.forEach(function (r) { if (r && r.id) ids[r.id] = true; });
        var added = false;
        OLD_KEYS.forEach(function (key) {
            if (key === STORE || key === BACKUP) return;
            try {
                var old = JSON.parse(localStorage.getItem(key) || '[]');
                if (Array.isArray(old) && old.length) {
                    old.forEach(function (r) {
                        if (r && r.id && !ids[r.id]) { cur.push(r); ids[r.id] = true; added = true; }
                    });
                }
            } catch (e) {}
        });
        if (added) save(cur);
    })();

    // ===== CONSTANTS =====
    var STATUSES = [
        // Common (Backfill, Wall-E, Steady State)
        'Already Worked', 'Made Changes Based on SOP', 'Required Min CPs Not Met',
        'Required Max CPs Not Met', 'Sleep / Fireplace / Meditation Titles',
        'Songs / Trailer / Test Title', 'VAM - Redrived', 'Partner Title',
        'Video Playback Issues', 'Redelivery Needed', 'Tech Issues',
        'Search Suppressed', 'JP 3P Titles', 'File is Perfect',
        'Incorrectly Picked', 'Incomplete Information',
        // Backfill specific
        'Incorrect VCID', 'Incorrectly Assigned',
        // Wall-E specific
        'Short Title', 'No CPs Published Due to Restrictions', 'Access Error',
        '3P Title', '100% CSS Pattern', 'Autovend Recheck', 'Incorrectly Assignd',
        // Creation Steady State specific
        'Territory Issues',
        // Tentpole Creation
        'Ready for Audits', 'Creation paused - video asset missing',
        'Creation paused - Tech issue', 'Skip task due to content type',
        'Creation Pause - Waiting for TP',
        // Tentpole Audits
        'Ready for PrePublish', 'Audits on Pause - Waiting for Third Party',
        'Audits on Pause - Tech Issue', 'Exclude Midroll - JP',
        // Tentpole Pre-Publish
        'Prepub complete - No action required', 'Waiting to Cut Ticket - Observe for 2 Hours',
        'Prepub WIP - Ticket raised', 'Prepub WIP - Ticket cut to 1P POM',
        'No CPs - Return to Creation', 'Flag to SME',
        // Ticket Management
        'Resolved', 'Pending', 'Re-directed',
        'Japan MK - Hold for JP team', 'Tentpole Audit',
        'Tentpole/1P Issue', '1P issue',
        // Steady State Audit
        'Audit Complete', 'Missing Cue Points', 'Media Central Issue',
        'Video Asset Missing', 'Originals / Partner Title - Do Not Work',
        // Super Audit
        'Super Audit Complete',
        // Creation - Steady State Recheck
        'Required Max Depth Met - Cue Point Added', 'Required Min Depth Met - Cue Point Added',
        'Required Min Depth Not Met - Cue Point Added', 'Required Max Depth Met - No Action',
        'Required max Depth met - Cue Point Removed', 'Required Min Depth Not Met - No Action',
        'Required Max Depth Not Met - No Action', 'JP / Partner Titles', 'VAM- Video asset missing',
        'JP titles - Waiting for TP'
    ];
    function isKnownStatus(v) {
        var n = ssrNorm(v);
        if (!n) return false;
        for (var i = 0; i < STATUSES.length; i++) { if (ssrNorm(STATUSES[i]) === n) return true; }
        return false;
    }



    var WF_MAP = [
        ['creation - wall-e', 'Creation Wall-E'], ['wall-e', 'Creation Wall-E'],
        ['creation - backfill', 'Creation Backfill'], ['backfill', 'Creation Backfill'],
        ['creation - steady state recheck', 'Steady State Recheck'], ['steady state recheck', 'Steady State Recheck'],
        ['creation - steady state', 'Creation Steady State'],
        ['super audit', 'Super Audit'],
        ['tentpole pre-publish', 'Tentpole Pre-Publish'], ['tentpole prepublish', 'Tentpole Pre-Publish'],
        ['tentpole audit', 'Tentpole Audit'], ['tentpole audits', 'Tentpole Audit'],
        ['tentpole creation', 'Tentpole Creation'],
        ['ticket management sev 2', 'Ticket Mgmt Sev 2'],
        ['ticket management', 'Ticket Management'],
        ['steady state audit', 'Steady State Audit'], ['steady state', 'Steady State Audit']
    ];

    var WF_COL = {
        'Creation Wall-E': '#76FF03', 'Creation Backfill': '#00E5FF', 'Steady State Audit': '#00D4FF',
        'Steady State Recheck': '#00B4D8', 'Creation Steady State': '#00F5A0', 'Super Audit': '#FF4081',
        'Tentpole Audit': '#FFD600', 'Tentpole Creation': '#FF9100', 'Tentpole Pre-Publish': '#B388FF',
        'Ticket Management': '#90A4AE', 'Ticket Mgmt Sev 2': '#78909C', 'Unknown': '#B0BEC5'
    };

    // ===== HELPERS =====
    function norm(s) {
        var t = (s || '').replace(/\s+/g, ' ').trim();
        var h = t.length >> 1;
        if (h > 0 && !(t.length % 2) && t.slice(0, h) === t.slice(h)) return t.slice(0, h);
        return t;
    }
    function now() { return new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }); }
    function today() { return new Date().toLocaleDateString('en-IN', { timeZone: 'Asia/Kolkata' }); }
    function todayISO() { var n = new Date(); var mm = n.getMonth() + 1; var dd = n.getDate(); return n.getFullYear() + '-' + (mm < 10 ? '0' + mm : mm) + '-' + (dd < 10 ? '0' + dd : dd); }
    function timeOnly(s) { return (s || '').split(',').pop().trim(); }
    // Check if a task status is a "Zero CP" status
    function isZeroCPStatus(status) {
        if (!status) return false;
        for (var i = 0; i < ZERO_CP_STATUSES.length; i++) {
            if (status.toLowerCase().trim() === ZERO_CP_STATUSES[i].toLowerCase().trim()) {
                return true;
            }
        }
        return false;
    }

    // Check if a task status has NO AHT (0 minutes) - applies to ALL workflows
    function isNoAHTStatus(status) {
        if (!status) return false;
        for (var i = 0; i < NO_AHT_STATUSES.length; i++) {
            if (status.toLowerCase().trim() === NO_AHT_STATUSES[i].toLowerCase().trim()) {
                return true;
            }
        }
        return false;
    }

    // Check if status is a workflow-specific 0.5 status
    function isWorkflowHalfStatus(status, workflow) {
        if (!status || !workflow) return false;
        var s = status.toLowerCase().trim();
        var wf = workflow.toLowerCase();

        if (wf.indexOf('tentpole') !== -1 && wf.indexOf('creation') !== -1) {
            for (var i = 0; i < TENTPOLE_CREATION_HALF_STATUSES.length; i++) {
                if (s === TENTPOLE_CREATION_HALF_STATUSES[i].toLowerCase().trim()) return true;
            }
        }
        if (wf.indexOf('tentpole') !== -1 && wf.indexOf('audit') !== -1) {
            for (var j = 0; j < TENTPOLE_AUDIT_HALF_STATUSES.length; j++) {
                if (s === TENTPOLE_AUDIT_HALF_STATUSES[j].toLowerCase().trim()) return true;
            }
        }
        if (wf.indexOf('steady state') !== -1 && wf.indexOf('audit') !== -1) {
            for (var k = 0; k < STEADY_STATE_AUDIT_HALF_STATUSES.length; k++) {
                if (s === STEADY_STATE_AUDIT_HALF_STATUSES[k].toLowerCase().trim()) return true;
            }
        }
        if (wf.indexOf('super audit') !== -1) {
            for (var sa = 0; sa < SUPER_AUDIT_HALF_STATUSES.length; sa++) {
                if (s === SUPER_AUDIT_HALF_STATUSES[sa].toLowerCase().trim()) return true;
            }
        }
        return false;
    }

    // ============================================================
    // ★ BACKFILL "DEPTH ADDING" TOGGLE  +  "FILE IS PERFECT" HELPERS
    //   rec.depth_adding = 'yes'  → toggle was ON when the task was saved
    //   rec.depth_adding = 'no'   → toggle was OFF  (normal C/E/A calculation)
    //   rec.depth_adding missing  → OLD record saved before this version
    //                               (still uses the old status-based rule)
    // ============================================================
    var _bfDepthOn = false;                 // current state of the Depth Adding toggle
    var BF_DEPTH_RESET_AFTER_SAVE = true;   // toggle returns to OFF after every saved task

    function clearSev2SubWF() { _ticketSev2SubWF = ''; }

    function bfNum(n) { return String(Math.round(n * 100) / 100); }

    function isFilePerfectStatus(status) {
        return (status || '').toLowerCase().trim() === 'file is perfect';
    }

    // "File is Perfect" WITH audited CPs is no longer a flat 0.5 task:
    // the audits are counted (A 1.1 / A 3.3) and timed (audited x rate).
    function isFilePerfectAudited(rec) {
        return isFilePerfectStatus(rec.task_status) && (parseInt(rec.cp_audited) || 0) > 0;
    }

    // Audit rate of a record: 3.3 for audit workflows, 1.1 for everything else
    function auditRateFor(rec) {
        var wf = (rec.workflow || '').toLowerCase();
        var is33 = (wf.indexOf('tentpole') !== -1 && wf.indexOf('audit') !== -1) ||
                   (wf.indexOf('steady state') !== -1 && wf.indexOf('audit') !== -1) ||
                   wf.indexOf('super audit') !== -1 ||
                   (wf.indexOf('ticket') !== -1 && wf.indexOf('sev') !== -1 &&
                    (rec.sub_workflow || '').toLowerCase() === 'audits');
        return is33 ? AHT_TENTPOLE_AUDIT : AHT_AUDITED;
    }

    // OLD rule (records saved before the toggle existed) — kept so history does not change
    function bfLegacyDepth(rec) {
        var cpA = parseInt(rec.cp_audited) || 0;
        var cpE = parseInt(rec.cp_edited) || 0;
        var cpC = parseInt(rec.cp_created) || 0;
        var status = (rec.task_status || '').toLowerCase().trim();
        if (cpA === 0 && cpE === 0 && cpC === 0 &&
            (status === 'required min cps not met' || status === 'required max cps not met')) return true;
        if (cpA === 0 && cpE === 0 && cpC === 1 &&
            (status === 'required min cps not met' || status === 'required max cps not met' || status === 'made changes based on sop')) return true;
        return false;
    }

    // Is this record a Backfill DEPTH ADDING task?  (single source of truth for stats / summary / export)
    function isBackfillDepth(rec) {
        var wf = (rec.workflow || '').toLowerCase();
        if (wf.indexOf('backfill') === -1) return false;
        // 0 / 0.5 statuses always win, exactly like calcProdMin
        if (isNoAHTStatus(rec.task_status) || isWorkflowHalfStatus(rec.task_status, rec.workflow) ||
            isZeroCPStatus(rec.task_status)) return false;
        if (rec.depth_adding === 'yes') return (parseInt(rec.cp_created) || 0) <= 1;
        if (rec.depth_adding === 'no') return false;
        return bfLegacyDepth(rec);
    }

    // "How it was calculated" text — e.g.
    //   Depth Adding ON → 6 (depth) + 2.7 (1 edited × 2.7) + 3.3 (3 audited × 1.1) = 12 min
    function backfillCalcNote(rec) {
        var cpA = parseInt(rec.cp_audited) || 0;
        var cpE = parseInt(rec.cp_edited) || 0;
        var cpC = parseInt(rec.cp_created) || 0;
        var st = rec.task_status || '';
        var total = calcProdMin(rec);
        var X = ' \u00d7 ';
        if (ssrTitleLevel(rec)) return total === 0 ? 'No-AHT status (' + st + ') \u2192 0 min' : 'Steady State Recheck \u2192 1 title' + X + SSR_TITLE_AHT + ' = ' + bfNum(total) + ' min (title level, CPs not counted)';
        if (isSSRrec(rec) && ssrGroup(rec)) return ssrNote(rec);
        if (isNoAHTStatus(st)) return 'No-AHT status (' + st + ') \u2192 0 min';
        if (isFilePerfectAudited(rec)) {
            var rt = (benchAhtActiveFor(rec) && benchAhtFor(rec.workflow) !== null) ? benchAhtFor(rec.workflow) : auditRateFor(rec);
            return 'File is Perfect \u2192 ' + bfNum(total) + ' (' + cpA + ' audited' + X + rt + ') = ' + bfNum(total) + ' min';
        }
        var _ppw = (rec.workflow || '').toLowerCase();
        if (_ppw.indexOf('pre-publish') !== -1 || _ppw.indexOf('prepublish') !== -1)
            return 'Pre-publish task (' + (st || 'no status') + ') \u2192 ' + (total === 0 ? '0 min (no AHT)' : (benchAhtActiveFor(rec) ? '1' + X + '1.13 = ' : '') + bfNum(total) + ' min');
        var _bn = benchAhtActiveFor(rec) ? benchAhtFor(rec.workflow) : null;
        if (_bn !== null && !(rec.depth_adding === 'yes' || isBackfillDepth(rec))) {
            if (isWorkflowHalfStatus(st, rec.workflow) || isZeroCPStatus(st) || (cpA + cpE + cpC === 0 && total === _bn))
                return 'Unworked title (' + st + ') \u2192 1' + X + _bn + ' = ' + bfNum(total) + ' min';
            var _bp = [];
            if (cpC) _bp.push(cpC + ' created'); if (cpE) _bp.push(cpE + ' edited'); if (cpA) _bp.push(cpA + ' audited');
            return 'Benchmark AHT \u2192 (' + (_bp.join(' + ') || '0 CPs') + ')' + X + _bn + ' = ' + bfNum(total) + ' min';
        }
        if (isWorkflowHalfStatus(st, rec.workflow) || isZeroCPStatus(st)) return 'Unworked title (' + st + ') \u2192 1' + X + AHT_ZERO_CP + ' = ' + bfNum(total) + ' min';
        var _wfl = (rec.workflow || '').toLowerCase();
        if (_wfl.indexOf('pre-publish') !== -1 || _wfl.indexOf('prepublish') !== -1)
            return 'Pre-publish task (' + (st || 'no status') + ') \u2192 ' + (total === 0 ? '0 min (no AHT)' : (benchAhtActiveFor(rec) ? '1' + X + '1.13 = ' : '') + bfNum(total) + ' min');
        if (_wfl.indexOf('backfill') === -1) {
            if (cpA + cpE + cpC === 0 && total === AHT_ZERO_CP) return 'Unworked title (' + st + ') \u2192 1' + X + AHT_ZERO_CP + ' = ' + bfNum(total) + ' min';
            var _op = [];
            if (cpC) _op.push(cpC + ' created' + X + AHT_CREATED);
            if (cpE) _op.push(cpE + ' edited' + X + AHT_EDITED);
            if (cpA) _op.push(cpA + ' audited' + X + auditRateFor(rec));
            return (_op.length ? _op.join(' + ') : 'No CPs') + ' = ' + bfNum(total) + ' min';
        }

        var parts = [];
        var mode = 'Normal';
        if (rec.depth_adding === 'yes') {
            mode = 'Depth Adding ON';
            if (cpC <= 1) parts.push('6 (depth)');
            else parts.push(bfNum(cpC * AHT_CREATED) + ' (' + cpC + ' created' + X + AHT_CREATED + ')');
        } else if (isBackfillDepth(rec)) {
            mode = 'Depth Adding';
            parts.push('6 (depth)');
        } else {
            if (cpA === 0 && cpE === 0 && cpC === 0 && total === AHT_ZERO_CP) {
                return '0.5 task (no CPs \u2022 ' + st + ') \u2192 0.5 min';
            }
            if (cpC) parts.push(bfNum(cpC * AHT_CREATED) + ' (' + cpC + ' created' + X + AHT_CREATED + ')');
        }
        if (cpE) parts.push(bfNum(cpE * AHT_EDITED) + ' (' + cpE + ' edited' + X + AHT_EDITED + ')');
        if (cpA) parts.push(bfNum(cpA * AHT_AUDITED) + ' (' + cpA + ' audited' + X + AHT_AUDITED + ')');
        if (!parts.length) parts.push('0 (no CPs)');
        return mode + ' \u2192 ' + parts.join(' + ') + ' = ' + bfNum(total) + ' min';
    }

    // Calculate production minutes for a single record
    // ★ BENCHMARK AHT (Ops Consistency): in these 7 workflows every Created / Edited / Audited CP
    //   and every 0.5 (unworked) title counts at that workflow's benchmark AHT.
    var OC_BENCH_AHT = [
        { name: 'Creation - Backfill',     bench: 3.51 },
        { name: 'Creation - Steady State', bench: 4.03 },
        { name: 'Creation - Wall-E',       bench: 2.58 },
        { name: 'Steady State Audit',      bench: 2.80 },
        { name: 'Tentpole Audits',         bench: 2.66 },
        { name: 'Tentpole Creation',       bench: 3.52 },
        { name: 'Tentpole Pre-publish',    bench: 1.13 }
    ];
    function benchAhtFor(wfName) {
        var w = String(wfName || '').toLowerCase();
        if (w.indexOf('ticket') !== -1 || w.indexOf('recheck') !== -1 || w.indexOf('super audit') !== -1) return null;
        if (w.indexOf('backfill') !== -1) return 3.51;
        if (w.indexOf('wall') !== -1) return 2.58;
        if (w.indexOf('tentpole') !== -1 && (w.indexOf('pre-publish') !== -1 || w.indexOf('prepublish') !== -1)) return 1.13;
        if (w.indexOf('tentpole') !== -1 && w.indexOf('audit') !== -1) return 2.66;
        if (w.indexOf('tentpole') !== -1 && w.indexOf('creation') !== -1) return 3.52;
        if (w.indexOf('steady state audit') !== -1) return 2.80;
        if (w.indexOf('creation') !== -1 && w.indexOf('steady state') !== -1) return 4.03;
        return null;
    }
    var BENCH_AHT_START = 20261201;
    var SSR_TITLE_START = 20261207;   // Steady State Recheck title-level AHT starts 7 Dec 2026
    var SSR_TITLE_AHT = 6;
    function recDateNum(rec) {
        var d = String((rec && rec.date) || '').trim(), x;
        if ((x = d.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) return (+x[3]) * 10000 + (+x[2]) * 100 + (+x[1]);
        if ((x = d.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return (+x[1]) * 10000 + (+x[2]) * 100 + (+x[3]);
        return 99999999;
    }
    function ssrTitleLevel(rec) {
        var w = String((rec && rec.workflow) || '').toLowerCase();
        return w.indexOf('recheck') !== -1 && w.indexOf('ticket') === -1 && recDateNum(rec) >= SSR_TITLE_START;
    }   // yyyymmdd: 1 December 2026
    function benchAhtActiveFor(rec) {
        var d = String((rec && rec.date) || '').trim(), y, m, dd, x;
        if ((x = d.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) { dd = +x[1]; m = +x[2]; y = +x[3]; }        // d/m/yyyy (tracker format)
        else if ((x = d.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) { y = +x[1]; m = +x[2]; dd = +x[3]; }      // yyyy-mm-dd
        else return true;                                                                         // unknown → new rules
        return (y * 10000 + m * 100 + dd) >= BENCH_AHT_START;
    }
    // ★ Ticket Management / Ticket Mgmt Sev 2: data is captured only.
    //   No prod mins and no CP counts in the tracker - associates enter Ticket CPs manually in Ops Consistency.
    var TICKET_RULE_START = 20261207;   // Week 50 (Mon 7 Dec 2026) onward
    var GENV_AHT = 3.5;
    function isSev2Rec(rec) { var w = String((rec && rec.workflow) || '').toLowerCase(); return w.indexOf('ticket') !== -1 && w.indexOf('sev') !== -1; }
    // Gen V Audits = Ticket Mgmt Sev 2 task with the "Gen V Audits" (Audits) sub-workflow
    function isGenVAudit(rec) {
        var s = String((rec && rec.sub_workflow) || '').toLowerCase();
        return isSev2Rec(rec) && (s === 'audits' || s === 'gen v audits') && recDateNum(rec) >= TICKET_RULE_START;
    }
    // Ticket tasks from 7 Dec: captured only (no prod, no CP counts) - except Gen V Audits
    function isTicketRec(rec) {
        return String((rec && rec.workflow) || '').toLowerCase().indexOf('ticket') !== -1 &&
               recDateNum(rec) >= TICKET_RULE_START && !isGenVAudit(rec);
    }
    function noTicket(list) { return (list || []).filter(function (r) { return !isTicketRec(r); }); }
    function calcProdMin(rec) {
        if (isTicketRec(rec)) return 0;
        if (isGenVAudit(rec)) return isNoAHTStatus(rec.task_status) ? 0 : (parseInt(rec.cp_audited) || 0) * GENV_AHT;
        var base = calcProdMinBase(rec);
        // ★ Steady State Recheck (from 7 Dec 2026): title level, 1 title = 6.00 min regardless of CPs
        if (ssrTitleLevel(rec)) return base === 0 ? 0 : SSR_TITLE_AHT;
        // Benchmark AHT applies only to tasks dated 1 Dec 2026 or later; older tasks keep the old AHT
        if (!benchAhtActiveFor(rec)) return base;
        var bench = benchAhtFor(rec && rec.workflow);
        if (bench === null || base === 0) return base;
        var wf = String(rec.workflow || '').toLowerCase();
        // Pre-publish tasks and Depth Adding tasks keep their own AHT (they are not CP / 0.5 items)
        // Pre-publish (from 1 Dec): every task = 1 x 1.13, except "No CPs - Return to Creation" (0)
        if (wf.indexOf('pre-publish') !== -1 || wf.indexOf('prepublish') !== -1) return bench;
        if (wf.indexOf('backfill') !== -1 && isBackfillDepth(rec)) return base;
        if (base === AHT_ZERO_CP) return bench;                 // 0.5 / unworked title → 1 × benchmark
        var cps = (parseInt(rec.cp_audited) || 0) + (parseInt(rec.cp_edited) || 0) + (parseInt(rec.cp_created) || 0);
        return cps > 0 ? cps * bench : base;                    // every CP → benchmark
    }
    function calcProdMinBase(rec) {
        // ★ FIRST: Check NO AHT statuses (0 minutes) - applies to ALL workflows
        if (isNoAHTStatus(rec.task_status)) {
            return 0;
        }

        // ★ CREATION - STEADY STATE RECHECK → AHT by Submission Window option
        if (isSSRrec(rec)) {
            var _ssrMin = ssrCalc(rec);
            if (_ssrMin !== null) return _ssrMin;
        }

        var wf = (rec.workflow || '').toLowerCase();

        // ★ FILE IS PERFECT with audited CPs → audited x rate (1.1 / 3.3) instead of a flat 0.5
        if (isFilePerfectAudited(rec)) {
            return (parseInt(rec.cp_audited) || 0) * auditRateFor(rec);
        }

        // ★ SECOND: Check workflow-specific 0.5 statuses (Tentpole Creation, Tentpole Audit, Steady State Audit)
        if (isWorkflowHalfStatus(rec.task_status, rec.workflow)) {
            return AHT_ZERO_CP; // 0.5
        }

        // ★ THIRD: Check general Zero CP statuses (0.5 min)
        if (isZeroCPStatus(rec.task_status)) {
            return AHT_ZERO_CP;
        }

        // ★ BACKFILL — Depth Adding toggle
        if (wf.indexOf('backfill') !== -1) {
            var cpA = parseInt(rec.cp_audited) || 0;
            var cpE = parseInt(rec.cp_edited) || 0;
            var cpC = parseInt(rec.cp_created) || 0;
            var status = (rec.task_status || '').toLowerCase().trim();

            if (rec.depth_adding === 'yes') {
                // Depth Adding ON  → depth task = 6 min (when 0/1 CP created),
                //                    + edited x 2.7 + audited x 1.1 if any
                //                    (more than 1 created CP is real creation → created x 3.4)
                var depthPart = (cpC <= 1) ? AHT_DEPTH_ADDING : (cpC * AHT_CREATED);
                return depthPart + (cpE * AHT_EDITED) + (cpA * AHT_AUDITED);
            }

            if (rec.depth_adding === 'no') {
                // Depth Adding OFF → normal calculation (created x 3.4 + edited x 2.7 + audited x 1.1)
                // only exception: "made changes based on sop" with no CPs at all = 0.5 task
                if (cpA === 0 && cpE === 0 && cpC === 0 && status === 'made changes based on sop') {
                    return AHT_ZERO_CP;
                }
            } else {
                // OLD records (saved before the toggle existed) → old status-based rule
                if (bfLegacyDepth(rec)) {
                    return AHT_DEPTH_ADDING;
                }
                if (cpA === 0 && cpE === 0 && cpC === 0 && status === 'made changes based on sop') {
                    return AHT_ZERO_CP; // 0.5 min
                }
            }
        }

        // PrePublish - different AHT based on task status
        if (wf.indexOf('tentpole') !== -1 && (wf.indexOf('pre-publish') !== -1 || wf.indexOf('prepublish') !== -1)) {
            var ppStatus = (rec.task_status || '').toLowerCase().trim();
            if (ppStatus === 'no cps - return to creation') return 0;
            if (ppStatus === 'prepub wip - ticket raised') return 12.5;
            if (ppStatus === 'prepub wip - ticket cut to 1p pom') return 12.5;
            if (ppStatus === 'waiting to cut ticket - observe for 2 hours') return AHT_PREPUBLISH;
            return AHT_PREPUBLISH; // default 2.5 for others
        }

        // ★ TENTPOLE CREATION: "Ready for Audits" → normal calc (created*3.4 + edited*2.7 + audited*1.1)
        // ★ TENTPOLE AUDIT: "Ready for PrePublish" → 3.3 * cuepoints (audited)
        // ★ STEADY STATE AUDIT: "Audit Complete" → 3.3 * cuepoints (audited)
        // All handled by the normal calculation below:

                // Ticket Management Sev2 — Sub-Workflow AHT
        if (wf.indexOf('ticket') !== -1 && wf.indexOf('sev') !== -1 && rec.sub_workflow) {
            var subWF = rec.sub_workflow.toLowerCase();

            // AUDITS: 3.3 per CP audited
            if (subWF === 'audits') {
                return (parseInt(rec.cp_audited) || 0) * 3.3;
            }

            // CREATIONS: a=1.1, e=2.7, c=3.4
            if (subWF === 'creations') {
                var aSev2 = (parseInt(rec.cp_audited) || 0) * 1.1;
                var eSev2 = (parseInt(rec.cp_edited)  || 0) * 2.7;
                var cSev2 = (parseInt(rec.cp_created) || 0) * 3.4;
                return aSev2 + eSev2 + cSev2;
            }


                // Steady State Recheck
                if (subWF === 'steady state recheck') {
                    var cpA_ss = parseInt(rec.cp_audited) || 0;
                    var cpE_ss = parseInt(rec.cp_edited) || 0;
                    var cpC_ss = parseInt(rec.cp_created) || 0;
                    var comment_ss = (rec.comments || '').toLowerCase().trim();

                    // --- DEPTH ADDING → 6 min ---
                    var depthAddingComments = [
                        'required max depth met - cue point added',
                        'required min depth met - cue point added',
                        'required min depth not met - cue point added',
                        'required min depth not met - no action',
                        'required max depth not met - no action'
                    ];

                    var isDepthComment = false;
                    for (var i = 0; i < depthAddingComments.length; i++) {
                        if (comment_ss.indexOf(depthAddingComments[i]) !== -1) {
                            isDepthComment = true;
                            break;
                        }
                    }

                    if (isDepthComment) {
                        if (cpC_ss <= 1) {
                            return AHT_DEPTH_ADDING;
                        }
                        return cpC_ss * 3.4;
                    }

                    // --- 0.5 TASK → 0.5 min ---
                    var zeroPointFiveComments = [
                        'required max depth met - no action',
                        'required max depth met - cue point removed',
                        'incorrectly assigned',
                        'tech issue'
                    ];

                    if (cpC_ss === 0 && cpE_ss === 0 && cpA_ss === 0) {
                        for (var j = 0; j < zeroPointFiveComments.length; j++) {
                            if (comment_ss.indexOf(zeroPointFiveComments[j]) !== -1) {
                                return AHT_ZERO_CP;
                            }
                        }
                    }

                    // Default for Steady State Recheck
                    return (cpC_ss * 3.4) + (cpE_ss * 2.7) + (cpA_ss * 1.1);
                }
            }

        // Default calculation — runs for ALL other workflows
        var created = (parseInt(rec.cp_created) || 0) * AHT_CREATED;
        var edited = (parseInt(rec.cp_edited) || 0) * AHT_EDITED;
        var auditRate = ((wf.indexOf('tentpole') !== -1 && wf.indexOf('audit') !== -1) ||
                        (wf.indexOf('steady state') !== -1 && wf.indexOf('audit') !== -1) ||
                        (wf.indexOf('super audit') !== -1)) ? AHT_TENTPOLE_AUDIT : AHT_AUDITED;
        var audited = (parseInt(rec.cp_audited) || 0) * auditRate;
        return created + edited + audited;
    }


    // Calculate total production minutes for an array of records
    function calcTotalProdMin(records) {
        var total = 0, days = {};
        records.forEach(function (r) {
            total += calcProdMin(r);
            if (r && r.date) days[r.date] = true;
        });
        // ★ + manually entered Ticket Management/Gen V counts (Ops Consistency) x 3.5
        Object.keys(days).forEach(function (d) {
            var x = String(d).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
            if (!x) return;
            var iso = x[3] + '-' + ('0' + x[2]).slice(-2) + '-' + ('0' + x[1]).slice(-2);
            var m = ocTicketManual(iso);
            total += (m.cps + m.tickets) * GENV_AHT;
        });
        return total;
    }




    // Daily productivity %: prod / (shift - NPT) * 100   e.g. 500 / (480 - 30) = 111.1%
    function calcProdPct(prodMin, shiftMin, nptMin) {
        var working = (shiftMin || 480) - (nptMin || 0);
        return working > 0 ? (prodMin / working) * 100 : 0;
    }
    function dayStats(dayRecords, isoDate) {
        var shift = getShiftForDate(isoDate);
        var npt = getNPTForDate(isoDate);
        var prod = calcTotalProdMin(dayRecords);
        return { prod: prod, shift: shift, npt: npt, working: Math.max(0, shift - npt), pct: calcProdPct(prod, shift, npt) };
    }

    // Count zero-CP tasks in an array of records
    function countZeroCPTasks(records) {
        var count = 0;
        records.forEach(function (r) {
            if (calcProdMinBase(r) === AHT_ZERO_CP) {
                count++;
            }
        });
        return count;
    }


    // Count Depth Adding tasks (Backfill + Steady State Recheck)
    function countDepthAdding(records) {
        var count = 0;
        records.forEach(function (r) {
            var wf = (r.workflow || '').toLowerCase();
            var status = (r.task_status || '').toLowerCase().trim();
            var cp = parseInt(r.cp_created) || 0;

            // Backfill depth adding (toggle-driven; old records use the old rule)
            if (wf.indexOf('backfill') !== -1) {
                if (isBackfillDepth(r)) count++;
                return;
            }

            // Creation - Steady State Recheck depth adding (Submission Window based)
            if (isSSRrec(r)) {
                if (ssrIsDepth(r)) count++;
                return;
            }

            // Steady State Recheck depth adding (comment-based)
            if (wf.indexOf('ticket') !== -1 && wf.indexOf('sev') !== -1) {
                var subWF = (r.sub_workflow || '').toLowerCase();
                if (subWF === 'steady state recheck') {
                    var cpC_ss = parseInt(r.cp_created) || 0;
                    // Only count as depth if cp_created <= 1
                    if (cpC_ss > 1) return;

                    var comment_ss = (r.comments || '').toLowerCase().trim();
                    var depthAddingComments = [
                        'required max depth met - cue point added',
                        'required min depth met - cue point added',
                        'required min depth not met - cue point added',
                        'required min depth not met - no action',
                        'required max depth not met - no action'
                    ];
                    for (var i = 0; i < depthAddingComments.length; i++) {
                        if (comment_ss.indexOf(depthAddingComments[i]) !== -1) {
                            count++;
                            return;
                        }
                    }
                }
            }
        });
        return count;
    }

    // Get CPs created by Depth Adding tasks (to exclude from Created count)
    function getDepthAddingCPs(records) {
        var cps = 0;
        records.forEach(function (r) {
            var wf = (r.workflow || '').toLowerCase();
            var cp = parseInt(r.cp_created) || 0;

            // Backfill depth adding — CPs of depth tasks are not "Created (3.4)" CPs
            if (wf.indexOf('backfill') !== -1) {
                if (isBackfillDepth(r)) cps += cp;
                return;
            }

            // Creation - Steady State Recheck depth tasks
            if (isSSRrec(r)) {
                if (ssrIsDepth(r)) cps += cp;
                return;
            }

            // Steady State Recheck depth adding — exclude CPs from Created count
            if (wf.indexOf('ticket') !== -1 && wf.indexOf('sev') !== -1) {
                var subWF = (r.sub_workflow || '').toLowerCase();
                if (subWF === 'steady state recheck') {
                    // Only exclude from Created if cp_created <= 1 (depth task)
                    if (cp > 1) return;

                    var comment_ss = (r.comments || '').toLowerCase().trim();
                    var depthAddingComments = [
                        'required max depth met - cue point added',
                        'required min depth met - cue point added',
                        'required min depth not met - cue point added',
                        'required min depth not met - no action',
                        'required max depth not met - no action'
                    ];
                    for (var i = 0; i < depthAddingComments.length; i++) {
                        if (comment_ss.indexOf(depthAddingComments[i]) !== -1) {
                            cps += cp;
                            return;
                        }
                    }
                }
            }
        });
        return cps;
    }

    // Count Audit CPs for 1.1 AHT workflows (excludes 0.5 and No AHT tasks)
    function countAudit11(records) {
        var total = 0;
        records.forEach(function (r) {
            if ((isZeroCPStatus(r.task_status) && !isFilePerfectAudited(r)) ||
                isWorkflowHalfStatus(r.task_status, r.workflow) ||
                isNoAHTStatus(r.task_status)) {
                return;
            }
            var wf = (r.workflow || '').toLowerCase();
            var isAuditWF = (wf.indexOf('backfill') !== -1 || wf.indexOf('wall-e') !== -1 || (wf.indexOf('steady state') !== -1 && wf.indexOf('audit') === -1) || wf.indexOf('tentpole creation') !== -1 || (wf.indexOf('ticket') !== -1 && !((wf.indexOf('sev') !== -1) && (r.sub_workflow || '').toLowerCase() === 'audits')));
            if (isAuditWF) total += (parseInt(r.cp_audited) || 0);
        });
        return total;
    }

    // Count Audit CPs for 3.3 AHT workflows (excludes 0.5 and No AHT tasks)
    function countAudit33(records) {
        var total = 0;
        records.forEach(function (r) {
            if ((isZeroCPStatus(r.task_status) && !isFilePerfectAudited(r)) ||
                isWorkflowHalfStatus(r.task_status, r.workflow) ||
                isNoAHTStatus(r.task_status)) {
                return;
            }
            var wf = (r.workflow || '').toLowerCase();
            var is33 = ((wf.indexOf('tentpole') !== -1 && wf.indexOf('audit') !== -1) || (wf.indexOf('steady state') !== -1 && wf.indexOf('audit') !== -1) || (wf.indexOf('super audit') !== -1) || (wf.indexOf('ticket') !== -1 && wf.indexOf('sev') !== -1 && (r.sub_workflow || '').toLowerCase() === 'audits'));
            if (isGenVAudit(r)) is33 = false;   // Gen V audits (from 7 Dec) are added separately
            if (is33) total += (parseInt(r.cp_audited) || 0);
        });
        return total;
    }

    // Count PrePublish tasks
    function countPrePublish(records) {
        var count = 0;
        records.forEach(function (r) {
            var wf = (r.workflow || '').toLowerCase();
            if (wf.indexOf('pre-publish') !== -1 || wf.indexOf('prepublish') !== -1) count++;
        });
        return count;
    }


    function detectWF() {
        var texts = [];
        // Expanded selector: check more DOM elements for workflow name
        document.querySelectorAll(
            'nav span, nav a, nav li, nav ol li, h1, h2, h3, h4, ' +
            '[class*="breadcrumb"], [class*="Breadcrumb"], ' +
            '[class*="workflow"], [class*="Workflow"], ' +
            '[class*="header"], [class*="title"], ' +
            '[class*="navigation"] span, [class*="navigation"] a, ' +
            '[aria-label], [data-testid]'
        ).forEach(function (el) {
            var t = el.textContent.trim().toLowerCase();
            if (t && t.length < 200) texts.push(t); // skip huge concatenated strings
            // Also check aria-label attribute
            var aria = el.getAttribute('aria-label');
            if (aria) texts.push(aria.trim().toLowerCase());
        });
        texts.push(document.title.toLowerCase());
        texts.push(location.pathname.toLowerCase());
        texts.push(location.hash.toLowerCase());

        // IMPORTANT: Sort WF_MAP by keyword length DESCENDING
        // so more specific matches win over generic ones
        var sortedMap = WF_MAP.slice().sort(function(a, b) {
            return b[0].length - a[0].length;
        });

        for (var i = 0; i < texts.length; i++) {
            for (var w = 0; w < sortedMap.length; w++) {
                if (texts[i].indexOf(sortedMap[w][0]) !== -1) return sortedMap[w][1];
            }
        }
        return 'Unknown';
    }
// ============================================================
// WORKFLOW NAVIGATION CONFIRMATION NOTIFICATION
// Add this code inside your Auto Cue Tracker script
// Place it AFTER the detectWF() function (after line 223)
// ============================================================


    function detectVCID() {
        // Method 1: Use label[for] to find VCID input directly (works for Wall-E and others)
        var labels = document.querySelectorAll('label');
        for (var li = 0; li < labels.length; li++) {
            var lt = labels[li].textContent.toLowerCase().replace(/\s+/g, ' ').trim();
            if (lt === 'vcid *' || lt === 'vcid' || lt === 'vcid*') {
                var fid = labels[li].getAttribute('for');
                if (fid) {
                    var inp = document.getElementById(fid);
                    if (inp && inp.value && inp.value.trim().length > 5) return inp.value.trim();
                }
            }
        }

        // Method 2: Original fallback - search spans/divs
        var els = document.querySelectorAll('label, span, div');
        for (var i = 0; i < els.length; i++) {
            var et = (els[i].textContent || '').toLowerCase().trim();
            if (et === 'vcid' || et === 'vcid *' || et === 'vcid  *' || et === 'vcid*') {
                var p = els[i].parentElement;
                if (!p) continue;
                var pinp = p.querySelector('input');
                if (pinp && pinp.value && pinp.value.trim().length > 5) {
                    // Make sure it's not the Task Number field
                    var pinpId = pinp.id || '';
                    var taskLabel = document.querySelector('label[for="' + pinpId + '"]');
                    if (taskLabel && taskLabel.textContent.toLowerCase().indexOf('task number') !== -1) continue;
                    return pinp.value.trim();
                }
                var spans = p.querySelectorAll('span, div');
                for (var s = 0; s < spans.length; s++) {
                    var sv = spans[s].textContent.trim();
                    if (sv.indexOf('amzn1') !== -1) return sv;
                    if (sv.length > 5 && !sv.toLowerCase().startsWith('vcid')) return sv;
                }
                var gp = p.parentElement;
                if (gp) {
                    var gi = gp.querySelector('input');
                    if (gi && gi.value && gi.value.trim().length > 5) {
                        var giId = gi.id || '';
                        var giLabel = document.querySelector('label[for="' + giId + '"]');
                        if (giLabel && giLabel.textContent.toLowerCase().indexOf('task number') !== -1) continue;
                        return gi.value.trim();
                    }
                }
            }
        }
        return null;
    }

    function readField(label) {
        var s = label.toLowerCase().replace(' *', '').trim();
        var labels = document.querySelectorAll('label');
        for (var i = 0; i < labels.length; i++) {
            if (labels[i].textContent.trim().toLowerCase().replace(' *', '').replace('*', '').trim() === s) {
                var fid = labels[i].getAttribute('for');
                if (fid) { var el = document.getElementById(fid); if (el && el.value) return el.value.trim(); }
                var p = labels[i].parentElement;
                if (p) { var inp = p.querySelector('input, textarea'); if (inp && inp.value) return inp.value.trim(); }
            }
        }
        return '';
    }

    function readDrop(label) {
        var t = label.toLowerCase().replace(' *', '').replace('*', '').trim();
        var btns = document.querySelectorAll('button[aria-labelledby]');
        for (var b = 0; b < btns.length; b++) {
            var ids = (btns[b].getAttribute('aria-labelledby') || '').split(/\s+/);
            for (var z = 0; z < ids.length; z++) {
                if (!ids[z]) continue;
                var el = document.getElementById(ids[z]);
                if (el && el.textContent.replace(/\s+/g, ' ').trim().toLowerCase().replace(' *', '').replace('*', '').trim() === t) {
                    var v = norm(btns[b].textContent);
                    if (v && v.toLowerCase() !== 'select an option' && v.toLowerCase() !== 'select task status' && v.toLowerCase() !== 'select team status') return v;
                }
            }
            // Also check if aria-labelledby contains a label ID that matches via for attribute
            var ariaLblBy = btns[b].getAttribute('aria-labelledby') || '';
            var labels = document.querySelectorAll('label');
            for (var li = 0; li < labels.length; li++) {
                var lblFor = labels[li].getAttribute('for') || '';
                var lblText = labels[li].textContent.replace(/\s+/g, ' ').trim().toLowerCase().replace(' *', '').replace('*', '').trim();
                if (lblText === t && lblFor && ariaLblBy.indexOf(lblFor + '-label') !== -1) {
                    var v2 = norm(btns[b].textContent);
                    if (v2 && v2.toLowerCase() !== 'select an option' && v2.toLowerCase() !== 'select task status' && v2.toLowerCase() !== 'select team status') return v2;
                }
            }
        }
        return '';
    }

    function capture() {
        var wf = _manualWF || detectWF();
        var d = { vcid: detectVCID() || '', workflow: wf };
        var fields = [['hvc', 'HVC'], ['title', 'title'], ['series_title', 'series title'], ['season_number', 'season number'],
            ['episode_number', 'episode number'], ['vendor_name', 'vendor name'], ['vendor_alias', 'vendor alias'],
            ['offer_start_date', 'offer start date'], ['offer_end_date', 'offer end date'],
            ['partner_sku', 'partner sku'], ['benefit_id', 'benefit id'], ['content_type', 'content type'],
            ['territory', 'territory'], ['cp_audited', '# of cue points audited'],
            ['cp_edited', '# of cue points edited'], ['cp_created', '# of cue points created'],
            ['auto_snap', '# of auto snap'], ['audio_swap', '# of audio swap']];
        fields.forEach(function (f) { d[f[0]] = readField(f[1]); });
        d.three_p_title = readDrop('3P Title?') || readDrop('3P Title') || readDrop('JP Title') || '';
        d.content_category = readDrop('Content Category') || '';
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || readDrop('Select Team Status') || readDrop('Team Status') || '';

        // If task_status not found via label matching, find it from buttons with aria-labelledby that contain a known status
        if (!d.task_status) {
            var allBtns = document.querySelectorAll('button[aria-labelledby]');
            for (var i = 0; i < allBtns.length; i++) {
                var bv = norm(allBtns[i].textContent);
                if (isKnownStatus(bv)) { d.task_status = bv; break; }
            }
        }
        // Fallback: check ALL buttons for status text
        if (!d.task_status) {
            var bs = document.querySelectorAll('button');
            for (var i2 = 0; i2 < bs.length; i2++) {
                var bv2 = norm(bs[i2].textContent);
                if (isKnownStatus(bv2)) { d.task_status = bv2; break; }
            }
        }
        var tas = document.querySelectorAll('textarea');
        for (var ti = 0; ti < tas.length; ti++) {
            if (tas[ti].value && tas[ti].value.trim().length > 1) { d.comments = tas[ti].value.trim(); break; }
        }
        return d;
    }

    // ===== CREATION - STEADY STATE RECHECK - SEPARATE CAPTURE =====
    // Page fields: vcid, # of cue points audited / edited / created *, Max CP not met - Reason codes *,
    // Operator Comment, Submission Window dropdown (the AHT option) and Comments (Optional)
    function readSubmissionWindowValue() {
        var placeholders = ['select task status', 'select an option', 'select team status', 'select', ''];
        var headings = document.querySelectorAll('h1, h2, h3, h4, h5, legend, span, div');
        for (var h = 0; h < headings.length; h++) {
            var ht = headings[h].textContent.replace(/\s+/g, ' ').trim();
            if (ht !== 'Submission Window') continue;
            var section = headings[h].parentElement;
            for (var up = 0; up < 5; up++) {
                if (!section) break;
                var btns = section.querySelectorAll('button[aria-expanded], button[aria-haspopup], button[aria-labelledby]');
                var dd = null;
                for (var b = 0; b < btns.length; b++) {
                    var bt = norm(btns[b].textContent).toLowerCase();
                    if (bt === 'submit task' || bt === 'submit') continue;
                    dd = btns[b];
                    break;
                }
                if (dd) {
                    // The FIRST dropdown inside the Submission Window card is the Task Status dropdown.
                    // If it still shows the placeholder, nothing is selected -> return '' (never look further up the page).
                    var v = norm(dd.textContent);
                    return (placeholders.indexOf(v.toLowerCase()) !== -1 || v.length > 80) ? '' : v;
                }
                section = section.parentElement;
            }
        }
        return '';
    }

    function captureSSR() {
        var d = capture();                       // vcid, title, series, vendor, CP counts, comments ...
        d.workflow = _manualWF || detectWF();
        if (!d.vcid) d.vcid = readField('vcid') || detectVCID() || '';
        var sw = readSubmissionWindowValue();
        d.task_status = sw;                      // Submission Window is the ONLY source (empty = not selected)
        d.max_cp_not_met_reason = readDrop('Max CP not met - Reason codes') || readDrop('Max CP not met') || '';
        d.operator_comment = readField('Operator Comment') || '';
        d.av_depth = readField('av depth') || '';
        d.required_depth = readField('required depth') || '';
        return d;
    }


    // ===== TICKET MGMT SEV 2 - SEPARATE CAPTURE =====
    function captureTicketMgmt() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        function readByLabel(labelText) {
            var s = labelText.toLowerCase().replace(/\s*\*\s*/g, '').replace(/\s+/g, ' ').trim();
            var labels = document.querySelectorAll('label');
            for (var i = 0; i < labels.length; i++) {
                var lt = labels[i].textContent.trim().toLowerCase().replace(/\s*\*\s*/g, '').replace(/\s+/g, ' ').trim();
                if (lt === s) {
                    var fid = labels[i].getAttribute('for');
                    if (fid) {
                        var inp = document.getElementById(fid);
                        if (inp && inp.value) return inp.value.trim();
                    }
                    var parent = labels[i].parentElement;
                    if (parent) {
                        var pinp = parent.querySelector('input, textarea');
                        if (pinp && pinp.value) return pinp.value.trim();
                    }
                }
            }
            return '';
        }

        // Capture all fields
        d.task_number = readByLabel('task number (for atm use only)');
        d.vcid = readByLabel('vcid');
        d.issue_url = readByLabel('issue url');
        d.cp_edited = readByLabel('# of cps edited');
        d.cp_created = readByLabel('# of cps created');
        d.cp_audited = readByLabel('# of cps audited');
        d.num_titles = readByLabel('# of titles');
        d.vcids = readByLabel('vcids');
        d.ticket_type = readDrop('Ticket Type') || '';
        d.acknowledge_time = readByLabel('acknowledge time (in minutes)');
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || '';

        // ★ FALLBACK 1: Check buttons for known Ticket Mgmt Sev 2 statuses
        if (!d.task_status) {
            var ticketSev2Statuses = ['resolved', 'pending', 're-directed',
                'japan mk - hold for jp team', 'tentpole audit',
                'tentpole/1p issue', '1p issue',
                'incomplete information', 'incorrectly picked', 'incorrectly assigned'];

            var allBtns = document.querySelectorAll('button');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = allBtns[b].textContent.trim();
                if (ticketSev2Statuses.indexOf(btnTxt.toLowerCase()) !== -1) {
                    d.task_status = btnTxt;
                    break;
                }
            }
        }

        // ★ FALLBACK 2: Find button near "Submission Window" heading
        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' && sv !== 'Select an option' && sv !== 'Submit Task' && sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }

        // Read comments (textarea)
        var textareas = document.querySelectorAll('textarea');
        for (var t = 0; t < textareas.length; t++) {
            if (textareas[t].value && textareas[t].value.trim().length > 1) {
                d.comments = textareas[t].value.trim();
                break;
            }
        }

        // VCID fallback: VCID → VCIDs → Issue URL (VCID is NOT the main identifier here)
        if (!d.vcid || d.vcid.length < 3) {
            if (d.vcids && d.vcids.length > 3) {
                d.vcid = d.vcids;
            } else if (d.issue_url && d.issue_url.length > 3) {
                d.vcid = d.issue_url;
            }
        }
        d.sub_workflow = _ticketSev2SubWF || '';
        return d;
    }

    // ===== TENTPOLE CREATION - SEPARATE CAPTURE =====
    function captureTentpoleCreation() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        // Use existing readField for input fields
        d.vcid = readField('VCID') || detectVCID() || '';
        d.intake_type = readField('Intake type (ATM)') || readField('Intake type') || '';
        d.cp_audited = readField('# of CPs QCed') || '';
        d.cp_edited = readField('# of CPs edited') || '';
        d.cp_created = readField('# of new CPs Created') || '';
        d.cp_approved = readField('# of Approved CPs') || '';
        d.runtime = readField('Runtime of a title') || '';
        d.comments = readField('Comments') || '';

        // Use existing readDrop for button-based dropdowns
        d.third_party_cps = readDrop('3rd Party CPs Present?') || readDrop('3rd Party CPs Present') || '';
        d.content_type = readDrop('Content Type') || '';
        d.asset_type = readDrop('Asset Type') || '';
        d.creator_comments = readDrop('Creator Comments') || '';
        d.creation_completed = readDrop('Creation Completed') || '';
        d.max_not_met_reason = readDrop('Max Not Met Reason') || '';

        // Task Status - multiple fallback methods
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || '';

        if (!d.task_status) {
            // All known Tentpole Creation statuses
            var tentpoleStatuses = ['ready for audits', 'creation paused - video asset missing', 'creation paused - tech issue', 'skip task due to content type', 'creation pause - waiting for tp', 'incomplete information', 'incorrectly picked', 'incorrectly assigned'];

            var allBtns = document.querySelectorAll('button');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = allBtns[b].textContent.trim();
                if (tentpoleStatuses.indexOf(btnTxt.toLowerCase()) !== -1) {
                    d.task_status = btnTxt;
                    break;
                }
            }
        }

        // Fallback: find button near "Submission Window" heading
        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' && sv !== 'Select an option' && sv !== 'Submit Task' && sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }

        return d;
    }

    // ===== TENTPOLE AUDIT - SEPARATE CAPTURE =====
    function captureTentpoleAudit() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        // Main fields
        d.vcid = readField('VCID') || detectVCID() || '';

        // Required (*) dropdowns
        d.met_max_cp = readDrop('Met Max CP?') || readDrop('Met Max CP') || '';
        d.audits_completed = readDrop('Audits Completed') || '';
        d.max_not_met_reason = readDrop('Max Not Met Reason') || '';

        // Task Status - Submission Window
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || '';

        if (!d.task_status) {
            var auditStatuses = ['ready for prepublish', 'audits on pause - waiting for third party', 'audits on pause - tech issue', 'exclude midroll - jp', 'incomplete information', 'incorrectly picked', 'incorrectly assigned'];

            var allBtns = document.querySelectorAll('button');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = allBtns[b].textContent.trim();
                if (auditStatuses.indexOf(btnTxt.toLowerCase()) !== -1) {
                    d.task_status = btnTxt;
                    break;
                }
            }
        }

        // Fallback: find button near "Submission Window" heading
        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' && sv !== 'Select an option' && sv !== 'Submit Task' && sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }

        // Capture ALL cuepoints dynamically
        d.cuepoints = [];
        var cpIndex = 1;
        var foundCP = true;

        while (foundCP) {
            var cpLabel = 'Cuepoint ' + cpIndex;
            foundCP = false;

            // Check if this cuepoint section exists on the page
            var allElements = document.querySelectorAll('h4, h3, h2, span, legend');
            for (var e = 0; e < allElements.length; e++) {
                var elText = allElements[e].textContent.trim();
                if (elText === cpLabel || elText === 'Cuepoint ' + cpIndex) {
                    foundCP = true;
                    break;
                }
            }

            if (!foundCP && cpIndex === 1) {
                // Maybe cuepoints exist but without numbered headers - check for fields directly
                var creatorField = readField('Creator Comments');
                if (creatorField || readDrop('Cue Point Status') || readDrop('CP error code')) {
                    foundCP = true;
                }
            }

            if (foundCP) {
                var cp = {};
                cp.cp_number = cpIndex;

                if (cpIndex === 1) {
                    // First cuepoint - read normally
                    cp.creator_comments = readField('Creator Comments') || readDrop('Creator Comments') || '';
                    cp.published_timestamp = readField('Published timestamp') || readField('Published Timestamp') || '';
                    cp.cue_point_status = readDrop('Cue Point Status') || '';
                    cp.cp_error_code = readDrop('CP error code') || readDrop('CP Error Code') || '';
                    cp.action_detail = readDrop('Action detail') || readDrop('Action Detail') || '';
                    cp.new_timestamp = readField('New Timestamp') || readField('New timestamp') || '';
                } else {
                    // For cuepoint 2, 3, etc. - find fields by their position/section
                    // They have the same labels but appear in different sections
                    cp.creator_comments = readFieldByIndex('Creator Comments', cpIndex) || '';
                    cp.published_timestamp = readFieldByIndex('Published timestamp', cpIndex) || readFieldByIndex('Published Timestamp', cpIndex) || '';
                    cp.cue_point_status = readDropByIndex('Cue Point Status', cpIndex) || '';
                    cp.cp_error_code = readDropByIndex('CP error code', cpIndex) || readDropByIndex('CP Error Code', cpIndex) || '';
                    cp.action_detail = readDropByIndex('Action detail', cpIndex) || readDropByIndex('Action Detail', cpIndex) || '';
                    cp.new_timestamp = readFieldByIndex('New Timestamp', cpIndex) || readFieldByIndex('New timestamp', cpIndex) || '';
                }

                d.cuepoints.push(cp);
                cpIndex++;
            }
        }

        d.task_number = readField('Task Number') || readField('Task Number (FOR ATM USE ONLY)') || '';
        d.total_cps = d.cuepoints.length;
        d.cp_audited = d.cuepoints.length.toString();

        return d;
    }


    // Helper: Read the Nth occurrence of a field label (for multiple cuepoints)
    function readFieldByIndex(labelText, index) {
        var s = labelText.toLowerCase().replace(/\s*\*\s*/g, '').replace(/\s+/g, ' ').trim();
        var labels = document.querySelectorAll('label');
        var count = 0;
        for (var i = 0; i < labels.length; i++) {
            var lt = labels[i].textContent.trim().toLowerCase().replace(/\s*\*\s*/g, '').replace(/\s+/g, ' ').trim();
            if (lt === s) {
                count++;
                if (count === index) {
                    var fid = labels[i].getAttribute('for');
                    if (fid) {
                        var inp = document.getElementById(fid);
                        if (inp && inp.value) return inp.value.trim();
                    }
                    var parent = labels[i].parentElement;
                    if (parent) {
                        var pinp = parent.querySelector('input, textarea');
                        if (pinp && pinp.value) return pinp.value.trim();
                    }
                }
            }
        }
        return '';
    }

    // Helper: Read the Nth occurrence of a dropdown label (for multiple cuepoints)
    function readDropByIndex(labelText, index) {
        var s = labelText.toLowerCase().replace(/\s*\*\s*/g, '').replace(/\s+/g, ' ').trim();
        var labels = document.querySelectorAll('label');
        var count = 0;
        for (var i = 0; i < labels.length; i++) {
            var lt = labels[i].textContent.trim().toLowerCase().replace(/\s*\*\s*/g, '').replace(/\s+/g, ' ').trim();
            if (lt === s) {
                count++;
                if (count === index) {
                    var fid = labels[i].getAttribute('for');
                    if (fid) {
                        var btn = document.getElementById(fid);
                        if (btn) {
                            var spans = btn.querySelectorAll('span');
                            for (var sp = 0; sp < spans.length; sp++) {
                                var st = spans[sp].textContent.trim();
                                if (st && st !== 'Select an option' && st.length > 0) return st;
                            }
                            var bText = btn.textContent.trim();
                            if (bText && bText !== 'Select an option') return bText;
                        }
                    }
                    // Try aria-labelledby approach
                    var lid = labels[i].id;
                    if (lid) {
                        var ariaBtn = document.querySelector('button[aria-labelledby*="' + lid + '"]');
                        if (ariaBtn) {
                            var av = ariaBtn.textContent.trim();
                            if (av && av !== 'Select an option') return av;
                        }
                    }
                }
            }
        }
        return '';
    }

        // ===== SUPER AUDIT - SEPARATE CAPTURE =====
    function captureSuperAudit() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        // Pre-filled fields (Workitem Info)
        d.title = readField('Title') || '';
        d.series_title = readField('Series') || '';
        d.season_number = readField('Season') || '';
        d.episode_number = readField('Episode') || '';
        d.vcid = readField('VCID') || detectVCID() || '';
        d.previously_published_cp = readField('Previously Published CP Timestamp') || '';
        d.last_modified_login = readField('Last Modified Date by - Login') || '';
        d.last_modified_site = readField('Last Modified Date by - Site') || '';
        d.vendor_name = readField('Vendor') || '';
        d.content_type = readField('Content Type') || '';
        d.audit_date = readField('Audit Date') || '';
        d.audit_alias = readField('Audit Alias') || '';
        d.launch_date = readField('Launch Date') || '';
        d.tier = readField('Tier') || '';

        // Submission Window - Dropdowns
        d.cue_point_status = readDrop('Cue Point Status') || '';
        d.cp_error_code = readDrop('Cue Point Error Code') || '';
        d.action_detail = readDrop('Action Detail') || '';
        d.modified_cp_timestamp = readField('Modified Cuepoint Timestamp') || '';

        // Comments
        d.comment_box = readField('Comment Box') || '';
        d.super_audit_comments = readField('Super Audit Comments') || '';

        // ★ MANDATORY FIELDS
        d.defect = readDrop('Defect') || '';
        d.error_code_sa = readDrop('Error Code') || '';

        // Task Status
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || '';

        if (!d.task_status) {
            var saStatuses = ['super audit complete', 'missing cue points', 'media central issue',
                'video asset missing', 'incorrectly picked', 'incorrectly assigned', 'incomplete information'];
            var allBtns = document.querySelectorAll('button');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = allBtns[b].textContent.trim();
                if (saStatuses.indexOf(btnTxt.toLowerCase()) !== -1) {
                    d.task_status = btnTxt;
                    break;
                }
            }
        }

        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' && sv !== 'Select an option' && sv !== 'Submit Task' && sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }

        // CP counts - each Super Audit task = 1 audited CP at 3.3 AHT
        d.cp_audited = '1';
        d.cp_edited = '0';
        d.cp_created = '0';

        return d;
    }

    // ===== STEADY STATE AUDIT - SEPARATE CAPTURE =====
    function captureSteadyStateAudit() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        // Pre-filled fields
        d.vcid = readField('vcid') || readField('VCID') || detectVCID() || '';
        d.title = readField('title') || '';
        d.series_title = readField('series title') || '';
        d.season_number = readField('season number') || '';
        d.episode_number = readField('episode number') || '';
        d.vendor_name = readField('vendor name') || '';
        d.territory = readField('territory') || '';
        d.tier = readField('tier') || '';
        d.cuepoint_id = readField('cuepoint id') || '';

        // Required (*) input fields
        d.cuepoint_timestamp = readField('cuepoint timestamp') || readField('Cuepoint Timestamp') || '';
        d.last_modified_by = readField('last modified by') || readField('Last Modified By') || '';
        d.modified_cp_timestamp = readField('Modified Cue Point Timestamp') || readField('modified cue point timestamp') || '';

        // Required (*) dropdowns
        d.cue_point_status = readDrop('Cue Point Status') || '';
        d.cp_error_code = readDrop('Cue Point Error Code') || readDrop('CP Error Code') || '';
        d.action_detail = readDrop('Action Detail') || readDrop('Action detail') || '';

        // Other fields
        d.drifted_timestamp = readField('Drifted Timestamp') || readField('drifted timestamp') || '';
        d.comment_box = readField('Comment box') || readField('comment box') || '';
        d.timesheet_sim = readField('Timesheet SIM Link') || readField('timesheet sim link') || '';
        d.vendor_alias = readField('vendor alias') || '';

        // Capture ALL cuepoints dynamically (pre-loaded on page)
        d.cuepoints = [];
        var cpIndex = 1;
        var foundCP = true;

        while (foundCP) {
            var cpLabel = 'Cuepoint ' + cpIndex;
            foundCP = false;

            var allElements = document.querySelectorAll('h4, h3, h2, span, legend');
            for (var e = 0; e < allElements.length; e++) {
                var elText = allElements[e].textContent.trim();
                if (elText === cpLabel || elText === 'Cuepoint ' + cpIndex) {
                    foundCP = true;
                    break;
                }
            }

            if (!foundCP && cpIndex === 1) {
                // Maybe only 1 cuepoint without header - check if fields exist
                if (d.cue_point_status || d.cp_error_code || d.cuepoint_timestamp) {
                    foundCP = true;
                }
            }

            if (foundCP) {
                var cp = {};
                cp.cp_number = cpIndex;

                if (cpIndex === 1) {
                    cp.cuepoint_timestamp = d.cuepoint_timestamp || '';
                    cp.cue_point_status = d.cue_point_status || '';
                    cp.cp_error_code = d.cp_error_code || '';
                    cp.action_detail = d.action_detail || '';
                    cp.modified_cp_timestamp = d.modified_cp_timestamp || '';
                } else {
                    cp.cuepoint_timestamp = readFieldByIndex('cuepoint timestamp', cpIndex) || readFieldByIndex('Cuepoint Timestamp', cpIndex) || readFieldByIndex('Cuepoint timestamp', cpIndex) || '';
                    cp.cue_point_status = readDropByIndex('Cue Point Status', cpIndex) || readDropByIndex('cue point status', cpIndex) || '';
                    cp.cp_error_code = readDropByIndex('Cue Point Error Code', cpIndex) || readDropByIndex('CP Error Code', cpIndex) || readDropByIndex('cue point error code', cpIndex) || '';
                    cp.action_detail = readDropByIndex('Action Detail', cpIndex) || readDropByIndex('Action detail', cpIndex) || readDropByIndex('action detail', cpIndex) || '';
                    cp.modified_cp_timestamp = readFieldByIndex('Modified Cue Point Timestamp', cpIndex) || readFieldByIndex('modified cue point timestamp', cpIndex) || readFieldByIndex('Modified Cue Point timestamp', cpIndex) || '';
                }

                d.cuepoints.push(cp);
                cpIndex++;
            }
        }

        d.total_cps = d.cuepoints.length;
        d.cp_audited = d.cuepoints.length.toString();

        // Task Status - Submission Window
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || '';

        if (!d.task_status) {
            var ssStatuses = ['audit complete', 'missing cue points', 'media central issue', 'video asset missing', 'originals / partner title - do not work', 'pending', 'incomplete information', 'incorrectly picked', 'incorrectly assigned'];

            var allBtns = document.querySelectorAll('button');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = allBtns[b].textContent.trim();
                if (ssStatuses.indexOf(btnTxt.toLowerCase()) !== -1) {
                    d.task_status = btnTxt;
                    break;
                }
            }
        }

        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' && sv !== 'Select an option' && sv !== 'Submit Task' && sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }

        return d;
    }

    // ===== TENTPOLE PRE-PUBLISH - SEPARATE CAPTURE =====
    function captureTentpolePrePublish() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        // Pre-filled fields
        d.vcid = readField('VCID') || detectVCID() || '';
        d.gti = readField('GTI') || '';
        d.launch_date_pst = readField('Launch date (PST)') || '';
        d.launch_date_ist = readField('Launch date IST') || '';
        d.launch_date_utc = readField('Launch date UTC') || '';
        d.series_movie_name = readField('Series/Movie name') || '';
        d.season = readField('Season') || '';
        d.episode = readField('Episode #') || '';
        d.partner = readField('Partner') || '';
        d.sku = readField('SKU') || '';
        d.territory = readField('Territory') || '';
        d.intake_type = readField('Intake type (ATM)') || '';
        d.content_type = readField('Content Type') || '';
        d.runtime = readField('Runtime of a title') || '';
        d.asset_type = readField('Asset Type') || '';

        // Required (*) fields
        d.third_party_cps = readField('3rd Party CPs Present?') || '';
        d.title_locked_status = readDrop('Title Locked Status') || '';
        d.prepublish_comments = readDrop('PrePublish Comments') || '';
        d.ticket_link = readField('Ticket Link') || '';
        d.recheck_prepub = readDrop('Recheck PrePub after CP Complete') || '';
        d.prepublish_complete = readDrop('PrePublish Complete') || '';

        // Other fields
        d.timesheet_sim = readField('Timesheet SIM Link') || '';
        d.comments = readField('Comments') || '';

        // Task Status - Submission Window
        d.task_status = readDrop('Select Task Status') || readDrop('Task Status') || '';

        if (!d.task_status) {
            var ppStatuses = ['ready for prepublish', 'prepublish complete', 'prepublish in progress', 'incomplete information', 'incorrectly picked', 'incorrectly assigned', 'pending', 'title locked', 'title unlocked'];

            var allBtns = document.querySelectorAll('button');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = allBtns[b].textContent.trim();
                if (ppStatuses.indexOf(btnTxt.toLowerCase()) !== -1) {
                    d.task_status = btnTxt;
                    break;
                }
            }
        }

        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' && sv !== 'Select an option' && sv !== 'Submit Task' && sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }
        // Production: 2.5 min per title (pre-publish check only)
        d.cp_audited = '0';
        d.cp_edited = '0';
        d.cp_created = '0';
        return d;
    }

    // ===== TICKET MANAGEMENT - SEPARATE CAPTURE =====
    function captureTicketManagement() {
        var d = {};
        d.workflow = _manualWF || detectWF();

        // Better label reader (handles asterisks, spaces, exact match)
        function readByLabelTM(labelText) {
            var s = labelText.toLowerCase()
                             .replace(/\s*\*\s*/g, '')
                             .replace(/\s+/g, ' ')
                             .trim();
            var labels = document.querySelectorAll('label');
            for (var i = 0; i < labels.length; i++) {
                var lt = labels[i].textContent.trim().toLowerCase()
                                  .replace(/\s*\*\s*/g, '')
                                  .replace(/\s+/g, ' ')
                                  .trim();
                if (lt === s) {
                    var fid = labels[i].getAttribute('for');
                    if (fid) {
                        var inp = document.getElementById(fid);
                        if (inp && inp.value) return inp.value.trim();
                    }
                    var parent = labels[i].parentElement;
                    if (parent) {
                        var pinp = parent.querySelector('input, textarea');
                        if (pinp && pinp.value) return pinp.value.trim();
                    }
                }
            }
            return '';
        }

        // Mandatory fields
        d.issue_id         = readByLabelTM('Issue ID');
        d.severity         = readByLabelTM('Severity');
        d.auto_snap        = readByLabelTM('# of auto snaps');
        d.num_titles       = readByLabelTM('# of titles');
        d.acknowledge_time = readByLabelTM('Acknowledge Time (in minutes)');

        // CP fields — EXACT match prevents '3P' field from interfering
        d.cp_created       = readByLabelTM('# of cue points created');
        d.cp_edited        = readByLabelTM('# of cue points edited');
        d.cp_audited       = readByLabelTM('# of cue points audited');

        // Optional fields
        d.vcids            = readByLabelTM('VCIDs');
        d.comments         = readByLabelTM('Comments');

        // Use Issue ID as vcid
        d.vcid = d.issue_id || d.vcids || '';

        // Task Status
        d.task_status = readDrop('Select Task Status') ||
                        readDrop('Task Status') || '';

        if (!d.task_status) {
            var headings = document.querySelectorAll('h3 span, h3');
            for (var h = 0; h < headings.length; h++) {
                if (headings[h].textContent.trim() === 'Submission Window') {
                    var section = headings[h].parentElement;
                    for (var up = 0; up < 5; up++) {
                        if (!section) break;
                        var sBtn = section.querySelectorAll('button[aria-expanded]');
                        for (var sb = 0; sb < sBtn.length; sb++) {
                            var sv = sBtn[sb].textContent.trim();
                            if (sv && sv !== 'Select Task Status' &&
                                sv !== 'Select an option' &&
                                sv !== 'Submit Task' &&
                                sv.length < 60) {
                                d.task_status = sv;
                                break;
                            }
                        }
                        if (d.task_status) break;
                        section = section.parentElement;
                    }
                    break;
                }
            }
        }

        return d;
    }

    // ===== CLICK LISTENER =====
    var _manualWF = '';
    var _ticketSev2SubWF = '';
    var _isFetching = false;
    var _summaryDateVal = '';

    // ★ Detect a No-AHT Submission Window status (Incorrectly Picked / Incorrectly Assigned / Incomplete Information)
    function naDetectStatus() {
        var list = ['incorrectly picked', 'incorrectly assigned', 'incomplete information'];
        function hit(s) { s = (s || '').trim().toLowerCase(); for (var i = 0; i < list.length; i++) if (s === list[i]) return true; return false; }
        var heads = document.querySelectorAll('h3 span, h3, label, span');
        for (var h = 0; h < heads.length; h++) {
            if ((heads[h].textContent || '').trim().replace(/\s*\*+$/, '') !== 'Submission Window') continue;
            var sec = heads[h].parentElement;
            for (var up = 0; up < 5 && sec; up++) {
                var bs = sec.querySelectorAll('button, [role="combobox"], select');
                for (var b = 0; b < bs.length; b++) {
                    var v = bs[b].tagName === 'SELECT' ? (bs[b].options[bs[b].selectedIndex] || {}).text : bs[b].textContent;
                    if (hit(v)) return (v || '').trim();
                }
                sec = sec.parentElement;
            }
        }
        var all = document.querySelectorAll('button[aria-expanded], button[aria-labelledby]');
        for (var k = 0; k < all.length; k++) { if (hit(all[k].textContent)) return all[k].textContent.trim(); }
        return '';
    }



    // ★ Workflow grouping (shared by the Summary table and the Ops Consistency fetch snapshot)
    function actGroupRecs(data) {
        var groups = {};
        data.forEach(function (r) {
            var wf = r.workflow || 'Unknown';
            var key = wf;

            if (wf.toLowerCase().indexOf('ticket') !== -1 &&
                wf.toLowerCase().indexOf('sev') !== -1 && r.sub_workflow) {
                key = wf + ' (' + r.sub_workflow + ')';
            }

            if (!groups[key]) {
                groups[key] = {
                    tasks: 0,
                    aud11: 0,
                    aud33: 0,
                    edited: 0,
                    created: 0,
                    depth: 0,
                    halfTasks: 0,
                    prePub: 0,
                    titles: 0,
                    prodMin: 0
                };
            }

            groups[key].tasks++;
            groups[key].prodMin += calcProdMin(r);
            if (isTicketRec(r)) return;   // Ticket: captured only, CPs not counted
            if (isGenVAudit(r)) { if (!isNoAHTStatus(r.task_status)) groups[key].aud33 += parseInt(r.cp_audited) || 0; return; }

            // Audit CPs use the SAME rules as the Today cards (countAudit11 / countAudit33),
            // so every row (Backfill, Sev 2 sub-workflows, ...) and the totals always match.
            if (ssrTitleLevel(r)) { if (!isNoAHTStatus(r.task_status)) groups[key].titles = (groups[key].titles || 0) + 1; return; }   // Recheck = titles only
            groups[key].aud11 += countAudit11([r]);
            groups[key].aud33 += countAudit33([r]);

            var cpA = parseInt(r.cp_audited) || 0;
            var cpE = parseInt(r.cp_edited) || 0;
            var cpC = parseInt(r.cp_created) || 0;
            var wfLower = wf.toLowerCase();
            var status = (r.task_status || '').toLowerCase().trim();

            if (isNoAHTStatus(r.task_status)) {
                return;
            }

            // ★ File is Perfect WITH audited CPs: audits are already counted above (A 1.1 / A 3.3)
            //   and timed in prodMin, so it is not a 0.5 task
            if (isFilePerfectAudited(r)) {
                return;
            }

            // ★ Creation - Steady State Recheck (Submission Window based)
            if (isSSRrec(r) && ssrGroup(r)) {
                if (calcProdMinBase(r) === AHT_ZERO_CP) { groups[key].halfTasks += 1; return; }
                if (ssrIsDepth(r)) {
                    groups[key].depth += 1;
                    groups[key].edited += cpE;
                } else {
                    groups[key].edited += cpE;
                    groups[key].created += cpC;
                }
                return;
            }

            if (isWorkflowHalfStatus(r.task_status, r.workflow) ||
                isZeroCPStatus(r.task_status)) {
                groups[key].halfTasks += 1;
                return;
            }

            if (wfLower.indexOf('backfill') !== -1) {
                if (isBackfillDepth(r)) {
                    groups[key].depth += 1;
                    groups[key].edited += cpE;   // edits on a depth task still count at 2.7
                } else if (r.depth_adding !== 'yes' &&
                    cpA === 0 && cpE === 0 && cpC === 0 &&
                    status === 'made changes based on sop') {
                    groups[key].halfTasks += 1;
                } else {
                    groups[key].edited += cpE;
                    groups[key].created += cpC;
                }
                return;
            }

            if (wfLower.indexOf('pre-publish') !== -1 ||
                wfLower.indexOf('prepublish') !== -1) {
                groups[key].prePub += 1;
                return;
            }

            if (wfLower.indexOf('ticket') !== -1 &&
                wfLower.indexOf('sev') !== -1 &&
                r.sub_workflow &&
                r.sub_workflow.toLowerCase() === 'steady state recheck') {

                var comment_ss = (r.comments || '').toLowerCase().trim();
                var depthComments = [
                    'required max depth met - cue point added',
                    'required min depth met - cue point added',
                    'required min depth not met - cue point added',
                    'required min depth not met - no action',
                    'required max depth not met - no action'
                ];
                var zeroFiveComments = [
                    'required max depth met - no action',
                    'required max depth met - cue point removed',
                    'incorrectly assigned',
                    'tech issue'
                ];

                var isDepth = false;
                for (var d = 0; d < depthComments.length; d++) {
                    if (comment_ss.indexOf(depthComments[d]) !== -1) {
                        isDepth = true;
                        break;
                    }
                }

                if (isDepth) {
                    groups[key].depth += 1;
                } else if (cpC === 0 && cpE === 0 && cpA === 0) {
                    var isHalf = false;
                    for (var z = 0; z < zeroFiveComments.length; z++) {
                        if (comment_ss.indexOf(zeroFiveComments[z]) !== -1) {
                            isHalf = true;
                            break;
                        }
                    }
                    if (isHalf) {
                        groups[key].halfTasks += 1;
                    } else {
                        groups[key].created += cpC;
                    }
                } else {
                    groups[key].created += cpC;
                }
                return;
            }

            // (audits are counted above)
            groups[key].edited += cpE;
            groups[key].created += cpC;
        });

        return groups;
    }

    // ★ Ops Consistency rows (module level so the fetch snapshot uses the same matching)
    function ocRowIndex(w) {
        w = String(w || '').toLowerCase();
        if (w.indexOf('ticket') !== -1) return 6;                 // Ticket Management
        if (w.indexOf('recheck') !== -1) return 7;                // Steady State Recheck
        if (w.indexOf('backfill') !== -1) return 0;
        if (w.indexOf('creation') !== -1 && w.indexOf('steady state') !== -1) return 1;
        if (w.indexOf('wall') !== -1) return 2;
        if (w.indexOf('steady state audit') !== -1) return 3;
        if (w.indexOf('tentpole') !== -1 && w.indexOf('audit') !== -1) return 4;
        if (w.indexOf('tentpole') !== -1 && w.indexOf('creation') !== -1) return 5;
        if (w.indexOf('tentpole') !== -1 && (w.indexOf('pre-publish') !== -1 || w.indexOf('prepublish') !== -1)) return 8;
        return -1;
    }
    function ocCountsFor(dayData) {
        var g = actGroupRecs(dayData), vol = [0,0,0,0,0,0,0,0,0], half = [0,0,0,0,0,0,0,0,0];
        Object.keys(g).forEach(function (k) {
            var i = ocRowIndex(k); if (i < 0 || i === 6 || i === 7) return;
            vol[i] += g[k].aud11 + g[k].aud33 + g[k].edited + g[k].created + (i === 8 ? (g[k].prePub || 0) : 0);   // ★ Pre-publish: each task = 1
            half[i] += g[k].halfTasks;
        });
        // Ticket Management & Steady State Recheck are title / ticket level: each task = 1 title
        (dayData || []).forEach(function (r) {
            var i = ocRowIndex(r.workflow || '');
            if (i !== 7) return;            // Ticket Management (6) is entered manually
            if (isNoAHTStatus(r.task_status)) return;
            half[i] += 1;
        });
        var genv = 0;
        (dayData || []).forEach(function (r) { if (isGenVAudit(r) && !isNoAHTStatus(r.task_status)) genv += parseInt(r.cp_audited) || 0; });
        return { vol: vol, half: half, genv: genv, v: 3, pp: 1 };
    }


    // ★ Ticket Management manual entry (Ops Consistency)
    function ocTicketManual(iso) {
        try {
            var a = JSON.parse(localStorage.getItem('act_oc_ticket_manual') || '{}'); var v = a[iso] || {};
            var aud = parseInt(v.aud) || 0, edit = parseInt(v.edit) || 0, cre = parseInt(v.cre) || 0;
            if (!aud && !edit && !cre && parseInt(v.cps)) cre = parseInt(v.cps) || 0;   // older single "cps" value
            return { aud: aud, edit: edit, cre: cre, cps: aud + edit + cre, tickets: parseInt(v.tickets) || 0 };
        } catch (e) { return { aud: 0, edit: 0, cre: 0, cps: 0, tickets: 0 }; }
    }
    function ocSaveTicketManual(iso, vals) {
        var a = {}; try { a = JSON.parse(localStorage.getItem('act_oc_ticket_manual') || '{}'); } catch (e) {}
        var cur = a[iso] || {};
        Object.keys(vals).forEach(function (k) { cur[k] = Math.max(0, parseInt(vals[k]) || 0); });
        delete cur.cps;
        a[iso] = cur;
        localStorage.setItem('act_oc_ticket_manual', JSON.stringify(a));
    }
    function ocRedrawSummary(msg) {
        var body = document.getElementById('act-body');
        if (body) { var st = body.scrollTop; renderSummary(body); body.scrollTop = st; }
        try { refreshStats(); } catch (e) {}
        if (msg) toast(msg, 'ok');
    }
    // Popup with Audited / Edited / Created boxes for Ticket Management/Gen V Volume CPs
    function ocOpenTicketCPs(iso) {
        var old = document.getElementById('oc-tk-pop'); if (old) old.remove();
        var m = ocTicketManual(iso);
        var pop = document.createElement('div');
        pop.id = 'oc-tk-pop';
        pop.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.35);z-index:2147483647;display:flex;align-items:center;justify-content:center;font-family:Arial,sans-serif;';
        function box(k, label, v) {
            return '<label style="display:flex;justify-content:space-between;align-items:center;gap:10px;margin:6px 0;font-size:12px;color:#333;">' + label +
                '<input type="number" min="0" data-k="' + k + '" value="' + v + '" style="width:70px;padding:4px;font-size:12px;text-align:center;border:1px solid #667eea;border-radius:5px;"></label>';
        }
        pop.innerHTML = actH('<div style="background:#fff;border-radius:10px;padding:14px 16px;width:250px;box-shadow:0 10px 30px rgba(0,0,0,.3);">' +
            '<div style="font-weight:bold;font-size:13px;margin-bottom:4px;color:#333;">\u270E Ticket Management/Gen V CPs</div>' +
            '<div style="font-size:10px;color:#777;margin-bottom:6px;">3.5 min per CP \u2022 ' + iso + '</div>' +
            box('aud', '\uD83D\uDD0D Audited', m.aud) + box('edit', '\u270F\uFE0F Edited', m.edit) + box('cre', '\u2728 Created', m.cre) +
            '<div style="display:flex;gap:8px;margin-top:10px;">' +
            '<button id="oc-tk-save" style="flex:1;padding:6px;border:none;border-radius:6px;background:#667eea;color:#fff;font-weight:bold;cursor:pointer;">Save</button>' +
            '<button id="oc-tk-cancel" style="flex:1;padding:6px;border:1px solid #ccc;border-radius:6px;background:#fff;cursor:pointer;">Cancel</button>' +
            '</div></div>');
        pop.addEventListener('click', function (e) { e.stopPropagation(); if (e.target === pop) pop.remove(); });
        pop.addEventListener('keydown', function (e) { e.stopPropagation(); });
        document.body.appendChild(pop);
        document.getElementById('oc-tk-cancel').onclick = function (e) { e.stopPropagation(); pop.remove(); };
        document.getElementById('oc-tk-save').onclick = function (e) {
            e.stopPropagation();
            var vals = {};
            pop.querySelectorAll('input[data-k]').forEach(function (i) { vals[i.getAttribute('data-k')] = i.value; });
            ocSaveTicketManual(iso, vals);
            pop.remove();
            ocRedrawSummary('\u270E Ticket Management/Gen V CPs saved');
        };
    }
    window._ocOpenTicketCPs = ocOpenTicketCPs;
    function ocAttachTicketInputs() {
        document.querySelectorAll('.oc-tk-in').forEach(function (inp) {
            if (inp._ocBound) return; inp._ocBound = true;
            inp.addEventListener('click', function (e) { e.stopPropagation(); });
            inp.addEventListener('keydown', function (e) { e.stopPropagation(); if (e.key === 'Enter') inp.blur(); });
            inp.addEventListener('change', function () {
                var v = {}; v[inp.getAttribute('data-k')] = inp.value;
                ocSaveTicketManual(inp.getAttribute('data-d'), v);
                ocRedrawSummary('\u270E Ticket Management/Gen V updated');
            });
        });
        document.querySelectorAll('.oc-tk-cps').forEach(function (b) {
            if (b._ocBound) return; b._ocBound = true;
            b.addEventListener('click', function (e) { e.stopPropagation(); e.preventDefault(); ocOpenTicketCPs(b.getAttribute('data-d')); });
        });
    }
    // Manual Ticket/Gen V CPs for a list of records' dates (for the Audited / Edited / Created cards)
    function ocManualForRecs(records) {
        var days = {}, o = { aud: 0, edit: 0, cre: 0 };
        (records || []).forEach(function (r) { if (r && r.date) days[r.date] = true; });
        Object.keys(days).forEach(function (d) {
            var x = String(d).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (!x) return;
            var m = ocTicketManual(x[3] + '-' + ('0' + x[2]).slice(-2) + '-' + ('0' + x[1]).slice(-2));
            o.aud += m.aud; o.edit += m.edit; o.cre += m.cre;
        });
        return o;
    }

    // ★ OPS CONSISTENCY: read "Total Task Time (min)" from Aux Status Associate Metrics
    var OC_METRICS_KEY = 'act_oc_metrics';
    function ocKey(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
    function ocLocalISO(d) { d = d || new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
    function ocGetMetrics() { try { return JSON.parse(localStorage.getItem(OC_METRICS_KEY) || '{}'); } catch (e) { return {}; } }
    function ocCellText(el) { return String(el ? (el.innerText || el.textContent || '') : '').replace(/\s+/g, ' ').trim(); }
    function ocSaveMetrics(dateISO, map) {
            var all = ocGetMetrics();
        var changed = JSON.stringify(all[dateISO] || {}) !== JSON.stringify(map);
        all[dateISO] = map;
        localStorage.setItem(OC_METRICS_KEY, JSON.stringify(all));
        localStorage.setItem(OC_METRICS_KEY + '_ts', String(Date.now()));
        // remember how many tasks were submitted when this time was fetched
        try {
            var _dp = dateISO.split('-'), _dk = (+_dp[2]) + '/' + (+_dp[1]) + '/' + _dp[0];
            var _cnt = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_cnt') || '{}');
            var _day = getData().filter(function (r) { return r.date === _dk; });
            _cnt[dateISO] = _day.length;
            localStorage.setItem(OC_METRICS_KEY + '_cnt', JSON.stringify(_cnt));
            var _snap = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_snap') || '{}');
            var _c = ocCountsFor(_day), _n = new Date();
            _c.at = ('0' + _n.getHours()).slice(-2) + ':' + ('0' + _n.getMinutes()).slice(-2);
            _snap[dateISO] = _c;
            localStorage.setItem(OC_METRICS_KEY + '_snap', JSON.stringify(_snap));
        } catch (e) {}
        return { date: dateISO, map: map, changed: changed };
    }
    function ocReadMetricsTable() {
        var dateISO = '';
        var inputs = document.querySelectorAll('input');
        for (var q = 0; q < inputs.length; q++) {
            var mv = (inputs[q].value || '').trim().match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
            if (mv) { dateISO = mv[1] + '-' + ('0' + mv[2]).slice(-2) + '-' + ('0' + mv[3]).slice(-2); break; }
        }
        if (!dateISO) dateISO = ocLocalISO();
        var tables = document.querySelectorAll('table');
        var headIdx = null;
        for (var ti = 0; ti < tables.length; ti++) {
            var heads = tables[ti].querySelectorAll('th');
            var swIdx = -1, ttIdx = -1;
            for (var hi = 0; hi < heads.length; hi++) {
                var ht = ocKey(ocCellText(heads[hi]));
                if (swIdx < 0 && ht.indexOf('subworkflow') === 0) swIdx = hi;
                if (ttIdx < 0 && ht.indexOf('totaltasktime') === 0) ttIdx = hi;
            }
            if (swIdx >= 0 && ttIdx >= 0) headIdx = { sw: swIdx, tt: ttIdx };
            if (!headIdx) continue;
            // sticky-header tables have no body rows, so keep the header positions for the next table
            var rows = tables[ti].querySelectorAll('tbody tr'), map = {}, n = 0;
            for (var ri = 0; ri < rows.length; ri++) {
                var cells = rows[ri].querySelectorAll('td, th');
                if (cells.length <= Math.max(headIdx.sw, headIdx.tt)) continue;
                var sw = ocCellText(cells[headIdx.sw]);
                var tv = parseFloat(ocCellText(cells[headIdx.tt]).replace(/,/g, ''));
                if (sw && !isNaN(tv)) { var k = ocKey(sw); map[k] = (map[k] || 0) + tv; n++; }
            }
            if (!n) continue;
            return ocSaveMetrics(dateISO, map);
        }
        return null;
    }
    function ocRerenderSummary() {
        try { updateBadge(); refreshStats(); } catch (e) {}   // top cards always = TODAY
        try { if (typeof _summaryDateVal !== 'undefined') { var c = document.querySelector('#act-sum-body, #act-content, #act-body'); if (c && c.innerHTML.indexOf('Ops Consistency') !== -1) renderSummary(c); } } catch (e) {}
    }
    var _ocFetchUntil = 0;
    function ocScheduleMetricsRead() {
        // wait until the new numbers are loaded: keep reading for 15s after Fetch Metrics
        _ocFetchUntil = Date.now() + 15000;
        var first = true;
        var iv = setInterval(function () {
            var r = ocReadMetricsTable();
            if (r && (r.changed || first)) {
                var parts = Object.keys(r.map).map(function (k) { return k + ': ' + r.map[k].toFixed(2); });
                toast('\u{1F4CB} Ops Consistency synced (' + r.date + ') ' + parts.join(' | '), 'ok');
                ocRerenderSummary();
                first = false;
            }
            if (Date.now() > _ocFetchUntil) {
                clearInterval(iv);
                if (first) toast('\u26A0 Could not read Total Task Time / Sub Workflow from Associate Metrics', 'warn');
            }
        }, 1500);
    }
    // (auto background sync removed - Ops Consistency updates only when Fetch Metrics is clicked)
    // ★ Keep SHIFT STATUS boxes up to date: re-read the Associate Metrics table whenever it is on screen
    setInterval(function () {
        try {
            if (_isFetching) return;
            var agg = statusScrapeAndProcess();
            if (agg && (agg.available > 0 || agg['break'] > 0 || agg.lunch > 0 || agg.completedTasks > 0)) {
                var cats = statusCalculateCategories(agg); if (!cats) return;
                var prev = getStoredStatusData() || {};
                var data = { availableUsed: cats.availableUsed, availableRemaining: cats.availableRemaining, breakTime: cats.breakTime,
                    lunchTime: cats.lunchTime, breakLunchTotal: cats.breakLunchTotal, nptTime: cats.nptTime, currentStatus: cats.currentStatus,
                    taskTime: cats.taskTime, completedTasks: cats.completedTasks, lastFetched: Date.now() };
                var changed = ['availableRemaining', 'breakTime', 'lunchTime', 'nptTime', 'currentStatus'].some(function (k) { return String(prev[k]) !== String(data[k]); });
                if (!changed) return;
                saveStoredStatusData(data);
                statusUpdateBoxes(data);
                var nptData = JSON.parse(localStorage.getItem('atm_tracker_npt') || '{}');
                nptData[actTodayKey()] = Math.round(cats.nptTime);
                localStorage.setItem('atm_tracker_npt', JSON.stringify(nptData));
                try { refreshStats(); } catch (e) {}
            }
        } catch (e) {}
    }, 30000);



    // =====================================================================
    // ★ LIVE ASSOCIATE METRICS (background, no Fetch button)
    //   1. Listens (read-only) to the data ATM itself loads. When it sees a response
    //      that contains per-sub-workflow "Total Task Time", it saves it for Ops Consistency
    //      and remembers that request.
    //   2. Every 60 s (and 8 s after each Submit) it quietly repeats that same request,
    //      so the table stays up to date without anyone clicking Fetch Metrics.
    //   If ATM's data cannot be recognised, nothing breaks: Fetch Metrics still works.
    // =====================================================================
    var OC_LIVE_REQ_KEY = 'act_oc_live_req';
    var _ocLiveLast = 0, _ocLiveBusy = false;
    function ocLiveOn() { var a = 0; try { a = +localStorage.getItem('act_oc_live_at') || 0; } catch (e) {} return Date.now() - a < 3 * 60000; }
    function ocMyAlias() {
        var a = '';
        try { if (typeof unsafeWindow !== 'undefined' && unsafeWindow.ATM && unsafeWindow.ATM.getOperatorAlias) a = unsafeWindow.ATM.getOperatorAlias(); } catch (e) {}
        if (!a) try { var el = document.querySelector('[data-testid="user-alias"], .user-alias, .operator-alias'); if (el) a = (el.textContent || '').trim(); } catch (e) {}
        return String(a || '').toLowerCase();
    }
    // Find rows like { subWorkflow: 'Creation - Backfill', totalTaskTime: 79.28, login: 'srivenkt' } anywhere in a JSON reply
    function ocParseMetricsJSON(obj) {
        var map = {}, n = 0, me = ocMyAlias(), seen = 0;
        function keyOf(o, test) { for (var k in o) { if (o.hasOwnProperty(k) && test(ocKey(k))) return k; } return null; }
        (function walk(o, depth) {
            if (!o || depth > 8 || seen > 20000) return;
            seen++;
            if (Array.isArray(o)) { for (var i = 0; i < o.length; i++) walk(o[i], depth + 1); return; }
            if (typeof o !== 'object') return;
            var swK = keyOf(o, function (k) { return k === 'subworkflow' || k === 'subworkflowname'; });
            var ttK = keyOf(o, function (k) { return k.indexOf('totaltasktime') === 0 || k === 'tasktime' || k === 'tasktimemin' || k === 'totaltaskminutes'; });
            if (swK && ttK && typeof o[swK] === 'string') {
                var lgK = keyOf(o, function (k) { return k === 'login' || k === 'alias' || k === 'operatoralias' || k === 'operator' || k === 'userlogin'; });
                if (!me || !lgK || String(o[lgK]).toLowerCase() === me) {
                    var v = parseFloat(String(o[ttK]).replace(/,/g, ''));
                    if (!isNaN(v)) {
                        if (v > 1440 * 2) v = v / 60;   // looks like seconds → minutes
                        var k = ocKey(o[swK]); map[k] = (map[k] || 0) + v; n++;
                    }
                }
                return;
            }
            for (var p in o) { if (o.hasOwnProperty(p) && typeof o[p] === 'object') walk(o[p], depth + 1); }
        })(obj, 0);
        return n ? map : null;
    }
    function ocLiveApply(map, why) {
        var r = ocSaveMetrics(ocLocalISO(), map);
        _ocLiveLast = Date.now();
        try { localStorage.setItem('act_oc_live_at', String(_ocLiveLast)); } catch (e) {}
        if (r.changed) { ocRerenderSummary(); try { GM_setValue('tpLiveChanged', Date.now()); } catch (e) {} }
        var el = document.getElementById('oc-live-flag');
        if (el) el.textContent = '\u25CF Live';
    }
    function ocLiveInspect(url, text, req) {
        if (!text || text.length < 20 || text.length > 5000000) return;
        var c = text.charAt(0); if (c !== '{' && c !== '[') return;
        if (!/task.?time/i.test(text) || !/sub.?workflow/i.test(text)) return;
        var obj; try { obj = JSON.parse(text); } catch (e) { return; }
        var map = ocParseMetricsJSON(obj);
        if (!map) return;
        if (req && req.url) { try { localStorage.setItem(OC_LIVE_REQ_KEY, JSON.stringify(req)); } catch (e) {} }
        ocLiveApply(map, 'sniff');
    }
    (function ocLiveHook() {
        var win = window;
        try { if (typeof unsafeWindow !== 'undefined' && unsafeWindow) win = unsafeWindow; } catch (e) {}
        try {
            if (typeof win.fetch === 'function' && !win.__ocLiveFetch) {
                var of = win.fetch; win.__ocLiveFetch = true;
                win.fetch = function (input, init) {
                    var p = of.apply(this, arguments);
                    try {
                        var url = typeof input === 'string' ? input : (input && input.url) || '';
                        var method = (init && init.method) || (input && input.method) || 'GET';
                        var body = init && typeof init.body === 'string' ? init.body : null;
                        var headers = {};
                        try { var h = (init && init.headers) || {}; if (h.forEach) h.forEach(function (v, k) { headers[k] = v; }); else for (var k in h) headers[k] = h[k]; } catch (e) {}
                        p.then(function (res) {
                            try { res.clone().text().then(function (tx) { ocLiveInspect(url, tx, { kind: 'fetch', url: url, method: method, body: body, headers: headers }); }).catch(function () {}); } catch (e) {}
                        }).catch(function () {});
                    } catch (e) {}
                    return p;
                };
            }
            var X = win.XMLHttpRequest;
            if (X && !X.prototype.__ocLive) {
                X.prototype.__ocLive = true;
                var oo = X.prototype.open, os = X.prototype.send, oh = X.prototype.setRequestHeader;
                X.prototype.open = function (m, u) { this.__ocReq = { kind: 'xhr', method: m, url: u, headers: {} }; return oo.apply(this, arguments); };
                X.prototype.setRequestHeader = function (k, v) { try { if (this.__ocReq) this.__ocReq.headers[k] = v; } catch (e) {} return oh.apply(this, arguments); };
                X.prototype.send = function (b) {
                    var x = this;
                    try { if (x.__ocReq) x.__ocReq.body = typeof b === 'string' ? b : null; } catch (e) {}
                    x.addEventListener('load', function () {
                        try { if (x.responseType === '' || x.responseType === 'text') ocLiveInspect(x.__ocReq && x.__ocReq.url, x.responseText, x.__ocReq); } catch (e) {}
                    });
                    return os.apply(this, arguments);
                };
            }
        } catch (e) { console.warn('[ATM Tracker] live metrics listener unavailable', e); }
    })();
    // Repeat the remembered request quietly (today's date)
    function ocLivePoll() {
        if (_ocLiveBusy) return;
        var req = null; try { req = JSON.parse(localStorage.getItem(OC_LIVE_REQ_KEY) || 'null'); } catch (e) {}
        if (!req || !req.url) return;
        var today = ocLocalISO(), todaySlash = today.replace(/-/g, '/');
        function fixDate(s) {
            if (!s) return s;
            return String(s).replace(/\d{4}-\d{2}-\d{2}/g, today).replace(/\d{4}\/\d{2}\/\d{2}/g, todaySlash)
                            .replace(/\d{4}%2F\d{2}%2F\d{2}/gi, encodeURIComponent(todaySlash));
        }
        _ocLiveBusy = true;
        var url = fixDate(req.url), body = fixDate(req.body);
        try {
            var win = (typeof unsafeWindow !== 'undefined' && unsafeWindow) ? unsafeWindow : window;
            var x = new win.XMLHttpRequest();
            x.open(req.method || 'GET', url, true);
            x.withCredentials = true;
            try { Object.keys(req.headers || {}).forEach(function (k) { if (!/^(content-length|host|cookie)$/i.test(k)) x.setRequestHeader(k, req.headers[k]); }); } catch (e) {}
            x.onloadend = function () { _ocLiveBusy = false; };
            x.send(body || null);   // the response is picked up by the listener above
        } catch (e) { _ocLiveBusy = false; }
    }
    setInterval(ocLivePoll, 60000);
    setTimeout(ocLivePoll, 5000);

    function setupClickListener() {
        document.addEventListener('click', function (e) {
            var btn = e.target.closest ? e.target.closest('button') : (e.target.tagName === 'BUTTON' ? e.target : null);
            if (!btn) return;
            var txt = norm(btn.textContent).toLowerCase();
            if (txt.indexOf('fetch metrics') !== -1 && (e.isTrusted || window._ocUserFetch)) { window._ocUserFetch = false; ocScheduleMetricsRead(); }
            // ★ Pause Task: freeze the task timer
            if (txt === 'pause task' && !btn.disabled && btn.getAttribute('aria-disabled') !== 'true') {
                if (actSetPaused(true)) toast('\u23F8 Timer paused', 'info');
            }
            // ★ Resume Task: continue a paused timer, or start one if none is running
            if (txt === 'resume task' && !btn.disabled && btn.getAttribute('aria-disabled') !== 'true') {
                var _actR = getAct();
                if (_actR && _actR.ts && _actR.paused) { actSetPaused(false); toast('\u25B6 Timer resumed', 'info'); }
                else if (!_actR || !_actR.ts) {
                    var _wfR = _manualWF || detectWF();
                    setAct({ st: now(), ts: Date.now(), wf: _wfR });
                    startTimer();
                    toast('\u23F1 Timer started! (' + _wfR + ')', 'info');
                }
            }
            if (txt === 'get task') {
                if (_bfDepthOn) bfSetDepth(false);
                // ★ NEW: Timer starts ONLY when "Task acquired successfully" green notification appears
                // Uses MutationObserver to watch for the success notification in the DOM
                var _taskObserver = new MutationObserver(function(mutations) {
                    for (var mi = 0; mi < mutations.length; mi++) {
                        var mutation = mutations[mi];
                        // Check added nodes for the success notification
                        for (var ni = 0; ni < mutation.addedNodes.length; ni++) {
                            var node = mutation.addedNodes[ni];
                            if (node.nodeType !== 1) continue; // skip non-element nodes
                            var nodeText = (node.textContent || '').toLowerCase().trim();
                            // Check if this node contains "task acquired successfully"
                            if (nodeText.indexOf('task acquired successfully') !== -1 ||
                                nodeText.indexOf('task acquired') !== -1) {
                                // ✅ Green notification found - START TIMER NOW
                                _taskObserver.disconnect();
                                clearTimeout(_taskObserverTimeout);
                                var wf = _manualWF || detectWF();
                                if (wf === 'Unknown') {
                                    var retryCount = 0;
                                    var retryInterval = setInterval(function() {
                                        retryCount++;
                                        var retryWf = detectWF();
                                        if (retryWf !== 'Unknown' || retryCount >= 5) {
                                            clearInterval(retryInterval);
                                            if (retryWf !== 'Unknown') {
                                                var act = getAct();
                                                if (act) act.wf = retryWf;
                                                setAct(act);
                                                // toast('🎯 Workflow detected: ' + retryWf, 'info');
                                                showWorkflowNotification(retryWf);
                                            }
                                        }
                                    }, 1000);
                                }
                                setAct({ st: now(), ts: Date.now(), wf: wf });
                                startTimer();
                                toast('\u23F1 Timer started! (' + wf + ')', 'info');
                                checkSev2Reminder();   // ← ADD THIS LINE
                                showWorkflowNotification(wf);
                                return;
                            }
                            // Check for "no tasks available" type messages
                            if (nodeText.indexOf('no tasks available') !== -1 ||
                                nodeText.indexOf('no task available') !== -1 ||
                                nodeText.indexOf('queue is empty') !== -1 ||
                                nodeText.indexOf('no more tasks') !== -1) {
                                _taskObserver.disconnect();
                                clearTimeout(_taskObserverTimeout);
                                toast('\u26A0 No tasks available! Timer not started.', 'warn');
                                return;
                            }
                        }
                        // Also check for attribute/text changes (notification becoming visible)
                        if (mutation.type === 'characterData' || mutation.type === 'attributes') {
                            var targetText = (mutation.target.textContent || '').toLowerCase().trim();
                            if (targetText.indexOf('task acquired successfully') !== -1 ||
                                targetText.indexOf('task acquired') !== -1) {
                                _taskObserver.disconnect();
                                clearTimeout(_taskObserverTimeout);
                                var wf2 = _manualWF || detectWF();
                                setAct({ st: now(), ts: Date.now(), wf: wf2 });
                                startTimer();
                                toast('\u23F1 Timer started! (' + wf2 + ')', 'info');
                                showWorkflowNotification(wf2);
                                checkSev2Reminder();
                                return;
                            }
                        }
                    }
                });
                // Observe the entire document body for new nodes (notifications are dynamically injected)
                _taskObserver.observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true });
                // Safety timeout: stop observing after 15 seconds if no notification appears
                var _taskObserverTimeout = setTimeout(function() {
                    _taskObserver.disconnect();
                    // Final fallback: scan page one last time for the notification
                    var allEls = document.querySelectorAll('div, span, p, [role="alert"], [role="status"]');
                    var found = false;
                    for (var k = 0; k < allEls.length; k++) {
                        var elText = (allEls[k].textContent || '').toLowerCase().trim();
                        if (elText.length < 100 && (elText.indexOf('task acquired successfully') !== -1 || elText.indexOf('task acquired') !== -1)) {
                            found = true;
                            break;
                        }
                    }
                    if (found) {
                        var wf3 = _manualWF || detectWF();
                        setAct({ st: now(), ts: Date.now(), wf: wf3 });
                        startTimer();
                        toast('\u23F1 Timer started! (' + wf3 + ')', 'info');
                        showWorkflowNotification(wf3);
                        checkSev2Reminder();   // ← ADD THIS LINE
                    } else {
                        toast('\u26A0 No task notification detected. Timer not started.', 'warn');
                    }
                }, 15000);
            }


            if (txt === 'submit task' || txt === 'submit') {
                if (btn.disabled || btn.getAttribute('aria-disabled') === 'true') return;
                setTimeout(ocLivePoll, 8000);   // ★ live metrics refresh after submit

                // ★ NO-AHT STOP: Incorrectly Picked / Incorrectly Assigned / Incomplete Information
                // These tasks usually have no VCID / CPs, so the normal checks below blocked the save
                // and the timer kept running. Stop the timer and save the task here (0 AHT).
                // The next "Get Task" starts a fresh timer as usual.
                var _noAhtSt = naDetectStatus();
                if (_noAhtSt) {
                    var _naAct = getAct();
                    var _naPre = {};
                    try { _naPre = capture() || {}; } catch (e) { _naPre = {}; }
                    setTimeout(function () {
                        var _naAll = getData();
                        var _naEnd = now();
                        var _naDur = 'N/A';
                        if (_naAct && _naAct.ts) { var _naMs = actElapsedMs(_naAct); _naDur = Math.floor(_naMs / 60000) + 'm ' + Math.floor((_naMs % 60000) / 1000) + 's'; }
                        var _naWF = _manualWF || (_naAct && _naAct.wf && _naAct.wf !== 'Unknown' ? _naAct.wf : detectWF());
                        _naAll.push(Object.assign({}, _naPre, {
                            id: Date.now(), date: today(), timestamp: _naEnd,
                            start_time: (_naAct && _naAct.st) ? _naAct.st : _naEnd, end_time: _naEnd,
                            duration: _naDur, workflow: _naWF, task_status: _noAhtSt, type: 'auto'
                        }));
                        save(_naAll); clrAct();
                        if (_tInt) { clearInterval(_tInt); _tInt = null; }
                        var _naEl = document.getElementById('act-timer'); if (_naEl) _naEl.style.display = 'none';
                        refresh();
                        toast('\u23F9 Timer stopped \u2022 ' + _noAhtSt + ' \u2022 ' + _naDur, 'ok');
                    }, 400);
                    return;
                }


                // --- STAGE 1: REAL-TIME DOM FIELD CHECKING ---
                // ★ NEW: Determine current workflow EARLY to decide if we skip mandatory check
                var currentWF = _manualWF || detectWF() || '';
                var currentWFLower = currentWF.toLowerCase();

                // ★ NEW: Skip mandatory field check for Tentpole Audit & Ticket Management (non-Sev)
                var skipMandatoryCheck = (
                    (currentWFLower.indexOf('tentpole') !== -1 && currentWFLower.indexOf('audit') !== -1) ||
                    (currentWFLower.indexOf('ticket management') !== -1 && currentWFLower.indexOf('sev') === -1)
                );

                if (!skipMandatoryCheck) {
                    var validationFailed = false;
                    var missingLabels = [];

                document.querySelectorAll('label').forEach(function (lbl) {
                    var labelText = lbl.textContent || '';
                    if (labelText.indexOf('*') !== -1) {
                        var val = '';
                        var fid = lbl.getAttribute('for');

                        // Check input by ID (standard)
                        if (fid) {
                            var inputEl = document.getElementById(fid);
                            if (inputEl) val = inputEl.value;
                        }
                        // Check input in parent
                        if (!val && lbl.parentElement) {
                            var fallbackInput = lbl.parentElement.querySelector('input, textarea, select');
                            if (fallbackInput) val = fallbackInput.value;
                        }

                        // Check dropdown button with aria-labelledby (original method)
                        if (!val && lbl.parentElement) {
                            var dropBtn = lbl.parentElement.querySelector('button[aria-labelledby]');
                            if (dropBtn) {
                                var btnText = norm(dropBtn.textContent).toLowerCase();
                                if (btnText && btnText !== 'select an option' && btnText !== 'select task status' && btnText !== 'select team status') {
                                    val = btnText;
                                }
                            }
                        }

                        // Check dropdown button by matching aria-labelledby with label's for + "-label"
                        if (!val && fid) {
                            var allBtns = document.querySelectorAll('button[aria-labelledby]');
                            for (var ab = 0; ab < allBtns.length; ab++) {
                                var ariaLbl = allBtns[ab].getAttribute('aria-labelledby') || '';
                                if (ariaLbl.indexOf(fid + '-label') !== -1) {
                                    var abText = norm(allBtns[ab].textContent).toLowerCase();
                                    if (abText && abText !== 'select an option' && abText !== 'select task status' && abText !== 'select team status') {
                                        val = abText;
                                        break;
                                    }
                                }
                            }
                        }

                        if (!val || !val.trim()) {
                            validationFailed = true;
                            var cleanLabel = labelText.replace(/\s*\*+/g, '').trim();
                            missingLabels.push(cleanLabel || 'Required Field');
                        }
                    }
                });

                if (validationFailed) {
                    toast('\u26A0 Value is missing! Pls check: ' + missingLabels.join(', '), 'warn');
                    return;
                }
                }


                // Proceed with normal script extraction if validation clears successfully
                var pre;
                if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('audit') !== -1) {
                    pre = captureTentpoleAudit();
                } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('creation') !== -1) {
                    pre = captureTentpoleCreation();
                } else if (currentWF.toLowerCase().indexOf('ticket management') !== -1 && currentWF.toLowerCase().indexOf('sev') === -1) {
                    pre = captureTicketManagement();
                } else if (currentWF.toLowerCase().indexOf('ticket') !== -1) {
                    pre = captureTicketMgmt();
                } else if (currentWF.toLowerCase().indexOf('steady state') !== -1 && currentWF.toLowerCase().indexOf('audit') !== -1) {
                    pre = captureSteadyStateAudit();
                } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && (currentWF.toLowerCase().indexOf('pre-publish') !== -1 || currentWF.toLowerCase().indexOf('prepublish') !== -1)) {
                    pre = captureTentpolePrePublish();
                } else if (currentWF.toLowerCase().indexOf('super audit') !== -1) {
                    pre = captureSuperAudit();
                } else if (currentWF.toLowerCase().indexOf('steady state recheck') !== -1) {
                    pre = captureSSR();
                } else {
                    pre = capture();
                }
                var act = getAct();

                setTimeout(function () {

                    var post;
                    if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('audit') !== -1) {
                        post = captureTentpoleAudit();
                    } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('creation') !== -1) {
                        post = captureTentpoleCreation();
                    } else if (currentWF.toLowerCase().indexOf('ticket management') !== -1 && currentWF.toLowerCase().indexOf('sev') === -1) {
                        post = captureTicketManagement();
                    } else if (currentWF.toLowerCase().indexOf('ticket') !== -1) {
                        post = captureTicketMgmt();
                    } else if (currentWF.toLowerCase().indexOf('steady state') !== -1 && currentWF.toLowerCase().indexOf('audit') !== -1) {
                        post = captureSteadyStateAudit();
                    } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('prepublish') !== -1) {
                        post = captureTentpolePrePublish();
                    } else if (currentWF.toLowerCase().indexOf('super audit') !== -1) {
                        post = captureSuperAudit();
                    } else if (currentWF.toLowerCase().indexOf('steady state recheck') !== -1) {
                        post = captureSSR();
                    } else {
                        post = capture();
                    }
                    var fin = {};
                    Object.keys(pre).forEach(function (k) {
                        if (pre[k]) fin[k] = pre[k];
                        // Keep arrays (cuepoints) from pre even if post is empty
                        if (Array.isArray(pre[k]) && pre[k].length > 0) fin[k] = pre[k];
                    });
                    Object.keys(post).forEach(function (k) {
                        if (post[k] && !fin[k]) fin[k] = post[k];
                        // If post has a better array, use it
                        if (Array.isArray(post[k]) && post[k].length > 0 && (!fin[k] || !fin[k].length)) fin[k] = post[k];
                    });

                    // ★ Validate Sub-Workflow selection for Ticket Mgmt Sev2
                    if (currentWF.toLowerCase().indexOf('ticket') !== -1 &&
                        currentWF.toLowerCase().indexOf('sev') !== -1) {
                        // ★ Sub-workflow is optional now: Gen V Audits ON = 'Audits', otherwise 'Tickets'
                        if (!_ticketSev2SubWF) fin.sub_workflow = fin.sub_workflow || 'Tickets';
                    }


                    // Ticket Mgmt: validate required (*) fields only
                    if (currentWF.toLowerCase().indexOf('ticket') !== -1 &&
                        currentWF.toLowerCase().indexOf('ticket management') === -1) {
                        if (!fin.issue_url) { toast('⚠ Issue URL is required!', 'warn'); return; }
                        if (!fin.acknowledge_time) { toast('⚠ Acknowledge Time is required!', 'warn'); return; }
                        if (!fin.vcid || fin.vcid.length < 3) { fin.vcid = fin.issue_url; }
                    } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('creation') !== -1) {
                        // Tentpole Creation: validate required (*) fields
                        if (!fin.vcid) { toast('\u26A0 VCID is required!', 'warn'); return; }
                        if (!fin.cp_edited && !fin.cp_created && !fin.cp_audited) { toast('\u26A0 CP values are required!', 'warn'); return; }
                    } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && currentWF.toLowerCase().indexOf('audit') !== -1) {
                        // Tentpole Audit: validate VCID and cuepoints
                    } else if (currentWF.toLowerCase().indexOf('tentpole') !== -1 && (currentWF.toLowerCase().indexOf('pre-publish') !== -1 || currentWF.toLowerCase().indexOf('prepublish') !== -1)) {
                        // Tentpole PrePublish: validate VCID and cuepoints
                        if (!fin.vcid) { toast('\u26A0 VCID is required!', 'warn'); return; }
                        if (!fin.title_locked_status) { toast('\u26A0 Title Locked Status is required!', 'warn'); return; }
                        if (!fin.prepublish_complete) { toast('\u26A0 PrePublish Complete is required!', 'warn'); return; }
                    } else if (currentWF.toLowerCase().indexOf('ticket management') !== -1 && currentWF.toLowerCase().indexOf('sev') === -1) {
                        // Ticket Management: validate VCID and cuepoints
                    } else if (currentWF.toLowerCase().indexOf('steady state') !== -1 && currentWF.toLowerCase().indexOf('audit') !== -1) {
                        // Steady State Audit: validate VCID and cuepoints
                        if (!fin.vcid) { toast('\u26A0 VCID is required!', 'warn'); return; }
                        if (!fin.cuepoints || fin.cuepoints.length === 0) { toast('\u26A0 No cuepoints found!', 'warn'); return; }
                    } else if (currentWF.toLowerCase().indexOf('super audit') !== -1) {
                        // Super Audit: validate mandatory fields
                        if (!fin.vcid) { toast('\u26A0 VCID is required!', 'warn'); return; }
                        if (!fin.defect || fin.defect === 'Select an option') { toast('\u26A0 Defect is required!', 'warn'); return; }
                        if (!fin.error_code_sa || fin.error_code_sa === 'Select an option') { toast('\u26A0 Error Code is required!', 'warn'); return; }
                    } else if (currentWF.toLowerCase().indexOf('steady state recheck') !== -1) {
                        // Creation - Steady State Recheck: VCID needed; CP fields may be empty on 0.5 / No-AHT tasks
                        if (!fin.vcid) { toast('\u26A0 No VCID detected!', 'warn'); return; }
                    } else {
                        // Original validation for Creation/Wall-E/Backfill/Steady State
                        if (!fin.vcid) { toast('\u26A0 No VCID detected!', 'warn'); return; }
                        if (!fin.cp_audited && !fin.cp_edited && !fin.cp_created) { toast('\u26A0 No CP values!', 'warn'); return; }
                    }
                    // ★ MANDATORY: Submission Window (task_status) is required for ALL workflows
                    // FIX: Default task_status for Tentpole Audit if page navigated away
                    // ★ FIX: If task_status empty for Tentpole Audit, try pre-capture first
                    if (!fin.task_status &&
                        currentWF.toLowerCase().indexOf('tentpole') !== -1 &&
                        currentWF.toLowerCase().indexOf('audit') !== -1) {

                    // Priority 1: Use pre-capture task_status (captured BEFORE page navigated)
                        if (pre.task_status) {
                            fin.task_status = pre.task_status;
                        }
                    // Priority 2: Only default if we have VCID + cuepoints (task was clearly submitted)
                        else if (fin.vcid && fin.cuepoints && fin.cuepoints.length > 0) {
                            fin.task_status = 'Ready for PrePublish';
                        }
                    }
                    if (!fin.task_status) { toast('\u26A0 Submission Window is mandatory! Please select a Task Status.', 'warn'); return; }
                    // ★ Creation - Steady State Recheck: the Submission Window must be one of its real options
                    if (currentWF.toLowerCase().indexOf('steady state recheck') !== -1 &&
                        currentWF.toLowerCase().indexOf('ticket') === -1 &&
                        !(ssrInList(SSR_DEPTH_OPTIONS, fin.task_status) || ssrInList(SSR_HALF_OPTIONS, fin.task_status) || ssrInList(SSR_NO_AHT_OPTIONS, fin.task_status))) {
                        toast('\u26A0 Submission Window is mandatory! Please select a Task Status (got: ' + fin.task_status + ').', 'warn');
                        return;
                    }
                    var all = getData();
                    var last = all[all.length - 1];
                    if (last && last.vcid === fin.vcid && (Date.now() - last.id) < 15000) return;
                    var end = now();
                    var start = (act && act.st) ? act.st : end;
                    var dur = 'N/A';
                    if (act && act.ts) { var ms = actElapsedMs(act); dur = Math.floor(ms / 60000) + 'm ' + Math.floor((ms % 60000) / 1000) + 's'; }
                    if (_manualWF) fin.workflow = _manualWF;
                    else if (act && act.wf && act.wf !== 'Unknown') fin.workflow = act.wf;
                    if (fin.vcid && fin.vcid.trim().length > 5 && all.length > 0) { var lastRecord = all[all.length - 1]; if (lastRecord && lastRecord.vcid === fin.vcid) { toast('\u26A0\uFE0F Duplicate VCID skipped: ' + fin.vcid + ' (same as previous task)', 'warn'); clrAct(); refresh(); return; } }
                    var _isBF = (fin.workflow || '').toLowerCase().indexOf('backfill') !== -1;
                    if (_isBF) fin.depth_adding = _bfDepthOn ? 'yes' : 'no';   // ★ Depth Adding toggle state
                    all.push(Object.assign({}, fin, { id: Date.now(), date: today(), timestamp: end, start_time: start, end_time: end, duration: dur, type: 'auto' }));
                    save(all); clrAct();
                    if (_isBF && BF_DEPTH_RESET_AFTER_SAVE) bfSetDepth(false);   // next task starts with Depth Adding OFF
                    refresh();
                    var tCount = all.filter(function (r) { return r.date === today(); }).length;
                    toast('\u2705 #' + tCount + ' saved \u2022 ' + fin.workflow + (_isBF && fin.depth_adding === 'yes' ? ' \u2022 Depth Adding' : '') + ' \u2022 ' + dur, 'ok');
                }, 400);
            }
        }, true);
    }

    // showWorkflowNotification() is called when a task is acquired but was never defined (it threw a ReferenceError)
    function showWorkflowNotification(wf) { /* intentionally empty - the 'Timer started' toast already shows the workflow */ }

    // ===== TIMER =====
    var _tInt = null;
    function startTimer() {
        var el = document.getElementById('act-timer');
        if (!el) return;
        var act = getAct();
        if (!act || !act.ts) { el.style.display = 'none'; if (_tInt) { clearInterval(_tInt); _tInt = null; } return; }
        el.style.display = 'none';   // ★ timer is shown in TaskPulse now
        function tick() {
            var ms = actElapsedMs(getAct() || act);
            var h = Math.floor(ms / 3600000);
            var m = Math.floor((ms % 3600000) / 60000);
            var s = Math.floor((ms % 60000) / 1000);
            var tv = document.getElementById('act-tv');
            if (tv) {
                tv.textContent = (h > 0 ? (h < 10 ? '0' + h : h) + ':' : '') + (m < 10 ? '0' + m : m) + ':' + (s < 10 ? '0' + s : s);
                if (ms > 600000) tv.style.color = '#ff4444';
                else if (ms > 300000) tv.style.color = '#ffaa00';
                else tv.style.color = '#00ffaa';
            }
            try { actLiveVarTick(ms); } catch (e) {}
        }
        tick();
        if (_tInt) clearInterval(_tInt);
        _tInt = setInterval(tick, 1000);
    }


    // ★ LIVE TASK VARIANCE (under the timer): compares the running task time with
    //   (CPs typed on the page) x (workflow benchmark AHT) - no submit / Fetch needed.
    function actLiveCPs() {
        function n(lbl) { var v = parseInt(readField(lbl)); return isNaN(v) ? 0 : v; }
        var a = n('# of cue points audited') || n('# of CPs QCed');
        var e = n('# of cue points edited') || n('# of CPs edited');
        var c = n('# of cue points created') || n('# of new CPs Created');
        return { a: a, e: e, c: c, total: a + e + c };
    }
    // ★ Benchmark per Ops Consistency row (same order as ocRowIndex)
    var OC_BENCH_LIST = [3.51, 4.03, 2.58, 2.80, 2.66, 3.52, 3.5, 6.00, 1.13];
    var OC_NAME_LIST = ['Creation - Backfill', 'Creation - Steady State', 'Creation - Wall-E', 'Steady State Audit',
        'Tentpole Audits', 'Tentpole Creation', 'Ticket Management/Gen V', 'Steady State Recheck', 'Tentpole Pre-publish'];
    function actDurMin(d) {
        var x = String(d || ''), mm = x.match(/(\d+)\s*m/), ss = x.match(/(\d+)\s*s/);
        return (mm ? parseInt(mm[1]) : 0) + (ss ? parseInt(ss[1]) : 0) / 60;
    }
    function actLiveBench(wf) {
        var i = ocRowIndex(wf);
        if (i < 0) return null;
        var unit = (i === 7) ? 'title' : (i === 8) ? 'task' : 'CP';
        return { idx: i, b: OC_BENCH_LIST[i], unit: unit, ticket: i === 6, name: OC_NAME_LIST[i] };
    }
    // Workflow totals for TODAY (same numbers as the Ops Consistency row) before the running task
    function actLiveWorkflowTotals(idx) {
        var iso = ocLocalISO(), dk = today();
        var day = getData().filter(function (r) { return r.date === dk; });
        var cnt = 0, time = 0, src = 'timers';
        var snapAll = {}, cntAll = {}, tm = null;
        try { snapAll = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_snap') || '{}'); cntAll = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_cnt') || '{}'); } catch (e) {}
        tm = ocGetMetrics()[iso];
        var sn = snapAll[iso], atmT = null;
        if (tm && sn && sn.vol) {
            Object.keys(tm).forEach(function (k) {
                var hit = idx === 6 ? (k.indexOf('ticket') !== -1 || k.indexOf('genv') !== -1) : (ocRowIndex(k) === idx);
                if (hit) atmT = (atmT || 0) + (Number(tm[k]) || 0);
            });
        }
        var later = day;
        if (atmT !== null) {
            // ATM time + counts at the last fetch, then tasks submitted after it (timer + counts)
            var v = sn.vol.length === 7 ? sn.vol.slice(0, 6).concat([0, 0, sn.vol[6]]) : sn.vol;
            var h = sn.half.length === 7 ? sn.half.slice(0, 6).concat([0, 0, sn.half[6]]) : sn.half;
            cnt = (v[idx] || 0) + (h[idx] || 0) + (idx === 6 ? (sn.genv || 0) : 0);
            time = atmT; src = 'ATM';
            later = day.slice(cntAll[iso] || 0);
        }
        var lc = ocCountsFor(later);
        cnt += (lc.vol[idx] || 0) + (lc.half[idx] || 0) + (idx === 6 ? (lc.genv || 0) : 0);
        later.forEach(function (r) { if (ocRowIndex(r.workflow) === idx) time += actDurMin(r.duration); });
        if (idx === 6) { var m = ocTicketManual(iso); cnt += m.cps + m.tickets; }
        return { cnt: cnt, time: time, src: src, at: (sn && sn.at) || '' };
    }
    function actLiveVarTick(ms) {
        var box = document.getElementById('act-live-var'); if (!box) return;
        var act = getAct();
        var wf = _manualWF || (act && act.wf && act.wf !== 'Unknown' ? act.wf : detectWF());
        var bn = actLiveBench(wf);
        if (!bn) { box.style.display = 'none'; return; }
        var spent = ms / 60000, count, label;
        if (bn.unit === 'CP') {
            var cp = actLiveCPs(); count = cp.total;
            label = count + ' CP' + (count === 1 ? '' : 's') + ' \u00d7 ' + bn.b;
            if (count === 0) { count = 1; label = (bn.ticket ? '1 ticket' : '1 UWT') + ' \u00d7 ' + bn.b; }
        } else { count = 1; label = '1 ' + bn.unit + ' \u00d7 ' + bn.b; }
        function ms2(x) { var s = Math.round(Math.abs(x) * 60); return Math.floor(s / 60) + 'm ' + ('0' + (s % 60)).slice(-2) + 's'; }
        // This task
        var allowed = count * bn.b, diff = allowed - spent;
        // Whole workflow today (incl. this running task)
        var wt = actLiveWorkflowTotals(bn.idx);
        var wCnt = wt.cnt + count, wTime = wt.time + spent;
        var wAht = wTime / wCnt, wVar = wAht - bn.b, wPct = wVar / bn.b * 100, wDiff = wCnt * bn.b - wTime;
        box.style.display = 'block';
        var ok = diff >= 0, wok = wDiff >= 0;
        var G = '#00e676', R = '#ff5252', M = '#8b93b8';
        function row(lbl, val, c, b) {
            return '<div style="display:flex;justify-content:space-between;gap:12px;padding:1px 0;">' +
                '<span style="color:' + M + ';">' + lbl + '</span>' +
                '<span style="color:' + (c || '#fff') + ';font-weight:' + (b ? '700' : '600') + ';">' + val + '</span></div>';
        }
        function sec(title, inner) {
            return '<div style="margin-top:6px;padding:6px 8px;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.08);border-radius:8px;">' +
                '<div style="font-size:8px;letter-spacing:1px;color:#00ffaa;font-weight:700;margin-bottom:3px;text-transform:uppercase;">' + title + '</div>' + inner + '</div>';
        }
        box.innerHTML = actH(
            sec('\uD83C\uDFAF This task',
                row('Target', label + ' = ' + ms2(allowed)) +
                row(ok ? 'Time left' : 'Time over', ms2(diff), ok ? G : R, true)) +
            sec(bn.name + ' \u2022 today',
                (function () {
                    // Before this task (only submitted tasks)
                    if (!wt.cnt) return row('Before this task', 'no tasks yet', M);
                    var bA = wt.time / wt.cnt, bV = bA - bn.b, bP = bV / bn.b * 100;
                    return row('Before this task (' + wt.cnt + ')', (bV >= 0 ? '+' : '') + bV.toFixed(2) + ' \u2022 ' + (bP >= 0 ? '+' : '') + bP.toFixed(1) + '%', bV <= 0 ? G : R);
                })() +
                '<div style="margin:3px 0 2px;padding:3px 6px;border-radius:6px;background:' + (wok ? 'rgba(0,230,118,.12)' : 'rgba(255,82,82,.12)') + ';">' +
                    '<div style="font-size:8px;color:' + M + ';">\uD83D\uDCE4 If you submit now (' + wCnt + ')</div>' +
                    '<div style="display:flex;justify-content:space-between;gap:12px;">' +
                        '<span style="color:#fff;font-weight:600;">Expected variance</span>' +
                        '<span style="color:' + (wok ? G : R) + ';font-weight:800;font-size:11px;">' + (wVar >= 0 ? '+' : '') + wVar.toFixed(2) + ' \u2022 ' + (wPct >= 0 ? '+' : '') + wPct.toFixed(1) + '%</span>' +
                    '</div>' +
                    '<div style="display:flex;justify-content:space-between;gap:12px;"><span style="color:' + M + ';">Expected AHT</span><span style="color:#fff;">' + wAht.toFixed(2) + ' / ' + bn.b.toFixed(2) + '</span></div>' +
                '</div>' +
                row('\u2705 Extra time for next task', wok ? ms2(wDiff) : '0m 00s', wok ? G : M, wok) +
                row('\u26A1 Be faster in next task', wok ? '0m 00s' : ms2(wDiff), wok ? M : R, !wok)) +
            '<div style="margin-top:4px;font-size:8px;color:#666;text-align:right;">' +
                (wt.src === 'ATM' ? '\u25CF Associate Metrics' + (wt.at ? ' ' + wt.at : '') + ' + timer' : '\u25CB Task timers \u2022 fetch for ATM time') + '</div>');
    }
    // ===== TOAST =====
    function toast(msg, type) {
        var old = document.getElementById('act-toast');
        if (old) old.remove();
        var bg = { ok: 'linear-gradient(135deg,#00c853,#009624)', warn: 'linear-gradient(135deg,#ff6d00,#e65100)', info: 'linear-gradient(135deg,#667eea,#764ba2)' };
        var n = document.createElement('div');
        n.id = 'act-toast';
        actCss(n, 'position:fixed;bottom:90px;right:20px;background:' + (bg[type] || bg.info) + ';color:#fff;padding:12px 18px;border-radius:10px;z-index:2147483646;font-weight:bold;font-size:12px;max-width:350px;box-shadow:0 6px 25px rgba(0,0,0,0.4);font-family:Arial,sans-serif;');
        n.textContent = msg;
        document.body.appendChild(n);
        setTimeout(function () { if (n.parentNode) { n.style.opacity = '0'; n.style.transition = 'opacity .3s'; setTimeout(function () { if (n.parentNode) n.remove(); }, 300); } }, 3500);
    }

    // ===== REFRESH =====

    function refresh() { updateBadge(); startTimer(); try { statusUpdateBoxes(getStoredStatusData()); } catch (e) {} var p = document.getElementById('act-panel'); if (p && p.classList.contains('open')) { refreshStats(); showTab(_tab); } }
    function updateBadge() { var b = document.getElementById('act-badge'); if (b) b.textContent = getData().filter(function (r) { return r.date === today(); }).length; }

    // ===== TOP BAR REMOVED - Workflow selector moved to panel =====
    function updateTopBar() { /* removed - no-op */ }

    // ===== STATS =====
    function refreshStats() {
        var tdAll = getData().filter(function (r) { return r.date === today(); });
        var td = noTicket(tdAll);   // Ticket tasks: captured, not counted
        var _tkM = ocManualForRecs(tdAll.length ? tdAll : [{ date: today() }]);
        var _gvA = tdAll.reduce(function (s, r) { return s + ((isGenVAudit(r) && !isNoAHTStatus(r.task_status)) ? (parseInt(r.cp_audited) || 0) : 0); }, 0);
        var audit11 = countAudit11(td);
        var audit33 = countAudit33(td);
        var depthCount = countDepthAdding(td);
        var depthCPs = getDepthAddingCPs(td);
        var prePublishCount = countPrePublish(td);
        var zeroCPCount = countZeroCPTasks(td);
        var prodMin = calcTotalProdMin(td.length ? td : [{ date: today(), workflow: 'Ticket Management' }]);
        currentProdMin = prodMin;
        var npt = getTodayNPT();
        var totalProd = prodMin;
        var shiftTarget = getTodayShift();
        var workingMin = Math.max(0, shiftTarget - npt);
        var prodPercent = calcProdPct(prodMin, shiftTarget, npt).toFixed(1);

        // Edited count — exclude 0.5 and No AHT tasks
        var e2 = td.reduce(function (s, r) {
            if (isZeroCPStatus(r.task_status) ||
                isWorkflowHalfStatus(r.task_status, r.workflow) ||
                isNoAHTStatus(r.task_status)) {
                return s;
            }
            return s + (parseInt(r.cp_edited) || 0);
        }, 0);

        // Created count — exclude 0.5, No AHT, and depth adding tasks
        var c = td.reduce(function (s, r) {
            if (isZeroCPStatus(r.task_status) ||
                isWorkflowHalfStatus(r.task_status, r.workflow) ||
                isNoAHTStatus(r.task_status)) {
                return s;
            }
            // Exclude Creation - Steady State Recheck 0.5 tasks from Created count
            if (isSSRrec(r) && calcProdMinBase(r) === AHT_ZERO_CP) return s;
            // Exclude Steady State Recheck 0.5 tasks from Created count
            var wf = (r.workflow || '').toLowerCase();
            if (wf.indexOf('ticket') !== -1 && wf.indexOf('sev') !== -1) {
                var subWF = (r.sub_workflow || '').toLowerCase();
                if (subWF === 'steady state recheck') {
                    var cpC = parseInt(r.cp_created) || 0;
                    var cpE = parseInt(r.cp_edited) || 0;
                    var cpA = parseInt(r.cp_audited) || 0;
                    var comment = (r.comments || '').toLowerCase().trim();

                    // 0.5 task comments — don't add to Created
                    var zeroFiveComments = [
                        'required max depth met - no action',
                        'required max depth met - cue point removed',
                        'incorrectly assigned',
                        'tech issue'
                    ];
                    if (cpC === 0 && cpE === 0 && cpA === 0) {
                        for (var z = 0; z < zeroFiveComments.length; z++) {
                            if (comment.indexOf(zeroFiveComments[z]) !== -1) {
                                return s;
                            }
                        }
                    }
                }
            }
            return s + (parseInt(r.cp_created) || 0);
        }, 0) - depthCPs;

        var el = document.getElementById('act-stats');
        if (el) el.innerHTML =
            actH(// ===== ROW 1 =====
            '<div class="as"><div class="v" style="color:#667eea;">' + tdAll.length + '</div><div class="l">🎯 Tasks</div></div>' +
            '<div class="as"><div class="v" style="color:#2979ff;">' + (audit11 + audit33 + _gvA + _tkM.aud) + '</div><div class="l">🔍 Audited</div></div>' +
            '<div class="as"><div class="v" style="color:#00c853;">' + (e2 + _tkM.edit) + '</div><div class="l">✏️ Edited</div></div>' +
            '<div class="as"><div class="v" style="color:#ffab00;">' + (c + _tkM.cre) + '</div><div class="l">✨ Created</div></div>' +
            '<div class="as"><div class="v" style="color:#e040fb;">' + prePublishCount + '</div><div class="l">📋 PP</div></div>' +

            // ===== ROW 2 =====
            '<div class="as"><div class="v" style="color:#FF8A80;">' + zeroCPCount + '</div><div class="l">⚠ Unworked Titles</div></div>' +
            // ★ UTILIZATION button: Task Time / (Shift - 60 Break&Lunch - NPT)
            (function () {
                var u = actUtilFor(td, todayISO(), shiftTarget, npt);
                window._actUtilInfo = u;
                return '<div class="as" id="util-box" onclick="window._actShowUtil()" style="cursor:pointer;" title="Click for details">' +
                    '<div class="v" style="color:#00897B;">' + u.pct.toFixed(1) + '%</div>' +
                    '<div class="l">\u{1F4C8} Utilization</div>' +
                '</div>';
            })() +
            // ★ NPT (display only - auto-filled from Associate Metrics)
            '<div class="as" id="npt-box">' +
                '<div class="v" id="npt-display" style="color:#FF9800;">' + npt + '</div>' +
                '<div class="l">📝 NPT</div>' +
            '</div>' +
            // ★ TOTAL PROD (same style as all boxes)
            '<div class="as">' +
                '<div class="v" id="total-prod-value" style="color:#4CAF50;">' + totalProd.toFixed(1) + '</div>' +
                '<div class="l">⏱ Total Prod</div>' +
            '</div>' +
            // ★ PROD % (same style as all boxes)
            '<div class="as" onclick="openShiftInput()" style="cursor:pointer;">' +
                '<div class="v" id="prod-percent-value" style="color:#2196F3;">' + prodPercent + '%</div>' +
                '<div class="l">📊 ' + (shiftTarget / 60) + 'h | Prod %</div>' +
            '</div>');
    }



    // ★ Utilization % = Task Time / (Shift 480 - NPT) x 100  (480 = 540 login - 60 Break & Lunch)
    function actUtilFor(dayRecs, iso, shift, npt) {
        var BL = 0, taskMin = 0, src = 'task timers';   // 480 shift already excludes 60 min Break & Lunch (540 login)
        var m = null;
        try { m = ocGetMetrics()[iso]; } catch (e) {}
        if (m && Object.keys(m).length) {
            Object.keys(m).forEach(function (k) { taskMin += Number(m[k]) || 0; });
            src = 'Associate Metrics';
        } else {
            (dayRecs || []).forEach(function (r) {
                var d = String(r.duration || ''), mm = d.match(/(\d+)\s*m/), ss = d.match(/(\d+)\s*s/);
                if (mm || ss) taskMin += (mm ? parseInt(mm[1]) : 0) + (ss ? parseInt(ss[1]) : 0) / 60;
            });
        }
        shift = Number(shift) || 480; npt = Number(npt) || 0;
        var avail = Math.max(0, shift - BL - npt);
        var pct = avail > 0 ? Math.min(100, (taskMin / avail) * 100) : 0;
        return { pct: pct, taskMin: taskMin, avail: avail, shift: shift, npt: npt, bl: BL, src: src };
    }
    window._actShowUtil = function () {
        var u = window._actUtilInfo; if (!u) return;
        toast('\u{1F4C8} Utilization ' + u.pct.toFixed(1) + '% = Task Time ' + u.taskMin.toFixed(1) + ' min \u00f7 ' + u.avail +
              ' min (Shift ' + u.shift + ' - NPT ' + u.npt + ') \u2022 from ' + u.src, 'info');
    };

    // ===== TABS =====
    var _tab = 'today';
    function showTab(t) {
        _tab = t;
        document.querySelectorAll('.act-tab').forEach(function (el) {
            el.classList.toggle('on', el.dataset.t === t);
        });
        var cal = document.getElementById('act-cal');
        if (cal) cal.style.display = (t === 'calendar') ? 'flex' : 'none';


        var body = document.getElementById('act-body');
        if (t === 'today') renderRecs(body, 'today');
        else if (t === 'calendar') renderCal();
        else if (t === 'summary') renderSummary(body);
        else renderExp(body);
    }


    function renderRecs(c, scope) {
        var data = getData();
        if (scope === 'today') data = data.filter(function (r) { return r.date === today(); });
        if (!data.length) { c.innerHTML = actH('<div style="text-align:center;padding:50px 20px;"><div style="font-size:42px;margin-bottom:10px;opacity:.5;">\uD83C\uDFAC</div><div style="font-size:13px;color:#888;font-weight:bold;">No tasks yet</div></div>'); return; }
        renderList(c, data);
    }


    function renderCal() {
        var dateFrom = document.getElementById('act-cal-date').value;
        var dateTo = document.getElementById('act-cal-date-to').value;
        var body = document.getElementById('act-body');
        if (!dateFrom) { body.innerHTML = actH('<div style="text-align:center;padding:40px;color:#aaa;font-size:12px;">Select a date range above</div>'); return; }
        if (!dateTo) dateTo = dateFrom;

        // Helper to convert ISO date string "yyyy-mm-dd" to timestamp
        function isoToTS(isoStr) {
            var p = isoStr.split('-');
            return new Date(parseInt(p[0]), parseInt(p[1]) - 1, parseInt(p[2])).getTime();
        }

        // Helper to convert record date "d/m/yyyy" to timestamp
        function recToTS(recDate) {
            var p = recDate.split('/');
            return new Date(parseInt(p[2]), parseInt(p[1]) - 1, parseInt(p[0])).getTime();
        }

        // Helper to convert record date "d/m/yyyy" to ISO "yyyy-mm-dd"
        function recToISO(recDate) {
            var p = recDate.split('/');
            var dd = parseInt(p[0]);
            var mm = parseInt(p[1]);
            var yy = p[2];
            return yy + '-' + (mm < 10 ? '0' + mm : mm) + '-' + (dd < 10 ? '0' + dd : dd);
        }

        var fromTS = isoToTS(dateFrom);
        var toTS = isoToTS(dateTo);

        // Filter records in range
        var allData = getData();
        var data = allData.filter(function (r) {
            if (!r.date) return false;
            var parts = r.date.split('/');
            if (parts.length !== 3) return false;
            var rTS = recToTS(r.date);
            return rTS >= fromTS && rTS <= toTS;
        });

        if (!data.length) { body.innerHTML = actH('<div style="text-align:center;padding:40px;color:#aaa;">No records for selected range</div>'); return; }

        var uniqueDates = [];
        var dateSet = {};
        data.forEach(function (r) {
            if (!dateSet[r.date]) { dateSet[r.date] = true; uniqueDates.push(r.date); }
        });
        var numDays = uniqueDates.length;

        var totalTasks = data.length;
        var _cd = noTicket(data);   // Ticket tasks: captured, not counted
        var _cM = ocManualForRecs(data);
        var _cG = data.reduce(function (s, r) { return s + ((isGenVAudit(r) && !isNoAHTStatus(r.task_status)) ? (parseInt(r.cp_audited) || 0) : 0); }, 0);
        var audit11 = countAudit11(_cd) + _cG + _cM.aud;
        var audit33 = countAudit33(_cd);
        var ed = _cd.reduce(function (s, r) { return s + (parseInt(r.cp_edited) || 0); }, 0) + _cM.edit;
        var depthCount = countDepthAdding(_cd);
        var depthCPs = getDepthAddingCPs(_cd);
        var cr = _cd.reduce(function (s, r) { return s + (parseInt(r.cp_created) || 0); }, 0) - depthCPs + _cM.cre;
        var prePublishCount = countPrePublish(data);
        var zeroCPCount = countZeroCPTasks(data);
        var prodMin = calcTotalProdMin(data);

        var totalNPT = 0;
        var totalWorking = 0;
        var pctSum = 0;
        uniqueDates.forEach(function (dateStr) {
            var isoDate = recToISO(dateStr);
            var ds = dayStats(data.filter(function (r) { return r.date === dateStr; }), isoDate);
            totalNPT += ds.npt;
            totalWorking += ds.working;
            pctSum += ds.pct;
        });

        // ★ Recheck titles + average Utilization (days with ATM task time) for the date range
        var calTitles = 0, utilSum = 0, utilDays = 0;
        uniqueDates.forEach(function (dateStr) {
            var iso = recToISO(dateStr), dd = data.filter(function (r) { return r.date === dateStr; });
            var dc = actDayCounts(dd, iso, dayStats(dd, iso));
            calTitles += dc.titles || 0;
            if (dc.util !== null) { utilSum += dc.util; utilDays++; }
        });
        var calUtilAvg = utilDays ? (utilSum / utilDays).toFixed(1) + '%' : '-';
        var totalProd = prodMin;
        var avgProd = numDays > 0 ? (totalProd / numDays).toFixed(1) : '0.0';
        // Average of the daily % (not total / days)
        var avgPercent = numDays > 0 ? (pctSum / numDays).toFixed(1) : '0.0';
        var avgTasks = numDays > 0 ? (totalTasks / numDays).toFixed(1) : '0';

        var summary = '<div style="background:linear-gradient(135deg,#667eea,#764ba2);border-radius:12px;padding:14px;margin-bottom:12px;color:#fff;">' +
            '<div style="font-size:11px;font-weight:bold;margin-bottom:8px;opacity:.9;">' + dateFrom + ' to ' + dateTo + ' (' + numDays + ' day' + (numDays > 1 ? 's' : '') + ')</div>' +
            '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:5px;">' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + totalTasks + '</div><div style="font-size:7px;opacity:.8;">Total Tasks</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + avgTasks + '</div><div style="font-size:7px;opacity:.8;">Avg Tasks/Day</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + (audit11 + audit33) + '</div><div style="font-size:7px;opacity:.8;">Audited</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + ed + '</div><div style="font-size:7px;opacity:.8;">Edited</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + cr + '</div><div style="font-size:7px;opacity:.8;">Created</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + prePublishCount + '</div><div style="font-size:7px;opacity:.8;">PP</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + calTitles + '</div><div style="font-size:7px;opacity:.8;">Recheck Titles</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + zeroCPCount + '</div><div style="font-size:7px;opacity:.8;">Unworked Titles</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + totalNPT.toFixed(1) + '</div><div style="font-size:7px;opacity:.8;">NPT</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + totalProd.toFixed(1) + '</div><div style="font-size:7px;opacity:.8;">Total Prod</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + avgProd + '</div><div style="font-size:7px;opacity:.8;">Avg Prod/Day</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + avgPercent + '%</div><div style="font-size:7px;opacity:.8;">Avg Daily Prod %</div></div>' +
            '<div style="text-align:center;background:rgba(255,255,255,.15);padding:6px;border-radius:6px;"><div style="font-size:15px;font-weight:bold;">' + calUtilAvg + '</div><div style="font-size:7px;opacity:.8;">Avg Utilization</div></div>' +
            '</div></div>';

            body.innerHTML = actH(summary + buildCalDayTable(data, uniqueDates, recToISO) + buildListHtml(data));
            attachCalDayEditBtns();
       }

    // THEN PASTE THE 2 FUNCTIONS BELOW RIGHT AFTER renderCal() ENDS.
// ════════════════════════════════════════════════════════════════



    // ★ Per-date counts for the Calendar: Audited / Edited / Created (incl. Gen V + manual Ticket/Gen V), UWT, Utilization
    function actDayCounts(dayData, iso, ds) {
        var g = actGroupRecs(dayData), o = { aud: 0, edit: 0, cre: 0, uwt: 0, titles: 0, util: null, utilSrc: '' };
        Object.keys(g).forEach(function (k) { o.aud += g[k].aud11 + g[k].aud33; o.edit += g[k].edited; o.cre += g[k].created; o.uwt += g[k].halfTasks; o.titles += g[k].titles || 0; });
        var m = ocTicketManual(iso);
        o.aud += m.aud; o.edit += m.edit; o.cre += m.cre; o.uwt += m.tickets;
        // Utilization = Task Time / (Shift - NPT). Task Time = ATM Associate Metrics for that date,
        // or (for older days that were never fetched) the sum of the task timers.
        var tm = ocGetMetrics()[iso], task = 0;
        if (tm && Object.keys(tm).length) { Object.keys(tm).forEach(function (k) { task += Number(tm[k]) || 0; }); o.utilSrc = 'ATM'; }
        else {
            (dayData || []).forEach(function (r) {
                var d = String(r.duration || ''), mm = d.match(/(\d+)\s*m/), ss = d.match(/(\d+)\s*s/);
                if (mm || ss) task += (mm ? parseInt(mm[1]) : 0) + (ss ? parseInt(ss[1]) : 0) / 60;
            });
            if (task > 0) o.utilSrc = 'timers';
        }
        var avail = Math.max(0, (ds.shift || 480) - (ds.npt || 0));
        if (o.utilSrc) o.util = avail > 0 ? Math.min(100, task / avail * 100) : null;
        return o;
    }

    // ── Per-Day Breakdown Table with Edit Buttons ──
    function buildCalDayTable(data, uniqueDates, recToISO) {
        var sorted = uniqueDates.slice().sort(function (a, b) {
            var pa = a.split('/');
            var pb = b.split('/');
            var da = new Date(pa[2], pa[1] - 1, pa[0]);
            var db = new Date(pb[2], pb[1] - 1, pb[0]);
            return db - da;
        });

        var html =
            '<div style="margin-bottom:12px;">' +
            '<div style="font-size:11px;font-weight:bold;color:#555;' +
            'margin-bottom:6px;">\u{1F4C5} Per Day Breakdown</div>' +
            '<table style="width:100%;border-collapse:collapse;' +
            'font-size:9px;font-family:Arial,sans-serif;">' +
            '<thead><tr style="background:linear-gradient(135deg,' +
            '#667eea,#764ba2);color:#fff;">' +
            '<th style="padding:5px 3px;text-align:left;' +
            'border-radius:6px 0 0 0;">Date</th>' +
            '<th style="padding:5px 2px;text-align:center;">Tasks</th>' +
            '<th style="padding:5px 2px;text-align:center;">Audited</th>' +
            '<th style="padding:5px 2px;text-align:center;">Edited</th>' +
            '<th style="padding:5px 2px;text-align:center;">Created</th>' +
            '<th style="padding:5px 2px;text-align:center;">UWT</th>' +
            '<th style="padding:5px 2px;text-align:center;" title="Steady State Recheck titles">Titles</th>' +
            '<th style="padding:5px 2px;text-align:center;">Prod</th>' +
            '<th style="padding:5px 2px;text-align:center;">NPT</th>' +
            '<th style="padding:5px 2px;text-align:center;">Util%</th>' +
            '<th style="padding:5px 2px;text-align:center;' +
            'border-radius:0 6px 0 0;">Prod%</th>' +
            '</tr></thead><tbody>';

        sorted.forEach(function (dateStr, i) {
            var isoDate = recToISO(dateStr);
            var dayData = data.filter(function (r) {
                return r.date === dateStr;
            });
            var tasks = dayData.length;
            var ds = dayStats(dayData, isoDate);
            var prod = ds.prod;
            var npt = ds.npt;
            var working = ds.working;
            var prodPercent = ds.pct.toFixed(1);
            var bg = i % 2 === 0 ? '#fff' : '#f8f9ff';
            var dc = actDayCounts(dayData, isoDate, ds);

            var parts = dateStr.split('/');
            var shortDate = parts[0] + '/' + parts[1];

            html +=
                '<tr style="background:' + bg + ';' +
                'border-bottom:1px solid #f0f0f0;">' +
                '<td style="padding:5px 3px;font-weight:600;">' +
                shortDate + '</td>' +
                '<td style="padding:5px 2px;text-align:center;' +
                'font-weight:bold;">' + tasks + '</td>' +
                '<td style="padding:5px 2px;text-align:center;color:#1565C0;font-weight:bold;">' + (dc.aud || '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;color:#00c853;font-weight:bold;">' + (dc.edit || '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;color:#ff6d00;font-weight:bold;">' + (dc.cre || '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;color:#e65100;font-weight:bold;">' + (dc.uwt || '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;color:#8e24aa;font-weight:bold;">' + (dc.titles || '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;' +
                'color:#667eea;font-weight:bold;">' +
                prod.toFixed(1) + '</td>' +
                '<td style="padding:5px 2px;text-align:center;' +
                'color:#e65100;font-weight:bold;">' +
                (npt || '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;font-weight:bold;color:#00897B;" title="' + (dc.utilSrc === 'ATM' ? 'From ATM Associate Metrics' : dc.utilSrc === 'timers' ? 'From task timers (ATM time not saved for this day)' : '') + '">' + (dc.util !== null ? dc.util.toFixed(1) + '%' + (dc.utilSrc === 'timers' ? '*' : '') : '-') + '</td>' +
                '<td style="padding:5px 2px;text-align:center;' +
                'font-weight:bold;color:' +
                (parseFloat(prodPercent) >= 100 ?
                    '#2e7d32' : '#c62828') + ';">' +
                prodPercent + '%</td>' +
                '</tr>';
        });

        html += '</tbody></table></div>';
        return html;
    }


    // ── Attach click listeners to edit buttons ──
    function attachCalDayEditBtns() {

        // NPT edit buttons — uses existing _nptEdit function
        document.querySelectorAll('.cal-day-npt-btn')
            .forEach(function (btn) {
                btn.addEventListener('click', function (e) {
                    e.stopPropagation();
                    e.preventDefault();
                    var dateStr = btn.getAttribute('data-date');
                    _nptEdit(dateStr);
                });
            });

    }




    function buildListHtml(data) {
        var sorted = data.slice().sort(function (a, b) { return a.id - b.id; });
        var numMap = {};
        sorted.forEach(function (r, i) { numMap[r.id] = i + 1; });
        var html = '';
        data.slice().reverse().forEach(function (r) {
            var n = numMap[r.id] || '?';
            var col = WF_COL[r.workflow] || '#90A4AE';
            html += '<div class="act-rec" style="border-left-color:' + col + ';"><div class="act-num" style="background:' + col + ';">' + n + '</div><div class="act-acts" style="flex-direction:column;gap:3px;"><button class="act-ab" style="background:#e3f2fd;width:auto;padding:2px 8px;border-radius:10px;font-size:9px;font-weight:bold;color:#1565c0;" onclick="window._actView(' + r.id + ')">👁 View</button><button class="act-ab" style="background:#fce4ec;width:auto;padding:2px 8px;border-radius:10px;font-size:9px;font-weight:bold;color:#c62828;" onclick="window._actDelConfirm(' + r.id + ')">🗑️ Delete</button></div>';
            html += '<div class="act-rtop"><span class="act-wf" style="background:' + col + ';">' + (r.workflow || 'Unknown') + '</span><span class="act-tm">' + (r.duration || '') + '</span></div>';
            html += '<div class="act-vid">' + (r.vcid || 'No VCID') + (r.vcid ? '&nbsp;&nbsp;<span onclick="navigator.clipboard.writeText(\'' + r.vcid + '\');this.textContent=\'\\u2705\';setTimeout(function(){this.textContent=\'\\uD83D\\uDCCB\';}.bind(this),1000);" style="cursor:pointer;font-size:11px;">\uD83D\uDCCB</span>' : '') + '</div><div class="act-det">';
            if (r.title) html += '\uD83C\uDFAC <b>' + r.title + '</b><br>';
            html += '\uD83D\uDD0D <b>' + (r.cp_audited || 0) + '</b> \u2022 \u270F\uFE0F <b>' + (r.cp_edited || 0) + '</b> \u2022 \u2728 <b>' + (r.cp_created || 0) + '</b>';
            if (r.auto_snap && r.auto_snap !== '0') html += ' \u2022 \u26A1 <b>' + r.auto_snap + '</b>';
            if (r.audio_swap && r.audio_swap !== '0') html += ' \u2022 \uD83D\uDD0A <b>' + r.audio_swap + '</b>';
            html += '<br>';
            if (r.start_time) html += '\uD83D\uDD52 ' + timeOnly(r.start_time) + ' \u2192 ' + timeOnly(r.end_time) + '<br>';
            html += '</div><div class="act-chips">';
            if (r.task_status) html += '<span class="act-chip acs">\u2705 ' + r.task_status + '</span>';
            if (r.duration && r.duration !== 'N/A') html += '<span class="act-chip acd">\u23F1 ' + r.duration + '</span>';
            if (r.territory) html += '<span class="act-chip act2">\uD83C\uDF0D ' + r.territory + '</span>';
            if (r.content_category) html += '<span class="act-chip" style="background:#e3f2fd;color:#1565c0;border:1px solid #bbdefb;">\uD83D\uDCC2 ' + r.content_category + '</span>';
            var _isBFrec = (r.workflow || '').toLowerCase().indexOf('backfill') !== -1;
            if ((_isBFrec && isBackfillDepth(r)) || ssrIsDepth(r)) html += '<span class="act-chip" style="background:#fff3e0;color:#e65100;border:1px solid #ffcc80;">\uD83D\uDD3D Depth Adding</span>';
            html += '</div>';
            if (true) html += '<div style="margin-top:5px;font-size:9px;color:#37474f;background:#eceff1;border-left:3px solid #ff9800;border-radius:4px;padding:3px 7px;">\uD83E\uDDEE ' + backfillCalcNote(r) + '</div>';
            html += '</div>';
        });
        return html;
    }

    function renderList(c, data) { c.innerHTML = actH(buildListHtml(data)); }


    // ============================================================
    // REPLACE your existing renderExp() with this:
    // ============================================================

    function renderExp(c) {
        var data = getData();
        var todayData = data.filter(function (r) { return r.date === today(); });
        var tc = todayData.length;
        var allCount = data.length;

        // ── Calculate this week count ──
        var now = new Date();
        var dayOfWeek = now.getDay();
        var startOfWeek = new Date(now);
        startOfWeek.setDate(now.getDate() - (dayOfWeek === 0 ? 6 : dayOfWeek - 1));
        startOfWeek.setHours(0, 0, 0, 0);

        var weekCount = data.filter(function (r) {
            var parts = r.date.split('/');
            var rDate = new Date(parts[2], parts[1] - 1, parts[0]);
            return rDate >= startOfWeek && rDate <= now;
        }).length;

        c.innerHTML =
            actH('<div style="padding:12px;">' +

                // ── Section 1: Data Overview (Stats Cards) ──
                '<div style="font-size:11px;font-weight:bold;color:#555;' +
                'margin-bottom:8px;">\u{1F4CA} Data Overview</div>' +
                '<div style="display:flex;gap:8px;margin-bottom:14px;">' +

                    // Today card
                    '<div style="flex:1;background:linear-gradient(' +
                    '135deg,#e8f5e9,#c8e6c9);border-radius:8px;' +
                    'padding:10px;text-align:center;border:1px solid #a5d6a7;">' +
                        '<div style="font-size:18px;font-weight:bold;' +
                        'color:#2e7d32;">' + tc + '</div>' +
                        '<div style="font-size:9px;font-weight:bold;' +
                        'color:#388e3c;margin-top:2px;">Today</div>' +
                    '</div>' +

                    // All card
                    '<div style="flex:1;background:linear-gradient(' +
                    '135deg,#ede7f6,#d1c4e9);border-radius:8px;' +
                    'padding:10px;text-align:center;border:1px solid #b39ddb;">' +
                        '<div style="font-size:18px;font-weight:bold;' +
                        'color:#4527a0;">' + allCount + '</div>' +
                        '<div style="font-size:9px;font-weight:bold;' +
                        'color:#5e35b1;margin-top:2px;">All</div>' +
                    '</div>' +

                    // Week card
                    '<div style="flex:1;background:linear-gradient(' +
                    '135deg,#e3f2fd,#bbdefb);border-radius:8px;' +
                    'padding:10px;text-align:center;border:1px solid #90caf9;">' +
                        '<div style="font-size:18px;font-weight:bold;' +
                        'color:#1565c0;">' + weekCount + '</div>' +
                        '<div style="font-size:9px;font-weight:bold;' +
                        'color:#1976d2;margin-top:2px;">This Week</div>' +
                    '</div>' +

                '</div>' +

                // ── Section 2: Download Buttons ──
                '<div style="font-size:11px;font-weight:bold;color:#555;' +
                'margin-bottom:8px;">\u{1F4E5} Download</div>' +
                '<div style="display:flex;gap:6px;margin-bottom:14px;">' +

                    '<button onclick="window._actExp(\'today\')" style="' +
                    'flex:1;padding:8px 4px;border:none;border-radius:6px;' +
                    'background:linear-gradient(135deg,#00c853,#009624);' +
                    'color:#fff;font-size:10px;font-weight:bold;' +
                    'cursor:pointer;">Today</button>' +

                    '<button onclick="window._actExp(\'all\')" style="' +
                    'flex:1;padding:8px 4px;border:none;border-radius:6px;' +
                    'background:linear-gradient(135deg,#667eea,#764ba2);' +
                    'color:#fff;font-size:10px;font-weight:bold;' +
                    'cursor:pointer;">All</button>' +

                    '<button onclick="window._actExp(\'week\')" style="' +
                    'flex:1;padding:8px 4px;border:none;border-radius:6px;' +
                    'background:linear-gradient(135deg,#2196F3,#1565C0);' +
                    'color:#fff;font-size:10px;font-weight:bold;' +
                    'cursor:pointer;">This Week</button>' +

                '</div>' +

                // ── Section 3: Manage ──
                '<div style="font-size:11px;font-weight:bold;color:#555;' +
                'margin-bottom:8px;">\u{1F527} Manage</div>' +
                '<div style="display:flex;gap:6px;">' +

                    '<button onclick="window._actUpload()" style="' +
                    'flex:1;padding:8px 4px;border:none;border-radius:6px;' +
                    'background:linear-gradient(135deg,#FF9800,#F57C00);' +
                    'color:#fff;font-size:10px;font-weight:bold;' +
                    'cursor:pointer;">\u{1F4E4} Upload Excel</button>' +

                    '<button onclick="window._actClr()" style="' +
                    'flex:1;padding:8px 4px;border:none;border-radius:6px;' +
                    'background:linear-gradient(135deg,#ff416c,#ff4b2b);' +
                    'color:#fff;font-size:10px;font-weight:bold;' +
                    'cursor:pointer;">\u{1F5D1} Clear All</button>' +

                '</div>' +
                '<input type="file" id="act-upload-input" accept=".xlsx,.xls" ' +
                'style="display:none;">' +

            '</div>');

        var uploadInput = document.getElementById('act-upload-input');
        if (uploadInput) {
            uploadInput.onchange = function (e) { window._actHandleUpload(e); };
        }
    }



// =====================================================================
// MODIFIED renderSummary — Workflow Summary Page (Summary Tab)
// Changes:
//   1. Split "A" column into "A(1.1)" and "A(3.3)" — 2 audit columns
//   2. Split Creation into separate rows: Wall-E, Backfill, Steady State
//   3. Added Annotation rows: Pause Ads(count), Title Sense(count), Scene Sense(count)
//   4. AHT mentioned in all column headings
//   5. No other changes to rest of the script
// =====================================================================

    function renderSummary(c) {
        var todayISO = actTodayKey();
        var dateVal = _summaryDateVal || '';

        // ── Get filtered data ──
        var data;
        if (dateVal) {
            var selDate = new Date(dateVal);
            var selDay = selDate.getDate();
            var selMonth = selDate.getMonth() + 1;
            var selYear = selDate.getFullYear();
            var matchDate = selDay + '/' + selMonth + '/' + selYear;

            data = getData().filter(function (r) {
                return r.date === matchDate;
            });
        } else {
            data = getData().filter(function (r) {
                return r.date === today();
            });
        }

        // ── Date picker HTML ──
        var html =
            '<div style="padding:10px;">' +
                '<div style="display:flex;align-items:center;gap:8px;' +
                'margin-bottom:10px;">' +
                    '<span style="font-size:11px;font-weight:bold;' +
                    'color:#555;">Date:</span>' +
                    '<input type="date" id="sum-date-pick" value="' +
                    dateVal + '" max="' + todayISO + '" ' +
                    'style="padding:4px 6px;font-size:10px;' +
                    'border:1px solid #ddd;border-radius:4px;">' +
                    '<button id="sum-go-btn" style="padding:4px 10px;' +
                    'font-size:10px;font-weight:bold;background:#667eea;' +
                    'color:#fff;border:none;border-radius:4px;' +
                    'cursor:pointer;">Go</button>' +
                    '<button id="sum-today-btn" style="padding:4px 10px;' +
                    'font-size:10px;font-weight:bold;background:#4CAF50;' +
                    'color:#fff;border:none;border-radius:4px;' +
                    'cursor:pointer;">Today</button>' +
                '</div>';

        // ── Title ──
        var title = dateVal ?
            '\u{1F4CA} Workflow Summary (' + dateVal + ')' :
            '\u{1F4CA} Workflow Summary (Today)';

        html += '<div style="font-size:12px;font-weight:bold;color:#333;' +
            'margin-bottom:8px;">' + title + '</div>';

        // ── No data ──
        var _wm0 = ocTicketManual(dateVal || todayISO);
        if (!data.length && !(_wm0.cps || _wm0.tickets)) {
            html +=
                '<div style="text-align:center;padding:30px 20px;">' +
                    '<div style="font-size:36px;opacity:.5;">\u{1F4CA}</div>' +
                    '<div style="font-size:12px;color:#888;' +
                    'font-weight:bold;">' +
                    (dateVal ? 'No tasks on this date' :
                    'No tasks yet today') + '</div>' +
                '</div></div>';
            c.innerHTML = actH(html);
            attachSummaryListeners();
            return;
        }

        // ── Group by workflow ──
        var groups = actGroupRecs(data);

        var isoDate = dateVal || todayISO;

        // ★ Manually entered Ticket Management/Gen V counts (from Ops Consistency) as their own row
        var _wm = ocTicketManual(isoDate);
        if (_wm.aud || _wm.edit || _wm.cre || _wm.tickets) {
            groups['Ticket/Gen V (entered)'] = { tasks: 0, aud11: _wm.aud, aud33: 0, edited: _wm.edit, created: _wm.cre,
                depth: 0, halfTasks: _wm.tickets, prePub: 0, prodMin: (_wm.cps + _wm.tickets) * GENV_AHT };
        }

        // ── Build table ──
        html +=
            '<table style="width:100%;border-collapse:collapse;' +
            'font-size:10px;font-family:Arial,sans-serif;' +
            'table-layout:fixed;">' +

                '<thead>' +
                    '<tr style="background:linear-gradient(' +
                    '135deg,#667eea,#764ba2);color:#fff;">' +
                        '<th style="padding:6px 4px;text-align:left;' +
                        'border-radius:6px 0 0 0;width:26%;">' +
                        'Workflow</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:7%;">Tasks</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:12%;" title="Audited CPs (all audit types)">' +
                        'Audited</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:9%;" title="Edited CPs">' +
                        'Edited</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:9%;" title="Created CPs">' +
                        'Created</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:7%;" title="Titles worked (Steady State Recheck: 1 title per task)">' +
                        'Titles</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:9%;" title="Unworked Titles">' +
                        'Unworked Titles</th>' +
                        '<th style="padding:6px 2px;text-align:center;' +
                        'width:7%;" title="PP = Pre-publish tasks">' +
                        'PP</th>' +
                        '<th style="padding:6px 4px;text-align:center;' +
                        'border-radius:0 6px 0 0;width:11%;">' +
                        'Prod</th>' +
                    '</tr>' +
                '</thead>' +

                '<tbody>';

        var totalTasks = 0;
        var totalAud11 = 0;
        var totalAud33 = 0;
        var totalEdited = 0;
        var totalCreated = 0;
        var totalDepth = 0;
        var totalHalf = 0;
        var totalPrePub = 0;
        var totalProd = 0;

        var keys = Object.keys(groups);
        keys.forEach(function (wf, i) {
            var g = groups[wf];
            var bg = i % 2 === 0 ? '#fff' : '#f8f9ff';

            totalTasks += g.tasks;
            totalAud11 += g.aud11;
            totalAud33 += g.aud33;
            totalEdited += g.edited;
            totalCreated += g.created;
            totalDepth += (g.titles || 0);
            totalHalf += g.halfTasks;
            totalPrePub += g.prePub;
            totalProd += g.prodMin;

            html +=
                '<tr style="background:' + bg + ';' +
                'border-bottom:1px solid #f0f0f0;">' +
                    '<td style="padding:6px 4px;font-weight:600;' +
                    'overflow:hidden;text-overflow:ellipsis;' +
                    'white-space:nowrap;">' + wf + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'font-weight:bold;">' + g.tasks + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'color:#1565C0;font-weight:bold;">' +
                    ((g.aud11 + g.aud33) || '-') + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'color:#00c853;font-weight:bold;">' +
                    (g.edited || '-') + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'color:#ff6d00;font-weight:bold;">' +
                    (g.created || '-') + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'color:#8e24aa;font-weight:bold;">' +
                    (g.titles || '-') + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'color:#e65100;font-weight:bold;">' +
                    (g.halfTasks || '-') + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;' +
                    'color:#00838f;font-weight:bold;">' +
                    (g.prePub || '-') + '</td>' +
                    '<td style="padding:6px 4px;text-align:center;' +
                    'color:#667eea;font-weight:bold;">' +
                    g.prodMin.toFixed(1) + '</td>' +
                '</tr>';
        });

        // ── TOTAL row ──
        html +=
                '<tr style="background:linear-gradient(' +
                '135deg,#667eea,#764ba2);color:#fff;font-weight:bold;">' +
                    '<td style="padding:6px 4px;border-radius:0 0 0 6px;">' +
                    'TOTAL</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    totalTasks + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    (totalAud11 + totalAud33) + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    totalEdited + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    totalCreated + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    totalDepth + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    totalHalf + '</td>' +
                    '<td style="padding:6px 2px;text-align:center;">' +
                    totalPrePub + '</td>' +
                    '<td style="padding:6px 4px;text-align:center;' +
                    'border-radius:0 0 6px 0;">' +
                    totalProd.toFixed(1) + '</td>' +
                '</tr>' +

            '</tbody></table>' +
        '</div>';

        // ===== Ops Consistency table (added) =====
        (function () {
            var OC_ROWS = [
                { name: 'Creation - Backfill',     bench: 3.51, m: function (w) { return w.indexOf('backfill') !== -1; } },
                { name: 'Creation - Steady State', bench: 4.03, m: function (w) { return w.indexOf('creation') !== -1 && w.indexOf('steady state') !== -1 && w.indexOf('recheck') === -1; } },
                { name: 'Creation - Wall-E',       bench: 2.58, m: function (w) { return w.indexOf('wall') !== -1; } },
                { name: 'Steady State Audit',      bench: 2.80, m: function (w) { return w.indexOf('steady state audit') !== -1; } },
                { name: 'Tentpole Audits',         bench: 2.66, m: function (w) { return w.indexOf('tentpole') !== -1 && w.indexOf('audit') !== -1; } },
                { name: 'Tentpole Creation',       bench: 3.52, m: function (w) { return w.indexOf('tentpole') !== -1 && w.indexOf('creation') !== -1; } },
                { name: 'Ticket Management/Gen V', bench: 3.50, manual: true, sumKey: function (k) { return k.indexOf('ticket') !== -1 || k.indexOf('genv') !== -1; }, m: function (w) { return w.indexOf('ticket') !== -1; } },
                { name: 'Steady State Recheck',    bench: 6.00, keys: ['steadystaterecheck', 'creationsteadystaterecheck'], m: function (w) { return w.indexOf('recheck') !== -1 && w.indexOf('ticket') === -1; } },
                { name: 'Tentpole Pre-publish',    bench: 1.13, m: function (w) { return w.indexOf('tentpole') !== -1 && (w.indexOf('pre-publish') !== -1 || w.indexOf('prepublish') !== -1); } }
            ];
            function ocDurMin(d) {
                if (!d || d === 'N/A') return 0;
                var s = String(d), mm = s.match(/(\d+)\s*m/), ss = s.match(/(\d+)\s*s/);
                if (mm || ss) return (mm ? parseInt(mm[1]) : 0) + (ss ? parseInt(ss[1]) : 0) / 60;
                var p = s.split(':').map(Number);
                if (p.length === 3) return p[0] * 60 + p[1] + p[2] / 60;
                if (p.length === 2) return p[0] + p[1] / 60;
                return parseFloat(s) || 0;
            }
            var oc = OC_ROWS.map(function () { return { vol: 0, half: 0, dur: 0 }; });
            Object.keys(groups).forEach(function (k) {
                var w = k.toLowerCase();
                if (w.indexOf('ticket') !== -1) return;
                for (var i = 0; i < OC_ROWS.length; i++) {
                    if (OC_ROWS[i].m(w)) {
                        var g = groups[k];
                        oc[i].vol += g.aud11 + g.aud33 + g.edited + g.created + (i === 8 ? (g.prePub || 0) : 0);
                        oc[i].half += g.halfTasks;
                        break;
                    }
                }
            });
            // ★ Prod Hrs come ONLY from Associate Metrics "Total Task Time (min)" (after Fetch Metrics).
            //   Task timers are no longer used here; until Fetch, time-based columns show "-".
            var _ocAll = ocGetMetrics();
            var ocM = _ocAll[isoDate] || (!dateVal ? _ocAll[ocLocalISO()] : null) || null;
            // ★ FROZEN TABLE: every column shows the numbers captured at the last Fetch Metrics.
            //   Submitting tasks does NOT change this table; only the next Fetch Metrics does.
            var ocStale = false, ocAt = '';
            var _ck = _ocAll[isoDate] ? isoDate : ocLocalISO();
            var _snapAll = {}; try { _snapAll = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_snap') || '{}'); } catch (e) {}
            var _sn = ocM ? _snapAll[_ck] : null;
            if (_sn && _sn.vol) {
                if (!_sn.pp) try {   // ★ snapshot saved before the Pre-publish fix: add its pre-pub tasks
                var _cA2 = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_cnt') || '{}'), _p2 = _ck.split('-');
                var _d2 = getData().filter(function (r) { return r.date === (+_p2[2]) + '/' + (+_p2[1]) + '/' + _p2[0]; }).slice(0, _cA2[_ck] || 0);
                var _g2 = actGroupRecs(_d2), _pp2 = 0; Object.keys(_g2).forEach(function (k) { if (ocRowIndex(k) === 8) _pp2 += _g2[k].prePub || 0; });
                _sn = JSON.parse(JSON.stringify(_sn)); _sn.vol[_sn.vol.length - 1] = (_sn.vol[_sn.vol.length - 1] || 0) + _pp2; _sn.pp = 1;
            } catch (e) {}
            if (_sn.vol.length === 7) {   // snapshot saved before the 2 new rows were added
                    _sn = { vol: _sn.vol.slice(0, 6).concat([0, 0, _sn.vol[6] || 0]), half: _sn.half.slice(0, 6).concat([0, 0, _sn.half[6] || 0]), at: _sn.at };
                }
                OC_ROWS.forEach(function (row, i) { oc[i].vol = _sn.vol[i] || 0; oc[i].half = _sn.half[i] || 0; });
                ocAt = _sn.at || '';
            } else {
                // never fetched for this date → show nothing until Fetch Metrics
                OC_ROWS.forEach(function (row, i) { oc[i].vol = 0; oc[i].half = 0; });
                ocM = null;
            }
            // ★ Ticket Management: counts are entered manually (never taken from tasks)
            var _tkMan = ocTicketManual(_ck);
            var _gvSnap = (_sn && _sn.genv) || 0;   // Gen V audit CPs captured from the Sev 2 page (at last fetch)
            OC_ROWS.forEach(function (row, i) {
                if (row.manual) { oc[i].vol = _tkMan.cps + _gvSnap; oc[i].half = _tkMan.tickets; }
            });
            if (ocM) {
                OC_ROWS.forEach(function (row, i) {
                    var v = ocM[ocKey(row.name)];
                    if (row.sumKey) {
                        // ★ Ticket Management + Ticket Mgmt Sev 2 + Gen V: add all their task times together
                        var sv = 0, sh = false;
                        Object.keys(ocM).forEach(function (k) { if (row.sumKey(k)) { sv += Number(ocM[k]) || 0; sh = true; } });
                        v = sh ? sv : undefined;
                    } else if (v === undefined && row.keys) {
                        var tot = 0, hit = false;
                        row.keys.forEach(function (k) { if (ocM[k] !== undefined) { tot += Number(ocM[k]) || 0; hit = true; } });
                        if (hit) v = tot;
                    }
                    if (v !== undefined) { oc[i].dur = v; oc[i].src = 'M'; }
                });
                // ★ LIVE: add tasks submitted after the last fetch (count + task timer time) so the table updates at once
                try {
                    var _cntAll = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_cnt') || '{}');
                    var _dp = _ck.split('-'), _dk = (+_dp[2]) + '/' + (+_dp[1]) + '/' + _dp[0];
                    var _later = getData().filter(function (r) { return r.date === _dk; }).slice(_cntAll[_ck] || 0);
                    if (_later.length) {
                        var _lc = ocCountsFor(_later);
                        OC_ROWS.forEach(function (row, i) { if (!row.manual) { oc[i].vol += _lc.vol[i] || 0; oc[i].half += _lc.half[i] || 0; } });
                        _later.forEach(function (r) { var ix = ocRowIndex(r.workflow); if (ix >= 0) { oc[ix].dur = (oc[ix].dur || 0) + ocDurMin(r.duration); oc[ix].src = 'M'; } });
                        ocAt = (ocAt ? ocAt + ' ' : '') + '+ ' + _later.length + ' new task' + (_later.length > 1 ? 's' : '') + ' (timer)';
                    }
                } catch (e) {}
            }
            function ocMS(min, signed) {
                if (min === null || min === undefined || isNaN(min)) return '-';
                var neg = min < 0, tot = Math.round(Math.abs(min) * 60);
                var m = Math.floor(tot / 60), s = tot % 60;
                return (signed ? (neg ? '-' : '+') : (neg ? '-' : '')) + m + 'm ' + (s < 10 ? '0' : '') + s + 's';
            }
            var th = 'padding:5px 2px;text-align:center;';
            var td = 'padding:5px 2px;text-align:center;';
            var t2 = '<div style="padding:0 10px 10px;"><div style="font-size:12px;font-weight:bold;color:#333;margin:10px 0 8px;">\u{1F4CB} Ops Consistency' + (ocM ? ' <span style="font-size:9px;color:#2e7d32;font-weight:normal;">' + (ocLiveOn() ? '<span id="oc-live-flag" style="color:#00c853;">\u25CF Live</span> ATM task time, updated ' : '(As of last Fetch Metrics') + (ocAt ? ' at ' + ocAt : '') + (ocLiveOn() ? '' : ' \u2713 \u2014 click Fetch Metrics again after new tasks)') + '</span>' : ' <span style="font-size:9px;color:#c62828;font-weight:normal;">(Click Fetch Metrics on the Associate Metrics page to load task time)</span>') + '</div>' +
                '<table style="width:100%;border-collapse:collapse;font-size:10px;font-family:Arial,sans-serif;table-layout:fixed;"><thead>' +
                '<tr style="background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;">' +
                '<th style="padding:5px 4px;text-align:left;width:18%;border-radius:6px 0 0 0;">Sub-Workflow</th>' +
                '<th style="' + th + '">Volume CPs</th><th style="' + th + '" title="Unworked titles / Tickets (Ticket Management/Gen V) / Recheck titles">Unworked titles / Tickets / Recheck titles</th>' +
                '<th style="' + th + '">Total count</th><th style="' + th + '">Prod Hrs (mins)</th>' +
                '<th style="' + th + '">Actual AHT</th><th style="' + th + '">Benchmark AHT</th>' +
                '<th style="' + th + '">Variance</th><th style="' + th + '">Variance%</th>' +
                '<th style="' + th + '" title="All tasks tallied: you saved this much time. You can spend this much EXTRA on your next task (on top of its normal benchmark time) and the workflow variance stays at 0.">\u2705 Extra Time for Next Task</th>' +
                '<th style="' + th + 'border-radius:0 6px 0 0;" title="All tasks tallied: you went over by this much. Submit your next task this much FASTER than its normal benchmark time to bring the workflow variance back to 0.">\u26A1 Be Faster in Next Task</th>' +
                '</tr></thead><tbody>';
            OC_ROWS.forEach(function (row, i) {
                var o = oc[i], tot = o.vol + o.half;
                var hasT = o.src === 'M';
                var act = (hasT && tot) ? o.dur / tot : null;
                var v = act !== null ? act - row.bench : null;
                var vp = v !== null ? (v / row.bench) * 100 : null;
                var vc = v === null ? '#999' : (v > 0 ? '#d32f2f' : '#2e7d32');
                t2 += '<tr style="background:' + (i % 2 ? '#f8f9ff' : '#fff') + ';border-bottom:1px solid #f0f0f0;">' +
                    '<td style="padding:5px 4px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + row.name + '</td>' +
                    (row.manual ?
                        '<td style="' + td + '"><span class="oc-tk-cps" data-d="' + _ck + '" title="Click to enter Audited / Edited / Created CPs (3.5 min / CP)" style="display:inline-block;min-width:34px;cursor:pointer;font-size:10px;font-weight:bold;color:#667eea;border:1px solid #667eea;border-radius:4px;padding:1px 4px;background:#f3f4ff;">' + o.vol + ' \u270E</span></td>' +
                        '<td style="' + td + '"><input type="number" min="0" class="oc-tk-in" data-k="tickets" data-d="' + _ck + '" value="' + o.half + '" title="Tickets investigated without CPs (3.5 min / ticket)" style="width:42px;font-size:10px;text-align:center;border:1px solid #667eea;border-radius:4px;padding:1px;"></td>'
                    :
                        '<td style="' + td + '">' + o.vol + '</td>' +
                        '<td style="' + td + '">' + o.half + '</td>') +
                    '<td style="' + td + 'font-weight:bold;">' + tot + '</td>' +
                    '<td style="' + td + '" title="' + (hasT ? (row.sumKey ? 'Ticket Management + Ticket Mgmt Sev 2 + Gen V Total Task Time combined' : 'From Associate Metrics (Total Task Time)') : 'Click Fetch Metrics to load') + '">' + (hasT ? o.dur.toFixed(2) + ' \u2713' : '-') + '</td>' +
                    '<td style="' + td + '">' + (act !== null ? act.toFixed(2) : '-') + '</td>' +
                    '<td style="' + td + '">' + row.bench.toFixed(2) + '</td>' +
                    '<td style="' + td + 'color:' + vc + ';font-weight:bold;">' + (v !== null ? v.toFixed(2) : '-') + '</td>' +
                    '<td style="' + td + 'color:' + vc + ';font-weight:bold;">' + (vp !== null ? vp.toFixed(2) + '%' : '-') + '</td>' +
                    '<td style="' + td + 'color:#2e7d32;font-weight:bold;">' + (act !== null && (tot * row.bench - o.dur) > 0 ? ocMS(tot * row.bench - o.dur) : '-') + '</td>' +
                    '<td style="' + td + 'color:#d32f2f;font-weight:bold;">' + (act !== null && (o.dur - tot * row.bench) > 0 ? ocMS(o.dur - tot * row.bench) : '-') + '</td>' +
                    '</tr>';
            });
            t2 += '</tbody></table>' +
                '<div style="margin:6px 2px 0;font-size:9.5px;line-height:1.5;color:#555;">' +
                '<b style="color:#2e7d32;">\u2705 Extra Time for Next Task</b> = all your tasks in this workflow are tallied; you finished early by this much, so you can spend this much extra on the next task and variance stays 0.<br>' +
                '<b style="color:#d32f2f;">\u26A1 Be Faster in Next Task</b> = all your tasks in this workflow are tallied; you took this much extra, so submit the next task this much faster than its benchmark time to get variance back to 0.<br>' +
                '<b style="color:#667eea;">\u270E Ticket Management/Gen V</b> = click Volume CPs \u270E to enter Audited / Edited / Created CPs (3.5 min/CP); Tickets = tickets investigated without CPs (3.5 min/ticket). Gen V Audits submitted from the Sev 2 page are added automatically. Prod Hrs = Ticket Management + Ticket Mgmt Sev 2 + Gen V task time combined. Applies from 7 Dec 2026.<br>' +
                '<i>Example: Backfill 5 CPs \u00d7 3m 31s = 17m 33s allowed. Submitted in 6m 00s \u2192 Extra Time for Next Task = 11m 33s.</i>' +
                '</div></div>';
            html += t2;
            setTimeout(ocAttachTicketInputs, 0);
        })();

        var dsDay = dayStats(data, isoDate);
        html +=
            '<div style="margin:8px 4px 0;padding:8px 10px;background:#f1f5ff;border-radius:8px;font-size:11px;color:#333;display:flex;gap:14px;flex-wrap:wrap;">' +
                '<span>NPT: <b>' + dsDay.npt + '</b></span>' +
                '<span>Prod %: <b>' + dsDay.pct.toFixed(1) + '%</b></span>' +
                (function () {
                    // ★ Utilization % = Task Time / (Shift 480 - NPT) x 100  (480 = 540 login - 60 Break & Lunch)
                    var BREAK_LUNCH = 0;   // 480 shift already excludes Break & Lunch
                    var taskMin = 0, src = 'timers';
                    var _um = ocGetMetrics()[isoDate] || (!dateVal ? ocGetMetrics()[ocLocalISO()] : null);
                    if (_um && Object.keys(_um).length) {
                        Object.keys(_um).forEach(function (k) { taskMin += Number(_um[k]) || 0; });
                        src = 'Associate Metrics';
                    } else {
                        data.forEach(function (r) {
                            var d = String(r.duration || ''), mm = d.match(/(\d+)\s*m/), ss = d.match(/(\d+)\s*s/);
                            if (mm || ss) taskMin += (mm ? parseInt(mm[1]) : 0) + (ss ? parseInt(ss[1]) : 0) / 60;
                        });
                    }
                    var avail = Math.max(0, dsDay.shift - BREAK_LUNCH - dsDay.npt);
                    var util = avail > 0 ? Math.min(100, (taskMin / avail) * 100) : 0;
                    return '<span title="Task Time (' + src + ') ' + taskMin.toFixed(1) + ' min / Available ' + avail +
                        ' min (Shift ' + dsDay.shift + ' - NPT ' + dsDay.npt + ')">' +
                        'Utilization: <b>' + util.toFixed(1) + '%</b> <span style="font-size:9px;color:#888;">(' +
                        taskMin.toFixed(1) + ' / ' + avail + ' min)</span></span>';
                })() +
            '</div>';

        c.innerHTML = actH(html);
        attachSummaryListeners();
    }



    // ── Button listeners for Summary tab ──
    function attachSummaryListeners() {
        var goBtn = document.getElementById('sum-go-btn');
        var todayBtn = document.getElementById('sum-today-btn');
        var dateInput = document.getElementById('sum-date-pick');

        if (dateInput) {
            dateInput.addEventListener('click', function (e) {
                e.stopPropagation();
            });
            dateInput.addEventListener('change', function (e) {
                e.stopPropagation();
                _summaryDateVal = dateInput.value;
            });
        }

        if (goBtn) {
            goBtn.addEventListener('click', function (e) {
                e.stopPropagation();
                e.preventDefault();
                var pick = document.getElementById('sum-date-pick');
                if (pick) _summaryDateVal = pick.value;
                var body = document.getElementById('act-body');
                if (body) renderSummary(body);
            });
        }

        if (todayBtn) {
            todayBtn.addEventListener('click', function (e) {
                e.stopPropagation();
                e.preventDefault();
                _summaryDateVal = '';
                var body = document.getElementById('act-body');
                if (body) renderSummary(body);
            });
        }
    }

    // ============================================================
    // ADD these two functions RIGHT AFTER renderExp():
    // ============================================================


    function parseTimeToMs(timeStr) {
        if (!timeStr) return 0;
        var clean = (timeStr + '').split(',').pop().trim();
        var match = clean.match(/(\d+):(\d+):?(\d*)\s*(am|pm)?/i);
        if (!match) return 0;
        var hrs = parseInt(match[1]);
        var mins = parseInt(match[2]);
        var secs = parseInt(match[3] || 0);
        if (match[4] && match[4].toLowerCase() === 'pm' && hrs !== 12) hrs += 12;
        if (match[4] && match[4].toLowerCase() === 'am' && hrs === 12) hrs = 0;
        return (hrs * 3600000) + (mins * 60000) + (secs * 1000);
    }

    window._actUpload = function () {
        var input = document.getElementById('act-upload-input');
        if (input) input.click();
    };


    window._actHandleUpload = function (e) {
        var file = e.target.files[0];
        if (!file) return;

        var reader = new FileReader();
        reader.onload = function (evt) {
            try {
                var xlData = new Uint8Array(evt.target.result);
                var workbook = XLSX.read(xlData, { type: 'array' });

                var importedRecords = [];
                var taskCounter = 0;

                workbook.SheetNames.forEach(function (sheetName) {
                    if (sheetName.toLowerCase() === 'summary') return;

                    var sheet = workbook.Sheets[sheetName];
                    var rows = XLSX.utils.sheet_to_json(sheet);

                    rows.forEach(function (row) {
                        if (!row['DATE'] && !row['Date']) return;

                        // Parse date to get proper timestamp for ordering
                        var dateStr = row['DATE'] || row['Date'] || '';
                        var dateParts = dateStr.split('/');
                        var dateTs = 0;
                        if (dateParts.length === 3) {
                            dateTs = new Date(dateParts[2], dateParts[1] - 1, dateParts[0]).getTime();
                        }
                        taskCounter++;

                        // Parse start_time to get exact order within same day
                        var startStr = row['START TIME'] || row['Start Time'] || '';
                        var timeOffset = 0;
                        if (startStr) {
                            var timeParts = startStr.match(/(\d+):(\d+):?(\d*)\s*(am|pm)?/i);
                            if (timeParts) {
                                var hrs = parseInt(timeParts[1]);
                                var mins = parseInt(timeParts[2]);
                                var secs = parseInt(timeParts[3] || 0);
                                if (timeParts[4] && timeParts[4].toLowerCase() === 'pm' && hrs !== 12) hrs += 12;
                                if (timeParts[4] && timeParts[4].toLowerCase() === 'am' && hrs === 12) hrs = 0;
                                timeOffset = (hrs * 3600000) + (mins * 60000) + (secs * 1000);
                            }
                        }

                        var record = {
                            id: dateTs + timeOffset + taskCounter,
                            date: dateStr,
                            timestamp: row['END TIME'] || row['End Time'] || '',
                            start_time: row['START TIME'] || row['Start Time'] || '',
                            end_time: row['END TIME'] || row['End Time'] || '',
                            duration: row['DURATION'] || row['Duration'] || '',
                            type: 'upload',
                            workflow: row['WORKFLOW'] || row['Workflow'] || sheetName,
                            vcid: row['VCID'] || row['Vcid'] || '',
                            title: row['TITLE'] || row['Title'] || '',
                            series_title: row['SERIES'] || row['Series'] || '',
                            season_number: row['SEASON'] || row['Season'] || '',
                            episode_number: row['EPISODE'] || row['Episode'] || '',
                            vendor_name: row['VENDOR'] || row['Vendor'] || '',
                            territory: row['TERRITORY'] || row['Territory'] || '',
                            cp_audited: row['CP AUDITED'] || row['# OF CPS AUDITED'] || row['# OF CPS QCED/AUDITED'] || row['TOTAL CPS'] || '0',
                            cp_edited: row['CP EDITED'] || row['# OF CPS EDITED'] || '0',
                            cp_created: row['CP CREATED'] || row['# OF NEW CPS CREATED'] || row['# OF CPS CREATED'] || '0',
                            auto_snap: row['AUTO SNAP'] || row['# OF AUTO SNAP'] || '0',
                            task_status: row['TASK STATUS'] || row['Task Status'] || '',
                            comments: row['COMMENTS'] || row['Comments'] || '',
                            depth_adding: (function (v) { v = String(v || '').toLowerCase().trim(); return v === 'yes' ? 'yes' : (v === 'no' ? 'no' : ''); })(row['DEPTH ADDING'] || row['Depth Adding']),
                            content_category: row['CONTENT CATEGORY'] || row['Content Category'] || '',
                            three_p_title: row['3P TITLE'] || row['3P Title'] || '',
                            task_number: row['TASK NUMBER'] || row['Task Number'] || '',
                            issue_url: row['ISSUE URL'] || row['Issue Url'] || '',
                            num_titles: row['# OF TITLES'] || '',
                            vcids: row['VCIDS'] || row['Vcids'] || '',
                            ticket_type: row['TICKET TYPE'] || row['Ticket Type'] || '',
                            acknowledge_time: row['ACK TIME (MIN)'] || row['ACKNOWLEDGE TIME (MIN)'] || '',
                            intake_type: row['INTAKE TYPE'] || row['Intake Type'] || '',
                            cp_approved: row['# OF APPROVED CPS'] || '',
                            runtime: row['RUNTIME'] || row['Runtime'] || '',
                            third_party_cps: row['3RD PARTY CPS'] || '',
                            asset_type: row['ASSET TYPE'] || row['Asset Type'] || '',
                            content_type: row['CONTENT TYPE'] || row['Content Type'] || '',
                            creation_completed: row['CREATION COMPLETED'] || '',
                            max_not_met_reason: row['MAX NOT MET REASON'] || '',
                            creator_comments: row['CREATOR COMMENTS'] || '',
                            series_movie_name: row['SERIES/MOVIE'] || '',
                            partner: row['PARTNER'] || row['Partner'] || '',
                            title_locked_status: row['TITLE LOCKED STATUS'] || '',
                            prepublish_comments: row['PREPUBLISH COMMENTS'] || '',
                            ticket_link: row['TICKET LINK'] || '',
                            recheck_prepub: row['RECHECK PREPUB'] || '',
                            prepublish_complete: row['PREPUBLISH COMPLETE'] || '',
                            issue_id: row['ISSUE ID'] || row['Issue Id'] || '',
                            severity: row['SEVERITY'] || row['Severity'] || '',
                            tier: row['TIER'] || row['Tier'] || '',
                            defect: row['DEFECT'] || row['Defect'] || '',
                            error_code_sa: row['ERROR CODE'] || '',
                            super_audit_comments: row['SUPER AUDIT COMMENTS'] || '',
                            total_cps: parseInt(row['TOTAL CPS'] || row['Total Cps'] || 0),
                            met_max_cp: row['MET MAX CP'] || '',
                            audits_completed: row['AUDITS COMPLETED'] || '',
                            comment_box: row['COMMENT'] || row['Comment'] || ''
                        };

                        var clean = {};
                        Object.keys(record).forEach(function (key) {
                            if (record[key] !== '' && record[key] !== '0' && record[key] !== 0 && record[key] !== null && record[key] !== undefined) {
                                clean[key] = record[key];
                            }
                        });
                        clean.id = record.id;
                        clean.date = record.date;
                        clean.workflow = record.workflow;
                        clean.type = record.type;

                        importedRecords.push(clean);
                    });
                });


                // Sort all imported records by date + start time (chronological)
                importedRecords.sort(function (a, b) {
                    var dA = (a.date || '').split('/');
                    var dB = (b.date || '').split('/');
                    var dateA = dA.length === 3 ? new Date(dA[2], dA[1] - 1, dA[0]).getTime() : 0;
                    var dateB = dB.length === 3 ? new Date(dB[2], dB[1] - 1, dB[0]).getTime() : 0;
                    if (dateA !== dateB) return dateA - dateB;
                    var msA = parseTimeToMs(a.start_time || '');
                    var msB = parseTimeToMs(b.start_time || '');
                    return msA - msB;
                });

                // Reassign sequential IDs after sorting
                var baseTs = 1000000000000;
                importedRecords.forEach(function (rec, idx) {
                    rec.id = baseTs + idx;
                });
                // Parse NPT from Summary sheet

                var summarySheet = workbook.Sheets['Summary'] || workbook.Sheets['SUMMARY'];
                if (summarySheet) {
                    var summaryRows = XLSX.utils.sheet_to_json(summarySheet);
                    var currentDate = '';
                    summaryRows.forEach(function (sRow) {
                        var wf = sRow['WORKFLOW'] || sRow['Workflow'] || '';
                        if (wf && wf.indexOf('\uD83D\uDCC5') !== -1) {
                            var rawDate = wf.replace('\uD83D\uDCC5', '').trim();
                            // Convert d/m/yyyy to yyyy-mm-dd (ISO format)
                            var dp = rawDate.split('/');
                            if (dp.length === 3) {
                                var dd = dp[0].length === 1 ? '0' + dp[0] : dp[0];
                                var mm = dp[1].length === 1 ? '0' + dp[1] : dp[1];
                                var yyyy = dp[2];
                                currentDate = yyyy + '-' + mm + '-' + dd;
                            } else {
                                currentDate = rawDate;
                            }
                        }
                        if (wf && wf.trim().indexOf('NPT') === 0 && currentDate) {
                            var nptMin = parseFloat(sRow['PROD MIN'] || sRow['Prod Min'] || 0);
                            var nptComment = '';
                            var match = wf.match(/NPT\s*\((.+)\)/);
                            if (match) { nptComment = match[1]; }
                            if (nptMin > 0) {
                                var nptData = {};
                                try { nptData = JSON.parse(localStorage.getItem('atm_tracker_npt') || '{}'); } catch (ex) { nptData = {}; }
                                nptData[currentDate] = nptMin;
                                localStorage.setItem('atm_tracker_npt', JSON.stringify(nptData));
                                if (nptComment) {
                                    var nptComments = {};
                                    try { nptComments = JSON.parse(localStorage.getItem('atm_tracker_npt_comment') || '{}'); } catch (ex) { nptComments = {}; }
                                    nptComments[currentDate] = nptComment;
                                    localStorage.setItem('atm_tracker_npt_comment', JSON.stringify(nptComments));
                                }
                            }
                        }
                    });
                }

                if (importedRecords.length === 0) {
                    alert('\u26A0\uFE0F No valid records found in the uploaded file.');
                    return;
                }

                var existing = getData() || [];
                var existingKeys = {};
                existing.forEach(function (r) {
                    existingKeys[r.date + '_' + (r.vcid || '') + '_' + r.workflow + '_' + (r.duration || '')] = true;
                });

                var newCount = 0;
                importedRecords.forEach(function (rec) {
                    var key = rec.date + '_' + (rec.vcid || '') + '_' + rec.workflow + '_' + (rec.duration || '');
                    if (!existingKeys[key]) {
                        existing.push(rec);
                        existingKeys[key] = true;
                        newCount++;
                    }
                });

                try {
                    save(existing);
                } catch (storageErr) {
                    try {
                        localStorage.setItem('act_data_v10', JSON.stringify(existing));
                    } catch (finalErr) {
                        alert('\u274C Storage full! Try uploading only this week\'s file.');
                        return;
                    }
                }

                toast('\u2705 Upload done! ' + newCount + ' records restored.', 'ok');
                refresh();
                showTab('today');

            } catch (err) {
                alert('\u274C Error reading file: ' + err.message);
                console.error('Upload error:', err);
            }
        };

        reader.readAsArrayBuffer(file);
        e.target.value = '';
    };




    window._nptEdit = function (dateStr) {
        // If no date passed, use today (ISO format)
        if (!dateStr) {
            dateStr = actTodayKey();
        }

        var nptData = {};
        try { nptData = JSON.parse(localStorage.getItem('atm_tracker_npt') || '{}'); } catch (ex) { nptData = {}; }
        var nptComments = {};
        try { nptComments = JSON.parse(localStorage.getItem('atm_tracker_npt_comment') || '{}'); } catch (ex) { nptComments = {}; }

        var currentNPT = parseFloat(nptData[dateStr]) || 0;
        var currentComment = nptComments[dateStr] || '';

        // Format date for display
        var displayDate = dateStr;
        var dp = dateStr.split('-');
        if (dp.length === 3) {
            displayDate = dp[2] + '/' + dp[1] + '/' + dp[0];
        }

        // Remove existing dialog if any
        var old = document.getElementById('act-npt-dialog');
        if (old) old.remove();

        // Create dialog overlay
        var overlay = document.createElement('div');
        overlay.id = 'act-npt-dialog';
        actCss(overlay, 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.5);z-index:2147483647;display:flex;align-items:center;justify-content:center;font-family:Arial,sans-serif;');

        overlay.innerHTML = actH('<div style="background:#fff;border-radius:12px;padding:24px;width:320px;max-width:90%;box-shadow:0 10px 40px rgba(0,0,0,0.3);">' +
            '<h3 style="margin:0 0 16px 0;font-size:15px;color:#1a237e;">Edit NPT \u2014 ' + displayDate + '</h3>' +
            '<div style="margin-bottom:12px;">' +
                '<label style="font-size:11px;color:#555;font-weight:bold;display:block;margin-bottom:4px;">NPT Minutes</label>' +
                '<input id="act-npt-val" type="number" min="0" step="1" value="' + currentNPT + '" style="width:100%;padding:8px 10px;border:1px solid #ddd;border-radius:6px;font-size:13px;box-sizing:border-box;" placeholder="Enter minutes">' +
            '</div>' +
            '<div style="margin-bottom:16px;">' +
                '<label style="font-size:11px;color:#555;font-weight:bold;display:block;margin-bottom:4px;">Comment (reason)</label>' +
                '<input id="act-npt-comment" type="text" value="' + currentComment.replace(/"/g, '&quot;') + '" style="width:100%;padding:8px 10px;border:1px solid #ddd;border-radius:6px;font-size:13px;box-sizing:border-box;" placeholder="e.g. Team meeting, Training...">' +
            '</div>' +
            '<div style="display:flex;gap:8px;justify-content:flex-end;">' +
                '<button id="act-npt-save" style="background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;border:none;padding:8px 18px;border-radius:6px;font-size:12px;font-weight:bold;cursor:pointer;">Save</button>' +
                '<button id="act-npt-cancel" style="background:#f5f5f5;color:#333;border:1px solid #ddd;padding:8px 18px;border-radius:6px;font-size:12px;font-weight:bold;cursor:pointer;">Cancel</button>' +
            '</div>' +
        '</div>');

        document.body.appendChild(overlay);

        // Save handler
        document.getElementById('act-npt-save').onclick = function () {
            var val = parseFloat(document.getElementById('act-npt-val').value) || 0;
            var comment = document.getElementById('act-npt-comment').value.trim();

            nptData[dateStr] = val;
            localStorage.setItem('atm_tracker_npt', JSON.stringify(nptData));

            nptComments[dateStr] = comment;
            localStorage.setItem('atm_tracker_npt_comment', JSON.stringify(nptComments));

            overlay.remove();
            refresh();
            toast('\u2705 NPT saved: ' + val + ' min', 'ok');



        };

        // Cancel handler
        document.getElementById('act-npt-cancel').onclick = function () {
            overlay.remove();
        };

        // Close on overlay click
        overlay.onclick = function (ev) {
            if (ev.target === overlay) overlay.remove();
        };
    };

    // Today NPT card -> existing NPT editor (defaults to today)
    window.openNPTInput = function () { /* NPT editing removed - NPT comes from Associate Metrics */ };



    // ===== ACTIONS =====
    window._actView = function (id) {
        var data = getData(); var rec = data.find(function (r) { return r.id === id; }); if (!rec) return;
        var o = document.createElement('div'); o.id = 'act-ovr';
        actCss(o, 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(15,12,41,0.85);z-index:2147483647;display:flex;align-items:center;justify-content:center;');
        var content = '<div style="background:#ffffff;border:1px solid #ddd;border-radius:14px;padding:24px;width:500px;max-height:85vh;overflow-y:auto;box-shadow:0 20px 60px rgba(0,0,0,0.2);">';
        content += '<h3 style="margin:0 0 14px;font-size:15px;color:#333;">👁 Task Details</h3>';
        content += '<table style="width:100%;border-collapse:collapse;font-size:11px;">';
        var fields = [
            ['Workflow', rec.workflow], ['VCID', rec.vcid], ['Title', rec.title],
            ['Series', rec.series_title], ['Season', rec.season_number], ['Episode', rec.episode_number],
            ['Vendor', rec.vendor_name], ['Territory', rec.territory], ['Date', rec.date],
            ['Start Time', rec.start_time], ['End Time', rec.end_time], ['Duration', rec.duration],
            ['CP Audited', rec.cp_audited], ['CP Edited', rec.cp_edited], ['CP Created', rec.cp_created],
            ['Auto Snap', rec.auto_snap], ['Audio Swap', rec.audio_swap],
            ['Content Category', rec.content_category], ['3P Title', rec.three_p_title],
            ['Task Status', rec.task_status], ['Comments', rec.comments],
            ['Depth Adding', ((rec.workflow || '').toLowerCase().indexOf('backfill') !== -1) ? (isBackfillDepth(rec) ? 'Yes' : 'No') : (isSSRrec(rec) ? (ssrIsDepth(rec) ? 'Yes' : 'No') : '')],
            ['Max CP Not Met - Reason Code', rec.max_cp_not_met_reason], ['Operator Comment', rec.operator_comment],
            ['AHT Calculation', backfillCalcNote(rec)],
            ['Issue ID', rec.issue_id], ['Severity', rec.severity], ['Issue URL', rec.issue_url],
            ['Ticket Type', rec.ticket_type], ['Acknowledge Time', rec.acknowledge_time],
            ['Intake Type', rec.intake_type], ['Content Type', rec.content_type],
            ['Runtime', rec.runtime], ['Asset Type', rec.asset_type],
            ['Defect', rec.defect], ['Error Code (SA)', rec.error_code_sa],
            ['Cue Point Status', rec.cue_point_status], ['CP Error Code', rec.cp_error_code],
            ['Action Detail', rec.action_detail], ['Modified CP Timestamp', rec.modified_cp_timestamp],
            ['Super Audit Comments', rec.super_audit_comments], ['Tier', rec.tier],
            ['Audit Date', rec.audit_date], ['Audit Alias', rec.audit_alias]
        ];

        fields.forEach(function (f) {
            if (f[1] && f[1] !== '0' && f[1] !== 'undefined' && f[1] !== undefined) {
                content += '<tr style="border-bottom:1px solid #f0f0f0;"><td style="padding:6px 10px;font-weight:bold;color:#555;width:140px;">' + f[0] + '</td><td style="padding:6px 10px;color:#222;">' + f[1] + '</td></tr>';
            }
        });
        content += '</table>';
        if (rec.cuepoints && rec.cuepoints.length > 0) {
            content += '<h4 style="margin:12px 0 6px;font-size:12px;color:#667eea;">Cuepoints (' + rec.cuepoints.length + ')</h4>';
            rec.cuepoints.forEach(function (cp) {
                content += '<div style="background:#f8f9ff;border:1px solid #e8eaf6;border-radius:6px;padding:6px 10px;margin-bottom:4px;font-size:10px;">';
                content += '<b>CP #' + (cp.cp_number || '') + '</b>';
                if (cp.cue_point_status) content += ' | Status: ' + cp.cue_point_status;
                if (cp.cp_error_code) content += ' | Error: ' + cp.cp_error_code;
                if (cp.action_detail) content += ' | Action: ' + cp.action_detail;
                content += '</div>';
            });
        }
        content += '<div style="text-align:right;margin-top:14px;"><button id="act-view-close" style="padding:10px 24px;border:none;border-radius:6px;background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;cursor:pointer;font-weight:bold;font-size:11px;">Close</button></div></div>';
        o.innerHTML = actH(content);
        document.body.appendChild(o);
        o.querySelector('#act-view-close').onclick = function (ev) { ev.stopPropagation(); o.remove(); };
        o.onclick = function (ev) { if (ev.target === o) { ev.stopPropagation(); o.remove(); } };
    };

    window._actDelConfirm = function (id) {
        var data = getData();
        var rec = null;
        for (var i = 0; i < data.length; i++) { if (data[i].id === id) { rec = data[i]; break; } }
        if (!rec) return;
        var existing = document.getElementById('act-del-confirm');
        if (existing) existing.remove();
        var overlay = document.createElement('div');
        overlay.id = 'act-del-confirm';
        actCss(overlay, 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(15,12,41,0.85);z-index:2147483647;display:flex;align-items:center;justify-content:center;');
        var taskInfo = (rec.workflow || 'Unknown') + ' | ' + (rec.vcid || 'No VCID');
        overlay.innerHTML = actH('<div style="background:#fff;border-radius:14px;padding:24px;width:420px;box-shadow:0 20px 60px rgba(0,0,0,0.3);text-align:center;">' +
            '<div style="font-size:40px;margin-bottom:12px;">🗑️</div>' +
            '<h3 style="margin:0 0 8px;font-size:16px;color:#c62828;">Delete This Task?</h3>' +
            '<p style="font-size:11px;color:#555;margin:0 0 6px;">This cannot be undone. Prod Min and CP counts will be reduced.</p>' +
            '<div style="background:#f5f5f5;border-radius:8px;padding:10px;margin:12px 0;font-size:10px;color:#333;text-align:left;border:1px solid #e0e0e0;">' +
            '<b>Task:</b> ' + taskInfo + '<br>' +
            '<b>CPs:</b> Audited: ' + (rec.cp_audited || 0) + ' | Edited: ' + (rec.cp_edited || 0) + ' | Created: ' + (rec.cp_created || 0) + '<br>' +
            '<b>Status:</b> ' + (rec.task_status || 'N/A') +
            '</div>' +
            '<div style="display:flex;gap:10px;justify-content:center;margin-top:16px;">' +
            '<button id="act-del-cancel" style="padding:10px 24px;border:1px solid #ddd;border-radius:8px;background:#fff;color:#555;cursor:pointer;font-weight:bold;font-size:12px;">Cancel</button>' +
            '<button id="act-del-yes" style="padding:10px 24px;border:none;border-radius:8px;background:linear-gradient(135deg,#ff416c,#ff4b2b);color:#fff;cursor:pointer;font-weight:bold;font-size:12px;">🗑️ Yes, Delete</button>' +
            '</div></div>');
        document.body.appendChild(overlay);
        document.getElementById('act-del-cancel').onclick = function () { overlay.remove(); };
        document.getElementById('act-del-yes').onclick = function () {
            overlay.remove();
            save(getData().filter(function (r) { return r.id !== id; }));
            refresh();
            toast('\uD83D\uDDD1 Task deleted! Counts updated.', 'info');
        };
        overlay.onclick = function (ev) { if (ev.target === overlay) overlay.remove(); };
    };


    window._actDel = function (id) { if (!confirm('Delete this record?')) return; save(getData().filter(function (r) { return r.id !== id; })); refresh(); toast('\uD83D\uDDD1 Removed', 'info'); };
    window._actClr = function () { if (!confirm('\u26A0 Delete ALL ' + getData().length + ' records?')) return; if (!confirm('FINAL: Cannot undo!')) return; localStorage.removeItem(STORE); localStorage.removeItem(BACKUP); refresh(); toast('Cleared', 'info'); };
    window._actExp = function (scope) { doExport(scope); };



    // ===== EXPORT =====
    function doExport(scope) {
        var data = getData();
        if (scope === 'today') data = data.filter(function (r) { return r.date === today(); });
        else if (scope === 'week') { var wa = Date.now() - 7 * 86400000; data = data.filter(function (r) { return r.id > wa; }); }
        if (!data.length) { toast('\u26A0 No records!', 'warn'); return; }
        buildXL(data, 'AutoCueTracker_' + (scope === 'today' ? 'Today' : scope === 'week' ? 'Week' : 'All') + '_' + todayISO() + '.xlsx');
    }

    function exportCal() {
        var dateFrom = document.getElementById('act-cal-date').value;
        var dateTo = document.getElementById('act-cal-date-to').value;
        if (!dateFrom) { toast('\u26A0 Select a date!', 'warn'); return; }
        if (!dateTo) dateTo = dateFrom;

        function isoToTS(isoStr) {
            var p = isoStr.split('-');
            return new Date(parseInt(p[0]), parseInt(p[1]) - 1, parseInt(p[2])).getTime();
        }
        function recToTS(recDate) {
            var p = recDate.split('/');
            return new Date(parseInt(p[2]), parseInt(p[1]) - 1, parseInt(p[0])).getTime();
        }

        var fromTS = isoToTS(dateFrom);
        var toTS = isoToTS(dateTo);

        var data = getData().filter(function (r) {
            if (!r.date) return false;
            var parts = r.date.split('/');
            if (parts.length !== 3) return false;
            var rTS = recToTS(r.date);
            return rTS >= fromTS && rTS <= toTS;
        });

        if (!data.length) { toast('\u26A0 No records for this range!', 'warn'); return; }
        buildXL(data, 'AutoCueTracker_' + dateFrom + '_to_' + dateTo + '.xlsx');
    }


    function buildXL(data, fn) {
        var wb = XLSX.utils.book_new();
        var s1 = data.map(function (r, i) {
            var weekNum = '';
            if (r.date) {
                var parts = r.date.split('/');
                if (parts.length === 3) {
                    var d = new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
                    d.setHours(0, 0, 0, 0);
                    var thu = new Date(d.getTime());
                    thu.setDate(thu.getDate() + 3 - ((thu.getDay() + 6) % 7));
                    var jan1 = new Date(thu.getFullYear(), 0, 1);
                    weekNum = Math.ceil(((thu - jan1) / 86400000 + 1) / 7);
                }
            }
            return { 'Week': weekNum, '#': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Title': r.title || '', 'Series': r.series_title || '', 'Season': r.season_number || '', 'Episode': r.episode_number || '', 'Vendor': r.vendor_name || '', 'Territory': r.territory || '', 'CP Audited': parseInt(r.cp_audited) || 0, 'CP Edited': parseInt(r.cp_edited) || 0, 'CP Created': parseInt(r.cp_created) || 0, 'Auto Snap': parseInt(r.auto_snap) || 0, 'Audio Swap': parseInt(r.audio_swap) || 0, 'Content Category': r.content_category || '', '3P Title': r.three_p_title || '', 'Task Status': r.task_status || '', 'Comments': r.comments || '' };
        });

        // ===== AUTO-FIT COLUMNS + ROW HEIGHT =====
        function autoFitColumns(worksheet, jsonData) {
            if (!jsonData || jsonData.length === 0) return;
            var headers = Object.keys(jsonData[0]);
            var colWidths = [];

            // Check header widths
            headers.forEach(function(h, i) {
                colWidths[i] = h.length + 4;
            });

            // Check data widths
            jsonData.forEach(function(row) {
                headers.forEach(function(h, i) {
                    var val = (row[h] || '').toString();
                    if (val.length + 2 > (colWidths[i] || 0)) {
                        colWidths[i] = Math.min(val.length + 2, 50);
                    }
                });
            });

            // Set column widths
            worksheet['!cols'] = colWidths.map(function(w) {
                return { wch: w };
            });

            // Set row heights
            var rowCount = jsonData.length + 1;
            worksheet['!rows'] = [];
            for (var r = 0; r < rowCount; r++) {
                worksheet['!rows'].push({ hpt: 22 });
            }
        }

        // ===== MAKE HEADERS BOLD + UPPERCASE =====
        function formatHeaders(jsonData) {
            if (!jsonData || jsonData.length === 0) return jsonData;
            var headers = []; var hSet = {}; jsonData.forEach(function(row) { Object.keys(row).forEach(function(k) { if (!hSet[k]) { hSet[k] = true; headers.push(k); } }); });
            var upperHeaders = {};
            headers.forEach(function(h) {
                upperHeaders[h] = h.toUpperCase();
            });

            // Rename keys to uppercase
            return jsonData.map(function(row) {
                var newRow = {};
                headers.forEach(function(h) {
                    newRow[h.toUpperCase()] = row[h];
                });
                return newRow;
            });
        }


        // Separate workflows into their own sheets
        var ticketRows = data.filter(function (r) {var w = (r.workflow || '').toLowerCase();return w.indexOf('ticket') !== -1 && w.indexOf('sev') !== -1;});
        var tentpoleCreationRows = data.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('tentpole') !== -1 && w.indexOf('creation') !== -1; });
        var otherRows = data.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('ticket') === -1 && !(w.indexOf('tentpole') !== -1 && w.indexOf('creation') !== -1) && !(w.indexOf('tentpole') !== -1 && w.indexOf('audit') !== -1) && !(w.indexOf('steady state') !== -1 && w.indexOf('audit') !== -1) && !(w.indexOf('tentpole') !== -1 && (w.indexOf('pre-publish') !== -1 || w.indexOf('prepublish') !== -1)) && !(w.indexOf('ticket management') !== -1 && w.indexOf('sev') === -1) && w.indexOf('super audit') === -1; });



        // ===== CREATION WALL-E SHEET =====
        var walleRows = otherRows.filter(function (r) { return (r.workflow || '').toLowerCase().indexOf('wall-e') !== -1; });
        if (walleRows.length > 0) {
            var s1Walle = walleRows.map(function (r, i) {
                var wkNum = '';
                if (r.date) { var pts = r.date.split('/'); if (pts.length === 3) {var dt = new Date(parseInt(pts[2]), parseInt(pts[1]) - 1, parseInt(pts[0])); dt.setHours(0, 0, 0, 0); var th = new Date(dt.getTime()); th.setDate(th.getDate() + 3 - ((th.getDay() + 6) % 7)); var j1 = new Date(th.getFullYear(), 0, 1); wkNum = Math.ceil(((th - j1) / 86400000 + 1) / 7); } }                return { 'Week': wkNum, 'Task No': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'CP Audited': parseInt(r.cp_audited) || 0, 'CP Edited': parseInt(r.cp_edited) || 0, 'CP Created': parseInt(r.cp_created) || 0, 'Auto Snap': parseInt(r.auto_snap) || 0, 'Content Category': r.content_category || '', '3P Title': r.three_p_title || '', 'Task Status': r.task_status || '', 'Comments': r.comments || '' };
            });
            var wsWalle = XLSX.utils.json_to_sheet(formatHeaders(s1Walle));
            autoFitColumns(wsWalle, s1Walle);
            XLSX.utils.book_append_sheet(wb, wsWalle, 'Creation Wall-E');
        }

        // ===== CREATION BACKFILL SHEET =====
        var backfillRows = otherRows.filter(function (r) { return (r.workflow || '').toLowerCase().indexOf('backfill') !== -1; });
        if (backfillRows.length > 0) {
            var s1Backfill = backfillRows.map(function (r, i) {
                var wkNum = '';
                if (r.date) { var pts = r.date.split('/'); if (pts.length === 3) { var dt = new Date(parseInt(pts[2]), parseInt(pts[1]) - 1, parseInt(pts[0])); dt.setHours(0, 0, 0, 0); var th = new Date(dt.getTime()); th.setDate(th.getDate() + 3 - ((th.getDay() + 6) % 7)); var j1 = new Date(th.getFullYear(), 0, 1); wkNum = Math.ceil(((th - j1) / 86400000 + 1) / 7); } }
                return { 'Week': wkNum, 'Task No': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'CP Audited': parseInt(r.cp_audited) || 0, 'CP Edited': parseInt(r.cp_edited) || 0, 'CP Created': parseInt(r.cp_created) || 0, 'Auto Snap': parseInt(r.auto_snap) || 0, '3P Title': r.three_p_title || '', 'Task Status': r.task_status || '', 'Comments': r.comments || '', 'Depth Adding': isBackfillDepth(r) ? 'Yes' : 'No', 'Prod Min': Math.round(calcProdMin(r) * 100) / 100, 'AHT Calculation': backfillCalcNote(r) };
            });
            var wsBF = XLSX.utils.json_to_sheet(formatHeaders(s1Backfill));
            autoFitColumns(wsBF, s1Backfill);
            XLSX.utils.book_append_sheet(wb, wsBF, 'Creation Backfill');

        }

        // ===== CREATION STEADY STATE SHEET =====
        var steadyRows = otherRows.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('steady state') !== -1 && w.indexOf('audit') === -1 && w.indexOf('recheck') === -1; });
        if (steadyRows.length > 0) {
            var s1Steady = steadyRows.map(function (r, i) {
                var wkNum = '';
                if (r.date) { var pts = r.date.split('/'); if (pts.length === 3) { var dt = new Date(parseInt(pts[2]), parseInt(pts[1]) - 1, parseInt(pts[0])); dt.setHours(0, 0, 0, 0); var th = new Date(dt.getTime()); th.setDate(th.getDate() + 3 - ((th.getDay() + 6) % 7)); var j1 = new Date(th.getFullYear(), 0, 1); wkNum = Math.ceil(((th - j1) / 86400000 + 1) / 7); } }
                return { 'Week': wkNum, 'Task No': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Title': r.title || '', 'Series': r.series_title || '', 'Season': r.season_number || '', 'Episode': r.episode_number || '', 'Vendor': r.vendor_name || '', 'Territory': r.territory || '', 'CP Audited': parseInt(r.cp_audited) || 0, 'CP Edited': parseInt(r.cp_edited) || 0, 'CP Created': parseInt(r.cp_created) || 0, 'Auto Snap': parseInt(r.auto_snap) || 0, '3P Title': r.three_p_title || '', 'Task Status': r.task_status || '', 'Comments': r.comments || '' };
            });
            var wsSS = XLSX.utils.json_to_sheet(formatHeaders(s1Steady));
            autoFitColumns(wsSS, s1Steady);
            XLSX.utils.book_append_sheet(wb, wsSS, 'Creation Steady State');
        }


        // ===== CREATION - STEADY STATE RECHECK SHEET =====
        var ssrRows = otherRows.filter(function (r) { return isSSRrec(r); });
        if (ssrRows.length > 0) {
            var s1SSR = ssrRows.map(function (r, i) {
                var wkNum = '';
                if (r.date) { var pts = r.date.split('/'); if (pts.length === 3) { var dt = new Date(parseInt(pts[2]), parseInt(pts[1]) - 1, parseInt(pts[0])); dt.setHours(0, 0, 0, 0); var th = new Date(dt.getTime()); th.setDate(th.getDate() + 3 - ((th.getDay() + 6) % 7)); var j1 = new Date(th.getFullYear(), 0, 1); wkNum = Math.ceil(((th - j1) / 86400000 + 1) / 7); } }
                return { 'Week': wkNum, 'Task No': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Title': r.title || '', 'Series Title': r.series_title || '', 'Season': r.season_number || '', 'Episode': r.episode_number || '', 'Vendor': r.vendor_name || '', 'CP Audited': parseInt(r.cp_audited) || 0, 'CP Edited': parseInt(r.cp_edited) || 0, 'CP Created': parseInt(r.cp_created) || 0, 'Max CP Not Met - Reason Code': r.max_cp_not_met_reason || '', 'Operator Comment': r.operator_comment || '', 'Submission Window': r.task_status || '', 'Comments': r.comments || '', 'Depth Adding': ssrIsDepth(r) ? 'Yes' : 'No', 'Prod Min': Math.round(calcProdMin(r) * 100) / 100, 'AHT Calculation': backfillCalcNote(r) };
            });
            var wsSSR = XLSX.utils.json_to_sheet(formatHeaders(s1SSR));
            autoFitColumns(wsSSR, s1SSR);
            XLSX.utils.book_append_sheet(wb, wsSSR, 'Steady State Recheck');
        }

        // "Ticket Mgmt" sheet - Ticket workflows only (its own columns)
        var s1Ticket = ticketRows.map(function (r, i) {
            var wkNum2 = '';
            if (r.date) {
                var pts2 = r.date.split('/');
                if (pts2.length === 3) {
                    var dt2 = new Date(parseInt(pts2[2]), parseInt(pts2[1]) - 1, parseInt(pts2[0]));
                    dt2.setHours(0, 0, 0, 0);
                    var th2 = new Date(dt2.getTime());
                    th2.setDate(th2.getDate() + 3 - ((th2.getDay() + 6) % 7));
                    var j12 = new Date(th2.getFullYear(), 0, 1);
                    wkNum2 = Math.ceil(((th2 - j12) / 86400000 + 1) / 7);
                }
            }
            return { 'Week': wkNum2, 'Task No': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'Task Number': r.task_number || '', 'VCID': r.vcid || '', 'Issue URL': r.issue_url || '', '# of CPs Edited': parseInt(r.cp_edited) || 0, '# of CPs Created': parseInt(r.cp_created) || 0, '# of CPs Audited': parseInt(r.cp_audited) || 0, '# of Titles': r.num_titles || '', 'VCIDs': r.vcids || '', 'Ticket Type': r.ticket_type || '', 'Ack Time (min)': r.acknowledge_time || '', 'Task Status': r.task_status || '', 'Comments': r.comments || '' };
        });

        // Add sheets to workbook
        if (s1Ticket.length > 0) {
            var wsTkt = XLSX.utils.json_to_sheet(formatHeaders(s1Ticket));
            autoFitColumns(wsTkt, s1Ticket);
            XLSX.utils.book_append_sheet(wb, wsTkt, 'Ticket Mgmt');

        }
        // "Tentpole Creation" sheet
        if (tentpoleCreationRows.length > 0) {
            var s1Tentpole = tentpoleCreationRows.map(function (r, i) {
                var wkNum3 = '';
                if (r.date) {
                    var pts3 = r.date.split('/');
                    if (pts3.length === 3) {
                        var dt3 = new Date(parseInt(pts3[2]), parseInt(pts3[1]) - 1, parseInt(pts3[0]));
                        dt3.setHours(0, 0, 0, 0);
                        var th3 = new Date(dt3.getTime());
                      th3.setDate(th3.getDate() + 3 - ((th3.getDay() + 6) % 7));
                        var j13 = new Date(th3.getFullYear(), 0, 1);
                        wkNum3 = Math.ceil(((th3 - j13) / 86400000 + 1) / 7);
                    }
                }
                return { 'Week': wkNum3, 'Task No': i + 1, 'Date': r.date || '', 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Intake Type': r.intake_type || '', '# of CPs QCed/Audited': parseInt(r.cp_audited) || 0, '# of CPs Edited': parseInt(r.cp_edited) || 0, '# of New CPs Created': parseInt(r.cp_created) || 0, '# of Approved CPs': parseInt(r.cp_approved) || 0, '3rd Party CPs': r.third_party_cps || '', 'Content Type': r.content_type || '', 'Runtime': r.runtime || '', 'Asset Type': r.asset_type || '', 'Creator Comments': r.creator_comments || '', 'Creation Completed': r.creation_completed || '', 'Max Not Met Reason': r.max_not_met_reason || '', 'Task Status': r.task_status || '', 'Comments': r.comments || '' };
            });
            var wsTC = XLSX.utils.json_to_sheet(formatHeaders(s1Tentpole));
            autoFitColumns(wsTC, s1Tentpole);
            XLSX.utils.book_append_sheet(wb, wsTC, 'Tentpole Creation');

        }

        // "Tentpole Audit" sheet - your format: main fields on first CP row only, blank for rest
        var tentpoleAuditRows = data.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('tentpole') !== -1 && w.indexOf('audit') !== -1; });

        if (tentpoleAuditRows.length > 0) {
            var s1TAudit = [];
            var taskNo = 0;

            tentpoleAuditRows.forEach(function (r) {
                taskNo++;
                var wkNum4 = '';
                if (r.date) {
                    var pts4 = r.date.split('/');
                    if (pts4.length === 3) {
                        var dt4 = new Date(parseInt(pts4[2]), parseInt(pts4[1]) - 1, parseInt(pts4[0]));
                        dt4.setHours(0, 0, 0, 0);
                        var th4 = new Date(dt4.getTime());
                        th4.setDate(th4.getDate() + 3 - ((th4.getDay() + 6) % 7));
                        var j14 = new Date(th4.getFullYear(), 0, 1);
                        wkNum4 = Math.ceil(((th4 - j14) / 86400000 + 1) / 7);
                    }
                }

                var cps = r.cuepoints || [];

                if (cps.length === 0) {
                    // No cuepoints - just main fields
                    s1TAudit.push({ 'Week': wkNum4, 'Date': r.date || '', 'Task No': taskNo, 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Met Max CP': r.met_max_cp || '', 'Audits Completed': r.audits_completed || '', 'Max Not Met Reason': r.max_not_met_reason || '', 'Task Status': r.task_status || '', 'Total CPs': r.total_cps || 0, 'CP #': '', 'Creator Comments': '', 'Published Timestamp': '', 'Cue Point Status': '', 'CP Error Code': '', 'Action Detail': '', 'New Timestamp': '' });
                } else {
                    cps.forEach(function (cp, cpIdx) {
                        if (cpIdx === 0) {
                            // First CP row - include ALL main fields
                            s1TAudit.push({ 'Week': wkNum4, 'Date': r.date || '', 'Task No': taskNo, 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Met Max CP': r.met_max_cp || '', 'Audits Completed': r.audits_completed || '', 'Max Not Met Reason': r.max_not_met_reason || '', 'Task Status': r.task_status || '', 'Total CPs': r.total_cps || 0, 'CP #': cp.cp_number || '', 'Creator Comments': cp.creator_comments || '', 'Published Timestamp': cp.published_timestamp || '', 'Cue Point Status': cp.cue_point_status || '', 'CP Error Code': cp.cp_error_code || '', 'Action Detail': cp.action_detail || '', 'New Timestamp': cp.new_timestamp || '' });
                        } else {
                            // Subsequent CP rows - main fields BLANK, only CP data
                            s1TAudit.push({ 'Week': '', 'Date': '', 'Task No': '', 'Workflow': '', 'Start Time': '', 'End Time': '', 'Duration': '', 'VCID': '', 'Met Max CP': '', 'Audits Completed': '', 'Max Not Met Reason': '', 'Task Status': '', 'Total CPs': '', 'CP #': cp.cp_number || '', 'Creator Comments': cp.creator_comments || '', 'Published Timestamp': cp.published_timestamp || '', 'Cue Point Status': cp.cue_point_status || '', 'CP Error Code': cp.cp_error_code || '', 'Action Detail': cp.action_detail || '', 'New Timestamp': cp.new_timestamp || '' });
                        }
                    });
                }

                // Add empty row between tasks
                s1TAudit.push({ 'Week': '', 'Date': '', 'Task No': '', 'Workflow': '', 'Start Time': '', 'End Time': '', 'Duration': '', 'VCID': '', 'Met Max CP': '', 'Audits Completed': '', 'Max Not Met Reason': '', 'Task Status': '', 'Total CPs': '', 'CP #': '', 'Creator Comments': '', 'Published Timestamp': '', 'Cue Point Status': '', 'CP Error Code': '', 'Action Detail': '', 'New Timestamp': '' });
            });
            var wsTA = XLSX.utils.json_to_sheet(formatHeaders(s1TAudit));
            autoFitColumns(wsTA, s1TAudit);
            XLSX.utils.book_append_sheet(wb, wsTA, 'Tentpole Audit');

        }

        // "Steady State Audit" sheet - one row per cuepoint, main fields on first row only
        var ssAuditRows = data.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('steady state') !== -1 && w.indexOf('audit') !== -1; });

        if (ssAuditRows.length > 0) {
            var s1SSAudit = [];
            var ssTaskNo = 0;

            ssAuditRows.forEach(function (r) {
                ssTaskNo++;
                var wkNum5 = '';
                if (r.date) {
                    var pts5 = r.date.split('/');
                    if (pts5.length === 3) {
                        var dt5 = new Date(parseInt(pts5[2]), parseInt(pts5[1]) - 1, parseInt(pts5[0]));
                        dt5.setHours(0, 0, 0, 0);
                        var th5 = new Date(dt5.getTime());
                        th5.setDate(th5.getDate() + 3 - ((th5.getDay() + 6) % 7));
                        var j15 = new Date(th5.getFullYear(), 0, 1);
                        wkNum5 = Math.ceil(((th5 - j15) / 86400000 + 1) / 7);
                    }
                }

                var cps = r.cuepoints || [];

                if (cps.length === 0) {
                    s1SSAudit.push({ 'Week': wkNum5, 'Date': r.date || '', 'Task No': ssTaskNo, 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Title': r.title || '', 'Territory': r.territory || '', 'Vendor': r.vendor_name || '', 'Tier': r.tier || '', 'Task Status': r.task_status || '', 'Total CPs': r.total_cps || 0, 'Prod Min': calcProdMin(r).toFixed(1), 'CP #': '', 'Cuepoint Timestamp': '', 'Cue Point Status': '', 'CP Error Code': '', 'Action Detail': '', 'Modified CP Timestamp': '', 'Comment': r.comment_box || '' });
                } else {
                    cps.forEach(function (cp, cpIdx) {
                        if (cpIdx === 0) {
                            // First row - all main fields
                            s1SSAudit.push({ 'Week': wkNum5, 'Date': r.date || '', 'Task No': ssTaskNo, 'Workflow': r.workflow || '', 'Start Time': timeOnly(r.start_time) || '', 'End Time': timeOnly(r.end_time) || '', 'Duration': r.duration || '', 'VCID': r.vcid || '', 'Title': r.title || '', 'Territory': r.territory || '', 'Vendor': r.vendor_name || '', 'Tier': r.tier || '', 'Task Status': r.task_status || '', 'Total CPs': r.total_cps || 0, 'Prod Min': calcProdMin(r).toFixed(1), 'CP #': cp.cp_number || '', 'Cuepoint Timestamp': cp.cuepoint_timestamp || '', 'Cue Point Status': cp.cue_point_status || '', 'CP Error Code': cp.cp_error_code || '', 'Action Detail': cp.action_detail || '', 'Modified CP Timestamp': cp.modified_cp_timestamp || '', 'Comment': r.comment_box || '' });
                        } else {
                            // Subsequent rows - main fields blank
                            s1SSAudit.push({ 'Week': '', 'Date': '', 'Task No': '', 'Workflow': '', 'Start Time': '', 'End Time': '', 'Duration': '', 'VCID': '', 'Title': '', 'Territory': '', 'Vendor': '', 'Tier': '', 'Task Status': '', 'Total CPs': '', 'Prod Min': '', 'CP #': cp.cp_number || '', 'Cuepoint Timestamp': cp.cuepoint_timestamp || '', 'Cue Point Status': cp.cue_point_status || '', 'CP Error Code': cp.cp_error_code || '', 'Action Detail': cp.action_detail || '', 'Modified CP Timestamp': cp.modified_cp_timestamp || '', 'Comment': '' });
                        }
                    });
                }

                // Empty row between tasks
                s1SSAudit.push({ 'Week': '', 'Date': '', 'Task No': '', 'Workflow': '', 'Start Time': '', 'End Time': '', 'Duration': '', 'VCID': '', 'Title': '', 'Territory': '', 'Vendor': '', 'Tier': '', 'Task Status': '', 'Total CPs': '', 'Prod Min': '', 'CP #': '', 'Cuepoint Timestamp': '', 'Cue Point Status': '', 'CP Error Code': '', 'Action Detail': '', 'Modified CP Timestamp': '', 'Comment': '' });
            });
            var wsSSA = XLSX.utils.json_to_sheet(formatHeaders(s1SSAudit));
            autoFitColumns(wsSSA, s1SSAudit);
            XLSX.utils.book_append_sheet(wb, wsSSA, 'Steady State Audit');
        }

        // "Tentpole Pre-publish" sheet
        var prePubRows = data.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('tentpole') !== -1 && (w.indexOf('pre-publish') !== -1 || w.indexOf('prepublish') !== -1); });

        if (prePubRows.length > 0) {
            var s1PrePub = [];
            var ppTaskNo = 0;

            prePubRows.forEach(function (r) {
                ppTaskNo++;
                var wkNum6 = '';
                if (r.date) {
                    var pts6 = r.date.split('/');
                    if (pts6.length === 3) {
                        var dt6 = new Date(parseInt(pts6[2]), parseInt(pts6[1]) - 1, parseInt(pts6[0]));
                        dt6.setHours(0, 0, 0, 0);
                        var th6 = new Date(dt6.getTime());
                        th6.setDate(th6.getDate() + 3 - ((th6.getDay() + 6) % 7));
                        var j16 = new Date(th6.getFullYear(), 0, 1);
                        wkNum6 = Math.ceil(((th6 - j16) / 86400000 + 1) / 7);
                    }
                }

                s1PrePub.push({
                    'Week': wkNum6,
                    'Date': r.date || '',
                    'Task No': ppTaskNo,
                    'Workflow': r.workflow || '',
                    'Start Time': timeOnly(r.start_time) || '',
                    'End Time': timeOnly(r.end_time) || '',
                    'Duration': r.duration || '',
                    'VCID': r.vcid || '',
                    'Series/Movie': r.series_movie_name || '',
                    'Season': r.season || '',
                    'Episode': r.episode || '',
                    'Partner': r.partner || '',
                    'Territory': r.territory || '',
                    '3rd Party CPs': r.third_party_cps || '',
                    'Title Locked Status': r.title_locked_status || '',
                    'PrePublish Comments': r.prepublish_comments || '',
                    'Ticket Link': r.ticket_link || '',
                    'Recheck PrePub': r.recheck_prepub || '',
                    'PrePublish Complete': r.prepublish_complete || '',
                    'Comments': r.comments || '',
                    'Task Status': r.task_status || '',
                    'Prod Min': calcProdMin(r).toFixed(1)
                });
            });
            var wsPP = XLSX.utils.json_to_sheet(formatHeaders(s1PrePub));
            autoFitColumns(wsPP, s1PrePub);
            XLSX.utils.book_append_sheet(wb, wsPP, 'Tentpole Pre-publish');
        }

        // "Ticket Management" sheet
        var ticketMgmtRows = data.filter(function (r) { var w = (r.workflow || '').toLowerCase(); return w.indexOf('ticket management') !== -1 && w.indexOf('sev') === -1; });

        if (ticketMgmtRows.length > 0) {
            var s1TM = [];
            var tmTaskNo = 0;

            ticketMgmtRows.forEach(function (r) {
                tmTaskNo++;
                var wkNum7 = '';
                if (r.date) {
                    var pts7 = r.date.split('/');
                    if (pts7.length === 3) {
                        var dt7 = new Date(parseInt(pts7[2]), parseInt(pts7[1]) - 1, parseInt(pts7[0]));
                        dt7.setHours(0, 0, 0, 0);
                        var th7 = new Date(dt7.getTime());
                        th7.setDate(th7.getDate() + 3 - ((th7.getDay() + 6) % 7));
                        var j17 = new Date(th7.getFullYear(), 0, 1);
                        wkNum7 = Math.ceil(((th7 - j17) / 86400000 + 1) / 7);
                    }
                }

                s1TM.push({
                    'Week': wkNum7,
                    'Date': r.date || '',
                    'Task No': tmTaskNo,
                    'Workflow': r.workflow || '',
                    'Start Time': timeOnly(r.start_time) || '',
                    'End Time': timeOnly(r.end_time) || '',
                    'Duration': r.duration || '',
                    'Issue ID': r.issue_id || '',
                    'Severity': r.severity || '',
                    '# of Auto Snap': r.auto_snap || '',
                    '# of CPs Created': r.cp_created || '',
                    '# of CPs Edited': r.cp_edited || '',
                    '# of CPs Audited': r.cp_audited || '',
                    '# of Titles': r.num_titles || '',
                    'Acknowledge Time (min)': r.acknowledge_time || '',
                    'VCIDs': r.vcids || '',
                    'Comments': r.comments || '',
                    'Task Status': r.task_status || '',
                    'Prod Min': r.prod_min || calcProdMin(r) || ''
                });
            });
            var wsTM = XLSX.utils.json_to_sheet(formatHeaders(s1TM));
            autoFitColumns(wsTM, s1TM);
            XLSX.utils.book_append_sheet(wb, wsTM, 'Ticket Management');
        }

        // ===== SUPER AUDIT SHEET =====
        var superAuditRows = data.filter(function (r) { return (r.workflow || '').toLowerCase().indexOf('super audit') !== -1; });

        if (superAuditRows.length > 0) {
            var s1SA = [];
            var saTaskNo = 0;

            superAuditRows.forEach(function (r) {
                saTaskNo++;
                var wkNumSA = '';
                if (r.date) {
                    var ptsSA = r.date.split('/');
                    if (ptsSA.length === 3) {
                        var dtSA = new Date(parseInt(ptsSA), parseInt(ptsSA) - 1, parseInt(ptsSA));
                        dtSA.setHours(0, 0, 0, 0);
                        var thSA = new Date(dtSA.getTime());
                        thSA.setDate(thSA.getDate() + 3 - ((thSA.getDay() + 6) % 7));
                        var j1SA = new Date(thSA.getFullYear(), 0, 1);
                        wkNumSA = Math.ceil(((thSA - j1SA) / 86400000 + 1) / 7);
                    }
                }

                s1SA.push({
                    'Week': wkNumSA,
                    'Date': r.date || '',
                    'Task No': saTaskNo,
                    'Workflow': r.workflow || '',
                    'Start Time': timeOnly(r.start_time) || '',
                    'End Time': timeOnly(r.end_time) || '',
                    'Duration': r.duration || '',
                    'VCID': r.vcid || '',
                    'Title': r.title || '',
                    'Series': r.series_title || '',
                    'Season': r.season_number || '',
                    'Episode': r.episode_number || '',
                    'Content Type': r.content_type || '',
                    'Vendor': r.vendor_name || '',
                    'Tier': r.tier || '',
                    'Defect': r.defect || '',
                    'Error Code': r.error_code_sa || '',
                    'Cue Point Status': r.cue_point_status || '',
                    'CP Error Code': r.cp_error_code || '',
                    'Action Detail': r.action_detail || '',
                    'Modified CP Timestamp': r.modified_cp_timestamp || '',
                    'Super Audit Comments': r.super_audit_comments || '',
                    'Task Status': r.task_status || '',
                    'Prod Min': calcProdMin(r).toFixed(1)
                });
            });
            var wsSA = XLSX.utils.json_to_sheet(formatHeaders(s1SA));
            autoFitColumns(wsSA, s1SA);
            XLSX.utils.book_append_sheet(wb, wsSA, 'Super Audit');
        }


        // Summary sheet (all workflows included)
        var wfs = [];
        var wfSeen = {};

        data.forEach(function (r) {
            if (r.workflow && !wfSeen[r.workflow]) {
                wfSeen[r.workflow] = true;
                wfs.push(r.workflow);
            }
        });

        // ── Build Summary Sheet — Grouped by Date ──
        var s2 = [];

        // Collect all unique dates and sort them
        var allDates = {};
        data.forEach(function (r) {
            if (r.date) allDates[r.date] = true;
        });
        var sortedDates = Object.keys(allDates).sort(function (a, b) {
            var pa = a.split('/');
            var pb = b.split('/');
            var da = new Date(pa[2], pa[1] - 1, pa[0]);
            var db = new Date(pb[2], pb[1] - 1, pb[0]);
            return da - db;
        });

        var grandTotalProdMin = 0;
        var pctSumExport = 0, pctDays = 0;

        sortedDates.forEach(function (dateStr) {
            var dayData = data.filter(function (r) { return r.date === dateStr; });

            // Convert date format for NPT/Annotation lookup (dd/mm/yyyy → yyyy-mm-dd)
            var dp = dateStr.split('/');
            var isoDate = dp[2] + '-' +
                (dp[1].length === 1 ? '0' + dp[1] : dp[1]) + '-' +
                (dp[0].length === 1 ? '0' + dp[0] : dp[0]);

            // Date Header Row
            s2.push({
                'Workflow'     : '📅 ' + dateStr,
                'Tasks'        : '',
                'Audited'      : '',
                'Edited'       : '',
                'Created'      : '',
                'Depth Adding' : '',
                'Unworked Titles': '',
                'AHT'          : '',
                'Prod Min'     : '',
                'Working Min'  : '',
                'Prod %'       : ''
            });

            // Workflows for this date
            var dayWFs = {};
            dayData.forEach(function (r) {
                if (r.workflow) {
                    if (!dayWFs[r.workflow]) dayWFs[r.workflow] = [];
                    dayWFs[r.workflow].push(r);
                }
            });

            var dayProdMin = 0;

            Object.keys(dayWFs).forEach(function (wf) {
                var dw = dayWFs[wf];
                var totalProd = dw.reduce(function (s, r) { return s + calcProdMin(r); }, 0);
                var depthCount = 0;
                var createdTotal = 0;
                var auditedTotal = 0;
                var editedTotal = 0;
                var zeroCPCountWF = 0;

                dw.forEach(function (r) {
                    var cpA = parseInt(r.cp_audited) || 0;
                    var cpE = parseInt(r.cp_edited)  || 0;
                    var cpC = parseInt(r.cp_created) || 0;
                    var st  = (r.task_status || '').toLowerCase().trim();

                    // ★ File is Perfect WITH audited CPs → counted as audits, not as a 0.5 task
                    if (isFilePerfectAudited(r)) {
                        auditedTotal += cpA;
                        return;
                    }

                    var isHalfTask = isSSRrec(r) ? (calcProdMinBase(r) === AHT_ZERO_CP) :
                                     (isZeroCPStatus(r.task_status) ||
                                     isWorkflowHalfStatus(r.task_status, r.workflow));

                    if (isHalfTask) {
                        zeroCPCountWF++;
                        return;
                    }

                    if (isNoAHTStatus(r.task_status) || isTicketRec(r)) {
                        return;
                    }

                    var isDepth = isBackfillDepth(r) || ssrIsDepth(r);

                    if (isDepth) {
                        depthCount++;
                        auditedTotal += cpA;
                        editedTotal  += cpE;
                    } else {
                        auditedTotal += cpA;
                        editedTotal  += cpE;
                        createdTotal += cpC;
                    }
                });

                dayProdMin += totalProd;

                s2.push({
                    'Workflow'     : '   ' + wf,
                    'Tasks'        : dw.length,
                    'Audited'      : auditedTotal || '',
                    'Edited'       : editedTotal || '',
                    'Created'      : createdTotal || '',
                    'Depth Adding' : ((wf.toLowerCase().indexOf('backfill') !== -1 || wf.toLowerCase().indexOf('steady state recheck') !== -1) && depthCount > 0) ? depthCount : '',
                    'Unworked Titles': zeroCPCountWF > 0 ? zeroCPCountWF : '',
                    'AHT'          : (function () { var b = benchAhtFor(wf); return (b !== null && dw.length && benchAhtActiveFor(dw[0])) ? b.toFixed(2) : 'Old rates'; })(),
                    'Prod Min'     : totalProd.toFixed(1)
                });
            });

            // NPT for this date
            var nptVal = getNPTForDate(isoDate);
            var nptComment = getNPTCommentForDate(isoDate);
            if (nptVal > 0) {
                s2.push({
                    'Workflow'     : '   NPT: ' + nptVal + ' min' + (nptComment ? ' (' + nptComment + ')' : ''),
                    'Tasks'        : '',
                    'Audited'      : '',
                    'Edited'       : '',
                    'Created'      : '',
                    'Depth Adding' : '',
                    'Unworked Titles': '',
                    'Prod Min'     : ''
                });
            }

            // Day Total Row
            var shiftForDay = getShiftForDate(isoDate);
            var workingForDay = Math.max(0, shiftForDay - nptVal);
            var dayPct = calcProdPct(dayProdMin, shiftForDay, nptVal);
            pctSumExport += dayPct; pctDays++;
            s2.push({
                'Workflow'     : '   DAY TOTAL',
                'Tasks'        : dayData.length,
                'Audited'      : '',
                'Edited'       : '',
                'Created'      : '',
                'Depth Adding' : '',
                'Unworked Titles': '',
                'Prod Min'     : dayProdMin.toFixed(1),
                'Working Min'  : workingForDay.toFixed(1),
                'Prod %'       : dayPct.toFixed(1) + '%'
            });

            // Empty row separator between dates
            s2.push({
                'Workflow'     : '',
                'Tasks'        : '',
                'Audited'      : '',
                'Edited'       : '',
                'Created'      : '',
                'Depth Adding' : '',
                'Unworked Titles': '',
                'Prod Min'     : ''
            });

            grandTotalProdMin += dayProdMin;
        });

        // Grand Total Row at the end
        s2.push({
            'Workflow'     : 'GRAND TOTAL',
            'Tasks'        : data.length,
            'Audited'      : '',
            'Edited'       : '',
            'Created'      : '',
            'Depth Adding' : '',
            'Unworked Titles': '',
            'Prod Min'     : grandTotalProdMin.toFixed(1),
            'Working Min'  : '',
            'Prod %'       : (pctDays ? (pctSumExport / pctDays).toFixed(1) : '0.0') + '% (avg of days)'
        });

        // ← Keep this line as is (already in your script):
        var wsSum = XLSX.utils.json_to_sheet(formatHeaders(s2));
        autoFitColumns(wsSum, s2);
        XLSX.utils.book_append_sheet(wb, wsSum, 'Summary');
        XLSX.writeFile(wb, fn);

        toast('\uD83D\uDCE5 Downloaded ' + data.length + ' records!', 'ok');
    }

    // ===== BUILD UI =====

    function buildUI() {
        if (document.getElementById(UI_ID)) return;
        var root = document.createElement('div');
        root.id = UI_ID;

        var css = document.createElement('style');
        css.textContent = '#act-fab{position:fixed;bottom:20px;right:20px;padding:10px 18px;background:linear-gradient(135deg,#667eea,#764ba2);border:2px solid rgba(255,255,255,0.8);border-radius:8px;color:#fff;font-size:12px;font-weight:bold;letter-spacing:0.5px;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:8px;box-shadow:0 6px 24px rgba(102,126,234,0.5);z-index:2147483644;transition:all .3s;}#act-fab{position:fixed;bottom:20px;right:20px;padding:10px 18px;background:linear-gradient(135deg,#667eea,#764ba2);border:2px solid rgba(255,255,255,0.8);border-radius:8px;color:#fff;font-size:12px;font-weight:bold;letter-spacing:0.5px;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:8px;box-shadow:0 6px 24px rgba(102,126,234,0.5);z-index:2147483644;transition:all .3s;}#act-fab:hover{transform:scale(1.05);box-shadow:0 8px 28px rgba(102,126,234,0.7);}#act-badge{position:absolute;top:-4px;right:-4px;background:linear-gradient(135deg,#ff416c,#ff4b2b);color:#fff;font-size:10px;font-weight:bold;padding:2px 6px;border-radius:9px;min-width:16px;text-align:center;}#act-dot{width:8px;height:8px;background:#00e676;border-radius:50%;position:absolute;bottom:2px;right:2px;box-shadow:0 0 5px #00e676;}#act-timer{display:none;position:fixed;bottom:84px;right:20px;background:#1a1a2e;padding:8px 16px;border-radius:10px;z-index:2147483644;box-shadow:0 4px 18px rgba(0,0,0,.4);align-items:center;gap:6px;font-family:"Courier New",monospace;border:1px solid rgba(0,255,170,.15);}#act-tv{font-size:20px;font-weight:bold;color:#00ffaa;}#act-panel{display:none;position:fixed;bottom:84px;right:20px;background:#fff;border-radius:14px;box-shadow:0 16px 50px rgba(0,0,0,.3);width:540px;height:580px;z-index:2147483644;flex-direction:column;overflow:hidden;resize:both;min-width:360px;min-height:300px;font-family:Arial,sans-serif;}#act-panel.open{display:flex;}.act-hdr{background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;padding:12px 16px;font-weight:bold;font-size:14px;display:flex;justify-content:space-between;align-items:center;flex-shrink:0;}.act-hdr .x{cursor:pointer;font-size:18px;opacity:.8;width:26px;height:26px;display:flex;align-items:center;justify-content:center;border-radius:50%;background:rgba(255,255,255,.15);}.act-hdr .x:hover{opacity:1;background:rgba(255,255,255,.3);}.act-sts{display:grid;grid-template-columns:repeat(6,1fr);gap:5px;padding:10px;background:#f8f9ff;border-bottom:1px solid #eee;flex-shrink:0;}.as{background:#fff;border-radius:8px;padding:8px 3px;text-align:center;box-shadow:0 1px 5px rgba(102,126,234,.06);border:1px solid #f0f0ff;}.as .v{font-size:20px;font-weight:bold;}.as .l{font-size:8px;color:#888;margin-top:2px;}.act-tabs{display:flex;border-bottom:2px solid #f0f0f0;flex-shrink:0;}.act-tab{ flex:1; padding:10px 6px; text-align:center; font-size:10.5px;font-weight:bold;cursor:pointer;border-bottom:3px solid transparent;color:#aaa;transition:all .2s;}.act-tab:hover{color:#667eea;}.act-tab.on{color:#667eea;border-bottom-color:#667eea;}#act-cal{display:none;padding:8px 12px;background:#f9fafb;border-bottom:1px solid #eee;align-items:center;gap:6px;flex-wrap:wrap;flex-shrink:0;}#act-cal input[type=date]{padding:5px 8px;border:1px solid #ddd;border-radius:5px;font-size:10px;}#act-cal button{padding:6px 12px;border:none;border-radius:5px;cursor:pointer;font-weight:bold;font-size:9px;}.csb{background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;}.cdb{background:linear-gradient(135deg,#00c853,#009624);color:#fff;}#act-body{flex:1;overflow-y:auto;padding:10px;}#act-body::-webkit-scrollbar{width:4px;}#act-body::-webkit-scrollbar-thumb{background:#667eea;border-radius:2px;}.act-rec{background:#fff;border:1px solid #f0f0f5;border-radius:10px;padding:12px 14px 12px 28px;margin-bottom:8px;font-size:11px;position:relative;border-left:4px solid #667eea;transition:all .2s;}.act-rec:hover{box-shadow:0 3px 12px rgba(102,126,234,.1);}.act-num{position:absolute;top:10px;left:-12px;background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;width:24px;height:24px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:9px;font-weight:bold;}.act-acts{position:absolute;top:8px;right:8px;display:flex;gap:3px;opacity:.5;}.act-rec:hover .act-acts{opacity:1;}.act-ab{width:22px;height:22px;border:none;border-radius:50%;cursor:pointer;font-size:10px;display:flex;align-items:center;justify-content:center;}.act-ae{background:#fff3e0;}.act-ad{background:#fce4ec;}.act-rtop{display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;}.act-wf{color:#fff;padding:2px 8px;border-radius:16px;font-size:8px;font-weight:bold;}.act-tm{color:#aaa;font-size:8px;}.act-vid{font-weight:bold;color:#1a237e;font-size:11px;margin-bottom:4px;word-break:break-all;}.act-det{color:#555;line-height:1.7;font-size:10px;}.act-chips{margin-top:4px;display:flex;flex-wrap:wrap;gap:3px;}.act-chip{padding:2px 7px;border-radius:16px;font-size:8px;font-weight:bold;}.acs{background:#e8f5e9;color:#2e7d32;border:1px solid #c8e6c9;}.acd{background:#e8eaf6;color:#283593;border:1px solid #c5cae9;}.act2{background:#fff3e0;color:#e65100;border:1px solid #ffe0b2;}.act-btn{width:100%;padding:12px;border:none;border-radius:8px;cursor:pointer;font-weight:bold;font-size:12px;margin:4px 0;}.abg{background:linear-gradient(135deg,#00c853,#009624);color:#fff;}.abb{background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;}.abgr{background:linear-gradient(135deg,#546e7a,#37474f);color:#fff;}.abr{background:linear-gradient(135deg,#ff416c,#ff4b2b);color:#fff;}.aer{display:flex;align-items:center;margin-bottom:7px;}.aer label{width:90px;font-size:10px;font-weight:bold;color:#333333;}.aer input,.aer select{flex:1;padding:8px 10px;border:1px solid #ccc;border-radius:5px;font-size:12px;background:#ffffff;color:#000000;font-weight:500;}.aer input:focus,.aer select:focus{border-color:#667eea;outline:none;}.aer select{background:#ffffff;color:#000000;}';
        actInjectCSS(css.textContent);

        var fab = document.createElement('div');
        fab.id = 'act-fab';
        fab.innerHTML = actH('ATM Tracker');
        root.appendChild(fab);

        var timer = document.createElement('div');
        timer.id = 'act-timer';
        timer.innerHTML = actH('<div style="display:flex;flex-direction:column;align-items:center;"><div style="font-size:8px;color:#888;letter-spacing:1px;">TASK TIME</div><span id="act-tv">00:00</span>' +
            '<div id="act-live-var" style="display:none;margin-top:2px;min-width:230px;font-family:Arial,sans-serif;font-size:9.5px;line-height:1.45;color:#ccc;text-align:left;white-space:nowrap;"></div></div>');
        root.appendChild(timer);


        var panel = document.createElement('div');
        panel.id = 'act-panel';
        var wfOptions = '<option value="">Auto Detect</option>';
        var wfAdded = {};
        WF_MAP.forEach(function (w) { if (!wfAdded[w[1]]) { wfAdded[w[1]] = true; wfOptions += '<option value="' + w[1] + '"' + (_manualWF === w[1] ? ' selected' : '') + '>' + w[1] + '</option>'; } });
        panel.innerHTML = actH('<div class="act-hdr"><span>📊 ATM Tracker <span style="font-size:9px;opacity:.7;">v' + VERSION + '</span></span><div style="display:flex;gap:6px;align-items:center;"><span class="x" id="act-min" title="Minimize"><svg width="12" height="12" viewBox="0 0 12 12" style="display:block;"><line x1="2" y1="9" x2="10" y2="9" stroke="#fff" stroke-width="2" stroke-linecap="round"/></svg></span><span class="x" id="act-max" title="Maximize"><svg width="12" height="12" viewBox="0 0 12 12" style="display:block;"><rect x="1" y="1" width="10" height="10" rx="1.5" fill="none" stroke="#fff" stroke-width="2"/></svg></span><span class="x" id="act-close">✖</span></div></div>' +

            '<div id="act-wf-row" style="display:flex;align-items:center;gap:8px;padding:10px 14px;background:#f0f2ff;border-bottom:1px solid #e8eaf6;flex-shrink:0;"><label style="font-size:11px;font-weight:bold;color:#333;">Workflow:</label><select id="act-wf-sel" style="width:180px;padding:6px 10px;border:1px solid #c5cae9;border-radius:6px;font-size:11px;font-weight:600;background:#fff;color:#333;cursor:pointer;outline:none;">' + wfOptions + '</select></div>' +
            // ── STATUS TRACKING SECTION (with Fetch Button) ──
            '<div id="atm-status-section" style="padding:10px;background:#f8f9ff;border-bottom:1px solid #eee;flex-shrink:0;">' +
                '<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px;">' +
                    '<span style="font:bold 10px Arial;color:#666;letter-spacing:1px;">⏱️ SHIFT STATUS</span>' +
                    '<div style="display:flex;align-items:center;gap:6px;">' +
                        '<span id="status-last-fetched" style="font:9px Arial;color:#999;">Not fetched yet</span>' +
                        '<span id="status-current-val" style="font:bold 10px Arial;color:#fff;background:#4CAF50;padding:2px 8px;border-radius:10px;">--</span>' +
                        '<button id="atm-fetch-status-btn" style="font:bold 10px Arial;color:#fff;background:#1565c0;border:none;padding:4px 10px;border-radius:6px;cursor:pointer;">🔄 Fetch</button>' +
                    '</div>' +
                '</div>' +
                '<div style="display:grid;grid-template-columns:repeat(4,1fr);gap:5px;">' +
                    '<div style="background:#fff;border-radius:8px;padding:8px 3px;text-align:center;box-shadow:0 1px 5px rgba(102,126,234,.06);border:1px solid #f0f0ff;">' +
                        '<div id="status-available-val" style="font-size:20px;font-weight:bold;color:#2e7d32;">--</div>' +
                        '<div style="font-size:8px;color:#888;margin-top:2px;">🟢 Available</div>' +
                    '</div>' +
                    '<div style="background:#fff;border-radius:8px;padding:8px 3px;text-align:center;box-shadow:0 1px 5px rgba(102,126,234,.06);border:1px solid #f0f0ff;">' +
                        '<div id="status-break-val" style="font-size:20px;font-weight:bold;color:#e65100;">--</div>' +
                        '<div style="font-size:8px;color:#888;margin-top:2px;">☕ Break</div>' +
                    '</div>' +
                    '<div style="background:#fff;border-radius:8px;padding:8px 3px;text-align:center;box-shadow:0 1px 5px rgba(102,126,234,.06);border:1px solid #f0f0ff;">' +
                        '<div id="status-lunch-val" style="font-size:20px;font-weight:bold;color:#e65100;">--</div>' +
                        '<div style="font-size:8px;color:#888;margin-top:2px;">🍽️ Lunch</div>' +
                    '</div>' +
                    '<div style="background:#fff;border-radius:8px;padding:8px 3px;text-align:center;box-shadow:0 1px 5px rgba(102,126,234,.06);border:1px solid #f0f0ff;">' +
                        '<div id="status-npt-val" style="font-size:20px;font-weight:bold;color:#c62828;">--</div>' +
                        '<div style="font-size:8px;color:#888;margin-top:2px;">⏸️ NPT</div>' +
                    '</div>' +
                '</div>' +
            '</div>' +
            '<div class="act-sts" id="act-stats"></div>' +
            '<div class="act-tabs"><div class="act-tab on" data-t="today">\u{1F3AC} Today</div><div class="act-tab" data-t="calendar">\u{1F4C6} Calendar</div><div class="act-tab" data-t="summary">\u{1F4CA} Summary</div><div class="act-tab" data-t="export">\u{1F4E5} Export</div></div>' +
            '<div id="act-cal">' +
            '<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">' +
            '<label style="font-size:9px;font-weight:bold;color:#555;">From:</label><input type="date" id="act-cal-date" value="' + todayISO() + '" style="font-size:11px;">' +
            '<label style="font-size:9px;font-weight:bold;color:#555;">To:</label><input type="date" id="act-cal-date-to" value="' + todayISO() + '" style="font-size:11px;">' +
            '<button class="csb" id="act-cshow">🔍 View</button><button class="cdb" id="act-cdl">📥 Export</button>' +
            '</div></div>' +
            '<div id="act-body"></div>');



        root.appendChild(panel);

        document.body.appendChild(root);
        actFixInline(root);

        fab.onclick = function (e) {
            e.stopPropagation(); panel.classList.toggle('open');
            if (panel.classList.contains('open')) {
                refreshStats();
                try { _summaryDateVal = ''; } catch (er) {}
                showTab('summary');   // ★ open directly on Summary → Ops Consistency
                setTimeout(function () {
                    var b = document.getElementById('act-body'); if (!b) return;
                    var ds = b.querySelectorAll('div');
                    for (var i = 0; i < ds.length; i++) {
                        if ((ds[i].textContent || '').indexOf('\u{1F4CB} Ops Consistency') === 0) { ds[i].scrollIntoView({ block: 'start' }); break; }
                    }
                }, 150);
            }
        };
        document.getElementById('act-close').onclick = function () { panel.classList.remove('open'); };
        var _isMaximized = false;
        // ★ Remember the panel size the user drags to (kept after close / reopen / page reload)
        var PANEL_SIZE_KEY = 'act_panel_size';
        try {
            var _ps = JSON.parse(localStorage.getItem(PANEL_SIZE_KEY) || 'null');
            if (_ps && _ps.w >= 360 && _ps.h >= 300) { panel.style.width = _ps.w + 'px'; panel.style.height = _ps.h + 'px'; }
        } catch (e) {}
        if (window.ResizeObserver) {
            var _psTimer = null;
            new ResizeObserver(function () {
                if (_isMaximized || !panel.classList.contains('open')) return;
                var w = panel.offsetWidth, h = panel.offsetHeight;
                if (w < 360 || h < 300) return;
                clearTimeout(_psTimer);
                _psTimer = setTimeout(function () {
                    panel.style.width = w + 'px'; panel.style.height = h + 'px';
                    localStorage.setItem(PANEL_SIZE_KEY, JSON.stringify({ w: w, h: h }));
                }, 300);
            }).observe(panel);
        }
        var _prevStyle = {};
        document.getElementById('act-max').onclick = function (e) {
            e.stopPropagation();
            if (!_isMaximized) {
                _prevStyle.width = panel.style.width;
                _prevStyle.height = panel.style.height;
                _prevStyle.bottom = panel.style.bottom;
                _prevStyle.right = panel.style.right;
                _prevStyle.top = panel.style.top;
                _prevStyle.left = panel.style.left;
                _prevStyle.borderRadius = panel.style.borderRadius;
                panel.style.width = '100vw';
                panel.style.height = '100vh';
                panel.style.bottom = '0';
                panel.style.right = '0';
                panel.style.top = '0';
                panel.style.left = '0';
                panel.style.borderRadius = '0';
                panel.style.resize = 'none';
                document.getElementById('act-max').innerHTML = actH('<svg width="12" height="12" viewBox="0 0 12 12" style="display:block;"><rect x="2.5" y="0.5" width="9" height="9" rx="1.5" fill="none" stroke="#fff" stroke-width="1.5"/><rect x="0.5" y="2.5" width="9" height="9" rx="1.5" fill="none" stroke="#fff" stroke-width="1.5"/></svg>');
                _isMaximized = true;
            } else {
                panel.style.width = _prevStyle.width || '';
                panel.style.height = _prevStyle.height || '';
                panel.style.bottom = _prevStyle.bottom || '84px';
                panel.style.right = _prevStyle.right || '20px';
                panel.style.top = _prevStyle.top || '';
                panel.style.left = _prevStyle.left || '';
                panel.style.borderRadius = _prevStyle.borderRadius || '14px';
                panel.style.resize = 'both';
                document.getElementById('act-max').innerHTML = actH('<svg width="12" height="12" viewBox="0 0 12 12" style="display:block;"><rect x="1" y="1" width="10" height="10" rx="1.5" fill="none" stroke="#fff" stroke-width="2"/></svg>');
                _isMaximized = false;
            }
        };
        document.getElementById('act-min').onclick = function (e) { e.stopPropagation(); panel.classList.remove('open'); };
        document.addEventListener('click', function (e) { if (_isFetching) return; if (!root.contains(e.target) && !document.getElementById('act-ovr') &&!e.target.closest('#act-ovr') && !document.getElementById('act-del-confirm') && !e.target.closest('#act-del-confirm') && !window._annotPromptOpen && !e._actOverlayClosed)panel.classList.remove('open');});
        panel.querySelectorAll('.act-tab').forEach(function (tab) { tab.onclick = function () { showTab(tab.dataset.t); }; });
        document.getElementById('act-cshow').onclick = renderCal;
        // ★ FIX: the Calendar tab's Export button had no click handler
        var _calExpBtn = document.getElementById('act-cdl');
        if (_calExpBtn) _calExpBtn.onclick = function (e) { e.stopPropagation(); exportCal(); };
        // Workflow dropdown logic (moved from top bar)
        var wfSel = document.getElementById('act-wf-sel');
        if (wfSel) {
            wfSel.addEventListener('change', function () {
                _manualWF = this.value;
                toast('🎯 Workflow: ' + (this.value || 'Auto Detect'), 'info');
                 showTicketSev2SubWF();

            });
        }


        updateBadge();
        startTimer();
        setTimeout(initStatusTracking, 1500);
    }



    // ═══════════════════════════════════════════════════════════
    // STATUS TRACKING — Fetch from ATM Aux Status Metrics Table
    // (Following ATM Suite scraper pattern)
    // ═══════════════════════════════════════════════════════════

    var STATUS_STORAGE_KEY = 'atm_tracker_status_data';
    var SHIFT_TOTAL = 480;
    var BREAK_LUNCH_LIMIT = 60;

    // ─── Storage — Persistent ──────────────────────────────────

    function getStoredStatusData() {
        var today = actTodayKey();
        var all = JSON.parse(localStorage.getItem(STATUS_STORAGE_KEY) || '{}');
        return all[today] || null;
    }

    function saveStoredStatusData(data) {
        var today = actTodayKey();
        var all = JSON.parse(localStorage.getItem(STATUS_STORAGE_KEY) || '{}');
        all[today] = data;
        localStorage.setItem(STATUS_STORAGE_KEY, JSON.stringify(all));
    }

    // ─── Check if Metrics Table is Rendered ────────────────────

    function isMetricsTableRendered() {
        var table = findAssociateMetricsTable();
        if (!table) return false;
        var tbody = table.querySelector('tbody');
        if (!tbody || tbody.children.length === 0) return false;
        return true;
    }

    // ─── Find the Associate Metrics Table ──────────────────────
    // Matches table with headers: Login, Available, Break, Lunch
    // Same approach as reference script's _findMetricsTable()

    function findAssociateMetricsTable() {
        var tables = document.querySelectorAll('table');
        for (var i = 0; i < tables.length; i++) {
            var headers = tables[i].querySelectorAll('thead th');
            if (headers.length < 10) continue;
            var hasLogin = false;
            var hasAvailable = false;
            var hasBreak = false;
            var hasLunch = false;
            for (var j = 0; j < headers.length; j++) {
                var txt = (headers[j].textContent || '').replace(/\s+/g, ' ').trim();
                if (txt === 'Login') hasLogin = true;
                if (txt === 'Available') hasAvailable = true;
                if (txt === 'Break') hasBreak = true;
                if (txt === 'Lunch') hasLunch = true;
            }
            if (hasLogin && hasAvailable && hasBreak && hasLunch) return tables[i];
        }
        return null;
    }

    // ─── Build Column Map (same as reference) ──────────────────

    function statusBuildColumnMap(table) {
        var map = {};
        if (!table) return map;
        var headers = table.querySelectorAll('thead th');
        for (var i = 0; i < headers.length; i++) {
            var txt = (headers[i].textContent || '').replace(/\s+/g, ' ').trim();
            if (txt) map[txt] = i;
        }
        return map;
    }

    // ─── Find Operator Rows by Alias (same as reference) ───────

    function findOperatorRowsByAlias(table) {
        var matches = [];
        if (!table) return matches;
        var tbody = table.querySelector('tbody');
        if (!tbody) return matches;
        var rows = tbody.querySelectorAll('tr');

        // Try to get operator alias
        var alias = '';
        try {
            // Method 1: From ATM global
            if (typeof unsafeWindow !== 'undefined' && unsafeWindow.ATM &&
                unsafeWindow.ATM.getOperatorAlias) {
                alias = unsafeWindow.ATM.getOperatorAlias();
            }
        } catch (e) {}

        if (!alias) {
            try {
                // Method 2: From page element (username display)
                var userEl = document.querySelector('[data-testid="user-alias"], .user-alias, .operator-alias');
                if (userEl) alias = (userEl.textContent || '').trim();
            } catch (e) {}
        }

        if (!alias) {
            try {
                // Method 3: From URL or cookie
                var match = document.cookie.match(/(?:^|;\s*)user_alias=([^;]+)/);
                if (match) alias = match[1];
            } catch (e) {}
        }

        // If we have alias, find matching rows
        if (alias) {
            var want = alias.toLowerCase();
            for (var i = 0; i < rows.length; i++) {
                var firstCell = rows[i].querySelector('td, th');
                if (!firstCell) continue;
                var txt = (firstCell.textContent || '').trim().toLowerCase();
                if (txt === want) matches.push(rows[i]);
            }
        }

        // If no alias found or no matching rows, take ALL rows
        // (single-user view shows only your data)
        if (matches.length === 0) {
            for (var j = 0; j < rows.length; j++) {
                matches.push(rows[j]);
            }
        }

        return matches;
    }

    // ─── Parse Minutes from Cell ───────────────────────────────

    function statusParseCell(text) {
        if (!text) return 0;
        text = String(text).replace(/\s+/g, '').replace(/,/g, '').trim();
        if (text === '' || text === '-' || text === 'N/A') return 0;
        var hm = text.match(/^(?:(\d+)h)?(?:(\d+)m)?(?:(\d+)s)?$/i);   // e.g. 1h20m, 0h29m18s
        if (hm && (hm[1] || hm[2] || hm[3])) return (+hm[1] || 0) * 60 + (+hm[2] || 0) + (+hm[3] || 0) / 60;
        var num = parseFloat(text);
        return isNaN(num) ? 0 : num;
    }

    // ─── Parse Single Row (same as reference parseMetricsRow) ──

    function statusParseRow(row, colMap) {
        if (!row || !colMap) return null;
        var cells = row.querySelectorAll('th, td');
        if (cells.length < 5) return null;

        function readByHeader(h) {
            var idx = colMap[h];
            if (idx === undefined) {
                // ★ tolerant match: ignore case, spaces, sort icons, "(min)" etc.
                var want = String(h).toLowerCase().replace(/\(.*?\)/g, '').replace(/[^a-z]/g, '');
                for (var k in colMap) {
                    if (!colMap.hasOwnProperty(k)) continue;
                    var got = String(k).toLowerCase().replace(/\(.*?\)/g, '').replace(/[^a-z]/g, '');
                    if (got === want) { idx = colMap[k]; break; }
                }
            }
            if (idx === undefined || idx < 0 || idx >= cells.length) return '';
            return (cells[idx].textContent || '').trim();
        }

        return {
            workflow:          readByHeader('Workflow'),
            subWorkflow:       readByHeader('Sub Workflow'),
            currentStatus:     readByHeader('Current Status'),
            completedTasks:    statusParseCell(readByHeader('Completed Tasks')),
            assignedTasks:     statusParseCell(readByHeader('Assigned Tasks')),
            avgHandleTime:     statusParseCell(readByHeader('Avg Handle Time (min)')),
            taskTime:          statusParseCell(readByHeader('Total Task Time (min)')),
            available:         statusParseCell(readByHeader('Available')),
            'break':           statusParseCell(readByHeader('Break')),
            lunch:             statusParseCell(readByHeader('Lunch')),
            personalTime:      statusParseCell(readByHeader('Personal Time')),
            meeting:           statusParseCell(readByHeader('Meeting')),
            training:          statusParseCell(readByHeader('Training')),
            project:           statusParseCell(readByHeader('Project')),
            noVolume:          statusParseCell(readByHeader('No Volume')),
            systemOutage:      statusParseCell(readByHeader('System Outage')),
            smeAudits:         statusParseCell(readByHeader('SME Audits')),
            smeWorkAllocation: statusParseCell(readByHeader('SME Work Allocation'))
        };
    }

    // ─── Aggregate All Rows (same as reference) ────────────────

    function statusAggregateRows(parsedRows) {
        var agg = {
            available: 0, 'break': 0, lunch: 0, personalTime: 0,
            meeting: 0, training: 0, project: 0,
            noVolume: 0, systemOutage: 0,
            smeAudits: 0, smeWorkAllocation: 0,
            taskTime: 0, completedTasks: 0,
            currentStatus: ''
        };

        if (!parsedRows || parsedRows.length === 0) return agg;

        var numKeys = ['available', 'break', 'lunch', 'personalTime',
                       'meeting', 'training', 'project', 'noVolume',
                       'systemOutage', 'smeAudits', 'smeWorkAllocation',
                       'taskTime', 'completedTasks'];

        for (var r = 0; r < parsedRows.length; r++) {
            var f = parsedRows[r];
            if (!f) continue;

            for (var k = 0; k < numKeys.length; k++) {
                var key = numKeys[k];
                agg[key] += Number(f[key] || 0);
            }

            // Take the non-Offline status as current
            var st = f.currentStatus || '';
            if (st && st !== '-' && st.toLowerCase() !== 'offline') {
                agg.currentStatus = st;
            }
        }

        // If all rows are Offline, set that
        if (!agg.currentStatus && parsedRows.length > 0) {
            agg.currentStatus = parsedRows[0].currentStatus || 'Offline';
        }

        return agg;
    }

    // ─── Main Scrape Function ──────────────────────────────────

    function statusScrapeAndProcess() {
        if (!isMetricsTableRendered()) {
            console.log('[ATM Tracker Status] Metrics table not rendered');
            return null;
        }

        var table = findAssociateMetricsTable();
        var colMap = statusBuildColumnMap(table);
        var rows = findOperatorRowsByAlias(table);

        console.log('[ATM Tracker Status] Found ' + rows.length + ' rows');
        console.log('[ATM Tracker Status] Columns:', Object.keys(colMap).join(', '));

        if (rows.length === 0) {
            console.log('[ATM Tracker Status] No operator rows found');
            return null;
        }

        // Parse each row
        var parsedRows = [];
        for (var i = 0; i < rows.length; i++) {
            var parsed = statusParseRow(rows[i], colMap);
            if (parsed) parsedRows.push(parsed);
        }

        // Aggregate across all rows
        var agg = statusAggregateRows(parsedRows);
        console.log('[ATM Tracker Status] Aggregated:', JSON.stringify(agg));

        return agg;
    }

   // ─── Calculate Display Categories ──────────────────────────

    function statusCalculateCategories(agg) {
        if (!agg) return null;

       // Available Time = Available + SME Audits + SME Work Allocation
        var availableTime = agg.available +
                           agg.smeAudits + agg.smeWorkAllocation;

        var breakTime = agg['break'];
        var lunchTime = agg.lunch;
        var breakLunchTotal = breakTime + lunchTime;

        // NPT = Meeting + No Volume + System Outage + Personal Time + Training + Project
        var nptTime = agg.meeting + agg.noVolume +
                     agg.systemOutage + agg.personalTime +
                     agg.training + agg.project;

        // Available Time = Raw value from ATM (no subtraction of NPT/Break/Lunch)
        var availableRemaining = availableTime;
        if (availableRemaining < 0) availableRemaining = 0;

        return {
            availableUsed: availableTime,
            availableRemaining: availableRemaining,
            breakTime: breakTime,
            lunchTime: lunchTime,
            breakLunchTotal: breakLunchTotal,
            nptTime: nptTime,
            currentStatus: agg.currentStatus,
            taskTime: agg.taskTime,
            completedTasks: agg.completedTasks
        };
    }


    // ─── Fetch Button Handler ──────────────────────────────────

    function onFetchStatusClick() {
         _isFetching = true;
        var fetchBtn = document.getElementById('atm-fetch-status-btn');
        if (fetchBtn) {
            fetchBtn.textContent = '⏳';
            fetchBtn.disabled = true;
            fetchBtn.style.opacity = '0.6';
        }

        // Step 1: Try to find and click the Associate Metrics tab
        var tabs = document.querySelectorAll('[role="tab"], a, button, span');
        var clickedTab = false;
        for (var i = 0; i < tabs.length; i++) {
            var txt = (tabs[i].textContent || '').replace(/\s+/g, ' ').trim();
            if (txt.indexOf('Associate Metrics') !== -1 || txt.indexOf('Aux Status') !== -1) {
                tabs[i].click();
                clickedTab = true;
                console.log('[ATM Tracker Status] Clicked Associate Metrics tab');
                break;
            }
        }

        // Step 2: Click "Fetch Metrics" button on the ATM page
        setTimeout(function () {
            var allBtns = document.querySelectorAll('button, [role="button"]');
            for (var b = 0; b < allBtns.length; b++) {
                var btnTxt = (allBtns[b].textContent || '').replace(/\s+/g, ' ').trim();
                if (allBtns[b].id === 'atm-fetch-status-btn' || (allBtns[b].closest && (allBtns[b].closest('#' + UI_ID) || allBtns[b].closest('#act-panel')))) continue;
                if (btnTxt.indexOf('Fetch Metrics') !== -1) {
                    allBtns[b].click();
                    console.log('[ATM Tracker Status] Clicked Fetch Metrics button');
                    break;
                }
            }

            // Step 3: Wait for table to populate, then scrape
            var retryCount = 0;
            var retryInterval = setInterval(function () {
                retryCount++;
                var agg = statusScrapeAndProcess();
                // ★ ATM needs a moment to load the new numbers - don't take the very first read
                if (retryCount < 2) return;

                if (agg && (agg.available > 0 || agg['break'] > 0 ||
                    agg.lunch > 0 || agg.completedTasks > 0)) {
                    clearInterval(retryInterval);
                    statusProcessAndSave(agg);
                    statusResetFetchBtn();
                    return;
                }

                if (retryCount >= 8) {
                    clearInterval(retryInterval);
                    showStatusNotification(
                        'Could not fetch metrics data.\n' +
                        'Please navigate to "Associate Metrics" tab,\n' +
                        'click "Fetch Metrics", then try again.',
                        'warn'
                    );
                    statusResetFetchBtn();
                }
            }, 2000);
        }, clickedTab ? 1500 : 500);
    }



    // ─── Process and Save ──────────────────────────────────────

    function statusProcessAndSave(agg) {
        var cats = statusCalculateCategories(agg);
        if (!cats) return;

        var data = {
            availableUsed: cats.availableUsed,
            availableRemaining: cats.availableRemaining,
            breakTime: cats.breakTime,
            lunchTime: cats.lunchTime,
            breakLunchTotal: cats.breakLunchTotal,
            nptTime: cats.nptTime,
            currentStatus: cats.currentStatus,
            taskTime: cats.taskTime,
            completedTasks: cats.completedTasks,
            lastFetched: Date.now()
        };

        saveStoredStatusData(data);
        statusUpdateBoxes(data);

        // Update NPT in existing ATM Tracker system
        var today = actTodayKey();
        var nptData = JSON.parse(localStorage.getItem('atm_tracker_npt') || '{}');
        nptData[today] = Math.round(cats.nptTime);
        localStorage.setItem('atm_tracker_npt', JSON.stringify(nptData));


        showStatusNotification(
            'Status fetched successfully!\n' +
            'Available: ' + Math.round(cats.availableRemaining) + ' min | ' +
            'Break: ' + Math.round(cats.breakTime) + ' min | ' +
            'Lunch: ' + Math.round(cats.lunchTime) + ' min',
            'success'
        );
    }

    // ─── Reset Fetch Button ────────────────────────────────────
    function statusResetFetchBtn() {
        _isFetching = false;

        var fetchBtn = document.getElementById('atm-fetch-status-btn');
        if (fetchBtn) {
            fetchBtn.textContent = '🔄 Fetch';
            fetchBtn.disabled = false;
            fetchBtn.style.opacity = '1';
        }
    }
    // ─── Update Status Boxes ───────────────────────────────────

    function statusUpdateBoxes(data) {
        if (!data) return;

        var avBox = document.getElementById('status-available-val');
        var brBox = document.getElementById('status-break-val');
        var luBox = document.getElementById('status-lunch-val');
        var npBox = document.getElementById('status-npt-val');
        var stBox = document.getElementById('status-current-val');
        var timeBox = document.getElementById('status-last-fetched');

        if (avBox) avBox.textContent = Math.round(data.availableRemaining);
        if (brBox) brBox.textContent = Math.round(data.breakTime);
        if (luBox) luBox.textContent = Math.round(data.lunchTime);
        if (npBox) npBox.textContent = Math.round(data.nptTime);
        if (stBox) stBox.textContent = data.currentStatus || '--';

        if (timeBox && data.lastFetched) {
            var d = new Date(data.lastFetched);
            var h = d.getHours();
            var m = d.getMinutes();
            var ampm = h >= 12 ? 'PM' : 'AM';
            h = h % 12 || 12;
            timeBox.textContent = h + ':' + (m < 10 ? '0' : '') + m + ' ' + ampm;
        }

        // Color coding for Break + Lunch
        var totalBL = (data.breakTime || 0) + (data.lunchTime || 0);
        var blColor = '#2e7d32';
        if (totalBL >= 60) blColor = '#c62828';
        else if (totalBL >= 50) blColor = '#e65100';
        if (brBox) brBox.style.color = blColor;
        if (luBox) luBox.style.color = blColor;
    }


    // ─── Professional Notification ─────────────────────────────

    function showStatusNotification(msg, type) {
        var existing = document.getElementById('atm-status-notif');
        if (existing) existing.remove();

        var bg = '#2e7d32';
        var icon = '✅';
        var title = 'ATM Tracker';
        if (type === 'warn') { bg = '#e6a817'; icon = '⚠️'; title = 'Warning'; }
        if (type === 'error') { bg = '#d32f2f'; icon = '🚨'; title = 'Alert'; }
        if (type === 'success') { bg = '#2e7d32'; icon = '✅'; title = 'Success'; }

        var n = document.createElement('div');
        n.id = 'atm-status-notif';
        actCss(n, 'position:fixed;top:20px;left:50%;transform:translateX(-50%);' +
            'padding:16px 24px;background:' + bg + ';color:#fff;border-radius:12px;' +
            'z-index:999999;font:14px/1.5 Arial,sans-serif;white-space:pre-line;' +
            'box-shadow:0 8px 32px rgba(0,0,0,.3);max-width:420px;text-align:center;');
        n.innerHTML = actH('<div style="font-size:16px;margin-bottom:6px;">' + icon +
            ' <b>' + title + '</b></div>' +
            '<div style="font-size:13px;">' + msg + '</div>');
        document.body.appendChild(n);

        setTimeout(function () {
            n.style.transition = 'opacity 0.4s ease';
            n.style.opacity = '0';
            setTimeout(function () { n.remove(); }, 400);
        }, 6000);
    }

    // ─── Initialize Status Tracking ────────────────────────────

    function initStatusTracking() {
        // Load saved data from localStorage (persists on refresh!)
        var savedData = getStoredStatusData();
        if (savedData) {
            statusUpdateBoxes(savedData);
        }

        // Attach fetch button click handler
        var fetchBtn = document.getElementById('atm-fetch-status-btn');
        if (fetchBtn) {
            fetchBtn.addEventListener('click', function (ev) { if (ev && ev.isTrusted) { window._ocUserFetch = true; setTimeout(function () { window._ocUserFetch = false; }, 20000); } onFetchStatusClick(ev); });
        }
        startAuxWatcher();   // ← ADD THIS ONE LINE
    }


    // ===== AUTO-FETCH ON AUX STATE CHANGE =====
    // Watches for "Status changed to..." banner on the page
    var _lastDetectedAux = '';
    var _autoFetchInterval = null;

    function startAuxWatcher() {
        if (_autoFetchInterval) clearInterval(_autoFetchInterval);

        _autoFetchInterval = setInterval(function () {
            var currentAux = detectCurrentAuxState();

            if (!currentAux) return;

            if (_lastDetectedAux && currentAux !== _lastDetectedAux) {
                // Only auto-fetch if changed to something OTHER than Available
                if (currentAux !== 'available') {
                    console.log('[ATM Tracker] AUX changed: ' +
                        _lastDetectedAux + ' → ' + currentAux + ' | Auto-fetching...');
                    autoTriggerFetch();
                }
            }

            _lastDetectedAux = currentAux;
        }, 3000); // Check every 3 seconds
    }

    // --- Detect AUX by finding "Status changed to ___" banner ---
    function detectCurrentAuxState() {
        // Search for the green banner text "Status changed to ..."
        var allElements = document.querySelectorAll('span, div, p');
        for (var i = 0; i < allElements.length; i++) {
            var el = allElements[i];
            if (el.children.length > 3) continue;
            var t = (el.innerText || '').trim();
            if (t.length > 50 || t.length < 10) continue;

            // Match "Status changed to Available/Break/Lunch/etc."
            var match = t.match(/Status changed to\s+(.+)/i);
            if (match) {
                return match[1].trim().toLowerCase();
            }
        }

        // Fallback: check the 3rd .custom-nav-utility
        var allNavUtils = document.querySelectorAll('.custom-nav-utility');
        if (allNavUtils.length >= 3) {
            var t2 = (allNavUtils[2].innerText || '').trim().toLowerCase();
            var knownStates = [
                'available', 'break', 'lunch', 'offline',
                'personal time', 'meeting', 'training', 'project',
                'no volume', 'system outage',
                'sme audits', 'sme work allocation'
            ];
            if (knownStates.indexOf(t2) !== -1) {
                return t2;
            }
        }

        return null;
    }

    // --- Auto-trigger the fetch ---
    function autoTriggerFetch() {
        if (_isFetching) return;
        toast('🔄 AUX changed → Auto-fetching metrics...', 'info');
        onFetchStatusClick();
    }


    // ===== KEYBOARD =====
    document.addEventListener('keydown', function (e) {
        if (e.ctrlKey && e.shiftKey && e.key === 'E') { e.preventDefault(); doExport('all'); }
        if (e.ctrlKey && e.shiftKey && e.key === 'T') { e.preventDefault(); doExport('today'); }
        // ★ Manual timer start (for a task that is already open and has no timer running)
        if (e.ctrlKey && e.shiftKey && (e.key === 'S' || e.key === 's')) {
            e.preventDefault();
            var _a = getAct();
            if (_a && _a.ts) { toast('\u23F1 Timer is already running', 'info'); }
            else {
                var _wfM = _manualWF || detectWF();
                setAct({ st: now(), ts: Date.now(), wf: _wfM });
                startTimer();
                toast('\u23F1 Timer started! (' + _wfM + ')', 'info');
            }
        }
    });



    // ===== BOOT (ATM Suite pattern) =====
    function boot() {
        if (window.location.href.indexOf('cuepoint') !== -1) return;
        if (document.getElementById(UI_ID)) return;
        buildUI();
        updateTopBar();
        setupClickListener();
        initStatusTracking();  // ← ADD THIS LINE
    }


    // Multiple boot strategies to ensure it always loads
    if (document.readyState === 'complete' || document.readyState === 'interactive') {
        setTimeout(boot, 300);
    }
    document.addEventListener('DOMContentLoaded', function () { setTimeout(boot, 300); });
    window.addEventListener('load', function () { setTimeout(boot, 500); });

    // SPA navigation handler + recovery check
    var _lastPath = window.location.pathname;
    setInterval(function () {
        // Recovery: if UI disappeared, rebuild it
        if (!document.getElementById(UI_ID)) {
            boot();
        }
        // SPA nav detection
        if (window.location.pathname !== _lastPath) {
            _lastPath = window.location.pathname;
            setTimeout(function () {
                updateBadge();
                updateTopBar();
                startTimer();
            }, 500);
        }
    }, 1000);


    // ===== BRIDGE FOR TASKPULSE (timer + Ops Consistency) =====
    function ocSnapshot(iso) {
        iso = iso || ocLocalISO();
        var ROWS = [
            { name: 'Creation - Backfill', bench: 3.51 }, { name: 'Creation - Steady State', bench: 4.03 },
            { name: 'Creation - Wall-E', bench: 2.58 }, { name: 'Steady State Audit', bench: 2.80 },
            { name: 'Tentpole Audits', bench: 2.66 }, { name: 'Tentpole Creation', bench: 3.52 },
            { name: 'Ticket Management/Gen V', bench: 3.50, manual: true, sumKey: function (k) { return k.indexOf('ticket') !== -1 || k.indexOf('genv') !== -1; } },
            { name: 'Steady State Recheck', bench: 6.00, keys: ['steadystaterecheck', 'creationsteadystaterecheck'] },
            { name: 'Tentpole Pre-publish', bench: 1.13 }
        ];
        var all = ocGetMetrics(), ocM = all[iso] || null, snapAll = {};
        try { snapAll = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_snap') || '{}'); } catch (e) {}
        var sn = ocM ? snapAll[iso] : null, at = '';
        var oc = ROWS.map(function () { return { vol: 0, half: 0, dur: 0, hasT: false }; });
        if (sn && sn.vol && !sn.pp) try {
            var _cA = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_cnt') || '{}'), _p = iso.split('-');
            var _d0 = getData().filter(function (r) { return r.date === (+_p[2]) + '/' + (+_p[1]) + '/' + _p[0]; }).slice(0, _cA[iso] || 0);
            var _g0 = actGroupRecs(_d0), _pp = 0; Object.keys(_g0).forEach(function (k) { if (ocRowIndex(k) === 8) _pp += _g0[k].prePub || 0; });
            sn = JSON.parse(JSON.stringify(sn)); sn.vol[sn.vol.length - 1] = (sn.vol[sn.vol.length - 1] || 0) + _pp; sn.pp = 1;
        } catch (e) {}
        if (sn && sn.vol) {
            if (sn.vol.length === 7) sn = { vol: sn.vol.slice(0, 6).concat([0, 0, sn.vol[6] || 0]), half: sn.half.slice(0, 6).concat([0, 0, sn.half[6] || 0]), at: sn.at, genv: sn.genv };
            ROWS.forEach(function (r, i) { oc[i].vol = sn.vol[i] || 0; oc[i].half = sn.half[i] || 0; });
            at = sn.at || '';
        } else ocM = null;
        // ★ tasks submitted after the last fetch: add their count + timer time right away
        var addT = ROWS.map(function () { return 0; }), addN = ROWS.map(function () { return 0; });
        if (ocM) try {
            var cntAll = JSON.parse(localStorage.getItem(OC_METRICS_KEY + '_cnt') || '{}');
            var dp = iso.split('-'), dk = (+dp[2]) + '/' + (+dp[1]) + '/' + dp[0];
            var later = getData().filter(function (r) { return r.date === dk; }).slice(cntAll[iso] || 0);
            if (later.length) {
                var lc = ocCountsFor(later);
                ROWS.forEach(function (r, i) { if (!r.manual) addN[i] = (lc.vol[i] || 0) + (lc.half[i] || 0); });
                later.forEach(function (r) { var ix = ocRowIndex(r.workflow); if (ix >= 0) addT[ix] += actDurMin(r.duration); });
            }
        } catch (e) {}
        var tk = ocTicketManual(iso), gv = (sn && sn.genv) || 0;
        ROWS.forEach(function (r, i) { if (r.manual) { oc[i].vol = tk.cps + gv; oc[i].half = tk.tickets; } });
        if (ocM) ROWS.forEach(function (r, i) {
            var v = ocM[ocKey(r.name)];
            if (r.sumKey) { var s = 0, h = false; Object.keys(ocM).forEach(function (k) { if (r.sumKey(k)) { s += Number(ocM[k]) || 0; h = true; } }); v = h ? s : undefined; }
            else if (v === undefined && r.keys) { var t = 0, hit = false; r.keys.forEach(function (k) { if (ocM[k] !== undefined) { t += Number(ocM[k]) || 0; hit = true; } }); if (hit) v = t; }
            if (v !== undefined) { oc[i].dur = Number(v) || 0; oc[i].hasT = true; }
        });
        if (ocM) ROWS.forEach(function (r, i) { oc[i].vol += addN[i]; oc[i].dur += addT[i]; if (addT[i]) oc[i].hasT = true; });
        return { iso: iso, at: at, fetched: !!ocM, live: ocLiveOn(), rows: ROWS.map(function (r, i) {
            var o = oc[i], tot = o.vol + o.half, act = (o.hasT && tot) ? o.dur / tot : null, v = act !== null ? act - r.bench : null;
            return { name: r.name, bench: r.bench, manual: !!r.manual, vol: o.vol, half: o.half, tot: tot, dur: o.dur, hasT: o.hasT,
                act: act, v: v, vp: v !== null ? v / r.bench * 100 : null, bal: act !== null ? tot * r.bench - o.dur : null };
        }) };
    }
    ATM_BRIDGE.getAct = getAct;
    ATM_BRIDGE.elapsedMs = actElapsedMs;
    ATM_BRIDGE.setPaused = actSetPaused;
    ATM_BRIDGE.ocRowIndex = ocRowIndex;
    ATM_BRIDGE.ocSnapshot = ocSnapshot;
    ATM_BRIDGE.openTicketCPs = function (iso) { ocOpenTicketCPs(iso || ocLocalISO()); };
    ATM_BRIDGE.readMetricsNow = function () { var r = ocReadMetricsTable(); ocRerenderSummary(); return r; };
    ATM_BRIDGE.rerender = ocRerenderSummary;
    ATM_BRIDGE.metrics = function (iso) { iso = iso || ocLocalISO(); return { map: ocGetMetrics()[iso] || null, ts: +localStorage.getItem(OC_METRICS_KEY + '_ts') || 0 }; };
    ATM_BRIDGE.manualWF = function () { return _manualWF || ''; };
    ATM_BRIDGE.liveReady = function () { try { var r = JSON.parse(localStorage.getItem(OC_LIVE_REQ_KEY) || 'null'); return !!(r && r.url); } catch (e) { return false; } };
    ATM_BRIDGE.livePoll = function () { _ocLiveBusy = false; ocLivePoll(); };
    ATM_BRIDGE.clearLive = function () { localStorage.removeItem(OC_LIVE_REQ_KEY); };
    ATM_BRIDGE.saveMetrics = function (by) { var m = {}; Object.keys(by).forEach(function (k) { var kk = ocKey(k); m[kk] = (m[kk] || 0) + (Number(by[k]) || 0); }); var r = ocSaveMetrics(ocLocalISO(), m); ocRerenderSummary(); return r; };
    ATM_BRIDGE.openTicketUWT = function (iso) {
        iso = iso || ocLocalISO();
        var old = document.getElementById('oc-tk-pop'); if (old) old.remove();
        var m = ocTicketManual(iso), pop = document.createElement('div');
        pop.id = 'oc-tk-pop';
        pop.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.35);z-index:2147483647;display:flex;align-items:center;justify-content:center;font-family:Arial,sans-serif;';
        pop.innerHTML = actH('<div style="background:#fff;border-radius:10px;padding:14px 16px;width:250px;box-shadow:0 10px 30px rgba(0,0,0,.3);">' +
            '<div style="font-weight:bold;font-size:13px;margin-bottom:4px;color:#333;">\u270E Ticket/Gen V \u2022 Unworked</div>' +
            '<div style="font-size:10px;color:#777;margin-bottom:6px;">Tickets investigated without CPs (3.5 min each) \u2022 ' + iso + '</div>' +
            '<label style="display:flex;justify-content:space-between;align-items:center;gap:10px;margin:6px 0;font-size:12px;color:#333;">Tickets / Unworked<input id="oc-uwt-in" type="number" min="0" value="' + m.tickets + '" style="width:70px;padding:4px;font-size:12px;text-align:center;border:1px solid #667eea;border-radius:5px;"></label>' +
            '<div style="display:flex;gap:8px;margin-top:10px;"><button id="oc-uwt-save" style="flex:1;padding:6px;border:none;border-radius:6px;background:#667eea;color:#fff;font-weight:bold;cursor:pointer;">Save</button>' +
            '<button id="oc-uwt-cancel" style="flex:1;padding:6px;border:1px solid #ccc;border-radius:6px;background:#fff;cursor:pointer;">Cancel</button></div></div>');
        pop.addEventListener('click', function (e) { e.stopPropagation(); if (e.target === pop) pop.remove(); });
        pop.addEventListener('keydown', function (e) { e.stopPropagation(); if (e.key === 'Enter') document.getElementById('oc-uwt-save').click(); });
        document.body.appendChild(pop);
        document.getElementById('oc-uwt-cancel').onclick = function (e) { e.stopPropagation(); pop.remove(); };
        document.getElementById('oc-uwt-save').onclick = function (e) {
            e.stopPropagation();
            ocSaveTicketManual(iso, { tickets: document.getElementById('oc-uwt-in').value });
            pop.remove(); ocRedrawSummary('\u270E Ticket/Gen V unworked saved');
        };
        setTimeout(function () { var i = document.getElementById('oc-uwt-in'); if (i) { i.focus(); i.select(); } }, 50);
    };
    ATM_BRIDGE.ready = true;
    var _ocSig = '';
    setInterval(function () {
        try {
            var sig = (localStorage.getItem(OC_METRICS_KEY + '_ts') || '') + '|' + getData().length + '|' + (localStorage.getItem('act_oc_ticket_manual') || '').length;
            if (sig === _ocSig) return; _ocSig = sig;
            var body = document.getElementById('act-body');
            if (body && body.innerHTML.indexOf('Ops Consistency') !== -1) { var st = body.scrollTop; renderSummary(body); body.scrollTop = st; }
        } catch (e) {}
    }, 2000);

})();

// ================= TASKPULSE (merged, uses ATM Tracker timer) =================
// ================= PART 2: ATM AHT REMINDER v6.2 =================
(function () {
  'use strict';
  if (window.top !== window.self) return;
  const IS_ATM = location.hostname === 'atm.harmony.a2z.com';

  // ===== SHARED REMINDER WATCHER (runs on EVERY tab: VCID tab, SOP, AWS Quick...) =====
  // The ATM tab saves the due time; whichever tab checks first fires it once.
  const W_LATE_SEC = 120;
  let wCtx = null;
  const wUnlock = () => { try { wCtx = wCtx || new (window.AudioContext || window.webkitAudioContext)(); if (wCtx.state === 'suspended') wCtx.resume(); } catch (e) {} };
  ['pointerdown', 'keydown'].forEach((ev) => document.addEventListener(ev, wUnlock, { capture: true }));
  const wBeep = () => {
    try {
      wUnlock(); if (!wCtx || wCtx.state !== 'running') return;
      for (let n = 0; n < 5; n++) {
        const o = wCtx.createOscillator(), g = wCtx.createGain();
        o.connect(g); g.connect(wCtx.destination); o.frequency.value = 1100;
        o.start(wCtx.currentTime + n * 0.4); o.stop(wCtx.currentTime + n * 0.4 + 0.25);
      }
    } catch (e) {}
  };
  const checkDue = () => {
    try {
      const D = GM_getValue('atmDue', null);
      if (!D || Date.now() < D.dueMs) return;
      if (GM_getValue('atmFired', '') === D.key) return;
      GM_setValue('atmFired', D.key);
      if (Date.now() - D.dueMs > W_LATE_SEC * 1000) return;     // very old -> skip quietly
      wBeep();
      GM_notification({ title: '⏰ TaskPulse',
        text: `Task time about to reach, kindly submit the task\n${D.wf} | Count ${D.total} | AHT ${D.aht} | Submit by ${D.submitBy}`,
        timeout: 10000, silent: false });
    } catch (e) {}
  };
  setInterval(checkDue, 500);
  document.addEventListener('visibilitychange', checkDue);

  if (!IS_ATM) return;   // ===== everything below runs only on ATM =====

  const VERSION = '5.4';
  // ===== ATM Associate Metrics: real Total Task Time (min) per Sub Workflow =====
  const loadAtmTT = () => { const m = GM_getValue('atmAtmTT', null); return m && m.date === new Date().toLocaleDateString('en-CA') ? m : null; };
  const IS_FETCH_TAB = (() => { try {
    if (/tp-fetch/.test(location.hash)) sessionStorage.setItem('tpFetch', String(Date.now()));
    // ★ backup: hash can be removed by ATM before the script runs -> claim the pending fetch request
    const rq = GM_getValue('tpFetchReq', 0);
    if (!sessionStorage.getItem('tpFetch') && rq && Date.now() - rq < 20000 && document.visibilityState !== 'visible') {
      GM_setValue('tpFetchReq', 0); sessionStorage.setItem('tpFetch', String(Date.now())); }
    const t = +sessionStorage.getItem('tpFetch') || 0; return Date.now() - t < 60000; } catch (e) { return false; } })();
  if (IS_FETCH_TAB) {
    const t0 = Date.now(); let clickedAt = 0, navTried = 0, lastSig = '', sameN = 0;
    const txt = (el) => (el.textContent || '').replace(/\s+/g, ' ').trim();
    const parse = () => {
      let heads = [], rows = [];
      const tbl = [...document.querySelectorAll('table')].find((t) => /sub workflow/i.test(t.textContent || '') && /total task time/i.test(t.textContent || ''));
      if (tbl) {
        heads = [...tbl.querySelectorAll('thead th, thead td')].map(txt);
        if (!heads.length) heads = [...(tbl.rows[0] ? tbl.rows[0].cells : [])].map(txt);
        rows = [...tbl.querySelectorAll('tbody tr')].map((tr) => [...tr.cells].map(txt));
      } else {
        const rws = [...document.querySelectorAll('[role="row"]')];
        if (rws.length) { heads = [...rws[0].querySelectorAll('[role="columnheader"],[role="cell"],[role="gridcell"]')].map(txt);
          rows = rws.slice(1).map((r) => [...r.querySelectorAll('[role="cell"],[role="gridcell"]')].map(txt)); }
      }
      const iW = heads.findIndex((h) => /^sub workflow/i.test(h)), iT = heads.findIndex((h) => /^total task time/i.test(h));
      if (iW < 0 || iT < 0) return null;
      const by = {};
      rows.forEach((c) => { const w = c[iW], v = parseFloat(String(c[iT] || '').replace(/[^\d.]/g, ''));
        if (w && !isNaN(v)) by[w] = (by[w] || 0) + v; });
      return by;
    };
    const tick = setInterval(() => {
      try {
        if (Date.now() - t0 > 25000) { clearInterval(tick); GM_setValue('atmAtmTTErr', Date.now()); window.close(); return; }
        const onMetrics = /aux status associate metrics/i.test(document.body.innerText || '');
        if (!onMetrics) {
          if (Date.now() - navTried > 1500) {
            navTried = Date.now();
            const link = [...document.querySelectorAll('a, [role="link"], span, li, div')].find((e) => e.childElementCount === 0 && txt(e) === 'Associate Metrics');
            if (link) (link.closest('a,[role="link"]') || link).click();
          }
          return;
        }
        GM_setValue('atmMetricsUrl', location.href.split('#')[0]);
        const btn = [...document.querySelectorAll('button')].find((b) => /^fetch metrics$/i.test(txt(b)));
        if (!clickedAt && btn) { btn.click(); clickedAt = Date.now(); return; }
        if (!clickedAt || Date.now() - clickedAt < 700) return;
        const by = parse();
        const empty = /no data available/i.test(document.body.innerText || '');
        const sig = by ? JSON.stringify(by) : '';
        if (sig && sig === lastSig) sameN++; else { lastSig = sig; sameN = 0; }
        const stable = by && Object.keys(by).length && sameN >= 2;            // same numbers 3 reads in a row
        if (by && (stable || (empty && Date.now() - clickedAt > 2500) || Date.now() - clickedAt > 10000)) {
          clearInterval(tick);
          GM_setValue('atmAtmTT', { date: new Date().toLocaleDateString('en-CA'), ts: Date.now(), by: by || {} });
          try { if (ATM_BRIDGE.readMetricsNow) ATM_BRIDGE.readMetricsNow(); } catch (e) {}   // ★ update Ops Consistency too
          try { if (ATM_BRIDGE.saveMetrics && by && Object.keys(by).length) ATM_BRIDGE.saveMetrics(by); } catch (e) {}
          try { sessionStorage.removeItem('tpFetch'); } catch (e) {}
          setTimeout(() => window.close(), 100);
        }
      } catch (e) {}
    }, 250);
  }

  setInterval(() => { try { if (!IS_FETCH_TAB && /aux status associate metrics/i.test(document.body.innerText || '') && [...document.querySelectorAll('button')].some((b) => /^fetch metrics$/i.test((b.textContent || '').trim())))
    GM_setValue('atmMetricsUrl', location.href.split('#')[0]); } catch (e) {} }, 5000);
  const REMIND_BEFORE_SEC = 15;
  const LATE_LIMIT_SEC = 20;
  const NO_TASK_GRACE_MS = 3000;
  const HEADER_MAX_TOP = 250;
  const MSG = 'Task time about to reach, kindly submit the task';
  const AUX = ['Offline', 'Available', 'Break', 'Lunch', 'Personal Time', 'Meeting', 'Training',
               'Project', 'No Volume', 'System Outage', 'SME Audits', 'SME Work Allocation'];
  // ATM Tracker theme (purple gradient header, white panel, Arial)
  const C = {
    bg: '#FFFFFF', card: '#F8F9FF', cardBorder: '#E8EAF6', blue: '#667EEA', blueDark: '#764BA2', cyan: '#667EEA',
    white: '#333333', sub: '#888888', warn: '#E65100', alert: '#D32F2F', grey: '#90A4AE',
    green: '#2E7D32', orange: '#FF6D00', grad: 'linear-gradient(135deg,#667eea,#764ba2)'
  };
  // ===== ATM TRACKER TIMER (single source of truth) =====
  const trAct = () => { try { const a = ATM_BRIDGE.getAct && ATM_BRIDGE.getAct(); return a && a.ts ? a : null; } catch (e) { return null; } };
  // Use the ATM Tracker's start / pause / resume times for the TaskPulse task
  const withTr = (T) => { const a = trAct(); if (!T || !a) return T;
    return Object.assign({}, T, { start: a.ts, paused: !!a.paused, pauseStart: a.pauseStart || 0, pausedTotal: a.pausedTotal || 0 }); };
  const ocK = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');

  // ===== FIREFOX-SAFE HTML =====
  const applyStyle = (n, css) => css.split(';').forEach((rule) => {
    const i = rule.indexOf(':');
    if (i < 0) return;
    const prop = rule.slice(0, i).trim(), val = rule.slice(i + 1).trim();
    if (prop && val) n.style.setProperty(prop, val);
  });
  const setHTML = (el, html) => {
    const doc = new DOMParser().parseFromString('<!doctype html><body>' + html + '</body>', 'text/html');
    doc.body.querySelectorAll('[style]').forEach((n) => {
      n.setAttribute('data-atm-style', n.getAttribute('style'));
      n.removeAttribute('style');
    });
    el.replaceChildren(...[...doc.body.childNodes].map((n) => document.importNode(n, true)));
    el.querySelectorAll('[data-atm-style]').forEach((n) => { n.__actDone = 1; applyStyle(n, n.getAttribute('data-atm-style')); });
  };

  // ===== WORKFLOWS =====
  const WORKFLOWS = {
    'Creation - Backfill':     { 1: 3.51, 2: 7.02, 3: 10.53, 4: 14.04, 5: 17.55, 6: 21.06, 7: 24.57, 8: 28.08, 9: 31.59 },
    'Creation - Wall-E':       { 1: 2.58, 2: 5.16, 3: 7.74,  4: 10.32, 5: 12.9,  6: 15.48, 7: 18.06, 8: 20.64, 9: 23.22 },
    'Creation - Steady State': { 1: 4.03, 2: 8.06, 3: 12.09, 4: 16.12, 5: 20.15, 6: 24.18, 7: 28.21, 8: 32.24, 9: 36.27 },
    'Steady State Audit':      { 1: 2.8,  2: 5.6,  3: 8.4,   4: 11.2,  5: 14,    6: 16.8,  7: 19.6,  8: 22.4,  9: 25.2 },
    'Tentpole Audits':         { 1: 2.66, 2: 5.32, 3: 7.98,  4: 10.64, 5: 13.3,  6: 15.96, 7: 18.62, 8: 21.28, 9: 23.94 },
    'Tentpole Creation':       { 1: 3.52, 2: 7.04, 3: 10.56, 4: 14.08, 5: 17.6,  6: 21.12, 7: 24.64, 8: 28.16, 9: 31.68 },
    'Creation - Steady State Recheck': { 1: 6 },
    'Ticket Management':       { 1: 3.5 },
    'Ticket Management Sev 2': { 1: 3.5 },
    'Tentpole Pre-publish':    { 1: 1.13, 2: 2.26, 3: 3.39,  4: 4.52,  5: 5.65,  6: 6.78,  7: 7.91,  8: 9.04,  9: 10.17 }
  };
  const MANUAL_WORKFLOWS = ['Steady State Audit', 'Tentpole Audits', 'Ticket Management'];
  const VCID_WORKFLOWS = { 'Creation - Steady State Recheck': 6 };   // flat AHT per VCID (minutes)
  const benchFor = (wf) => VCID_WORKFLOWS[wf] ?? WORKFLOWS[wf][1];   // Bench Mark AHT = AHT for 0/1 CP
  const DEFAULT_WF = 'Creation - Backfill';

  const DEFAULT_FIELDS = {
    req: ['# of cue points audited', '# of cue points edited', '# of cue points created'],
    opt: ['# of auto snap']
  };
  const FIELDSETS = {
    'Tentpole Creation': { req: ['# of cps qced', '# of cps edited', '# of new cps created'], opt: [] },
    'Ticket Management Sev 2': { req: ['# of cps created', '# of cps audited', '# of cps edited'], opt: [] }
  };
  const fieldsFor = (wf) => FIELDSETS[wf] || DEFAULT_FIELDS;
  const ALL_LABELS = [...new Set([DEFAULT_FIELDS, ...Object.values(FIELDSETS)].flatMap((f) => [...f.req, ...f.opt]))];
  const ALL_REQ = new Set([DEFAULT_FIELDS, ...Object.values(FIELDSETS)].flatMap((f) => f.req));
  const SHORT = {
    '# of cue points audited': 'audited', '# of cue points edited': 'edited', '# of cue points created': 'created',
    '# of cps qced': 'CPs QCed', '# of cps edited': 'CPs edited', '# of new cps created': 'new CPs created',
    '# of auto snap': 'auto snap', '# of cps created': 'CPs created', '# of cps audited': 'CPs audited'
  };

  // ===== HELPERS =====
  const fmt = (s) => {
    s = Math.max(0, Math.floor(s));
    return String(Math.floor(s / 60)).padStart(2, '0') + ':' + String(s % 60).padStart(2, '0');
  };
  const fmtSigned = (s) => (s >= 0 ? '+' : '−') + fmt(Math.abs(Math.round(s)));
  const clockTime = (ms) => new Date(ms).toLocaleTimeString('en-GB');
  const norm = (s) => String(s || '').toLowerCase().replace(/[–—]/g, '-').replace(/\s*-\s*/g, ' - ').replace(/\s+/g, ' ').trim();
  const WF_BY_NORM = Object.fromEntries(Object.keys(WORKFLOWS).map((w) => [norm(w), w]));
  WF_BY_NORM[norm('Steady State Recheck')] = 'Creation - Steady State Recheck';
  const toNum = (v) => { const n = parseInt(String(v ?? '').trim(), 10); return isNaN(n) ? 0 : n; };
  const isBlank = (v) => String(v ?? '').trim() === '';
  const ahtFor = (wf, n) => VCID_WORKFLOWS[wf] ?? WORKFLOWS[wf][n] ?? +(n * WORKFLOWS[wf][1]).toFixed(2);

  // ===== CARRY-FORWARD (per workflow, resets daily) =====
  const today = () => new Date().toLocaleDateString('en-CA');
  const KEEP_DAYS = 365;
  const loadHist = () => GM_getValue('atmHist', {}) || {};
  const saveHist = (h) => {
    const cut = new Date(Date.now() - KEEP_DAYS * 864e5).toLocaleDateString('en-CA');
    Object.keys(h).forEach((d) => { if (d < cut) delete h[d]; });
    GM_setValue('atmHist', h);
  };
  const loadCarry = () => {
    let c = GM_getValue('atmCarry', null);
    if (!c || c.date !== today()) {
      if (c && c.date && (c.log || []).length) { const h = loadHist(); h[c.date] = { date: c.date, log: c.log }; saveHist(h); }  // archive, don't delete
      c = { date: today(), wf: {}, log: [] }; GM_setValue('atmCarry', c);
    }
    return c;
  };
  // Rebuild per-workflow totals from a day's task list
  const wfFromLog = (log) => {
    const o = {};
    (log || []).forEach((r) => {
      const e = o[r.wf] || (o[r.wf] = { bank: 0, count: 0, last: null, cps: 0, units: 0, prod: 0 });
      e.bank += r.diff || 0; e.count++; e.last = r.diff; e.cps += r.cps || 0; e.units += r.units || 0;
      e.prod = +(e.prod + (r.prod || 0)).toFixed(2);
    });
    return o;
  };
  // One-time repair (v3.9): drop task-list rows left behind by an old ↺ reset, and double-submits
  (() => {
    const c = loadCarry();
    if (c.repaired39) return;
    const seen = new Set();
    let log = (c.log || []).filter((r) => { const k = r.wf + '|' + r.id; if (seen.has(k)) return false; seen.add(k); return true; });
    Object.keys(WORKFLOWS).forEach((w) => {
      const rows = log.filter((r) => r.wf === w), keep = (c.wf[w] && c.wf[w].count) || 0;
      if (rows.length > keep) { const drop = new Set(rows.slice(0, rows.length - keep)); log = log.filter((r) => !drop.has(r)); }
    });
    c.log = log; c.wf = wfFromLog(log); c.repaired39 = true; GM_setValue('atmCarry', c);
  })();
  // ===== NPT (time spent in non-productive auxes, per day) =====
  const NPT_AUX = ['Meeting', 'Training', 'Project', 'System Outage', 'No Volume', 'SME Audits', 'SME Work Allocation'];
  const SHIFT_MIN = 480;
  const loadNpt = () => GM_getValue('atmNpt', {}) || {};
  const nptCur = () => GM_getValue('atmNptCur', null);       // { aux, since }
  const nptAdd = (aux, from, to) => {                          // splits across midnight
    const all = loadNpt();
    while (from < to) {
      const d = new Date(from).toLocaleDateString('en-CA');
      const mid = new Date(d + 'T00:00:00').getTime() + 864e5;
      const end = Math.min(to, mid);
      all[d] = all[d] || {}; all[d][aux] = (all[d][aux] || 0) + (end - from) / 60000;
      from = end;
    }
    const cut = new Date(Date.now() - 365 * 864e5).toLocaleDateString('en-CA');
    Object.keys(all).forEach((k) => { if (k < cut) delete all[k]; });
    GM_setValue('atmNpt', all);
  };
  const nptSwitch = (aux) => {                                 // called on every aux change
    const cur = nptCur(), now = Date.now();
    if (cur && cur.aux === aux) return;
    if (cur) nptAdd(cur.aux, cur.since, now);
    GM_setValue('atmNptCur', NPT_AUX.includes(aux) ? { aux, since: now } : null);
  };
  const loadNptEdit = () => GM_getValue('atmNptEdit', {}) || {};   // { date: { shift, by:{aux:min} } }
  const shiftFor = (d) => { const e = loadNptEdit()[d]; return e && e.shift > 0 ? e.shift : SHIFT_MIN; };
  const nptFor = (d) => {
    const auto = nptAuto(d), e = loadNptEdit()[d], by = Object.assign({}, auto.by), edited = {};
    if (e && e.by) Object.entries(e.by).forEach(([a, m]) => { by[a] = m; edited[a] = true; });
    Object.keys(by).forEach((a) => { if (!(by[a] > 0)) delete by[a]; });
    return { by, auto: auto.by, edited, total: Object.values(by).reduce((x, y) => x + y, 0) };
  };
  const nptAuto = (d) => {                                     // tracked minutes incl. live running aux
    const by = Object.assign({}, loadNpt()[d] || {});
    const cur = nptCur();
    if (cur && d === today()) {
      const st = Math.max(cur.since, new Date(d + 'T00:00:00').getTime());
      by[cur.aux] = (by[cur.aux] || 0) + Math.max(0, Date.now() - st) / 60000;
    }
    return { by, total: Object.values(by).reduce((a, b) => a + b, 0) };
  };
  let viewDate = today(), lastToday = today();
  const dayData = (d) => {
    if (d === today()) { const c = loadCarry(); return { date: d, log: c.log || [], wf: wfFromLog(c.log) }; }
    const x = loadHist()[d];
    return x ? { date: d, log: x.log, wf: wfFromLog(x.log) } : { date: d, log: [], wf: {} };
  };
  const getCarry = (wf) => loadCarry().wf[wf] || { bank: 0, count: 0, last: null, cps: 0, units: 0, prod: 0 };
  // diff = AHT - actual (sec); info = {id, cps, units, bench}
  const addCarry = (wf, diff, info) => {
    const c = loadCarry();
    const e = c.wf[wf] || { bank: 0, count: 0, last: null };
    e.bank += diff; e.count += 1; e.last = diff;
    if (info) {
      const prod = +(info.units * info.bench).toFixed(2);
      e.cps = (e.cps || 0) + info.cps;  // eslint-disable-line e.units = (e.units || 0) + info.units; e.prod = +((e.prod || 0) + prod).toFixed(2);
      c.log = c.log || [];
      c.log.push({ t: Date.now(), picked: info.picked || null, vcid: info.vcid || '', tn: info.tn || '', issue: info.issue || '', wf, id: info.id, cps: info.cps, units: info.units, bench: info.bench, prod, diff: Math.round(diff) });
    }
    c.wf[wf] = e; GM_setValue('atmCarry', c);
  };
  const resetCarry = (wf) => { const c = loadCarry(); delete c.wf[wf]; c.log = (c.log || []).filter((r) => r.wf !== wf); GM_setValue('atmCarry', c); };

  // ===== SOUND =====
  let audioCtx = null, keepAlive = null, scheduled = null;
  const getCtx = () => {
    try { if (!audioCtx) audioCtx = new (window.AudioContext || window.webkitAudioContext)(); } catch (e) {}
    return audioCtx;
  };
  const soundOn = () => !!audioCtx && audioCtx.state === 'running';
  const unlockSound = () => {
    const ctx = getCtx(); if (!ctx) return;
    if (ctx.state === 'suspended') ctx.resume();
    if (keepAlive || ctx.state !== 'running') return;
    const o = ctx.createOscillator(), g = ctx.createGain();
    o.frequency.value = 30; g.gain.value = 0.0001;
    o.connect(g); g.connect(ctx.destination); o.start();
    keepAlive = o;
  };
  ['pointerdown', 'mousedown', 'keydown', 'touchstart', 'input'].forEach((ev) =>
    document.addEventListener(ev, unlockSound, { capture: true }));
  const beep = (times, freq, atSec) => {
    const ctx = getCtx(); if (!ctx || ctx.state !== 'running') return [];
    const base = atSec ?? ctx.currentTime, nodes = [];
    for (let n = 0; n < times; n++) {
      const o = ctx.createOscillator(), g = ctx.createGain();
      o.connect(g); g.connect(ctx.destination); o.frequency.value = freq;
      o.start(base + n * 0.4); o.stop(base + n * 0.4 + 0.25);
      nodes.push(o);
    }
    return nodes;
  };
  const cancelBeep = () => {
    if (scheduled) scheduled.nodes.forEach((o) => { try { o.stop(); } catch (e) {} });
    scheduled = null;
  };
  const scheduleBeep = (key, dueMs) => {
    if (!soundOn() || (scheduled && scheduled.key === key)) return;
    cancelBeep();
    const at = audioCtx.currentTime + Math.max(0, (dueMs - Date.now()) / 1000);
    scheduled = { key, nodes: beep(5, 1100, at) };
  };

  // ===== BACKGROUND TIMER =====
  let worker = null, wakeKey = null;
  try {
    const src = `let t=null;
      onmessage=function(e){clearTimeout(t);if(e.data>0)t=setTimeout(function(){postMessage('due')},e.data);};
      setInterval(function(){postMessage('tick')},500);`;
    worker = new Worker(URL.createObjectURL(new Blob([src], { type: 'text/javascript' })));
    worker.onmessage = () => render();
  } catch (e) { setInterval(() => render(), 500); }
  const scheduleWake = (key, dueMs) => {
    if (wakeKey === key) return;
    wakeKey = key;
    const ms = Math.max(0, dueMs - Date.now()) + 50;
    if (worker) worker.postMessage(ms); else setTimeout(() => render(), ms);
  };

  // ===== PERSISTENT STORE =====
  const loadAll = () => GM_getValue('atmTimers', {}) || {};
  const getT = (v) => loadAll()[v];
  const setT = (v, t) => {
    const all = loadAll(); all[v] = t;
    const cutoff = Date.now() - 4 * 3600 * 1000;
    for (const k in all) if (all[k].start < cutoff) delete all[k];
    GM_setValue('atmTimers', all);
  };
  const delT = (v) => { const all = loadAll(); delete all[v]; GM_setValue('atmTimers', all); };
  const newT = () => ({ start: (Date.now() - GM_getValue('atmGetTaskAt', 0) < 60000) ? GM_getValue('atmGetTaskAt', 0) : Date.now(), paused: false, pauseStart: 0, pausedTotal: 0, reminded: '', typed: {}, manual: null });

  let S = GM_getValue('atmLastState', null);
  if (S && (!WORKFLOWS[S.wf] || !S.id)) S = null;
  const saveState = () => GM_setValue('atmLastState', S);
  const getAuxSaved = () => GM_getValue('atmAux', null);
  let lastCalc = null;
  const clearTask = () => { cancelBeep(); wakeKey = null; S = null; lastCalc = null; saveState(); GM_setValue('atmDue', null); };

  // ===== UI =====
  const icon = document.createElement('div');
  icon.__actDone = 1;
  icon.title = 'AHT Timer (click to open, drag to move, double-click to reset)';
  setHTML(icon, `<div style="font-size:8px;color:#888;letter-spacing:1px;font-family:Arial,sans-serif;line-height:1">TASK TIME</div>
    <span id="atm-iclock" style="font-family:'Courier New',monospace;font-size:20px;font-weight:bold;color:#00ffaa;line-height:1.1;margin-top:2px">--:--</span>`);
  Object.assign(icon.style, {
    position: 'fixed', zIndex: 2147483646, minWidth: '96px', height: 'auto', padding: '8px 16px',
    background: '#1a1a2e', border: '1px solid rgba(0,255,170,.35)',
    display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', cursor: 'pointer',
    boxShadow: '0 4px 18px rgba(0,0,0,.45)', userSelect: 'none', boxSizing: 'border-box'
  });
  const iconClock = icon.querySelector('#atm-iclock');

  const panel = document.createElement('div');
  panel.__actDone = 1;
  Object.assign(panel.style, {
    position: 'fixed', zIndex: 2147483646, width: '400px', maxHeight: 'calc(100vh - 20px)', overflowY: 'auto', overscrollBehavior: 'contain', background: C.bg, color: C.white,
    border: `2px solid ${C.blue}`, borderRadius: '14px', padding: '0 12px 12px', fontFamily: 'Arial, sans-serif',
    boxShadow: '0 16px 50px rgba(0,0,0,.3)', fontSize: '12px', boxSizing: 'border-box'
  });
  const card = `background:${C.card};border:1px solid ${C.cardBorder};border-radius:10px;padding:8px 10px;margin-top:10px;text-align:center;box-shadow:0 1px 5px rgba(102,126,234,.06)`;
  const btnCss = (bg) => `cursor:pointer;background:${bg};color:#fff;border-radius:6px;padding:4px 10px;font-weight:bold;font-size:11px;user-select:none`;
  setHTML(panel, `
    <div style="display:flex;justify-content:space-between;align-items:center;background:${C.grad};margin:0 -12px;padding:12px 16px;border-radius:12px 12px 0 0;position:sticky;top:0;z-index:2">
      <b style="color:#fff;font-size:14px">⏱ TaskPulse <span style="font-size:9px;opacity:.7">v${VERSION}</span></b>
      <div style="display:flex;align-items:center;gap:8px">
        <span id="atm-snd" style="font-size:15px;cursor:pointer">🔇</span>
        <div id="atm-min" title="Minimize" style="width:26px;height:26px;border-radius:50%;background:rgba(255,255,255,.15);color:#fff;display:flex;align-items:center;justify-content:center;font-weight:bold;cursor:pointer;font-size:16px">—</div>
      </div>
    </div>
    <div style="display:none">
      <div id="atm-status" style="font-weight:bold"></div>
      <div id="atm-vcid" style="color:${C.sub};font-size:11px;margin-top:2px"></div>
    </div>
    <div style="text-align:center;margin-top:12px">
      <div style="font-size:9px;color:${C.sub};letter-spacing:1px;font-weight:bold">TASK TIME (ATM Tracker)</div>
      <div id="atm-nowclk" style="display:inline-block;margin-top:3px;padding:4px 16px;border:1px solid ${C.cardBorder};border-radius:10px;background:${C.card};font-family:'Courier New',monospace;font-size:22px;font-weight:bold;color:#333;letter-spacing:1px">🕒 --:--:--</div>
      <div style="font-size:11px;color:${C.sub};margin-top:4px">⏱ Task <b id="atm-clock" style="font-family:'Courier New',monospace;font-size:13px;color:${C.cyan}">00:00</b> <span id="atm-started"></span></div>
      <div style="display:flex;gap:8px;justify-content:center;margin-top:6px">
        <span id="atm-pause" title="Pause Task (clicks ATM's Pause Task)" style="${btnCss('linear-gradient(135deg,#ff6d00,#e65100)')}">⏸ Pause Task</span>
        <span id="atm-resume" title="Resume Task (clicks ATM's Resume Task)" style="${btnCss('linear-gradient(135deg,#00c853,#009624)')}">▶ Resume Task</span>
      </div>
    </div>
    <div id="atm-times" style="${card};display:flex;justify-content:space-around;font-size:12px"></div>
    <div id="atm-manual-row" style="${card};display:none;align-items:center;justify-content:center;gap:8px">
      <span style="font-weight:bold">🔢 Cue points:</span>
      <input id="atm-manual" type="number" min="0" placeholder="Enter" style="width:80px;padding:4px 6px;font-size:14px;font-weight:bold;border-radius:6px;border:2px solid ${C.blue};background:#FFFFFF;color:#000000;text-align:center">
    </div>
    <div style="${card}">
      <div id="atm-aht-tgl" style="cursor:pointer;font-weight:bold;font-size:12px;text-align:left">📊 AHT & reminder ▾</div>
      <div id="atm-aht"></div>
    </div>
    <div style="${card};font-size:12px;padding:8px 6px">
      <div id="atm-carry-tgl" style="cursor:pointer;font-weight:bold;text-align:left;color:#333">📋 Ops Consistency ▾</div>
      <div id="atm-carry" style="margin-top:4px"></div>
    </div>
    <div id="atm-npt-edit" style="${card};font-size:12px;display:none;text-align:left"></div>
    <div style="display:none">
      <div style="display:flex;justify-content:space-between;align-items:center">
        <b id="atm-log-tgl" style="cursor:pointer">📋 Today's tasks ▸</b>
        <input id="atm-date" type="date" style="font-size:11px;border-radius:4px;background:#FFFFFF;color:#000000;color-scheme:light;border:1px solid ${C.blue};padding:1px 3px">
      </div>
      <div id="atm-log-body" style="display:none">
      <div id="atm-io-tgl" style="cursor:pointer;font-weight:bold;margin-top:6px;color:${C.cyan}">⬇ Download / Upload ▸</div>
      <div id="atm-io" style="display:none">
      <div style="display:flex;gap:6px;justify-content:center;margin-top:6px">
        <span id="atm-dl" title="Download this day (CSV / Excel)" style="cursor:pointer;background:${C.blue};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">⬇ Day</span>
        <span id="atm-dlm" title="Download the whole month" style="cursor:pointer;background:${C.blueDark};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">⬇ Month</span>
        <span id="atm-ul" title="Upload a TaskPulse CSV" style="cursor:pointer;background:${C.orange};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">⬆ Upload</span>
        <span id="atm-today" title="Back to today" style="cursor:pointer;background:${C.card};border:1px solid ${C.blue};color:${C.blue};border-radius:6px;padding:2px 8px">Today</span>
      </div>
      <div style="display:flex;gap:4px;align-items:center;justify-content:center;margin-top:6px;font-size:11px">
        📅 <input id="atm-from" type="date" style="font-size:11px;border-radius:4px;background:#FFFFFF;color:#000000;color-scheme:light;border:1px solid ${C.blue};padding:1px 2px;width:110px">
        to <input id="atm-to" type="date" style="font-size:11px;border-radius:4px;background:#FFFFFF;color:#000000;color-scheme:light;border:1px solid ${C.blue};padding:1px 2px;width:110px">
        <span id="atm-dlr" title="Download the selected range" style="cursor:pointer;background:${C.green};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">⬇ Range</span>
      </div>
      </div>
      <div id="atm-list-tgl" style="cursor:pointer;font-weight:bold;margin-top:6px;color:${C.cyan}">🗒 Task list ▾</div>
      <div id="atm-log" style="margin-top:6px;max-height:180px;overflow-y:auto"></div>
      </div>
    </div>
    <div style="margin-top:10px;color:${C.sub};font-size:12px">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:6px">
        <span>Workflow <span style="font-size:10px">(set in ATM Tracker)</span>: <b id="atm-wfname" style="color:#333"></b> <span id="atm-how"></span></span>
        <select id="atm-wf" style="display:none;"font-size:11px;max-width:120px;border-radius:4px;background:#FFFFFF;color:#333;border:1px solid ${C.blue}">
          <option>Auto</option>${Object.keys(WORKFLOWS).map((w) => `<option>${w}</option>`).join('')}
        </select>
      </div>
      <div id="atm-crumb" style="font-size:10px;opacity:.7;margin-top:3px"></div>
    </div>`);

  const $ = (id) => panel.querySelector('#' + id);
  panel.addEventListener('wheel', (e) => { e.stopPropagation(); }, { passive: true });
  $('atm-snd').onclick = () => { unlockSound(); setTimeout(() => beep(1, 880), 100); };
  $('atm-carry').addEventListener('click', (e) => {
    const b = e.target.closest('[data-reset]');
    if (!b) return;
    const wf = b.getAttribute('data-reset');
    if (confirm(`Reset today's carry-forward for "${wf}"?`)) { resetCarry(wf); render(); }
  });

  // ----- NPT / shift editor -----
  const nptBox = $('atm-npt-edit');
  let nptEditDate = null;
  const inpCss = `width:56px;padding:2px 4px;font-size:12px;font-weight:bold;border-radius:4px;border:1px solid ${C.blue};background:#FFFFFF;color:#000000;text-align:right`;
  const openNptEdit = () => {
    nptEditDate = viewDate;
    const n = nptFor(nptEditDate), shift = shiftFor(nptEditDate);
    const auxes = [...NPT_AUX, 'Other / manual'];
    setHTML(nptBox, `<div style="font-weight:bold;margin-bottom:6px">✏️ NPT & shift · ${nptEditDate}</div>
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px">
        <span>🕗 Shift (min)</span><input data-nshift="1" type="number" min="1" value="${shift}" style="${inpCss}"></div>` +
      auxes.map((a) => `<div style="display:flex;justify-content:space-between;align-items:center;margin:2px 0">
        <span>${a} ${n.auto[a] >= 0.5 ? `<span style="color:${C.sub};font-size:10px">(auto ${Math.round(n.auto[a])})</span>` : ''}</span>
        <input data-naux="${a}" type="number" min="0" value="${Math.round(n.by[a] || 0)}" style="${inpCss}"></div>`).join('') +
      `<div id="atm-npt-sum" style="margin-top:6px;font-weight:bold;color:${C.cyan}"></div>
      <div style="display:flex;gap:6px;justify-content:flex-end;margin-top:6px">
        <span data-nact="save" style="cursor:pointer;background:${C.green};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">✔ Save</span>
        <span data-nact="auto" style="cursor:pointer;background:${C.blueDark};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">↺ Use auto</span>
        <span data-nact="close" style="cursor:pointer;background:${C.grey};color:#fff;border-radius:6px;padding:2px 8px;font-weight:bold">✖</span>
      </div>`);
    nptBox.style.display = 'block';
    nptSum();
  };
  const nptSum = () => {
    const sh = toNum((nptBox.querySelector('[data-nshift]') || {}).value) || SHIFT_MIN;
    const tot = [...nptBox.querySelectorAll('[data-naux]')].reduce((a, i) => a + toNum(i.value), 0);
    const el = nptBox.querySelector('#atm-npt-sum');
    if (el) el.textContent = `Total NPT: ${tot} min · Working: ${Math.max(0, sh - tot)} min`;
  };
  nptBox.addEventListener('input', nptSum);
  nptBox.addEventListener('click', (e) => {
    const b = e.target.closest('[data-nact]'); if (!b) return;
    const act = b.getAttribute('data-nact'), all = loadNptEdit();
    if (act === 'save') {
      const n = nptFor(nptEditDate), by = {};
      nptBox.querySelectorAll('[data-naux]').forEach((i) => {
        const a = i.getAttribute('data-naux'), v = toNum(i.value), auto = Math.round(n.auto[a] || 0);
        if (v !== auto) by[a] = v;                               // only store what you changed
      });
      const sh = toNum(nptBox.querySelector('[data-nshift]').value) || SHIFT_MIN;
      all[nptEditDate] = { shift: sh, by };
      if (sh === SHIFT_MIN && !Object.keys(by).length) delete all[nptEditDate];
      GM_setValue('atmNptEdit', all);
    } else if (act === 'auto') {
      delete all[nptEditDate]; GM_setValue('atmNptEdit', all);
    }
    nptBox.style.display = 'none'; nptEditDate = null; $('atm-carry').__html = null; render();
  });
  $('atm-carry').addEventListener('click', (e) => {
    if (!e.target.closest('[data-nptedit]')) return;
    if (nptBox.style.display === 'block') { nptBox.style.display = 'none'; nptEditDate = null; } else openNptEdit();
  });

  let carryOpen = GM_getValue('atmCarryOpen', true), ahtOpen = GM_getValue('atmAhtOpen', true);
  $('atm-aht-tgl').onclick = () => { ahtOpen = !ahtOpen; GM_setValue('atmAhtOpen', ahtOpen); render(); };
  $('atm-carry-tgl').onclick = () => { carryOpen = !carryOpen; GM_setValue('atmCarryOpen', carryOpen); render(); };
  // ----- 🔄 Fetch ATM Total Task Time (background tab, auto-closes) -----
  let fetchTab = null, fetchStart = 0, fetchMode = '';
  const startFetch = () => {
    if (IS_FETCH_TAB || (fetchStart && Date.now() - fetchStart < 30000)) return;
    fetchStart = Date.now(); fetchMode = 'tab';
    try { ATM_BRIDGE.livePoll && ATM_BRIDGE.livePoll(); } catch (e) {}          // quick background refresh too
    // ★ Always open the Associate Metrics tab (background), click Fetch Metrics, read, close
    const url = (GM_getValue('atmMetricsUrl', '') || 'https://atm.harmony.a2z.com/home') + '#tp-fetch';
    GM_setValue('tpFetchReq', Date.now());
    try { fetchTab = GM_openInTab(url, { active: false, insert: true, setParent: true }); }
    catch (e) { try { fetchTab = window.open(url, '_blank'); } catch (e2) { fetchTab = null; } }
    render();
  };
  const pollFetch = () => {
    if (!fetchStart) return;
    const m = GM_getValue('atmAtmTT', null), err = GM_getValue('atmAtmTTErr', 0);
    if ((m && m.ts > fetchStart) || err > fetchStart || Date.now() - fetchStart > 30000) {
      try { if (fetchTab && !fetchTab.closed) fetchTab.close(); } catch (e) {}
      fetchTab = null; fetchStart = 0; fetchMode = ''; $('atm-carry').__html = null;
      try { ATM_BRIDGE.rerender && ATM_BRIDGE.rerender(); } catch (e) {}
    }
  };
  $('atm-carry').addEventListener('click', (e) => { if (e.target.closest('[data-fetch]')) startFetch(); });


  // ===== OPS CONSISTENCY (same numbers as ATM Tracker Summary tab) =====
  const ocMS = (m) => { const t = Math.round(Math.abs(m) * 60); return Math.floor(t / 60) + 'm ' + String(t % 60).padStart(2, '0') + 's'; };
  const OC_SHORT = { 'Creation - Backfill': 'Backfill', 'Creation - Steady State': 'SS Creation', 'Creation - Wall-E': 'Wall-E',
    'Steady State Audit': 'SS Audit', 'Tentpole Audits': 'TP Audits', 'Tentpole Creation': 'TP Creation',
    'Ticket Management/Gen V': 'Ticket/Gen V', 'Steady State Recheck': 'SS Recheck', 'Tentpole Pre-publish': 'TP Pre-pub' };
  const ocHTML = (curWf) => {
    let s = null; try { s = ATM_BRIDGE.ocSnapshot ? ATM_BRIDGE.ocSnapshot(viewDate) : null; } catch (e) {}
    if (!s) return `<div style="color:${C.sub}">ATM Tracker not loaded</div>`;
    const ci = curWf && ATM_BRIDGE.ocRowIndex ? ATM_BRIDGE.ocRowIndex(curWf) : -1;
    const th = 'padding:5px 3px;text-align:center;font-weight:bold;white-space:nowrap;font-size:10px';
    const td = 'padding:4px 3px;text-align:center;white-space:nowrap';
    const head = `<tr style="background:${C.grad};color:#fff"><th style="${th};text-align:left;padding-left:5px">Workflow</th><th style="${th}" title="Volume CPs">CPs</th><th style="${th}" title="Unworked titles / Tickets / Recheck titles">UWT</th><th style="${th}">Total</th><th style="${th}">Prod</th><th style="${th}">AHT</th><th style="${th}">Bench</th><th style="${th}">Var%</th><th style="${th}">Next</th></tr>`;
    const rows = s.rows.map((r, i) => {
      const vc = r.v === null ? C.sub : (r.v > 0 ? C.alert : C.green);
      const cur = i === ci;
      const vol = r.manual ? `<span data-tk="1" title="Click to enter Ticket Mgmt / Gen V CPs" style="cursor:pointer;color:${C.blue};border:1px solid ${C.blue};border-radius:4px;padding:0 3px;background:#f3f4ff">${r.vol}✎</span>` : r.vol;
      const next = r.bal === null ? '-' : r.bal >= 0 ? `<b style="color:${C.green}">+${ocMS(r.bal)}</b>` : `<b style="color:${C.alert}">−${ocMS(r.bal)}</b>`;
      return `<tr style="background:${cur ? '#E8EAF6' : (i % 2 ? '#F8F9FF' : '#FFFFFF')};border-bottom:1px solid #F0F0F0;${cur ? 'font-weight:bold' : ''}">
        <td style="padding:4px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:none" title="${r.name}">${cur ? '▶ ' : ''}${OC_SHORT[r.name] || r.name}</td>
        <td style="${td}">${vol}</td><td style="${td}">${r.manual ? `<span data-tkuwt="1" title="Click to enter Tickets / Unworked (no CPs)" style="cursor:pointer;color:${C.blue};border:1px solid ${C.blue};border-radius:4px;padding:0 3px;background:#f3f4ff">${r.half}✎</span>` : r.half}</td><td style="${td};font-weight:bold">${r.tot}</td><td style="${td}">${r.hasT ? r.dur.toFixed(2) : '-'}</td>
        <td style="${td}">${r.act !== null ? r.act.toFixed(2) : '-'}</td><td style="${td}">${r.bench.toFixed(2)}</td>
        <td style="${td};color:${vc};font-weight:bold">${r.vp !== null ? (r.vp >= 0 ? '+' : '') + r.vp.toFixed(1) + '%' : '-'}</td>
        <td style="${td}">${next}</td></tr>`;
    }).join('');
    const isTd = viewDate === today();
    const status = fetchStart ? (fetchMode === 'live' ? '⚡ Updating (background)…' : '⏳ Fetching from metrics tab…')
      : s.fetched ? `${s.live ? '● Live' : '✓'} ATM task time${s.at ? ' · ' + s.at : ''}` : 'Not fetched yet — click Fetch';
    return `<div style="overflow-x:auto;border:1px solid ${C.cardBorder};border-radius:6px"><table style="width:100%;border-collapse:collapse;font-size:10.5px;font-family:Arial,sans-serif;color:#333;table-layout:auto">${head}${rows}</table></div>
      <div style="display:flex;justify-content:space-between;align-items:center;font-size:11px;padding:5px 2px 0">
        <span style="color:${s.fetched ? C.green : C.alert}">${status}</span>
        ${isTd ? `<span data-fetch="1" title="Fetch Total Task Time from ATM Associate Metrics" style="${btnCss(C.grad)};padding:2px 10px;font-size:11px">🔄 Fetch</span>` : ''}</div>
      <div style="font-size:9.5px;color:${C.sub};text-align:left;padding:3px 2px 0">Next task: <b style="color:${C.green}">+</b> extra time you can spend · <b style="color:${C.alert}">−</b> be this much faster. Auto-fetches after every submit.</div>`;
  };
  $('atm-carry').addEventListener('click', (e) => { if (e.target.closest('[data-tkuwt]')) { try { ATM_BRIDGE.openTicketUWT(viewDate); } catch (er) {} } });
  $('atm-carry').addEventListener('click', (e) => { if (e.target.closest('[data-tk]')) { try { ATM_BRIDGE.openTicketCPs(viewDate); } catch (er) {} } });

  let logOpen = GM_getValue('atmLogOpen', false);
  let ioOpen = GM_getValue('atmIoOpen', false), listOpen = GM_getValue('atmListOpen', true);
  $('atm-io-tgl').onclick = () => { ioOpen = !ioOpen; GM_setValue('atmIoOpen', ioOpen); render(); };
  $('atm-list-tgl').onclick = () => { listOpen = !listOpen; GM_setValue('atmListOpen', listOpen); render(); };
  $('atm-log-tgl').onclick = () => { logOpen = !logOpen; GM_setValue('atmLogOpen', logOpen); render(); };
  const splitId = (r) => {
    const id = String(r.id || '');
    let vcid = r.vcid || '', tn = r.tn || '', issue = r.issue || '';
    if (!vcid && !tn && !issue) {
      if (id.startsWith('tn:issue-')) issue = id.slice(9);
      else if (id.startsWith('tn:')) tn = id.slice(3);
      else if (id.startsWith('audit:')) {} else vcid = id;
    }
    return { vcid, tn, issue };
  };
  const q = (v) => '"' + String(v ?? '').replace(/"/g, '""') + '"';
  const HEAD = ['Date', 'Picked', 'Submitted', 'Workflow', 'VCID', 'Task #', 'Issue ID', 'CPs', 'Units', 'Bench AHT (min)', 'Productivity (min)', 'Time diff (+ early / - over)', 'Shift (min)', 'NPT (min)', 'Day Prod %'];
  const rowsCSV = (date, log) => {
    const lines = log.map((r) => { const x = splitId(r); return [date, r.picked ? clockTime(r.picked) : '', clockTime(r.t), r.wf, x.vcid, x.tn, x.issue, VCID_WORKFLOWS[r.wf] != null ? '1 VCID' : r.cps, r.units, r.bench, r.prod, fmtSigned(r.diff)].map(q).join(','); });
    if (log.length) {
      const zero = log.filter((r) => VCID_WORKFLOWS[r.wf] == null && !r.cps).length;
      const dProd = log.reduce((a, r) => a + (r.prod || 0), 0), dSh = shiftFor(date), dN = nptFor(date).total;
      lines.push([date, '', '', 'TOTAL', log.length + ' tasks / ' + zero + ' x 0 CP', '', '', log.reduce((a, r) => a + (r.cps || 0), 0), '', '',
        +log.reduce((a, r) => a + (r.prod || 0), 0).toFixed(2), '', dSh, Math.round(dN), (dProd / Math.max(1, dSh - dN) * 100).toFixed(2) + '%'].map(q).join(','));
    }
    return lines;
  };
  const saveCSV = (name, lines) => {
    const blob = new Blob(['\ufeff' + HEAD.map(q).join(',') + '\n' + lines.join('\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  };
  $('atm-dl').onclick = () => {
    const d = dayData(viewDate);
    if (!(d.log || []).length) { alert('No tasks on ' + viewDate + '.'); return; }
    saveCSV('TaskPulse_' + viewDate + '.csv', rowsCSV(viewDate, d.log));
  };
  $('atm-dlm').onclick = () => {
    const m = viewDate.slice(0, 7), h = loadHist(), t = loadCarry();
    const days = Object.keys(h).filter((d) => d.startsWith(m));
    if (t.date.startsWith(m) && !days.includes(t.date)) days.push(t.date);
    const lines = [];
    days.sort().forEach((d) => lines.push(...rowsCSV(d, d === t.date ? (t.log || []) : (h[d].log || []))));
    if (!lines.length) { alert('No tasks in ' + m + '.'); return; }
    saveCSV('TaskPulse_' + m + '.csv', lines);
  };

  // ----- Range download (From..To, can cross months) -----
  const fromInp = $('atm-from'), toInp = $('atm-to');
  fromInp.max = toInp.max = today();
  fromInp.value = today().slice(0, 8) + '01'; toInp.value = today();
  $('atm-dlr').onclick = () => {
    let a = fromInp.value, b = toInp.value;
    if (!a || !b) { alert('Pick both From and To dates.'); return; }
    if (a > b) [a, b] = [b, a];
    const h = loadHist(), t = loadCarry();
    const days = Object.keys(h).filter((d) => d >= a && d <= b);
    if (t.date >= a && t.date <= b && !days.includes(t.date)) days.push(t.date);
    const lines = [];
    days.sort().forEach((d) => lines.push(...rowsCSV(d, d === t.date ? (t.log || []) : (h[d].log || []))));
    if (!lines.length) { alert('No tasks between ' + a + ' and ' + b + '.'); return; }
    saveCSV('TaskPulse_' + a + '_to_' + b + '.csv', lines);
  };

  // ----- Upload: each row goes into the date written in the file; duplicates skipped -----
  const parseCSV = (txt) => txt.replace(/^\ufeff/, '').split(/\r?\n/).filter((l) => l.trim()).map((line) => {
    const out = []; let cur = '', inQ = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (inQ) { if (ch === '"') { if (line[i + 1] === '"') { cur += '"'; i++; } else inQ = false; } else cur += ch; }
      else if (ch === '"') inQ = true; else if (ch === ',') { out.push(cur); cur = ''; } else cur += ch;
    }
    out.push(cur); return out;
  });
  const parseDiff = (v) => { const m = String(v || '').trim().match(/^([+\-−])?(\d+):(\d+)$/); if (!m) return 0; const s2 = (+m[2]) * 60 + (+m[3]); return m[1] === '-' || m[1] === '−' ? -s2 : s2; };
  const fileInp = document.createElement('input');
  fileInp.type = 'file'; fileInp.accept = '.csv,text/csv'; fileInp.style.display = 'none';
  fileInp.onchange = () => {
    const f = fileInp.files[0]; if (!f) return;
    const rd = new FileReader();
    rd.onload = () => {
      try {
        const rows = parseCSV(String(rd.result)).slice(1);
        const h = loadHist(), t = loadCarry(); let added = 0, skipped = 0; const touched = new Set();
        rows.forEach((c) => {
          let date, picked = '', time, wf, id, vcid = '', tn = '', issue = '', cpsTxt, units, bench, prod, diff;
          if (c.length >= 12) { [date, picked, time, wf, vcid, tn, issue, cpsTxt, units, bench, prod, diff] = c; id = tn ? 'tn:' + tn : (issue ? 'tn:issue-' + issue : vcid); }
          else [date, time, wf, id, cpsTxt, units, bench, prod, diff] = c;
          if (!date || !time || !wf || wf === 'TOTAL' || !WORKFLOWS[wf]) return;
          const rec = { t: new Date(date + 'T' + time).getTime(), picked: picked ? new Date(date + 'T' + picked).getTime() : null, vcid, tn, issue, wf, id,
            cps: VCID_WORKFLOWS[wf] != null ? 0 : toNum(cpsTxt), units: toNum(units) || 1,
            bench: parseFloat(bench) || benchFor(wf), prod: parseFloat(prod) || 0, diff: parseDiff(diff) };
          const day = date === t.date ? t : (h[date] = h[date] || { date, log: [] });
          day.log = day.log || [];
          if (day.log.some((r) => r.wf === rec.wf && String(r.id) === String(rec.id) && Math.abs(r.t - rec.t) < 2000)) { skipped++; return; }
          day.log.push(rec); day.log.sort((a, b) => a.t - b.t); added++; touched.add(date);
        });
        if (touched.has(t.date)) { t.wf = wfFromLog(t.log); GM_setValue('atmCarry', t); }
        saveHist(h);
        alert(`TaskPulse upload: ${added} task(s) added, ${skipped} duplicate(s) skipped` + (touched.size ? `\nDates: ${[...touched].sort().join(', ')}` : ''));
        render();
      } catch (e) { alert('Could not read this file. Please upload a TaskPulse CSV.'); }
      fileInp.value = '';
    };
    rd.readAsText(f);
  };
  $('atm-ul').onclick = () => { if (!document.body.contains(fileInp)) document.body.appendChild(fileInp); fileInp.click(); };

  // ----- Calendar -----
  const dateInp = $('atm-date');
  dateInp.max = today(); dateInp.value = viewDate;
  dateInp.onchange = () => { viewDate = dateInp.value || today(); if (viewDate !== today()) { logOpen = true; } render(); };
  $('atm-today').onclick = () => { viewDate = today(); dateInp.value = viewDate; render(); };

  const logHTML = () => {
    const rows = (dayData(viewDate).log || []).slice().reverse();
    if (!rows.length) return `<div style="color:${C.sub}">No tasks ${viewDate === today() ? 'submitted today yet' : 'on ' + viewDate}</div>`;
    return rows.map((r) => `<div style="border-bottom:1px solid ${C.cardBorder};padding:3px 0">
      <div style="display:flex;justify-content:space-between"><b>${r.wf}</b>
        <b style="color:${r.diff >= 0 ? C.green : C.alert}">${fmtSigned(r.diff)}</b></div>
      <div style="display:flex;justify-content:space-between;color:${C.sub};font-size:11px">
        <span>📥 ${r.picked ? clockTime(r.picked) : '--'} → 📤 ${clockTime(r.t)}</span>
      </div>
      <div style="display:flex;justify-content:space-between;color:${C.sub};font-size:11px">
        <span>${(() => { const x = splitId(r); return x.vcid
          ? `<span data-copy="${x.vcid}" title="Click to copy full VCID" style="cursor:pointer;text-decoration:underline dotted">VCID …${x.vcid.slice(-12)} 📋</span>`
          : 'VCID: not on page'; })()}</span>
        <span>${VCID_WORKFLOWS[r.wf] != null ? '1 VCID' : r.cps + ' CPs'} · <b style="color:${C.orange}">${r.prod} min</b></span></div>
    </div>`).join('');
  };

  $('atm-log').addEventListener('click', (e) => {
    const el = e.target.closest('[data-copy]'); if (!el) return;
    const v = el.getAttribute('data-copy');
    const done = () => { const old = el.textContent; el.textContent = '✅ Copied'; setTimeout(() => { el.textContent = old; }, 1200); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(v).then(done, () => { prompt('Copy VCID:', v); });
    else prompt('Copy VCID:', v);
  });

  const manualInp = $('atm-manual');
  let manualFor = null;
  manualInp.addEventListener('input', () => {
    if (!S || !S.id) return;
    const T = getT(S.id); if (!T) return;
    T.manual = isBlank(manualInp.value) ? null : toNum(manualInp.value);
    setT(S.id, T);
    scan(); render();
  });

  const DEFAULT_TOP = 140;
  const iw = () => icon.offsetWidth || 58;
  const applyIconPos = () => {
    const p = GM_getValue('atmIconPos', null);
    if (p) Object.assign(icon.style, { left: p.left, top: p.top, right: 'auto', borderRadius: '10px', borderRight: '1px solid rgba(0,255,170,.35)' });
    else Object.assign(icon.style, { left: 'auto', top: DEFAULT_TOP + 'px', right: '0', borderRadius: '10px 0 0 10px', borderRight: 'none' });
  };
  const placePanel = () => {
    if (panel.style.display === 'none') return;
    const r = icon.getBoundingClientRect();
    const W = window.innerWidth, H = window.innerHeight;
    panel.style.maxHeight = (H - 20) + 'px';
    const pw = panel.offsetWidth || 380, ph = Math.min(panel.offsetHeight || 420, H - 20);
    let left = (r.left + r.width / 2 > W / 2) ? r.right - pw : r.left;
    left = Math.min(Math.max(5, left), W - pw - 5);
    let top = r.bottom + 8;
    if (top + ph > H - 5) top = r.top - ph - 8;
    top = Math.min(Math.max(5, top), H - ph - 5);
    Object.assign(panel.style, { left: left + 'px', top: top + 'px' });
  };
  const setExpanded = (open) => {
    panel.style.display = open ? 'block' : 'none';
    GM_setValue('atmExpanded', open);
    if (open) placePanel();
  };
  $('atm-min').onclick = () => setExpanded(false);
  // ⏸ / ▶ click ATM's own Pause Task / Resume Task buttons (ATM Tracker timer follows them)
  const pressPage = (re, label) => {
    const b = pageBtn(re);
    if (!b) { alert(label + ' button not found on this ATM page.'); return; }
    if (isDis(b)) { alert(label + ' is not available right now.'); return; }
    b.click(); setTimeout(() => { scan(); render(); }, 400);
  };
  $('atm-pause').onclick = () => pressPage(/^pause task$/i, 'Pause Task');
  $('atm-resume').onclick = () => pressPage(/^resume task$/i, 'Resume Task');

  let dragI = null, moved = false;
  icon.addEventListener('mousedown', (e) => {
    const r = icon.getBoundingClientRect();
    dragI = { dx: e.clientX - r.left, dy: e.clientY - r.top, sx: e.clientX, sy: e.clientY };
    moved = false; icon.style.cursor = 'grabbing'; e.preventDefault();
  });
  document.addEventListener('mousemove', (e) => {
    if (!dragI) return;
    if (Math.abs(e.clientX - dragI.sx) + Math.abs(e.clientY - dragI.sy) > 5) moved = true;
    if (!moved) return;
    const x = Math.min(Math.max(0, e.clientX - dragI.dx), window.innerWidth - iw());
    const y = Math.min(Math.max(0, e.clientY - dragI.dy), window.innerHeight - 50);
    Object.assign(icon.style, { left: x + 'px', top: y + 'px', right: 'auto', borderRadius: '10px', borderRight: '1px solid rgba(0,255,170,.35)' });
    placePanel();
  });
  document.addEventListener('mouseup', () => {
    if (!dragI) return;
    icon.style.cursor = 'pointer';
    if (moved) GM_setValue('atmIconPos', { left: icon.style.left, top: icon.style.top });
    else setExpanded(panel.style.display === 'none');
    dragI = null;
  });
  icon.addEventListener('dblclick', () => { GM_setValue('atmIconPos', null); applyIconPos(); placePanel(); });
  window.addEventListener('resize', placePanel);

  const wfSel = $('atm-wf');
  const savedWf = GM_getValue('atmWorkflow', 'Auto');
  wfSel.value = WORKFLOWS[savedWf] ? savedWf : 'Auto';
  if (!WORKFLOWS[savedWf]) GM_setValue('atmWorkflow', 'Auto');
  wfSel.onchange = () => { GM_setValue('atmWorkflow', wfSel.value); scan(); render(); };

  const ensureUI = () => {
    if (!document.body) return;
    if (!document.body.contains(icon)) document.body.appendChild(icon);
    if (!document.body.contains(panel)) document.body.appendChild(panel);
  };
  ensureUI();
  applyIconPos();
  setExpanded(GM_getValue('atmExpanded', true));

  // ===== PAGE READERS =====
  const isOurs = (el) => icon.contains(el) || panel.contains(el);

  const matchKnown = (text) => {
    const t = norm(text);
    let best = null;
    for (const [n, w] of Object.entries(WF_BY_NORM)) if (t.startsWith(n) && (!best || n.length > norm(best).length)) best = w;
    return best;
  };
  const readCrumb = () => {
    const adsEls = [...document.querySelectorAll('a')].filter((el) => {
      if (isOurs(el) || el.textContent.trim() !== 'Ads') return false;
      const r = el.getBoundingClientRect();
      return r.height > 0 && r.top < HEADER_MAX_TOP && !el.closest('table, [role="grid"], [role="table"]');
    });
    for (const a of adsEls) {
      let box = a.parentElement;
      for (let k = 0; k < 6 && box; k++, box = box.parentElement) {
        const t = (box.innerText || '').replace(/\s+/g, ' ').trim();
        if (t.length > 300) break;
        const i = t.lastIndexOf('Ads');
        const after = t.slice(i + 3).replace(/^[\s>›/|»]+/, '').trim();
        if (after) return { found: true, name: after, wf: matchKnown(after) };
      }
    }
    for (const el of document.querySelectorAll('a, span, li, div, b, strong, h1, h2, h3, h4')) {
      if (isOurs(el) || el.childElementCount > 0 || el.closest('table, [role="grid"], [role="table"]')) continue;
      const w = WF_BY_NORM[norm(el.textContent)];
      if (!w) continue;
      const r = el.getBoundingClientRect();
      if (r.height && r.top < HEADER_MAX_TOP) return { found: true, name: w, wf: w };
    }
    return { found: false, name: '', wf: null };
  };
  const detectWorkflow = (c) => {
    let trw = ''; try { trw = ATM_BRIDGE.manualWF ? ATM_BRIDGE.manualWF() : ''; } catch (e) {}
    const manual = trw ? (WORKFLOWS[trw] ? trw : matchKnown(trw) || (/recheck/i.test(trw) ? 'Creation - Steady State Recheck' : null)) : null;
    if (manual) return { wf: manual, how: 'ATM Tracker', crumb: '' };
    if (c.wf) return { wf: c.wf, how: 'auto', crumb: c.name };
    return c.name ? { wf: null, how: 'unknown', crumb: c.name } : null;
  };

  const findField = (labelText) => {
    const target = labelText.toLowerCase();
    const els = [...document.querySelectorAll('label, span, div, p')].filter(
      (el) => !isOurs(el) && el.childElementCount <= 2 &&
        el.textContent.replace('*', '').trim().toLowerCase() === target
    );
    for (const el of els) {
      if (el.htmlFor) { const i = document.getElementById(el.htmlFor); if (i) return { box: i.parentElement, input: i }; }
      let box = el;
      for (let k = 0; k < 4 && box; k++, box = box.parentElement) {
        const inp = [...box.querySelectorAll('input')].find((i) => i.type !== 'hidden' && i.offsetParent !== null)
                 || box.querySelector('input');
        if (inp) return { box, input: inp };
      }
    }
    return null;
  };

  const getVcid = () => {
    const inp = [...document.querySelectorAll('input')].find((i) => !isOurs(i) && /^amzn1\.dv\.vcid/.test(i.value));
    if (inp) return inp.value.trim();
    const m = (document.body.innerText || '').match(/amzn1\.dv\.vcid\.[0-9a-f-]{36}/i);
    return m ? m[0] : null;
  };
  const getTaskNumber = () => {
    const labels = [...document.querySelectorAll('label, span, div, p, b, strong, dt, th')].filter((el) =>
      !isOurs(el) && el.childElementCount <= 2 && /^task\s*number/i.test((el.textContent || '').trim()) &&
      (el.textContent || '').trim().length < 60);
    for (const lab of labels) {
      const labText = lab.textContent.trim();
      let box = lab.parentElement;
      for (let k = 0; k < 3 && box; k++, box = box.parentElement) {
        const inp = [...box.querySelectorAll('input, textarea')].find((i) => !isOurs(i) && !isBlank(i.value));
        if (inp) return inp.value.trim();
        const lines = (box.innerText || '').split('\n').map((s) => s.trim()).filter(Boolean);
        const i = lines.findIndex((l) => l.replace('*', '').trim() === labText.replace('*', '').trim());
        if (i >= 0 && lines[i + 1] && lines[i + 1].length < 80 && !/^task\s*number/i.test(lines[i + 1])) return lines[i + 1];
      }
    }
    return null;
  };
  // Value of a field shown as plain text (no input box), e.g. pre-filled by ATM
  const readTextVal = (labelText) => {
    const target = labelText.toLowerCase();
    const labs = [...document.querySelectorAll('label, span, div, p, b, strong, dt, th')].filter((el) =>
      !isOurs(el) && el.childElementCount <= 2 && el.textContent.replace('*', '').trim().toLowerCase() === target);
    for (const lab of labs) {
      let box = lab.parentElement;
      for (let k = 0; k < 3 && box; k++, box = box.parentElement) {
        const lines = (box.innerText || '').split('\n').map((x) => x.trim()).filter(Boolean);
        const i = lines.findIndex((l) => l.replace('*', '').trim().toLowerCase() === target);
        if (i >= 0 && lines[i + 1] && /^\d+$/.test(lines[i + 1])) return lines[i + 1];
      }
    }
    return '';
  };
  const readVal = (l) => { const f = findField(l); const v = f ? f.input.value : ''; return isBlank(v) ? readTextVal(l) : v; };

  // Pause state from ATM's own buttons (Pause enabled / Resume disabled = running, and vice versa)
  const pageBtn = (re) => [...document.querySelectorAll('button, [role="button"]')].find((b) => !isOurs(b) && re.test((b.textContent || '').trim()));
  const isDis = (b) => !!b && (b.disabled || b.getAttribute('aria-disabled') === 'true');
  const pageSaysPaused = () => {
    const r = pageBtn(/^resume task$/i), pz = pageBtn(/^pause task$/i);
    if (!r || !pz) return null;
    if (!isDis(r) && isDis(pz)) return true;
    if (isDis(r) && !isDis(pz)) return false;
    return null;
  };
  const doPause = (T) => { if (!T.paused) { T.paused = true; T.pauseStart = Date.now(); } };
  const doResume = (T) => { if (T.paused) { T.pausedTotal += Date.now() - T.pauseStart; T.paused = false; } };

  const getIssueId = () => { const f = findField('issue id'); const v = f ? f.input.value : readTextVal('issue id'); return isBlank(v) ? null : String(v).trim(); };
  const resolveId = () => {
    const vcid = getVcid();
    const tn = getTaskNumber() || (getIssueId() ? 'issue-' + getIssueId() : null);
    if (!vcid && !tn) return null;
    if (S && S.id && S.ids && ((vcid && S.ids.vcid === vcid) || (tn && S.ids.tn === tn))) {
      return { id: S.id, ids: { vcid: vcid || S.ids.vcid, tn: tn || S.ids.tn } };
    }
    return { id: tn ? 'tn:' + tn : vcid, ids: { vcid, tn } };
  };

  const onHome = () => /\/home(\/|$|\?|#)/i.test(location.pathname + location.search + location.hash) || /\/home/i.test(location.href);
  const getAux = () => {
    if (!onHome()) return null;                      // aux is only read on atm.harmony.a2z.com/home
    let best = null, bestTop = Infinity;
    document.querySelectorAll('button, a, span, div, li').forEach((el) => {
      if (isOurs(el) || el.childElementCount > 2) return;
      const t = (el.textContent || '').replace(/[▲▼]/g, '').trim();
      if (!AUX.includes(t)) return;
      const r = el.getBoundingClientRect();
      if (!r.width || !r.height) return;
      if (r.top < bestTop) { bestTop = r.top; best = t; }
    });
    return bestTop < 120 ? best : null;
  };

  // ===== AUX RULES =====
  const handleAux = (aux) => {
    if (!aux) return;
    const prev = getAuxSaved();
    if (aux === prev) return;
    GM_setValue('atmAux', aux);
    nptSwitch(aux);
    cancelBeep(); wakeKey = null;
    if (aux === 'Offline') { GM_setValue('atmTimers', {}); clearTask(); return; }
    if (prev === null) return;
    const all = loadAll(), now = Date.now();
    for (const k in all) { if (all[k].paused) continue; Object.assign(all[k], { start: now, paused: false, pauseStart: 0, pausedTotal: 0, reminded: '' }); }
    GM_setValue('atmTimers', all);
  };

  // ===== REMINDER =====
  const fireReminder = (wf, total, ahtSec, submitBy, alreadyBeeped) => {
    if (!alreadyBeeped) beep(5, 1100);
    try {
      GM_notification({
        title: '⏰ TaskPulse',
        text: `${MSG}\n${wf} | Count ${total} | AHT ${fmt(ahtSec)} | Submit by ${submitBy}`,
        timeout: 10000, silent: false
      });
    } catch (e) {}
  };

  // ===== SCAN =====
  let missSince = 0, lastCrumb = '';
  const scan = () => {
    try {
      if (!onHome()) nptSwitch('');                  // off /home (e.g. signed out): stop any running NPT
      handleAux(getAux());
      if (getAuxSaved() === 'Offline') { if (S) clearTask(); return; }

      const crumb = readCrumb();
      const det = detectWorkflow(crumb);
      if (det && det.crumb) lastCrumb = det.crumb;
      const R = resolveId();
      const onTaskPage = (crumb.found && !!crumb.wf) || !!R;
      if (!onTaskPage) { missSince = 0; return; }

      if (!R) {
        const cur = S && S.id ? getT(S.id) : null;
        if (cur && cur.paused) { missSince = 0; return; }        // paused: ATM may hide the task, keep the clock frozen
        if (document.visibilityState === 'visible' && document.readyState === 'complete') {
          if (!missSince) missSince = Date.now();
          else if (Date.now() - missSince > NO_TASK_GRACE_MS && S) clearTask();
        }
        return;
      }
      missSince = 0;

      const { id, ids } = R;
      if (!getT(id)) { setT(id, newT()); GM_setValue('atmGetTaskAt', 0); }
      const T = getT(id);
      if (!T.typed) T.typed = {};
      if (Date.now() - (T.pauseClickAt || 0) > 3000) {           // trust ATM's buttons (not just our click)
        const ps = pageSaysPaused();
        if (ps === true && !T.paused) { doPause(T); setT(id, T); }
        else if (ps === false && T.paused) { doResume(T); setT(id, T); }
      }

      const wfInfo = det && det.wf ? det
        : (S && S.id === id ? { wf: S.wf, how: S.how, crumb: S.crumb } : { wf: DEFAULT_WF, how: 'default', crumb: det ? det.crumb : '' });

      if (VCID_WORKFLOWS[wfInfo.wf] != null) {          // measured per VCID: no fields needed
        S = { id, ids, mode: 'vcid', sum: 1, missing: [],
              checklist: [{ name: 'VCID loaded (' + VCID_WORKFLOWS[wfInfo.wf] + ' min / VCID)', done: true }], ...wfInfo };
        saveState();
        return;
      }

      if (MANUAL_WORKFLOWS.includes(wfInfo.wf)) {
        S = { id, ids, mode: 'manual', sum: T.manual, missing: T.manual == null ? ['manual'] : [],
              checklist: [{ name: 'Cue points (box above)', done: T.manual != null }], ...wfInfo };
        saveState();
        return;
      }

      const fs = fieldsFor(wfInfo.wf);
      const labels = [...fs.req, ...fs.opt];
      const vals = {};
      labels.forEach((l) => { vals[l] = readVal(l); });
      let changed = false;
      fs.req.forEach((l) => { if (T.typed[l] && isBlank(vals[l])) { delete T.typed[l]; changed = true; } });
      if (changed) setT(id, T);
      const prefilled = (v) => !isBlank(v);   // any value already fetched by ATM (including 0) counts
      const missing = fs.req.filter((l) => isBlank(vals[l]) || !(T.typed[l] || prefilled(vals[l])));
      const sum = labels.reduce((s, l) => s + toNum(vals[l]), 0);
      const checklist = [
        ...fs.req.map((l) => ({ name: SHORT[l] || l, done: !missing.includes(l) })),
        ...fs.opt.map((l) => ({ name: (SHORT[l] || l.replace('# of ', '')) + ' (optional)', done: !isBlank(vals[l]), optional: true }))
      ];
      S = { id, ids, mode: 'fields', sum, missing: missing.map((l) => SHORT[l] || l), checklist, ...wfInfo };
      saveState();
    } catch (e) {}
  };

  // ===== RENDER =====
  const setColors = (c) => {
    panel.style.borderColor = c;
    icon.style.borderColor = c === C.blue ? 'rgba(0,255,170,.35)' : c;
  };
  const idText = () => {
    const parts = [];
    if (S.ids && S.ids.tn) parts.push('Task #: ' + S.ids.tn);
    if (S.ids && S.ids.vcid) parts.push('VCID: ...' + S.ids.vcid.slice(-12));
    return parts.join(' · ') || 'Task loaded';
  };
  const carryColor = (v) => (v >= 0 ? C.green : C.alert);

  const checkHTML = (list) => `<div style="display:flex;flex-wrap:wrap;justify-content:center;gap:4px 12px;margin:2px 0 6px;font-size:12px">` +
    (list || []).map((i) => `<span style="white-space:nowrap;font-weight:bold;color:${i.done ? C.green : (i.optional ? C.sub : C.warn)}">${i.done ? '✅' : (i.optional ? '▫️' : '⬜')} ${i.name.replace(' (optional)', ' (opt)')}</span>`).join('') +
    `</div>`;

  const fmtMin = (m) => (Math.round(m * 100) / 100) + ' min';
  // Variance% = ((Total Task Time ÷ Total count) − Bench) ÷ Bench ; task time = Prod − Time diff ; 0-CP task counts as 1
  // Map ATM Sub Workflow names to TaskPulse workflows
  const atmWfName = (n) => matchKnown(n) || (/recheck/i.test(n) ? 'Creation - Steady State Recheck' : null) || (WORKFLOWS[n] ? n : null);
  const atmTTFor = (wf) => {
    const m = loadAtmTT(); if (!m) return null;
    let v = null;
    Object.entries(m.by || {}).forEach(([n, mins]) => { if (atmWfName(n) === wf) v = (v || 0) + mins; });
    return v == null ? null : { mins: v, ts: m.ts };
  };
  // Total Task Time for a workflow today: ATM figure (+ own time for tasks submitted after the fetch) or own estimate
  const ttFor = (wf, log) => {
    const a = viewDate === today() ? atmTTFor(wf) : null;
    const own = (rs) => rs.reduce((x, r) => x + (r.prod || 0) - (r.diff || 0) / 60, 0);
    if (!a) return { tt: own(log), src: 'appx', since: 0 };
    const after = log.filter((r) => r.t > a.ts);
    return { tt: a.mins + own(after), src: 'atm', since: after.length, ts: a.ts };
  };
  const varOf = (log, wf) => {
    if (wf === undefined) {                        // whole day = sum of each workflow
      const ws = [...new Set(log.map((r) => r.wf))]; let tt = 0, cnt = 0, prod = 0, src = 'atm';
      ws.forEach((w) => { const v = varOf(log.filter((r) => r.wf === w), w); tt += v.tt; cnt += v.cnt; prod += v.prod; if (v.src !== 'atm') src = 'appx'; });
      return { tt, cnt, prod, src, act: cnt ? tt / cnt : 0, pct: prod ? (tt - prod) / prod * 100 : 0 };
    }
    const T_ = ttFor(wf, log); const tt = T_.tt;
    const cnt = log.reduce((a, r) => a + (r.units || 0), 0);
    const prod = log.reduce((a, r) => a + (r.prod || 0), 0);
    return { tt, cnt, prod, src: T_.src, since: T_.since, ts: T_.ts, act: cnt ? tt / cnt : 0, pct: prod ? (tt - prod) / prod * 100 : 0 };
  };
  const varCol = (p) => (p <= -5 ? C.green : p <= 5 ? C.warn : C.alert);
  const sgn = (p) => (p >= 0 ? '+' : '') + p.toFixed(2) + '%';
  const daySummary = (current) => {
    const isToday = viewDate === today();
    const c = dayData(viewDate);
    if (!isToday) current = null;
    const list = Object.keys(WORKFLOWS).filter((w) => (c.wf[w] && c.wf[w].count) || w === current);
    if (!list.length) { const n0 = nptFor(viewDate).total;
      return `<div style="color:${C.sub}">📒 No tasks ${isToday ? 'yet today' : 'on ' + viewDate} · ⏸ NPT ${Math.round(n0)} min ${isToday ? `<span data-fetch="1" style="cursor:pointer">🔄</span>` : ''} <span data-nptedit="1" title="Edit NPT / shift" style="cursor:pointer">✏️</span></div>`; }
    let totProd = 0, totCps = 0, totZero = 0;
    const zeroOf = (w) => (c.log || []).filter((r) => r.wf === w && VCID_WORKFLOWS[w] == null && !r.cps).length;
    const rows = list.map((w) => {
      const e = c.wf[w] || { bank: 0, count: 0, last: null };
      const cur = w === current;
      const isV = VCID_WORKFLOWS[w] != null;
      const z = isV ? 0 : zeroOf(w);
      totProd += e.prod || 0; totCps += e.cps || 0; totZero += z;
      return `<div style="padding:2px 4px;border-radius:4px;margin-bottom:2px;${cur ? `background:${C.cardBorder}` : ''}">
        <div style="display:flex;justify-content:space-between;align-items:center;font-weight:${cur ? 'bold' : 'normal'}">
          <span style="text-align:left">${cur ? '▶ ' : ''}${w} <span style="color:${C.sub}">(${e.count})</span></span>
          <span><b style="color:${e.count ? carryColor(e.bank) : C.sub}">${fmtSigned(e.bank)}</b>
          ${cur && e.count ? `<span data-reset="${w}" title="Reset" style="cursor:pointer;margin-left:4px">↺</span>` : ''}</span>
        </div>
        <div style="display:flex;justify-content:space-between;font-size:11px;color:${C.sub}">
          <span>${isV ? `${e.count || 0} VCID × ${benchFor(w)}` : `${e.cps || 0} CPs` + (z ? ` + ${z} × 0 CP` : '') + ` × ${benchFor(w)}`}</span>
          <span>Prod: <b style="color:${C.orange}">${fmtMin(e.prod || 0)}</b></span>
        </div>
        ${(() => { const v = varOf((c.log || []).filter((r) => r.wf === w), w); if (!v.cnt) return '';
          return `<div style="display:flex;justify-content:space-between;font-size:11px;color:${C.sub}">
            <span title="${v.src === 'atm' ? 'ATM Total Task Time (min)' + (v.since ? ' + ' + v.since + ' task(s) since fetch' : '') : 'Approximate: TaskPulse own time (fetch ATM for exact)'}">Var${v.src === 'atm' ? '' : ' (appx)'}: ${v.tt.toFixed(2)} ÷ ${v.cnt} = ${v.act.toFixed(2)} vs ${benchFor(w)}</span>
            <b style="color:${varCol(v.pct)}">${sgn(v.pct)}</b></div>`; })()}
      </div>`;
    }).join('');
    const npt = nptFor(viewDate), shift = shiftFor(viewDate), work = Math.max(1, shift - npt.total);
    const nptRow = `<div style="display:flex;justify-content:space-between;font-size:11px;color:${C.sub};padding:2px 4px 0">
        <span>⏸ NPT: ${npt.total > 0 ? Object.entries(npt.by).filter(([, m]) => m >= 0.5).map(([a, m]) => a + ' ' + Math.round(m) + (npt.edited[a] ? ' ✎' : '')).join(' · ') + ' min' : 'none'}</span>
        <span><b>${Math.round(npt.total)} min</b> <span data-nptedit="1" title="Edit NPT / shift" style="cursor:pointer">✏️</span></span></div>`;
    return rows +
      `<div style="display:flex;justify-content:space-between;border-top:1px solid ${C.cardBorder};margin-top:4px;padding:4px 4px 0;font-weight:bold">
        <span>Total · ${totZero} × 0 CP · ${totCps} CPs</span>
        <span style="color:${C.orange}">${fmtMin(totProd)} · ${(totProd / work * 100).toFixed(2)}%</span></div>` + nptRow +
      (() => { const v = varOf(c.log || []); if (!v.cnt) return '';
        return `<div style="display:flex;justify-content:space-between;font-weight:bold;padding:2px 4px 0">
          <span>Variance${v.src === 'atm' ? '' : ' (appx)'}: ${v.tt.toFixed(2)} min vs ${v.prod.toFixed(2)} bench</span>
          <span style="color:${varCol(v.pct)}">${sgn(v.pct)}</span></div>`; })() +
      (() => { if (!isToday) return ''; const m = loadAtmTT();
        return `<div style="display:flex;justify-content:space-between;align-items:center;font-size:11px;padding:3px 4px 0">
          <span style="color:${m ? C.green : C.sub}">${fetchStart ? '⏳ Fetching ATM metrics…' : m ? 'ATM Total Task Time ✓ ' + clockTime(m.ts).slice(0, 5) : 'Using own time (appx) · fetch for exact'}</span>
          <span data-fetch="1" title="Fetch Total Task Time from ATM Associate Metrics" style="cursor:pointer;background:${C.blue};color:#fff;border-radius:6px;padding:1px 8px;font-weight:bold">🔄 Fetch</span></div>`; })() +
      `<div style="font-size:10px;color:${C.sub};text-align:right;padding:0 4px">Prod % = ${fmtMin(totProd)} ÷ (${shift}${shift !== SHIFT_MIN ? ' ✎' : ''} − ${Math.round(npt.total)} NPT)</div>`;
  };

  const __htmlReset = () => ['atm-carry', 'atm-log', 'atm-times', 'atm-aht'].forEach((k) => { const el = $(k); if (el) el.__html = null; });
  const put = (id, html) => { const el = $(id); if (el.__html !== html) { const st = panel.scrollTop; el.__html = html; setHTML(el, html); panel.scrollTop = st; } };

  const render = () => {
    try {
      ensureUI();
      pollFetch();
      if (today() !== lastToday) {                 // new day started: follow it if you were on the old 'today'
        if (viewDate === lastToday) viewDate = today();
        lastToday = today(); loadCarry();
        __htmlReset();
      }
      if (viewDate > today()) viewDate = today();
      if (document.activeElement !== dateInp) { dateInp.max = today(); dateInp.value = viewDate; }
      $('atm-today').style.display = viewDate === today() ? 'none' : 'inline';
      $('atm-log-tgl').textContent = (viewDate === today() ? "📋 Today's tasks " : '📋 ' + viewDate + ' tasks ') + (logOpen ? '▾' : '▸');
      $('atm-log-body').style.display = logOpen ? 'block' : 'none';
      $('atm-io-tgl').textContent = '⬇ Download / Upload ' + (ioOpen ? '▾' : '▸');
      $('atm-io').style.display = ioOpen ? 'block' : 'none';
      $('atm-list-tgl').textContent = '🗒 Task list ' + (listOpen ? '▾' : '▸');
      $('atm-log').style.display = listOpen ? 'block' : 'none';
      const isTd = viewDate === today();
      $('atm-carry-tgl').textContent = '📋 ' + (isTd ? "Today's" : viewDate) + ' Ops Consistency ' + (carryOpen ? '▾' : '▸');
      $('atm-carry').style.display = carryOpen ? 'block' : 'none';
      $('atm-aht-tgl').textContent = '📊 AHT & reminder ' + (ahtOpen ? '▾' : '▸');
      $('atm-aht').style.display = ahtOpen ? 'block' : 'none';
      if (!carryOpen && nptBox.style.display === 'block') { nptBox.style.display = 'none'; nptEditDate = null; }
      if (logOpen && listOpen) put('atm-log', logHTML());
      const snd = $('atm-snd');
      snd.textContent = soundOn() ? '🔊' : '🔇';
      snd.title = soundOn() ? 'Beep on (click to test)' : 'Beep off until you click on ATM (desktop notification still works)';

      const aux = getAuxSaved();
      const off = aux === 'Offline';
      const T = !off && S && S.id ? withTr(getT(S.id)) : null;
      const TA = trAct(), trMs = TA && ATM_BRIDGE.elapsedMs ? ATM_BRIDGE.elapsedMs(TA) : 0;
      $('atm-nowclk').textContent = '🕒 ' + clockTime(Date.now());
      $('atm-started').textContent = TA ? '· started ' + clockTime(TA.ts) : '';
      $('atm-pause').style.opacity = TA && !TA.paused ? '1' : '.45';
      $('atm-resume').style.opacity = TA && TA.paused ? '1' : '.45';
      if (!render.__oc || Date.now() - render.__oc > 5000) { render.__oc = Date.now(); $('atm-carry').__html = null; }
      try { const mt = ATM_BRIDGE.metrics ? ATM_BRIDGE.metrics().ts : 0; if (mt && mt !== render.__mt) { render.__mt = mt; $('atm-carry').__html = null; if (ATM_BRIDGE.rerender) ATM_BRIDGE.rerender(); } } catch (e) {}
      const pageName = (S && S.crumb) || lastCrumb;
      $('atm-crumb').textContent = pageName ? 'Page: ' + pageName : 'Page: (workflow not read yet)';

      const isManual = !!(T && S.mode === 'manual');
      $('atm-manual-row').style.display = isManual ? 'flex' : 'none';
      if (isManual && manualFor !== S.id && document.activeElement !== manualInp) {
        manualInp.value = T.manual == null ? '' : T.manual;
        manualFor = S.id;
      }
      if (!isManual) manualFor = null;

      if (!T) {
        lastCalc = null;
        $('atm-status').textContent = off ? '🔴 Offline' : `⚪ No active task${aux ? ' · ' + aux : ''}`;
        $('atm-vcid').textContent = off ? 'Timer stopped (aux is Offline)' : 'Starts when VCID or Task Number loads';
        $('atm-clock').textContent = TA ? fmt(trMs / 1000) : '00:00';
        $('atm-clock').style.color = TA ? (TA.paused ? C.grey : C.cyan) : C.grey;
        iconClock.style.color = TA && TA.paused ? '#8b93b8' : '#00ffaa';
        iconClock.textContent = TA ? fmt(trMs / 1000) : '--:--';
        if (TA && !off) $('atm-status').textContent = TA.paused ? '🟡 Paused' : '🟢 Task running (waiting for VCID / Task #)';
        put('atm-times', `<span>📥 Picked: <b>--</b></span><span>📤 Submit by: <b>--</b></span>`);
        put('atm-aht', `<div style="color:${C.sub}">${off ? 'Change aux to start' : 'Waiting for task…'}</div>`);
        put('atm-carry', ocHTML(null));
        $('atm-wfname').textContent = '-'; $('atm-how').textContent = '';
        setColors(off ? C.grey : C.blue);
        return;
      }

      const now = Date.now();
      const elapsed = ((T.paused ? T.pauseStart : now) - T.start - T.pausedTotal) / 1000;
      $('atm-status').textContent = T.paused ? '🟡 Paused' : '🟢 ' + (aux || 'Active');
      $('atm-vcid').textContent = idText();
      $('atm-clock').textContent = fmt(elapsed);
      iconClock.textContent = fmt(elapsed);
      $('atm-wfname').textContent = S.wf;
      $('atm-how').textContent = `(${S.how})`;
      put('atm-carry', ocHTML(S.wf));

      if (S.missing && S.missing.length) {
        lastCalc = null;
        put('atm-times', `<span>📥 Picked: <b>${clockTime(T.start)}</b></span><span>📤 Submit by: <b>--</b></span>`);
        put('atm-aht', `<div style="color:${C.warn};font-weight:bold">✏️ Fill to start reminder</div>` + checkHTML(S.checklist));
        $('atm-clock').style.color = T.paused ? C.grey : C.cyan;
        setColors(T.paused ? C.grey : C.blue);
        cancelBeep(); if (GM_getValue('atmDue', null)) GM_setValue('atmDue', null);
        return;
      }

      const total = !S.sum ? 1 : S.sum;
      const t0 = T.start + T.pausedTotal + (T.paused ? now - T.pauseStart : 0);
      const baseAht = Math.round(ahtFor(S.wf, total) * 60);
      // ★ Ops Consistency row for this workflow (ATM Total Task Time + counts at last fetch)
      let opsRow = null;
      try { const sn = ATM_BRIDGE.ocSnapshot ? ATM_BRIDGE.ocSnapshot() : null; const ri = ATM_BRIDGE.ocRowIndex(S.wf);
        if (sn && sn.fetched && ri >= 0 && sn.rows[ri] && sn.rows[ri].hasT) opsRow = sn.rows[ri]; } catch (e) {}
      const unitsNow = S.mode === 'vcid' ? 1 : Math.max(1, S.sum || 0);
      const bal = opsRow ? opsRow.bal : 0;                        // + extra time / − be faster (min)
      const ahtSec = baseAht;                                        // AHT for THIS task (benchmark × count)
      const opsSec = Math.max(0, Math.round(baseAht + bal * 60));   // latest time per Ops Consistency next-task balance
      const key = S.id + '|' + S.wf + '|' + total + '|' + T.start + '|' + ahtSec;
      lastCalc = { id: S.id, wf: S.wf, ahtSec: baseAht, cps: S.mode === 'vcid' ? 0 : (S.sum || 0), units: unitsNow, bench: benchFor(S.wf) };
      const remindAt = Math.max(0, ahtSec - REMIND_BEFORE_SEC);
      const leftRemind = remindAt - elapsed;
      const leftAht = ahtSec - elapsed;
      const submitByMs = t0 + ahtSec * 1000;
      const submitBy = clockTime(submitByMs);
      const bank = Math.round(bal * 60);
      const planBy = clockTime(t0 + opsSec * 1000);
      put('atm-times', `<div style="width:100%">
        <div style="display:flex;justify-content:space-around">
          <span>📥 Picked: <b>${clockTime(T.start)}</b></span>
          <span>📤 Submit by: <b style="color:${leftAht <= 0 ? C.alert : C.green}">${submitBy}</b></span>
        </div>
        <div style="margin-top:4px;font-size:11px;color:${C.sub}">${opsRow ? `📋 Ops next task <b style="color:${bank >= 0 ? C.green : C.alert}">${bank >= 0 ? '+' : '−'}${fmt(Math.abs(bank))}</b> → max <b>${fmt(opsSec)}</b>, submit by <b style="color:${C.blue}">${planBy}</b>` : 'Ops Consistency not fetched · click Fetch'}</div>
      </div>`);

      // ±5% variance band beside the countdown
      // Day-level ±5%: time allowed for THIS task so the workflow's day Variance% lands at −5% / +5%
      // ±5% band from the Ops Consistency row (workflow day variance lands at −5% / +5%)
      const benchW = benchFor(S.wf);
      const cntW = opsRow ? opsRow.tot : 0, ttW = opsRow ? opsRow.dur : 0;
      const benchTot = (cntW + unitsNow) * benchW;
      const lo = Math.round((benchTot * 0.95 - ttW) * 60), hi = Math.round((benchTot * 1.05 - ttW) * 60);
      const band = `<table style="border-collapse:collapse;font-size:12px;font-weight:bold;margin-left:auto">
        <tr style="color:${C.sub}"><td></td><td style="padding:0 4px">AHT</td><td style="padding:0 4px">Submit at</td></tr>
        <tr style="color:${C.green}"><td style="padding:1px 4px">−5%</td><td style="padding:0 4px;font-family:'Courier New',monospace">${lo > 0 ? fmt(lo) : '—'}</td><td style="padding:0 4px;font-family:'Courier New',monospace">${lo > 0 ? clockTime(t0 + lo * 1000) : 'not reachable'}</td></tr>
        <tr style="color:${C.alert}"><td style="padding:1px 4px">+5%</td><td style="padding:0 4px;font-family:'Courier New',monospace">${hi > 0 ? fmt(hi) : '—'}</td><td style="padding:0 4px;font-family:'Courier New',monospace">${hi > 0 ? clockTime(t0 + hi * 1000) : 'already over'}</td></tr>
      </table>`;
      const big = (label, txt, col) => `<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin-top:6px">
        <div style="text-align:left"><div style="font-size:11px;color:${C.sub}">${label}</div>
        <div style="font-family:'Courier New',monospace;font-size:22px;font-weight:bold;color:${col};line-height:1.1">${txt}</div></div>${band}</div>`;
      const status = leftRemind > 0 ? big('🔔 Reminder in', fmt(leftRemind), C.cyan)
        : leftAht > 0 ? big('⚠ AHT in', fmt(leftAht), C.warn)
        : big('🚨 Over by', fmt(-leftAht), C.alert);

      put('atm-aht', checkHTML(S.checklist) + `
        <div style="font-size:15px;font-weight:bold;color:${C.orange};margin:6px 0 4px;letter-spacing:1px">📊 AHT&nbsp;&nbsp;-&nbsp;&nbsp;${fmt(ahtSec)}</div>
        <div style="font-size:12px;margin-top:3px">${S.mode === 'vcid' ? 'Measured per VCID' : (S.mode === 'manual' ? 'Cue points (entered)' : 'Total')}: <b>${S.mode === 'vcid' ? '1 VCID' : (!S.sum ? '0 → using 1' : total)}</b> · Bench <b>${benchFor(S.wf)} min</b></div>
        <div style="font-size:12px;margin-top:3px">🔔 Reminder at ${fmt(remindAt)} (desktop${soundOn() ? ' + beep' : ''})</div>
        ${status}`);

      setColors(T.paused ? C.grey : leftAht <= 0 ? C.alert : leftRemind <= 30 ? C.warn : C.blue);
      $('atm-clock').style.color = T.paused ? C.grey : leftAht <= 0 ? C.alert : C.cyan;
      iconClock.style.color = T.paused ? '#8b93b8' : leftAht <= 0 ? '#ff4444' : leftRemind <= 30 ? '#ffaa00' : '#00ffaa';

      if (T.paused) { if (GM_getValue('atmDue', null)) GM_setValue('atmDue', null); return; }
      const dueMs = Math.round(now + leftRemind * 1000);
      const D = GM_getValue('atmDue', null);
      if (!D || D.key !== key || Math.abs(D.dueMs - dueMs) > 1500) {
        GM_setValue('atmDue', { key, dueMs, wf: S.wf, total, aht: fmt(ahtSec), submitBy: clockTime(now + leftAht * 1000) });
      }
      if (leftRemind > 0) scheduleWake(key, dueMs);
      else if (T.reminded !== key && leftRemind > -LATE_LIMIT_SEC) {
        const RT = getT(S.id); if (RT) { RT.reminded = key; setT(S.id, RT); }
        if (GM_getValue('atmFired', '') !== key) { GM_setValue('atmFired', key); fireReminder(S.wf, total, ahtSec, submitBy, false); }
      }
      if (leftRemind > 0) scheduleBeep(key, dueMs);
      checkDue();
    } catch (e) {}
  };

  // ===== FIELD EDITS =====
  const labelOf = (el) => {
    for (const l of ALL_LABELS) { const f = findField(l); if (f && (f.input === el || f.box.contains(el))) return l; }
    return null;
  };
  const onFieldEdit = (e) => {
    try {
      if (!(e.target instanceof HTMLInputElement) || isOurs(e.target)) return;
      const l = labelOf(e.target);
      if (!l) return;
      setTimeout(() => {
        if (getAuxSaved() === 'Offline') return;
        scan();
        if (!S || !S.id) return;
        const T = getT(S.id); if (!T) return;
        if (!T.typed) T.typed = {};
        if (ALL_REQ.has(l)) { if (isBlank(e.target.value)) delete T.typed[l]; else T.typed[l] = true; }
        setT(S.id, T);
        scan(); render();
      }, 0);
    } catch (err) {}
  };
  ['input', 'change', 'keyup', 'paste', 'cut'].forEach((ev) => document.addEventListener(ev, onFieldEdit, true));

  // ===== BUTTONS =====
  document.addEventListener('click', (e) => {
    setTimeout(() => { scan(); render(); }, 400);
    const gb = e.target.closest('button, [role="button"]');
    if (gb && !isOurs(gb) && /^get task$/i.test((gb.textContent || '').trim())) {
      GM_setValue('atmGetTaskAt', Date.now());          // clock starts from the Get Task click
      let n = 0; const fast = setInterval(() => { scan(); render(); if (++n > 40 || (S && S.id)) clearInterval(fast); }, 150);
    }
    const btn = e.target.closest('button, [role="button"], input[type="submit"]');
    if (btn && !isOurs(btn) && !IS_FETCH_TAB && /submit task|^submit$/.test((btn.textContent || btn.value || '').trim().toLowerCase()) && !isDis(btn)) {
      setTimeout(() => { $('atm-carry').__html = null; render(); }, 600);
      setTimeout(startFetch, 1500);                  // ★ always fetch Associate Metrics after a submit
    }
    if (!btn || isOurs(btn) || !S || !S.id) return;
    const t = (btn.textContent || btn.value || '').trim().toLowerCase();
    const T = getT(S.id);
    if (/submit task|^submit$/.test(t)) {
      const v = S.id;
      const already = (loadCarry().log || []).some((r) => r.wf === (lastCalc && lastCalc.wf) && String(r.id) === String(v));
      if (T && lastCalc && lastCalc.id === v && !already) {
        const TT = withTr(T);
        const elapsed = ((TT.paused ? TT.pauseStart : Date.now()) - TT.start - TT.pausedTotal) / 1000;
        const ids = (S && S.ids) || {}; const vNow = getVcid(); if (vNow) ids.vcid = vNow; const tnRaw = ids.tn ? String(ids.tn) : '';
        addCarry(lastCalc.wf, lastCalc.ahtSec - elapsed, { id: v, cps: lastCalc.cps, units: lastCalc.units, bench: lastCalc.bench,
          picked: TT.start, vcid: ids.vcid || '', tn: tnRaw.startsWith('issue-') ? '' : tnRaw, issue: tnRaw.startsWith('issue-') ? tnRaw.slice(6) : '' });
      }
      setTimeout(() => { delT(v); clearTask(); render(); }, 300);
                  // auto-fetch ATM Total Task Time after every submit
    } else if (/^pause task$/.test(t) && T && !isDis(btn)) {
      doPause(T); T.pauseClickAt = Date.now(); setT(S.id, T);
    } else if (/^resume task$/.test(t) && T && !isDis(btn)) {
      doResume(T); T.pauseClickAt = Date.now(); setT(S.id, T);
    }
  }, true);

  document.addEventListener('keydown', (e) => { if (e.ctrlKey && e.shiftKey && (e.key === 'F' || e.key === 'f')) { e.preventDefault(); fetchStart = 0; startFetch(); } });
  // ===== LOOPS =====
  setInterval(render, 1000);
  setInterval(scan, 1000);
  const refresh = () => { scan(); render(); placePanel(); };
  // Catch VCID / Task Number the moment ATM draws them (before the VCID tab opens)
  let moT = null;
  new MutationObserver((muts) => {
    if (moT || !muts.some((m) => !isOurs(m.target))) return;
    moT = setTimeout(() => { moT = null; scan(); render(); }, 100);
  }).observe(document.documentElement, { childList: true, subtree: true });
  document.addEventListener('visibilitychange', refresh);
  window.addEventListener('focus', refresh);
  window.addEventListener('pageshow', refresh);
  refresh();
})();
