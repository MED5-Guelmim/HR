/**
 * app.js — Taalim HR Suite Core Application Logic
 * Mirrors all Python TaalimHRApp functionality for the browser.
 */

import { parseXML } from './xml-parser.js';
import { renderDashboard, refreshChartsTheme } from './charts.js';
import {
    fillTemplate, downloadBlob, batchGenerate,
    extractDocxText, findPlaceholders, createTemplateFromText
} from './docx-gen.js';

// ═══════════════════════════════════════════════════════════
//  STATE
// ═══════════════════════════════════════════════════════════

const state = {
    personnel: [],          // All parsed personnel records
    filteredData: [],       // Filtered + sorted subset
    lookups: {},            // Lookup tables from XML
    localEdits: {},         // { ppr: { phone, email, address, city } }
    settings: {},           // { theme, column_visibility, page_size }
    templates: [],          // [{ name, arrayBuffer }]
    selectedRecord: null,   // Currently selected personnel record
    currentPage: 0,
    pageSize: 50,
    sortCol: null,
    sortDir: 'asc',
    categoryFilter: '',     // '' | 'Teacher' | 'Administration' | 'Support' | 'Other'
    columnVisible: { ppr: true, name: true, cin: true, grade: true, function: true, discipline: true },

    // Template creator state
    creator: {
        sourceName: null,
        replacements: [],   // [{ original, placeholder }]
    },

    // Export modal state
    export: {
        mode: 'teacher',    // 'teacher' | 'admin' | 'manual'
        searchText: '',
        manualChecked: new Set(),
    },

    // Batch state
    batch: {
        templateBuffer: null,
        templateName: '',
        cancelled: false,
    },

    // Whether saved app_data already exists (affects save modal wording)
    hasSavedData: false,

    // Pending XML data waiting for user's save confirmation (base64-encoded)
    _pendingSaveXmlB64:   null,
    _pendingSaveFilename: null,

    // User-selected UI/display language for translatable personnel fields
    // ('fr' = always French labels; 'ar' = Arabic labels where XML has them,
    // falls back to French otherwise). Personal fields (address/city/phone/email
    // /cin/ppr/birth/recruit_date/category) are language-neutral and identical
    // in both modes.
    uiLang: 'ar',
};

// ═══════════════════════════════════════════════════════════
//  LOCAL STORAGE HELPERS
// ═══════════════════════════════════════════════════════════

const LS_KEY = 'taalimhr_local_data';

function loadLocalStorage() {
    try {
        const raw = localStorage.getItem(LS_KEY);
        if (raw) {
            const data = JSON.parse(raw);
            state.localEdits = data.edits || {};
            state.settings = data.settings || {};
        }
    } catch (e) {
        console.warn('Failed to load localStorage:', e);
    }
}

function saveLocalStorage() {
    try {
        localStorage.setItem(LS_KEY, JSON.stringify({
            edits: state.localEdits,
            settings: state.settings,
        }));
    } catch (e) {
        console.warn('Failed to save localStorage:', e);
    }
}

function getSetting(key, def = null) {
    return state.settings[key] !== undefined ? state.settings[key] : def;
}

function setSetting(key, val) {
    state.settings[key] = val;
    saveLocalStorage();
}

// ═══════════════════════════════════════════════════════════
//  UI LANGUAGE (FR / AR)
// ═══════════════════════════════════════════════════════════
//
// Personnel records carry both French and Arabic variants for translatable
// fields (name, grade, function, discipline, position). The rest — address,
// city, phone, email, cin, ppr, birth, recruit_date, gender, category — is
// language-neutral and identical regardless of the active language.
//
// Personal-details rule (per project requirement): we never synthesize an
// Arabic translation for fields like address/city; they always display as
// stored in the XML.

const TRANSLATABLE_KEYS = new Set([
    'name', 'grade', 'function', 'discipline', 'position',
]);

/**
 * Return the value of *key* on *rec* in the active UI language.
 * Falls back to the French value when AR is requested but unavailable.
 */
function getDisplayValue(rec, key) {
    if (!rec) return '';
    if (state.uiLang === 'ar' && TRANSLATABLE_KEYS.has(key)) {
        const arKey = key + 'Ar';
        const ar    = rec[arKey];
        if (ar) return ar;
    }
    return rec[key] || '';
}

/**
 * Build a flat "displayed" copy of *rec* where translatable fields are
 * resolved to the active language. This is the object passed to DOCX
 * template filling and to Excel export so generated documents reflect
 * the same FR/AR choice the user is currently seeing.
 */
function toDisplayedRecord(rec) {
    const out = {};
    for (const k of Object.keys(rec)) {
        out[k] = TRANSLATABLE_KEYS.has(k) ? getDisplayValue(rec, k) : rec[k];
    }
    return out;
}

/** Convert an array of records to displayed versions. */
function toDisplayedList(list) {
    return list.map(toDisplayedRecord);
}

/**
 * Store freshly-parsed (bilingual) personnel as both the raw source and the
 * current language projection. Call this whenever XML is (re-)parsed.
 */
function ingestPersonnel(raw) {
    state._rawPersonnel = raw;
    state.personnel     = toDisplayedList(raw);
    state.filteredData  = [...state.personnel];
    state.selectedRecord = null;
    state.currentPage   = 0;
}

/**
 * Apply the active UI language to state.personnel + state.filteredData +
 * state.selectedRecord, in place. Call this whenever the user toggles
 * FR/AR.
 */

/** Toggle between French and Arabic for personnel-field display. */
function setUiLang(lang) {
    if (lang !== 'fr' && lang !== 'ar') return;
    if (state.uiLang === lang) return;
    // Reset to raw state and re-project so toggling is symmetric.
    const raw = state._rawPersonnel ? state._rawPersonnel.slice() : state.personnel.slice();
    state.uiLang = lang;
    setSetting('ui_lang', lang);
    ingestPersonnel(raw);
    renderTable();
    renderDashboard();
    updateLangToggleLabel();
}

function toggleUiLang() {
    setUiLang(state.uiLang === 'ar' ? 'fr' : 'ar');
}

function updateLangToggleLabel() {
    const btn = document.getElementById('btn-lang-toggle');
    if (!btn) return;
    btn.textContent = state.uiLang === 'ar' ? 'AR' : 'FR';
    btn.title = state.uiLang === 'ar'
        ? 'اللغة المعروضة: العربية — اضغط للتبديل إلى الفرنسية'
        : 'Langue affichée : Français — cliquer pour basculer en arabe';
}

// ═══════════════════════════════════════════════════════════
//  PYWEBVIEW DESKTOP STORAGE BRIDGE
//  When running as a desktop app (via main.py + pywebview),
//  templates are stored in %APPDATA%\TaalimHR\templates\
//  as real .docx files, hidden from the user.
//  In browser mode this layer is a no-op and falls back to
//  the existing in-memory state.templates array.
// ═══════════════════════════════════════════════════════════

/** True when running inside the pywebview desktop window */
function isDesktop() {
    return typeof window.pywebview !== 'undefined' &&
        window.pywebview.api !== undefined;
}

function _bufToB64(buffer) {
    const bytes = new Uint8Array(buffer);
    let s = '';
    for (let i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
    return window.btoa(s);
}

function _b64ToBuf(b64) {
    const s = window.atob(b64);
    const bytes = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) bytes[i] = s.charCodeAt(i);
    return bytes.buffer;
}

/** Save one template binary to the hidden app folder */
async function storageSaveTemplate(name, arrayBuffer) {
    if (!isDesktop()) return;
    const res = await window.pywebview.api.save_template(name, _bufToB64(arrayBuffer));
    if (!res.ok) throw new Error('Desktop save failed: ' + res.error);
}

/** Delete a template from the hidden app folder */
async function storageDeleteTemplate(name) {
    if (!isDesktop()) return;
    await window.pywebview.api.delete_template(name);
}

/** Rename a template in the hidden app folder */
async function storageRenameTemplate(oldName, newName) {
    if (!isDesktop()) return;
    const res = await window.pywebview.api.rename_template(oldName, newName);
    if (!res.ok) throw new Error('Desktop rename failed: ' + res.error);
}

/**
 * On startup (desktop mode): load all saved templates from the hidden folder
 * into state.templates so they appear in the template list immediately.
 */

async function storageLoadDesktopData() {
    if (!isDesktop()) return;
    try {
        const res = await window.pywebview.api.load_app_data();
        if (!res.ok || !res.data) return;

        const payload = JSON.parse(res.data);
        state.hasSavedData = true;

        // Restore merged localEdits from saved payload (improvement #7)
        if (payload.localEdits && typeof payload.localEdits === 'object') {
            for (const [ppr, edits] of Object.entries(payload.localEdits)) {
                if (!state.localEdits[ppr]) state.localEdits[ppr] = {};
                Object.assign(state.localEdits[ppr], edits);
            }
        }

        // Support both plain-text xml (legacy) and base64-encoded xml (current)
        let xmlText = null;
        if (payload.xml_b64) {
            xmlText = decodeURIComponent(escape(atob(payload.xml_b64)));
        } else if (payload.xml) {
            xmlText = payload.xml;
        }

        if (!xmlText) return;

        const { personnel, lookups } = parseXML(xmlText, state.localEdits);
        ingestPersonnel(personnel);
        state.lookups   = lookups;

        renderTable();
        renderDashboard(personnel);

        const fname = payload.filename || 'البيانات المحفوظة';
        const savedOn = payload.savedAt
            ? `  •  محفوظ: ${new Date(payload.savedAt).toLocaleDateString('ar-MA')}`
            : '';
        document.getElementById('header-stats').textContent =
            `✅ تم التحميل: ${personnel.length} موظف`;
        document.title = `Taalim HR Suite — ${fname}`;
        setStatus(`✅ تم تحميل البيانات المحفوظة — ${personnel.length} سجل`, 8000);
        toast('تم تحميل البيانات المحفوظة تلقائياً', 'success');

        // Show last-loaded badge
        const badge = document.getElementById('last-loaded-badge');
        if (badge) {
            badge.textContent = `🕐 ${fname}${savedOn}`;
            badge.style.display = '';
        }

        // Show print button in desktop mode
        const printBtn = document.getElementById('btn-print-doc');
        if (printBtn) printBtn.style.display = '';

        // Update recent files
        addRecentFile(fname, personnel.length);
    } catch (e) {
        console.warn('Failed to load default desktop data:', e);
    }
}

async function storageLoadAllTemplates() {
    if (!isDesktop()) return;
    try {
        const listRes = await window.pywebview.api.list_templates();
        if (!listRes.ok) { console.warn('list_templates failed:', listRes.error); return; }

        for (const name of listRes.templates) {
            if (state.templates.some(t => t.name === name)) continue; // already loaded
            const res = await window.pywebview.api.load_template(name);
            if (!res.ok) continue;
            state.templates.push({ name, arrayBuffer: _b64ToBuf(res.data) });
        }
        if (listRes.templates.length > 0) {
            refreshTemplateList();
            setStatus(`\u2705 Loaded ${listRes.templates.length} saved template(s)`, 5000);
        }
    } catch (e) {
        console.warn('storageLoadAllTemplates error:', e);
    }
}



// ═══════════════════════════════════════════════════════════
//  TOAST NOTIFICATIONS
// ═══════════════════════════════════════════════════════════

function toast(message, type = 'info', duration = 4000) {
    const container = document.getElementById('toast-container');
    const el = document.createElement('div');
    el.className = `toast ${type}`;

    const icon = { success: '✅', error: '❌', warning: '⚠️', info: 'ℹ️' }[type] || 'ℹ️';
    el.innerHTML = `<span>${icon}</span><span>${message}</span>`;

    container.appendChild(el);

    setTimeout(() => {
        el.classList.add('hiding');
        setTimeout(() => el.remove(), 300);
    }, duration);
}

// ═══════════════════════════════════════════════════════════
//  STATUS BAR
// ═══════════════════════════════════════════════════════════

let statusTimer = null;

function setStatus(msg, duration = 6000) {
    const el = document.getElementById('status-msg');
    if (el) el.textContent = msg;
    if (statusTimer) clearTimeout(statusTimer);
    if (duration > 0) {
        statusTimer = setTimeout(() => {
            if (el) el.textContent = 'جاهز — Ctrl+O: تحميل XML | Ctrl+F: بحث | Ctrl+E: تصدير | Ctrl+T: المظهر | ↑↓: تنقل | Enter: تفاصيل';
        }, duration);
    }
}

// ═══════════════════════════════════════════════════════════
//  LOADING OVERLAY
// ═══════════════════════════════════════════════════════════

function showLoading(text = 'Loading…') {
    document.getElementById('loading-overlay').classList.add('show');
    document.getElementById('loading-text').textContent = text;
}

function hideLoading() {
    document.getElementById('loading-overlay').classList.remove('show');
}

// ═══════════════════════════════════════════════════════════
//  MODALS
// ═══════════════════════════════════════════════════════════

function openModal(id) {
    const el = document.getElementById(id);
    if (el) el.classList.add('open');
}

function closeModal(id) {
    const el = document.getElementById(id);
    if (el) el.classList.remove('open');
}

// Generic confirm/prompt dialog — returns Promise<result>
function showConfirm({ title = 'Confirm', message = '', buttons = [], inputPlaceholder = null, headerColor = null }) {
    return new Promise(resolve => {
        document.getElementById('confirm-title').textContent = title;
        document.getElementById('confirm-message').innerHTML = message;

        const header = document.getElementById('confirm-header');
        if (headerColor) header.style.background = headerColor;
        else header.style.background = 'linear-gradient(135deg, var(--accent), var(--accent-soft))';

        const inputEl = document.getElementById('confirm-input');
        if (inputPlaceholder !== null) {
            inputEl.style.display = '';
            inputEl.placeholder = inputPlaceholder;
            inputEl.value = '';
        } else {
            inputEl.style.display = 'none';
        }

        const footer = document.getElementById('confirm-footer');
        footer.innerHTML = '';
        buttons.forEach(({ label, value, cls = 'btn-ghost' }) => {
            const btn = document.createElement('button');
            btn.className = `btn ${cls}`;
            btn.textContent = label;
            btn.onclick = () => {
                closeModal('modal-confirm');
                resolve(value === '__input__' ? inputEl.value.trim() : value);
            };
            footer.appendChild(btn);
        });

        openModal('modal-confirm');
    });
}

// ═══════════════════════════════════════════════════════════
//  THEME TOGGLE
// ═══════════════════════════════════════════════════════════

function applyTheme(dark) {
    document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
    document.getElementById('btn-theme').textContent = dark ? '🌙' : '☀️';
    setSetting('theme', dark ? 'dark' : 'light');
    // Re-render charts with new theme colors
    if (state.personnel.length > 0) {
        setTimeout(() => refreshChartsTheme(state.personnel), 50);
    }
    setStatus(`🎨 Switched to ${dark ? 'Dark' : 'Light'} theme`, 3000);
}

function toggleTheme() {
    const isDark = document.documentElement.getAttribute('data-theme') !== 'light';
    applyTheme(!isDark);
}

// ═══════════════════════════════════════════════════════════
//  COLUMN VISIBILITY
// ═══════════════════════════════════════════════════════════

const COLUMNS = [
    { key: 'ppr', label: 'PPR' },
    { key: 'name', label: 'Full Name' },
    { key: 'cin', label: 'CIN' },
    { key: 'grade', label: 'Grade' },
    { key: 'function', label: 'Function' },
    { key: 'discipline', label: 'Discipline' },
];

function buildColumnPicker() {
    const menu = document.getElementById('col-picker-menu');
    const savedVis = getSetting('column_visibility', {});
    menu.innerHTML = '';

    COLUMNS.forEach(col => {
        const visible = savedVis[col.key] !== undefined ? savedVis[col.key] : true;
        state.columnVisible[col.key] = visible;

        const item = document.createElement('label');
        item.className = 'col-picker-item';
        item.innerHTML = `<input type="checkbox" ${visible ? 'checked' : ''} data-col="${col.key}" /> ${col.label}`;
        item.querySelector('input').addEventListener('change', e => {
            setColumnVisible(col.key, e.target.checked);
        });
        menu.appendChild(item);
    });

    applyColumnVisibility();
}

function setColumnVisible(key, visible) {
    state.columnVisible[key] = visible;
    const savedVis = getSetting('column_visibility', {});
    savedVis[key] = visible;
    setSetting('column_visibility', savedVis);
    applyColumnVisibility();
}

function applyColumnVisibility() {
    COLUMNS.forEach(col => {
        const visible = state.columnVisible[col.key];
        document.querySelectorAll(`.col-${col.key}`).forEach(el => {
            el.style.display = visible ? '' : 'none';
        });
    });
}

// ═══════════════════════════════════════════════════════════
//  XML LOADING
// ═══════════════════════════════════════════════════════════

/**
 * Show the save-data modal. Adapts wording if data already exists (update vs. first save).
 */
function showSaveDataModal(filename, xmlText, count) {
    const isUpdate = state.hasSavedData;

    // Adapt modal text based on whether data already exists
    document.getElementById('save-data-modal-title').textContent =
        isUpdate ? '🔄 تحديث البيانات المحفوظة' : '💾 حفظ البيانات للاستخدام المستقبلي';
    document.getElementById('save-data-icon').textContent = isUpdate ? '🔄' : '📂';
    document.getElementById('save-data-title').textContent =
        `تم تحميل ${count.toLocaleString('ar-EG')} سجل من الملف:`;
    document.getElementById('save-data-info').textContent = `📄 ${filename}`;
    document.getElementById('save-data-desc').innerHTML = isUpdate
        ? 'يوجد ملف بيانات محفوظ مسبقاً.<br>هل تريد <strong>استبداله</strong> بهذه البيانات الجديدة؟'
        : 'هل تريد حفظ هذه البيانات بشكل دائم؟<br>سيتم تحميلها تلقائياً في كل مرة تفتح فيها التطبيق.';
    document.getElementById('btn-save-data-yes').textContent =
        isUpdate ? '🔄 نعم، استبدل البيانات' : '✅ نعم، احفظ البيانات';

    // Encode XML as base64 to avoid any JSON/encoding issues with Arabic & special chars
    const b64 = btoa(unescape(encodeURIComponent(xmlText)));
    state._pendingSaveXmlB64   = b64;
    state._pendingSaveFilename = filename;

    openModal('modal-save-data');
}

/**
 * Persist the loaded XML + localEdits to the hidden desktop app folder.
 * Stores base64 XML, localEdits, filename, and a timestamp.
 */
async function saveDataForFuture() {
    closeModal('modal-save-data');
    if (!isDesktop()) return;

    const payload = JSON.stringify({
        xml_b64:    state._pendingSaveXmlB64,
        filename:   state._pendingSaveFilename,
        localEdits: state.localEdits,
        savedAt:    new Date().toISOString(),
    });

    try {
        const res = await window.pywebview.api.save_app_data(payload);
        if (res.ok) {
            state.hasSavedData = true;
            // Update last-loaded badge
            const badge = document.getElementById('last-loaded-badge');
            if (badge) {
                badge.textContent = `🕐 ${state._pendingSaveFilename || ''} • محفوظ الآن`;
                badge.style.display = '';
            }
            // Add to recent files
            addRecentFile(state._pendingSaveFilename, state.personnel.length);
            toast('✅ تم حفظ البيانات — ستُحمَّل تلقائياً عند الفتح القادم', 'success', 5000);
            setStatus('✅ تم حفظ البيانات للاستخدام المستقبلي', 6000);
        } else {
            toast(`⚠️ فشل الحفظ: ${res.error}`, 'warning', 6000);
        }
    } catch (e) {
        toast(`⚠️ فشل الحفظ: ${e.message}`, 'warning', 6000);
        console.error('saveDataForFuture error:', e);
    } finally {
        state._pendingSaveXmlB64   = null;
        state._pendingSaveFilename = null;
    }
}

async function loadXMLFile(file) {
    showLoading(`جاري معالجة ${file.name}…`);
    try {
        const text = await file.text();
        const { personnel, lookups } = parseXML(text, state.localEdits);
        ingestPersonnel(personnel);
        state.lookups   = lookups;
        state.categoryFilter = '';
        const catFilter = document.getElementById('category-filter');
        if (catFilter) catFilter.value = '';

        document.getElementById('header-stats').textContent =
            `✅ تم التحميل: ${personnel.length} موظف`;
        document.title = `Taalim HR Suite — ${file.name}`;

        renderTable();
        renderDashboard(personnel);

        // Update last-loaded badge
        const badge = document.getElementById('last-loaded-badge');
        if (badge) {
            badge.textContent = `🕐 ${file.name}`;
            badge.style.display = '';
        }

        // Show print button only in desktop mode
        const printBtn = document.getElementById('btn-print-doc');
        if (printBtn) printBtn.style.display = isDesktop() ? '' : 'none';

        setStatus(`✅ تم تحميل ${file.name} — ${personnel.length} سجل`, 8000);
        toast(`تم تحميل ${personnel.length} سجل موظف`, 'success');

        // In desktop mode, offer to save this data for automatic future loading
        if (isDesktop()) {
            showSaveDataModal(file.name, text, personnel.length);
        }
    } catch (e) {
        toast(`فشل في معالجة XML: ${e.message}`, 'error', 7000);
        console.error(e);
    } finally {
        hideLoading();
    }
}

// ═══════════════════════════════════════════════════════════
//  TABLE RENDERING & PAGINATION
// ═══════════════════════════════════════════════════════════

function getTotalPages() {
    if (state.pageSize === 0) return 1;
    return Math.max(1, Math.ceil(state.filteredData.length / state.pageSize));
}

function getPageData() {
    if (state.pageSize === 0) return state.filteredData;
    const start = state.currentPage * state.pageSize;
    return state.filteredData.slice(start, start + state.pageSize);
}

function renderTable() {
    const tbody = document.getElementById('table-body');
    const total = state.filteredData.length;
    const pageData = getPageData();

    // Pagination info
    const start = state.pageSize === 0 ? 1 : state.currentPage * state.pageSize + 1;
    const end = state.pageSize === 0 ? total : Math.min(start + state.pageSize - 1, total);

    document.getElementById('pagination-info').textContent =
        total === 0 ? 'No records' : `Showing ${start}–${end} of ${total.toLocaleString()} records`;

    const totalPages = getTotalPages();
    document.getElementById('page-indicator').textContent = `Page ${state.currentPage + 1} of ${totalPages}`;
    document.getElementById('btn-prev-page').disabled = state.currentPage === 0;
    document.getElementById('btn-next-page').disabled = state.currentPage >= totalPages - 1;

    if (total === 0) {
        tbody.innerHTML = `
            <tr id="empty-row"><td colspan="6">
                <div class="empty-state">
                    <div class="empty-state-icon">🔍</div>
                    <div class="empty-state-title">No Results</div>
                    <div class="empty-state-text">No personnel match your search query.</div>
                </div>
            </td></tr>`;
        return;
    }

    const fragment = document.createDocumentFragment();
    pageData.forEach(rec => {
        const tr = document.createElement('tr');
        tr.dataset.ppr = rec.ppr;
        if (state.selectedRecord && String(state.selectedRecord.ppr) === String(rec.ppr)) {
            tr.classList.add('selected');
        }

        const catClass = {
            Teacher: 'badge-teacher',
            Administration: 'badge-administration',
            Support: 'badge-support',
        }[rec.category] || 'badge-other';

        tr.innerHTML = `
            <td class="col-ppr">${esc(rec.ppr)}</td>
            <td class="col-name" style="font-weight:600">${esc(rec.name)}</td>
            <td class="col-cin">${esc(rec.cin)}</td>
            <td class="col-grade" title="${esc(rec.grade)}">${esc(rec.grade)}</td>
            <td class="col-function">${esc(rec.function)}</td>
            <td class="col-discipline">
                <span class="category-badge ${catClass}">${esc(rec.discipline || rec.category)}</span>
            </td>
        `;

        tr.addEventListener('click', () => selectRecord(rec, tr));
        tr.addEventListener('dblclick', () => openPersonnelModal(rec));
        fragment.appendChild(tr);
    });

    tbody.innerHTML = '';
    tbody.appendChild(fragment);
    applyColumnVisibility();
}

function esc(str) {
    if (!str) return '';
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function selectRecord(rec, tr) {
    // Deselect previous
    document.querySelectorAll('#table-body tr.selected').forEach(r => r.classList.remove('selected'));
    if (tr) tr.classList.add('selected');

    state.selectedRecord = rec;
    document.getElementById('btn-view-details').disabled = false;
    document.getElementById('action-bar-info').textContent =
        `👤 Selected: ${rec.name}  (PPR: ${rec.ppr})`;
}

// ── Search / Filter ────────────────────────────────────────

function filterData(query) {
    const q = query.toLowerCase().trim();
    const cat = state.categoryFilter;

    // Search runs against RAW records so a query matches both
    // French and Arabic variants regardless of the active UI language.
    const source = Array.isArray(state._rawPersonnel) && state._rawPersonnel.length
        ? state._rawPersonnel
        : state.personnel;

    const matchedRaw = source.filter(p => {
        const matchesSearch = !q ||
            String(p.ppr).toLowerCase().includes(q) ||
            String(p.name).toLowerCase().includes(q) ||
            String(p.nameAr || '').toLowerCase().includes(q) ||
            String(p.cin).toLowerCase().includes(q);
        const matchesCat = !cat || p.category === cat;
        return matchesSearch && matchesCat;
    });

    state.filteredData = toDisplayedList(matchedRaw);

    state.currentPage = 0;
    if (state.sortCol) sortBy(state.sortCol, false);
    else renderTable();
}

// ── Category Filter ────────────────────────────────────────

function applyCategoryFilter(cat) {
    state.categoryFilter = cat;
    const searchInput = document.getElementById('search-input');
    filterData(searchInput ? searchInput.value : '');
}

// ── Recent Files ───────────────────────────────────────────

const RECENT_FILES_KEY = 'taalimhr_recent_files';
const RECENT_FILES_MAX = 8;

/** Read recent-files list from localStorage. Returns [] on any failure. */
function readRecentFiles() {
    try {
        const raw = localStorage.getItem(RECENT_FILES_KEY);
        if (!raw) return [];
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? parsed : [];
    } catch (_) { return []; }
}

/** Persist the recent-files list. Silently no-ops on storage failure. */
function writeRecentFiles(list) {
    try {
        localStorage.setItem(RECENT_FILES_KEY, JSON.stringify(list));
    } catch (_) { /* quota / privacy mode — ignore */ }
}

/**
 * Record *filename* (with optional count) in recent-files list.
 * Idempotent: re-loading the same file just bumps it to the top.
 */
function addRecentFile(filename, count) {
    if (!filename) return;
    const entry = {
        name: String(filename),
        count: typeof count === 'number' ? count : null,
        ts: Date.now(),
    };
    const list = readRecentFiles().filter(e => e && e.name !== entry.name);
    list.unshift(entry);
    if (list.length > RECENT_FILES_MAX) list.length = RECENT_FILES_MAX;
    writeRecentFiles(list);
}

// ── Table Keyboard Navigation ──────────────────────────────

function setupTableKeyboardNav() {
    document.getElementById('table-scroll').addEventListener('keydown', e => {
        if (!['ArrowDown', 'ArrowUp', 'Enter'].includes(e.key)) return;
        e.preventDefault();

        const rows = [...document.querySelectorAll('#table-body tr[data-ppr]')];
        if (!rows.length) return;

        const selectedIdx = rows.findIndex(r => r.classList.contains('selected'));

        if (e.key === 'Enter' && selectedIdx !== -1) {
            if (state.selectedRecord) openPersonnelModal(state.selectedRecord);
            return;
        }

        let nextIdx = e.key === 'ArrowDown'
            ? Math.min(selectedIdx + 1, rows.length - 1)
            : Math.max(selectedIdx - 1, 0);

        if (selectedIdx === -1) nextIdx = 0;

        const nextRow = rows[nextIdx];
        const ppr = nextRow.dataset.ppr;
        const rec = state.personnel.find(p => String(p.ppr) === String(ppr));
        if (rec) {
            selectRecord(rec, nextRow);
            nextRow.scrollIntoView({ block: 'nearest' });
        }
    });

    // Make table scroll area focusable
    const tableScroll = document.getElementById('table-scroll');
    if (tableScroll && !tableScroll.hasAttribute('tabindex')) {
        tableScroll.setAttribute('tabindex', '0');
    }
}

// ── Print Preview Modal ────────────────────────────────────

let _printBlobUrl = null;

async function openPrintModal() {
    const record = state.selectedRecord;
    if (!record) return;

    // Sync template select from personnel modal into print modal
    const detailSel = document.getElementById('detail-template-select');
    const printSel  = document.getElementById('print-template-select');
    printSel.innerHTML = detailSel.innerHTML;
    printSel.value     = detailSel.value;

    document.getElementById('print-modal-name').textContent = record.name;

    if (_printBlobUrl) { URL.revokeObjectURL(_printBlobUrl); _printBlobUrl = null; }

    openModal('modal-print');
    await _renderPrintPreview();
}

/**
 * Generate the filled .docx, send it to Python for Word→PDF conversion,
 * then display the resulting PDF inside the iframe.
 * Falls back to docx-preview if not running in desktop mode.
 */
async function _renderPrintPreview() {
    const record = state.selectedRecord;
    if (!record) return;

    const sel = document.getElementById('print-template-select');
    const idx = parseInt(sel.value, 10);
    const wrapper = document.getElementById('print-iframe-wrapper');

    if (isNaN(idx) || !state.templates[idx]) {
        wrapper.innerHTML = `<div class="empty-state" style="height:100%">
            <div class="empty-state-icon">📋</div>
            <div class="empty-state-text">اختر قالباً لمعاينة المستند</div>
        </div>`;
        return;
    }

    wrapper.innerHTML = `<div class="empty-state" style="height:100%">
        <div class="loader"></div>
        <div class="loader-text">جاري تحويل المستند إلى PDF…</div>
    </div>`;

    try {
        const tpl  = state.templates[idx];
        // Re-project the record against the active UI language so the DOCX
        // always reflects the currently displayed values, even if the
        // user toggled FR/AR after selecting this row.
        const record = toDisplayedRecord(state.selectedRecord);
        const blob = await fillTemplate(tpl.arrayBuffer.slice(0), record);


        if (isDesktop()) {
            // ── Desktop path: Python converts docx → PDF via Word COM ──
            const docxB64 = _bufToB64(await blob.arrayBuffer());
            const res = await window.pywebview.api.docx_to_pdf(docxB64);

            if (!res.ok) {
                // Show a clear error with install instructions if docx2pdf is missing
            wrapper.innerHTML = `<div class="empty-state" style="height:100%;padding:30px">
                    <div class="empty-state-icon">⚠️</div>
                    <div class="empty-state-title" style="font-size:15px">فشل التحويل</div>
                    <div class="empty-state-text" style="white-space:pre-line;text-align:right;direction:rtl">${esc(res.error)}</div>
                </div>`;
            toast('فشل تحويل المستند', 'error', 6000);
            return;
            }


            // Convert base64 PDF → Blob URL and embed it inside an iframe
            // (not <embed>) so the WebView2 native PDF toolbar
            //   (+1 sur 1, page nav, zoom, search, save, settings)
            // does not appear around the document. The PDF URL also
            // gets the standard `#toolbar=0&navpanes=0` fragment so any
            // remaining PDF viewer chrome is suppressed.
            const pdfBytes = _b64ToBuf(res.pdf_b64);
            const pdfBlob  = new Blob([pdfBytes], { type: 'application/pdf' });

            if (_printBlobUrl) URL.revokeObjectURL(_printBlobUrl);
            _printBlobUrl = URL.createObjectURL(pdfBlob) + '#toolbar=0&navpanes=0&scrollbar=1&searchbar=0&statusbar=0&view=FitH';

            wrapper.innerHTML = `
                <iframe
                    id="print-iframe"
                    src="${_printBlobUrl}"
                    title="معاينة PDF"
                    style="width:100%;height:100%;min-height:600px;border:none;border-radius:2px;background:#525659"
                ></iframe>`;

            toast(`✅ ${tpl.name} — ${record.name} (PDF جاهز)`, 'success', 4000);

        } else {
            // ── Browser fallback: use docx-preview (no Python available) ──
            await _renderDocxPreviewFallback(blob, tpl, record, wrapper);
        }

    } catch (e) {
        wrapper.innerHTML = `<div class="empty-state" style="height:100%">
            <div class="empty-state-icon">❌</div>
            <div class="empty-state-text">${esc(e.message)}</div>
        </div>`;
        toast(`خطأ: ${e.message}`, 'error', 6000);
        console.error(e);
    }
}

/**
 * Fallback renderer using docx-preview (browser mode only).
 * Quality is lower than the PDF path but works without Python.
 */
async function _renderDocxPreviewFallback(blob, tpl, record, wrapper) {
    const renderer = window.docx || window.docxPreview;
    if (!renderer || typeof renderer.renderAsync !== 'function') {
        wrapper.innerHTML = `<div class="empty-state" style="height:100%">
            <div class="empty-state-icon">❌</div>
            <div class="empty-state-text">مكتبة docx-preview غير محملة</div>
        </div>`;
        toast('مكتبة المعاينة غير متاحة', 'warning', 4000);
        return;
    }

    const orientation = document.querySelector('input[name="print-orientation"]:checked')?.value || 'portrait';
    const paperSize   = document.getElementById('print-paper-size').value;
    const margins     = { normal: '2.5cm', narrow: '1.27cm', wide: '5cm', none: '0' }
                        [document.getElementById('print-margins').value] || '2.5cm';

    const tempDiv = document.createElement('div');
    tempDiv.style.cssText = 'position:absolute;left:-9999px;top:-9999px;width:794px';
    document.body.appendChild(tempDiv);

    await renderer.renderAsync(blob, tempDiv, null, {
        inWrapper: false, ignoreWidth: true, ignoreHeight: true,
        ignoreFonts: false, useBase64URL: true,
        renderHeaders: true, renderFooters: true, experimental: true,
    });

    const renderedHTML = tempDiv.innerHTML;
    document.body.removeChild(tempDiv);

    const docxStyles = [...document.querySelectorAll('style[id^="docx"]')]
        .map(s => s.outerHTML).join('\n');

    const paperDims = {
        A4: { w: '21cm', h: '29.7cm' }, A3: { w: '29.7cm', h: '42cm' },
        Letter: { w: '21.59cm', h: '27.94cm' }, Legal: { w: '21.59cm', h: '35.56cm' },
    }[paperSize] || { w: '21cm', h: '29.7cm' };

    const pageW = orientation === 'portrait' ? paperDims.w : paperDims.h;
    const pageH = orientation === 'portrait' ? paperDims.h : paperDims.w;

    const iframeHTML = `<!DOCTYPE html><html dir="rtl" lang="ar"><head><meta charset="UTF-8"/>
<style>
  * { box-sizing:border-box; margin:0; padding:0; }
  body { background:#fff; font-family:Arial,sans-serif; padding:${margins}; width:${pageW}; min-height:${pageH}; }
  @media print { @page { size:${paperSize} ${orientation}; margin:${margins}; } body { padding:0; width:auto; } }
</style>${docxStyles}</head><body>${renderedHTML}</body></html>`;

    const iframeBlob = new Blob([iframeHTML], { type: 'text/html;charset=utf-8' });
    if (_printBlobUrl) URL.revokeObjectURL(_printBlobUrl);
    _printBlobUrl = URL.createObjectURL(iframeBlob);

    wrapper.innerHTML = `<iframe id="print-iframe" src="${_printBlobUrl}" title="معاينة الطباعة"
        style="width:100%;max-width:794px;min-height:500px;border:none;
               box-shadow:0 4px 24px rgba(0,0,0,.55);background:#fff;border-radius:2px"></iframe>`;

    const iframe = document.getElementById('print-iframe');
    iframe.onload = () => {
        try {
            const h = iframe.contentDocument?.body?.scrollHeight;
            if (h && h > 200) iframe.style.height = (h + 40) + 'px';
        } catch (_) {}
    };

    toast(`📄 ${tpl.name} — ${record.name} (معاينة تقريبية)`, 'info', 4000);
}

function doPrint() {
    // The user-visible preview iframe (already in the modal) is what
    // WebView2 is rendering the PDF in. Its contentWindow is same-origin
    // (the blob URL was created by this same document), so we can focus
    // it and call print() on it directly. This is what surfaces the
    // browser's native Ctrl+P / Save-as-PDF dialog on the current window
    // — no new tab, no "Obtenir une application" prompt from WebView2.
    const iframe = document.getElementById('print-iframe');
    if (!iframe) { toast('لا توجد معاينة — اختر قالباً أولاً', 'warning'); return; }
    if (!_printBlobUrl) { toast('لا توجد معاينة جاهزة للطباعة', 'warning'); return; }

    const copies = parseInt(document.getElementById('print-copies')?.value, 10) || 1;
    try {
        const win = iframe.contentWindow;
        if (!win) {
            // contentWindow is null until the iframe finishes loading its
            // blob. Show a hint rather than "can't access" which misleads.
            toast('انتظر لحظة حتى يكتمل تحميل المعاينة', 'warning', 4000);
            iframe.addEventListener('load', () => doPrint(), { once: true });
            return;
        }
        win.focus();
        for (let i = 0; i < copies; i++) win.print();
    } catch (e) {
        toast('تعذر تشغيل طباعة المستعرض — حاول مرة أخرى', 'error', 6000);
        console.error(e);
    }
}

async function doPrintAndSave() {
    await generateDocument();
    doPrint();
}

// ── Sort ───────────────────────────────────────────────────

function sortBy(col, toggle = true) {
    if (toggle) {
        if (state.sortCol === col) {
            state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
        } else {
            state.sortCol = col;
            state.sortDir = 'asc';
        }
    }

    state.filteredData.sort((a, b) => {
        const av = String(a[col] || '').toLowerCase();
        const bv = String(b[col] || '').toLowerCase();
        const locale = state.uiLang === 'ar' ? 'ar' : 'fr';
        const cmp = av.localeCompare(bv, locale, { numeric: true });
        return state.sortDir === 'asc' ? cmp : -cmp;
    });

    document.querySelectorAll('#table-head-row th').forEach(th => {
        th.classList.remove('sorted-asc', 'sorted-desc');
        if (th.dataset.col === state.sortCol) {
            th.classList.add(state.sortDir === 'asc' ? 'sorted-asc' : 'sorted-desc');
        }
    });

    renderTable();
}

// ── Pagination controls ────────────────────────────────────

function prevPage() {
    if (state.currentPage > 0) { state.currentPage--; renderTable(); }
}

function nextPage() {
    if (state.currentPage < getTotalPages() - 1) { state.currentPage++; renderTable(); }
}

function changePageSize(val) {
    state.pageSize = val === '0' || val === 'All' ? 0 : parseInt(val, 10);
    state.currentPage = 0;
    setSetting('page_size', state.pageSize);
    renderTable();
}

// ═══════════════════════════════════════════════════════════
//  PERSONNEL DETAIL MODAL
// ═══════════════════════════════════════════════════════════

function openPersonnelModal(record) {
    if (!record) return;
    state.selectedRecord = record;

    document.getElementById('modal-personnel-title').textContent = `👤 ${record.name}`;
    document.getElementById('modal-personnel-ppr').textContent = `PPR: ${record.ppr}`;

    buildPersonnelModalBody(record);
    populateDetailTemplateSelect();

    openModal('modal-personnel');
}

const DETAIL_GROUPS = [
    {
        title: '🪪 الهوية', fields: [
            { label: 'الاسم الكامل', key: 'name' },
            { label: 'PPR',          key: 'ppr'  },
            { label: 'CIN',          key: 'cin'  },
            { label: 'الجنس',        key: 'gender' },
            { label: 'تاريخ الازدياد', key: 'birth' },
        ]
    },
    {
        title: '📞 جهة الاتصال', fields: [
            { label: 'العنوان',           key: 'address' },
            { label: 'المدينة',           key: 'city'    },
            { label: 'البريد الإلكتروني', key: 'email'   },
            { label: 'الهاتف',            key: 'phone'   },
        ]
    },
    {
        title: '💼 المسار المهني', fields: [
            { label: 'الإطار',        key: 'grade'        },
            { label: 'المهمة',        key: 'function'     },
            { label: 'الوضعية',       key: 'position'     },
            { label: 'التخصص',        key: 'discipline'   },
            { label: 'تاريخ التوظيف', key: 'recruit_date' },
            { label: 'الفئة',         key: 'category'     },
        ]
    },
];

function buildPersonnelModalBody(record) {
    const body = document.getElementById('modal-personnel-body');
    body.innerHTML = '';

    DETAIL_GROUPS.forEach(group => {
        const titleEl = document.createElement('div');
        titleEl.className = 'details-section-title';
        titleEl.textContent = group.title;
        body.appendChild(titleEl);

        group.fields.forEach(field => {
            const row = document.createElement('div');
            row.className = 'details-row';

            const label = document.createElement('div');
            label.className = 'details-label';
            label.textContent = field.label;

            const valueEl = document.createElement('div');
            valueEl.className = 'details-value';
            valueEl.textContent = record[field.key] || '—';

            row.appendChild(label);
            row.appendChild(valueEl);
            body.appendChild(row);
        });
    });
}

function populateDetailTemplateSelect() {
    const sel = document.getElementById('detail-template-select');
    sel.innerHTML = '';
    if (state.templates.length === 0) {
        const opt = document.createElement('option');
        opt.textContent = '— No templates —';
        sel.appendChild(opt);
        document.getElementById('btn-generate-doc').disabled = true;
        return;
    }
    document.getElementById('btn-generate-doc').disabled = false;
    state.templates.forEach((tpl, i) => {
        const opt = document.createElement('option');
        opt.value = i;
        opt.textContent = tpl.name;
        sel.appendChild(opt);
    });
}

/**
 * Save a generated .docx to disk.
 * Desktop mode: shows a native Save As dialog (user picks the exact location).
 * Browser mode: triggers a browser download to the Downloads folder.
 * @param {Blob} blob  - The .docx blob
 * @param {string} filename - Suggested filename
 * @returns {string|null} - Saved path (desktop) or null (browser)
 */
async function saveDocument(blob, filename) {
    if (isDesktop()) {
        const b64 = _bufToB64(await blob.arrayBuffer());
        const res = await window.pywebview.api.save_file(filename, b64);
        if (res.cancelled) return null;           // user dismissed dialog
        if (!res.ok) throw new Error(res.error);
        return res.path;                           // full path where file was saved
    } else {
        downloadBlob(blob, filename);
        return null;
    }
}

async function generateDocument() {
    const record = state.selectedRecord;
    if (!record) return;

    const sel = document.getElementById('detail-template-select');
    const idx = parseInt(sel.value, 10);
    if (isNaN(idx) || !state.templates[idx]) {
        toast('No template selected', 'warning');
        return;
    }

    const tpl = state.templates[idx];
    const tplName = tpl.name.replace('.docx', '');
    showLoading('جاري إنشاء المستند…');
    try {
        // Force a fresh projection against the current UI language so the
        // DOCX matches what the user sees in the table / modal.
        const record = toDisplayedRecord(state.selectedRecord);
        const blob = await fillTemplate(tpl.arrayBuffer.slice(0), record);
        const filename = `${tplName}_${record.ppr}.docx`;
        const savedPath = await saveDocument(blob, filename);
        const location = savedPath ? `→ ${savedPath}` : '';
        toast(`✅ Generated: ${filename}`, 'success');
        setStatus(`✅ Document saved: ${filename} ${location}`, 8000);
    } catch (e) {
        toast(`فشل الإنشاء: ${e.message}`, 'error', 7000);
        console.error(e);
    } finally {
        hideLoading();
    }
}

// ═══════════════════════════════════════════════════════════
//  TEMPLATES
// ═══════════════════════════════════════════════════════════

// Read stored templates from localStorage (metadata only, buffers re-uploaded each session)
function loadTemplatesFromStorage() {
    try {
        const raw = localStorage.getItem('taalimhr_templates_meta');
        if (raw) {
            // We can only store names; actual buffers must be re-uploaded
            const names = JSON.parse(raw);
            // state.templates will be populated when user uploads
            return names;
        }
    } catch (_) { }
    return [];
}

function saveTemplatesMeta() {
    try {
        localStorage.setItem('taalimhr_templates_meta',
            JSON.stringify(state.templates.map(t => t.name)));
    } catch (_) { }
}

function refreshTemplateList() {
    const list = document.getElementById('tpl-list');
    list.innerHTML = '';

    if (state.templates.length === 0) {
        list.innerHTML = `<div class="empty-state" style="height:120px"><div class="empty-state-text">No templates yet. Import a .docx file.</div></div>`;
        return;
    }

    state.templates.forEach((tpl, i) => {
        const item = document.createElement('div');
        item.className = 'tpl-item';
        item.dataset.idx = i;
        item.innerHTML = `<span class="tpl-item-icon">📄</span><span>${tpl.name}</span>`;
        item.addEventListener('click', () => {
            document.querySelectorAll('.tpl-item').forEach(el => el.classList.remove('active'));
            item.classList.add('active');
            showTemplatePreview(i);
        });
        list.appendChild(item);
    });

    // Also refresh template selects
    populateDetailTemplateSelect();
    populateBatchTemplateSelect();
}

function showTemplatePreview(idx) {
    const tpl = state.templates[idx];
    document.getElementById('tpl-info-name').textContent = `📄 ${tpl.name}`;
    document.getElementById('tpl-info-meta').textContent =
        `Size: ${(tpl.arrayBuffer.byteLength / 1024).toFixed(1)} KB`;

    const textLines = extractDocxText(tpl.arrayBuffer.slice(0));
    const placeholders = findPlaceholders(textLines);

    // Placeholders
    const phList = document.getElementById('tpl-placeholders');
    phList.innerHTML = '';
    if (placeholders.size === 0) {
        phList.innerHTML = '<span class="text-dim text-sm" style="padding:6px;display:block">⚠️ No placeholders found</span>';
    } else {
        [...placeholders].sort().forEach(ph => {
            const item = document.createElement('div');
            item.className = 'placeholder-item';
            item.textContent = `✅ ${ph}`;
            phList.appendChild(item);
        });
    }

    // Text preview
    document.getElementById('tpl-text-preview').textContent = textLines.join('\n');
}

async function importTemplate(file) {
    const buffer = await file.arrayBuffer();
    const name = file.name;

    // Check duplicate
    const existing = state.templates.findIndex(t => t.name === name);
    if (existing !== -1) {
        const answer = await showConfirm({
            title: 'Overwrite Template?',
            message: `Template <strong>${name}</strong> already exists. Overwrite?`,
            buttons: [
                { label: 'Cancel', value: null },
                { label: 'Overwrite', value: 'yes', cls: 'btn-danger' },
            ],
        });
        if (answer !== 'yes') return;
        state.templates[existing] = { name, arrayBuffer: buffer };
    } else {
        state.templates.push({ name, arrayBuffer: buffer });
    }

    await storageSaveTemplate(name, buffer);
    saveTemplatesMeta();
    refreshTemplateList();
    toast(`تم استيراد القالب: ${name}`, 'success');
    setStatus(`✅ Imported template: ${name}`, 5000);
}

async function renameTemplate() {
    const active = document.querySelector('.tpl-item.active');
    if (!active) { toast('Select a template first', 'warning'); return; }
    const idx = parseInt(active.dataset.idx, 10);
    const tpl = state.templates[idx];
    const oldName = tpl.name.replace('.docx', '');

    const newName = await showConfirm({
        title: '✏️ Rename Template',
        message: 'Enter a new name (without .docx):',
        inputPlaceholder: oldName,
        buttons: [
            { label: 'Cancel', value: null },
            { label: 'Rename', value: '__input__', cls: 'btn-primary' },
        ],
    });

    if (!newName) return;

    const fullName = newName.endsWith('.docx') ? newName : `${newName}.docx`;
    if (state.templates.some((t, i) => i !== idx && t.name === fullName)) {
        toast('يوجد قالب بهذا الاسم مسبقاً', 'error');
        return;
    }

    const _oldName = tpl.name;
    state.templates[idx].name = fullName;
    await storageRenameTemplate(_oldName, fullName);
    saveTemplatesMeta();
    refreshTemplateList();
    toast(`تمت إعادة التسمية إلى: ${fullName}`, 'success');
}

async function deleteTemplate() {
    const active = document.querySelector('.tpl-item.active');
    if (!active) { toast('Select a template first', 'warning'); return; }
    const idx = parseInt(active.dataset.idx, 10);
    const tpl = state.templates[idx];

    const answer = await showConfirm({
        title: '🗑️ Delete Template',
        message: `Delete <strong>${tpl.name}</strong>? This cannot be undone.`,
        headerColor: 'linear-gradient(135deg,var(--danger),#ff867c)',
        buttons: [
            { label: 'Cancel', value: null },
            { label: 'Delete', value: 'yes', cls: 'btn-danger' },
        ],
    });

    if (answer !== 'yes') return;
    await storageDeleteTemplate(tpl.name);
    state.templates.splice(idx, 1);
    saveTemplatesMeta();
    refreshTemplateList();
    document.getElementById('tpl-info-name').textContent = 'No template selected';
    document.getElementById('tpl-info-meta').textContent = '';
    document.getElementById('tpl-placeholders').innerHTML = '';
    document.getElementById('tpl-text-preview').textContent = '';
    toast(`تم الحذف: ${tpl.name}`, 'success');
}

// ═══════════════════════════════════════════════════════════
//  BATCH GENERATE
// ═══════════════════════════════════════════════════════════

function populateBatchTemplateSelect() {
    const sel = document.getElementById('batch-template-select');
    sel.innerHTML = '';
    if (state.templates.length === 0) {
        const opt = document.createElement('option');
        opt.textContent = '— Upload a template below —';
        sel.appendChild(opt);
    } else {
        state.templates.forEach((tpl, i) => {
            const opt = document.createElement('option');
            opt.value = i;
            opt.textContent = tpl.name;
            sel.appendChild(opt);
        });
    }
    document.getElementById('batch-count').textContent = state.personnel.length;
}

function openBatchModal() {
    if (!state.personnel.length) {
        toast('Load an XML file first', 'warning'); return;
    }
    populateBatchTemplateSelect();
    document.getElementById('batch-progress-area').style.display = 'none';
    document.getElementById('btn-batch-start').disabled = false;
    document.getElementById('btn-batch-cancel').textContent = 'Cancel';
    document.getElementById('btn-batch-cancel').dataset.close = 'modal-batch';
    state.batch.cancelled = false;
    openModal('modal-batch');
}

async function startBatchGenerate() {
    let buffer, tplName;

    const sel = document.getElementById('batch-template-select');
    const idx = parseInt(sel.value, 10);

    if (state.batch.templateBuffer) {
        buffer = state.batch.templateBuffer;
        tplName = state.batch.templateName;
    } else if (!isNaN(idx) && state.templates[idx]) {
        buffer = state.templates[idx].arrayBuffer.slice(0);
        tplName = state.templates[idx].name.replace('.docx', '');
    } else {
        toast('Please select or upload a template', 'warning');
        return;
    }

    if (!state.personnel.length) {
        toast('No personnel data loaded', 'warning');
        return;
    }

    // Show progress
    const progressArea = document.getElementById('batch-progress-area');
    progressArea.style.display = '';
    const fill = document.getElementById('batch-progress-fill');
    const label = document.getElementById('batch-progress-label');
    const startBtn = document.getElementById('btn-batch-start');
    startBtn.disabled = true;
    state.batch.cancelled = false;

    // Change cancel to actually cancel
    const cancelBtn = document.getElementById('btn-batch-cancel');
    cancelBtn.removeAttribute('data-close');
    cancelBtn.textContent = '⏹ Stop';
    cancelBtn.onclick = () => { state.batch.cancelled = true; };

    try {
        const { count, errors } = await batchGenerate(
            buffer,
            // Re-project the active list against the current UI language so
            // every batch doc matches the displayed values.
            state.personnel.length && state.personnel[0] && ('gradeAr' in state.personnel[0] || state.personnel[0].grade !== undefined)
                ? state.personnel.map(toDisplayedRecord)
                : state.personnel,
            tplName,
            (current, total, name) => {
                const pct = Math.round((current / total) * 100);
                fill.style.width = `${pct}%`;
                label.textContent = `Generating: ${name} (${current + 1}/${total})`;
            },
            () => state.batch.cancelled
        );

        fill.style.width = '100%';
        label.textContent = `✅ Done — ${count} documents generated`;

        let msg = `✅ Generated ${count} of ${state.personnel.length} documents.`;
        if (errors.length) {
            msg += `\n\n⚠️ ${errors.length} failed:\n${errors.slice(0, 8).join('\n')}`;
            if (errors.length > 8) msg += `\n...and ${errors.length - 8} more`;
        }

        toast(msg.split('\n')[0], count === state.personnel.length ? 'success' : 'warning');
        setStatus(`✅ Batch: ${count} docs generated`, 5000);

    } catch (e) {
        toast(`خطأ في الإنشاء الجماعي: ${e.message}`, 'error', 7000);
        console.error(e);
    } finally {
        startBtn.disabled = false;
        cancelBtn.textContent = 'Close';
        cancelBtn.dataset.close = 'modal-batch';
    }
}

// ═══════════════════════════════════════════════════════════
//  EXPORT TO EXCEL
// ═══════════════════════════════════════════════════════════

const EXPORT_FIELDS_FR = [
    { key: 'ppr', label: 'PPR', default: true },
    { key: 'name', label: 'Nom et Prénom', default: true },
    { key: 'cin', label: 'CIN', default: true },
    { key: 'gender', label: 'Genre', default: true },
    { key: 'birth', label: 'Date de Naissance', default: false },
    { key: 'address', label: 'Adresse', default: false },
    { key: 'city', label: 'Ville', default: false },
    { key: 'email', label: 'Email', default: true },
    { key: 'phone', label: 'Téléphone', default: true },
    { key: 'grade', label: 'Grade', default: true },
    { key: 'function', label: 'Fonction', default: true },
    { key: 'discipline', label: 'Discipline', default: true },
    { key: 'position', label: 'Position', default: false },
    { key: 'recruit_date', label: 'Date de Recrutement', default: true },
    { key: 'category', label: 'Catégorie', default: false },
];

const EXPORT_FIELDS_AR = [
    { key: 'ppr', label: 'رقم التأجير', default: true },
    { key: 'name', label: 'الاسم الكامل', default: true },
    { key: 'cin', label: 'ر.ب.و', default: true },
    { key: 'gender', label: 'الجنس', default: true },
    { key: 'birth', label: 'تاريخ الازدياد', default: false },
    { key: 'address', label: 'العنوان', default: false },
    { key: 'city', label: 'المدينة', default: false },
    { key: 'email', label: 'البريد الالكتروني', default: true },
    { key: 'phone', label: 'الهاتف', default: true },
    { key: 'grade', label: 'الإطار', default: true },
    { key: 'function', label: 'المهمة', default: true },
    { key: 'discipline', label: 'التخصص', default: true },
    { key: 'position', label: 'الوضعية', default: false },
    { key: 'recruit_date', label: 'تاريخ التوظيف', default: true },
    { key: 'category', label: 'السلك / الفئة', default: false },
];

function getExportFields() {
    const lang = document.querySelector('input[name="export-lang"]:checked')?.value || 'ar';
    return lang === 'ar' ? EXPORT_FIELDS_AR : EXPORT_FIELDS_FR;
}

function buildExportColGrid() {
    const grid = document.getElementById('export-col-grid');
    grid.innerHTML = '';
    getExportFields().forEach(field => {
        const label = document.createElement('label');
        label.className = 'check-item';
        label.innerHTML = `<input type="checkbox" data-export-col="${field.key}" ${field.default ? 'checked' : ''} /> ${field.label}`;
        grid.appendChild(label);
    });
}

function getExportData() {
    const mode = document.querySelector('input[name="export-mode"]:checked')?.value || 'teacher';
    if (mode === 'teacher') return state.personnel.filter(p => p.category === 'Teacher');
    if (mode === 'admin') return state.personnel.filter(p => p.category === 'Administration');
    return [...state.personnel];
}

function getExportDataFiltered() {
    let data = getExportData();
    const mode = document.querySelector('input[name="export-mode"]:checked')?.value || 'teacher';
    if (mode === 'manual') {
        const q = state.export.searchText.toLowerCase();
        if (q) data = data.filter(p => {
            const arName = rawByPprExportNameAr(p.ppr);
            return (
                String(p.ppr).toLowerCase().includes(q) ||
                String(p.name).toLowerCase().includes(q) ||
                (arName && String(arName).toLowerCase().includes(q)) ||
                String(p.cin).toLowerCase().includes(q)
            );
        });
    }
    return data;
}

// Helper: look up a raw record's Arabic name for search filtering.
// Returns '' when no raw record is available.
function rawByPprExportNameAr(ppr) {
    if (!Array.isArray(state._rawPersonnel)) return '';
    const r = state._rawPersonnel.find(x => String(x.ppr) === String(ppr));
    return r ? (r.nameAr || '') : '';
}

function renderExportPreview() {
    const mode = document.querySelector('input[name="export-mode"]:checked')?.value || 'teacher';
    const isManual = mode === 'manual';
    const data = getExportDataFiltered();

    document.getElementById('export-record-count').textContent = `📄 ${data.length} سجل`;
    document.getElementById('export-count-label').textContent = `📄 سيتم تصدير ${data.length} موظف`;

    const checkCol = document.getElementById('export-check-col');
    const manualCtrl = document.getElementById('export-manual-controls');
    const manualBtns = document.getElementById('export-manual-btns');

    checkCol.style.display = isManual ? '' : 'none';
    manualCtrl.style.display = isManual ? 'flex' : 'none';
    manualBtns.style.display = isManual ? 'flex' : 'none';

    const tbody = document.getElementById('export-preview-body');
    tbody.innerHTML = '';
    data.forEach(rec => {
        const tr = document.createElement('tr');
        const catColor = { 'Teacher': 'var(--success)', 'Administration': 'var(--accent-soft)' }[rec.category] || 'var(--text-dim)';

        const checkCell = isManual
            ? `<td style="display:${isManual ? '' : 'none'}"><input type="checkbox" class="export-row-check" data-ppr="${rec.ppr}" checked style="accent-color:var(--accent)"/></td>`
            : '<td style="display:none"></td>';

        const catDisplay = { 'Teacher': 'أستاذ', 'Administration': 'إدارة' }[rec.category] || 'أخرى';
        tr.innerHTML = `
            ${checkCell}
            <td>${esc(rec.ppr)}</td>
            <td style="font-weight:600">${esc(rec.name)}</td>
            <td style="color:${catColor};font-size:11px;font-weight:600">${esc(catDisplay)}</td>
        `;
        tbody.appendChild(tr);
    });
}

function openExportModal() {
    if (!state.personnel.length) {
        toast('Load an XML file first', 'warning'); return;
    }
    buildExportColGrid();
    renderExportPreview();
    openModal('modal-export');
}

function doExport() {
    const mode = document.querySelector('input[name="export-mode"]:checked')?.value || 'teacher';
    let data;

    if (mode === 'manual') {
        // Collect only checked rows
        const checkedPPRs = new Set();
        document.querySelectorAll('.export-row-check:checked').forEach(cb => {
            checkedPPRs.add(String(cb.dataset.ppr));
        });
        // Pull from raw list so we can re-project to the user-chosen
        // export language independently of the active UI language.
        const src = Array.isArray(state._rawPersonnel) && state._rawPersonnel.length
            ? state._rawPersonnel
            : state.personnel;
        data = src.filter(p => checkedPPRs.has(String(p.ppr)));
    } else {
        data = getExportData();
    }

    // Get selected columns
    const selectedCols = [];
    const fieldsMap = getExportFields();
    document.querySelectorAll('[data-export-col]').forEach(cb => {
        if (cb.checked) {
            const field = fieldsMap.find(f => f.key === cb.dataset.exportCol);
            if (field) selectedCols.push(field);
        }
    });

    if (!selectedCols.length) { toast('Select at least one column', 'warning'); return; }
    if (!data.length) { toast('No personnel match the selected filter', 'warning'); return; }

    try {
        const lang = document.querySelector('input[name="export-lang"]:checked')?.value || 'ar';
        const isAr = lang === 'ar';
        // Re-project bilingual fields to the export language.
        // getExportData() already gives us projected records, so the
        // fallback is to read state._rawPersonnel when needed.
        const rawByPpr = new Map();
        if (Array.isArray(state._rawPersonnel)) {
            state._rawPersonnel.forEach(r => rawByPpr.set(String(r.ppr), r));
        }
        const trCategory = { 'Teacher': 'أستاذ', 'Administration': 'إدارة' };

        // Beautiful Styling using xlsx-js-style
        const headerStyle = {
            fill: { fgColor: { rgb: "FF0f172a" } }, // Theme 3 Navy
            font: { color: { rgb: "FFFFFFFF" }, bold: true },
            alignment: { horizontal: "center", vertical: "center" },
            border: {
                top: { style: "thin", color: { auto: 1 } },
                bottom: { style: "thin", color: { auto: 1 } },
                left: { style: "thin", color: { auto: 1 } },
                right: { style: "thin", color: { auto: 1 } }
            }
        };
        const dataStyleLight = {
            fill: { fgColor: { rgb: "FFFFFFFF" } },
            border: { top: { style: "thin", color: { rgb: "FFCBD5E1" } }, bottom: { style: "thin", color: { rgb: "FFCBD5E1" } }, left: { style: "thin", color: { rgb: "FFCBD5E1" } }, right: { style: "thin", color: { rgb: "FFCBD5E1" } } },
            alignment: { vertical: "center" }
        };
        const dataStyleDark = {
            fill: { fgColor: { rgb: "FFF8FAFC" } },
            border: { top: { style: "thin", color: { rgb: "FFCBD5E1" } }, bottom: { style: "thin", color: { rgb: "FFCBD5E1" } }, left: { style: "thin", color: { rgb: "FFCBD5E1" } }, right: { style: "thin", color: { rgb: "FFCBD5E1" } } },
            alignment: { vertical: "center" }
        };

        const wsData = [];

        // Header
        wsData.push(selectedCols.map(f => {
            return { v: f.label, t: 's', s: headerStyle };
        }));

        // Data
        data.forEach((rec, rowIndex) => {
            const rowStyle = rowIndex % 2 === 0 ? dataStyleLight : dataStyleDark;
            wsData.push(selectedCols.map(f => {
                // Resolve value: prefer the export-language variant for
                // translatable fields, falling back to the FR value.
                let val;
                if (TRANSLATABLE_KEYS.has(f.key) && isAr) {
                    const raw = rawByPpr.get(String(rec.ppr)) || rec;
                    const ar  = raw[f.key + 'Ar'];
                    val = ar || rec[f.key] || '';
                } else {
                    val = rec[f.key] || '';
                }
                if (isAr && f.key === 'category' && trCategory[val]) val = trCategory[val];
                return { v: val, t: typeof val === 'number' ? 'n' : 's', s: rowStyle };
            }));
        });

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(wsData);

        // Column Widths
        const colWidths = selectedCols.map(f => ({
            wch: Math.max(
                f.label.length + 8,
                Math.min(45, Math.max(...data.slice(0, 50).map(r => (r[f.key] || '').length)) + 4)
            ),
        }));
        ws['!cols'] = colWidths;
        ws['!autofilter'] = { ref: `A1:${XLSX.utils.encode_col(selectedCols.length - 1)}${data.length + 1}` };

        // Set RTL support
        if (!wb.Workbook) wb.Workbook = {};
        if (!wb.Workbook.Views) wb.Workbook.Views = [{}];
        wb.Workbook.Views[0].RTL = isAr;

        XLSX.utils.book_append_sheet(wb, ws, 'Personnel Export');

        const filename = mode === 'teacher' ? 'Teachers_Export.xlsx'
            : mode === 'admin' ? 'Administration_Export.xlsx'
                : 'Personnel_Export.xlsx';

        if (window.pywebview && window.pywebview.api) {
            const b64 = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
            window.pywebview.api.save_file(filename, b64).then(res => {
                if (res.ok) {
                    toast(`تم التصدير بنجاح: ${res.path}`, 'success');
                } else if (res.cancelled) {
                    toast('تم إلغاء التصدير', 'info');
                } else {
                    toast(`فشل التصدير: ${res.error}`, 'error', 7000);
                }
            }).catch(e => {
                toast(`فشل التصدير: ${e.message}`, 'error', 7000);
            });
        } else {
            // Fallback for browser
            XLSX.writeFile(wb, filename);
            toast(`تم التصدير: ${filename}`, 'success');
        }

        closeModal('modal-export');
        toast(`تم تصدير ${data.length} سجلات (${selectedCols.length} عمود)`, 'success');
        setStatus(`✅ Exported ${data.length} records to ${filename}`, 5000);
    } catch (e) {
        toast(`فشل التصدير: ${e.message}`, 'error', 7000);
        console.error(e);
    }
}

// ═══════════════════════════════════════════════════════════
//  TEMPLATE CREATOR — Dual-View Layout with Custom Drag-to-Paint Highlighter
// ═══════════════════════════════════════════════════════════════════════════════
// ARCHITECTURE:
//   LEFT PANEL  (40%): PDF.js canvas-only rendering with pointer-events:none
//                     → 100% visual accuracy, no text layer interference
//   RIGHT PANEL (60%): HTML text wrapped in <span> tags for word-by-word selection
//                     → Interactive workspace with custom drag-to-paint highlighter
//
// CUSTOM DRAG-TO-PAINT HIGHLIGHTER:
//   - Bypasses native browser text selection entirely
//   - user-select: none on interactive workspace
//   - mousedown/mouseover/mouseup handlers for paint-like selection
//   - Visual feedback: orange dashed border during selection
//   - Assigned text: colored background matching placeholder color
// ═══════════════════════════════════════════════════════════════════════════════

const PLACEHOLDERS = [
    { tag: '{{NAME}}',         label: '👤 الاسم الكامل',    color: '#00d2ff' },
    { tag: '{{PPR}}',          label: '🔢 رقم PPR',          color: '#4facfe' },
    { tag: '{{CIN}}',          label: '🪪 رقم CIN',          color: '#7b2ff7' },
    { tag: '{{GRADE}}',        label: '🎓 الإطار',           color: '#00e676' },
    { tag: '{{RECRUIT_DATE}}', label: '📅 تاريخ التوظيف',   color: '#ffab40' },
    { tag: '{{DISCIPLINE}}',   label: '📚 التخصص',           color: '#ff6b6b' },
    { tag: '{{DATE}}',         label: '🗓️ التاريخ الحالي',  color: '#90a4ae' },
];

// Original ArrayBuffer of the imported docx (never modified)
let creatorOriginalBuffer = null;

// Text captured from the user's selection in the preview
let creatorPendingText = '';

// Track words that have been assigned to variables (for change highlighting)
// Key: word text, Value: { tag, color }
let _creatorAssignedWordsMap = new Map();

function buildCreatorPlaceholderButtons() {
    const container = document.getElementById('ph-buttons');
    container.innerHTML = '';
    PLACEHOLDERS.forEach(({ tag, label, color }) => {
        const btn = document.createElement('button');
        btn.className = 'ph-btn';
        btn.id = `ph-btn-${tag.replace(/[{}]/g, '')}`;
        btn.style.borderColor = color;
        btn.innerHTML = `${label} <span class="ph-check">✅</span>`;
        btn.addEventListener('click', () => creatorAssignPlaceholder(tag, color));
        container.appendChild(btn);
    });
}

async function creatorImportDocument(file) {
    const buffer = await file.arrayBuffer();
    creatorOriginalBuffer = buffer;
    state.creator.sourceName = file.name;
    state.creator.replacements = [];
    creatorPendingText = '';
    _creatorAssignedWordsMap.clear(); // Reset assigned words tracking

    const container = document.getElementById('creator-preview-container');
    const statusEl  = document.getElementById('creator-status');
    const inp       = document.getElementById('creator-text-input');
    const selBar    = document.getElementById('creator-selection-bar');

    if (inp) inp.value = '';
    if (selBar) selBar.style.display = 'none';
    creatorUpdateSummary();
    creatorUpdateButtonStates();

    // Reset dual-view state
    _dualViewState.selectedWords = [];
    _dualViewState.isDragging = false;
    _dualViewState.dragStartWord = null;
    _dualViewState.dragCurrentWord = null;

    container.innerHTML = `<div class="empty-state" style="height:100%">
        <div class="loader"></div>
        <div class="loader-text">جاري تحضير المعاينة الثنائية…</div>
    </div>`;
    statusEl.textContent = 'جاري التحضير…';

    try {
        if (isDesktop()) {
            // Sanitize DOCX on backend: merge adjacent runs, strip metadata
            const docx_b64 = _bufToB64(buffer);
            const cleanRes = await window.pywebview.api.sanitize_and_clean_docx(docx_b64);
            
            if (cleanRes.ok) {
                // Use cleaned DOCX for dual-view rendering
                const cleanBuffer = _b64ToBuf(cleanRes.cleaned_b64);
                await _creatorRenderDualView(cleanBuffer, file.name, container, statusEl);
            } else {
                // Fallback to raw buffer if sanitization fails
                console.warn('Sanitization failed, using raw buffer:', cleanRes.error);
                await _creatorRenderDualView(buffer, file.name, container, statusEl);
            }
        } else {
            await _creatorRenderInteractiveText(buffer, file.name, container, statusEl);
        }
    } catch (e) {
        container.innerHTML = `<div class="empty-state">
            <div class="empty-state-icon">❌</div>
            <div class="empty-state-title">فشل التحميل</div>
            <div class="empty-state-text" style="white-space:pre-line">${esc(e.message)}</div>
        </div>`;
        statusEl.textContent = 'خطأ';
        toast(`فشل في تحميل المستند: ${e.message}`, 'error', 7000);
        console.error(e);
    }
}


/**
 * Dual-View State Management
 */
const _dualViewState = {
    isDragging: false,
    dragStartWord: null,
    dragCurrentWord: null,
    selectedWords: [],
    anchorWord: null,
    anchorOffset: 0,
    lastDirection: 'forward',
};

/**
 * Template Setup Data (stored for when user clicks "Template Setup")
 */
let _creatorSetupData = null;

/**
 * Desktop-only: Render document in single-panel mode.
 * Step 1: Full-width PDF preview
 * Step 2: Toggle button reveals interactive text workspace
 */
async function _creatorRenderDualView(buffer, filename, container, statusEl) {
    if (!isDesktop()) throw new Error('Dual-view render is desktop-only');

    try {
        // Step 1: Convert DOCX to PDF for visual reference
        const docxB64 = _bufToB64(buffer);
        const res = await window.pywebview.api.docx_to_pdf(docxB64);
        if (!res.ok) throw new Error(res.error);
        const pdfBytes = _b64ToBuf(res.pdf_b64);

        // Step 2: Extract text from DOCX for interactive rendering
        const docxText = await _extractTextFromDocx(buffer);
        const textDirection = _detectTextDirection(docxText);

        // Step 3: Build single-panel view with toggle
        container.innerHTML = `
            <div class="creator-single-view" id="creator-single-view">
                <div class="creator-pdf-view" id="creator-pdf-view">
                    <div class="creator-pdf-header">
                        <span class="creator-pdf-title">📄 معاينة المستند</span>
                        <button class="creator-toggle-btn" id="creator-toggle-btn">
                            ⚙️ إعداد القالب
                        </button>
                    </div>
                    <div class="creator-pdf-content" id="creator-pdf-content"></div>
                </div>
                <div class="creator-text-view" id="creator-text-view" style="display:none;">
                    <div class="creator-text-header">
                        <span class="creator-text-title">✏️ تحديد المتغيرات</span>
                        <button class="creator-toggle-btn" id="creator-toggle-back-btn">
                            ← رجوع للمعاينة
                        </button>
                    </div>
                    <div class="creator-text-content" id="creator-text-workspace"></div>
                </div>
            </div>
        `;

        const pdfContent = document.getElementById('creator-pdf-content');
        const textWorkspace = document.getElementById('creator-text-workspace');
        const toggleBtn = document.getElementById('creator-toggle-btn');
        const toggleBackBtn = document.getElementById('creator-toggle-back-btn');

        // Step 4: Render PDF in full-width panel
        await _renderPdfInPanel(pdfBytes, pdfContent);

        // Step 5: Store data for later use when toggling
        _creatorSetupData = {
            docxText,
            textDirection,
            buffer,
            filename
        };

        // Step 6: Setup toggle button handlers
        toggleBtn.addEventListener('click', async () => {
            await _creatorShowTextWorkspace();
        });

        toggleBackBtn.addEventListener('click', () => {
            _creatorShowPdfView();
        });

        statusEl.textContent = `📄 ${filename} (${textDirection === 'rtl' ? 'RTL' : 'LTR'})`;
    } catch (e) {
        console.error('Dual-view render error:', e);
        await _creatorRenderInteractiveText(buffer, filename, container, statusEl);
    }
}

/**
 * Show the interactive text workspace.
 */
async function _creatorShowTextWorkspace() {
    if (!_creatorSetupData) return;

    const { docxText, textDirection, filename } = _creatorSetupData;
    const pdfView = document.getElementById('creator-pdf-view');
    const textView = document.getElementById('creator-text-view');
    const textWorkspace = document.getElementById('creator-text-workspace');

    // Hide PDF, show text workspace
    pdfView.style.display = 'none';
    textView.style.display = 'flex';
    textWorkspace.innerHTML = `
        <div class="empty-state" style="height:100%;color:var(--text-secondary)">
            <div class="loader"></div>
            <div class="loader-text">جاري تحميل مساحة العمل...</div>
        </div>
    `;

    // Render interactive text content
    _renderInteractiveTextContent(textWorkspace, docxText, textDirection);

    // Setup drag-to-paint highlighter
    _setupDragToPaintHighlighter(textWorkspace);

    // Show selection bar
    const selBar = document.getElementById('creator-selection-bar');
    if (selBar) selBar.style.display = 'flex';

    // Update status
    const statusEl = document.getElementById('creator-status');
    if (statusEl) statusEl.textContent = `✏️ ${filename} - حدد المتغيرات المطلوبة`;
}

/**
 * Show the PDF view (go back from text workspace).
 */
function _creatorShowPdfView() {
    const pdfView = document.getElementById('creator-pdf-view');
    const textView = document.getElementById('creator-text-view');
    const selBar = document.getElementById('creator-selection-bar');

    // Hide text, show PDF
    textView.style.display = 'none';
    pdfView.style.display = 'flex';

    // Hide selection bar
    if (selBar) selBar.style.display = 'none';

    // Clear selection
    _clearSelection();

    // Update status
    const statusEl = document.getElementById('creator-status');
    if (statusEl && _creatorSetupData) {
        statusEl.textContent = `📄 ${_creatorSetupData.filename}`;
    }
}

/**
 * Render PDF in the left panel (visual reference only, no interaction).
 */
async function _renderPdfInPanel(pdfBytes, container) {
    const pdfjsLib = window.pdfjsLib;
    if (!pdfjsLib) throw new Error('مكتبة PDF.js غير محملة');

    pdfjsLib.GlobalWorkerOptions.workerSrc =
        'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

    const pdfDoc = await pdfjsLib.getDocument({ data: pdfBytes }).promise;
    const numPages = pdfDoc.numPages;

    container.innerHTML = '';
    container.style.overflow = 'auto';
    container.style.padding = '10px';

    for (let pageNum = 1; pageNum <= numPages; pageNum++) {
        const page = await pdfDoc.getPage(pageNum);
        const scale = 1.2;
        const viewport = page.getViewport({ scale });

        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        canvas.style.display = 'block';
        canvas.style.margin = '0 auto 10px';
        canvas.style.boxShadow = '0 2px 8px rgba(0,0,0,0.15)';
        canvas.style.background = '#fff';
        // CRITICAL: pointer-events:none makes this purely visual
        canvas.style.pointerEvents = 'none';

        const ctx = canvas.getContext('2d');
        await page.render({ canvasContext: ctx, viewport }).promise;

        container.appendChild(canvas);
    }
}

/**
 * Extract text content from DOCX for interactive rendering.
 */
async function _extractTextFromDocx(buffer) {
    try {
        const zip = await JSZip.loadAsync(buffer);
        const docFile = zip.file('word/document.xml');
        if (!docFile) throw new Error('Invalid DOCX: missing word/document.xml');

        const xml = await docFile.async('text');
        const parser = new DOMParser();
        const doc = parser.parseFromString(xml, 'text/xml');

        const paragraphs = [];
        const paraElements = doc.getElementsByTagName('w:p');

        for (const para of paraElements) {
            let text = '';
            const textElements = para.getElementsByTagName('w:t');
            for (const t of textElements) {
                text += t.textContent || '';
            }
            if (text.trim()) {
                paragraphs.push(text);
            }
        }

        return paragraphs;
    } catch (e) {
        console.error('Error extracting text from DOCX:', e);
        return ['[تعذر استخراج النص من المستند]'];
    }
}

/**
 * Detect text direction based on Arabic character presence.
 */
function _detectTextDirection(paragraphs) {
    const arabicPattern = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/;
    for (const para of paragraphs) {
        if (arabicPattern.test(para)) {
            return 'rtl';
        }
    }
    return 'ltr';
}

/**
 * Render interactive text content with word-by-word spans.
 */
function _renderInteractiveTextContent(container, paragraphs, direction) {
    container.innerHTML = '';
    container.dir = direction;
    container.style.userSelect = 'none';
    container.style.webkitUserSelect = 'none';

    // Regex to split text into words, whitespace, and punctuation/symbols
    // This ensures punctuation like colons, commas, etc. are separate words
    const splitRegex = /(\s+|[،,\.:;!?؟()\[\]{}""''«»‹›\/\\…—–\-]+)/;

    paragraphs.forEach((paraText, paraIndex) => {
        const paraEl = document.createElement('div');
        paraEl.className = 'creator-text-paragraph';
        paraEl.dataset.paragraphIndex = paraIndex;

        const tokens = paraText.split(splitRegex);

        tokens.forEach((token, tokenIndex) => {
            if (!token) return;
            
            if (/^\s+$/.test(token)) {
                // Whitespace - add as text node
                paraEl.appendChild(document.createTextNode(token));
            } else if (token) {
                // Word or punctuation - add as span
                const span = document.createElement('span');
                span.className = 'creator-word';
                span.textContent = token;
                span.dataset.tokenIndex = tokenIndex;
                span.dataset.wordIndex = tokenIndex;
                span.dataset.paragraphIndex = paraIndex;
                
                // Check if this word has been assigned to a variable
                const assignment = _creatorAssignedWordsMap.get(token.trim());
                if (assignment) {
                    // Check if it's the full name placeholder
                    if (assignment.tag === '{{NAME}}') {
                        span.classList.add('ph-fullname');
                    } else {
                        span.classList.add('ph-defined');
                        span.style.setProperty('--var-color', assignment.color);
                        span.style.outline = `2px solid ${assignment.color}`;
                        span.style.outlineOffset = '1px';
                        span.style.borderRadius = '3px';
                    }
                }
                
                paraEl.appendChild(span);
            }
        });

        container.appendChild(paraEl);
    });
}

/**
 * Setup drag-to-paint highlighter on the text workspace.
 */
function _setupDragToPaintHighlighter(workspace) {
    workspace.removeEventListener('mousedown', _onDragStart);
    workspace.removeEventListener('mouseover', _onDragMove);
    workspace.removeEventListener('mouseup', _onDragEnd);
    workspace.removeEventListener('touchstart', _onTouchStart, { passive: false });
    workspace.removeEventListener('touchmove', _onTouchMove, { passive: false });
    workspace.removeEventListener('touchend', _onTouchEnd);

    workspace.addEventListener('mousedown', _onDragStart);
    workspace.addEventListener('mouseover', _onDragMove);
    workspace.addEventListener('mouseup', _onDragEnd);
    workspace.addEventListener('touchstart', _onTouchStart, { passive: false });
    workspace.addEventListener('touchmove', _onTouchMove, { passive: false });
    workspace.addEventListener('touchend', _onTouchEnd);
}

function _onDragStart(e) {
    const wordEl = e.target.closest('.creator-word');
    if (!wordEl) {
        _clearSelection();
        return;
    }

    e.preventDefault();
    e.stopPropagation();

    _dualViewState.isDragging = true;
    _dualViewState.dragStartWord = wordEl;
    _dualViewState.dragCurrentWord = wordEl;
    _dualViewState.anchorWord = wordEl;
    _dualViewState.anchorOffset = 0;

    _clearSelectionHighlights();
    _dualViewState.selectedWords = [];

    _addWordToSelection(wordEl);
}

function _onDragMove(e) {
    if (!_dualViewState.isDragging) return;

    const wordEl = e.target.closest('.creator-word');
    if (!wordEl || wordEl === _dualViewState.dragCurrentWord) return;

    e.preventDefault();
    e.stopPropagation();

    _dualViewState.dragCurrentWord = wordEl;
    _selectWordsInRange(_dualViewState.dragStartWord, wordEl);
}

function _onDragEnd(e) {
    if (!_dualViewState.isDragging) return;

    _dualViewState.isDragging = false;
    _updateSelectionInput();

    const selBar = document.getElementById('creator-selection-bar');
    if (selBar) selBar.style.display = 'flex';

    console.log('تم تحديد:', _dualViewState.selectedWords.map(w => w.text).join(' '));
}

function _onTouchStart(e) {
    const touch = e.touches[0];
    const wordEl = document.elementFromPoint(touch.clientX, touch.clientY)?.closest('.creator-word');
    if (!wordEl) {
        _clearSelection();
        return;
    }

    e.preventDefault();

    _dualViewState.isDragging = true;
    _dualViewState.dragStartWord = wordEl;
    _dualViewState.dragCurrentWord = wordEl;

    _clearSelectionHighlights();
    _dualViewState.selectedWords = [];
    _addWordToSelection(wordEl);
}

function _onTouchMove(e) {
    if (!_dualViewState.isDragging) return;

    const touch = e.touches[0];
    const wordEl = document.elementFromPoint(touch.clientX, touch.clientY)?.closest('.creator-word');
    if (!wordEl || wordEl === _dualViewState.dragCurrentWord) return;

    e.preventDefault();

    _dualViewState.dragCurrentWord = wordEl;
    _selectWordsInRange(_dualViewState.dragStartWord, wordEl);
}

function _onTouchEnd(e) {
    if (!_dualViewState.isDragging) return;

    _dualViewState.isDragging = false;
    _updateSelectionInput();

    const selBar = document.getElementById('creator-selection-bar');
    if (selBar) selBar.style.display = 'flex';
}

function _addWordToSelection(wordEl) {
    if (!wordEl) return;

    const alreadySelected = _dualViewState.selectedWords.some(w => w.element === wordEl);
    if (alreadySelected) return;

    _dualViewState.selectedWords.push({
        element: wordEl,
        text: wordEl.textContent || '',
        paragraphIndex: parseInt(wordEl.dataset.paragraphIndex || '0'),
        wordIndex: parseInt(wordEl.dataset.wordIndex || '0')
    });

    wordEl.classList.add('custom-selected');
}

function _selectWordsInRange(startEl, endEl) {
    const container = document.getElementById('creator-text-workspace');
    if (!container) return;

    const allWords = Array.from(container.querySelectorAll('.creator-word'));
    const startIdx = allWords.indexOf(startEl);
    const endIdx = allWords.indexOf(endEl);

    if (startIdx === -1 || endIdx === -1) return;

    const [fromIdx, toIdx] = startIdx <= endIdx
        ? [startIdx, endIdx]
        : [endIdx, startIdx];

    _clearSelectionHighlights();
    _dualViewState.selectedWords = [];

    for (let i = fromIdx; i <= toIdx; i++) {
        _addWordToSelection(allWords[i]);
    }
}

function _clearSelectionHighlights() {
    document.querySelectorAll('.creator-word.custom-selected').forEach(el => {
        el.classList.remove('custom-selected');
    });
    document.querySelectorAll('.creator-word.custom-selecting').forEach(el => {
        el.classList.remove('custom-selecting');
    });
}

function _clearSelection() {
    _clearSelectionHighlights();
    _dualViewState.selectedWords = [];
    _dualViewState.isDragging = false;
    _dualViewState.dragStartWord = null;
    _dualViewState.dragCurrentWord = null;

    const inp = document.getElementById('creator-text-input');
    if (inp) inp.value = '';
    creatorPendingText = '';
}

function _updateSelectionInput() {
    const selectedWords = _dualViewState.selectedWords;
    let combinedText;
    
    if (selectedWords.length === 0) {
        combinedText = '';
    } else if (selectedWords.length === 1) {
        // Single word - use directly
        combinedText = selectedWords[0].text;
    } else {
        // Multiple words - preserve original text structure
        // Get the text from first to last selected element, preserving original separators
        const firstEl = selectedWords[0].element;
        const lastEl = selectedWords[selectedWords.length - 1].element;
        
        // Get all text nodes/elements between first and last
        const container = firstEl.closest('.creator-text-paragraph');
        if (container) {
            // Walk through siblings from first to last
            let current = firstEl;
            let textParts = [];
            while (current) {
                if (current.nodeType === Node.TEXT_NODE) {
                    textParts.push(current.textContent);
                } else if (current.classList?.contains('creator-word')) {
                    textParts.push(current.textContent);
                }
                if (current === lastEl) break;
                current = current.nextSibling;
            }
            combinedText = textParts.join('');
        } else {
            // Fallback: join with spaces
            combinedText = selectedWords.map(w => w.text).join(' ');
        }
    }
    
    const inp = document.getElementById('creator-text-input');
    if (inp) {
        inp.value = combinedText;
        inp.classList.add('input-flash');
        setTimeout(() => inp.classList.remove('input-flash'), 600);
    }
    creatorPendingText = combinedText;
}

/**
 * Browser fallback: Render interactive text without PDF preview.
 */
async function _creatorRenderInteractiveText(buffer, filename, container, statusEl) {
    try {
        const docxText = await _extractTextFromDocx(buffer);
        const textDirection = _detectTextDirection(docxText);

        container.innerHTML = `
            <div class="creator-interactive-workspace" id="creator-text-workspace">
            </div>
        `;

        const textWorkspace = document.getElementById('creator-text-workspace');
        _renderInteractiveTextContent(textWorkspace, docxText, textDirection);
        _setupDragToPaintHighlighter(textWorkspace);

        const selBar = document.getElementById('creator-selection-bar');
        if (selBar) selBar.style.display = 'flex';

        statusEl.textContent = `📄 ${filename} (${textDirection === 'rtl' ? 'RTL' : 'LTR'})`;
    } catch (e) {
        console.error('Interactive text render error:', e);
        throw e;
    }
}

/**
 * Legacy fallback: Handle text selection (for non-dual-view mode).
 */
function _creatorOnTextSelect(e) {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed) return;

    const text = sel.toString().trim();
    if (!text) return;

    const inp = document.getElementById('creator-text-input');
    if (inp) inp.value = text;
    creatorPendingText = text;
}


async function _creatorRenderDocx(buffer, filename, container, statusEl) {

    const renderer = window.docx || window.docxPreview;
    if (!renderer || typeof renderer.renderAsync !== 'function') {
        throw new Error('مكتبة docx-preview غير محملة. تحقق من اتصالك بالإنترنت.');
    }

    container.innerHTML = '';

    // Wrapper that holds the rendered doc — read-only via CSS
    const docWrapper = document.createElement('div');
    docWrapper.className = 'creator-doc-wrapper';
    // Force RTL so the rendered pages align like Word for Arabic/French mixed docs.
    docWrapper.dir = 'rtl';
    container.appendChild(docWrapper);

    // Render with stable layout options to avoid “jumbled/distorted” preview.
    await renderer.renderAsync(buffer.slice(0), docWrapper, null, {
        className:       'docx-rendered',
        inWrapper:       true,
        ignoreWidth:     true,
        ignoreHeight:    true,
        ignoreFonts:     false,
        breakPages:      true,
        useBase64URL:    true,
        renderHeaders:   true,
        renderFooters:   true,
        renderFootnotes: true,
        experimental:    false,
    });



    statusEl.textContent = `📄 ${filename}`;

    // Intercept text selection: on mouseup, read window.getSelection()
    // and auto-fill the input field. The user sees the text highlighted
    // in the document and the input fills automatically.
    container.addEventListener('mouseup', _creatorOnTextSelect);
    container.addEventListener('touchend', _creatorOnTextSelect);
    
    // Also listen for selectionchange on the whole document
    document.addEventListener('selectionchange', _creatorOnTextSelect);
}

/**
 * Custom text selection handler for PDF.js text layer.
 * Click to select word, Ctrl+Click to add/remove, Shift+Click to select range.
 */
let _selectionState = {
    selectedWords: [], // Array of { span, start, end, text }
    anchorSpan: null,
    anchorOffset: null
};

/**
 * Find word boundaries in text around a character offset.
 * Returns { start, end } indices for the word.
 * Now includes common symbols (numbers, dashes, commas, etc.) as selectable text.
 */
function _findWordBoundaries(text, offset) {
    if (!text || text.length === 0) return { start: 0, end: 0 };
    
    // Clamp offset
    offset = Math.max(0, Math.min(offset, text.length - 1));
    
    // Define word characters (letters, Arabic, numbers)
    const isWordChar = (char) => /[\w\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(char);
    
    // Define selectable symbols that should be included with words
    // Includes: dash, comma, period, slash, colon, semicolon, parentheses, etc.
    const isSelectableSymbol = (char) => /[-,.\/():;@#%&=+_]/.test(char);
    
    // Check if character is selectable (word or symbol)
    const isSelectable = (char) => isWordChar(char) || isSelectableSymbol(char);
    
    // If clicked on whitespace, expand to nearest selectable text
    if (!isSelectable(text[offset])) {
        // Find nearest selectable character to the left
        let left = offset;
        while (left > 0 && !isSelectable(text[left - 1])) {
            left--;
        }
        // Find nearest selectable character to the right
        let right = offset;
        while (right < text.length - 1 && !isSelectable(text[right + 1])) {
            right++;
        }
        // If there's selectable text nearby, use that position
        if (left < offset || right > offset) {
            offset = isSelectable(text[left]) ? left : right;
        }
    }
    
    // Find start of word/symbol sequence
    let start = offset;
    while (start > 0 && isSelectable(text[start - 1])) {
        start--;
    }
    
    // Find end of word/symbol sequence
    let end = offset;
    while (end < text.length && isSelectable(text[end])) {
        end++;
    }
    
    return { start, end };
}

/**
 * Calculate character offset within a text span based on mouse event position.
 */
function _getCharOffsetFromEvent(span, e) {
    const rect = span.getBoundingClientRect();
    
    // Get mouse position relative to the span
    const mouseX = e.clientX - rect.left;
    
    // Get the text content
    const text = span.textContent || '';
    if (!text) return 0;
    
    // Calculate approximate character width based on span width and text length
    const charWidth = rect.width / text.length;
    
    // Calculate offset based on mouse position
    let offset = Math.floor(mouseX / charWidth);
    offset = Math.max(0, Math.min(offset, text.length));
    
    return offset;
}

/**
 * Get all words between two spans (for Shift+Click range selection).
 * Now includes symbols (dashes, commas, etc.) in the selection.
 */
function _getWordsInRange(startSpan, startOffset, endSpan, endOffset) {
    const container = document.getElementById('creator-preview-container');
    if (!container) return [];
    
    const allSpans = Array.from(container.querySelectorAll('.pdf-text-layer span'));
    if (allSpans.length === 0) return [];
    
    const startIndex = allSpans.indexOf(startSpan);
    const endIndex = allSpans.indexOf(endSpan);
    
    if (startIndex === -1 || endIndex === -1) return [];
    
    // Ensure start is before end
    const [fromIdx, toIdx] = startIndex <= endIndex 
        ? [startIndex, endIndex] 
        : [endIndex, startIndex];
    
    const words = [];
    
    for (let i = fromIdx; i <= toIdx; i++) {
        const span = allSpans[i];
        const text = span.textContent || '';
        
        if (i === fromIdx && fromIdx === toIdx) {
            // Same span - get text between offsets (don't trim - preserve symbols)
            const start = Math.min(startOffset, endOffset);
            const end = Math.max(startOffset, endOffset);
            const word = text.slice(start, end);
            if (word) {
                words.push({ span, start, end, text: word });
            }
        } else if (i === fromIdx) {
            // First span - from startOffset to end of span
            const word = text.slice(startOffset);
            if (word) {
                words.push({ span, start: startOffset, end: text.length, text: word });
            }
        } else if (i === toIdx) {
            // Last span - from start to endOffset
            const word = text.slice(0, endOffset);
            if (word) {
                words.push({ span, start: 0, end: endOffset, text: word });
            }
        } else {
            // Middle spans - entire text (don't trim)
            const word = text;
            if (word) {
                words.push({ span, start: 0, end: text.length, text: word });
            }
        }
    }
    
    return words;
}

/**
 * Update visual highlights for all selected words.
 */
function _updateSelectionHighlights() {
    _selectionState.selectedWords.forEach(({ span, start, end }) => {
        span.classList.add('word-selected');
        span.style.outline = '2px dashed #FF9800';
        span.style.outlineOffset = '2px';
    });
}

/**
 * Get combined text from all selected words.
 */
function _getCombinedSelectionText() {
    return _selectionState.selectedWords.map(w => w.text).join(' ');
}

/**
 * Handle click on PDF text layer - select word(s).
 */
function _creatorOnTextClick(e) {
    const span = e.target.closest('.pdf-text-layer span');
    if (!span) {
        // Clicked outside text layer - clear selection
        _clearSelectionHighlights();
        _selectionState.selectedWords = [];
        _selectionState.anchorSpan = null;
        _selectionState.anchorOffset = null;
        return;
    }
    
    // Prevent default selection behavior
    e.preventDefault();
    e.stopPropagation();
    
    // Calculate character offset from click position
    const charOffset = _getCharOffsetFromEvent(span, e);
    
    // Find word boundaries (now includes symbols)
    const text = span.textContent || '';
    const boundaries = _findWordBoundaries(text, charOffset);
    
    // Get the word (don't trim - preserve symbols like -, ,, /, etc.)
    const word = text.slice(boundaries.start, boundaries.end);
    
    // Allow selection of symbols too (at least 1 character)
    if (!word || word.length < 1) return;
    
    if (e.shiftKey && _selectionState.anchorSpan) {
        // Shift+Click: Select range from anchor to current position
        const rangeWords = _getWordsInRange(
            _selectionState.anchorSpan,
            _selectionState.anchorOffset,
            span,
            boundaries.start
        );
        
        if (rangeWords.length > 0) {
            _clearSelectionHighlights();
            _selectionState.selectedWords = rangeWords;
        }
    } else if (e.ctrlKey || e.metaKey) {
        // Ctrl+Click: Toggle word in selection
        const existingIndex = _selectionState.selectedWords.findIndex(
            w => w.span === span && w.start === boundaries.start && w.end === boundaries.end
        );
        
        if (existingIndex >= 0) {
            // Already selected - remove it
            _selectionState.selectedWords.splice(existingIndex, 1);
        } else {
            // Add to selection
            _selectionState.selectedWords.push({
                span,
                start: boundaries.start,
                end: boundaries.end,
                text: word
            });
        }
        
        // Update anchor for next Shift+Click
        _selectionState.anchorSpan = span;
        _selectionState.anchorOffset = boundaries.start;
    } else {
        // Regular click: Clear and start new selection
        _clearSelectionHighlights();
        _selectionState.selectedWords = [{
            span,
            start: boundaries.start,
            end: boundaries.end,
            text: word
        }];
        _selectionState.anchorSpan = span;
        _selectionState.anchorOffset = boundaries.start;
    }
    
    // Update visual highlights
    _updateSelectionHighlights();
    
    // Update input with combined text
    const combinedText = _getCombinedSelectionText();
    const inp = document.getElementById('creator-text-input');
    if (inp) {
        inp.value = combinedText;
    }
    creatorPendingText = combinedText;
    
    // Flash the input
    inp?.classList.add('input-flash');
    setTimeout(() => inp?.classList.remove('input-flash'), 600);
    
    // Hide hint
    const hint = document.getElementById('pdf-selection-hint');
    if (hint) hint.style.display = 'none';
    
    console.log('✅ تم تحديد:', combinedText);
}

/**
 * Mark selected words as assigned to a variable (with color confirmation).
 * Called after successful variable assignment.
 */
function _markWordsAsAssigned(variableName, color) {
    // Use _dualViewState.selectedWords (the one used by _updateSelectionInput)
    const selectedWords = _dualViewState.selectedWords || [];
    if (selectedWords.length === 0) return;
    
    selectedWords.forEach(({ element }) => {
        if (!element) return;
        // Remove selection style
        element.classList.remove('word-selected');
        element.style.outline = '';
        
        // Add assigned highlight with variable's color
        element.classList.add('ph-defined');
        element.style.setProperty('--var-color', color);
        element.style.outline = `2px solid ${color}`;
        element.style.outlineOffset = '1px';
        element.style.borderRadius = '3px';
        element.dataset.tag = variableName;
        element.dataset.original = element.textContent;
    });
    
    // Clear selection state
    _dualViewState.selectedWords = [];
    _dualViewState.anchorSpan = null;
    
    console.log(`✅ تم ربط "${variableName}" بالنص المحدد`);
}

function creatorAssignPlaceholder(tag, color) {
    // Desktop PDF preview: we cannot reliably read text selection from the PDF viewer.
    // So we fall back to the last stored selection text (creatorPendingText) or the
    // current input value.

    if (!creatorOriginalBuffer) { toast('استورد مستنداً أولاً', 'warning'); return; }

    const inp  = document.getElementById('creator-text-input');
    const text = (inp ? inp.value.trim() : '') || creatorPendingText.trim();

    if (!text) {
        toast('حدد نصاً في المستند أو اكتبه في حقل الإدخال أولاً', 'warning');
        inp?.focus();
        return;
    }

    // Remove previous assignment of this placeholder, then add the new one
    state.creator.replacements = state.creator.replacements.filter(r => r.placeholder !== tag);
    state.creator.replacements.push({ original: text, placeholder: tag, color });

    // Track assigned words for change highlighting (except full name)
    // Split the text into words to track each word individually
    const splitRegex = /(\s+|[،,\.:;!?؟()\[\]{}""''«»‹›\/\\…—–\-]+)/;
    const words = text.split(splitRegex).filter(w => w && w.trim() && !/^\s+$/.test(w));
    
    // Only track for highlighting if NOT the full name placeholder
    const isFullName = tag === '{{NAME}}';
    
    if (!isFullName && words.length > 0) {
        // Remove old entries for this tag first
        for (const [wordKey, entry] of _creatorAssignedWordsMap) {
            if (entry.tag === tag) {
                _creatorAssignedWordsMap.delete(wordKey);
            }
        }
        // Add new entries
        words.forEach(word => {
            if (word.trim()) {
                _creatorAssignedWordsMap.set(word.trim(), { tag, color });
            }
        });
    }

    // Highlight the assigned text inside the rendered document
    _creatorHighlightText(text, tag, color);

    // If we have selected words, mark them as assigned with the variable's color
    // Use _dualViewState.selectedWords (consistent with _updateSelectionInput)
    if (_dualViewState.selectedWords && _dualViewState.selectedWords.length > 0) {
        _markWordsAsAssigned(tag, color);
    }

    // Clear the input for the next assignment
    if (inp) inp.value = '';
    creatorPendingText = '';
    window.getSelection()?.removeAllRanges();

    creatorUpdateSummary();
    creatorUpdateButtonStates();
    setStatus(`✅ "${text.slice(0, 30)}" → ${tag}`, 4000);
    toast(`تم تعيين: ${tag}`, 'success', 2500);
}

/**
 * Walk text nodes inside the creator preview and wrap the first occurrence
 * of `searchText` in a colored badge showing the placeholder tag.
 * This gives the user visual confirmation that the replacement was recorded.
 */
function _creatorHighlightText(searchText, tag, color) {
    // Try to find the text workspace (where interactive text is rendered)
    let container = document.getElementById('creator-text-workspace');
    
    // Fallback to preview container if text workspace not found
    if (!container) {
        container = document.getElementById('creator-preview-container');
    }
    
    if (!container) return;

    // Check if we're in PDF mode (has text layer) - not used in current implementation
    const textLayer = container.querySelector('.pdf-text-layer');
    const isPdfMode = textLayer !== null;

    if (isPdfMode) {
        // For PDF mode: split searchText into individual words/tokens
        // and highlight each one separately
        const splitRegex = /(\s+|[،,\.:;!?؟()\[\]{}""''«»‹›\/\\…—–\-]+)/;
        const tokens = searchText.split(splitRegex).filter(t => t && t.trim() && !/^\s+$/.test(t));
        
        if (tokens.length === 0) return;
        
        if (tokens.length === 1) {
            // Single token - use exact match
            const spans = textLayer.querySelectorAll('span');
            for (const span of spans) {
                if (span.textContent.trim() === tokens[0].trim()) {
                    span.classList.add('ph-defined');
                    span.dataset.tag = tag;
                    span.dataset.original = searchText;
                    span.title = `متغير: ${tag}`;
                    span.style.setProperty('--var-color', color);
                    span.style.outline = `2px solid var(--var-color, ${color})`;
                    span.style.outlineOffset = '1px';
                    span.style.borderRadius = '2px';
                    return;
                }
            }
        } else {
            // Multiple tokens - find consecutive spans and highlight them as a group
            const spans = Array.from(textLayer.querySelectorAll('span'));
            let highlightCount = 0;
            
            for (let i = 0; i < spans.length && highlightCount < tokens.length; i++) {
                const spanText = spans[i].textContent.trim();
                
                // Check if this span matches the current token (case-insensitive)
                if (spanText.toLowerCase() === tokens[highlightCount].trim().toLowerCase()) {
                    // Start highlighting consecutive spans
                    let j = i;
                    let matchedAll = true;
                    
                    // Check if we have enough consecutive spans for all remaining tokens
                    while (j < spans.length && highlightCount < tokens.length) {
                        const currentSpanText = spans[j].textContent.trim();
                        const currentTokenText = tokens[highlightCount].trim();
                        
                        if (currentSpanText.toLowerCase() === currentTokenText.toLowerCase()) {
                            spans[j].classList.add('ph-defined');
                            spans[j].dataset.tag = tag;
                            spans[j].dataset.original = searchText;
                            spans[j].title = `متغير: ${tag}`;
                            spans[j].style.setProperty('--var-color', color);
                            spans[j].style.outline = `2px solid var(--var-color, ${color})`;
                            spans[j].style.outlineOffset = '1px';
                            spans[j].style.borderRadius = '2px';
                            
                            highlightCount++;
                            j++;
                        } else {
                            matchedAll = false;
                            break;
                        }
                    }
                    
                    if (matchedAll && highlightCount === tokens.length) {
                        return; // Successfully highlighted all tokens
                    } else {
                        // Reset if not all tokens matched
                        for (let k = i; k < j; k++) {
                            spans[k].classList.remove('ph-defined');
                            delete spans[k].dataset.tag;
                            delete spans[k].dataset.original;
                            spans[k].title = '';
                            spans[k].style.outline = '';
                        }
                        highlightCount = 0;
                    }
                }
            }
        }
        return;
    }

    // For DOCX/browser mode: check for creator-word spans first
    // The text is rendered with spans that have the 'creator-word' class
    const splitRegex = /(\s+|[،,\.:;!?؟()\[\]{}""''«»‹›\/\\…—–\-]+)/;
    const tokens = searchText.split(splitRegex).filter(t => t && t.trim() && !/^\s+$/.test(t));
    
    if (tokens.length === 0) return;
    
    // Get all creator-word spans
    const wordSpans = Array.from(container.querySelectorAll('.creator-word'));
    
    if (tokens.length === 1) {
        // Single token - find and highlight the matching span
        const tokenText = tokens[0].trim().toLowerCase();
        for (const span of wordSpans) {
            if (span.textContent.trim().toLowerCase() === tokenText) {
                // Check if not already highlighted with a different tag
                if (!span.classList.contains('ph-defined') || span.dataset.tag === tag) {
                    span.classList.add('ph-defined');
                    span.style.setProperty('--var-color', color);
                    span.style.outline = `2px solid ${color}`;
                    span.style.outlineOffset = '1px';
                    span.style.borderRadius = '3px';
                    span.dataset.tag = tag;
                    span.dataset.original = searchText;
                    return;
                }
            }
        }
    } else {
        // Multiple tokens - find consecutive spans that match
        let highlightCount = 0;
        
        for (let i = 0; i < wordSpans.length && highlightCount < tokens.length; i++) {
            const spanText = wordSpans[i].textContent.trim().toLowerCase();
            const tokenText = tokens[highlightCount].trim().toLowerCase();
            
            if (spanText === tokenText) {
                // Check if this span is already highlighted with a different tag
                if (wordSpans[i].classList.contains('ph-defined') && wordSpans[i].dataset.tag !== tag) {
                    // Skip this span - it's assigned to a different variable
                    continue;
                }
                
                // Start matching consecutive spans
                let j = i;
                let matchedAll = true;
                
                while (j < wordSpans.length && highlightCount < tokens.length) {
                    const currentSpanText = wordSpans[j].textContent.trim().toLowerCase();
                    const currentTokenText = tokens[highlightCount].trim().toLowerCase();
                    
                    // Check if already assigned to different tag
                    if (wordSpans[j].classList.contains('ph-defined') && wordSpans[j].dataset.tag !== tag) {
                        matchedAll = false;
                        break;
                    }
                    
                    if (currentSpanText === currentTokenText) {
                        highlightCount++;
                        j++;
                    } else {
                        matchedAll = false;
                        break;
                    }
                }
                
                if (matchedAll && highlightCount === tokens.length) {
                    // Successfully matched all tokens - highlight them
                    for (let k = i; k < j; k++) {
                        wordSpans[k].classList.add('ph-defined');
                        wordSpans[k].style.setProperty('--var-color', color);
                        wordSpans[k].style.outline = `2px solid ${color}`;
                        wordSpans[k].style.outlineOffset = '1px';
                        wordSpans[k].style.borderRadius = '3px';
                        wordSpans[k].dataset.tag = tag;
                        wordSpans[k].dataset.original = searchText;
                    }
                    return;
                } else {
                    // Reset if not all tokens matched
                    highlightCount = 0;
                }
            }
        }
    }

    // Fallback: use TreeWalker for text nodes (for non-span text)
    const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT, {
        acceptNode(node) {
            // Skip text already highlighted
            if (node.parentNode.classList?.contains('ph-defined')) {
                return NodeFilter.FILTER_REJECT;
            }
            return NodeFilter.FILTER_ACCEPT;
        }
    });

    while (walker.nextNode()) {
        const node = walker.currentNode;
        const idx  = node.textContent.indexOf(searchText);
        if (idx === -1) continue;

        const before = node.textContent.slice(0, idx);
        const after  = node.textContent.slice(idx + searchText.length);

        // Create a simple highlight span - just background color, no text overlay
        const highlight = document.createElement('span');
        highlight.className = 'ph-defined';
        highlight.style.background = color;
        highlight.style.borderRadius = '3px';
        highlight.style.padding = '1px 2px';
        highlight.style.color = 'inherit'; // Keep original text color
        highlight.title = `متغير: ${tag}`;
        highlight.dataset.tag = tag;
        highlight.dataset.original = searchText;

        const parent = node.parentNode;
        if (before) parent.insertBefore(document.createTextNode(before), node);
        highlight.textContent = searchText;
        parent.insertBefore(highlight, node);
        if (after)  parent.insertBefore(document.createTextNode(after), node);
        parent.removeChild(node);
        return; // only replace first occurrence
    }
}

function creatorUpdateSummary() {
    const container = document.getElementById('creator-summary');
    container.innerHTML = '';
    if (state.creator.replacements.length === 0) {
        container.innerHTML = '<span class="text-dim text-xs" style="padding:4px 8px;display:block">لا توجد استبدالات بعد</span>';
        return;
    }
    state.creator.replacements.forEach(({ original, placeholder, color }) => {
        const item = document.createElement('div');
        item.className = 'summary-item';
        const display = original.length > 28 ? original.slice(0, 26) + '…' : original;
        item.innerHTML = `<span class="summary-tag" style="background:${color || 'var(--accent2)'}">${placeholder}</span><span>← &ldquo;${esc(display)}&rdquo;</span>`;
        container.appendChild(item);
    });
}

function creatorUpdateButtonStates() {
    PLACEHOLDERS.forEach(({ tag, color }) => {
        const btn = document.getElementById(`ph-btn-${tag.replace(/[{}]/g, '')}`);
        if (!btn) return;
        const isUsed = state.creator.replacements.some(r => r.placeholder === tag);
        btn.classList.toggle('used', isUsed);
        btn.style.background = isUsed ? color : '';
        btn.style.color      = isUsed ? '#fff' : '';
        btn.querySelector('.ph-check').style.opacity = isUsed ? '1' : '0';
    });
}

function creatorUndoLast() {
    if (!state.creator.replacements.length) { toast('لا يوجد شيء للتراجع عنه', 'info'); return; }
    const { original, placeholder } = state.creator.replacements.pop();

    // Remove the highlight badge from the preview and restore original text
    const container = document.getElementById('creator-preview-container');
    const badge = container?.querySelector(`.ph-defined[data-tag="${placeholder}"]`);
    if (badge) badge.parentNode.replaceChild(document.createTextNode(original), badge);

    // Remove from assigned words tracking (except full name)
    if (placeholder !== '{{NAME}}') {
        const splitRegex = /(\s+|[،,\.:;!?؟()\[\]{}""''«»‹›\/\\…—–\-]+)/;
        const words = original.split(splitRegex).filter(w => w && w.trim() && !/^\s+$/.test(w));
        words.forEach(word => {
            if (word.trim()) {
                _creatorAssignedWordsMap.delete(word.trim());
            }
        });
    }

    creatorUpdateSummary();
    creatorUpdateButtonStates();
    toast(`↩️ تم التراجع: ${placeholder} ← "${original.slice(0, 30)}"`, 'info');
}

/**
 * Escape special XML characters
 */
function xmlEscape(str) {
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/**
 * Normalize whitespace: collapse multiple spaces/tabs/newlines to single space,
 * trim start/end. Used to match text that may have different formatting.
 */
function normalizeText(t) {
    return t.replace(/[\t \r\n]+/g, ' ').trim();
}

/**
 * Replace text in Word document XML.
 * Handles single-run case, cross-run (paragraph merge) case,
 * and whitespace differences between PDF selection and DOCX content.
 */
function replaceTextInDocXml(xmlStr, originalText, placeholder) {
    // Normalize the search text to handle whitespace differences
    const normalizedOriginal = normalizeText(originalText);

    // Case 1: Try exact match first (including XML-escaped)
    const xmlEscaped = xmlEscape(originalText);
    if (xmlStr.includes(xmlEscaped)) {
        return xmlStr.split(xmlEscaped).join(placeholder);
    }
    if (xmlStr.includes(originalText)) {
        return xmlStr.split(originalText).join(placeholder);
    }

    // Case 2: Try normalized match within single <w:t> element
    // Find all <w:t> elements and check if normalized content matches
    let replaced = false;
    const result = xmlStr.replace(/<w:t([^>]*)>([\s\S]*?)<\/w:t>/g, (match, attrs, content) => {
        if (replaced) return match;
        const normalizedContent = normalizeText(content);
        if (normalizedContent === normalizedOriginal) {
            replaced = true;
            return `<w:t${attrs}>${xmlEscape(placeholder)}</w:t>`;
        }
        return match;
    });
    if (replaced) return result;

    // Case 3: Text spans multiple runs within a paragraph
    // Process paragraph by paragraph
    return xmlStr.replace(/<w:p[ >][\s\S]*?<\/w:p>/g, para => {
        // Concatenate all text from <w:t> elements in this paragraph
        let paraText = '';
        const tMatches = [...para.matchAll(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g)];
        tMatches.forEach(m => { paraText += m[1]; });

        // Try normalized match
        if (normalizeText(paraText) !== normalizedOriginal) return para;

        // Merge: rebuild paragraph with one run containing the replaced text
        const newText = placeholder;

        // Preserve paragraph tag and paragraph properties
        const pTagM = para.match(/^<w:p(\b[^>]*)>/);
        const pTag = pTagM ? `<w:p${pTagM[1]}>` : '<w:p>';
        const pPrM = para.match(/<w:pPr>[\s\S]*?<\/w:pPr>/);
        const pPr = pPrM ? pPrM[0] : '';

        // Get run properties from first run (for font/size preservation)
        const rPrM = para.match(/<w:r\b[^>]*>[\s\S]*?(<w:rPr>[\s\S]*?<\/w:rPr>)/);
        const rPr = rPrM ? rPrM[1] : '';

        return `${pTag}${pPr}<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(newText)}</w:t></w:r></w:p>`;
    });
}

/**
 * Apply all recorded replacements to the original .docx buffer.
 * Returns a Blob with the modified .docx.
 */
async function applyReplacementsToDocx(buffer, replacements) {
    // Try PizZip (synchronous) — used by docxtemplater and loaded via CDN
    if (typeof PizZip !== 'undefined') {
        const zip = new PizZip(buffer);
        const docFile = zip.files['word/document.xml'];
        if (!docFile) throw new Error('Invalid .docx: missing word/document.xml');

        let xml = docFile.asText();
        for (const { original, placeholder } of replacements) {
            xml = replaceTextInDocXml(xml, original, placeholder);
        }
        zip.file('word/document.xml', xml);

        return zip.generate({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            compression: 'DEFLATE',
        });
    }

    // Fallback: JSZip (async) — always loaded via cdnjs
    if (typeof JSZip !== 'undefined') {
        const zip = await JSZip.loadAsync(buffer);
        const file = zip.file('word/document.xml');
        if (!file) throw new Error('Invalid .docx: missing word/document.xml');

        let xml = await file.async('text');
        for (const { original, placeholder } of replacements) {
            xml = replaceTextInDocXml(xml, original, placeholder);
        }
        zip.file('word/document.xml', xml);

        return zip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            compression: 'DEFLATE',
        });
    }

    throw new Error('No ZIP library available. Please reload the page and try again.');
}

/**
 * Save the template: call backend to sanitize DOCX, apply replacements,
 * and save to the template library.
 * 
 * Backend `save_template_secure()` will:
 * 1. Sanitize DOCX (merge adjacent runs with identical formatting)
 * 2. Apply text replacements (handle run splitting)
 * 3. Save to template directory
 */
async function creatorSaveTemplate() {
    const nameInput = document.getElementById('creator-name-input');
    const name = nameInput.value.trim();

    if (!name) {
        toast('Enter a template name', 'warning'); return;
    }
    if (!creatorOriginalBuffer) {
        toast('Import a document first', 'warning'); return;
    }
    if (state.creator.replacements.length === 0) {
        const answer = await showConfirm({
            title: '⚠️ No Placeholders Assigned',
            message: 'You have not assigned any placeholders yet. Save unchanged document as template?',
            buttons: [
                { label: 'Cancel', value: null },
                { label: 'Save Anyway', value: 'yes', cls: 'btn-warning' },
            ],
        });
        if (answer !== 'yes') return;
    }

    showLoading('جاري حفظ القالب…');
    try {
        const fullName = name.endsWith('.docx') ? name : `${name}.docx`;

        // Check for duplicate
        const existing = state.templates.findIndex(t => t.name === fullName);
        if (existing !== -1) {
            hideLoading();
            const answer = await showConfirm({
                title: 'Overwrite?',
                message: `Template <strong>${fullName}</strong> already exists. Overwrite?`,
                buttons: [
                    { label: 'Cancel', value: null },
                    { label: 'Overwrite', value: 'yes', cls: 'btn-danger' },
                ],
            });
            if (answer !== 'yes') return;
            showLoading('Saving…');
        }

        // Convert original buffer to base64
        const docx_b64 = _bufToB64(creatorOriginalBuffer.slice(0));

        // Call backend: sanitize DOCX + apply replacements + save
        const res = await window.pywebview.api.save_template_secure(
            fullName,
            docx_b64,
            state.creator.replacements
        );

        if (!res.ok) {
            throw new Error(res.error || 'Backend save failed');
        }

        // Update state with the saved template
        // Read back the saved file to get the processed buffer
        const getRes = await window.pywebview.api.get_template(res.name);
        if (getRes.ok) {
            const buf = _b64ToBuf(getRes.b64);
            if (existing !== -1) {
                state.templates[existing] = { name: fullName, arrayBuffer: buf };
            } else {
                state.templates.push({ name: fullName, arrayBuffer: buf });
            }
        } else {
            // Fallback: use original buffer if get_template fails
            if (existing !== -1) {
                state.templates[existing] = { name: fullName, arrayBuffer: creatorOriginalBuffer.slice(0) };
            } else {
                state.templates.push({ name: fullName, arrayBuffer: creatorOriginalBuffer.slice(0) });
            }
        }

        saveTemplatesMeta();
        refreshTemplateList();

        const count = state.creator.replacements.length;
        toast(`✅ Saved: ${fullName} (${count} placeholder${count !== 1 ? 's' : ''})`, 'success');
        setStatus(`✅ Template saved: ${fullName}`, 5000);
    } catch (e) {
        toast(`فشل حفظ القالب: ${e.message}`, 'error', 7000);
        console.error(e);
    } finally {
        hideLoading();
    }
}


// ═══════════════════════════════════════════════════════════
//  SELENIUM AUTOMATED SYNC
// ═══════════════════════════════════════════════════════════

/**
 * Open the credentials modal and pre-fill with saved credentials.
 */
async function updateCredentials() {
    console.log('[updateCredentials] Called');
    openModal('modal-credentials');
    const usernameInput = document.getElementById('cred-username');
    const passwordInput = document.getElementById('cred-password');
    const statusEl = document.getElementById('cred-status');

    if (usernameInput) usernameInput.value = '';
    if (passwordInput) passwordInput.value = '';
    if (statusEl) { statusEl.style.display = 'none'; statusEl.textContent = ''; }

    if (!window.pywebview?.api) {
        console.error('[updateCredentials] pywebview.api not available');
        return;
    }

    try {
        const result = await window.pywebview.api.get_credentials();
        console.log('[updateCredentials] get_credentials result:', result);
        if (result.ok && result.has_credentials && result.username) {
            if (usernameInput) usernameInput.value = result.username;
            if (statusEl) {
                statusEl.textContent = `✅ تم حفظ بيانات الدخول للمستخدم: ${result.username}`;
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--success)';
            }
        } else if (result.ok && !result.has_credentials) {
            if (statusEl) {
                statusEl.textContent = 'ℹ️ لم يتم حفظ بيانات الدخول بعد.';
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--text-secondary)';
            }
        } else if (result.error) {
            console.error('[updateCredentials] Error from API:', result.error);
            if (statusEl) {
                statusEl.textContent = `⚠️ ${result.error}`;
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--error)';
            }
        }
    } catch (e) {
        console.error('[updateCredentials] Exception:', e);
    }
}

/**
 * Save credentials from the modal.
 */
async function saveCredentialsFromModal() {
    console.log('[saveCredentialsFromModal] Called');
    const usernameInput = document.getElementById('cred-username');
    const passwordInput = document.getElementById('cred-password');
    const statusEl = document.getElementById('cred-status');

    const username = usernameInput?.value.trim() || '';
    const password = passwordInput?.value || '';

    if (!username || !password) {
        console.error('[saveCredentialsFromModal] Missing username or password');
        if (statusEl) {
            statusEl.textContent = '⚠️ اسم المستخدم وكلمة المرور مطلوبان';
            statusEl.style.display = 'block';
            statusEl.style.color = 'var(--error)';
        }
        return;
    }

    if (!window.pywebview?.api) {
        console.error('[saveCredentialsFromModal] pywebview.api not available');
        return;
    }

    try {
        const result = await window.pywebview.api.save_credentials(username, password);
        console.log('[saveCredentialsFromModal] save_credentials result:', result);
        if (result.ok) {
            if (statusEl) {
                statusEl.textContent = `✅ تم حفظ بيانات الدخول بنجاح`;
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--success)';
            }
            toast('تم حفظ بيانات الدخول', 'success');
        } else {
            console.error('[saveCredentialsFromModal] Save failed:', result.error);
            if (statusEl) {
                statusEl.textContent = `❌ ${result.error || 'فشل الحفظ'}`;
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--error)';
            }
        }
    } catch (e) {
        console.error('[saveCredentialsFromModal] Exception:', e);
        if (statusEl) {
            statusEl.textContent = `❌ خطأ: ${e.message}`;
            statusEl.style.display = 'block';
            statusEl.style.color = 'var(--error)';
        }
    }
}

/**
 * Delete saved credentials.
 */
async function deleteCredentialsFromModal() {
    console.log('[deleteCredentialsFromModal] Called');
    const statusEl = document.getElementById('cred-status');

    if (!window.pywebview?.api) {
        console.error('[deleteCredentialsFromModal] pywebview.api not available');
        return;
    }

    try {
        const result = await window.pywebview.api.delete_credentials();
        console.log('[deleteCredentialsFromModal] delete_credentials result:', result);
        if (result.ok) {
            const usernameInput = document.getElementById('cred-username');
            const passwordInput = document.getElementById('cred-password');
            if (usernameInput) usernameInput.value = '';
            if (passwordInput) passwordInput.value = '';
            if (statusEl) {
                statusEl.textContent = '🗑️ تم حذف بيانات الدخول';
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--text-secondary)';
            }
            toast('تم حذف بيانات الدخول', 'info');
        } else {
            console.error('[deleteCredentialsFromModal] Delete failed:', result.error);
            if (statusEl) {
                statusEl.textContent = `❌ ${result.error || 'فشل الحذف'}`;
                statusEl.style.display = 'block';
                statusEl.style.color = 'var(--error)';
            }
        }
    } catch (e) {
        console.error('[deleteCredentialsFromModal] Exception:', e);
        if (statusEl) {
            statusEl.textContent = `❌ خطأ: ${e.message}`;
            statusEl.style.display = 'block';
            statusEl.style.color = 'var(--error)';
        }
    }
}

/**
 * Trigger automated data sync via Selenium.
 * Shows loading overlay while syncing, then processes the result.
 */
async function syncDataAutomatically() {
    console.log('[syncDataAutomatically] Called');
    if (!window.pywebview?.api) {
        console.error('[syncDataAutomatically] pywebview.api not available');
        toast('التطبيق غير متصل بالوضع المكتبي', 'warning');
        return;
    }

    showLoading('🔄 جاري المزامنة التلقائية...');

    try {
        // Step 1: Run the sync (this blocks on the Python side)
        const syncResult = await window.pywebview.api.sync_data();
        console.log('[syncDataAutomatically] sync_data result:', syncResult);

        if (!syncResult.ok) {
            console.error('[syncDataAutomatically] Sync failed:', syncResult.error);
            hideLoading();

            if (syncResult.needs_credentials) {
                // Prompt user to set credentials first
                const answer = await showConfirm({
                    title: '⚠️ بيانات الدخول غير موجودة',
                    message: syncResult.error + '<br><br>هل تريد إدخال بيانات الدخول الآن؟',
                    buttons: [
                        { label: 'إلغاء', value: null },
                        { label: 'إدخال البيانات', value: 'yes', cls: 'btn-primary' },
                    ],
                });
                if (answer === 'yes') {
                    updateCredentials();
                }
            } else {
                toast(syncResult.error || 'فشلت المزامنة', 'error', 6000);
            }
            return;
        }

        // Step 2: Read the downloaded file and get XML text
        const processResult = await window.pywebview.api.process_downloaded_file(syncResult.filepath);
        console.log('[syncDataAutomatically] process_downloaded_file result:', processResult);

        if (!processResult.ok) {
            console.error('[syncDataAutomatically] Process failed:', processResult.error);
            hideLoading();
            toast(processResult.error || 'فشل قراءة الملف', 'error', 6000);
            return;
        }

        // Step 3: Process the XML text (same pipeline as storageLoadDesktopData)
        handleSyncResult(processResult.xml_text, processResult.filename);

    } catch (e) {
        hideLoading();
        console.error('[syncDataAutomatically] Exception:', e);
        toast(`خطأ في المزامنة: ${e.message}`, 'error', 7000);
    }
}

/**
 * Process sync result XML text and update the UI.
 * Mirrors the storageLoadDesktopData() pattern exactly.
 */
function handleSyncResult(xmlText, filename) {
    console.log('[handleSyncResult] Called with filename:', filename, '| xmlText length:', xmlText ? xmlText.length : 0);
    try {
        // Update state (same as storageLoadDesktopData)
        const { personnel, lookups } = parseXML(xmlText, state.localEdits);
        console.log('[handleSyncResult] Parsed:', personnel.length, 'personnel,', Object.keys(lookups).length, 'lookup categories');

        ingestPersonnel(personnel);
        state.lookups = lookups;

        // Render UI (same as storageLoadDesktopData)
        renderTable();
        renderDashboard(personnel);

        // Update header stats
        document.getElementById('header-stats').textContent =
            `✅ تم المزامنة: ${personnel.length} موظف`;

        // Update recent files
        addRecentFile(filename || 'sync-download.xml', personnel.length);

        hideLoading();

        // Show success toast
        toast(`✅ تم جلب ${personnel.length} سجل بنجاح`, 'success', 4000);
        setStatus(`🔄 تم المزامنة: ${filename || 'ملف جديد'}`, 5000);

        // Ask if user wants to save the data
        state._pendingSaveXmlB64 = btoa(unescape(encodeURIComponent(xmlText)));
        state._pendingSaveFilename = filename || 'sync-download.xml';
        openModal('modal-save-data');

    } catch (e) {
        hideLoading();
        console.error('[handleSyncResult] Exception:', e);
        toast(`فشل معالجة البيانات: ${e.message}`, 'error', 7000);
    }
}

// ═══════════════════════════════════════════════════════════
//  TABS
// ═══════════════════════════════════════════════════════════


function switchTab(name) {
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tab === name);
    });
    document.querySelectorAll('.tab-panel').forEach(panel => {
        panel.classList.toggle('active', panel.id === `panel-${name}`);
    });

    // Lazy-render dashboard when switching to it
    if (name === 'dashboard' && state.personnel.length > 0) {
        setTimeout(() => renderDashboard(state.personnel), 50);
    }
    if (name === 'templates') {
        refreshTemplateList();
    }
}

// ═══════════════════════════════════════════════════════════
//  KEYBOARD SHORTCUTS
// ═══════════════════════════════════════════════════════════

function setupKeyboardShortcuts() {
    document.addEventListener('keydown', e => {
        // Don't trigger inside inputs
        const inInput = ['INPUT', 'TEXTAREA', 'SELECT'].includes(e.target.tagName) ||
            e.target.isContentEditable;

        if (e.ctrlKey || e.metaKey) {
            switch (e.key.toLowerCase()) {
                case 'o':
                    e.preventDefault();
                    document.getElementById('xml-file-input').click();
                    break;
                case 'f':
                    if (!inInput) {
                        e.preventDefault();
                        switchTab('personnel');
                        document.getElementById('search-input').focus();
                        document.getElementById('search-input').select();
                    }
                    break;
                case 'e':
                    e.preventDefault();
                    openExportModal();
                    break;
                case 't':
                    e.preventDefault();
                    toggleTheme();
                    break;
                case 'g':
                    e.preventDefault();
                    if (state.selectedRecord) openPersonnelModal(state.selectedRecord);
                    break;
                case 'b':
                    e.preventDefault();
                    openBatchModal();
                    break;
            }
        }

        if (e.key === 'Escape') {
            // Close any open modal
            document.querySelectorAll('.modal-overlay.open').forEach(m => m.classList.remove('open'));
            // Clear search
            if (!inInput) {
                document.getElementById('search-input').value = '';
                filterData('');
            }
        }
    });
}

// ═══════════════════════════════════════════════════════════
//  INITIALIZATION & EVENT WIRING
// ═══════════════════════════════════════════════════════════

function init() {
    // Load persisted data
    loadLocalStorage();

    // Apply saved theme
    const savedTheme = getSetting('theme', 'light');
    applyTheme(savedTheme === 'dark');

    // Apply saved UI language (FR / AR)
    const savedLang = getSetting('ui_lang', 'ar');
    state.uiLang = (savedLang === 'fr' || savedLang === 'ar') ? savedLang : 'ar';
    updateLangToggleLabel();

    // Apply saved page size
    const savedPageSize = getSetting('page_size', 50);
    state.pageSize = savedPageSize;
    const psSel = document.getElementById('page-size-select');
    if (psSel) psSel.value = savedPageSize === 0 ? '0' : String(savedPageSize);

    // Build column picker
    buildColumnPicker();

    // Build template creator placeholder buttons
    buildCreatorPlaceholderButtons();

    // ── TAB BUTTONS ──
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // ── HEADER BUTTONS ──
    document.getElementById('btn-theme').addEventListener('click', toggleTheme);
    document.getElementById('btn-lang-toggle').addEventListener('click', toggleUiLang);
    document.getElementById('btn-load-xml').addEventListener('click', () => {
        document.getElementById('xml-file-input').click();
    });

    // ── SECRET CLEAR-DATA BUTTON (Ctrl+Shift+X to reveal, then click to clear all data) ──
    const secretBtn = document.getElementById('btn-clear-data');
    let secretRevealTimer = null;
    document.addEventListener('keydown', e => {
        if (e.ctrlKey && e.shiftKey && e.key === 'X') {
            e.preventDefault();
            if (secretBtn) {
                secretBtn.style.display = '';
                toast('🧹 زر مسح البيانات ظهر — اضغط عليه لمسح جميع البيانات', 'warning', 4000);
                // Auto-hide after 10 seconds if not clicked
                clearTimeout(secretRevealTimer);
                secretRevealTimer = setTimeout(() => {
                    secretBtn.style.display = 'none';
                }, 10000);
            }
        }
    });
    if (secretBtn) {
        secretBtn.addEventListener('click', async () => {
            const answer = await showConfirm({
                title: '🧹 مسح جميع البيانات',
                message: 'سيتم مسح <strong>جميع</strong> البيانات المحلية بما في ذلك:<br>'
                    + '• بيانات الموظفين المحملة<br>'
                    + '• التعديلات المحلية (جهات الاتصال)<br>'
                    + '• الإعدادات<br>'
                    + '• بيانات الاعتماد المخزنة<br><br>'
                    + '<strong>هل أنت متأكد؟ لا يمكن التراجع عن هذا الإجراء.</strong>',
                buttons: [
                    { label: 'إلغاء', value: null },
                    { label: '🧹 نعم، امسح الكل', value: 'clear', cls: 'btn-danger' },
                ],
            });
            if (answer === 'clear') {
                // Clear localStorage
                localStorage.removeItem(LS_KEY);
                // Clear app data via Python API
                try {
                    if (window.pywebview && window.pywebview.api) {
                        await window.pywebview.api.clear_all_data();
                    }
                } catch (e) {
                    console.warn('Python clear_all_data failed:', e);
                }
                // Reset state
                state._rawPersonnel = [];
                state.personnel = [];
                state.filteredData = [];
                state.localEdits = {};
                state.settings = {};
                state.selectedRecord = null;
                state.hasSavedData = false;
                renderTable();
                renderDashboard();
                updateHeaderStats();
                toast('✅ تم مسح جميع البيانات بنجاح', 'success');
                secretBtn.style.display = 'none';
            }
        });
    }

    // ── SYNC BUTTONS ──
    document.getElementById('btn-sync-data').addEventListener('click', syncDataAutomatically);
    document.getElementById('btn-credentials').addEventListener('click', updateCredentials);
    document.getElementById('btn-cred-save').addEventListener('click', saveCredentialsFromModal);
    document.getElementById('btn-cred-delete').addEventListener('click', deleteCredentialsFromModal);
    document.getElementById('cred-toggle-pw').addEventListener('click', () => {
        const pwInput = document.getElementById('cred-password');
        const toggleBtn = document.getElementById('cred-toggle-pw');
        if (pwInput && toggleBtn) {
            if (pwInput.type === 'password') {
                pwInput.type = 'text';
                toggleBtn.textContent = '🙈';
            } else {
                pwInput.type = 'password';
                toggleBtn.textContent = '👁️';
            }
        }
    });

    // ── FILE INPUTS ──
    document.getElementById('xml-file-input').addEventListener('change', e => {
        if (e.target.files[0]) loadXMLFile(e.target.files[0]);
        e.target.value = '';
    });
    document.getElementById('template-import-input').addEventListener('change', e => {
        if (e.target.files[0]) importTemplate(e.target.files[0]);
        e.target.value = '';
    });


    document.getElementById('batch-template-input').addEventListener('change', async e => {
        if (e.target.files[0]) {
            const file = e.target.files[0];
            state.batch.templateBuffer = await file.arrayBuffer();
            state.batch.templateName = file.name.replace('.docx', '');
            const sel = document.getElementById('batch-template-select');
            sel.innerHTML = `<option value="__upload__">${file.name} (uploaded)</option>`;
        }
        e.target.value = '';
    });

    // ── SEARCH ──
    const searchInput = document.getElementById('search-input');
    let searchTimer;
    searchInput.addEventListener('input', e => {
        clearTimeout(searchTimer);
        searchTimer = setTimeout(() => filterData(e.target.value), 250);
    });
    document.getElementById('search-clear').addEventListener('click', () => {
        searchInput.value = '';
        filterData('');
        searchInput.focus();
    });

    // ── TABLE HEADER SORT ──
    document.getElementById('table-head-row').addEventListener('click', e => {
        const th = e.target.closest('th[data-col]');
        if (th) sortBy(th.dataset.col);
    });

    // ── COLUMN PICKER ──
    document.getElementById('btn-columns').addEventListener('click', e => {
        e.stopPropagation();
        document.getElementById('col-picker-menu').classList.toggle('open');
    });
    document.addEventListener('click', () => {
        document.getElementById('col-picker-menu').classList.remove('open');
    });

    // ── PAGINATION ──
    document.getElementById('btn-prev-page').addEventListener('click', prevPage);
    document.getElementById('btn-next-page').addEventListener('click', nextPage);
    document.getElementById('page-size-select').addEventListener('change', e => {
        changePageSize(e.target.value);
    });

    // ── PERSONNEL ACTIONS ──
    document.getElementById('btn-view-details').addEventListener('click', () => {
        if (state.selectedRecord) openPersonnelModal(state.selectedRecord);
    });
    document.getElementById('btn-batch-generate').addEventListener('click', openBatchModal);
    document.getElementById('btn-export-excel').addEventListener('click', openExportModal);

    // ── CATEGORY FILTER ──
    document.getElementById('category-filter').addEventListener('change', e => {
        applyCategoryFilter(e.target.value);
    });

    // ── TABLE KEYBOARD NAVIGATION ──
    setupTableKeyboardNav();

    // ── PERSONNEL MODAL ──
    document.getElementById('btn-generate-doc').addEventListener('click', generateDocument);
    document.getElementById('btn-print-doc').addEventListener('click', openPrintModal);

    // ── PRINT PREVIEW MODAL ──
    document.getElementById('print-template-select').addEventListener('change', _renderPrintPreview);
    document.getElementById('btn-do-print').addEventListener('click', doPrint);
    document.getElementById('btn-print-save-also').addEventListener('click', doPrintAndSave);

    // ── EXPORT MODAL ──
    document.querySelectorAll('input[name="export-mode"]').forEach(radio => {
        radio.addEventListener('change', renderExportPreview);
    });
    document.getElementById('export-search').addEventListener('input', e => {
        state.export.searchText = e.target.value;
        renderExportPreview();
    });
    document.getElementById('btn-export-all-cols').addEventListener('click', () => {
        document.querySelectorAll('[data-export-col]').forEach(cb => cb.checked = true);
    });
    document.getElementById('btn-export-no-cols').addEventListener('click', () => {
        document.querySelectorAll('[data-export-col]').forEach(cb => cb.checked = false);
    });
    document.getElementById('btn-check-all-preview').addEventListener('click', () => {
        document.querySelectorAll('.export-row-check').forEach(cb => cb.checked = true);
    });
    document.getElementById('btn-uncheck-all-preview').addEventListener('click', () => {
        document.querySelectorAll('.export-row-check').forEach(cb => cb.checked = false);
    });
    document.getElementById('btn-do-export').addEventListener('click', doExport);
    document.querySelectorAll('input[name="export-lang"]').forEach(el => el.addEventListener('change', buildExportColGrid));

    // ── BATCH MODAL ──
    document.getElementById('btn-batch-start').addEventListener('click', startBatchGenerate);
    document.getElementById('btn-batch-upload-tpl').addEventListener('click', () => {
        document.getElementById('batch-template-input').click();
    });

    // ── TEMPLATES TAB ──
    document.getElementById('btn-import-template').addEventListener('click', () => {
        document.getElementById('template-import-input').click();
    });
    document.getElementById('btn-rename-template').addEventListener('click', renameTemplate);
    document.getElementById('btn-delete-template').addEventListener('click', deleteTemplate);

    // ── TEMPLATE CREATOR (Visual Mode) ──
    document.getElementById('btn-creator-import').addEventListener('click', () => {
        document.getElementById('creator-import-input').click();
    });
    document.getElementById('creator-import-input').addEventListener('change', e => {
        if (e.target.files[0]) creatorImportDocument(e.target.files[0]);
        e.target.value = '';
    });
    document.getElementById('btn-creator-undo').addEventListener('click', creatorUndoLast);
    document.getElementById('btn-creator-save').addEventListener('click', creatorSaveTemplate);
    // Clear button for the text input
    document.getElementById('btn-creator-clear-input').addEventListener('click', () => {
        const inp = document.getElementById('creator-text-input');
        if (inp) inp.value = '';
        creatorPendingText = '';
        window.getSelection()?.removeAllRanges();
    });
    
    // Also capture manual input (when user types instead of selecting)
    document.getElementById('creator-text-input').addEventListener('input', e => {
        creatorPendingText = e.target.value.trim();
    });

    // ── SAVE DATA MODAL ──
    document.getElementById('btn-save-data-yes').addEventListener('click', saveDataForFuture);
    document.getElementById('btn-save-data-no').addEventListener('click', () => {
        closeModal('modal-save-data');
        state._pendingSaveXmlB64   = null;
        state._pendingSaveFilename = null;
    });

    // ── MODAL CLOSE (data-close attribute) ──
    document.addEventListener('click', e => {
        const btn = e.target.closest('[data-close]');
        if (btn) closeModal(btn.dataset.close);

        // Click outside modal
        if (e.target.classList.contains('modal-overlay')) {
            e.target.classList.remove('open');
        }
    });

    // ── KEYBOARD SHORTCUTS ──
    setupKeyboardShortcuts();

    // ── DRAG & DROP XML on table area ──
    const tableScroll = document.getElementById('table-scroll');
    tableScroll.addEventListener('dragover', e => { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; });
    tableScroll.addEventListener('drop', e => {
        e.preventDefault();
        const file = [...e.dataTransfer.files].find(f => f.name.endsWith('.xml'));
        if (file) loadXMLFile(file);
        else toast('Drop an XML file to load personnel data', 'warning');
    });

    // Load templates and default data from hidden desktop storage
    const loadDesktopFeatures = () => {
        storageLoadAllTemplates();
        storageLoadDesktopData();
    };

    if (window.pywebview && window.pywebview.api) {
        loadDesktopFeatures();
    } else {
        window.addEventListener('pywebviewready', loadDesktopFeatures);
    }


    console.info('%c⚡ Taalim HR Suite loaded', 'color:#00d2ff;font-size:16px;font-weight:bold');
}

// ── Boot ──
document.addEventListener('DOMContentLoaded', init);
