/**
 * OSA UI Layer: Shell Presentation, Modals, Logs & Application Bootstrap
 * 职责：
 * 1. 结构化日志总线与流式终端 (StructuredLogBus, log)
 * 2. 界面外壳交互控制器 (侧边栏伸缩、主题切换、多语言动态刷新、文件预览与标签切换)
 * 3. 模态框视图子系统 (CacheModal, PivotBuilder, ChartInspector)
 * 4. 应用程序启动与全局水合引擎 (initApp, initEventDispatchers)
 * (C) OdinCode - OdinSheet Agent (OSA)
 */

(function (root) {
    'use strict';

    if (!root.OSA) {
        throw new Error('[OSA.ui] OSA core must be loaded before osa-ui.js');
    }

    const {
        t,
        escapeHtml,
        renderSafeMarkdown,
        colIdxToLetter,
        getPlainCellText,
        getPlainCellNumber,
        normalizeAppLanguage,
        resolveInitialLanguage,
        getLocaleBcp47,
        loadLocale,
        SUPPORTED_LOCALES,
        parseA1String,
        rangeToA1,
        makeDraggable,
        CanonicalWorkbookState,
        errors: { OperationValidationError }
    } = root.OSA.core;

    function getAppState() {
        return root.OSA?.state?.AppState || root.AppState || {};
    }

    function getSnapshotManager() {
        return root.OSA?.state?.SnapshotManager || root.SnapshotManager;
    }

    function getSaveAIConfig() {
        return root.OSA?.state?.saveAIConfig || root.saveAIConfig || (() => {});
    }

    function getDebouncedSaveAIConfig() {
        return root.OSA?.state?.debouncedSaveAIConfig || root.debouncedSaveAIConfig || getSaveAIConfig();
    }

    function getChartService() {
        return root.OSA?.charts?.ChartService || root.ChartService;
    }

    let _appReadyResolve;
    const appReadyPromise = new Promise(resolve => { _appReadyResolve = resolve; });
    root.OSA.ready = () => appReadyPromise;

    // =========================================================================
    // 1. 结构化日志总线与终端渲染
    // =========================================================================
    const StructuredLogBus = (() => {
        let seq = 0;
        const MAX_EVENTS = 500;
        const events = [];

        const inferStage = (type, _message, explicitStage) => {
            if (explicitStage) return String(explicitStage).toUpperCase();
            if (type === 'user') return 'USER';
            if (type === 'code') return 'EXECUTE';
            return 'SYSTEM';
        };

        const record = (msg, type = 'info', meta = {}) => {
            const AppState = getAppState();
            const locale = getLocaleBcp47();
            const now = new Date();
            const timeLabel = now.toLocaleTimeString(locale, { hour12: false });
            const stage = inferStage(type, msg, meta.stage);
            const event = {
                eventId: `evt_${now.getTime()}_${++seq}`,
                timestamp: now.toISOString(),
                timeLabel,
                stage,
                level: type,
                mode: meta.mode || AppState.currentMode || 'code',
                message: String(msg ?? ''),
                details: meta.details || null
            };
            events.push(event);
            if (events.length > MAX_EVENTS) {
                events.shift();
            }
            return event;
        };

        const list = () => events.slice();
        const clear = () => { events.length = 0; };

        return Object.freeze({ record, list, clear });
    })();

    const DIFF_PREVIEW_LIMIT = 30;
    const DIFF_STORE_MAX_ENTRIES = 200;
    const diffOverflowStore = new Map();
    let diffStoreSeq = 0;

    function renderDiffRowHtml(it, jumpTitle) {
        const badgeAttr = it.kind === 'cell'
            ? `data-action="jump-diff-cell" data-sheet="${escapeHtml(it.sheet)}" data-a1="${escapeHtml(it.a1)}" title="${jumpTitle}"`
            : 'disabled';
        const beforeHtml = it.before ? `<span class="run-diff-old">${escapeHtml(it.before)}</span><span class="run-diff-arr">→</span>` : '';
        const afterHtml = `<span class="run-diff-new">${escapeHtml(it.after || '∅')}</span>`;
        return `<div class="run-diff-row"><button type="button" class="run-diff-a1" ${badgeAttr}>${escapeHtml(it.a1)}</button><span class="run-diff-vals">${beforeHtml}${afterHtml}</span></div>`;
    }

    function renderRunDiffBlock(diff, messageText = '') {
        if (!diff || !(diff.total > 0)) return '';
        const parts = [];
        if (diff.cellsChanged > 0) parts.push(t('diffCells', { n: diff.cellsChanged }));
        if (diff.rulesChanged > 0) parts.push(t('diffRules', { n: diff.rulesChanged }));
        if (diff.chartsChanged > 0) parts.push(t('diffCharts', { n: diff.chartsChanged }));
        if (diff.sheetsChanged > 0) parts.push(t('diffSheets', { n: diff.sheetsChanged }));
        const summaryText = parts.join(' · ');
        const headingHtml = messageText
            ? `<span>${escapeHtml(messageText)}${summaryText ? `<span class="run-diff-meta"> · ${escapeHtml(summaryText)}</span>` : ''}</span>`
            : `<span class="run-diff-meta">${escapeHtml(summaryText)}</span>`;
        const toggleTitle = escapeHtml(t('diffToggleTitle'));
        const jumpTitle = escapeHtml(t('diffJumpTitle'));
        const allItems = Array.isArray(diff.items) ? diff.items : [];
        const itemTotal = (diff.cellsChanged || 0) + (diff.chartsChanged || 0) + (diff.sheetsChanged || 0);
        const initialItems = allItems.slice(0, DIFF_PREVIEW_LIMIT);
        const overflowItems = allItems.slice(DIFF_PREVIEW_LIMIT);
        const rowsHtml = initialItems.map(it => renderDiffRowHtml(it, jumpTitle)).join('');
        let footerHtml = '';
        if (overflowItems.length > 0) {
            const diffId = `diff_${++diffStoreSeq}`;
            if (diffOverflowStore.size >= DIFF_STORE_MAX_ENTRIES) {
                const oldestKey = diffOverflowStore.keys().next().value;
                if (oldestKey !== undefined) diffOverflowStore.delete(oldestKey);
            }
            diffOverflowStore.set(diffId, {
                overflowItems,
                itemTotal,
                totalStored: allItems.length
            });
            footerHtml = `<button type="button" class="run-diff-more-btn" data-action="expand-diff-more" data-diff-id="${diffId}">${escapeHtml(t('diffShowMore', { n: overflowItems.length }))}</button>`;
        } else if (allItems.length > 0 && itemTotal > allItems.length) {
            footerHtml = `<div class="run-diff-cap-note">${escapeHtml(t('diffCappedNote', { shown: allItems.length, total: itemTotal }))}</div>`;
        }
        const listContent = rowsHtml ? `${rowsHtml}${footerHtml}` : '';
        return `<div class="run-validate-wrap"><div class="run-validate is-ok${listContent ? ' is-expandable' : ''}"${listContent ? ` role="button" tabindex="0" data-action="toggle-diff-drawer" title="${toggleTitle}" aria-expanded="false"` : ''}><div class="run-validate-head"><span class="run-validate-main"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="m9 12 2 2 4-4"/></svg>${headingHtml}</span>${listContent ? `<span class="run-diff-chevron" aria-hidden="true"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg></span>` : ''}</div></div>${listContent ? `<div class="run-diff-list">${listContent}</div>` : ''}</div>`;
    }

    function log(msg, type = 'info', meta = {}) {
        const AppState = getAppState();
        const evt = StructuredLogBus.record(msg, type, meta);

        if (meta.silentUI === true) return evt;
        const traceBadge = `[${evt.stage}]`;
        const targetMode = meta.mode || AppState.currentMode;

        if (targetMode === 'code') {
            const el = document.getElementById('agent-logs');
            if (!el) return evt;
            const targetCard = meta && meta.cardId ? document.getElementById(meta.cardId) : null;
            if (targetCard) {
                let blockHtml = '';
                if (type === 'code') {
                    const editTitle = escapeHtml(t('btnEditCode'));
                    const runTitle = escapeHtml(t('btnRunCode'));
                    blockHtml = `<div class="run-code-wrap"><div class="run-code-head" role="button" tabindex="0" data-action="toggle-run-code" aria-expanded="false"><span class="run-code-label">EXECUTE</span><div class="run-code-actions"><button type="button" class="run-code-btn" data-action="edit-run-code" data-i18n-title="btnEditCode" title="${editTitle}" aria-label="${editTitle}"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg></button><button type="button" class="run-code-btn is-run" data-action="exec-run-code" data-i18n-title="btnRunCode" title="${runTitle}" aria-label="${runTitle}"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polygon points="6 4 20 12 6 20 6 4" fill="currentColor" fill-opacity="0.18"/></svg></button><button type="button" class="run-copy-btn" data-action="copy-run-code" aria-label="Copy code"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg></button><span class="run-code-chevron" aria-hidden="true"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg></span></div></div><pre class="log-code">${escapeHtml(evt.message)}</pre></div>`;
                } else if (type === 'success') {
                    const diff = meta && meta.diff && meta.diff.total > 0 ? meta.diff : null;
                    if (diff) {
                        blockHtml = renderRunDiffBlock(diff, evt.message);
                    } else {
                        blockHtml = `<div class="run-validate is-ok"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="m9 12 2 2 4-4"/></svg><span>${escapeHtml(evt.message)}</span></div>`;
                    }
                } else if (type === 'error') {
                    const [first, ...rest] = evt.message.split('\n');
                    const detailPart = rest.length ? `<div class="run-err-detail">${escapeHtml(rest.join('\n'))}</div>` : '';
                    blockHtml = `<div class="run-validate is-err"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg><div><span>${escapeHtml(first)}</span>${detailPart}</div></div>`;
                } else if (meta.allowHtml && meta.detailHtml) {
                    blockHtml = `<div class="run-validate is-info"><div><span>${escapeHtml(evt.message)}</span><div class="log-detail" style="font-family: inherit; line-height: 1.6; font-size: 11.5px; opacity: 0.95;">${meta.detailHtml}</div></div></div>`;
                } else {
                    blockHtml = `<div class="run-validate is-info"><span>${escapeHtml(evt.message)}</span></div>`;
                }
                targetCard.insertAdjacentHTML('beforeend', blockHtml);
                requestAnimationFrame(() => scrollLogsToBottom(el));
                return evt;
            }
            let html = '';
            if (type === 'user') {
                let attachHtml = '';
                if (AppState.currentFile) {
                    if (AppState.currentFile.isImage) {
                        attachHtml = `<br><img src="${escapeHtml(AppState.currentFile.data)}" style="max-height:100px; border-radius:4px; margin-top:4px;">`;
                    } else {
                        attachHtml = `<br><span style="color:var(--text-muted);font-size:11px;">[${escapeHtml(t('attachedFile'))}: ${escapeHtml(AppState.currentFile.name)}]</span>`;
                    }
                }
                const safeMsg = escapeHtml(evt.message).replace(/\n/g, '<br>');
                html = `<div class="chat-bubble chat-user"><div class="chat-user-body">${safeMsg}${attachHtml}</div><span class="chat-user-time">${escapeHtml(evt.timeLabel)}</span></div>`;
            } else if (type === 'code') {
                html = `<div class="run-card"><div class="run-code-wrap"><div class="run-code-head"><span class="run-code-label">${escapeHtml(evt.stage)}</span><button type="button" class="run-copy-btn" data-action="copy-run-code" aria-label="Copy code"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg></button></div><pre class="log-code">${escapeHtml(evt.message)}</pre></div></div>`;
            } else {
                const cClass = type === 'error' ? 'log-error' : (type === 'success' ? 'log-success' : 'log-info');
                if (meta && meta.allowHtml && meta.detailHtml) {
                    html = `<div class="log-item"><span class="log-time">[${escapeHtml(evt.timeLabel)}] ${escapeHtml(traceBadge)}</span> <span class="${cClass}">${escapeHtml(evt.message)}</span><div class="log-detail" style="font-family: inherit; line-height: 1.6; font-size: 11.5px; opacity: 0.95;">${meta.detailHtml}</div></div>`;
                } else if (evt.message.includes('\n')) {
                    const [first, ...rest] = evt.message.split('\n');
                    const restText = rest.join('\n');
                    html = `<div class="log-item"><span class="log-time">[${escapeHtml(evt.timeLabel)}] ${escapeHtml(traceBadge)}</span> <span class="${cClass}">${escapeHtml(first)}</span><div class="log-detail">${escapeHtml(restText)}</div></div>`;
                } else {
                    html = `<div class="log-item"><span class="log-time">[${escapeHtml(evt.timeLabel)}] ${escapeHtml(traceBadge)}</span> <span class="${cClass}">${escapeHtml(evt.message)}</span></div>`;
                }
            }
            el.insertAdjacentHTML('beforeend', html);
            requestAnimationFrame(() => scrollLogsToBottom(el));
        } else if (targetMode === 'chat') {
            const el = document.getElementById('chat-logs');
            if (!el) return evt;
            let html = '';
            if (type === 'user') {
                let attachHtml = '';
                if (AppState.currentFile) {
                    if (AppState.currentFile.isImage) {
                        attachHtml = `<br><img src="${escapeHtml(AppState.currentFile.data)}" style="max-height:100px; border-radius:4px; margin-top:4px;">`;
                    } else {
                        attachHtml = `<br><span style="color:#888;font-size:11px;">[${escapeHtml(t('attachedFile'))}: ${escapeHtml(AppState.currentFile.name)}]</span>`;
                    }
                }
                const safeMsg = escapeHtml(evt.message).replace(/\n/g, '<br>');
                html = `<div class="chat-bubble chat-user"><strong>${escapeHtml(t('meLabel'))}</strong><br>${safeMsg}${attachHtml}</div>`;
            } else if (type === 'error') {
                const safeErr = escapeHtml(evt.message).replace(/\n/g, '<br>');
                html = `<div class="chat-bubble chat-ai" style="color:#e74c3c;"><strong>${escapeHtml(t('sysPromptLabel'))}</strong><br>${safeErr}</div>`;
            }
            if (html) {
                el.insertAdjacentHTML('beforeend', html);
                requestAnimationFrame(() => scrollLogsToBottom(el));
            }
        }
        return evt;
    }

    function scrollLogsToBottom(el) {
        const parent = el?.parentElement;
        if (!parent) return;
        if (parent.scrollHeight > parent.clientHeight) {
            parent.scrollTop = parent.scrollHeight;
            return;
        }
        const sidebar = el.closest?.('#ai-sidebar');
        if (sidebar && sidebar.scrollHeight > sidebar.clientHeight) {
            sidebar.scrollTop = sidebar.scrollHeight;
        }
    }

    // =========================================================================
    // 2. 界面外壳控制器 (语言、主题、模式、缩放、代理)
    // =========================================================================
    function syncLanguageSelector(langSelect, curLang) {
        if (!langSelect) return;
        const locales = Array.isArray(SUPPORTED_LOCALES) ? SUPPORTED_LOCALES : [];
        if (locales.length > 0) {
            const curCodes = Array.from(langSelect.options || []).map(o => o.value).join(',');
            const nextCodes = locales.map(l => l.code).join(',');
            if (curCodes !== nextCodes) {
                langSelect.innerHTML = '';
                locales.forEach(l => {
                    const opt = document.createElement('option');
                    opt.value = l.code;
                    opt.textContent = l.label;
                    langSelect.appendChild(opt);
                });
            }
        }
        if (langSelect.value !== curLang) {
            langSelect.value = curLang;
        }
    }

    function applyLanguageUI() {
        const AppState = getAppState();
        const curLang = normalizeAppLanguage(AppState?.lang || root.OSA?.core?.detectBrowserLang?.() || 'en');
        if (document.documentElement) {
            document.documentElement.lang = getLocaleBcp47(curLang);
        }

        syncLanguageSelector(document.getElementById('lang-select'), curLang);

        document.querySelectorAll('[data-i18n]').forEach(el => {
            const key = el.getAttribute('data-i18n');
            if (key) el.textContent = t(key);
        });
        document.querySelectorAll('[data-i18n-html]').forEach(el => {
            const key = el.getAttribute('data-i18n-html');
            if (key) el.innerHTML = t(key);
        });
        document.querySelectorAll('[data-i18n-prompt]').forEach(el => {
            const key = el.getAttribute('data-i18n-prompt');
            if (key) el.setAttribute('data-prompt', t(key));
        });
        document.querySelectorAll('[data-i18n-placeholder]').forEach(el => {
            const key = el.getAttribute('data-i18n-placeholder');
            if (key) el.setAttribute('placeholder', t(key));
        });
        document.querySelectorAll('[data-i18n-title]').forEach(el => {
            const key = el.getAttribute('data-i18n-title');
            if (!key) return;
            const label = t(key);
            if (el.hasAttribute('data-tooltip')) {
                el.setAttribute('data-tooltip', label);
                el.setAttribute('aria-label', label);
            } else {
                el.setAttribute('title', label);
            }
        });

        const odinInst = root.OdinSheet?.getInstance?.();
        if (odinInst && typeof odinInst.setLanguage === 'function') {
            odinInst.setLanguage(curLang);
        }

        if (typeof renderSyncConflictBanner === 'function') {
            renderSyncConflictBanner(root.OSA?.state?.CrossTabSync?.getConflict?.() || null);
        }
        if (typeof renderModelProfiles === 'function') {
            renderModelProfiles();
        }
    }

    let _langSwitchSeq = 0;
    async function changeLanguage(lang) {
        const target = normalizeAppLanguage(lang);
        const seq = ++_langSwitchSeq;
        if (typeof loadLocale === 'function') {
            try {
                await loadLocale(target);
            } catch (err) {
                console.warn('[changeLanguage] Failed to load locale pack, falling back to en:', target, err);
            }
        }
        if (seq !== _langSwitchSeq) return;
        const AppState = getAppState();
        AppState.lang = target;
        AppState.langManuallySelected = true;
        applyLanguageUI();
        getSaveAIConfig()();
    }

    const CUSTOM_THEME_CSS_VARS = [
        '--bg-color',
        '--panel-bg',
        '--surface-card',
        '--surface-subtle',
        '--surface-hover',
        '--text-color',
        '--text-secondary',
        '--text-muted',
        '--border-color',
        '--border-strong',
        '--input-bg',
        '--btn-bg',
        '--btn-hover',
        '--accent-text',
        '--btn-soft',
        '--focus-ring',
        '--log-bg',
        '--code-bg',
        '--code-text',
        '--code-accent',
        '--scrollbar-bg',
        '--scrollbar-track',
        '--grid-bg',
        '--grid-line',
        '--grid-header-bg',
        '--grid-header-text',
        '--grid-text',
        '--grid-link',
        '--grid-border-default',
        '--sheet-tint'
    ];

    const PRESET_THEME_HUES = {
        blue: 252,
        green: 152,
        yellow: 72,
        purple: 300,
        pink: 355,
        orange: 42
    };

    const CUSTOM_SUN_SVG = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="5"/><line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/><line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/></svg>';
    const CUSTOM_MOON_SVG = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>';

    function normalizeHue(rawHue, fallback = 252) {
        const n = Number(rawHue);
        if (!Number.isFinite(n)) return fallback;
        // 保留完整的 [0, 360] 端点，避免从 359° 拖到 360° 时滑杆跳回 0°
        return Math.max(0, Math.min(360, Math.round(n)));
    }

    function oklchToLinearSrgb(L, C, H) {
        const hr = (H * Math.PI) / 180;
        const a = C * Math.cos(hr);
        const b = C * Math.sin(hr);
        const l_ = L + 0.3963377774 * a + 0.2158037573 * b;
        const m_ = L - 0.1055613458 * a - 0.0638541728 * b;
        const s_ = L - 0.0894841775 * a - 1.2914855480 * b;
        const l = l_ * l_ * l_;
        const m = m_ * m_ * m_;
        const s = s_ * s_ * s_;
        return [
            +4.0767416621 * l - 3.3077115913 * m + 0.2309699292 * s,
            -1.2684380046 * l + 2.6097574011 * m - 0.3413193965 * s,
            -0.0041960863 * l - 0.7034186147 * m + 1.7076147010 * s
        ];
    }

    function oklchToRgb(L, C, H) {
        const inGamut = (r, g, b) => r >= -1e-4 && r <= 1.0001 && g >= -1e-4 && g <= 1.0001 && b >= -1e-4 && b <= 1.0001;
        let [r, g, b] = oklchToLinearSrgb(L, C, H);
        if (!inGamut(r, g, b)) {
            let lo = 0;
            let hi = C;
            for (let i = 0; i < 14; i++) {
                const mid = (lo + hi) * 0.5;
                const [rr, gg, bb] = oklchToLinearSrgb(L, mid, H);
                if (inGamut(rr, gg, bb)) lo = mid;
                else hi = mid;
            }
            [r, g, b] = oklchToLinearSrgb(L, lo, H);
        }
        const gamma = (u) => {
            const c = Math.max(0, Math.min(1, u));
            return c <= 0.0031308 ? 12.92 * c : 1.055 * Math.pow(c, 1 / 2.4) - 0.055;
        };
        return [
            Math.round(gamma(r) * 255),
            Math.round(gamma(g) * 255),
            Math.round(gamma(b) * 255)
        ];
    }

    function oklchToHex(L, C, H) {
        const [r, g, b] = oklchToRgb(L, C, H);
        const h2 = (v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0');
        return `#${h2(r)}${h2(g)}${h2(b)}`;
    }

    function oklchToRgba(L, C, H, alpha) {
        const [r, g, b] = oklchToRgb(L, C, H);
        return `rgba(${r}, ${g}, ${b}, ${alpha})`;
    }

    function buildCustomThemePalette(rawHue, rawMode = 'light') {
        const displayHue = normalizeHue(rawHue, 252);
        const h = displayHue % 360;
        const mode = rawMode === 'dark' ? 'dark' : 'light';

        if (mode === 'dark') {
            const bgColor = oklchToHex(0.185, 0.009, h);
            const panelBg = oklchToHex(0.215, 0.011, h);
            const surfaceCard = oklchToHex(0.256, 0.012, h);
            const textColor = oklchToHex(0.945, 0.007, h);
            const btnBg = oklchToHex(0.55, 0.122, h);
            const accentText = oklchToHex(0.74, 0.120, h);
            const trackBg = oklchToHex(0.195, 0.009, h);
            return {
                hue: displayHue,
                mode: 'dark',
                '--bg-color': bgColor,
                '--panel-bg': panelBg,
                '--surface-card': surfaceCard,
                '--surface-subtle': oklchToRgba(0.94, 0.009, h, 0.06),
                '--surface-hover': oklchToRgba(0.94, 0.009, h, 0.10),
                '--text-color': textColor,
                '--text-secondary': oklchToHex(0.745, 0.012, h),
                '--text-muted': oklchToHex(0.575, 0.012, h),
                '--border-color': oklchToHex(0.292, 0.013, h),
                '--border-strong': oklchToHex(0.370, 0.016, h),
                '--input-bg': oklchToHex(0.19, 0.009, h),
                '--btn-bg': btnBg,
                '--btn-hover': oklchToHex(0.61, 0.122, h),
                '--accent-text': accentText,
                '--btn-soft': oklchToRgba(0.60, 0.122, h, 0.19),
                '--focus-ring': oklchToRgba(0.60, 0.122, h, 0.29),
                '--log-bg': oklchToHex(0.236, 0.012, h),
                '--code-bg': bgColor,
                '--code-text': oklchToHex(0.925, 0.009, h),
                '--code-accent': accentText,
                '--scrollbar-bg': oklchToRgba(0.92, 0.012, h, 0.21),
                '--scrollbar-track': trackBg,
                '--grid-bg': oklchToHex(0.20, 0.009, h),
                '--grid-line': oklchToHex(0.282, 0.012, h),
                '--grid-header-bg': oklchToHex(0.226, 0.011, h),
                '--grid-header-text': oklchToHex(0.655, 0.014, h),
                '--grid-text': textColor,
                '--grid-link': accentText,
                '--grid-border-default': oklchToHex(0.47, 0.016, h),
                '--sheet-tint': 'transparent'
            };
        }

        const gridBg = oklchToHex(0.988, 0.0065, h);
        const textColor = oklchToHex(0.24, 0.028, h);
        const btnBg = oklchToHex(0.505, 0.124, h);
        const accentText = oklchToHex(0.47, 0.124, h);
        return {
            hue: displayHue,
            mode: 'light',
            '--bg-color': gridBg,
            '--panel-bg': oklchToHex(0.957, 0.017, h),
            '--surface-card': '#ffffff',
            '--surface-subtle': oklchToRgba(0.24, 0.028, h, 0.05),
            '--surface-hover': oklchToRgba(0.24, 0.028, h, 0.088),
            '--text-color': textColor,
            '--text-secondary': oklchToHex(0.43, 0.028, h),
            '--text-muted': oklchToHex(0.57, 0.022, h),
            '--border-color': oklchToHex(0.880, 0.022, h),
            '--border-strong': oklchToHex(0.805, 0.028, h),
            '--input-bg': '#ffffff',
            '--btn-bg': btnBg,
            '--btn-hover': oklchToHex(0.445, 0.124, h),
            '--accent-text': accentText,
            '--btn-soft': oklchToRgba(0.505, 0.124, h, 0.115),
            '--focus-ring': oklchToRgba(0.505, 0.124, h, 0.22),
            '--log-bg': '#ffffff',
            '--code-bg': oklchToHex(0.962, 0.014, h),
            '--code-text': textColor,
            '--code-accent': accentText,
            '--scrollbar-bg': oklchToRgba(0.505, 0.124, h, 0.23),
            '--scrollbar-track': gridBg,
            '--grid-bg': gridBg,
            '--grid-line': oklchToHex(0.905, 0.014, h),
            '--grid-header-bg': oklchToHex(0.968, 0.012, h),
            '--grid-header-text': oklchToHex(0.54, 0.022, h),
            '--grid-text': oklchToHex(0.23, 0.026, h),
            '--grid-link': accentText,
            '--grid-border-default': textColor,
            '--sheet-tint': 'transparent'
        };
    }

    function syncCustomThemeModeButton(mode) {
        const btn = typeof document !== 'undefined' ? document.getElementById('custom-theme-mode-btn') : null;
        if (!btn) return;
        const isDark = mode === 'dark';
        btn.innerHTML = isDark ? CUSTOM_SUN_SVG : CUSTOM_MOON_SVG;
        btn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
    }

    function setCustomThemeBarOpen(open) {
        const bar = typeof document !== 'undefined' ? document.getElementById('custom-theme-bar') : null;
        const isOpen = Boolean(open);
        if (bar) {
            bar.classList.toggle('is-visible', isOpen);
            bar.setAttribute('aria-hidden', isOpen ? 'false' : 'true');
        }
    }

    function resolveDefaultTheme() {
        try {
            if (typeof window !== 'undefined' && typeof window.matchMedia === 'function') {
                return window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'blue';
            }
        } catch (_) {}
        return 'blue';
    }

    function normalizeThemeName(rawTheme) {
        if (!rawTheme) return resolveDefaultTheme();
        if (rawTheme === 'warm-dark') return 'dark';
        return rawTheme;
    }

    function applyTheme(theme, customHue, { openSlider, customMode } = {}) {
        const AppState = getAppState();
        const resolvedTheme = normalizeThemeName(theme);
        AppState.theme = resolvedTheme;

        const slider = typeof document !== 'undefined' ? document.getElementById('custom-theme-hue') : null;
        const readout = typeof document !== 'undefined' ? document.getElementById('custom-theme-readout') : null;
        const themeSel = typeof document !== 'undefined' ? document.getElementById('theme-select') : null;
        if (themeSel && themeSel.value !== resolvedTheme) {
            themeSel.value = resolvedTheme;
        }

        const metaTheme = (typeof document !== 'undefined' && typeof document.querySelector === 'function')
            ? document.querySelector('meta[name="theme-color"]')
            : null;

        if (resolvedTheme === 'custom') {
            const h = normalizeHue(customHue !== undefined ? customHue : AppState.customThemeHue, 252);
            const resolvedMode = (customMode !== undefined ? customMode : AppState.customThemeMode) === 'dark' ? 'dark' : 'light';
            AppState.customThemeHue = h;
            AppState.customThemeMode = resolvedMode;
            const palette = buildCustomThemePalette(h, resolvedMode);
            if (typeof document !== 'undefined' && document.body) {
                CUSTOM_THEME_CSS_VARS.forEach((varName) => {
                    document.body.style?.setProperty?.(varName, palette[varName]);
                    document.documentElement?.style?.setProperty?.(varName, palette[varName]);
                });
                document.body.setAttribute('data-custom-hue', String(h));
                document.body.setAttribute('data-custom-mode', resolvedMode);
                document.body.setAttribute('data-theme', 'custom');
                document.documentElement?.setAttribute?.('data-custom-mode', resolvedMode);
                document.documentElement?.setAttribute?.('data-theme', 'custom');
            }
            if (metaTheme) {
                metaTheme.setAttribute('content', palette['--panel-bg'] || '#edf3fa');
            }
            if (slider && String(slider.value) !== String(h)) slider.value = String(h);
            if (readout && document.activeElement !== readout) {
                if ('value' in readout) readout.value = String(h);
                else readout.textContent = `${h}°`;
            }
            syncCustomThemeModeButton(resolvedMode);
            if (typeof openSlider === 'boolean') {
                setCustomThemeBarOpen(openSlider);
            }
            if (typeof root.odinsheet?.render === 'function') {
                root.odinsheet.render();
            }
            root.OSA?.charts?.ChartService?.refreshDataSilent?.();
            return palette;
        }

        if (metaTheme) {
            const themeColorMap = {
                dark: '#1e1e1c',
                blue: '#edf3fa',
                green: '#ecf5ef',
                yellow: '#f8f2e4',
                purple: '#f3eef9',
                pink: '#f8eef2',
                orange: '#f9f0e8',
                light: '#f7f9fb'
            };
            metaTheme.setAttribute('content', themeColorMap[resolvedTheme] || '#edf3fa');
        }

        if (typeof document !== 'undefined' && document.body) {
            CUSTOM_THEME_CSS_VARS.forEach((varName) => {
                document.body.style?.removeProperty?.(varName);
                document.documentElement?.style?.removeProperty?.(varName);
            });
            document.body.removeAttribute?.('data-custom-hue');
            document.body.removeAttribute?.('data-custom-mode');
            document.body.setAttribute('data-theme', resolvedTheme);
            document.documentElement?.removeAttribute?.('data-custom-mode');
            document.documentElement?.setAttribute?.('data-theme', resolvedTheme);
        }
        setCustomThemeBarOpen(false);
        if (typeof root.odinsheet?.render === 'function') {
            root.odinsheet.render();
        }
        root.OSA?.charts?.ChartService?.refreshDataSilent?.();
        return null;
    }

    function changeTheme(theme) {
        const AppState = getAppState();
        const prevTheme = AppState.theme;
        AppState.themeManuallySelected = true;
        let nextHue = AppState.customThemeHue;
        let nextMode = AppState.customThemeMode === 'dark' ? 'dark' : 'light';
        if (theme === 'custom' && prevTheme !== 'custom') {
            if (nextHue === undefined || nextHue === null || isNaN(nextHue)) {
                nextHue = PRESET_THEME_HUES[prevTheme] ?? 252;
            }
            if (prevTheme === 'dark') {
                nextMode = 'dark';
            }
        }
        applyTheme(theme, nextHue, { openSlider: theme === 'custom', customMode: nextMode });
        getSaveAIConfig()();
    }

    function updateCustomThemeHue(hue, { persistNow = false } = {}) {
        const AppState = getAppState();
        const h = normalizeHue(hue, AppState.customThemeHue ?? 252);
        applyTheme('custom', h, { openSlider: true, customMode: AppState.customThemeMode });
        if (persistNow) {
            getSaveAIConfig()();
        } else {
            getDebouncedSaveAIConfig()();
        }
    }

    function toggleCustomThemeMode() {
        const AppState = getAppState();
        const nextMode = AppState.customThemeMode === 'dark' ? 'light' : 'dark';
        applyTheme('custom', AppState.customThemeHue ?? 252, { openSlider: true, customMode: nextMode });
        getSaveAIConfig()();
    }

    function switchTab(tabName) {
        const validTabs = ['code', 'chat', 'guide'];
        const activeTab = validTabs.includes(tabName) ? tabName : 'code';
        document.querySelectorAll('.sidebar-footer .tab-btn').forEach(b => {
            b.classList.toggle('active', b.dataset.tab === activeTab);
        });
        document.querySelectorAll('.tab-content').forEach(c => {
            c.classList.toggle('active', c.id === `tab-${activeTab}`);
        });
        const AppState = getAppState();
        AppState.currentTab = activeTab;
        AppState.currentMode = activeTab;
        if (typeof getSaveAIConfig === 'function') {
            getSaveAIConfig()();
        }
    }

    function collapseConfigPanel() {
        const panel = document.getElementById('config-panel');
        if (panel) panel.open = false;
    }

    function scheduleGridResize() {
        const doResize = () => {
            if (typeof root.odinsheet?.resize === 'function') {
                root.odinsheet.resize();
            }
        };
        if (typeof requestAnimationFrame === 'function') {
            requestAnimationFrame(doResize);
        } else {
            doResize();
        }
        setTimeout(doResize, 260);
    }

    const MOBILE_VIEWPORT_MQ = '(max-width: 768px), (max-width: 900px) and (pointer: coarse), (max-height: 540px) and (pointer: coarse)';

    function isMobileViewport() {
        try {
            if (typeof window === 'undefined') return false;
            if (typeof window.matchMedia === 'function') {
                return window.matchMedia(MOBILE_VIEWPORT_MQ).matches;
            }
            return Number(window.innerWidth || 0) > 0 && window.innerWidth <= 768;
        } catch (_) {
            return false;
        }
    }

    function setSidebarCollapsed(collapsed, { persist = true } = {}) {
        const sidebar = typeof document !== 'undefined' ? document.getElementById('ai-sidebar') : null;
        const AppState = getAppState();
        const shouldCollapse = Boolean(collapsed);
        AppState.sidebarCollapsed = shouldCollapse;
        if (sidebar) {
            if (shouldCollapse && sidebar.classList.contains('maximized')) {
                sidebar.classList.remove('maximized');
                document.body?.classList?.remove('agent-maximized');
            }
            sidebar.classList.toggle('collapsed', shouldCollapse);
        }
        if (typeof document !== 'undefined' && document.body) {
            document.body.classList?.toggle('agent-collapsed', shouldCollapse);
        }
        scheduleGridResize();
        if (persist) {
            getSaveAIConfig()();
        }
    }

    function toggleSidebarCollapse() {
        const sidebar = typeof document !== 'undefined' ? document.getElementById('ai-sidebar') : null;
        const isCollapsed = sidebar
            ? (sidebar.classList.contains('collapsed') || Boolean(document.body?.classList?.contains('agent-collapsed')))
            : Boolean(getAppState().sidebarCollapsed);
        setSidebarCollapsed(!isCollapsed, { persist: !isMobileViewport() });
    }

    const EXPAND_ICON_SVG = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" y1="3" x2="14" y2="10"/><line x1="3" y1="21" x2="10" y2="14"/></svg>';
    const COLLAPSE_ICON_SVG = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" y1="10" x2="21" y2="3"/><line x1="3" y1="21" x2="10" y2="14"/></svg>';
    const ANALYST_LENS_ICON_SVG = '<svg class="chat-ai-icon" width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M2.2 12C5.1 7.1 8.4 5 12 5s6.9 2.1 9.8 7c-2.9 4.9-6.2 7-9.8 7s-6.9-2.1-9.8-7Z" fill="currentColor" fill-opacity="0.09" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/><circle cx="12" cy="12" r="3.2" stroke="currentColor" stroke-width="1.65"/><circle cx="12" cy="12" r="1.15" fill="currentColor"/></svg>';

    function renderAnalystBubble(bodyHtml, isHistory = false, bodyI18nKey = '') {
        const meta = isHistory ? '<span class="log-time">[History]</span>' : '';
        const bodyAttr = bodyI18nKey ? ` data-i18n="${bodyI18nKey}"` : '';
        return `<div class="chat-bubble chat-ai"><div class="chat-ai-head"><span class="chat-ai-author">${ANALYST_LENS_ICON_SVG}<span data-i18n="aiAnalyst">${escapeHtml(t('aiAnalyst'))}</span></span>${meta}</div><div class="markdown-body"${bodyAttr}>${bodyHtml}</div></div>`;
    }

    function toggleSidebarMax() {
        const sidebar = document.getElementById('ai-sidebar');
        if (!sidebar) return;
        const willMax = !sidebar.classList.contains('maximized');
        if (willMax && sidebar.classList.contains('collapsed')) {
            setSidebarCollapsed(false, { persist: false });
        }
        sidebar.classList.toggle('maximized', willMax);
        document.body.classList.toggle('agent-maximized', willMax);
        const btnMax = document.getElementById('btn-maximize');
        if (btnMax) {
            btnMax.innerHTML = willMax ? COLLAPSE_ICON_SVG : EXPAND_ICON_SVG;
            btnMax.setAttribute('aria-pressed', willMax ? 'true' : 'false');
        }
        if (willMax) {
            collapseConfigPanel();
        }
    }

    function updateConfigSummaryPill() {
        const pill = typeof document !== 'undefined' ? document.getElementById('config-summary-pill') : null;
        if (!pill) return;
        const baseUrl = String(document.getElementById('ai-baseurl')?.value || '').trim();
        const modelSel = document.getElementById('ai-models');
        const model = modelSel ? String(modelSel.value || '').trim() : '';
        let host = '';
        if (baseUrl) {
            try {
                host = new URL(baseUrl).host;
            } catch (_) {
                host = baseUrl.replace(/^https?:\/\//i, '').split('/')[0];
            }
        }
        const shortModel = model && model.includes('/') ? model.slice(model.lastIndexOf('/') + 1) : model;
        const label = shortModel || host || '127.0.0.1';
        pill.textContent = label;
        pill.classList.toggle('is-ready', Boolean(model));
        pill.setAttribute('title', host ? `${host}${model ? ' · ' + model : ''}` : (model || label));
    }

    function updateSelectionBadge(coordStr, sheetName) {
        const badge = typeof document !== 'undefined' ? document.getElementById('ai-selection-badge') : null;
        if (!badge) return;
        let text = typeof coordStr === 'string' ? coordStr.trim() : '';
        if (!text && root.odinsheet?.selection) {
            const sel = root.odinsheet.selection;
            if (Number.isInteger(sel.r0) && Number.isInteger(sel.c0) && Number.isInteger(sel.r1) && Number.isInteger(sel.c1)) {
                const sr0 = Math.min(sel.r0, sel.r1);
                const sr1 = Math.max(sel.r0, sel.r1);
                const sc0 = Math.min(sel.c0, sel.c1);
                const sc1 = Math.max(sel.c0, sel.c1);
                const startA1 = `${colIdxToLetter(sc0)}${sr0 + 1}`;
                const endA1 = `${colIdxToLetter(sc1)}${sr1 + 1}`;
                text = (sr0 === sr1 && sc0 === sc1) ? startA1 : `${startA1}:${endA1}`;
            }
        }
        const useSelEl = document.getElementById('ai-use-selection');
        const isChecked = Boolean(useSelEl?.checked);
        badge.textContent = text;
        badge.hidden = !isChecked || !text;
        const label = badge.closest('label');
        if (label) {
            const activeSheet = sheetName || root.odinsheet?.getActiveSheet?.()?.name || '';
            const fullRef = activeSheet && text ? `${activeSheet}!${text}` : text;
            const titleText = t('selectionOnly');
            label.setAttribute('title', isChecked && fullRef ? `${titleText} (${fullRef})` : titleText);
        }
    }

    function toggleInputExpand(forceState) {
        const layout = document.querySelector('.input-layout');
        const btnExpand = document.getElementById('btn-expand-input');
        const inputEl = document.getElementById('ai-input');
        if (!layout || !btnExpand) return;

        const isExpanded = layout.classList.contains('expanded');
        const shouldExpand = typeof forceState === 'boolean' ? forceState : !isExpanded;
        if (shouldExpand === isExpanded) return;

        layout.classList.toggle('expanded', shouldExpand);
        btnExpand.innerHTML = shouldExpand ? COLLAPSE_ICON_SVG : EXPAND_ICON_SVG;
        const titleKey = shouldExpand ? 'btnRestoreTitle' : 'btnExpandTitle';
        btnExpand.setAttribute('data-i18n-title', titleKey);
        btnExpand.setAttribute('title', t(titleKey));

        if (shouldExpand && inputEl) {
            inputEl.focus();
        }
    }

    function toggleProxyInput() {
        const check = document.getElementById('ai-useproxy');
        const input = document.getElementById('ai-proxy-url');
        if (check && input) {
            input.style.display = check.checked ? 'block' : 'none';
        }
    }

    function setPromptMode(mode, silent = false) {
        const AppState = getAppState();
        AppState.promptMode = mode;
        const customPromptBox = document.getElementById('ai-custom-prompt-box');
        document.querySelectorAll('[data-action="set-prompt-mode"]').forEach(btn => {
            btn.classList.toggle('active', btn.getAttribute('data-mode') === mode);
        });
        if (customPromptBox) {
            customPromptBox.style.display = (mode === 'custom') ? 'flex' : 'none';
        }
        if (!silent) getSaveAIConfig()();
    }

    function clearChatMemory() {
        const AppState = getAppState();
        AppState.chatHistory = [];
        AppState.codeHistory = [];
        diffOverflowStore.clear();
        const agentLogsEl = document.getElementById('agent-logs');
        const chatLogsEl = document.getElementById('chat-logs');
        if (agentLogsEl) agentLogsEl.innerHTML = `<div class="log-status-line"><span class="log-status-dot"></span><span data-i18n="termCleared">${escapeHtml(t('termCleared'))}</span></div>`;
        if (chatLogsEl) chatLogsEl.innerHTML = renderAnalystBubble(escapeHtml(t('chatCleared')), false, 'chatCleared');
        getSnapshotManager()?.markDirty?.();
        (root.OSA?.state?.debouncedAutoSave || root.debouncedAutoSave)?.();
        log(t('termCleared'), 'info', { stage: 'SYSTEM', silentUI: true });
    }

    // =========================================================================
    // 3. 文件附件与视觉预览 (previewFile, clearFile)
    // =========================================================================
    function attachFileToAI(file) {
        if (!file) return false;

        const AppState = getAppState();
        const ext = (String(file.name || '').split('.').pop() || '').toLowerCase();
        const isImage = Boolean(
            (typeof file.type === 'string' && file.type.startsWith('image/')) ||
            /^(png|jpe?g|webp|gif|bmp|svg|ico|avif)$/.test(ext)
        );
        const reader = new FileReader();

        reader.onload = (e) => {
            AppState.currentFile = {
                name: file.name,
                isImage,
                data: e.target.result
            };

            const previewContainer = document.getElementById('image-preview-container');
            const imgPreview = document.getElementById('image-preview');
            const filePreviewName = document.getElementById('file-preview-name');

            if (previewContainer) {
                previewContainer.style.display = 'flex';
                if (isImage && imgPreview) {
                    imgPreview.src = e.target.result;
                    imgPreview.style.display = 'block';
                    if (filePreviewName) filePreviewName.style.display = 'none';
                } else if (filePreviewName) {
                    filePreviewName.textContent = file.name;
                    filePreviewName.style.display = 'inline';
                    if (imgPreview) imgPreview.style.display = 'none';
                }
            }
        };

        if (isImage) {
            reader.readAsDataURL(file);
        } else {
            reader.readAsText(file);
        }
        return true;
    }

    function previewFile(event) {
        const file = event.target?.files?.[0];
        if (!file) return;
        attachFileToAI(file);
    }

    function isExternalFileDrag(event) {
        const dt = event?.dataTransfer;
        if (!dt) return false;
        const types = dt.types;
        if (!types) return false;
        if (typeof types.includes === 'function') {
            return types.includes('Files');
        }
        if (typeof types.contains === 'function') {
            return types.contains('Files');
        }
        try {
            return Array.from(types).includes('Files');
        } catch (_) {
            return false;
        }
    }

    function classifyDroppedFile(file) {
        if (!file || !file.name) return 'unsupported';
        const ext = (String(file.name).split('.').pop() || '').toLowerCase();
        const isImage = Boolean(
            (typeof file.type === 'string' && file.type.startsWith('image/')) ||
            /^(png|jpe?g|webp|gif|bmp|svg|avif)$/.test(ext)
        );
        if (isImage) return 'attachment';
        const isSheetFn = root.OSA?.adapter?.isSpreadsheetFileName;
        if (typeof isSheetFn === 'function' ? isSheetFn(file.name) : /^(xlsx|xlsm|xlsb|xls|numbers|ods|csv|tsv|txt|json)$/.test(ext)) {
            return 'spreadsheet';
        }
        if (ext === 'md' || ext === 'markdown') return 'attachment';
        return 'unsupported';
    }

    async function handleDroppedFiles(fileList) {
        const files = Array.from(fileList || []).filter(Boolean);
        if (files.length === 0) return { handled: false, kind: 'empty' };

        const AppState = getAppState();
        if (AppState.isRunning) {
            log(t('dropBusyHint'), 'info', { stage: 'SYSTEM' });
            return { handled: false, kind: 'busy' };
        }

        const sheetFile = files.find(f => classifyDroppedFile(f) === 'spreadsheet');
        if (sheetFile) {
            if (root.OSA?.adapter?.importFile) {
                await root.OSA.adapter.importFile(sheetFile);
            }
            return { handled: true, kind: 'spreadsheet', file: sheetFile };
        }

        const attachFile = files.find(f => classifyDroppedFile(f) === 'attachment');
        if (attachFile) {
            attachFileToAI(attachFile);
            const inputEl = document.getElementById('ai-input');
            if (inputEl && typeof inputEl.focus === 'function') {
                inputEl.focus();
            }
            return { handled: true, kind: 'attachment', file: attachFile };
        }

        const first = files[0];
        const ext = (String(first?.name || '').split('.').pop() || '').toLowerCase();
        if (typeof alert === 'function') {
            alert(t('importUnsupportedExt', { ext: ext || '?' }));
        }
        return { handled: false, kind: 'unsupported', file: first };
    }

    function ensureDropOverlay() {
        if (typeof document === 'undefined' || !document.body) return null;
        let overlay = document.getElementById('osa-drop-overlay');
        if (!overlay) {
            overlay = document.createElement('div');
            overlay.id = 'osa-drop-overlay';
            overlay.className = 'osa-drop-overlay';
            overlay.setAttribute('aria-hidden', 'true');
            overlay.innerHTML = `
                <div class="osa-drop-card">
                    <div class="osa-drop-icon">
                        <svg width="34" height="34" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                            <polyline points="7 10 12 15 17 10"/>
                            <line x1="12" y1="15" x2="12" y2="3"/>
                        </svg>
                    </div>
                    <div class="osa-drop-title" data-i18n="dropOverlayTitle">${escapeHtml(t('dropOverlayTitle'))}</div>
                    <div class="osa-drop-subtitle" data-i18n="dropOverlaySubtitle">${escapeHtml(t('dropOverlaySubtitle'))}</div>
                </div>
            `;
            document.body.appendChild(overlay);
        }
        return overlay;
    }

    let globalFileDropInitialized = false;
    function initGlobalFileDropZone() {
        if (globalFileDropInitialized || typeof document === 'undefined') return;
        globalFileDropInitialized = true;

        let dragDepth = 0;

        const showOverlay = () => {
            const overlay = ensureDropOverlay();
            if (!overlay) return;
            const titleEl = overlay.querySelector('[data-i18n="dropOverlayTitle"]');
            const subEl = overlay.querySelector('[data-i18n="dropOverlaySubtitle"]');
            if (titleEl) titleEl.textContent = t('dropOverlayTitle');
            if (subEl) subEl.textContent = t('dropOverlaySubtitle');
            overlay.classList.add('is-visible');
            overlay.setAttribute('aria-hidden', 'false');
        };

        const hideOverlay = () => {
            dragDepth = 0;
            const overlay = document.getElementById('osa-drop-overlay');
            if (overlay) {
                overlay.classList.remove('is-visible');
                overlay.setAttribute('aria-hidden', 'true');
            }
        };

        document.addEventListener('dragenter', (e) => {
            if (!isExternalFileDrag(e)) return;
            e.preventDefault();
            dragDepth += 1;
            showOverlay();
        });

        document.addEventListener('dragover', (e) => {
            if (!isExternalFileDrag(e)) return;
            e.preventDefault();
            if (e.dataTransfer) {
                e.dataTransfer.dropEffect = 'copy';
            }
            showOverlay();
        });

        document.addEventListener('dragleave', (e) => {
            if (!isExternalFileDrag(e)) return;
            dragDepth = Math.max(0, dragDepth - 1);
            if (dragDepth === 0 || (e.clientX <= 0 && e.clientY <= 0)) {
                hideOverlay();
            }
        });

        document.addEventListener('drop', (e) => {
            if (!isExternalFileDrag(e)) return;
            e.preventDefault();
            hideOverlay();
            const files = e.dataTransfer?.files;
            if (files && files.length > 0) {
                handleDroppedFiles(files);
            }
        });

        if (typeof window !== 'undefined') {
            window.addEventListener('blur', hideOverlay);
        }
        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape' || e.key === 'Esc') hideOverlay();
        });
    }

    function clearFile() {
        const AppState = getAppState();
        AppState.currentFile = null;
        const fileInput = document.getElementById('ai-vision-upload');
        if (fileInput) fileInput.value = '';
        const previewContainer = document.getElementById('image-preview-container');
        if (previewContainer) previewContainer.style.display = 'none';
    }

    // =========================================================================
    // 4. 模态框浮层拖拽引擎 (统一委派至 OSA.core.makeDraggable)
    // =========================================================================
    function bindFloatingPanelDrag(panelId, headerId) {
        const panel = document.getElementById(panelId);
        const header = document.getElementById(headerId);
        if (panel && header) makeDraggable(panel, header);
    }

    // =========================================================================
    // 5. 数据透视表全功能四象限 UI (Pivot Table Builder)
    // =========================================================================
    const PivotBuilderState = {
        sourceSheet: '',
        headers: [],
        uniqueValuesMap: {},
        rows: [],
        columns: [],
        values: [],
        filters: [],
        dragPayload: null
    };

    function openPivotBuilder(config) {
        closeChartInspector();
        const modal = document.getElementById('agent-pivot-modal');
        if (!modal) return;
        modal.style.display = 'flex';
        bindFloatingPanelDrag('agent-pivot-modal', 'pvt-drag-header');

        const sourceSelect = document.getElementById('pvt-source-sheet');
        const sheets = root.odinsheet?.getSheets?.() || [];
        const bySourceId = config?.sourceSheetId
            ? sheets.find(s => String(s.id) === String(config.sourceSheetId))
            : null;
        const targetSourceName = bySourceId?.name || config?.sourceSheet || (root.odinsheet?.getActiveSheet()?.name);
        if (sourceSelect && root.odinsheet) {
            sourceSelect.innerHTML = '';
            root.odinsheet.getSheets().forEach(s => {
                sourceSelect.add(new Option(s.name, s.name, s.name === targetSourceName));
            });
            if (targetSourceName) {
                sourceSelect.value = targetSourceName;
            }
        }
        renderPivotBuilderFields(sourceSelect?.value);

        if (config && typeof config === 'object') {
            if (Array.isArray(config.rows)) PivotBuilderState.rows = [...config.rows];
            if (Array.isArray(config.columns)) PivotBuilderState.columns = [...config.columns];
            if (Array.isArray(config.values)) PivotBuilderState.values = JSON.parse(JSON.stringify(config.values));
            if (Array.isArray(config.filters)) PivotBuilderState.filters = JSON.parse(JSON.stringify(config.filters));
            if (config.chartType) {
                const chartTypeEl = document.getElementById('pvt-chart-type');
                if (chartTypeEl) chartTypeEl.value = config.chartType;
            }
            const showChartEl = document.getElementById('pvt-show-chart');
            if (showChartEl) showChartEl.checked = true;
            renderPivotQuadrants();
        }
    }

    function closePivotBuilder() {
        const modal = document.getElementById('agent-pivot-modal');
        if (modal) modal.style.display = 'none';
    }

    function togglePivotBuilder() {
        const modal = document.getElementById('agent-pivot-modal');
        if (!modal) return;
        if (modal.style.display === 'flex') closePivotBuilder();
        else openPivotBuilder();
    }

    function renderPivotBuilderFields(sourceSheetSpec) {
        const sheetSelect = document.getElementById('pvt-source-sheet');
        const sheetName = sourceSheetSpec || (sheetSelect ? sheetSelect.value : '');
        const targetSheet = root.odinsheet?.resolveSheet(sheetName) || root.odinsheet?.getActiveSheet();
        if (!targetSheet) return;

        const sheetChanged = PivotBuilderState.sourceSheet !== targetSheet.name;
        PivotBuilderState.sourceSheet = targetSheet.name;

        const sData = typeof targetSheet.toDataMatrix === 'function'
            ? targetSheet.toDataMatrix()
            : (Array.isArray(targetSheet.data) ? targetSheet.data : []);
        const getLastRowFn = root.getLastDataRow || root.OSA?.apis?.getLastDataRow;
        const lastDataRow = (typeof getLastRowFn === 'function')
            ? getLastRowFn(false, targetSheet)
            : Math.max(0, sData.length - 1);
        const detectH = root.OSA?.apis?.detectHeaderRowIndex || (() => 0);
        const headerRowIdx = detectH(sData, lastDataRow);
        const headerRow = sData[headerRowIdx] || [];
        const getLastColFn = root.getLastDataCol || root.OSA?.apis?.getLastDataCol;
        const maxC = (typeof getLastColFn === 'function')
            ? getLastColFn(targetSheet, lastDataRow)
            : Math.max(0, ...sData.slice(0, lastDataRow + 1).map(r => Array.isArray(r) ? r.length - 1 : 0));

        PivotBuilderState.headers = [];
        PivotBuilderState.uniqueValuesMap = {};
        const pool = document.getElementById('pvt-field-pool');
        if (pool) pool.replaceChildren();
        const calcPills = document.getElementById('pvt-calc-pills');
        if (calcPills) calcPills.replaceChildren();

        for (let c = 0; c <= maxC; c++) {
            const hCell = headerRow[c];
            const rawHeader = getPlainCellText(hCell);
            let isNum = false;
            const uniqueSet = new Set();
            for (let r = headerRowIdx + 1; r <= lastDataRow; r++) {
                const cell = sData[r]?.[c];
                const txt = getPlainCellText(cell);
                if (txt !== '') {
                    uniqueSet.add(txt);
                    if (!isNum && getPlainCellNumber(cell) !== null) isNum = true;
                }
            }

            if (rawHeader === '' && uniqueSet.size === 0) continue;

            const name = rawHeader || `${t('ciColumnFallback').replace('{col}', colIdxToLetter(c))}`;
            PivotBuilderState.headers.push({ index: c, name, isNum });
            PivotBuilderState.uniqueValuesMap[name] = Array.from(uniqueSet).slice(0, 50);

            if (pool) {
                const chip = document.createElement('div');
                chip.className = `pvt-pool-chip${isNum ? ' num' : ''}`;
                chip.draggable = true;
                chip.dataset.fieldName = name;
                chip.dataset.isNum = isNum ? '1' : '0';
                chip.addEventListener('dragstart', e => {
                    const payload = JSON.stringify({ sourceZone: 'pool', name, isNum });
                    if (e.dataTransfer) {
                        e.dataTransfer.setData('application/x-pivot-field', payload);
                        e.dataTransfer.setData('text/plain', name);
                        e.dataTransfer.effectAllowed = 'copyMove';
                    }
                    PivotBuilderState.dragPayload = { sourceZone: 'pool', name, isNum };
                });
                chip.addEventListener('dblclick', () => {
                    addPivotFieldToZone(name, isNum ? 'values' : 'rows');
                });
                chip.appendChild(document.createTextNode(`${name} ${isNum ? '#' : 'Aa'}`));

                const quickBtns = document.createElement('span');
                quickBtns.className = 'pvt-quick-btns';
                const addQuickBtn = (label, targetZone) => {
                    const qbtn = document.createElement('button');
                    qbtn.type = 'button';
                    qbtn.className = 'pvt-qbtn';
                    qbtn.textContent = label;
                    qbtn.addEventListener('click', (ev) => {
                        ev.preventDefault();
                        ev.stopPropagation();
                        addPivotFieldToZone(name, targetZone);
                    });
                    quickBtns.appendChild(qbtn);
                };
                addQuickBtn('+R', 'rows');
                addQuickBtn('+V', 'values');
                chip.appendChild(quickBtns);
                pool.appendChild(chip);
            }

            if (calcPills && isNum) {
                const pill = document.createElement('button');
                pill.type = 'button';
                pill.className = 'pvt-calc-pill';
                pill.textContent = `+ [${name}]`;
                pill.addEventListener('click', () => {
                    const fInput = document.getElementById('pvt-calc-formula');
                    if (!fInput) return;
                    const token = `[${name}]`;
                    const start = typeof fInput.selectionStart === 'number' ? fInput.selectionStart : fInput.value.length;
                    const end = typeof fInput.selectionEnd === 'number' ? fInput.selectionEnd : fInput.value.length;
                    fInput.value = `${fInput.value.slice(0, start)}${token}${fInput.value.slice(end)}`;
                    fInput.focus();
                    validatePivotCalcFormula();
                });
                calcPills.appendChild(pill);
            }
        }

        const inferAgg = root.OSA?.apis?.inferSmartAggType || (() => 'SUM');

        if (sheetChanged) {
            PivotBuilderState.rows = [];
            PivotBuilderState.columns = [];
            PivotBuilderState.values = [];
            PivotBuilderState.filters = [];
            const firstDim = PivotBuilderState.headers.find(h => !h.isNum) || PivotBuilderState.headers[0];
            const firstVal = PivotBuilderState.headers.find(h => h.isNum && h !== firstDim);
            if (firstDim) PivotBuilderState.rows.push(firstDim.name);
            if (firstVal) PivotBuilderState.values.push({ name: firstVal.name, sumtype: inferAgg(firstVal.name, true) });
        }
        renderPivotQuadrants();
    }

    function addPivotFieldToZone(name, zone) {
        const inferAgg = root.OSA?.apis?.inferSmartAggType || (() => 'SUM');
        if (zone === 'values') {
            if (!PivotBuilderState.values.some(v => v.name === name)) {
                const h = PivotBuilderState.headers.find(item => item.name === name);
                const sumtype = inferAgg(name, h ? h.isNum : true);
                PivotBuilderState.values.push({ name, sumtype });
            }
        } else if (zone === 'filters') {
            PivotBuilderState.rows = PivotBuilderState.rows.filter(n => n !== name);
            PivotBuilderState.columns = PivotBuilderState.columns.filter(n => n !== name);
            if (!PivotBuilderState.filters.some(f => (typeof f === 'object' ? f.name : f) === name)) {
                PivotBuilderState.filters.push({ name, value: '__ALL__' });
            }
        } else {
            PivotBuilderState.rows = PivotBuilderState.rows.filter(n => n !== name);
            PivotBuilderState.columns = PivotBuilderState.columns.filter(n => n !== name);
            PivotBuilderState.filters = PivotBuilderState.filters.filter(f => (typeof f === 'object' ? f.name : f) !== name);
            PivotBuilderState[zone].push(name);
        }
        renderPivotQuadrants();
    }

    function removePivotFieldFromZone(zone, index) {
        PivotBuilderState[zone].splice(index, 1);
        renderPivotQuadrants();
    }

    function movePivotFieldOrder(zone, index, delta) {
        const list = PivotBuilderState[zone];
        if (!Array.isArray(list)) return;
        const targetIdx = index + delta;
        if (targetIdx < 0 || targetIdx >= list.length) return;
        const temp = list[index];
        list[index] = list[targetIdx];
        list[targetIdx] = temp;
        renderPivotQuadrants();
    }

    function updatePivotFilterValue(index, val) {
        const item = PivotBuilderState.filters[index];
        if (!item) return;
        if (typeof item === 'object') item.value = val;
        else PivotBuilderState.filters[index] = { name: item, value: val };
    }

    function cyclePivotValueAgg(index) {
        const aggs = ['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'];
        const cur = PivotBuilderState.values[index];
        if (!cur) return;
        const nextIdx = (aggs.indexOf(cur.sumtype) + 1) % aggs.length;
        cur.sumtype = aggs[nextIdx];
        renderPivotQuadrants();
    }

    function renderPivotQuadrants() {
        const zones = ['filters', 'columns', 'rows', 'values'];
        const aggNames = {
            SUM: t('pvtAggSum'),
            AVERAGE: t('pvtAggAverage'),
            COUNT: t('pvtAggCount'),
            MAX: t('pvtAggMax'),
            MIN: t('pvtAggMin')
        };
        const assignedDims = new Set([
            ...PivotBuilderState.rows,
            ...PivotBuilderState.columns,
            ...PivotBuilderState.filters.map(f => typeof f === 'object' ? f.name : f)
        ]);
        document.querySelectorAll('#pvt-field-pool .pvt-pool-chip').forEach(chip => {
            const fieldName = chip.dataset.fieldName || '';
            chip.classList.toggle('assigned-dim', assignedDims.has(fieldName));
        });

        zones.forEach(zone => {
            const container = document.getElementById(`pvt-quad-${zone}`);
            if (!container) return;
            container.replaceChildren();
            const items = PivotBuilderState[zone] || [];
            if (items.length === 0) {
                const emptyEl = document.createElement('span');
                emptyEl.className = 'pvt-quad-empty';
                emptyEl.textContent = t('pvtDropHint');
                container.appendChild(emptyEl);
                return;
            }
            items.forEach((item, index) => {
                const name = typeof item === 'object' ? item.name : item;
                const rowEl = document.createElement('div');
                rowEl.className = 'pvt-quad-item';
                rowEl.draggable = true;
                rowEl.addEventListener('dragstart', e => {
                    const payload = JSON.stringify({ sourceZone: zone, sourceIndex: index, name });
                    if (e.dataTransfer) {
                        e.dataTransfer.setData('application/x-pivot-field', payload);
                        e.dataTransfer.setData('text/plain', name);
                        e.dataTransfer.effectAllowed = 'move';
                    }
                    PivotBuilderState.dragPayload = { sourceZone: zone, sourceIndex: index, name };
                });
                const nameEl = document.createElement('span');
                nameEl.style.overflow = 'hidden';
                nameEl.style.textOverflow = 'ellipsis';
                nameEl.style.whiteSpace = 'nowrap';
                nameEl.textContent = name;
                const actionsEl = document.createElement('div');
                actionsEl.className = 'pvt-quad-item-actions';
                if (zone === 'values' && typeof item === 'object') {
                    const aggButton = document.createElement('button');
                    aggButton.type = 'button';
                    aggButton.className = 'pvt-mini-btn';
                    aggButton.textContent = aggNames[item.sumtype] || item.sumtype;
                    aggButton.addEventListener('click', e => {
                        e.preventDefault();
                        e.stopPropagation();
                        cyclePivotValueAgg(index);
                    });
                    actionsEl.appendChild(aggButton);
                }
                if (zone === 'filters') {
                    const currentValue = typeof item === 'object' ? item.value ?? '__ALL__' : '__ALL__';
                    const uniqueValues = PivotBuilderState.uniqueValuesMap[name] || [];
                    const select = document.createElement('select');
                    select.style.width = '76px';
                    select.style.padding = '1px 3px';
                    select.style.fontSize = '10px';
                    select.style.height = '18px';
                    const allOption = document.createElement('option');
                    allOption.value = '__ALL__';
                    allOption.textContent = t('pvtAllValues');
                    select.appendChild(allOption);
                    uniqueValues.forEach(value => {
                        const option = document.createElement('option');
                        option.value = String(value);
                        option.textContent = String(value);
                        select.appendChild(option);
                    });
                    select.value = String(currentValue);
                    select.addEventListener('click', e => { e.stopPropagation(); });
                    select.addEventListener('change', e => {
                        e.stopPropagation();
                        updatePivotFilterValue(index, e.currentTarget.value);
                    });
                    actionsEl.appendChild(select);
                }
                if ((zone === 'rows' || zone === 'columns') && index > 0) {
                    const moveUpButton = document.createElement('button');
                    moveUpButton.type = 'button';
                    moveUpButton.className = 'pvt-mini-btn';
                    moveUpButton.title = t('pvtMoveUp');
                    moveUpButton.textContent = '↑';
                    moveUpButton.addEventListener('click', e => {
                        e.preventDefault();
                        e.stopPropagation();
                        movePivotFieldOrder(zone, index, -1);
                    });
                    actionsEl.appendChild(moveUpButton);
                }
                if ((zone === 'rows' || zone === 'columns') && index < items.length - 1) {
                    const moveDownButton = document.createElement('button');
                    moveDownButton.type = 'button';
                    moveDownButton.className = 'pvt-mini-btn';
                    moveDownButton.title = t('pvtMoveDown');
                    moveDownButton.textContent = '↓';
                    moveDownButton.addEventListener('click', e => {
                        e.preventDefault();
                        e.stopPropagation();
                        movePivotFieldOrder(zone, index, 1);
                    });
                    actionsEl.appendChild(moveDownButton);
                }
                const removeButton = document.createElement('button');
                removeButton.type = 'button';
                removeButton.className = 'pvt-mini-btn';
                removeButton.textContent = '×';
                removeButton.addEventListener('click', e => {
                    e.preventDefault();
                    e.stopPropagation();
                    removePivotFieldFromZone(zone, index);
                });
                actionsEl.appendChild(removeButton);
                rowEl.appendChild(nameEl);
                rowEl.appendChild(actionsEl);
                container.appendChild(rowEl);
            });
        });
    }

    function onPivotZoneDragOver(e) {
        e.preventDefault();
        e.currentTarget.classList.add('drag-over');
    }

    function onPivotZoneDragLeave(e) {
        e.currentTarget.classList.remove('drag-over');
    }

    function onPivotZoneDrop(e, zone) {
        e.preventDefault();
        e.currentTarget.classList.remove('drag-over');

        let payload = PivotBuilderState.dragPayload;
        if (e.dataTransfer) {
            const structured = e.dataTransfer.getData('application/x-pivot-field');
            if (structured) {
                try {
                    payload = JSON.parse(structured);
                } catch (error) {
                    payload = e.dataTransfer.getData('text/plain') || payload;
                }
            } else {
                payload = e.dataTransfer.getData('text/plain') || payload;
            }
        }

        if (payload && typeof payload === 'object') {
            const sourceZone = payload.sourceZone;
            const sourceIndex = Number(payload.sourceIndex);
            const name = payload.name;

            if (sourceZone && Number.isInteger(sourceIndex) && Array.isArray(PivotBuilderState[sourceZone])) {
                PivotBuilderState[sourceZone].splice(sourceIndex, 1);
            }

            if (name) {
                addPivotFieldToZone(name, zone);
            }
        } else if (payload) {
            addPivotFieldToZone(String(payload), zone);
        }

        PivotBuilderState.dragPayload = null;
    }

    function isPivotFormulaValid(formula) {
        const expr = String(formula || '').trim().replace(/^=/, '');
        if (!expr) return false;
        let depth = 0;
        let inBracket = false;
        for (let i = 0; i < expr.length; i++) {
            const ch = expr[i];
            if (inBracket) {
                if (ch === ']') inBracket = false;
                continue;
            }
            if (ch === '[') { inBracket = true; continue; }
            if (ch === ']') return false;
            if (ch === '(') depth++;
            else if (ch === ')') {
                depth--;
                if (depth < 0) return false;
            }
        }
        return !inBracket && depth === 0 && /[A-Za-z0-9\u4e00-\u9fa5\]]/.test(expr);
    }

    function validatePivotCalcFormula() {
        const nameEl = document.getElementById('pvt-calc-name');
        const fEl = document.getElementById('pvt-calc-formula');
        const statusEl = document.getElementById('pvt-calc-status');
        if (!nameEl || !fEl || !statusEl) return true;
        const name = nameEl.value.trim();
        const formula = fEl.value.trim();
        if (!name && !formula) {
            statusEl.textContent = '';
            return true;
        }
        if (!name) {
            statusEl.textContent = t('pvtCalcMissingName');
            statusEl.style.color = '#e74c3c';
            return false;
        }
        if (!formula) {
            statusEl.textContent = t('pvtCalcMissingFormula');
            statusEl.style.color = '#e74c3c';
            return false;
        }
        if (!isPivotFormulaValid(formula)) {
            statusEl.textContent = t('pvtFormulaInvalid');
            statusEl.style.color = '#e74c3c';
            return false;
        }
        statusEl.textContent = t('pvtCalcValid');
        statusEl.style.color = '#2ecc71';
        return true;
    }

    async function executePivotBuilder() {
        if (!validatePivotCalcFormula()) return;

        const sourceSelect = document.getElementById('pvt-source-sheet');
        const sourceSheet = sourceSelect?.value;
        const showChart = document.getElementById('pvt-show-chart')?.checked;
        const chartType = document.getElementById('pvt-chart-type')?.value || 'column';
        const calcName = document.getElementById('pvt-calc-name')?.value.trim() || '';
        const calcFormula = document.getElementById('pvt-calc-formula')?.value.trim() || '';
        const calculatedFields = (calcName && calcFormula) ? [{ name: calcName, formula: calcFormula }] : [];

        if (showChart && root.OSA?.charts?.ChartService?.ensureECharts) {
            try { await root.OSA.charts.ChartService.ensureECharts(); } catch (_) {}
        }

        const createPivotFn = root.createPivotTable || root.OSA?.apis?.createPivotTable;
        if (createPivotFn) {
            try {
                createPivotFn({
                    sourceSheet,
                    rows: PivotBuilderState.rows,
                    columns: PivotBuilderState.columns,
                    values: PivotBuilderState.values,
                    filters: PivotBuilderState.filters,
                    calculatedFields,
                    showChart,
                    chartType
                });
                log(t('pvtBuildSuccess'), 'success', { stage: 'VALIDATE' });
                closePivotBuilder();
            } catch (err) {
                alert(err.message || 'Failed to build pivot table');
            }
        }
    }

    // =========================================================================
    // 6. 图表属性检查器 (Chart Inspector)
    // =========================================================================
    let activeInspectorChartId = null;

    function openChartInspector(chartId = null) {
        closePivotBuilder();
        activeInspectorChartId = chartId;
        const modal = document.getElementById('chart-inspector-modal');
        if (!modal) return;
        modal.style.display = 'flex';
        bindFloatingPanelDrag('chart-inspector-modal', 'chart-inspector-header');

        const cs = getChartService();
        if (cs?.ensureECharts) {
            cs.ensureECharts().catch(() => {});
        }
        const titleEl = document.getElementById('ci-modal-title');
        const saveBtn = document.getElementById('ci-save-btn');
        const titleInput = document.getElementById('ci-title');
        const typeInput = document.getElementById('ci-type');
        const rangeInput = document.getElementById('ci-range');
        const restoreBanner = document.getElementById('ci-restore-banner');
        const restoreName = document.getElementById('ci-restore-name');

        if (activeInspectorChartId && cs) {
            if (titleEl) titleEl.innerText = t('ciEditTitle');
            if (saveBtn) saveBtn.innerText = t('ciSaveRefresh');
            const found = cs.find(activeInspectorChartId);
            if (found && found.entry) {
                const entry = found.entry;
                if (titleInput) titleInput.value = entry.title || '';
                if (typeInput) typeInput.value = entry.chartType || entry.type || 'column';
                const sRng = entry.sourceRange || { row: [0, 5], column: [0, 2] };
                if (rangeInput) rangeInput.value = rangeToA1(sRng);
            }
        } else {
            if (titleEl) titleEl.innerText = t('ciInsertTitle');
            if (saveBtn) saveBtn.innerText = t('ciCreateChart');
            if (titleInput) titleInput.value = '';
            if (typeInput) typeInput.value = 'column';

            let detected = false;
            const activeRng = root.odinsheet?.getRange?.()?.[0];
            if (activeRng && (activeRng.row[1] > activeRng.row[0] || activeRng.column[1] > activeRng.column[0])) {
                if (rangeInput) rangeInput.value = rangeToA1(activeRng);
                detected = true;
            }
            if (!detected) {
                const curSheet = root.odinsheet?.getActiveSheet();
                if (curSheet) {
                    const getLastRowFn = root.getLastDataRow || root.OSA?.apis?.getLastDataRow;
                    const getLastColFn = root.getLastDataCol || root.OSA?.apis?.getLastDataCol;
                    const lastRow = (typeof getLastRowFn === 'function') ? getLastRowFn(false, curSheet) : 5;
                    const maxCol = (typeof getLastColFn === 'function') ? getLastColFn(curSheet, lastRow) : 3;
                    if (rangeInput) rangeInput.value = rangeToA1(0, 0, lastRow, maxCol);
                }
            }
        }

        if (restoreBanner && cs) {
            const recentlyClosed = (typeof cs.getRecentlyClosed === 'function') ? cs.getRecentlyClosed() : [];
            if (!activeInspectorChartId && recentlyClosed.length > 0) {
                const last = recentlyClosed[0];
                if (restoreName) restoreName.textContent = last.entry.title || last.entry.chartType || 'Chart';
                restoreBanner.style.display = 'flex';
            } else {
                restoreBanner.style.display = 'none';
            }
        }

        renderChartInspectorCols();
    }

    function closeChartInspector() {
        const modal = document.getElementById('chart-inspector-modal');
        if (modal) modal.style.display = 'none';
        activeInspectorChartId = null;
    }

    function switchInspectorToPivot() {
        closeChartInspector();
        openPivotBuilder();
    }

    function fillChartRangeFromSelection() {
        const activeRng = root.odinsheet?.getRange?.()?.[0];
        if (!activeRng) return;
        const rangeInput = document.getElementById('ci-range');
        if (rangeInput) {
            rangeInput.value = rangeToA1(activeRng);
            renderChartInspectorCols();
        }
    }

    function renderChartInspectorCols() {
        const cs = getChartService();
        const rangeStr = document.getElementById('ci-range')?.value.trim();
        const labelSel = document.getElementById('ci-label-col');
        const valBox = document.getElementById('ci-val-cols-container');
        if (!labelSel || !valBox) return;

        if (!rangeStr) {
            labelSel.innerHTML = '';
            valBox.innerHTML = `<span style="font-size: 11px; color: #95a5a6;">${escapeHtml(t('ciSelectRangeFirst'))}</span>`;
            return;
        }

        const rng = parseA1String(rangeStr);
        if (!rng) {
            valBox.innerHTML = `<span style="font-size: 11px; color: #e74c3c;">${escapeHtml(t('ciInvalidRangeFormat'))}</span>`;
            return;
        }

        let currentLabelCol = 0;
        let currentValCols = [];
        if (activeInspectorChartId && cs) {
            const found = cs.find(activeInspectorChartId);
            if (found && found.entry) {
                if (typeof cs.resolveColumnIndices === 'function') {
                    const resolved = cs.resolveColumnIndices(rng, found.entry.labelColumn, found.entry.valueColumns);
                    currentLabelCol = resolved.labelCol - rng.column[0];
                    currentValCols = resolved.valueCols.map(c => c - rng.column[0]);
                } else {
                    currentLabelCol = Number(found.entry.labelColumn) || 0;
                    currentValCols = (found.entry.valueColumns || []).map(Number);
                }
            }
        }

        const curSheet = root.odinsheet?.getActiveSheet();
        const readHeaderCell = (colIdx) => {
            if (!curSheet) return null;
            if (typeof curSheet.getCell === 'function') return curSheet.getCell(rng.row[0], colIdx);
            return Array.isArray(curSheet.data) && curSheet.data[rng.row[0]] ? curSheet.data[rng.row[0]][colIdx] : null;
        };

        labelSel.innerHTML = '';
        valBox.innerHTML = '';

        const cStart = rng.column[0];
        const cEnd = rng.column[1];
        for (let c = cStart; c <= cEnd; c++) {
            const relIdx = c - cStart;
            const colLetter = colIdxToLetter(c);
            const colName = getPlainCellText(readHeaderCell(c)) || t('ciColumnFallback').replace('{col}', colLetter);
            labelSel.add(new Option(`${colLetter}: ${colName}`, relIdx));
            if (relIdx === currentLabelCol) labelSel.value = relIdx;

            let isChecked = false;
            if (activeInspectorChartId) {
                isChecked = currentValCols.includes(relIdx);
            } else {
                isChecked = (relIdx > 0 || cEnd === cStart);
            }

            valBox.insertAdjacentHTML('beforeend', `
                <label class="checkbox-label" style="font-size: 11px; opacity: 1;">
                    <input type="checkbox" name="ci-val-col" value="${relIdx}" ${isChecked ? 'checked' : ''}>
                    <span>${colLetter}: ${escapeHtml(colName)}</span>
                </label>
            `);
        }
    }

    async function saveChartInspector() {
        const cs = getChartService();
        if (!cs) return;

        const title = document.getElementById('ci-title')?.value.trim() || '';
        const type = document.getElementById('ci-type')?.value || 'column';
        const rangeStr = document.getElementById('ci-range')?.value.trim() || '';
        const labelCol = Number(document.getElementById('ci-label-col')?.value) || 0;
        const valCols = Array.from(document.querySelectorAll('input[name="ci-val-col"]:checked')).map(el => Number(el.value));

        if (!rangeStr) return alert(t('ciRangeRequired'));
        if (valCols.length === 0) return alert(t('ciValueRequired'));

        try {
            if (cs.ensureECharts) {
                await cs.ensureECharts();
            }

            const parsedRange = parseA1String(rangeStr);
            if (!parsedRange) throw new OperationValidationError(t('ciInvalidRange'));

            if (activeInspectorChartId) {
                cs.update(activeInspectorChartId, {
                    title,
                    type,
                    labelColumn: labelCol,
                    valueColumns: valCols,
                    sourceRange: parsedRange
                });
                log(t('ciUpdated'), 'success', { stage: 'VALIDATE' });
            } else {
                cs.create({
                    type,
                    title,
                    range: parsedRange,
                    labelColumn: labelCol,
                    valueColumns: valCols
                });
                log(t('ciCreated'), 'success', { stage: 'VALIDATE' });
            }
            closeChartInspector();
        } catch (err) {
            alert(err.message || 'Failed to save chart');
        }
    }

    // =========================================================================
    // 7. 危险操作模态框 (CacheModal)
    // =========================================================================
    function openCacheModal() {
        const modal = document.getElementById('cache-modal');
        if (modal) modal.style.display = 'flex';
    }

    function closeCacheModal() {
        const modal = document.getElementById('cache-modal');
        if (modal) modal.style.display = 'none';
    }

    async function confirmClearCache() {
        const AppState = getAppState();
        AppState.isClearingCache = true;
        root.OSA?.state?.debouncedAutoSave?.cancel?.();
        closeCacheModal();

        try {
            const storage = root.OSA?.state?.storage;
            if (storage && typeof storage.removeItem === 'function' && AppState.CACHE_KEY) {
                await storage.removeItem(AppState.CACHE_KEY);
            } else if (storage && typeof storage.clear === 'function') {
                await storage.clear();
            }
            // 仅清理 OSA 自身工作簿/缓存键，保留 Agent 引擎配置、访问标记与同源其他站点数据
            const keysToRemove = [];
            for (let i = 0; i < localStorage.length; i++) {
                const k = localStorage.key(i);
                if (!k) continue;
                if (k !== AppState.CONFIG_KEY && k !== 'odinsheet_has_visited' && /^(odinsheet|osa)[_\-:.]/i.test(k)) {
                    keysToRemove.push(k);
                }
            }
            keysToRemove.forEach(k => localStorage.removeItem(k));
            root.OSA?.state?.CrossTabSync?.notifyCleared?.();

            location.reload();
        } catch (err) {
            console.error('[confirmClearCache] Error:', err);
            location.reload();
        }
    }

    // =========================================================================
    // 7.5 跨标签页防误覆盖保护横幅 (Cross-Tab Sync Protection Banner)
    // =========================================================================
    function renderSyncConflictBanner(conflict) {
        if (typeof document === 'undefined') return;
        const host = document.getElementById('odinsheet-container') || document.body;
        if (!host) return;
        let banner = document.getElementById('osa-sync-banner');

        if (!conflict) {
            if (banner) banner.remove();
            return;
        }

        if (!banner) {
            banner = document.createElement('div');
            banner.id = 'osa-sync-banner';
            banner.setAttribute('role', 'status');
            banner.setAttribute('aria-live', 'polite');
            host.appendChild(banner);
        }

        const isCleared = conflict.type === 'workbook_cleared';
        const isDirty = Boolean(conflict.hasLocalEdits);
        banner.className = `osa-sync-banner${(isDirty || isCleared) ? ' is-dirty' : ''}`;

        const msgText = isCleared
            ? t('syncBannerCleared')
            : (isDirty ? t('syncBannerUpdatedDirty') : t('syncBannerUpdatedClean'));

        const ICON_REFRESH = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12a9 9 0 1 1-2.64-6.36"/><polyline points="21 3 21 9 15 9"/></svg>';
        const ICON_EXPORT = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>';
        const ICON_CHECK = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 6L9 17l-5-5"/></svg>';

        let actionsHtml = '';
        if (isCleared) {
            actionsHtml = `
                <button type="button" class="osa-sync-btn osa-sync-btn-primary" data-action="sync-export-current">${ICON_EXPORT}<span>${escapeHtml(t('syncBtnExportCurrent'))}</span></button>
                <button type="button" class="osa-sync-btn" data-action="sync-overwrite-current">${ICON_CHECK}<span>${escapeHtml(t('syncBtnResaveCurrent'))}</span></button>
                <button type="button" class="osa-sync-btn" data-action="sync-load-latest">${ICON_REFRESH}<span>${escapeHtml(t('syncBtnLoadEmpty'))}</span></button>
            `;
        } else if (isDirty) {
            actionsHtml = `
                <button type="button" class="osa-sync-btn osa-sync-btn-primary" data-action="sync-export-current">${ICON_EXPORT}<span>${escapeHtml(t('syncBtnExportCurrent'))}</span></button>
                <button type="button" class="osa-sync-btn" data-action="sync-load-latest">${ICON_REFRESH}<span>${escapeHtml(t('syncBtnLoadLatest'))}</span></button>
                <button type="button" class="osa-sync-btn" data-action="sync-overwrite-current">${ICON_CHECK}<span>${escapeHtml(t('syncBtnOverwrite'))}</span></button>
            `;
        } else {
            actionsHtml = `
                <button type="button" class="osa-sync-btn osa-sync-btn-primary" data-action="sync-load-latest">${ICON_REFRESH}<span>${escapeHtml(t('syncBtnLoadLatest'))}</span></button>
                <button type="button" class="osa-sync-btn" data-action="sync-export-current">${ICON_EXPORT}<span>${escapeHtml(t('syncBtnExportCurrent'))}</span></button>
                <button type="button" class="osa-sync-btn" data-action="sync-overwrite-current">${ICON_CHECK}<span>${escapeHtml(t('syncBtnOverwrite'))}</span></button>
            `;
        }

        banner.innerHTML = `
            <span class="osa-sync-banner-msg"><span class="osa-sync-banner-dot" aria-hidden="true"></span><span>${escapeHtml(msgText)}</span></span>
            <span class="osa-sync-banner-actions">${actionsHtml}</span>
        `;
    }

    function syncChatLogsFromState() {
        const AppState = getAppState();
        const chatLogsEl = document.getElementById('chat-logs');
        if (!chatLogsEl) return;
        if (!Array.isArray(AppState.chatHistory) || AppState.chatHistory.length === 0) {
            chatLogsEl.innerHTML = renderAnalystBubble(escapeHtml(t('chatWelcome')), false, 'chatWelcome');
            return;
        }
        chatLogsEl.innerHTML = '';
        for (let i = 0; i < AppState.chatHistory.length; i += 2) {
            const uMsg = AppState.chatHistory[i];
            const aMsg = AppState.chatHistory[i + 1];
            if (uMsg) {
                const safeUserHtml = escapeHtml(uMsg.content || '').replace(/\n/g, '<br>');
                chatLogsEl.insertAdjacentHTML('beforeend', `<div class="chat-bubble chat-user"><span class="log-time">[History]</span> <strong>${escapeHtml(t('meLabel'))}</strong><br>${safeUserHtml}</div>`);
            }
            if (aMsg) {
                const cleanHtml = renderSafeMarkdown(aMsg.content || '');
                chatLogsEl.insertAdjacentHTML('beforeend', renderAnalystBubble(cleanHtml, true));
            }
        }
    }

    // =========================================================================
    // 8. 全局事件调度器装配 (initEventDispatchers)
    // =========================================================================
    function initEventDispatchers() {
        document.addEventListener('click', (e) => {
            const actionEl = e.target.closest('[data-action]');
            if (!actionEl) return;
            const action = actionEl.getAttribute('data-action');

            switch (action) {
                case 'copy-run-code': {
                    const wrap = actionEl.closest('.run-code-wrap');
                    const editorEl = wrap?.querySelector('.run-code-editor');
                    const codeEl = wrap?.querySelector('.log-code');
                    const textToCopy = editorEl ? editorEl.value : (codeEl?.textContent || '');
                    if ((editorEl || codeEl) && navigator.clipboard?.writeText) {
                        navigator.clipboard.writeText(textToCopy).then(() => {
                            const prev = actionEl.innerHTML;
                            actionEl.classList.add('is-copied');
                            actionEl.innerHTML = '<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="20 6 9 17 4 12"/></svg>';
                            setTimeout(() => {
                                actionEl.classList.remove('is-copied');
                                actionEl.innerHTML = prev;
                            }, 1600);
                        }).catch(() => {});
                    }
                    break;
                }
                case 'toggle-run-code': {
                    const wrap = actionEl.closest('.run-code-wrap');
                    if (wrap) {
                        const open = wrap.classList.toggle('is-open');
                        actionEl.setAttribute('aria-expanded', open ? 'true' : 'false');
                    }
                    break;
                }
                case 'edit-run-code': {
                    const wrap = actionEl.closest('.run-code-wrap');
                    if (!wrap) break;
                    wrap.classList.add('is-open');
                    wrap.querySelector('.run-code-head')?.setAttribute('aria-expanded', 'true');
                    const existingEditor = wrap.querySelector('.run-code-editor');
                    const codeEl = wrap.querySelector('.log-code');
                    if (existingEditor) {
                        if (codeEl) {
                            codeEl.textContent = existingEditor.value;
                            codeEl.hidden = false;
                        }
                        existingEditor.remove();
                        wrap.classList.remove('is-editing');
                        actionEl.classList.remove('is-active');
                    } else if (codeEl) {
                        const ta = document.createElement('textarea');
                        ta.className = 'run-code-editor';
                        ta.spellcheck = false;
                        ta.value = codeEl.textContent || '';
                        const lineCount = Math.max(4, Math.min(18, ta.value.split('\n').length + 1));
                        ta.rows = lineCount;
                        ta.addEventListener('keydown', (ke) => {
                            if (ke.key === 'Enter' && (ke.metaKey || ke.ctrlKey)) {
                                ke.preventDefault();
                                const nextCode = ta.value;
                                codeEl.textContent = nextCode;
                                codeEl.hidden = false;
                                ta.remove();
                                wrap.classList.remove('is-editing');
                                actionEl.classList.remove('is-active');
                                root.OSA?.runner?.runCustomScript?.(nextCode);
                            } else if (ke.key === 'Escape') {
                                ke.preventDefault();
                                ke.stopPropagation();
                                codeEl.hidden = false;
                                ta.remove();
                                wrap.classList.remove('is-editing');
                                actionEl.classList.remove('is-active');
                            }
                        });
                        codeEl.hidden = true;
                        wrap.appendChild(ta);
                        wrap.classList.add('is-editing');
                        actionEl.classList.add('is-active');
                        ta.focus();
                    }
                    break;
                }
                case 'exec-run-code': {
                    const wrap = actionEl.closest('.run-code-wrap');
                    if (!wrap) break;
                    const editorEl = wrap.querySelector('.run-code-editor');
                    const codeEl = wrap.querySelector('.log-code');
                    const editBtn = wrap.querySelector('[data-action="edit-run-code"]');
                    const codeText = editorEl ? editorEl.value : (codeEl?.textContent || '');
                    if (editorEl && codeEl) {
                        codeEl.textContent = codeText;
                        codeEl.hidden = false;
                        editorEl.remove();
                        wrap.classList.remove('is-editing');
                        editBtn?.classList.remove('is-active');
                    }
                    if (codeText.trim()) {
                        root.OSA?.runner?.runCustomScript?.(codeText);
                    }
                    break;
                }
                case 'toggle-sidebar-max':
                    toggleSidebarMax();
                    break;
                case 'trigger-upload-excel': {
                    const el = document.getElementById('upload-excel');
                    if (el) el.click();
                    break;
                }
                case 'export': {
                    const fmt = actionEl.getAttribute('data-format') || 'excel';
                    if (fmt === 'excel' && typeof root.OSA?.adapter?.exportExcel === 'function') {
                        root.OSA.adapter.exportExcel();
                    } else if ((fmt === 'md' || fmt === 'chat') && typeof root.OSA?.adapter?.exportChatHistory === 'function') {
                        root.OSA.adapter.exportChatHistory();
                    }
                    break;
                }
                case 'undo':
                case 'rollback':
                    if (root.OSA?.state?.SnapshotManager?.undo) {
                        root.OSA.state.SnapshotManager.undo();
                    } else if (root.OSA?.state?.SnapshotManager?.rollback) {
                        root.OSA.state.SnapshotManager.rollback();
                    }
                    break;
                case 'redo':
                    if (root.OSA?.state?.SnapshotManager?.redo) {
                        root.OSA.state.SnapshotManager.redo();
                    }
                    break;
                case 'open-cache-modal':
                    openCacheModal();
                    break;
                case 'close-cache-modal':
                    closeCacheModal();
                    break;
                case 'confirm-clear-cache':
                    confirmClearCache();
                    break;
                case 'sync-export-current':
                    root.OSA?.state?.CrossTabSync?.exportCurrentBackup?.();
                    break;
                case 'sync-load-latest':
                    Promise.resolve(root.OSA?.state?.CrossTabSync?.loadLatestFromCache?.()).then(() => {
                        syncChatLogsFromState();
                        log(t('syncLoadedLatest'), 'success');
                    });
                    break;
                case 'sync-overwrite-current':
                    Promise.resolve(root.OSA?.state?.CrossTabSync?.overwriteWithCurrent?.()).then(() => {
                        log(t('syncOverwritten'), 'info');
                    });
                    break;
                case 'fetch-models':
                    if (root.OSA?.runner?.ApiClient?.fetchModels) {
                        root.OSA.runner.ApiClient.fetchModels();
                    }
                    break;
                case 'clear-chat-memory':
                    clearChatMemory();
                    break;
                case 'set-prompt-mode': {
                    const mode = actionEl.getAttribute('data-mode') || 'standard';
                    setPromptMode(mode);
                    break;
                }
                case 'switch-tab': {
                    const tab = actionEl.getAttribute('data-tab') || 'code';
                    switchTab(tab);
                    break;
                }
                case 'fill-prompt': {
                    const text = actionEl.getAttribute('data-text') || '';
                    const input = document.getElementById('ai-input');
                    if (input && text) {
                        input.value = text;
                        input.focus();
                        input.dispatchEvent(new Event('input', { bubbles: true }));
                    }
                    break;
                }
                case 'clear-file':
                    clearFile();
                    break;
                case 'trigger-vision-upload': {
                    const el = document.getElementById('ai-vision-upload');
                    if (el) el.click();
                    break;
                }
                case 'start-agent':
                    if (root.OSA?.runner?.startAgent) {
                        root.OSA.runner.startAgent();
                    }
                    break;
                case 'abort-agent':
                    if (root.OSA?.runner?.abortAgent) {
                        root.OSA.runner.abortAgent();
                    }
                    break;
                case 'toggle-input-expand':
                    toggleInputExpand();
                    break;
                case 'close-pivot-builder':
                    closePivotBuilder();
                    break;
                case 'execute-pivot-builder':
                    executePivotBuilder();
                    break;
                case 'close-chart-inspector':
                    closeChartInspector();
                    break;
                case 'restore-last-chart':
                case 'restore-last-closed-chart': {
                    const cs = getChartService();
                    if (cs && typeof cs.restoreLastClosed === 'function') {
                        const restored = cs.restoreLastClosed();
                        if (restored) {
                            log(t('ciRestoredSuccess'), 'success', { stage: 'VALIDATE' });
                            closeChartInspector();
                        }
                    }
                    break;
                }
                case 'pick-chart-range':
                case 'fill-chart-range-from-selection':
                    fillChartRangeFromSelection();
                    break;
                case 'switch-inspector-to-pivot':
                    switchInspectorToPivot();
                    break;
                case 'save-chart-inspector':
                    saveChartInspector();
                    break;
                case 'clear-logs':
                    clearChatMemory();
                    break;
                case 'export-chat-history':
                    if (root.OSA?.adapter?.exportChatHistory) {
                        root.OSA.adapter.exportChatHistory();
                    }
                    break;
                case 'toggle-custom-theme-mode':
                    toggleCustomThemeMode();
                    break;
                case 'toggle-sidebar-collapse':
                    toggleSidebarCollapse();
                    break;
                case 'apply-guide-prompt': {
                    const promptText = actionEl.getAttribute('data-prompt') || '';
                    const targetMode = actionEl.getAttribute('data-mode');
                    if (targetMode === 'code' || targetMode === 'chat') {
                        switchTab(targetMode);
                    }
                    const inputEl = document.getElementById('ai-input');
                    if (inputEl && promptText) {
                        inputEl.value = promptText;
                        inputEl.focus();
                        inputEl.setSelectionRange?.(promptText.length, promptText.length);
                    }
                    break;
                }
                case 'load-sample-workbook': {
                    const sampleId = actionEl.getAttribute('data-sample') || 'sales';
                    loadSampleWorkbook(sampleId);
                    break;
                }
                case 'toggle-profile-menu': {
                    e.stopPropagation();
                    const bar = document.getElementById('model-profile-bar');
                    if (bar) bar.classList.toggle('is-open');
                    break;
                }
                case 'select-model-profile': {
                    const profileId = actionEl.getAttribute('data-profile-id') || '';
                    const bar = document.getElementById('model-profile-bar');
                    if (bar) bar.classList.remove('is-open');
                    if (profileId) selectModelProfile(profileId);
                    break;
                }
                case 'select-custom-profile': {
                    const bar = document.getElementById('model-profile-bar');
                    if (bar) bar.classList.remove('is-open');
                    activateCustomModelProfile();
                    break;
                }
                case 'save-model-profile': {
                    e.stopPropagation();
                    saveCustomModelProfile();
                    break;
                }
                case 'delete-model-profile': {
                    e.stopPropagation();
                    const profileId = actionEl.getAttribute('data-profile-id') || '';
                    if (profileId) deleteCustomModelProfile(profileId);
                    break;
                }
                case 'toggle-diff-drawer': {
                    const wrap = actionEl.closest('.run-validate-wrap');
                    const listEl = wrap ? wrap.querySelector('.run-diff-list') : null;
                    if (listEl) {
                        const open = listEl.classList.toggle('is-open');
                        actionEl.classList.toggle('is-open', open);
                        actionEl.setAttribute('aria-expanded', open ? 'true' : 'false');
                        if (!open) {
                            const overflowEl = listEl.querySelector('.run-diff-overflow');
                            if (overflowEl) overflowEl.remove();
                            const moreBtn = listEl.querySelector('.run-diff-more-btn');
                            if (moreBtn) moreBtn.hidden = false;
                            listEl.scrollTop = 0;
                        }
                    }
                    break;
                }
                case 'expand-diff-more': {
                    const diffId = actionEl.getAttribute('data-diff-id') || '';
                    const entry = diffId ? diffOverflowStore.get(diffId) : null;
                    const listEl = actionEl.closest('.run-diff-list');
                    if (entry && listEl) {
                        const jumpTitle = escapeHtml(t('diffJumpTitle'));
                        const moreRowsHtml = entry.overflowItems.map(it => renderDiffRowHtml(it, jumpTitle)).join('');
                        const capNoteHtml = entry.itemTotal > entry.totalStored
                            ? `<div class="run-diff-cap-note">${escapeHtml(t('diffCappedNote', { shown: entry.totalStored, total: entry.itemTotal }))}</div>`
                            : '';
                        actionEl.hidden = true;
                        actionEl.insertAdjacentHTML('beforebegin', `<div class="run-diff-overflow">${moreRowsHtml}${capNoteHtml}</div>`);
                    }
                    break;
                }
                case 'jump-diff-cell': {
                    const sheetName = actionEl.getAttribute('data-sheet') || '';
                    const a1 = actionEl.getAttribute('data-a1') || '';
                    const os = root.odinsheet;
                    if (os && a1) {
                        if (sheetName) {
                            const target = os.resolveSheet?.(sheetName);
                            if (target && target.id !== os.activeSheetId) {
                                os.switchSheet(target.id);
                                root.OSA?.charts?.ChartService?.updateSheetsChartVisibility?.(target.id);
                            }
                        }
                        os.jumpToAddress?.(a1);
                        if (isMobileViewport()) {
                            setSidebarCollapsed(true, { persist: false });
                        }
                    }
                    break;
                }
                default:
                    break;
            }
        });

        const bindChange = (id, fn) => {
            const el = document.getElementById(id);
            if (el) el.addEventListener('change', fn);
        };
        const bindInput = (id, fn) => {
            const el = document.getElementById(id);
            if (el) el.addEventListener('input', fn);
        };

        bindChange('lang-select', (e) => changeLanguage(e.target.value));
        bindChange('theme-select', (e) => changeTheme(e.target.value));
        const themeSelectEl = document.getElementById('theme-select');
        if (themeSelectEl) {
            themeSelectEl.addEventListener('pointerdown', () => {
                if (themeSelectEl.value === 'custom') {
                    const bar = document.getElementById('custom-theme-bar');
                    if (bar && !bar.classList.contains('is-visible')) {
                        setCustomThemeBarOpen(true);
                    }
                }
            });
        }
        const hueSlider = document.getElementById('custom-theme-hue');
        if (hueSlider) {
            const startScrub = () => document.body?.classList?.add('theme-scrubbing');
            const endScrub = () => document.body?.classList?.remove('theme-scrubbing');
            hueSlider.addEventListener('pointerdown', startScrub);
            hueSlider.addEventListener('pointerup', endScrub);
            hueSlider.addEventListener('pointercancel', endScrub);
            hueSlider.addEventListener('blur', endScrub);
            hueSlider.addEventListener('input', (e) => updateCustomThemeHue(e.target.value, { persistNow: false }));
            hueSlider.addEventListener('change', (e) => {
                endScrub();
                updateCustomThemeHue(e.target.value, { persistNow: true });
            });
        }
        const hueReadoutInput = document.getElementById('custom-theme-readout');
        if (hueReadoutInput) {
            hueReadoutInput.addEventListener('input', (e) => {
                const raw = String(e.target.value ?? '').trim();
                if (raw === '') return;
                const parsed = Number(raw);
                if (!Number.isFinite(parsed)) return;
                updateCustomThemeHue(parsed, { persistNow: false });
            });
            const commitHueInput = (e) => {
                const AppState = getAppState();
                const raw = String(e.target.value ?? '').trim();
                const h = raw === '' ? (AppState.customThemeHue ?? 204) : normalizeHue(raw, AppState.customThemeHue ?? 204);
                e.target.value = String(h);
                updateCustomThemeHue(h, { persistNow: true });
            };
            hueReadoutInput.addEventListener('change', commitHueInput);
            hueReadoutInput.addEventListener('blur', commitHueInput);
            hueReadoutInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') {
                    e.preventDefault();
                    commitHueInput(e);
                    hueReadoutInput.blur();
                }
            });
        }
        document.addEventListener('pointerdown', (e) => {
            const bar = document.getElementById('custom-theme-bar');
            if (!bar || !bar.classList.contains('is-visible')) return;
            const target = e.target;
            const themeSel = document.getElementById('theme-select');
            if (bar.contains(target)) return;
            if (themeSel && themeSel.contains(target)) return;
            setCustomThemeBarOpen(false);
        });
        bindChange('upload-excel', (e) => {
            if (root.OSA?.adapter?.importExcel) root.OSA.adapter.importExcel(e);
        });
        bindChange('ai-vision-upload', (e) => previewFile(e));

        bindChange('ai-useproxy', () => {
            toggleProxyInput();
            getSaveAIConfig()();
        });
        bindInput('ai-baseurl', () => getDebouncedSaveAIConfig()());
        bindInput('ai-proxy-url', () => getDebouncedSaveAIConfig()());
        bindInput('ai-apikey', () => getDebouncedSaveAIConfig()());
        bindChange('ai-models', () => getSaveAIConfig()());
        const normalizeUnlimitedLimitInput = (el) => {
            if (!el) return;
            const raw = String(el.value ?? '').trim();
            if (raw !== '' && parseInt(raw, 10) <= 0) {
                el.value = '';
            }
            if (el.dataset) el.dataset.savedLimit = el.value;
        };
        const syncReadLimitUI = (enabled) => {
            const box = document.querySelector('.cfg-read-range-box');
            if (box) box.classList.toggle('is-unlimited', !enabled);
            const defs = [
                ['ai-row-limit', (root.OSA?.core?.DEFAULT_CONFIG?.ROW_LIMIT) || 80],
                ['ai-col-limit', (root.OSA?.core?.DEFAULT_CONFIG?.COL_LIMIT) || 20],
                ['ai-sheet-limit', (root.OSA?.core?.DEFAULT_CONFIG?.SHEET_LIMIT) || 4]
            ];
            for (const [id, fallback] of defs) {
                const el = document.getElementById(id);
                if (!el) continue;
                if (!enabled) {
                    if (!el.disabled && el.dataset) el.dataset.savedLimit = el.value;
                    el.value = '';
                    el.disabled = true;
                } else {
                    el.disabled = false;
                    if (el.dataset && el.dataset.savedLimit !== undefined) {
                        el.value = el.dataset.savedLimit;
                    } else if (!el.value) {
                        el.value = String(fallback);
                    }
                }
            }
        };
        bindChange('ai-read-limit-enabled', (e) => {
            syncReadLimitUI(Boolean(e.target.checked));
            getSaveAIConfig()();
        });
        bindInput('ai-row-limit', () => getDebouncedSaveAIConfig()());
        bindInput('ai-col-limit', () => getDebouncedSaveAIConfig()());
        bindInput('ai-sheet-limit', () => getDebouncedSaveAIConfig()());
        bindChange('ai-row-limit', (e) => { normalizeUnlimitedLimitInput(e.target); getSaveAIConfig()(); });
        bindChange('ai-col-limit', (e) => { normalizeUnlimitedLimitInput(e.target); getSaveAIConfig()(); });
        bindChange('ai-sheet-limit', (e) => { normalizeUnlimitedLimitInput(e.target); getSaveAIConfig()(); });
        bindInput('ai-memory-turns', () => getDebouncedSaveAIConfig()());
        bindInput('ai-custom-prompt', () => getDebouncedSaveAIConfig()());
        bindChange('ai-use-selection', () => {
            getSaveAIConfig()();
            updateSelectionBadge();
        });

        bindChange('pvt-source-sheet', (e) => renderPivotBuilderFields(e.target.value));
        bindInput('pvt-calc-name', () => validatePivotCalcFormula());
        bindInput('pvt-calc-formula', () => validatePivotCalcFormula());
        bindInput('ci-range', () => renderChartInspectorCols());
        bindChange('ci-range', () => renderChartInspectorCols());

        document.querySelectorAll('.pvt-quadrant').forEach(zoneEl => {
            const zone = zoneEl.getAttribute('data-zone');
            zoneEl.addEventListener('dragover', (e) => onPivotZoneDragOver(e));
            zoneEl.addEventListener('dragleave', (e) => onPivotZoneDragLeave(e));
            zoneEl.addEventListener('drop', (e) => onPivotZoneDrop(e, zone));
        });

        const inputEl = document.getElementById('ai-input');
        if (inputEl) {
            inputEl.addEventListener('keydown', (e) => {
                if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) {
                    e.preventDefault();
                    if (root.OSA?.runner?.startAgent) {
                        root.OSA.runner.startAgent();
                    }
                } else if ((e.key === 'Escape' || e.key === 'Esc') && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
                    const layout = document.querySelector('.input-layout');
                    if (layout && layout.classList.contains('expanded')) {
                        e.stopPropagation();
                        toggleInputExpand(false);
                    }
                }
            });
        }

        initGlobalFileDropZone();

        document.addEventListener('click', (e) => {
            const cacheModal = document.getElementById('cache-modal');
            if (cacheModal && e.target === cacheModal) closeCacheModal();
        });
        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape' || e.key === 'Esc') {
                const cacheModal = document.getElementById('cache-modal');
                if (cacheModal && cacheModal.style.display === 'flex') closeCacheModal();
                closeChartInspector();
                closePivotBuilder();
                setCustomThemeBarOpen(false);
                toggleInputExpand(false);
                if (root.odinsheet?.closeAllModals) root.odinsheet.closeAllModals();
            }
        });
    }

    // =========================================================================
    // 9. 应用程序水合启动引擎 (initApp)
    // =========================================================================
    async function initApp() {
        const AppState = getAppState();
        const SnapshotManager = getSnapshotManager();

        const defaultBaseUrl = (root.OSA?.core?.resolveDefaultBaseUrl
            ? root.OSA.core.resolveDefaultBaseUrl()
            : ((root.OSA && root.OSA.core && root.OSA.core.DEFAULT_CONFIG && root.OSA.core.DEFAULT_CONFIG.BASE_URL) || 'http://127.0.0.1:1234/v1'));
        const savedRaw = localStorage.getItem(AppState.CONFIG_KEY);
        let defaultModel = '';
        let appliedSavedTheme = false;
        if (savedRaw) {
            try {
                const c = JSON.parse(savedRaw);
                AppState.langManuallySelected = c.langManuallySelected === true;
                AppState.lang = resolveInitialLanguage(c);
                const langSel = document.getElementById('lang-select');
                if (langSel) langSel.value = AppState.lang;
                if (c.customThemeHue !== undefined && !isNaN(Number(c.customThemeHue))) {
                    AppState.customThemeHue = normalizeHue(c.customThemeHue, 252);
                }
                if (c.customThemeMode === 'dark' || c.customThemeMode === 'light') {
                    AppState.customThemeMode = c.customThemeMode;
                }
                const hasManualTheme = c.themeManuallySelected === true || (c.themeManuallySelected === undefined && Boolean(c.theme));
                AppState.themeManuallySelected = hasManualTheme;
                if (hasManualTheme && c.theme) {
                    applyTheme(c.theme, AppState.customThemeHue, { openSlider: false, customMode: AppState.customThemeMode });
                    appliedSavedTheme = true;
                }
                if (document.getElementById('ai-baseurl')) {
                    document.getElementById('ai-baseurl').value = c.baseUrl || defaultBaseUrl;
                }
                if (c.apiKey && document.getElementById('ai-apikey')) document.getElementById('ai-apikey').value = c.apiKey;
                if (c.model) defaultModel = c.model;
                if (c.useProxy !== undefined && document.getElementById('ai-useproxy')) {
                    document.getElementById('ai-useproxy').checked = c.useProxy;
                    toggleProxyInput();
                }
                if (c.proxyUrl && document.getElementById('ai-proxy-url')) document.getElementById('ai-proxy-url').value = c.proxyUrl;
                if (c.useSelection !== undefined && document.getElementById('ai-use-selection')) document.getElementById('ai-use-selection').checked = c.useSelection;
                if (c.rowLimit !== undefined && document.getElementById('ai-row-limit')) {
                    const rowEl = document.getElementById('ai-row-limit');
                    rowEl.value = c.rowLimit > 0 ? c.rowLimit : '';
                    if (rowEl.dataset) rowEl.dataset.savedLimit = rowEl.value;
                }
                if (c.colLimit !== undefined && document.getElementById('ai-col-limit')) {
                    const colEl = document.getElementById('ai-col-limit');
                    colEl.value = c.colLimit > 0 ? c.colLimit : '';
                    if (colEl.dataset) colEl.dataset.savedLimit = colEl.value;
                }
                if (c.sheetLimit !== undefined && document.getElementById('ai-sheet-limit')) {
                    const sheetEl = document.getElementById('ai-sheet-limit');
                    sheetEl.value = c.sheetLimit > 0 ? c.sheetLimit : '';
                    if (sheetEl.dataset) sheetEl.dataset.savedLimit = sheetEl.value;
                }
                if (c.readLimitEnabled === false && document.getElementById('ai-read-limit-enabled')) {
                    const toggleEl = document.getElementById('ai-read-limit-enabled');
                    toggleEl.checked = false;
                    const box = document.querySelector('.cfg-read-range-box');
                    if (box) box.classList.add('is-unlimited');
                    for (const id of ['ai-row-limit', 'ai-col-limit', 'ai-sheet-limit']) {
                        const el = document.getElementById(id);
                        if (el) { el.value = ''; el.disabled = true; }
                    }
                }
                if (c.memoryTurns !== undefined && document.getElementById('ai-memory-turns')) document.getElementById('ai-memory-turns').value = c.memoryTurns;
                if (c.customPrompt !== undefined) {
                    AppState.customPrompt = c.customPrompt;
                    if (document.getElementById('ai-custom-prompt')) {
                        document.getElementById('ai-custom-prompt').value = c.customPrompt;
                    }
                }
                if (c.promptMode) {
                    setPromptMode(c.promptMode, true);
                }
                if (c.sidebarCollapsed === true) {
                    setSidebarCollapsed(true, { persist: false });
                }
            } catch (e) {
                console.warn('[initApp] Failed to parse AI configuration:', e);
                if (document.getElementById('ai-baseurl')) {
                    document.getElementById('ai-baseurl').value = defaultBaseUrl;
                }
            }
        } else if (document.getElementById('ai-baseurl')) {
            document.getElementById('ai-baseurl').value = defaultBaseUrl;
        }
        if (isMobileViewport()) {
            const fromClaim = typeof document !== 'undefined' && /\/claim\b/i.test(String(document.referrer || ''));
            setSidebarCollapsed(!fromClaim, { persist: false });
        }
        if (!appliedSavedTheme) {
            applyTheme(resolveDefaultTheme(), AppState.customThemeHue, { openSlider: false });
        }
        if (typeof window !== 'undefined' && typeof window.matchMedia === 'function') {
            try {
                const darkMql = window.matchMedia('(prefers-color-scheme: dark)');
                const onSchemeChange = () => {
                    if (!getAppState().themeManuallySelected) {
                        applyTheme(resolveDefaultTheme(), getAppState().customThemeHue, { openSlider: false });
                    }
                };
                if (typeof darkMql.addEventListener === 'function') darkMql.addEventListener('change', onSchemeChange);
                else if (typeof darkMql.addListener === 'function') darkMql.addListener(onSchemeChange);

                const mobileMql = window.matchMedia(MOBILE_VIEWPORT_MQ);
                const onMobileModeChange = (ev) => {
                    const sidebar = document.getElementById('ai-sidebar');
                    if (ev.matches && sidebar?.classList.contains('maximized')) {
                        sidebar.classList.remove('maximized');
                        document.body?.classList?.remove('agent-maximized');
                        const btnMax = document.getElementById('btn-maximize');
                        if (btnMax) {
                            btnMax.innerHTML = EXPAND_ICON_SVG;
                            btnMax.setAttribute('aria-pressed', 'false');
                        }
                    }
                    scheduleGridResize();
                };
                if (typeof mobileMql.addEventListener === 'function') mobileMql.addEventListener('change', onMobileModeChange);
                else if (typeof mobileMql.addListener === 'function') mobileMql.addListener(onMobileModeChange);
            } catch (_) {}
        }

        setPromptMode(AppState.promptMode || 'standard', true);
        if (typeof loadLocale === 'function') {
            try {
                await loadLocale(AppState.lang);
            } catch (err) {
                console.warn('[initApp] Failed to load locale pack, falling back to en:', AppState.lang, err);
            }
        }
        applyLanguageUI();

        // 首次访问判定：新用户默认停留在指南（Guide）页面；已访问用户恢复保存的 Tab（或保留默认）
        const hasVisited = localStorage.getItem('odinsheet_has_visited');
        if (!hasVisited) {
            try { localStorage.setItem('odinsheet_has_visited', 'true'); } catch (_) {}
            switchTab('guide');
        } else if (savedRaw) {
            try {
                const c = JSON.parse(savedRaw);
                if (c && c.lastTab) switchTab(c.lastTab);
            } catch (_) {}
        }

        const agentLogsEl = document.getElementById('agent-logs');
        if (agentLogsEl) agentLogsEl.innerHTML = `<div class="log-status-line"><span class="log-status-dot"></span><span data-i18n="sysReady">${escapeHtml(t('sysReady'))}</span></div>`;
        const chatLogsEl = document.getElementById('chat-logs');
        if (chatLogsEl) chatLogsEl.innerHTML = renderAnalystBubble(escapeHtml(t('chatWelcome')), false, 'chatWelcome');
        document.documentElement?.classList?.remove('osa-i18n-pending');

        let initData = [
            {
                name: "Sheet1",
                id: "sheet_0",
                order: 0,
                status: 1,
                row: 84,
                column: 60,
                celldata: []
            }
        ];
        let initTitle = AppState.workbookTitle || "Spreadsheet";

        const instanceBeforeAwait = root.OdinSheet?.getInstance?.() || null;
        let restoredFromCache = false;
        const storage = root.OSA?.state?.storage;
        if (storage && typeof storage.getItem === 'function') {
            try {
                const cached = await storage.getItem(AppState.CACHE_KEY);
                if (cached) {
                    const unpacked = CanonicalWorkbookState.fromEnvelope(cached, initTitle);
                    if (Array.isArray(unpacked.sheets) && unpacked.sheets.length > 0) {
                        initData = unpacked.sheets;
                        initTitle = unpacked.title || initTitle;
                        restoredFromCache = true;

                        if (Array.isArray(unpacked.snapshotStack)) {
                            AppState.snapshotStack = unpacked.snapshotStack;
                        }
                        if (Array.isArray(unpacked.redoStack)) {
                            AppState.redoStack = unpacked.redoStack;
                        }
                        if (Array.isArray(unpacked.codeHistory) && unpacked.codeHistory.length > 0) {
                            AppState.codeHistory = unpacked.codeHistory;
                            const agentLogsEl = document.getElementById('agent-logs');
                            if (agentLogsEl) {
                                agentLogsEl.innerHTML = '';
                                diffOverflowStore.clear();
                                const editTitle = escapeHtml(t('btnEditCode'));
                                const runTitle = escapeHtml(t('btnRunCode'));
                                for (let i = 0; i < AppState.codeHistory.length; i += 2) {
                                    const uMsg = AppState.codeHistory[i];
                                    const aMsg = AppState.codeHistory[i + 1];
                                    if (uMsg && uMsg.content) {
                                        const safeUserHtml = escapeHtml(uMsg.content).replace(/\n/g, '<br>');
                                        agentLogsEl.insertAdjacentHTML('beforeend', `<div class="chat-bubble chat-user"><div class="chat-user-body">${safeUserHtml}</div><span class="chat-user-time">History</span></div>`);
                                    }
                                    if (aMsg && aMsg.content) {
                                        let thought = '';
                                        let code = '';
                                        try {
                                            const parsedA = JSON.parse(aMsg.content);
                                            thought = typeof parsedA?.thought === 'string' ? parsedA.thought : '';
                                            code = typeof parsedA?.code === 'string' ? parsedA.code : '';
                                        } catch (_) {
                                            thought = String(aMsg.content);
                                        }
                                        const diffHtml = aMsg.diff && aMsg.diff.total > 0 ? renderRunDiffBlock(aMsg.diff, '') : '';
                                        if (thought || code || diffHtml) {
                                            const thoughtHtml = thought ? `<div class="run-thought">${escapeHtml(thought).replace(/\n/g, '<br>')}</div>` : '';
                                            const codeHtml = code
                                                ? `<div class="run-code-wrap"><div class="run-code-head" role="button" tabindex="0" data-action="toggle-run-code" aria-expanded="false"><span class="run-code-label">EXECUTE</span><div class="run-code-actions"><button type="button" class="run-code-btn" data-action="edit-run-code" data-i18n-title="btnEditCode" title="${editTitle}" aria-label="${editTitle}"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg></button><button type="button" class="run-code-btn is-run" data-action="exec-run-code" data-i18n-title="btnRunCode" title="${runTitle}" aria-label="${runTitle}"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polygon points="6 4 20 12 6 20 6 4" fill="currentColor" fill-opacity="0.18"/></svg></button><button type="button" class="run-copy-btn" data-action="copy-run-code" aria-label="Copy code"><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg></button><span class="run-code-chevron" aria-hidden="true"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg></span></div></div><pre class="log-code">${escapeHtml(code)}</pre></div>`
                                                : '';
                                            agentLogsEl.insertAdjacentHTML('beforeend', `<div class="run-card" data-stage="PLAN"><div class="run-card-head"><span class="run-stage-pill is-plan">OSA</span><span class="run-time">History</span></div>${thoughtHtml}${codeHtml}${diffHtml}</div>`);
                                        }
                                    }
                                }
                            }
                        } else if (Array.isArray(unpacked.codeHistory)) {
                            AppState.codeHistory = unpacked.codeHistory;
                        }
                        if (Array.isArray(unpacked.chatHistory) && unpacked.chatHistory.length > 0) {
                            AppState.chatHistory = unpacked.chatHistory;
                            if (chatLogsEl) {
                                chatLogsEl.innerHTML = '';
                                for (let i = 0; i < AppState.chatHistory.length; i += 2) {
                                    const uMsg = AppState.chatHistory[i];
                                    const aMsg = AppState.chatHistory[i + 1];
                                    if (uMsg) {
                                        const safeUserHtml = escapeHtml(uMsg.content || '').replace(/\n/g, '<br>');
                                        chatLogsEl.insertAdjacentHTML('beforeend', `<div class="chat-bubble chat-user"><span class="log-time">[History]</span> <strong>${escapeHtml(t('meLabel'))}</strong><br>${safeUserHtml}</div>`);
                                    }
                                    if (aMsg) {
                                        const cleanHtml = renderSafeMarkdown(aMsg.content || '');
                                        chatLogsEl.insertAdjacentHTML('beforeend', renderAnalystBubble(cleanHtml, true));
                                    }
                                }
                            }
                        }
                    }
                }
            } catch (err) {
                console.warn('[initApp] Failed to restore from IndexedDB:', err);
            }
        }

        // 若异步读库期间外部已挂载实例且无缓存覆盖，切勿用空白模板覆盖现有实例
        const currentInstance = root.OdinSheet?.getInstance?.() || null;
        const mountedExternally = !restoredFromCache && currentInstance && currentInstance !== instanceBeforeAwait;
        if (!mountedExternally && root.OSA?.adapter?.createOdinSheetInstance) {
            root.OSA.adapter.createOdinSheetInstance(initData, initTitle);
        }
        applyLanguageUI();
        SnapshotManager?.updateButtons?.();

        initEventDispatchers();
        if (root.OSA?.state?.CrossTabSync?.subscribe) {
            root.OSA.state.CrossTabSync.subscribe(renderSyncConflictBanner);
        }

        // 仅本地地址或已填 API Key 时自动拉取模型列表，避免远程无 Key 触发 401 并消耗额度
        const initBaseUrl = document.getElementById('ai-baseurl')?.value || '';
        const initApiKey = document.getElementById('ai-apikey')?.value || '';
        const shouldAutoFetch = root.OSA?.core?.shouldAutoFetchModels
            ? root.OSA.core.shouldAutoFetchModels(initBaseUrl, initApiKey)
            : Boolean(initBaseUrl);
        if (shouldAutoFetch && root.OSA?.runner?.ApiClient?.fetchModels) {
            Promise.resolve(root.OSA.runner.ApiClient.fetchModels(defaultModel)).finally(updateConfigSummaryPill);
        }
        updateConfigSummaryPill();
        updateSelectionBadge();
        syncActiveProfileFromInputs();
        const cfgBaseEl = document.getElementById('ai-baseurl');
        const cfgKeyEl = document.getElementById('ai-apikey');
        const cfgModelEl = document.getElementById('ai-models');
        const cfgProxyEl = document.getElementById('ai-useproxy');
        if (cfgBaseEl) cfgBaseEl.addEventListener('input', () => { updateConfigSummaryPill(); syncActiveProfileFromInputs(); });
        if (cfgKeyEl) cfgKeyEl.addEventListener('input', syncActiveProfileFromInputs);
        if (cfgModelEl) cfgModelEl.addEventListener('change', () => { updateConfigSummaryPill(); syncActiveProfileFromInputs(); });
        if (cfgProxyEl) cfgProxyEl.addEventListener('change', syncActiveProfileFromInputs);

        registerOfflineAppShell();

        if (typeof window !== 'undefined' && typeof window.ResizeObserver === 'function') {
            const containerEl = document.getElementById('odinsheet-container');
            if (containerEl) {
                let resizeRaf = 0;
                const containerObs = new window.ResizeObserver(() => {
                    if (resizeRaf) return;
                    resizeRaf = requestAnimationFrame(() => {
                        resizeRaf = 0;
                        if (typeof root.odinsheet?.resize === 'function') {
                            root.odinsheet.resize();
                        }
                    });
                });
                containerObs.observe(containerEl);
            }
        }
        if (typeof document !== 'undefined' && typeof document.addEventListener === 'function') {
            document.addEventListener('click', (e) => {
                const bar = document.getElementById('model-profile-bar');
                if (bar && bar.classList.contains('is-open') && !bar.contains(e.target)) {
                    bar.classList.remove('is-open');
                }
            });
            document.addEventListener('keydown', (e) => {
                if ((e.metaKey || e.ctrlKey) && !e.altKey && !e.shiftKey && e.key === '\\') {
                    e.preventDefault();
                    toggleSidebarCollapse();
                } else if (e.key === 'Escape') {
                    const bar = document.getElementById('model-profile-bar');
                    if (bar) bar.classList.remove('is-open');
                } else if ((e.key === 'Enter' || e.key === ' ') && e.target?.matches?.('.run-validate.is-expandable, .run-code-head')) {
                    e.preventDefault();
                    e.target.click();
                }
            });
        }

        if (_appReadyResolve) _appReadyResolve(root.odinsheet);
    }

    let _swRegistrationBound = false;
    function registerOfflineAppShell() {
        try {
            if (_swRegistrationBound) return false;
            const nav = root.navigator || (typeof navigator !== 'undefined' ? navigator : null);
            const sw = nav && nav.serviceWorker;
            if (!sw || typeof sw.register !== 'function') return false;

            const loc = root.location || (typeof location !== 'undefined' ? location : null);
            if (!loc) return false;
            const host = String(loc.hostname || '').toLowerCase();
            const isLocalhost = host === 'localhost' || host === '127.0.0.1' || host === '[::1]';
            if (loc.protocol !== 'https:' && !isLocalhost) return false;

            _swRegistrationBound = true;

            const scheduleShellRefresh = (worker) => {
                if (!worker || typeof worker.postMessage !== 'function') return;
                const trigger = () => {
                    try { worker.postMessage({ type: 'OSA_REFRESH_SHELL' }); } catch (_) {}
                };
                if (typeof root.requestIdleCallback === 'function') {
                    root.requestIdleCallback(trigger, { timeout: 2500 });
                } else {
                    setTimeout(trigger, 1200);
                }
            };

            const doRegister = () => {
                try {
                    Promise.resolve(sw.register('./sw.js')).then((reg) => {
                        const target = sw.controller || reg?.active;
                        if (target) scheduleShellRefresh(target);
                    }).catch(() => {});
                } catch (_) {}
            };

            if (typeof document !== 'undefined' && document.readyState === 'complete') {
                doRegister();
            } else if (typeof root.addEventListener === 'function') {
                root.addEventListener('load', doRegister, { once: true });
            } else {
                doRegister();
            }
            return true;
        } catch (_) {
            return false;
        }
    }

    const MODEL_PROFILES_STORAGE_KEY = 'osa_model_profiles';

    function getDefaultModelProfiles() {
        const hostedBase = root.OSA?.core?.DEFAULT_CONFIG?.HOSTED_BASE_URL || 'https://osa.101984.xyz/api/v1';
        const isHosted = typeof root.OSA?.core?.isHostedOrigin === 'function'
            ? root.OSA.core.isHostedOrigin()
            : String(typeof window !== 'undefined' && window.location ? window.location.hostname : '').trim().toLowerCase() === 'osa.101984.xyz';
        const profiles = [];
        if (isHosted) {
            profiles.push({ id: 'cloud', builtin: true, labelKey: 'profileCloud', baseUrl: hostedBase, apiKey: '', model: '', useProxy: false });
        }
        profiles.push(
            { id: 'lmstudio', builtin: true, labelKey: 'profileLmStudio', baseUrl: 'http://127.0.0.1:1234/v1', apiKey: '', model: '', useProxy: false },
            { id: 'ollama', builtin: true, labelKey: 'profileOllama', baseUrl: 'http://127.0.0.1:11434/v1', apiKey: '', model: '', useProxy: false }
        );
        return profiles;
    }

    function loadModelProfilesState() {
        const defaults = getDefaultModelProfiles();
        try {
            const raw = localStorage.getItem(MODEL_PROFILES_STORAGE_KEY);
            if (!raw) return { activeId: '', profiles: defaults };
            const parsed = JSON.parse(raw);
            const savedList = Array.isArray(parsed?.profiles) ? parsed.profiles : [];
            const savedMap = new Map(savedList.map(p => [String(p?.id || ''), p]));
            const merged = defaults.map(d => {
                const prev = savedMap.get(d.id);
                return prev ? { ...d, baseUrl: prev.baseUrl || d.baseUrl, apiKey: prev.apiKey || '', model: prev.model || '', useProxy: Boolean(prev.useProxy) } : d;
            });
            for (const item of savedList) {
                if (item && !item.builtin && item.id && item.name) {
                    merged.push({
                        id: String(item.id),
                        builtin: false,
                        name: String(item.name).slice(0, 24),
                        baseUrl: String(item.baseUrl || ''),
                        apiKey: String(item.apiKey || ''),
                        model: String(item.model || ''),
                        useProxy: Boolean(item.useProxy)
                    });
                }
            }
            return { activeId: String(parsed?.activeId || ''), profiles: merged };
        } catch (_) {
            return { activeId: '', profiles: defaults };
        }
    }

    function persistModelProfilesState(state) {
        try {
            localStorage.setItem(MODEL_PROFILES_STORAGE_KEY, JSON.stringify(state));
        } catch (_) {}
    }

    function resolveActiveProfileId(state) {
        const curBase = String(document.getElementById('ai-baseurl')?.value || '').trim().replace(/\/+$/, '');
        if (state.activeId) {
            const active = state.profiles.find(p => p.id === state.activeId);
            if (active && String(active.baseUrl || '').trim().replace(/\/+$/, '') === curBase) return active.id;
        }
        const matched = state.profiles.find(p => String(p.baseUrl || '').trim().replace(/\/+$/, '') === curBase);
        return matched ? matched.id : '';
    }

    function renderModelProfiles() {
        const bar = document.getElementById('model-profile-bar');
        if (!bar) return;
        const wasOpen = bar.classList.contains('is-open');
        const state = loadModelProfilesState();
        const activeId = resolveActiveProfileId(state);
        const activeProfile = activeId ? state.profiles.find(p => p.id === activeId) : null;
        const isCustom = !activeProfile;
        const triggerLabel = activeProfile
            ? (activeProfile.builtin ? t(activeProfile.labelKey) : activeProfile.name)
            : t('profileCustom');
        const delTitle = escapeHtml(t('profileDeleteTitle'));
        const saveTitle = escapeHtml(t('profileSave'));
        const itemsHtml = state.profiles.map(p => {
            const label = p.builtin ? t(p.labelKey) : p.name;
            const isActive = p.id === activeId;
            const delBtn = p.builtin
                ? ''
                : `<button type="button" class="cfg-profile-del" data-action="delete-model-profile" data-profile-id="${escapeHtml(p.id)}" title="${delTitle}" aria-label="${delTitle}"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg></button>`;
            return `<div class="cfg-profile-item${isActive ? ' active' : ''}" role="menuitem" data-action="select-model-profile" data-profile-id="${escapeHtml(p.id)}"><span class="cfg-profile-item-name">${escapeHtml(label)}</span>${delBtn}</div>`;
        }).join('');
        const customItemHtml = `<div class="cfg-profile-divider" role="separator"></div><div class="cfg-profile-item is-custom-opt${isCustom ? ' active' : ''}" role="menuitem" data-action="select-custom-profile"><span class="cfg-profile-item-name">${escapeHtml(t('profileCustom'))}</span></div>`;
        const saveBtnHtml = isCustom
            ? `<button type="button" class="cfg-profile-save-icon" data-action="save-model-profile" title="${saveTitle}" aria-label="${saveTitle}"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg></button>`
            : '';
        bar.innerHTML = `<button type="button" class="cfg-profile-trigger${isCustom ? ' is-custom' : ''}" data-action="toggle-profile-menu"><span>${escapeHtml(triggerLabel)}</span><svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="6 9 12 15 18 9"/></svg></button>${saveBtnHtml}<div class="cfg-profile-menu" role="menu">${itemsHtml}${customItemHtml}</div>`;
        bar.classList.toggle('is-open', wasOpen);
    }

    function captureActiveProfile(state) {
        const activeId = resolveActiveProfileId(state);
        if (!activeId) return '';
        const current = state.profiles.find(p => p.id === activeId);
        if (!current) return '';
        const baseEl = document.getElementById('ai-baseurl');
        const keyEl = document.getElementById('ai-apikey');
        const modelEl = document.getElementById('ai-models');
        const proxyEl = document.getElementById('ai-useproxy');
        if (baseEl) current.baseUrl = baseEl.value.trim();
        if (keyEl) current.apiKey = keyEl.value;
        if (modelEl && modelEl.value) current.model = modelEl.value;
        if (proxyEl) current.useProxy = Boolean(proxyEl.checked);
        return activeId;
    }

    function activateCustomModelProfile() {
        const state = loadModelProfilesState();
        const activeId = captureActiveProfile(state);
        const baseEl = document.getElementById('ai-baseurl');
        const keyEl = document.getElementById('ai-apikey');
        if (activeId) {
            if (baseEl) baseEl.value = '';
            if (keyEl) keyEl.value = '';
            state.activeId = '';
            persistModelProfilesState(state);
            getSaveAIConfig()();
            updateConfigSummaryPill();
            renderModelProfiles();
        }
        if (baseEl) {
            baseEl.focus();
            if (baseEl.value) baseEl.select();
        }
    }

    function syncActiveProfileFromInputs() {
        const state = loadModelProfilesState();
        const activeId = captureActiveProfile(state);
        if (activeId) {
            state.activeId = activeId;
            persistModelProfilesState(state);
        }
        renderModelProfiles();
    }

    function selectModelProfile(profileId) {
        const state = loadModelProfilesState();
        captureActiveProfile(state);
        const target = state.profiles.find(p => p.id === profileId);
        if (!target) return;
        const baseEl = document.getElementById('ai-baseurl');
        const keyEl = document.getElementById('ai-apikey');
        const modelEl = document.getElementById('ai-models');
        const proxyEl = document.getElementById('ai-useproxy');
        if (baseEl) baseEl.value = target.baseUrl || '';
        if (keyEl) keyEl.value = target.apiKey || '';
        if (proxyEl) {
            proxyEl.checked = Boolean(target.useProxy);
            toggleProxyInput();
        }
        if (modelEl && target.model) {
            const exists = Array.from(modelEl.options || []).some(o => o.value === target.model);
            if (!exists) {
                const opt = document.createElement('option');
                opt.value = target.model;
                opt.textContent = target.model;
                modelEl.appendChild(opt);
            }
            modelEl.value = target.model;
        }
        state.activeId = target.id;
        persistModelProfilesState(state);
        getSaveAIConfig()();
        updateConfigSummaryPill();
        renderModelProfiles();
        const shouldFetch = root.OSA?.core?.shouldAutoFetchModels
            ? root.OSA.core.shouldAutoFetchModels(target.baseUrl || '', target.apiKey || '')
            : Boolean(target.baseUrl);
        if (shouldFetch && root.OSA?.runner?.ApiClient?.fetchModels) {
            Promise.resolve(root.OSA.runner.ApiClient.fetchModels(target.model || '')).finally(updateConfigSummaryPill);
        }
    }

    function saveCustomModelProfile() {
        const baseUrl = String(document.getElementById('ai-baseurl')?.value || '').trim();
        if (!baseUrl) return;
        const defaultName = (() => {
            try { return new URL(baseUrl).hostname.replace(/^www\./, ''); } catch (_) { return 'Custom'; }
        })();
        const rawName = typeof window !== 'undefined' && typeof window.prompt === 'function'
            ? window.prompt(t('profileSavePrompt'), defaultName)
            : defaultName;
        const name = String(rawName || '').trim().slice(0, 24);
        if (!name) return;
        const state = loadModelProfilesState();
        const id = `custom_${Date.now().toString(36)}`;
        state.profiles.push({
            id,
            builtin: false,
            name,
            baseUrl,
            apiKey: document.getElementById('ai-apikey')?.value || '',
            model: document.getElementById('ai-models')?.value || '',
            useProxy: Boolean(document.getElementById('ai-useproxy')?.checked)
        });
        state.activeId = id;
        persistModelProfilesState(state);
        renderModelProfiles();
    }

    function deleteCustomModelProfile(profileId) {
        const state = loadModelProfilesState();
        state.profiles = state.profiles.filter(p => p.builtin || p.id !== profileId);
        if (state.activeId === profileId) state.activeId = '';
        persistModelProfilesState(state);
        renderModelProfiles();
    }

    function buildSampleWorkbookData(sampleId) {
        const zh = isChineseUI();
        if (sampleId === 'budget') {
            const title = zh ? '2026_项目预算跟踪' : '2026_Project_Budget';
            const sheetName = zh ? '项目预算' : 'Budget';
            const rows = zh
                ? [
                    ['项目', '部门', '预算(万)', '实际支出(万)', '偏差(万)', '状态'],
                    ['官网重构', '研发', 120, 112, '=D2-C2', '已完成'],
                    ['品牌投放', '市场', 200, 238, '=D3-C3', '超支'],
                    ['数据中台', '研发', 180, 165, '=D4-C4', '进行中'],
                    ['渠道返点', '销售', 150, 168, '=D5-C5', '超支'],
                    ['客服升级', '运营', 90, 82, '=D6-C6', '已完成'],
                    ['安全合规', '研发', 110, 108, '=D7-C7', '进行中'],
                    ['海外展会', '市场', 160, 195, '=D8-C8', '超支'],
                    ['合计', '', '=SUM(C2:C8)', '=SUM(D2:D8)', '=SUM(E2:E8)', '']
                ]
                : [
                    ['Project', 'Department', 'Budget ($K)', 'Actual ($K)', 'Variance ($K)', 'Status'],
                    ['Web Redesign', 'Engineering', 120, 112, '=D2-C2', 'Completed'],
                    ['Brand Launch', 'Marketing', 200, 238, '=D3-C3', 'Over Budget'],
                    ['Data Platform', 'Engineering', 180, 165, '=D4-C4', 'In Progress'],
                    ['Channel Rebates', 'Sales', 150, 168, '=D5-C5', 'Over Budget'],
                    ['Support Upgrade', 'Operations', 90, 82, '=D6-C6', 'Completed'],
                    ['Security Audit', 'Engineering', 110, 108, '=D7-C7', 'In Progress'],
                    ['Global Expo', 'Marketing', 160, 195, '=D8-C8', 'Over Budget'],
                    ['Total', '', '=SUM(C2:C8)', '=SUM(D2:D8)', '=SUM(E2:E8)', '']
                ];
            return { title, sheetName, rows, currencyRange: 'C2:E9', pctRange: null, headerRange: 'A1:F1', totalRange: 'A9:F9', fullRange: 'A1:F9' };
        }
        const title = zh ? '2026_Q1_销售明细' : '2026_Q1_Sales_Ledger';
        const sheetName = zh ? '销售明细' : 'Sales';
        const rows = zh
            ? [
                ['日期', '区域', '品类', '单价', '销量', '销售额', '毛利率'],
                ['2026-01-08', '华东', '笔记本', 6800, 18, '=D2*E2', 0.32],
                ['2026-01-14', '华南', '手机', 4200, 35, '=D3*E3', 0.28],
                ['2026-01-22', '华北', '平板', 3100, 24, '=D4*E4', 0.35],
                ['2026-02-03', '华东', '手机', 4500, 42, '=D5*E5', 0.29],
                ['2026-02-11', '西南', '笔记本', 6200, 12, '=D6*E6', 0.31],
                ['2026-02-19', '海外', '配件', 680, 95, '=D7*E7', 0.48],
                ['2026-02-26', '华南', '平板', 3300, 28, '=D8*E8', 0.34],
                ['2026-03-04', '华北', '笔记本', 7100, 15, '=D9*E9', 0.33],
                ['2026-03-12', '海外', '手机', 4600, 38, '=D10*E10', 0.30],
                ['2026-03-18', '西南', '配件', 520, 110, '=D11*E11', 0.45],
                ['2026-03-25', '华东', '平板', 3200, 30, '=D12*E12', 0.36],
                ['合计/均值', '', '', '', '=SUM(E2:E12)', '=SUM(F2:F12)', '=AVERAGE(G2:G12)']
            ]
            : [
                ['Date', 'Region', 'Category', 'Unit Price', 'Qty', 'Revenue', 'Margin'],
                ['2026-01-08', 'North America', 'Laptop', 1200, 18, '=D2*E2', 0.32],
                ['2026-01-14', 'Europe', 'Phone', 780, 35, '=D3*E3', 0.28],
                ['2026-01-22', 'APAC', 'Tablet', 560, 24, '=D4*E4', 0.35],
                ['2026-02-03', 'North America', 'Phone', 820, 42, '=D5*E5', 0.29],
                ['2026-02-11', 'LATAM', 'Laptop', 1150, 12, '=D6*E6', 0.31],
                ['2026-02-19', 'MEA', 'Accessory', 120, 95, '=D7*E7', 0.48],
                ['2026-02-26', 'Europe', 'Tablet', 590, 28, '=D8*E8', 0.34],
                ['2026-03-04', 'APAC', 'Laptop', 1280, 15, '=D9*E9', 0.33],
                ['2026-03-12', 'MEA', 'Phone', 840, 38, '=D10*E10', 0.30],
                ['2026-03-18', 'LATAM', 'Accessory', 95, 110, '=D11*E11', 0.45],
                ['2026-03-25', 'North America', 'Tablet', 580, 30, '=D12*E12', 0.36],
                ['Total / Avg', '', '', '', '=SUM(E2:E12)', '=SUM(F2:F12)', '=AVERAGE(G2:G12)']
            ];
        return { title, sheetName, rows, currencyRange: 'D2:D12,F2:F13', pctRange: 'G2:G13', headerRange: 'A1:G1', totalRange: 'A13:G13', fullRange: 'A1:G13' };
    }

    function loadSampleWorkbook(sampleId = 'sales') {
        const AppState = getAppState();
        const SnapshotManager = getSnapshotManager();
        const apis = root.OSA?.apis;
        if (!root.odinsheet || !apis) return false;
        const spec = buildSampleWorkbookData(sampleId);
        const applySample = () => {
            AppState.workbookTitle = spec.title;
            const createInst = root.OSA?.adapter?.createOdinSheetInstance;
            if (typeof createInst === 'function') {
                createInst([{ name: spec.sheetName, status: 1 }], spec.title);
            } else {
                root.odinsheet.loadData([{ name: spec.sheetName, status: 1 }], spec.title);
            }
            apis.setRangeValue(spec.rows, { range: spec.fullRange, sheet: spec.sheetName });
            apis.setRangeFormat({ bg: '#2b3a4e', fc: '#ffffff', bl: 1, ht: 0 }, { range: spec.headerRange, sheet: spec.sheetName });
            apis.setRangeFormat({ bg: '#f1f5f9', fc: '#1e293b', bl: 1 }, { range: spec.totalRange, sheet: spec.sheetName });
            const curFmt = isChineseUI() ? '¥#,##0' : '$#,##0';
            apis.applyNumberFormat(curFmt, { range: spec.currencyRange, sheet: spec.sheetName });
            if (spec.pctRange) {
                apis.applyNumberFormat('0.0%', { range: spec.pctRange, sheet: spec.sheetName });
            }
            apis.setBorders('all', '#cbd5e1', '1', { range: spec.fullRange, sheet: spec.sheetName });
            apis.autoFit('col', spec.fullRange, spec.sheetName);
        };
        if (typeof SnapshotManager?.runAtomic === 'function') {
            SnapshotManager.runAtomic(applySample, { isAgentCommit: false });
        } else {
            applySample();
        }
        SnapshotManager?.markDirty?.();
        SnapshotManager?.updateButtons?.();
        root.OSA?.state?.debouncedAutoSave?.();
        switchTab('code');
        log(t('sampleLoadedToast', { name: spec.title }), 'info', { stage: 'SYSTEM', mode: 'code' });
        return true;
    }

    const POST_EXPORT_CONFIG = {
        githubUrl: 'https://github.com/Antiai-OC/OdinSheet-Agent',
        coffeeUrl: '',
        intlSponsor: {
            enabled: true,
            imageUrl: '',
            href: 'https://github.com/Antiai-OC/OdinSheet-Agent'
        }
    };

    const POST_EXPORT_SESSION_KEY = 'osa_post_export_shown';
    let postExportModalShown = false;
    let postExportKeyHandler = null;

    function hasShownPostExportInTab() {
        if (postExportModalShown) return true;
        try {
            return typeof sessionStorage !== 'undefined' && sessionStorage.getItem(POST_EXPORT_SESSION_KEY) === '1';
        } catch (_) {
            return false;
        }
    }

    function markPostExportShownInTab() {
        postExportModalShown = true;
        try {
            if (typeof sessionStorage !== 'undefined') {
                sessionStorage.setItem(POST_EXPORT_SESSION_KEY, '1');
            }
        } catch (_) {}
    }

    function closePostExportModal() {
        const overlay = document.getElementById('post-export-modal');
        if (postExportKeyHandler) {
            document.removeEventListener('keydown', postExportKeyHandler);
            postExportKeyHandler = null;
        }
        if (!overlay) return;
        overlay.classList.remove('is-open');
        setTimeout(() => {
            if (overlay.parentNode) overlay.parentNode.removeChild(overlay);
        }, 180);
    }

    function showPostExportModal(filename, options = {}) {
        const force = Boolean(options && options.force);
        const isHosted = typeof root.OSA?.core?.isHostedOrigin === 'function'
            ? root.OSA.core.isHostedOrigin(options && options.location)
            : String(typeof window !== 'undefined' && window.location ? window.location.hostname : '').trim().toLowerCase() === 'osa.101984.xyz';
        if (!force && !isHosted) return false;
        if (!force && hasShownPostExportInTab()) return false;
        if (typeof document === 'undefined' || !document.body) return false;

        markPostExportShownInTab();

        const existing = document.getElementById('post-export-modal');
        if (existing && existing.parentNode) existing.parentNode.removeChild(existing);
        if (postExportKeyHandler) {
            document.removeEventListener('keydown', postExportKeyHandler);
            postExportKeyHandler = null;
        }

        const safeFile = escapeHtml(String(filename || 'OSA_Export.xlsx'));
        const zh = isChineseUI();
        const githubHref = escapeHtml(POST_EXPORT_CONFIG.githubUrl);
        const coffeeUrl = String(POST_EXPORT_CONFIG.coffeeUrl || '').trim();
        const starIcon = '<svg width="13" height="13" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/></svg>';
        const coffeeIcon = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M17 8h1a4 4 0 1 1 0 8h-1"/><path d="M3 8h14v9a4 4 0 0 1-4 4H7a4 4 0 0 1-4-4Z"/><line x1="6" y1="2" x2="6" y2="4"/><line x1="10" y1="2" x2="10" y2="4"/><line x1="14" y1="2" x2="14" y2="4"/></svg>';

        let bodyHtml = '';
        if (zh) {
            bodyHtml = `
                <div class="post-export-support-box">
                    <div class="post-export-eyebrow">${escapeHtml(t('postExportEyebrow'))}</div>
                    <p class="post-export-desc">${escapeHtml(t('postExportBody'))}</p>
                    <div class="post-export-actions">
                        <a class="post-export-btn post-export-btn-primary" href="${githubHref}" target="_blank" rel="noopener noreferrer">${starIcon}<span>${escapeHtml(t('postExportStarBtn'))}</span></a>
                        <button type="button" class="post-export-btn post-export-btn-secondary" data-pe-action="coffee">${coffeeIcon}<span>${escapeHtml(t('postExportCoffeeBtn'))}</span></button>
                    </div>
                    <div class="post-export-coffee-note" id="post-export-coffee-note">${escapeHtml(t('postExportCoffeeSoon'))}</div>
                </div>`;
        } else {
            const sponsor = POST_EXPORT_CONFIG.intlSponsor;
            const sponsorHref = escapeHtml(sponsor.href || POST_EXPORT_CONFIG.githubUrl);
            let sponsorHtml = '';
            if (sponsor.enabled) {
                if (sponsor.imageUrl) {
                    sponsorHtml = `
                        <a class="post-export-sponsor-card has-image" href="${sponsorHref}" target="_blank" rel="noopener noreferrer">
                            <img class="post-export-sponsor-img" src="${escapeHtml(sponsor.imageUrl)}" alt="${escapeHtml(t('postExportSponsoredTag'))}">
                            <span class="post-export-sponsor-tag">${escapeHtml(t('postExportSponsoredTag'))}</span>
                        </a>`;
                } else {
                    sponsorHtml = `
                        <a class="post-export-sponsor-card" href="${sponsorHref}" target="_blank" rel="noopener noreferrer">
                            <span class="post-export-sponsor-tag">${escapeHtml(t('postExportSponsorTag'))}</span>
                            <div class="post-export-sponsor-kicker">${escapeHtml(t('postExportSponsorKicker'))}</div>
                            <div class="post-export-sponsor-headline">${escapeHtml(t('postExportSponsorHeadline'))}</div>
                            <div class="post-export-sponsor-cta">${escapeHtml(t('postExportSponsorCta'))}</div>
                        </a>`;
                }
            }
            bodyHtml = `
                ${sponsorHtml}
                <div class="post-export-actions">
                    <a class="post-export-btn post-export-btn-tinted" href="${githubHref}" target="_blank" rel="noopener noreferrer">${starIcon}<span>${escapeHtml(t('postExportStarBtn'))}</span></a>
                    <button type="button" class="post-export-btn post-export-btn-soft" data-pe-action="coffee">${coffeeIcon}<span>${escapeHtml(t('postExportCoffeeBtn'))}</span></button>
                </div>
                <div class="post-export-coffee-note" id="post-export-coffee-note">${escapeHtml(t('postExportCoffeeSoon'))}</div>`;
        }

        const overlay = document.createElement('div');
        overlay.id = 'post-export-modal';
        overlay.className = 'post-export-overlay';
        overlay.setAttribute('role', 'dialog');
        overlay.setAttribute('aria-modal', 'true');
        overlay.setAttribute('aria-labelledby', 'post-export-title');
        overlay.innerHTML = `
            <div class="post-export-card" data-edition="${zh ? 'zh' : 'intl'}">
                <div class="post-export-header">
                    <div class="post-export-title-wrap">
                        <span class="post-export-check" aria-hidden="true">
                            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
                        </span>
                        <h3 class="post-export-title" id="post-export-title">${escapeHtml(t('postExportTitle'))}</h3>
                    </div>
                    <button type="button" class="post-export-close" data-pe-action="close" aria-label="${escapeHtml(t('btnClose'))}" title="${escapeHtml(t('btnClose'))}">
                        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                    </button>
                </div>
                <div class="post-export-file-strip">
                    <div class="post-export-file-main">
                        <svg class="post-export-file-icon" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
                        <span class="post-export-filename" title="${safeFile}">${safeFile}</span>
                    </div>
                    <span class="post-export-file-hint">${escapeHtml(t('postExportCheckBar'))}</span>
                </div>
                ${bodyHtml}
                <div class="post-export-footer">
                    <button type="button" class="post-export-continue" data-pe-action="close">${escapeHtml(t('postExportContinue'))}</button>
                </div>
            </div>`;

        overlay.addEventListener('click', (e) => {
            if (e.target === overlay) {
                closePostExportModal();
                return;
            }
            const actionEl = e.target.closest('[data-pe-action]');
            if (!actionEl) return;
            const act = actionEl.getAttribute('data-pe-action');
            if (act === 'close') {
                closePostExportModal();
            } else if (act === 'coffee') {
                if (coffeeUrl) {
                    window.open(coffeeUrl, '_blank', 'noopener,noreferrer');
                } else {
                    const note = overlay.querySelector('#post-export-coffee-note');
                    if (note) note.classList.toggle('is-visible');
                }
            }
        });

        postExportKeyHandler = (e) => {
            if (e.key === 'Escape') closePostExportModal();
        };
        document.addEventListener('keydown', postExportKeyHandler);

        document.body.appendChild(overlay);
        if (typeof requestAnimationFrame === 'function') {
            requestAnimationFrame(() => overlay.classList.add('is-open'));
        } else {
            overlay.classList.add('is-open');
        }
        return true;
    }

    function resetPostExportModalSession() {
        postExportModalShown = false;
        try {
            if (typeof sessionStorage !== 'undefined') {
                sessionStorage.removeItem(POST_EXPORT_SESSION_KEY);
            }
        } catch (_) {}
    }

    root.OSA.ui = {
        StructuredLogBus,
        log,
        scrollLogsToBottom,
        renderModelProfiles,
        selectModelProfile,
        loadSampleWorkbook,
        showPostExportModal,
        closePostExportModal,
        resetPostExportModalSession,
        POST_EXPORT_CONFIG,
        applyLanguageUI,
        changeLanguage,
        changeTheme,
        applyTheme,
        updateCustomThemeHue,
        buildCustomThemePalette,
        switchTab,
        toggleSidebarMax,
        collapseConfigPanel,
        updateSelectionBadge,
        toggleInputExpand,
        toggleProxyInput,
        setPromptMode,
        clearChatMemory,
        previewFile,
        attachFileToAI,
        classifyDroppedFile,
        handleDroppedFiles,
        initGlobalFileDropZone,
        clearFile,
        openPivotBuilder,
        closePivotBuilder,
        togglePivotBuilder,
        renderPivotBuilderFields,
        executePivotBuilder,
        openChartInspector,
        closeChartInspector,
        renderChartInspectorCols,
        saveChartInspector,
        openCacheModal,
        closeCacheModal,
        confirmClearCache,
        renderSyncConflictBanner,
        registerOfflineAppShell,
        initEventDispatchers,
        initApp
    };

    root.log = log;
    root.openPivotBuilder = openPivotBuilder;
    root.closePivotBuilder = closePivotBuilder;
    root.togglePivotBuilder = togglePivotBuilder;
    root.openChartInspector = openChartInspector;
    root.closeChartInspector = closeChartInspector;
    root.toggleInputExpand = toggleInputExpand;
    root.initApp = initApp;

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initApp);
    } else {
        initApp();
    }

})(typeof window !== 'undefined' ? window : globalThis);
