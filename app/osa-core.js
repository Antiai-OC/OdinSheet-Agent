/**
 * OSA Core Infrastructure & Canonical Model
 * 包含：单根命名空间 (OSA)、错误类型体系、国际化字典 (I18N)、坐标与范围换算、通用单元格工具、工作簿规范模型 (CanonicalWorkbookState)
 * (C) OdinCode - OdinSheet Agent (OSA)
 */
(function (global) {
    'use strict';

    if (global.OSA && global.OSA._isReady) return;

    // --- 1. 国际化注册表与语言识别 ---
    const SUPPORTED_LOCALES = Object.freeze([
        Object.freeze({ code: 'en', label: 'English', bcp47: 'en-US' }),
        Object.freeze({ code: 'zh-CN', label: '简体中文', bcp47: 'zh-CN', file: 'app/locales/zh-CN.js' }),
        Object.freeze({ code: 'zh-TW', label: '繁體中文', bcp47: 'zh-TW', file: 'app/locales/zh-TW.js' }),
        Object.freeze({ code: 'ja', label: '日本語', bcp47: 'ja-JP', file: 'app/locales/ja.js' }),
        Object.freeze({ code: 'ko', label: '한국어', bcp47: 'ko-KR', file: 'app/locales/ko.js' }),
        Object.freeze({ code: 'de', label: 'Deutsch', bcp47: 'de-DE', file: 'app/locales/de.js' }),
        Object.freeze({ code: 'fr', label: 'Français', bcp47: 'fr-FR', file: 'app/locales/fr.js' }),
        Object.freeze({ code: 'es', label: 'Español', bcp47: 'es-ES', file: 'app/locales/es.js' }),
        Object.freeze({ code: 'pt', label: 'Português', bcp47: 'pt-BR', file: 'app/locales/pt.js' })
    ]);

    function matchSupportedLocale(lang) {
        const raw = String(lang || '').trim().toLowerCase().replace(/_/g, '-');
        if (!raw) return null;
        const exact = SUPPORTED_LOCALES.find(l => l.code.toLowerCase() === raw);
        if (exact) return exact.code;
        if (/^zh-(tw|hk|mo|hant)\b/.test(raw)) {
            const hant = SUPPORTED_LOCALES.find(l => l.code === 'zh-TW');
            if (hant) return hant.code;
        }
        const primary = raw.split('-')[0];
        const byPrimary = SUPPORTED_LOCALES.find(l => l.code.toLowerCase().split('-')[0] === primary);
        return byPrimary ? byPrimary.code : null;
    }

    function normalizeAppLanguage(lang) {
        return matchSupportedLocale(lang) || 'en';
    }

    function detectBrowserLang() {
        try {
            if (typeof navigator === 'undefined') return 'en';
            const list = (Array.isArray(navigator.languages) && navigator.languages.length > 0)
                ? navigator.languages
                : [navigator.language];
            for (const candidate of list) {
                const matched = matchSupportedLocale(candidate);
                if (matched) return matched;
            }
            return 'en';
        } catch (_) {
            return 'en';
        }
    }

    function resolveInitialLanguage(savedConfig) {
        if (savedConfig && savedConfig.langManuallySelected === true && savedConfig.lang) {
            return normalizeAppLanguage(savedConfig.lang);
        }
        return detectBrowserLang();
    }

    function getLocaleBcp47(lang) {
        const code = normalizeAppLanguage(lang !== undefined ? lang : getCurrentLanguage());
        const entry = SUPPORTED_LOCALES.find(l => l.code === code);
        return (entry && entry.bcp47) || 'en-US';
    }

    // --- 2. 运行时当前语言查询 ---
    function getCurrentLanguage() {
        const state = (global.OSA && global.OSA.state && global.OSA.state.AppState) || (typeof AppState !== 'undefined' ? AppState : null);
        return normalizeAppLanguage(state ? state.lang : detectBrowserLang());
    }

    function isChineseUI() {
        return getCurrentLanguage().startsWith('zh');
    }

    // --- 3. 国际化字典（内置 en 兜底，其余语言按需从 app/locales/ 懒加载） ---
    const I18N = {
        en: {
            themeLight: "First Snow", themeDark: "Fireside", themeBlue: "Nordic Mist", themeGreen: "Cedar Dew", themeYellow: "Parchment", themePurple: "Dusk Lilac", themePink: "First Sakura", themeOrange: "Sunset Clay", themeCustom: "Custom",
            customThemeHueTitle: "Drag slider to customize theme hue",
            customThemeModeTitle: "Switch custom theme Light / Dark",
            btnUndo: "Undo", btnRedo: "Redo", btnImport: "Import", btnExport: "Export", btnClear: "Clear",
            btnImportTitle: "Click or drop .xlsx, .xls, .numbers, .ods, .xlsb, .csv, .tsv, .txt, .json files",
            btnMaximizeTitle: "Maximize/Restore Sidebar",
            btnCollapseSidebarTitle: "Collapse AI sidebar (Cmd+\\)",
            btnExpandSidebarTitle: "Expand AI sidebar (Cmd+\\)",
            btnExpandTitle: "Expand input box", btnRestoreTitle: "Restore input box", btnAttachTitle: "Attach image or file (drag & drop supported)",
            btnClose: "Close",
            btnUndoTitle: "Undo previous workbook state (Ctrl+Z)", btnRedoTitle: "Redo to next workbook state (Ctrl+Y)",
            inputPlaceholderRunning: "AI is processing. You can type next prompt here ahead of time...",
            taskAbortedRestored: "Task aborted by user; workbook restored to state before command was sent.",
            savedStatus: "Saved", settingsTitle: "Engine & Advanced Settings", apiBaseUrl: "API Base URL", corsProxy: "CORS Proxy",
            proxyPlaceholder: "Proxy prefix, e.g.: https://xxx.xxx.xxx?url=", apiKey: "API Key", waitingFetch: "Waiting to fetch...",
            btnFetch: "Fetch", tokenLimit: "AI Scope:", tokenLimitTitle: "Toggle off (or set 0/blank) for unlimited reading across all populated rows, cols, and sheets. Keep on for large workbooks or small local models.", rowLabel: "Rows", colLabel: "Cols", sheetLabel: "Sheets", chatMemory: "Chat Memory:",
            btnClearLogs: "Clear Logs", btnExportMd: "Export MD", tabOperation: "Operation", tabChat: "Chat", tabGuide: "Guide", tabGithub: "OSA",
            selectionOnly: "Selected Range Only", inputPlaceholder: "Enter command (Enter for new line, Cmd+Enter to send)...",
            dangerTitle: "⚠️ Danger Zone", dangerDesc: "Are you sure you want to clear all local cache data?\nThis action cannot be undone!", btnCancel: "Cancel", btnConfirm: "Confirm Clear",
            promptModeLabel: "Prompt & Rules", promptStandard: "Standard", promptCustom: "Append Rules",
            customPromptPlaceholder: "Enter custom business domain rules here (appended to system prompt, saved automatically)...",
            noChatHistory: "No chat history to export!", importFail: "Failed to recognize file or workbook is empty!", missingConfig: "Please configure API Base URL, API Key and select a valid model first!",
            importNumbersHint: "Unable to parse this Apple Numbers file directly (it may be password-protected or from an unsupported legacy version).\n\n💡 Tip: Export it as Excel (.xlsx) or CSV from Numbers (File -> Export To) for the cleanest import.",
            importSheetJSUnavailable: "Multi-format spreadsheet parser is not ready yet. Please refresh and try again.",
            importUnsupportedExt: "Unrecognized file format: .{ext}. Supported: .xlsx, .xlsm, .xlsb, .xls, .numbers, .ods, .csv, .tsv, .txt, .json, or images",
            dropOverlayTitle: "Drop File to Import",
            dropOverlaySubtitle: "Spreadsheets (.xlsx / .xls / .numbers / .ods / .csv / .json) open directly · Images attach to AI",
            dropBusyHint: "AI is currently running. Wait for it to finish or stop it before dropping files.",
            taskAborted: "Task aborted by user", attachedFile: "Attached File", aiAnalyst: "Muninn", copyMd: "📋 Copy Markdown", copied: "Copied!", btnEditCode: "Edit script", btnRunCode: "Run script",
            stepReq: "Step {step}: Requesting AI...", stepRetryReq: "Self-repair retry {retry}: Requesting AI (max {max} retries)...",
            aiThought: "AI Thought & Execution Plan:", codeErrRetry: "Execution error, triggering self-repair... Error details:\n{msg}",
            repairFail: "Self-repair attempts exhausted. Operation aborted and rolled back safely.", netFail: "Network error (retried {max} times): ", netRetry: "Network glitch, retrying ({attempt})...",
            fetchModelsFail: "Failed to fetch models. Please check Base URL and API Key.", apiKeyRequired: "Please enter API Key first.", sysReady: "OdinSheet Agent ready. Waiting for instructions...",
            chatWelcome: "Hello, I'm Muninn. Select any range or ask about your sheet, and I'll distill the numbers, formulas, and key insights.",
            termCleared: "Session memory cleared. Terminal reset.", chatCleared: "Session memory cleared. Terminal reset.",
            meLabel: "Me", execCode: "Execute Code", sysPromptLabel: "System Notice",
            exportExcelUnavailable: "Excel export service is not ready yet.", exportFail: "Export failed: ",
            cacheRestoreSuccess: "Local workbook restored: {title}", cacheRestoreFail: "Failed to restore workbook cache: {message}",
            pvtModalTitle: "📊 Pivot Table & Chart Builder", pvtDragHint: "Drag header to move", pvtSourceSheet: "Source Sheet:",
            pvtPoolLabel: "📋 Fields (Drag to quadrants or click +button)", pvtQuadFilters: "🔍 Filters (Slicer)", pvtQuadCols: "📐 Columns",
            pvtQuadRows: "📑 Rows (Hierarchy)", pvtQuadVals: "🔢 Values (Smart Agg)", pvtCalcLabel: "➕ Calculated Field (Custom Formula)",
            pvtCalcNamePh: "Field Name (e.g. Margin)", pvtCalcFormulaPh: "Click pills above (e.g. Profit / Sales)", pvtShowChart: "Generate Pivot Chart",
            pvtAllValues: "All Values", pvtMoveUp: "Move Up", pvtMoveDown: "Move Down",
            pvtCalcMissingName: "Please enter a calculated field name", pvtCalcMissingFormula: "Please enter a formula", pvtCalcValid: "Formula syntax is valid",
            pvtBuildSuccess: "🚀 Pivot analysis generated successfully!",
            pvtAggSum: "SUM", pvtAggAverage: "AVERAGE", pvtAggCount: "COUNT", pvtAggMax: "MAX", pvtAggMin: "MIN",
            pvtOutputUnclassified: "(Blank)", pvtOutputSummary: "Summary", pvtOutputDimension: "Dimension", pvtOutputCalculated: "Calculated", pvtOutputGrandTotal: "Grand Total",
            pvtSheetPrefix: "Pivot_", pvtChartSuffix: "Pivot Chart",
            chartColumn: "Column Chart", chartBar: "Bar Chart", chartLine: "Line Chart", chartArea: "Area Chart", chartPie: "Pie Chart", chartDoughnut: "Doughnut Chart", chartRadar: "Radar Chart", chartScatter: "Scatter Plot",
            pvtApplyBtn: "🚀 Build / Refresh Pivot", pvtDropHint: "Drag fields here",
            pvtFormulaValid: "Formula syntax is valid", pvtFormulaInvalid: "Invalid formula or references nonexistent fields",
            ciInsertTitle: "📊 Insert Interactive Chart", ciEditTitle: "📊 Edit Chart Configuration", ciSaveRefresh: "💾 Save & Update Chart", ciCreateChart: "🚀 Create Chart",
            ciTitleLabel: "Chart Title", ciTitlePlaceholder: "e.g. Annual Department Sales", ciTypeLabel: "Chart Type", ciRangeLabel: "Data Range",
            ciRangePlaceholder: "e.g. A2:E7", ciPickRangeBtn: "🎯 Capture Range", ciPickTitle: "Select or drag over the data range in the sheet",
            ciPickingHint: "🖱️ Select cells on sheet...", ciSelectRangeFirst: "Please specify or capture a data range first", ciInvalidRangeFormat: "Invalid range format (e.g. A1:D10)",
            ciRestoreHint: "💡 Recently closed chart: ", ciRestoreBtn: "↩️ Restore Chart", ciRestoredSuccess: "Chart restored successfully!",
            ciCategoryLabel: "Category / Dimension (X-Axis or Pie Labels)", ciValuesLabel: "Metric Value Columns (Select one or more)", ciToPivotTitle: "Open Pivot Table & Multi-dimensional Analysis",
            ciToPivotBtn: "🔀 Switch to Pivot", ciTypeColumn: "📊 Column Chart (Vertical)", ciTypeBar: "📶 Bar Chart (Horizontal)", ciTypeLine: "📈 Line Chart", ciTypeArea: "⛰️ Area Chart",
            ciTypePie: "🥧 Pie Chart", ciTypeDoughnut: "🍩 Doughnut Chart", ciTypeRadar: "🕸️ Radar Chart", ciTypeScatter: "🔵 Scatter Plot", ciRangeRequired: "Please specify or capture a data range (e.g. A1:D10)!",
            ciValueRequired: "Please select at least one metric value column!", ciInvalidRange: "Invalid data range, unable to parse coordinates!", ciColumnFallback: "Column {col}",
            ciCreated: "ECharts interactive chart created successfully!", ciUpdated: "ECharts interactive chart updated!", chartEditButton: "Edit", chartEditTitle: "Open chart inspector",
            chartDeleteTitle: "Delete chart", chartResizeTitle: "Drag to resize chart",
            errChartNotFound: "Chart not found: {id}", httpFail: "HTTP request failed ({status}): ",
            chartReadFail: "Failed to read worksheet data matrix.", chartCanvasUnavailable: "Chart host canvas is unavailable.",
            chartModuleUnavailable: "Failed to load the ECharts engine on demand.",
            execSuccess: "Applied and verified.", taskDoneNoCode: "Command processed. No workbook code mutation was needed.",
            syncBannerUpdatedClean: "Another tab updated this workbook. Auto-save is paused here to prevent overwriting.",
            syncBannerUpdatedDirty: "Another tab saved a newer version while this tab has local edits (auto-save paused).",
            syncBannerCleared: "Another tab cleared the local cache. Auto-save is paused here.",
            syncBtnExportCurrent: "Export Current Copy",
            syncBtnLoadLatest: "Load Latest Version",
            syncBtnLoadEmpty: "Load Blank Sheet",
            syncBtnOverwrite: "Save This Tab as Latest",
            syncBtnResaveCurrent: "Save This Tab to Cache",
            syncAutoSavePaused: "Auto-save paused",
            syncLoadedLatest: "Synced latest workbook from local cache.",
            syncOverwritten: "Local cache updated with this tab's workbook.",
            unsupportedFormat: "Unsupported format",
            chatEmptyReply: "The model returned an empty reply (it may have exhausted output tokens during reasoning). Please retry.",
            noCodeLead: "No workbook code mutation was needed.",
            noCodeGuideLabel: "Quick Guide",
            noCodeChatPrefix: "To analyze reasons or discuss data, please",
            noCodeChatBtn: "💬 Switch to Chat",
            noCodeEditPrefix: "To enrich or redesign the spreadsheet, specify your concrete requirements (e.g. ",
            noCodeEditSample: "Please add evaluation dimensions and weights, and format summary totals",
            noCodeEditSuffix: ").",
            guideTitle: "OdinSheet Agent Quick Guide",
            guideLead: "A calm, private AI spreadsheet stored in your browser. Works offline with everyday Excel formulas, pivots, and charts — even without an LLM.",
            guideS1Title: "1. Connect a Model",
            guideS1LocalHtml: "<strong>Local LLM</strong>: LM Studio / Ollama / vLLM at <code>http://127.0.0.1:1234/v1</code> (API Key optional; enable <strong>CORS</strong> in your server).",
            guideS1CloudHtml: "<strong>Cloud API</strong>: Any OpenAI-compatible endpoint; enable <strong>CORS Proxy</strong> if blocked. Click <strong>Fetch</strong> to pick a model.",
            guideS2Title: "2. Modes & Key Controls",
            guideS2OpHtml: "<strong>Operation</strong>: Edit cells, write formulas, format, and build charts/pivots (sending from Guide auto-switches here).",
            guideS2ChatHtml: "<strong>Chat</strong>: Read-only analysis with Muninn, structured Markdown reports, and one-click <strong>Export MD</strong>.",
            guideS2ControlsHtml: "<strong>Controls</strong>: <code>Selected Range Only</code> scopes AI to selected cells; <code>Token Limit</code> <code>0</code>/blank = full sheet; <code>Chat Memory</code> <code>0</code> = off; <code>Append Rules</code> adds persistent rules.",
            guideS3Title: "3. Files, Charts & Safety",
            guideS3DropHtml: "<strong>Drop Anywhere</strong>: Drop <code>.xlsx/.xls/.numbers/.ods/.csv/.json</code> to import; drop an image or use the attach button for vision-to-sheet.",
            guideS3ChartsHtml: "<strong>Charts & Pivots</strong>: Ask AI in plain language, or use the toolbar for the 4-quadrant Pivot Builder and 8 ECharts types.",
            guideS3UndoHtml: "<strong>Undo & <code>.xlsx</code> Sync</strong>: Auto-snapshot before each AI run (<code>Ctrl+Z/Y</code>); stopping mid-run rolls back cleanly. Exports standard <code>.xlsx</code> (lossless charts & conditional formats in OSA).",
            guideS4Title: "4. Shortcuts & Try a Prompt",
            guideKeysHtml: "<kbd>Cmd/Ctrl+Enter</kbd> Send · <kbd>Cmd/Ctrl+\\</kbd> Toggle sidebar · <kbd>Ctrl+Z/Y</kbd> Undo/Redo · <kbd>Esc</kbd> Close popups",
            guideTagOp: "Op",
            guideTagChat: "Chat",
            guideP1Label: "Build a 2026 Q1 regional dashboard (formulas, highlights & chart)",
            guideP1Prompt: "Starting at A1, create a 2026 Q1 Regional Performance table with 6 columns: Region, Target ($K), Actual ($K), Attainment, Gross Margin, Net Profit ($K), using these 5 rows (decimals for Gross Margin): North America (1200, 1400, 0.35), Europe (950, 750, 0.30), APAC (850, 900, 0.34), LATAM (600, 550, 0.28), MEA (500, 350, 0.30). Use =IFERROR(C2/B2,0) for Attainment and =C2*E2 for Net Profit, with a Row 7 \"Total / Avg\" summary using SUM (Target, Actual, Net Profit) and AVERAGE (Attainment, Gross Margin). Style Row 1 dark navy white bold and Row 7 light gray bold, format currency ($#,##0) and 0.0% percentages including Row 7, add thin borders and auto-fit columns. Add conditional formatting on D2:D6 (>= 1 light green, < 0.85 light red), and insert a column chart from A1:C6 titled \"Q1 Regional Target vs. Actual ($K)\".",
            guideP2Label: "Sort data rows by Attainment desc (keep totals) & add margin line chart",
            guideP2Prompt: "Sort the data rows descending by Attainment (keeping the header and bottom summary row intact), and add a line chart showing Gross Margin by Region.",
            guideP3Label: "Analyze attainment gaps, profit drivers, and top action items",
            guideP3Prompt: "Analyze regional attainment gaps, net profit contribution, and underperforming areas in this table, and give 3 concise action items.",
            guideFooterLink: "Full docs (Local LLM CORS & Formula Reference) →",
            profileCloud: "OSA Community",
            profileLmStudio: "LM Studio",
            profileOllama: "Ollama",
            profileCustom: "Custom",
            profileSave: "Save",
            profileSavePrompt: "Profile name:",
            profileDeleteTitle: "Delete profile",
            guideSamplesTitle: "One-Click Sample Workbooks",
            sampleSalesTitle: "Sales Ledger (12 rows)",
            sampleSalesSub: "Formulas · Filter · Pivot",
            sampleBudgetTitle: "Project Budget (8 rows)",
            sampleBudgetSub: "Variance · Alerts · Chart",
            sampleLoadedToast: "Loaded sample workbook: {name} (Ctrl+Z to undo).",
            diffCells: "{n} cells",
            diffRules: "{n} rules",
            diffCharts: "{n} charts",
            diffSheets: "{n} sheets",
            diffToggleTitle: "Inspect changes",
            diffJumpTitle: "Jump to cell",
            diffShowMore: "Show remaining {n} changes",
            diffCappedNote: "Showing first {shown} of {total} changes",
            postExportTitle: "Download Started",
            postExportCheckBar: "Check your download bar",
            postExportEyebrow: "AGPL-3.0 OPEN SOURCE · FREE COMMUNITY KEY",
            postExportBody: "OSA is free, open-source, and powered by community support. If it saved you time, we'd love a star.",
            postExportStarBtn: "Star on GitHub",
            postExportCoffeeBtn: "Buy a Coffee",
            postExportCoffeeSoon: "Tip jar is on the way — starring OSA on GitHub is already the best coffee you can buy us.",
            postExportSponsorTag: "Sponsor Spot",
            postExportSponsoredTag: "Sponsored",
            postExportSponsorKicker: "SPONSOR OPEN SOURCE",
            postExportSponsorHeadline: "Your brand here — support a calm, private AI spreadsheet",
            postExportSponsorCta: "Inquire on GitHub ↗",
            postExportContinue: "Continue"
        }
    };
    const SHEET_I18N = { en: {} };
    const FN_DESC_I18N = { en: {} };
    const _loadedLocales = new Set(['en']);

    function interpolateI18n(template, params) {
        let str = String(template);
        if (!params) return str;
        for (const k in params) {
            str = str.replaceAll(`{${k}}`, params[k]);
        }
        return str;
    }

    function lookupI18n(store, key, langOverride, params) {
        const lang = normalizeAppLanguage(langOverride !== undefined ? langOverride : getCurrentLanguage());
        const table = store[lang];
        const fallback = store.en;
        const raw = (table && table[key] !== undefined)
            ? table[key]
            : ((fallback && fallback[key] !== undefined) ? fallback[key] : key);
        return interpolateI18n(raw, params);
    }

    function registerLocale(code, bundle) {
        if (!bundle || typeof bundle !== 'object') return;
        const key = normalizeAppLanguage(code);
        if (bundle.ui && typeof bundle.ui === 'object') {
            I18N[key] = Object.assign(I18N[key] || {}, bundle.ui);
            _loadedLocales.add(key);
        }
        if (bundle.sheet && typeof bundle.sheet === 'object') {
            SHEET_I18N[key] = Object.assign(SHEET_I18N[key] || {}, bundle.sheet);
        }
        if (bundle.fnDesc && typeof bundle.fnDesc === 'object') {
            FN_DESC_I18N[key] = Object.assign(FN_DESC_I18N[key] || {}, bundle.fnDesc);
        }
    }

    async function loadLocale(lang) {
        const code = normalizeAppLanguage(lang);
        if (_loadedLocales.has(code)) return code;
        const entry = SUPPORTED_LOCALES.find(l => l.code === code);
        if (!entry || !entry.file) return code;
        await global.OSA.core.loadVendorScript(entry.file);
        return code;
    }

    function t(key, params) {
        return lookupI18n(I18N, key, undefined, params);
    }

    function tSheet(key, params, langOverride) {
        return lookupI18n(SHEET_I18N, key, langOverride, params);
    }

    function tFnDesc(name, langOverride) {
        return lookupI18n(FN_DESC_I18N, name, langOverride);
    }

    // --- 4. 辅助工具与 DOM 工具 ---
    function escapeHtml(str) {
        return String(str ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    function renderSafeMarkdown(text) {
        const raw = String(text ?? '');
        const placeholders = [];
        let placeholderIdx = 0;
        const applyInline = (escapedStr) => escapedStr
            .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
            .replace(/\*([^*]+)\*/g, '<em>$1</em>')
            .replace(/~~([^~]+)~~/g, '<del>$1</del>')
            .replace(/\[([^\]]+)\]\(((?:https?:\/\/|\/|#)[^\s'")]+)\)/g, '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>');

        let working = raw.replace(/```([a-zA-Z0-9_-]*)[^\S\r\n]*\r?\n([\s\S]*?)```/g, (_, lang, code) => {
            const key = `__OSA_BLOCK_${placeholderIdx++}__`;
            const safeLang = escapeHtml(lang || 'text');
            const safeCode = escapeHtml(code);
            placeholders.push({ key, html: `<pre><code class="language-${safeLang}">${safeCode}</code></pre>` });
            return '\n\n' + key + '\n\n';
        });

        working = working.replace(/`([^`\r\n]+)`/g, (_, code) => {
            const key = `__OSA_INLINE_${placeholderIdx++}__`;
            placeholders.push({ key, html: `<code>${escapeHtml(code)}</code>` });
            return key;
        });

        working = working.replace(/(?:^|\n)((?:\|[^\r\n]+\|\r?\n)(?:\|[\s\-:|]+\|\r?\n)(?:\|[^\r\n]+\|(?:\r?\n)?)+)/g, (match, tableBlock) => {
            const key = `__OSA_TBL_${placeholderIdx++}__`;
            const lines = tableBlock.trim().split(/\r?\n/).map(l => l.trim()).filter(Boolean);
            if (lines.length >= 2) {
                const parseRow = (line) => {
                    const trimmed = line.replace(/^\|/, '').replace(/\|$/, '');
                    return trimmed.split('|').map(c => c.trim());
                };
                const headerCells = parseRow(lines[0]);
                const bodyLines = lines.slice(2);
                let tblHtml = '<div class="osa-md-table-wrap"><table class="osa-md-table"><thead><tr>';
                for (const h of headerCells) {
                    tblHtml += `<th>${applyInline(escapeHtml(h))}</th>`;
                }
                tblHtml += '</tr></thead><tbody>';
                for (const bLine of bodyLines) {
                    const cells = parseRow(bLine);
                    tblHtml += '<tr>';
                    for (let i = 0; i < headerCells.length; i++) {
                        tblHtml += `<td>${applyInline(escapeHtml(cells[i] ?? ''))}</td>`;
                    }
                    tblHtml += '</tr>';
                }
                tblHtml += '</tbody></table></div>';
                placeholders.push({ key, html: tblHtml });
                return '\n\n' + key + '\n\n';
            }
            return match;
        });

        let escaped = escapeHtml(working);

        escaped = applyInline(
            escaped
                .replace(/^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/gm, '<hr>')
                .replace(/^#### (.*$)/gim, '<h4>$1</h4>')
                .replace(/^### (.*$)/gim, '<h3>$1</h3>')
                .replace(/^## (.*$)/gim, '<h2>$1</h2>')
                .replace(/^# (.*$)/gim, '<h1>$1</h1>')
                .replace(/^&gt;\s?(.*$)/gim, '<blockquote>$1</blockquote>')
                .replace(/^\s*[-*]\s+(.*$)/gim, '<uli>$1</uli>')
                .replace(/^\s*(\d+)\.\s+(.*$)/gim, '<oli data-n="$1">$2</oli>')
        )
            .replace(/(<uli>.*<\/uli>(\r?\n)?)+/gi, (listBlock) => `<ul>${listBlock.replace(/<\/?uli>/g, m => (m === '<uli>' ? '<li>' : '</li>')).replace(/\r?\n/g, '')}</ul>`)
            .replace(/(<oli data-n="\d+">.*?<\/oli>(\r?\n)?)+/gi, (listBlock) => {
                const firstM = listBlock.match(/<oli data-n="(\d+)">/);
                const startAttr = firstM && Number(firstM[1]) > 1 ? ` start="${firstM[1]}"` : '';
                return `<ol${startAttr}>${listBlock.replace(/<oli data-n="\d+">/g, '<li>').replace(/<\/oli>/g, '</li>').replace(/\r?\n/g, '')}</ol>`;
            })
            .replace(/\r?\n/g, '<br>')
            .replace(/(?:<br>\s*)*(<\/?(?:ul|ol|li|hr|table|thead|tbody|tr|th|td|h1|h2|h3|h4|blockquote|pre)\s*\/?>)(?:\s*<br>)*/gi, '$1');

        // 使用回调函数还原占位块，避免代码中的 $& / $1 等模式被 String.replace 误解析
        for (const item of placeholders) {
            escaped = escaped.replace(item.key, () => item.html);
        }

        return escaped;
    }

    function readCell(sheetOrR, rOrC, maybeC) {
        let sheet = null;
        let r = 0;
        let c = 0;

        if (typeof sheetOrR === 'string' && rOrC === undefined && maybeC === undefined) {
            const parsed = parseA1String(sheetOrR);
            if (parsed) {
                sheet = parsed.sheet ? (global.odinsheet?.resolveSheet(parsed.sheet) ?? null) : (global.odinsheet?.getActiveSheet() ?? null);
                r = parsed.row[0];
                c = parsed.column[0];
            } else {
                return null;
            }
        } else if (typeof sheetOrR === 'number' && typeof rOrC === 'number' && maybeC === undefined) {
            sheet = global.odinsheet?.getActiveSheet() ?? null;
            r = sheetOrR;
            c = rOrC;
        } else {
            if (typeof sheetOrR === 'string' || typeof sheetOrR === 'number') {
                sheet = global.odinsheet?.resolveSheet(sheetOrR) ?? null;
            } else {
                sheet = sheetOrR || (global.odinsheet?.getActiveSheet() ?? null);
            }
            r = Number(rOrC) || 0;
            c = Number(maybeC) || 0;
        }

        if (!sheet) return null;
        if (typeof sheet.getCell === 'function') return sheet.getCell(r, c);
        if (Array.isArray(sheet.data)) return sheet.data[r]?.[c] ?? null;
        return null;
    }

    function forEachSheetCell(sheet, callback) {
        if (!sheet || typeof callback !== 'function') return;
        if (typeof sheet.forEachCell === 'function') {
            sheet.forEachCell(callback);
            return;
        }
        if (Array.isArray(sheet.data)) {
            for (let r = 0; r < sheet.data.length; r++) {
                const row = sheet.data[r];
                if (!Array.isArray(row)) continue;
                for (let c = 0; c < row.length; c++) {
                    const cell = row[c];
                    if (cell !== null && cell !== undefined) callback(cell, r, c);
                }
            }
        } else if (Array.isArray(sheet.celldata)) {
            sheet.celldata.forEach(item => {
                if (item && item.v !== null && item.v !== undefined) {
                    callback(item.v, item.r, item.c);
                }
            });
        }
    }

    const _vendorPromises = new Map();
    function loadVendorScript(src) {
        if (_vendorPromises.has(src)) return _vendorPromises.get(src);
        const p = new Promise((resolve, reject) => {
            if (typeof document === 'undefined') return resolve();
            const s = document.createElement('script');
            s.src = src;
            s.async = true;
            s.onload = () => resolve();
            s.onerror = (err) => {
                _vendorPromises.delete(src);
                reject(new Error(`Failed to load script: ${src}`));
            };
            document.head.appendChild(s);
        });
        _vendorPromises.set(src, p);
        return p;
    }

    function isCodeSyntacticallyValid(codeStr) {
        if (!codeStr || typeof codeStr !== 'string') return false;
        try {
            new Function(`"use strict"; return (async () => {\n${codeStr}\n});`);
            return true;
        } catch (_) {
            return false;
        }
    }

    const THINKING_BLOCK_SPECS = [
        { open: /<think>/i, close: /<\/think>/i },
        { open: /<thinking>/i, close: /<\/thinking>/i },
        { open: /<thought>/i, close: /<\/thought>/i },
        { open: /<seed:think>/i, close: /<\/seed:think>/i },
        { open: /\[THINK\]/i, close: /\[\/THINK\]/i },
        { open: /◁think▷/i, close: /◁\/think▷/i },
        { open: /<\|START_THINKING\|>/i, close: /<\|END_THINKING\|>/i },
        { open: /<\|begin_of_thought\|>/i, close: /<\|end_of_thought\|>/i },
        { open: /<\|content_thinking\|>/i, close: /<\|end_message\|>|(?=<\|content_text\|>)/i },
        { open: /(?:<\|start\|>[^<\n]*?)?<\|channel\|>analysis<\|message\|>/i, close: /<\|end\|>|(?=<\|start\|>|<\|channel\|>final<\|message\|>)/i, keepIfUnclosedAtEnd: true },
        { open: /<\|channel>thought\b/i, close: /<channel\|>/i }
    ];

    const STREAM_HOLD_PREFIXES = [
        '<think>', '</think>', '<thinking>', '</thinking>', '<thought>', '</thought>',
        '<seed:think>', '</seed:think>', '[THINK]', '[/THINK]', '◁think▷', '◁/think▷',
        '<|START_THINKING|>', '<|END_THINKING|>', '<|begin_of_thought|>', '<|end_of_thought|>',
        '<|content_thinking|>', '<|content_text|>', '<|message_model|>', '<|end_message|>',
        '<|channel|>analysis<|message|>', '<|channel|>final<|message|>',
        '<|start|>', '<|end|>', '<|return|>', '<|channel>thought', '<channel|>', '<|turn>', '<turn|>'
    ];

    const IMPLICIT_THINKING_CLOSE_RE = /<\/think>|<\/thinking>|<\/thought>|<\/seed:think>|\[\/THINK\]|◁\/think▷|<\|END_THINKING\|>|<\|end_of_thought\|>|<channel\|>/i;

    function stripProtocolTokens(str) {
        if (!str || typeof str !== 'string') return '';
        return str
            .replace(/<\|start\|>[^<\n]*?<\|channel\|>[^<]*?<\|message\|>/gi, '')
            .replace(/<\|channel\|>[\s\S]*?<\|message\|>/gi, '')
            .replace(/<\|channel\|>[^<{]*/gi, '')
            .replace(/<\|(?:channel|turn)>(?:model|user|system|assistant|thought|final|analysis)?/gi, '')
            .replace(/<(?:channel|turn)\|>/gi, '')
            .replace(/<\|[\s\S]*?\|>/g, '')
            .replace(/<\/?(?:tool_call|tools|thought|output)>/gi, '')
            .replace(/\[\/?(?:INST|TOOL_CALLS|TOOLS)\]/gi, '')
            .replace(/<\/?s>/gi, '')
            .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
    }

    function holdIncompleteTagTail(str) {
        const idx = Math.max(str.lastIndexOf('<'), str.lastIndexOf('['), str.lastIndexOf('◁'));
        if (idx === -1 || str.length - idx > 40) return str;
        const tail = str.slice(idx);
        const tailLower = tail.toLowerCase();
        const isPartial = tail.startsWith('<|')
            || STREAM_HOLD_PREFIXES.some(p => p.toLowerCase().startsWith(tailLower) && tailLower.length < p.length);
        return isPartial ? str.slice(0, idx) : str;
    }

    function splitThinkingAndContent(str, options = {}) {
        if (!str || typeof str !== 'string') return { thinking: '', content: '' };
        const streaming = Boolean(options.streaming);
        const thinkingParts = [];
        const contentParts = [];
        let pos = 0;

        while (pos < str.length) {
            const rest = str.slice(pos);
            let bestSpec = null;
            let bestMatch = null;
            for (const spec of THINKING_BLOCK_SPECS) {
                const m = spec.open.exec(rest);
                if (m && (!bestMatch || m.index < bestMatch.index)) {
                    bestMatch = m;
                    bestSpec = spec;
                }
            }
            if (!bestMatch) {
                contentParts.push(rest);
                break;
            }
            if (bestMatch.index > 0) {
                contentParts.push(rest.slice(0, bestMatch.index));
            }
            const bodyStart = pos + bestMatch.index + bestMatch[0].length;
            const afterOpen = str.slice(bodyStart);
            const closeMatch = bestSpec.close.exec(afterOpen);
            if (!closeMatch) {
                if (!streaming && bestSpec.keepIfUnclosedAtEnd) {
                    contentParts.push(afterOpen);
                } else {
                    thinkingParts.push(afterOpen);
                }
                break;
            }
            thinkingParts.push(afterOpen.slice(0, closeMatch.index));
            pos = bodyStart + closeMatch.index + closeMatch[0].length;
        }

        let rawContent = contentParts.join('');
        if (thinkingParts.length === 0) {
            const orphanClose = IMPLICIT_THINKING_CLOSE_RE.exec(rawContent);
            if (orphanClose) {
                thinkingParts.push(rawContent.slice(0, orphanClose.index));
                rawContent = rawContent.slice(orphanClose.index + orphanClose[0].length);
            }
        }
        if (streaming) rawContent = holdIncompleteTagTail(rawContent);
        const content = stripProtocolTokens(rawContent);
        const thinking = thinkingParts.join('\n').replace(/^\s+|\s+$/g, '');
        return { thinking, content };
    }

    function stripControlTokens(str) {
        if (!str || typeof str !== 'string') return '';
        return splitThinkingAndContent(str, { streaming: false }).content;
    }

    function downloadBlob(blob, filename) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 0);
    }

    const VALID_STYLE_KEYS = Object.freeze([
        'bg', 'fc', 'ff', 'fs', 'bl', 'it', 'un', 'cl', 'ht', 'vt', 'tr', 'tb', 'ct', 'ps', 'link', 'linkTooltip'
    ]);
    const VALID_STYLE_KEY_SET = new Set(VALID_STYLE_KEYS);

    const FILTER_OP_ALIASES = {
        '>': 'gt', 'greaterThan': 'gt', 'gt': 'gt',
        '>=': 'gte', 'greaterThanOrEqual': 'gte', 'gte': 'gte',
        '<': 'lt', 'lessThan': 'lt', 'lt': 'lt',
        '<=': 'lte', 'lessThanOrEqual': 'lte', 'lte': 'lte',
        '==': 'equals', '=': 'equals', 'eq': 'equals', 'equal': 'equals', 'equals': 'equals',
        '!=': 'not_equals', '<>': 'not_equals', 'neq': 'not_equals', 'notEqual': 'not_equals', 'not_equals': 'not_equals',
        'contains': 'contains', 'includeText': 'contains', 'textContains': 'contains',
        'not_contains': 'not_contains', 'notContains': 'not_contains',
        'starts_with': 'starts_with', 'startsWith': 'starts_with',
        'ends_with': 'ends_with', 'endsWith': 'ends_with',
        'num_equals': 'num_equals',
        'in': 'in', 'not_in': 'not_in', 'notIn': 'not_in',
        'empty': 'empty', 'isEmpty': 'empty', 'blank': 'empty',
        'not_empty': 'not_empty', 'isNotEmpty': 'not_empty', 'notBlank': 'not_empty'
    };

    function matchesFilterCondition(cellOrVal, rawOp = 'contains', targetVal = '') {
        const isCellObj = cellOrVal && typeof cellOrVal === 'object' && ('v' in cellOrVal || 'm' in cellOrVal);
        const rawVal = isCellObj ? cellOrVal.v : cellOrVal;
        const valStr = isCellObj
            ? (cellOrVal.m != null ? String(cellOrVal.m) : (cellOrVal.v != null ? String(cellOrVal.v) : '')).trim()
            : (cellOrVal != null ? String(cellOrVal).trim() : '');

        const normRawOp = String(rawOp || 'contains').trim().toLowerCase();
        let op = FILTER_OP_ALIASES[normRawOp] || FILTER_OP_ALIASES[String(rawOp || 'contains').trim()] || normRawOp;
        if (Array.isArray(targetVal)) {
            const allowed = new Set(targetVal.map(v => String(v ?? '').trim().toLowerCase()));
            const hit = allowed.has(valStr.toLowerCase());
            return op === 'not_in' || op === 'not_equals' ? !hit : hit;
        }
        const targetStr = String(targetVal ?? '').trim();
        if (op === 'in') {
            return valStr.toLowerCase() === targetStr.toLowerCase();
        }
        if (op === 'not_in') {
            return valStr.toLowerCase() !== targetStr.toLowerCase();
        }
        const toFiniteNum = (v) => {
            if (typeof v === 'boolean' || v === null || v === undefined) return NaN;
            const s = typeof v === 'string' ? v.trim() : v;
            if (s === '') return NaN;
            const n = Number(s);
            return Number.isFinite(n) ? n : NaN;
        };
        const n = toFiniteNum(rawVal ?? valStr);
        const targetNum = toFiniteNum(targetStr);

        switch (op) {
            case 'contains':
                return valStr.toLowerCase().includes(targetStr.toLowerCase());
            case 'not_contains':
                return !valStr.toLowerCase().includes(targetStr.toLowerCase());
            case 'equals':
                if (valStr.toLowerCase() === targetStr.toLowerCase()) return true;
                return !isNaN(n) && !isNaN(targetNum) && n === targetNum;
            case 'not_equals':
                if (!isNaN(n) && !isNaN(targetNum)) return n !== targetNum;
                return valStr.toLowerCase() !== targetStr.toLowerCase();
            case 'starts_with':
                return valStr.toLowerCase().startsWith(targetStr.toLowerCase());
            case 'ends_with':
                return valStr.toLowerCase().endsWith(targetStr.toLowerCase());
            case 'gt':
                return !isNaN(n) && !isNaN(targetNum) && n > targetNum;
            case 'gte':
                return !isNaN(n) && !isNaN(targetNum) && n >= targetNum;
            case 'lt':
                return !isNaN(n) && !isNaN(targetNum) && n < targetNum;
            case 'lte':
                return !isNaN(n) && !isNaN(targetNum) && n <= targetNum;
            case 'num_equals':
                return !isNaN(n) && !isNaN(targetNum) && n === targetNum;
            case 'empty':
                return valStr === '' || rawVal === null || rawVal === undefined;
            case 'not_empty':
                return valStr !== '' && rawVal !== null && rawVal !== undefined;
            default:
                return true;
        }
    }

    function debounce(func, wait) {
        let timeout = null;
        let lastArgs = null;
        let lastThis = null;

        const invoke = () => {
            const args = lastArgs;
            const thisArg = lastThis;
            lastArgs = null;
            lastThis = null;
            timeout = null;
            return func.apply(thisArg, args);
        };

        const executedFunction = function(...args) {
            lastArgs = args;
            lastThis = this;
            if (timeout !== null) clearTimeout(timeout);
            timeout = setTimeout(invoke, wait);
        };

        executedFunction.cancel = function() {
            if (timeout !== null) {
                clearTimeout(timeout);
                timeout = null;
            }
            lastArgs = null;
            lastThis = null;
        };

        executedFunction.flush = function() {
            if (timeout !== null) {
                clearTimeout(timeout);
                return invoke();
            }
            return undefined;
        };

        return executedFunction;
    }

    function findOffendingJsLine(code, message) {
        const lines = String(code || '').split('\n');
        const msgStr = String(message || '');
        const identMatch = msgStr.match(/Unexpected identifier ['"]([^'"]+)['"]/) || msgStr.match(/Unexpected identifier\s+([^\s'"]+)/);
        const targetIdent = identMatch ? identMatch[1] : null;
        const tokenRe = targetIdent
            ? new RegExp(`(?<![\\p{L}\\p{N}_$])${targetIdent.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\p{L}\\p{N}_$])`, 'u')
            : null;
        const expectAdjLiteral = /Unexpected (?:string|number)/i.test(msgStr);
        const bracketPairs = { ')': '(', ']': '[', '}': '{' };
        const bracketStack = [];

        let quote = null;
        let inBlockComment = false;
        let escaped = false;
        for (let r = 0; r < lines.length; r++) {
            const line = lines[r];
            let outsideBuf = '';
            let inLineComment = false;
            for (let i = 0; i < line.length; i++) {
                const ch = line[i];
                const next = line[i + 1];
                if (inBlockComment) {
                    if (ch === '*' && next === '/') {
                        inBlockComment = false;
                        i++;
                    }
                    continue;
                }
                if (inLineComment) break;
                if (quote) {
                    if (escaped) {
                        escaped = false;
                    } else if (ch === '\\') {
                        escaped = true;
                    } else if (ch === quote) {
                        if (quote !== '`') outsideBuf += ' __STR__ ';
                        quote = null;
                    }
                    continue;
                }
                if (ch === '/' && next === '/') {
                    inLineComment = true;
                    break;
                }
                if (ch === '/' && next === '*') {
                    inBlockComment = true;
                    i++;
                    continue;
                }
                if (ch === '"' || ch === "'" || ch === '`') {
                    quote = ch;
                    escaped = false;
                    outsideBuf += ch === '`' ? ' ' : '';
                    continue;
                }
                if (ch === '(' || ch === '[' || ch === '{') {
                    bracketStack.push({ ch, line: r + 1 });
                } else if (ch === ')' || ch === ']' || ch === '}') {
                    if (bracketStack.length === 0 || bracketStack[bracketStack.length - 1].ch !== bracketPairs[ch]) {
                        return r + 1;
                    }
                    bracketStack.pop();
                }
                outsideBuf += ch;
            }
            if ((quote === '"' || quote === "'") && !escaped) {
                return r + 1;
            }
            if (tokenRe && tokenRe.test(outsideBuf)) {
                return r + 1;
            }
            if (expectAdjLiteral && /__STR__\s*(?:__STR__|\d)/.test(outsideBuf)) {
                return r + 1;
            }
        }
        if (bracketStack.length > 0) {
            return bracketStack[bracketStack.length - 1].line;
        }
        return -1;
    }

    function diagnoseSyntaxError(code, originalErr) {
        const lines = String(code || '').split('\n');
        let lineNo = -1;
        if (originalErr && originalErr.stack) {
            const m = originalErr.stack.match(/<anonymous>:(\d+):(\d+)/) || originalErr.stack.match(/:(\d+):(\d+)/);
            if (m && m[1]) lineNo = parseInt(m[1], 10);
        }
        if (lineNo <= 0 || lineNo > lines.length) {
            lineNo = findOffendingJsLine(code, originalErr?.message);
        }
        if (lineNo > 0 && lineNo <= lines.length) {
            const clip = (s) => {
                const t = String(s || '').trim();
                return t.length > 240 ? `${t.slice(0, 237)}...` : t;
            };
            const curLine = clip(lines[lineNo - 1]);
            const prevLine = lineNo > 1 ? clip(lines[lineNo - 2]) : '';
            const prevCtx = prevLine ? ` (previous line ${lineNo - 1}: "${prevLine}")` : '';
            return `JavaScript SyntaxError at line ${lineNo}: "${curLine}"${prevCtx} - ${originalErr ? originalErr.message : 'Syntax error'}`;
        }
        return `JavaScript SyntaxError: ${originalErr ? originalErr.message : 'Unknown syntax error'}`;
    }

    // --- 5. 坐标换算与 Range 规范化 ---
    function colIdxToLetter(colIdx) {
        let temp, letter = '';
        let c = colIdx + 1;
        while (c > 0) {
            temp = (c - 1) % 26;
            letter = String.fromCharCode(temp + 65) + letter;
            c = Math.floor((c - temp - 1) / 26);
        }
        return letter;
    }

    function colLetterToIdx(colStr) {
        let idx = 0;
        const up = String(colStr || '').trim().toUpperCase();
        for (let i = 0; i < up.length; i++) {
            idx = idx * 26 + (up.charCodeAt(i) - 64);
        }
        return idx - 1;
    }

    function parseA1String(txt) {
        if (typeof txt !== 'string') return null;
        let sheetName = null;
        let clean = txt.trim();
        const bangIdx = clean.lastIndexOf('!');
        if (bangIdx !== -1) {
            const rawSheet = clean.slice(0, bangIdx).trim();
            if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
                sheetName = rawSheet.slice(1, -1).replace(/''/g, "'").trim();
            } else {
                sheetName = rawSheet.replace(/^['"]|['"]$/g, '').trim();
            }
            clean = clean.slice(bangIdx + 1).trim();
        }
        const match = clean.match(/^\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/);
        if (match) {
            const c1 = colLetterToIdx(match[1]);
            const r1 = Math.max(0, parseInt(match[2], 10) - 1);
            const c2 = match[3] ? colLetterToIdx(match[3]) : c1;
            const r2 = match[4] ? Math.max(0, parseInt(match[4], 10) - 1) : r1;
            const res = {
                row: [Math.min(r1, r2), Math.max(r1, r2)],
                column: [Math.min(c1, c2), Math.max(c1, c2)]
            };
            if (sheetName) res.sheet = sheetName;
            return res;
        }
        return null;
    }

    function normalizeRange(input) {
        if (!input) return null;
        let target = input;
        let sheetName = null;
        if (target && typeof target === 'object' && target.row === undefined && (target.range || target.cellrange)) {
            if (target.sheet) sheetName = target.sheet;
            target = target.range || target.cellrange;
        }
        if (typeof target === 'string') {
            target = parseA1String(target);
            if (target?.sheet) sheetName = sheetName || target.sheet;
        }
        const toAxisPair = (axis) => {
            if (Array.isArray(axis) && axis.length > 0) {
                const a = Number(axis[0]);
                const b = axis.length > 1 && axis[1] !== undefined && axis[1] !== null ? Number(axis[1]) : a;
                return [Math.min(a, b), Math.max(a, b)];
            }
            if (typeof axis === 'number' || (typeof axis === 'string' && axis.trim() !== '')) {
                const n = Number(axis);
                return [n, n];
            }
            return null;
        };
        if (target && typeof target === 'object') {
            const rowPair = toAxisPair(target.row);
            const colPair = toAxisPair(target.column);
            if (
                rowPair && colPair &&
                Number.isInteger(rowPair[0]) && Number.isInteger(rowPair[1]) &&
                Number.isInteger(colPair[0]) && Number.isInteger(colPair[1]) &&
                rowPair[0] >= 0 && colPair[0] >= 0
            ) {
                const norm = { row: rowPair, column: colPair };
                if (sheetName || target.sheet) norm.sheet = sheetName || target.sheet;
                return norm;
            }
        }
        return null;
    }

    function normalizeRangeList(rawRange) {
        if (!rawRange) {
            const sel = (global.odinsheet && global.odinsheet.getRange) ? global.odinsheet.getRange() : [];
            return sel.length > 0 ? sel : [{ row: [0, 0], column: [0, 0] }];
        }
        if (typeof rawRange === 'string' && rawRange.includes(',')) {
            const parts = rawRange.split(',').map(s => s.trim()).filter(Boolean);
            const parsed = parts.map(normalizeRange).filter(Boolean);
            if (parsed.length > 0) return parsed;
        }
        if (Array.isArray(rawRange)) {
            if (rawRange.length === 0) return [{ row: [0, 0], column: [0, 0] }];
            const parsed = rawRange.map(normalizeRange).filter(Boolean);
            if (parsed.length > 0) return parsed;
        }
        const single = normalizeRange(rawRange);
        return single ? [single] : [{ row: [0, 0], column: [0, 0] }];
    }

    function rangeToA1(rngOrR0, c0, r1, c1) {
        if (typeof rngOrR0 === 'number') {
            const topL = `${colIdxToLetter(c0)}${rngOrR0 + 1}`;
            if (r1 === undefined || c1 === undefined || (rngOrR0 === r1 && c0 === c1)) return topL;
            return `${topL}:${colIdxToLetter(c1)}${r1 + 1}`;
        }
        const rng = rngOrR0;
        if (!rng || !Array.isArray(rng.row) || !Array.isArray(rng.column)) return '';
        const sr = rng.row[0], er = rng.row[1];
        const sc = rng.column[0], ec = rng.column[1];
        const topL = `${colIdxToLetter(sc)}${sr + 1}`;
        if (sr === er && sc === ec) return topL;
        return `${topL}:${colIdxToLetter(ec)}${er + 1}`;
    }

    function makeDraggable(panelEl, handleEl) {
        if (!panelEl || !handleEl || handleEl._hasDragBound) return;
        handleEl._hasDragBound = true;
        handleEl.style.cursor = 'move';
        handleEl.style.userSelect = 'none';

        let isDragging = false;
        let startX = 0, startY = 0, origLeft = 0, origTop = 0;

        handleEl.addEventListener('mousedown', (e) => {
            if (e.target.closest('button, input, select, textarea, .odinsheet-modal-wizard-close, .odin-modal-close, .modal-close-btn, .odinsheet-fn-cat-btn, .odin-fn-cat-btn, [data-nodrag]')) {
                return;
            }
            e.preventDefault();
            isDragging = true;
            startX = e.clientX;
            startY = e.clientY;

            const rect = panelEl.getBoundingClientRect();
            origLeft = rect.left;
            origTop = rect.top;

            panelEl.style.transform = 'none';
            panelEl.style.left = `${origLeft}px`;
            panelEl.style.top = `${origTop}px`;
            panelEl.style.right = 'auto';
            panelEl.style.bottom = 'auto';
            panelEl._hasCustomPosition = true;

            const onMouseMove = (ev) => {
                if (!isDragging) return;
                const maxLeft = Math.max(10, window.innerWidth - (panelEl.offsetWidth || 260) - 10);
                const maxTop = Math.max(10, window.innerHeight - 50);
                const newLeft = Math.max(10, Math.min(origLeft + (ev.clientX - startX), maxLeft));
                const newTop = Math.max(10, Math.min(origTop + (ev.clientY - startY), maxTop));
                panelEl.style.left = `${newLeft}px`;
                panelEl.style.top = `${newTop}px`;
            };

            const onMouseUp = () => {
                isDragging = false;
                window.removeEventListener('mousemove', onMouseMove);
                window.removeEventListener('mouseup', onMouseUp);
            };

            window.addEventListener('mousemove', onMouseMove);
            window.addEventListener('mouseup', onMouseUp);
        });
    }

    // --- 6. 单元格通用工具与默认配置 ---
    const DEFAULT_ROW_COUNT = 84;
    const DEFAULT_COL_COUNT = 60;
    const LOCAL_DEFAULT_BASE_URL = 'http://127.0.0.1:1234/v1';
    const HOSTED_DEFAULT_BASE_URL = 'https://osa.101984.xyz/api/v1';
    const HOSTED_API_HOSTS = new Set(['osa.101984.xyz']);

    function isHostedOrigin(loc) {
        const targetLoc = loc !== undefined
            ? loc
            : (typeof window !== 'undefined' && window.location ? window.location : null);
        const hostname = String(targetLoc && targetLoc.hostname ? targetLoc.hostname : '').trim().toLowerCase();
        return Boolean(hostname && HOSTED_API_HOSTS.has(hostname));
    }

    function resolveDefaultBaseUrl(loc) {
        return isHostedOrigin(loc) ? HOSTED_DEFAULT_BASE_URL : LOCAL_DEFAULT_BASE_URL;
    }

    function isHostedProxyBaseUrl(baseUrl) {
        const raw = String(baseUrl || '').trim();
        if (!raw) return false;
        try {
            const parsed = new URL(raw);
            const host = String(parsed.hostname || '').toLowerCase();
            const path = String(parsed.pathname || '').replace(/\/+$/, '');
            return HOSTED_API_HOSTS.has(host) && (path === '/api' || path.startsWith('/api/'));
        } catch (_) {
            return false;
        }
    }

    function isLocalBaseUrl(baseUrl) {
        const raw = String(baseUrl || '').trim();
        if (!raw) return false;
        try {
            const parsed = new URL(raw);
            const host = String(parsed.hostname || '').toLowerCase();
            return host === 'localhost' || host === '127.0.0.1' || host === '::1' || host === '[::1]' || host === '0.0.0.0';
        } catch (_) {
            return /^https?:\/\/(localhost|127\.0\.0\.1|\[::1\]|0\.0\.0\.0)(:\d+)?(\/|$)/i.test(raw);
        }
    }

    function shouldAutoFetchModels(baseUrl, apiKey) {
        const url = String(baseUrl || '').trim();
        if (!url) return false;
        if (String(apiKey || '').trim().length > 0) return true;
        return isLocalBaseUrl(url);
    }

    const DEFAULT_CONFIG = Object.freeze({
        BASE_URL: resolveDefaultBaseUrl(),
        ROW_LIMIT: 80,
        COL_LIMIT: 20,
        SHEET_LIMIT: 4,
        MEMORY_TURNS: 10,
        THEME: 'blue',
        ROW_COUNT: DEFAULT_ROW_COUNT,
        COL_COUNT: DEFAULT_COL_COUNT
    });

    function formatTimeToDisplay(val, fa = 'hh:mm:ss') {
        if (val === null || val === undefined || val === '') return '';
        if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';

        if (typeof val === 'string') {
            const timeMatch = val.match(/^\s*(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\s*(am|pm))?\s*$/i);
            if (timeMatch) {
                let h = parseInt(timeMatch[1], 10);
                const m = parseInt(timeMatch[2], 10);
                const s = timeMatch[3] ? parseInt(timeMatch[3], 10) : 0;
                const ampm = timeMatch[4] ? timeMatch[4].toLowerCase() : null;
                if (ampm === 'pm' && h < 12) h += 12;
                if (ampm === 'am' && h === 12) h = 0;
                const hh = String(h).padStart(2, '0');
                const mm = String(m).padStart(2, '0');
                const ss = String(s).padStart(2, '0');
                return (fa.includes('hh:mm') && !fa.includes('ss')) ? `${hh}:${mm}` : `${hh}:${mm}:${ss}`;
            }
            const cnMatch = val.match(/^\s*(上午|下午)?\s*(\d{1,2})\s*点(?:(\d{1,2})分)?(?:(\d{1,2})秒)?(半)?\s*$/);
            if (cnMatch) {
                let h = parseInt(cnMatch[2], 10);
                const m = cnMatch[3] ? parseInt(cnMatch[3], 10) : (cnMatch[5] ? 30 : 0);
                const s = cnMatch[4] ? parseInt(cnMatch[4], 10) : 0;
                if (cnMatch[1] === '下午' && h < 12) h += 12;
                if (cnMatch[1] === '上午' && h === 12) h = 0;
                const hh = String(h).padStart(2, '0');
                const mm = String(m).padStart(2, '0');
                const ss = String(s).padStart(2, '0');
                return (fa.includes('hh:mm') && !fa.includes('ss')) ? `${hh}:${mm}` : `${hh}:${mm}:${ss}`;
            }
            if (val.includes('-') || val.includes('/') || val.includes('T')) {
                const dt = new Date(val.includes('-') && !val.includes('T') ? val.replace(/-/g, '/') : val);
                if (!isNaN(dt.getTime())) {
                    const hh = String(dt.getHours()).padStart(2, '0');
                    const mm = String(dt.getMinutes()).padStart(2, '0');
                    const ss = String(dt.getSeconds()).padStart(2, '0');
                    return (fa.includes('hh:mm') && !fa.includes('ss')) ? `${hh}:${mm}` : `${hh}:${mm}:${ss}`;
                }
            }
        }

        const num = Number(val);
        if (!Number.isNaN(num) && Number.isFinite(num)) {
            let h = 0, m = 0, s = 0;
            if (num === 0) {
                h = 0; m = 0; s = 0;
            } else if (num > 0 && num < 1) {
                const totalSecs = Math.round(num * 86400);
                h = Math.floor(totalSecs / 3600) % 24;
                m = Math.floor((totalSecs % 3600) / 60);
                s = totalSecs % 60;
            } else if (num >= 1 && num <= 24) {
                h = Math.floor(num) % 24;
                const fracMin = (num - Math.floor(num)) * 60;
                m = Math.floor(fracMin);
                s = Math.round((fracMin - m) * 60);
            } else if (num > 24 && num < 2400) {
                h = Math.floor(num / 100) % 24;
                m = Math.floor(num % 100) % 60;
                s = 0;
            } else if (num >= 2400 && num < 240000) {
                h = Math.floor(num / 10000) % 24;
                m = Math.floor((num % 10000) / 100) % 60;
                s = Math.floor(num % 100) % 60;
            } else if (num >= 1000000000) {
                const dt = new Date(num > 1e11 ? num : num * 1000);
                h = dt.getHours();
                m = dt.getMinutes();
                s = dt.getSeconds();
            } else {
                const frac = num - Math.floor(num);
                if (frac > 0) {
                    const totalSecs = Math.round(frac * 86400);
                    h = Math.floor(totalSecs / 3600) % 24;
                    m = Math.floor((totalSecs % 3600) / 60);
                    s = totalSecs % 60;
                } else {
                    h = 0; m = 0; s = 0;
                }
            }
            const hh = String(h).padStart(2, '0');
            const mm = String(m).padStart(2, '0');
            const ss = String(s).padStart(2, '0');
            return (fa.includes('hh:mm') && !fa.includes('ss')) ? `${hh}:${mm}` : `${hh}:${mm}:${ss}`;
        }

        return String(val);
    }

    function formatCellDisplayValue(val, ct) {
        if (val === null || val === undefined) return '';
        if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
        const fa = typeof ct === 'string' ? ct : (ct && ct.fa ? ct.fa : '');
        const tType = typeof ct === 'object' && ct && ct.t ? ct.t : '';
        if (fa === '@') return String(val);
        if ((fa.includes('hh:mm') || fa.includes('h:mm')) && !fa.includes('yyyy') && !fa.includes('yy')) {
            return formatTimeToDisplay(val, fa);
        }

        if (typeof val === 'number' && Number.isFinite(val)) {
            if (!fa || fa === 'General') {
                return Number.isInteger(val) ? String(val) : String(Number(val.toFixed(6)));
            }
            if (tType === 'd' || (/[yMdHhms]/.test(fa) && !fa.includes('%') && !fa.includes('E+') && !fa.includes('0.0'))) {
                const baseEpoch = Date.UTC(1899, 11, 30);
                const dt = new Date(baseEpoch + Math.round(val * 86400000));
                if (!isNaN(dt.getTime())) {
                    const yyyy = dt.getUTCFullYear();
                    const MM = String(dt.getUTCMonth() + 1).padStart(2, '0');
                    const dd = String(dt.getUTCDate()).padStart(2, '0');
                    const hh = String(dt.getUTCHours()).padStart(2, '0');
                    const mm = String(dt.getUTCMinutes()).padStart(2, '0');
                    const ss = String(dt.getUTCSeconds()).padStart(2, '0');
                    if (fa.includes('yyyy') && (fa.includes('hh:mm:ss') || fa.includes('h:mm:ss'))) return `${yyyy}-${MM}-${dd} ${hh}:${mm}:${ss}`;
                    if (fa.includes('hh:mm:ss') || fa.includes('h:mm:ss')) return `${hh}:${mm}:${ss}`;
                    if (fa.includes('hh:mm') || fa.includes('h:mm')) return fa.includes('yyyy') ? `${yyyy}-${MM}-${dd} ${hh}:${mm}` : `${hh}:${mm}`;
                    if (fa.includes('/')) return `${yyyy}/${MM}/${dd}`;
                    if (fa.includes('年')) return `${yyyy}年${Number(MM)}月${Number(dd)}日`;
                    return `${yyyy}-${MM}-${dd}`;
                }
            }
            if (/E\+/i.test(fa)) {
                const decMatch = fa.match(/\.([0#]+)E/i);
                const decimals = decMatch ? decMatch[1].length : 2;
                return val.toExponential(decimals).toUpperCase();
            }
            if (fa.includes('%')) {
                const decMatch = fa.match(/\.([0#]+)/);
                const decimals = decMatch ? decMatch[1].length : 0;
                const pctStr = (val * 100).toFixed(decimals);
                if (fa.includes(',')) {
                    const [ip, dp] = pctStr.split('.');
                    return ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (dp !== undefined ? '.' + dp : '') + '%';
                }
                return pctStr + '%';
            }
            const decMatch = fa.match(/\.([0#]+)/);
            const hasDot = Boolean(decMatch);
            const decimals = decMatch ? decMatch[1].length : 0;
            const currencyMatch = fa.match(/^[¥$€£]/);
            const prefix = currencyMatch ? currencyMatch[0] : (fa.includes('¥') ? '¥' : (fa.includes('$') ? '$' : ''));
            const hasComma = fa.includes(',');
            if (prefix || hasComma || hasDot || /^0+$/.test(fa)) {
                const sign = val < 0 ? '-' : '';
                const fixedStr = Math.abs(val).toFixed(decimals);
                const [intPart, decPart] = fixedStr.split('.');
                const fmtInt = hasComma ? intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : intPart;
                return `${sign}${prefix}${fmtInt}${decPart !== undefined ? '.' + decPart : ''}`;
            }
            return Number.isInteger(val) ? String(val) : String(Number(val.toFixed(6)));
        }
        if (typeof val === 'string' && (tType === 'd' || (/[yMdHhms]/.test(fa) && !fa.includes('%')))) {
            const normalizedVal = val.includes('-') && !val.includes('T') ? val.replace(/-/g, '/') : val;
            const dt = new Date(normalizedVal);
            if (!isNaN(dt.getTime())) {
                const yyyy = dt.getFullYear();
                const MM = String(dt.getMonth() + 1).padStart(2, '0');
                const dd = String(dt.getDate()).padStart(2, '0');
                const hh = String(dt.getHours()).padStart(2, '0');
                const mm = String(dt.getMinutes()).padStart(2, '0');
                const ss = String(dt.getSeconds()).padStart(2, '0');
                if (fa.includes('yyyy') && (fa.includes('hh:mm:ss') || fa.includes('h:mm:ss'))) return `${yyyy}-${MM}-${dd} ${hh}:${mm}:${ss}`;
                if (fa.includes('hh:mm:ss') || fa.includes('h:mm:ss')) return `${hh}:${mm}:${ss}`;
                if (fa.includes('hh:mm') || fa.includes('h:mm')) return `${hh}:${mm}`;
                if (fa.includes('/')) return `${yyyy}/${MM}/${dd}`;
                if (fa.includes('年')) return `${yyyy}年${Number(MM)}月${Number(dd)}日`;
                return `${yyyy}-${MM}-${dd}`;
            }
        }
        return String(val);
    }

    function getPlainCellText(cellOrSheet, r, c) {
        let cell = cellOrSheet;
        if (r !== undefined) {
            cell = readCell(cellOrSheet, r, c);
        }
        if (cell === null || cell === undefined) return '';
        if (typeof cell !== 'object') return String(cell).trim();
        if (cell.m !== undefined && cell.m !== null && String(cell.m).trim() !== '') return String(cell.m).trim();
        if (cell.v !== undefined && cell.v !== null) return String(cell.v).trim();
        return '';
    }

    function getPlainCellNumber(cellOrSheet, r, c) {
        let cell = cellOrSheet;
        if (r !== undefined) {
            cell = readCell(cellOrSheet, r, c);
        }
        if (cell === null || cell === undefined || typeof cell === 'boolean') return null;
        if (typeof cell === 'number') return Number.isFinite(cell) ? cell : null;
        if (typeof cell === 'object') {
            if (typeof cell.v === 'boolean') return null;
            if (typeof cell.v === 'number') return Number.isFinite(cell.v) ? cell.v : null;
            if (cell.v !== null && cell.v !== undefined) {
                const vStr = String(cell.v).trim();
                if (vStr !== '' && !isNaN(Number(vStr))) return Number(vStr);
            }
        }
        const rawVal = (typeof cell === 'object' && cell !== null) ? (cell.v ?? cell.m ?? '') : cell;
        if (typeof rawVal === 'boolean') return null;
        const rawStr = String(rawVal).trim();
        const isPct = /%$/.test(rawStr);
        const str = rawStr.replace(/[¥$€£,\s%]/g, '').trim();
        if (str === '') return null;
        const n = Number(str);
        if (!Number.isFinite(n)) return null;
        return isPct ? cleanFloat(n / 100) : n;
    }

    function isCellEmpty(cellOrSheet, r, c) {
        let cell = cellOrSheet;
        if (r !== undefined) {
            cell = readCell(cellOrSheet, r, c);
        }
        if (cell === null || cell === undefined) return true;
        if (typeof cell === 'object') {
            return (cell.v === null || cell.v === undefined || cell.v === '') && !cell.f;
        }
        return String(cell).trim() === '';
    }

    function normalizeFormatAttr(attr, val) {
        if (val === undefined || val === null) return val;
        if (attr === 'ht' && typeof val === 'string') {
            const s = val.toLowerCase().trim();
            if (s === 'center' || s === 'middle' || s === '0') return 0;
            if (s === 'left' || s === '1') return 1;
            if (s === 'right' || s === '2') return 2;
        }
        if (attr === 'vt' && typeof val === 'string') {
            const s = val.toLowerCase().trim();
            if (s === 'middle' || s === 'center' || s === '0') return 0;
            if (s === 'top' || s === '1') return 1;
            if (s === 'bottom' || s === '2') return 2;
        }
        if (attr === 'tb') {
            if (typeof val === 'boolean') return val ? 1 : 0;
            if (typeof val === 'string') {
                const s = val.toLowerCase().trim();
                if (s === 'overflow' || s === '0') return 0;
                if (s === 'wrap' || s === '1') return 1;
                if (s === 'clip' || s === '2') return 2;
            }
        }
        if (attr === 'tr' && typeof val === 'string') {
            const s = val.toLowerCase().trim();
            if (s === 'none' || s === '0') return 0;
            if (s === 'up45' || s === '45' || s === '1') return 1;
            if (s === 'down45' || s === '-45' || s === '2') return 2;
            if (s === 'vertical' || s === 'vert' || s === '3') return 3;
            if (s === 'up90' || s === '90' || s === '4') return 4;
            if (s === 'down90' || s === '-90' || s === '5') return 5;
        }
        if (attr === 'bl' || attr === 'it' || attr === 'un' || attr === 'cl') {
            if (typeof val === 'boolean') return val ? 1 : 0;
            if (typeof val === 'string') {
                const s = val.toLowerCase().trim();
                if (s === '1' || s === 'true') return 1;
                if (s === '0' || s === 'false') return 0;
            }
        }
        if (attr === 'ct' && typeof val === 'string') {
            const fa = val.trim();
            if (fa.toLowerCase() === 'general') return { fa: 'General', t: 'g' };
            if (fa === '@') return { fa: '@', t: 's' };
            if (/yyyy|mm|dd|hh/i.test(fa)) return { fa, t: 'd' };
            return { fa, t: 'n' };
        }
        if (attr === 'ps' && typeof val === 'string') {
            return { value: val, isShow: false };
        }
        return val;
    }

    function cleanFloat(val) {
        if (typeof val !== 'number' || !Number.isFinite(val)) return val;
        if (val === 0) return 0;
        const abs = Math.abs(val);
        if (abs < 9e5) {
            const rounded = Math.round(val * 1e10) / 1e10;
            if (rounded !== 0 || abs < 1e-12) return rounded === 0 ? 0 : rounded;
        }
        return Number(val.toPrecision(12));
    }

    function parseNumericScalar(val) {
        if (typeof val === 'number') return Number.isFinite(val) ? (val === 0 ? 0 : val) : null;
        if (typeof val !== 'string') return null;
        const trimmed = val.trim();
        if (trimmed === '') return null;
        // 保护前导零编号（如 "00123"）与超长数字串（如 18 位身份证号/订单号）不被转为浮点数失真
        if (/^-?0\d/.test(trimmed) || /^-?\d{16,}$/.test(trimmed)) return null;
        if (!/^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) return null;
        const num = Number(trimmed);
        if (!Number.isFinite(num)) return null;
        return num === 0 ? 0 : num;
    }

    function toStandardCellObject(val) {
        if (val === null || val === undefined) return null;
        if (typeof val === 'object' && !Array.isArray(val)) {
            const copy = { ...val };
            if (copy.ct !== undefined) copy.ct = normalizeFormatAttr('ct', copy.ct);
            if (copy.ps !== undefined) copy.ps = normalizeFormatAttr('ps', copy.ps);
            if (typeof copy.v === 'string' && copy.v.trim().startsWith('=') && copy.f === undefined && copy.ct?.t !== 's') {
                copy.f = copy.v.trim();
                copy.v = null;
                copy.m = '';
            }
            if (copy.v !== undefined && copy.m === undefined) {
                copy.m = copy.v === null
                    ? ''
                    : ((copy.ct || typeof copy.v === 'boolean') ? formatCellDisplayValue(copy.v, copy.ct) : String(copy.v));
            }
            if (copy.ht !== undefined) copy.ht = normalizeFormatAttr('ht', copy.ht);
            if (copy.vt !== undefined) copy.vt = normalizeFormatAttr('vt', copy.vt);
            if (copy.tb !== undefined) copy.tb = normalizeFormatAttr('tb', copy.tb);
            if (copy.tr !== undefined) copy.tr = normalizeFormatAttr('tr', copy.tr);
            if (copy.bl !== undefined) copy.bl = normalizeFormatAttr('bl', copy.bl);
            if (copy.it !== undefined) copy.it = normalizeFormatAttr('it', copy.it);
            if (copy.un !== undefined) copy.un = normalizeFormatAttr('un', copy.un);
            if (copy.cl !== undefined) copy.cl = normalizeFormatAttr('cl', copy.cl);
            return copy;
        }
        if (typeof val === 'boolean') {
            return { v: val, m: val ? 'TRUE' : 'FALSE' };
        }
        if (typeof val === 'number') {
            return Number.isFinite(val) ? { v: val, m: String(val) } : { v: String(val), m: String(val) };
        }
        const s = String(val);
        if (s.startsWith('=')) {
            return { f: s, v: null, m: '' };
        }
        const parsedNum = parseNumericScalar(s);
        if (parsedNum !== null) {
            return { v: parsedNum, m: s };
        }
        return { v: val, m: s };
    }

    function createEmptyMatrix(r = DEFAULT_ROW_COUNT, c = DEFAULT_COL_COUNT) {
        return Array.from({ length: r }, () => new Array(c).fill(null));
    }

    function matrixToCleanCelldata(matrix) {
        const celldata = [];
        if (!Array.isArray(matrix)) return celldata;
        for (let r = 0; r < matrix.length; r++) {
            const rowArr = matrix[r];
            if (!Array.isArray(rowArr)) continue;
            for (let c = 0; c < rowArr.length; c++) {
                const v = rowArr[c];
                if (v !== null && v !== undefined && (!isCellEmpty(v))) {
                    celldata.push({ r, c, v: deepCloneWorkbookState(toStandardCellObject(v)) });
                }
            }
        }
        return celldata;
    }

    function getSheetFrozenState(sheet) {
        if (!sheet || !sheet.frozen) return { type: 'None' };
        const f = sheet.frozen;
        const type = f.type || 'None';
        const rf = f.range?.row_focus ?? 0;
        const cf = f.range?.column_focus ?? 0;
        return { type, row_focus: rf, column_focus: cf };
    }

    function detectHeaderRowIndex(sheetOrMatrix, maxRow = 10, maxColHint = 30) {
        if (!sheetOrMatrix) return 0;
        const isMatrix = Array.isArray(sheetOrMatrix);
        const rowsLen = isMatrix ? sheetOrMatrix.length : (sheetOrMatrix.data?.length || sheetOrMatrix.rowCount || 0);
        if (rowsLen <= 0) return 0;
        const frozenState = !isMatrix ? getSheetFrozenState(sheetOrMatrix) : null;
        const hasFrozenRow = Boolean(frozenState && /^(?:row|both|range_row|range_both)$/i.test(frozenState.type || ''));
        const frozenFocus = (hasFrozenRow && typeof frozenState.row_focus === 'number')
            ? frozenState.row_focus
            : -1;
        const rLimit = Math.min(maxRow, rowsLen - 1);
        let bestRow = 0;
        let bestScore = -1;
        for (let r = 0; r <= rLimit; r++) {
            const rowArr = isMatrix ? sheetOrMatrix[r] : sheetOrMatrix.data?.[r];
            const colCount = Array.isArray(rowArr)
                ? Math.min(rowArr.length, maxColHint)
                : (isMatrix ? 0 : Math.min(sheetOrMatrix.colCount || maxColHint, maxColHint));
            let filledCount = 0;
            let textHeaderCount = 0;
            for (let c = 0; c < colCount; c++) {
                const cell = isMatrix ? rowArr?.[c] : readCell(sheetOrMatrix, r, c);
                if (isCellEmpty(cell)) continue;
                filledCount++;
                const txt = getPlainCellText(cell);
                if (txt && parseNumericScalar(txt) === null && !String(cell?.f || '').startsWith('=')) {
                    textHeaderCount++;
                }
            }
            if (filledCount === 0) continue;
            const row0Prior = (r === 0 && filledCount >= 2) ? 4 : 0;
            const frozenBonus = (frozenFocus === r && filledCount >= 2) ? 3 : 0;
            const score = textHeaderCount * 3 + (filledCount >= 2 ? filledCount : 0) + row0Prior + frozenBonus;
            if (score > bestScore) {
                bestScore = score;
                bestRow = r;
            }
        }
        return bestRow;
    }

    // --- 7. 异常分类体系 ---
    class SheetNotFoundError extends Error {
        constructor(message, details = null) {
            super(message);
            this.name = 'SheetNotFoundError';
            this.details = details;
        }
    }

    class WorkbookValidationError extends Error {
        constructor(message, details = null) {
            super(message);
            this.name = 'WorkbookValidationError';
            this.details = details;
        }
    }

    class OperationValidationError extends Error {
        constructor(message, details = null, i18nKey = null) {
            super(message);
            this.name = 'OperationValidationError';
            this.details = details;
            this.i18nKey = i18nKey;
        }
    }

    class WorkbookRestoreError extends Error {
        constructor(message, details = null) {
            super(message);
            this.name = 'WorkbookRestoreError';
            this.details = details;
        }
    }

    function deepClone(value) {
        if (value === null || typeof value !== 'object') return value;
        if (value instanceof Date) return new Date(value.getTime());
        if (value instanceof Set) return new Set(Array.from(value, item => deepClone(item)));
        if (value instanceof Map) return new Map(Array.from(value.entries(), ([k, v]) => [deepClone(k), deepClone(v)]));
        if (Array.isArray(value)) return value.map(item => deepClone(item));
        const copy = {};
        for (const key of Object.keys(value)) {
            copy[key] = deepClone(value[key]);
        }
        return copy;
    }

    const deepCloneWorkbookState = (value) => {
        if (typeof structuredClone === 'function') {
            try { return structuredClone(value); } catch (e) {}
        }
        return deepClone(value);
    };

    // --- 8. Canonical 工作簿模型 (CanonicalWorkbookState) ---
    const CanonicalWorkbookState = (() => {
        const SCHEMA_VERSION = 3;

        const isCanonical = (input) => (
            Array.isArray(input) &&
            input.length > 0 &&
            input._isCleanSnapshot === true &&
            Number(input.schemaVersion) === SCHEMA_VERSION
        );

        const tagCanonicalArray = (sheets) => {
            Object.defineProperty(sheets, '_isCleanSnapshot', { value: true, enumerable: false, configurable: true });
            Object.defineProperty(sheets, 'schemaVersion', { value: SCHEMA_VERSION, enumerable: false, configurable: true });
            return sheets;
        };

        const cloneCanonical = (input) => {
            return tagCanonicalArray(deepCloneWorkbookState(input));
        };

        const materializeSheetMatrix = (sheet) => {
            if (!sheet) return createEmptyMatrix();
            if (Array.isArray(sheet.data) && sheet.data.length > 0) return sheet.data;
            const matrix = createEmptyMatrix(sheet.row || DEFAULT_ROW_COUNT, sheet.column || DEFAULT_COL_COUNT);
            if (Array.isArray(sheet.celldata)) {
                sheet.celldata.forEach(item => {
                    if (item && item.r >= 0 && item.c >= 0 && item.v !== undefined && item.v !== null) {
                        matrix[item.r][item.c] = deepCloneWorkbookState(item.v);
                    }
                });
            }
            return matrix;
        };

        const validate = (input) => {
            const sheets = Array.isArray(input) ? input : (input?.sheets || null);
            if (!Array.isArray(sheets) || sheets.length === 0) {
                throw new WorkbookValidationError('Workbook validation failed: sheets array is empty.');
            }
            return true;
        };

        const serialize = (input) => {
            const sheets = Array.isArray(input) ? input : (input?.sheets || []);
            const clean = sheets.map((s, idx) => {
                const sheetObj = deepCloneWorkbookState(s);
                sheetObj.order = idx;
                if ((!Array.isArray(sheetObj.celldata) || sheetObj.celldata.length === 0) &&
                    Array.isArray(sheetObj.data) && sheetObj.data.length > 0) {
                    sheetObj.celldata = matrixToCleanCelldata(sheetObj.data);
                }
                delete sheetObj.data;
                if (!Array.isArray(sheetObj.chart)) sheetObj.chart = [];
                return sheetObj;
            });
            tagCanonicalArray(clean);
            return clean;
        };

        const hydrateForCreate = (input) => {
            const sheets = Array.isArray(input) ? input : (input?.sheets || []);
            return serialize(sheets);
        };

        const isEqual = (snapA, snapB) => {
            if (!snapA && !snapB) return true;
            if (!snapA || !snapB) return false;
            if (snapA === snapB) return true;
            if (!Array.isArray(snapA) || !Array.isArray(snapB)) return false;
            if (snapA.length !== snapB.length) return false;
            try {
                return JSON.stringify(snapA) === JSON.stringify(snapB);
            } catch (_) {
                return false;
            }
        };

        const serializeStackMeta = (stackSlice, codeTrim = 0, chatTrim = 0) => stackSlice.map(s => {
            if (!s || !s._meta || typeof s._meta !== 'object') return null;
            const metaCopy = deepClone(s._meta);
            if (typeof metaCopy.codeHistoryLen === 'number') {
                metaCopy.codeHistoryLen = Math.max(0, metaCopy.codeHistoryLen - codeTrim);
            }
            if (typeof metaCopy.chatHistoryLen === 'number') {
                metaCopy.chatHistoryLen = Math.max(0, metaCopy.chatHistoryLen - chatTrim);
            }
            return metaCopy;
        });

        const rehydrateStackMeta = (stack, metaList) => {
            if (!Array.isArray(stack)) return [];
            return stack.map((snap, idx) => {
                const meta = Array.isArray(metaList) ? metaList[idx] : null;
                if (snap && Array.isArray(snap) && meta && typeof meta === 'object') {
                    snap._meta = deepClone(meta);
                }
                return snap;
            });
        };

        const toEnvelope = (sheets, title, extra = {}) => {
            const env = {
                schemaVersion: SCHEMA_VERSION,
                engine: 'OdinSheet',
                title: title || 'Spreadsheet',
                updatedAt: new Date().toISOString(),
                sheets: serialize(sheets)
            };
            const maxCodeEntries = (typeof extra.maxCodeHistoryEntries === 'number' && extra.maxCodeHistoryEntries >= 0)
                ? Math.floor(extra.maxCodeHistoryEntries)
                : 20;
            const maxChatEntries = (typeof extra.maxChatHistoryEntries === 'number' && extra.maxChatHistoryEntries >= 0)
                ? Math.floor(extra.maxChatHistoryEntries)
                : 40;
            const codeTrim = Array.isArray(extra.codeHistory) ? Math.max(0, extra.codeHistory.length - maxCodeEntries) : 0;
            const chatTrim = Array.isArray(extra.chatHistory) ? Math.max(0, extra.chatHistory.length - maxChatEntries) : 0;
            if (Array.isArray(extra.snapshotStack)) {
                const snapSlice = extra.snapshotStack.slice(-15);
                env.snapshotStack = snapSlice.map(s => serialize(s));
                env.snapshotStackMeta = serializeStackMeta(snapSlice, codeTrim, chatTrim);
            }
            if (Array.isArray(extra.redoStack)) {
                const redoSlice = extra.redoStack.slice(-15);
                env.redoStack = redoSlice.map(s => serialize(s));
                env.redoStackMeta = serializeStackMeta(redoSlice, codeTrim, chatTrim);
            }
            if (Array.isArray(extra.codeHistory)) {
                env.codeHistory = maxCodeEntries > 0 ? extra.codeHistory.slice(-maxCodeEntries) : [];
            }
            if (Array.isArray(extra.chatHistory)) {
                env.chatHistory = maxChatEntries > 0 ? extra.chatHistory.slice(-maxChatEntries) : [];
            }
            return env;
        };

        const fromEnvelope = (envelope, fallbackTitle = 'Spreadsheet') => {
            if (!envelope) {
                return { sheets: [], title: fallbackTitle, snapshotStack: [], redoStack: [], codeHistory: [], chatHistory: [] };
            }
            if (Array.isArray(envelope)) {
                return { sheets: envelope, title: fallbackTitle, snapshotStack: [], redoStack: [], codeHistory: [], chatHistory: [] };
            }
            return {
                title: envelope.title || fallbackTitle,
                updatedAt: envelope.updatedAt || null,
                sheets: Array.isArray(envelope.sheets) ? envelope.sheets : [],
                snapshotStack: rehydrateStackMeta(envelope.snapshotStack, envelope.snapshotStackMeta),
                redoStack: rehydrateStackMeta(envelope.redoStack, envelope.redoStackMeta),
                codeHistory: Array.isArray(envelope.codeHistory) ? envelope.codeHistory : [],
                chatHistory: Array.isArray(envelope.chatHistory) ? envelope.chatHistory : []
            };
        };

        return Object.freeze({
            validate,
            serialize,
            hydrateForCreate,
            toEnvelope,
            fromEnvelope,
            isCanonical,
            cloneCanonical,
            isEqual,
            materializeSheetMatrix
        });
    })();

    // --- 9. 装配 OSA.core ---
    global.OSA = global.OSA || {};
    global.OSA._isReady = true;

    global.OSA.i18n = {
        SUPPORTED_LOCALES,
        register: registerLocale,
        load: loadLocale,
        isLoaded: (lang) => _loadedLocales.has(normalizeAppLanguage(lang)),
        normalize: normalizeAppLanguage,
        detect: detectBrowserLang,
        getCurrent: getCurrentLanguage,
        getBcp47: getLocaleBcp47,
        t,
        tSheet,
        tFnDesc,
        dictionaries: { ui: I18N, sheet: SHEET_I18N, fnDesc: FN_DESC_I18N }
    };

    global.OSA.core = {
        SUPPORTED_LOCALES,
        normalizeAppLanguage,
        detectBrowserLang,
        resolveInitialLanguage,
        getCurrentLanguage,
        getLocaleBcp47,
        isChineseUI,
        registerLocale,
        loadLocale,
        I18N,
        t,
        escapeHtml,
        renderSafeMarkdown,
        readCell,
        forEachSheetCell,
        loadVendorScript,
        isCodeSyntacticallyValid,
        splitThinkingAndContent,
        stripControlTokens,
        downloadBlob,
        debounce,
        diagnoseSyntaxError,
        colIdxToLetter,
        colLetterToIdx,
        parseA1String,
        parseA1: parseA1String,
        parseA1Range: parseA1String,
        normalizeRange,
        normalizeRangeList,
        rangeToA1,
        formatA1: rangeToA1,
        formatA1Range: rangeToA1,
        makeDraggable,
        LOCAL_DEFAULT_BASE_URL,
        HOSTED_DEFAULT_BASE_URL,
        isHostedOrigin,
        resolveDefaultBaseUrl,
        isHostedProxyBaseUrl,
        isLocalBaseUrl,
        shouldAutoFetchModels,
        DEFAULT_CONFIG,
        DEFAULT_ROW_COUNT,
        DEFAULT_COL_COUNT,
        formatCellDisplayValue,
        getPlainCellText,
        getPlainCellNumber,
        isCellEmpty,
        normalizeFormatAttr,
        VALID_STYLE_KEYS,
        VALID_STYLE_KEY_SET,
        matchesFilterCondition,
        cleanFloat,
        parseNumericScalar,
        toStandardCellObject,
        createEmptyMatrix,
        matrixToCleanCelldata,
        getSheetFrozenState,
        detectHeaderRowIndex,
        deepClone,
        deepCloneWorkbookState,
        CanonicalWorkbookState,
        materializeSheetMatrix: CanonicalWorkbookState.materializeSheetMatrix,
        errors: {
            SheetNotFoundError,
            WorkbookValidationError,
            OperationValidationError,
            WorkbookRestoreError
        }
    };

    Object.assign(global, {
        isChineseUI,
        t,
        escapeHtml,
        renderSafeMarkdown,
        readCell,
        colIdxToLetter,
        colLetterToIdx,
        parseA1String,
        normalizeRange,
        normalizeRangeList,
        rangeToA1,
        getPlainCellText,
        getPlainCellNumber,
        isCellEmpty,
        normalizeFormatAttr,
        VALID_STYLE_KEYS,
        VALID_STYLE_KEY_SET,
        matchesFilterCondition,
        cleanFloat,
        parseNumericScalar,
        toStandardCellObject,
        createEmptyMatrix,
        matrixToCleanCelldata,
        getSheetFrozenState,
        CanonicalWorkbookState,
        DEFAULT_CONFIG
    });

})(typeof window !== 'undefined' ? window : globalThis);
