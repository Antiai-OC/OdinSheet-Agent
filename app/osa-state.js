/**
 * OSA State & Transaction History
 * 包含：AppState 单例、原生 IndexedDB 异步键值存储 (storage)、配置本地存取 (saveAIConfig)、事务快照管理器 (SnapshotManager)
 * (C) OdinCode - OdinSheet Agent (OSA)
 */
(function (global) {
    'use strict';

    const OSA = global.OSA;
    if (!OSA) throw new Error('[OSA.state] OSA root namespace not found. Please ensure osa-core.js is loaded first.');

    OSA.state = OSA.state || {};

    // --- 0. 零依赖原生 IndexedDB 异步存储 (无缝兼容既有 localforage 数据格式) ---
    const storage = (() => {
        const DB_NAME = 'localforage';
        const STORE_NAME = 'keyvaluepairs';
        const memFallback = new Map();
        let dbPromise = null;

        function openDb() {
            if (dbPromise) return dbPromise;
            if (typeof indexedDB === 'undefined' || !indexedDB) return Promise.resolve(null);

            dbPromise = new Promise((resolve) => {
                try {
                    const req = indexedDB.open(DB_NAME);
                    req.onupgradeneeded = () => {
                        const db = req.result;
                        if (!db.objectStoreNames.contains(STORE_NAME)) {
                            db.createObjectStore(STORE_NAME);
                        }
                    };
                    req.onsuccess = () => {
                        const db = req.result;
                        if (db.objectStoreNames.contains(STORE_NAME)) {
                            resolve(db);
                            return;
                        }
                        const nextVer = (db.version || 1) + 1;
                        db.close();
                        const upReq = indexedDB.open(DB_NAME, nextVer);
                        upReq.onupgradeneeded = () => {
                            if (!upReq.result.objectStoreNames.contains(STORE_NAME)) {
                                upReq.result.createObjectStore(STORE_NAME);
                            }
                        };
                        upReq.onsuccess = () => resolve(upReq.result);
                        upReq.onerror = () => resolve(null);
                    };
                    req.onerror = () => {
                        dbPromise = null;
                        resolve(null);
                    };
                } catch (_) {
                    dbPromise = null;
                    resolve(null);
                }
            });
            return dbPromise;
        }

        async function runTx(mode, executor) {
            const db = await openDb();
            if (!db) return undefined;
            return new Promise((resolve, reject) => {
                try {
                    const tx = db.transaction(STORE_NAME, mode);
                    const store = tx.objectStore(STORE_NAME);
                    const req = executor(store);
                    req.onsuccess = () => resolve(req.result ?? null);
                    req.onerror = () => reject(req.error);
                } catch (err) {
                    reject(err);
                }
            });
        }

        return Object.freeze({
            async getItem(key) {
                try {
                    const res = await runTx('readonly', store => store.get(key));
                    if (res !== undefined) return res;
                } catch (_) {}
                return memFallback.get(key) ?? null;
            },
            async setItem(key, value) {
                memFallback.set(key, value);
                try {
                    await runTx('readwrite', store => store.put(value, key));
                } catch (_) {}
                return value;
            },
            async removeItem(key) {
                memFallback.delete(key);
                try {
                    await runTx('readwrite', store => store.delete(key));
                } catch (_) {}
            },
            async clear() {
                memFallback.clear();
                try {
                    await runTx('readwrite', store => store.clear());
                } catch (_) {}
            }
        });
    })();

    const initialAppState = {
        CACHE_KEY: "odinsheet_agent_cache_idb",
        CONFIG_KEY: "odinsheet_ai_config",
        isClearingCache: false,
        isRunning: false,
        needSave: false,
        dirtyRevision: 0,
        persistedRevision: 0,
        codeHistory: [],
        chatHistory: [],
        snapshotStack: [],
        redoStack: [],
        currentMode: 'code',
        promptMode: 'standard',
        customPrompt: '',
        abortController: null,
        currentFile: null,
        lang: OSA.core.getCurrentLanguage(),
        langManuallySelected: false,
        theme: (typeof window !== 'undefined' && typeof window.matchMedia === 'function' && window.matchMedia('(prefers-color-scheme: dark)').matches) ? 'dark' : 'blue',
        themeManuallySelected: false,
        sidebarCollapsed: false,
        customThemeHue: 252,
        customThemeMode: 'light',
        workbookTitle: 'Spreadsheet',
        pendingExportAction: null,
        adCountdownTimer: null,
        syncConflict: null
    };

    const AppState = OSA.state.AppState || initialAppState;
    OSA.state.AppState = AppState;
    global.AppState = AppState;

    // --- 1. 配置存储与防抖保存 (localStorage) ---
    function parseReadLimitValue(el, fallback) {
        if (!el) return fallback;
        const raw = String(el.value ?? '').trim();
        if (raw === '') return 0; // 留空表示不限制（读取全部有效行列）
        const parsed = parseInt(raw, 10);
        if (isNaN(parsed)) return fallback;
        return Math.max(0, parsed); // 0 表示不限制
    }

    function saveAIConfig() {
        try {
            const memEl = document.getElementById('ai-memory-turns');
            const memVal = memEl ? parseInt(memEl.value, 10) : 10;
            const customPromptEl = document.getElementById('ai-custom-prompt');
            const baseurlEl = document.getElementById('ai-baseurl');
            const apikeyEl = document.getElementById('ai-apikey');
            const modelsEl = document.getElementById('ai-models');
            const proxyEl = document.getElementById('ai-useproxy');
            const proxyUrlEl = document.getElementById('ai-proxy-url');
            const useSelEl = document.getElementById('ai-use-selection');
            const readLimitEnabledEl = document.getElementById('ai-read-limit-enabled');
            const rowLimitEl = document.getElementById('ai-row-limit');
            const colLimitEl = document.getElementById('ai-col-limit');
            const sheetLimitEl = document.getElementById('ai-sheet-limit');

            const customPromptVal = customPromptEl ? customPromptEl.value : (AppState.customPrompt || '');
            AppState.customPrompt = customPromptVal;
            const defaultRowLimit = (global.OSA && global.OSA.core && global.OSA.core.DEFAULT_CONFIG && global.OSA.core.DEFAULT_CONFIG.ROW_LIMIT) || 80;
            const defaultColLimit = (global.OSA && global.OSA.core && global.OSA.core.DEFAULT_CONFIG && global.OSA.core.DEFAULT_CONFIG.COL_LIMIT) || 20;
            const defaultSheetLimit = (global.OSA && global.OSA.core && global.OSA.core.DEFAULT_CONFIG && global.OSA.core.DEFAULT_CONFIG.SHEET_LIMIT) || 4;
            const readLimitEnabled = readLimitEnabledEl ? Boolean(readLimitEnabledEl.checked) : (AppState.readLimitEnabled !== false);
            const readStoredLimit = (el, fallback) => {
                if (!readLimitEnabled && el && el.dataset && el.dataset.savedLimit !== undefined) {
                    const n = parseInt(el.dataset.savedLimit, 10);
                    return isNaN(n) ? fallback : Math.max(0, n);
                }
                return parseReadLimitValue(el, fallback);
            };

            const rawBaseUrl = baseurlEl ? String(baseurlEl.value || '').trim() : '';
            const config = {
                lang: AppState.lang,
                langManuallySelected: AppState.langManuallySelected === true,
                theme: AppState.theme,
                themeManuallySelected: AppState.themeManuallySelected === true,
                sidebarCollapsed: AppState.sidebarCollapsed === true,
                customThemeHue: typeof AppState.customThemeHue === 'number' && !isNaN(AppState.customThemeHue) ? Math.max(0, Math.min(360, Math.round(AppState.customThemeHue))) : 252,
                customThemeMode: AppState.customThemeMode === 'dark' ? 'dark' : 'light',
                baseUrl: rawBaseUrl || ((global.OSA && global.OSA.core && global.OSA.core.DEFAULT_CONFIG && global.OSA.core.DEFAULT_CONFIG.BASE_URL) || 'http://127.0.0.1:1234/v1'),
                apiKey: apikeyEl ? apikeyEl.value : '',
                model: modelsEl ? modelsEl.value : '',
                useProxy: proxyEl ? proxyEl.checked : false,
                proxyUrl: proxyUrlEl ? proxyUrlEl.value : '',
                useSelection: useSelEl ? useSelEl.checked : false,
                readLimitEnabled,
                rowLimit: readStoredLimit(rowLimitEl, defaultRowLimit),
                colLimit: readStoredLimit(colLimitEl, defaultColLimit),
                sheetLimit: readStoredLimit(sheetLimitEl, defaultSheetLimit),
                memoryTurns: isNaN(memVal) ? 10 : Math.max(0, memVal),
                promptMode: AppState.promptMode || 'standard',
                customPrompt: customPromptVal,
                lastTab: AppState.currentTab || (AppState.currentMode === 'chat' ? 'chat' : (AppState.currentMode === 'guide' ? 'guide' : 'code'))
            };
            localStorage.setItem(AppState.CONFIG_KEY, JSON.stringify(config));
            const statusEl = typeof document !== 'undefined' ? document.getElementById('save-status') : null;
            if (statusEl && !AppState.syncConflict) {
                statusEl.textContent = OSA.core.t('savedStatus');
                statusEl.style.color = '#2ecc71';
                setTimeout(() => {
                    if (!AppState.syncConflict) statusEl.style.color = 'transparent';
                }, 1500);
            }
        } catch (e) {}
    }

    const debouncedSaveAIConfig = OSA.core.debounce(saveAIConfig, 500);

    function getAIConfig() {
        const defaultBaseUrl = (global.OSA?.core?.DEFAULT_CONFIG?.BASE_URL) || 'http://127.0.0.1:1234/v1';
        const defaultRowLimit = (global.OSA?.core?.DEFAULT_CONFIG?.ROW_LIMIT) || 80;
        const defaultColLimit = (global.OSA?.core?.DEFAULT_CONFIG?.COL_LIMIT) || 20;
        const defaultSheetLimit = (global.OSA?.core?.DEFAULT_CONFIG?.SHEET_LIMIT) || 4;
        const defaultMemoryTurns = (global.OSA?.core?.DEFAULT_CONFIG?.MEMORY_TURNS) || 10;

        const baseurlEl = typeof document !== 'undefined' ? document.getElementById('ai-baseurl') : null;
        const apikeyEl = typeof document !== 'undefined' ? document.getElementById('ai-apikey') : null;
        const modelsEl = typeof document !== 'undefined' ? document.getElementById('ai-models') : null;
        const proxyEl = typeof document !== 'undefined' ? document.getElementById('ai-useproxy') : null;
        const proxyUrlEl = typeof document !== 'undefined' ? document.getElementById('ai-proxy-url') : null;
        const useSelEl = typeof document !== 'undefined' ? document.getElementById('ai-use-selection') : null;
        const readLimitEnabledEl = typeof document !== 'undefined' ? document.getElementById('ai-read-limit-enabled') : null;
        const rowLimitEl = typeof document !== 'undefined' ? document.getElementById('ai-row-limit') : null;
        const colLimitEl = typeof document !== 'undefined' ? document.getElementById('ai-col-limit') : null;
        const sheetLimitEl = typeof document !== 'undefined' ? document.getElementById('ai-sheet-limit') : null;
        const memEl = typeof document !== 'undefined' ? document.getElementById('ai-memory-turns') : null;
        const customPromptEl = typeof document !== 'undefined' ? document.getElementById('ai-custom-prompt') : null;

        const baseUrl = (baseurlEl && baseurlEl.value.trim()) || AppState.baseUrl || defaultBaseUrl;
        const apiKey = (apikeyEl && apikeyEl.value.trim()) || AppState.apiKey || '';
        const model = (modelsEl && modelsEl.value.trim()) || AppState.model || '';
        const useProxy = proxyEl ? Boolean(proxyEl.checked) : Boolean(AppState.useProxy);
        const proxyUrl = (proxyUrlEl && proxyUrlEl.value.trim()) || AppState.proxyUrl || '';
        const useSelection = useSelEl ? Boolean(useSelEl.checked) : Boolean(AppState.useSelection);
        const readLimitEnabled = readLimitEnabledEl ? Boolean(readLimitEnabledEl.checked) : (AppState.readLimitEnabled !== false);
        const stateRowLimit = (typeof AppState.rowLimit === 'number' && !isNaN(AppState.rowLimit)) ? Math.max(0, AppState.rowLimit) : defaultRowLimit;
        const stateColLimit = (typeof AppState.colLimit === 'number' && !isNaN(AppState.colLimit)) ? Math.max(0, AppState.colLimit) : defaultColLimit;
        const stateSheetLimit = (typeof AppState.sheetLimit === 'number' && !isNaN(AppState.sheetLimit)) ? Math.max(0, AppState.sheetLimit) : defaultSheetLimit;
        const rowLimit = !readLimitEnabled ? 0 : (rowLimitEl ? parseReadLimitValue(rowLimitEl, stateRowLimit) : stateRowLimit);
        const colLimit = !readLimitEnabled ? 0 : (colLimitEl ? parseReadLimitValue(colLimitEl, stateColLimit) : stateColLimit);
        const sheetLimit = !readLimitEnabled ? 0 : (sheetLimitEl ? parseReadLimitValue(sheetLimitEl, stateSheetLimit) : stateSheetLimit);
        const parsedMem = memEl ? parseInt(memEl.value, 10) : NaN;
        const stateMemoryTurns = (typeof AppState.memoryTurns === 'number' && !isNaN(AppState.memoryTurns))
            ? Math.max(0, AppState.memoryTurns)
            : defaultMemoryTurns;
        const memoryTurns = memEl
            ? (isNaN(parsedMem) ? stateMemoryTurns : Math.max(0, parsedMem))
            : stateMemoryTurns;
        const customPrompt = (customPromptEl ? customPromptEl.value : (AppState.customPrompt || '')).trim();

        return {
            baseUrl,
            apiKey,
            model,
            useProxy,
            proxyUrl,
            useSelection,
            readLimitEnabled,
            rowLimit,
            colLimit,
            sheetLimit,
            memoryTurns,
            promptMode: AppState.promptMode || 'standard',
            customPrompt
        };
    }

    // --- 2. 核心快照与持久化管理器 (SnapshotManager) ---
    const SnapshotManager = (() => {
        let activePersistPromise = Promise.resolve();
        let isRecreatingWorkbook = false;
        let transactionDepth = 0;

        const markDirty = () => {
            if (AppState.isClearingCache || isRecreatingWorkbook) return AppState.dirtyRevision;
            AppState.dirtyRevision += 1;
            if (AppState.syncConflict && !AppState.syncConflict.hasLocalEdits) {
                AppState.syncConflict = { ...AppState.syncConflict, hasLocalEdits: true };
                if (typeof CrossTabSync !== 'undefined' && CrossTabSync.emit) {
                    CrossTabSync.emit();
                }
            }
            return AppState.dirtyRevision;
        };

        Object.defineProperty(AppState, 'needSave', {
            configurable: true,
            enumerable: true,
            get() {
                return !AppState.isClearingCache && AppState.dirtyRevision > AppState.persistedRevision;
            }
        });

        const MAX_SNAPSHOTS = 50;
        const MAX_PERSISTED_SNAPSHOTS = 15;

        const areSnapshotsEqual = (a, b) => {
            if (OSA.core.CanonicalWorkbookState.isEqual) {
                return OSA.core.CanonicalWorkbookState.isEqual(a, b);
            }
            if (!a || !b) return a === b;
            try { return JSON.stringify(a) === JSON.stringify(b); } catch (_) { return false; }
        };

        const updateButtons = () => {
            if (typeof document === 'undefined') return;
            const btnUndo = document.getElementById('btn-undo');
            const btnRedo = document.getElementById('btn-redo');
            const canUndo = !AppState.isRunning && Array.isArray(AppState.snapshotStack) && AppState.snapshotStack.length > 0;
            const canRedo = !AppState.isRunning && Array.isArray(AppState.redoStack) && AppState.redoStack.length > 0;
            if (btnUndo) btnUndo.disabled = !canUndo;
            if (btnRedo) btnRedo.disabled = !canRedo;
        };

        const syncLimit = () => {
            while (AppState.snapshotStack.length > MAX_SNAPSHOTS) AppState.snapshotStack.shift();
            while (AppState.redoStack.length > MAX_SNAPSHOTS) AppState.redoStack.shift();
            updateButtons();
        };

        const capture = () => {
            if (!global.odinsheet) return null;
            const files = (typeof global.odinsheet.getAllSheetsData === 'function')
                ? global.odinsheet.getAllSheetsData()
                : null;
            if (!Array.isArray(files) || files.length === 0) return null;
            return OSA.core.CanonicalWorkbookState.serialize(files);
        };

        const MAX_PERSISTED_DIFF_TURNS = 40;

        const getPersistedMemoryTurnCap = () => {
            const memEl = typeof document !== 'undefined' ? document.getElementById('ai-memory-turns') : null;
            const rawMem = memEl ? parseInt(memEl.value, 10) : Number(AppState.memoryTurns);
            return Math.min(
                Math.max(0, Number.isFinite(rawMem) ? Math.floor(rawMem) : 10),
                MAX_PERSISTED_DIFF_TURNS
            );
        };

        const trimPersistedCodeHistory = (history, keepTurns) => {
            if (!Array.isArray(history) || history.length === 0) return [];
            let keptTurns = 0;
            const result = new Array(history.length);
            for (let i = history.length - 1; i >= 0; i--) {
                const entry = history[i];
                if (!entry || entry.role !== 'assistant' || !entry.diff || !Array.isArray(entry.diff.items)) {
                    result[i] = entry;
                    continue;
                }
                if (keptTurns < keepTurns) {
                    keptTurns++;
                    result[i] = entry;
                } else {
                    const { items: _omit, ...diffSummary } = entry.diff;
                    result[i] = { ...entry, diff: { ...diffSummary, items: [] } };
                }
            }
            return result;
        };

        const persistEnvelope = async (sheets, title = AppState.workbookTitle, opts = {}) => {
            if (AppState.isClearingCache) return null;
            const runWrite = async () => {
                if (AppState.isClearingCache) return null;
                const keepTurns = getPersistedMemoryTurnCap();
                const envelope = OSA.core.CanonicalWorkbookState.toEnvelope(sheets, title, {
                    snapshotStack: (AppState.snapshotStack || []).slice(-MAX_PERSISTED_SNAPSHOTS),
                    redoStack: (AppState.redoStack || []).slice(-MAX_PERSISTED_SNAPSHOTS),
                    codeHistory: trimPersistedCodeHistory(AppState.codeHistory, keepTurns),
                    chatHistory: AppState.chatHistory || [],
                    maxCodeHistoryEntries: Math.max(20, keepTurns * 2),
                    maxChatHistoryEntries: Math.max(40, keepTurns * 2)
                });
                await storage.setItem(AppState.CACHE_KEY, envelope);
                if (opts.broadcast !== false && typeof CrossTabSync !== 'undefined' && CrossTabSync.notifySaved) {
                    CrossTabSync.notifySaved(title);
                }
                return envelope;
            };
            const writePromise = activePersistPromise.then(runWrite, runWrite);
            activePersistPromise = writePromise.catch(() => {});
            return writePromise;
        };

        const push = (snapshot, meta = {}) => {
            if (!snapshot || !Array.isArray(snapshot) || snapshot.length === 0) return AppState.snapshotStack.length;
            // 当处于 Agent 执行中或原子事务内时，抑制所有中间步骤快照入栈，仅允许事务最终完成时的提交入栈
            if ((AppState.isRunning || transactionDepth > 0) && !meta.isAgentCommit) {
                return AppState.snapshotStack.length;
            }
            const clean = OSA.core.CanonicalWorkbookState.cloneCanonical(snapshot);

            // 1. 快照去重：若当前准备压栈的快照与栈顶快照内容完全一致，静默跳过，避免无效空撤销或误清空重做链
            const top = AppState.snapshotStack[AppState.snapshotStack.length - 1];
            if (top && areSnapshotsEqual(top, clean)) {
                return AppState.snapshotStack.length;
            }

            clean._meta = {
                codeHistoryLen: Array.isArray(AppState.codeHistory) ? AppState.codeHistory.length : 0,
                chatHistoryLen: Array.isArray(AppState.chatHistory) ? AppState.chatHistory.length : 0,
                ...meta
            };

            AppState.snapshotStack.push(clean);
            AppState.redoStack = [];
            syncLimit();
            markDirty();
            debouncedAutoSave();
            return AppState.snapshotStack.length;
        };

        const recreate = (sheetsOrEnvelope, title = AppState.workbookTitle) => {
            const prev = isRecreatingWorkbook;
            isRecreatingWorkbook = true;
            try {
                if (global.odinsheet?.isEditing) {
                    try { global.odinsheet.stopEdit(false); } catch (_) {}
                }
                const unpacked = OSA.core.CanonicalWorkbookState.fromEnvelope(sheetsOrEnvelope, title);
                const finalTitle = unpacked.title || title;
                AppState.workbookTitle = finalTitle;

                if (global.odinsheet) {
                    // OdinSheet 纯内存快速重绘，零白屏、零 DOM 重建；若已注册 workbookCreateAfter 钩子则由 loadData 内部单次同步图表，避免重复销毁重建
                    const hasCreateAfterHook = typeof global.odinsheet.hook?.workbookCreateAfter === 'function';
                    global.odinsheet.loadData(unpacked.sheets, finalTitle);
                    if (!hasCreateAfterHook && global.OSA?.charts?.ChartService) {
                        try {
                            global.OSA.charts.ChartService.syncWithWorkbook(global.odinsheet);
                        } catch (_) {}
                    }
                }
            } catch (err) {
                throw new OSA.core.errors.WorkbookRestoreError(`Failed to restore workbook: ${err.message}`, { cause: err });
            } finally {
                isRecreatingWorkbook = prev;
            }
        };

        const rollback = () => {
            if (AppState.isRunning) return;
            // 安全中止可能正在进行中的单元格就地输入，避免残留输入污染快照
            if (global.odinsheet && global.odinsheet.isEditing) {
                try { global.odinsheet.stopEdit(false); } catch (_) {}
            }

            if (!Array.isArray(AppState.snapshotStack) || AppState.snapshotStack.length === 0) return;
            try {
                const prev = AppState.snapshotStack.pop();
                const cur = capture();
                if (cur) {
                    cur._meta = {
                        codeHistoryLen: Array.isArray(AppState.codeHistory) ? AppState.codeHistory.length : 0,
                        chatHistoryLen: Array.isArray(AppState.chatHistory) ? AppState.chatHistory.length : 0,
                        poppedCodeHistory: (prev._meta && typeof prev._meta.codeHistoryLen === 'number' && AppState.codeHistory)
                            ? AppState.codeHistory.slice(prev._meta.codeHistoryLen)
                            : []
                    };
                    AppState.redoStack.push(cur);
                }

                recreate(prev);

                // 同步 AI 对话历史，彻底避免撤回后 AI 遗留错乱上下文
                if (prev._meta && typeof prev._meta.codeHistoryLen === 'number') {
                    if (Array.isArray(AppState.codeHistory) && AppState.codeHistory.length > prev._meta.codeHistoryLen) {
                        AppState.codeHistory.length = prev._meta.codeHistoryLen;
                    }
                }

                markDirty();
                debouncedAutoSave();
                updateButtons();
                return prev;
            } catch (e) {
                console.error('[SnapshotManager] Undo error:', e);
            }
        };

        const redo = () => {
            if (AppState.isRunning) return;
            if (!Array.isArray(AppState.redoStack) || AppState.redoStack.length === 0) return;
            try {
                if (global.odinsheet && global.odinsheet.isEditing) {
                    try { global.odinsheet.stopEdit(false); } catch (_) {}
                }

                const nxt = AppState.redoStack.pop();
                const cur = capture();
                if (cur) {
                    cur._meta = {
                        codeHistoryLen: Array.isArray(AppState.codeHistory) ? AppState.codeHistory.length : 0,
                        chatHistoryLen: Array.isArray(AppState.chatHistory) ? AppState.chatHistory.length : 0
                    };
                    AppState.snapshotStack.push(cur);
                }

                recreate(nxt);

                if (nxt._meta && Array.isArray(nxt._meta.poppedCodeHistory) && nxt._meta.poppedCodeHistory.length > 0) {
                    if (Array.isArray(AppState.codeHistory)) {
                        AppState.codeHistory.push(...nxt._meta.poppedCodeHistory);
                    }
                }

                markDirty();
                debouncedAutoSave();
                updateButtons();
                return nxt;
            } catch (e) {
                console.error('[SnapshotManager] Redo error:', e);
            }
        };

        const clearSnapshotCache = async () => {
            AppState.isClearingCache = true;
            AppState.snapshotStack = [];
            AppState.redoStack = [];
            AppState.codeHistory = [];
            AppState.chatHistory = [];
            AppState.dirtyRevision = 0;
            AppState.persistedRevision = 0;
            updateButtons();

            try {
                await storage.removeItem(AppState.CACHE_KEY);
                if (typeof CrossTabSync !== 'undefined' && CrossTabSync.notifyCleared) {
                    CrossTabSync.notifyCleared();
                }
            } catch (_) {}

            AppState.syncConflict = null;
            AppState.isClearingCache = false;
            if (typeof CrossTabSync !== 'undefined' && CrossTabSync.emit) {
                CrossTabSync.emit();
            }
        };

        const runAtomic = (fn, meta = {}) => {
            if (typeof fn !== 'function') return undefined;
            if (AppState.isRunning || transactionDepth > 0) {
                return fn();
            }
            const before = capture();
            const prevDirtyRevision = AppState.dirtyRevision || 0;
            let result;
            transactionDepth += 1;
            try {
                result = fn();
            } catch (err) {
                transactionDepth = Math.max(0, transactionDepth - 1);
                if (before) {
                    try {
                        debouncedAutoSave.cancel?.();
                        recreate(before);
                        AppState.dirtyRevision = prevDirtyRevision;
                    } catch (rbErr) {
                        console.error('[SnapshotManager] runAtomic rollback failed:', rbErr);
                    }
                }
                throw err;
            }
            transactionDepth = Math.max(0, transactionDepth - 1);
            const after = capture();
            if (before && (!after || !areSnapshotsEqual(before, after))) {
                push(before, meta);
            }
            return result;
        };

        return {
            capture,
            push,
            take: (meta) => push(capture(), meta),
            runAtomic,
            recreate,
            undo: rollback,
            rollback,
            redo,
            markDirty,
            persistEnvelope,
            updateButtons,
            clearSnapshotCache
        };
    })();

    // --- 3. 自动保存调度器 (debouncedAutoSave) ---
    const updateSaveStatusIndicator = (mode) => {
        const statusEl = typeof document !== 'undefined' ? document.getElementById('save-status') : null;
        if (!statusEl) return;
        if (mode === 'paused') {
            statusEl.textContent = OSA.core.t('syncAutoSavePaused');
            statusEl.style.color = '#d97706';
            return;
        }
        statusEl.textContent = OSA.core.t('savedStatus');
        statusEl.style.color = '#2ecc71';
        setTimeout(() => {
            if (!AppState.syncConflict) {
                statusEl.style.color = 'transparent';
            }
        }, 1500);
    };

    const requestAutoSaveSafely = async () => {
        if (AppState.isClearingCache) return;
        if (AppState.syncConflict) {
            updateSaveStatusIndicator('paused');
            return;
        }
        if (!AppState.needSave) return;
        const snap = SnapshotManager.capture();
        if (!snap) return;

        const currentRevision = AppState.dirtyRevision;
        try {
            await SnapshotManager.persistEnvelope(snap, AppState.workbookTitle);
            AppState.persistedRevision = Math.max(AppState.persistedRevision, currentRevision);
            updateSaveStatusIndicator('saved');
        } catch (e) {
            console.warn('[AutoSave] Persistence failed:', e);
        }
    };

    const debouncedAutoSave = OSA.core.debounce(requestAutoSaveSafely, 1000);

    // --- 4. 跨标签页同步与防误覆盖保护 (CrossTabSync) ---
    const CrossTabSync = (() => {
        const CHANNEL_NAME = 'osa_workbook_sync';
        const SIGNAL_KEY = 'odinsheet_sync_signal';
        const tabId = `tab_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
        const listeners = new Set();
        const seenMsgIds = new Set();
        let channel = null;
        let initialized = false;
        let msgSeq = 0;

        const rememberMsgId = (id) => {
            if (!id) return true;
            if (seenMsgIds.has(id)) return false;
            seenMsgIds.add(id);
            if (seenMsgIds.size > 100) {
                const first = seenMsgIds.values().next().value;
                seenMsgIds.delete(first);
            }
            return true;
        };

        const emit = () => {
            const state = AppState.syncConflict ? { ...AppState.syncConflict } : null;
            if (state) {
                updateSaveStatusIndicator('paused');
            } else {
                const statusEl = typeof document !== 'undefined' ? document.getElementById('save-status') : null;
                if (statusEl && statusEl.style.color) {
                    statusEl.style.color = 'transparent';
                }
            }
            listeners.forEach((fn) => {
                try { fn(state); } catch (_) {}
            });
        };

        const handleIncoming = (payload) => {
            if (!payload || typeof payload !== 'object') return;
            if (payload.tabId === tabId) return;
            if (payload.cacheKey && payload.cacheKey !== AppState.CACHE_KEY) return;
            if (!rememberMsgId(payload.msgId)) return;

            if (payload.type === 'workbook_saved' || payload.type === 'workbook_cleared') {
                debouncedAutoSave.cancel?.();
                const hadLocalEdits = Boolean(
                    AppState.needSave ||
                    (AppState.syncConflict && AppState.syncConflict.hasLocalEdits)
                );
                AppState.syncConflict = {
                    type: payload.type,
                    fromTabId: payload.tabId,
                    timestamp: payload.timestamp || Date.now(),
                    title: payload.title || AppState.workbookTitle,
                    hasLocalEdits: hadLocalEdits
                };
                emit();
            }
        };

        const broadcast = (type, extra = {}) => {
            const payload = {
                type,
                tabId,
                cacheKey: AppState.CACHE_KEY,
                msgId: `${tabId}_${++msgSeq}_${Date.now()}`,
                timestamp: Date.now(),
                ...extra
            };
            rememberMsgId(payload.msgId);

            if (channel && typeof channel.postMessage === 'function') {
                try { channel.postMessage(payload); } catch (_) {}
            }
            // Fallback channel via storage event for environments without BroadcastChannel
            try {
                if (typeof localStorage !== 'undefined' && localStorage && typeof localStorage.setItem === 'function') {
                    localStorage.setItem(SIGNAL_KEY, JSON.stringify(payload));
                }
            } catch (_) {}
            return payload;
        };

        const init = () => {
            if (initialized) return;
            initialized = true;

            if (typeof global.BroadcastChannel === 'function') {
                try {
                    channel = new global.BroadcastChannel(CHANNEL_NAME);
                    channel.onmessage = (evt) => handleIncoming(evt && evt.data);
                } catch (_) {
                    channel = null;
                }
            }

            if (typeof global.addEventListener === 'function') {
                global.addEventListener('storage', (evt) => {
                    if (!evt || evt.key !== SIGNAL_KEY || !evt.newValue) return;
                    try {
                        handleIncoming(JSON.parse(evt.newValue));
                    } catch (_) {}
                });
            }
        };

        const subscribe = (listener) => {
            if (typeof listener !== 'function') return () => {};
            listeners.add(listener);
            try { listener(AppState.syncConflict ? { ...AppState.syncConflict } : null); } catch (_) {}
            return () => listeners.delete(listener);
        };

        const notifySaved = (title = AppState.workbookTitle) => {
            return broadcast('workbook_saved', { title });
        };

        const notifyCleared = () => {
            return broadcast('workbook_cleared', {});
        };

        const loadLatestFromCache = async () => {
            debouncedAutoSave.cancel?.();
            const cached = await storage.getItem(AppState.CACHE_KEY);

            if (cached) {
                const unpacked = OSA.core.CanonicalWorkbookState.fromEnvelope(cached, AppState.workbookTitle || 'Spreadsheet');
                if (Array.isArray(unpacked.sheets) && unpacked.sheets.length > 0) {
                    AppState.snapshotStack = Array.isArray(unpacked.snapshotStack) ? unpacked.snapshotStack : [];
                    AppState.redoStack = Array.isArray(unpacked.redoStack) ? unpacked.redoStack : [];
                    AppState.codeHistory = Array.isArray(unpacked.codeHistory) ? unpacked.codeHistory : [];
                    AppState.chatHistory = Array.isArray(unpacked.chatHistory) ? unpacked.chatHistory : [];
                    SnapshotManager.recreate(unpacked.sheets, unpacked.title || AppState.workbookTitle);
                }
            } else {
                const blankSheets = [{
                    name: 'Sheet1',
                    id: 'sheet_0',
                    order: 0,
                    status: 1,
                    row: 84,
                    column: 60,
                    celldata: []
                }];
                AppState.snapshotStack = [];
                AppState.redoStack = [];
                AppState.codeHistory = [];
                AppState.chatHistory = [];
                SnapshotManager.recreate(blankSheets, 'Spreadsheet');
            }

            AppState.syncConflict = null;
            AppState.persistedRevision = AppState.dirtyRevision;
            SnapshotManager.updateButtons();
            emit();
            return true;
        };

        const overwriteWithCurrent = async () => {
            debouncedAutoSave.cancel?.();
            const snap = SnapshotManager.capture();
            AppState.syncConflict = null;
            if (snap) {
                const rev = AppState.dirtyRevision;
                await SnapshotManager.persistEnvelope(snap, AppState.workbookTitle, { broadcast: true });
                AppState.persistedRevision = Math.max(AppState.persistedRevision, rev);
                updateSaveStatusIndicator('saved');
            }
            emit();
            return true;
        };

        const exportCurrentBackup = async () => {
            if (typeof global.OSA?.adapter?.exportExcel === 'function') {
                await global.OSA.adapter.exportExcel();
                return true;
            }
            return false;
        };

        const destroy = () => {
            if (channel && typeof channel.close === 'function') {
                try { channel.close(); } catch (_) {}
            }
            channel = null;
            listeners.clear();
            initialized = false;
        };

        init();

        return Object.freeze({
            tabId,
            init,
            destroy,
            subscribe,
            emit,
            notifySaved,
            notifyCleared,
            loadLatestFromCache,
            overwriteWithCurrent,
            exportCurrentBackup,
            getConflict: () => (AppState.syncConflict ? { ...AppState.syncConflict } : null),
            _handleIncoming: handleIncoming
        });
    })();

    OSA.state = {
        AppState,
        storage,
        saveAIConfig,
        debouncedSaveAIConfig,
        getAIConfig,
        SnapshotManager,
        CrossTabSync,
        requestAutoSaveSafely,
        debouncedAutoSave,
        updateUndoRedoButtons: SnapshotManager.updateButtons,
        undoSnapshot: SnapshotManager.undo,
        rollbackSnapshot: SnapshotManager.rollback,
        redoSnapshot: SnapshotManager.redo,
        clearSnapshotCache: SnapshotManager.clearSnapshotCache
    };

    AppState.getConfig = getAIConfig;
    AppState.executeUndo = SnapshotManager.undo;
    AppState.executeRollback = SnapshotManager.rollback;
    AppState.executeRedo = SnapshotManager.redo;
    AppState.takeSnapshot = SnapshotManager.take;

    Object.assign(global, {
        AppState,
        saveAIConfig,
        debouncedSaveAIConfig,
        getAIConfig,
        SnapshotManager,
        CrossTabSync,
        debouncedAutoSave,
        requestAutoSaveSafely
    });

})(typeof window !== 'undefined' ? window : globalThis);
