/**
 * OSA Charts Layer: ECharts Floating Layer Service & Interactive Slicing
 * 职责：
 * 1. 封装基于 ECharts 的完整悬浮图表生命周期服务 (ChartService)
 * 2. 独立宿主容器 DOM 管理、拖拽与拉伸定位 (Pointer Events 驱动)
 * 3. 单元格选区自动嗅探与图表数据集生成 (支持 line, bar/column, area, pie, doughnut, scatter, radar)
 * 4. 图表与表格双向交互切片联动 (点击图表扇区/柱条自动定位对应数据行)
 * 5. 工作表切换/删除/回滚时图表 DOM 显隐同步与零泄漏清理
 * (C) OdinCode - OdinSheet Agent (OSA)
 */

(function (root) {
    'use strict';

    if (!root.OSA) {
        throw new Error('[OSA.charts] OSA core must be loaded before osa-charts.js');
    }

    const {
        t,
        escapeHtml,
        readCell,
        getPlainCellText,
        getPlainCellNumber,
        normalizeRange: coreNormalizeRange,
        deepClone,
        errors: { OperationValidationError }
    } = root.OSA.core;

    function getSnapshotManager() {
        return root.OSA?.state?.SnapshotManager || root.SnapshotManager;
    }

    function getDebouncedAutoSave() {
        return root.OSA?.state?.debouncedAutoSave || (() => {});
    }

    const readSheetCell = readCell;

    function inferSheetDataBounds(sheet) {
        if (!sheet) return { maxR: 15, maxC: 6 };
        if (typeof sheet.getDataBounds === 'function') {
            const b = sheet.getDataBounds();
            return { maxR: b.hasData ? b.maxR : 0, maxC: b.hasData ? b.maxC : 0 };
        }
        let maxR = 0, maxC = 0;
        root.OSA.core.forEachSheetCell(sheet, (cell, r, c) => {
            if (cell && !root.OSA.core.isCellEmpty(cell)) {
                if (r > maxR) maxR = r;
                if (c > maxC) maxC = c;
            }
        });
        return { maxR, maxC };
    }

    const ChartService = (() => {
        const supportedTypes = new Set(['line', 'bar', 'column', 'pie', 'doughnut', 'area', 'scatter', 'radar']);
        const recentlyClosedCharts = [];
        const pendingTasks = new Set();
        const lastRenderSignatures = new Map();
        let syncGeneration = 0;

        function getChartThemeTokens() {
            const body = typeof document !== 'undefined' ? document.body : null;
            const themeName = body?.getAttribute?.('data-theme') || 'light';
            const customMode = body?.getAttribute?.('data-custom-mode') || 'light';
            const isDark = themeName === 'dark' || (themeName === 'custom' && customMode === 'dark');
            let cs = null;
            try {
                if (body && typeof root.getComputedStyle === 'function') {
                    cs = root.getComputedStyle(body);
                }
            } catch (_) {}
            const readVar = (name) => (cs?.getPropertyValue?.(name) || '').trim();
            const title = readVar('--text-color') || (isDark ? '#EBEAE6' : '#1E293B');
            const subtext = readVar('--text-secondary') || (isDark ? '#A8A69E' : '#475569');
            const axisLine = isDark ? 'rgba(235, 234, 230, 0.34)' : (readVar('--border-strong') || '#CBD5E1');
            const splitLine = isDark ? 'rgba(235, 234, 230, 0.21)' : (readVar('--grid-line') || '#E2E8F0');
            const tooltipBg = isDark
                ? (readVar('--panel-bg') || '#1E1E1C')
                : (readVar('--surface-card') || '#FFFFFF');
            const tooltipBorder = readVar('--border-strong') || (isDark ? '#3F3F3B' : '#CBD5E1');
            const palette = isDark
                ? ['#6B93C9', '#6FA8A0', '#99A0D8', '#D9B27C', '#D98C88', '#8E9EB3']
                : ['#4A6FA5', '#5B8C85', '#7C83BC', '#C89D66', '#C47470', '#64748B'];
            return {
                isDark,
                title,
                subtext,
                axisLine,
                splitLine,
                tooltipBg,
                tooltipBorder,
                palette,
                sig: `${isDark ? 'd' : 'l'}|${title}|${subtext}|${axisLine}|${splitLine}`
            };
        }

        function buildRenderSignature(chartType, chartTitle, dataset) {
            try {
                const themeSig = getChartThemeTokens().sig;
                return JSON.stringify([themeSig, chartType || '', chartTitle || '', dataset?.labels || [], dataset?.series || []]);
            } catch (_) {
                return '';
            }
        }

        function isChartStillLive(sheetObj, id, expectedGen) {
            if (expectedGen !== syncGeneration) return false;
            if (!root.odinsheet || !sheetObj) return false;
            const liveSheet = root.odinsheet.sheets?.get?.(sheetObj.id)
                || root.odinsheet.getSheets?.().find(s => s && String(s.id) === String(sheetObj.id));
            if (!liveSheet || liveSheet !== sheetObj || !Array.isArray(liveSheet.chart)) return false;
            return liveSheet.chart.some(c => c && c.chart_id === id);
        }
        function trackTask(p) {
            pendingTasks.add(p);
            const cleanup = () => pendingTasks.delete(p);
            p.then(cleanup, cleanup);
            return p;
        }
        async function waitPending() {
            while (pendingTasks.size > 0) {
                await Promise.all(Array.from(pendingTasks));
            }
        }
        function ensureECharts() {
            if (typeof root.echarts !== 'undefined') return Promise.resolve(root.echarts);
            const loadScript = root.OSA?.core?.loadVendorScript;
            if (!loadScript) return Promise.reject(new Error('Vendor script loader not available'));
            return loadScript('vendor/echarts.min.js').then(() => root.echarts || (typeof window !== 'undefined' ? window.echarts : undefined));
        }

        function disposeHostElement(host) {
            if (!host) return;
            if (host.id && host.id.endsWith('_c')) {
                lastRenderSignatures.delete(host.id.slice(0, -2));
            }
            const dom = host.querySelector('.odin-chart-content') || host;
            try {
                if (root.echarts && typeof root.echarts.getInstanceByDom === 'function') {
                    const inst = root.echarts.getInstanceByDom(dom);
                    if (inst) inst.dispose();
                }
            } catch (_) {}
            if (host.parentNode) host.parentNode.removeChild(host);
        }

        function removeChartHost(id) {
            disposeHostElement(document.getElementById(`${id}_c`));
        }

        let refreshTimer = null;

        function cancelScheduledRefresh() {
            if (refreshTimer !== null) {
                clearTimeout(refreshTimer);
                refreshTimer = null;
            }
        }

        function clearAllDomHosts() {
            cancelScheduledRefresh();
            syncGeneration++;
            lastRenderSignatures.clear();
            document.querySelectorAll('.agent-chart-host').forEach(disposeHostElement);
        }

        const isStringColToken = (spec) => typeof spec === 'string' && /^[A-Za-z]{1,3}$/.test(spec.trim());

        function normalizeColSpec(spec, fallbackVal = 0) {
            if (isStringColToken(spec)) return spec.trim().toUpperCase();
            const num = Number(spec);
            return Number.isFinite(num) ? num : fallbackVal;
        }

        function resolveColSpecAgainstSheet(spec, sheet, rng, fallbackVal = 0) {
            if (typeof spec === 'string') {
                const s = spec.trim();
                if (s && sheet && rng && Array.isArray(rng.row) && Array.isArray(rng.column)) {
                    const targetLower = s.toLowerCase();
                    const r0 = rng.row[0];
                    const c0 = rng.column[0];
                    const c1 = rng.column[1];
                    for (let c = c0; c <= c1; c++) {
                        if (getPlainCellText(readSheetCell(sheet, r0, c)).trim().toLowerCase() === targetLower) {
                            return c - c0;
                        }
                    }
                }
            }
            return normalizeColSpec(spec, fallbackVal);
        }

        function resolveColumnIndices(rng, labelColOffset = 0, valColOffsets) {
            const c0 = rng?.column?.[0] ?? 0;
            const c1 = rng?.column?.[1] ?? 0;
            const parseColToken = (colSpec) => {
                if (isStringColToken(colSpec)) {
                    return root.OSA?.core?.colLetterToIdx ? root.OSA.core.colLetterToIdx(colSpec.trim()) : (colSpec.trim().toUpperCase().charCodeAt(0) - 65);
                }
                return Number(colSpec) || 0;
            };

            const rawValList = Array.isArray(valColOffsets) && valColOffsets.length > 0 ? valColOffsets : [c0 === c1 ? 0 : 1];
            const numericCols = [labelColOffset, ...rawValList].filter(spec => !isStringColToken(spec)).map(parseColToken);

            if (Array.isArray(rng?.selectedColumns) && rng.selectedColumns.length > 0) {
                const selected = rng.selectedColumns;
                const isExplicitAbsSelected = numericCols.length > 0 &&
                    numericCols.every(n => selected.includes(n)) &&
                    numericCols.some(n => n >= selected.length);
                const pickSelectedCol = (colSpec, isValueCol = false) => {
                    const col = parseColToken(colSpec);
                    if (selected.length === 1 && isValueCol) return selected[0];
                    if (isStringColToken(colSpec) || isExplicitAbsSelected) {
                        return selected.includes(col) ? col : selected[0];
                    }
                    return (col >= 0 && col < selected.length) ? selected[col] : (selected.includes(col) ? col : selected[0]);
                };
                return {
                    labelCol: pickSelectedCol(labelColOffset, false),
                    valueCols: rawValList.map(offset => pickSelectedCol(offset, true))
                };
            }

            const rangeWidth = c1 - c0 + 1;
            const isAbsoluteNumericMode = (c0 > 0) &&
                numericCols.length > 0 &&
                numericCols.every(n => n >= c0 && n <= c1) &&
                (!isStringColToken(labelColOffset) && numericCols.some(n => n >= rangeWidth));

            const resolveCol = (colSpec, isValueCol = false) => {
                const col = parseColToken(colSpec);
                if (c0 === c1 && isValueCol) return c0;
                if (isStringColToken(colSpec) || isAbsoluteNumericMode) {
                    if (col >= c0 && col <= c1) return col;
                    if (c0 + col >= c0 && c0 + col <= c1) return c0 + col;
                    return Math.max(c0, Math.min(col, c1));
                }
                if (c0 + col >= c0 && c0 + col <= c1) return c0 + col;
                if (col >= c0 && col <= c1) return col;
                return Math.max(c0, Math.min(c0 + col, c1));
            };

            return {
                labelCol: resolveCol(labelColOffset, false),
                valueCols: rawValList.map(offset => resolveCol(offset, true))
            };
        }

        function normalizeChartEntry(entry, fallback = {}) {
            const type = supportedTypes.has(entry.type) ? entry.type
                : (supportedTypes.has(entry.chartType) ? entry.chartType
                    : (supportedTypes.has(entry.chartOptions?.type) ? entry.chartOptions.type : (fallback.type || 'column')));
            const title = entry.title ?? entry.chartOptions?.title ?? fallback.title ?? '';
            const sourceRange = entry.sourceRange || entry.chartOptions?.sourceRange || fallback.sourceRange || { row: [0, 5], column: [0, 1] };
            const labelColumn = normalizeColSpec(entry.labelColumn ?? entry.chartOptions?.labelColumn ?? fallback.labelColumn, 0);
            const rawVals = entry.valueColumns ?? entry.chartOptions?.valueColumns ?? fallback.valueColumns;
            const defaultValCol = Math.min(1, Math.max(0, sourceRange.column[1] - sourceRange.column[0]));
            const valueColumns = Array.isArray(rawVals) && rawVals.length > 0 ? rawVals.map(v => normalizeColSpec(v, defaultValCol)) : [defaultValCol];
            const left = Number.isFinite(Number(entry.left)) ? Number(entry.left) : 40;
            const top = Number.isFinite(Number(entry.top)) ? Number(entry.top) : 30;
            const width = Math.max(240, Number(entry.width) || 520);
            const height = Math.max(180, Number(entry.height) || 320);

            entry.chartId = entry.chart_id;
            entry.id = entry.chart_id;
            entry.type = type;
            entry.chartType = type;
            entry.title = title;
            entry.sourceRange = sourceRange;
            entry.labelColumn = labelColumn;
            entry.valueColumns = valueColumns;
            entry.left = left;
            entry.top = top;
            entry.width = width;
            entry.height = height;
            if (entry.isPivotChart || fallback.isPivotChart) entry.isPivotChart = true;
            if (entry.pivotConfig || fallback.pivotConfig) entry.pivotConfig = entry.pivotConfig || fallback.pivotConfig;
            entry.chartOptions = { type, title, sourceRange, labelColumn, valueColumns };
            return entry;
        }

        function bindInteractiveSlicing(chartInstance, id) {
            if (!chartInstance || typeof chartInstance.off !== 'function' || typeof chartInstance.on !== 'function') return;
            chartInstance.off('click');
            chartInstance.on('click', (params) => {
                if (!params || !params.name) return;
                const found = find(id);
                if (!found || !found.sheet || !found.entry || !found.entry.sourceRange) return;
                const targetSheet = found.sheet;
                const rng = found.entry.sourceRange;
                const { labelCol } = resolveColumnIndices(rng, found.entry.labelColumn, found.entry.valueColumns);
                const clickedLabel = String(params.name).trim();

                let matchedRow = -1;
                for (let r = rng.row[0]; r <= rng.row[1]; r++) {
                    if (getPlainCellText(readSheetCell(targetSheet, r, labelCol)) === clickedLabel) {
                        matchedRow = r;
                        break;
                    }
                }
                if (matchedRow !== -1 && root.odinsheet) {
                    root.odinsheet.selection = {
                        r0: matchedRow, c0: rng.column[0],
                        r1: matchedRow, c1: rng.column[1],
                        activeR: matchedRow, activeC: rng.column[0],
                        isSelecting: false
                    };
                    root.odinsheet.scrollCellIntoView?.(matchedRow, rng.column[0]);
                    root.odinsheet.render();
                    root.odinsheet._onSelectionChange?.();
                }
            });
        }

        function updateSheetsChartVisibility(activeSheetId) {
            if (!root.odinsheet) return;
            cancelScheduledRefresh();
            const sheets = root.odinsheet.getSheets();
            const curActive = activeSheetId || root.odinsheet.activeSheetId;
            const validIds = new Set();
            let hasAlreadyMountedCurrentChart = false;

            sheets.forEach(sheet => {
                const isCurrent = String(sheet.id) === String(curActive);
                const chartList = Array.isArray(sheet.chart) ? sheet.chart : [];
                chartList.forEach(entry => {
                    if (!entry || !entry.chart_id) return;
                    validIds.add(`${entry.chart_id}_c`);
                    let host = document.getElementById(`${entry.chart_id}_c`);
                    let newlyRestored = false;
                    if (!host && isCurrent) {
                        newlyRestored = true;
                        if (root.echarts && typeof root.echarts.init === 'function') {
                            restoreEntryOnSheet(sheet, entry, true);
                        } else {
                            trackTask(ensureECharts().then(() => {
                                restoreEntryOnSheet(sheet, entry, true);
                            }).catch(() => {}));
                        }
                        host = document.getElementById(`${entry.chart_id}_c`);
                    }
                    if (host) {
                        host.style.display = isCurrent ? 'block' : 'none';
                        if (isCurrent) {
                            if (!newlyRestored) hasAlreadyMountedCurrentChart = true;
                            const dom = host.querySelector('.odin-chart-content') || host;
                            if (root.echarts) {
                                const inst = root.echarts.getInstanceByDom(dom);
                                if (inst) inst.resize();
                            }
                        }
                    }
                });
            });

            // 切回已挂载图表的工作表时，静默核对一次数据快照（支持跨表公式联动；数据未变时 O(1) 跳过重绘）
            if (hasAlreadyMountedCurrentChart) {
                try { refreshDataSilent(); } catch (_) {}
            }

            // 清理已删除工作表或已失效快照遗留的孤儿图表 DOM
            document.querySelectorAll('.agent-chart-host').forEach(host => {
                if (!validIds.has(host.id)) {
                    disposeHostElement(host);
                }
            });
        }

        function normalizeRange(raw, sheet) {
            const parsed = coreNormalizeRange(raw);
            if (parsed) return parsed;
            const tokens = typeof raw === 'string' && raw.includes(',')
                ? raw.split(',').map(s => s.trim()).filter(Boolean)
                : (Array.isArray(raw) ? raw : null);
            if (tokens && tokens.length > 0) {
                const parts = tokens.map(t => coreNormalizeRange(t)).filter(Boolean);
                if (parts.length > 0) {
                    const selectedColumns = [];
                    parts.forEach(p => {
                        for (let c = p.column[0]; c <= p.column[1]; c++) {
                            if (!selectedColumns.includes(c)) selectedColumns.push(c);
                        }
                    });
                    return {
                        row: [Math.min(...parts.map(p => p.row[0])), Math.max(...parts.map(p => p.row[1]))],
                        column: [Math.min(...selectedColumns), Math.max(...selectedColumns)],
                        selectedColumns
                    };
                }
            }
            const sel = root.odinsheet?.getRange?.()?.[0];
            if (sel && (sel.row[1] > sel.row[0] || sel.column[1] > sel.column[0])) {
                return sel;
            }
            const { maxR, maxC } = inferSheetDataBounds(sheet);
            return { row: [0, Math.max(1, Math.min(50, maxR))], column: [0, Math.max(1, Math.min(10, maxC))] };
        }

        function chartId() {
            return `chart_agent_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
        }

        function chartHost(id, geometry) {
            removeChartHost(id);
            const parent = document.querySelector('.odin-chart-host-layer') ||
                document.querySelector('.odin-grid-stage') ||
                document.getElementById('odinsheet') ||
                document.getElementById('odinsheet-container');

            if (!parent) throw new OperationValidationError(t('chartCanvasUnavailable'));

            const host = document.createElement('div');
            host.id = `${id}_c`;
            host.className = 'agent-chart-host';
            host.tabIndex = 0;
            host.style.cssText = `position:absolute;z-index:100;left:${geometry.left}px;top:${geometry.top}px;width:${geometry.width}px;height:${geometry.height}px;border-radius:10px;overflow:visible;pointer-events:auto;cursor:move;`;
            host.innerHTML = `
                <div class="agent-chart-floating-actions">
                    <button type="button" class="btn-open-inspector" data-i18n-title="chartEditTitle" title="${escapeHtml(t('chartEditTitle'))}"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/><line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/><line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/><line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/><line x1="17" y1="16" x2="23" y2="16"/></svg><span data-i18n="chartEditButton">${escapeHtml(t('chartEditButton'))}</span></button>
                    <button type="button" class="btn-del-chart" data-i18n-title="chartDeleteTitle" title="${escapeHtml(t('chartDeleteTitle'))}" aria-label="${escapeHtml(t('chartDeleteTitle'))}"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></button>
                </div>
                <div class="odin-chart-content" style="position:absolute;left:0;right:0;top:0;bottom:0;min-width:200px;min-height:120px;border-radius:10px;overflow:hidden;"></div>
                <div class="agent-chart-resize-handle" data-i18n-title="chartResizeTitle" title="${escapeHtml(t('chartResizeTitle'))}" style="position:absolute;right:4px;bottom:4px;width:16px;height:16px;cursor:nwse-resize;z-index:20;display:flex;align-items:flex-end;justify-content:flex-end;user-select:none;"><svg width="10" height="10" viewBox="0 0 10 10" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" aria-hidden="true"><line x1="9" y1="4" x2="4" y2="9"/><line x1="9" y1="7.5" x2="7.5" y2="9"/></svg></div>
            `;
            parent.appendChild(host);

            ['mousedown', 'mouseup', 'click', 'dblclick', 'contextmenu'].forEach(evtName => {
                host.addEventListener(evtName, (e) => { e.stopPropagation(); }, false);
            });

            const syncEntryGeometry = () => {
                const found = find(id);
                if (found && found.entry) {
                    found.entry.left = parseFloat(host.style.left) || 0;
                    found.entry.top = parseFloat(host.style.top) || 0;
                    found.entry.width = parseFloat(host.style.width) || 520;
                    found.entry.height = parseFloat(host.style.height) || 320;
                }
            };

            host.addEventListener('pointerdown', event => {
                if (event.pointerType === 'mouse' && event.button !== 0) return;
                if (event.target.closest('.agent-chart-floating-actions') || event.target.closest('.agent-chart-resize-handle')) return;

                event.preventDefault();
                event.stopPropagation();

                const pointerId = event.pointerId;
                const startX = event.clientX;
                const startY = event.clientY;
                const initialLeft = parseFloat(host.style.left) || 0;
                const initialTop = parseFloat(host.style.top) || 0;
                let isDragging = false;

                try { host.setPointerCapture(pointerId); } catch (_) {}

                const move = e => {
                    if (e.pointerId !== pointerId) return;
                    const dx = e.clientX - startX;
                    const dy = e.clientY - startY;
                    if (!isDragging && Math.hypot(dx, dy) > 4) isDragging = true;
                    if (!isDragging) return;

                    host.style.left = `${Math.max(0, initialLeft + dx)}px`;
                    host.style.top = `${Math.max(0, initialTop + dy)}px`;
                };

                const finish = e => {
                    if (e.pointerId !== pointerId) return;
                    if (isDragging) {
                        syncEntryGeometry();
                        const sm = getSnapshotManager();
                        if (sm) sm.markDirty();
                        getDebouncedAutoSave()();
                    }
                    try { if (host.hasPointerCapture(pointerId)) host.releasePointerCapture(pointerId); } catch (_) {}
                    host.removeEventListener('pointermove', move);
                    host.removeEventListener('pointerup', finish);
                };

                host.addEventListener('pointermove', move);
                host.addEventListener('pointerup', finish);
            });

            const resizeHandle = host.querySelector('.agent-chart-resize-handle');
            if (resizeHandle) {
                resizeHandle.addEventListener('pointerdown', event => {
                    if (event.pointerType === 'mouse' && event.button !== 0) return;
                    event.preventDefault();
                    event.stopPropagation();

                    const pointerId = event.pointerId;
                    const startX = event.clientX;
                    const startY = event.clientY;
                    const initialW = parseFloat(host.style.width) || 520;
                    const initialH = parseFloat(host.style.height) || 320;

                    try { resizeHandle.setPointerCapture(pointerId); } catch (_) {}

                    const move = e => {
                        if (e.pointerId !== pointerId) return;
                        host.style.width = `${Math.max(260, initialW + (e.clientX - startX))}px`;
                        host.style.height = `${Math.max(180, initialH + (e.clientY - startY))}px`;

                        const dom = host.querySelector('.odin-chart-content') || host;
                        if (root.echarts) {
                            const inst = root.echarts.getInstanceByDom(dom);
                            if (inst) inst.resize();
                        }
                    };

                    const finish = e => {
                        if (e.pointerId !== pointerId) return;
                        syncEntryGeometry();
                        const sm = getSnapshotManager();
                        if (sm) sm.markDirty();
                        getDebouncedAutoSave()();
                        try { if (resizeHandle.hasPointerCapture(pointerId)) resizeHandle.releasePointerCapture(pointerId); } catch (_) {}
                        resizeHandle.removeEventListener('pointermove', move);
                        resizeHandle.removeEventListener('pointerup', finish);
                    };

                    resizeHandle.addEventListener('pointermove', move);
                    resizeHandle.addEventListener('pointerup', finish);
                });
            }

            const btnDel = host.querySelector('.btn-del-chart');
            if (btnDel) {
                btnDel.addEventListener('click', (e) => {
                    e.stopPropagation();
                    remove(id);
                });
            }

            const btnEdit = host.querySelector('.btn-open-inspector');
            if (btnEdit) {
                btnEdit.addEventListener('click', (e) => {
                    e.stopPropagation();
                    const found = find(id);
                    const pivotConfig = found?.entry?.pivotConfig || found?.sheet?.pivotConfig || null;
                    const isPivot = Boolean(found?.entry?.isPivotChart || pivotConfig);
                    if (isPivot && pivotConfig) {
                        const openPivot = root.OSA?.ui?.openPivotBuilder || root.openPivotBuilder;
                        if (typeof openPivot === 'function') {
                            openPivot(pivotConfig);
                            return;
                        }
                    }
                    const openFn = root.OSA?.ui?.openChartInspector || root.openChartInspector;
                    if (typeof openFn === 'function') openFn(id);
                });
            }

            return host;
        }

        function resolveChartId(idOrObj) {
            if (!idOrObj) return '';
            if (typeof idOrObj === 'object') {
                return String(idOrObj.chart_id || idOrObj.chartId || idOrObj.id || '');
            }
            return String(idOrObj);
        }

        function find(id) {
            if (!root.odinsheet) return null;
            const targetId = resolveChartId(id);
            if (!targetId) return null;
            for (const sheet of root.odinsheet.getSheets()) {
                if (Array.isArray(sheet.chart)) {
                    const entry = sheet.chart.find(c => c && c.chart_id === targetId);
                    if (entry) return { sheet, entry };
                }
            }
            return null;
        }

        function renderChart(host, chartType, chartTitle, dataset, id) {
            if (!root.echarts) throw new OperationValidationError(t('chartModuleUnavailable'));
            const dom = host.querySelector('.odin-chart-content') || host;
            let chartInstance = root.echarts.getInstanceByDom(dom);
            if (!chartInstance) {
                chartInstance = root.echarts.init(dom);
            }

            const theme = getChartThemeTokens();
            const isPie = chartType === 'pie' || chartType === 'doughnut';
            const option = {
                color: theme.palette,
                title: {
                    text: chartTitle || '',
                    left: 'center',
                    top: 10,
                    textStyle: { fontSize: 13.5, fontWeight: 600, color: theme.title }
                },
                tooltip: {
                    trigger: (isPie || chartType === 'radar') ? 'item' : 'axis',
                    backgroundColor: theme.tooltipBg,
                    borderColor: theme.tooltipBorder,
                    textStyle: { color: theme.title, fontSize: 12 }
                },
                grid: (isPie || chartType === 'radar') ? undefined : { left: '8%', right: '8%', bottom: '12%', top: '22%', containLabel: true }
            };

            if (isPie) {
                const seriesData = dataset.labels.map((lbl, idx) => ({
                    name: String(lbl),
                    value: dataset.series[0]?.data[idx] || 0
                }));
                option.series = [{
                    name: dataset.series[0]?.name || chartTitle,
                    type: 'pie',
                    radius: chartType === 'doughnut' ? ['40%', '65%'] : '60%',
                    center: ['50%', '55%'],
                    label: { color: theme.subtext },
                    labelLine: { lineStyle: { color: theme.axisLine } },
                    data: seriesData,
                    emphasis: { itemStyle: { shadowBlur: 10, shadowOffsetX: 0, shadowColor: 'rgba(0, 0, 0, 0.5)' } }
                }];
            } else if (chartType === 'radar') {
                const maxPerDim = dataset.labels.map((_, idx) => {
                    let m = 0;
                    dataset.series.forEach(s => {
                        const v = Math.abs(Number(s.data[idx]) || 0);
                        if (v > m) m = v;
                    });
                    return m > 0 ? Math.ceil(m * 1.15) : 100;
                });
                option.radar = {
                    indicator: dataset.labels.map((lbl, idx) => ({ name: String(lbl), max: maxPerDim[idx] })),
                    center: ['50%', '56%'],
                    radius: '60%',
                    axisName: { color: theme.subtext },
                    axisLine: { lineStyle: { color: theme.axisLine } },
                    splitLine: { lineStyle: { color: theme.splitLine } },
                    splitArea: { areaStyle: { color: theme.isDark ? ['rgba(255,255,255,0.02)', 'rgba(255,255,255,0.05)'] : ['rgba(15,23,42,0.015)', 'rgba(15,23,42,0.04)'] } }
                };
                if (dataset.series.length > 1) {
                    option.legend = { top: 32, left: 'center', textStyle: { color: theme.subtext, fontSize: 11 } };
                }
                option.series = [{
                    name: chartTitle,
                    type: 'radar',
                    data: dataset.series.map(s => ({
                        name: s.name,
                        value: s.data.map(v => Number(v) || 0)
                    }))
                }];
            } else {
                const isHorizontalBar = chartType === 'bar';
                const isBarLike = chartType === 'column' || chartType === 'bar';
                option.xAxis = {
                    type: isHorizontalBar ? 'value' : 'category',
                    data: isHorizontalBar ? undefined : dataset.labels,
                    axisLine: { lineStyle: { color: theme.axisLine } },
                    axisTick: { show: false },
                    axisLabel: { color: theme.subtext, fontSize: 11, interval: dataset.labels.length > 24 ? 'auto' : 0, rotate: dataset.labels.length > 8 ? 30 : 0 },
                    splitLine: isHorizontalBar ? { lineStyle: { color: theme.splitLine, type: 'dashed' } } : { show: false }
                };
                option.yAxis = {
                    type: isHorizontalBar ? 'category' : 'value',
                    data: isHorizontalBar ? dataset.labels : undefined,
                    axisLine: { show: false },
                    axisTick: { show: false },
                    axisLabel: { color: theme.subtext, fontSize: 11 },
                    splitLine: isHorizontalBar ? { show: false } : { lineStyle: { color: theme.splitLine, type: 'dashed' } }
                };
                option.series = dataset.series.map(s => ({
                    name: s.name,
                    type: chartType === 'column' ? 'bar' : (chartType === 'area' ? 'line' : chartType),
                    smooth: chartType === 'area' || chartType === 'line',
                    areaStyle: chartType === 'area' ? { opacity: 0.22 } : undefined,
                    barMaxWidth: isBarLike ? 36 : undefined,
                    itemStyle: isBarLike ? { borderRadius: isHorizontalBar ? [0, 4, 4, 0] : [4, 4, 0, 0] } : undefined,
                    symbolSize: chartType === 'scatter' ? 10 : 6,
                    data: s.data
                }));
                if (dataset.series.length > 1) {
                    option.legend = { top: 32, left: 'center', itemWidth: 12, itemHeight: 8, textStyle: { color: theme.subtext, fontSize: 11 } };
                }
            }

            chartInstance.setOption(option, true);
            bindInteractiveSlicing(chartInstance, id);
            if (id) {
                const sig = buildRenderSignature(chartType, chartTitle, dataset);
                if (sig) lastRenderSignatures.set(id, sig);
            }
            return chartInstance;
        }

        function extractDataset(sheet, rng, labelColOffset, valColOffsets) {
            const r0 = rng.row[0], r1 = rng.row[1];
            const { labelCol, valueCols: resolvedValCols } = resolveColumnIndices(rng, labelColOffset, valColOffsets);

            // 智能表头行判定：任一数值列在首行是非数字文本，或首行呈现典型年份表头(1900-2100)则视作表头
            let hasHeaderRow = false;
            if (r1 > r0) {
                const isYearInt = (colIdx) => {
                    const n = getPlainCellNumber(readSheetCell(sheet, r0, colIdx));
                    return n !== null && Number.isInteger(n) && n >= 1900 && n <= 2100;
                };
                const labelNumR0 = getPlainCellNumber(readSheetCell(sheet, r0, labelCol));
                const hasTextInValHeaders = resolvedValCols.some(colIdx => {
                    const n = getPlainCellNumber(readSheetCell(sheet, r0, colIdx));
                    return n === null || isNaN(n);
                });
                const isYearHeaderRow = r0 === 0 && r1 - r0 >= 2 &&
                    labelNumR0 === null &&
                    resolvedValCols.length >= 2 &&
                    resolvedValCols.every(isYearInt);
                hasHeaderRow = hasTextInValHeaders || isYearHeaderRow;
            }
            const dataStartR = hasHeaderRow ? r0 + 1 : r0;

            const labels = [];
            for (let r = dataStartR; r <= r1; r++) {
                labels.push(getPlainCellText(readSheetCell(sheet, r, labelCol)) || `Row ${r + 1}`);
            }

            const series = resolvedValCols.map(colIdx => {
                let headerText = '';
                if (hasHeaderRow) {
                    headerText = getPlainCellText(readSheetCell(sheet, r0, colIdx)) || `Col ${colIdx + 1}`;
                } else if (r0 > 0) {
                    const prevRowText = getPlainCellText(readSheetCell(sheet, r0 - 1, colIdx));
                    headerText = (prevRowText && isNaN(Number(prevRowText))) ? prevRowText : `Col ${colIdx + 1}`;
                } else {
                    headerText = `Col ${colIdx + 1}`;
                }

                const vals = [];
                for (let r = dataStartR; r <= r1; r++) {
                    const n = getPlainCellNumber(readSheetCell(sheet, r, colIdx));
                    vals.push(n !== null ? n : 0);
                }
                return { name: headerText, data: vals };
            });

            return { labels, series };
        }

        function computeDefaultChartPosition(sheet, rng, chartW, chartH, excludeId, allowWidthFlex = false, requestedPos = null) {
            const stage = (typeof document !== 'undefined')
                ? (document.querySelector('.odin-chart-host-layer') ||
                   document.querySelector('.odin-grid-stage') ||
                   document.getElementById('odinsheet') ||
                   document.getElementById('odinsheet-container'))
                : null;
            const stageW = stage?.clientWidth || 1000;
            const stageH = stage?.clientHeight || 720;
            const safeRightMargin = 20;
            const safeBottomMargin = 16;
            const maxRightX = Math.max(320, stageW - safeRightMargin);
            const os = root.odinsheet;
            const headerColW = os?.getHeaderColWidth?.() || 46;
            const headerRowH = os?.getHeaderRowHeight?.() || 20;

            let topRow = Math.max(0, rng?.row?.[0] ?? 0);
            let bottomRow = Math.max(topRow, rng?.row?.[1] ?? topRow);
            let leftCol = Math.max(0, rng?.column?.[0] ?? 0);
            let rightCol = Math.max(leftCol, rng?.column?.[1] ?? leftCol);

            const bounds = typeof sheet?.getDataBounds === 'function' ? sheet.getDataBounds() : null;
            const maxSheetR = bounds?.hasData ? Math.max(bounds.maxR, bottomRow) : bottomRow + 3;
            const maxSheetC = bounds?.hasData ? Math.max(bounds.maxC, rightCol) : rightCol + 12;

            const hasCellContent = (r, c) => {
                const cell = sheet?.getCell?.(r, c);
                if (!cell) return false;
                return (cell.v !== undefined && cell.v !== null && cell.v !== '') || Boolean(cell.f);
            };

            if (sheet?.getCell) {
                const scanRowEnd = Math.min(maxSheetR, bottomRow + 3);
                for (let c = rightCol + 1; c <= maxSheetC; c++) {
                    let colPopulated = false;
                    for (let r = topRow; r <= scanRowEnd; r++) {
                        if (hasCellContent(r, c)) {
                            colPopulated = true;
                            break;
                        }
                    }
                    if (!colPopulated) break;
                    rightCol = c;
                }
                for (let c = leftCol - 1; c >= 0; c--) {
                    let colPopulated = false;
                    for (let r = topRow; r <= scanRowEnd; r++) {
                        if (hasCellContent(r, c)) {
                            colPopulated = true;
                            break;
                        }
                    }
                    if (!colPopulated) break;
                    leftCol = c;
                }
                for (let r = bottomRow + 1; r <= maxSheetR; r++) {
                    let rowPopulated = false;
                    for (let c = leftCol; c <= rightCol; c++) {
                        if (hasCellContent(r, c)) {
                            rowPopulated = true;
                            break;
                        }
                    }
                    if (!rowPopulated) break;
                    bottomRow = r;
                }
                for (let r = topRow - 1; r >= 0; r--) {
                    let rowPopulated = false;
                    for (let c = leftCol; c <= rightCol; c++) {
                        if (hasCellContent(r, c)) {
                            rowPopulated = true;
                            break;
                        }
                    }
                    if (!rowPopulated) break;
                    topRow = r;
                }
            }

            const merges = sheet?.config?.merge;
            if (merges && typeof merges === 'object') {
                const mergeVals = Object.values(merges);
                for (let pass = 0; pass < 4; pass++) {
                    let expanded = false;
                    for (const m of mergeVals) {
                        if (!m || typeof m.r !== 'number' || typeof m.c !== 'number') continue;
                        const mTop = m.r;
                        const mBottom = m.r + Math.max(1, Number(m.rs) || 1) - 1;
                        const mLeft = m.c;
                        const mRight = m.c + Math.max(1, Number(m.cs) || 1) - 1;
                        if (mBottom >= topRow && mTop <= bottomRow && mRight >= leftCol && mLeft <= rightCol) {
                            if (mTop < topRow) { topRow = mTop; expanded = true; }
                            if (mBottom > bottomRow) { bottomRow = mBottom; expanded = true; }
                            if (mLeft < leftCol) { leftCol = mLeft; expanded = true; }
                            if (mRight > rightCol) { rightCol = mRight; expanded = true; }
                        }
                    }
                    if (!expanded) break;
                }
            }

            const colLeftPx = (colIdx) => {
                if (colIdx <= 0) return headerColW;
                if (os?.getColLeft) return headerColW + os.getColLeft(colIdx, sheet);
                const colWidths = sheet?.config?.columnlen || {};
                let x = headerColW;
                for (let c = 0; c < colIdx; c++) {
                    x += Number(colWidths[c]) > 0 ? Number(colWidths[c]) : 73;
                }
                return x;
            };

            const rowTopPx = (rowIdx) => {
                if (rowIdx <= 0) return headerRowH;
                if (os?.getRowTop) return headerRowH + os.getRowTop(rowIdx, sheet);
                const rowHeights = sheet?.config?.rowlen || {};
                let y = headerRowH;
                for (let r = 0; r < rowIdx; r++) {
                    y += Number(rowHeights[r]) > 0 ? Number(rowHeights[r]) : 20;
                }
                return y;
            };

            const tableLeftX = colLeftPx(leftCol);
            const tableTopY = rowTopPx(topRow);
            const tableRightX = colLeftPx(rightCol + 1);
            const tableBottomY = rowTopPx(bottomRow + 1);
            const tableW = Math.max(0, tableRightX - tableLeftX);
            const tableH = Math.max(0, tableBottomY - tableTopY);

            const dataObstacles = [{
                left: tableLeftX,
                top: tableTopY,
                right: tableRightX,
                bottom: tableBottomY
            }];
            if (bounds?.hasData) {
                const allBox = {
                    left: colLeftPx(bounds.minC),
                    top: rowTopPx(bounds.minR),
                    right: colLeftPx(bounds.maxC + 1),
                    bottom: rowTopPx(bounds.maxR + 1)
                };
                if (allBox.left < tableLeftX || allBox.top < tableTopY || allBox.right > tableRightX || allBox.bottom > tableBottomY) {
                    dataObstacles.push(allBox);
                }
            }

            const chartObstacles = [];
            if (Array.isArray(sheet?.chart)) {
                for (const c of sheet.chart) {
                    if (!c || c.chart_id === excludeId) continue;
                    const cl = Number(c.left) || 0;
                    const ct = Number(c.top) || 0;
                    const cw = Number(c.width) || 520;
                    const ch = Number(c.height) || 320;
                    chartObstacles.push({ left: cl, top: ct, right: cl + cw, bottom: ct + ch, width: cw, height: ch });
                }
            }
            const obstacles = [...dataObstacles, ...chartObstacles];

            const overlaps = (x, y, w = chartW, h = chartH) => {
                const cand = { left: x, top: y, right: x + w, bottom: y + h };
                const hitsData = dataObstacles.some(o => !(cand.right + 12 <= o.left || cand.left >= o.right + 12 || cand.bottom + 12 <= o.top || cand.top >= o.bottom + 12));
                if (hitsData) return true;
                return chartObstacles.some(o => !(cand.right + 16 <= o.left || cand.left >= o.right + 16 || cand.bottom + 16 <= o.top || cand.top >= o.bottom + 16));
            };

            if (requestedPos && requestedPos.left != null && requestedPos.top != null) {
                const rx = Math.max(0, Number(requestedPos.left) || 0);
                const ry = Math.max(0, Number(requestedPos.top) || 0);
                if (!overlaps(rx, ry, chartW, chartH)) {
                    return { left: rx, top: ry, width: chartW };
                }
            }

            const flushTopY = Math.max(headerRowH, tableTopY);
            const flushLeftX = Math.max(headerColW, tableLeftX);
            const oneRowBelowY = rowTopPx(bottomRow + 2);
            const belowRowY = (oneRowBelowY - tableBottomY >= 16) ? oneRowBelowY : (tableBottomY + 20);
            const nextColX = colLeftPx(rightCol + 2);
            const nextColGapW = nextColX - tableRightX;
            const bentoGap = 20;

            const tryBottomDock = () => {
                const maxAvailW = maxRightX - flushLeftX;
                if (maxAvailW < 240) return null;
                let targetW = chartW;
                if (allowWidthFlex && tableW >= 420 && tableW <= 680) {
                    targetW = Math.min(tableW, maxAvailW);
                } else if (allowWidthFlex && targetW > maxAvailW && maxAvailW >= 420) {
                    targetW = Math.floor(maxAvailW);
                }
                if (flushLeftX + targetW <= maxRightX && !overlaps(flushLeftX, belowRowY, targetW, chartH)) {
                    return { left: flushLeftX, top: belowRowY, width: targetW };
                }
                const bottomCharts = chartObstacles.filter(c => c.top >= tableBottomY);
                if (bottomCharts.length > 0) {
                    const topRowY = Math.min(...bottomCharts.map(c => c.top));
                    const sameRow = bottomCharts.filter(c => Math.abs(c.top - topRowY) <= 8);
                    const rightmost = sameRow.reduce((best, c) => (c.right > best.right ? c : best), sameRow[0]);
                    const nextX = rightmost.right + bentoGap;
                    const pairAvailW = maxRightX - nextX;
                    const pairMinW = allowWidthFlex ? Math.min(chartW, 420) : chartW;
                    if (pairAvailW >= pairMinW) {
                        const pairW = Math.min(rightmost.width, Math.floor(pairAvailW));
                        if (!overlaps(nextX, topRowY, pairW, chartH)) {
                            return { left: nextX, top: topRowY, width: pairW };
                        }
                    }
                    const stackY = Math.max(...bottomCharts.map(c => c.bottom)) + bentoGap;
                    if (flushLeftX + targetW <= maxRightX && !overlaps(flushLeftX, stackY, targetW, chartH)) {
                        return { left: flushLeftX, top: stackY, width: targetW };
                    }
                }
                return null;
            };

            const trySideDock = () => {
                const sideXs = nextColGapW >= 16 && nextColGapW <= 110
                    ? [nextColX, tableRightX + 16]
                    : [tableRightX + 16];
                const minAllowedW = allowWidthFlex ? Math.min(chartW, 420) : chartW;
                for (const sx of sideXs) {
                    const availW = maxRightX - sx;
                    if (availW < minAllowedW) continue;
                    const targetW = Math.min(chartW, Math.floor(availW));
                    if (!overlaps(sx, flushTopY, targetW, chartH)) {
                        return { left: sx, top: flushTopY, width: targetW };
                    }
                }
                const sideCharts = chartObstacles.filter(c => c.left >= tableRightX);
                if (sideCharts.length > 0) {
                    const anchor = sideCharts.reduce((best, c) => (c.top < best.top ? c : best), sideCharts[0]);
                    const stackY = Math.max(...sideCharts.map(c => c.bottom)) + bentoGap;
                    const stackW = Math.min(anchor.width, Math.max(240, maxRightX - anchor.left));
                    if (anchor.left + stackW <= maxRightX && !overlaps(anchor.left, stackY, stackW, chartH)) {
                        return { left: anchor.left, top: stackY, width: stackW };
                    }
                }
                return null;
            };

            const preferVertical = tableW > tableH * 1.4 && (belowRowY + chartH <= stageH - safeBottomMargin);
            const firstHit = preferVertical ? tryBottomDock() : trySideDock();
            if (firstHit) return firstHit;
            const secondHit = preferVertical ? trySideDock() : tryBottomDock();
            if (secondHit) return secondHit;

            const xSlots = [flushLeftX, nextColX, tableRightX + 16, headerColW];
            const ySlots = [flushTopY, belowRowY, headerRowH];
            for (const o of obstacles) {
                if (o.right + bentoGap + chartW <= maxRightX) xSlots.push(o.right + bentoGap);
                if (o.left >= headerColW && o.left + chartW <= maxRightX) xSlots.push(o.left);
                ySlots.push(o.top);
                ySlots.push(o.bottom + bentoGap);
            }
            const uniqueX = Array.from(new Set(xSlots)).filter(x => x >= headerColW && x + chartW <= maxRightX).sort((a, b) => a - b);
            const uniqueY = Array.from(new Set(ySlots)).filter(y => y >= headerRowH).sort((a, b) => a - b);

            for (const y of uniqueY) {
                for (const x of uniqueX) {
                    if (!overlaps(x, y, chartW, chartH)) return { left: x, top: y, width: chartW };
                }
            }

            const maxObsBottom = obstacles.reduce((m, o) => Math.max(m, o.bottom), tableBottomY);
            const fallbackX = Math.max(headerColW, Math.min(flushLeftX, maxRightX - chartW));
            return { left: fallbackX, top: maxObsBottom + bentoGap, width: chartW };
        }

        function create(opt = {}) {
            if (!root.odinsheet) throw new OperationValidationError("OdinSheet not ready.");

            const parsedRange = coreNormalizeRange(opt.range);
            const hasExplicitSheet = opt.sheet !== undefined && opt.sheet !== null && opt.sheet !== '';
            const sheetSpec = hasExplicitSheet ? opt.sheet : parsedRange?.sheet;
            const sheet = sheetSpec ? root.odinsheet.resolveSheet(sheetSpec) : root.odinsheet.getActiveSheet();
            if (!sheet) throw new OperationValidationError(`Target worksheet '${sheetSpec || ''}' not found.`);
            if (typeof sheet.getDataBounds === 'function' && !sheet.getDataBounds().hasData) {
                throw new OperationValidationError(`Cannot create chart on empty worksheet "${sheet.name}". Create the chart directly on the worksheet containing your data (do not call addSheet for a chart), or specify { sheet: "<DataSheetName>" }.`);
            }

            root.odinsheet.takeSnapshot?.();
            const rng = normalizeRange(opt.range, sheet);
            const id = opt.id || chartId();
            const colSpan = Math.max(0, rng.column[1] - rng.column[0]);
            const defaultValCol = colSpan >= 1 ? 1 : 0;
            const resolvedLabelCol = opt.labelColumn !== undefined
                ? resolveColSpecAgainstSheet(opt.labelColumn, sheet, rng, 0)
                : 0;
            const resolvedValueCols = Array.isArray(opt.valueColumns) && opt.valueColumns.length > 0
                ? opt.valueColumns.map(v => resolveColSpecAgainstSheet(v, sheet, rng, defaultValCol))
                : null;
            const normType = String(opt.type || opt.chartType || 'column').toLowerCase();
            const isSingleSeriesType = normType === 'pie' || normType === 'doughnut';
            let defaultValCols = [defaultValCol];
            if (!isSingleSeriesType && colSpan >= 2 && !resolvedValueCols) {
                const labelOff = typeof resolvedLabelCol === 'number' ? resolvedLabelCol : 0;
                const candidateCols = [];
                const maxOff = Math.min(colSpan, 8);
                const r0 = rng.row[0];
                const r1 = Math.min(rng.row[1], r0 + 40);
                for (let off = 0; off <= maxOff; off++) {
                    if (off === labelOff) continue;
                    const absC = rng.column[0] + off;
                    let hasNum = false;
                    for (let r = r0; r <= r1; r++) {
                        const n = getPlainCellNumber(readSheetCell(sheet, r, absC));
                        if (n !== null && !isNaN(n)) {
                            hasNum = true;
                            break;
                        }
                    }
                    if (hasNum) candidateCols.push(off);
                }
                if (candidateCols.length > 0) defaultValCols = candidateCols;
            }
            const reqWidth = opt.width ?? 520;
            const height = opt.height ?? 320;
            const allowWidthFlex = opt.width == null || Number(opt.width) === 520;
            const requestedPos = (opt.left != null && opt.top != null) ? { left: opt.left, top: opt.top } : null;
            const autoPos = computeDefaultChartPosition(sheet, rng, reqWidth, height, id, allowWidthFlex, requestedPos);
            const width = autoPos.width || reqWidth;

            const chartEntry = normalizeChartEntry({
                chart_id: id,
                type: opt.type || opt.chartType,
                title: opt.title || `${sheet.name} Chart`,
                sourceRange: rng,
                labelColumn: resolvedLabelCol,
                valueColumns: resolvedValueCols || defaultValCols,
                left: autoPos.left,
                top: autoPos.top,
                width,
                height,
                isPivotChart: Boolean(opt.isPivotChart),
                pivotConfig: opt.pivotConfig
            });

            if (!Array.isArray(sheet.chart)) sheet.chart = [];
            const existingIdx = sheet.chart.findIndex(c => c && c.chart_id === id);
            if (existingIdx >= 0) sheet.chart[existingIdx] = chartEntry;
            else sheet.chart.push(chartEntry);

            const createGen = syncGeneration;
            const mountAndRender = (isAsync = false) => {
                if (isAsync && !isChartStillLive(sheet, id, createGen)) {
                    return null;
                }
                const isCurrent = String(sheet.id) === String(root.odinsheet.activeSheetId);
                const host = chartHost(id, chartEntry);
                const dataset = extractDataset(sheet, chartEntry.sourceRange, chartEntry.labelColumn, chartEntry.valueColumns);
                const chartInstance = renderChart(host, chartEntry.type, chartEntry.title, dataset, id);
                host.style.display = isCurrent ? 'block' : 'none';

                const sm = getSnapshotManager();
                if (sm) sm.markDirty();
                getDebouncedAutoSave()();
                return {
                    chart_id: id,
                    chartId: id,
                    id,
                    type: chartEntry.type,
                    chartType: chartEntry.type,
                    title: chartEntry.title,
                    chartInstance
                };
            };

            let resultPromise;
            let syncRes = null;
            if (root.echarts && typeof root.echarts.init === 'function') {
                syncRes = mountAndRender(false);
                resultPromise = Promise.resolve(syncRes);
            } else {
                resultPromise = trackTask(ensureECharts().then(() => mountAndRender(true)));
            }
            Object.assign(resultPromise, {
                chart_id: id,
                chartId: id,
                id,
                type: chartEntry.type,
                chartType: chartEntry.type,
                title: chartEntry.title,
                chartInstance: syncRes ? syncRes.chartInstance : null
            });
            return resultPromise;
        }

        function recordRecentlyClosed(sheetObj, entry) {
            if (!entry) return;
            try {
                recentlyClosedCharts.unshift({
                    sheetId: sheetObj ? (sheetObj.id || sheetObj.name || '') : '',
                    sheetName: sheetObj ? (sheetObj.name || '') : '',
                    entry: deepClone(entry),
                    closedAt: Date.now()
                });
                if (recentlyClosedCharts.length > 10) recentlyClosedCharts.pop();
            } catch (_) {}
        }

        function getRecentlyClosed() {
            return recentlyClosedCharts.slice();
        }

        function restoreLastClosed(targetSheetSpec) {
            if (recentlyClosedCharts.length === 0) return null;
            const rec = recentlyClosedCharts.shift();
            const targetSheet = (targetSheetSpec !== undefined && targetSheetSpec !== null && targetSheetSpec !== '' && root.odinsheet)
                ? root.odinsheet.resolveSheet(targetSheetSpec)
                : (root.odinsheet ? root.odinsheet.getActiveSheet() : null);
            if (!targetSheet) return null;
            root.odinsheet?.takeSnapshot?.();
            if (!Array.isArray(targetSheet.chart)) targetSheet.chart = [];

            const entry = normalizeChartEntry(deepClone(rec.entry));
            const existingIdx = targetSheet.chart.findIndex(c => c && c.chart_id === entry.chart_id);
            if (existingIdx >= 0) targetSheet.chart[existingIdx] = entry;
            else targetSheet.chart.push(entry);

            restoreEntryOnSheet(targetSheet, entry, String(targetSheet.id) === String(root.odinsheet?.activeSheetId));
            const sm = getSnapshotManager();
            if (sm) sm.markDirty();
            getDebouncedAutoSave()();
            return entry;
        }

        function syncGeometry() {
            if (!root.odinsheet) return;
            root.odinsheet.getSheets().forEach(sheet => {
                if (!Array.isArray(sheet.chart)) return;
                sheet.chart.forEach(entry => {
                    if (!entry || !entry.chart_id) return;
                    const host = document.getElementById(`${entry.chart_id}_c`);
                    if (host) {
                        entry.width = parseFloat(host.style.width) || entry.width || 520;
                        entry.height = parseFloat(host.style.height) || entry.height || 320;
                        entry.left = parseFloat(host.style.left) || entry.left || 40;
                        entry.top = parseFloat(host.style.top) || entry.top || 30;
                    }
                });
            });
        }

        function update(id, changes = {}) {
            const found = find(id);
            if (!found) throw new OperationValidationError(`Chart not found: ${id}`, { id, chartId: id }, 'errChartNotFound');
            root.odinsheet?.takeSnapshot?.();
            const sheet = found.sheet;
            const entry = found.entry;
            const realId = entry.chart_id;

            if (changes.title !== undefined) entry.title = changes.title;
            if (changes.type || changes.chartType) {
                const nextType = changes.type || changes.chartType;
                if (supportedTypes.has(nextType)) {
                    entry.type = nextType;
                    entry.chartType = nextType;
                }
            }
            if (changes.sourceRange || changes.range) {
                entry.sourceRange = normalizeRange(changes.sourceRange || changes.range, sheet);
            }
            if (changes.labelColumn !== undefined) {
                entry.labelColumn = resolveColSpecAgainstSheet(changes.labelColumn, sheet, entry.sourceRange, 0);
            }
            if (changes.valueColumns !== undefined && Array.isArray(changes.valueColumns)) {
                entry.valueColumns = changes.valueColumns.map(v => resolveColSpecAgainstSheet(v, sheet, entry.sourceRange, 0));
            }
            if (changes.width !== undefined) entry.width = Math.max(240, Number(changes.width) || 520);
            if (changes.height !== undefined) entry.height = Math.max(180, Number(changes.height) || 320);
            if (changes.left !== undefined) entry.left = Math.max(0, Number(changes.left) || 0);
            if (changes.top !== undefined) entry.top = Math.max(0, Number(changes.top) || 0);

            normalizeChartEntry(entry);

            const isCurrent = String(sheet.id) === String(root.odinsheet?.activeSheetId);
            let host = document.getElementById(`${realId}_c`);
            if (host) {
                host.style.width = `${entry.width}px`;
                host.style.height = `${entry.height}px`;
                host.style.left = `${entry.left}px`;
                host.style.top = `${entry.top}px`;
            } else {
                host = chartHost(realId, entry);
            }
            host.style.display = isCurrent ? 'block' : 'none';

            const updateGen = syncGeneration;
            const dataset = extractDataset(sheet, entry.sourceRange, entry.labelColumn, entry.valueColumns);
            let inst = null;
            if (root.echarts && typeof root.echarts.init === 'function') {
                inst = renderChart(host, entry.type, entry.title, dataset, realId);
                if (inst) inst.resize();
            } else {
                trackTask(ensureECharts().then(() => {
                    if (!isChartStillLive(sheet, realId, updateGen)) return;
                    const ds = extractDataset(sheet, entry.sourceRange, entry.labelColumn, entry.valueColumns);
                    const loadedInst = renderChart(host, entry.type, entry.title, ds, realId);
                    if (loadedInst) loadedInst.resize();
                }));
            }

            const sm = getSnapshotManager();
            if (sm) sm.markDirty();
            getDebouncedAutoSave()();
            return { chart_id: realId, chartInstance: inst };
        }

        function updateRange(id, rangeSpec) {
            return update(id, { sourceRange: rangeSpec });
        }

        function refreshData(id) {
            if (!id) {
                const activeCharts = list();
                return activeCharts.map(c => update(c.chart_id, {}));
            }
            return update(id, {});
        }

        // 静默刷新活动工作表上的已挂载图表（不写撤销快照、不重复标脏/触发保存，专供单元格编辑实时联动）
        function refreshDataSilent(id) {
            if (!root.odinsheet) return [];
            const activeSheet = root.odinsheet.getActiveSheet?.();
            if (!activeSheet || !Array.isArray(activeSheet.chart) || activeSheet.chart.length === 0) {
                return [];
            }
            const targets = id
                ? activeSheet.chart.filter(c => c && c.chart_id === resolveChartId(id))
                : activeSheet.chart.filter(Boolean);
            if (targets.length === 0) return [];

            const results = [];
            const refreshGen = syncGeneration;
            const hasECharts = Boolean(root.echarts && typeof root.echarts.init === 'function');

            targets.forEach(entry => {
                if (!entry || !entry.chart_id) return;
                const host = document.getElementById(`${entry.chart_id}_c`);
                if (!host) return;
                if (hasECharts) {
                    const dataset = extractDataset(activeSheet, entry.sourceRange, entry.labelColumn, entry.valueColumns);
                    const sig = buildRenderSignature(entry.type, entry.title, dataset);
                    const dom = host.querySelector('.odin-chart-content') || host;
                    const existingInst = root.echarts.getInstanceByDom?.(dom);
                    if (sig && existingInst && lastRenderSignatures.get(entry.chart_id) === sig) {
                        return;
                    }
                    const inst = renderChart(host, entry.type, entry.title, dataset, entry.chart_id);
                    results.push({ chart_id: entry.chart_id, chartInstance: inst });
                } else {
                    trackTask(ensureECharts().then(() => {
                        if (!isChartStillLive(activeSheet, entry.chart_id, refreshGen)) return;
                        const liveHost = document.getElementById(`${entry.chart_id}_c`);
                        if (!liveHost) return;
                        const ds = extractDataset(activeSheet, entry.sourceRange, entry.labelColumn, entry.valueColumns);
                        const sig = buildRenderSignature(entry.type, entry.title, ds);
                        const dom = liveHost.querySelector('.odin-chart-content') || liveHost;
                        const existingInst = root.echarts?.getInstanceByDom?.(dom);
                        if (sig && existingInst && lastRenderSignatures.get(entry.chart_id) === sig) {
                            return;
                        }
                        renderChart(liveHost, entry.type, entry.title, ds, entry.chart_id);
                    }).catch(() => {}));
                }
            });
            return results;
        }

        function scheduleRefresh(delayMs = 100) {
            if (!root.odinsheet) return;
            const activeSheet = root.odinsheet.getActiveSheet?.();
            if (!activeSheet || !Array.isArray(activeSheet.chart) || activeSheet.chart.length === 0) {
                return;
            }
            cancelScheduledRefresh();
            const gen = syncGeneration;
            refreshTimer = setTimeout(() => {
                refreshTimer = null;
                if (gen !== syncGeneration) return;
                try { refreshDataSilent(); } catch (_) {}
            }, Math.max(0, Number(delayMs) || 0));
        }

        function list(sheetSpec) {
            const sheet = sheetSpec ? root.odinsheet?.resolveSheet(sheetSpec) : root.odinsheet?.getActiveSheet();
            return sheet && Array.isArray(sheet.chart) ? sheet.chart.slice() : [];
        }

        function createFromSelection(options = {}) {
            const sel = root.odinsheet?.getRange?.()?.[0] || null;
            return create({ ...options, range: options.range || sel });
        }

        function remove(id) {
            const targetId = resolveChartId(id);
            if (!targetId) return;
            root.odinsheet?.takeSnapshot?.();
            const found = find(targetId);
            if (found) {
                syncGeometry();
                recordRecentlyClosed(found.sheet, found.entry);
            }
            removeChartHost(targetId);
            if (!root.odinsheet) return;
            root.odinsheet.getSheets().forEach(sheet => {
                if (Array.isArray(sheet.chart)) {
                    sheet.chart = sheet.chart.filter(c => c && c.chart_id !== targetId);
                }
            });
            const sm = getSnapshotManager();
            if (sm) sm.markDirty();
            getDebouncedAutoSave()();
        }

        function restoreEntryOnSheet(sheet, entry, isVisible = true) {
            if (!entry || !entry.chart_id) return null;
            normalizeChartEntry(entry);
            const host = chartHost(entry.chart_id, entry);
            host.style.display = isVisible ? 'block' : 'none';
            if (root.echarts && typeof root.echarts.init === 'function') {
                const dataset = extractDataset(sheet, entry.sourceRange, entry.labelColumn, entry.valueColumns);
                return renderChart(host, entry.type, entry.title, dataset, entry.chart_id);
            }
            const restoreGen = syncGeneration;
            ensureECharts().then(() => {
                if (!isChartStillLive(sheet, entry.chart_id, restoreGen)) return;
                const dataset = extractDataset(sheet, entry.sourceRange, entry.labelColumn, entry.valueColumns);
                renderChart(host, entry.type, entry.title, dataset, entry.chart_id);
            }).catch(() => {});
            return null;
        }

        function restore(sheet) {
            if (!sheet || !Array.isArray(sheet.chart)) return;
            const isCurrent = !root.odinsheet || String(sheet.id) === String(root.odinsheet.activeSheetId);
            sheet.chart.forEach(entry => {
                restoreEntryOnSheet(sheet, entry, isCurrent);
            });
        }

        function syncWithWorkbook(odinInst) {
            const inst = odinInst || root.odinsheet;
            clearAllDomHosts();
            if (!inst) return;
            const syncGen = syncGeneration;
            const activeSheet = inst.getActiveSheet();
            if (activeSheet && Array.isArray(activeSheet.chart) && activeSheet.chart.length > 0) {
                if (root.echarts && typeof root.echarts.init === 'function') {
                    restore(activeSheet);
                } else {
                    trackTask(ensureECharts().then(() => {
                        if (syncGen !== syncGeneration) return;
                        if (inst.getActiveSheet() !== activeSheet) return;
                        restore(activeSheet);
                    }).catch(() => {}));
                }
            }
        }

        function clearBySheet(sheetRef) {
            const sheet = root.odinsheet ? root.odinsheet.resolveSheet(sheetRef) : null;
            if (!sheet || !Array.isArray(sheet.chart) || sheet.chart.length === 0) return;
            root.odinsheet?.takeSnapshot?.();
            syncGeometry();
            sheet.chart.forEach(entry => {
                if (!entry || !entry.chart_id) return;
                recordRecentlyClosed(sheet, entry);
                removeChartHost(entry.chart_id);
            });
            sheet.chart = [];
            const sm = getSnapshotManager();
            if (sm) sm.markDirty();
            getDebouncedAutoSave()();
        }

        return {
            ensureECharts,
            waitPending,
            resolveColumnIndices,
            extractDataset,
            create,
            createFromSelection,
            update,
            updateRange,
            refreshData,
            refreshDataSilent,
            scheduleRefresh,
            cancelScheduledRefresh,
            remove,
            restore,
            syncWithWorkbook,
            clearAllDomHosts,
            clearBySheet,
            find,
            list,
            syncGeometry,
            recordRecentlyClosed,
            getRecentlyClosed,
            restoreLastClosed,
            updateSheetsChartVisibility
        };
    })();

    root.OSA.charts = {
        ChartService
    };
    root.ChartService = ChartService;

})(typeof window !== 'undefined' ? window : globalThis);
