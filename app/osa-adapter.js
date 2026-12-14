/**
 * OSA Adapter Layer: OdinSheet Bridge & Excel I/O Services
 * 职责：
 * 1. 挂载与水合 OdinSheet 实例 (createOdinSheetInstance)
 * 2. 多格式无损导入导出适配器 (ExcelJS / SheetJS(.xls/.numbers/.ods/.xlsb) / CSV / TSV / TXT / HTML-XLS / JSON)
 * 3. 对话与操作历史导出适配器 (exportChatHistory, copyRawText)
 * (C) OdinCode - OdinSheet Agent (OSA)
 */

(function (root) {
    'use strict';

    if (!root.OSA) {
        throw new Error('[OSA.adapter] OSA core must be loaded before osa-adapter.js');
    }

    const {
        t,
        DEFAULT_ROW_COUNT,
        DEFAULT_COL_COUNT,
        downloadBlob,
        formatCellDisplayValue,
        getPlainCellText,
        parseNumericScalar,
        parseA1String,
        materializeSheetMatrix,
        CanonicalWorkbookState
    } = root.OSA.core;

    function ensureExcelJS() {
        if (typeof root.ExcelJS !== 'undefined') return Promise.resolve(root.ExcelJS);
        const loadScript = root.OSA?.core?.loadVendorScript;
        if (!loadScript) return Promise.reject(new Error('Vendor script loader not available'));
        return loadScript('vendor/exceljs.min.js').then(() => root.ExcelJS || (typeof window !== 'undefined' ? window.ExcelJS : undefined));
    }

    function ensureSheetJS() {
        const existing = root.XLSX || (typeof window !== 'undefined' ? window.XLSX : undefined);
        if (existing && typeof existing.read === 'function') return Promise.resolve(existing);
        const loadScript = root.OSA?.core?.loadVendorScript;
        if (!loadScript) return Promise.reject(new Error('Vendor script loader not available'));
        return loadScript('vendor/xlsx.full.min.js').then(() => {
            const loaded = root.XLSX || (typeof window !== 'undefined' ? window.XLSX : undefined);
            if (!loaded || typeof loaded.read !== 'function') {
                throw new Error('SheetJS failed to initialize');
            }
            return loaded;
        });
    }

    const SUPPORTED_SPREADSHEET_EXTENSIONS = new Set([
        'xlsx', 'xlsm', 'xlsb', 'xls', 'numbers', 'ods', 'csv', 'tsv', 'txt', 'json'
    ]);

    function isSpreadsheetFileName(name) {
        const ext = (String(name || '').split('.').pop() || '').toLowerCase();
        return Boolean(ext && SUPPORTED_SPREADSHEET_EXTENSIONS.has(ext));
    }

    function isSheetJSDateFormat(fmt) {
        if (!fmt || typeof fmt !== 'string') return false;
        const cleaned = fmt.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
        return /(?:^|[^a-zA-Z])(yyyy|yy|mm|dd|hh)(?:$|[^a-zA-Z])/i.test(cleaned);
    }

    function parseWorkbookWithSheetJS(XLSX, arrayBuffer, fallbackSheetName = 'Sheet1') {
        const data = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
        const wb = XLSX.read(data, {
            type: 'array',
            cellFormula: true,
            cellNF: true,
            cellDates: false,
            cellText: true
        });

        const sheetNames = Array.isArray(wb?.SheetNames) ? wb.SheetNames : [];
        const parsedSheets = [];

        sheetNames.forEach((sheetName, idx) => {
            if (!sheetName || sheetName === '__OSA_SNAPSHOT__') return;
            const ws = wb.Sheets?.[sheetName];
            if (!ws) return;

            let maxR = 0;
            let maxC = 0;
            if (ws['!ref'] && typeof XLSX.utils?.decode_range === 'function') {
                try {
                    const refRange = XLSX.utils.decode_range(ws['!ref']);
                    if (refRange?.e) {
                        maxR = Math.max(maxR, refRange.e.r || 0);
                        maxC = Math.max(maxC, refRange.e.c || 0);
                    }
                } catch (_) {}
            }

            const celldata = [];
            const keys = Object.keys(ws);
            for (let i = 0; i < keys.length; i++) {
                const addr = keys[i];
                if (!addr || addr[0] === '!') continue;
                const cell = ws[addr];
                if (!cell || typeof cell !== 'object') continue;

                const decoded = typeof XLSX.utils?.decode_cell === 'function'
                    ? XLSX.utils.decode_cell(addr)
                    : null;
                if (!decoded || decoded.r < 0 || decoded.c < 0) continue;

                const r = decoded.r;
                const c = decoded.c;
                if (r > maxR) maxR = r;
                if (c > maxC) maxC = c;

                const hasFormula = typeof cell.f === 'string' && cell.f.trim().length > 0;
                if (cell.v === undefined && cell.w === undefined && !hasFormula) continue;

                let val = cell.v;
                let ct = null;
                let m = '';

                if (cell.t === 'd' && val instanceof Date) {
                    val = (val.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
                    ct = { fa: (cell.z && cell.z !== 'General') ? String(cell.z) : 'yyyy-MM-dd', t: 'd' };
                    m = formatCellDisplayValue(val, ct);
                } else if (cell.t === 'n') {
                    const zStr = (cell.z && String(cell.z).toLowerCase() !== 'general') ? String(cell.z) : '';
                    if (zStr) {
                        ct = { fa: zStr, t: isSheetJSDateFormat(zStr) ? 'd' : 'n' };
                        m = (typeof cell.w === 'string' && cell.w.length > 0)
                            ? cell.w
                            : formatCellDisplayValue(val, ct);
                    } else {
                        ct = { fa: 'General', t: 'n' };
                        m = (typeof cell.w === 'string' && cell.w.length > 0) ? cell.w : String(val ?? '');
                    }
                } else if (cell.t === 'b') {
                    val = Boolean(val);
                    m = val ? 'TRUE' : 'FALSE';
                } else if (cell.t === 'e') {
                    val = (typeof cell.w === 'string' && cell.w) ? cell.w : String(val ?? '#VALUE!');
                    m = val;
                } else {
                    val = val !== undefined && val !== null ? String(val) : (cell.w || '');
                    m = (typeof cell.w === 'string' && cell.w.length > 0) ? cell.w : val;
                }

                const cellObj = { v: val, m };
                if (ct) cellObj.ct = ct;
                if (hasFormula) {
                    cellObj.f = '=' + cell.f.trim().replace(/^=/, '');
                }
                if (cell.l && typeof cell.l.Target === 'string' && cell.l.Target.trim()) {
                    cellObj.link = cell.l.Target.trim();
                }
                if (Array.isArray(cell.c) && cell.c.length > 0) {
                    const noteText = cell.c.map(item => (item && typeof item.t === 'string') ? item.t.trim() : '').filter(Boolean).join('\n');
                    if (noteText) {
                        cellObj.ps = { value: noteText, isShow: false };
                    }
                }

                celldata.push({ r, c, v: cellObj });
            }

            const merges = {};
            if (Array.isArray(ws['!merges'])) {
                ws['!merges'].forEach(mr => {
                    if (!mr || !mr.s || !mr.e) return;
                    const r0 = Math.min(mr.s.r, mr.e.r);
                    const c0 = Math.min(mr.s.c, mr.e.c);
                    const r1 = Math.max(mr.s.r, mr.e.r);
                    const c1 = Math.max(mr.s.c, mr.e.c);
                    merges[`${r0}_${c0}`] = {
                        r: r0,
                        c: c0,
                        rs: r1 - r0 + 1,
                        cs: c1 - c0 + 1
                    };
                });
            }

            const columnlen = {};
            if (Array.isArray(ws['!cols'])) {
                ws['!cols'].forEach((col, cIdx) => {
                    if (!col) return;
                    if (typeof col.wpx === 'number' && col.wpx > 0) {
                        columnlen[cIdx] = Math.max(20, Math.round(col.wpx));
                    } else if (typeof col.wch === 'number' && col.wch > 0) {
                        columnlen[cIdx] = Math.max(20, Math.round(col.wch * 7.5));
                    }
                });
            }

            const rowlen = {};
            if (Array.isArray(ws['!rows'])) {
                ws['!rows'].forEach((row, rIdx) => {
                    if (!row) return;
                    if (typeof row.hpx === 'number' && row.hpx > 0) {
                        rowlen[rIdx] = Math.max(16, Math.round(row.hpx));
                    } else if (typeof row.hpt === 'number' && row.hpt > 0) {
                        rowlen[rIdx] = Math.max(16, Math.round(row.hpt / 0.75));
                    }
                });
            }

            const sheetMeta = wb.Workbook?.Sheets?.[idx];
            const isHidden = sheetMeta && sheetMeta.Hidden ? 1 : 0;

            parsedSheets.push({
                name: sheetName || fallbackSheetName || `Sheet${parsedSheets.length + 1}`,
                status: parsedSheets.length === 0 ? 1 : 0,
                order: parsedSheets.length,
                hide: isHidden,
                row: Math.max(DEFAULT_ROW_COUNT, maxR + 10),
                column: Math.max(DEFAULT_COL_COUNT, maxC + 5),
                celldata,
                config: { merge: merges, columnlen, rowlen }
            });
        });

        return parsedSheets;
    }

    // =========================================================================
    // 1. OdinSheet 实例工厂与生命周期水合
    // =========================================================================
    function createOdinSheetInstance(data, title = root.AppState?.workbookTitle || "Spreadsheet") {
        const AppState = root.OSA?.state?.AppState || root.AppState;
        const SnapshotManager = root.OSA?.state?.SnapshotManager || root.SnapshotManager;
        const debouncedAutoSave = root.OSA?.state?.debouncedAutoSave || (() => {});
        const getCurrentLanguage = root.OSA?.core?.getCurrentLanguage || (() => 'zh');

        AppState.workbookTitle = title;
        const cleanData = CanonicalWorkbookState.hydrateForCreate(data);

        const targetContainer = document.getElementById('odinsheet') ||
            document.getElementById('odinsheet-container');

        const markDirtyAndSave = () => {
            if (SnapshotManager) SnapshotManager.markDirty();
            debouncedAutoSave();
        };

        const onSheetDataChanged = () => {
            markDirtyAndSave();
            try { root.OSA?.charts?.ChartService?.scheduleRefresh?.(); } catch (_) {}
        };

        return root.OdinSheet.create({
            container: targetContainer,
            lang: getCurrentLanguage(),
            title: title,
            data: cleanData,
            hook: {
                workbookCreateAfter: () => {
                    try { root.OSA?.charts?.ChartService?.syncWithWorkbook?.(root.odinsheet); } catch (_) {}
                },
                sheetActivate: (id) => {
                    try { root.OSA?.charts?.ChartService?.updateSheetsChartVisibility?.(id); } catch (_) {}
                },
                cellUpdated: onSheetDataChanged,
                updated: onSheetDataChanged,
                sheetCreateAfter: markDirtyAndSave,
                sheetDeleteAfter: () => {
                    try { root.OSA?.charts?.ChartService?.updateSheetsChartVisibility?.(root.odinsheet?.activeSheetId); } catch (_) {}
                    markDirtyAndSave();
                },
                sheetEditNameAfter: markDirtyAndSave
            }
        });
    }

    // =========================================================================
    // 2. 原生多源多格式全功能导入引擎
    // =========================================================================
    function parseDelimitedText(text, defaultDelimiter = ',') {
        if (text.charCodeAt(0) === 0xFEFF) {
            text = text.slice(1);
        }
        const firstLine = text.split(/\r?\n/)[0] || '';
        const commaCount = (firstLine.match(/,/g) || []).length;
        const tabCount = (firstLine.match(/\t/g) || []).length;
        const delimiter = (tabCount > commaCount || defaultDelimiter === '\t') ? '\t' : ',';

        const rows = [];
        let curRow = [];
        let curVal = '';
        let inQuotes = false;

        for (let i = 0; i < text.length; i++) {
            const c = text[i];
            const next = text[i + 1];

            if (inQuotes) {
                if (c === '"') {
                    if (next === '"') {
                        curVal += '"';
                        i++;
                    } else {
                        inQuotes = false;
                    }
                } else {
                    curVal += c;
                }
            } else if (c === '"') {
                inQuotes = true;
            } else if (c === delimiter) {
                curRow.push(curVal);
                curVal = '';
            } else if (c === '\r' && next === '\n') {
                curRow.push(curVal);
                curVal = '';
                rows.push(curRow);
                curRow = [];
                i++;
            } else if (c === '\n' || c === '\r') {
                curRow.push(curVal);
                curVal = '';
                rows.push(curRow);
                curRow = [];
            } else {
                curVal += c;
            }
        }
        if (curVal.length > 0 || curRow.length > 0) {
            curRow.push(curVal);
            rows.push(curRow);
        }
        return rows;
    }

    function createSheetFromMatrix(matrix, sheetName) {
        let maxCols = 0;
        matrix.forEach(r => { if (r.length > maxCols) maxCols = r.length; });
        const rowCount = Math.max(DEFAULT_ROW_COUNT, matrix.length + 10);
        const colCount = Math.max(DEFAULT_COL_COUNT, maxCols + 5);
        const celldata = [];

        for (let r = 0; r < matrix.length; r++) {
            const row = matrix[r];
            if (!Array.isArray(row)) continue;
            for (let c = 0; c < row.length; c++) {
                const raw = row[c];
                if (raw === undefined || raw === null || raw === '') continue;

                const s = String(raw);
                const trimmed = s.trim();
                let v = raw;
                let m = s;
                let ct = { fa: 'General', t: 'g' };
                let formula = null;

                if (s.startsWith('=')) {
                    formula = s;
                    v = null;
                    m = '';
                } else {
                    const parsedNum = parseNumericScalar(s);
                    if (parsedNum !== null) {
                        v = parsedNum;
                        ct = { fa: 'General', t: 'n' };
                        m = formatCellDisplayValue(v, ct);
                    } else if (/^[¥$€£]-?[0-9,]+(\.\d+)?$/.test(trimmed)) {
                        const sym = trimmed[0];
                        const num = Number(trimmed.slice(1).replace(/,/g, ''));
                        if (!isNaN(num)) {
                            v = num;
                            ct = { fa: `${sym}#,##0.00`, t: 'n' };
                            m = formatCellDisplayValue(v, ct);
                        }
                    } else if (/^-?[0-9.]+%$/.test(trimmed)) {
                        const num = Number(trimmed.slice(0, -1)) / 100;
                        if (!isNaN(num)) {
                            v = num;
                            ct = { fa: '0.00%', t: 'n' };
                            m = formatCellDisplayValue(v, ct);
                        }
                    }
                }

                const cellObj = { v, m, ct };
                if (formula) cellObj.f = formula;
                celldata.push({ r, c, v: cellObj });
            }
        }

        return {
            name: sheetName || 'Sheet1',
            status: 1,
            order: 0,
            row: rowCount,
            column: colCount,
            celldata,
            config: {}
        };
    }

    function applyImportedWorkbook(sheets, title) {
        const SnapshotManager = root.OSA?.state?.SnapshotManager || root.SnapshotManager;
        const updateUndoRedoButtons = root.OSA?.state?.updateUndoRedoButtons || (() => {});
        const requestAutoSaveSafely = root.OSA?.state?.requestAutoSaveSafely || (() => {});

        // 导入前将当前工作簿压入撤销栈，误拖或误导入文件时可一键撤回恢复原表
        const prevSnapshot = typeof SnapshotManager?.capture === 'function' ? SnapshotManager.capture() : null;
        if (prevSnapshot && typeof SnapshotManager?.push === 'function') {
            SnapshotManager.push(prevSnapshot, { isImport: true });
        }

        SnapshotManager.recreate(sheets, title);
        updateUndoRedoButtons();
        SnapshotManager.markDirty();
        requestAutoSaveSafely();
    }

    async function importViaSheetJS(arrayBuffer, cleanFileName, ext) {
        let XLSX;
        try {
            XLSX = await ensureSheetJS();
        } catch (e) {
            alert(t('importSheetJSUnavailable') || 'SheetJS parser is not loaded yet.');
            return false;
        }

        try {
            const parsedSheets = parseWorkbookWithSheetJS(XLSX, arrayBuffer, cleanFileName);
            if (!parsedSheets || parsedSheets.length === 0) {
                alert(ext === 'numbers' ? (t('importNumbersHint') || t('importFail')) : t('importFail'));
                return false;
            }
            applyImportedWorkbook(parsedSheets, cleanFileName);
            return true;
        } catch (err) {
            console.error('[FileImport][SheetJS] Parse failed:', err);
            if (ext === 'numbers') {
                alert(t('importNumbersHint'));
            } else {
                alert((t('importFail') || 'Import failed') + ': ' + (err.message || t('unsupportedFormat')));
            }
            return false;
        }
    }

    async function importFile(file) {
        if (!file) return;
        const cleanFileName = file.name.replace(/\.[^/.]+$/, "");
        const ext = (file.name.split('.').pop() || '').toLowerCase();

        try {
            if (ext === 'json') {
                const json = JSON.parse(await file.text());
                let sheets = [];
                let title = cleanFileName;
                if (Array.isArray(json)) sheets = json;
                else if (Array.isArray(json?.sheets)) {
                    sheets = json.sheets;
                    if (json.title) title = json.title;
                } else if (Array.isArray(json?.data)) {
                    sheets = json.data;
                }
                if (sheets.length > 0) {
                    applyImportedWorkbook(sheets, title);
                    return;
                }
            }

            if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
                let text = '';
                const buf = await file.arrayBuffer();
                try {
                    text = new TextDecoder('utf-8', { fatal: true }).decode(buf);
                } catch (_) {
                    try {
                        text = new TextDecoder('gb18030').decode(buf);
                    } catch (__) {
                        text = await file.text();
                    }
                }
                const matrix = parseDelimitedText(text, ext === 'tsv' ? '\t' : ',');
                if (matrix && matrix.length > 0) {
                    applyImportedWorkbook([createSheetFromMatrix(matrix, cleanFileName)], cleanFileName);
                    return;
                }
            }

            if (ext === 'numbers' || ext === 'ods' || ext === 'xlsb') {
                const arrayBuffer = await file.arrayBuffer();
                await importViaSheetJS(arrayBuffer, cleanFileName, ext);
                return;
            }

            if (ext === 'xlsx' || ext === 'xlsm' || ext === 'xls' || !ext) {
                const arrayBuffer = await file.arrayBuffer();

                // 兼容伪装为 .xls 的 HTML Table 导出文件（常见于 ERP / 财务后台导出）
                if (ext === 'xls') {
                    const previewText = new TextDecoder('utf-8').decode(arrayBuffer.slice(0, 500)).trim();
                    if (previewText.startsWith('<html') || previewText.startsWith('<table') || previewText.startsWith('<?xml')) {
                        const doc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(arrayBuffer), 'text/html');
                        const trs = doc.querySelectorAll('tr');
                        if (trs.length > 0) {
                            const matrix = Array.from(trs, tr => Array.from(tr.querySelectorAll('td, th'), td => td.innerText.trim()));
                            applyImportedWorkbook([createSheetFromMatrix(matrix, cleanFileName)], cleanFileName);
                            return;
                        }
                    }
                }

                // 老版二进制 .xls (OLE2 魔数 D0 CF 11 E0 或 BIFF5) 交由懒加载 SheetJS 解析
                const headBytes = new Uint8Array(arrayBuffer.slice(0, 8));
                const isOle2Binary = headBytes.length >= 4 && headBytes[0] === 0xD0 && headBytes[1] === 0xCF && headBytes[2] === 0x11 && headBytes[3] === 0xE0;
                const isZipArchive = headBytes.length >= 4 && headBytes[0] === 0x50 && headBytes[1] === 0x4B && headBytes[2] === 0x03 && headBytes[3] === 0x04;
                if (isOle2Binary || (ext === 'xls' && !isZipArchive)) {
                    await importViaSheetJS(arrayBuffer, cleanFileName, ext || 'xls');
                    return;
                }

                if (typeof ExcelJS === 'undefined') {
                    try {
                        await ensureExcelJS();
                    } catch (e) {
                        await importViaSheetJS(arrayBuffer, cleanFileName, ext || 'xlsx');
                        return;
                    }
                }

                const wb = new ExcelJS.Workbook();
                try {
                    await wb.xlsx.load(arrayBuffer);
                } catch (excelJsErr) {
                    console.warn('[FileImport][ExcelJS] Load failed, falling back to SheetJS:', excelJsErr);
                    await importViaSheetJS(arrayBuffer, cleanFileName, ext || 'xlsx');
                    return;
                }

                // 优先恢复无损内嵌快照（校验工作表可见内容摘要，防止静默覆盖在外部 Excel/WPS 中的修改）
                const snapSheet = wb.getWorksheet('__OSA_SNAPSHOT__');
                if (snapSheet) {
                    const jsonChunks = [];
                    let rowIdx = 1;
                    while (true) {
                        const val = snapSheet.getCell(rowIdx, 1).value;
                        if (val === null || val === undefined || val === '') break;
                        jsonChunks.push(typeof val === 'object' && val.text ? val.text : String(val));
                        rowIdx++;
                    }
                    if (jsonChunks.length > 0) {
                        try {
                            const embeddedMeta = JSON.parse(jsonChunks.join(''));
                            if (embeddedMeta && Array.isArray(embeddedMeta.sheets) && embeddedMeta.sheets.length > 0) {
                                const liveDigest = computeExcelWorkbookDigest(wb);
                                const expectedDigest = typeof embeddedMeta.contentDigest === 'string' && embeddedMeta.contentDigest
                                    ? embeddedMeta.contentDigest
                                    : computeSnapshotContentDigest(embeddedMeta.sheets);
                                if (liveDigest === expectedDigest) {
                                    applyImportedWorkbook(embeddedMeta.sheets, cleanFileName || embeddedMeta.title);
                                    return;
                                }
                                console.info('[FileImport] External edits detected in .xlsx; importing live worksheets instead of stale __OSA_SNAPSHOT__.');
                            }
                        } catch (_) {}
                    }
                }

                const parsedSheets = [];
                wb.eachSheet((worksheet) => {
                    if (worksheet.name === '__OSA_SNAPSHOT__') return;
                    const rowCount = Math.max(DEFAULT_ROW_COUNT, worksheet.rowCount || DEFAULT_ROW_COUNT);
                    const colCount = Math.max(DEFAULT_COL_COUNT, worksheet.columnCount || DEFAULT_COL_COUNT);
                    const celldata = [];

                    const columnlen = {};
                    if (worksheet.columns) {
                        worksheet.columns.forEach((col, idx) => {
                            if (col && col.width && col.width > 0) {
                                columnlen[idx] = Math.max(20, Math.round(col.width * 7.5));
                            }
                        });
                    }

                    const rowlen = {};
                    const hiddenRows = [];
                    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
                        const r = rowNumber - 1;
                        if (row && row.hidden) {
                            hiddenRows.push(r);
                        }
                        if (row && row.height && row.height > 0) {
                            rowlen[r] = Math.max(16, Math.round(row.height / 0.75));
                        }
                        row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
                            const c = colNumber - 1;
                            let val = cell.value;
                            let formula = null;
                            let ct = null;
                            let link = null;

                            if (isDateLike(val)) {
                                const serial = (val.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
                                val = serial;
                                ct = { fa: 'yyyy-MM-dd', t: 'd' };
                            } else if (typeof val === 'object' && val !== null) {
                                if (val.hyperlink) {
                                    link = String(val.hyperlink);
                                }
                                if (val.formula || val.sharedFormula) {
                                    const resolvedFormula = (typeof cell.formula === 'string' && cell.formula.trim())
                                        ? cell.formula
                                        : (typeof val.formula === 'string' && val.formula.trim() ? val.formula : null);
                                    if (resolvedFormula) {
                                        formula = '=' + String(resolvedFormula).replace(/^=/, '');
                                    }
                                    val = val.result !== undefined ? val.result : null;
                                    if (val && typeof val === 'object' && val.error !== undefined) {
                                        val = val.error;
                                    }
                                } else if (val.error !== undefined) {
                                    val = val.error;
                                } else if (Array.isArray(val.richText)) {
                                    val = val.richText.map(seg => seg.text).join('');
                                } else if (val.text !== undefined) {
                                    val = (typeof val.text === 'object' && val.text !== null && Array.isArray(val.text.richText))
                                        ? val.text.richText.map(seg => seg.text).join('')
                                        : val.text;
                                } else if (link) {
                                    val = link;
                                }
                            }

                            const cellObj = {
                                v: val,
                                m: ct ? formatCellDisplayValue(val, ct) : String(val ?? '')
                            };
                            if (ct) cellObj.ct = ct;
                            if (formula) cellObj.f = formula;
                            if (link) cellObj.link = link;

                            if (cell.fill && cell.fill.type === 'pattern' && cell.fill.fgColor) {
                                const argb = cell.fill.fgColor.argb;
                                if (argb && argb.length === 8) {
                                    cellObj.bg = '#' + argb.slice(2);
                                }
                            }

                            if (cell.font) {
                                if (cell.font.bold) cellObj.bl = 1;
                                if (cell.font.italic) cellObj.it = 1;
                                if (cell.font.underline) cellObj.un = 1;
                                if (cell.font.strike) cellObj.cl = 1;
                                if (cell.font.size) cellObj.fs = cell.font.size;
                                if (cell.font.name) cellObj.ff = cell.font.name;
                                if (cell.font.color && cell.font.color.argb) {
                                    const argb = cell.font.color.argb;
                                    if (argb && argb.length === 8) cellObj.fc = '#' + argb.slice(2);
                                }
                            }

                            if (cell.alignment) {
                                const normAttr = root.OSA.core.normalizeFormatAttr;
                                if (cell.alignment.horizontal) cellObj.ht = normAttr('ht', cell.alignment.horizontal);
                                if (cell.alignment.vertical) cellObj.vt = normAttr('vt', cell.alignment.vertical);
                                if (cell.alignment.wrapText) cellObj.tb = 1;
                                const rot = cell.alignment.textRotation;
                                if (rot === 'vertical') cellObj.tr = 3;
                                else if (rot === 45) cellObj.tr = 1;
                                else if (rot === -45) cellObj.tr = 2;
                                else if (rot === 90) cellObj.tr = 4;
                                else if (rot === -90) cellObj.tr = 5;
                            }

                            if (cell.note) {
                                const noteText = typeof cell.note === 'string'
                                    ? cell.note
                                    : (Array.isArray(cell.note.texts) ? cell.note.texts.map(t => t?.text || '').join('') : '');
                                if (noteText) {
                                    cellObj.ps = { value: noteText, isShow: false };
                                }
                            }

                            if (!cellObj.ct && cell.numFmt && cell.numFmt.toLowerCase() !== 'general') {
                                cellObj.ct = { fa: cell.numFmt, t: /yyyy|mm|dd|hh/i.test(cell.numFmt) ? 'd' : 'n' };
                                cellObj.m = formatCellDisplayValue(cellObj.v, cellObj.ct);
                            }

                            celldata.push({ r, c, v: cellObj });
                        });
                    });

                    const merges = {};
                    if (worksheet.model && Array.isArray(worksheet.model.merges)) {
                        worksheet.model.merges.forEach(mergeRange => {
                            const m = parseA1String(mergeRange);
                            if (m) {
                                merges[`${m.row[0]}_${m.column[0]}`] = {
                                    r: m.row[0],
                                    c: m.column[0],
                                    rs: m.row[1] - m.row[0] + 1,
                                    cs: m.column[1] - m.column[0] + 1
                                };
                            }
                        });
                    }

                    let frozen = null;
                    if (Array.isArray(worksheet.views)) {
                        const frozenView = worksheet.views.find(v => v.state === 'frozen');
                        if (frozenView) {
                            const xs = frozenView.xSplit || 0;
                            const ys = frozenView.ySplit || 0;
                            if (xs > 0 && ys > 0) {
                                frozen = { type: 'both', range: { row_focus: ys - 1, column_focus: xs - 1 } };
                            } else if (ys > 0) {
                                frozen = { type: 'row', range: { row_focus: ys - 1, column_focus: 0 } };
                            } else if (xs > 0) {
                                frozen = { type: 'col', range: { row_focus: 0, column_focus: xs - 1 } };
                            }
                        }
                    }

                    const tabArgb = worksheet.properties?.tabColor?.argb;
                    const tabColor = (tabArgb && tabArgb.length >= 6) ? ('#' + tabArgb.slice(-6)) : undefined;
                    parsedSheets.push({
                        name: worksheet.name,
                        status: parsedSheets.length === 0 ? 1 : 0,
                        order: parsedSheets.length,
                        hide: worksheet.state === 'hidden' ? 1 : 0,
                        ...(tabColor ? { color: tabColor } : {}),
                        row: rowCount,
                        column: colCount,
                        celldata,
                        frozen,
                        ...(hiddenRows.length > 0 ? { hiddenRows } : {}),
                        config: { merge: merges, columnlen, rowlen }
                    });
                });

                if (parsedSheets.length === 0) {
                    alert(t('importFail'));
                    return;
                }

                applyImportedWorkbook(parsedSheets, cleanFileName);
                return;
            }

            alert(t('importUnsupportedExt', { ext }));
        } catch (err) {
            console.error('[FileImport] Import failed:', err);
            alert((t('importFail') || 'Import failed') + ': ' + (err.message || t('unsupportedFormat')));
        }
    }

    async function importExcel(event) {
        const file = event.target?.files?.[0];
        if (!file) return;
        event.target.value = '';
        return importFile(file);
    }

    // =========================================================================
    // 3. 原生 ExcelJS 导出适配器
    // =========================================================================
    function hashStringDual32(str) {
        let h1 = 0x811c9dc5;
        let h2 = 0x811c9dc5 ^ 0x9e3779b9;
        for (let i = 0; i < str.length; i++) {
            const ch = str.charCodeAt(i);
            h1 ^= ch;
            h1 = Math.imul(h1, 0x01000193);
            h2 ^= ch + (i & 0xff);
            h2 = Math.imul(h2, 0x01000193);
        }
        return ((h1 >>> 0).toString(16).padStart(8, '0')) + ((h2 >>> 0).toString(16).padStart(8, '0'));
    }

    function isDateLike(val) {
        return val instanceof Date || (typeof val === 'object' && val !== null && Object.prototype.toString.call(val) === '[object Date]');
    }

    function normalizeDigestScalar(val) {
        if (val === null || val === undefined || val === '') return null;
        if (isDateLike(val)) {
            return Math.round(((val.getTime() - Date.UTC(1899, 11, 30)) / 86400000) * 1e6) / 1e6;
        }
        if (typeof val === 'number') {
            return Number.isFinite(val) ? Math.round(val * 1e9) / 1e9 : String(val);
        }
        if (typeof val === 'boolean') return val;
        return String(val);
    }

    function createWorksheetNameSanitizer() {
        const existingSheetNames = new Set(['__osa_snapshot__']);
        return (name) => {
            let clean = String(name || 'Sheet')
                .replace(/[*?:\\/\[\]]/g, '_')
                .trim();
            if (!clean) clean = 'Sheet';
            if (clean.length > 31) clean = clean.slice(0, 31);
            let candidate = clean;
            let counter = 1;
            while (existingSheetNames.has(candidate.toLowerCase())) {
                const suffix = `_${counter++}`;
                const maxBase = Math.max(1, 31 - suffix.length);
                candidate = (clean.slice(0, maxBase) + suffix);
            }
            existingSheetNames.add(candidate.toLowerCase());
            return candidate;
        };
    }

    function computeExcelWorkbookDigest(wb) {
        const sheetsSig = [];
        wb.eachSheet((worksheet) => {
            if (!worksheet || worksheet.name === '__OSA_SNAPSHOT__') return;
            const cells = [];
            worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
                const r = rowNumber - 1;
                row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
                    if (cell.isMerged && cell.master && cell.master.address !== cell.address) return;
                    const c = colNumber - 1;
                    const val = cell.value;
                    let fNorm = null;
                    let vNorm = null;
                    let linkNorm = null;

                    if (isDateLike(val)) {
                        vNorm = normalizeDigestScalar(val);
                    } else if (typeof val === 'object' && val !== null) {
                        if (val.hyperlink) {
                            linkNorm = String(val.hyperlink).trim();
                        }
                        if (val.formula || val.sharedFormula) {
                            const resolved = (typeof cell.formula === 'string' && cell.formula.trim())
                                ? cell.formula
                                : (typeof val.formula === 'string' ? val.formula : '');
                            fNorm = String(resolved).replace(/^=/, '').trim() || null;
                        } else if (val.error !== undefined) {
                            vNorm = normalizeDigestScalar(val.error);
                        } else if (Array.isArray(val.richText)) {
                            vNorm = normalizeDigestScalar(val.richText.map(seg => seg.text).join(''));
                        } else if (val.text !== undefined) {
                            const txt = (typeof val.text === 'object' && val.text !== null && Array.isArray(val.text.richText))
                                ? val.text.richText.map(seg => seg.text).join('')
                                : val.text;
                            vNorm = normalizeDigestScalar(txt);
                        } else if (linkNorm) {
                            vNorm = linkNorm;
                        }
                    } else {
                        vNorm = normalizeDigestScalar(val);
                    }

                    if (fNorm !== null || vNorm !== null || linkNorm !== null) {
                        cells.push([r, c, fNorm, vNorm, linkNorm]);
                    }
                });
            });
            sheetsSig.push([worksheet.name, cells]);
        });
        return hashStringDual32(JSON.stringify(sheetsSig));
    }

    function computeSnapshotContentDigest(sheets) {
        const sanitizeWorksheetName = createWorksheetNameSanitizer();
        const sheetsSig = [];
        (sheets || []).forEach((sheetData) => {
            const wsTitle = sanitizeWorksheetName(sheetData?.name);
            const matrix = materializeSheetMatrix(sheetData);
            const cells = [];
            for (let r = 0; r < matrix.length; r++) {
                const rowArr = matrix[r];
                if (!Array.isArray(rowArr)) continue;
                for (let c = 0; c < rowArr.length; c++) {
                    const cell = rowArr[c];
                    if (!cell) continue;
                    let fNorm = null;
                    let vNorm = null;
                    let linkNorm = null;

                    if (cell.f) {
                        fNorm = String(cell.f).replace(/^=/, '').trim() || null;
                    } else if (cell.link && /^https?:\/\//i.test(String(cell.link).trim())) {
                        linkNorm = String(cell.link).trim();
                        vNorm = normalizeDigestScalar(getPlainCellText(cell) || linkNorm);
                    } else if (cell.v !== null && cell.v !== undefined) {
                        vNorm = normalizeDigestScalar(cell.v);
                    }

                    if (fNorm !== null || vNorm !== null || linkNorm !== null) {
                        cells.push([r, c, fNorm, vNorm, linkNorm]);
                    }
                }
            }
            sheetsSig.push([wsTitle, cells]);
        });
        return hashStringDual32(JSON.stringify(sheetsSig));
    }

    async function exportExcel() {
        if (typeof ExcelJS === 'undefined') {
            try {
                await ensureExcelJS();
            } catch (e) {
                alert(t('exportExcelUnavailable') || "ExcelJS is not loaded yet.");
                return;
            }
        }

        const AppState = root.OSA?.state?.AppState || root.AppState;
        const SnapshotManager = root.OSA?.state?.SnapshotManager || root.SnapshotManager;

        try {
            const workbook = new ExcelJS.Workbook();
            workbook.creator = 'OdinSheet Agent (OSA)';
            workbook.created = new Date();

            const snapshot = SnapshotManager.capture() || [];
            if (snapshot.length === 0) {
                alert('No workbook data to export.');
                return;
            }

            const sanitizeWorksheetName = createWorksheetNameSanitizer();

            snapshot.forEach((sheetData) => {
                const wsTitle = sanitizeWorksheetName(sheetData.name);
                const wsOpts = {};
                if (sheetData.color && /^#[0-9A-Fa-f]{6}$/.test(sheetData.color)) {
                    wsOpts.properties = { tabColor: { argb: 'FF' + sheetData.color.slice(1).toUpperCase() } };
                }
                if (sheetData.hide === 1) {
                    wsOpts.state = 'hidden';
                }
                const ws = workbook.addWorksheet(wsTitle, wsOpts);
                const matrix = materializeSheetMatrix(sheetData);

                for (let r = 0; r < matrix.length; r++) {
                    const rowArr = matrix[r];
                    if (!Array.isArray(rowArr)) continue;
                    for (let c = 0; c < rowArr.length; c++) {
                        const cell = rowArr[c];
                        if (!cell) continue;

                        const excelCell = ws.getCell(r + 1, c + 1);

                        if (cell.f) {
                            excelCell.value = {
                                formula: cell.f.replace(/^=/, ''),
                                result: cell.v
                            };
                        } else if (cell.link && /^https?:\/\//i.test(String(cell.link).trim())) {
                            const href = String(cell.link).trim();
                            excelCell.value = {
                                text: getPlainCellText(cell) || href,
                                hyperlink: href
                            };
                        } else if (cell.v !== null && cell.v !== undefined) {
                            excelCell.value = cell.v;
                        }

                        if (cell.bg && cell.bg.startsWith('#')) {
                            const hex = cell.bg.replace('#', '');
                            excelCell.fill = {
                                type: 'pattern',
                                pattern: 'solid',
                                fgColor: { argb: 'FF' + hex.toUpperCase() }
                            };
                        }

                        const font = {};
                        if (cell.bl) font.bold = true;
                        if (cell.it) font.italic = true;
                        if (cell.un) font.underline = true;
                        if (cell.cl) font.strike = true;
                        if (cell.fs) font.size = cell.fs;
                        if (cell.ff) font.name = cell.ff;
                        if (cell.fc && cell.fc.startsWith('#')) {
                            font.color = { argb: 'FF' + cell.fc.replace('#', '').toUpperCase() };
                        }
                        if (Object.keys(font).length > 0) excelCell.font = font;

                        const alignment = {};
                        if (cell.ht !== undefined && cell.ht !== null) {
                            if (cell.ht === 0 || cell.ht === '0' || cell.ht === 'center') alignment.horizontal = 'center';
                            else if (cell.ht === 1 || cell.ht === '1' || cell.ht === 'left') alignment.horizontal = 'left';
                            else if (cell.ht === 2 || cell.ht === '2' || cell.ht === 'right') alignment.horizontal = 'right';
                        }
                        if (cell.vt !== undefined && cell.vt !== null) {
                            if (cell.vt === 0 || cell.vt === '0' || cell.vt === 'middle' || cell.vt === 'center') alignment.vertical = 'middle';
                            else if (cell.vt === 1 || cell.vt === '1' || cell.vt === 'top') alignment.vertical = 'top';
                            else if (cell.vt === 2 || cell.vt === '2' || cell.vt === 'bottom') alignment.vertical = 'bottom';
                        }
                        if (cell.tb === 1 || cell.tb === '1' || cell.tb === true) {
                            alignment.wrapText = true;
                        }
                        if (cell.tr !== undefined && cell.tr !== null && Number(cell.tr) !== 0) {
                            const rotMap = { 1: 45, 2: -45, 3: 'vertical', 4: 90, 5: -90 };
                            if (rotMap[Number(cell.tr)] !== undefined) {
                                alignment.textRotation = rotMap[Number(cell.tr)];
                            }
                        }
                        if (Object.keys(alignment).length > 0) excelCell.alignment = alignment;

                        const noteVal = typeof cell.ps === 'string' ? cell.ps : cell.ps?.value;
                        if (noteVal && String(noteVal).trim()) {
                            excelCell.note = String(noteVal);
                        }

                        if (cell.ct?.fa && cell.ct.fa.toLowerCase() !== 'general') {
                            excelCell.numFmt = cell.ct.fa;
                        }
                    }
                }

                if (sheetData.config && sheetData.config.merge) {
                    for (const m of Object.values(sheetData.config.merge)) {
                        try {
                            ws.mergeCells(m.r + 1, m.c + 1, m.r + m.rs, m.c + m.cs);
                        } catch (_) {}
                    }
                }

                // 导出列宽 (将像素转为 Excel 标准字符宽度，约 1 字符 ≈ 7.5~8 像素)
                if (sheetData.config && sheetData.config.columnlen) {
                    Object.entries(sheetData.config.columnlen).forEach(([c, widthPx]) => {
                        const colNum = Number(c) + 1;
                        if (colNum >= 1 && Number(widthPx) > 0) {
                            ws.getColumn(colNum).width = Math.max(1, Math.round((Number(widthPx) / 7.5) * 10) / 10);
                        }
                    });
                }

                // 导出行高 (像素转为 pt 磅值，1 pt ≈ 1.333 像素)
                if (sheetData.config && sheetData.config.rowlen) {
                    Object.entries(sheetData.config.rowlen).forEach(([r, heightPx]) => {
                        const rowNum = Number(r) + 1;
                        if (rowNum >= 1 && Number(heightPx) > 0) {
                            ws.getRow(rowNum).height = Math.max(1, Math.round(Number(heightPx) * 0.75));
                        }
                    });
                }

                if (Array.isArray(sheetData.hiddenRows) && sheetData.hiddenRows.length > 0) {
                    sheetData.hiddenRows.forEach(rIdx => {
                        const rowNum = Number(rIdx) + 1;
                        if (Number.isInteger(rowNum) && rowNum >= 1) {
                            ws.getRow(rowNum).hidden = true;
                        }
                    });
                }

                if (sheetData.config && Array.isArray(sheetData.config.borderInfo)) {
                    const styleMap = {
                        '1': 'thin', '2': 'medium', '3': 'dashed', '4': 'dotted', '5': 'dashed', '6': 'double',
                        'thin': 'thin', 'medium': 'medium', 'thick': 'thick', 'double': 'double', 'dotted': 'dotted', 'dashed': 'dashed'
                    };

                    sheetData.config.borderInfo.forEach(bInfo => {
                        if (!bInfo) return;
                        const bType = String(bInfo.borderType || 'all').toLowerCase();
                        const rawStyle = String(bInfo.style || '').toLowerCase();
                        const borderStyle = (bType === 'thick-outer' && (!rawStyle || rawStyle === '1' || rawStyle === 'thin'))
                            ? 'thick'
                            : (styleMap[rawStyle || '1'] || 'thin');
                        let hex = String(bInfo.color || '#000000').replace('#', '');
                        if (hex.length === 3) hex = hex.split('').map(x => x + x).join('');
                        const argb = hex.length === 6 ? 'FF' + hex.toUpperCase() : 'FF000000';
                        const borderItem = { style: borderStyle, color: { argb } };

                        const ranges = Array.isArray(bInfo.range) ? bInfo.range : (bInfo.range ? [bInfo.range] : []);

                        ranges.forEach(rng => {
                            const r0 = rng.row ? rng.row[0] : 0;
                            const r1 = rng.row ? rng.row[1] : r0;
                            const c0 = rng.column ? rng.column[0] : 0;
                            const c1 = rng.column ? rng.column[1] : c0;

                            for (let r = r0; r <= r1; r++) {
                                for (let c = c0; c <= c1; c++) {
                                    const cell = ws.getCell(r + 1, c + 1);
                                    const b = cell.border ? { ...cell.border } : {};

                                    if (bType === 'all' || bType === 'border-all') {
                                        b.top = borderItem;
                                        b.bottom = borderItem;
                                        b.left = borderItem;
                                        b.right = borderItem;
                                    } else if (bType === 'outer' || bType === 'border-outer' || bType === 'thick-outer') {
                                        if (r === r0) b.top = borderItem;
                                        if (r === r1) b.bottom = borderItem;
                                        if (c === c0) b.left = borderItem;
                                        if (c === c1) b.right = borderItem;
                                    } else if (bType === 'top' || bType === 'border-top') {
                                        if (r === r0) b.top = borderItem;
                                    } else if (bType === 'bottom' || bType === 'border-bottom') {
                                        if (r === r1) b.bottom = borderItem;
                                    } else if (bType === 'left' || bType === 'border-left') {
                                        if (c === c0) b.left = borderItem;
                                    } else if (bType === 'right' || bType === 'border-right') {
                                        if (c === c1) b.right = borderItem;
                                    } else if (bType === 'none' || bType === 'border-none') {
                                        cell.border = null;
                                        continue;
                                    }
                                    cell.border = b;
                                }
                            }
                        });
                    });
                }

                if (sheetData.frozen) {
                    const fType = String(sheetData.frozen.type || '').toLowerCase();
                    const rf = Number(sheetData.frozen.range?.row_focus ?? 0);
                    const cf = Number(sheetData.frozen.range?.column_focus ?? 0);
                    if (fType === 'row' || fType === 'range_row') {
                        ws.views = [{ state: 'frozen', xSplit: 0, ySplit: Math.max(1, rf + 1) }];
                    } else if (fType === 'col' || fType === 'column' || fType === 'range_column') {
                        ws.views = [{ state: 'frozen', xSplit: Math.max(1, cf + 1), ySplit: 0 }];
                    } else if (fType === 'both' || fType === 'range_both') {
                        ws.views = [{ state: 'frozen', xSplit: Math.max(1, cf + 1), ySplit: Math.max(1, rf + 1) }];
                    }
                }
            });

            // 写入内嵌无损快照，并附带可见工作表内容摘要供导入时校验外部修改
            const contentDigest = computeExcelWorkbookDigest(workbook);
            const metaSheet = workbook.addWorksheet('__OSA_SNAPSHOT__');
            metaSheet.state = 'veryHidden';
            const jsonStr = JSON.stringify({ sheets: snapshot, title: AppState.workbookTitle, contentDigest });
            const chunkSize = 30000;
            for (let i = 0, row = 1; i < jsonStr.length; i += chunkSize, row++) {
                metaSheet.getCell(row, 1).value = jsonStr.slice(i, i + chunkSize);
            }

            const buffer = await workbook.xlsx.writeBuffer();
            const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
            const outName = buildExportFilename('xlsx');
            downloadBlob(blob, outName);
            root.OSA?.ui?.showPostExportModal?.(outName);

        } catch (err) {
            console.error('[ExcelExport] Failed:', err);
            alert(t('exportFail') + (err.message || String(err)));
        }
    }

    // =========================================================================
    // 4. 原生零依赖 CSV / JSON / HTML 导出适配器
    // =========================================================================
    function resolveExportTargetSheet(sheetRef) {
        if (!root.odinsheet) return null;
        if (sheetRef !== undefined && sheetRef !== null && sheetRef !== '') {
            const resolved = root.odinsheet.resolveSheet(sheetRef);
            if (!resolved) {
                const SheetNotFoundError = root.OSA?.core?.errors?.SheetNotFoundError;
                const msg = `Worksheet '${typeof sheetRef === 'object' ? JSON.stringify(sheetRef) : sheetRef}' not found.`;
                throw SheetNotFoundError ? new SheetNotFoundError(msg) : new Error(msg);
            }
            return resolved;
        }
        return root.odinsheet.getActiveSheet();
    }

    function getExportSheetGrid(sheetRef) {
        const targetSheet = resolveExportTargetSheet(sheetRef);
        if (!targetSheet) return null;
        const matrix = materializeSheetMatrix(targetSheet);
        const getLastRowFn = root.OSA?.apis?.getLastDataRow;
        const getLastColFn = root.OSA?.apis?.getLastDataCol;
        const lastRow = getLastRowFn ? getLastRowFn(true, targetSheet) : matrix.length - 1;
        const maxCol = getLastColFn ? getLastColFn(targetSheet, lastRow) : (matrix[0]?.length || 1) - 1;
        return {
            targetSheet,
            matrix,
            lastRow: Math.max(0, lastRow),
            maxCol: Math.max(0, maxCol)
        };
    }

    function buildExportFilename(ext, prefix = 'OSA') {
        const now = new Date();
        const pad = (n) => String(n).padStart(2, '0');
        const yymmdd = `${String(now.getFullYear()).slice(-2)}${pad(now.getMonth() + 1)}${pad(now.getDate())}`;
        const hhmmss = `${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
        return `${prefix}_${yymmdd}_${hhmmss}.${ext}`;
    }

    function exportCSV(sheetRef, filename) {
        const grid = getExportSheetGrid(sheetRef);
        if (!grid) return;
        const { targetSheet, matrix, lastRow, maxCol } = grid;

        const lines = [];
        for (let r = 0; r <= lastRow; r++) {
            const rowVals = [];
            for (let c = 0; c <= maxCol; c++) {
                const cell = matrix[r]?.[c];
                let text = cell ? getPlainCellText(cell) : '';
                if (/[",\r\n]/.test(text)) {
                    text = `"${text.replace(/"/g, '""')}"`;
                }
                rowVals.push(text);
            }
            lines.push(rowVals.join(','));
        }
        const csvContent = '\uFEFF' + lines.join('\r\n');
        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const name = filename || buildExportFilename('csv');
        downloadBlob(blob, name);
        root.OSA?.ui?.showPostExportModal?.(name);
    }

    function exportJSON(filename) {
        const SnapshotManager = root.OSA?.state?.SnapshotManager || root.SnapshotManager;
        const AppState = root.OSA?.state?.AppState || root.AppState;
        const snapshot = SnapshotManager ? SnapshotManager.capture() : null;
        if (!snapshot) return;
        const jsonStr = JSON.stringify({
            title: AppState?.workbookTitle || 'Spreadsheet',
            updatedAt: new Date().toISOString(),
            sheets: snapshot
        }, null, 2);
        const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8;' });
        const name = filename || buildExportFilename('json');
        downloadBlob(blob, name);
        root.OSA?.ui?.showPostExportModal?.(name);
    }

    function exportHTML(sheetRef, filename) {
        const grid = getExportSheetGrid(sheetRef);
        if (!grid) return;
        const { targetSheet, matrix, lastRow, maxCol } = grid;
        const escape = root.OSA?.core?.escapeHtml || (s => String(s ?? ''));

        let html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${escape(targetSheet.name)}</title><style>table{border-collapse:collapse;font-family:sans-serif;font-size:12px;}th,td{border:1px solid #ccc;padding:4px 8px;}</style></head><body><table>`;
        for (let r = 0; r <= lastRow; r++) {
            html += '<tr>';
            for (let c = 0; c <= maxCol; c++) {
                const cell = matrix[r]?.[c];
                const text = cell ? getPlainCellText(cell) : '';
                const style = [];
                if (cell?.bg) style.push(`background:${cell.bg}`);
                if (cell?.fc) style.push(`color:${cell.fc}`);
                if (cell?.bl) style.push('font-weight:bold');
                if (cell?.it) style.push('font-style:italic');
                if (cell?.un && cell?.cl) style.push('text-decoration:underline line-through');
                else if (cell?.un) style.push('text-decoration:underline');
                else if (cell?.cl) style.push('text-decoration:line-through');
                if (cell?.fs) style.push(`font-size:${cell.fs}pt`);
                if (cell?.ht === 0 || cell?.ht === '0' || cell?.ht === 'center') style.push('text-align:center');
                else if (cell?.ht === 1 || cell?.ht === '1' || cell?.ht === 'left') style.push('text-align:left');
                else if (cell?.ht === 2 || cell?.ht === '2' || cell?.ht === 'right') style.push('text-align:right');
                if (cell?.vt === 0 || cell?.vt === '0' || cell?.vt === 'middle' || cell?.vt === 'center') style.push('vertical-align:middle');
                else if (cell?.vt === 1 || cell?.vt === '1' || cell?.vt === 'top') style.push('vertical-align:top');
                else if (cell?.vt === 2 || cell?.vt === '2' || cell?.vt === 'bottom') style.push('vertical-align:bottom');
                const styleAttr = style.length > 0 ? ` style="${style.join(';')}"` : '';
                html += `<td${styleAttr}>${escape(text)}</td>`;
            }
            html += '</tr>';
        }
        html += '</table></body></html>';
        const blob = new Blob([html], { type: 'text/html;charset=utf-8;' });
        const name = filename || buildExportFilename('html');
        downloadBlob(blob, name);
        root.OSA?.ui?.showPostExportModal?.(name);
    }

    // =========================================================================
    // 5. 对话与操作历史导出适配器
    // =========================================================================
    function exportChatHistory() {
        const AppState = root.OSA?.state?.AppState || root.AppState;
        const hasChat = Array.isArray(AppState.chatHistory) && AppState.chatHistory.length > 0;
        const hasCode = Array.isArray(AppState.codeHistory) && AppState.codeHistory.length > 0;
        const busEvents = (root.OSA?.ui?.StructuredLogBus?.list?.() || []).filter(e => e && e.mode === 'code');
        const hasCodeLogs = busEvents.length > 0;

        if (!hasChat && !hasCode && !hasCodeLogs) {
            alert(t('noChatHistory'));
            return;
        }

        const formatContent = (content) => typeof content === 'string'
            ? content
            : (Array.isArray(content) ? content.map(p => p.text || '').join('\n') : String(content || ''));

        const preferChat = AppState.currentMode === 'chat';
        const useChat = preferChat ? hasChat : (!hasCodeLogs && !hasCode && hasChat);
        const cfg = typeof root.OSA?.state?.getAIConfig === 'function' ? root.OSA.state.getAIConfig() : {};
        const modelInfo = cfg?.model ? `\nModel: \`${cfg.model}\`` : '';
        const reportType = useChat ? 'Analysis Report' : 'Operation Log Report';
        const lines = [
            `# ${AppState.workbookTitle || 'Spreadsheet'} - ${reportType}`,
            `Generated by OdinSheet Agent (OSA) on ${new Date().toLocaleString()}${modelInfo}`,
            `\n---\n`
        ];

        if (!useChat && hasCodeLogs) {
            for (const evt of busEvents) {
                const stamp = evt.timeLabel || evt.timestamp || '';
                const stage = evt.stage || 'INFO';
                if (stage === 'USER') {
                    lines.push(`### [${stamp}] USER\n${evt.message}\n`);
                } else if (stage === 'EXECUTE' || evt.level === 'code') {
                    lines.push(`#### [${stamp}] EXECUTE\n\`\`\`javascript\n${evt.message}\n\`\`\`\n`);
                } else {
                    lines.push(`- **[${stamp}] ${stage}**: ${evt.message}`);
                    if (evt.details?.rawResponse) {
                        lines.push(`\n\`\`\`text\n${evt.details.rawResponse}\n\`\`\`\n`);
                    }
                }
            }
            const blob = new Blob([lines.join('\n')], { type: 'text/markdown;charset=utf-8;' });
            downloadBlob(blob, buildExportFilename('md', 'OSA_Log'));
            return;
        }

        const sourceHistory = useChat ? AppState.chatHistory : AppState.codeHistory;
        for (let i = 0; i < sourceHistory.length; i += 2) {
            const userMsg = sourceHistory[i];
            const aiMsg = sourceHistory[i + 1];
            if (userMsg) {
                lines.push(`### 👤 User:\n${formatContent(userMsg.content)}\n`);
            }
            if (aiMsg) {
                if (useChat) {
                    lines.push(`### ${t('aiAnalyst')}:\n${formatContent(aiMsg.content)}\n\n---\n`);
                } else {
                    const raw = formatContent(aiMsg.content);
                    try {
                        const parsed = JSON.parse(raw);
                        const thought = parsed?.thought ? `${parsed.thought}\n\n` : '';
                        const codeBlock = parsed?.code ? `\`\`\`javascript\n${parsed.code}\n\`\`\`\n` : '';
                        lines.push(`### ⚙️ Agent Execution:\n${thought}${codeBlock}\n---\n`);
                    } catch (_) {
                        lines.push(`### ⚙️ Agent Execution:\n${raw}\n\n---\n`);
                    }
                }
            }
        }

        const blob = new Blob([lines.join('\n')], { type: 'text/markdown;charset=utf-8;' });
        downloadBlob(blob, buildExportFilename('md', 'OSA_Report'));
    }

    function copyRawText(text) {
        const fallback = () => {
            try {
                const ta = document.createElement('textarea');
                ta.value = text;
                document.body.appendChild(ta);
                ta.select();
                document.execCommand('copy');
                document.body.removeChild(ta);
                return Promise.resolve();
            } catch (e) {
                return Promise.reject(e);
            }
        };
        if (!navigator.clipboard) return fallback();
        return navigator.clipboard.writeText(text).catch(fallback);
    }

    root.OSA.adapter = {
        createOdinSheetInstance,
        importExcel,
        importFile,
        ensureSheetJS,
        parseWorkbookWithSheetJS,
        isSpreadsheetFileName,
        SUPPORTED_SPREADSHEET_EXTENSIONS,
        exportExcel,
        exportCSV,
        exportJSON,
        exportHTML,
        exportChatHistory,
        copyRawText
    };

    Object.assign(root, {
        createOdinSheetInstance,
        importExcel,
        importFile,
        exportExcel,
        exportCSV,
        exportJSON,
        exportHTML,
        exportChatHistory
    });

})(typeof window !== 'undefined' ? window : globalThis);
