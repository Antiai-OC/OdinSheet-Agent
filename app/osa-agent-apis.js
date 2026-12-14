/**
 * OSA Agent APIs Layer: Privileged Agent Capabilities & Analytic Engines
 * 职责：
 * 1. Sheet 生命周期 API (addSheet, switchSheet, deleteSheet, renameSheet, hideSheet, showSheet)
 * 2. Sheet 维度与视图布局 API (getLastDataRow, getLastDataCol, setFrozen, setColWidth, setRowHeight)
 * 3. 行列物理调整、原生排序与多条件筛选 (insertRow, deleteRow, insertCol, deleteCol, sortRange, filterRange, autoFit)
 * 4. 边框与条件格式引擎 (setBorders, setConditionalFormat, clearConditionalFormat, setRowConditionalFormat)
 * 5. 多维数据透视引擎 (createPivotTable: 过滤切片、分组聚合、安全计算字段、智能推荐)
 * 6. ECharts 图表 API 适配 (insertChart, updateChart, deleteChart 等)
 * (C) OdinCode - OdinSheet Agent (OSA)
 */

(function (root) {
    'use strict';

    if (!root.OSA) {
        throw new Error('[OSA.apis] OSA core must be loaded before osa-agent-apis.js');
    }

    const {
        t,
        isChineseUI,
        colIdxToLetter,
        colLetterToIdx,
        parseA1String,
        isCellEmpty,
        readCell,
        getPlainCellText,
        getPlainCellNumber,
        cleanFloat,
        parseNumericScalar,
        materializeSheetMatrix,
        detectHeaderRowIndex,
        matchesFilterCondition,
        errors: { OperationValidationError, SheetNotFoundError }
    } = root.OSA.core;

    const SUMMARY_TERM = '(?:合计|总计|小计|汇总|平均|均值|总和|total|grand\\s*total|subtotal|summary|average|avg)';
    const SUMMARY_ROW_REGEX = new RegExp(`^${SUMMARY_TERM}(?:\\s*[/&·、+与和]\\s*${SUMMARY_TERM})?$`, 'i');
    root.SUMMARY_ROW_REGEX = SUMMARY_ROW_REGEX;

    function getSnapshotManager() {
        return root.OSA?.state?.SnapshotManager || root.SnapshotManager;
    }

    function getDebouncedAutoSave() {
        return root.OSA?.state?.debouncedAutoSave || (() => {});
    }

    function getChartService() {
        return root.OSA?.charts?.ChartService || root.ChartService;
    }

    function markChanged() {
        const sm = getSnapshotManager();
        if (sm) sm.markDirty();
        getDebouncedAutoSave()();
    }

    function resolveTargetSheet(orderOrSheet) {
        if (!root.odinsheet) return null;
        const isEmpty = orderOrSheet === undefined || orderOrSheet === null || orderOrSheet === '';
        if (isEmpty) return root.odinsheet.getActiveSheet();
        const found = root.odinsheet.resolveSheet(orderOrSheet);
        if (!found) {
            const label = typeof orderOrSheet === 'object' ? JSON.stringify(orderOrSheet) : String(orderOrSheet);
            const available = (root.odinsheet.getSheets?.() || []).map(s => `"${s.name}"`).join(', ');
            const msg = available
                ? `Worksheet '${label}' not found. Available sheets: [${available}].`
                : `Worksheet '${label}' not found.`;
            const SheetNotFoundError = root.OSA?.core?.errors?.SheetNotFoundError;
            if (SheetNotFoundError) throw new SheetNotFoundError(msg);
            throw new OperationValidationError(msg);
        }
        return found;
    }

    function validateSettingSheet(setting, allowPrimitiveRef = false) {
        if (Array.isArray(setting) && setting.length === 1 && setting[0] && typeof setting[0] === 'object') {
            setting = setting[0];
        }
        if (setting === undefined || setting === null || setting === '') return null;
        if (typeof setting === 'object') {
            const rngSpec = setting.range ?? setting.cellrange;
            const rangeSheet = typeof rngSpec === 'string' ? parseA1String(rngSpec)?.sheet : rngSpec?.sheet;
            const ref = setting.sheet ?? setting.order ?? setting.name ?? rangeSheet;
            if (ref !== undefined && ref !== null && ref !== '') {
                return resolveTargetSheet(ref);
            }
            return null;
        }
        if (typeof setting === 'string') {
            const parsed = parseA1String(setting);
            if (parsed?.sheet) return resolveTargetSheet(parsed.sheet);
        }
        if (allowPrimitiveRef && (typeof setting === 'string' || typeof setting === 'number')) {
            return resolveTargetSheet(setting);
        }
        return null;
    }


    function extractDenseMatrix(sheet) {
        if (!sheet) return [];
        if (typeof sheet.toDataMatrix === 'function') return sheet.toDataMatrix();
        if (Array.isArray(sheet.data) && sheet.data.length > 0) return sheet.data;
        if (Array.isArray(sheet.celldata)) return materializeSheetMatrix(sheet);
        return [];
    }

    const AGG_FORMULA_REGEX = /\b(?:SUM|AVERAGE|AVG|COUNT|COUNTA|MAX|MIN|MEDIAN|SUBTOTAL)\s*\(/i;

    function isSummaryRow(sheet, r, maxCheckCol = 5) {
        for (let c = 0; c <= maxCheckCol; c++) {
            const txt = getPlainCellText(readCell(sheet, r, c))
                .replace(/\s*\(.*?\)\s*/g, '')
                .replace(/\s*（.*?）\s*/g, '')
                .trim();
            if (txt && SUMMARY_ROW_REGEX.test(txt)) return true;
        }
        const limitC = Math.min(sheet.colCount || 60, 30);
        let hasVerticalFormulaAbove = false;
        let nonFormulaCount = 0;
        for (let c = 0; c < limitC; c++) {
            const cell = readCell(sheet, r, c);
            if (isCellEmpty(cell)) continue;
            const hasFormula = cell && typeof cell === 'object' && typeof cell.f === 'string' && cell.f.trim().startsWith('=');
            if (!hasFormula) {
                const rawVal = cell && typeof cell === 'object' ? cell.v : cell;
                const isLeftLabel = c <= 1 && typeof rawVal === 'string' && rawVal.trim() !== '' && isNaN(Number(rawVal));
                if (!isLeftLabel || ++nonFormulaCount > 1) return false;
                continue;
            }
            if (!AGG_FORMULA_REGEX.test(cell.f)) continue;
            const rangeMatches = cell.f.match(/(?<![!A-Za-z0-9_])\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+/g) || [];
            if (rangeMatches.some(ref => {
                const rng = parseA1String(ref);
                return rng && rng.row[1] > rng.row[0] && rng.row[1] < r;
            })) {
                hasVerticalFormulaAbove = true;
            }
        }
        return hasVerticalFormulaAbove;
    }

    // =========================================================================
    // 1. 数据边界与行嗅探 (统一基于原生数据模型)
    // =========================================================================
    function getLastDataRow(includeSummary = false, orderOrSheet) {
        if (typeof includeSummary === 'object' && includeSummary !== null && !includeSummary.data && ('sheet' in includeSummary || 'order' in includeSummary || 'includeSummary' in includeSummary)) {
            const opt = includeSummary;
            orderOrSheet = opt.sheet ?? opt.order ?? orderOrSheet;
            includeSummary = typeof opt.includeSummary === 'boolean' ? opt.includeSummary : false;
        } else if (typeof includeSummary === 'string' || (typeof includeSummary === 'object' && includeSummary !== null)) {
            const targetSheet = includeSummary;
            includeSummary = typeof orderOrSheet === 'boolean' ? orderOrSheet : false;
            orderOrSheet = targetSheet;
        } else if (typeof orderOrSheet === 'boolean') {
            const temp = includeSummary;
            includeSummary = orderOrSheet;
            orderOrSheet = temp;
        }
        const sheet = resolveTargetSheet(orderOrSheet);
        if (!sheet) return 0;

        let lastRow = -1;
        if (typeof sheet.getDataBounds === 'function') {
            const bounds = sheet.getDataBounds();
            lastRow = bounds.hasData ? bounds.maxR : -1;
        } else {
            root.OSA.core.forEachSheetCell(sheet, (cell, r) => {
                if (!isCellEmpty(cell) && r > lastRow) lastRow = r;
            });
        }

        if (lastRow <= 0) return 0;
        if (includeSummary) return lastRow;

        while (lastRow > 1 && isSummaryRow(sheet, lastRow)) {
            lastRow--;
        }
        return lastRow;
    }

    function getLastDataCol(orderOrSheet, maxRow = null) {
        let targetRef = orderOrSheet;
        let actualMaxRow = maxRow;
        // 智能多态：若仅传入单个正整数，且未传 maxRow，且无法按 order 匹配到对应工作表时，自动作为 maxRow 嗅探当前活动表
        if (typeof orderOrSheet === 'number' && (maxRow === null || maxRow === undefined)) {
            const allSheets = root.odinsheet?.getSheets?.() || [];
            if (orderOrSheet >= allSheets.length) {
                targetRef = null;
                actualMaxRow = orderOrSheet;
            }
        }
        const sheet = resolveTargetSheet(targetRef);
        if (!sheet) return 0;

        const hasRowCap = Number.isInteger(actualMaxRow) && actualMaxRow >= 0;
        let maxCol = -1;

        if (!hasRowCap && typeof sheet.getDataBounds === 'function') {
            const bounds = sheet.getDataBounds();
            return bounds.hasData ? Math.max(0, bounds.maxC) : 0;
        }

        root.OSA.core.forEachSheetCell(sheet, (cell, r, c) => {
            if (!isCellEmpty(cell)) {
                if (hasRowCap && r > actualMaxRow) return;
                if (c > maxCol) maxCol = c;
            }
        });
        return Math.max(0, maxCol);
    }

    // =========================================================================
    // 2. Sheet 生命周期特权 API
    // =========================================================================
    function addSheet(sheetName, isSwitch = true) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        const sheet = root.odinsheet.addSheet(sheetName, isSwitch);
        if (isSwitch) getChartService()?.updateSheetsChartVisibility?.(sheet.id);
        return sheet;
    }

    function copySheet(sourceRefOrName, newName, isSwitch = true) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        let src = sourceRefOrName;
        let dst = newName;
        if (typeof sourceRefOrName === 'string' && (newName === undefined || typeof newName === 'boolean')) {
            // 若单参数恰好匹配已存在工作表名，则优先将其作为源表复制；否则作为当前激活表的新副本名称
            if (typeof newName === 'boolean') isSwitch = newName;
            const existingSrc = root.odinsheet.resolveSheet?.(sourceRefOrName);
            if (existingSrc) {
                src = existingSrc;
                dst = undefined;
            } else {
                dst = sourceRefOrName;
                src = root.odinsheet.getActiveSheet()?.name;
            }
        }
        const srcSheet = resolveTargetSheet(src);
        const sheet = root.odinsheet.copySheet(srcSheet.id, dst, isSwitch);
        if (isSwitch && sheet) getChartService()?.updateSheetsChartVisibility?.(sheet.id);
        return sheet;
    }

    function getCellFormat(r, c, sheetRef) {
        if (!root.odinsheet) return {};
        if (typeof r === 'string') {
            const parsed = parseA1String(r);
            if (parsed) {
                if (parsed.row[0] !== parsed.row[1] || parsed.column[0] !== parsed.column[1]) {
                    return getRangeFormat(r, c ?? parsed.sheet);
                }
                sheetRef = c ?? parsed.sheet;
                r = parsed.row[0];
                c = parsed.column[0];
            }
        }
        let targetSheet = sheetRef;
        if (typeof sheetRef === 'object' && sheetRef !== null && sheetRef.sheet !== undefined) {
            targetSheet = sheetRef.sheet;
        }
        if (targetSheet !== undefined && targetSheet !== null && targetSheet !== '') {
            resolveTargetSheet(targetSheet);
        }
        return root.odinsheet.getCellFormat(r, c, targetSheet !== undefined && targetSheet !== null && targetSheet !== '' ? { sheet: targetSheet } : undefined) || {};
    }

    function getRangeFormat(range, sheetRef) {
        if (!root.odinsheet) return [];
        let targetRange = range;
        let targetSheet = sheetRef;
        if (typeof range === 'object' && range !== null && !Array.isArray(range.row) && range.range) {
            targetRange = range.range;
            targetSheet = range.sheet ?? sheetRef;
        }
        if (targetSheet !== undefined && targetSheet !== null && targetSheet !== '') {
            resolveTargetSheet(targetSheet);
        }
        return root.odinsheet.getRangeFormat({ range: targetRange, sheet: targetSheet }) || [];
    }

    function switchSheet(sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        const target = resolveTargetSheet(sheetRef);
        const res = root.odinsheet.switchSheet(target.id);
        getChartService()?.updateSheetsChartVisibility?.(root.odinsheet.activeSheetId);
        return res;
    }

    function deleteSheet(sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        if ((root.odinsheet.sheetOrder?.length || 0) <= 1) {
            throw new OperationValidationError("Workbook must have at least one sheet.");
        }
        const target = resolveTargetSheet(sheetRef);
        const targetId = target.id;
        root.odinsheet.deleteSheet(targetId);
        getChartService()?.clearBySheet?.(targetId);
        getChartService()?.updateSheetsChartVisibility?.(root.odinsheet.activeSheetId);
        return true;
    }

    function renameSheet(oldRefOrName, newName) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        const target = resolveTargetSheet(oldRefOrName);
        return root.odinsheet.renameSheet(target.id, newName);
    }

    function setSheetColor(color, sheetRef) {
        if (!root.odinsheet) return false;
        const sheet = resolveTargetSheet(sheetRef);
        if (!sheet) return false;
        root.odinsheet.takeSnapshot?.();
        const normalized = (color === null || color === undefined) ? '' : String(color).trim();
        if (!normalized || /^(none|reset|default)$/i.test(normalized)) {
            delete sheet.color;
        } else {
            sheet.color = normalized;
        }
        root.odinsheet._renderTabs?.();
        markChanged();
        return true;
    }

    function hideSheet(sheetRef) {
        if (!root.odinsheet) return false;
        const sheet = resolveTargetSheet(sheetRef);
        const allSheets = root.odinsheet.getSheets?.() || [];
        const visibleSheets = allSheets.filter(s => !s.hide);
        if (visibleSheets.length <= 1 && visibleSheets.includes(sheet)) {
            throw new OperationValidationError("Workbook must have at least one visible sheet.");
        }
        root.odinsheet.takeSnapshot?.();
        sheet.hide = 1;
        if (root.odinsheet.activeSheetId === sheet.id) {
            const nextActive = allSheets.find(s => s.id !== sheet.id && !s.hide);
            if (nextActive) {
                root.odinsheet.switchSheet(nextActive.id);
            }
        }
        root.odinsheet._renderTabs?.();
        root.odinsheet.render?.();
        markChanged();
        return true;
    }

    function showSheet(sheetRef) {
        const sheet = resolveTargetSheet(sheetRef);
        if (!sheet) return false;
        root.odinsheet.takeSnapshot?.();
        sheet.hide = 0;
        root.odinsheet._renderTabs?.();
        root.odinsheet.render?.();
        markChanged();
        return true;
    }

    // =========================================================================
    // 3. 视口冻结与行列尺寸
    // =========================================================================
    function setFrozen(type, rowFocus = 0, colFocus = 0, sheetRef, extraSheetRef) {
        if (!root.odinsheet) return;
        let targetType = type;
        let rFocus = rowFocus;
        let cFocus = colFocus;
        let targetSheet = (sheetRef !== undefined && sheetRef !== null && sheetRef !== '') ? sheetRef : extraSheetRef;

        if (typeof rowFocus === 'string' && !targetSheet) {
            targetSheet = rowFocus;
            rFocus = 0;
            cFocus = 0;
        } else if (typeof rowFocus === 'object' && rowFocus !== null) {
            targetSheet = rowFocus.sheet ?? rowFocus.name ?? targetSheet ?? rowFocus;
            rFocus = rowFocus.rowFocus ?? 0;
            cFocus = rowFocus.colFocus ?? 0;
        }
        if (typeof colFocus === 'string' && !targetSheet) {
            targetSheet = colFocus;
            cFocus = 0;
        } else if (typeof colFocus === 'object' && colFocus !== null) {
            targetSheet = colFocus.sheet ?? colFocus.name ?? targetSheet ?? colFocus;
            cFocus = colFocus.colFocus ?? 0;
        }
        rFocus = Number.isFinite(Number(rFocus)) ? Number(rFocus) : 0;
        cFocus = Number.isFinite(Number(cFocus)) ? Number(cFocus) : 0;
        if (targetSheet !== undefined && targetSheet !== null && targetSheet !== '') {
            resolveTargetSheet(targetSheet);
        }
        root.odinsheet.setFrozen(targetType, rFocus, cFocus, targetSheet);
    }

    function cancelFrozen(sheetRef) {
        if (!root.odinsheet) return;
        const target = resolveTargetSheet(sheetRef);
        root.odinsheet.cancelFrozen(target?.id);
    }

    function forwardGridSizeCall(methodName, idxOrMap, sizeOrEndIdx, sizeOrSheetRef, maybeSheetRef) {
        if (!root.odinsheet) return;
        const isColLetter = v => typeof v === 'string' && /^[A-Za-z]{1,3}$/.test(v.trim());
        const isRangeStart = typeof idxOrMap === 'number' || (methodName === 'setColumnWidth' && isColLetter(idxOrMap));
        const isRangeEnd = typeof sizeOrEndIdx === 'number' || (methodName === 'setColumnWidth' && isColLetter(sizeOrEndIdx));
        const isRangeCall = isRangeStart && isRangeEnd && typeof sizeOrSheetRef === 'number';
        if (isRangeCall) {
            const resolved = maybeSheetRef !== undefined ? resolveTargetSheet(maybeSheetRef) : null;
            root.odinsheet[methodName](idxOrMap, sizeOrEndIdx, sizeOrSheetRef, resolved ? { sheet: resolved.id } : undefined);
            return;
        }
        let targetPayload = idxOrMap;
        let targetSize = sizeOrEndIdx;
        let targetSheet = sizeOrSheetRef;
        if ((sizeOrEndIdx === null || sizeOrEndIdx === undefined || sizeOrEndIdx === '') && typeof sizeOrSheetRef === 'number') {
            targetSize = sizeOrSheetRef;
            targetSheet = maybeSheetRef;
        } else if (Array.isArray(idxOrMap) && typeof sizeOrEndIdx === 'number') {
            targetPayload = {};
            for (const item of idxOrMap) {
                targetPayload[String(item)] = sizeOrEndIdx;
            }
            targetSize = undefined;
        } else if (typeof idxOrMap === 'object' && idxOrMap !== null) {
            if (typeof sizeOrEndIdx === 'string' || (typeof sizeOrEndIdx === 'object' && sizeOrEndIdx !== null)) {
                targetSheet = sizeOrEndIdx;
                targetSize = undefined;
            }
        }
        const resolved = resolveTargetSheet(targetSheet);
        root.odinsheet[methodName](targetPayload, targetSize, resolved ? { sheet: resolved.id } : undefined);
    }

    function setColWidth(colIdxOrMap, widthOrEndCol, widthOrSheetRef, sheetRef) {
        forwardGridSizeCall('setColumnWidth', colIdxOrMap, widthOrEndCol, widthOrSheetRef, sheetRef);
    }

    function setRowHeight(rowIdxOrMap, heightOrEndRow, heightOrSheetRef, sheetRef) {
        forwardGridSizeCall('setRowHeight', rowIdxOrMap, heightOrEndRow, heightOrSheetRef, sheetRef);
    }

    // =========================================================================
    // 3.1 行列结构物理调整 (增/删/自适应) 与 原生数据排序
    // =========================================================================
    function insertRow(row, count = 1, sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        if (typeof count === 'string' && !sheetRef) {
            sheetRef = count;
            count = 1;
        } else if (typeof count === 'object' && count !== null && !sheetRef) {
            sheetRef = count.sheet || count;
            count = count.count || 1;
        }
        const r = Number(row);
        const cnt = Math.max(1, Number(count) || 1);
        const target = resolveTargetSheet(sheetRef);
        root.odinsheet.insertRow(r, cnt, target ? { sheet: target.id } : undefined);
        return true;
    }

    function deleteRow(row, count = 1, sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        if (typeof count === 'string' && !sheetRef) {
            sheetRef = count;
            count = 1;
        } else if (typeof count === 'object' && count !== null && !sheetRef) {
            sheetRef = count.sheet || count;
            count = count.count || 1;
        }
        const r = Number(row);
        const cnt = Math.max(1, Number(count) || 1);
        const target = resolveTargetSheet(sheetRef);
        root.odinsheet.deleteRow(r, cnt, target ? { sheet: target.id } : undefined);
        return true;
    }

    function insertCol(col, count = 1, sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        if (typeof count === 'string' && !sheetRef) {
            sheetRef = count;
            count = 1;
        } else if (typeof count === 'object' && count !== null && !sheetRef) {
            sheetRef = count.sheet || count;
            count = count.count || 1;
        }
        const c = typeof col === 'string' && isNaN(Number(col)) ? colLetterToIdx(col) : Number(col);
        const cnt = Math.max(1, Number(count) || 1);
        const target = resolveTargetSheet(sheetRef);
        root.odinsheet.insertCol(c, cnt, target ? { sheet: target.id } : undefined);
        return true;
    }

    function deleteCol(col, count = 1, sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        if (typeof count === 'string' && !sheetRef) {
            sheetRef = count;
            count = 1;
        } else if (typeof count === 'object' && count !== null && !sheetRef) {
            sheetRef = count.sheet || count;
            count = count.count || 1;
        }
        const c = typeof col === 'string' && isNaN(Number(col)) ? colLetterToIdx(col) : Number(col);
        const cnt = Math.max(1, Number(count) || 1);
        const target = resolveTargetSheet(sheetRef);
        root.odinsheet.deleteCol(c, cnt, target ? { sheet: target.id } : undefined);
        return true;
    }

    function resolveExplicitRangeHasHeader(sheet, rawRange, explicitHasHeader) {
        if (explicitHasHeader !== undefined) return Boolean(explicitHasHeader);
        if (!sheet || !rawRange) return true;
        const norm = root.OSA?.core?.normalizeRange ? root.OSA.core.normalizeRange(rawRange) : null;
        if (!norm || !Array.isArray(norm.row)) return true;
        const headerR = detectHeaderRowIndex(sheet);
        if (norm.row[0] <= headerR) return true;
        if (norm.row[0] === headerR + 1) return false;
        const c0 = Math.max(0, norm.column?.[0] ?? 0);
        const c1 = Math.min(norm.column?.[1] ?? 29, (sheet.colCount || 60) - 1, 30);
        // 若选区首行紧邻非空前一行，说明其是当前主表的数据子区域而非独立子表
        for (let c = c0; c <= c1; c++) {
            if (!isCellEmpty(readCell(sheet, norm.row[0] - 1, c))) return false;
        }
        // 仅当选区上方存在空行分隔时，首行需至少包含一个非空非数字文本格才视为表头
        let hasText = false;
        for (let c = c0; c <= c1; c++) {
            const cell = readCell(sheet, norm.row[0], c);
            if (isCellEmpty(cell)) continue;
            if (cell && typeof cell === 'object' && typeof cell.f === 'string' && cell.f.trim().startsWith('=')) return false;
            if ((typeof cell?.v === 'number' && Number.isFinite(cell.v)) || parseNumericScalar(getPlainCellText(cell)) !== null) return false;
            hasText = true;
        }
        return hasText;
    }

    function sortRange(col = 0, order = 'asc', hasHeader, range, sheetRef) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet instance not ready.");
        let explicitHasHeader = (typeof hasHeader === 'boolean') ? hasHeader : undefined;
        if (typeof hasHeader === 'string') {
            range = hasHeader;
        } else if (typeof hasHeader === 'object' && hasHeader !== null) {
            const opts = hasHeader;
            if (opts.row && opts.column) {
                range = opts;
            } else {
                if (opts.hasHeader !== undefined) explicitHasHeader = Boolean(opts.hasHeader);
                range = opts.range ?? range;
                sheetRef = opts.sheet ?? sheetRef;
            }
        }
        if (range && typeof range === 'object' && !Array.isArray(range.row) && (range.range || range.cellrange)) {
            if (!sheetRef && range.sheet) sheetRef = range.sheet;
            range = range.range || range.cellrange;
        }
        const sheet = resolveTargetSheet(sheetRef);
        const headerR = sheet ? detectHeaderRowIndex(sheet) : 0;
        const effectiveHasHeader = resolveExplicitRangeHasHeader(sheet, range, explicitHasHeader);
        let c = 0;
        if (typeof col === 'number' && Number.isFinite(col)) {
            c = col;
        } else if (typeof col === 'string') {
            const s = col.trim();
            let matchedHeader = -1;
            if (sheet) {
                const maxCol = getLastDataCol(sheet);
                for (let ci = 0; ci <= maxCol; ci++) {
                    if (getPlainCellText(readCell(sheet, headerR, ci)).toLowerCase() === s.toLowerCase()) {
                        matchedHeader = ci;
                        break;
                    }
                }
            }
            if (matchedHeader >= 0) c = matchedHeader;
            else if (/^[A-Za-z]{1,3}$/.test(s)) c = colLetterToIdx(s);
            else if (!isNaN(Number(s))) c = Number(s);
        }
        let effectiveRange = range;
        if (effectiveRange && sheet && root.OSA?.core?.normalizeRange) {
            const norm = root.OSA.core.normalizeRange(effectiveRange);
            if (norm && Array.isArray(norm.row) && Array.isArray(norm.column)) {
                const minDataEnd = norm.row[0] + (effectiveHasHeader ? 1 : 0);
                let r1 = norm.row[1];
                while (r1 > minDataEnd && isSummaryRow(sheet, r1)) {
                    r1--;
                }
                if (r1 !== norm.row[1]) {
                    effectiveRange = { row: [norm.row[0], r1], column: norm.column.slice() };
                }
            }
        }
        if (!effectiveRange && sheet) {
            effectiveRange = {
                row: [headerR, Math.max(headerR + 1, getLastDataRow(false, sheet))],
                column: [0, Math.max(0, getLastDataCol(sheet))]
            };
        }
        const res = root.odinsheet.sortRange(c, order, { hasHeader: effectiveHasHeader, range: effectiveRange, sheet: sheetRef });
        return Boolean(res);
    }

    function filterRange(rulesOrCol, op = 'contains', val = '', setting = {}) {
        if (!root.odinsheet || typeof root.odinsheet.filterRange !== 'function') {
            throw new OperationValidationError("OdinSheet filter engine not ready.");
        }
        const isRulesArr = Array.isArray(rulesOrCol);
        const isObjRule = !isRulesArr && rulesOrCol && typeof rulesOrCol === 'object';
        let rawOpts = setting;
        let arrLogic = null;
        if (isObjRule) {
            rawOpts = rulesOrCol;
        } else if (isRulesArr) {
            if (typeof op === 'object' && op !== null) {
                rawOpts = op;
            } else {
                if (typeof op === 'string' && /^(and|or)$/i.test(op.trim())) {
                    arrLogic = op.trim().toLowerCase();
                }
                if (typeof val === 'object' && val !== null) {
                    rawOpts = val;
                }
            }
        }
        const targetSheet = validateSettingSheet(rawOpts) || root.odinsheet.getActiveSheet();
        const opts = (rawOpts && typeof rawOpts === 'object') ? { ...rawOpts } : {};
        if (arrLogic && !opts.logic && !opts.matchMode) {
            opts.logic = arrLogic;
        }
        const explicitRange = opts.range || opts.cellrange;
        if (!explicitRange && targetSheet) {
            const headerR = detectHeaderRowIndex(targetSheet);
            const lastRow = Math.max(headerR + 1, getLastDataRow(false, targetSheet));
            const lastCol = Math.max(0, getLastDataCol(targetSheet));
            opts.range = { row: [headerR, lastRow], column: [0, lastCol] };
        } else if (explicitRange && targetSheet) {
            let effectiveHasHeader = opts.hasHeader;
            if (effectiveHasHeader === undefined) {
                const inferredHasHeader = resolveExplicitRangeHasHeader(targetSheet, explicitRange, undefined);
                if (!inferredHasHeader) {
                    opts.hasHeader = false;
                    effectiveHasHeader = false;
                    if (!Number.isInteger(opts.headerRow)) opts.headerRow = detectHeaderRowIndex(targetSheet);
                } else {
                    effectiveHasHeader = true;
                }
            }
            if (root.OSA?.core?.normalizeRange) {
                const norm = root.OSA.core.normalizeRange(explicitRange);
                if (norm && Array.isArray(norm.row) && Array.isArray(norm.column)) {
                    const minDataEnd = norm.row[0] + (effectiveHasHeader ? 1 : 0);
                    let r1 = norm.row[1];
                    while (r1 > minDataEnd && isSummaryRow(targetSheet, r1)) {
                        r1--;
                    }
                    if (r1 !== norm.row[1]) {
                        opts.range = { row: [norm.row[0], r1], column: norm.column.slice() };
                        delete opts.cellrange;
                    }
                }
            }
        }
        if (isObjRule) return root.odinsheet.filterRange(opts);
        if (isRulesArr) return root.odinsheet.filterRange(rulesOrCol, opts);
        return root.odinsheet.filterRange(rulesOrCol, op, val, opts);
    }

    function clearFilter(sheetRef) {
        if (!root.odinsheet || typeof root.odinsheet.clearFilter !== 'function') return false;
        if (sheetRef) {
            const sheet = resolveTargetSheet(sheetRef);
            if (sheet && sheet.id !== root.odinsheet.activeSheetId) {
                if (sheet.hiddenRows) sheet.hiddenRows.clear();
                sheet.filterRules = [];
                sheet.filter_select = null;
                root.odinsheet.render();
                markChanged();
                return true;
            }
        }
        root.odinsheet.clearFilter();
        return true;
    }

    function autoFit(type = 'col', indexOrRange = null, sheetRef, extraSheetRef) {
        if (!root.odinsheet) return false;
        type = unwrapSettingObj(type);
        indexOrRange = unwrapSettingObj(indexOrRange);
        sheetRef = unwrapSettingObj(sheetRef);
        if (type && typeof type === 'object' && !Array.isArray(type) && !Array.isArray(type.row) && !Array.isArray(type.column)) {
            const opt = type;
            type = opt.type || 'col';
            if (indexOrRange === null || indexOrRange === undefined) indexOrRange = opt.range ?? opt.cellrange ?? null;
            if (sheetRef === undefined || sheetRef === null || sheetRef === '') sheetRef = opt.sheet ?? opt.order ?? opt.name;
        }
        if ((sheetRef === undefined || sheetRef === null || sheetRef === '') && extraSheetRef !== undefined) {
            sheetRef = unwrapSettingObj(extraSheetRef);
        }
        if (sheetRef && typeof sheetRef === 'object' && !Array.isArray(sheetRef) && !sheetRef.data && !sheetRef.id) {
            if ((indexOrRange === null || indexOrRange === undefined) && (sheetRef.range !== undefined || sheetRef.cellrange !== undefined)) {
                indexOrRange = sheetRef.range ?? sheetRef.cellrange;
            }
            sheetRef = sheetRef.sheet ?? sheetRef.order ?? sheetRef.name;
        }
        if (indexOrRange && typeof indexOrRange === 'object' && !Array.isArray(indexOrRange) && !Array.isArray(indexOrRange.row) && !Array.isArray(indexOrRange.column)) {
            if (sheetRef === undefined || sheetRef === null || sheetRef === '') {
                sheetRef = indexOrRange.sheet ?? indexOrRange.order ?? indexOrRange.name;
            }
            indexOrRange = indexOrRange.range ?? indexOrRange.cellrange ?? null;
        }
        if (typeof indexOrRange === 'string') {
            const parsed = parseA1String(indexOrRange);
            if ((sheetRef === undefined || sheetRef === null || sheetRef === '') && parsed?.sheet) {
                sheetRef = parsed.sheet;
            } else if (!parsed && root.odinsheet.resolveSheet(indexOrRange) && !/^[A-Za-z]{1,3}(:[A-Za-z]{1,3})?$/.test(indexOrRange.trim())) {
                sheetRef = indexOrRange;
                indexOrRange = null;
            }
        }
        if (sheetRef !== undefined && sheetRef !== null && sheetRef !== '') {
            resolveTargetSheet(sheetRef);
        }
        const res = root.odinsheet.autoFit(type, indexOrRange, sheetRef !== undefined && sheetRef !== null && sheetRef !== '' ? { sheet: sheetRef } : undefined);
        return Boolean(res);
    }

    function unwrapSettingObj(setting) {
        if (Array.isArray(setting) && setting.length === 1 && setting[0] && typeof setting[0] === 'object' && !Array.isArray(setting[0])) {
            return setting[0];
        }
        return setting;
    }

    function expandRangeSettings(setting) {
        const s = unwrapSettingObj(setting);
        if (typeof s === 'string' && s.includes(',')) {
            const parts = s.split(',').map(p => p.trim()).filter(Boolean);
            return parts.length > 1 ? parts : [s];
        }
        if (s && typeof s === 'object' && !Array.isArray(s) && typeof s.range === 'string' && s.range.includes(',')) {
            const parts = s.range.split(',').map(p => p.trim()).filter(Boolean);
            if (parts.length > 1) {
                return parts.map(range => ({ ...s, range }));
            }
        }
        return [s];
    }

    function setBorders(borderType = 'all', color = '#000000', style = '1', setting = {}) {
        if (!root.odinsheet) return false;
        if (typeof borderType === 'object' && borderType !== null) {
            const opt = borderType;
            borderType = opt.borderType || opt.type || opt.rangeType || 'all';
            color = opt.color || '#000000';
            style = opt.style || '1';
            setting = opt.setting || opt;
        }
        let ok = false;
        for (const seg of expandRangeSettings(setting)) {
            validateSettingSheet(seg);
            if (root.odinsheet.setRangeBorders(borderType, color, style, seg)) ok = true;
        }
        return ok;
    }

    // =========================================================================
    // 4. 条件格式特权规则
    // =========================================================================
    function inferContrastTextColor(bgColor) {
        const s = String(bgColor || '').trim();
        const m = s.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);
        if (!m) return '#1e293b';
        const hex = m[1].length === 3
            ? m[1].split('').map(c => c + c).join('')
            : m[1];
        const r = parseInt(hex.slice(0, 2), 16);
        const g = parseInt(hex.slice(2, 4), 16);
        const b = parseInt(hex.slice(4, 6), 16);
        const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
        if (lum < 0.52) return '#ffffff';
        const max = Math.max(r, g, b);
        const min = Math.min(r, g, b);
        if (max - min >= 18) {
            if (g >= r + 12 && g >= b + 6) return '#137333';
            if (r >= g + 16 && r >= b + 16) return '#c5221f';
            if (r >= b + 20 && g >= b + 15) return '#b06000';
            if (b >= r + 14 && b >= g + 6) return '#1e40af';
        }
        return '#1e293b';
    }

    function unwrapStyleAndSheet(bgArg, fcArg, sheetRef, defaultBg, defaultFc) {
        let nextSheet = sheetRef;
        let bg = bgArg;
        let fc = fcArg;
        if (typeof bg === 'object' && bg !== null) {
            if (!nextSheet && (bg.sheet || bg.order || bg.name)) nextSheet = bg.sheet || bg.order || bg.name;
            if (bg.textColor || bg.fcColor) fc = bg.textColor || bg.fcColor;
            bg = bg.cellColor || bg.bgColor;
        }
        if (typeof fc === 'object' && fc !== null) {
            if (!nextSheet && (fc.sheet || fc.order || fc.name)) nextSheet = fc.sheet || fc.order || fc.name;
            fc = fc.textColor || fc.fcColor;
        }
        if (typeof nextSheet === 'object' && nextSheet !== null && !nextSheet.data && !nextSheet.id) {
            nextSheet = nextSheet.sheet || nextSheet.order || nextSheet.name;
        }
        const hasExplicitBg = bg !== undefined && bg !== null && bg !== '';
        const hasExplicitFc = fc !== undefined && fc !== null && fc !== '';
        const resolvedBg = hasExplicitBg ? bg : defaultBg;
        let resolvedFc;
        if (hasExplicitFc) {
            resolvedFc = fc;
        } else if (hasExplicitBg && defaultFc !== undefined) {
            resolvedFc = inferContrastTextColor(resolvedBg);
        } else {
            resolvedFc = defaultFc;
        }
        return {
            bgColor: resolvedBg,
            textColor: resolvedFc,
            sheetRef: nextSheet
        };
    }

    function setConditionalFormat(ruleType, thresholdValue, range, cellColor, textColor, sheetRef) {
        if (!root.odinsheet) return;
        if (typeof ruleType === 'object' && ruleType !== null) {
            const opt = ruleType;
            ruleType = opt.ruleType || opt.type || opt.conditionName || 'greaterThan';
            thresholdValue = opt.thresholdValue ?? opt.threshold ?? opt.conditionValue ?? opt.value;
            range = opt.range || opt.cellrange;
            cellColor = opt.cellColor || opt.bgColor || opt.format?.cellColor;
            textColor = opt.textColor || opt.fcColor || opt.format?.textColor;
            sheetRef = opt.sheet || opt.order;
        }
        if ((!sheetRef || sheetRef === '') && range && typeof range === 'object' && !Array.isArray(range) && range.sheet) {
            sheetRef = range.sheet;
        }
        const isHexColor = (v) => typeof v === 'string' && /^#([0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i.test(v.trim());
        if (isHexColor(range)) {
            const tailArgs = [cellColor, textColor, sheetRef];
            const rangeObjIdx = tailArgs.findIndex(arg => arg && typeof arg === 'object' && !Array.isArray(arg) && (arg.range || arg.cellrange));
            if (rangeObjIdx >= 0) {
                const targetObj = tailArgs[rangeObjIdx];
                const colors = [range, ...tailArgs.filter((arg, idx) => idx !== rangeObjIdx && isHexColor(arg))];
                const extraSheet = tailArgs.find((arg, idx) => idx !== rangeObjIdx && typeof arg === 'string' && arg.trim() && !isHexColor(arg));
                range = targetObj.range || targetObj.cellrange;
                sheetRef = targetObj.sheet || targetObj.order || extraSheet;
                cellColor = colors[0];
                textColor = colors[1];
            }
        }
        if (isHexColor(sheetRef)) {
            const colors = [cellColor, textColor, sheetRef].filter(isHexColor);
            if (colors.length > 0) {
                cellColor = colors[0];
                textColor = colors[1];
                sheetRef = undefined;
            }
        }
        const specialTypes = ['dataBar', 'colorGradation', 'icons'];
        const isSpecial = specialTypes.includes(String(ruleType));
        const unwrapped = unwrapStyleAndSheet(cellColor, textColor, sheetRef, isSpecial ? undefined : '#fce8e6', isSpecial ? undefined : '#c5221f');
        cellColor = unwrapped.bgColor;
        textColor = unwrapped.textColor;
        sheetRef = unwrapped.sheetRef;
        if (sheetRef !== undefined && sheetRef !== null && sheetRef !== '') {
            resolveTargetSheet(sheetRef);
        }
        const normList = root.OSA?.core?.normalizeRangeList ? root.OSA.core.normalizeRangeList(range) : range;
        if (isSpecial) {
            const fmt = (typeof thresholdValue === 'object' && thresholdValue !== null && !Array.isArray(thresholdValue))
                ? thresholdValue
                : { ...(cellColor ? { cellColor } : {}), ...(textColor ? { textColor } : {}) };
            root.odinsheet.setRangeConditionalFormat(String(ruleType), {
                cellrange: normList,
                range: normList,
                sheet: sheetRef,
                format: fmt
            });
        } else {
            const condVal = Array.isArray(thresholdValue) ? thresholdValue : (thresholdValue !== undefined && thresholdValue !== null ? [thresholdValue] : []);
            root.odinsheet.setRangeConditionalFormatDefault(ruleType, condVal, {
                cellrange: normList,
                range: normList,
                sheet: sheetRef,
                format: { cellColor, textColor }
            });
        }
    }

    function setRowConditionalFormat(leftCol, operator, rightColOrVal, range, bgColor, textColor, sheetRef) {
        if (range && typeof range === 'object' && !Array.isArray(range.row) && (range.range || range.cellrange)) {
            if (!sheetRef && range.sheet) sheetRef = range.sheet;
            range = range.range || range.cellrange;
        }
        const unwrapped = unwrapStyleAndSheet(bgColor, textColor, sheetRef, '#fce8e6', '#c5221f');
        bgColor = unwrapped.bgColor;
        textColor = unwrapped.textColor;
        sheetRef = unwrapped.sheetRef;
        const sheet = resolveTargetSheet(sheetRef);
        if (!sheet) return;

        const normRange = range && root.OSA?.core?.normalizeRange ? root.OSA.core.normalizeRange(range) : range;
        const headerR = detectHeaderRowIndex(sheet);
        const lastRow = getLastDataRow(false, sheet);
        const maxCol = getLastDataCol(sheet, lastRow);
        const r0 = normRange?.row ? normRange.row[0] : (headerR + 1);
        const r1 = normRange?.row ? normRange.row[1] : lastRow;

        const resolveColIdx = (colSpec, requireExistingBound = false) => {
            if (typeof colSpec === 'number') return colSpec;
            const str = String(colSpec ?? '').trim();
            for (let c = 0; c <= maxCol; c++) {
                if (getPlainCellText(readCell(sheet, headerR, c)).toLowerCase() === str.toLowerCase()) return c;
            }
            if (/^[a-zA-Z]{1,3}$/.test(str)) {
                const idx = colLetterToIdx(str);
                if (!requireExistingBound || idx <= maxCol) return idx;
            }
            return -1;
        };

        const lIdx = resolveColIdx(leftCol, false);
        if (lIdx < 0) return;
        root.odinsheet?.takeSnapshot?.();

        let rIdx = -1;
        let constNum = null;
        const isScalarArray = Array.isArray(rightColOrVal);
        if (typeof rightColOrVal === 'number') {
            constNum = rightColOrVal;
        } else if (!isScalarArray) {
            const trimmedRight = String(rightColOrVal ?? '').trim();
            const numTry = Number(trimmedRight);
            if (!isNaN(numTry) && trimmedRight !== '') {
                constNum = numTry;
            } else {
                rIdx = resolveColIdx(rightColOrVal, true);
            }
        }

        const normOp = String(operator || '==').trim().toLowerCase();
        const isRankOp = ['top', 'top10', 'bottom', 'bottom10', 'aboveaverage', 'belowaverage'].includes(normOp);
        const isNumericOp = ['>', '>=', '<', '<=', '=', '==', '===', '!=', '<>', '!=='].includes(normOp);

        let rankCutoff = null;
        let colAvg = null;
        if (isRankOp) {
            const colNums = [];
            for (let r = r0; r <= r1; r++) {
                const v = getPlainCellNumber(readCell(sheet, r, lIdx));
                if (v !== null && !Number.isNaN(v)) colNums.push(v);
            }
            if (colNums.length > 0) {
                if (normOp === 'aboveaverage' || normOp === 'belowaverage') {
                    colAvg = colNums.reduce((a, b) => a + b, 0) / colNums.length;
                } else {
                    const isBottom = normOp.startsWith('bottom');
                    const sorted = colNums.slice().sort((a, b) => isBottom ? a - b : b - a);
                    const kRaw = constNum !== null ? constNum : Number(rightColOrVal);
                    const k = (!Number.isNaN(kRaw) && kRaw > 0)
                        ? Math.min(sorted.length, Math.floor(kRaw))
                        : Math.min(sorted.length, 10);
                    rankCutoff = sorted[k - 1];
                }
            }
        }

        for (let r = r0; r <= r1; r++) {
            const lCell = readCell(sheet, r, lIdx);
            const rCell = rIdx >= 0 ? readCell(sheet, r, rIdx) : null;
            const lVal = getPlainCellNumber(lCell);
            const rVal = rIdx >= 0 ? getPlainCellNumber(rCell) : constNum;

            let match = false;
            if (isRankOp) {
                if (lVal !== null) {
                    if (normOp === 'aboveaverage') match = colAvg !== null && lVal > colAvg;
                    else if (normOp === 'belowaverage') match = colAvg !== null && lVal < colAvg;
                    else if (rankCutoff !== null) match = normOp.startsWith('bottom') ? lVal <= rankCutoff : lVal >= rankCutoff;
                }
            } else if (isNumericOp && lVal !== null && rVal !== null) {
                if (normOp === '>') match = lVal > rVal;
                else if (normOp === '>=') match = lVal >= rVal;
                else if (normOp === '<') match = lVal < rVal;
                else if (normOp === '<=') match = lVal <= rVal;
                else if (normOp === '=' || normOp === '==' || normOp === '===') match = lVal === rVal;
                else if (normOp === '!=' || normOp === '<>' || normOp === '!==') match = lVal !== rVal;
            } else if (!['>', '>=', '<', '<='].includes(normOp)) {
                const targetVal = rIdx >= 0 ? getPlainCellText(rCell) : rightColOrVal;
                match = root.OSA.core.matchesFilterCondition(lCell, operator, targetVal);
            }

            if (match) {
                const cStart = normRange?.column ? normRange.column[0] : 0;
                const cEnd = normRange?.column ? normRange.column[1] : maxCol;
                sheet.expandTo(r + 1, cEnd + 1);
                for (let c = cStart; c <= cEnd; c++) {
                    let cell = sheet.getCell(r, c);
                    if (!cell) {
                        cell = { v: null, m: '' };
                        sheet.data[r][c] = cell;
                    }
                    cell.bg = bgColor;
                    if (textColor) cell.fc = textColor;
                }
            }
        }

        root.odinsheet.render();
        markChanged();
    }

    function clearConditionalFormat(sheetRef) {
        const sheet = resolveTargetSheet(sheetRef);
        if (sheet) {
            root.odinsheet?.takeSnapshot?.();
            sheet.conditionFormat = [];
            sheet.condFormats = [];
            root.odinsheet.render();
            markChanged();
        }
    }

    // =========================================================================
    // 5. 多维数据透视引擎 (createPivotTable)
    // =========================================================================
    function inferSmartAggType(name, isNumeric) {
        if (!isNumeric) return 'COUNT';
        if (/率|比|percent|rate|ratio|margin|平均|均值|avg|average/i.test(name)) return 'AVERAGE';
        return 'SUM';
    }

    // 确定性安全四则算术解析器 (零 eval，支持 SUM/AVG 包裹、[字段名]/'字段名'/"字段名"/裸字段名替换、括号与正负号)
    function evaluateSafeFormula(formulaStr, varMap) {
        if (!formulaStr || typeof formulaStr !== 'string') return 0;
        let expr = formulaStr.trim().replace(/^=/, '');

        // 0. 兼容 Excel 透视计算字段常见的聚合函数包裹 (如 SUM(销售额) - SUM(成本))
        while (/\b(?:SUM|AVERAGE|AVG)\s*\(([^()]+)\)/i.test(expr)) {
            expr = expr.replace(/\b(?:SUM|AVERAGE|AVG)\s*\(([^()]+)\)/gi, '($1)');
        }

        // 1. 优先替换 [字段名]、'字段名'、"字段名"
        expr = expr.replace(/\[([^\]]+)\]|'([^']+)'|"([^"]+)"/g, (_, brk, sq, dq) => {
            const key = String(brk ?? sq ?? dq ?? '').trim().toLowerCase();
            const val = varMap.get(key);
            return Number.isFinite(val) ? `(${val})` : '0';
        });

        // 2. 按字段名长度降序替换裸字段名（严格匹配词法边界，避免截断或覆盖长名称或子串）
        const sortedEntries = Array.from(varMap.entries()).sort((a, b) => b[0].length - a[0].length);
        for (const [k, val] of sortedEntries) {
            if (!k) continue;
            const escaped = k.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&');
            const pattern = new RegExp(`(?<![a-zA-Z0-9_\u4e00-\u9fa5])${escaped}(?![a-zA-Z0-9_\u4e00-\u9fa5])`, 'gi');
            expr = expr.replace(pattern, Number.isFinite(val) ? `(${val})` : '0');
        }

        // 3. 词法校验与递归下降求值
        const tokens = [];
        let i = 0;
        while (i < expr.length) {
            const ch = expr[i];
            if (/\s/.test(ch)) { i++; continue; }
            if ('+-*/()'.includes(ch)) { tokens.push(ch); i++; continue; }
            if (/[0-9.]/.test(ch)) {
                let numStr = '';
                while (i < expr.length && /[0-9.]/.test(expr[i])) numStr += expr[i++];
                const n = Number(numStr);
                tokens.push(Number.isFinite(n) ? n : 0);
                continue;
            }
            // 遇到未知标识符视为 0，绝不抛错中断
            while (i < expr.length && !/[\s+\-*/()]/.test(expr[i])) i++;
            tokens.push(0);
        }

        let pos = 0;
        function parseExpr() {
            let val = parseTerm();
            while (pos < tokens.length && (tokens[pos] === '+' || tokens[pos] === '-')) {
                const op = tokens[pos++];
                const right = parseTerm();
                val = op === '+' ? val + right : val - right;
            }
            return val;
        }
        function parseTerm() {
            let val = parseFactor();
            while (pos < tokens.length && (tokens[pos] === '*' || tokens[pos] === '/')) {
                const op = tokens[pos++];
                const right = parseFactor();
                val = op === '*' ? val * right : (right === 0 ? 0 : val / right);
            }
            return val;
        }
        function parseFactor() {
            if (tokens[pos] === '+') { pos++; return parseFactor(); }
            if (tokens[pos] === '-') { pos++; return -parseFactor(); }
            if (tokens[pos] === '(') {
                pos++;
                const val = parseExpr();
                if (tokens[pos] === ')') pos++;
                return val;
            }
            const tok = tokens[pos++];
            return typeof tok === 'number' ? tok : 0;
        }

        const result = parseExpr();
        return Number.isFinite(result) ? cleanFloat(result) : 0;
    }

    function createPivotTable(options = {}) {
        if (!root.odinsheet) throw new OperationValidationError("OdinSheet is not ready.");

        const activeSheet = root.odinsheet.getActiveSheet();
        if (!activeSheet) throw new SheetNotFoundError("No active sheet found.");

        const sourceSheet = root.odinsheet.resolveSheet(options.sourceSheet) || activeSheet;
        const sData = extractDenseMatrix(sourceSheet);
        const lastDataRow = getLastDataRow(false, sourceSheet);
        if (!Array.isArray(sData) || lastDataRow <= 0) {
            throw new OperationValidationError(`Source sheet "${sourceSheet.name}" has no valid data.`);
        }

        const headerRowIdx = detectHeaderRowIndex(sourceSheet, lastDataRow);
        const headerRow = sData[headerRowIdx] || [];
        const maxC = getLastDataCol(sourceSheet, lastDataRow);

        const normAgg = (agg) => {
            const up = String(agg || 'SUM').trim().toUpperCase();
            return up === 'AVG' ? 'AVERAGE' : (['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'].includes(up) ? up : 'SUM');
        };

        const isColumnNumeric = (colIdx) => {
            for (let r = headerRowIdx + 1; r <= Math.min(lastDataRow, headerRowIdx + 10); r++) {
                const cell = sData[r]?.[colIdx];
                if (getPlainCellText(cell) !== '') return getPlainCellNumber(cell) !== null;
            }
            return false;
        };

        const resolveCol = (spec, isVal = false) => {
            if (spec === undefined || spec === null) return null;
            let explicitAgg = options.sumType || null;
            let filterVal = null;
            let filterOp = null;
            if (typeof spec === 'object') {
                explicitAgg = spec.sumtype || spec.sumType || spec.agg || explicitAgg;
                filterVal = spec.selectedValues ?? spec.values ?? spec.value ?? spec.val ?? spec.filterVal ?? null;
                filterOp = spec.op || spec.operator || null;
                spec = spec.name ?? spec.field ?? spec.index ?? spec.col;
            }
            let colIdx = typeof spec === 'number' ? spec : -1;
            if (typeof spec === 'string') {
                const s = spec.trim().toLowerCase();
                colIdx = headerRow.findIndex(c => getPlainCellText(c).toLowerCase() === s);
                if (colIdx === -1 && /^[a-z]{1,2}$/i.test(s)) colIdx = colLetterToIdx(s);
            }
            if (colIdx < 0 || colIdx > maxC) return null;
            const name = getPlainCellText(headerRow[colIdx]) || `Col${colIdx + 1}`;
            const isNum = isColumnNumeric(colIdx);
            const sumtype = explicitAgg ? normAgg(explicitAgg) : inferSmartAggType(name, isNum);
            return {
                index: colIdx,
                name,
                sumtype,
                filterVal,
                filterOp: filterOp || (Array.isArray(filterVal) ? 'in' : '=='),
                fullname: isVal ? `${sumtype}:${name}` : name
            };
        };

        const toArr = v => Array.isArray(v) ? v : (v !== undefined && v !== null ? [v] : []);
        const rawRowSpecs = toArr(options.rows ?? options.row);
        const rawColSpecs = toArr(options.columns ?? options.col);
        const rawValSpecs = toArr(options.values ?? options.value);

        const inlineCalcFromValues = rawValSpecs.filter(s => s && typeof s === 'object' && String(s.formula || '').trim() && String(s.name || s.field || '').trim());
        const calcItems = [
            ...toArr(options.calculatedFields),
            ...inlineCalcFromValues.map(s => ({ name: String(s.name || s.field).trim(), formula: String(s.formula).trim() }))
        ].filter(cf => cf && String(cf.name || '').trim() && String(cf.formula || '').trim());
        const calcFieldNameSet = new Set(calcItems.map(cf => String(cf.name).trim().toLowerCase()));

        const rowItems = rawRowSpecs.map(x => resolveCol(x, false)).filter(Boolean);
        const colItems = rawColSpecs.map(x => resolveCol(x, false)).filter(Boolean);
        const valSpecsWithoutDeclaredCalc = rawValSpecs.filter(s => {
            if (s && typeof s === 'object' && String(s.formula || '').trim()) return false;
            const rawName = (s && typeof s === 'object') ? (s.name ?? s.field ?? s.col) : s;
            return !(typeof rawName === 'string' && calcFieldNameSet.has(rawName.trim().toLowerCase()));
        });
        const valItems = valSpecsWithoutDeclaredCalc.map(x => resolveCol(x, true)).filter(Boolean);

        const formatMissingFieldError = (roleLabel, specs, resolvedCount) => {
            if (specs.length === 0 || resolvedCount >= specs.length) return;
            const unresolved = specs.filter(s => !resolveCol(s, roleLabel === 'value')).map(s => {
                if (s && typeof s === 'object') return s.name ?? s.field ?? s.index ?? s.col ?? JSON.stringify(s);
                return String(s);
            });
            const avail = [];
            for (let c = 0; c <= maxC; c++) {
                const h = getPlainCellText(headerRow[c]);
                if (h) avail.push(`${colIdxToLetter(c)}:"${h}"`);
            }
            throw new OperationValidationError(`Unrecognized pivot ${roleLabel} field(s): [${unresolved.join(', ')}] in "${sourceSheet.name}". Available columns: [${avail.join(', ')}].`);
        };
        formatMissingFieldError('row', rawRowSpecs, rowItems.length);
        formatMissingFieldError('column', rawColSpecs, colItems.length);
        formatMissingFieldError('value', valSpecsWithoutDeclaredCalc, valItems.length);

        // 解析筛选器 (支持数组 [{ col/field/name, op?, val/value/values }] 或键值映射 { Region: 'East' })
        const rawFilters = options.filters ?? options.filter;
        const rawFilterSpecs = Array.isArray(rawFilters)
            ? rawFilters
            : (rawFilters && typeof rawFilters === 'object'
                ? Object.entries(rawFilters).map(([k, v]) => ({ field: k, value: v }))
                : []);
        const filterItems = rawFilterSpecs.map(x => resolveCol(x, false)).filter(Boolean);
        formatMissingFieldError('filter', rawFilterSpecs, filterItems.length);

        if (rowItems.length === 0) {
            const firstDim = headerRow.findIndex((c, idx) => getPlainCellText(c) !== '' && !isColumnNumeric(idx));
            const fallbackDim = resolveCol(firstDim >= 0 ? firstDim : 0, false);
            if (fallbackDim) rowItems.push(fallbackDim);
        }
        if (valItems.length === 0 && calcItems.length === 0) {
            for (let c = 0; c <= maxC; c++) {
                if (isColumnNumeric(c)) {
                    valItems.push(resolveCol(c, true));
                    break;
                }
            }
            if (valItems.length === 0 && headerRow.length > 0) {
                valItems.push(resolveCol({ index: Math.min(1, maxC), agg: 'COUNT' }, true));
            }
        }
        const blankLabel = t('pvtOutputUnclassified');
        const summaryColKey = t('pvtOutputSummary');
        const grandTotalLabel = t('pvtOutputGrandTotal');

        // 为计算字段准备全字段求和辅助桶 (以便计算字段引用未拖入值区的源表数值列)
        const allNumericCols = [];
        for (let c = 0; c <= maxC; c++) {
            const hName = getPlainCellText(headerRow[c]);
            if (hName && isColumnNumeric(c)) {
                allNumericCols.push({ index: c, key: hName.toLowerCase() });
            }
        }

        const matchesFilter = (rArr) => {
            for (const fi of filterItems) {
                const rawCell = rArr[fi.index];
                if (fi.filterVal === null || fi.filterVal === undefined || fi.filterVal === '' || fi.filterVal === '__ALL__') {
                    if (getPlainCellText(rawCell) === '') return false;
                } else if (!matchesFilterCondition(rawCell, fi.filterOp, fi.filterVal)) {
                    return false;
                }
            }
            return true;
        };

        const rowKeys = [], colKeys = [], buckets = {}, auxSumBuckets = {};

        for (let r = headerRowIdx + 1; r <= lastDataRow; r++) {
            const rArr = sData[r];
            if (!Array.isArray(rArr)) continue;
            if (!matchesFilter(rArr)) continue;

            const rKey = rowItems.map(i => getPlainCellText(rArr[i.index])).filter(Boolean).join(' / ');
            if (!rKey || SUMMARY_ROW_REGEX.test(rKey)) continue;

            const cKey = colItems.length > 0
                ? colItems.map(i => getPlainCellText(rArr[i.index]) || blankLabel).join(' / ')
                : summaryColKey;

            if (!rowKeys.includes(rKey)) rowKeys.push(rKey);
            if (!colKeys.includes(cKey)) colKeys.push(cKey);
            if (!buckets[rKey]) buckets[rKey] = {};
            if (!buckets[rKey][cKey]) buckets[rKey][cKey] = valItems.map(() => []);
            if (calcItems.length > 0) {
                if (!auxSumBuckets[rKey]) auxSumBuckets[rKey] = {};
                if (!auxSumBuckets[rKey][cKey]) auxSumBuckets[rKey][cKey] = new Map();
            }

            valItems.forEach((vi, idx) => {
                if (vi.sumtype === 'COUNT') {
                    if (getPlainCellText(rArr[vi.index]) !== '') buckets[rKey][cKey][idx].push(1);
                } else {
                    const n = getPlainCellNumber(rArr[vi.index]);
                    if (n !== null) buckets[rKey][cKey][idx].push(n);
                }
            });

            if (calcItems.length > 0) {
                const mapRef = auxSumBuckets[rKey][cKey];
                for (const nc of allNumericCols) {
                    const n = getPlainCellNumber(rArr[nc.index]);
                    if (n !== null) mapRef.set(nc.key, (mapRef.get(nc.key) || 0) + n);
                }
            }
        }

        if (colKeys.length === 0) colKeys.push(summaryColKey);

        const calcAgg = (arr, type) => {
            if (!arr || arr.length === 0) return 0;
            if (type === 'COUNT') return arr.length;
            if (type === 'MAX') {
                let maxVal = arr[0];
                for (let i = 1; i < arr.length; i++) if (arr[i] > maxVal) maxVal = arr[i];
                return maxVal;
            }
            if (type === 'MIN') {
                let minVal = arr[0];
                for (let i = 1; i < arr.length; i++) if (arr[i] < minVal) minVal = arr[i];
                return minVal;
            }
            let sum = 0;
            for (let i = 0; i < arr.length; i++) sum += arr[i];
            return cleanFloat(type === 'AVERAGE' ? sum / arr.length : sum);
        };

        const dimTitle = rowItems.map(i => i.name).join(' / ') || t('pvtOutputDimension');
        const matrix = [[{ v: dimTitle, bg: '#1e3a8a', fc: '#ffffff', bl: 1, ht: 0 }]];
        colKeys.forEach(ck => {
            valItems.forEach(vi => {
                matrix[0].push({ v: colItems.length > 0 ? `${ck} (${vi.fullname})` : vi.fullname, bg: '#1e3a8a', fc: '#ffffff', bl: 1, ht: 0 });
            });
            calcItems.forEach(cf => {
                const label = colItems.length > 0 ? `${ck} (${cf.name})` : String(cf.name).trim();
                matrix[0].push({ v: label, bg: '#1e3a8a', fc: '#ffffff', bl: 1, ht: 0 });
            });
        });

        rowKeys.forEach((rk, rIdx) => {
            const bg = rIdx % 2 === 0 ? '#f8fafc' : '#ffffff';
            const row = [{ v: rk, bg, bl: 1, ht: 0 }];
            colKeys.forEach(ck => {
                const varMap = new Map(auxSumBuckets[rk]?.[ck] || []);
                valItems.forEach((vi, vIdx) => {
                    const val = calcAgg(buckets[rk]?.[ck]?.[vIdx], vi.sumtype);
                    varMap.set(vi.name.toLowerCase(), val);
                    varMap.set(vi.fullname.toLowerCase(), val);
                    row.push({ v: val, ct: { fa: vi.sumtype === 'COUNT' ? '0' : '#,##0.00', t: 'n' }, bg, ht: 2 });
                });
                calcItems.forEach(cf => {
                    const cVal = evaluateSafeFormula(cf.formula, varMap);
                    varMap.set(String(cf.name).trim().toLowerCase(), cVal);
                    const isPct = /率|比|%|margin|rate|ratio/i.test(cf.name);
                    row.push({ v: cVal, ct: { fa: isPct ? '0.00%' : '#,##0.00', t: 'n' }, bg, ht: 2 });
                });
            });
            matrix.push(row);
        });

        if (rowKeys.length > 0) {
            const totalRow = [{ v: grandTotalLabel, bg: '#dbeafe', bl: 1, ht: 0 }];
            colKeys.forEach(ck => {
                const totalVarMap = new Map();
                if (calcItems.length > 0) {
                    rowKeys.forEach(rk => {
                        const m = auxSumBuckets[rk]?.[ck];
                        if (m) {
                            for (const [k, v] of m.entries()) {
                                totalVarMap.set(k, (totalVarMap.get(k) || 0) + v);
                            }
                        }
                    });
                }
                valItems.forEach((vi, vIdx) => {
                    const allNums = [];
                    rowKeys.forEach(rk => allNums.push(...(buckets[rk]?.[ck]?.[vIdx] || [])));
                    const aggVal = calcAgg(allNums, vi.sumtype);
                    totalVarMap.set(vi.name.toLowerCase(), aggVal);
                    totalVarMap.set(vi.fullname.toLowerCase(), aggVal);
                    totalRow.push({ v: aggVal, ct: { fa: vi.sumtype === 'COUNT' ? '0' : '#,##0.00', t: 'n' }, bg: '#dbeafe', bl: 1, ht: 2 });
                });
                calcItems.forEach(cf => {
                    const cVal = evaluateSafeFormula(cf.formula, totalVarMap);
                    totalVarMap.set(String(cf.name).trim().toLowerCase(), cVal);
                    const isPct = /率|比|%|margin|rate|ratio/i.test(cf.name);
                    totalRow.push({ v: cVal, ct: { fa: isPct ? '0.00%' : '#,##0.00', t: 'n' }, bg: '#dbeafe', bl: 1, ht: 2 });
                });
            });
            matrix.push(totalRow);
        }

        const pivotPrefix = t('pvtSheetPrefix') || 'Pivot_';
        const pivotSheetName = `${pivotPrefix}${sourceSheet.name}`;
        const existingSheets = root.odinsheet.getSheets?.() || [];
        let pivotSheet = existingSheets.find(s => s?.pivotConfig?.sourceSheetId && String(s.pivotConfig.sourceSheetId) === String(sourceSheet.id)) ||
            root.odinsheet.resolveSheet(pivotSheetName);

        const pivotConfig = {
            sourceSheet: sourceSheet.name,
            sourceSheetId: sourceSheet.id,
            rows: options.rows || [],
            columns: options.columns || [],
            values: options.values || [],
            filters: options.filters || [],
            calculatedFields: options.calculatedFields || [],
            chartType: options.chartType || 'column'
        };

        const runAtomic = getSnapshotManager()?.runAtomic;
        const execPivotWrite = () => {
            if (!pivotSheet) {
                pivotSheet = root.odinsheet.addSheet(pivotSheetName, true);
            } else {
                root.odinsheet.switchSheet(pivotSheet.id);
                getChartService()?.clearBySheet?.(pivotSheet.id);
                root.odinsheet.clearRange({ sheet: pivotSheet });
                if (pivotSheet.config) {
                    pivotSheet.config.borderInfo = [];
                    pivotSheet.config.merge = {};
                    pivotSheet.config.columnlen = {};
                    pivotSheet.config.rowlen = {};
                }
                pivotSheet.conditionFormat = [];
                pivotSheet.frozen = null;
            }
            getChartService()?.updateSheetsChartVisibility?.(pivotSheet.id);
            pivotSheet.pivotConfig = pivotConfig;

            const rEnd = matrix.length - 1, cEnd = matrix[0].length - 1;
            root.odinsheet.setRangeValue(matrix, { range: { row: [0, rEnd], column: [0, cEnd] }, sheet: pivotSheet });
            for (let c = 0; c <= cEnd; c++) root.odinsheet.setColumnWidth(c, 130, { sheet: pivotSheet });
            root.odinsheet.setRowHeight(0, 32, { sheet: pivotSheet });

            // 如果要求生成图表 (排除最后一行 Grand Total 以免扭曲坐标轴比例)
            if (options.showChart && rowKeys.length > 0 && getChartService()) {
                const valCols = [];
                for (let i = 1; i <= cEnd; i++) valCols.push(i);
                getChartService().create({
                    sheet: pivotSheet.id,
                    type: options.chartType || 'column',
                    title: `${sourceSheet.name} ${t('pvtChartSuffix') || 'Pivot Chart'}`,
                    range: { row: [0, Math.max(1, rEnd - 1)], column: [0, cEnd] },
                    labelColumn: 0,
                    valueColumns: valCols,
                    height: 320,
                    isPivotChart: true,
                    pivotConfig
                });
            }

            root.odinsheet.render();
            markChanged();
        };

        if (typeof runAtomic === 'function') runAtomic(execPivotWrite);
        else execPivotWrite();

        const rEndIdx = Math.max(0, matrix.length - 1);
        const cEndIdx = Math.max(0, (matrix[0]?.length || 1) - 1);
        const pivotRangeA1 = `A1:${colIdxToLetter(cEndIdx)}${rEndIdx + 1}`;
        Object.defineProperties(matrix, {
            range: { value: pivotRangeA1, enumerable: false },
            sheet: { value: pivotSheet ? pivotSheet.name : pivotSheetName, enumerable: false },
            sheetId: { value: pivotSheet ? pivotSheet.id : null, enumerable: false }
        });

        return matrix;
    }

    // =========================================================================
    // 6. ECharts 图表 API 适配 (转调 ChartService)
    // =========================================================================
    function insertChart(opt) {
        const cs = getChartService();
        if (cs && typeof cs.create === 'function') {
            return cs.create(opt);
        }
        throw new OperationValidationError('ChartService is unavailable.');
    }

    function createChart(opt) { return insertChart(opt); }
    function createChartFromSelection(opt) {
        const cs = getChartService();
        if (cs && typeof cs.createFromSelection === 'function') return cs.createFromSelection(opt);
        return insertChart(opt);
    }

    function updateChart(chartId, opt) {
        const cs = getChartService();
        if (cs && typeof cs.update === 'function') return cs.update(chartId, opt);
    }

    function updateChartRange(chartId, range) {
        const cs = getChartService();
        if (cs && typeof cs.updateRange === 'function') return cs.updateRange(chartId, range);
    }

    function refreshChartData(chartId) {
        const cs = getChartService();
        if (cs && typeof cs.refreshData === 'function') return cs.refreshData(chartId);
    }

    function deleteChart(chartId) {
        const cs = getChartService();
        if (cs && typeof cs.remove === 'function') return cs.remove(chartId);
    }

    function clearChart(sheetRef) {
        const cs = getChartService();
        if (cs && typeof cs.clearBySheet === 'function') return cs.clearBySheet(sheetRef);
    }

    function isA1RangeString(v) {
        if (typeof v !== 'string') return false;
        const parts = v.split(',').map(s => s.trim()).filter(Boolean);
        return parts.length > 0 && parts.every(p => Boolean(parseA1String(p)));
    }

    function mergeSheetOption(rawOpt, fallbackSheet) {
        const opt = unwrapSettingObj(rawOpt);
        if (opt && typeof opt === 'object' && !Array.isArray(opt)) {
            if (!fallbackSheet || opt.sheet !== undefined || opt.order !== undefined || opt.name !== undefined) return opt;
            return { ...opt, sheet: fallbackSheet };
        }
        const sheet = (opt !== undefined && opt !== null && opt !== '') ? opt : fallbackSheet;
        return (sheet !== undefined && sheet !== null && sheet !== '') ? { sheet } : undefined;
    }

    function normalizeMergeArgs(range, sheetRef) {
        let targetRange = unwrapSettingObj(range);
        let targetSheet = unwrapSettingObj(sheetRef);
        if (targetSheet && typeof targetSheet === 'object' && !Array.isArray(targetSheet) && !targetSheet.data && !targetSheet.id) {
            if ((targetRange === undefined || targetRange === null || targetRange === '') && (targetSheet.range !== undefined || targetSheet.cellrange !== undefined)) {
                targetRange = targetSheet.range ?? targetSheet.cellrange;
            }
            targetSheet = targetSheet.sheet ?? targetSheet.order ?? targetSheet.name;
        }
        if (targetRange && typeof targetRange === 'object' && !Array.isArray(targetRange) && !Array.isArray(targetRange.row)) {
            if (targetSheet === undefined || targetSheet === null || targetSheet === '') {
                targetSheet = targetRange.sheet ?? targetRange.order ?? targetRange.name;
            }
            targetRange = targetRange.range ?? targetRange.cellrange;
        }
        if ((targetSheet === undefined || targetSheet === null || targetSheet === '') && typeof targetRange === 'string') {
            const parsed = parseA1String(targetRange);
            if (parsed?.sheet) targetSheet = parsed.sheet;
        }
        if (targetSheet !== undefined && targetSheet !== null && targetSheet !== '') {
            resolveTargetSheet(targetSheet);
        }
        return { range: targetRange, sheet: targetSheet };
    }

    function mergeRange(range, sheetRef) {
        if (!root.odinsheet) return false;
        const payload = normalizeMergeArgs(range, sheetRef);
        for (const seg of expandRangeSettings(payload)) {
            root.odinsheet.setRangeMerge('merge-all', seg);
        }
        return true;
    }

    function unmergeRange(range, sheetRef) {
        if (!root.odinsheet) return false;
        const payload = normalizeMergeArgs(range, sheetRef);
        for (const seg of expandRangeSettings(payload)) {
            root.odinsheet.cancelRangeMerge(seg);
        }
        return true;
    }

    function autoFitColumn(col, sheetRef) {
        return autoFit('col', col, sheetRef);
    }

    function autoFitRow(row, sheetRef) {
        return autoFit('row', row, sheetRef);
    }

    function setCellValue(r, c, v, setting) {
        if (!root.odinsheet) return false;
        if (typeof r === 'string') {
            const parsed = parseA1String(r);
            if (parsed && parsed.row[0] === parsed.row[1] && parsed.column[0] === parsed.column[1]) {
                const nextOpt = mergeSheetOption(v, parsed.sheet);
                validateSettingSheet(nextOpt, true);
                return root.odinsheet.setCellValue(parsed.row[0], parsed.column[0], c, nextOpt);
            }
        }
        validateSettingSheet(setting, true);
        return root.odinsheet.setCellValue(r, c, v, setting);
    }

    function getCellValue(r, c, setting) {
        if (!root.odinsheet) return null;
        if (typeof r === 'string') {
            const parsed = parseA1String(r);
            if (parsed && parsed.row[0] === parsed.row[1] && parsed.column[0] === parsed.column[1]) {
                const nextOpt = mergeSheetOption(c, parsed.sheet);
                validateSettingSheet(nextOpt, true);
                return root.odinsheet.getCellValue(parsed.row[0], parsed.column[0], nextOpt);
            }
        }
        validateSettingSheet(setting, true);
        return root.odinsheet.getCellValue(r, c, setting);
    }

    function setRangeValue(matrix, setting, extra) {
        if (!root.odinsheet) return false;
        const resolvedSetting = unwrapSettingObj(setting);
        validateSettingSheet(resolvedSetting);
        validateSettingSheet(extra, true);
        return root.odinsheet.setRangeValue(matrix, resolvedSetting, extra);
    }

    function getRangeValue(setting) {
        if (!root.odinsheet) return [];
        const resolvedSetting = unwrapSettingObj(setting);
        validateSettingSheet(resolvedSetting);
        return root.odinsheet.getRangeValue(resolvedSetting);
    }

    function setCellFormat(r, c, attr, val, setting) {
        if (!root.odinsheet) return;
        if (isA1RangeString(r)) {
            if (c && typeof c === 'object' && !Array.isArray(c)) {
                const opt = mergeSheetOption(attr, undefined);
                return setRangeFormat(c, opt ? { ...opt, range: r } : { range: r });
            }
            const opt = mergeSheetOption(val, undefined);
            return setRangeFormat(c, attr, opt ? { ...opt, range: r } : { range: r });
        }
        validateSettingSheet(typeof attr === 'object' && attr !== null ? val : setting, true);
        return root.odinsheet.setCellFormat(r, c, attr, val, setting);
    }

    function setRangeFormat(attr, val, setting) {
        if (!root.odinsheet) return;
        const isStyleObj = typeof attr === 'object' && attr !== null;
        const rawTarget = isStyleObj ? val : setting;
        let lastRes;
        for (const seg of expandRangeSettings(rawTarget)) {
            validateSettingSheet(seg);
            lastRes = isStyleObj
                ? root.odinsheet.setRangeFormat(attr, seg)
                : root.odinsheet.setRangeFormat(attr, val, seg);
        }
        return lastRes;
    }

    function clearCell(r, c, setting) {
        if (!root.odinsheet) return;
        if (isA1RangeString(r)) {
            const opt = mergeSheetOption(c, undefined);
            return clearRange(opt ? { ...opt, range: r } : { range: r });
        }
        validateSettingSheet(setting, true);
        return root.odinsheet.clearCell(r, c, setting);
    }

    function clearRange(setting) {
        if (!root.odinsheet) return;
        let lastRes;
        for (const seg of expandRangeSettings(setting)) {
            validateSettingSheet(seg);
            lastRes = root.odinsheet.clearRange(seg);
        }
        return lastRes;
    }

    function applyNumberFormat(fmt, setting) {
        if (!root.odinsheet) return;
        let fmtStr = fmt;
        let targetSetting = setting;
        if (fmt && typeof fmt === 'object' && !Array.isArray(fmt)) {
            fmtStr = fmt.ct ?? fmt.fmt ?? fmt.format ?? fmt.pattern;
            targetSetting = setting ?? fmt;
        }
        if (typeof fmtStr !== 'string' || !fmtStr.trim()) {
            throw new OperationValidationError('applyNumberFormat(fmtStr, { range, sheet }) requires a non-empty format string.');
        }
        let lastRes;
        for (const seg of expandRangeSettings(targetSetting)) {
            validateSettingSheet(seg);
            lastRes = root.odinsheet.applyNumberFormat(fmtStr, seg);
        }
        return lastRes;
    }

    function replaceAll(findText, replaceText, optionsOrMatchCase = false, matchWhole = false) {
        if (!root.odinsheet || typeof root.odinsheet.replaceAll !== 'function') return 0;
        if (typeof optionsOrMatchCase === 'object' && optionsOrMatchCase !== null) {
            validateSettingSheet(optionsOrMatchCase);
            return root.odinsheet.replaceAll(String(findText ?? ''), String(replaceText ?? ''), {
                matchCase: Boolean(optionsOrMatchCase.matchCase),
                matchWhole: Boolean(optionsOrMatchCase.matchWhole ?? optionsOrMatchCase.wholeCell),
                sheet: optionsOrMatchCase.sheet ?? optionsOrMatchCase.order,
                range: optionsOrMatchCase.range
            });
        }
        return root.odinsheet.replaceAll(String(findText ?? ''), String(replaceText ?? ''), Boolean(optionsOrMatchCase), Boolean(matchWhole));
    }

    function getActiveSheet() {
        return root.odinsheet?.getActiveSheet?.() || null;
    }

    root.OSA.apis = {
        getActiveSheet,
        getLastDataRow,
        getLastDataCol,
        addSheet,
        copySheet,
        switchSheet,
        deleteSheet,
        renameSheet,
        setSheetColor,
        hideSheet,
        showSheet,
        setFrozen,
        cancelFrozen,
        setColWidth,
        setColumnWidth: setColWidth,
        setRowHeight,
        insertRow,
        deleteRow,
        insertCol,
        deleteCol,
        sortRange,
        filterRange,
        clearFilter,
        autoFit,
        autoFitColumn,
        autoFitRow,
        mergeRange,
        unmergeRange,
        setRangeMerge: (type, setting) => root.odinsheet?.setRangeMerge(type, setting),
        cancelRangeMerge: (setting) => root.odinsheet?.cancelRangeMerge(setting),
        setCellValue,
        getCellValue,
        setRangeValue,
        getRangeValue,
        setCellFormat,
        setRangeFormat,
        clearCell,
        clearRange,
        applyNumberFormat,
        replaceAll,
        setBorders,
        setConditionalFormat,
        setRowConditionalFormat,
        clearConditionalFormat,
        createPivotTable,
        insertChart,
        createChart,
        createChartFromSelection,
        updateChart,
        updateChartRange,
        refreshChartData,
        deleteChart,
        clearChart,
        getCellFormat,
        getRangeFormat,
        detectHeaderRowIndex,
        inferSmartAggType
    };

    Object.assign(root, root.OSA.apis);

})(typeof window !== 'undefined' ? window : globalThis);
