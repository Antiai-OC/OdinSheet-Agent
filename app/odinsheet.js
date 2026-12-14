/**
 * OdinSheet Engine (v1.0.0)
 * Ultra-lightweight, High-Performance, Virtualized Canvas Spreadsheet Engine
 * Designed for OdinSheet Agent (OSA) - Zero dependencies, Zero bloat
 * (C) OdinCode - Tribute to 1984
 */

(function (global) {
    'use strict';

    // =========================================================================
    // 1. 常量与坐标换算工具 (复用 OSA.core 单一事实源)
    // =========================================================================
    const core = global.OSA?.core;
    if (!core) {
        throw new Error('[OdinSheet] OSA.core must be loaded before odinsheet.js');
    }
    const DEFAULT_ROW_COUNT = core.DEFAULT_ROW_COUNT || 84;
    const DEFAULT_COL_COUNT = core.DEFAULT_COL_COUNT || 60;
    const DEFAULT_ROW_HEIGHT = 19;
    const DEFAULT_COL_WIDTH = 73;
    const HEADER_ROW_HEIGHT = 20;
    const HEADER_COL_WIDTH = 46;

    const FONT_SIZES = Object.freeze([9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36]);
    const FONT_FAMILIES = Object.freeze([
        { labelKey: 'fontMicrosoftYaHei', value: 'Microsoft YaHei' },
        { label: 'Arial', value: 'Arial' },
        { label: 'Segoe UI', value: 'Segoe UI' },
        { label: 'Times New Roman', value: 'Times New Roman' },
        { label: 'Tahoma', value: 'Tahoma' },
        { label: 'Verdana', value: 'Verdana' },
        { labelKey: 'fontSimSun', value: 'SimSun' },
        { labelKey: 'fontSimHei', value: 'SimHei' },
        { labelKey: 'fontKaiTi', value: 'KaiTi' }
    ]);

    const colIdxToLetter = core.colIdxToLetter;
    const colLetterToIdx = core.colLetterToIdx;
    const parseA1 = core.parseA1Range;
    const formatA1 = core.formatA1Range;
    const deepClone = core.deepClone;
    const formatCellDisplay = core.formatCellDisplayValue;
    const toStandardCell = core.toStandardCellObject;
    const cleanFloat = core.cleanFloat || ((n) => (typeof n === 'number' && Number.isFinite(n) ? Math.round(n * 1e10) / 1e10 : n));

    function findContiguousBlockEdge(sheet, startR, startC, deltaR, deltaC) {
        if (!sheet) return { r: startR, c: startC };
        const isCellEmpty = (r, c) => {
            const cell = sheet.getCell(r, c);
            return !cell || ((cell.v === null || cell.v === undefined || cell.v === '') && !cell.f);
        };

        const maxR = sheet.rowCount - 1;
        const maxC = sheet.colCount - 1;
        let curR = Math.max(0, Math.min(maxR, startR));
        let curC = Math.max(0, Math.min(maxC, startC));

        const nextR = curR + deltaR;
        const nextC = curC + deltaC;

        if (nextR < 0 || nextR > maxR || nextC < 0 || nextC > maxC) {
            return { r: curR, c: curC };
        }

        const startEmpty = isCellEmpty(curR, curC);
        const nextEmpty = isCellEmpty(nextR, nextC);

        if (startEmpty || nextEmpty) {
            curR = nextR;
            curC = nextC;
            while (curR >= 0 && curR <= maxR && curC >= 0 && curC <= maxC) {
                if (!isCellEmpty(curR, curC)) {
                    return { r: curR, c: curC };
                }
                curR += deltaR;
                curC += deltaC;
            }
            return {
                r: Math.max(0, Math.min(maxR, curR - deltaR)),
                c: Math.max(0, Math.min(maxC, curC - deltaC))
            };
        } else {
            curR = nextR;
            curC = nextC;
            while (curR + deltaR >= 0 && curR + deltaR <= maxR && curC + deltaC >= 0 && curC + deltaC <= maxC) {
                if (isCellEmpty(curR + deltaR, curC + deltaC)) {
                    break;
                }
                curR += deltaR;
                curC += deltaC;
            }
            return { r: curR, c: curC };
        }
    }

    // =========================================================================
    // 2. 公式求值引擎
    // =========================================================================
    function splitFormulaArgs(argsStr) {
        const args = [];
        let cur = '';
        let depth = 0;
        let quote = null;
        for (let i = 0; i < argsStr.length; i++) {
            const ch = argsStr[i];
            if (quote) {
                if (ch === '\\' && i + 1 < argsStr.length) {
                    cur += ch + argsStr[++i];
                    continue;
                }
                if (ch === quote && argsStr[i + 1] === quote) {
                    cur += ch + argsStr[++i];
                    continue;
                }
                cur += ch;
                if (ch === quote) quote = null;
                continue;
            }
            if (ch === '"' || ch === "'") {
                quote = ch;
                cur += ch;
                continue;
            }
            if (ch === '(') depth++;
            else if (ch === ')') depth--;
            if (ch === ',' && depth === 0) {
                args.push(cur.trim());
                cur = '';
            } else {
                cur += ch;
            }
        }
        if (cur.trim() || args.length > 0) args.push(cur.trim());
        return args;
    }

    function stashFormulaLiterals(expr, tokenPrefix = '__STR_LIT_', normalizeSingleToJson = false) {
        const literals = [];
        let out = '';
        let i = 0;
        while (i < expr.length) {
            const ch = expr[i];
            if (ch !== '"' && ch !== "'") {
                out += ch;
                i++;
                continue;
            }
            const quote = ch;
            let j = i + 1;
            let normInner = '';
            while (j < expr.length) {
                if (expr[j] === '\\' && j + 1 < expr.length) {
                    normInner += expr[j] + expr[j + 1];
                    j += 2;
                    continue;
                }
                if (expr[j] === quote && expr[j + 1] === quote) {
                    normInner += quote === '"' ? '\\"' : "'";
                    j += 2;
                    continue;
                }
                if (expr[j] === quote) break;
                normInner += expr[j];
                j++;
            }
            if (j >= expr.length) {
                out += expr.slice(i);
                break;
            }
            let k = j + 1;
            while (k < expr.length && /\s/.test(expr[k])) k++;
            if (expr[k] === '!') {
                out += expr.slice(i, j + 1);
            } else {
                const rawSpan = expr.slice(i, j + 1);
                const stored = normalizeSingleToJson
                    ? (quote === "'" ? JSON.stringify(normInner.replace(/\\'/g, "'")) : `"${normInner}"`)
                    : rawSpan;
                const idx = literals.length;
                literals.push(stored);
                out += `${tokenPrefix}${idx}__`;
            }
            i = j + 1;
        }
        return { text: out, literals };
    }

    function rewriteSheetNameInFormula(formula, oldName, newName) {
        if (!formula || typeof formula !== 'string' || !formula.startsWith('=')) return formula;
        if (!oldName || !newName || oldName === newName) return formula;
        const stashed = stashFormulaLiterals(formula, '__FREN_LIT_', false);
        const safeNewPrefix = /^[A-Za-z0-9_\u4e00-\u9fa5$]+$/.test(newName)
            ? `${newName}!`
            : `'${String(newName).replace(/'/g, "''")}'!`;
        const escSingle = String(oldName).replace(/'/g, "''").replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&');
        const escPlain = String(oldName).replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&');
        const refRe = new RegExp(`(?:'${escSingle}'|"${escPlain}"|(?<![A-Za-z0-9_$\\u4e00-\\u9fa5])${escPlain})\\s*!`, 'g');
        const rewritten = stashed.text.replace(refRe, safeNewPrefix);
        return rewritten.replace(/__FREN_LIT_(\d+)__/g, (m, i) => stashed.literals[Number(i)] ?? m);
    }

    function evaluateFormula(fStr, matrix, resolveCellFn) {
        if (typeof fStr !== 'string' || !fStr.trim().startsWith('=')) return null;
        const expr = fStr.trim().slice(1).trim();
        if (!expr) return '';

        const FORMULA_ERROR_TOKENS = new Set(['#VALUE!', '#REF!', '#NAME?', '#DIV/0!', '#N/A', '#NULL!', '#NUM!', '#CYCLE!', '#ERROR!']);
        const isFormulaError = (v) => typeof v === 'string' && FORMULA_ERROR_TOKENS.has(v.trim());
        const toExcelNumber = (v) => {
            if (typeof v === 'number' && Number.isFinite(v)) return v;
            if (typeof v === 'string' && v.trim() !== '') {
                const n = Number(v);
                if (Number.isFinite(n)) return n;
            }
            return null;
        };
        const formatYMD = (y, m, d) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        const parseExcelDateParts = (rawVal) => {
            if (rawVal === null || rawVal === undefined || rawVal === '' || typeof rawVal === 'boolean') return null;
            if (typeof rawVal === 'number') {
                if (!Number.isFinite(rawVal) || rawVal < 0 || rawVal >= 2958466) return null;
                const dt = new Date(Date.UTC(1899, 11, 30) + Math.round(rawVal * 86400000));
                if (isNaN(dt.getTime())) return null;
                const y = dt.getUTCFullYear();
                const m = dt.getUTCMonth() + 1;
                const d = dt.getUTCDate();
                return { y, m, d, hh: dt.getUTCHours(), mm: dt.getUTCMinutes(), ss: dt.getUTCSeconds(), utcMs: Date.UTC(y, m - 1, d) };
            }
            const s = String(rawVal).trim();
            if (!s) return null;
            const ymdMatch = s.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:[T\s]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/);
            if (ymdMatch) {
                const y = parseInt(ymdMatch[1], 10);
                const m = parseInt(ymdMatch[2], 10);
                const d = parseInt(ymdMatch[3], 10);
                const hh = ymdMatch[4] !== undefined ? parseInt(ymdMatch[4], 10) : 0;
                const mm = ymdMatch[5] !== undefined ? parseInt(ymdMatch[5], 10) : 0;
                const ss = ymdMatch[6] !== undefined ? parseInt(ymdMatch[6], 10) : 0;
                const chk = new Date(Date.UTC(y, m - 1, d));
                if (chk.getUTCFullYear() !== y || chk.getUTCMonth() !== m - 1 || chk.getUTCDate() !== d) return null;
                return { y, m, d, hh, mm, ss, utcMs: chk.getTime() };
            }
            if (!/^\d+(?:\.\d+)?$/.test(s)) {
                const dt = new Date(s);
                if (!isNaN(dt.getTime())) {
                    const y = dt.getFullYear();
                    const m = dt.getMonth() + 1;
                    const d = dt.getDate();
                    return { y, m, d, hh: dt.getHours(), mm: dt.getMinutes(), ss: dt.getSeconds(), utcMs: Date.UTC(y, m - 1, d) };
                }
            }
            return null;
        };

        const getCellObj = (r, c, sheetName = null) => {
            return resolveCellFn ? resolveCellFn(r, c, sheetName) : matrix[r]?.[c];
        };

        const isMissingSheet = (sheetName = null) => Boolean(
            sheetName && resolveCellFn && typeof resolveCellFn.sheetExists === 'function' && !resolveCellFn.sheetExists(sheetName)
        );

        const parseRangeRef = (rawStr) => {
            const raw = String(rawStr || '').trim();
            if (!raw) return null;
            let sheetName = null;
            let cleanRef = raw;
            const bangIdx = raw.lastIndexOf('!');
            if (bangIdx !== -1) {
                sheetName = raw.slice(0, bangIdx).replace(/^['"]|['"]$/g, '').trim();
                cleanRef = raw.slice(bangIdx + 1).trim();
            }
            let rng = parseA1(cleanRef);
            if (!rng) {
                const wholeColMatch = cleanRef.match(/^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/);
                if (wholeColMatch) {
                    const c1 = colLetterToIdx(wholeColMatch[1]);
                    const c2 = colLetterToIdx(wholeColMatch[2]);
                    const sheetRows = resolveCellFn?.getRowCount?.(sheetName);
                    const maxR = Math.max(0, (sheetRows ?? matrix?.length ?? DEFAULT_ROW_COUNT) - 1);
                    rng = { row: [0, maxR], column: [Math.min(c1, c2), Math.max(c1, c2)] };
                }
            }
            if (!rng) return null;
            return {
                sheetName,
                rng,
                isSingle: rng.row[0] === rng.row[1] && rng.column[0] === rng.column[1],
                missingSheet: isMissingSheet(sheetName)
            };
        };

        const extractValuesFromArg = (argStr) => {
            const raw = String(argStr || '').trim();
            if (!raw) return { values: [], error: null };
            const num = Number(raw);
            if (!isNaN(num) && Number.isFinite(num)) return { values: [num], error: null };

            const ref = parseRangeRef(raw);
            if (ref) {
                if (ref.missingSheet) return { values: [], error: '#REF!' };
                const vals = [];
                for (let r = ref.rng.row[0]; r <= ref.rng.row[1]; r++) {
                    for (let c = ref.rng.column[0]; c <= ref.rng.column[1]; c++) {
                        const cell = getCellObj(r, c, ref.sheetName);
                        const v = cell?.v;
                        if (typeof v === 'string' && v.trim() === '#CYCLE!') {
                            return { values: [], error: '#CYCLE!' };
                        }
                        if (typeof v === 'number' && Number.isFinite(v)) {
                            vals.push(v);
                        } else if (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v))) {
                            vals.push(Number(v));
                        }
                    }
                }
                return { values: vals, error: null };
            }

            const innerVal = evaluateFormula(`=${raw}`, matrix, resolveCellFn);
            if (isFormulaError(innerVal)) return { values: [], error: innerVal.trim() };
            if (typeof innerVal === 'number' && Number.isFinite(innerVal)) return { values: [innerVal], error: null };
            return { values: [], error: null };
        };

        const evalArgValue = (argStr) => {
            const raw = String(argStr ?? '').trim();
            if (!raw) return '';
            if (raw.startsWith('__ERR_TOK_') && raw.endsWith('__')) {
                return raw.slice(10, -2);
            }
            if (isFormulaError(raw)) return raw.trim();
            if ((raw.startsWith('"') && raw.endsWith('"')) || (raw.startsWith("'") && raw.endsWith("'"))) {
                const q = raw[0];
                let unquoted = '';
                let closedIdx = -1;
                for (let i = 1; i < raw.length; i++) {
                    const c = raw[i];
                    if (c === '\\' && i + 1 < raw.length) {
                        const nxt = raw[i + 1];
                        unquoted += (nxt === q || nxt === '\\') ? nxt : ('\\' + nxt);
                        i++;
                        continue;
                    }
                    if (c === q && raw[i + 1] === q) {
                        unquoted += q;
                        i++;
                        continue;
                    }
                    if (c === q) {
                        closedIdx = i;
                        break;
                    }
                    unquoted += c;
                }
                if (closedIdx === raw.length - 1) return unquoted;
                const rest = stashFormulaLiterals(raw, '__LIT_', false).text;
                if (!/[&=<>+\-*/^!]/.test(rest)) return raw.slice(1, -1);
            }
            if (/^TRUE$/i.test(raw)) return true;
            if (/^FALSE$/i.test(raw)) return false;
            const num = Number(raw);
            if (!isNaN(num) && Number.isFinite(num)) return num;

            const ref = parseRangeRef(raw);
            if (ref) {
                if (ref.missingSheet) return '#REF!';
                if (ref.isSingle) {
                    const cell = getCellObj(ref.rng.row[0], ref.rng.column[0], ref.sheetName);
                    return cell?.v ?? null;
                }
            }
            return evaluateFormula(`=${raw}`, matrix, resolveCellFn);
        };

        const matchCriteria = (cellVal, criteriaRaw) => {
            const crit = String(criteriaRaw ?? '').trim().replace(/^["']|["']$/g, '');
            const opMatch = crit.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
            const op = opMatch ? opMatch[1] : '=';
            const targetStr = (opMatch ? opMatch[2] : crit).trim();
            const targetNum = Number(targetStr);
            const cellNum = (cellVal !== null && cellVal !== undefined && cellVal !== '') ? Number(cellVal) : NaN;
            const bothNumeric = !isNaN(targetNum) && targetStr !== '' && !isNaN(cellNum);

            if (op === '>') return bothNumeric ? cellNum > targetNum : String(cellVal ?? '') > targetStr;
            if (op === '>=') return bothNumeric ? cellNum >= targetNum : String(cellVal ?? '') >= targetStr;
            if (op === '<') return bothNumeric ? cellNum < targetNum : String(cellVal ?? '') < targetStr;
            if (op === '<=') return bothNumeric ? cellNum <= targetNum : String(cellVal ?? '') <= targetStr;
            if (op === '<>' || op === '!=') {
                if (targetStr === '') return cellVal !== null && cellVal !== undefined && cellVal !== '';
                return bothNumeric ? cellNum !== targetNum : String(cellVal ?? '').toLowerCase() !== targetStr.toLowerCase();
            }
            if (targetStr.includes('*') || targetStr.includes('?')) {
                const regStr = '^' + targetStr.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$';
                return new RegExp(regStr, 'i').test(String(cellVal ?? ''));
            }
            if (bothNumeric) return cellNum === targetNum;
            return String(cellVal ?? '').trim().toLowerCase() === targetStr.toLowerCase();
        };

        const evalTopFunction = (fnName, innerArgsStr) => {
            const fn = fnName.toUpperCase();
            const args = splitFormulaArgs(innerArgsStr);

            if (fn === 'SUM' || fn === 'AVERAGE' || fn === 'AVG' || fn === 'COUNT' || fn === 'COUNTA' || fn === 'MAX' || fn === 'MIN' || fn === 'MEDIAN') {
                if (fn === 'COUNTA') {
                    let counta = 0;
                    for (const arg of args) {
                        const ref = parseRangeRef(arg);
                        if (ref) {
                            if (ref.missingSheet) return '#REF!';
                            for (let r = ref.rng.row[0]; r <= ref.rng.row[1]; r++) {
                                for (let c = ref.rng.column[0]; c <= ref.rng.column[1]; c++) {
                                    const cell = getCellObj(r, c, ref.sheetName);
                                    if (cell && ((cell.v !== null && cell.v !== undefined && cell.v !== '') || cell.f)) counta++;
                                }
                            }
                        } else if (arg) {
                            counta++;
                        }
                    }
                    return counta;
                }
                const nums = [];
                for (const arg of args) {
                    const extracted = extractValuesFromArg(arg);
                    if (extracted.error) return extracted.error;
                    nums.push(...extracted.values);
                }
                if (fn === 'COUNT') return nums.length;
                if (nums.length === 0) return 0;
                if (fn === 'MAX') return Math.max(...nums);
                if (fn === 'MIN') return Math.min(...nums);
                if (fn === 'MEDIAN') {
                    const sorted = nums.slice().sort((a, b) => a - b);
                    const mid = Math.floor(sorted.length / 2);
                    const med = sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
                    return cleanFloat(med);
                }
                const sum = nums.reduce((a, b) => a + b, 0);
                return (fn === 'AVERAGE' || fn === 'AVG') ? cleanFloat(sum / nums.length) : cleanFloat(sum);
            }

            if (fn === 'COUNTIF' || fn === 'SUMIF' || fn === 'AVERAGEIF') {
                const rangeRef = parseRangeRef(args[0]);
                if (!rangeRef) return '#VALUE!';
                if (rangeRef.missingSheet) return '#REF!';
                const critVal = evalArgValue(args[1]);
                if (isFormulaError(critVal)) return critVal.trim();
                const sumRangeRef = (args[2] && parseRangeRef(args[2])) || rangeRef;
                if (sumRangeRef.missingSheet) return '#REF!';
                let matchCount = 0;
                let numCount = 0;
                let totalSum = 0;
                const rSpan = rangeRef.rng.row[1] - rangeRef.rng.row[0];
                const cSpan = rangeRef.rng.column[1] - rangeRef.rng.column[0];
                for (let dr = 0; dr <= rSpan; dr++) {
                    for (let dc = 0; dc <= cSpan; dc++) {
                        const cell = getCellObj(rangeRef.rng.row[0] + dr, rangeRef.rng.column[0] + dc, rangeRef.sheetName);
                        if (matchCriteria(cell?.v, critVal)) {
                            matchCount++;
                            if (fn !== 'COUNTIF') {
                                const sCell = getCellObj(sumRangeRef.rng.row[0] + dr, sumRangeRef.rng.column[0] + dc, sumRangeRef.sheetName);
                                const n = toExcelNumber(sCell?.v);
                                if (n !== null) {
                                    totalSum += n;
                                    numCount++;
                                }
                            }
                        }
                    }
                }
                if (fn === 'COUNTIF') return matchCount;
                if (fn === 'SUMIF') return cleanFloat(totalSum);
                return numCount > 0 ? cleanFloat(totalSum / numCount) : '#DIV/0!';
            }
            if (fn === 'SUMIFS' || fn === 'COUNTIFS' || fn === 'AVERAGEIFS') {
                const hasTarget = fn !== 'COUNTIFS';
                const pairStart = hasTarget ? 1 : 0;
                if (args.length < pairStart + 2 || (args.length - pairStart) % 2 !== 0) return '#VALUE!';
                const targetRef = hasTarget ? parseRangeRef(args[0]) : null;
                if (hasTarget) {
                    if (targetRef?.missingSheet) return '#REF!';
                    if (!targetRef) return '#VALUE!';
                }
                const pairs = [];
                for (let i = pairStart; i < args.length; i += 2) {
                    const cRef = parseRangeRef(args[i]);
                    if (cRef?.missingSheet) return '#REF!';
                    if (!cRef) return '#VALUE!';
                    const cVal = evalArgValue(args[i + 1]);
                    if (isFormulaError(cVal)) return cVal.trim();
                    pairs.push({ ref: cRef, crit: cVal });
                }
                const anchor = targetRef || pairs[0].ref;
                const rSpan = anchor.rng.row[1] - anchor.rng.row[0];
                const cSpan = anchor.rng.column[1] - anchor.rng.column[0];
                for (const p of pairs) {
                    if ((p.ref.rng.row[1] - p.ref.rng.row[0]) !== rSpan || (p.ref.rng.column[1] - p.ref.rng.column[0]) !== cSpan) {
                        return '#VALUE!';
                    }
                }
                let matchCount = 0;
                let numCount = 0;
                let totalSum = 0;
                for (let dr = 0; dr <= rSpan; dr++) {
                    for (let dc = 0; dc <= cSpan; dc++) {
                        let allMatch = true;
                        for (const p of pairs) {
                            const cCell = getCellObj(p.ref.rng.row[0] + dr, p.ref.rng.column[0] + dc, p.ref.sheetName);
                            if (typeof cCell?.v === 'string' && cCell.v.trim() === '#CYCLE!') return '#CYCLE!';
                            if (!matchCriteria(cCell?.v, p.crit)) {
                                allMatch = false;
                                break;
                            }
                        }
                        if (allMatch) {
                            matchCount++;
                            if (hasTarget) {
                                const tCell = getCellObj(targetRef.rng.row[0] + dr, targetRef.rng.column[0] + dc, targetRef.sheetName);
                                if (isFormulaError(tCell?.v)) return tCell.v.trim();
                                const n = toExcelNumber(tCell?.v);
                                if (n !== null) {
                                    totalSum += n;
                                    numCount++;
                                }
                            }
                        }
                    }
                }
                if (fn === 'COUNTIFS') return matchCount;
                if (fn === 'SUMIFS') return cleanFloat(totalSum);
                return numCount > 0 ? cleanFloat(totalSum / numCount) : '#DIV/0!';
            }
            if (fn === 'SUMPRODUCT') {
                if (args.length === 0 || (args.length === 1 && !args[0].trim())) return '#VALUE!';
                const arrays = [];
                for (const arg of args) {
                    const ref = parseRangeRef(arg);
                    if (ref) {
                        if (ref.missingSheet) return '#REF!';
                        const rows = ref.rng.row[1] - ref.rng.row[0] + 1;
                        const cols = ref.rng.column[1] - ref.rng.column[0] + 1;
                        const data = [];
                        for (let r = ref.rng.row[0]; r <= ref.rng.row[1]; r++) {
                            for (let c = ref.rng.column[0]; c <= ref.rng.column[1]; c++) {
                                const v = getCellObj(r, c, ref.sheetName)?.v;
                                if (isFormulaError(v)) return v.trim();
                                data.push(toExcelNumber(v) ?? 0);
                            }
                        }
                        arrays.push({ rows, cols, data });
                    } else {
                        const val = evalArgValue(arg);
                        if (isFormulaError(val)) return val.trim();
                        const num = typeof val === 'boolean' ? (val ? 1 : 0) : toExcelNumber(val);
                        if (num === null) return '#VALUE!';
                        arrays.push({ rows: 1, cols: 1, data: [num] });
                    }
                }
                const baseRows = arrays[0].rows;
                const baseCols = arrays[0].cols;
                for (let i = 1; i < arrays.length; i++) {
                    if (arrays[i].rows !== baseRows || arrays[i].cols !== baseCols) return '#VALUE!';
                }
                let sum = 0;
                const totalLen = baseRows * baseCols;
                for (let i = 0; i < totalLen; i++) {
                    let prod = 1;
                    for (const arr of arrays) prod *= arr.data[i];
                    sum += prod;
                }
                return cleanFloat(sum);
            }

            const evalNumericArg = (argStr, fallback) => {
                if (argStr === undefined) return { num: fallback, err: null };
                const raw = evalArgValue(argStr);
                if (isFormulaError(raw)) return { num: NaN, err: raw.trim() };
                const n = Number(raw);
                return isNaN(n) ? { num: NaN, err: '#VALUE!' } : { num: n, err: null };
            };
            if (fn === 'ROUND') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                const a1 = evalNumericArg(args[1], 0);
                if (a1.err) return a1.err;
                const factor = Math.pow(10, Math.trunc(a1.num));
                return Math.round(a0.num * factor) / factor;
            }
            if (fn === 'ROUNDUP' || fn === 'ROUNDDOWN') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                const a1 = evalNumericArg(args[1], 0);
                if (a1.err) return a1.err;
                if (a0.num === 0) return 0;
                const d = Math.trunc(a1.num);
                const absVal = Math.abs(a0.num);
                const rounder = fn === 'ROUNDUP' ? Math.ceil : Math.floor;
                let mag;
                if (d >= 0) {
                    const factor = Math.pow(10, d);
                    mag = rounder(cleanFloat(absVal * factor)) / factor;
                } else {
                    const factor = Math.pow(10, -d);
                    mag = rounder(cleanFloat(absVal / factor)) * factor;
                }
                return cleanFloat(a0.num < 0 ? -mag : mag);
            }
            if (fn === 'ABS') {
                const a0 = evalNumericArg(args[0]);
                return a0.err || Math.abs(a0.num);
            }
            if (fn === 'CEILING' || fn === 'FLOOR') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                const a1 = evalNumericArg(args[1], 1);
                if (a1.err) return a1.err;
                const sig = a1.num;
                if (sig === 0) return fn === 'CEILING' ? 0 : '#DIV/0!';
                const res = fn === 'CEILING' ? Math.ceil(a0.num / sig) * sig : Math.floor(a0.num / sig) * sig;
                return cleanFloat(res);
            }
            if (fn === 'MOD') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                const a1 = evalNumericArg(args[1]);
                if (a1.err) return a1.err;
                if (a1.num === 0) return '#DIV/0!';
                return cleanFloat(((a0.num % a1.num) + a1.num) % a1.num);
            }
            if (fn === 'INT') {
                const a0 = evalNumericArg(args[0]);
                return a0.err || Math.floor(a0.num);
            }
            if (fn === 'POWER') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                const a1 = evalNumericArg(args[1]);
                if (a1.err) return a1.err;
                return cleanFloat(Math.pow(a0.num, a1.num));
            }
            if (fn === 'SQRT') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                return a0.num < 0 ? '#NUM!' : cleanFloat(Math.sqrt(a0.num));
            }
            if (fn === 'RANK' || fn === 'RANK.EQ') {
                const a0 = evalNumericArg(args[0]);
                if (a0.err) return a0.err;
                const target = a0.num;
                const extracted = extractValuesFromArg(args[1]);
                if (extracted.error) return extracted.error;
                const nums = extracted.values;
                const order = Number(evalArgValue(args[2] ?? 0)) || 0;
                if (nums.length === 0) return '#N/A';
                const sorted = nums.slice().sort((a, b) => order ? a - b : b - a);
                const idx = sorted.indexOf(target);
                return idx >= 0 ? idx + 1 : '#N/A';
            }
            if (fn === 'LARGE' || fn === 'SMALL') {
                if (args.length < 2) return '#VALUE!';
                const extracted = extractValuesFromArg(args[0]);
                if (extracted.error) return extracted.error;
                const kArg = evalNumericArg(args[1]);
                if (kArg.err) return kArg.err;
                const k = Math.trunc(kArg.num);
                if (k < 1 || k > extracted.values.length) return '#NUM!';
                const sorted = extracted.values.slice().sort((a, b) => fn === 'LARGE' ? b - a : a - b);
                return cleanFloat(sorted[k - 1]);
            }
            if (fn === 'STDEV' || fn === 'STDEV.S' || fn === 'STDEV.P' || fn === 'STDEVP') {
                const nums = [];
                for (const arg of args) {
                    const extracted = extractValuesFromArg(arg);
                    if (extracted.error) return extracted.error;
                    nums.push(...extracted.values);
                }
                const isPop = fn === 'STDEV.P' || fn === 'STDEVP';
                if (isPop ? nums.length < 1 : nums.length < 2) return '#DIV/0!';
                const mean = nums.reduce((acc, v) => acc + v, 0) / nums.length;
                const sumSq = nums.reduce((acc, v) => acc + (v - mean) * (v - mean), 0);
                return cleanFloat(Math.sqrt(sumSq / (isPop ? nums.length : nums.length - 1)));
            }

            if (fn === 'XLOOKUP') {
                if (args.length < 3) return '#VALUE!';
                const key = evalArgValue(args[0]);
                if (isFormulaError(key)) return key.trim();
                const lookupRef = parseRangeRef(args[1]);
                const returnRef = parseRangeRef(args[2]);
                if (lookupRef?.missingSheet || returnRef?.missingSheet) return '#REF!';
                if (!lookupRef || !returnRef) return '#VALUE!';

                const lRows = lookupRef.rng.row[1] - lookupRef.rng.row[0] + 1;
                const lCols = lookupRef.rng.column[1] - lookupRef.rng.column[0] + 1;
                if (lRows > 1 && lCols > 1) return '#VALUE!';
                const isHorizontal = lRows === 1 && lCols > 1;
                const len = isHorizontal ? lCols : lRows;

                const rRows = returnRef.rng.row[1] - returnRef.rng.row[0] + 1;
                const rCols = returnRef.rng.column[1] - returnRef.rng.column[0] + 1;
                if (isHorizontal) {
                    if (rCols !== len) return '#VALUE!';
                } else if (len > 1 && rRows !== len) {
                    return '#VALUE!';
                } else if (len === 1 && rRows !== 1 && rCols !== 1) {
                    return '#VALUE!';
                }

                let matchMode = 0;
                if (args[4] !== undefined && args[4].trim() !== '') {
                    const mmRaw = evalArgValue(args[4]);
                    if (isFormulaError(mmRaw)) return mmRaw.trim();
                    matchMode = Number(mmRaw);
                    if (!Number.isInteger(matchMode) || ![-1, 0, 1, 2].includes(matchMode)) return '#VALUE!';
                }

                let searchMode = 1;
                if (args[5] !== undefined && args[5].trim() !== '') {
                    const smRaw = evalArgValue(args[5]);
                    if (isFormulaError(smRaw)) return smRaw.trim();
                    searchMode = Number(smRaw);
                    if (!Number.isInteger(searchMode) || ![-2, -1, 1, 2].includes(searchMode)) return '#VALUE!';
                }

                const reverse = searchMode === -1 || searchMode === -2;
                const keyNum = toExcelNumber(key);
                const keyStr = String(key ?? '').trim().toLowerCase();

                let wildcardRe = null;
                if (matchMode === 2) {
                    let pattern = '^';
                    const rawKey = String(key ?? '');
                    for (let k = 0; k < rawKey.length; k++) {
                        const ch = rawKey[k];
                        if (ch === '~' && k + 1 < rawKey.length) {
                            pattern += rawKey[++k].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                        } else if (ch === '*') {
                            pattern += '.*';
                        } else if (ch === '?') {
                            pattern += '.';
                        } else {
                            pattern += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                        }
                    }
                    wildcardRe = new RegExp(pattern + '$', 'i');
                }

                let exactIdx = -1;
                let approxIdx = -1;
                let approxBestNum = matchMode === -1 ? -Infinity : Infinity;
                let approxBestStr = null;

                for (let step = 0; step < len; step++) {
                    const i = reverse ? (len - 1 - step) : step;
                    const lr = isHorizontal ? lookupRef.rng.row[0] : lookupRef.rng.row[0] + i;
                    const lc = isHorizontal ? lookupRef.rng.column[0] + i : lookupRef.rng.column[0];
                    const cVal = getCellObj(lr, lc, lookupRef.sheetName)?.v;
                    if (typeof cVal === 'string' && cVal.trim() === '#CYCLE!') return '#CYCLE!';
                    if (cVal === null || cVal === undefined || cVal === '') continue;

                    if (matchMode === 2) {
                        if (wildcardRe.test(String(cVal))) {
                            exactIdx = i;
                            break;
                        }
                        continue;
                    }

                    const cNum = toExcelNumber(cVal);
                    const cStr = String(cVal).trim().toLowerCase();
                    const isExact = typeof key === 'boolean'
                        ? (cVal === key)
                        : ((keyNum !== null && cNum !== null && cNum === keyNum) || cStr === keyStr);
                    if (isExact) {
                        exactIdx = i;
                        break;
                    }

                    if (matchMode === -1 || matchMode === 1) {
                        if (keyNum !== null && cNum !== null) {
                            if (matchMode === -1 && cNum < keyNum && cNum > approxBestNum) {
                                approxBestNum = cNum;
                                approxIdx = i;
                            } else if (matchMode === 1 && cNum > keyNum && cNum < approxBestNum) {
                                approxBestNum = cNum;
                                approxIdx = i;
                            }
                        } else if (keyNum === null && cNum === null) {
                            if (matchMode === -1 && cStr < keyStr && (approxBestStr === null || cStr > approxBestStr)) {
                                approxBestStr = cStr;
                                approxIdx = i;
                            } else if (matchMode === 1 && cStr > keyStr && (approxBestStr === null || cStr < approxBestStr)) {
                                approxBestStr = cStr;
                                approxIdx = i;
                            }
                        }
                    }
                }

                const matchedIdx = exactIdx >= 0 ? exactIdx : approxIdx;
                if (matchedIdx >= 0) {
                    const rr = isHorizontal ? returnRef.rng.row[0] : returnRef.rng.row[0] + matchedIdx;
                    const rc = isHorizontal ? returnRef.rng.column[0] + matchedIdx : returnRef.rng.column[0];
                    const resVal = getCellObj(rr, rc, returnRef.sheetName)?.v;
                    return resVal !== undefined && resVal !== null ? resVal : 0;
                }
                if (args[3] !== undefined && args[3].trim() !== '') {
                    return evalArgValue(args[3]);
                }
                return '#N/A';
            }
            if (fn === 'VLOOKUP') {
                const key = evalArgValue(args[0]);
                if (isFormulaError(key)) return key.trim();
                const tableRef = parseRangeRef(args[1]);
                const colIdx = parseInt(evalArgValue(args[2]), 10);
                const isApprox = args[3] !== undefined ? Boolean(evalArgValue(args[3]) && !/^0|FALSE$/i.test(String(args[3]).trim())) : false;
                if (tableRef?.missingSheet) return '#REF!';
                if (!tableRef || isNaN(colIdx) || colIdx < 1) return '#VALUE!';
                const targetC = tableRef.rng.column[0] + colIdx - 1;
                if (targetC > tableRef.rng.column[1]) return '#REF!';
                const keyStr = String(key ?? '').trim().toLowerCase();
                const keyIsNum = typeof key === 'number' || (typeof key === 'string' && key.trim() !== '' && !isNaN(Number(key)));
                const keyNum = keyIsNum ? Number(key) : NaN;
                let approxRow = -1;
                let approxBest = -Infinity;
                for (let r = tableRef.rng.row[0]; r <= tableRef.rng.row[1]; r++) {
                    const cVal = getCellObj(r, tableRef.rng.column[0], tableRef.sheetName)?.v;
                    if (cVal === null || cVal === undefined) continue;
                    const cIsNum = typeof cVal === 'number' || (typeof cVal === 'string' && cVal.trim() !== '' && !isNaN(Number(cVal)));
                    const exactMatch = (keyIsNum && cIsNum && Number(cVal) === keyNum) ||
                        String(cVal).trim().toLowerCase() === keyStr;
                    if (exactMatch) {
                        const resCell = getCellObj(r, targetC, tableRef.sheetName);
                        return resCell?.v ?? 0;
                    }
                    if (isApprox && keyIsNum && cIsNum && Number(cVal) <= keyNum && Number(cVal) >= approxBest) {
                        approxBest = Number(cVal);
                        approxRow = r;
                    }
                }
                if (isApprox && approxRow >= 0) {
                    return getCellObj(approxRow, targetC, tableRef.sheetName)?.v ?? 0;
                }
                return '#N/A';
            }
            if (fn === 'HLOOKUP') {
                const key = evalArgValue(args[0]);
                if (isFormulaError(key)) return key.trim();
                const tableRef = parseRangeRef(args[1]);
                const rowIdx = parseInt(evalArgValue(args[2]), 10);
                if (tableRef?.missingSheet) return '#REF!';
                if (!tableRef || isNaN(rowIdx) || rowIdx < 1) return '#VALUE!';
                const targetR = tableRef.rng.row[0] + rowIdx - 1;
                if (targetR > tableRef.rng.row[1]) return '#REF!';
                const keyStr = String(key ?? '').trim().toLowerCase();
                const keyIsNum = typeof key === 'number' || (typeof key === 'string' && key.trim() !== '' && !isNaN(Number(key)));
                const keyNum = keyIsNum ? Number(key) : NaN;
                for (let c = tableRef.rng.column[0]; c <= tableRef.rng.column[1]; c++) {
                    const cVal = getCellObj(tableRef.rng.row[0], c, tableRef.sheetName)?.v;
                    if (cVal === null || cVal === undefined) continue;
                    const cIsNum = typeof cVal === 'number' || (typeof cVal === 'string' && cVal.trim() !== '' && !isNaN(Number(cVal)));
                    if ((keyIsNum && cIsNum && Number(cVal) === keyNum) ||
                        String(cVal).trim().toLowerCase() === keyStr) {
                        return getCellObj(targetR, c, tableRef.sheetName)?.v ?? 0;
                    }
                }
                return '#N/A';
            }
            if (fn === 'INDEX') {
                const rangeRef = parseRangeRef(args[0]);
                if (rangeRef?.missingSheet) return '#REF!';
                if (!rangeRef) return '#VALUE!';
                const isSingleRow = rangeRef.rng.row[0] === rangeRef.rng.row[1];
                const isSingleCol = rangeRef.rng.column[0] === rangeRef.rng.column[1];
                let rRaw = args[1] !== undefined ? parseInt(evalArgValue(args[1]), 10) : 1;
                let cRaw = args[2] !== undefined ? parseInt(evalArgValue(args[2]), 10) : 1;
                if (args.length === 2 && isSingleRow && !isSingleCol) {
                    cRaw = rRaw;
                    rRaw = 1;
                }
                const rOffset = Math.max(1, isNaN(rRaw) ? 1 : rRaw) - 1;
                const cOffset = Math.max(1, isNaN(cRaw) ? 1 : cRaw) - 1;
                const r = rangeRef.rng.row[0] + rOffset;
                const c = rangeRef.rng.column[0] + cOffset;
                if (r > rangeRef.rng.row[1] || c > rangeRef.rng.column[1]) return '#REF!';
                return getCellObj(r, c, rangeRef.sheetName)?.v ?? 0;
            }
            if (fn === 'MATCH') {
                const key = evalArgValue(args[0]);
                if (isFormulaError(key)) return key.trim();
                const rangeRef = parseRangeRef(args[1]);
                if (rangeRef?.missingSheet) return '#REF!';
                if (!rangeRef) return '#VALUE!';
                const keyStr = String(key ?? '').trim().toLowerCase();
                const keyIsNum = typeof key === 'number' || (typeof key === 'string' && key.trim() !== '' && !isNaN(Number(key)));
                const keyNum = keyIsNum ? Number(key) : NaN;
                const isHorizontal = (rangeRef.rng.row[0] === rangeRef.rng.row[1]) && (rangeRef.rng.column[1] > rangeRef.rng.column[0]);
                if (isHorizontal) {
                    for (let c = rangeRef.rng.column[0]; c <= rangeRef.rng.column[1]; c++) {
                        const cVal = getCellObj(rangeRef.rng.row[0], c, rangeRef.sheetName)?.v;
                        const cIsNum = typeof cVal === 'number' || (typeof cVal === 'string' && cVal.trim() !== '' && !isNaN(Number(cVal)));
                        if (cVal !== null && cVal !== undefined && ((keyIsNum && cIsNum && Number(cVal) === keyNum) || String(cVal).trim().toLowerCase() === keyStr)) {
                            return c - rangeRef.rng.column[0] + 1;
                        }
                    }
                } else {
                    for (let r = rangeRef.rng.row[0]; r <= rangeRef.rng.row[1]; r++) {
                        const cVal = getCellObj(r, rangeRef.rng.column[0], rangeRef.sheetName)?.v;
                        const cIsNum = typeof cVal === 'number' || (typeof cVal === 'string' && cVal.trim() !== '' && !isNaN(Number(cVal)));
                        if (cVal !== null && cVal !== undefined && ((keyIsNum && cIsNum && Number(cVal) === keyNum) || String(cVal).trim().toLowerCase() === keyStr)) {
                            return r - rangeRef.rng.row[0] + 1;
                        }
                    }
                }
                return '#N/A';
            }

            const isArgTruthy = (v) => Boolean(v && v !== 'FALSE' && v !== 'false' && v !== 0);
            if (fn === 'IF') {
                const condVal = evalArgValue(args[0]);
                if (isFormulaError(condVal)) return condVal.trim();
                return isArgTruthy(condVal) ? evalArgValue(args[1] ?? true) : evalArgValue(args[2] ?? false);
            }
            if (fn === 'IFS') {
                if (args.length < 2 || args.length % 2 !== 0) return '#VALUE!';
                for (let i = 0; i < args.length; i += 2) {
                    const condVal = evalArgValue(args[i]);
                    if (isFormulaError(condVal)) return condVal.trim();
                    if (isArgTruthy(condVal)) return evalArgValue(args[i + 1]);
                }
                return '#N/A';
            }
            if (fn === 'SWITCH') {
                if (args.length < 3) return '#VALUE!';
                const target = evalArgValue(args[0]);
                if (isFormulaError(target)) return target.trim();
                const targetNum = typeof target === 'boolean' ? null : toExcelNumber(target);
                const targetStr = String(target ?? '').trim().toLowerCase();
                for (let i = 1; i + 1 < args.length; i += 2) {
                    const cand = evalArgValue(args[i]);
                    if (isFormulaError(cand)) return cand.trim();
                    let matched = false;
                    if (typeof target === 'boolean' || typeof cand === 'boolean') {
                        matched = target === cand;
                    } else {
                        const candNum = toExcelNumber(cand);
                        if (targetNum !== null && candNum !== null) {
                            matched = targetNum === candNum;
                        } else if (targetNum === null && candNum === null) {
                            matched = targetStr === String(cand ?? '').trim().toLowerCase();
                        }
                    }
                    if (matched) return evalArgValue(args[i + 1]);
                }
                if (args.length % 2 === 0) return evalArgValue(args[args.length - 1]);
                return '#N/A';
            }
            if (fn === 'IFERROR') {
                const innerVal = evalArgValue(args[0]);
                if (isFormulaError(innerVal) || (typeof innerVal === 'number' && !Number.isFinite(innerVal))) {
                    return evalArgValue(args[1] ?? '');
                }
                return innerVal;
            }
            if (fn === 'IFNA') {
                const innerVal = evalArgValue(args[0]);
                if (typeof innerVal === 'string' && innerVal.trim() === '#N/A') {
                    return evalArgValue(args[1] ?? '');
                }
                return innerVal;
            }
            if (fn === 'AND') {
                let allTrue = true;
                for (const a of args) {
                    const v = evalArgValue(a);
                    if (isFormulaError(v)) return v.trim();
                    if (!isArgTruthy(v)) allTrue = false;
                }
                return allTrue;
            }
            if (fn === 'OR') {
                let anyTrue = false;
                for (const a of args) {
                    const v = evalArgValue(a);
                    if (isFormulaError(v)) return v.trim();
                    if (isArgTruthy(v)) anyTrue = true;
                }
                return anyTrue;
            }
            if (fn === 'NOT') {
                const v = evalArgValue(args[0]);
                if (isFormulaError(v)) return v.trim();
                return !isArgTruthy(v);
            }
            if (fn === 'HYPERLINK') {
                const rawUrl = String(evalArgValue(args[0]) ?? '').trim();
                if (rawUrl && typeof resolveCellFn?.onHyperlink === 'function' && (rawUrl.startsWith('#') || /^https?:\/\//i.test(rawUrl))) {
                    resolveCellFn.onHyperlink(rawUrl);
                }
                const label = args[1] !== undefined ? evalArgValue(args[1]) : rawUrl;
                return (label !== null && label !== undefined && label !== '') ? String(label) : rawUrl;
            }

            if (fn === 'CONCATENATE' || fn === 'CONCAT') {
                return args.map(a => String(evalArgValue(a) ?? '')).join('');
            }
            if (fn === 'TEXTJOIN') {
                if (args.length < 3) return '#VALUE!';
                const delimRaw = evalArgValue(args[0]);
                if (isFormulaError(delimRaw)) return delimRaw.trim();
                const delim = (delimRaw === null || delimRaw === undefined) ? '' : String(delimRaw);
                const ignoreRaw = evalArgValue(args[1]);
                if (isFormulaError(ignoreRaw)) return ignoreRaw.trim();
                const ignoreEmpty = isArgTruthy(ignoreRaw);
                const parts = [];
                for (let i = 2; i < args.length; i++) {
                    const ref = parseRangeRef(args[i]);
                    if (ref) {
                        if (ref.missingSheet) return '#REF!';
                        for (let r = ref.rng.row[0]; r <= ref.rng.row[1]; r++) {
                            for (let c = ref.rng.column[0]; c <= ref.rng.column[1]; c++) {
                                const v = getCellObj(r, c, ref.sheetName)?.v;
                                if (isFormulaError(v)) return v.trim();
                                const s = (v === null || v === undefined) ? '' : String(v);
                                if (!ignoreEmpty || s !== '') parts.push(s);
                            }
                        }
                    } else {
                        const v = evalArgValue(args[i]);
                        if (isFormulaError(v)) return v.trim();
                        const s = (v === null || v === undefined) ? '' : String(v);
                        if (!ignoreEmpty || s !== '') parts.push(s);
                    }
                }
                return parts.join(delim);
            }
            if (fn === 'TEXT') {
                if (args.length < 2) return '#VALUE!';
                const val = evalArgValue(args[0]);
                if (isFormulaError(val)) return val.trim();
                const fmtRaw = evalArgValue(args[1]);
                if (isFormulaError(fmtRaw)) return fmtRaw.trim();
                const fmtStr = String(fmtRaw ?? '');
                if (!fmtStr || fmtStr === '@' || /^general$/i.test(fmtStr)) {
                    return val === null || val === undefined ? '' : String(val);
                }
                if (val === '') return '';

                const stripQuotesForScan = (s) => s.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
                const fmtProbe = stripQuotesForScan(fmtStr);
                const isDateFmt = /[yYdDhHsSaA]/.test(fmtProbe) || (/[mM]/.test(fmtProbe) && !/[0#%]/.test(fmtProbe));

                if (isDateFmt) {
                    const p = parseExcelDateParts(val);
                    if (!p) return typeof val === 'number' ? '#VALUE!' : String(val ?? '');
                    const MONTH_FULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
                    const MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
                    const DAY_FULL = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
                    const DAY_SHORT = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
                    const DAY_ZH_FULL = ['星期日', '星期一', '星期二', '星期三', '星期四', '星期五', '星期六'];
                    const DAY_ZH_SHORT = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];
                    const dow = new Date(p.utcMs).getUTCDay();
                    const tokens = [];
                    let i = 0;
                    while (i < fmtStr.length) {
                        const ch = fmtStr[i];
                        if (ch === '"') {
                            const end = fmtStr.indexOf('"', i + 1);
                            if (end === -1) { tokens.push({ type: 'lit', text: fmtStr.slice(i + 1) }); break; }
                            tokens.push({ type: 'lit', text: fmtStr.slice(i + 1, end) });
                            i = end + 1;
                            continue;
                        }
                        if (ch === '\\' && i + 1 < fmtStr.length) {
                            tokens.push({ type: 'lit', text: fmtStr[i + 1] });
                            i += 2;
                            continue;
                        }
                        if (ch === '[') {
                            const end = fmtStr.indexOf(']', i + 1);
                            if (end !== -1) { i = end + 1; continue; }
                        }
                        const ampmM = fmtStr.slice(i).match(/^(AM\/PM|am\/pm|A\/P|a\/p)/);
                        if (ampmM) {
                            tokens.push({ type: 'ampm', raw: ampmM[1] });
                            i += ampmM[1].length;
                            continue;
                        }
                        const dtM = fmtStr.slice(i).match(/^([yYmMdDhHsSaA])\1*/);
                        if (dtM) {
                            tokens.push({ type: 'dt', ch: dtM[1].toLowerCase(), len: dtM[0].length });
                            i += dtM[0].length;
                            continue;
                        }
                        tokens.push({ type: 'lit', text: ch });
                        i++;
                    }
                    const hasAmPm = tokens.some(t => t.type === 'ampm');
                    let out = '';
                    for (let idx = 0; idx < tokens.length; idx++) {
                        const tok = tokens[idx];
                        if (tok.type === 'lit') { out += tok.text; continue; }
                        if (tok.type === 'ampm') {
                            const isPm = p.hh >= 12;
                            const isUpper = tok.raw[0] === 'A';
                            const isShort = tok.raw.length === 3;
                            out += isShort ? (isPm ? (isUpper ? 'P' : 'p') : (isUpper ? 'A' : 'a')) : (isPm ? (isUpper ? 'PM' : 'pm') : (isUpper ? 'AM' : 'am'));
                            continue;
                        }
                        if (tok.ch === 'y') {
                            out += tok.len <= 2 ? String(p.y).slice(-2) : String(p.y).padStart(4, '0');
                        } else if (tok.ch === 'm') {
                            let prevDt = null, nextDt = null;
                            for (let k = idx - 1; k >= 0; k--) if (tokens[k].type === 'dt') { prevDt = tokens[k]; break; }
                            for (let k = idx + 1; k < tokens.length; k++) if (tokens[k].type === 'dt') { nextDt = tokens[k]; break; }
                            if (prevDt?.ch === 'h' || nextDt?.ch === 's') {
                                out += tok.len >= 2 ? String(p.mm).padStart(2, '0') : String(p.mm);
                            } else if (tok.len >= 4) {
                                out += MONTH_FULL[p.m - 1];
                            } else if (tok.len === 3) {
                                out += MONTH_SHORT[p.m - 1];
                            } else {
                                out += tok.len === 2 ? String(p.m).padStart(2, '0') : String(p.m);
                            }
                        } else if (tok.ch === 'd') {
                            if (tok.len >= 4) out += DAY_FULL[dow];
                            else if (tok.len === 3) out += DAY_SHORT[dow];
                            else out += tok.len === 2 ? String(p.d).padStart(2, '0') : String(p.d);
                        } else if (tok.ch === 'a') {
                            out += tok.len >= 4 ? DAY_ZH_FULL[dow] : DAY_ZH_SHORT[dow];
                        } else if (tok.ch === 'h') {
                            const hVal = hasAmPm ? ((p.hh % 12) || 12) : p.hh;
                            out += tok.len >= 2 ? String(hVal).padStart(2, '0') : String(hVal);
                        } else if (tok.ch === 's') {
                            out += tok.len >= 2 ? String(p.ss).padStart(2, '0') : String(p.ss);
                        }
                    }
                    return out;
                }

                const num = (val === null || val === undefined) ? 0 : toExcelNumber(val);
                if (num === null) return String(val ?? '');
                const sections = [];
                let curSec = '';
                let inQ = false;
                for (let i = 0; i < fmtStr.length; i++) {
                    const ch = fmtStr[i];
                    if (ch === '"') { inQ = !inQ; curSec += ch; }
                    else if (ch === ';' && !inQ) { sections.push(curSec); curSec = ''; }
                    else curSec += ch;
                }
                sections.push(curSec);
                let sec = sections[0];
                let useAutoSign = true;
                let workNum = num;
                if (sections.length >= 2) {
                    if (num < 0) { sec = sections[1]; workNum = Math.abs(num); useAutoSign = false; }
                    else if (num === 0 && sections.length >= 3) { sec = sections[2]; workNum = 0; useAutoSign = false; }
                }
                const cleanSec = sec.replace(/\[[^\]]*\]/g, '');
                const unquoteLit = (s) => s.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
                // 用等长空格遮蔽引号字面量与转义字符，避免字面量中的数字、#、? 或逗号干扰掩码切片位置
                const unquotedSec = cleanSec.replace(/"[^"]*"|\\./g, (m) => ' '.repeat(m.length));
                if (!/[0#?]/.test(unquotedSec)) {
                    return unquoteLit(cleanSec);
                }
                if (/E[+-]/i.test(unquotedSec)) {
                    const decM = unquotedSec.match(/\.([0#]+)E/i);
                    const decs = decM ? decM[1].length : 2;
                    const expStr = (useAutoSign ? workNum : Math.abs(workNum)).toExponential(decs).toUpperCase();
                    return expStr.replace(/E([+-])(\d)$/, 'E$10$2');
                }
                const pctCount = (unquotedSec.match(/%/g) || []).length;
                const scaled = Math.abs(workNum) * Math.pow(100, pctCount);
                const maskMatch = unquotedSec.match(/([0#?,]+(?:\.[0#?]+)?)/);
                const maskIdx = maskMatch.index;
                const coreMask = maskMatch[1];
                const prefix = unquoteLit(cleanSec.slice(0, maskIdx));
                const suffix = unquoteLit(cleanSec.slice(maskIdx + coreMask.length));
                const [intMask, decMask = ''] = coreMask.split('.');
                const hasComma = intMask.includes(',');
                const minIntDigits = (intMask.match(/0/g) || []).length;
                const maxDec = (decMask.match(/[0#?]/g) || []).length;
                const minDec = (decMask.match(/0/g) || []).length;
                let fixed = scaled.toFixed(maxDec);
                let [intPart, decPart = ''] = fixed.split('.');
                if (maxDec > minDec && decPart) {
                    let trimEnd = decPart.length;
                    while (trimEnd > minDec && decPart[trimEnd - 1] === '0') trimEnd--;
                    decPart = decPart.slice(0, trimEnd);
                }
                if (intPart === '0' && minIntDigits === 0 && decPart) {
                    intPart = '';
                } else if (intPart.length < minIntDigits) {
                    intPart = intPart.padStart(minIntDigits, '0');
                }
                if (hasComma && intPart) {
                    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
                }
                const sign = (useAutoSign && num < 0 && scaled !== 0) ? '-' : '';
                return `${sign}${prefix}${intPart}${decPart ? '.' + decPart : ''}${suffix}`;
            }
            if (fn === 'LEFT') {
                const s = String(evalArgValue(args[0]) ?? '');
                const n = args[1] !== undefined ? Math.max(0, parseInt(evalArgValue(args[1]), 10) || 0) : 1;
                return s.slice(0, n);
            }
            if (fn === 'RIGHT') {
                const s = String(evalArgValue(args[0]) ?? '');
                const n = args[1] !== undefined ? Math.max(0, parseInt(evalArgValue(args[1]), 10) || 0) : 1;
                return n === 0 ? '' : s.slice(-n);
            }
            if (fn === 'MID') {
                const s = String(evalArgValue(args[0]) ?? '');
                const start = Math.max(1, parseInt(evalArgValue(args[1]), 10) || 1) - 1;
                const len = Math.max(0, parseInt(evalArgValue(args[2]), 10) || 0);
                return s.slice(start, start + len);
            }
            if (fn === 'LEN') return String(evalArgValue(args[0]) ?? '').length;
            if (fn === 'TRIM') return String(evalArgValue(args[0]) ?? '').trim().replace(/\s+/g, ' ');
            if (fn === 'UPPER') return String(evalArgValue(args[0]) ?? '').toUpperCase();
            if (fn === 'LOWER') return String(evalArgValue(args[0]) ?? '').toLowerCase();
            if (fn === 'PROPER') {
                return String(evalArgValue(args[0]) ?? '').toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
            }
            if (fn === 'SUBSTITUTE') {
                if (args.length < 3) return '#VALUE!';
                const sRaw = evalArgValue(args[0]);
                if (isFormulaError(sRaw)) return sRaw.trim();
                const oldRaw = evalArgValue(args[1]);
                if (isFormulaError(oldRaw)) return oldRaw.trim();
                const newRaw = evalArgValue(args[2]);
                if (isFormulaError(newRaw)) return newRaw.trim();
                const s = String(sRaw ?? '');
                const oldTxt = String(oldRaw ?? '');
                const newTxt = String(newRaw ?? '');
                if (args[3] !== undefined && args[3].trim() !== '') {
                    const instArg = evalNumericArg(args[3]);
                    if (instArg.err) return instArg.err;
                    const inst = Math.trunc(instArg.num);
                    if (inst < 1) return '#VALUE!';
                    if (!oldTxt) return s;
                    let occ = 0;
                    let from = 0;
                    while (from <= s.length) {
                        const pos = s.indexOf(oldTxt, from);
                        if (pos === -1) return s;
                        occ++;
                        if (occ === inst) {
                            return s.slice(0, pos) + newTxt + s.slice(pos + oldTxt.length);
                        }
                        from = pos + oldTxt.length;
                    }
                    return s;
                }
                return oldTxt ? s.split(oldTxt).join(newTxt) : s;
            }
            if (fn === 'REPLACE') {
                if (args.length < 4) return '#VALUE!';
                const oldRaw = evalArgValue(args[0]);
                if (isFormulaError(oldRaw)) return oldRaw.trim();
                const startArg = evalNumericArg(args[1]);
                if (startArg.err) return startArg.err;
                const lenArg = evalNumericArg(args[2]);
                if (lenArg.err) return lenArg.err;
                const newRaw = evalArgValue(args[3]);
                if (isFormulaError(newRaw)) return newRaw.trim();
                const start = Math.trunc(startArg.num);
                const count = Math.trunc(lenArg.num);
                if (start < 1 || count < 0) return '#VALUE!';
                const oldStr = String(oldRaw ?? '');
                const newStr = String(newRaw ?? '');
                return oldStr.slice(0, start - 1) + newStr + oldStr.slice(start - 1 + count);
            }
            if (fn === 'FIND' || fn === 'SEARCH') {
                const findTxt = String(evalArgValue(args[0]) ?? '');
                const withinTxt = String(evalArgValue(args[1]) ?? '');
                const startNum = Math.max(1, parseInt(evalArgValue(args[2] ?? 1), 10) || 1) - 1;
                const idx = fn === 'SEARCH'
                    ? withinTxt.toLowerCase().indexOf(findTxt.toLowerCase(), startNum)
                    : withinTxt.indexOf(findTxt, startNum);
                return idx >= 0 ? idx + 1 : '#VALUE!';
            }

            if (fn === 'TODAY') {
                const d = new Date();
                return formatYMD(d.getFullYear(), d.getMonth() + 1, d.getDate());
            }
            if (fn === 'NOW') {
                const d = new Date();
                return `${formatYMD(d.getFullYear(), d.getMonth() + 1, d.getDate())} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
            }
            if (fn === 'DATE') {
                const y = parseInt(evalArgValue(args[0]), 10);
                const m = parseInt(evalArgValue(args[1]), 10);
                const day = parseInt(evalArgValue(args[2]), 10);
                if (isNaN(y) || isNaN(m) || isNaN(day)) return '#VALUE!';
                const d = new Date(y, m - 1, day);
                return formatYMD(d.getFullYear(), d.getMonth() + 1, d.getDate());
            }
            if (fn === 'YEAR' || fn === 'MONTH' || fn === 'DAY') {
                const rawVal = evalArgValue(args[0]);
                if (isFormulaError(rawVal)) return rawVal.trim();
                const p = parseExcelDateParts(rawVal);
                if (!p) return '#VALUE!';
                if (fn === 'YEAR') return p.y;
                if (fn === 'MONTH') return p.m;
                return p.d;
            }
            if (fn === 'EDATE' || fn === 'EOMONTH') {
                if (args.length < 2) return '#VALUE!';
                const rawDate = evalArgValue(args[0]);
                if (isFormulaError(rawDate)) return rawDate.trim();
                const p = parseExcelDateParts(rawDate);
                if (!p) return '#VALUE!';
                const mArg = evalNumericArg(args[1]);
                if (mArg.err) return mArg.err;
                const offset = Math.trunc(mArg.num);
                if (fn === 'EOMONTH') {
                    const dt = new Date(Date.UTC(p.y, (p.m - 1) + offset + 1, 0));
                    return formatYMD(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
                }
                const totalMonths = (p.y * 12 + (p.m - 1)) + offset;
                const ty = Math.floor(totalMonths / 12);
                const tm = ((totalMonths % 12) + 12) % 12;
                const maxDay = new Date(Date.UTC(ty, tm + 1, 0)).getUTCDate();
                return formatYMD(ty, tm + 1, Math.min(p.d, maxDay));
            }
            if (fn === 'DATEDIF') {
                if (args.length < 3) return '#VALUE!';
                const rawStart = evalArgValue(args[0]);
                if (isFormulaError(rawStart)) return rawStart.trim();
                const rawEnd = evalArgValue(args[1]);
                if (isFormulaError(rawEnd)) return rawEnd.trim();
                const rawUnit = evalArgValue(args[2]);
                if (isFormulaError(rawUnit)) return rawUnit.trim();
                const s = parseExcelDateParts(rawStart);
                const e = parseExcelDateParts(rawEnd);
                if (!s || !e) return '#VALUE!';
                if (s.utcMs > e.utcMs) return '#NUM!';
                const unit = String(rawUnit ?? '').trim().toUpperCase();
                if (unit === 'D') return Math.round((e.utcMs - s.utcMs) / 86400000);
                if (unit === 'M') return (e.y - s.y) * 12 + (e.m - s.m) - (e.d < s.d ? 1 : 0);
                if (unit === 'Y') return (e.y - s.y) - ((e.m < s.m || (e.m === s.m && e.d < s.d)) ? 1 : 0);
                if (unit === 'YM') return ((e.m - s.m - (e.d < s.d ? 1 : 0)) % 12 + 12) % 12;
                if (unit === 'MD') {
                    if (e.d >= s.d) return e.d - s.d;
                    const prevMonthDays = new Date(Date.UTC(e.y, e.m - 1, 0)).getUTCDate();
                    return prevMonthDays - s.d + e.d;
                }
                if (unit === 'YD') {
                    const anchorY = (e.m < s.m || (e.m === s.m && e.d < s.d)) ? e.y - 1 : e.y;
                    const maxDay = new Date(Date.UTC(anchorY, s.m, 0)).getUTCDate();
                    const anchorMs = Date.UTC(anchorY, s.m - 1, Math.min(s.d, maxDay));
                    return Math.round((e.utcMs - anchorMs) / 86400000);
                }
                return '#NUM!';
            }
            if (fn === 'WEEKDAY') {
                if (args.length < 1) return '#VALUE!';
                const rawDate = evalArgValue(args[0]);
                if (isFormulaError(rawDate)) return rawDate.trim();
                const p = parseExcelDateParts(rawDate);
                if (!p) return '#VALUE!';
                const rtArg = evalNumericArg(args[1], 1);
                if (rtArg.err) return rtArg.err;
                const rt = Math.trunc(rtArg.num);
                const dow = new Date(p.utcMs).getUTCDay();
                if (rt === 1 || rt === 17) return dow + 1;
                if (rt === 2 || rt === 11) return dow === 0 ? 7 : dow;
                if (rt === 3) return (dow + 6) % 7;
                if (rt >= 12 && rt <= 16) {
                    const startDow = rt - 10;
                    return ((dow - startDow + 7) % 7) + 1;
                }
                return '#NUM!';
            }
            if (fn === 'NETWORKDAYS') {
                if (args.length < 2) return '#VALUE!';
                const rawStart = evalArgValue(args[0]);
                if (isFormulaError(rawStart)) return rawStart.trim();
                const rawEnd = evalArgValue(args[1]);
                if (isFormulaError(rawEnd)) return rawEnd.trim();
                const s = parseExcelDateParts(rawStart);
                const e = parseExcelDateParts(rawEnd);
                if (!s || !e) return '#VALUE!';
                const holidaySet = new Set();
                if (args[2] !== undefined && args[2].trim() !== '') {
                    const hRef = parseRangeRef(args[2]);
                    if (hRef) {
                        if (hRef.missingSheet) return '#REF!';
                        for (let r = hRef.rng.row[0]; r <= hRef.rng.row[1]; r++) {
                            for (let c = hRef.rng.column[0]; c <= hRef.rng.column[1]; c++) {
                                const hv = getCellObj(r, c, hRef.sheetName)?.v;
                                if (hv === null || hv === undefined || hv === '') continue;
                                if (isFormulaError(hv)) return hv.trim();
                                const hp = parseExcelDateParts(hv);
                                if (!hp) return '#VALUE!';
                                holidaySet.add(hp.utcMs);
                            }
                        }
                    } else {
                        const hv = evalArgValue(args[2]);
                        if (isFormulaError(hv)) return hv.trim();
                        if (hv !== null && hv !== undefined && hv !== '') {
                            const hp = parseExcelDateParts(hv);
                            if (!hp) return '#VALUE!';
                            holidaySet.add(hp.utcMs);
                        }
                    }
                }
                const sign = s.utcMs <= e.utcMs ? 1 : -1;
                const lo = Math.min(s.utcMs, e.utcMs);
                const hi = Math.max(s.utcMs, e.utcMs);
                const totalDays = Math.round((hi - lo) / 86400000) + 1;
                const fullWeeks = Math.floor(totalDays / 7);
                const rem = totalDays % 7;
                const startDow = new Date(lo).getUTCDay();
                let workdays = fullWeeks * 5;
                for (let i = 0; i < rem; i++) {
                    const d = (startDow + i) % 7;
                    if (d >= 1 && d <= 5) workdays++;
                }
                for (const hMs of holidaySet) {
                    if (hMs >= lo && hMs <= hi) {
                        const hd = new Date(hMs).getUTCDay();
                        if (hd >= 1 && hd <= 5) workdays--;
                    }
                }
                return cleanFloat(sign * workdays);
            }

            if (fn === 'ISNUMBER') {
                const v = evalArgValue(args[0]);
                return typeof v === 'number' && Number.isFinite(v);
            }
            if (fn === 'ISTEXT') {
                const v = evalArgValue(args[0]);
                return typeof v === 'string' && !isFormulaError(v);
            }
            if (fn === 'ISBLANK') {
                const ref = parseRangeRef(args[0]);
                if (ref?.isSingle) {
                    const cell = getCellObj(ref.rng.row[0], ref.rng.column[0], ref.sheetName);
                    return !cell || cell.v === null || cell.v === undefined || cell.v === '';
                }
                const v = evalArgValue(args[0]);
                return v === null || v === undefined || v === '';
            }
            if (fn === 'ISERROR') {
                const v = evalArgValue(args[0]);
                return isFormulaError(v) || (typeof v === 'number' && !Number.isFinite(v));
            }
            if (fn === 'ISNA') {
                const v = evalArgValue(args[0]);
                return typeof v === 'string' && v.trim() === '#N/A';
            }
            if (fn === 'VALUE') {
                const v = evalArgValue(args[0]);
                if (isFormulaError(v)) return v.trim();
                if (typeof v === 'number') return Number.isFinite(v) ? v : '#VALUE!';
                if (typeof v === 'boolean') return '#VALUE!';
                const s = String(v ?? '').trim().replace(/,/g, '');
                const n = s !== '' ? Number(s) : NaN;
                return Number.isFinite(n) ? n : '#VALUE!';
            }
            if (fn === 'N') {
                const v = evalArgValue(args[0]);
                if (isFormulaError(v)) return v.trim();
                if (typeof v === 'number') return v;
                return v === true ? 1 : 0;
            }

            if (fn === 'PMT') {
                if (args.length < 3) return '#VALUE!';
                const rateArg = evalNumericArg(args[0]);
                if (rateArg.err) return rateArg.err;
                const nperArg = evalNumericArg(args[1]);
                if (nperArg.err) return nperArg.err;
                const pvArg = evalNumericArg(args[2]);
                if (pvArg.err) return pvArg.err;
                const fvArg = evalNumericArg(args[3], 0);
                if (fvArg.err) return fvArg.err;
                const typeArg = evalNumericArg(args[4], 0);
                if (typeArg.err) return typeArg.err;
                const rate = rateArg.num;
                const nper = nperArg.num;
                const pv = pvArg.num;
                const fv = fvArg.num;
                const type = typeArg.num !== 0 ? 1 : 0;
                if (nper === 0) return '#NUM!';
                if (rate === 0) return cleanFloat(-(pv + fv) / nper);
                const pvif = Math.pow(1 + rate, nper);
                const denom = (1 + rate * type) * (pvif - 1);
                if (!Number.isFinite(pvif) || denom === 0) return '#NUM!';
                const pmt = -(rate * (pv * pvif + fv)) / denom;
                return Number.isFinite(pmt) ? cleanFloat(pmt) : '#NUM!';
            }
            if (fn === 'NPV') {
                if (args.length < 2) return '#VALUE!';
                const rateArg = evalNumericArg(args[0]);
                if (rateArg.err) return rateArg.err;
                const rate = rateArg.num;
                if (rate === -1) return '#DIV/0!';
                const vals = [];
                for (let i = 1; i < args.length; i++) {
                    const extracted = extractValuesFromArg(args[i]);
                    if (extracted.error) return extracted.error;
                    vals.push(...extracted.values);
                }
                let total = 0;
                for (let i = 0; i < vals.length; i++) {
                    total += vals[i] / Math.pow(1 + rate, i + 1);
                }
                return Number.isFinite(total) ? cleanFloat(total) : '#NUM!';
            }
            if (fn === 'IRR') {
                if (args.length < 1) return '#VALUE!';
                const extracted = extractValuesFromArg(args[0]);
                if (extracted.error) return extracted.error;
                const cfs = extracted.values;
                const hasPos = cfs.some(v => v > 0);
                const hasNeg = cfs.some(v => v < 0);
                if (!hasPos || !hasNeg) return '#NUM!';
                const guessArg = evalNumericArg(args[1], 0.1);
                if (guessArg.err) return guessArg.err;
                let r = guessArg.num > -1 ? guessArg.num : 0.1;
                const evalNpv = (x) => {
                    let s = 0;
                    for (let t = 0; t < cfs.length; t++) s += cfs[t] / Math.pow(1 + x, t);
                    return s;
                };
                for (let iter = 0; iter < 100; iter++) {
                    let f = 0;
                    let df = 0;
                    for (let t = 0; t < cfs.length; t++) {
                        const pow = Math.pow(1 + r, t);
                        f += cfs[t] / pow;
                        if (t > 0) df -= (t * cfs[t]) / (pow * (1 + r));
                    }
                    if (!Number.isFinite(f) || !Number.isFinite(df)) return '#NUM!';
                    if (Math.abs(f) < 1e-9) return cleanFloat(r);
                    if (Math.abs(df) < 1e-14) return '#NUM!';
                    let nextR = r - f / df;
                    if (nextR <= -1) nextR = (r - 1) / 2;
                    if (Math.abs(nextR - r) < 1e-9) {
                        r = nextR;
                        break;
                    }
                    r = nextR;
                }
                return (Number.isFinite(r) && r > -1 && Math.abs(evalNpv(r)) < 1e-6) ? cleanFloat(r) : '#NUM!';
            }

            return undefined;
        };

        // 使用线性左向右词法扫描保护字符串字面量，保留带 ! 的跨表引号前缀，彻底杜绝多跨表引用时的正则回溯吞并
        const stashed = stashFormulaLiterals(expr, '__STR_LIT_', true);
        const stringLiterals = stashed.literals;
        const stashStringLiteral = (jsonStr) => {
            const idx = stringLiterals.length;
            stringLiterals.push(jsonStr);
            return `__STR_LIT_${idx}__`;
        };
        const restoreStringLiterals = (str) => String(str).replace(/__STR_LIT_(\d+)__/g, (m, idx) => {
            const i = Number(idx);
            return i >= 0 && i < stringLiterals.length ? stringLiterals[i] : m;
        });

        let evaluatable = stashed.text;

        let parenDepth = 0;
        for (let i = 0; i < evaluatable.length; i++) {
            if (evaluatable[i] === '(') parenDepth++;
            else if (evaluatable[i] === ')') {
                parenDepth--;
                if (parenDepth < 0) return '#VALUE!';
            }
        }
        if (parenDepth !== 0) return '#VALUE!';

        const topFnMatch = evaluatable.match(/^([A-Za-z_][A-Za-z0-9_.]*)\s*\(([\s\S]*)\)$/);
        if (topFnMatch) {
            const openParenIdx = evaluatable.indexOf('(');
            let depth = 0;
            let closedAtEnd = false;
            for (let i = openParenIdx; i < evaluatable.length; i++) {
                const ch = evaluatable[i];
                if (ch === '(') depth++;
                else if (ch === ')') {
                    depth--;
                    if (depth === 0) {
                        closedAtEnd = (i === evaluatable.length - 1);
                        break;
                    }
                }
            }
            if (closedAtEnd) {
                const fnRes = evalTopFunction(topFnMatch[1], restoreStringLiterals(topFnMatch[2]));
                if (fnRes !== undefined) return fnRes;
            }
        }

        // 复合公式内嵌函数由内向外归约
        const subFnRe = /\b(SUM|AVERAGE|AVG|COUNT|COUNTA|MAX|MIN|MEDIAN|SUMIF|COUNTIF|AVERAGEIF|SUMIFS|COUNTIFS|AVERAGEIFS|SUMPRODUCT|ROUNDUP|ROUNDDOWN|ROUND|ABS|CEILING|FLOOR|MOD|INT|POWER|SQRT|RANK\.EQ|RANK|LARGE|SMALL|STDEV\.S|STDEV\.P|STDEVP|STDEV|VLOOKUP|HLOOKUP|XLOOKUP|INDEX|MATCH|IFS|SWITCH|IFERROR|IFNA|IF|AND|OR|NOT|HYPERLINK|CONCATENATE|CONCAT|TEXTJOIN|TEXT|LEFT|RIGHT|MID|LEN|TRIM|UPPER|LOWER|PROPER|SUBSTITUTE|REPLACE|FIND|SEARCH|TODAY|NOW|DATE|YEAR|MONTH|DAY|EDATE|EOMONTH|DATEDIF|WEEKDAY|NETWORKDAYS|ISNUMBER|ISTEXT|ISBLANK|ISERROR|ISNA|VALUE|N|PMT|NPV|IRR)\s*\(([^()]*)\)/i;
        let loopGuard = 0;
        while (subFnRe.test(evaluatable) && loopGuard++ < 40) {
            evaluatable = evaluatable.replace(subFnRe, (_, fn, innerArgs) => {
                const subRes = evalTopFunction(fn, restoreStringLiterals(innerArgs));
                if (typeof subRes === 'number' && Number.isFinite(subRes)) {
                    return subRes < 0 ? ` ${subRes}` : String(subRes);
                }
                if (typeof subRes === 'boolean') return subRes ? 'true' : 'false';
                if (typeof subRes === 'string') {
                    if (FORMULA_ERROR_TOKENS.has(subRes.trim())) {
                        return `__ERR_TOK_${subRes.trim()}__`;
                    }
                    return stashStringLiteral(JSON.stringify(subRes));
                }
                return '0';
            });
        }

        const subErrMatch = evaluatable.match(/__ERR_TOK_(#[A-Z0-9/?!]+)__/);
        if (subErrMatch) return subErrMatch[1];
        const litErrMatch = evaluatable.match(/#(VALUE!|REF!|NAME\?|DIV\/0!|N\/A|NULL!|NUM!|CYCLE!|ERROR!)/);
        if (litErrMatch) return litErrMatch[0];

        evaluatable = evaluatable.replace(/(?<![<>=!])=(?![=])/g, '===');
        evaluatable = evaluatable.replace(/<>/g, '!==');
        evaluatable = evaluatable.replace(/(?<!&)&(?!&)/g, "+ '' +");
        evaluatable = evaluatable.replace(/\bTRUE\b/gi, 'true').replace(/\bFALSE\b/gi, 'false');

        let cellRefError = null;
        evaluatable = evaluatable.replace(/(?<![A-Za-z0-9_])(?:(?:'([^']+)'|"([^"]+)"|([A-Za-z0-9_$\u4e00-\u9fa5]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?!\s*\()/g, (full, q1, q2, bare, col, row, offset, wholeStr) => {
            if (full.startsWith('__STR_LIT_')) return full;
            const r = parseInt(row, 10) - 1;
            const c = colLetterToIdx(col);
            const sheetRef = (q1 || q2 || bare || '').trim() || null;
            if (isMissingSheet(sheetRef)) {
                if (!cellRefError) cellRefError = '#REF!';
                return '__ERR_TOK_#REF!__';
            }
            const cell = getCellObj(r, c, sheetRef);
            const v = cell?.v;
            if (typeof v === 'string' && FORMULA_ERROR_TOKENS.has(v.trim())) {
                if (!cellRefError) cellRefError = v.trim();
                return `__ERR_TOK_${v.trim()}__`;
            }
            if (typeof v === 'number' && Number.isFinite(v)) return `(${v})`;
            if (typeof v === 'string') return stashStringLiteral(JSON.stringify(v));
            if (typeof v === 'boolean') return v ? 'true' : 'false';
            const before = wholeStr.slice(0, offset).trimEnd();
            const after = wholeStr.slice(offset + full.length).trimStart();
            const isStringContext = /^(?:===|!==)\s*__STR_LIT_\d+__/.test(after)
                || /__STR_LIT_\d+__\s*(?:===|!==)$/.test(before)
                || /\+\s*''\s*\+$/.test(before)
                || /^\+\s*''\s*\+/.test(after);
            return isStringContext ? '""' : '0';
        });

        if (cellRefError) return cellRefError;

        // 安全运算校验与敏感全局对象拦截 (先校验非字符串代码结构，避免内容中的 $, @, emoji 或敏感词误触发拒绝)
        if (/\b(window|document|globalThis|global|top|parent|self|location|navigator|cookie|localStorage|sessionStorage|fetch|XMLHttpRequest|eval|Function|import|require|process)\b/i.test(evaluatable)) {
            return '#REF!';
        }

        // 未归约的函数名或未知标识符统一返回 Excel #NAME? (排除 true/false、字符串占位符及科学计数法 e/E)
        const identScan = evaluatable.replace(/(\d+(?:\.\d+)?)[eE][+-]?\d+/g, '$1');
        const identTokens = identScan.match(/[A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_\u4e00-\u9fa5]*/g) || [];
        for (const tok of identTokens) {
            if (tok !== 'true' && tok !== 'false' && !/^__STR_LIT_\d+__$/.test(tok)) {
                return '#NAME?';
            }
        }

        const convertPercentPostfix = (exprStr) => {
            let s = exprStr;
            let guard = 0;
            while (guard++ < 30) {
                const next = s.replace(/(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)\s*%/g, '($1*0.01)');
                if (next !== s) { s = next; continue; }
                const parenMatch = s.match(/\)\s*%/);
                if (!parenMatch) break;
                const closeIdx = parenMatch.index;
                let depth = 0, openIdx = -1;
                for (let k = closeIdx; k >= 0; k--) {
                    if (s[k] === ')') depth++;
                    else if (s[k] === '(') {
                        depth--;
                        if (depth === 0) { openIdx = k; break; }
                    }
                }
                if (openIdx < 0) break;
                s = s.slice(0, openIdx) + '(' + s.slice(openIdx, closeIdx + 1) + '*0.01)' + s.slice(closeIdx + parenMatch[0].length);
            }
            return s;
        };

        // Excel 幂运算符 (^ -> **)：若左操作数为一元负号/正号 (如 =-2^2 或 =-A1^2)，按 Excel 优先级包裹为 (-base)**exp，同时避免 JS SyntaxError
        const convertCaretPower = (exprStr) => {
            if (!exprStr.includes('^')) return exprStr;
            let s = exprStr;
            for (let i = 0; i < s.length; i++) {
                if (s[i] !== '-' && s[i] !== '+') continue;
                let p = i - 1;
                while (p >= 0 && /\s/.test(s[p])) p--;
                if (p >= 0 && !'+-*/(^=<>&!?:,['.includes(s[p])) continue;
                let j = i + 1;
                while (j < s.length && /\s/.test(s[j])) j++;
                let endIdx = -1;
                if (s[j] === '(') {
                    let depth = 0;
                    for (let k = j; k < s.length; k++) {
                        if (s[k] === '(') depth++;
                        else if (s[k] === ')') {
                            depth--;
                            if (depth === 0) { endIdx = k + 1; break; }
                        }
                    }
                } else {
                    const numM = s.slice(j).match(/^\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/);
                    if (numM) endIdx = j + numM[0].length;
                }
                if (endIdx < 0) continue;
                let q = endIdx;
                while (q < s.length && /\s/.test(s[q])) q++;
                if (s[q] === '^') {
                    s = s.slice(0, i) + '(' + s.slice(i, endIdx) + ')' + s.slice(endIdx);
                    i += 1;
                }
            }
            return s.replace(/\^/g, '**');
        };

        evaluatable = convertCaretPower(convertPercentPostfix(evaluatable));

        try {
            if (!/^[0-9+\-*/%().,\s><=!?:|^~"'\w\u4e00-\u9fa5\u3000-\u303f\uff00-\uffef]+$/.test(evaluatable)) return null;
            evaluatable = restoreStringLiterals(evaluatable);
            const res = Function(
                "window", "document", "globalThis", "global", "fetch", "location", "localStorage", "sessionStorage",
                `"use strict"; return (${evaluatable});`
            )(null, null, null, null, null, null, null, null);
            if (typeof res === 'number') {
                if (!Number.isFinite(res)) {
                    return isNaN(res) ? '#VALUE!' : '#DIV/0!';
                }
                return cleanFloat(res);
            }
            return res;
        } catch (_) {
            return '#VALUE!';
        }
    }

    // =========================================================================
    // 3. OdinSheet 单表模型 (OdinSheetModel)
    // =========================================================================
    class OdinSheetModel {
        constructor(raw = {}) {
            this.id = raw.id || raw.index || `sheet_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
            this.name = String(raw.name || 'Sheet1').trim();
            this.order = Number.isInteger(Number(raw.order)) ? Number(raw.order) : 0;
            this.status = Number(raw.status) === 1 ? 1 : 0;
            this.hide = Number(raw.hide) === 1 ? 1 : 0;

            this.rowCount = Math.max(DEFAULT_ROW_COUNT, Number(raw.row) || Number(raw.rowCount) || DEFAULT_ROW_COUNT);
            this.colCount = Math.max(DEFAULT_COL_COUNT, Number(raw.column) || Number(raw.colCount) || DEFAULT_COL_COUNT);

            this.defaultRowHeight = DEFAULT_ROW_HEIGHT;
            this.defaultColWidth = DEFAULT_COL_WIDTH;

            this.config = raw.config ? deepClone(raw.config) : {};
            if (!this.config.merge) this.config.merge = {};
            if (!this.config.rowlen) this.config.rowlen = {};
            if (!this.config.columnlen) this.config.columnlen = {};
            if (!this.config.borderInfo) this.config.borderInfo = [];

            this.frozen = raw.frozen ? deepClone(raw.frozen) : null;
            this.chart = Array.isArray(raw.chart) ? deepClone(raw.chart) : [];
            this.images = raw.images ? deepClone(raw.images) : {};
            this.conditionFormat = Array.isArray(raw.conditionFormat)
                ? deepClone(raw.conditionFormat)
                : (Array.isArray(raw.condFormats) ? deepClone(raw.condFormats) : []);

            this.color = raw.color || null;
            this.pivotConfig = raw.pivotConfig ? deepClone(raw.pivotConfig) : null;
            this.data = [];
            this.hiddenRows = new Set(Array.isArray(raw.hiddenRows) ? raw.hiddenRows : []);
            this.filterRules = Array.isArray(raw.filterRules) ? deepClone(raw.filterRules) : [];
            this.filterScope = raw.filterScope ? deepClone(raw.filterScope) : null;
            this.filterMatchMode = raw.filterMatchMode === 'or' ? 'or' : 'and';
            this.filter_select = raw.filter_select ? deepClone(raw.filter_select) : null;
            this._initDataMatrix(raw);
        }

        get condFormats() {
            return this.conditionFormat;
        }

        set condFormats(val) {
            this.conditionFormat = Array.isArray(val) ? val : [];
        }

        toDataMatrix() {
            return this.data;
        }

        _initDataMatrix(raw) {
            const reqR = this.rowCount;
            const reqC = this.colCount;
            this.data = Array.from({ length: reqR }, () => new Array(reqC).fill(null));

            if (Array.isArray(raw.data) && raw.data.length > 0) {
                for (let r = 0; r < raw.data.length; r++) {
                    const rowArr = raw.data[r];
                    if (!Array.isArray(rowArr)) continue;
                    if (r >= this.data.length) this.expandTo(r + 1, reqC);
                    for (let c = 0; c < rowArr.length; c++) {
                        if (rowArr[c] !== null && rowArr[c] !== undefined) this.data[r][c] = toStandardCell(rowArr[c]);
                    }
                }
            } else if (Array.isArray(raw.celldata) && raw.celldata.length > 0) {
                raw.celldata.forEach(item => {
                    if (item && item.r >= 0 && item.c >= 0 && item.v !== undefined && item.v !== null) {
                        this.expandTo(item.r + 1, item.c + 1);
                        this.data[item.r][item.c] = toStandardCell(item.v);
                    }
                });
            }
        }

        expandTo(targetRows, targetCols) {
            const neededR = Math.max(this.rowCount, targetRows);
            const neededC = Math.max(this.colCount, targetCols);

            while (this.data.length < neededR) {
                this.data.push(new Array(neededC).fill(null));
            }
            for (let r = 0; r < this.data.length; r++) {
                while (this.data[r].length < neededC) {
                    this.data[r].push(null);
                }
            }
            this.rowCount = neededR;
            this.colCount = neededC;
        }

        getCell(r, c) {
            if (r < 0 || c < 0 || r >= this.data.length) return null;
            return this.data[r]?.[c] || null;
        }

        ensureCell(r, c) {
            this.expandTo(r + 1, c + 1);
            if (!this.data[r][c] || typeof this.data[r][c] !== 'object') {
                this.data[r][c] = { v: null, m: '' };
            }
            return this.data[r][c];
        }

        getMergeAt(r, c) {
            if (!this.config?.merge) return null;
            for (const key of Object.keys(this.config.merge)) {
                const m = this.config.merge[key];
                if (r >= m.r && r < m.r + m.rs && c >= m.c && c < m.c + m.cs) {
                    return m;
                }
            }
            return null;
        }

        isMergedChild(r, c) {
            const m = this.getMergeAt(r, c);
            if (!m) return false;
            return r !== m.r || c !== m.c;
        }

        forEachCell(callback) {
            if (!Array.isArray(this.data) || typeof callback !== 'function') return;
            for (let r = 0; r < this.data.length; r++) {
                const row = this.data[r];
                if (!Array.isArray(row)) continue;
                for (let c = 0; c < row.length; c++) {
                    const cell = row[c];
                    if (cell !== null && cell !== undefined) {
                        callback(cell, r, c);
                    }
                }
            }
        }

        getDataBounds() {
            let maxR = 0, maxC = 0, hasData = false;
            this.forEachCell((cell, r, c) => {
                const isEmpty = (cell.v === null || cell.v === undefined || cell.v === '') && !cell.f;
                if (!isEmpty) {
                    hasData = true;
                    if (r > maxR) maxR = r;
                    if (c > maxC) maxC = c;
                }
            });
            return { maxR, maxC, hasData };
        }

        _evalCellFormula(cell, cellR = -1, cellC = -1, evalCtx = null) {
            if (!cell || !cell.f) return false;
            const ctx = evalCtx || { visiting: new Set(), done: new Set() };
            const hasCoords = cellR >= 0 && cellC >= 0;
            const selfKey = hasCoords ? `${this.id}:${cellR}:${cellC}` : null;
            if (selfKey && ctx.done.has(selfKey)) return false;
            if (selfKey && ctx.visiting.has(selfKey)) {
                if (cell.v !== '#CYCLE!') {
                    cell.v = '#CYCLE!';
                    cell.m = '#CYCLE!';
                    return true;
                }
                return false;
            }
            if (selfKey) ctx.visiting.add(selfKey);

            const resolveSheetObj = (sName) => (sName && this.instance) ? this.instance.resolveSheet(sName) : this;
            let resolvedLink = null;
            const resolver = (ri, ci, sName) => {
                const target = resolveSheetObj(sName);
                if (!target) return null;
                const dep = target.getCell(ri, ci);
                if (dep && dep.f) {
                    const depKey = `${target.id}:${ri}:${ci}`;
                    if (ctx.visiting.has(depKey)) {
                        return { v: '#CYCLE!', m: '#CYCLE!' };
                    }
                    if (!ctx.done.has(depKey)) {
                        target._evalCellFormula(dep, ri, ci, ctx);
                    }
                }
                return dep;
            };
            resolver.getRowCount = (sName) => resolveSheetObj(sName)?.data?.length || 0;
            resolver.sheetExists = (sName) => !sName || !this.instance || Boolean(this.instance.resolveSheet(sName));
            resolver.onHyperlink = (url) => { resolvedLink = url; };

            let changed = false;
            try {
                const computed = evaluateFormula(cell.f, this.data, resolver);
                if (resolvedLink && cell.link !== resolvedLink) {
                    cell.link = resolvedLink;
                    changed = true;
                }
                if (
                    computed !== undefined &&
                    computed !== null &&
                    computed !== cell.v &&
                    !(Number.isNaN(computed) && Number.isNaN(cell.v))
                ) {
                    cell.v = computed;
                    cell.m = formatCellDisplay(computed, cell.ct);
                    changed = true;
                }
            } finally {
                if (selfKey) {
                    ctx.visiting.delete(selfKey);
                    ctx.done.add(selfKey);
                }
            }
            return changed;
        }

        setCell(r, c, val) {
            if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) {
                const ErrCls = core?.errors?.OperationValidationError || RangeError;
                throw new ErrCls(`Invalid cell coordinates (${r}, ${c}): setCellValue(r, c, val) requires 0-based non-negative integers (or use setRangeValue([['val']], { range: 'A1' })).`);
            }
            this.expandTo(r + 1, c + 1);
            if (val === null || val === undefined) {
                this.data[r][c] = null;
                return null;
            }
            const cell = toStandardCell(val);
            const existing = this.data[r][c];
            let nextCell = cell;

            if (existing && typeof existing === 'object' && cell && typeof cell === 'object') {
                nextCell = Object.assign({}, existing, cell);
                const incomingHasFormula = (typeof val === 'string' && val.startsWith('=')) ||
                    (typeof val === 'object' && val !== null && typeof val.f === 'string' && val.f.trim() !== '');
                const incomingIsPureMeta = typeof val === 'object' && val !== null && val.v === undefined && val.f === undefined;
                if (!incomingHasFormula && !incomingIsPureMeta) {
                    delete nextCell.f;
                }
                const explicitDisplayProvided = typeof val === 'object' && val !== null && val.m !== undefined;
                if (!explicitDisplayProvided && !nextCell.f && nextCell.ct) {
                    nextCell.m = formatCellDisplay(nextCell.v, nextCell.ct);
                }
            }

            this.data[r][c] = nextCell;

            if (nextCell && nextCell.f) {
                this._evalCellFormula(nextCell, r, c);
            }

            return nextCell;
        }

        getRowHeight(r) {
            if (this.hiddenRows && this.hiddenRows.has(r)) {
                return 0;
            }
            if (this.config.rowlen && this.config.rowlen[r] !== undefined) {
                return Number(this.config.rowlen[r]);
            }
            return this.defaultRowHeight;
        }

        setRowHeight(r, h) {
            if (!this.config.rowlen) this.config.rowlen = {};
            this.config.rowlen[r] = Math.max(14, Number(h) || this.defaultRowHeight);
        }

        getColWidth(c) {
            if (this.config.columnlen && this.config.columnlen[c] !== undefined) {
                return Number(this.config.columnlen[c]);
            }
            return this.defaultColWidth;
        }

        setColWidth(c, w) {
            if (!this.config.columnlen) this.config.columnlen = {};
            this.config.columnlen[c] = Math.max(20, Number(w) || this.defaultColWidth);
        }

        recomputeFormulas() {
            if (this.instance && typeof this.instance.recomputeAllFormulas === 'function') {
                this.instance.recomputeAllFormulas();
                return;
            }
            const evalCtx = { visiting: new Set(), done: new Set() };
            for (let r = 0; r < this.data.length; r++) {
                const row = this.data[r];
                if (!Array.isArray(row)) continue;
                for (let c = 0; c < row.length; c++) {
                    const cell = row[c];
                    if (cell && cell.f) {
                        this._evalCellFormula(cell, r, c, evalCtx);
                    }
                }
            }
        }

        toCanonical() {
            const celldata = [];
            let maxUsedR = -1;
            let maxUsedC = -1;
            for (let r = 0; r < this.data.length; r++) {
                const row = this.data[r];
                if (!Array.isArray(row)) continue;
                for (let c = 0; c < row.length; c++) {
                    const v = row[c];
                    if (v !== null && v !== undefined) {
                        celldata.push({ r, c, v: deepClone(v) });
                        if (r > maxUsedR) maxUsedR = r;
                        if (c > maxUsedC) maxUsedC = c;
                    }
                }
            }
            for (const key of Object.keys(this.config?.merge || {})) {
                const m = this.config.merge[key];
                if (m && typeof m.r === 'number' && typeof m.c === 'number') {
                    maxUsedR = Math.max(maxUsedR, m.r + (m.rs || 1) - 1);
                    maxUsedC = Math.max(maxUsedC, m.c + (m.cs || 1) - 1);
                }
            }
            for (const rk of Object.keys(this.config?.rowlen || {})) {
                const n = Number(rk);
                if (Number.isInteger(n) && n > maxUsedR) maxUsedR = n;
            }
            for (const ck of Object.keys(this.config?.columnlen || {})) {
                const n = Number(ck);
                if (Number.isInteger(n) && n > maxUsedC) maxUsedC = n;
            }
            const canonical = {
                id: this.id,
                name: this.name,
                order: this.order,
                status: this.status,
                hide: this.hide,
                row: Math.max(DEFAULT_ROW_COUNT, maxUsedR + 1),
                column: Math.max(DEFAULT_COL_COUNT, maxUsedC + 1),
                celldata,
                config: deepClone(this.config),
                frozen: this.frozen ? deepClone(this.frozen) : null,
                chart: deepClone(this.chart),
                images: deepClone(this.images),
                conditionFormat: deepClone(this.conditionFormat)
            };
            if (this.color) canonical.color = this.color;
            if (this.pivotConfig) canonical.pivotConfig = deepClone(this.pivotConfig);
            if (this.filter_select) canonical.filter_select = deepClone(this.filter_select);
            if (this.hiddenRows && this.hiddenRows.size > 0) canonical.hiddenRows = Array.from(this.hiddenRows);
            if (Array.isArray(this.filterRules) && this.filterRules.length > 0) canonical.filterRules = deepClone(this.filterRules);
            if (this.filterScope) canonical.filterScope = deepClone(this.filterScope);
            if (this.filterMatchMode && this.filterMatchMode !== 'and') canonical.filterMatchMode = this.filterMatchMode;
            return canonical;
        }
    }

    // =========================================================================
    // 4. OdinSheet 国际化字典 (ODIN_I18N)
    // =========================================================================
    const ODIN_I18N_EN = {
        "undo": "Undo (Ctrl+Z)",
        "redo": "Redo (Ctrl+Y)",
        "navScrollHome": "Jump to leftmost (click again for A1)",
        "navScrollLastData": "Jump to last data cell",
        "paintformat": "Format Painter",
        "currency": "Currency ($)",
        "percent": "Percent (%)",
        "decimalDecrease": "Decrease Decimal",
        "decimalIncrease": "Increase Decimal",
        "decimalMenu": "Decimal Places...",
        "dataType": "Format",
        "fontFamily": "Font",
        "fontSize": "Font Size",
        "bold": "Bold (Ctrl+B)",
        "italic": "Italic (Ctrl+I)",
        "strikethrough": "Strikethrough (Alt+Shift+5)",
        "underline": "Underline (Ctrl+U)",
        "textColor": "Text Color",
        "textColorMenu": "Text Color...",
        "cellColor": "Cell Color",
        "cellColorMenu": "Cell Color...",
        "border": "Outer Borders",
        "borderMenu": "Borders...",
        "merge": "Merge Cells",
        "mergeMenu": "Merge Type...",
        "align": "Alignment (Horizontal/Vertical)",
        "alignMenu": "Alignment...",
        "textwrap": "Text Wrap & Rotation",
        "textwrapMenu": "Wrap & Rotation...",
        "search": "Find and Replace (Ctrl+F)",
        "insertImg": "Insert Image",
        "insertLink": "Insert Link (Ctrl+K)",
        "pivotTable": "Pivot Table",
        "autoSum": "AutoSum (Alt+=)",
        "moreFunctions": "More Functions...",
        "screenshot": "Screenshot (Visible Area)",
        "screenshotMenu": "Screenshot Range...",
        "screenshotVisible": "Visible Area",
        "screenshotDefaultBadge": "Default",
        "screenshotUsedBounds": "All Valid Range",
        "screenshotFromOrigin": "From A1 to Last Valid Cell",
        "screenshotCustom": "Custom Range...",
        "screenshotModalTitle": "Custom Screenshot Range",
        "screenshotRangeLabel": "Capture Range (e.g. A1:F20):",
        "screenshotRangePlaceholder": "e.g. A1:F20",
        "screenshotPickBtn": "Box Select",
        "screenshotPickHint": "Drag on the sheet to select screenshot range (ESC to cancel)",
        "screenshotIncludeHeaders": "Include row & column headers (A, B, 1, 2...)",
        "screenshotIncludeGrid": "Include gridlines",
        "screenshotIncludeCharts": "Include Charts",
        "screenshotIncludeTheme": "Theme Background",
        "screenshotBtnExport": "Export PNG",
        "screenshotEmptySheet": "No valid content found to screenshot in the current sheet",
        "screenshotInvalidRange": "Please enter a valid cell range (e.g. A1:F20)",
        "screenshotExported": "Screenshot exported",
        "print": "Print (Ctrl+P)",
        "printPreviewTitle": "Print Preview",
        "printBtnPrint": "Print / Save as PDF",
        "printScopeLabel": "Print Range",
        "printScopeUsed": "All Valid Range",
        "printScopeOrigin": "From A1 to Last Valid",
        "printScopeSelection": "Current Selection",
        "printScopeCustom": "Custom Range",
        "printPaperLabel": "Paper Size",
        "printOrientLabel": "Orientation",
        "printPortrait": "Portrait",
        "printLandscape": "Landscape",
        "printScaleLabel": "Scale & Paginate",
        "printFitWidth": "Fit Width",
        "printFitPage": "Fit 1 Page",
        "printActualSize": "Auto Paginate",
        "printMarginLabel": "Margins",
        "printMarginNarrow": "Narrow",
        "printMarginNormal": "Normal",
        "printMarginWide": "Wide",
        "printPagesLabel": "Pages",
        "printPagesAll": "All Pages",
        "printPagesCustom": "Custom Pages",
        "printPagesPlaceholder": "e.g. 1, 3-5",
        "printPagesInvalid": "Invalid page range",
        "printPageSkipped": "Skipped",
        "printDisplayLabel": "Display Options",
        "printOptGrid": "Show gridlines",
        "printOptHeaders": "Show row & col headers (A, B, 1, 2...)",
        "printOptCharts": "Include charts",
        "printOptTheme": "Theme background",
        "printOptTitle": "Show sheet title",
        "printOptRepeatHeader": "Repeat first row on each page",
        "printTip": "Vector output: text, borders, and charts stay sharp even if \"Background graphics\" is unchecked.",
        "printEmpty": "No printable content in the selected range",
        "freezeRow": "Freeze Top Row",
        "freezeMenu": "Freeze Panes...",
        "autoFilter": "Filter & Sort",
        "chart": "Chart",
        "postil": "Comment",
        "moreBtn": "More",
        "captionFreeze": "Freeze Row",
        "captionSum": "Sum",
        "captionMore": "More",
        "statCount": "Count:",
        "statSum": "Sum:",
        "statAvg": "Average:",
        "statMax": "Max:",
        "statMin": "Min:",
        "decDecrease": "Decrease Decimal",
        "decIncrease": "Increase Decimal",
        "fmtGeneral": "Automatic",
        "fmtText": "Plain Text",
        "fmtNumber": "Number (1000.12)",
        "fmtPercent": "Percent (10.12%)",
        "fmtSci": "Scientific (1.01E+02)",
        "fmtCny": "CNY (¥ 1000.12)",
        "fmtUsd": "USD ($ 1000.12)",
        "fmtDate": "Date (2026-11-05)",
        "fmtTime": "Time (14:30:00)",
        "bOuter": "Outer Borders",
        "bThick": "Thick Outer",
        "bAll": "All Borders",
        "bNone": "No Borders",
        "bTop": "Top Border",
        "bBottom": "Bottom Border",
        "bLeft": "Left Border",
        "bRight": "Right Border",
        "mAll": "Merge All",
        "mH": "Merge Horizontal",
        "mV": "Merge Vertical",
        "mCancel": "Unmerge",
        "aLeft": "Align Left",
        "aCenter": "Align Center",
        "aRight": "Align Right",
        "aTop": "Align Top",
        "aMiddle": "Align Middle",
        "aBottom": "Align Bottom",
        "wClip": "Clip",
        "wOverflow": "Overflow",
        "wWrap": "Wrap Text",
        "rNone": "None",
        "rUp45": "Tilt Up 45°",
        "rDown45": "Tilt Down -45°",
        "rVert": "Vertical Text",
        "rUp90": "Rotate Up 90°",
        "rDown90": "Rotate Down -90°",
        "fRow": "Freeze Top Row",
        "fCol": "Freeze First Column",
        "fBoth": "Freeze Panes",
        "fCancel": "Unfreeze",
        "sortAsc": "Sort Ascending",
        "sortDesc": "Sort Descending",
        "menuAutoFilter": "Auto Filter",
        "menuFilterModal": "Advanced Filter Rules...",
        "menuClearFilter": "Clear Current Filter",
        "filterOn": "ON",
        "filterOff": "OFF",
        "fnSum": "SUM",
        "fnAvg": "AVERAGE",
        "fnCount": "COUNT",
        "fnMax": "MAX",
        "fnMin": "MIN",
        "fnIf": "IF Formula Builder",
        "fnMore": "More Functions ...",
        "copy": "Copy (Ctrl+C)",
        "paste": "Paste (Ctrl+V)",
        "cut": "Cut (Ctrl+X)",
        "insRow": "Insert Row Above",
        "insCol": "Insert Column Left",
        "delRow": "Delete Selected Row(s)",
        "delCol": "Delete Selected Column(s)",
        "clearContent": "Clear Contents (Delete)",
        "shiftLeft": "Shift Cells Left",
        "shiftUp": "Shift Cells Up",
        "transpose": "Transpose Selection",
        "flipH": "Flip Horizontal",
        "flipV": "Flip Vertical",
        "ctxCopy": "Copy",
        "ctxCopyAs": "Copy As",
        "ctxPaste": "Paste",
        "ctxCut": "Cut",
        "ctxInsRow": "Insert Row",
        "ctxInsCol": "Insert Column",
        "ctxDelRow": "Delete Selected Row(s)",
        "ctxDelCol": "Delete Selected Column(s)",
        "ctxDelCells": "Delete Cells",
        "autoFitCol": "Auto-fit Column Width",
        "autoFitRow": "Auto-fit Row Height",
        "ctxClear": "Clear Contents",
        "ctxMatrix": "Matrix Operations",
        "ctxSortRange": "Sort Range",
        "ctxFilterRange": "Filter Range",
        "ctxChart": "Create Chart",
        "ctxImg": "Insert Image",
        "ctxLink": "Insert Link",
        "ctxPostilEdit": "Edit Comment",
        "ctxPostilInsert": "Insert Comment",
        "ctxPostilDel": "Delete Comment",
        "ctxPostilHide": "Hide Comment",
        "ctxPostilShow": "Show Comment",
        "ctxFormat": "Format Cells...",
        "plainTextTsv": "Plain Text (TSV)",
        "htmlTable": "HTML Table",
        "csvFormat": "CSV Format",
        "jsonArray": "JSON Array",
        "tabDelete": "Delete",
        "tabCopy": "Copy",
        "tabRename": "Rename",
        "tabColor": "Sheet Color",
        "tabResetColor": "Reset Color (No Color)",
        "tabHide": "Hide",
        "tabUnhide": "Unhide",
        "tabMoveLeft": "Move Left",
        "tabMoveRight": "Move Right",
        "errDiv0": "Formula Error: Division by zero",
        "errValue": "Formula Error: Wrong operand or parameter type",
        "errRef": "Formula Error: Invalid or missing cell reference",
        "errName": "Formula Error: Unrecognized function name",
        "errNa": "Formula Info: Value not available",
        "errNum": "Formula Error: Number exceeds valid range",
        "errCycle": "Formula Error: Circular cell reference detected",
        "errFormula": "Formula Error: Syntax error in formula",
        "postilTitle": "Note",
        "postilPlaceholder": "Enter comment...",
        "deletePostil": "Delete comment",
        "postilTooltip": "Comment (Shift+F2)",
        "funcLibTitle": "Function Library & Wizard",
        "funcSearchPlaceholder": "🔍 Search function name or description (e.g. VLOOKUP, SUM, IF...)",
        "catAll": "All",
        "catMath": "Math & Stat",
        "catLookup": "Lookup & Ref",
        "catLogic": "Logical",
        "catText": "Text",
        "catDate": "Date & Time",
        "catFin": "Financial",
        "funcSyntaxLabel": "Syntax:",
        "funcDescLabel": "Description:",
        "funcExampleLabel": "Example:",
        "btnCancel": "Cancel",
        "btnConfirm": "OK",
        "btnInsertSelected": "Insert Function",
        "ifWizardTitle": "IF Condition Formula Generator",
        "ifStep1": "Logical Test:",
        "ifStep1Hint": "Expression to evaluate, returns TRUE or FALSE.",
        "ifStep2": "Value if TRUE:",
        "ifStep3": "Value if FALSE:",
        "ifPreview": "Formula Preview:",
        "btnInsertFormula": "Insert Formula",
        "searchReplaceModalTitle": "Find and Replace",
        "tabFind": "Find",
        "tabReplace": "Replace",
        "srFindLabel": "Find:",
        "srReplaceLabel": "Replace with:",
        "srFindPlaceholder": "Type search text or formula...",
        "srReplacePlaceholder": "Type replacement text...",
        "srMatchCase": "Match case",
        "srMatchWhole": "Match whole word",
        "srBtnPrev": "Find Previous",
        "srBtnNext": "Find Next",
        "srBtnReplace": "Replace",
        "srBtnReplaceAll": "Replace All",
        "linkModalTitle": "Insert Link",
        "linkTypeLabel": "Link Type:",
        "linkExternal": "🌐 Web URL",
        "linkInternal": "📑 Sheet Location",
        "linkTextLabel": "Display Text:",
        "linkAddressLabel": "Link URL:",
        "linkTargetSheetLabel": "Target Sheet:",
        "linkTooltipLabel": "ScreenTip:",
        "filterModalTitle": "Smart Data Filter",
        "filterActiveBadge": "Active",
        "filterScopeLabel": "Filter Scope:",
        "filterScopeData": "Data rows (keep headers)",
        "filterScopeAll": "All rows",
        "filterScopeSelection": "Current selection",
        "filterScopeCustom": "Custom range",
        "filterLogicLabel": "Filter Logic:",
        "filterLogicAnd": "Match all conditions (AND)",
        "filterLogicOr": "Match any condition (OR)",
        "filterAddRule": "Add Condition",
        "filterHint": "💡 Configure rules and click Apply to filter rows.",
        "filterBtnClear": "Clear Filter",
        "filterBtnApply": "Apply Filter",
        "btnClose": "Close",
        "addSheetTitle": "Add sheet",
        "allSheetsTitle": "All sheets",
        "fxCancelTitle": "Cancel (Esc)",
        "fxConfirmTitle": "Confirm (Enter)",
        "fxInsertTitle": "Insert Function (fx)",
        "nameBoxTitle": "Name Box: Enter address & press Enter (e.g. B20 or A1:D5)",
        "ifCondPlaceholder": "e.g. A1>=60 or B2=\"VIP\"",
        "ifTruePlaceholder": "e.g. \"Pass\" or 100 or A1*1.1",
        "ifFalsePlaceholder": "e.g. \"Fail\" or 0 or \"\"",
        "ifDefaultTrue": "\"Pass\"",
        "ifDefaultFalse": "\"Fail\"",
        "ifDefaultPreview": "=IF(A1>100, \"Pass\", \"Fail\")",
        "ifMissingCond": "Please enter logical test",
        "linkTextPlaceholder": "Display text",
        "linkTooltipPlaceholder": "ScreenTip (Optional)",
        "linkInvalidUrl": "Please enter a valid http:// or https:// URL.",
        "linkProtocolBlocked": "Only http:// and https:// external URLs are permitted.",
        "linkOpenHint": "Ctrl/Cmd+Click to open",
        "filterRowFrom": "From row",
        "filterRowTo": "to row",
        "filterRowSuffix": "",
        "filterColLabel": "Col {letter}",
        "filterActiveCount": "Active ({count} rule(s))",
        "filterActiveSummary": "⚡ Filter active: Showing {shown} row(s), hiding {hidden} row(s).",
        "filterAppliedSummary": "Filter applied: Showing {shown} row(s), hiding {hidden} row(s).",
        "filterEmptyRules": "No rules configured. All rows displayed.",
        "filterClearedMsg": "Filter cleared, all data rows restored.",
        "filterOpGroupText": "Text",
        "filterOpContains": "Contains",
        "filterOpNotContains": "Does not contain",
        "filterOpEquals": "Equals",
        "filterOpNotEquals": "Does not equal",
        "filterOpStartsWith": "Starts with",
        "filterOpEndsWith": "Ends with",
        "filterOpGroupNum": "Numeric",
        "filterOpGt": "Greater than (>)",
        "filterOpGte": "Greater or equal (≥)",
        "filterOpLt": "Less than (<)",
        "filterOpLte": "Less or equal (≤)",
        "filterOpNumEquals": "Equal to (=)",
        "filterOpGroupEmpty": "Empty",
        "filterOpEmpty": "Is empty",
        "filterOpNotEmpty": "Is not empty",
        "filterValPlaceholder": "Value / Keyword",
        "filterDeleteRule": "Delete rule",
        "srEnterQuery": "Please enter search text",
        "srMatchFound": "Match found ({index} of {count})",
        "srNoMatch": "No match found for: \"{query}\"",
        "srReplacedNext": "Replaced current item and moved to next",
        "srNoReplaceable": "No replaceable match found",
        "srReplaceAllDone": "Replacement completed, {count} cell(s) replaced",
        "srNoMatchReplace": "No match found to replace",
        "snapshotSaved": "Snapshot saved successfully",
        "imagePlaceholder": "[Image]",
        "copiedValue": "Copied: {value}",
        "sheetNeedOneVisible": "Workbook must have at least one visible sheet",
        "sheetNoHidden": "No hidden sheets found",
        "sheetExistsToast": "Sheet \"{name}\" already exists!",
        "sheetNeedOne": "Workbook must have at least one sheet",
        "sheetHiddenTag": "(Hidden)",
        "promptCustomFormat": "Enter cell format (e.g., General, 0.00%, ¥#,##0.00, @):",
        "colorThemeTitle": "Theme Colors",
        "colorStandardTitle": "Standard Colors",
        "colorNoFill": "No Fill",
        "colorDefaultText": "Default Text Color",
        "colorApply": "Apply",
        "screenshotExportFail": "Failed to export screenshot: {message}",
        "screenshotSelectedMeta": "Selected: {range} ({rows} row(s) × {cols} col(s))",
        "printPageLabel": "Page {page} of {total}",
        "printPagesSelected": "{selected} of {total} page(s)",
        "printPagesTotal": "{total} page(s)",
        "formatPainterToast": "Format Painter active: click or select target cells to format (ESC to cancel)",
        "fontMicrosoftYaHei": "Microsoft YaHei",
        "fontSimSun": "SimSun",
        "fontSimHei": "SimHei",
        "fontKaiTi": "KaiTi",
        "fnExHyperlink": "=HYPERLINK(\"#Sheet2!A1\", \"View details\")",
        "fnExIf": "=IF(A1>60, \"Pass\", \"Fail\")",
        "fnArgsIf": "A1>60, \"Pass\", \"Fail\"",
        "fnExSwitch": "=SWITCH(A1, \"Q1\", \"Quarter 1\", \"Q2\", \"Quarter 2\", \"Other\")"
    };

    const FN_DESC_EN = {
        "SUM": "Calculates the sum of all numbers in a range of cells",
        "AVERAGE": "Calculates the average (arithmetic mean) of arguments",
        "COUNT": "Counts the number of cells that contain numbers",
        "COUNTA": "Counts the number of non-empty cells in a range",
        "MAX": "Returns the largest value in a set of values",
        "MIN": "Returns the smallest value in a set of values",
        "MEDIAN": "Returns the median of the given numbers",
        "SUMIF": "Adds the cells specified by a given condition or criteria",
        "COUNTIF": "Counts the number of cells within a range that meet the given criteria",
        "AVERAGEIF": "Returns the average of all cells in a range that meet a given criteria",
        "SUMIFS": "Adds cells that meet multiple criteria",
        "COUNTIFS": "Counts cells that meet multiple criteria",
        "AVERAGEIFS": "Returns the average of cells that meet multiple criteria",
        "SUMPRODUCT": "Returns the sum of the products of corresponding array elements",
        "RANK": "Returns the rank of a number in a list of numbers",
        "LARGE": "Returns the k-th largest value in a data set",
        "SMALL": "Returns the k-th smallest value in a data set",
        "STDEV.S": "Estimates sample standard deviation (alias: STDEV)",
        "STDEV.P": "Calculates population standard deviation (alias: STDEVP)",
        "ABS": "Returns the absolute value of a number",
        "ROUND": "Rounds a number to a specified number of digits",
        "ROUNDUP": "Rounds a number up, away from zero",
        "ROUNDDOWN": "Rounds a number down, toward zero",
        "CEILING": "Rounds a number up to nearest multiple of significance",
        "FLOOR": "Rounds a number down to nearest multiple of significance",
        "MOD": "Returns the remainder after division",
        "INT": "Rounds a number down to the nearest integer",
        "POWER": "Returns the result of a number raised to a power",
        "SQRT": "Returns a positive square root",
        "N": "Converts a value to a number (numbers unchanged, TRUE=1, others=0)",
        "XLOOKUP": "Searches a range and returns the matching item from a return range",
        "VLOOKUP": "Looks up a value in leftmost column and returns another column",
        "HLOOKUP": "Looks up a value in the top row and returns another row",
        "INDEX": "Returns a value or reference of the cell at a given position",
        "MATCH": "Returns the relative position of an item in an array",
        "HYPERLINK": "Creates a shortcut link to a web URL or an internal cell reference",
        "IF": "Returns one value if TRUE and another if FALSE",
        "IFS": "Checks multiple conditions and returns the value for the first TRUE condition",
        "SWITCH": "Matches an expression against values and returns the first matching result or default",
        "AND": "Returns TRUE if all arguments are TRUE",
        "OR": "Returns TRUE if any argument is TRUE",
        "NOT": "Reverses the logic of its argument",
        "IFERROR": "Returns a value you specify if formula evaluates to an error",
        "IFNA": "Returns a fallback value only if the formula evaluates to #N/A",
        "ISNUMBER": "Checks whether a value is a number",
        "ISTEXT": "Checks whether a value is text",
        "ISBLANK": "Checks whether a cell is empty",
        "ISERROR": "Checks whether a value is any formula error",
        "ISNA": "Checks whether a value is the #N/A error",
        "CONCATENATE": "Joins several text items into one text item",
        "TEXTJOIN": "Joins text or ranges with a delimiter, optionally ignoring empty cells",
        "TEXT": "Formats a number or date into text using a format mask",
        "LEFT": "Returns characters from start of a text string",
        "RIGHT": "Returns characters from end of a text string",
        "MID": "Returns characters from middle of a text string",
        "LEN": "Returns number of characters in a text string",
        "TRIM": "Removes spaces from text except single spaces between words",
        "UPPER": "Converts text to uppercase",
        "LOWER": "Converts text to lowercase",
        "PROPER": "Capitalizes the first letter in each word of a text value",
        "SUBSTITUTE": "Substitutes new text for old text in a text string",
        "REPLACE": "Replaces part of a text string by character position and length",
        "FIND": "Finds one text value within another (case-sensitive)",
        "SEARCH": "Finds one text value within another (not case-sensitive)",
        "VALUE": "Converts a text string that represents a number to a numeric value",
        "TODAY": "Returns current system date (YYYY-MM-DD)",
        "NOW": "Returns current system date and time",
        "DATE": "Returns the date value of a particular date",
        "YEAR": "Returns the year of a date",
        "MONTH": "Returns month of a date (1 to 12)",
        "DAY": "Returns day of the month (1 to 31)",
        "EDATE": "Returns the date that is the indicated number of months before or after start_date",
        "EOMONTH": "Returns the last day of the month before or after a specified number of months",
        "DATEDIF": "Calculates the number of days (D), months (M), or years (Y) between two dates",
        "WEEKDAY": "Returns the day of the week as a number (use return_type=2 for Mon=1..Sun=7)",
        "NETWORKDAYS": "Returns the number of whole working days between two dates, excluding optional holidays",
        "PMT": "Calculates the payment for a loan based on constant payments and interest rate",
        "NPV": "Calculates the net present value of an investment using a discount rate and cash flows",
        "IRR": "Returns the internal rate of return for a series of cash flows"
    };

    global.OSA.i18n?.register('en', { sheet: ODIN_I18N_EN, fnDesc: FN_DESC_EN });

    // =========================================================================
    // 5. OdinSheet 核心实例与渲染引擎 (OdinSheetInstance)
    // =========================================================================
    
    class OdinSheetInstance {
        constructor(options = {}) {
            activeInstance = this;
            this.container = typeof options.container === 'string'
                ? document.getElementById(options.container)
                : options.container;

            if (!this.container) {
                this.container = document.getElementById('odinsheet') ||
                    document.getElementById('odinsheet-container');
            }

            if (!this.container) {
                throw new Error("[OdinSheet] Target spreadsheet container not found.");
            }

            this.title = options.title || 'Spreadsheet';
            this.lang = options.lang || null;
            this.hook = options.hook || {};

            this.sheets = new Map();
            this.sheetOrder = [];
            this.activeSheetId = null;

            this.scrollLeft = 0;
            this.scrollTop = 0;

            this.selection = {
                r0: 0, c0: 0, r1: 0, c1: 0,
                activeR: 0, activeC: 0,
                isSelecting: false
            };
            this.selections = [this.selection];
            this._isComposing = false;

            this.resizing = null;
            this.hoverResize = null;
            this.lastTextColor = '#000000';
            this.lastBgColor = '#e1f0fe';
            this._userCustomCellColor = false;

            this.formatPainter = {
                active: false,
                format: null
            };

            this.isEditing = false;
            this.zoomRatio = 1.0;
            this.rafId = 0;

            this._initDOM();
            this.updateToolbarI18n();
            this.updateModalsI18n();
            this._bindEvents();

            if (options.data && Array.isArray(options.data) && options.data.length > 0) {
                this.loadData(options.data, this.title);
            } else {
                this.loadData([{ name: 'Sheet1', order: 0, status: 1 }]);
            }
        }

        isZh() {
            const active = this.lang || core.getCurrentLanguage?.() || 'en';
            return String(active).toLowerCase().startsWith('zh');
        }

        t(key, params) {
            if (global.OSA?.i18n?.tSheet) {
                return global.OSA.i18n.tSheet(key, params, this.lang || undefined);
            }
            return ODIN_I18N_EN[key] !== undefined ? ODIN_I18N_EN[key] : key;
        }

        tFnDesc(name) {
            if (global.OSA?.i18n?.tFnDesc) {
                return global.OSA.i18n.tFnDesc(name, this.lang || undefined);
            }
            return FN_DESC_EN[name] !== undefined ? FN_DESC_EN[name] : '';
        }

        setLanguage(lang) {
            this.lang = core.normalizeAppLanguage ? core.normalizeAppLanguage(lang) : (lang || 'en');
            this.updateToolbarI18n();
            this.updateToolbarState();
            this.updateModalsI18n();
            this.render();
        }

        getAllSelectedRanges() {
            if (Array.isArray(this.selections) && this.selections.length > 0) {
                return this.selections;
            }
            return [this.selection];
        }

        selectAll() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.selection = {
                r0: 0, r1: sheet.rowCount - 1,
                c0: 0, c1: sheet.colCount - 1,
                activeR: 0, activeC: 0,
                isSelecting: false
            };
            this.selectionAnchor = { r: this.selection.activeR, c: this.selection.activeC };
            this.selections = [this.selection];
            this.scrollCellIntoView(this.selection.activeR, this.selection.activeC);
            this.render();
            this._onSelectionChange();
        }

        _applyScrollPosition(nextLeft, nextTop) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const targetL = Math.max(0, Math.round(Number(nextLeft) || 0));
            const targetT = Math.max(0, Math.round(Number(nextTop) || 0));
            const headerW = this.getHeaderColWidth();
            const headerH = this.getHeaderRowHeight();
            const stageW = this.stage?.clientWidth || this.canvas?.clientWidth || 600;
            const stageH = this.stage?.clientHeight || this.canvas?.clientHeight || 400;

            let fullW = 0;
            for (let c = 0; c < sheet.colCount; c++) fullW += this.getColWidth(c, sheet);
            let fullH = 0;
            for (let r = 0; r < sheet.rowCount; r++) fullH += this.getRowHeight(r, sheet);

            if (this.scrollXInner) this.scrollXInner.style.width = `${Math.max(fullW + headerW, targetL + stageW)}px`;
            if (this.scrollYInner) this.scrollYInner.style.height = `${Math.max(fullH + headerH, targetT + stageH)}px`;

            this.scrollLeft = targetL;
            this.scrollTop = targetT;
            if (this.scrollX) this.scrollX.scrollLeft = targetL;
            if (this.scrollY) this.scrollY.scrollTop = targetT;
            this.render();
        }

        scrollToLeftEdgeOrOrigin() {
            if (this.scrollLeft > 1) {
                this._applyScrollPosition(0, this.scrollTop);
            } else if (this.scrollTop > 1) {
                this._applyScrollPosition(0, 0);
            }
        }

        scrollToLastDataCell() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const bounds = typeof sheet.getDataBounds === 'function' ? sheet.getDataBounds() : null;
            if (!bounds || !bounds.hasData) {
                this._applyScrollPosition(0, 0);
                return;
            }
            const maxR = Math.max(0, bounds.maxR);
            const maxC = Math.max(0, bounds.maxC);
            if (maxR + 15 >= sheet.rowCount || maxC + 8 >= sheet.colCount) {
                sheet.expandTo(Math.max(sheet.rowCount, maxR + 25), Math.max(sheet.colCount, maxC + 10));
            }
            const headerW = this.getHeaderColWidth();
            const headerH = this.getHeaderRowHeight();
            const stageW = this.stage?.clientWidth || this.canvas?.clientWidth || 600;
            const stageH = this.stage?.clientHeight || this.canvas?.clientHeight || 400;
            const viewW = Math.max(1, stageW - headerW);
            const viewH = Math.max(1, stageH - headerH);

            const cellRight = this.getColLeft(maxC, sheet) + this.getColWidth(maxC, sheet);
            const cellBottom = this.getRowTop(maxR, sheet) + this.getRowHeight(maxR, sheet);

            const nextLeft = Math.max(0, Math.round(cellRight - viewW * (2 / 3)));
            const nextTop = Math.max(0, Math.round(cellBottom - viewH * (2 / 3)));
            this._applyScrollPosition(nextLeft, nextTop);
        }

        deleteSelection() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            const ranges = this.getAllSelectedRanges();
            for (const sel of ranges) {
                const minR = Math.min(sel.r0, sel.r1);
                const maxR = Math.max(sel.r0, sel.r1);
                const minC = Math.min(sel.c0, sel.c1);
                const maxC = Math.max(sel.c0, sel.c1);
                for (let r = minR; r <= maxR; r++) {
                    for (let c = minC; c <= maxC; c++) {
                        sheet.setCell(r, c, null);
                    }
                }
            }
            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }

        updateToolbarState() {
            this._onSelectionChange();
        }

        _moveSelectionAfterEdit(deltaR, deltaC) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const nextR = Math.max(0, Math.min(sheet.rowCount - 1, this.selection.activeR + deltaR));
            const nextC = Math.max(0, Math.min(sheet.colCount - 1, this.selection.activeC + deltaC));
            const m = this.getMergeAt(sheet, nextR, nextC);
            if (m) {
                this.selection.activeR = m.r;
                this.selection.activeC = m.c;
                this.selection.r0 = m.r;
                this.selection.r1 = m.r + m.rs - 1;
                this.selection.c0 = m.c;
                this.selection.c1 = m.c + m.cs - 1;
            } else {
                this.selection.activeR = nextR;
                this.selection.activeC = nextC;
                this.selection.r0 = nextR;
                this.selection.r1 = nextR;
                this.selection.c0 = nextC;
                this.selection.c1 = nextC;
            }
            this.selectionAnchor = { r: this.selection.activeR, c: this.selection.activeC };
            this.selections = [this.selection];
            this.scrollCellIntoView(this.selection.activeR, this.selection.activeC);
            this.render();
            this._onSelectionChange();
        }

        updateToolbarI18n() {
            if (!this.container) return;
            const setTip = (id, text) => {
                const el = this.container.querySelector(id);
                if (el) el.setAttribute('data-tips', text);
            };
            const setCaption = (id, text) => {
                const el = this.container.querySelector(id);
                if (el) el.textContent = text;
            };

            setTip('#odinsheet-icon-paintformat', this.t('paintformat'));
            setTip('#odinsheet-icon-search-replace', this.t('search'));
            setTip('#odinsheet-icon-fmt-decimal-decrease', this.t('decimalDecrease'));
            setTip('#odinsheet-icon-fmt-decimal-menu', this.t('decimalMenu'));
            setTip('#odinsheet-icon-fmt-other', this.t('dataType'));
            setTip('#odinsheet-icon-font-family', this.t('fontFamily'));
            setTip('#odinsheet-icon-font-size', this.t('fontSize'));
            setTip('#odinsheet-icon-bold', this.t('bold'));
            setTip('#odinsheet-icon-italic', this.t('italic'));
            setTip('#odinsheet-icon-strikethrough', this.t('strikethrough'));
            setTip('#odinsheet-icon-underline', this.t('underline'));
            setTip('#odinsheet-icon-text-color', this.t('textColor'));
            setTip('#odinsheet-icon-text-color-menu', this.t('textColorMenu'));
            setTip('#odinsheet-icon-cell-color', this.t('cellColor'));
            setTip('#odinsheet-icon-cell-color-menu', this.t('cellColorMenu'));
            setTip('#odinsheet-icon-border-all', this.t('border'));
            setTip('#odinsheet-icon-border-menu', this.t('borderMenu'));
            setTip('#odinsheet-icon-merge-button', this.t('merge'));
            setTip('#odinsheet-icon-merge-menu', this.t('mergeMenu'));
            setTip('#odinsheet-icon-align', this.t('align'));
            setTip('#odinsheet-icon-align-menu', this.t('alignMenu'));
            setTip('#odinsheet-icon-textwrap', this.t('textwrap'));
            setTip('#odinsheet-icon-textwrap-menu', this.t('textwrapMenu'));
            setTip('#odinsheet-insertImg-btn-title', this.t('insertImg'));
            setTip('#odinsheet-insertLink-btn-title', this.t('insertLink'));
            setTip('#odinsheet-pivot-btn-title', this.t('pivotTable'));
            setTip('#odinsheet-icon-function', this.t('autoSum'));
            setTip('#odinsheet-icon-function-menu', this.t('moreFunctions'));
            setTip('#odinsheet-chart-btn-screenshot', this.t('screenshot'));
            setTip('#odinsheet-icon-screenshot-menu', this.t('screenshotMenu'));
            setTip('#odinsheet-icon-print', this.t('print'));
            setTip('#odinsheet-icon-freezen-menu', this.t('freezeMenu'));
            setTip('#odinsheet-icon-autofilter', this.t('autoFilter'));
            setTip('#odinsheet-chart-btn-title', this.t('chart'));
            setTip('#odinsheet-icon-postil', this.t('postilTooltip') || this.t('postil'));
            const addSheetEl = this.container.querySelector('#odinsheet-sheets-add');
            if (addSheetEl) addSheetEl.setAttribute('title', this.t('addSheetTitle'));
            const allSheetsEl = this.container.querySelector('#odinsheet-sheets-m');
            if (allSheetsEl) allSheetsEl.setAttribute('title', this.t('allSheetsTitle'));
            setTip('#odinsheet-icon-morebtn', this.t('moreBtn'));

            setCaption('#odinsheet-icon-function .odinsheet-toolbar-menu-button-caption', this.t('captionSum'));
            setCaption('#odinsheet-icon-morebtn .odinsheet-toolbar-menu-button-caption', this.t('captionMore'));

            const cancelEl = this.container.querySelector('#odinsheet-wa-functionbox-cancel');
            if (cancelEl) cancelEl.setAttribute('title', this.t('fxCancelTitle'));
            const confirmEl = this.container.querySelector('#odinsheet-wa-functionbox-confirm');
            if (confirmEl) confirmEl.setAttribute('title', this.t('fxConfirmTitle'));
            const fxEl = this.container.querySelector('#odinsheet-wa-functionbox-fx');
            if (fxEl) fxEl.setAttribute('title', this.t('fxInsertTitle'));
            const helpCell = this.container.querySelector('#odinsheet-helpbox-cell');
            if (helpCell) helpCell.setAttribute('title', this.t('nameBoxTitle'));
            const navHomeEl = this.container.querySelector('#odinsheet-nav-home');
            if (navHomeEl) {
                const homeTip = this.t('navScrollHome');
                navHomeEl.setAttribute('data-tooltip', homeTip);
                navHomeEl.setAttribute('aria-label', homeTip);
            }
            const navLastEl = this.container.querySelector('#odinsheet-nav-last');
            if (navLastEl) {
                const lastTip = this.t('navScrollLastData');
                navLastEl.setAttribute('data-tooltip', lastTip);
                navLastEl.setAttribute('aria-label', lastTip);
            }

            this._updateFreezeButtonState();
            this._layoutToolbarOverflow();
        }

        updateModalsI18n() {
            if (!this.container) return;

            const funcModal = this.container.querySelector('#odinsheet-functions-modal');
            if (funcModal) {
                const headerTitle = funcModal.querySelector('#func-modal-header > span:first-child');
                if (headerTitle) headerTitle.textContent = `ƒx ${this.t('funcLibTitle')}`;
                const searchInput = funcModal.querySelector('#func-search-input');
                if (searchInput) searchInput.placeholder = this.t('funcSearchPlaceholder');
                const catBtns = funcModal.querySelectorAll('#func-category-tabs .odinsheet-fn-cat-btn');
                catBtns.forEach(btn => {
                    const cat = (btn.dataset.cat || '').toLowerCase();
                    if (cat === 'all') btn.textContent = this.t('catAll');
                    else if (cat === 'math') btn.textContent = this.t('catMath');
                    else if (cat === 'lookup') btn.textContent = this.t('catLookup');
                    else if (cat === 'logic') btn.textContent = this.t('catLogic');
                    else if (cat === 'text') btn.textContent = this.t('catText');
                    else if (cat === 'date') btn.textContent = this.t('catDate');
                    else if (cat === 'fin') btn.textContent = this.t('catFin');
                });
                const btnCancel = funcModal.querySelector('#func-btn-cancel');
                if (btnCancel) btnCancel.textContent = this.t('btnCancel');
                const btnInsert = funcModal.querySelector('#func-btn-apply');
                if (btnInsert) btnInsert.textContent = this.t('btnInsertSelected');
                if (funcModal.style.display && funcModal.style.display !== 'none' && typeof funcModal._refreshI18n === 'function') {
                    funcModal._refreshI18n();
                }
            }

            const ifModal = this.container.querySelector('#odinsheet-if-wizard-modal');
            if (ifModal) {
                const headerTitle = ifModal.querySelector('#if-modal-header > span:first-child');
                if (headerTitle) headerTitle.textContent = `📐 ${this.t('ifWizardTitle')}`;
                const l1 = ifModal.querySelector('#if-step1-label');
                const l2 = ifModal.querySelector('#if-step2-label');
                const l3 = ifModal.querySelector('#if-step3-label');
                if (l1) l1.textContent = `1. ${this.t('ifStep1')}`;
                if (l2) l2.textContent = `2. ${this.t('ifStep2')}`;
                if (l3) l3.textContent = `3. ${this.t('ifStep3')}`;
                const hint = ifModal.querySelector('#if-step1-hint');
                if (hint) hint.textContent = this.t('ifStep1Hint');
                const inputCond = ifModal.querySelector('#if-input-cond');
                if (inputCond) inputCond.placeholder = this.t('ifCondPlaceholder');
                const inputTrue = ifModal.querySelector('#if-input-true');
                if (inputTrue) inputTrue.placeholder = this.t('ifTruePlaceholder');
                const inputFalse = ifModal.querySelector('#if-input-false');
                if (inputFalse) inputFalse.placeholder = this.t('ifFalsePlaceholder');
                const previewTitle = ifModal.querySelector('#if-formula-preview-box > div:first-child');
                if (previewTitle) previewTitle.textContent = this.t('ifPreview');
                const previewEl = ifModal.querySelector('#if-formula-preview');
                if (previewEl && (!inputCond?.value && !inputTrue?.value && !inputFalse?.value)) {
                    previewEl.textContent = this.t('ifDefaultPreview');
                }
                const btnCancel = ifModal.querySelector('#if-btn-cancel');
                if (btnCancel) btnCancel.textContent = this.t('btnCancel');
                const btnApply = ifModal.querySelector('#if-btn-apply');
                if (btnApply) btnApply.textContent = this.t('btnInsertFormula');
            }

            const srModal = this.container.querySelector('#odinsheet-search-replace-modal');
            if (srModal) {
                const headerTitle = srModal.querySelector('#sr-modal-header > div > span');
                if (headerTitle) headerTitle.textContent = `🔍 ${this.t('searchReplaceModalTitle')}`;
                const tabFind = srModal.querySelector('#sr-tab-find');
                if (tabFind) tabFind.textContent = this.t('tabFind');
                const tabReplace = srModal.querySelector('#sr-tab-replace');
                if (tabReplace) tabReplace.textContent = this.t('tabReplace');
                const findLabel = srModal.querySelector('#sr-find-label');
                if (findLabel) findLabel.textContent = this.t('srFindLabel');
                const inputFind = srModal.querySelector('#sr-find-input');
                if (inputFind) inputFind.placeholder = this.t('srFindPlaceholder');
                const replaceLabel = srModal.querySelector('#sr-replace-row > label');
                if (replaceLabel) replaceLabel.textContent = this.t('srReplaceLabel');
                const inputReplace = srModal.querySelector('#sr-replace-input');
                if (inputReplace) inputReplace.placeholder = this.t('srReplacePlaceholder');
                const caseText = srModal.querySelector('#sr-case-text');
                if (caseText) caseText.textContent = this.t('srMatchCase');
                const wholeText = srModal.querySelector('#sr-whole-text');
                if (wholeText) wholeText.textContent = this.t('srMatchWhole');
                const btnPrev = srModal.querySelector('#sr-btn-prev');
                if (btnPrev) btnPrev.textContent = this.t('srBtnPrev');
                const btnNext = srModal.querySelector('#sr-btn-next');
                if (btnNext) btnNext.textContent = this.t('srBtnNext');
                const btnReplace = srModal.querySelector('#sr-btn-replace');
                if (btnReplace) btnReplace.textContent = this.t('srBtnReplace');
                const btnReplaceAll = srModal.querySelector('#sr-btn-replace-all');
                if (btnReplaceAll) btnReplaceAll.textContent = this.t('srBtnReplaceAll');
            }

            const linkModal = this.container.querySelector('#odinsheet-insertLink-dialog');
            if (linkModal) {
                const headerTitle = linkModal.querySelector('#link-modal-header > span:first-child');
                if (headerTitle) headerTitle.textContent = `🔗 ${this.t('linkModalTitle')}`;
                const typeLabel = linkModal.querySelector('#link-type-label');
                if (typeLabel) typeLabel.textContent = this.t('linkTypeLabel');
                const pillExt = linkModal.querySelector('#link-type-pills button[data-type="external"]');
                if (pillExt) pillExt.textContent = this.t('linkExternal');
                const pillInt = linkModal.querySelector('#link-type-pills button[data-type="internal"]');
                if (pillInt) pillInt.textContent = this.t('linkInternal');
                const textLabel = linkModal.querySelector('#link-text-label');
                if (textLabel) textLabel.textContent = this.t('linkTextLabel');
                const textInput = linkModal.querySelector('#link-text-input');
                if (textInput) textInput.placeholder = this.t('linkTextPlaceholder');
                const addrLabel = linkModal.querySelector('#link-external-row > label');
                if (addrLabel) addrLabel.textContent = this.t('linkAddressLabel');
                const intSheetLabel = linkModal.querySelector('#link-internal-row > label');
                if (intSheetLabel) intSheetLabel.textContent = this.t('linkTargetSheetLabel');
                const tipLabel = linkModal.querySelector('#link-tooltip-label');
                if (tipLabel) tipLabel.textContent = this.t('linkTooltipLabel');
                const tipInput = linkModal.querySelector('#link-tooltip-input');
                if (tipInput) tipInput.placeholder = this.t('linkTooltipPlaceholder');
                const btnCancel = linkModal.querySelector('#link-cancel-btn');
                if (btnCancel) btnCancel.textContent = this.t('btnCancel');
                const btnConfirm = linkModal.querySelector('#link-confirm-btn');
                if (btnConfirm) btnConfirm.textContent = this.t('btnConfirm');
            }

            const filterModal = this.container.querySelector('#odinsheet-filter-modal');
            if (filterModal) {
                const headerTitle = filterModal.querySelector('#filter-modal-header span');
                if (headerTitle) headerTitle.textContent = `⚡ ${this.t('filterModalTitle')}`;
                const badgeEl = filterModal.querySelector('#filter-status-badge');
                if (badgeEl) badgeEl.textContent = this.t('filterActiveBadge');
                const scopeLabel = filterModal.querySelector('#filter-scope-label');
                if (scopeLabel) scopeLabel.textContent = this.t('filterScopeLabel');
                const pillData = filterModal.querySelector('#filter-scope-pills button[data-scope="data"]');
                if (pillData) pillData.textContent = this.t('filterScopeData');
                const pillAll = filterModal.querySelector('#filter-scope-pills button[data-scope="all"]');
                if (pillAll) pillAll.textContent = this.t('filterScopeAll');
                const pillSel = filterModal.querySelector('#filter-scope-pills button[data-scope="selection"]');
                if (pillSel) pillSel.textContent = this.t('filterScopeSelection');
                const pillCustom = filterModal.querySelector('#filter-scope-pills button[data-scope="custom"]');
                if (pillCustom) pillCustom.textContent = this.t('filterScopeCustom');
                const customWrap = filterModal.querySelector('#filter-scope-custom-wrap');
                if (customWrap) {
                    const spans = customWrap.querySelectorAll('span');
                    if (spans.length >= 3) {
                        spans[0].textContent = this.t('filterRowFrom');
                        spans[1].textContent = this.t('filterRowTo');
                        spans[2].textContent = this.t('filterRowSuffix');
                    }
                }
                const logicLabel = filterModal.querySelector('#filter-logic-label');
                if (logicLabel) logicLabel.textContent = this.t('filterLogicLabel');
                const pillAnd = filterModal.querySelector('#filter-logic-pills button[data-logic="and"]');
                if (pillAnd) pillAnd.textContent = this.t('filterLogicAnd');
                const pillOr = filterModal.querySelector('#filter-logic-pills button[data-logic="or"]');
                if (pillOr) pillOr.textContent = this.t('filterLogicOr');
                const addRuleBtn = filterModal.querySelector('#filter-add-rule-btn span');
                if (addRuleBtn) addRuleBtn.textContent = `+ ${this.t('filterAddRule')}`;
                const hintMsg = filterModal.querySelector('#filter-result-msg span');
                if (hintMsg) hintMsg.textContent = this.t('filterHint');
                const btnClear = filterModal.querySelector('#filter-btn-clear');
                if (btnClear) btnClear.textContent = this.t('filterBtnClear');
                const btnCancel = filterModal.querySelector('#filter-btn-cancel');
                if (btnCancel) btnCancel.textContent = this.t('btnClose');
                const btnApply = filterModal.querySelector('#filter-btn-apply');
                if (btnApply) btnApply.textContent = this.t('filterBtnApply');
                if (filterModal.style.display && filterModal.style.display !== 'none') {
                    const rulesContainer = filterModal.querySelector('#filter-rules-container');
                    const sheet = this.getActiveSheet();
                    if (rulesContainer && sheet) {
                        const existingRows = Array.from(rulesContainer.querySelectorAll('.filter-rule-row')).map(rowEl => ({
                            col: parseInt(rowEl.querySelector('.filter-rule-col')?.value || '0', 10) || 0,
                            op: rowEl.querySelector('.filter-rule-op')?.value || 'contains',
                            val: rowEl.querySelector('.filter-rule-val')?.value || ''
                        }));
                        if (existingRows.length > 0) {
                            const headerR = typeof core.detectHeaderRowIndex === 'function' ? core.detectHeaderRowIndex(sheet) : 0;
                            const colOptions = [];
                            for (let c = 0; c < sheet.colCount; c++) {
                                const cl = sheet.getCell(headerR, c);
                                const headerText = cl ? (cl.m != null ? String(cl.m) : (cl.v != null ? String(cl.v) : '')).trim() : '';
                                const letter = colIdxToLetter(c);
                                colOptions.push({ col: c, label: `${this.t('filterColLabel', { letter })}${headerText ? ' (' + headerText + ')' : ''}` });
                            }
                            rulesContainer.innerHTML = '';
                            existingRows.forEach(rule => this._renderFilterRuleRow(rule, colOptions, rulesContainer));
                        }
                    }
                }
            }

            const ssModal = this.container.querySelector('#odinsheet-screenshot-modal');
            if (ssModal) {
                const titleEl = ssModal.querySelector('#screenshot-modal-title');
                if (titleEl) titleEl.textContent = this.t('screenshotModalTitle');
                const rangeLabel = ssModal.querySelector('#screenshot-range-label');
                if (rangeLabel) rangeLabel.textContent = this.t('screenshotRangeLabel');
                const rangeInput = ssModal.querySelector('#screenshot-range-input');
                if (rangeInput) rangeInput.placeholder = this.t('screenshotRangePlaceholder');
                const pickBtnText = ssModal.querySelector('#screenshot-pick-range-text');
                if (pickBtnText) pickBtnText.textContent = this.t('screenshotPickBtn');
                const headersLabel = ssModal.querySelector('#screenshot-opt-headers-label');
                if (headersLabel) headersLabel.textContent = this.t('screenshotIncludeHeaders');
                const gridLabel = ssModal.querySelector('#screenshot-opt-grid-label');
                if (gridLabel) gridLabel.textContent = this.t('screenshotIncludeGrid');
                const chartsLabel = ssModal.querySelector('#screenshot-opt-charts-label');
                if (chartsLabel) chartsLabel.textContent = this.t('screenshotIncludeCharts');
                const themeLabel = ssModal.querySelector('#screenshot-opt-theme-label');
                if (themeLabel) themeLabel.textContent = this.t('screenshotIncludeTheme');
                const btnCancel = ssModal.querySelector('#screenshot-btn-cancel');
                if (btnCancel) btnCancel.textContent = this.t('btnCancel');
                const btnExport = ssModal.querySelector('#screenshot-btn-export');
                if (btnExport) btnExport.textContent = this.t('screenshotBtnExport');
            }
            const ssBanner = this.container.querySelector('#odinsheet-screenshot-pick-banner');
            if (ssBanner) {
                const hintEl = ssBanner.querySelector('#screenshot-pick-banner-text');
                if (hintEl) hintEl.textContent = this.t('screenshotPickHint');
                const cancelEl = ssBanner.querySelector('#screenshot-pick-cancel-btn');
                if (cancelEl) cancelEl.textContent = this.t('btnCancel');
            }

            const printOverlay = this.container.querySelector('#odinsheet-print-preview-overlay');
            if (printOverlay) {
                const setTxt = (sel, val) => { const el = printOverlay.querySelector(sel); if (el) el.textContent = val; };
                setTxt('#print-preview-title-text', this.t('printPreviewTitle'));
                setTxt('#print-preview-cancel-btn', this.t('btnCancel'));
                setTxt('#print-preview-exec-btn', this.t('printBtnPrint'));
                setTxt('#print-scope-title', this.t('printScopeLabel'));
                setTxt('#print-scope-opt-used', this.t('printScopeUsed'));
                setTxt('#print-scope-opt-origin', this.t('printScopeOrigin'));
                setTxt('#print-scope-opt-selection', this.t('printScopeSelection'));
                setTxt('#print-scope-opt-custom', this.t('printScopeCustom'));
                const customInput = printOverlay.querySelector('#print-custom-range-input');
                if (customInput) customInput.placeholder = this.t('screenshotRangePlaceholder');
                setTxt('#print-paper-title', this.t('printPaperLabel'));
                setTxt('#print-orient-title', this.t('printOrientLabel'));
                setTxt('#print-orient-portrait', this.t('printPortrait'));
                setTxt('#print-orient-landscape', this.t('printLandscape'));
                setTxt('#print-scale-title', this.t('printScaleLabel'));
                setTxt('#print-scale-actual', this.t('printActualSize'));
                setTxt('#print-scale-fit', this.t('printFitWidth'));
                setTxt('#print-scale-fit-page', this.t('printFitPage'));
                setTxt('#print-margin-title', this.t('printMarginLabel'));
                setTxt('#print-margin-narrow', this.t('printMarginNarrow'));
                setTxt('#print-margin-normal', this.t('printMarginNormal'));
                setTxt('#print-margin-wide', this.t('printMarginWide'));
                setTxt('#print-pages-title', this.t('printPagesLabel'));
                setTxt('#print-pages-all', this.t('printPagesAll'));
                setTxt('#print-pages-custom', this.t('printPagesCustom'));
                const pagesInput = printOverlay.querySelector('#print-pages-input');
                if (pagesInput) pagesInput.placeholder = this.t('printPagesPlaceholder');
                setTxt('#print-pages-error', this.t('printPagesInvalid'));
                setTxt('#print-display-title', this.t('printDisplayLabel'));
                setTxt('#print-opt-grid-label', this.t('printOptGrid'));
                setTxt('#print-opt-headers-label', this.t('printOptHeaders'));
                setTxt('#print-opt-charts-label', this.t('printOptCharts'));
                setTxt('#print-opt-theme-label', this.t('printOptTheme'));
                setTxt('#print-opt-title-label', this.t('printOptTitle'));
                setTxt('#print-opt-repeat-label', this.t('printOptRepeatHeader'));
                setTxt('#print-preview-tip', this.t('printTip'));
            }

            this.container.querySelectorAll('.odinsheet-modal-wizard-close').forEach(btn => {
                btn.title = this.t('btnClose');
            });
        }

        _initDOM() {
            this.container.innerHTML = `<div class="odinsheet" style="height: 100%; width: 100%;">
                    <div class="odinsheet-work-area odinsheet-noselected-text">
                        <div id="odinsheet_info_detail" class="odinsheet_info_detail" style="display: none;"></div>
                        <div id="odinsheet-wa-editor" class="odinsheet-wa-editor toolbar">
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="格式刷" id="odinsheet-icon-paintformat" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img osa-icon osa-icon-paint" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-select odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="字体" id="odinsheet-icon-font-family" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        Segoe UI
                    </div>
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-select odinsheet-toolbar-zoom-combobox odinsheet-toolbar-combo-button odinsheet-inline-block" data-tips="字号大小" id="odinsheet-icon-font-size" style="user-select: none;">
            <div class="odinsheet-toolbar-combo-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-combo-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div aria-posinset="4" aria-setsize="7" class="odinsheet-inline-block odinsheet-toolbar-combo-button-caption" style="user-select: none;">
                        <input aria-label="字号大小" class="odinsheet-toolbar-combo-button-input odinsheet-toolbar-textinput" role="combobox" style="user-select: none;" tabindex="-1" type="text" value="10" maxlength="3">
                    </div>
                    <div class="odinsheet-toolbar-combo-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="粗体 (Ctrl+B)" id="odinsheet-icon-bold" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-bold osa-icon osa-icon-bold" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="斜体 (Ctrl+I)" id="odinsheet-icon-italic" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-italic osa-icon osa-icon-italic" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="下划线 (Ctrl+U)" id="odinsheet-icon-underline" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-underline osa-icon osa-icon-underline" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="删除线 (Alt+Shift+5)" id="odinsheet-icon-strikethrough" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-strikethrough osa-icon osa-icon-strike" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-text-color" data-tips="文本颜色" id="odinsheet-icon-text-color" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        <div class="odinsheet-color-menu-button-indicator" style="border-bottom-color: rgb(0, 0, 0); user-select: none;">
                            <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                                <div class="text-color-bar" style="background-color:#000"></div>
                                <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-text-color osa-icon osa-icon-text-color" style="user-select: none;">
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="颜色选择..." id="odinsheet-icon-text-color-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-cell-color" data-tips="单元格颜色" id="odinsheet-icon-cell-color" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        <div class="odinsheet-color-menu-button-indicator" style="border-bottom-color: rgb(255, 255, 255); user-select: none;">
                            <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                                <div class="text-color-bar" style="background-color:#fff"></div>
                                <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-cell-color osa-icon osa-icon-fill-color" style="user-select: none;">
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="颜色选择..." id="odinsheet-icon-cell-color-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-border-all" data-tips="外边框" id="odinsheet-icon-border-all" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-border-all osa-icon osa-icon-border" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="边框类型..." id="odinsheet-icon-border-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-merge-button" data-tips="合并单元格" id="odinsheet-icon-merge-button" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-merge osa-icon osa-icon-merge" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="选择合并类型..." id="odinsheet-icon-merge-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-align" data-tips="对齐方式 (水平/垂直)" id="odinsheet-icon-align" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                            <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-align-left osa-icon osa-icon-align-left" style="user-select: none;">
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="对齐方式..." id="odinsheet-icon-align-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-textwrap" data-tips="文本换行与旋转" id="odinsheet-icon-textwrap" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                            <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-textwrap-overflow osa-icon osa-icon-text-wrap" style="user-select: none;">
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="换行与旋转方式..." id="odinsheet-icon-textwrap-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block" data-tips="减少小数位数 (默认)" id="odinsheet-icon-fmt-decimal-decrease" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block toolbar-decimal-icon" style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-decimal-decrease osa-icon osa-icon-decimal" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="小数位数调整..." id="odinsheet-icon-fmt-decimal-menu" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div></div>
<div class="odinsheet-toolbar-select odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="数据类型" id="odinsheet-icon-fmt-other" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        数据类型
                    </div>
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;">
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-icon-function" data-tips="自动求和 (Alt+=)" id="odinsheet-icon-function" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                    <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-function osa-icon osa-icon-sigma" style="user-select: none;"></div>
                </div>
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">求和</div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="更多函数..." id="odinsheet-icon-function-menu" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-menu-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;"></div>
            </div>
        </div>
    </div></div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="查找与替换 (Ctrl+F)" id="odinsheet-icon-search-replace" role="button" style="user-select: none;">
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block" style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img osa-icon osa-icon-search" style="user-select: none;"></div>
                    </div>
                </div>
            </div>
        </div>
<div class="odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="自动筛选与排序" id="odinsheet-icon-autofilter" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-menu-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img osa-icon osa-icon-filter" style="user-select: none;"></div>
                    </div>
                </div>
                <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none; font-size: 12px;"></div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block odinsheet-freezen-btn-horizontal" data-tips="冻结首行" id="odinsheet-freezen-btn-horizontal" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                    <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-function osa-icon osa-icon-freeze" style="user-select: none;"></div>
                </div>
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">冻结首行</div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="冻结方式..." id="odinsheet-icon-freezen-menu" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;"></div>
            </div>
        </div>
    </div></div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="批注 (Shift+F2)" id="odinsheet-icon-postil" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-icon odinsheet-inline-block" style="user-select: none;">
                    <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img osa-icon osa-icon-comment" style="user-select: none;"></div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="图表" id="odinsheet-chart-btn-title" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-rotation-none osa-icon osa-icon-chart" style="user-select: none;">
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="数据透视表" id="odinsheet-pivot-btn-title" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-rotation-none osa-icon osa-icon-pivot" style="user-select: none;"></div>
                    </div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="插入图片" id="odinsheet-insertImg-btn-title" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-rotation-none osa-icon osa-icon-image" style="user-select: none;"></div>
                    </div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="插入链接" id="odinsheet-insertLink-btn-title" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                    <div class="odinsheet-icon odinsheet-inline-block " style="user-select: none;">
                        <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img odinsheet-icon-rotation-none osa-icon osa-icon-link" style="user-select: none;"></div>
                    </div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-group"><div class="odinsheet-toolbar-button-split-left odinsheet-toolbar-button odinsheet-inline-block" data-tips="截图 (可见范围)" id="odinsheet-chart-btn-screenshot" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-icon odinsheet-inline-block" style="user-select: none;">
                    <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img osa-icon osa-icon-screenshot" style="user-select: none;"></div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button-split-right odinsheet-toolbar-menu-button odinsheet-inline-block" data-tips="截图范围..." id="odinsheet-icon-screenshot-menu" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;"></div>
            </div>
        </div>
    </div></div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="打印表格 (Ctrl+P)" id="odinsheet-icon-print" role="button" style="user-select: none;">
        <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;">
            <div class="odinsheet-toolbar-menu-button-inner-box odinsheet-inline-block" style="user-select: none;">
                <div class="odinsheet-icon odinsheet-inline-block" style="user-select: none;">
                    <div aria-hidden="true" class="odinsheet-icon-img-container odinsheet-icon-img osa-icon osa-icon-print" style="user-select: none;"></div>
                </div>
            </div>
        </div>
    </div>
<div class="odinsheet-toolbar-button odinsheet-inline-block" data-tips="更多功能" id="odinsheet-icon-morebtn" role="button" style="user-select: none; display: none;"> 
            <div class="odinsheet-toolbar-button-outer-box odinsheet-inline-block" style="user-select: none;"> 
                <div class="odinsheet-toolbar-button-inner-box odinsheet-inline-block" style="user-select: none;">

                    <div class="odinsheet-toolbar-menu-button-caption odinsheet-inline-block" style="user-select: none;">
                        更多
                    </div> 
                    <div class="odinsheet-toolbar-menu-button-dropdown odinsheet-inline-block osa-icon osa-icon-chevron-down" style="user-select: none;font-size:12px;">
                    </div>

                </div> 
            </div>
         </div>
                        </div>
<div id="odinsheet-wa-calculate" class="odinsheet-wa-calculate" style="display: block;"> 
                            <div class="odinsheet-wa-calculate-help"> 
                                <div class="odinsheet-wa-calculate-help-box"> 
                                    <div spellcheck="false" aria-hidden="false" id="odinsheet-helpbox">
                                        <div id="odinsheet-helpbox-cell" class="odinsheet-helpbox-cell-input odinsheet-mousedown-cancel" tabindex="0" contenteditable="true" dir="ltr" aria-autocomplete="list">A1</div>
                                    </div> 
                                </div>  
                            </div> 
                            <div id="odinsheet-wa-functionbox-cancel" class="odinsheet-wa-functionbox">
                                <span><i class="osa-icon osa-icon-cancel" aria-hidden="true"></i></span>
                            </div> 
                            <div id="odinsheet-wa-functionbox-confirm" class="odinsheet-wa-functionbox">
                                <span><i class="osa-icon osa-icon-confirm" aria-hidden="true"></i></span>
                            </div> 
                            <div id="odinsheet-wa-functionbox-fx" class="odinsheet-wa-functionbox">
                                <span><i class="osa-icon osa-icon-fx" aria-hidden="true"></i></span>
                            </div> 
                            <div id="odinsheet-functionbox-container" class="odinsheet-mousedown-cancel">
                                <div class="odinsheet-mousedown-cancel" dir="ltr">
                                    <div spellcheck="false" aria-hidden="false" id="odinsheet-functionbox">
                                        <div id="odinsheet-functionbox-cell" class="odinsheet-functionbox-cell-input odinsheet-mousedown-cancel" tabindex="0" contenteditable="true" dir="ltr" aria-autocomplete="list" aria-label="D4"></div>
                                    </div>
                                </div>
                            </div>   
                        </div>
                    </div>

                    <div class="odinsheet-grid-container odinsheet-scrollbars-enabled">
                        <div class="odin-grid-stage">
                            <canvas class="odin-canvas" id="odinsheetTableContent"></canvas>
                            <textarea class="odin-cell-editor"></textarea>
                            <div class="odin-chart-host-layer"></div>
                            <div id="odinsheet-postil-showBoxs" class="odinsheet-postil-showBoxs"></div>
                            <div id="odinsheet-filter-options-sheet" class="odinsheet-filter-options-sheet" style="position:absolute; inset:0; pointer-events:none; z-index:100;"></div>
                            <div class="odin-resize-guide-col" id="odinsheet-cols-change-size"></div>
                            <div class="odin-resize-guide-row" id="odinsheet-rows-change-size"></div>
                        </div>
                        <div class="odinsheet-scrollbars odinsheet-scrollbar-ltr odinsheet-scrollbar-y" id="odinsheet-scrollbar-y">
                            <div class="odin-scrollbar-y-inner" style="width: 1px; height: 1765px;"></div>
                        </div>
                        <div class="odinsheet-scrollbars odinsheet-scrollbar-ltr odinsheet-scrollbar-x" id="odinsheet-scrollbar-x">
                            <div class="odin-scrollbar-x-inner" style="width: 1000px; height: 1px;"></div>
                        </div>
                        <button type="button" id="odinsheet-nav-home" class="odin-scroll-corner odin-scroll-corner-left" data-tooltip="Jump to leftmost (click again for A1)" aria-label="Jump to leftmost (click again for A1)"><svg width="10" height="10" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="2.2" y1="2.2" x2="2.2" y2="9.8"/><polyline points="7.4 2.8 4.2 6 7.4 9.2"/><line x1="4.4" y1="6" x2="10.2" y2="6"/></svg></button>
                        <button type="button" id="odinsheet-nav-last" class="odin-scroll-corner odin-scroll-corner-right" data-tooltip="Jump to last data cell" aria-label="Jump to last data cell"><svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="2.2" y1="2.2" x2="9.6" y2="9.6"/><polyline points="4.8 9.6 9.6 9.6 9.6 4.8"/></svg></button>
                    </div>

                    <div class="odinsheet-sheet-area odinsheet-noselected-text" id="odinsheet-sheet-area">
                        <div class="odinsheet-sheet-left-box">
                            <div id="odinsheet-sheets-add" class="odinsheet-sheets-add odin-button-custom" title="添加工作表"><i class="osa-icon osa-icon-plus"></i></div>
                            <div id="odinsheet-sheets-m" class="odinsheet-sheets-m odin-button-custom" title="所有工作表"><i class="osa-icon osa-icon-menu"></i></div>
                            <div class="odinsheet-sheet-container" id="odinsheet-sheet-container">
                                <div class="docs-sheet-fade docs-sheet-fade-left" style="display: none;">
                                    <div class="docs-sheet-fade3"></div>
                                    <div class="docs-sheet-fade2"></div>
                                    <div class="docs-sheet-fade1"></div>
                                </div>
                                <div class="docs-sheet-fade docs-sheet-fade-right" style="display: none;">
                                    <div class="docs-sheet-fade1"></div>
                                    <div class="docs-sheet-fade2"></div>
                                    <div class="docs-sheet-fade3"></div>
                                </div>
                                <div class="odinsheet-sheet-container-c" id="odinsheet-sheet-container-c"><div style="" id="odinsheet-sheets-itemsheet_0" data-index="sheet_0" class="odinsheet-sheets-item odinsheet-sheets-item-active"><span class="odinsheet-sheets-item-name" spellcheck="false" contenteditable="false">Sheet1</span> <span class="odinsheet-sheets-item-menu odinsheet-mousedown-cancel"><i class="fa fa-sort-desc odinsheet-mousedown-cancel"></i></span></div></div>
                            </div>
                            <div id="odinsheet-sheets-leftscroll" class="odinsheet-sheets-scroll odin-button-custom" style="display: none;"><i class="fa fa-caret-left"></i></div>
                            <div id="odinsheet-sheets-rightscroll" class="odinsheet-sheets-scroll odin-button-custom" style="display: none;"><i class="fa fa-caret-right"></i></div>
                        </div>
                        <div class="odinsheet-sheet-right-box">
                            <div class="odinsheet-sta-content" id="odinsheet-sta-content"></div>
                            <div class="odinsheet-zoom-content" id="odinsheet-zoom-content">
                                <div class="odinsheet-zoom-minus" id="odinsheet-zoom-minus">
                                    <div class="odinsheet-zoom-minus-icon"></div>
                                </div>
                                <div class="odinsheet-zoom-slider" id="odinsheet-zoom-slider">
                                    <div class="odinsheet-zoom-line"></div>
                                    <div class="odinsheet-zoom-cursor" id="odinsheet-zoom-cursor" style="left: 46px;"></div>
                                    <div class="odinsheet-zoom-hundred"></div>
                                </div>
                                <div class="odinsheet-zoom-plus" id="odinsheet-zoom-plus">
                                    <div class="odinsheet-zoom-plus-icon"></div>
                                </div>
                                <div class="odinsheet-zoom-ratioText" id="odinsheet-zoom-ratioText">100%</div>
                            </div>
                        </div>
                    </div>

<div id="odinsheet-icon-morebtn-div" class="odinsheet-more-menu-panel" style="position: absolute; top: 41px; left: auto; right: auto; width: max-content; width: fit-content; z-index: var(--odin-z-dropdown, 1000); background: var(--panel-bg, #ffffff); border: 1px solid var(--border-color, #cbd5e1); box-shadow: 0 4px 16px rgba(0,0,0,0.12); border-radius: 6px; padding: 4px 8px; display: none; gap: 4px; align-items: center; flex-wrap: wrap; max-width: calc(100% - 16px); height: auto !important; min-height: 34px; box-sizing: border-box;"></div>
<div class="odinsheet-cols-menu" id="odin-dropdown-menu"></div>
                    <div class="odin-color-palette" id="odin-color-palette"></div>
                    <div id="odinsheet-rightclick-menu" class="odinsheet-cols-menu odinsheet-rightgclick-menu odinsheet-mousedown-cancel"></div>
                    <div id="odinsheet-rightclick-sheet-menu" class="odinsheet-cols-menu odinsheet-rightgclick-menu odinsheet-mousedown-cancel"></div>
                    <div id="odinsheet-sheet-color-submenu" class="odinsheet-cols-menu odinsheet-rightgclick-menu odinsheet-mousedown-cancel" style="display:none;position:absolute;z-index:var(--odin-z-submenu, 1050);padding:6px;width:150px;background:#fff;border:1px solid #d4d4d4;box-shadow:0 2px 8px rgba(0,0,0,0.15);"></div>
                    <div id="odinsheet-cols-submenu" class="odinsheet-cols-menu odinsheet-rightgclick-menu odinsheet-mousedown-cancel" style="display:none;position:fixed;z-index:var(--odin-z-submenu, 1050);"></div>
                    <div class="odinsheet-tooltip" id="odinsheet-tooltip" style="display:none;"></div>
                    <input type="file" id="odinsheet-imgUpload" accept="image/*" style="display: none;">

                    <div id="odinsheet-insertLink-dialog" class="odinsheet-modal-wizard" style="width:min(460px, calc(100vw - 32px));">
                        <div class="odinsheet-modal-wizard-header" id="link-modal-header">
                            <span style="display:flex;align-items:center;gap:6px;">🔗 插入超链接</span>
                            <span class="odinsheet-modal-wizard-close" id="link-close-btn" title="关闭">&times;</span>
                        </div>
                        <div class="odinsheet-modal-wizard-body" style="padding:16px 18px;gap:12px;">
                            <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
                                <label id="link-type-label" style="font-weight:600;font-size:12px;color:var(--text-color,#334155);flex-shrink:0;">链接类型:</label>
                                <div id="link-type-pills" style="display:flex;gap:6px;flex-wrap:wrap;">
                                    <button type="button" class="odinsheet-fn-cat-btn active" data-type="external">🌐 外部网页</button>
                                    <button type="button" class="odinsheet-fn-cat-btn" data-type="internal">📑 表格位置</button>
                                </div>
                                <select id="link-type-select" style="display:none;">
                                    <option value="external" selected>外部</option>
                                    <option value="internal">内部</option>
                                </select>
                            </div>
                            <div style="display:flex;align-items:center;gap:10px;">
                                <label id="link-text-label" style="width:96px;font-size:12px;color:var(--text-color,#475569);text-align:right;flex-shrink:0;">显示文本:</label>
                                <input type="text" id="link-text-input" placeholder="单元格显示文字" style="flex:1;">
                            </div>
                            <div id="link-external-row" style="display:flex;align-items:center;gap:10px;">
                                <label style="width:96px;font-size:12px;color:var(--text-color,#475569);text-align:right;flex-shrink:0;">链接地址:</label>
                                <input type="text" id="link-address-input" placeholder="https://example.com" value="https://" style="flex:1;">
                            </div>
                            <div id="link-internal-row" style="display:none;align-items:center;gap:10px;">
                                <label style="width:96px;font-size:12px;color:var(--text-color,#475569);text-align:right;flex-shrink:0;">目标工作表:</label>
                                <select id="link-sheet-select" style="flex:1;"></select>
                                <input type="text" id="link-cell-input" value="A1" placeholder="A1" style="width:58px;text-align:center;">
                            </div>
                            <div style="display:flex;align-items:center;gap:10px;">
                                <label id="link-tooltip-label" style="width:96px;font-size:12px;color:var(--text-color,#475569);text-align:right;flex-shrink:0;">悬停提示:</label>
                                <input type="text" id="link-tooltip-input" placeholder="悬停提示说明 (可选)" style="flex:1;">
                            </div>
                        </div>
                        <div class="odinsheet-modal-wizard-footer">
                            <button type="button" id="link-cancel-btn" class="odinsheet-btn-secondary">取消</button>
                            <button type="button" id="link-confirm-btn" class="odinsheet-btn-primary">确定</button>
                        </div>
                    </div>

                    <div id="odinsheet-search-replace-modal" class="odinsheet-modal-wizard" style="width:min(520px, calc(100vw - 32px));">
                        <div class="odinsheet-modal-wizard-header" id="sr-modal-header">
                            <div style="display:flex;align-items:center;gap:12px;">
                                <span>🔍 查找与替换</span>
                                <div style="display:flex;gap:6px;">
                                    <button type="button" id="sr-tab-find" class="odinsheet-fn-cat-btn active">查找</button>
                                    <button type="button" id="sr-tab-replace" class="odinsheet-fn-cat-btn">替换</button>
                                </div>
                            </div>
                            <span class="odinsheet-modal-wizard-close" id="sr-close-btn" title="关闭">&times;</span>
                        </div>
                        <div class="odinsheet-modal-wizard-body" style="padding:16px 18px;gap:12px;">
                            <div style="display:flex;align-items:center;gap:10px;">
                                <label id="sr-find-label" style="width:96px;font-size:12px;color:var(--text-color,#475569);text-align:right;flex-shrink:0;">查找内容:</label>
                                <input type="text" id="sr-find-input" placeholder="输入要查找的字符或公式..." style="flex:1;">
                            </div>
                            <div id="sr-replace-row" style="display:none;align-items:center;gap:10px;">
                                <label style="width:96px;font-size:12px;color:var(--text-color,#475569);text-align:right;flex-shrink:0;">替换为:</label>
                                <input type="text" id="sr-replace-input" placeholder="输入替换后的文字..." style="flex:1;">
                            </div>
                            <div style="display:flex;gap:18px;font-size:12px;padding-left:106px;color:var(--text-color,#475569);flex-wrap:wrap;">
                                <label style="display:flex;align-items:center;gap:5px;cursor:pointer;">
                                    <input type="checkbox" id="sr-match-case"> <span id="sr-case-text">区分大小写</span>
                                </label>
                                <label style="display:flex;align-items:center;gap:5px;cursor:pointer;">
                                    <input type="checkbox" id="sr-match-whole"> <span id="sr-whole-text">整词匹配</span>
                                </label>
                            </div>
                            <div id="sr-msg" style="font-size:11px;min-height:18px;padding-left:106px;color:var(--btn-bg);font-weight:500;"></div>
                        </div>
                        <div class="odinsheet-modal-wizard-footer">
                            <button type="button" id="sr-btn-prev" class="odinsheet-btn-secondary">查找上一个</button>
                            <button type="button" id="sr-btn-next" class="odinsheet-btn-primary">查找下一个</button>
                            <button type="button" id="sr-btn-replace" class="odinsheet-btn-secondary" style="display:none;">替换</button>
                            <button type="button" id="sr-btn-replace-all" class="odinsheet-btn-primary" style="display:none;">全部替换</button>
                        </div>
                    </div>

                    <div id="odinsheet-filter-modal" class="odinsheet-modal-wizard" style="width:min(640px, calc(100vw - 32px));">
                        <div class="odinsheet-modal-wizard-header" id="filter-modal-header">
                            <div style="display:flex;align-items:center;gap:8px;">
                                <span>⚡ 智能数据筛选</span>
                                <span id="filter-status-badge" style="display:none;font-size:11px;padding:2px 8px;border-radius:12px;background:var(--btn-bg);color:#ffffff;font-weight:600;">已启用</span>
                            </div>
                            <span class="odinsheet-modal-wizard-close" id="filter-modal-close" title="关闭">&times;</span>
                        </div>
                        <div class="odinsheet-modal-wizard-body" style="padding:16px 18px;gap:14px;max-height:520px;">
                            <div style="display:flex;flex-direction:column;gap:8px;">
                                <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:6px;">
                                    <span id="filter-scope-label" style="font-weight:600;font-size:12px;color:var(--text-color,#334155);">筛选范围:</span>
                                    <div id="filter-scope-pills" style="display:flex;gap:6px;flex-wrap:wrap;">
                                        <button type="button" class="odinsheet-fn-cat-btn active" data-scope="data">数据行 (保留表头)</button>
                                        <button type="button" class="odinsheet-fn-cat-btn" data-scope="all">全部行</button>
                                        <button type="button" class="odinsheet-fn-cat-btn" data-scope="selection">当前选区</button>
                                        <button type="button" class="odinsheet-fn-cat-btn" data-scope="custom">自定义范围</button>
                                    </div>
                                    <select id="filter-scope-type" style="display:none;">
                                        <option value="data">data</option>
                                        <option value="all">all</option>
                                        <option value="selection">selection</option>
                                        <option value="custom">custom</option>
                                    </select>
                                </div>
                                <div id="filter-scope-custom-wrap" style="display:none;align-items:center;justify-content:flex-end;gap:6px;font-size:12px;color:var(--text-color,#64748b);">
                                    <span>从第</span>
                                    <input type="number" id="filter-scope-start" style="width:54px;text-align:center;" value="2" min="1">
                                    <span>行 至 第</span>
                                    <input type="number" id="filter-scope-end" style="width:54px;text-align:center;" value="50" min="1">
                                    <span>行</span>
                                </div>
                            </div>

                            <div style="display:flex;align-items:center;justify-content:space-between;">
                                <span id="filter-logic-label" style="font-weight:600;font-size:12px;color:var(--text-color,#334155);">多条件逻辑:</span>
                                <div id="filter-logic-pills" style="display:flex;gap:6px;">
                                    <button type="button" class="odinsheet-fn-cat-btn active" data-logic="and">满足所有条件</button>
                                    <button type="button" class="odinsheet-fn-cat-btn" data-logic="or">满足任一条件</button>
                                </div>
                                <div style="display:none;">
                                    <input type="radio" name="filter-logic" value="and" checked>
                                    <input type="radio" name="filter-logic" value="or">
                                </div>
                            </div>

                            <div id="filter-rules-container" style="display:flex;flex-direction:column;gap:8px;"></div>

                            <div style="display:flex;align-items:center;justify-content:flex-start;">
                                <button type="button" id="filter-add-rule-btn" style="width:auto;height:30px;padding:0 14px;border:1px dashed var(--btn-bg);border-radius:6px;background:var(--input-bg,var(--panel-bg));color:var(--btn-bg);font-size:12px;font-weight:500;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;gap:6px;transition:all 0.15s;">
                                    <span>+ 添加条件</span>
                                </button>
                            </div>

                            <div id="filter-result-msg" style="font-size:12px;color:var(--text-color);background:var(--input-bg,var(--panel-bg));border:1px solid var(--border-color);border-radius:6px;padding:8px 12px;display:flex;align-items:center;gap:6px;">
                                <span>💡 设置过滤条件后点击【应用筛选】立即生效。</span>
                            </div>
                        </div>

                        <div class="odinsheet-modal-wizard-footer" style="justify-content:space-between;">
                            <button type="button" id="filter-btn-clear" class="odinsheet-btn-danger">清除筛选 (还原)</button>
                            <div style="display:flex;gap:8px;">
                                <button type="button" id="filter-btn-cancel" class="odinsheet-btn-secondary">关闭</button>
                                <button type="button" id="filter-btn-apply" class="odinsheet-btn-primary">应用筛选</button>
                            </div>
                        </div>
                    </div>

                    <div id="odinsheet-if-wizard-modal" class="odinsheet-modal-wizard" style="width: min(500px, calc(100vw - 32px));">
                        <div class="odinsheet-modal-wizard-header" id="if-modal-header">
                            <span>📐 IF 条件函数生成器</span>
                            <span class="odinsheet-modal-wizard-close" id="if-modal-close">&times;</span>
                        </div>
                        <div class="odinsheet-modal-wizard-body" style="padding: 16px 18px; gap: 12px;">
                            <div>
                                <label id="if-step1-label" style="display: block; font-weight: 600; font-size: 12px; margin-bottom: 6px;">1. 测试条件:</label>
                                <input id="if-input-cond" type="text" placeholder='例如: A1>=60 或 B2="VIP"' style="width: 100%;" />
                                <div id="if-step1-hint" style="font-size: 11px; opacity: 0.7; margin-top: 3px;">判断表达式，当结果成立 (TRUE) 时返回真值。</div>
                            </div>
                            <div>
                                <label id="if-step2-label" style="display: block; font-weight: 600; font-size: 12px; margin-bottom: 6px;">2. 条件为真时的值:</label>
                                <input id="if-input-true" type="text" placeholder='例如: "及格" 或 100 或 A1*1.1' style="width: 100%;" />
                            </div>
                            <div>
                                <label id="if-step3-label" style="display: block; font-weight: 600; font-size: 12px; margin-bottom: 6px;">3. 条件为假时的值:</label>
                                <input id="if-input-false" type="text" placeholder='例如: "不及格" 或 0 或 ""' style="width: 100%;" />
                            </div>
                            <div id="if-formula-preview-box" style="background: var(--input-bg, var(--panel-bg)); border: 1px dashed var(--btn-bg); border-radius: 6px; padding: 10px 14px;">
                                <div style="font-size: 11px; font-weight: 600; color: var(--btn-bg); margin-bottom: 4px;">公式实时预览:</div>
                                <code id="if-formula-preview" style="font-family: ui-monospace, monospace; font-size: 13px; font-weight: bold; color: var(--text-color);">=IF(A1>=60, "及格", "不及格")</code>
                            </div>
                        </div>
                        <div class="odinsheet-modal-wizard-footer">
                            <button type="button" id="if-btn-cancel" class="odinsheet-btn-secondary">取消</button>
                            <button type="button" id="if-btn-apply" class="odinsheet-btn-primary">插入公式</button>
                        </div>
                    </div>

                    <div id="odinsheet-screenshot-modal" class="odinsheet-modal-wizard" style="width: min(460px, calc(100vw - 32px));">
                        <div class="odinsheet-modal-wizard-header" id="screenshot-modal-header">
                            <span style="display:flex;align-items:center;gap:6px;">
                                <span aria-hidden="true" class="osa-icon osa-icon-screenshot" style="width:15px;height:15px;display:inline-block;"></span>
                                <span id="screenshot-modal-title">自定义截图范围</span>
                            </span>
                            <span class="odinsheet-modal-wizard-close" id="screenshot-modal-close">&times;</span>
                        </div>
                        <div class="odinsheet-modal-wizard-body" style="padding: 16px 18px; gap: 12px;">
                            <div>
                                <label id="screenshot-range-label" for="screenshot-range-input" style="display:block;font-weight:600;font-size:12px;margin-bottom:6px;">截图区域 (如 A1:F20):</label>
                                <div style="display:flex;align-items:center;gap:8px;">
                                    <input type="text" id="screenshot-range-input" placeholder="例如: A1:F20" style="flex:1;min-width:0;" />
                                    <button type="button" id="screenshot-pick-range-btn" class="odinsheet-screenshot-pick-btn">
                                        <span aria-hidden="true">⊹</span>
                                        <span id="screenshot-pick-range-text">框选区域</span>
                                    </button>
                                </div>
                            </div>
                            <div id="screenshot-range-meta" class="odinsheet-screenshot-meta"></div>
                            <div class="odinsheet-screenshot-opts">
                                <label class="odinsheet-screenshot-opt-row">
                                    <input type="checkbox" id="screenshot-opt-headers" />
                                    <span id="screenshot-opt-headers-label">包含行列标头 (A, B, 1, 2...)</span>
                                </label>
                                <label class="odinsheet-screenshot-opt-row">
                                    <input type="checkbox" id="screenshot-opt-grid" checked />
                                    <span id="screenshot-opt-grid-label">包含网格线</span>
                                </label>
                                <label class="odinsheet-screenshot-opt-row">
                                    <input type="checkbox" id="screenshot-opt-charts" checked />
                                    <span id="screenshot-opt-charts-label">包括图表</span>
                                </label>
                                <label class="odinsheet-screenshot-opt-row">
                                    <input type="checkbox" id="screenshot-opt-theme" checked />
                                    <span id="screenshot-opt-theme-label">主题背景</span>
                                </label>
                            </div>
                        </div>
                        <div class="odinsheet-modal-wizard-footer">
                            <button type="button" id="screenshot-btn-cancel" class="odinsheet-btn-secondary">取消</button>
                            <button type="button" id="screenshot-btn-export" class="odinsheet-btn-primary">导出 PNG 截图</button>
                        </div>
                    </div>

                    <div id="odinsheet-screenshot-pick-banner" class="odinsheet-screenshot-pick-banner">
                        <span id="screenshot-pick-banner-text">请在表格中拖拽框选截图区域 (按 ESC 取消)</span>
                        <code id="screenshot-pick-live-range">A1</code>
                        <button type="button" id="screenshot-pick-cancel-btn" class="odinsheet-screenshot-pick-cancel">取消</button>
                    </div>

                    <div id="odinsheet-print-preview-overlay" class="odinsheet-print-preview-overlay">
                        <div class="odinsheet-print-preview-header">
                            <div class="odinsheet-print-preview-title-wrap">
                                <span aria-hidden="true" class="osa-icon osa-icon-print" style="width:16px;height:16px;display:inline-block;"></span>
                                <span id="print-preview-title-text" class="odinsheet-print-preview-title">打印预览</span>
                                <span id="print-preview-meta-badge" class="odinsheet-print-preview-badge">Sheet1</span>
                            </div>
                            <div class="odinsheet-print-preview-actions">
                                <button type="button" id="print-preview-cancel-btn" class="odinsheet-btn-secondary">取消</button>
                                <button type="button" id="print-preview-exec-btn" class="odinsheet-btn-primary">打印 / 另存为 PDF</button>
                            </div>
                        </div>
                        <div class="odinsheet-print-preview-body">
                            <div id="print-preview-stage" class="odinsheet-print-preview-stage"></div>
                            <aside class="odinsheet-print-preview-sidebar">
                                <div class="odinsheet-print-section">
                                    <label id="print-scope-title" class="odinsheet-print-section-title" for="print-scope-select">打印范围</label>
                                    <select id="print-scope-select">
                                        <option id="print-scope-opt-used" value="used-bounds">所有有效范围</option>
                                        <option id="print-scope-opt-origin" value="from-origin">从 A1 到最后有效格</option>
                                        <option id="print-scope-opt-selection" value="selection">当前选区</option>
                                        <option id="print-scope-opt-custom" value="custom">自定义范围</option>
                                    </select>
                                    <div id="print-custom-range-wrap" style="display:none;margin-top:2px;">
                                        <input type="text" id="print-custom-range-input" placeholder="例如: A1:F20" />
                                    </div>
                                </div>
                                <div class="odinsheet-print-section">
                                    <label id="print-paper-title" class="odinsheet-print-section-title" for="print-paper-select">纸张尺寸</label>
                                    <select id="print-paper-select">
                                        <option value="A4">A4 (210 × 297 mm)</option>
                                        <option value="Letter">Letter (8.5 × 11 in)</option>
                                    </select>
                                </div>
                                <div class="odinsheet-print-section">
                                    <span id="print-orient-title" class="odinsheet-print-section-title">页面方向</span>
                                    <div id="print-orient-pills" class="odinsheet-print-pill-group">
                                        <button type="button" id="print-orient-portrait" class="odinsheet-fn-cat-btn active" data-orient="portrait">纵向</button>
                                        <button type="button" id="print-orient-landscape" class="odinsheet-fn-cat-btn" data-orient="landscape">横向</button>
                                    </div>
                                </div>
                                <div class="odinsheet-print-section">
                                    <span id="print-margin-title" class="odinsheet-print-section-title">页边距</span>
                                    <div id="print-margin-pills" class="odinsheet-print-pill-group">
                                        <button type="button" id="print-margin-narrow" class="odinsheet-fn-cat-btn" data-margin="narrow">窄 (5mm)</button>
                                        <button type="button" id="print-margin-normal" class="odinsheet-fn-cat-btn active" data-margin="normal">标准 (10mm)</button>
                                        <button type="button" id="print-margin-wide" class="odinsheet-fn-cat-btn" data-margin="wide">宽 (18mm)</button>
                                    </div>
                                </div>
                                <div class="odinsheet-print-section">
                                    <span id="print-scale-title" class="odinsheet-print-section-title">缩放与分页</span>
                                    <div id="print-scale-pills" class="odinsheet-print-pill-group">
                                        <button type="button" id="print-scale-actual" class="odinsheet-fn-cat-btn active" data-scale="actual">自动分页</button>
                                        <button type="button" id="print-scale-fit" class="odinsheet-fn-cat-btn" data-scale="fit-width">适应页宽</button>
                                        <button type="button" id="print-scale-fit-page" class="odinsheet-fn-cat-btn" data-scale="fit-page">适应单页</button>
                                    </div>
                                    <div class="odinsheet-print-scale-row">
                                        <input type="range" id="print-scale-slider" min="25" max="200" step="5" value="100" />
                                        <span class="odinsheet-print-scale-input-wrap">
                                            <input type="number" id="print-scale-percent" min="25" max="200" step="5" value="100" />
                                            <span>%</span>
                                        </span>
                                    </div>
                                </div>
                                <div class="odinsheet-print-section">
                                    <span id="print-pages-title" class="odinsheet-print-section-title">打印页码</span>
                                    <div id="print-pages-pills" class="odinsheet-print-pill-group">
                                        <button type="button" id="print-pages-all" class="odinsheet-fn-cat-btn active" data-pages-mode="all">全部页面</button>
                                        <button type="button" id="print-pages-custom" class="odinsheet-fn-cat-btn" data-pages-mode="custom">指定页码</button>
                                    </div>
                                    <div id="print-pages-input-wrap" style="display:none;margin-top:2px;">
                                        <input type="text" id="print-pages-input" placeholder="例如: 1, 3-5" />
                                        <div id="print-pages-error" class="odinsheet-print-pages-error">页码格式无效或超出总页数</div>
                                    </div>
                                </div>
                                <div class="odinsheet-print-section">
                                    <span id="print-display-title" class="odinsheet-print-section-title">显示内容</span>
                                    <div class="odinsheet-screenshot-opts">
                                        <label class="odinsheet-screenshot-opt-row">
                                            <input type="checkbox" id="print-opt-grid" checked />
                                            <span id="print-opt-grid-label">包含网格线</span>
                                        </label>
                                        <label class="odinsheet-screenshot-opt-row">
                                            <input type="checkbox" id="print-opt-headers" />
                                            <span id="print-opt-headers-label">包含行列标头 (A, B, 1, 2...)</span>
                                        </label>
                                        <label class="odinsheet-screenshot-opt-row">
                                            <input type="checkbox" id="print-opt-charts" checked />
                                            <span id="print-opt-charts-label">包括图表</span>
                                        </label>
                                        <label class="odinsheet-screenshot-opt-row">
                                            <input type="checkbox" id="print-opt-theme" checked />
                                            <span id="print-opt-theme-label">主题背景</span>
                                        </label>
                                        <label class="odinsheet-screenshot-opt-row">
                                            <input type="checkbox" id="print-opt-title" />
                                            <span id="print-opt-title-label">显示工作表标题</span>
                                        </label>
                                        <label class="odinsheet-screenshot-opt-row">
                                            <input type="checkbox" id="print-opt-repeat" checked />
                                            <span id="print-opt-repeat-label">分页时重复首行</span>
                                        </label>
                                    </div>
                                </div>
                                <div id="print-preview-tip" class="odinsheet-print-hint">矢量排版输出：即使系统打印未勾选「背景图形」，文字、边框与图表依然清晰锐利。</div>
                            </aside>
                        </div>
                    </div>

                    <div id="odinsheet-functions-modal" class="odinsheet-modal-wizard" style="width: min(640px, calc(100vw - 32px)); max-height: 80vh;">
                        <div class="odinsheet-modal-wizard-header" id="func-modal-header">
                            <span>ƒx 常用函数库与向导</span>
                            <span class="odinsheet-modal-wizard-close" id="func-modal-close">&times;</span>
                        </div>
                        <div style="padding: 12px 18px 6px; display: flex; gap: 8px;">
                            <input id="func-search-input" type="text" placeholder="🔍 搜索函数名或说明 (例如: VLOOKUP, SUM, IF, 查找...)" style="flex: 1; font-size: 13px;" />
                        </div>
                        <div id="func-category-tabs" style="display: flex; gap: 6px; padding: 4px 18px 10px; border-bottom: 1px solid var(--border-color, #e2e8f0); font-size: 12px; flex-wrap: wrap;">
                            <button type="button" class="odinsheet-fn-cat-btn active" data-cat="all">全部</button>
                            <button type="button" class="odinsheet-fn-cat-btn" data-cat="math">数学统计</button>
                            <button type="button" class="odinsheet-fn-cat-btn" data-cat="lookup">查找引用</button>
                            <button type="button" class="odinsheet-fn-cat-btn" data-cat="logic">逻辑判断</button>
                            <button type="button" class="odinsheet-fn-cat-btn" data-cat="text">文本处理</button>
                            <button type="button" class="odinsheet-fn-cat-btn" data-cat="date">日期时间</button>
                            <button type="button" class="odinsheet-fn-cat-btn" data-cat="fin">财务金融</button>
                        </div>
                        <div style="display: flex; flex: 1; min-height: 280px; max-height: 380px; overflow: hidden;">
                            <div id="func-list-container" style="width: 220px; border-right: 1px solid var(--border-color, #e2e8f0); overflow-y: auto;"></div>
                            <div id="func-detail-container" style="flex: 1; padding: 16px; overflow-y: auto; display: flex; flex-direction: column; gap: 10px;"></div>
                        </div>
                        <div class="odinsheet-modal-wizard-footer">
                            <button type="button" id="func-btn-cancel" class="odinsheet-btn-secondary">取消</button>
                            <button type="button" id="func-btn-apply" class="odinsheet-btn-primary">插入选中函数</button>
                        </div>
                    </div>
                </div>`;

            this.canvas = this.container.querySelector('#odinsheetTableContent');
            this.ctx = this.canvas.getContext('2d');
            this.stage = this.container.querySelector('.odin-grid-stage') || (this.canvas ? this.canvas.parentElement : null);
            this.editor = this.container.querySelector('.odin-cell-editor');
            this.scrollX = this.container.querySelector('#odinsheet-scrollbar-x');
            this.scrollY = this.container.querySelector('#odinsheet-scrollbar-y');
            this.scrollXInner = this.container.querySelector('.odin-scrollbar-x-inner');
            this.scrollYInner = this.container.querySelector('.odin-scrollbar-y-inner');
            this.navHomeBtn = this.container.querySelector('#odinsheet-nav-home');
            this.navLastBtn = this.container.querySelector('#odinsheet-nav-last');
            this.chartHostLayer = this.container.querySelector('.odin-chart-host-layer');

            this.helpboxCell = this.container.querySelector('#odinsheet-helpbox-cell');
            this.functionboxCell = this.container.querySelector('#odinsheet-functionbox-cell');
            this.sheetTabsContainer = this.container.querySelector('#odinsheet-sheet-container-c');
            this.addTabBtn = this.container.querySelector('#odinsheet-sheets-add');
            this.sheetMenuBtn = this.container.querySelector('#odinsheet-sheets-m');
            this.dropdownMenu = this.container.querySelector('#odin-dropdown-menu');
            this.cellContextMenu = this.container.querySelector('#odinsheet-rightclick-menu');
            this.sheetContextMenu = this.container.querySelector('#odinsheet-rightclick-sheet-menu');
            this.sheetColorSubmenu = this.container.querySelector('#odinsheet-sheet-color-submenu');
            this.colorPalette = this.container.querySelector('#odin-color-palette');
            this.colsChangeSize = this.container.querySelector('#odinsheet-cols-change-size');
            this.rowsChangeSize = this.container.querySelector('#odinsheet-rows-change-size');
            this.tooltip = this.container.querySelector('#odinsheet-tooltip');
            this.imgUpload = this.container.querySelector('#odinsheet-imgUpload');
            this.statContent = this.container.querySelector('#odinsheet-sta-content');
            this.zoomMinus = this.container.querySelector('#odinsheet-zoom-minus');
            this.zoomPlus = this.container.querySelector('#odinsheet-zoom-plus');
            this.zoomRatioText = this.container.querySelector('#odinsheet-zoom-ratioText');
            this.zoomCursor = this.container.querySelector('#odinsheet-zoom-cursor');
            this.zoomSlider = this.container.querySelector('#odinsheet-zoom-slider');
            this.moreBtn = this.container.querySelector('#odinsheet-icon-morebtn');
            this.moreBtnDiv = this.container.querySelector('#odinsheet-icon-morebtn-div');
            this.postilShowBoxs = this.container.querySelector('#odinsheet-postil-showBoxs');
            this.ifWizardModal = this.container.querySelector('#odinsheet-if-wizard-modal');
            this.functionsModal = this.container.querySelector('#odinsheet-functions-modal');
        }

        loadData(sheetsArray, title = this.title) {
            this.title = title;
            this._clearPostilDOM();
            this.sheets.clear();
            this.sheetOrder = [];
            this.activeSheetId = null;

            sheetsArray.forEach((raw, idx) => {
                const sheet = new OdinSheetModel(raw);
                sheet.instance = this;
                sheet.order = idx;
                this.sheets.set(sheet.id, sheet);
                this.sheetOrder.push(sheet.id);
                if (sheet.status === 1 && !this.activeSheetId) {
                    this.activeSheetId = sheet.id;
                }
            });

            if (!this.activeSheetId && this.sheetOrder.length > 0) {
                this.activeSheetId = this.sheetOrder[0];
                this.sheets.get(this.activeSheetId).status = 1;
            }

            this.recomputeAllFormulas();

            this.scrollLeft = 0;
            this.scrollTop = 0;
            this._renderTabs();
            this.resize();
            this.updateFilterOptions();
            this.render(true);
            this._updateFreezeButtonState();
            this._onSelectionChange();

            if (this.hook && typeof this.hook.workbookCreateAfter === 'function') {
                try { this.hook.workbookCreateAfter(); } catch (_) {}
            }

            if (global.OSA?.state?.SnapshotManager?.updateButtons) {
                try { global.OSA.state.SnapshotManager.updateButtons(); } catch (_) {}
            }
        }

        recomputeAllFormulas() {
            // 拓扑按需单遍递归重算 + 环依赖(#CYCLE!)拦截，支持任意深度跨表公式链
            const evalCtx = { visiting: new Set(), done: new Set() };
            for (const sheet of this.sheets.values()) {
                for (let r = 0; r < sheet.data.length; r++) {
                    const row = sheet.data[r];
                    if (!Array.isArray(row)) continue;
                    for (let c = 0; c < row.length; c++) {
                        const cell = row[c];
                        if (cell && cell.f) {
                            sheet._evalCellFormula(cell, r, c, evalCtx);
                        }
                    }
                }
            }
        }

        takeSnapshot() {
            if (global.OSA?.state?.SnapshotManager?.take) {
                global.OSA.state.SnapshotManager.take();
            } else if (global.AppState?.takeSnapshot) {
                global.AppState.takeSnapshot();
            }
        }

        undo() {
            if (global.OSA?.state?.AppState?.isRunning) return;
            if (this.isEditing) {
                this.stopEdit(false);
            }
            if (global.OSA?.state?.undoSnapshot) {
                global.OSA.state.undoSnapshot();
            } else if (global.OSA?.state?.rollbackSnapshot) {
                global.OSA.state.rollbackSnapshot();
            } else if (global.AppState?.executeUndo) {
                global.AppState.executeUndo();
            } else if (global.AppState?.executeRollback) {
                global.AppState.executeRollback();
            }
        }

        redo() {
            if (global.OSA?.state?.AppState?.isRunning) return;
            if (this.isEditing) {
                this.stopEdit(false);
            }
            if (global.OSA?.state?.redoSnapshot) {
                global.OSA.state.redoSnapshot();
            } else if (global.AppState?.executeRedo) {
                global.AppState.executeRedo();
            }
        }

        getActiveSheet() {
            return this.sheets.get(this.activeSheetId) || null;
        }

        getActiveCell() {
            const sheet = this.getActiveSheet();
            if (!sheet) return null;
            const r = this.selection?.activeR ?? 0;
            const c = this.selection?.activeC ?? 0;
            return sheet.getCell(r, c) || null;
        }

        resolveSheet(spec) {
            if (spec === undefined || spec === null || spec === '') {
                return this.getActiveSheet();
            }
            if (typeof spec === 'object') {
                if (spec instanceof OdinSheetModel) return spec;
                if (spec.sheet !== undefined && spec.sheet !== spec) {
                    return this.resolveSheet(spec.sheet);
                }
                if (spec.sheetRef !== undefined && spec.sheetRef !== spec) {
                    return this.resolveSheet(spec.sheetRef);
                }
                if (spec.targetSheet !== undefined && spec.targetSheet !== spec) {
                    return this.resolveSheet(spec.targetSheet);
                }
                const id = spec.id || spec.index;
                if (id && this.sheets.has(id)) return this.sheets.get(id);
                if (spec.name) {
                    for (const s of this.sheets.values()) {
                        if (s.name === spec.name) return s;
                    }
                }
                if (Number.isInteger(Number(spec.order))) {
                    const sid = this.sheetOrder[Number(spec.order)];
                    if (sid) return this.sheets.get(sid);
                }
                // 若为无特定工作表指向的配置项对象 (如 { range: ... }, { type: 'm' })，默认指向当前活动工作表
                return this.getActiveSheet();
            }
            const str = String(spec).trim();
            if (this.sheets.has(str)) return this.sheets.get(str);
            for (const s of this.sheets.values()) {
                if (s.name === str) return s;
            }
            const num = Number(str);
            if (Number.isInteger(num) && num >= 0 && num < this.sheetOrder.length) {
                return this.sheets.get(this.sheetOrder[num]);
            }
            return null;
        }

        getHeaderRowHeight() {
            return Math.round(HEADER_ROW_HEIGHT * (this.zoomRatio || 1));
        }

        getHeaderColWidth() {
            return Math.round(HEADER_COL_WIDTH * (this.zoomRatio || 1));
        }

        getRowHeight(r, sheet = this.getActiveSheet()) {
            if (!sheet) return Math.round(DEFAULT_ROW_HEIGHT * (this.zoomRatio || 1));
            return Math.round(sheet.getRowHeight(r) * (this.zoomRatio || 1));
        }

        getColWidth(c, sheet = this.getActiveSheet()) {
            if (!sheet) return Math.round(DEFAULT_COL_WIDTH * (this.zoomRatio || 1));
            return Math.round(sheet.getColWidth(c) * (this.zoomRatio || 1));
        }

        getRowTop(rowIdx, sheet = this.getActiveSheet()) {
            if (!sheet || rowIdx <= 0) return 0;
            const hasCustomRow = sheet.config.rowlen && Object.keys(sheet.config.rowlen).length > 0;
            const hasHiddenRow = sheet.hiddenRows && sheet.hiddenRows.size > 0;
            if (!hasCustomRow && !hasHiddenRow) {
                return Math.round(sheet.defaultRowHeight * (this.zoomRatio || 1)) * rowIdx;
            }
            let top = 0;
            for (let r = 0; r < rowIdx; r++) {
                top += this.getRowHeight(r, sheet);
            }
            return top;
        }

        getColLeft(colIdx, sheet = this.getActiveSheet()) {
            if (!sheet || colIdx <= 0) return 0;
            const hasCustomCol = sheet.config.columnlen && Object.keys(sheet.config.columnlen).length > 0;
            if (!hasCustomCol) {
                return Math.round(sheet.defaultColWidth * (this.zoomRatio || 1)) * colIdx;
            }
            let left = 0;
            for (let c = 0; c < colIdx; c++) {
                left += this.getColWidth(c, sheet);
            }
            return left;
        }

        setZoom(ratio) {
            const clamped = Math.max(0.2, Math.min(3.0, Math.round(ratio * 100) / 100));
            this.zoomRatio = clamped;
            this.updateZoomUI();
            this.resize();
            this.render(true);
        }

        updateZoomUI() {
            const ratio = this.zoomRatio || 1;
            if (this.zoomRatioText) {
                this.zoomRatioText.textContent = `${Math.round(ratio * 100)}%`;
            }
            if (this.zoomCursor) {
                let pos = 50;
                if (ratio < 1) {
                    pos = Math.round(100 * (ratio - 0.1) / 0.18) / 10;
                } else if (ratio > 1) {
                    pos = Math.round(100 * (ratio - 1) / 0.6) / 10 + 50;
                }
                pos = Math.max(0, Math.min(100, pos));
                this.zoomCursor.style.left = `${pos - 4}px`;
            }
        }


        _isDarkThemeActive() {
            if (typeof document === 'undefined' || !document.body) return false;
            const theme = document.body.getAttribute('data-theme') || 'light';
            const customMode = document.body.getAttribute('data-custom-mode') || 'light';
            return theme === 'dark' || (theme === 'custom' && customMode === 'dark');
        }

        _parseCssColorToRgb(color) {
            if (!color || typeof color !== 'string') return null;
            const str = color.trim().toLowerCase();
            if (!str || str === 'transparent' || str === 'none') return null;
            if (str.startsWith('#')) {
                let hex = str.slice(1);
                if (hex.length === 3 || hex.length === 4) {
                    hex = hex.slice(0, 3).split('').map(ch => ch + ch).join('');
                } else if (hex.length === 8) {
                    hex = hex.slice(0, 6);
                }
                if (!/^[0-9a-f]{6}$/i.test(hex)) return null;
                return {
                    r: parseInt(hex.slice(0, 2), 16),
                    g: parseInt(hex.slice(2, 4), 16),
                    b: parseInt(hex.slice(4, 6), 16)
                };
            }
            const rgbMatch = str.match(/^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)/);
            if (rgbMatch) {
                return {
                    r: Math.max(0, Math.min(255, Math.round(Number(rgbMatch[1])))),
                    g: Math.max(0, Math.min(255, Math.round(Number(rgbMatch[2])))),
                    b: Math.max(0, Math.min(255, Math.round(Number(rgbMatch[3]))))
                };
            }
            return null;
        }

        _rgbToHsl(r, g, b) {
            const rn = r / 255;
            const gn = g / 255;
            const bn = b / 255;
            const max = Math.max(rn, gn, bn);
            const min = Math.min(rn, gn, bn);
            const d = max - min;
            const l = (max + min) / 2;
            let h = 0;
            let s = 0;
            if (d > 0) {
                s = d / (1 - Math.abs(2 * l - 1));
                if (max === rn) h = ((gn - bn) / d + (gn < bn ? 6 : 0)) * 60;
                else if (max === gn) h = ((bn - rn) / d + 2) * 60;
                else h = ((rn - gn) / d + 4) * 60;
            }
            return { h, s, l, chroma: d };
        }

        _hslToHex(h, s, l) {
            const hn = ((h % 360) + 360) % 360;
            const sn = Math.max(0, Math.min(1, s));
            const ln = Math.max(0, Math.min(1, l));
            const c = (1 - Math.abs(2 * ln - 1)) * sn;
            const x = c * (1 - Math.abs(((hn / 60) % 2) - 1));
            const m = ln - c / 2;
            let r1 = 0, g1 = 0, b1 = 0;
            if (hn < 60) { r1 = c; g1 = x; }
            else if (hn < 120) { r1 = x; g1 = c; }
            else if (hn < 180) { g1 = c; b1 = x; }
            else if (hn < 240) { g1 = x; b1 = c; }
            else if (hn < 300) { r1 = x; b1 = c; }
            else { r1 = c; b1 = x; }
            const toHex = (v) => Math.max(0, Math.min(255, Math.round((v + m) * 255))).toString(16).padStart(2, '0');
            return `#${toHex(r1)}${toHex(g1)}${toHex(b1)}`;
        }

        _relLum(rgb) {
            const lin = (c) => {
                const v = c / 255;
                return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
            };
            return 0.2126 * lin(rgb.r) + 0.7152 * lin(rgb.g) + 0.0722 * lin(rgb.b);
        }

        _contrastRatio(rgb1, rgb2) {
            const l1 = this._relLum(rgb1);
            const l2 = this._relLum(rgb2);
            return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
        }

        _adaptColorForDark(color, role, surfaceColor = null) {
            if (!color || typeof color !== 'string') return color;
            const cacheKey = `${role}|${color}|${surfaceColor || ''}`;
            if (!this._darkColorCache) this._darkColorCache = new Map();
            if (this._darkColorCache.has(cacheKey)) return this._darkColorCache.get(cacheKey);

            const rgb = this._parseCssColorToRgb(color);
            if (!rgb) return color;
            const { h, s, l, chroma } = this._rgbToHsl(rgb.r, rgb.g, rgb.b);
            let result = color;

            if (role === 'bg') {
                if (l <= 0.42) {
                    result = color;
                } else if (chroma <= 0.045) {
                    if (l >= 0.985) result = '#1a1a18';
                    else if (l >= 0.72) result = '#27292d';
                    else result = this._hslToHex(h, Math.min(s, 0.08), 0.20 + (0.72 - l) * 0.22);
                } else if (l > 0.55) {
                    const targetL = 0.155 + Math.max(0, 1 - l) * 0.08;
                    const targetS = Math.min(0.42, Math.max(0.28, s * 0.72));
                    result = this._hslToHex(h, targetS, targetL);
                } else {
                    result = this._hslToHex(h, Math.min(0.48, s * 0.85), Math.min(0.36, l * 0.65));
                }
            } else if (role === 'border') {
                if (chroma <= 0.12) {
                    if (l >= 0.70) result = '#36383d';
                    else if (l >= 0.45) result = '#45484f';
                    else if (l <= 0.18) result = '#45484f';
                } else if (l > 0.65) {
                    result = this._hslToHex(h, Math.min(0.36, s * 0.65), 0.36);
                }
            } else if (role === 'fg') {
                const surfRgb = this._parseCssColorToRgb(surfaceColor) || { r: 24, g: 24, b: 23 };
                const surfLum = this._relLum(surfRgb);
                if (surfLum < 0.25) {
                    const ratio = this._contrastRatio(rgb, surfRgb);
                    if (ratio >= 4.5) {
                        result = (l >= 0.98 && chroma <= 0.02) ? '#f1f5f9' : color;
                    } else if (chroma <= 0.15) {
                        result = l < 0.25 ? '#f3f2ee' : '#c8c6be';
                    } else {
                        const isCoolOrRed = (h <= 25 || h >= 335 || (h >= 200 && h <= 265));
                        const targetL = isCoolOrRed ? 0.75 : 0.71;
                        const targetS = Math.min(0.70, Math.max(0.48, s * 0.85));
                        result = this._hslToHex(h, targetS, targetL);
                    }
                }
            }

            if (this._darkColorCache.size > 512) this._darkColorCache.clear();
            this._darkColorCache.set(cacheKey, result);
            return result;
        }

        getThemeColors() {
            const theme = document.body.getAttribute('data-theme') || 'light';
            const themes = {
                light: {
                    name: '雾凇白',
                    primary: '#1d56c8',
                    light: '#e8f0fe',
                    ramp: ['#f7f9fb', '#e8f0fe', '#b3cdf8', '#1d56c8', '#1644a3', '#0d1b2a']
                },
                dark: {
                    name: '无尽暗',
                    primary: '#5e81ac',
                    light: '#30302c',
                    ramp: ['#262624', '#30302c', '#455466', '#5e81ac', '#88a8cf', '#ebeae6']
                },
                blue: {
                    name: '迷雾蓝',
                    primary: '#2d64b8',
                    light: '#e2ecf8',
                    ramp: ['#edf3fa', '#e2ecf8', '#b0c9ea', '#2d64b8', '#23529b', '#10243d']
                },
                yellow: {
                    name: '秋意黄',
                    primary: '#9e6b20',
                    light: '#f3e8d2',
                    ramp: ['#f8f2e4', '#f3e8d2', '#dbc192', '#9e6b20', '#845716', '#322618']
                },
                green: {
                    name: '听竹绿',
                    primary: '#287852',
                    light: '#dfefe5',
                    ramp: ['#ecf5ef', '#dfefe5', '#a5cfb8', '#287852', '#1f6343', '#142c20']
                },
                pink: {
                    name: '初见粉',
                    primary: '#b94e74',
                    light: '#f5e1e9',
                    ramp: ['#f8eef2', '#f5e1e9', '#dfa8be', '#b94e74', '#9f3d60', '#3a1b28']
                },
                purple: {
                    name: '暮山紫',
                    primary: '#7450a8',
                    light: '#eae2f5',
                    ramp: ['#f3eef9', '#eae2f5', '#c5b1e2', '#7450a8', '#603f91', '#291b3d']
                },
                orange: {
                    name: '灯火橙',
                    primary: '#ba5830',
                    light: '#f5e4d7',
                    ramp: ['#f9f0e8', '#f5e4d7', '#dfb496', '#ba5830', '#9e4724', '#362116']
                }
            };
            if (theme === 'custom') {
                const bodyStyle = (typeof window !== 'undefined' && window.getComputedStyle && document.body)
                    ? window.getComputedStyle(document.body)
                    : null;
                const primary = (bodyStyle?.getPropertyValue('--btn-bg') || '#2b5fa8').trim() || '#2b5fa8';
                const light = (bodyStyle?.getPropertyValue('--panel-bg') || '#f2f6fa').trim() || '#f2f6fa';
                const border = (bodyStyle?.getPropertyValue('--border-color') || '#d8e3ee').trim() || '#d8e3ee';
                const deep = (bodyStyle?.getPropertyValue('--text-color') || '#102338').trim() || '#102338';
                return {
                    name: '自定义',
                    primary,
                    light,
                    ramp: [light, border, primary, primary, deep, deep]
                };
            }
            return themes[theme] || themes.blue;
        }

        getMergeAt(sheet, r, c) {
            return sheet ? sheet.getMergeAt(r, c) : null;
        }

        isRangeMerged(sheet, minR, maxR, minC, maxC) {
            if (!sheet?.config?.merge) return false;
            for (const key of Object.keys(sheet.config.merge)) {
                const m = sheet.config.merge[key];
                const mMaxR = m.r + m.rs - 1;
                const mMaxC = m.c + m.cs - 1;
                if (m.r <= maxR && mMaxR >= minR && m.c <= maxC && mMaxC >= minC) {
                    return true;
                }
            }
            return false;
        }

        expandSelectionToMerges(sheet, sel) {
            if (!sheet?.config?.merge) return sel;
            let minR = Math.min(sel.r0, sel.r1);
            let maxR = Math.max(sel.r0, sel.r1);
            let minC = Math.min(sel.c0, sel.c1);
            let maxC = Math.max(sel.c0, sel.c1);

            let expanded = true;
            while (expanded) {
                expanded = false;
                for (const key of Object.keys(sheet.config.merge)) {
                    const m = sheet.config.merge[key];
                    const mMaxR = m.r + m.rs - 1;
                    const mMaxC = m.c + m.cs - 1;
                    if (m.r <= maxR && mMaxR >= minR && m.c <= maxC && mMaxC >= minC) {
                        if (m.r < minR) { minR = m.r; expanded = true; }
                        if (mMaxR > maxR) { maxR = mMaxR; expanded = true; }
                        if (m.c < minC) { minC = m.c; expanded = true; }
                        if (mMaxC > maxC) { maxC = mMaxC; expanded = true; }
                    }
                }
            }

            return {
                ...sel,
                r0: minR,
                r1: maxR,
                c0: minC,
                c1: maxC
            };
        }

        _getFrozenMetrics(sheet = this.getActiveSheet()) {
            const frozen = sheet?.frozen;
            const type = String(frozen?.type || '').toLowerCase();
            if (!frozen || type === 'cancel' || type === 'none') {
                return { hasFrozenRow: false, hasFrozenCol: false, frozenRowEnd: -1, frozenColEnd: -1, frozenHeight: 0, frozenWidth: 0 };
            }
            const hasFrozenRow = type === 'row' || type === 'both' || type === 'rangerow' || type === 'range_row' || type === 'rangeboth' || type === 'range_both';
            const hasFrozenCol = type === 'col' || type === 'column' || type === 'both' || type === 'rangecolumn' || type === 'range_col' || type === 'rangeboth' || type === 'range_both';
            const rawRF = frozen.range?.row_focus;
            const rawCF = frozen.range?.column_focus;
            const frozenRowEnd = hasFrozenRow ? Math.max(0, Math.min(sheet.rowCount - 1, Number.isFinite(Number(rawRF)) ? Number(rawRF) : 0)) : -1;
            const frozenColEnd = hasFrozenCol ? Math.max(0, Math.min(sheet.colCount - 1, Number.isFinite(Number(rawCF)) ? Number(rawCF) : 0)) : -1;
            let frozenHeight = 0;
            for (let r = 0; r <= frozenRowEnd; r++) frozenHeight += this.getRowHeight(r, sheet);
            let frozenWidth = 0;
            for (let c = 0; c <= frozenColEnd; c++) frozenWidth += this.getColWidth(c, sheet);
            return { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd, frozenHeight, frozenWidth };
        }

        getCellRect(rowIdx, colIdx, sheet = this.getActiveSheet()) {
            if (!sheet) return { left: 0, top: 0, width: 0, height: 0 };
            const headerH = this.getHeaderRowHeight();
            const headerW = this.getHeaderColWidth();
            const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd } = this._getFrozenMetrics(sheet);

            const m = this.getMergeAt(sheet, rowIdx, colIdx);
            if (m) {
                const left = this.getColLeft(m.c, sheet) + headerW - ((hasFrozenCol && m.c <= frozenColEnd) ? 0 : this.scrollLeft);
                const top = this.getRowTop(m.r, sheet) + headerH - ((hasFrozenRow && m.r <= frozenRowEnd) ? 0 : this.scrollTop);
                let width = 0, height = 0;
                for (let c = m.c; c < m.c + m.cs; c++) width += this.getColWidth(c, sheet);
                for (let r = m.r; r < m.r + m.rs; r++) height += this.getRowHeight(r, sheet);
                return { left, top, width, height, isMerged: true, merge: m };
            }
            const left = this.getColLeft(colIdx, sheet) + headerW - ((hasFrozenCol && colIdx <= frozenColEnd) ? 0 : this.scrollLeft);
            const top = this.getRowTop(rowIdx, sheet) + headerH - ((hasFrozenRow && rowIdx <= frozenRowEnd) ? 0 : this.scrollTop);
            const width = this.getColWidth(colIdx, sheet);
            const height = this.getRowHeight(rowIdx, sheet);
            return { left, top, width, height, isMerged: false };
        }

        hitTest(x, y) {
            const sheet = this.getActiveSheet();
            if (!sheet) return null;

            const headerH = this.getHeaderRowHeight();
            const headerW = this.getHeaderColWidth();
            const inColHeader = y >= 0 && y <= headerH && x > headerW;
            const inRowHeader = x >= 0 && x <= headerW && y > headerH;
            const inCorner = x <= headerW && y <= headerH;

            if (inCorner) return { type: 'corner' };

            const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd, frozenHeight, frozenWidth } = this._getFrozenMetrics(sheet);

            let hitC = -1;
            const inFrozenCol = hasFrozenCol && x > headerW && x <= headerW + frozenWidth;
            if (inFrozenCol) {
                let curX = 0;
                const localX = x - headerW;
                for (let c = 0; c <= frozenColEnd; c++) {
                    const w = this.getColWidth(c, sheet);
                    if (localX >= curX && localX < curX + w) {
                        hitC = c;
                        break;
                    }
                    curX += w;
                }
            } else {
                const targetX = x - headerW + this.scrollLeft;
                let curX = 0;
                for (let c = 0; c < sheet.colCount; c++) {
                    const w = this.getColWidth(c, sheet);
                    if (targetX >= curX && targetX < curX + w) {
                        hitC = c;
                        break;
                    }
                    curX += w;
                }
            }

            let hitR = -1;
            const inFrozenRow = hasFrozenRow && y > headerH && y <= headerH + frozenHeight;
            if (inFrozenRow) {
                let curY = 0;
                const localY = y - headerH;
                for (let r = 0; r <= frozenRowEnd; r++) {
                    const h = this.getRowHeight(r, sheet);
                    if (h <= 0) continue;
                    if (localY >= curY && localY < curY + h) {
                        hitR = r;
                        break;
                    }
                    curY += h;
                }
            } else {
                const targetY = y - headerH + this.scrollTop;
                let curY = 0;
                for (let r = 0; r < sheet.rowCount; r++) {
                    const h = this.getRowHeight(r, sheet);
                    if (h <= 0) continue;
                    if (targetY >= curY && targetY < curY + h) {
                        hitR = r;
                        break;
                    }
                    curY += h;
                }
            }

            if (inColHeader) return { type: 'col-header', c: hitC, x: inFrozenCol ? (x - headerW) : (x - headerW + this.scrollLeft) };
            if (inRowHeader) return { type: 'row-header', r: hitR, y: inFrozenRow ? (y - headerH) : (y - headerH + this.scrollTop) };
            if (hitR >= 0 && hitC >= 0) return { type: 'cell', r: hitR, c: hitC };

            return null;
        }

        // 鼠标越界或落入标头时钳位至有效单元格坐标，保证拖选与填充柄不中断
        getCellAtCoords(x, y, sheet = this.getActiveSheet()) {
            if (!sheet) return { r: 0, c: 0 };
            const headerH = this.getHeaderRowHeight();
            const headerW = this.getHeaderColWidth();
            const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd, frozenHeight, frozenWidth } = this._getFrozenMetrics(sheet);

            let c = 0;
            if (x <= headerW) {
                c = 0;
            } else if (hasFrozenCol && x <= headerW + frozenWidth) {
                const localX = x - headerW;
                let curX = 0;
                for (let col = 0; col <= frozenColEnd; col++) {
                    const w = this.getColWidth(col, sheet);
                    if (localX < curX + w) {
                        c = col;
                        break;
                    }
                    curX += w;
                    c = col;
                }
            } else {
                const targetX = x - headerW + this.scrollLeft;
                let curX = 0;
                let found = false;
                for (let col = 0; col < sheet.colCount; col++) {
                    const w = this.getColWidth(col, sheet);
                    if (targetX < curX + w) {
                        c = col;
                        found = true;
                        break;
                    }
                    curX += w;
                }
                if (!found) c = Math.max(0, sheet.colCount - 1);
            }

            let r = 0;
            if (y <= headerH) {
                r = 0;
            } else if (hasFrozenRow && y <= headerH + frozenHeight) {
                const localY = y - headerH;
                let curY = 0;
                for (let row = 0; row <= frozenRowEnd; row++) {
                    const h = this.getRowHeight(row, sheet);
                    if (h <= 0) continue;
                    if (localY < curY + h) {
                        r = row;
                        break;
                    }
                    curY += h;
                    r = row;
                }
            } else {
                const targetY = y - headerH + this.scrollTop;
                let curY = 0;
                let found = false;
                for (let row = 0; row < sheet.rowCount; row++) {
                    const h = this.getRowHeight(row, sheet);
                    if (h <= 0) continue;
                    if (targetY < curY + h) {
                        r = row;
                        found = true;
                        break;
                    }
                    curY += h;
                }
                if (!found) r = Math.max(0, sheet.rowCount - 1);
            }

            return { r, c };
        }

        scrollCellIntoView(r, c) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const headerH = this.getHeaderRowHeight();
            const headerW = this.getHeaderColWidth();
            const rect = this.canvas.getBoundingClientRect();
            const viewW = Math.max(100, rect.width - headerW);
            const viewH = Math.max(100, rect.height - headerH);

            const { frozenRowEnd, frozenColEnd, frozenHeight, frozenWidth } = this._getFrozenMetrics(sheet);
            const freezeOffsetX = frozenColEnd >= 0 ? frozenWidth : 0;
            const freezeOffsetY = frozenRowEnd >= 0 ? frozenHeight : 0;

            const cellTop = this.getRowTop(r, sheet);
            const cellH = this.getRowHeight(r, sheet);
            const cellLeft = this.getColLeft(c, sheet);
            const cellW = this.getColWidth(c, sheet);

            let changed = false;
            if (r > frozenRowEnd) {
                if (cellTop < this.scrollTop + freezeOffsetY) {
                    this.scrollTop = Math.max(0, cellTop - freezeOffsetY);
                    changed = true;
                } else if (cellTop + cellH > this.scrollTop + viewH) {
                    this.scrollTop = Math.max(0, cellTop + cellH - viewH);
                    changed = true;
                }
            }

            if (c > frozenColEnd) {
                if (cellLeft < this.scrollLeft + freezeOffsetX) {
                    this.scrollLeft = Math.max(0, cellLeft - freezeOffsetX);
                    changed = true;
                } else if (cellLeft + cellW > this.scrollLeft + viewW) {
                    this.scrollLeft = Math.max(0, cellLeft + cellW - viewW);
                    changed = true;
                }
            }

            if (changed) {
                if (this.scrollX) this.scrollX.scrollLeft = this.scrollLeft;
                if (this.scrollY) this.scrollY.scrollTop = this.scrollTop;
                this.render();
            }
        }

        autoFitColumn(colIdx, targetSheet = null, skipSnapshot = false) {
            const sheet = targetSheet || this.getActiveSheet();
            if (!sheet || colIdx < 0 || colIdx >= sheet.colCount) return;
            const ctx = this.ctx;
            let maxTextWidth = 36;
            if (ctx) ctx.save();
            const defaultFontSize = sheet.defaultFontSize || 11;
            const defaultFontFamily = sheet.defaultFontFamily || 'Arial, "Segoe UI", sans-serif';
            for (let r = 0; r < sheet.rowCount; r++) {
                const cell = sheet.data?.[r]?.[colIdx];
                if (!cell) continue;
                const text = (cell.m !== undefined && cell.m !== null) ? String(cell.m) : ((cell.v !== undefined && cell.v !== null) ? String(cell.v) : '');
                if (!text) continue;
                const fontSize = cell.fs || defaultFontSize;
                const fontFamily = cell.ff || defaultFontFamily;
                const bold = cell.bl ? 'bold ' : '';
                const italic = cell.it ? 'italic ' : '';
                if (ctx) ctx.font = `${italic}${bold}${fontSize}pt ${fontFamily}`;
                const lines = text.split('\n');
                for (const line of lines) {
                    const w = ctx ? ctx.measureText(line).width : line.length * fontSize * 0.75;
                    if (w > maxTextWidth) maxTextWidth = w;
                }
            }
            if (ctx) ctx.restore();
            const fittedWidth = Math.min(800, Math.max(36, Math.round(maxTextWidth + 18)));
            if (!skipSnapshot) this.takeSnapshot();
            sheet.setColWidth(colIdx, fittedWidth);
            if (!skipSnapshot) {
                this.render();
                if (this.hook?.updated) this.hook.updated();
            }
        }

        autoFitRow(rowIdx, targetSheet = null, skipSnapshot = false) {
            const sheet = targetSheet || this.getActiveSheet();
            if (!sheet || rowIdx < 0 || rowIdx >= sheet.rowCount) return;
            let maxH = sheet.defaultRowHeight || 20;
            const defaultFontSize = sheet.defaultFontSize || 11;
            for (let c = 0; c < sheet.colCount; c++) {
                const cell = sheet.data?.[rowIdx]?.[c];
                if (!cell) continue;
                const text = (cell.m !== undefined && cell.m !== null) ? String(cell.m) : ((cell.v !== undefined && cell.v !== null) ? String(cell.v) : '');
                if (!text) continue;
                const fontSize = cell.fs || defaultFontSize;
                const lineH = Math.round(fontSize * 1.35) + 4;
                const lineCount = text.split('\n').length;
                const h = lineCount * lineH + 6;
                if (h > maxH) maxH = h;
            }
            if (!skipSnapshot) this.takeSnapshot();
            sheet.setRowHeight(rowIdx, Math.min(400, Math.max(18, maxH)));
            if (!skipSnapshot) {
                this.render();
                if (this.hook?.updated) this.hook.updated();
            }
        }

        autoFit(type = 'col', indexOrRange = null, setting = {}) {
            let rawType = String(type || 'col').trim();
            let t = rawType.toLowerCase();
            if (!['col', 'column', 'row', 'both'].includes(t)) {
                // Support shorthand autoFit('A1:C5') or autoFit(0)
                if (indexOrRange && typeof indexOrRange === 'object' && !Array.isArray(indexOrRange) && !indexOrRange.row && !indexOrRange.column) {
                    setting = indexOrRange;
                }
                indexOrRange = type;
                t = 'col';
            }

            const sheet = this.resolveSheet(setting?.sheet || setting?.order) || this.getActiveSheet();
            if (!sheet) return false;
            this.takeSnapshot();

            let parsedRange = null;
            if (typeof indexOrRange === 'string') {
                const s = indexOrRange.trim();
                const colSpanMatch = s.match(/^([A-Za-z]{1,3})\s*:\s*([A-Za-z]{1,3})$/);
                if (colSpanMatch) {
                    const c0 = colLetterToIdx(colSpanMatch[1]);
                    const c1 = colLetterToIdx(colSpanMatch[2]);
                    parsedRange = { row: [0, Math.max(0, sheet.rowCount - 1)], column: [Math.min(c0, c1), Math.max(c0, c1)] };
                } else if (/^[A-Za-z]{1,3}$/.test(s)) {
                    const cIdx = colLetterToIdx(s);
                    parsedRange = { row: [0, Math.max(0, sheet.rowCount - 1)], column: [cIdx, cIdx] };
                } else {
                    parsedRange = parseA1(s);
                }
            }

            if (t === 'col' || t === 'column' || t === 'both') {
                let startC = 0, endC = sheet.colCount - 1;
                if (typeof indexOrRange === 'number') {
                    startC = indexOrRange;
                    endC = indexOrRange;
                } else if (parsedRange) {
                    startC = parsedRange.column[0];
                    endC = parsedRange.column[1];
                } else if (indexOrRange && typeof indexOrRange === 'object') {
                    if (Array.isArray(indexOrRange.column)) {
                        startC = indexOrRange.column[0];
                        endC = indexOrRange.column[1];
                    } else if (Array.isArray(indexOrRange)) {
                        startC = indexOrRange[0];
                        endC = indexOrRange[1];
                    }
                } else if (indexOrRange === null || indexOrRange === undefined) {
                    const bounds = sheet.getDataBounds();
                    endC = Math.min(sheet.colCount - 1, bounds.hasData ? bounds.maxC : 0);
                }
                for (let c = Math.max(0, startC); c <= Math.min(sheet.colCount - 1, endC); c++) {
                    this.autoFitColumn(c, sheet, true);
                }
            }

            if (t === 'row' || t === 'both') {
                const bounds = sheet.getDataBounds();
                let startR = 0, endR = Math.min(sheet.rowCount - 1, bounds.hasData ? bounds.maxR : 0);
                if (typeof indexOrRange === 'number') {
                    startR = indexOrRange;
                    endR = indexOrRange;
                } else if (parsedRange) {
                    startR = parsedRange.row[0];
                    endR = parsedRange.row[1];
                } else if (indexOrRange && typeof indexOrRange === 'object' && Array.isArray(indexOrRange.row)) {
                    startR = indexOrRange.row[0];
                    endR = indexOrRange.row[1];
                }
                for (let r = Math.max(0, startR); r <= Math.min(sheet.rowCount - 1, endR); r++) {
                    this.autoFitRow(r, sheet, true);
                }
            }
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
            return true;
        }

        _startEdgeAutoScroll(clientX, clientY) {
            this._lastMouseX = clientX;
            this._lastMouseY = clientY;
            if (this._edgeScrollRaf) return;

            const tick = () => {
                if (!this.selection?.isSelecting && !this.isAutofilling) {
                    this._stopEdgeAutoScroll();
                    return;
                }
                const rect = this.canvas.getBoundingClientRect();
                const x = this._lastMouseX - rect.left;
                const y = this._lastMouseY - rect.top;
                const headerH = this.getHeaderRowHeight();
                const headerW = this.getHeaderColWidth();
                const maxSpeed = 25;

                let vx = 0;
                if (x > rect.width - 30) {
                    vx = Math.min(maxSpeed, Math.max(4, Math.round((x - (rect.width - 30)) * 0.5) + 4));
                } else if (x < headerW + 30 && this.scrollLeft > 0) {
                    vx = -Math.min(maxSpeed, Math.max(4, Math.round(((headerW + 30) - x) * 0.5) + 4));
                }

                let vy = 0;
                if (y > rect.height - 30) {
                    vy = Math.min(maxSpeed, Math.max(4, Math.round((y - (rect.height - 30)) * 0.5) + 4));
                } else if (y < headerH + 30 && this.scrollTop > 0) {
                    vy = -Math.min(maxSpeed, Math.max(4, Math.round(((headerH + 30) - y) * 0.5) + 4));
                }

                if (vx !== 0 || vy !== 0) {
                    this.scrollLeft = Math.max(0, this.scrollLeft + vx);
                    this.scrollTop = Math.max(0, this.scrollTop + vy);
                    if (this.scrollX) this.scrollX.scrollLeft = this.scrollLeft;
                    if (this.scrollY) this.scrollY.scrollTop = this.scrollTop;

                    if (this.isAutofilling) {
                        this._updateAutofillDrag(this._lastMouseX, this._lastMouseY);
                    } else if (this.selection?.isSelecting) {
                        this._updateSelectionDrag(this._lastMouseX, this._lastMouseY);
                    }
                    this.render();
                }

                this._edgeScrollRaf = requestAnimationFrame(tick);
            };

            this._edgeScrollRaf = requestAnimationFrame(tick);
        }

        _stopEdgeAutoScroll() {
            if (this._edgeScrollRaf) {
                cancelAnimationFrame(this._edgeScrollRaf);
                this._edgeScrollRaf = null;
            }
        }

        _updateSelectionDrag(clientX, clientY) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const rect = this.canvas.getBoundingClientRect();
            const x = clientX - rect.left;
            const y = clientY - rect.top;
            const head = this.getCellAtCoords(x, y, sheet);
            const anchor = this.selectionAnchor || { r: this.selection.activeR ?? 0, c: this.selection.activeC ?? 0 };

            if (this.selectionHeaderDrag === 'col') {
                this.selection.r0 = 0;
                this.selection.r1 = sheet.rowCount - 1;
                this.selection.c0 = Math.min(anchor.c, head.c);
                this.selection.c1 = Math.max(anchor.c, head.c);
                this.selection.activeR = 0;
                this.selection.activeC = anchor.c;
            } else if (this.selectionHeaderDrag === 'row') {
                this.selection.r0 = Math.min(anchor.r, head.r);
                this.selection.r1 = Math.max(anchor.r, head.r);
                this.selection.c0 = 0;
                this.selection.c1 = sheet.colCount - 1;
                this.selection.activeR = anchor.r;
                this.selection.activeC = 0;
            } else {
                const rawR0 = Math.min(anchor.r, head.r);
                const rawR1 = Math.max(anchor.r, head.r);
                const rawC0 = Math.min(anchor.c, head.c);
                const rawC1 = Math.max(anchor.c, head.c);
                const exp = this.expandSelectionToMerges(sheet, { r0: rawR0, r1: rawR1, c0: rawC0, c1: rawC1 });
                this.selection.r0 = exp.r0;
                this.selection.r1 = exp.r1;
                this.selection.c0 = exp.c0;
                this.selection.c1 = exp.c1;
                this.selection.activeR = anchor.r;
                this.selection.activeC = anchor.c;
            }
            this.render();
            this._onSelectionChange();
        }

        // 填充柄拖拽锁定单一主轴（垂直或水平），防止斜向发散
        _updateAutofillDrag(clientX, clientY) {
            const sheet = this.getActiveSheet();
            if (!sheet || !this.autofillSource) return;
            const rect = this.canvas.getBoundingClientRect();
            const x = clientX - rect.left;
            const y = clientY - rect.top;
            const head = this.getCellAtCoords(x, y, sheet);
            const src = this.autofillSource;

            const dDown = head.r - src.r1;
            const dUp = src.r0 - head.r;
            const dRight = head.c - src.c1;
            const dLeft = src.c0 - head.c;

            const maxV = Math.max(dDown, dUp);
            const maxH = Math.max(dRight, dLeft);

            let dir = null;
            let tgt = { ...src };

            if (maxV >= maxH && maxV > 0) {
                if (dDown >= dUp) {
                    dir = 'down';
                    tgt = { r0: src.r0, r1: Math.max(src.r1, head.r), c0: src.c0, c1: src.c1 };
                } else {
                    dir = 'up';
                    tgt = { r0: Math.min(src.r0, head.r), r1: src.r1, c0: src.c0, c1: src.c1 };
                }
            } else if (maxH > 0) {
                if (dRight >= dLeft) {
                    dir = 'right';
                    tgt = { r0: src.r0, r1: src.r1, c0: src.c0, c1: Math.max(src.c1, head.c) };
                } else {
                    dir = 'left';
                    tgt = { r0: src.r0, r1: src.r1, c0: Math.min(src.c0, head.c), c1: src.c1 };
                }
            }

            this.autofillDirection = dir;
            this.autofillTarget = tgt;
            this.render();
        }

        _shiftFormula(formula, deltaR, deltaC) {
            if (!formula || typeof formula !== 'string' || !formula.startsWith('=')) return formula;
            return formula.replace(/(^|[^A-Za-z0-9_$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_]|\s*\()/g, (m, prefix, colLock, colLetters, rowLock, rowDigits) => {
                let newCol = colLetters;
                let newRow = parseInt(rowDigits, 10);
                if (!colLock && deltaC !== 0) {
                    const curC = colLetterToIdx(colLetters);
                    newCol = colIdxToLetter(Math.max(0, curC + deltaC));
                }
                if (!rowLock && deltaR !== 0) {
                    newRow = Math.max(1, newRow + deltaR);
                }
                return `${prefix}${colLock}${newCol}${rowLock}${newRow}`;
            });
        }

        _extrapolateSeries(sourceValues, count, dir = 'forward') {
            const n = sourceValues.length;
            if (n === 0 || count <= 0) return [];

            const areAllNumbers = sourceValues.every(v => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v))));
            if (areAllNumbers) {
                const nums = sourceValues.map(v => Number(v));
                let step = 1;
                if (nums.length >= 2) {
                    step = (nums[nums.length - 1] - nums[0]) / (nums.length - 1);
                }
                const results = [];
                const baseNum = dir === 'forward' ? nums[nums.length - 1] : nums[0];
                const mult = dir === 'forward' ? 1 : -1;
                const isInt = nums.every(num => Number.isInteger(num)) && Number.isInteger(step);
                for (let i = 1; i <= count; i++) {
                    const nextVal = baseNum + mult * step * i;
                    results.push(isInt ? Math.round(nextVal) : Number(nextVal.toFixed(6)));
                }
                return results;
            }

            const digitMatch = sourceValues.map(v => {
                if (typeof v !== 'string') return null;
                const m = v.match(/^(.*?)(\d+)(\D*)$/);
                return m ? { prefix: m[1], numStr: m[2], num: parseInt(m[2], 10), suffix: m[3] } : null;
            });
            if (digitMatch.every(Boolean)) {
                const first = digitMatch[0];
                const allSameFixes = digitMatch.every(d => d.prefix === first.prefix && d.suffix === first.suffix);
                if (allSameFixes) {
                    const nums = digitMatch.map(d => d.num);
                    let step = 1;
                    if (nums.length >= 2) {
                        step = (nums[nums.length - 1] - nums[0]) / (nums.length - 1);
                    }
                    const baseNum = dir === 'forward' ? nums[nums.length - 1] : nums[0];
                    const mult = dir === 'forward' ? 1 : -1;
                    const padLen = first.numStr.length;
                    const results = [];
                    for (let i = 1; i <= count; i++) {
                        const nextNum = Math.max(0, Math.round(baseNum + mult * step * i));
                        const formattedNum = first.numStr.startsWith('0') && padLen > 1 ? String(nextNum).padStart(padLen, '0') : String(nextNum);
                        results.push(`${first.prefix}${formattedNum}${first.suffix}`);
                    }
                    return results;
                }
            }

            const dateMatch = sourceValues.map(v => {
                if (typeof v !== 'string') return null;
                const d = new Date(v);
                return (!isNaN(d.getTime()) && /^\d{4}[-/]\d{1,2}[-/]\d{1,2}$/.test(v.trim())) ? d : null;
            });
            if (dateMatch.every(Boolean)) {
                const times = dateMatch.map(d => d.getTime());
                let dayStep = 86400000;
                if (times.length >= 2) {
                    dayStep = Math.round((times[times.length - 1] - times[0]) / (times.length - 1));
                }
                const baseTime = dir === 'forward' ? times[times.length - 1] : times[0];
                const mult = dir === 'forward' ? 1 : -1;
                const isSlash = String(sourceValues[0]).includes('/');
                const results = [];
                for (let i = 1; i <= count; i++) {
                    const nd = new Date(baseTime + mult * dayStep * i);
                    const y = nd.getFullYear();
                    const m = String(nd.getMonth() + 1).padStart(2, '0');
                    const d = String(nd.getDate()).padStart(2, '0');
                    results.push(isSlash ? `${y}/${m}/${d}` : `${y}-${m}-${d}`);
                }
                return results;
            }

            const results = [];
            for (let i = 0; i < count; i++) {
                const idx = dir === 'forward' ? (i % n) : ((n - 1 - (i % n)) % n);
                results.push(sourceValues[idx]);
            }
            return results;
        }

        _getAutofillAxisSpec(src, tgt, direction) {
            const isVertical = direction === 'down' || direction === 'up';
            const isForward = direction === 'down' || direction === 'right';
            const span = isVertical ? (src.r1 - src.r0 + 1) : (src.c1 - src.c0 + 1);
            const count = direction === 'down' ? (tgt.r1 - src.r1)
                : direction === 'up' ? (src.r0 - tgt.r0)
                    : direction === 'right' ? (tgt.c1 - src.c1)
                        : (src.c0 - tgt.c0);
            return { isVertical, isForward, span, count };
        }

        _getAutofillPreviewText(src, tgt, direction) {
            const sheet = this.getActiveSheet();
            if (!sheet || !direction) return null;
            const { isVertical, isForward, span, count } = this._getAutofillAxisSpec(src, tgt, direction);
            if (count <= 0) return null;

            const lineCells = [];
            if (isVertical) {
                for (let r = src.r0; r <= src.r1; r++) lineCells.push(sheet.getCell(r, tgt.c1));
            } else {
                for (let c = src.c0; c <= src.c1; c++) lineCells.push(sheet.getCell(tgt.r1, c));
            }

            if (lineCells.some(cell => cell?.f)) {
                const srcIdx = isForward ? ((count - 1) % span) : ((span - 1) - ((count - 1) % span));
                const srcCell = lineCells[srcIdx];
                if (!srcCell?.f) return srcCell?.m ?? srcCell?.v ?? '';
                const delta = isVertical
                    ? ((isForward ? tgt.r1 : tgt.r0) - (src.r0 + srcIdx))
                    : ((isForward ? tgt.c1 : tgt.c0) - (src.c0 + srcIdx));
                return this._shiftFormula(srcCell.f, isVertical ? delta : 0, isVertical ? 0 : delta);
            }

            const extrapolated = this._extrapolateSeries(lineCells.map(cell => cell?.v ?? ''), count, isForward ? 'forward' : 'backward');
            return extrapolated.length > 0 ? extrapolated[extrapolated.length - 1] : null;
        }

        _applyAutofill(src, tgt, direction) {
            const sheet = this.getActiveSheet();
            if (!sheet || !direction) return;

            this.takeSnapshot();
            const copyProps = ['bg', 'fc', 'ff', 'fs', 'bl', 'it', 'un', 'cl', 'ht', 'vt', 'tb', 'ct'];
            const cloneCellStyle = (srcCell) => {
                const style = {};
                if (!srcCell) return style;
                for (const p of copyProps) {
                    if (srcCell[p] !== undefined) style[p] = srcCell[p];
                }
                return style;
            };

            const { isVertical, isForward, span, count } = this._getAutofillAxisSpec(src, tgt, direction);
            if (count <= 0) return;

            const orthoStart = isVertical ? src.c0 : src.r0;
            const orthoEnd = isVertical ? src.c1 : src.r1;
            const mainStart = isVertical ? src.r0 : src.c0;
            const mainEnd = isVertical ? src.r1 : src.c1;

            for (let ortho = orthoStart; ortho <= orthoEnd; ortho++) {
                const srcCells = [];
                for (let idx = mainStart; idx <= mainEnd; idx++) {
                    srcCells.push(isVertical ? sheet.getCell(idx, ortho) : sheet.getCell(ortho, idx));
                }
                const hasFormula = srcCells.some(cell => cell?.f);
                const extrapolated = hasFormula ? null : this._extrapolateSeries(srcCells.map(c => c?.v ?? ''), count, isForward ? 'forward' : 'backward');

                for (let step = 1; step <= count; step++) {
                    const targetCoord = isForward ? (mainEnd + step) : (mainStart - step);
                    const srcIdx = isForward ? ((step - 1) % span) : ((span - 1) - ((step - 1) % span));
                    const srcCell = srcCells[srcIdx];
                    const style = cloneCellStyle(srcCell);
                    const rDst = isVertical ? targetCoord : ortho;
                    const cDst = isVertical ? ortho : targetCoord;

                    if (hasFormula) {
                        if (srcCell?.f) {
                            const delta = targetCoord - (mainStart + srcIdx);
                            const newF = this._shiftFormula(srcCell.f, isVertical ? delta : 0, isVertical ? 0 : delta);
                            sheet.setCell(rDst, cDst, { ...style, f: newF, v: null, m: '' });
                        } else {
                            sheet.setCell(rDst, cDst, { ...style, v: srcCell?.v ?? null, m: srcCell?.m ?? '' });
                        }
                    } else {
                        const val = extrapolated[step - 1];
                        const m = (style.ct && typeof formatCellDisplay === 'function') ? formatCellDisplay(val, style.ct) : String(val ?? '');
                        sheet.setCell(rDst, cDst, { ...style, v: val, m });
                    }
                }
            }
        }

        // --- Canvas 虚拟网格渲染 ---
        render(sync = false) {
            if (sync) {
                if (this.rafId) {
                    cancelAnimationFrame(this.rafId);
                    this.rafId = 0;
                }
                this._renderInternal();
                return;
            }
            if (this.rafId) return;
            this.rafId = requestAnimationFrame(() => this._renderInternal());
        }

        _evaluateCondFormat(sheet, r, c, cell) {
            if (!sheet?.conditionFormat || sheet.conditionFormat.length === 0) return null;
            let bgColor = null;
            let textColor = null;
            let dataBar = null;

            const lerpHex = (c1, c2, t) => {
                const p = Math.max(0, Math.min(1, t));
                const n1 = parseInt(c1.slice(1), 16);
                const n2 = parseInt(c2.slice(1), 16);
                const rCh = Math.round(((n1 >> 16) & 255) + (((n2 >> 16) & 255) - ((n1 >> 16) & 255)) * p);
                const gCh = Math.round(((n1 >> 8) & 255) + (((n2 >> 8) & 255) - ((n1 >> 8) & 255)) * p);
                const bCh = Math.round((n1 & 255) + ((n2 & 255) - (n1 & 255)) * p);
                return '#' + ((1 << 24) | (rCh << 16) | (gCh << 8) | bCh).toString(16).slice(1);
            };

            const collectRangeNumbers = (ranges) => {
                const nums = [];
                for (const rng of ranges) {
                    if (!rng?.row || !rng?.column) continue;
                    for (let rr = rng.row[0]; rr <= rng.row[1]; rr++) {
                        for (let cc = rng.column[0]; cc <= rng.column[1]; cc++) {
                            const cl = sheet.getCell(rr, cc);
                            const v = cl?.v;
                            if (v !== null && v !== undefined && v !== '' && !Number.isNaN(Number(v))) {
                                nums.push(Number(v));
                            }
                        }
                    }
                }
                return nums;
            };

            for (const rule of sheet.conditionFormat) {
                if (!rule || !rule.cellrange) continue;
                const rawList = Array.isArray(rule.cellrange) ? rule.cellrange : [rule.cellrange];
                const ranges = rawList.map(item => typeof item === 'string' ? parseA1(item) : item).filter(Boolean);
                const inRange = ranges.some(rng => rng?.row && rng?.column && r >= rng.row[0] && r <= rng.row[1] && c >= rng.column[0] && c <= rng.column[1]);
                if (!inRange) continue;

                const rawVal = cell?.v;
                if (rawVal === null || rawVal === undefined || rawVal === '') continue;
                const strVal = String(rawVal);
                const numCell = Number(rawVal);
                const isNumCell = typeof rawVal === 'number' || (strVal.trim() !== '' && !Number.isNaN(numCell));

                const ruleType = String(rule.type || '').trim();
                const condName = rule.conditionName ? String(rule.conditionName).trim() : '';

                if (ruleType === 'dataBar' || condName === 'dataBar') {
                    if (isNumCell) {
                        const nums = collectRangeNumbers(ranges);
                        if (nums.length > 0) {
                            const minV = Math.min(0, ...nums);
                            const maxV = Math.max(...nums);
                            const ratio = maxV > minV ? Math.max(0, Math.min(1, (numCell - minV) / (maxV - minV))) : (numCell > 0 ? 1 : 0);
                            dataBar = {
                                ratio,
                                color: rule.format?.cellColor || '#93c5fd'
                            };
                            if (rule.format?.textColor) textColor = rule.format.textColor;
                        }
                    }
                    continue;
                }

                if (ruleType === 'colorGradation' || condName === 'colorGradation') {
                    if (isNumCell) {
                        const nums = collectRangeNumbers(ranges);
                        if (nums.length > 0) {
                            const minV = Math.min(...nums);
                            const maxV = Math.max(...nums);
                            const ratio = maxV > minV ? Math.max(0, Math.min(1, (numCell - minV) / (maxV - minV))) : 0.5;
                            bgColor = ratio <= 0.5
                                ? lerpHex('#fecaca', '#fef08a', ratio * 2)
                                : lerpHex('#fef08a', '#bbf7d0', (ratio - 0.5) * 2);
                            textColor = ratio < 0.25 ? '#991b1b' : (ratio > 0.75 ? '#166534' : '#713f12');
                        }
                    }
                    continue;
                }

                // 未实现的图标集规则直接跳过，避免误命中全部非空单元格
                if (ruleType === 'icons' || condName === 'icons') {
                    continue;
                }

                let matched = false;
                if (!condName) {
                    matched = true;
                } else {
                    const condVals = Array.isArray(rule.conditionValue) ? rule.conditionValue : [rule.conditionValue];

                    switch (condName) {
                        case 'greaterThan':
                        case 'gt':
                        case '>':
                            matched = isNumCell && numCell > Number(condVals[0]);
                            break;
                        case 'greaterThanOrEqual':
                        case 'gte':
                        case '>=':
                            matched = isNumCell && numCell >= Number(condVals[0]);
                            break;
                        case 'lessThan':
                        case 'lt':
                        case '<':
                            matched = isNumCell && numCell < Number(condVals[0]);
                            break;
                        case 'lessThanOrEqual':
                        case 'lte':
                        case '<=':
                            matched = isNumCell && numCell <= Number(condVals[0]);
                            break;
                        case 'equal':
                        case 'eq':
                        case '=':
                        case '==':
                            matched = (isNumCell && condVals[0] !== '' && !Number.isNaN(Number(condVals[0])))
                                ? numCell === Number(condVals[0])
                                : strVal === String(condVals[0] ?? '');
                            break;
                        case 'notEqual':
                        case 'neq':
                        case '!=':
                        case '<>':
                            matched = (isNumCell && condVals[0] !== '' && !Number.isNaN(Number(condVals[0])))
                                ? numCell !== Number(condVals[0])
                                : strVal !== String(condVals[0] ?? '');
                            break;
                        case 'between':
                        case 'betweenness': {
                            const lo = Math.min(Number(condVals[0]), Number(condVals[1]));
                            const hi = Math.max(Number(condVals[0]), Number(condVals[1]));
                            matched = isNumCell && numCell >= lo && numCell <= hi;
                            break;
                        }
                        case 'textContains':
                        case 'includeText':
                        case 'contains':
                            matched = condVals[0] !== undefined && condVals[0] !== null &&
                                strVal.toLowerCase().includes(String(condVals[0]).toLowerCase());
                            break;
                        case 'duplicateValue':
                        case 'duplicate': {
                            let count = 0;
                            outer: for (const rng of ranges) {
                                if (!rng?.row || !rng?.column) continue;
                                for (let rr = rng.row[0]; rr <= rng.row[1]; rr++) {
                                    for (let cc = rng.column[0]; cc <= rng.column[1]; cc++) {
                                        const other = sheet.getCell(rr, cc);
                                        if (other && other.v !== null && other.v !== undefined && String(other.v) === strVal) {
                                            count++;
                                            if (count > 1) { matched = true; break outer; }
                                        }
                                    }
                                }
                            }
                            break;
                        }
                        case 'top10':
                        case 'top':
                        case 'topPercent':
                        case 'bottom10':
                        case 'bottom':
                        case 'aboveAverage':
                        case 'belowAverage': {
                            if (isNumCell) {
                                const nums = collectRangeNumbers(ranges);
                                if (nums.length > 0) {
                                    if (condName === 'aboveAverage' || condName === 'belowAverage') {
                                        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
                                        matched = condName === 'aboveAverage' ? numCell > avg : numCell < avg;
                                    } else {
                                        const isBottom = condName.startsWith('bottom');
                                        const sorted = nums.slice().sort((a, b) => isBottom ? a - b : b - a);
                                        const kRaw = Number(condVals[0]);
                                        const k = (!Number.isNaN(kRaw) && kRaw > 0)
                                            ? (condName === 'topPercent' ? Math.max(1, Math.ceil(nums.length * (kRaw / 100))) : Math.min(nums.length, Math.floor(kRaw)))
                                            : Math.min(nums.length, 10);
                                        const cutoff = sorted[k - 1];
                                        matched = isBottom ? numCell <= cutoff : numCell >= cutoff;
                                    }
                                }
                            }
                            break;
                        }
                        default:
                            matched = false;
                            break;
                    }
                }

                if (matched && rule.format) {
                    if (rule.format.cellColor) bgColor = rule.format.cellColor;
                    if (rule.format.textColor) textColor = rule.format.textColor;
                }
            }

            return (bgColor || textColor || dataBar) ? { bgColor, textColor, dataBar } : null;
        }

        _drawDataBar(ctx, condFmt, cellX, cellY, cW, rH) {
            if (!condFmt?.dataBar || condFmt.dataBar.ratio <= 0) return;
            const pad = 2;
            const innerW = Math.max(0, cW - pad * 2);
            const innerH = Math.max(0, rH - pad * 2);
            const barW = Math.max(2, Math.round(innerW * condFmt.dataBar.ratio));
            ctx.fillStyle = condFmt.dataBar.color;
            ctx.fillRect(cellX + pad, cellY + pad, barW, innerH);
        }

        _drawCellContent(ctx, sheet, r, c, cell, cellX, cellY, cW, blockH, opts = {}) {
            if (!cell) return;
            const text = cell.m !== undefined ? String(cell.m) : (cell.v !== null && cell.v !== undefined ? String(cell.v) : '');

            if (cell.ps) {
                const tri = Math.max(5, Math.round(6 * (this.zoomRatio || 1)));
                ctx.fillStyle = '#ff3b30';
                ctx.beginPath();
                ctx.moveTo(cellX + cW - tri, cellY);
                ctx.lineTo(cellX + cW, cellY);
                ctx.lineTo(cellX + cW, cellY + tri);
                ctx.closePath();
                ctx.fill();
            }

            if (!opts.ignoreEditing && this.isEditing && this.editingCell && this.editingCell.r === r && this.editingCell.c === c) {
                return;
            }

            if (!text) return;

            let clipW = cW - 4;
            if (opts.allowOverflow && !(cell.tb == 2 || cell.tb === '2' || cell.tb == 1 || cell.tb === '1')) {
                const overflowColLimit = opts.maxOverflowCol !== undefined
                    ? Math.min(sheet.colCount, opts.maxOverflowCol + 1)
                    : sheet.colCount;
                for (let nextC = c + 1; nextC < overflowColLimit; nextC++) {
                    const nextCell = sheet.getCell(r, nextC);
                    if (nextCell && ((nextCell.v !== null && nextCell.v !== undefined && nextCell.v !== '') || nextCell.bg)) {
                        break;
                    }
                    clipW += this.getColWidth(nextC, sheet);
                }
            }

            ctx.save();
            ctx.beginPath();
            ctx.rect(cellX + 2, cellY + 1, Math.max(0, clipW), Math.max(0, blockH - 2));
            ctx.clip();

            let fontStyle = '';
            if (cell.it) fontStyle += 'italic ';
            if (cell.bl) fontStyle += 'bold ';
            const baseFs = cell.fs ? Number(cell.fs) : 13;
            const fontSize = Math.max(9, Math.round(baseFs * (this.zoomRatio || 1)));
            const fontFamily = cell.ff || '-apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif';
            ctx.font = `${fontStyle}${fontSize}px ${fontFamily}`.trim();
            const defaultTextColor = opts.defaultTextColor || '#000000';
            const defaultLinkColor = opts.defaultLinkColor || '#1a73e8';
            let autoTextColor = defaultTextColor;
            if (!opts.condTextColor && !cell.fc && !cell.link && opts.cellBg && defaultTextColor !== '#000000') {
                const bgHex = String(opts.cellBg).trim().replace('#', '');
                const fullHex = bgHex.length === 3 ? bgHex.split('').map(x => x + x).join('') : bgHex;
                if (/^[0-9a-f]{6}$/i.test(fullHex)) {
                    const lum = 0.299 * parseInt(fullHex.slice(0, 2), 16) + 0.587 * parseInt(fullHex.slice(2, 4), 16) + 0.114 * parseInt(fullHex.slice(4, 6), 16);
                    if (lum > 155) autoTextColor = '#0d1b2a';
                }
            }
            const rawFg = opts.condTextColor || cell.fc || null;
            const fgColor = rawFg
                ? (opts.isDarkMode ? this._adaptColorForDark(rawFg, 'fg', opts.cellBg || opts.gridBg || null) : rawFg)
                : (cell.link ? defaultLinkColor : autoTextColor);
            ctx.fillStyle = fgColor;
            ctx.textBaseline = 'middle';

            const isRightAuto = Boolean(opts.isMerged && typeof cell.v === 'number' && cell.ht === undefined);
            const tr = cell.tr !== undefined ? Number(cell.tr) : 0;

            if (tr === 3) {
                const chars = String(text).split('');
                const charH = Math.max(10, Math.round(15 * (this.zoomRatio || 1)));
                const totalCharH = chars.length * charH;
                let charY = cellY + Math.max(8, (blockH - totalCharH) / 2) + charH / 2;
                const charX = cellX + cW / 2;
                ctx.textAlign = 'center';
                ctx.textBaseline = 'middle';
                for (const ch of chars) {
                    if (charY > cellY + blockH + 10) break;
                    ctx.fillText(ch, charX, charY);
                    charY += charH;
                }
            } else if (tr !== 0) {
                const angleMap = { 1: -Math.PI / 4, 2: Math.PI / 4, 4: -Math.PI / 2, 5: Math.PI / 2 };
                const angle = angleMap[tr] || 0;
                ctx.save();
                ctx.translate(cellX + cW / 2, cellY + blockH / 2);
                ctx.rotate(angle);
                ctx.textAlign = 'center';
                ctx.textBaseline = 'middle';
                ctx.fillText(text, 0, 0);
                if (cell.un || cell.cl) {
                    const tw = ctx.measureText(text).width;
                    ctx.strokeStyle = fgColor;
                    ctx.lineWidth = 1;
                    if (cell.un) {
                        ctx.beginPath();
                        ctx.moveTo(-tw / 2, 7);
                        ctx.lineTo(tw / 2, 7);
                        ctx.stroke();
                    }
                    if (cell.cl) {
                        ctx.beginPath();
                        ctx.moveTo(-tw / 2, 0);
                        ctx.lineTo(tw / 2, 0);
                        ctx.stroke();
                    }
                }
                ctx.restore();
            } else if (cell.tb == 1 || cell.tb === '1' || cell.tb === 'wrap') {
                let textX = cellX + 6;
                ctx.textAlign = 'left';
                if (cell.ht === '0' || cell.ht === 0 || cell.ht === 'center') {
                    ctx.textAlign = 'center';
                    textX = cellX + cW / 2;
                } else if (cell.ht === '2' || cell.ht === 2 || cell.ht === 'right' || isRightAuto) {
                    ctx.textAlign = 'right';
                    textX = cellX + cW - 6;
                }

                const maxLineWidth = Math.max(10, cW - 12);
                const lines = [];
                let currentLine = '';
                const words = String(text);
                for (let i = 0; i < words.length; i++) {
                    const char = words[i];
                    if (char === '\n') {
                        lines.push(currentLine);
                        currentLine = '';
                        continue;
                    }
                    const testLine = currentLine + char;
                    if (ctx.measureText(testLine).width > maxLineWidth && currentLine.length > 0) {
                        lines.push(currentLine);
                        currentLine = char;
                    } else {
                        currentLine = testLine;
                    }
                }
                if (currentLine) lines.push(currentLine);

                const lineHeight = Math.round(fontSize * 1.25);
                const totalLinesH = lines.length * lineHeight;
                let startY = cellY + Math.max(6, (blockH - totalLinesH) / 2) + lineHeight / 2;
                if (cell.vt === '1' || cell.vt === 1 || cell.vt === 'top') startY = cellY + 6 + lineHeight / 2;
                else if (cell.vt === '2' || cell.vt === 2 || cell.vt === 'bottom') startY = cellY + blockH - totalLinesH + lineHeight / 2 - 4;

                lines.forEach((line, idx) => {
                    const lineY = startY + idx * lineHeight;
                    if (lineY <= cellY + blockH + 6) {
                        ctx.fillText(line, textX, lineY);
                    }
                });
            } else {
                let textX = cellX + 6;
                ctx.textAlign = 'left';
                if (cell.ht === '0' || cell.ht === 0 || cell.ht === 'center') {
                    ctx.textAlign = 'center';
                    textX = cellX + cW / 2;
                } else if (cell.ht === '2' || cell.ht === 2 || cell.ht === 'right' || isRightAuto) {
                    ctx.textAlign = 'right';
                    textX = cellX + cW - 6;
                }

                let textY = cellY + blockH / 2;
                if (cell.vt === '1' || cell.vt === 1 || cell.vt === 'top') textY = cellY + 10;
                else if (cell.vt === '2' || cell.vt === 2 || cell.vt === 'bottom') textY = cellY + blockH - 10;

                ctx.fillText(text, textX, textY);

                if (cell.un || cell.cl || cell.link) {
                    const textW = ctx.measureText(text).width;
                    let lineX0 = textX;
                    if (ctx.textAlign === 'center') lineX0 = textX - textW / 2;
                    else if (ctx.textAlign === 'right') lineX0 = textX - textW;

                    ctx.strokeStyle = fgColor;
                    ctx.lineWidth = 1;
                    if (cell.un || cell.link) {
                        ctx.beginPath();
                        ctx.moveTo(lineX0, textY + 7);
                        ctx.lineTo(lineX0 + textW, textY + 7);
                        ctx.stroke();
                    }
                    if (cell.cl) {
                        ctx.beginPath();
                        ctx.moveTo(lineX0, textY);
                        ctx.lineTo(lineX0 + textW, textY);
                        ctx.stroke();
                    }
                }
            }

            ctx.restore();
        }

        _renderInternal() {
            this.rafId = 0;
            const sheet = this.getActiveSheet();
            if (!sheet || !this.ctx) return;

            const dpr = window.devicePixelRatio || 1;
            const width = this.canvas.width / dpr;
            const height = this.canvas.height / dpr;

            const ctx = this.ctx;
            ctx.save();
            ctx.scale(dpr, dpr);
            ctx.clearRect(0, 0, width, height);

            const bodyStyle = (window.getComputedStyle && document.body) ? window.getComputedStyle(document.body) : null;
            const readCssVar = (name, fallback) => {
                const v = bodyStyle ? bodyStyle.getPropertyValue(name) : '';
                return (v && v.trim()) ? v.trim() : fallback;
            };
            const themeBtnBg = readCssVar('--btn-bg', '#0188fb');
            const gridBg = readCssVar('--grid-bg', '#ffffff');
            const gridLine = readCssVar('--grid-line', '#d4d4d4');
            const gridHeaderBg = readCssVar('--grid-header-bg', '#f4f5f8');
            const gridHeaderText = readCssVar('--grid-header-text', '#717477');
            const gridText = readCssVar('--grid-text', '#000000');
            const gridLink = readCssVar('--grid-link', '#1a73e8');
            const gridBorderDefault = readCssVar('--grid-border-default', '#000000');
            const themeHeaderAccent = readCssVar('--accent-text', themeBtnBg);
            const hexToRgba = (color, alpha) => {
                if (!color) return `rgba(1, 136, 251, ${alpha})`;
                color = color.trim();
                if (color.startsWith('rgb')) return color.replace('rgb(', 'rgba(').replace(')', `, ${alpha})`);
                let c = color.replace('#', '');
                if (c.length === 3) c = c.split('').map(x => x + x).join('');
                if (c.length >= 6) {
                    const num = parseInt(c.slice(0, 6), 16);
                    return `rgba(${(num >> 16) & 255}, ${(num >> 8) & 255}, ${num & 255}, ${alpha})`;
                }
                return `rgba(1, 136, 251, ${alpha})`;
            };
            const themeSelectFill = hexToRgba(themeBtnBg, 0.22);
            const themeHeaderSelectBg = hexToRgba(themeBtnBg, 0.18);
            const isDarkMode = this._isDarkThemeActive();
            const adaptBg = (raw) => (isDarkMode && raw) ? this._adaptColorForDark(raw, 'bg') : raw;
            const adaptBorder = (raw) => (isDarkMode && raw) ? this._adaptColorForDark(raw, 'border') : raw;

            ctx.fillStyle = gridBg;
            ctx.fillRect(0, 0, width, height);

            const headerH = this.getHeaderRowHeight();
            const headerW = this.getHeaderColWidth();
            const viewLeft = this.scrollLeft;
            const viewTop = this.scrollTop;
            const viewRight = viewLeft + width - headerW;
            const viewBottom = viewTop + height - headerH;

            let fullW = 0;
            for (let c = 0; c < sheet.colCount; c++) fullW += this.getColWidth(c, sheet);
            let fullH = 0;
            for (let r = 0; r < sheet.rowCount; r++) fullH += this.getRowHeight(r, sheet);

            if (viewBottom + 300 >= fullH) {
                sheet.expandTo(sheet.rowCount + 50, sheet.colCount);
                fullH = 0;
                for (let r = 0; r < sheet.rowCount; r++) fullH += this.getRowHeight(r, sheet);
            }
            if (viewRight + 300 >= fullW) {
                sheet.expandTo(sheet.rowCount, sheet.colCount + 20);
                fullW = 0;
                for (let c = 0; c < sheet.colCount; c++) fullW += this.getColWidth(c, sheet);
            }

            if (this.scrollXInner) this.scrollXInner.style.width = `${fullW + headerW}px`;
            if (this.scrollYInner) this.scrollYInner.style.height = `${fullH + headerH}px`;

            let startC = 0, curX = 0;
            while (startC < sheet.colCount && curX + this.getColWidth(startC, sheet) < viewLeft) {
                curX += this.getColWidth(startC, sheet);
                startC++;
            }
            if (startC >= sheet.colCount && sheet.colCount > 0) startC = sheet.colCount - 1;

            let endC = startC;
            let totalW = curX;
            while (endC < sheet.colCount && totalW < viewRight + 120) {
                totalW += this.getColWidth(endC, sheet);
                endC++;
            }

            let startR = 0, curY = 0;
            while (startR < sheet.rowCount && curY + this.getRowHeight(startR, sheet) < viewTop) {
                curY += this.getRowHeight(startR, sheet);
                startR++;
            }
            if (startR >= sheet.rowCount && sheet.rowCount > 0) startR = sheet.rowCount - 1;

            let endR = startR;
            let totalH = curY;
            while (endR < sheet.rowCount && totalH < viewBottom + 120) {
                totalH += this.getRowHeight(endR, sheet);
                endR++;
            }

            const merges = sheet.config?.merge || {};
            const isMergedChild = (r, c) => {
                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    if (r >= m.r && r < m.r + m.rs && c >= m.c && c < m.c + m.cs) {
                        if (r !== m.r || c !== m.c) return true;
                    }
                }
                return false;
            };

            const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd, frozenHeight, frozenWidth } = this._getFrozenMetrics(sheet);
            const freezeOffsetY = (hasFrozenRow && this.scrollTop > 0) ? frozenHeight : 0;
            const freezeOffsetX = (hasFrozenCol && this.scrollLeft > 0) ? frozenWidth : 0;

            // 滚动区域剪裁 (若首行/首列冻结且已滚动，下部/右侧滚动单元格不得遮盖固定区域)
            if (freezeOffsetX > 0 || freezeOffsetY > 0) {
                ctx.save();
                ctx.beginPath();
                ctx.rect(headerW + freezeOffsetX, headerH + freezeOffsetY, width - headerW - freezeOffsetX, height - headerH - freezeOffsetY);
                ctx.clip();
            }

            for (let r = startR; r < endR; r++) {
                const rH = this.getRowHeight(r, sheet);
                if (rH <= 0) continue;
                const cellY = this.getRowTop(r, sheet) + headerH - this.scrollTop;
                for (let c = startC; c < endC; c++) {
                    const cellX = this.getColLeft(c, sheet) + headerW - this.scrollLeft;
                    const cW = this.getColWidth(c, sheet);
                    const cell = sheet.getCell(r, c);
                    const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                    const bg = adaptBg(condFmt?.bgColor || cell?.bg || null);

                    if (bg) {
                        ctx.fillStyle = bg;
                        ctx.fillRect(cellX, cellY, cW, rH);
                    }
                    this._drawDataBar(ctx, condFmt, cellX, cellY, cW, rH);
                }
            }

            const allSels = this.getAllSelectedRanges();
            const primarySel = this.selection;
            const primaryMinR = Math.min(primarySel.r0, primarySel.r1);
            const primaryMaxR = Math.max(primarySel.r0, primarySel.r1);
            const primaryMinC = Math.min(primarySel.c0, primarySel.c1);
            const primaryMaxC = Math.max(primarySel.c0, primarySel.c1);
            const isSingleCellOrSingleMerge = (primaryMinR === primaryMaxR && primaryMinC === primaryMaxC) ||
                (merges[`${primaryMinR}_${primaryMinC}`] && merges[`${primaryMinR}_${primaryMinC}`].rs === (primaryMaxR - primaryMinR + 1) && merges[`${primaryMinR}_${primaryMinC}`].cs === (primaryMaxC - primaryMinC + 1));
            const minR = primaryMinR;
            const maxR = primaryMaxR;
            const minC = primaryMinC;
            const maxC = primaryMaxC;

            for (const s of allSels) {
                const sMinR = Math.min(s.r0, s.r1);
                const sMaxR = Math.max(s.r0, s.r1);
                const sMinC = Math.min(s.c0, s.c1);
                const sMaxC = Math.max(s.c0, s.c1);

                const isFrozenSingleRow = hasFrozenRow && sMaxR <= frozenRowEnd;
                const isFrozenSingleCol = hasFrozenCol && sMaxC <= frozenColEnd;
                const sX0 = this.getColLeft(sMinC, sheet) + headerW - (isFrozenSingleCol ? 0 : this.scrollLeft);
                const sY0 = this.getRowTop(sMinR, sheet) + headerH - (isFrozenSingleRow ? 0 : this.scrollTop);
                let sW = 0, sH = 0;
                for (let c = sMinC; c <= sMaxC; c++) sW += this.getColWidth(c, sheet);
                for (let r = sMinR; r <= sMaxR; r++) sH += this.getRowHeight(r, sheet);

                const sIsSingle = (sMinR === sMaxR && sMinC === sMaxC) ||
                    (merges[`${sMinR}_${sMinC}`] && merges[`${sMinR}_${sMinC}`].rs === (sMaxR - sMinR + 1) && merges[`${sMinR}_${sMinC}`].cs === (sMaxC - sMinC + 1));

                if (!sIsSingle) {
                    const fillX0 = Math.floor(sX0);
                    const fillY0 = Math.floor(sY0);
                    const fillW = Math.floor(sX0 + sW) - fillX0;
                    const fillH = Math.floor(sY0 + sH) - fillY0;

                    if (s === primarySel) {
                        const actX = this.getColLeft(s.activeC, sheet) + headerW - ((hasFrozenCol && s.activeC <= frozenColEnd) ? 0 : this.scrollLeft);
                        const actY = this.getRowTop(s.activeR, sheet) + headerH - ((hasFrozenRow && s.activeR <= frozenRowEnd) ? 0 : this.scrollTop);
                        let actW = this.getColWidth(s.activeC, sheet);
                        let actH = this.getRowHeight(s.activeR, sheet);
                        const actM = this.getMergeAt(sheet, s.activeR, s.activeC);
                        if (actM) {
                            actW = 0; actH = 0;
                            for (let c = actM.c; c < actM.c + actM.cs; c++) actW += this.getColWidth(c, sheet);
                            for (let r = actM.r; r < actM.r + actM.rs; r++) actH += this.getRowHeight(r, sheet);
                        }
                        const actFillX = Math.floor(actX);
                        const actFillY = Math.floor(actY);
                        const actFillW = Math.floor(actX + actW) - actFillX;
                        const actFillH = Math.floor(actY + actH) - actFillY;
                        // 使用 evenodd 挖空活动单元格，保留其原有背景色/条件格式色而不被纯白覆盖
                        ctx.save();
                        ctx.beginPath();
                        ctx.rect(fillX0, fillY0, fillW, fillH);
                        ctx.rect(actFillX, actFillY, actFillW, actFillH);
                        ctx.fillStyle = themeSelectFill;
                        ctx.fill('evenodd');
                        ctx.restore();
                    } else {
                        ctx.fillStyle = themeSelectFill;
                        ctx.fillRect(fillX0, fillY0, fillW, fillH);
                    }
                }
            }

            ctx.strokeStyle = gridLine;
            ctx.lineWidth = 1;
            ctx.beginPath();
            for (let r = startR; r <= endR; r++) {
                if (r < endR && this.getRowHeight(r, sheet) <= 0) continue;
                const y = Math.floor(this.getRowTop(r, sheet) + headerH - this.scrollTop) + 0.5;
                ctx.moveTo(headerW, y);
                ctx.lineTo(width, y);
            }
            let fillY = totalH + headerH - this.scrollTop;
            const defRowH = Math.round(DEFAULT_ROW_HEIGHT * (this.zoomRatio || 1));
            while (fillY < height) {
                const y = Math.floor(fillY) + 0.5;
                ctx.moveTo(headerW, y);
                ctx.lineTo(width, y);
                fillY += defRowH;
            }

            for (let c = startC; c <= endC; c++) {
                const x = Math.floor(this.getColLeft(c, sheet) + headerW - this.scrollLeft) + 0.5;
                ctx.moveTo(x, headerH);
                ctx.lineTo(x, height);
            }
            let fillX = totalW + headerW - this.scrollLeft;
            const defColW = Math.round(DEFAULT_COL_WIDTH * (this.zoomRatio || 1));
            while (fillX < width) {
                const x = Math.floor(fillX) + 0.5;
                ctx.moveTo(x, headerH);
                ctx.lineTo(x, height);
                fillX += defColW;
            }
            ctx.stroke();

            // 覆盖合并单元格内部网格线并绘制合并背景
            for (const key of Object.keys(merges)) {
                const m = merges[key];
                const mMaxR = m.r + m.rs - 1;
                const mMaxC = m.c + m.cs - 1;
                if (mMaxR >= startR && m.r <= endR && mMaxC >= startC && m.c <= endC) {
                    const bx = this.getColLeft(m.c, sheet) + headerW - this.scrollLeft;
                    const by = this.getRowTop(m.r, sheet) + headerH - this.scrollTop;
                    let bw = 0, bh = 0;
                    for (let c = m.c; c <= mMaxC; c++) bw += this.getColWidth(c, sheet);
                    for (let r = m.r; r <= mMaxR; r++) bh += this.getRowHeight(r, sheet);

                    const masterCell = sheet.getCell(m.r, m.c);
                    const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                    const bg = adaptBg(condFmt?.bgColor || masterCell?.bg || null);

                    ctx.fillStyle = bg || gridBg;
                    ctx.fillRect(bx + 0.5, by + 0.5, bw - 1, bh - 1);
                    this._drawDataBar(ctx, condFmt, bx, by, bw, bh);
                }
            }

            if (sheet.config?.borderInfo && sheet.config.borderInfo.length > 0) {
                sheet.config.borderInfo.forEach(bInfo => {
                    if (!bInfo || !bInfo.range) return;
                    const bColor = bInfo.color ? adaptBorder(bInfo.color) : gridBorderDefault;
                    const bRanges = Array.isArray(bInfo.range) ? bInfo.range : [bInfo.range];
                    const bType = bInfo.borderType || 'all';
                    ctx.save();
                    ctx.strokeStyle = bColor;
                    ctx.lineWidth = (bInfo.style === '2' || bInfo.style === 'thick' || bInfo.style === 'medium' || bType === 'thick-outer') ? 2 : 1;
                    if (bInfo.style === '3' || bInfo.style === 'dashed') {
                        ctx.setLineDash([4, 3]);
                    } else if (bInfo.style === '4' || bInfo.style === 'dotted') {
                        ctx.setLineDash([1.5, 2]);
                    }
                    bRanges.forEach(rng => {
                        const r0 = rng.row ? rng.row[0] : rng.r0;
                        const r1 = rng.row ? rng.row[1] : rng.r1;
                        const c0 = rng.column ? rng.column[0] : rng.c0;
                        const c1 = rng.column ? rng.column[1] : rng.c1;
                        const minR = Math.min(r0, r1);
                        const maxR = Math.max(r0, r1);
                        const minC = Math.min(c0, c1);
                        const maxC = Math.max(c0, c1);

                        const bx = this.getColLeft(minC, sheet) + headerW - this.scrollLeft;
                        const by = this.getRowTop(minR, sheet) + headerH - this.scrollTop;
                        let bw = 0, bh = 0;
                        for (let c = minC; c <= maxC; c++) bw += this.getColWidth(c, sheet);
                        for (let r = minR; r <= maxR; r++) bh += this.getRowHeight(r, sheet);

                        if (bType === 'all') {
                            for (let r = minR; r <= maxR; r++) {
                                const ch = this.getRowHeight(r, sheet);
                                if (ch <= 0) continue;
                                const cy = this.getRowTop(r, sheet) + headerH - this.scrollTop;
                                for (let c = minC; c <= maxC; c++) {
                                    const cx = this.getColLeft(c, sheet) + headerW - this.scrollLeft;
                                    const cw = this.getColWidth(c, sheet);
                                    ctx.strokeRect(cx + 0.5, cy + 0.5, cw, ch);
                                }
                            }
                        } else if (bType === 'outer' || bType === 'thick-outer') {
                            ctx.strokeRect(bx + 0.5, by + 0.5, bw, bh);
                        } else if (bType === 'top') {
                            ctx.beginPath(); ctx.moveTo(bx, by + 0.5); ctx.lineTo(bx + bw, by + 0.5); ctx.stroke();
                        } else if (bType === 'bottom') {
                            ctx.beginPath(); ctx.moveTo(bx, by + bh + 0.5); ctx.lineTo(bx + bw, by + bh + 0.5); ctx.stroke();
                        } else if (bType === 'left') {
                            ctx.beginPath(); ctx.moveTo(bx + 0.5, by); ctx.lineTo(bx + 0.5, by + bh); ctx.stroke();
                        } else if (bType === 'right') {
                            ctx.beginPath(); ctx.moveTo(bx + bw + 0.5, by); ctx.lineTo(bx + bw + 0.5, by + bh); ctx.stroke();
                        }
                    });
                    ctx.restore();
                });
            }

            ctx.textBaseline = 'middle';

            for (let r = startR; r < endR; r++) {
                const rH = this.getRowHeight(r, sheet);
                if (rH <= 0) continue;
                const cellY = this.getRowTop(r, sheet) + headerH - this.scrollTop;
                for (let c = startC; c < endC; c++) {
                    if (isMergedChild(r, c) || merges[`${r}_${c}`]) continue;
                    const cell = sheet.getCell(r, c);
                    if (!cell) continue;

                    const cellX = this.getColLeft(c, sheet) + headerW - this.scrollLeft;
                    const cW = this.getColWidth(c, sheet);
                    const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                    this._drawCellContent(ctx, sheet, r, c, cell, cellX, cellY, cW, rH, {
                        allowOverflow: true,
                        condTextColor: condFmt?.textColor,
                        defaultTextColor: gridText,
                        defaultLinkColor: gridLink,
                        cellBg: adaptBg(condFmt?.bgColor || cell?.bg || null),
                        gridBg,
                        isDarkMode
                    });
                }
            }

            for (const key of Object.keys(merges)) {
                const m = merges[key];
                const mMaxR = m.r + m.rs - 1;
                const mMaxC = m.c + m.cs - 1;
                if (mMaxR >= startR && m.r <= endR && mMaxC >= startC && m.c <= endC) {
                    const masterCell = sheet.getCell(m.r, m.c);
                    if (!masterCell) continue;

                    const bx = this.getColLeft(m.c, sheet) + headerW - this.scrollLeft;
                    const by = this.getRowTop(m.r, sheet) + headerH - this.scrollTop;
                    let bw = 0, bh = 0;
                    for (let c = m.c; c <= mMaxC; c++) bw += this.getColWidth(c, sheet);
                    for (let r = m.r; r <= mMaxR; r++) bh += this.getRowHeight(r, sheet);

                    const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                    this._drawCellContent(ctx, sheet, m.r, m.c, masterCell, bx, by, bw, bh, {
                        allowOverflow: false,
                        isMerged: true,
                        condTextColor: condFmt?.textColor,
                        defaultTextColor: gridText,
                        defaultLinkColor: gridLink,
                        cellBg: adaptBg(condFmt?.bgColor || masterCell?.bg || null),
                        gridBg,
                        isDarkMode
                    });
                }
            }

            if (freezeOffsetY > 0 || freezeOffsetX > 0) {
                ctx.restore();
            }

            // 冻结窗格分层重绘（置顶行、置左列与左上交叉角）
            if (hasFrozenRow && this.scrollTop > 0) {
                ctx.save();
                ctx.textBaseline = 'middle';
                ctx.beginPath();
                ctx.rect(headerW + freezeOffsetX, headerH, width - headerW - freezeOffsetX, frozenHeight);
                ctx.clip();

                ctx.fillStyle = gridBg;
                ctx.fillRect(headerW + freezeOffsetX, headerH, width - headerW - freezeOffsetX, frozenHeight);

                const cStartFreezeRow = (hasFrozenCol && freezeOffsetX > 0) ? (frozenColEnd + 1) : startC;
                for (let r = 0; r <= frozenRowEnd; r++) {
                    const rH = this.getRowHeight(r, sheet);
                    if (rH <= 0) continue;
                    const cellY = this.getRowTop(r, sheet) + headerH;
                    for (let c = cStartFreezeRow; c < endC; c++) {
                        if (isMergedChild(r, c) || merges[`${r}_${c}`]) continue;
                        const cellX = this.getColLeft(c, sheet) + headerW - this.scrollLeft;
                        const cW = this.getColWidth(c, sheet);
                        const cell = sheet.getCell(r, c);
                        const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                        const bg = adaptBg(condFmt?.bgColor || cell?.bg || null);
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }
                        this._drawDataBar(ctx, condFmt, cellX, cellY, cW, rH);

                        ctx.strokeStyle = gridLine;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(cellX + 0.5, cellY + 0.5, cW, rH);

                        if (!isSingleCellOrSingleMerge && minR <= r && maxR >= r && c >= minC && c <= maxC && !(c === primarySel.activeC && r === primarySel.activeR)) {
                            ctx.fillStyle = themeSelectFill;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }

                        if (cell) {
                            this._drawCellContent(ctx, sheet, r, c, cell, cellX, cellY, cW, rH, {
                                allowOverflow: true,
                                condTextColor: condFmt?.textColor,
                                defaultTextColor: gridText,
                                defaultLinkColor: gridLink,
                                cellBg: bg,
                                gridBg,
                                isDarkMode
                            });
                        }
                    }
                }

                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    const mMaxC = m.c + m.cs - 1;
                    if (m.r <= frozenRowEnd && mMaxC >= cStartFreezeRow && m.c <= endC) {
                        const masterCell = sheet.getCell(m.r, m.c);
                        const bx = this.getColLeft(m.c, sheet) + headerW - this.scrollLeft;
                        const by = this.getRowTop(m.r, sheet) + headerH;
                        let bw = 0, bh = 0;
                        for (let c = m.c; c <= mMaxC; c++) bw += this.getColWidth(c, sheet);
                        for (let r = m.r; r < m.r + m.rs; r++) bh += this.getRowHeight(r, sheet);
                        const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                        const bg = adaptBg(condFmt?.bgColor || masterCell?.bg || null);
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(bx, by, bw, bh);
                        }
                        this._drawDataBar(ctx, condFmt, bx, by, bw, bh);
                        ctx.strokeStyle = gridLine;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(bx + 0.5, by + 0.5, bw, bh);
                        if (masterCell) {
                            this._drawCellContent(ctx, sheet, m.r, m.c, masterCell, bx, by, bw, bh, {
                                allowOverflow: false,
                                isMerged: true,
                                condTextColor: condFmt?.textColor,
                                defaultTextColor: gridText,
                                defaultLinkColor: gridLink,
                                cellBg: bg,
                                gridBg,
                                isDarkMode
                            });
                        }
                    }
                }

                ctx.restore();
            }

            if (hasFrozenCol && this.scrollLeft > 0) {
                ctx.save();
                ctx.textBaseline = 'middle';
                ctx.beginPath();
                ctx.rect(headerW, headerH + freezeOffsetY, frozenWidth, height - headerH - freezeOffsetY);
                ctx.clip();

                ctx.fillStyle = gridBg;
                ctx.fillRect(headerW, headerH + freezeOffsetY, frozenWidth, height - headerH - freezeOffsetY);

                const rStartFreezeCol = (hasFrozenRow && freezeOffsetY > 0) ? (frozenRowEnd + 1) : startR;
                for (let c = 0; c <= frozenColEnd; c++) {
                    const cW = this.getColWidth(c, sheet);
                    const cellX = this.getColLeft(c, sheet) + headerW;
                    for (let r = rStartFreezeCol; r < endR; r++) {
                        if (isMergedChild(r, c) || merges[`${r}_${c}`]) continue;
                        const rH = this.getRowHeight(r, sheet);
                        if (rH <= 0) continue;
                        const cellY = this.getRowTop(r, sheet) + headerH - this.scrollTop;
                        const cell = sheet.getCell(r, c);
                        const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                        const bg = adaptBg(condFmt?.bgColor || cell?.bg || null);
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }
                        this._drawDataBar(ctx, condFmt, cellX, cellY, cW, rH);

                        ctx.strokeStyle = gridLine;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(cellX + 0.5, cellY + 0.5, cW, rH);

                        if (!isSingleCellOrSingleMerge && r >= minR && r <= maxR && c >= minC && c <= maxC && !(r === primarySel.activeR && c === primarySel.activeC)) {
                            ctx.fillStyle = themeSelectFill;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }

                        if (cell) {
                            this._drawCellContent(ctx, sheet, r, c, cell, cellX, cellY, cW, rH, {
                                allowOverflow: false,
                                condTextColor: condFmt?.textColor,
                                defaultTextColor: gridText,
                                defaultLinkColor: gridLink,
                                cellBg: bg,
                                gridBg,
                                isDarkMode
                            });
                        }
                    }
                }

                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    const mMaxR = m.r + m.rs - 1;
                    if (m.c <= frozenColEnd && mMaxR >= rStartFreezeCol && m.r <= endR) {
                        const masterCell = sheet.getCell(m.r, m.c);
                        const bx = this.getColLeft(m.c, sheet) + headerW;
                        const by = this.getRowTop(m.r, sheet) + headerH - this.scrollTop;
                        let bw = 0, bh = 0;
                        for (let c = m.c; c < m.c + m.cs; c++) bw += this.getColWidth(c, sheet);
                        for (let r = m.r; r <= mMaxR; r++) bh += this.getRowHeight(r, sheet);
                        const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                        const bg = adaptBg(condFmt?.bgColor || masterCell?.bg || null);
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(bx, by, bw, bh);
                        }
                        this._drawDataBar(ctx, condFmt, bx, by, bw, bh);
                        ctx.strokeStyle = gridLine;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(bx + 0.5, by + 0.5, bw, bh);
                        if (masterCell) {
                            this._drawCellContent(ctx, sheet, m.r, m.c, masterCell, bx, by, bw, bh, {
                                allowOverflow: false,
                                isMerged: true,
                                condTextColor: condFmt?.textColor,
                                defaultTextColor: gridText,
                                defaultLinkColor: gridLink,
                                cellBg: bg,
                                gridBg,
                                isDarkMode
                            });
                        }
                    }
                }
                ctx.restore();
            }

            if (hasFrozenRow && hasFrozenCol && (this.scrollTop > 0 || this.scrollLeft > 0)) {
                ctx.save();
                ctx.textBaseline = 'middle';
                ctx.beginPath();
                ctx.rect(headerW, headerH, frozenWidth, frozenHeight);
                ctx.clip();

                ctx.fillStyle = gridBg;
                ctx.fillRect(headerW, headerH, frozenWidth, frozenHeight);

                for (let r = 0; r <= frozenRowEnd; r++) {
                    const rH = this.getRowHeight(r, sheet);
                    if (rH <= 0) continue;
                    const cellY = headerH + this.getRowTop(r, sheet);
                    for (let c = 0; c <= frozenColEnd; c++) {
                        if (isMergedChild(r, c) || merges[`${r}_${c}`]) continue;
                        const cW = this.getColWidth(c, sheet);
                        const cellX = headerW + this.getColLeft(c, sheet);
                        const cell = sheet.getCell(r, c);
                        const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                        const bg = adaptBg(condFmt?.bgColor || cell?.bg || null);
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }
                        this._drawDataBar(ctx, condFmt, cellX, cellY, cW, rH);

                        ctx.strokeStyle = gridLine;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(cellX + 0.5, cellY + 0.5, cW, rH);

                        if (!isSingleCellOrSingleMerge && r >= minR && r <= maxR && c >= minC && c <= maxC && !(r === primarySel.activeR && c === primarySel.activeC)) {
                            ctx.fillStyle = themeSelectFill;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }

                        if (cell) {
                            this._drawCellContent(ctx, sheet, r, c, cell, cellX, cellY, cW, rH, {
                                allowOverflow: false,
                                condTextColor: condFmt?.textColor,
                                defaultTextColor: gridText,
                                defaultLinkColor: gridLink,
                                cellBg: bg,
                                gridBg,
                                isDarkMode
                            });
                        }
                    }
                }

                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    if (m.r <= frozenRowEnd && m.c <= frozenColEnd) {
                        const masterCell = sheet.getCell(m.r, m.c);
                        const bx = headerW + this.getColLeft(m.c, sheet);
                        const by = headerH + this.getRowTop(m.r, sheet);
                        let bw = 0, bh = 0;
                        for (let c = m.c; c < m.c + m.cs; c++) bw += this.getColWidth(c, sheet);
                        for (let r = m.r; r < m.r + m.rs; r++) bh += this.getRowHeight(r, sheet);
                        const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                        const bg = adaptBg(condFmt?.bgColor || masterCell?.bg || null);
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(bx, by, bw, bh);
                        }
                        this._drawDataBar(ctx, condFmt, bx, by, bw, bh);
                        ctx.strokeStyle = gridLine;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(bx + 0.5, by + 0.5, bw, bh);
                        if (masterCell) {
                            this._drawCellContent(ctx, sheet, m.r, m.c, masterCell, bx, by, bw, bh, {
                                allowOverflow: false,
                                isMerged: true,
                                condTextColor: condFmt?.textColor,
                                defaultTextColor: gridText,
                                defaultLinkColor: gridLink,
                                cellBg: bg,
                                gridBg,
                                isDarkMode
                            });
                        }
                    }
                }
                ctx.restore();
            }

            if (sheet.frozen) {
                ctx.save();
                ctx.strokeStyle = themeBtnBg;
                ctx.lineWidth = 2;
                if (hasFrozenRow) {
                    const fY = headerH + frozenHeight;
                    ctx.beginPath();
                    ctx.moveTo(0, fY);
                    ctx.lineTo(width, fY);
                    ctx.stroke();
                }
                if (hasFrozenCol) {
                    const fX = headerW + frozenWidth;
                    ctx.beginPath();
                    ctx.moveTo(fX, 0);
                    ctx.lineTo(fX, height);
                    ctx.stroke();
                }
                ctx.restore();
            }

            // 区分整行/整列选择，避免选中整行时连带高亮所有列标头（反之亦然）
            const isWholeCol = (minR === 0 && maxR === sheet.rowCount - 1 && !(minC === 0 && maxC === sheet.colCount - 1));
            const isWholeRow = (minC === 0 && maxC === sheet.colCount - 1 && !(minR === 0 && maxR === sheet.rowCount - 1));
            const isAll = (minR === 0 && maxR === sheet.rowCount - 1 && minC === 0 && maxC === sheet.colCount - 1);
            const baseHeaderFont = `${Math.max(9, Math.round(11 * (this.zoomRatio || 1)))}px Arial, sans-serif`;
            const boldHeaderFont = `bold ${Math.max(9, Math.round(11 * (this.zoomRatio || 1)))}px Arial, sans-serif`;

            ctx.fillStyle = gridHeaderBg;
            ctx.fillRect(headerW, 0, width - headerW, headerH);
            ctx.strokeStyle = gridLine;
            ctx.lineWidth = 1;
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';

            ctx.save();
            if (freezeOffsetX > 0) {
                ctx.beginPath();
                ctx.rect(headerW + freezeOffsetX, 0, width - headerW - freezeOffsetX, headerH);
                ctx.clip();
            }
            for (let c = Math.max((hasFrozenCol && freezeOffsetX > 0) ? (frozenColEnd + 1) : 0, startC); c < endC; c++) {
                const x = this.getColLeft(c, sheet) + headerW - this.scrollLeft;
                const w = this.getColWidth(c, sheet);
                const isSelected = isAll || (!isWholeRow && allSels.some(s => {
                    const sMinC = Math.min(s.c0, s.c1);
                    const sMaxC = Math.max(s.c0, s.c1);
                    return c >= sMinC && c <= sMaxC;
                }));

                if (isSelected) {
                    ctx.fillStyle = themeHeaderSelectBg;
                    ctx.fillRect(x, 0, w, headerH);
                    ctx.fillStyle = themeBtnBg;
                    ctx.fillRect(x, headerH - 2, w, 2);
                    ctx.font = boldHeaderFont;
                } else {
                    ctx.font = baseHeaderFont;
                }

                ctx.fillStyle = isSelected ? themeHeaderAccent : gridHeaderText;
                ctx.fillText(colIdxToLetter(c), x + w / 2, headerH / 2);

                ctx.strokeStyle = gridLine;
                ctx.beginPath();
                ctx.moveTo(x + w + 0.5, 0);
                ctx.lineTo(x + w + 0.5, headerH);
                ctx.stroke();
            }
            ctx.restore();

            if (hasFrozenCol) {
                for (let c = 0; c <= frozenColEnd; c++) {
                    const x0 = headerW + this.getColLeft(c, sheet);
                    const w0 = this.getColWidth(c, sheet);
                    const isSelected0 = isAll || (!isWholeRow && allSels.some(s => {
                        const sMinC = Math.min(s.c0, s.c1);
                        const sMaxC = Math.max(s.c0, s.c1);
                        return c >= sMinC && c <= sMaxC;
                    }));
                    ctx.fillStyle = isSelected0 ? themeHeaderSelectBg : gridHeaderBg;
                    ctx.fillRect(x0, 0, w0, headerH);
                    if (isSelected0) {
                        ctx.fillStyle = themeBtnBg;
                        ctx.fillRect(x0, headerH - 2, w0, 2);
                        ctx.font = boldHeaderFont;
                    } else {
                        ctx.font = baseHeaderFont;
                    }
                    ctx.fillStyle = isSelected0 ? themeHeaderAccent : gridHeaderText;
                    ctx.fillText(colIdxToLetter(c), x0 + w0 / 2, headerH / 2);
                    ctx.strokeStyle = gridLine;
                    ctx.beginPath();
                    ctx.moveTo(x0 + w0 + 0.5, 0);
                    ctx.lineTo(x0 + w0 + 0.5, headerH);
                    ctx.stroke();
                }
            }
            ctx.strokeStyle = gridLine;
            ctx.beginPath();
            ctx.moveTo(headerW, headerH + 0.5);
            ctx.lineTo(width, headerH + 0.5);
            ctx.stroke();

            ctx.fillStyle = gridHeaderBg;
            ctx.fillRect(0, headerH, headerW, height - headerH);

            ctx.save();
            if (freezeOffsetY > 0) {
                ctx.beginPath();
                ctx.rect(0, headerH + freezeOffsetY, headerW, height - headerH - freezeOffsetY);
                ctx.clip();
            }
            for (let r = Math.max(hasFrozenRow ? (frozenRowEnd + 1) : 0, startR); r < endR; r++) {
                const h = this.getRowHeight(r, sheet);
                if (h <= 0) continue;
                const y = this.getRowTop(r, sheet) + headerH - this.scrollTop;
                const isSelected = isAll || (!isWholeCol && allSels.some(s => {
                    const sMinR = Math.min(s.r0, s.r1);
                    const sMaxR = Math.max(s.r0, s.r1);
                    return r >= sMinR && r <= sMaxR;
                }));

                if (isSelected) {
                    ctx.fillStyle = themeHeaderSelectBg;
                    ctx.fillRect(0, y, headerW, h);
                    ctx.fillStyle = themeBtnBg;
                    ctx.fillRect(headerW - 2, y, 2, h);
                    ctx.font = boldHeaderFont;
                } else {
                    ctx.font = baseHeaderFont;
                }

                ctx.fillStyle = isSelected ? themeHeaderAccent : gridHeaderText;
                ctx.fillText(String(r + 1), headerW / 2, y + h / 2);

                const nextRowHidden = (r + 1 < sheet.rowCount) && this.getRowHeight(r + 1, sheet) <= 0;
                if (nextRowHidden) {
                    ctx.strokeStyle = themeBtnBg;
                    ctx.beginPath();
                    ctx.moveTo(0, y + h - 1.5);
                    ctx.lineTo(headerW, y + h - 1.5);
                    ctx.moveTo(0, y + h + 0.5);
                    ctx.lineTo(headerW, y + h + 0.5);
                    ctx.stroke();
                } else {
                    ctx.strokeStyle = gridLine;
                    ctx.beginPath();
                    ctx.moveTo(0, y + h + 0.5);
                    ctx.lineTo(headerW, y + h + 0.5);
                    ctx.stroke();
                }
            }
            ctx.restore();

            if (hasFrozenRow) {
                for (let r = 0; r <= frozenRowEnd; r++) {
                    const h0 = this.getRowHeight(r, sheet);
                    if (h0 <= 0) continue;
                    const y0 = headerH + this.getRowTop(r, sheet);
                    const isSelected0 = isAll || (!isWholeCol && allSels.some(s => {
                        const sMinR = Math.min(s.r0, s.r1);
                        const sMaxR = Math.max(s.r0, s.r1);
                        return r >= sMinR && r <= sMaxR;
                    }));
                    ctx.fillStyle = isSelected0 ? themeHeaderSelectBg : gridHeaderBg;
                    ctx.fillRect(0, y0, headerW, h0);
                    if (isSelected0) {
                        ctx.fillStyle = themeBtnBg;
                        ctx.fillRect(headerW - 2, y0, 2, h0);
                        ctx.font = boldHeaderFont;
                    } else {
                        ctx.font = baseHeaderFont;
                    }
                    ctx.fillStyle = isSelected0 ? themeHeaderAccent : gridHeaderText;
                    ctx.fillText(String(r + 1), headerW / 2, y0 + h0 / 2);
                    ctx.strokeStyle = gridLine;
                    ctx.beginPath();
                    ctx.moveTo(0, y0 + h0 + 0.5);
                    ctx.lineTo(headerW, y0 + h0 + 0.5);
                    ctx.stroke();
                }
            }

            ctx.strokeStyle = gridLine;
            ctx.beginPath();
            ctx.moveTo(headerW + 0.5, headerH);
            ctx.lineTo(headerW + 0.5, height);
            ctx.stroke();

            ctx.fillStyle = gridHeaderBg;
            ctx.fillRect(0, 0, headerW, headerH);
            ctx.strokeStyle = gridLine;
            ctx.beginPath();
            ctx.moveTo(headerW + 0.5, 0);
            ctx.lineTo(headerW + 0.5, headerH);
            ctx.moveTo(0, headerH + 0.5);
            ctx.lineTo(headerW, headerH + 0.5);
            ctx.stroke();

            ctx.save();
            ctx.beginPath();
            ctx.rect(headerW, headerH, width - headerW, height - headerH);
            ctx.clip();

            allSels.forEach(s => {
                const sMinR = Math.min(s.r0, s.r1);
                const sMaxR = Math.max(s.r0, s.r1);
                const sMinC = Math.min(s.c0, s.c1);
                const sMaxC = Math.max(s.c0, s.c1);

                const isFrozenSingleRow = hasFrozenRow && sMaxR <= frozenRowEnd;
                const isFrozenSingleCol = hasFrozenCol && sMaxC <= frozenColEnd;
                const sX0 = this.getColLeft(sMinC, sheet) + headerW - (isFrozenSingleCol ? 0 : this.scrollLeft);
                const sY0 = this.getRowTop(sMinR, sheet) + headerH - (isFrozenSingleRow ? 0 : this.scrollTop);
                let sW = 0, sH = 0;
                for (let c = sMinC; c <= sMaxC; c++) sW += this.getColWidth(c, sheet);
                for (let r = sMinR; r <= sMaxR; r++) sH += this.getRowHeight(r, sheet);

                const sIsSingle = (sMinR === sMaxR && sMinC === sMaxC) ||
                    (merges[`${sMinR}_${sMinC}`] && merges[`${sMinR}_${sMinC}`].rs === (sMaxR - sMinR + 1) && merges[`${sMinR}_${sMinC}`].cs === (sMaxC - sMinC + 1));

                const left = Math.round(sX0);
                const top = Math.round(sY0);
                const right = Math.round(sX0 + sW);
                const bottom = Math.round(sY0 + sH);

                const boxX = Math.max(headerW, left);
                const boxY = Math.max(headerH, top);
                const boxR = Math.min(width, right);
                const boxB = Math.min(height, bottom);
                const boxW = Math.max(1, boxR - boxX);
                const boxH = Math.max(1, boxB - boxY);

                // 仅在非编辑模式下由 Canvas 绘制选区内填充与边框 (编辑模式由 DOM 单元格编辑器负责呈现)
                if (!this.isEditing) {
                    if (sIsSingle) {
                        ctx.fillStyle = themeSelectFill;
                        ctx.fillRect(boxX + 2, boxY + 2, Math.max(0, boxW - 4), Math.max(0, boxH - 4));
                    }
                    ctx.strokeStyle = themeBtnBg;
                    ctx.lineWidth = 1.5;
                    ctx.strokeRect(boxX, boxY, boxW, boxH);
                }

                if (s === primarySel && boxR <= width + 6 && boxB <= height + 6) {
                    ctx.fillStyle = themeBtnBg;
                    ctx.fillRect(Math.round(boxR - 3), Math.round(boxB - 3), 6, 6);
                }
            });

            if (this.isAutofilling && this.autofillTarget && this.autofillDirection && this.autofillSource) {
                const src = this.autofillSource;
                const tgt = this.autofillTarget;
                const dir = this.autofillDirection;

                let prevR0 = src.r0, prevR1 = src.r1, prevC0 = src.c0, prevC1 = src.c1;
                if (dir === 'down') {
                    prevR0 = src.r1 + 1;
                    prevR1 = tgt.r1;
                } else if (dir === 'up') {
                    prevR0 = tgt.r0;
                    prevR1 = src.r0 - 1;
                } else if (dir === 'right') {
                    prevC0 = src.c1 + 1;
                    prevC1 = tgt.c1;
                } else if (dir === 'left') {
                    prevC0 = tgt.c0;
                    prevC1 = src.c0 - 1;
                }

                if (prevR0 <= prevR1 && prevC0 <= prevC1) {
                    const tX0 = this.getColLeft(prevC0, sheet) + headerW - this.scrollLeft;
                    const tY0 = this.getRowTop(prevR0, sheet) + headerH - this.scrollTop;
                    let tW = 0, tH = 0;
                    for (let c = prevC0; c <= prevC1; c++) tW += this.getColWidth(c, sheet);
                    for (let r = prevR0; r <= prevR1; r++) tH += this.getRowHeight(r, sheet);

                    ctx.save();
                    ctx.beginPath();
                    ctx.rect(headerW, headerH, width - headerW, height - headerH);
                    ctx.clip();

                    ctx.fillStyle = hexToRgba(themeBtnBg, 0.12);
                    ctx.fillRect(tX0, tY0, tW, tH);

                    ctx.strokeStyle = themeBtnBg;
                    ctx.lineWidth = 1.5;
                    ctx.setLineDash([4, 3]);
                    ctx.strokeRect(Math.round(tX0) + 0.5, Math.round(tY0) + 0.5, Math.max(1, Math.round(tW) - 1), Math.max(1, Math.round(tH) - 1));
                    ctx.restore();

                    const previewText = this._getAutofillPreviewText(src, tgt, dir);
                    if (previewText !== null && previewText !== undefined && previewText !== '') {
                        const text = String(previewText);
                        ctx.save();
                        ctx.font = '11px -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif';
                        const textW = ctx.measureText(text).width;
                        const badgeW = Math.max(26, Math.round(textW + 16));
                        const badgeH = 22;

                        let badgeX = Math.round(tX0 + tW + 6);
                        let badgeY = Math.round(tY0 + tH + 6);
                        if (dir === 'up') {
                            badgeY = Math.round(tY0 - badgeH - 6);
                            badgeX = Math.round(tX0 + tW + 6);
                        } else if (dir === 'left') {
                            badgeX = Math.round(tX0 - badgeW - 6);
                            badgeY = Math.round(tY0 + tH + 6);
                        }

                        if (badgeX + badgeW > width - 8) badgeX = width - badgeW - 8;
                        if (badgeY + badgeH > height - 8) badgeY = height - badgeH - 8;
                        if (badgeX < headerW + 4) badgeX = headerW + 4;
                        if (badgeY < headerH + 4) badgeY = headerH + 4;

                        ctx.shadowColor = 'rgba(0, 0, 0, 0.18)';
                        ctx.shadowBlur = 6;
                        ctx.shadowOffsetX = 0;
                        ctx.shadowOffsetY = 2;
                        const activeTheme = document.body.getAttribute('data-theme');
                        const isDark = activeTheme === 'dark' || (activeTheme === 'custom' && document.body.getAttribute('data-custom-mode') === 'dark');
                        ctx.fillStyle = isDark ? readCssVar('--surface-card', '#262624') : '#ffffff';
                        ctx.strokeStyle = themeBtnBg;
                        ctx.lineWidth = 1;

                        const rad = 4;
                        ctx.beginPath();
                        ctx.moveTo(badgeX + rad, badgeY);
                        ctx.lineTo(badgeX + badgeW - rad, badgeY);
                        ctx.arcTo(badgeX + badgeW, badgeY, badgeX + badgeW, badgeY + rad, rad);
                        ctx.lineTo(badgeX + badgeW, badgeY + badgeH - rad);
                        ctx.arcTo(badgeX + badgeW, badgeY + badgeH, badgeX + badgeW - rad, badgeY + badgeH, rad);
                        ctx.lineTo(badgeX + rad, badgeY + badgeH);
                        ctx.arcTo(badgeX, badgeY + badgeH, badgeX, badgeY + badgeH - rad, rad);
                        ctx.lineTo(badgeX, badgeY + rad);
                        ctx.arcTo(badgeX, badgeY, badgeX + rad, badgeY, rad);
                        ctx.closePath();
                        ctx.fill();

                        ctx.shadowColor = 'transparent';
                        ctx.stroke();

                        ctx.fillStyle = isDark ? '#f8fafc' : '#0f172a';
                        ctx.textAlign = 'center';
                        ctx.textBaseline = 'middle';
                        ctx.fillText(text, badgeX + badgeW / 2, badgeY + badgeH / 2);
                        ctx.restore();
                    }
                }
            }

            if (this.copiedRange) {
                const cr = this.copiedRange;
                const crMinR = Math.min(cr.r0, cr.r1);
                const crMaxR = Math.max(cr.r0, cr.r1);
                const crMinC = Math.min(cr.c0, cr.c1);
                const crMaxC = Math.max(cr.c0, cr.c1);
                const cX0 = this.getColLeft(crMinC, sheet) + headerW - this.scrollLeft;
                const cY0 = this.getRowTop(crMinR, sheet) + headerH - this.scrollTop;
                let cW = 0, cH = 0;
                for (let c = crMinC; c <= crMaxC; c++) cW += this.getColWidth(c, sheet);
                for (let r = crMinR; r <= crMaxR; r++) cH += this.getRowHeight(r, sheet);

                ctx.save();
                ctx.beginPath();
                ctx.rect(headerW, headerH, width - headerW, height - headerH);
                ctx.clip();
                ctx.strokeStyle = cr.isCut ? '#ef4444' : '#2563eb';
                ctx.lineWidth = 1.5;
                ctx.setLineDash([4, 4]);
                ctx.strokeRect(Math.round(cX0) + 0.5, Math.round(cY0) + 0.5, Math.max(1, Math.round(cW) - 1), Math.max(1, Math.round(cH) - 1));
                ctx.restore();
            }

            if (this.isEditing && this.formulaRefHighlight) {
                const fr = this.formulaRefHighlight;
                const frMinR = Math.min(fr.r0, fr.r1);
                const frMaxR = Math.max(fr.r0, fr.r1);
                const frMinC = Math.min(fr.c0, fr.c1);
                const frMaxC = Math.max(fr.c0, fr.c1);
                const fX0 = this.getColLeft(frMinC, sheet) + headerW - this.scrollLeft;
                const fY0 = this.getRowTop(frMinR, sheet) + headerH - this.scrollTop;
                let fW = 0, fH = 0;
                for (let c = frMinC; c <= frMaxC; c++) fW += this.getColWidth(c, sheet);
                for (let r = frMinR; r <= frMaxR; r++) fH += this.getRowHeight(r, sheet);

                ctx.save();
                ctx.beginPath();
                ctx.rect(headerW, headerH, width - headerW, height - headerH);
                ctx.clip();
                ctx.strokeStyle = '#8b5cf6';
                ctx.lineWidth = 2;
                ctx.setLineDash([3, 3]);
                ctx.strokeRect(Math.round(fX0) + 0.5, Math.round(fY0) + 0.5, Math.max(1, Math.round(fW) - 1), Math.max(1, Math.round(fH) - 1));
                ctx.restore();
            }
            ctx.restore();

            ctx.restore();

            this.updateAllPostilPositions();
            this.updateFilterOptions();
            if (this.isEditing && this.editingCell && this.editor) {
                const rect = this.getCellRect(this.editingCell.r, this.editingCell.c, sheet);
                this.editor.style.left = `${rect.left}px`;
                this.editor.style.top = `${rect.top}px`;
                this.editor.style.width = `${rect.width}px`;
                this.editor.style.height = `${rect.height}px`;
            }
        }

        resize() {
            if (!this.canvas || !this.stage) return;
            const dpr = window.devicePixelRatio || 1;
            const rect = this.stage.getBoundingClientRect();
            if (rect.width <= 0 || rect.height <= 0) return;
            this.canvas.width = rect.width * dpr;
            this.canvas.height = rect.height * dpr;
            this.canvas.style.width = `${rect.width}px`;
            this.canvas.style.height = `${rect.height}px`;
            this.render();
            this._layoutToolbarOverflow();
        }

        _layoutToolbarOverflow() {
            if (!this.container) return;
            const editorEl = this.container.querySelector('#odinsheet-wa-editor');
            const moreBtn = this.container.querySelector('#odinsheet-icon-morebtn');
            const moreDiv = this.moreBtnDiv || this.container.querySelector('#odinsheet-icon-morebtn-div');
            if (!editorEl || !moreBtn || !moreDiv) return;

            const avail = editorEl.clientWidth - 16;
            if (avail <= 0) return;

            if (!Array.isArray(this._toolbarItems) || this._toolbarItems.length === 0) {
                this._toolbarItems = Array.from(editorEl.children).filter(el => el !== moreBtn);
            }
            const items = this._toolbarItems;
            if (items.length === 0) return;

            // 先将所有按钮归位主栏测量真实宽度，再按可用宽度动态收纳末尾溢出项至 More 浮层
            moreBtn.style.display = 'none';
            moreBtn.style.marginLeft = '';
            moreDiv.style.display = 'none';
            for (const el of items) {
                if (el.parentNode !== editorEl) {
                    editorEl.insertBefore(el, moreBtn);
                }
            }

            const minGap = 4;
            const maxGap = 14;
            const widths = items.map(el => Math.ceil(el.getBoundingClientRect().width) || el.offsetWidth || 24);
            const totalBase = widths.reduce((sum, w) => sum + w, 0);

            if (totalBase + (items.length - 1) * minGap <= avail) {
                const idealGap = Math.min(maxGap, Math.max(minGap, Math.floor((avail - totalBase) / Math.max(1, items.length - 1))));
                editorEl.style.gap = `${idealGap}px`;
                return;
            }

            moreBtn.style.display = 'inline-flex';
            const moreW = Math.ceil(moreBtn.getBoundingClientRect().width) || moreBtn.offsetWidth || 54;
            const budget = avail - moreW - minGap;

            let used = 0;
            let splitIdx = items.length;
            for (let i = 0; i < items.length; i++) {
                const nextUsed = i === 0 ? widths[i] : used + minGap + widths[i];
                if (nextUsed > budget) {
                    splitIdx = Math.max(1, i);
                    break;
                }
                used = nextUsed;
            }

            editorEl.style.gap = `${minGap}px`;
            moreBtn.style.marginLeft = 'auto';
            for (let i = splitIdx; i < items.length; i++) {
                moreDiv.appendChild(items[i]);
            }
        }

        startEdit(r, c, initialChar = null) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            const m = this.getMergeAt(sheet, r, c);
            const targetR = m ? m.r : r;
            const targetC = m ? m.c : c;

            this.isEditing = true;
            this.editingCell = { r: targetR, c: targetC };
            const cell = sheet.getCell(targetR, targetC);
            const rect = this.getCellRect(targetR, targetC, sheet);

            this.editor.style.display = 'block';
            this.editor.style.left = `${rect.left}px`;
            this.editor.style.top = `${rect.top}px`;
            this.editor.style.width = `${rect.width}px`;
            this.editor.style.height = `${rect.height}px`;

            // 使用不透明背景遮盖底层 Canvas 文本，防止编辑时文字重影
            const editorStyle = (window.getComputedStyle && document.body) ? window.getComputedStyle(document.body) : null;
            const themeGridBg = (editorStyle?.getPropertyValue('--grid-bg') || editorStyle?.getPropertyValue('--bg-color') || '#ffffff').trim() || '#ffffff';
            const themeGridText = (editorStyle?.getPropertyValue('--grid-text') || '').trim() || 'inherit';
            this.editor.style.backgroundColor = (cell && cell.bg) ? cell.bg : themeGridBg;
            let editTextColor = (cell && cell.fc) ? cell.fc : themeGridText;
            if ((!cell || !cell.fc) && cell && cell.bg) {
                const bgHex = String(cell.bg).trim().replace('#', '');
                const fullHex = bgHex.length === 3 ? bgHex.split('').map(x => x + x).join('') : bgHex;
                if (/^[0-9a-f]{6}$/i.test(fullHex)) {
                    const lum = 0.299 * parseInt(fullHex.slice(0, 2), 16) + 0.587 * parseInt(fullHex.slice(2, 4), 16) + 0.114 * parseInt(fullHex.slice(4, 6), 16);
                    if (lum > 155) editTextColor = '#0d1b2a';
                }
            }
            this.editor.style.color = editTextColor;
            if (cell && cell.ff) this.editor.style.fontFamily = cell.ff;
            else this.editor.style.fontFamily = 'inherit';
            const baseFs = (cell && cell.fs) ? Number(cell.fs) : 13;
            this.editor.style.fontSize = `${Math.max(9, Math.round(baseFs * (this.zoomRatio || 1)))}px`;
            this.editor.style.fontWeight = (cell && cell.bl) ? 'bold' : 'normal';
            this.editor.style.fontStyle = (cell && cell.it) ? 'italic' : 'normal';
            if (cell && (cell.ht === '0' || cell.ht === 0 || cell.ht === 'center')) this.editor.style.textAlign = 'center';
            else if (cell && (cell.ht === '2' || cell.ht === 2 || cell.ht === 'right')) this.editor.style.textAlign = 'right';
            else this.editor.style.textAlign = 'left';

            const rawVal = (initialChar !== null) ? initialChar : (cell ? (cell.f || (cell.v !== null && cell.v !== undefined ? String(cell.v) : '')) : '');
            this.editor.value = rawVal;
            this.editor.focus();
            if (typeof this.editor.setSelectionRange === 'function') {
                this.editor.setSelectionRange(rawVal.length, rawVal.length);
            }

            this.editor.oninput = () => {
                this._formulaInjectedLast = false;
                if (this.functionboxCell) {
                    if (this.functionboxCell.value !== undefined) this.functionboxCell.value = this.editor.value;
                    else this.functionboxCell.innerText = this.editor.value;
                }
            };

            this.render();
        }

        stopEdit(commit = true) {
            if (!this.isEditing) return;
            const targetCoord = this.editingCell;
            this.isEditing = false;
            this.editingCell = null;
            this.formulaRefHighlight = null;
            this._formulaInjectedLast = false;
            this._formulaSelecting = null;
            this.editor.style.display = 'none';
            this.render();

            if (commit) {
                const sheet = this.getActiveSheet();
                if (sheet) {
                    const text = this.editor.value;
                    const baseR = targetCoord ? targetCoord.r : this.selection.activeR;
                    const baseC = targetCoord ? targetCoord.c : this.selection.activeC;
                    const m = this.getMergeAt(sheet, baseR, baseC);
                    const r = m ? m.r : baseR;
                    const c = m ? m.c : baseC;
                    const curCell = sheet.getCell(r, c);
                    const oldText = curCell ? (curCell.f || (curCell.v !== null && curCell.v !== undefined ? String(curCell.v) : '')) : '';
                    if (text !== oldText) {
                        this.takeSnapshot();
                        sheet.setCell(r, c, text);
                        sheet.recomputeFormulas();
                        this.render();
                        this._onSelectionChange();

                        if (this.hook && typeof this.hook.cellUpdated === 'function') {
                            try { this.hook.cellUpdated(r, c, text); } catch (_) {}
                        }
                        if (this.hook && typeof this.hook.updated === 'function') {
                            try { this.hook.updated(); } catch (_) {}
                        }
                    }
                }
            }
        }

        _onSelectionChange() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            const coordStr = formatA1(sel.r0, sel.c0, sel.r1, sel.c1);
            if (this.helpboxCell) {
                if (this.helpboxCell.value !== undefined) this.helpboxCell.value = coordStr;
                else this.helpboxCell.innerText = coordStr;
            }
            if (this._screenshotPickingRange) {
                this._updateScreenshotPickBannerRange(coordStr);
            }

            const activeCell = sheet.getCell(sel.activeR, sel.activeC);
            const formulaVal = activeCell ? (activeCell.f || (activeCell.v !== null && activeCell.v !== undefined ? String(activeCell.v) : '')) : '';
            if (this.functionboxCell && !this.isEditing) {
                if (this.functionboxCell.value !== undefined) this.functionboxCell.value = formulaVal;
                else this.functionboxCell.innerText = formulaVal;
            }

            const seenCells = new Set();
            let count = 0;
            let sum = 0;
            let numCount = 0;
            let maxVal = -Infinity;
            let minVal = Infinity;
            const allRanges = this.getAllSelectedRanges();
            for (const rSel of allRanges) {
                const rMinR = Math.min(rSel.r0, rSel.r1);
                const rMaxR = Math.max(rSel.r0, rSel.r1);
                const rMinC = Math.min(rSel.c0, rSel.c1);
                const rMaxC = Math.max(rSel.c0, rSel.c1);
                for (let r = rMinR; r <= rMaxR; r++) {
                    for (let c = rMinC; c <= rMaxC; c++) {
                        const cellKey = `${r}_${c}`;
                        if (seenCells.has(cellKey)) continue;
                        seenCells.add(cellKey);
                        const cl = sheet.getCell(r, c);
                        if (cl && (cl.v !== null && cl.v !== undefined && cl.v !== '')) {
                            count++;
                            const n = Number(cl.v);
                            if (!isNaN(n)) {
                                sum += n;
                                numCount++;
                                if (n > maxVal) maxVal = n;
                                if (n < minVal) minVal = n;
                            }
                        }
                    }
                }
            }

            if (this.statContent) {
                if (count === 0) {
                    this.statContent.innerHTML = '';
                    this.statContent.title = '';
                } else {
                    const fmtStat = (n) => Math.round(n * 10000) / 10000;
                    let html = `<span class="odinsheet-stat-cell" id="odinsheet-stat-count" data-val="${count}">${this.t('statCount')} ${count}</span>`;
                    if (numCount > 0) {
                        const roundSum = fmtStat(sum);
                        const roundAvg = fmtStat(sum / numCount);
                        const roundMax = fmtStat(maxVal);
                        const roundMin = fmtStat(minVal);
                        html += ` <span class="odinsheet-stat-cell" id="odinsheet-stat-sum" data-val="${roundSum}">${this.t('statSum')} ${roundSum}</span>`;
                        html += ` <span class="odinsheet-stat-cell" id="odinsheet-stat-average" data-val="${roundAvg}">${this.t('statAvg')} ${roundAvg}</span>`;
                        html += ` <span class="odinsheet-stat-cell" id="odinsheet-stat-max" data-val="${roundMax}">${this.t('statMax')} ${roundMax}</span>`;
                        html += ` <span class="odinsheet-stat-cell" id="odinsheet-stat-min" data-val="${roundMin}">${this.t('statMin')} ${roundMin}</span>`;
                    }
                    this.statContent.innerHTML = html;
                    this.statContent.title = this.statContent.textContent;
                }
            }

            const updateBtnActive = (id, active) => {
                const btn = this.container.querySelector(id);
                if (btn) {
                    if (active) btn.classList.add('odinsheet-toolbar-button-active');
                    else btn.classList.remove('odinsheet-toolbar-button-active');
                }
            };

            updateBtnActive('#odinsheet-icon-bold', activeCell?.bl == 1);
            updateBtnActive('#odinsheet-icon-italic', activeCell?.it == 1);
            updateBtnActive('#odinsheet-icon-strikethrough', activeCell?.cl == 1);
            updateBtnActive('#odinsheet-icon-underline', activeCell?.un == 1);
            updateBtnActive('#odinsheet-icon-merge-button', this.isRangeMerged(sheet, minR, maxR, minC, maxC));
            updateBtnActive('#odinsheet-icon-textwrap', activeCell?.tb == 1);

            const alignIcon = this.container.querySelector('#odinsheet-icon-align .odinsheet-icon-img');
            if (alignIcon && activeCell) {
                alignIcon.classList.remove('osa-icon-align-left', 'osa-icon-align-center', 'osa-icon-align-right');
                if (activeCell.ht == 0) alignIcon.classList.add('osa-icon-align-center');
                else if (activeCell.ht == 2) alignIcon.classList.add('osa-icon-align-right');
                else alignIcon.classList.add('osa-icon-align-left');
            }

            const getFormatLabel = (cell) => {
                const fa = cell?.ct?.fa;
                if (!fa || fa === 'General' || fa === 'general') return this.t('dataType');
                if (fa === '@') return this.t('fmtText');
                if (fa.includes('¥')) return this.t('fmtCny');
                if (fa.includes('$')) return this.t('fmtUsd');
                if (fa.includes('%')) return this.t('percent');
                if (fa.includes('E+')) return this.t('fmtSci');
                if (fa.includes('hh:mm') || fa.includes('h:mm')) return this.t('fmtTime');
                if (fa.includes('yyyy') || fa.includes('yy') || fa.includes('MM-dd')) return this.t('fmtDate');
                if (fa.includes('#') || fa.includes('0.0') || fa === '0') return this.t('fmtNumber');
                return this.t('dataType');
            };
            const fmtCaption = this.container.querySelector('#odinsheet-icon-fmt-other .odinsheet-toolbar-menu-button-caption');
            if (fmtCaption) {
                fmtCaption.textContent = getFormatLabel(activeCell);
            }

            const fontFamText = this.container.querySelector('#odinsheet-icon-font-family .odinsheet-toolbar-menu-button-caption');
            if (fontFamText) fontFamText.textContent = activeCell?.ff || 'Segoe UI';

            const fontSizeInput = this.container.querySelector('#odinsheet-icon-font-size .odinsheet-toolbar-combo-button-input');
            if (fontSizeInput && document.activeElement !== fontSizeInput) {
                fontSizeInput.value = activeCell?.fs || '10';
            }

            const txtBar = this.container.querySelector('#odinsheet-icon-text-color .text-color-bar');
            if (txtBar) txtBar.style.backgroundColor = activeCell?.fc || this.lastTextColor || '#000000';

            const bgBar = this.container.querySelector('#odinsheet-icon-cell-color .text-color-bar');
            if (bgBar) {
                if (activeCell?.bg) {
                    bgBar.style.backgroundColor = activeCell.bg;
                } else if (!this._userCustomCellColor) {
                    bgBar.style.backgroundColor = this.getThemeColors().light;
                }
            }

            if (typeof window !== 'undefined' && window.OSA?.ui?.updateSelectionBadge) {
                window.OSA.ui.updateSelectionBadge(coordStr, sheet?.name);
            }
        }

        _scrollBy(dx, dy, { sync = false } = {}) {
            const sheet = this.getActiveSheet();
            if (!sheet) return false;
            const nextLeft = Math.max(0, this.scrollLeft + dx);
            const nextTop = Math.max(0, this.scrollTop + dy);
            if (nextLeft === this.scrollLeft && nextTop === this.scrollTop) return false;
            this.scrollLeft = nextLeft;
            this.scrollTop = nextTop;
            this.render(sync);
            if (this.scrollX) this.scrollX.scrollLeft = this.scrollLeft;
            if (this.scrollY) this.scrollY.scrollTop = this.scrollTop;
            return true;
        }

        _cancelTouchMomentum() {
            if (this._touchMomentumRafId) {
                if (typeof cancelAnimationFrame === 'function') {
                    cancelAnimationFrame(this._touchMomentumRafId);
                }
                this._touchMomentumRafId = 0;
                return true;
            }
            return false;
        }

        _startTouchMomentum(vx, vy) {
            this._cancelTouchMomentum();
            if (typeof requestAnimationFrame !== 'function') return;
            let curVx = vx;
            let curVy = vy;
            let prevTime = (typeof performance !== 'undefined' && performance.now) ? performance.now() : Date.now();
            const step = (now) => {
                const curNow = typeof now === 'number' ? now : ((typeof performance !== 'undefined' && performance.now) ? performance.now() : Date.now());
                const dt = Math.min(32, Math.max(1, curNow - prevTime));
                prevTime = curNow;
                const prevLeft = this.scrollLeft;
                const prevTop = this.scrollTop;
                const moved = this._scrollBy(-curVx * dt, -curVy * dt, { sync: true });
                if (this.scrollLeft === prevLeft) curVx = 0;
                if (this.scrollTop === prevTop) curVy = 0;
                const decay = Math.pow(0.92, dt / 16);
                curVx *= decay;
                curVy *= decay;
                if (!moved || Math.hypot(curVx, curVy) < 0.04) {
                    this._touchMomentumRafId = 0;
                    return;
                }
                this._touchMomentumRafId = requestAnimationFrame(step);
            };
            this._touchMomentumRafId = requestAnimationFrame(step);
        }

        _dismissTouchPopups() {
            if (this.dropdownMenu) this.dropdownMenu.style.display = 'none';
            if (this.cellContextMenu) this.cellContextMenu.style.display = 'none';
            if (this.sheetContextMenu) this.sheetContextMenu.style.display = 'none';
            if (this.colorPalette) this.colorPalette.style.display = 'none';
            if (this.moreBtnDiv) this.moreBtnDiv.style.display = 'none';
        }

        _resolveEditingClick(x, y, { allowDragSelect = false } = {}) {
            if (!this.isEditing) return false;
            const editorVal = this.editor?.value ?? '';
            if (editorVal.trim().startsWith('=')) {
                const hit = this.hitTest(x, y);
                if (hit && hit.type === 'cell') {
                    const sheet = this.getActiveSheet();
                    const m = sheet ? this.getMergeAt(sheet, hit.r, hit.c) : null;
                    const r0 = m ? m.r : hit.r;
                    const c0 = m ? m.c : hit.c;
                    const r1 = m ? m.r + m.rs - 1 : hit.r;
                    const c1 = m ? m.c + m.cs - 1 : hit.c;
                    const refStr = formatA1(r0, c0, r1, c1);

                    const lastTokenMatch = this.editor.value.match(/(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$/);
                    if (lastTokenMatch && this._formulaInjectedLast) {
                        this.editor.value = this.editor.value.slice(0, -lastTokenMatch[0].length) + refStr;
                    } else {
                        this.editor.value += refStr;
                    }
                    this._formulaInjectedLast = true;
                    if (allowDragSelect) {
                        this._formulaSelecting = { startR: r0, startC: c0 };
                    }
                    if (this.functionboxCell) {
                        if (this.functionboxCell.value !== undefined) this.functionboxCell.value = this.editor.value;
                        else this.functionboxCell.innerText = this.editor.value;
                    }
                    this.editor.focus();
                    if (typeof this.editor.setSelectionRange === 'function') {
                        this.editor.setSelectionRange(this.editor.value.length, this.editor.value.length);
                    }
                    this.formulaRefHighlight = { r0, r1, c0, c1 };
                    this.render();
                    return true;
                }
            }
            this.formulaRefHighlight = null;
            this._formulaInjectedLast = false;
            this.stopEdit(true);
            return false;
        }

        _applyHitSelection(hit, sheet, { shiftKey = false, ctrlOrMeta = false, isSelecting = false, clientX = null, clientY = null } = {}) {
            if (!hit || !sheet) return null;

            if (hit.type === 'cell') {
                let r0 = hit.r, r1 = hit.r, c0 = hit.c, c1 = hit.c;
                let activeR = hit.r, activeC = hit.c;
                const m = this.getMergeAt(sheet, hit.r, hit.c);
                if (m) {
                    r0 = m.r;
                    r1 = m.r + m.rs - 1;
                    c0 = m.c;
                    c1 = m.c + m.cs - 1;
                    activeR = m.r;
                    activeC = m.c;
                }

                if (shiftKey) {
                    const anchorR = this.selectionAnchor?.r ?? this.selection.activeR ?? activeR;
                    const anchorC = this.selectionAnchor?.c ?? this.selection.activeC ?? activeC;
                    this.selectionAnchor = { r: anchorR, c: anchorC };
                    this.selectionHeaderDrag = null;
                    const exp = this.expandSelectionToMerges(sheet, {
                        r0: Math.min(anchorR, r0),
                        r1: Math.max(anchorR, r1),
                        c0: Math.min(anchorC, c0),
                        c1: Math.max(anchorC, c1)
                    });
                    this.selection.r0 = exp.r0; this.selection.r1 = exp.r1;
                    this.selection.c0 = exp.c0; this.selection.c1 = exp.c1;
                    this.selection.activeR = anchorR;
                    this.selection.activeC = anchorC;
                    this.selection.isSelecting = Boolean(this._screenshotPickingRange);
                    if (!this.selections.includes(this.selection)) {
                        this.selections.push(this.selection);
                    }
                } else if (ctrlOrMeta) {
                    const clickedCell = sheet.getCell(hit.r, hit.c);
                    if (clickedCell?.link && !this._screenshotPickingRange) {
                        this._openCellLink(clickedCell.link);
                        this.selectionAnchor = { r: activeR, c: activeC };
                        this.selectionHeaderDrag = null;
                        this.selection.r0 = r0;
                        this.selection.c0 = c0;
                        this.selection.r1 = r1;
                        this.selection.c1 = c1;
                        this.selection.activeR = activeR;
                        this.selection.activeC = activeC;
                        this.selection.isSelecting = false;
                        this.selections = [this.selection];
                        this.render();
                        this._onSelectionChange();
                        return { type: 'cell', activeR, activeC };
                    }
                    const newSel = { r0, c0, r1, c1, activeR, activeC, isSelecting };
                    this.selectionAnchor = { r: activeR, c: activeC };
                    this.selectionHeaderDrag = null;
                    this.selection = newSel;
                    if (!Array.isArray(this.selections)) this.selections = [];
                    this.selections.push(newSel);
                    if (isSelecting && clientX !== null && clientY !== null) {
                        this._startEdgeAutoScroll(clientX, clientY);
                    }
                } else {
                    this.selectionAnchor = { r: activeR, c: activeC };
                    this.selectionHeaderDrag = null;
                    this.selection.r0 = r0;
                    this.selection.c0 = c0;
                    this.selection.r1 = r1;
                    this.selection.c1 = c1;
                    this.selection.activeR = activeR;
                    this.selection.activeC = activeC;
                    this.selection.isSelecting = isSelecting;
                    this.selections = [this.selection];
                    if (isSelecting && clientX !== null && clientY !== null) {
                        this._startEdgeAutoScroll(clientX, clientY);
                    }
                }
                this.render();
                this._onSelectionChange();
                return { type: 'cell', activeR, activeC };
            }

            if (hit.type === 'col-header') {
                if (shiftKey) {
                    const anchorC = this.selectionAnchor?.c ?? this.selection.activeC ?? hit.c;
                    this.selectionAnchor = { r: 0, c: anchorC };
                    this.selectionHeaderDrag = 'col';
                    this.selection.c0 = Math.min(anchorC, hit.c);
                    this.selection.c1 = Math.max(anchorC, hit.c);
                    this.selection.r0 = 0;
                    this.selection.r1 = sheet.rowCount - 1;
                    this.selection.activeR = 0;
                    this.selection.activeC = anchorC;
                    this.selection.isSelecting = false;
                    if (!this.selections.includes(this.selection)) this.selections.push(this.selection);
                } else if (ctrlOrMeta) {
                    const newSel = { r0: 0, r1: sheet.rowCount - 1, c0: hit.c, c1: hit.c, activeR: 0, activeC: hit.c, isSelecting };
                    this.selectionAnchor = { r: 0, c: hit.c };
                    this.selectionHeaderDrag = 'col';
                    this.selection = newSel;
                    if (!Array.isArray(this.selections)) this.selections = [];
                    this.selections.push(newSel);
                    if (isSelecting && clientX !== null && clientY !== null) {
                        this._startEdgeAutoScroll(clientX, clientY);
                    }
                } else {
                    this.selectionAnchor = { r: 0, c: hit.c };
                    this.selectionHeaderDrag = 'col';
                    this.selection.r0 = 0;
                    this.selection.r1 = sheet.rowCount - 1;
                    this.selection.c0 = hit.c;
                    this.selection.c1 = hit.c;
                    this.selection.activeR = 0;
                    this.selection.activeC = hit.c;
                    this.selection.isSelecting = isSelecting;
                    this.selections = [this.selection];
                    if (isSelecting && clientX !== null && clientY !== null) {
                        this._startEdgeAutoScroll(clientX, clientY);
                    }
                }
                this.render();
                this._onSelectionChange();
                return { type: 'col-header', activeR: 0, activeC: hit.c };
            }

            if (hit.type === 'row-header') {
                if (shiftKey) {
                    const anchorR = this.selectionAnchor?.r ?? this.selection.activeR ?? hit.r;
                    this.selectionAnchor = { r: anchorR, c: 0 };
                    this.selectionHeaderDrag = 'row';
                    this.selection.r0 = Math.min(anchorR, hit.r);
                    this.selection.r1 = Math.max(anchorR, hit.r);
                    this.selection.c0 = 0;
                    this.selection.c1 = sheet.colCount - 1;
                    this.selection.activeR = anchorR;
                    this.selection.activeC = 0;
                    this.selection.isSelecting = false;
                    if (!this.selections.includes(this.selection)) this.selections.push(this.selection);
                } else if (ctrlOrMeta) {
                    const newSel = { r0: hit.r, r1: hit.r, c0: 0, c1: sheet.colCount - 1, activeR: hit.r, activeC: 0, isSelecting };
                    this.selectionAnchor = { r: hit.r, c: 0 };
                    this.selectionHeaderDrag = 'row';
                    this.selection = newSel;
                    if (!Array.isArray(this.selections)) this.selections = [];
                    this.selections.push(newSel);
                    if (isSelecting && clientX !== null && clientY !== null) {
                        this._startEdgeAutoScroll(clientX, clientY);
                    }
                } else {
                    this.selectionAnchor = { r: hit.r, c: 0 };
                    this.selectionHeaderDrag = 'row';
                    this.selection.r0 = hit.r;
                    this.selection.r1 = hit.r;
                    this.selection.c0 = 0;
                    this.selection.c1 = sheet.colCount - 1;
                    this.selection.activeR = hit.r;
                    this.selection.activeC = 0;
                    this.selection.isSelecting = isSelecting;
                    this.selections = [this.selection];
                    if (isSelecting && clientX !== null && clientY !== null) {
                        this._startEdgeAutoScroll(clientX, clientY);
                    }
                }
                this.render();
                this._onSelectionChange();
                return { type: 'row-header', activeR: hit.r, activeC: 0 };
            }

            if (hit.type === 'corner') {
                this.selectAll();
                if (this._screenshotPickingRange) {
                    this.finishScreenshotRangePick(true);
                }
                return { type: 'corner', activeR: 0, activeC: 0 };
            }

            return null;
        }

        _handleTouchTap(x, y) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            if (this.functionboxCell && typeof document !== 'undefined' && document.activeElement === this.functionboxCell) {
                this.functionboxCell.blur();
            }

            if (this._resolveEditingClick(x, y, { allowDragSelect: false })) return;

            const hit = this.hitTest(x, y);
            const result = this._applyHitSelection(hit, sheet, { isSelecting: false });
            if (!result || result.type !== 'cell') {
                this._lastTouchTap = null;
                return;
            }
            if (this._screenshotPickingRange) {
                this.finishScreenshotRangePick(true);
                this._lastTouchTap = null;
                return;
            }
            const now = (typeof performance !== 'undefined' && performance.now) ? performance.now() : Date.now();
            const isDoubleTap = Boolean(
                this._lastTouchTap &&
                (now - this._lastTouchTap.time <= 320) &&
                this._lastTouchTap.r === result.activeR &&
                this._lastTouchTap.c === result.activeC
            );
            if (isDoubleTap) {
                this._lastTouchTap = null;
                this.startEdit(result.activeR, result.activeC);
            } else {
                this._lastTouchTap = { time: now, r: result.activeR, c: result.activeC };
            }
        }

        _bindEvents() {
            this._abortController = new AbortController();
            const sigOpt = { signal: this._abortController.signal };

            window.addEventListener('resize', () => this.resize(), sigOpt);
            window.addEventListener('orientationchange', () => {
                this.resize();
                if (this._orientationResizeTimer) clearTimeout(this._orientationResizeTimer);
                this._orientationResizeTimer = setTimeout(() => {
                    this._orientationResizeTimer = 0;
                    this.resize();
                }, 180);
            }, sigOpt);

            this.stage.addEventListener('wheel', (e) => {
                if (e.ctrlKey || e.metaKey) return;
                const sheet = this.getActiveSheet();
                if (!sheet) return;

                let dx = e.deltaX;
                let dy = e.deltaY;
                if (e.shiftKey && dx === 0 && dy !== 0) {
                    dx = dy;
                    dy = 0;
                }

                this.scrollLeft = Math.max(0, this.scrollLeft + dx);
                this.scrollTop = Math.max(0, this.scrollTop + dy);

                if (this.scrollX) this.scrollX.scrollLeft = this.scrollLeft;
                if (this.scrollY) this.scrollY.scrollTop = this.scrollTop;

                this.render();
                e.preventDefault();
            }, { passive: false });

            if (this.scrollX) {
                this.scrollX.addEventListener('scroll', () => {
                    if (this._touchState?.isPanning || this._touchMomentumRafId || Math.abs(this.scrollX.scrollLeft - this.scrollLeft) < 1) return;
                    this.scrollLeft = this.scrollX.scrollLeft;
                    this.render();
                });
            }
            if (this.scrollY) {
                this.scrollY.addEventListener('scroll', () => {
                    if (this._touchState?.isPanning || this._touchMomentumRafId || Math.abs(this.scrollY.scrollTop - this.scrollTop) < 1) return;
                    this.scrollTop = this.scrollY.scrollTop;
                    this.render();
                });
            }
            if (this.navHomeBtn) {
                this.navHomeBtn.addEventListener('click', (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    this.scrollToLeftEdgeOrOrigin();
                });
            }
            if (this.navLastBtn) {
                this.navLastBtn.addEventListener('click', (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    this.scrollToLastDataCell();
                });
            }

            const themeObserver = new MutationObserver(() => {
                if (!this._userCustomCellColor) {
                    const curTheme = this.getThemeColors();
                    const cellBar = this.container.querySelector('#odinsheet-icon-cell-color .text-color-bar');
                    if (cellBar) cellBar.style.backgroundColor = curTheme.light;
                }
            });
            themeObserver.observe(document.body, { attributes: true, attributeFilter: ['data-theme', 'data-custom-hue', 'data-custom-mode'] });
            this._themeObserver = themeObserver;

            this.canvas.addEventListener('mousemove', (e) => {
                if (this.resizing || this.selection?.isSelecting || this.isAutofilling) return;
                if (this._screenshotPickingRange) {
                    this.hoverResize = null;
                    this.hoverHandle = false;
                    this.canvas.style.cursor = 'crosshair';
                    return;
                }
                const sheet = this.getActiveSheet();
                if (!sheet) return;

                const headerH = this.getHeaderRowHeight();
                const headerW = this.getHeaderColWidth();
                const rect = this.canvas.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;

                const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd } = this._getFrozenMetrics(sheet);

                if (y >= 0 && y <= headerH && x > headerW) {
                    let foundCol = -1;
                    let curLeft = 0;
                    for (let c = 0; c < sheet.colCount; c++) {
                        const w = this.getColWidth(c, sheet);
                        const cRight = curLeft + headerW - ((hasFrozenCol && c <= frozenColEnd) ? 0 : this.scrollLeft) + w;
                        if (Math.abs(x - cRight) <= 4) {
                            foundCol = c;
                            break;
                        }
                        curLeft += w;
                    }
                    if (foundCol >= 0) {
                        this.canvas.style.cursor = 'col-resize';
                        this.hoverResize = { type: 'col', index: foundCol };
                        return;
                    }
                } else if (x >= 0 && x <= headerW && y > headerH) {
                    let foundRow = -1;
                    let curTop = 0;
                    for (let r = 0; r < sheet.rowCount; r++) {
                        const h = this.getRowHeight(r, sheet);
                        if (h <= 0) continue;
                        const rBottom = curTop + headerH - ((hasFrozenRow && r <= frozenRowEnd) ? 0 : this.scrollTop) + h;
                        if (Math.abs(y - rBottom) <= 4) {
                            foundRow = r;
                            break;
                        }
                        curTop += h;
                    }
                    if (foundRow >= 0) {
                        this.canvas.style.cursor = 'row-resize';
                        this.hoverResize = { type: 'row', index: foundRow };
                        return;
                    }
                }

                this.hoverResize = null;
                const curSel = this.selection;
                this.hoverHandle = false;
                if (curSel && x > headerW && y > headerH) {
                    const maxR = Math.max(curSel.r0, curSel.r1);
                    const maxC = Math.max(curSel.c0, curSel.c1);
                    const isFrozenAllRow = hasFrozenRow && maxR <= frozenRowEnd;
                    const isFrozenAllCol = hasFrozenCol && maxC <= frozenColEnd;
                    const handleX = this.getColLeft(maxC, sheet) + headerW - (isFrozenAllCol ? 0 : this.scrollLeft) + this.getColWidth(maxC, sheet);
                    const handleY = this.getRowTop(maxR, sheet) + headerH - (isFrozenAllRow ? 0 : this.scrollTop) + this.getRowHeight(maxR, sheet);
                    if (Math.abs(x - handleX) <= 7 && Math.abs(y - handleY) <= 7) {
                        this.canvas.style.cursor = 'crosshair';
                        this.hoverHandle = true;
                        return;
                    }
                }
                this.canvas.style.cursor = (x > headerW && y > headerH) ? 'cell' : 'default';

                const hit = this.hitTest(x, y);
                if (hit && hit.type === 'cell') {
                    const cCell = sheet.getCell(hit.r, hit.c);
                    if (cCell?.link && (e.ctrlKey || e.metaKey)) {
                        this.canvas.style.cursor = 'pointer';
                    }
                    if (cCell?.ps && !cCell.ps.isShow) {
                        this._showHoverPostil(hit.r, hit.c);
                    } else {
                        this._hideHoverPostil();
                    }
                    this._checkCellHoverTooltip(cCell, e.clientX, e.clientY);
                } else {
                    this._hideHoverPostil();
                    this._hideCellHoverTooltip();
                }
            });

            this.canvas.addEventListener('mouseleave', () => {
                this._hideHoverPostil();
                this._hideCellHoverTooltip();
            });

            this.canvas.addEventListener('mousedown', (e) => {
                const rect = this.canvas.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;

                if (this._resolveEditingClick(x, y, { allowDragSelect: true })) {
                    e.preventDefault();
                    e.stopPropagation();
                    return;
                }

                if (this.hoverResize && !this._screenshotPickingRange) {
                    const sheet = this.getActiveSheet();
                    if (!sheet) return;
                    const headerH = this.getHeaderRowHeight();
                    const headerW = this.getHeaderColWidth();
                    const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd } = this._getFrozenMetrics(sheet);
                    if (this.hoverResize.type === 'col') {
                        const colIdx = this.hoverResize.index;
                        const colLeft = this.getColLeft(colIdx, sheet) + headerW - ((hasFrozenCol && colIdx <= frozenColEnd) ? 0 : this.scrollLeft);
                        const initialW = this.getColWidth(colIdx, sheet);
                        const initialBaseW = sheet.getColWidth(colIdx);
                        this.resizing = {
                            type: 'col',
                            index: colIdx,
                            startMouseX: e.clientX,
                            initialSize: initialW,
                            initialBaseSize: initialBaseW,
                            newSize: initialBaseW,
                            colLeft: colLeft
                        };
                        if (this.colsChangeSize) {
                            this.colsChangeSize.style.display = 'block';
                            this.colsChangeSize.style.left = `${colLeft + initialW}px`;
                            this.colsChangeSize.style.top = '0px';
                            this.colsChangeSize.style.bottom = '14px';
                        }
                    } else if (this.hoverResize.type === 'row') {
                        const rowIdx = this.hoverResize.index;
                        const rowTop = this.getRowTop(rowIdx, sheet) + headerH - ((hasFrozenRow && rowIdx <= frozenRowEnd) ? 0 : this.scrollTop);
                        const initialH = this.getRowHeight(rowIdx, sheet);
                        const initialBaseH = sheet.getRowHeight(rowIdx);
                        this.resizing = {
                            type: 'row',
                            index: rowIdx,
                            startMouseY: e.clientY,
                            initialSize: initialH,
                            initialBaseSize: initialBaseH,
                            newSize: initialBaseH,
                            rowTop: rowTop
                        };
                        if (this.rowsChangeSize) {
                            this.rowsChangeSize.style.display = 'block';
                            this.rowsChangeSize.style.top = `${rowTop + initialH}px`;
                            this.rowsChangeSize.style.left = '0px';
                            this.rowsChangeSize.style.right = '14px';
                        }
                    }
                    e.preventDefault();
                    e.stopPropagation();
                    return;
                }

                if (this.hoverHandle && this.selection && !this._screenshotPickingRange) {
                    const s = this.selection;
                    this.isAutofilling = true;
                    this.autofillSource = {
                        r0: Math.min(s.r0, s.r1),
                        r1: Math.max(s.r0, s.r1),
                        c0: Math.min(s.c0, s.c1),
                        c1: Math.max(s.c0, s.c1)
                    };
                    this.autofillTarget = { ...this.autofillSource };
                    this.autofillDirection = null;
                    this._startEdgeAutoScroll(e.clientX, e.clientY);
                    e.preventDefault();
                    e.stopPropagation();
                    return;
                }

                const hit = this.hitTest(x, y);
                if (!hit) return;

                const sheet = this.getActiveSheet();
                if (!sheet) return;

                this._applyHitSelection(hit, sheet, {
                    shiftKey: e.shiftKey,
                    ctrlOrMeta: e.ctrlKey || e.metaKey,
                    isSelecting: true,
                    clientX: e.clientX,
                    clientY: e.clientY
                });
            });

            window.addEventListener('mousemove', (e) => {
                this._lastMouseX = e.clientX;
                this._lastMouseY = e.clientY;

                if (this.resizing) {
                    const z = this.zoomRatio || 1;
                    if (this.resizing.type === 'col') {
                        const delta = e.clientX - this.resizing.startMouseX;
                        const newScreenW = Math.max(20 * z, this.resizing.initialSize + delta);
                        const newBaseW = Math.max(20, Math.round(newScreenW / z));
                        this.resizing.newSize = newBaseW;
                        if (this.colsChangeSize) {
                            this.colsChangeSize.style.left = `${this.resizing.colLeft + newScreenW}px`;
                        }
                    } else if (this.resizing.type === 'row') {
                        const delta = e.clientY - this.resizing.startMouseY;
                        const newScreenH = Math.max(15 * z, this.resizing.initialSize + delta);
                        const newBaseH = Math.max(15, Math.round(newScreenH / z));
                        this.resizing.newSize = newBaseH;
                        if (this.rowsChangeSize) {
                            this.rowsChangeSize.style.top = `${this.resizing.rowTop + newScreenH}px`;
                        }
                    }
                    return;
                }

                if (this._formulaSelecting && this.isEditing && this.editor) {
                    const rect = this.canvas.getBoundingClientRect();
                    const mx = e.clientX - rect.left;
                    const my = e.clientY - rect.top;
                    const cellCoord = this.getCellAtCoords(mx, my);
                    const startR = this._formulaSelecting.startR;
                    const startC = this._formulaSelecting.startC;
                    const curR = cellCoord.r;
                    const curC = cellCoord.c;
                    const minR = Math.min(startR, curR);
                    const maxR = Math.max(startR, curR);
                    const minC = Math.min(startC, curC);
                    const maxC = Math.max(startC, curC);
                    const refStr = formatA1(minR, minC, maxR, maxC);

                    const lastTokenMatch = this.editor.value.match(/(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$/);
                    if (lastTokenMatch) {
                        this.editor.value = this.editor.value.slice(0, -lastTokenMatch[0].length) + refStr;
                    }
                    if (this.functionboxCell) {
                        if (this.functionboxCell.value !== undefined) this.functionboxCell.value = this.editor.value;
                        else this.functionboxCell.innerText = this.editor.value;
                    }
                    this.editor.focus();
                    this.editor.setSelectionRange(this.editor.value.length, this.editor.value.length);
                    this.formulaRefHighlight = { r0: minR, r1: maxR, c0: minC, c1: maxC };
                    this.render();
                    return;
                }

                if (this.isAutofilling) {
                    this._updateAutofillDrag(e.clientX, e.clientY);
                    this._startEdgeAutoScroll(e.clientX, e.clientY);
                    return;
                }

                if (this.selection?.isSelecting) {
                    this._updateSelectionDrag(e.clientX, e.clientY);
                    this._startEdgeAutoScroll(e.clientX, e.clientY);
                    return;
                }
            }, sigOpt);

            window.addEventListener('mouseup', () => {
                this._stopEdgeAutoScroll();

                if (this.resizing) {
                    const sheet = this.getActiveSheet();
                    if (sheet && this.resizing.newSize !== undefined && this.resizing.newSize !== this.resizing.initialBaseSize) {
                        this.takeSnapshot();
                        if (this.resizing.type === 'col') {
                            sheet.setColWidth(this.resizing.index, this.resizing.newSize);
                        } else if (this.resizing.type === 'row') {
                            sheet.setRowHeight(this.resizing.index, this.resizing.newSize);
                        }
                        this.render();
                        if (this.hook?.updated) this.hook.updated();
                    }
                    this.resizing = null;
                    if (this.colsChangeSize) this.colsChangeSize.style.display = 'none';
                    if (this.rowsChangeSize) this.rowsChangeSize.style.display = 'none';
                    return;
                }

                if (this._formulaSelecting) {
                    this._formulaSelecting = null;
                    return;
                }

                if (this.isAutofilling) {
                    this.isAutofilling = false;
                    const src = this.autofillSource;
                    const tgt = this.autofillTarget;
                    const dir = this.autofillDirection;
                    if (dir && tgt && (tgt.r0 !== src.r0 || tgt.r1 !== src.r1 || tgt.c0 !== src.c0 || tgt.c1 !== src.c1)) {
                        this._applyAutofill(src, tgt, dir);
                        this.selection.r0 = tgt.r0;
                        this.selection.r1 = tgt.r1;
                        this.selection.c0 = tgt.c0;
                        this.selection.c1 = tgt.c1;
                        this.selections = [this.selection];
                        const sheet = this.getActiveSheet();
                        if (sheet) sheet.recomputeFormulas();
                        this.render();
                        this._onSelectionChange();
                        if (this.hook?.updated) this.hook.updated();
                    } else {
                        this.render();
                    }
                    this.autofillSource = null;
                    this.autofillTarget = null;
                    this.autofillDirection = null;
                    return;
                }

                if (this.selection?.isSelecting) {
                    this.selection.isSelecting = false;
                    this.selectionHeaderDrag = null;
                    this._onSelectionChange();

                    if (this._screenshotPickingRange) {
                        this.finishScreenshotRangePick(true);
                        return;
                    }

                    if (this.formatPainter && this.formatPainter.active && this.formatPainter.format) {
                        const fmt = this.formatPainter.format;
                        const sheet = this.getActiveSheet();
                        if (sheet) {
                            this.takeSnapshot();
                            const minR = Math.min(this.selection.r0, this.selection.r1);
                            const maxR = Math.max(this.selection.r0, this.selection.r1);
                            const minC = Math.min(this.selection.c0, this.selection.c1);
                            const maxC = Math.max(this.selection.c0, this.selection.c1);
                            for (let r = minR; r <= maxR; r++) {
                                for (let c = minC; c <= maxC; c++) {
                                    Object.keys(fmt).forEach(attr => {
                                        this.setCellFormat(r, c, attr, fmt[attr], { sheet, isRefresh: false });
                                    });
                                }
                            }
                            this.render();
                            this._onSelectionChange();
                            if (this.hook?.updated) this.hook.updated();
                        }
                    }
                }
            }, sigOpt);

            this.canvas.addEventListener('dblclick', (e) => {
                const rect = this.canvas.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;

                if (this.hoverResize && !this._screenshotPickingRange) {
                    if (this.hoverResize.type === 'col') {
                        this.autoFitColumn(this.hoverResize.index);
                        return;
                    } else if (this.hoverResize.type === 'row') {
                        this.autoFitRow(this.hoverResize.index);
                        return;
                    }
                }

                // 兜底检测标头分隔线（双击瞬间 hoverResize 可能被瞬态重置）
                const headerH = this.getHeaderRowHeight();
                const headerW = this.getHeaderColWidth();
                const sheet = this.getActiveSheet();
                if (sheet && !this._screenshotPickingRange) {
                    const { hasFrozenRow, hasFrozenCol, frozenRowEnd, frozenColEnd } = this._getFrozenMetrics(sheet);
                    if (y <= headerH && x > headerW) {
                        let curLeft = 0;
                        for (let c = 0; c < sheet.colCount; c++) {
                            const w = this.getColWidth(c, sheet);
                            const colRight = curLeft + headerW - ((hasFrozenCol && c <= frozenColEnd) ? 0 : this.scrollLeft) + w;
                            if (Math.abs(x - colRight) <= 6) {
                                this.autoFitColumn(c);
                                return;
                            }
                            curLeft += w;
                        }
                    } else if (x <= headerW && y > headerH) {
                        let curTop = 0;
                        for (let r = 0; r < sheet.rowCount; r++) {
                            const h = this.getRowHeight(r, sheet);
                            if (h <= 0) continue;
                            const rowBottom = curTop + headerH - ((hasFrozenRow && r <= frozenRowEnd) ? 0 : this.scrollTop) + h;
                            if (Math.abs(y - rowBottom) <= 6) {
                                this.autoFitRow(r);
                                return;
                            }
                            curTop += h;
                        }
                    }
                }

                const hit = this.hitTest(x, y);
                if (hit && hit.type === 'cell') {
                    const m = this.getMergeAt(sheet, hit.r, hit.c);
                    if (m) {
                        this.startEdit(m.r, m.c);
                    } else {
                        this.startEdit(hit.r, hit.c);
                    }
                }
            });

            this.canvas.addEventListener('contextmenu', (e) => {
                e.preventDefault();
                this._openCellContextMenu(e);
            });

            const touchOpt = { passive: false, signal: this._abortController.signal };
            this.canvas.addEventListener('touchstart', (e) => {
                const stoppedMomentum = this._cancelTouchMomentum();
                if (!e.touches || e.touches.length !== 1) {
                    this._touchState = null;
                    return;
                }
                this._dismissTouchPopups();
                const t = e.touches[0];
                const now = (typeof performance !== 'undefined' && performance.now) ? performance.now() : Date.now();
                this._touchState = {
                    id: t.identifier,
                    startX: t.clientX,
                    startY: t.clientY,
                    lastX: t.clientX,
                    lastY: t.clientY,
                    lastTime: now,
                    lastMoveTime: now,
                    vx: 0,
                    vy: 0,
                    isPanning: false,
                    suppressedTap: stoppedMomentum
                };
            }, touchOpt);

            this.canvas.addEventListener('touchmove', (e) => {
                const st = this._touchState;
                if (!st || !e.touches || e.touches.length !== 1) {
                    this._touchState = null;
                    return;
                }
                let t = e.touches[0];
                for (let i = 0; i < e.touches.length; i++) {
                    if (e.touches[i].identifier === st.id) {
                        t = e.touches[i];
                        break;
                    }
                }
                const curX = t.clientX;
                const curY = t.clientY;
                if (!st.isPanning) {
                    if (Math.hypot(curX - st.startX, curY - st.startY) <= 8) return;
                    st.isPanning = true;
                    this._lastTouchTap = null;
                    this._hideHoverPostil();
                    this._hideCellHoverTooltip();
                }
                e.preventDefault();
                const now = (typeof performance !== 'undefined' && performance.now) ? performance.now() : Date.now();
                const dx = st.lastX - curX;
                const dy = st.lastY - curY;
                this._scrollBy(dx, dy);
                const dt = now - st.lastTime;
                if (dt > 0) {
                    const instVx = Math.max(-3.5, Math.min(3.5, (curX - st.lastX) / dt));
                    const instVy = Math.max(-3.5, Math.min(3.5, (curY - st.lastY) / dt));
                    st.vx = st.vx * 0.4 + instVx * 0.6;
                    st.vy = st.vy * 0.4 + instVy * 0.6;
                }
                st.lastX = curX;
                st.lastY = curY;
                st.lastTime = now;
                st.lastMoveTime = now;
            }, touchOpt);

            this.canvas.addEventListener('touchend', (e) => {
                const st = this._touchState;
                this._touchState = null;
                if (!st) return;
                const now = (typeof performance !== 'undefined' && performance.now) ? performance.now() : Date.now();
                if (st.isPanning) {
                    if (e.cancelable) e.preventDefault();
                    if (now - st.lastMoveTime <= 90 && Math.hypot(st.vx, st.vy) >= 0.12) {
                        this._startTouchMomentum(st.vx, st.vy);
                    }
                    return;
                }
                if (e.cancelable) e.preventDefault();
                if (st.suppressedTap) return;
                const rect = this.canvas.getBoundingClientRect();
                this._handleTouchTap(st.startX - rect.left, st.startY - rect.top);
            }, touchOpt);

            this.canvas.addEventListener('touchcancel', () => {
                this._touchState = null;
                this._cancelTouchMomentum();
            }, sigOpt);

            if (this.editor) {
                this.editor.addEventListener('compositionstart', () => {
                    this._isComposing = true;
                });
                this.editor.addEventListener('compositionend', () => {
                    this._isComposing = false;
                });
                this.editor.addEventListener('blur', (e) => {
                    if (!this.isEditing || this._isComposing) return;
                    const nextTarget = e.relatedTarget;
                    if (nextTarget && (!this.container || !this.container.contains(nextTarget))) {
                        this.stopEdit(true);
                    }
                });
            }

            window.addEventListener('keydown', (e) => {
                const targetTag = e.target?.tagName?.toLowerCase();
                if (targetTag === 'input' || targetTag === 'textarea' || e.target?.isContentEditable) {
                    if (e.target === this.editor) {
                        const isComposing = Boolean(e.isComposing || this._isComposing || e.keyCode === 229);
                        if ((e.metaKey || e.ctrlKey) && (e.key === 's' || e.key === 'S')) {
                            e.preventDefault();
                            this.stopEdit(true);
                            this.takeSnapshot();
                            if (this.hook?.updated) this.hook.updated();
                            this.showToast(this.t('snapshotSaved'));
                            return;
                        }
                        if (e.key === 'Enter' && !e.shiftKey) {
                            if (isComposing) {
                                return; // 输入法选词中不触发提交
                            }
                            e.preventDefault();
                            this.stopEdit(true);
                            this._moveSelectionAfterEdit(1, 0);
                            return;
                        } else if (e.key === 'Tab') {
                            if (isComposing) return;
                            e.preventDefault();
                            this.stopEdit(true);
                            this._moveSelectionAfterEdit(0, e.shiftKey ? -1 : 1);
                            return;
                        } else if (e.key === 'Escape') {
                            this.stopEdit(false);
                            this.closeAllModals();
                            if (typeof window.closeChartInspector === 'function') window.closeChartInspector();
                            return;
                        }
                    }
                    if (e.key === 'Escape') {
                        this.closeAllModals();
                        if (typeof window.closeChartInspector === 'function') window.closeChartInspector();
                    }
                    return;
                }

                if (e.key === 'Escape' || e.key === 'Esc') {
                    if (this._screenshotPickingRange) {
                        this.finishScreenshotRangePick(false);
                        return;
                    }
                    this.copiedRange = null;
                    this.formulaRefHighlight = null;
                    if (this.formatPainter && this.formatPainter.active) {
                        this.toggleFormatPainter(false);
                    }
                    this.closeAllModals();
                    if (typeof window.closeChartInspector === 'function') window.closeChartInspector();
                    this.render();
                    return;
                }

                const sel = this.selection;

                if (e.metaKey || e.ctrlKey) {
                    if (e.key === 's' || e.key === 'S') {
                        e.preventDefault();
                        this.takeSnapshot();
                        if (this.hook?.updated) this.hook.updated();
                        this.showToast(this.t('snapshotSaved'));
                        return;
                    }
                    if (e.key === 'c' || e.key === 'C') {
                        // 如果用户在 DOM 中存在高亮文本选区（例如选择日志、指南、弹窗中的文字），放行浏览器原生复制，不拦截
                        const activeDomSel = (typeof window.getSelection === 'function') ? window.getSelection().toString() : '';
                        if (activeDomSel && activeDomSel.length > 0) {
                            return;
                        }
                        e.preventDefault();
                        this.copySelection();
                        return;
                    }
                    if (e.key === 'v' || e.key === 'V') {
                        e.preventDefault();
                        this.pasteClipboard();
                        return;
                    }
                    if (e.key === 'x' || e.key === 'X') {
                        e.preventDefault();
                        this.cutSelection();
                        return;
                    }
                    if (e.key === 'a' || e.key === 'A') {
                        e.preventDefault();
                        this.selectAll();
                        return;
                    }
                    if (e.key === 'k' || e.key === 'K') {
                        e.preventDefault();
                        this.openInsertLinkModal();
                        return;
                    }
                    if (e.key === 'f' || e.key === 'F') {
                        e.preventDefault();
                        this.openSearchReplaceModal('find');
                        return;
                    }
                    if (e.key === 'h' || e.key === 'H') {
                        e.preventDefault();
                        this.openSearchReplaceModal('replace');
                        return;
                    }
                    if (e.key === 'p' || e.key === 'P') {
                        e.preventDefault();
                        this.openPrintPreviewModal();
                        return;
                    }
                    if (e.key === 'z' || e.key === 'Z') {
                        e.preventDefault();
                        if (e.shiftKey) {
                            this.redo();
                        } else {
                            this.undo();
                        }
                        return;
                    }
                    if (e.key === 'y' || e.key === 'Y') {
                        e.preventDefault();
                        this.redo();
                        return;
                    }
                    if (e.key === 'b' || e.key === 'B') {
                        e.preventDefault();
                        this.toggleRangeFormat('bl');
                        return;
                    }
                    if (e.key === 'i' || e.key === 'I') {
                        e.preventDefault();
                        this.toggleRangeFormat('it');
                        return;
                    }
                    if (e.key === 'u' || e.key === 'U') {
                        e.preventDefault();
                        this.toggleRangeFormat('un');
                        return;
                    }
                    if (e.key === 'Home') {
                        e.preventDefault();
                        sel.activeR = 0; sel.activeC = 0;
                        sel.r0 = 0; sel.r1 = 0;
                        sel.c0 = 0; sel.c1 = 0;
                        this.selections = [this.selection];
                        this.scrollCellIntoView(0, 0);
                        this.render();
                        this._onSelectionChange();
                        return;
                    }
                    if (e.key === 'End') {
                        e.preventDefault();
                        const sheet = this.getActiveSheet();
                        if (sheet) {
                            const bounds = (typeof sheet.getDataBounds === 'function') ? sheet.getDataBounds() : null;
                            const maxR = bounds?.hasData ? bounds.maxR : Math.max(0, sheet.rowCount - 1);
                            const maxC = bounds?.hasData ? bounds.maxC : Math.max(0, sheet.colCount - 1);
                            sel.activeR = maxR; sel.activeC = maxC;
                            sel.r0 = maxR; sel.r1 = maxR;
                            sel.c0 = maxC; sel.c1 = maxC;
                            this.selections = [this.selection];
                            this.scrollCellIntoView(maxR, maxC);
                            this.render();
                            this._onSelectionChange();
                        }
                        return;
                    }
                }

                if ((e.shiftKey && (e.key === 'F2' || e.keyCode === 113)) || ((e.metaKey || e.ctrlKey) && e.altKey && (e.key === 'm' || e.key === 'M'))) {
                    e.preventDefault();
                    this.showPostilBox(this.selection.activeR, this.selection.activeC, true);
                    return;
                }

                if (e.altKey && (e.key === '=' || e.key === '+')) {
                    e.preventDefault();
                    this.applyFormulaToSelection('SUM');
                    return;
                }

                if (e.key === 'Home') {
                    e.preventDefault();
                    sel.activeC = 0;
                    sel.c0 = 0; sel.c1 = 0;
                    if (!e.shiftKey) {
                        sel.r0 = sel.activeR; sel.r1 = sel.activeR;
                    }
                    this.selections = [this.selection];
                    this.scrollCellIntoView(sel.activeR, 0);
                    this.render();
                    this._onSelectionChange();
                    return;
                }

                const sheet = this.getActiveSheet();
                if (!sheet) return;

                const isJump = Boolean(e.ctrlKey || e.metaKey);
                if (isJump && (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
                    e.preventDefault();
                    let deltaR = 0, deltaC = 0;
                    if (e.key === 'ArrowUp') deltaR = -1;
                    else if (e.key === 'ArrowDown') deltaR = 1;
                    else if (e.key === 'ArrowLeft') deltaC = -1;
                    else if (e.key === 'ArrowRight') deltaC = 1;

                    if (!this.selectionAnchor) {
                        this.selectionAnchor = { r: sel.activeR, c: sel.activeC };
                    }
                    const anchorR = this.selectionAnchor.r;
                    const anchorC = this.selectionAnchor.c;
                    const leadR = e.shiftKey ? (deltaR > 0 ? sel.r1 : (deltaR < 0 ? sel.r0 : sel.activeR)) : sel.activeR;
                    const leadC = e.shiftKey ? (deltaC > 0 ? sel.c1 : (deltaC < 0 ? sel.c0 : sel.activeC)) : sel.activeC;
                    const edge = findContiguousBlockEdge(sheet, leadR, leadC, deltaR, deltaC);
                    if (e.shiftKey) {
                        sel.r0 = Math.min(anchorR, edge.r);
                        sel.r1 = Math.max(anchorR, edge.r);
                        sel.c0 = Math.min(anchorC, edge.c);
                        sel.c1 = Math.max(anchorC, edge.c);
                    } else {
                        this.selectionAnchor = { r: edge.r, c: edge.c };
                        sel.activeR = edge.r;
                        sel.activeC = edge.c;
                        sel.r0 = edge.r;
                        sel.r1 = edge.r;
                        sel.c0 = edge.c;
                        sel.c1 = edge.c;
                    }
                    this.selections = [this.selection];
                    this.scrollCellIntoView(edge.r, edge.c);
                    this.render();
                    this._onSelectionChange();
                    return;
                }

                if (e.shiftKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
                    e.preventDefault();
                    if (!this.selectionAnchor) {
                        this.selectionAnchor = { r: sel.activeR, c: sel.activeC };
                    }
                    const anchorR = this.selectionAnchor.r;
                    const anchorC = this.selectionAnchor.c;
                    let targetR = sel.r1;
                    let targetC = sel.c1;
                    if (e.key === 'ArrowUp') {
                        targetR = Math.max(0, (sel.r0 < anchorR ? sel.r0 : sel.r1) - 1);
                    } else if (e.key === 'ArrowDown') {
                        targetR = Math.min(sheet.rowCount - 1, (sel.r1 > anchorR ? sel.r1 : sel.r0) + 1);
                    } else if (e.key === 'ArrowLeft') {
                        targetC = Math.max(0, (sel.c0 < anchorC ? sel.c0 : sel.c1) - 1);
                    } else if (e.key === 'ArrowRight') {
                        targetC = Math.min(sheet.colCount - 1, (sel.c1 > anchorC ? sel.c1 : sel.c0) + 1);
                    }
                    sel.r0 = Math.min(anchorR, targetR);
                    sel.r1 = Math.max(anchorR, targetR);
                    sel.c0 = Math.min(anchorC, targetC);
                    sel.c1 = Math.max(anchorC, targetC);
                    this.scrollCellIntoView(targetR, targetC);
                    this.render();
                    this._onSelectionChange();
                    return;
                }

                if (e.key === 'ArrowUp') {
                    e.preventDefault();
                    if (sel.activeR > 0) {
                        const nextR = sel.activeR - 1;
                        const m = this.getMergeAt(sheet, nextR, sel.activeC);
                        if (m) {
                            sel.activeR = m.r;
                            sel.activeC = m.c;
                            sel.r0 = m.r;
                            sel.r1 = m.r + m.rs - 1;
                            sel.c0 = m.c;
                            sel.c1 = m.c + m.cs - 1;
                        } else {
                            sel.activeR = nextR;
                            sel.r0 = nextR;
                            sel.r1 = nextR;
                            sel.c0 = sel.activeC;
                            sel.c1 = sel.activeC;
                        }
                        this.selections = [this.selection];
                        this.scrollCellIntoView(sel.activeR, sel.activeC);
                        this.render();
                        this._onSelectionChange();
                    }
                } else if (e.key === 'ArrowDown') {
                    e.preventDefault();
                    const curM = this.getMergeAt(sheet, sel.activeR, sel.activeC);
                    const nextR = curM ? curM.r + curM.rs : sel.activeR + 1;
                    if (nextR < sheet.rowCount) {
                        const targetM = this.getMergeAt(sheet, nextR, sel.activeC);
                        if (targetM) {
                            sel.activeR = targetM.r;
                            sel.activeC = targetM.c;
                            sel.r0 = targetM.r;
                            sel.r1 = targetM.r + targetM.rs - 1;
                            sel.c0 = targetM.c;
                            sel.c1 = targetM.c + targetM.cs - 1;
                        } else {
                            sel.activeR = nextR;
                            sel.r0 = nextR;
                            sel.r1 = nextR;
                            sel.c0 = sel.activeC;
                            sel.c1 = sel.activeC;
                        }
                        this.selections = [this.selection];
                        this.scrollCellIntoView(sel.activeR, sel.activeC);
                        this.render();
                        this._onSelectionChange();
                    }
                } else if (e.key === 'ArrowLeft') {
                    e.preventDefault();
                    if (sel.activeC > 0) {
                        const nextC = sel.activeC - 1;
                        const m = this.getMergeAt(sheet, sel.activeR, nextC);
                        if (m) {
                            sel.activeR = m.r;
                            sel.activeC = m.c;
                            sel.r0 = m.r;
                            sel.r1 = m.r + m.rs - 1;
                            sel.c0 = m.c;
                            sel.c1 = m.c + m.cs - 1;
                        } else {
                            sel.activeC = nextC;
                            sel.c0 = nextC;
                            sel.c1 = nextC;
                            sel.r0 = sel.activeR;
                            sel.r1 = sel.activeR;
                        }
                        this.selections = [this.selection];
                        this.scrollCellIntoView(sel.activeR, sel.activeC);
                        this.render();
                        this._onSelectionChange();
                    }
                } else if (e.key === 'ArrowRight') {
                    e.preventDefault();
                    const curM = this.getMergeAt(sheet, sel.activeR, sel.activeC);
                    const nextC = curM ? curM.c + curM.cs : sel.activeC + 1;
                    if (nextC < sheet.colCount) {
                        const targetM = this.getMergeAt(sheet, sel.activeR, nextC);
                        if (targetM) {
                            sel.activeR = targetM.r;
                            sel.activeC = targetM.c;
                            sel.r0 = targetM.r;
                            sel.r1 = targetM.r + targetM.rs - 1;
                            sel.c0 = targetM.c;
                            sel.c1 = targetM.c + targetM.cs - 1;
                        } else {
                            sel.activeC = nextC;
                            sel.c0 = nextC;
                            sel.c1 = nextC;
                            sel.r0 = sel.activeR;
                            sel.r1 = sel.activeR;
                        }
                        this.selections = [this.selection];
                        this.scrollCellIntoView(sel.activeR, sel.activeC);
                        this.render();
                        this._onSelectionChange();
                    }
                } else if (e.key === 'Delete') {
                    e.preventDefault();
                    this.deleteSelection();
                } else if (e.key === 'Backspace') {
                    e.preventDefault();
                    this.deleteSelection();
                } else if (e.key === 'Enter' || e.key === 'F2') {
                    e.preventDefault();
                    this.startEdit(sel.activeR, sel.activeC);
                } else {
                    const isModifier = e.ctrlKey || e.metaKey || e.altKey;
                    if (!isModifier && e.key.length === 1 && !e.repeat) {
                        e.preventDefault();
                        this.startEdit(sel.activeR, sel.activeC, e.key);
                    }
                }
            }, sigOpt);

            this._bindToolbarEvents();
            this._bindFormulaBarEvents();
            this._bindSheetTabsEvents();
            this._bindBottomBarEvents();
        }

        _bindToolbarEvents() {
            const handleToolbarClick = (e) => {
                const targetBtn = e.target.closest('[data-action], .odinsheet-toolbar-button, .odinsheet-toolbar-menu-button, .odinsheet-toolbar-combo-button');
                if (!targetBtn) return;

                if (e.target.tagName === 'INPUT' && targetBtn.id === 'odinsheet-icon-font-size') {
                    e.target.select();
                    return;
                }

                const actionMap = {
                    'odinsheet-icon-paintformat': 'paintformat',
                    'odinsheet-icon-fmt-decimal-decrease': 'fmt-dec-decrease',
                    'odinsheet-icon-fmt-decimal-menu': 'dropdown-decimal',
                    'odinsheet-icon-fmt-other': 'dropdown-formats',
                    'odinsheet-icon-font-family': 'dropdown-font-family',
                    'odinsheet-icon-font-size': 'dropdown-font-size',
                    'odinsheet-icon-bold': 'bold',
                    'odinsheet-icon-italic': 'italic',
                    'odinsheet-icon-strikethrough': 'strikethrough',
                    'odinsheet-icon-underline': 'underline',
                    'odinsheet-icon-text-color': 'apply-text-color',
                    'odinsheet-icon-text-color-menu': 'dropdown-text-color',
                    'odinsheet-icon-cell-color': 'apply-cell-color',
                    'odinsheet-icon-cell-color-menu': 'dropdown-cell-color',
                    'odinsheet-icon-border-all': 'apply-borders-all',
                    'odinsheet-icon-border-menu': 'dropdown-borders',
                    'odinsheet-icon-merge-button': 'toggle-merge',
                    'odinsheet-icon-merge-menu': 'dropdown-merge',
                    'odinsheet-icon-align': 'dropdown-align-combined',
                    'odinsheet-icon-align-menu': 'dropdown-align-combined',
                    'odinsheet-icon-textwrap': 'dropdown-textwrap',
                    'odinsheet-icon-textwrap-menu': 'dropdown-textwrap',
                    'odinsheet-insertImg-btn-title': 'insert-img',
                    'odinsheet-insertLink-btn-title': 'insert-link',
                    'odinsheet-chart-btn-title': 'insert-chart',
                    'odinsheet-icon-postil': 'insert-postil',
                    'odinsheet-pivot-btn-title': 'open-pivot',
                    'odinsheet-icon-function': 'apply-autosum',
                    'odinsheet-icon-function-menu': 'dropdown-function',
                    'odinsheet-icon-morebtn': 'dropdown-more',
                    'odinsheet-freezen-btn-horizontal': 'toggle-freeze',
                    'odinsheet-icon-freezen-menu': 'dropdown-freeze',
                    'odinsheet-icon-autofilter': 'dropdown-sort-filter',
                    'odinsheet-chart-btn-screenshot': 'screenshot',
                    'odinsheet-icon-screenshot-menu': 'dropdown-screenshot',
                    'odinsheet-icon-search-replace': 'open-search',
                    'odinsheet-icon-print': 'print'
                };

                const action = targetBtn.dataset.action || actionMap[targetBtn.id];
                if (!action) return;

                if (this.moreBtnDiv && targetBtn.closest('#odinsheet-icon-morebtn-div') && !action.startsWith('dropdown-')) {
                    this.moreBtnDiv.style.display = 'none';
                }

                switch (action) {
                    case 'paintformat':
                        this.toggleFormatPainter();
                        break;
                    case 'fmt-dec-decrease':
                        this.applyQuickFormat('dec-decrease');
                        break;
                    case 'dropdown-decimal':
                        this._showDropdown(targetBtn, [
                            { label: this.t('decDecrease'), value: 'decrease' },
                            { label: this.t('decIncrease'), value: 'increase' }
                        ], (val) => {
                            if (val === 'decrease') this.applyQuickFormat('dec-decrease');
                            else if (val === 'increase') this.applyQuickFormat('dec-increase');
                        });
                        break;
                    case 'dropdown-formats':
                        this._showDropdown(targetBtn, [
                            { label: this.t('fmtGeneral'), value: 'general' },
                            { label: this.t('fmtText'), value: '@' },
                            { isSep: true },
                            { label: this.t('fmtNumber'), value: '#,##0.00' },
                            { label: this.t('fmtPercent'), value: '0.00%' },
                            { label: this.t('fmtSci'), value: '0.00E+00' },
                            { isSep: true },
                            { label: this.t('fmtCny'), value: '¥#,##0.00' },
                            { label: this.t('fmtUsd'), value: '$#,##0.00' },
                            { isSep: true },
                            { label: this.t('fmtDate'), value: 'yyyy-MM-dd' },
                            { label: this.t('fmtTime'), value: 'hh:mm:ss' }
                        ], (val) => {
                            this.applyNumberFormat(val);
                        });
                        break;
                    case 'dropdown-font-family': {
                        this._showDropdown(targetBtn, FONT_FAMILIES.map(f => ({
                            label: f.labelKey ? this.t(f.labelKey) : f.label,
                            value: f.value
                        })), (val) => {
                            this.setRangeFormat('ff', val);
                        });
                        break;
                    }
                    case 'dropdown-font-size':
                        this._showDropdown(targetBtn, FONT_SIZES.map(s => ({
                            label: String(s),
                            value: s
                        })), (val) => {
                            this.setRangeFormat('fs', Number(val));
                        });
                        break;
                    case 'bold':
                        this.toggleRangeFormat('bl');
                        break;
                    case 'italic':
                        this.toggleRangeFormat('it');
                        break;
                    case 'strikethrough':
                        this.toggleRangeFormat('cl');
                        break;
                    case 'underline':
                        this.toggleRangeFormat('un');
                        break;
                    case 'apply-text-color':
                        this.setRangeFormat('fc', this.lastTextColor || '#000000');
                        break;
                    case 'dropdown-text-color':
                        this._showColorPalette(targetBtn, (color) => {
                            this.lastTextColor = color;
                            this.setRangeFormat('fc', color);
                        });
                        break;
                    case 'apply-cell-color':
                        this.setRangeFormat('bg', this.lastBgColor || '#ffff00');
                        break;
                    case 'dropdown-cell-color':
                        this._showColorPalette(targetBtn, (color) => {
                            this.lastBgColor = color;
                            this.setRangeFormat('bg', color);
                        });
                        break;
                    case 'apply-borders-all':
                        this.setBorders('outer');
                        break;
                    case 'dropdown-borders':
                        this._showDropdown(targetBtn, [
                            { label: this.t('bOuter'), value: 'outer' },
                            { label: this.t('bThick'), value: 'thick-outer' },
                            { label: this.t('bAll'), value: 'all' },
                            { label: this.t('bNone'), value: 'none' },
                            { isSep: true },
                            { label: this.t('bTop'), value: 'top' },
                            { label: this.t('bBottom'), value: 'bottom' },
                            { label: this.t('bLeft'), value: 'left' },
                            { label: this.t('bRight'), value: 'right' }
                        ], (val) => {
                            this.setBorders(val);
                        });
                        break;
                    case 'toggle-merge':
                        this.toggleMerge();
                        break;
                    case 'dropdown-merge':
                        this._showDropdown(targetBtn, [
                            { label: this.t('mAll'), value: 'all' },
                            { label: this.t('mH'), value: 'h' },
                            { label: this.t('mV'), value: 'v' },
                            { label: this.t('mCancel'), value: 'cancel' }
                        ], (val) => {
                            if (val === 'cancel') this.unmergeRange();
                            else this.mergeRange(val);
                        });
                        break;
                    case 'dropdown-align-combined': {
                        const activeCell = this.getActiveCell();
                        const curHt = activeCell?.ht ?? 1;
                        const curVt = activeCell?.vt ?? 0;
                        this._showDropdown(targetBtn, [
                            { label: this.t('aLeft'), value: 'ht:1', checked: curHt == 1 },
                            { label: this.t('aCenter'), value: 'ht:0', checked: curHt == 0 },
                            { label: this.t('aRight'), value: 'ht:2', checked: curHt == 2 },
                            { isSep: true },
                            { label: this.t('aTop'), value: 'vt:1', checked: curVt == 1 },
                            { label: this.t('aMiddle'), value: 'vt:0', checked: curVt == 0 },
                            { label: this.t('aBottom'), value: 'vt:2', checked: curVt == 2 }
                        ], (val) => {
                            const [type, num] = val.split(':');
                            this.setRangeFormat(type, Number(num));
                        });
                        break;
                    }
                    case 'dropdown-textwrap': {
                        const activeCell = this.getActiveCell();
                        const curTb = activeCell?.tb ?? 0;
                        const curTr = activeCell?.tr ?? 0;
                        this._showDropdown(targetBtn, [
                            { label: this.t('wClip'), value: 'tb:2', checked: curTb == 2 },
                            { label: this.t('wOverflow'), value: 'tb:0', checked: curTb == 0 },
                            { label: this.t('wWrap'), value: 'tb:1', checked: curTb == 1 },
                            { isSep: true },
                            { label: this.t('rNone'), value: 'tr:0', checked: curTr == 0 },
                            { label: this.t('rUp45'), value: 'tr:1', checked: curTr == 1 },
                            { label: this.t('rDown45'), value: 'tr:2', checked: curTr == 2 },
                            { label: this.t('rVert'), value: 'tr:3', checked: curTr == 3 },
                            { label: this.t('rUp90'), value: 'tr:4', checked: curTr == 4 },
                            { label: this.t('rDown90'), value: 'tr:5', checked: curTr == 5 }
                        ], (val) => {
                            const [type, num] = val.split(':');
                            this.setRangeFormat(type, Number(num));
                        });
                        break;
                    }
                    case 'insert-img':
                        if (this.imgUpload) this.imgUpload.click();
                        break;
                    case 'insert-link':
                        this.openInsertLinkModal();
                        break;
                    case 'insert-chart':
                        this.createChartFromSelection();
                        break;
                    case 'insert-postil':
                        this.showPostilBox(this.selection.activeR, this.selection.activeC, true);
                        break;
                    case 'open-pivot':
                        if (typeof window.openPivotBuilder === 'function') {
                            window.openPivotBuilder();
                        } else {
                            alert(this.t('pivotTable'));
                        }
                        break;
                    case 'apply-autosum':
                        this.applyFormulaToSelection('SUM');
                        break;
                    case 'dropdown-function':
                        this._showDropdown(targetBtn, [
                            { label: this.t('fnSum'), badge: 'SUM', value: 'SUM' },
                            { label: this.t('fnAvg'), badge: 'AVERAGE', value: 'AVERAGE' },
                            { label: this.t('fnCount'), badge: 'COUNT', value: 'COUNT' },
                            { label: this.t('fnMax'), badge: 'MAX', value: 'MAX' },
                            { label: this.t('fnMin'), badge: 'MIN', value: 'MIN' },
                            { isSep: true },
                            { label: this.t('fnIf'), badge: 'IF', value: 'IF' },
                            { label: this.t('fnMore'), badge: '', value: 'MORE' }
                        ], (val) => {
                            if (val === 'IF') this.openIfFormulaBuilder();
                            else if (val === 'MORE') this.openMoreFunctionsModal();
                            else this.applyFormulaToSelection(val);
                        });
                        break;
                    case 'dropdown-more':
                        if (this.moreBtnDiv) {
                            const isShown = this.moreBtnDiv.style.display === 'block' || this.moreBtnDiv.style.display === 'flex';
                            if (isShown) {
                                this.moreBtnDiv.style.display = 'none';
                            } else {
                                this.moreBtnDiv.style.display = 'flex';
                                this.moreBtnDiv.style.right = 'auto';
                                const rect = targetBtn.getBoundingClientRect();
                                const containerRect = this.container.getBoundingClientRect();
                                const popupWidth = this.moreBtnDiv.offsetWidth || 190;
                                let leftOffset = rect.left - containerRect.left;
                                if (leftOffset + popupWidth > containerRect.width - 10) {
                                    leftOffset = Math.max(8, (rect.right - containerRect.left) - popupWidth);
                                }
                                this.moreBtnDiv.style.left = `${Math.max(8, leftOffset)}px`;
                                this.moreBtnDiv.style.top = `${rect.bottom - containerRect.top + 2}px`;

                                const onMoreOutsideClick = (e) => {
                                    if (!this.moreBtnDiv.contains(e.target) && !targetBtn.contains(e.target) && (!this.dropdownMenu || !this.dropdownMenu.contains(e.target)) && (!this.colorPalette || !this.colorPalette.contains(e.target))) {
                                        this.moreBtnDiv.style.display = 'none';
                                        document.removeEventListener('mousedown', onMoreOutsideClick);
                                    }
                                };
                                setTimeout(() => document.addEventListener('mousedown', onMoreOutsideClick), 0);
                            }
                        }
                        break;
                    case 'toggle-freeze': {
                        const sheet = this.getActiveSheet();
                        if (sheet?.frozen) this.unfreeze();
                        else this.toggleFreeze('row');
                        break;
                    }
                    case 'dropdown-freeze':
                        this._showDropdown(targetBtn, [
                            { label: this.t('fRow'), value: 'row' },
                            { label: this.t('fCol'), value: 'col' },
                            { label: this.t('fBoth'), value: 'both' },
                            { isSep: true },
                            { label: this.t('fCancel'), value: 'cancel' }
                        ], (val) => {
                            if (val === 'cancel') this.unfreeze();
                            else this.setFrozen(val);
                        });
                        break;
                    case 'toggle-filter':
                    case 'dropdown-sort-filter': {
                        const sheet = this.getActiveSheet();
                        const curCol = this.selection?.activeC ?? 0;
                        const hasFilter = Boolean(sheet?.filter_select);
                        this._showDropdown(targetBtn, [
                            { label: this.t('sortAsc'), badge: 'A→Z', value: 'sort-asc' },
                            { label: this.t('sortDesc'), badge: 'Z→A', value: 'sort-desc' },
                            { isSep: true },
                            { label: this.t('menuAutoFilter'), badge: hasFilter ? this.t('filterOn') : this.t('filterOff'), value: 'toggle-autofilter' },
                            { label: this.t('menuFilterModal'), badge: '⚡', value: 'modal-filter' },
                            { label: this.t('menuClearFilter'), badge: '🧹', value: 'clear-filter' }
                        ], (val) => {
                            if (val === 'sort-asc') {
                                this.sortRange(true, curCol);
                            } else if (val === 'sort-desc') {
                                this.sortRange(false, curCol);
                            } else if (val === 'toggle-autofilter') {
                                this.toggleAutoFilter();
                            } else if (val === 'modal-filter') {
                                this.openFilterModal(curCol);
                            } else if (val === 'clear-filter') {
                                this.clearFilter();
                            }
                        });
                        break;
                    }
                    case 'screenshot':
                        this.exportCanvasScreenshot('visible');
                        break;
                    case 'dropdown-screenshot': {
                        const includeCharts = this.screenshotIncludeCharts !== false;
                        const includeTheme = this.screenshotIncludeTheme !== false;
                        this._showDropdown(targetBtn, [
                            { label: this.t('screenshotVisible'), badge: this.t('screenshotDefaultBadge'), value: 'visible' },
                            { label: this.t('screenshotUsedBounds'), value: 'used-bounds' },
                            { label: this.t('screenshotFromOrigin'), badge: 'A1→', value: 'from-origin' },
                            { isSep: true },
                            { label: this.t('screenshotCustom'), value: 'custom' },
                            { isSep: true },
                            { label: this.t('screenshotIncludeCharts'), value: 'toggle-charts', isToggle: true, toggleOn: includeCharts, keepOpen: true },
                            { label: this.t('screenshotIncludeTheme'), value: 'toggle-theme', isToggle: true, toggleOn: includeTheme, keepOpen: true }
                        ], (val, item, itemEl) => {
                            if (val === 'toggle-charts') {
                                const next = !(this.screenshotIncludeCharts !== false);
                                this.screenshotIncludeCharts = next;
                                item.toggleOn = next;
                                const sw = itemEl?.querySelector('.odinsheet-menu-switch');
                                if (sw) sw.classList.toggle('is-on', next);
                                return;
                            }
                            if (val === 'toggle-theme') {
                                const next = !(this.screenshotIncludeTheme !== false);
                                this.screenshotIncludeTheme = next;
                                item.toggleOn = next;
                                const sw = itemEl?.querySelector('.odinsheet-menu-switch');
                                if (sw) sw.classList.toggle('is-on', next);
                                return;
                            }
                            if (val === 'custom') {
                                this.openCustomScreenshotModal();
                            } else {
                                this.exportCanvasScreenshot(val);
                            }
                        });
                        break;
                    }
                    case 'open-search':
                        this.openSearchReplaceModal();
                        break;
                    case 'print':
                        this.openPrintPreviewModal();
                        break;
                }
            };

            const editorEl = this.container.querySelector('#odinsheet-wa-editor');
            if (editorEl) {
                editorEl.addEventListener('click', handleToolbarClick);
                if (typeof ResizeObserver !== 'undefined') {
                    this._toolbarResizeObserver = new ResizeObserver(() => {
                        this._layoutToolbarOverflow();
                    });
                    this._toolbarResizeObserver.observe(editorEl);
                }
                requestAnimationFrame(() => this._layoutToolbarOverflow());
            }
            if (this.moreBtnDiv) this.moreBtnDiv.addEventListener('click', handleToolbarClick);

            const fontSizeInput = this.container.querySelector('#odinsheet-icon-font-size .odinsheet-toolbar-combo-button-input');
            if (fontSizeInput) {
                const applyTypedFontSize = () => {
                    const parsed = parseInt(fontSizeInput.value, 10);
                    if (Number.isFinite(parsed) && parsed >= 6 && parsed <= 144) {
                        this.setRangeFormat('fs', parsed);
                        if (this.dropdownMenu) this.dropdownMenu.style.display = 'none';
                    }
                };
                fontSizeInput.addEventListener('input', () => {
                    if (fontSizeInput.value.length > 3) {
                        fontSizeInput.value = fontSizeInput.value.slice(0, 3);
                    }
                });
                fontSizeInput.addEventListener('change', applyTypedFontSize);
                fontSizeInput.addEventListener('keydown', (e) => {
                    if (e.key === 'Enter') {
                        e.preventDefault();
                        applyTypedFontSize();
                        fontSizeInput.blur();
                    }
                });
            }

            this.container.addEventListener('mouseover', (e) => {
                const tipEl = e.target.closest('[data-tips], [title]');
                if (tipEl && this.tooltip) {
                    const text = tipEl.getAttribute('data-tips') || tipEl.getAttribute('title');
                    if (text) {
                        this.tooltip.textContent = text;
                        this.tooltip.style.display = 'block';
                        const rect = tipEl.getBoundingClientRect();
                        const tipW = this.tooltip.offsetWidth;
                        const left = Math.max(10, Math.min(window.innerWidth - tipW - 10, rect.left + rect.width / 2 - tipW / 2));
                        this.tooltip.style.left = `${left}px`;
                        this.tooltip.style.top = `${rect.bottom + 6}px`;
                    }
                }
            });
            this.container.addEventListener('mouseout', (e) => {
                const tipEl = e.target.closest('[data-tips], [title]');
                if (tipEl && this.tooltip) {
                    this.tooltip.style.display = 'none';
                }
            });

            if (this.imgUpload) {
                this.imgUpload.addEventListener('change', (e) => {
                    const file = e.target.files && e.target.files[0];
                    if (!file) return;
                    const reader = new FileReader();
                    reader.onload = (ev) => {
                        const dataUrl = ev.target.result;
                        const sheet = this.getActiveSheet();
                        if (!sheet) return;
                        const sel = this.selection;
                        const cell = sheet.ensureCell(sel.activeR, sel.activeC);
                        if (cell) {
                            this.takeSnapshot();
                            cell.v = dataUrl;
                            cell.m = this.t('imagePlaceholder');
                            this.render();
                            this._onSelectionChange();
                            if (this.hook?.updated) this.hook.updated();
                        }
                    };
                    reader.readAsDataURL(file);
                    this.imgUpload.value = '';
                });
            }
        }

        _bindFormulaBarEvents() {
            const getBoxVal = () => {
                if (!this.functionboxCell) return '';
                return this.functionboxCell.value !== undefined ? this.functionboxCell.value : (this.functionboxCell.innerText || this.functionboxCell.textContent || '');
            };
            const setBoxVal = (v) => {
                if (!this.functionboxCell) return;
                if (this.functionboxCell.value !== undefined) this.functionboxCell.value = v;
                else this.functionboxCell.innerText = v;
            };
            const getCellRaw = (sheet, r, c) => {
                const cell = sheet?.getCell(r, c);
                return cell ? (cell.f || (cell.v !== null && cell.v !== undefined ? String(cell.v) : '')) : '';
            };

            const commitFormulaBar = () => {
                const sheet = this.getActiveSheet();
                if (!sheet || !this.functionboxCell) return;
                const coord = this._formulaBarEditingCoord || { r: this.selection.activeR, c: this.selection.activeC };
                const m = this.getMergeAt(sheet, coord.r, coord.c);
                const r = m ? m.r : coord.r;
                const c = m ? m.c : coord.c;
                const val = getBoxVal();
                const oldRaw = this._formulaBarInitialRaw !== null && this._formulaBarInitialRaw !== undefined
                    ? this._formulaBarInitialRaw
                    : getCellRaw(sheet, r, c);
                this._formulaBarInitialRaw = null;
                this._formulaBarEditingCoord = null;
                if (this.isEditing) {
                    this.isEditing = false;
                    this.editingCell = null;
                    if (this.editor) this.editor.style.display = 'none';
                }
                if (val !== oldRaw) {
                    this.takeSnapshot();
                    sheet.setCell(r, c, val);
                    sheet.recomputeFormulas();
                    this.render();
                    this._onSelectionChange();
                    if (this.hook?.cellUpdated) {
                        try { this.hook.cellUpdated(r, c, val); } catch (_) {}
                    }
                    if (this.hook?.updated) {
                        try { this.hook.updated(); } catch (_) {}
                    }
                } else {
                    this.render();
                }
            };

            const cancelFormulaBar = () => {
                const sheet = this.getActiveSheet();
                const coord = this._formulaBarEditingCoord || { r: this.selection.activeR, c: this.selection.activeC };
                const origRaw = this._formulaBarInitialRaw !== null && this._formulaBarInitialRaw !== undefined
                    ? this._formulaBarInitialRaw
                    : getCellRaw(sheet, coord.r, coord.c);
                this._formulaBarInitialRaw = null;
                this._formulaBarEditingCoord = null;
                setBoxVal(origRaw);
                if (this.isEditing) {
                    this.stopEdit(false);
                } else {
                    this.render();
                }
            };

            if (this.functionboxCell) {
                this.functionboxCell.addEventListener('focus', () => {
                    const sheet = this.getActiveSheet();
                    const r = this.selection.activeR;
                    const c = this.selection.activeC;
                    this._formulaBarEditingCoord = { r, c };
                    this._formulaBarInitialRaw = getCellRaw(sheet, r, c);
                });

                this.functionboxCell.addEventListener('input', () => {
                    const sheet = this.getActiveSheet();
                    if (!sheet) return;
                    if (this._formulaBarInitialRaw === null || this._formulaBarInitialRaw === undefined) {
                        const r = this.selection.activeR;
                        const c = this.selection.activeC;
                        this._formulaBarEditingCoord = { r, c };
                        this._formulaBarInitialRaw = getCellRaw(sheet, r, c);
                    }
                    const val = getBoxVal();
                    if (this.isEditing && this.editor) {
                        this.editor.value = val;
                    }
                });

                this.functionboxCell.addEventListener('keydown', (e) => {
                    if (e.key === 'Enter') {
                        e.preventDefault();
                        commitFormulaBar();
                        this.functionboxCell.blur();
                    } else if (e.key === 'Escape') {
                        e.preventDefault();
                        cancelFormulaBar();
                        this.functionboxCell.blur();
                    }
                });

                this.functionboxCell.addEventListener('blur', () => {
                    if (this._formulaBarInitialRaw !== null && this._formulaBarInitialRaw !== undefined) {
                        commitFormulaBar();
                    }
                });
            }

            const confirmBtn = this.container.querySelector('#odinsheet-wa-functionbox-confirm');
            if (confirmBtn) {
                confirmBtn.addEventListener('mousedown', (e) => e.preventDefault());
                confirmBtn.addEventListener('click', () => {
                    commitFormulaBar();
                    if (this.functionboxCell) this.functionboxCell.blur();
                });
            }

            const cancelBtn = this.container.querySelector('#odinsheet-wa-functionbox-cancel');
            if (cancelBtn) {
                cancelBtn.addEventListener('mousedown', (e) => e.preventDefault());
                cancelBtn.addEventListener('click', () => {
                    cancelFormulaBar();
                    if (this.functionboxCell) this.functionboxCell.blur();
                });
            }

            const fxBtn = this.container.querySelector('#odinsheet-wa-functionbox-fx');
            if (fxBtn) {
                fxBtn.style.cursor = 'pointer';
                fxBtn.addEventListener('click', (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    if (typeof this.openMoreFunctionsModal === 'function') {
                        this.openMoreFunctionsModal();
                    }
                });
            }

            if (this.helpboxCell) {
                this.helpboxCell.addEventListener('keydown', (e) => {
                    if (e.key === 'Enter') {
                        e.preventDefault();
                        const addr = this.helpboxCell.value !== undefined
                            ? this.helpboxCell.value
                            : (this.helpboxCell.innerText || this.helpboxCell.textContent || '');
                        this.jumpToAddress(String(addr).trim());
                        this.helpboxCell.blur();
                    }
                });
            }
        }

        _bindSheetTabsEvents() {
            if (this.addTabBtn) {
                this.addTabBtn.addEventListener('click', () => {
                    this.addSheet();
                });
            }

            const leftScroll = this.container.querySelector('#odinsheet-sheets-leftscroll');
            if (leftScroll && this.sheetTabsContainer) {
                leftScroll.addEventListener('click', () => {
                    this.sheetTabsContainer.scrollLeft = Math.max(0, this.sheetTabsContainer.scrollLeft - 120);
                });
            }

            const rightScroll = this.container.querySelector('#odinsheet-sheets-rightscroll');
            if (rightScroll && this.sheetTabsContainer) {
                rightScroll.addEventListener('click', () => {
                    this.sheetTabsContainer.scrollLeft += 120;
                });
            }
        }


        _bindBottomBarEvents() {
            if (this.statContent) {
                this.statContent.style.cursor = 'pointer';
                this.statContent.addEventListener('click', (e) => {
                    const span = e.target.closest('.odinsheet-stat-cell');
                    if (!span) return;
                    const val = span.dataset.val ?? '';
                    if (val !== '' && navigator.clipboard?.writeText) {
                        navigator.clipboard.writeText(val).then(() => {
                            this.showToast(this.t('copiedValue', { value: val }), 1500);
                        }).catch(() => {});
                    }
                });
            }

            if (this.zoomMinus) {
                this.zoomMinus.addEventListener('click', () => {
                    this.setZoom(Math.max(0.5, (this.zoomRatio || 1) - 0.1));
                });
            }
            if (this.zoomPlus) {
                this.zoomPlus.addEventListener('click', () => {
                    this.setZoom(Math.min(2.0, (this.zoomRatio || 1) + 0.1));
                });
            }
            if (this.zoomRatioText) {
                this.zoomRatioText.addEventListener('click', () => {
                    this.setZoom(1);
                });
            }
            const zoomSlider = this.container.querySelector('#odinsheet-zoom-slider');
            if (zoomSlider) {
                zoomSlider.addEventListener('click', (e) => {
                    const rect = zoomSlider.getBoundingClientRect();
                    if (!rect.width) return;
                    const pct = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
                    const nextRatio = pct <= 0.5 ? (0.5 + pct) : (1 + (pct - 0.5) * 2);
                    this.setZoom(Math.round(nextRatio * 10) / 10);
                });
            }

            if (this.sheetMenuBtn) {
                this.sheetMenuBtn.addEventListener('click', (e) => {
                    e.stopPropagation();
                    this.showSheetListMenu();
                });
            }
        }

        _renderTabs() {
            if (!this.sheetTabsContainer) return;
            this.sheetTabsContainer.innerHTML = '';

            this.sheetOrder.forEach((sheetId) => {
                const sheet = this.sheets.get(sheetId);
                if (!sheet || sheet.hide === 1) return;

                const tab = document.createElement('div');
                const isActive = sheet.id === this.activeSheetId;
                tab.className = `odinsheet-sheets-item ${isActive ? 'odinsheet-sheets-item-active' : ''}`;
                tab.id = `odinsheet-sheets-itemsheet_${sheet.id}`;
                tab.dataset.id = sheet.id;
                tab.dataset.index = sheet.id;
                const escName = core.escapeHtml
                    ? core.escapeHtml(sheet.name)
                    : String(sheet.name ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
                tab.innerHTML = `
                    <span class="odinsheet-sheets-item-name" spellcheck="false" contenteditable="false">${escName}</span>
                    <span class="odinsheet-sheets-item-menu odinsheet-mousedown-cancel"><i class="fa fa-sort-desc odinsheet-mousedown-cancel"></i></span>
                `;

                if (sheet.color) {
                    const colorBar = document.createElement('div');
                    colorBar.className = 'odinsheet-sheets-item-color';
                    colorBar.style.cssText = `position: absolute; width: 100%; height: 3px; bottom: 0px; left: 0px; background-color: ${sheet.color};`;
                    tab.style.position = 'relative';
                    tab.appendChild(colorBar);
                }

                tab.addEventListener('click', (e) => {
                    if (e.target.closest('.odinsheet-sheets-item-menu')) {
                        e.stopPropagation();
                        this._openTabContextMenu(e, sheet.id);
                    } else {
                        this.switchSheet(sheet.id);
                    }
                });

                tab.addEventListener('dblclick', (e) => {
                    e.stopPropagation();
                    this._renameTabInline(tab, sheet.id);
                });

                tab.addEventListener('contextmenu', (e) => {
                    e.preventDefault();
                    this._openTabContextMenu(e, sheet.id);
                });

                this.sheetTabsContainer.appendChild(tab);
            });
        }

        _openTabContextMenu(e, sheetId) {
            const menu = this.sheetContextMenu;
            if (!menu) return;

            this.switchSheet(sheetId);
            const targetSheet = this.sheets.get(sheetId);
            if (!targetSheet) return;

            menu.innerHTML = `
                <div id="odinsheetsheetconfigdelete" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabDelete')}</div>
                </div>
                <div id="odinsheetsheetconfigcopy" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabCopy')}</div>
                </div>
                <div id="odinsheetsheetconfigrename" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabRename')}</div>
                </div>
                <div id="odinsheetsheetconfigcolor" class="odinsheet-cols-menuitem odinsheet-cols-submenu odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">
                        ${this.t('tabColor')} <span class="odinsheet-submenu-arrow" style="user-select: none;">▶</span>
                    </div>
                </div>
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheetsheetconfighide" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabHide')}</div>
                </div>
                <div id="odinsheetsheetconfigshow" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabUnhide')}</div>
                </div>
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheetsheetconfigmoveleft" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabMoveLeft')}</div>
                </div>
                <div id="odinsheetsheetconfigmoveright" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabMoveRight')}</div>
                </div>
            `;

            menu.style.display = 'block';
            const mRect = menu.getBoundingClientRect();
            const posX = Math.max(10, Math.min(window.innerWidth - mRect.width - 10, e.clientX || 100));
            const posY = Math.max(10, (e.clientY ? e.clientY - mRect.height - 4 : window.innerHeight - 300));
            menu.style.left = `${posX}px`;
            menu.style.top = `${posY}px`;

            const hideAllMenus = () => {
                menu.style.display = 'none';
                if (this.sheetColorSubmenu) this.sheetColorSubmenu.style.display = 'none';
                document.removeEventListener('mousedown', onDocClick);
            };

            const onDocClick = (evt) => {
                if (!menu.contains(evt.target) && (!this.sheetColorSubmenu || !this.sheetColorSubmenu.contains(evt.target))) {
                    hideAllMenus();
                }
            };
            setTimeout(() => document.addEventListener('mousedown', onDocClick), 0);

            menu.querySelector('#odinsheetsheetconfigdelete')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                this.deleteSheet(sheetId);
            });

            menu.querySelector('#odinsheetsheetconfigcopy')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                this.copySheet(targetSheet.id);
            });

            menu.querySelector('#odinsheetsheetconfigrename')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                const tabEl = this.sheetTabsContainer.querySelector(`[data-id="${sheetId}"]`);
                if (tabEl) this._renameTabInline(tabEl, sheetId);
            });

            const colorItem = menu.querySelector('#odinsheetsheetconfigcolor');
            const showColorSubmenu = () => {
                if (!this.sheetColorSubmenu) return;
                const sub = this.sheetColorSubmenu;
                const tabColors = ['#ff4d4f', '#ff7a45', '#ffa940', '#ffc53d', '#bae637', '#52c41a', '#13c2c2', '#1890ff', '#2f54eb', '#722ed1'];
                sub.innerHTML = `
                    <div id="odinsheetsheetconfigcolorreset" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                        <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('tabResetColor')}</div>
                    </div>
                    <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                    <div style="padding: 6px 12px; display: grid; grid-template-columns: repeat(5, 20px); gap: 6px;">
                        ${tabColors.map(c => `<div class="odin-color-swatch" style="background-color:${c};width:20px;height:20px;border-radius:2px;cursor:pointer;border:1px solid rgba(0,0,0,0.15);" data-color="${c}"></div>`).join('')}
                    </div>
                `;
                sub.style.display = 'block';
                const cRect = colorItem.getBoundingClientRect();
                sub.style.left = `${cRect.right + 2}px`;
                sub.style.top = `${cRect.top}px`;

                sub.querySelector('#odinsheetsheetconfigcolorreset')?.addEventListener('click', (ev) => {
                    ev.stopPropagation();
                    hideAllMenus();
                    this.takeSnapshot();
                    delete targetSheet.color;
                    this._renderTabs();
                    if (this.hook?.updated) this.hook.updated();
                });

                sub.querySelectorAll('.odin-color-swatch').forEach(sw => {
                    sw.addEventListener('click', (ev) => {
                        ev.stopPropagation();
                        hideAllMenus();
                        this.takeSnapshot();
                        targetSheet.color = sw.dataset.color;
                        this._renderTabs();
                        if (this.hook?.updated) this.hook.updated();
                    });
                });
            };

            colorItem?.addEventListener('mouseenter', showColorSubmenu);
            colorItem?.addEventListener('click', showColorSubmenu);

            menu.querySelector('#odinsheetsheetconfighide')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                const visibleSheets = this.sheetOrder.filter(id => this.sheets.get(id)?.hide !== 1);
                if (visibleSheets.length <= 1) {
                    alert(this.t('sheetNeedOneVisible'));
                    return;
                }
                this.takeSnapshot();
                targetSheet.hide = 1;
                const nextVisible = visibleSheets.find(id => id !== sheetId) || this.sheetOrder[0];
                this.switchSheet(nextVisible);
                if (this.hook?.updated) this.hook.updated();
            });

            menu.querySelector('#odinsheetsheetconfigshow')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                const hiddenSheets = this.sheetOrder.map(id => this.sheets.get(id)).filter(s => s && s.hide === 1);
                if (hiddenSheets.length === 0) {
                    alert(this.t('sheetNoHidden'));
                    return;
                }
                this.takeSnapshot();
                hiddenSheets[0].hide = 0;
                this.switchSheet(hiddenSheets[0].id);
                if (this.hook?.updated) this.hook.updated();
            });

            menu.querySelector('#odinsheetsheetconfigmoveleft')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                const idx = this.sheetOrder.indexOf(sheetId);
                if (idx > 0) {
                    this.takeSnapshot();
                    const temp = this.sheetOrder[idx];
                    this.sheetOrder[idx] = this.sheetOrder[idx - 1];
                    this.sheetOrder[idx - 1] = temp;
                    this._renderTabs();
                    if (this.hook?.updated) this.hook.updated();
                }
            });

            menu.querySelector('#odinsheetsheetconfigmoveright')?.addEventListener('click', (ev) => {
                ev.stopPropagation();
                hideAllMenus();
                const idx = this.sheetOrder.indexOf(sheetId);
                if (idx >= 0 && idx < this.sheetOrder.length - 1) {
                    this.takeSnapshot();
                    const temp = this.sheetOrder[idx];
                    this.sheetOrder[idx] = this.sheetOrder[idx + 1];
                    this.sheetOrder[idx + 1] = temp;
                    this._renderTabs();
                    if (this.hook?.updated) this.hook.updated();
                }
            });
        }

        _openCellContextMenu(e) {
            const menu = this.cellContextMenu;
            const submenu = this.container.querySelector('#odinsheet-cols-submenu');
            if (!menu) return;

            const sheet = this.getActiveSheet();
            if (!sheet) return;

            const rect = this.canvas.getBoundingClientRect();
            const mouseX = e.clientX - rect.left;
            const mouseY = e.clientY - rect.top;

            const hit = this.hitTest(mouseX, mouseY);
            if (hit) {
                const sel = this.selection;
                const minR = Math.min(sel.r0, sel.r1);
                const maxR = Math.max(sel.r0, sel.r1);
                const minC = Math.min(sel.c0, sel.c1);
                const maxC = Math.max(sel.c0, sel.c1);

                if (hit.type === 'cell') {
                    if (hit.r < minR || hit.r > maxR || hit.c < minC || hit.c > maxC) {
                        sel.r0 = hit.r; sel.r1 = hit.r; sel.c0 = hit.c; sel.c1 = hit.c;
                        sel.activeR = hit.r; sel.activeC = hit.c;
                        this.render();
                        this._onSelectionChange();
                    }
                } else if (hit.type === 'row-header') {
                    if (hit.r < minR || hit.r > maxR || minC !== 0 || maxC !== sheet.colCount - 1) {
                        sel.r0 = hit.r; sel.r1 = hit.r; sel.c0 = 0; sel.c1 = sheet.colCount - 1;
                        sel.activeR = hit.r; sel.activeC = 0;
                        this.render();
                        this._onSelectionChange();
                    }
                } else if (hit.type === 'col-header') {
                    if (hit.c < minC || hit.c > maxC || minR !== 0 || maxR !== sheet.rowCount - 1) {
                        sel.c0 = hit.c; sel.c1 = hit.c; sel.r0 = 0; sel.r1 = sheet.rowCount - 1;
                        sel.activeR = 0; sel.activeC = hit.c;
                        this.render();
                        this._onSelectionChange();
                    }
                }
            }

            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            const curCell = sheet.getCell(sel.activeR, sel.activeC);
            const hasPostil = !!curCell?.ps;
            const isPostilShown = !!curCell?.ps?.isShow;

            menu.innerHTML = `
                <div id="odinsheet-ctx-copy" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel"><span>${this.t('ctxCopy')}</span></div>
                </div>
                <div id="odinsheet-ctx-copy-as" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel" style="display:flex;justify-content:space-between;align-items:center;width:100%;"><span>${this.t('ctxCopyAs')}</span><span class="odinsheet-submenu-arrow">▶</span></div>
                </div>
                <div id="odinsheet-ctx-paste" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel"><span>${this.t('ctxPaste')}</span></div>
                </div>
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheet-ctx-ins-row" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxInsRow')}</div>
                </div>
                <div id="odinsheet-ctx-ins-col" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxInsCol')}</div>
                </div>
                <div id="odinsheet-ctx-del-row" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxDelRow')}</div>
                </div>
                <div id="odinsheet-ctx-del-col" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxDelCol')}</div>
                </div>
                <div id="odinsheet-ctx-del-cells" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel" style="display:flex;justify-content:space-between;align-items:center;width:100%;"><span>${this.t('ctxDelCells')}</span><span class="odinsheet-submenu-arrow">▶</span></div>
                </div>
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheet-ctx-autofit-col" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel"><span>${this.t('autoFitCol')}</span></div>
                </div>
                <div id="odinsheet-ctx-autofit-row" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel"><span>${this.t('autoFitRow')}</span></div>
                </div>
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheet-ctx-clear" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel"><span>${this.t('ctxClear')}</span></div>
                </div>
                <div id="odinsheet-ctx-matrix" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel" style="display:flex;justify-content:space-between;align-items:center;width:100%;"><span>${this.t('ctxMatrix')}</span><span class="odinsheet-submenu-arrow">▶</span></div>
                </div>
                <div id="odinsheet-ctx-sort-range" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel" style="display:flex;justify-content:space-between;align-items:center;width:100%;"><span>${this.t('ctxSortRange')}</span><span class="odinsheet-submenu-arrow">▶</span></div>
                </div>
                <div id="odinsheet-ctx-filter-range" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxFilterRange')}</div>
                </div>
                <div id="odinsheet-ctx-chart" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxChart')}</div>
                </div>
                <div id="odinsheet-ctx-img" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxImg')}</div>
                </div>
                <div id="odinsheet-ctx-link" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxLink')}</div>
                </div>
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheet-ctx-postil" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${hasPostil ? this.t('ctxPostilEdit') : this.t('ctxPostilInsert')}</div>
                </div>
                ${hasPostil ? `
                <div id="odinsheet-ctx-del-postil" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxPostilDel')}</div>
                </div>
                <div id="odinsheet-ctx-toggle-postil" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${isPostilShown ? this.t('ctxPostilHide') : this.t('ctxPostilShow')}</div>
                </div>
                ` : ''}
                <div class="odinsheet-menuseparator odinsheet-mousedown-cancel" role="separator"></div>
                <div id="odinsheet-ctx-format" class="odinsheet-cols-menuitem odinsheet-mousedown-cancel">
                    <div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${this.t('ctxFormat')}</div>
                </div>
            `;

            menu.style.display = 'block';
            if (submenu) submenu.style.display = 'none';

            const mRect = menu.getBoundingClientRect();
            const posX = Math.max(10, Math.min(window.innerWidth - mRect.width - 10, e.clientX));
            let posY = e.clientY;
            if (posY + mRect.height > window.innerHeight - 10) {
                posY = Math.max(10, window.innerHeight - mRect.height - 10);
            }
            menu.style.left = `${posX}px`;
            menu.style.top = `${posY}px`;

            const hideAll = () => {
                menu.style.display = 'none';
                if (submenu) submenu.style.display = 'none';
                document.removeEventListener('mousedown', onDocClick);
            };

            const onDocClick = (evt) => {
                if (!menu.contains(evt.target) && (!submenu || !submenu.contains(evt.target))) {
                    hideAll();
                }
            };
            setTimeout(() => document.addEventListener('mousedown', onDocClick), 0);

            const showSub = (parentEl, items) => {
                if (!submenu) return;
                submenu.innerHTML = '';
                items.forEach(it => {
                    const row = document.createElement('div');
                    row.className = 'odinsheet-cols-menuitem odinsheet-mousedown-cancel';
                    row.innerHTML = `<div class="odinsheet-cols-menuitem-content odinsheet-mousedown-cancel">${it.label}</div>`;
                    row.addEventListener('click', (ev) => {
                        ev.stopPropagation();
                        hideAll();
                        it.action();
                    });
                    submenu.appendChild(row);
                });
                const pRect = parentEl.getBoundingClientRect();
                submenu.style.display = 'block';
                const sRect = submenu.getBoundingClientRect();
                let sLeft = pRect.right + 2;
                if (sLeft + sRect.width > window.innerWidth) {
                    sLeft = Math.max(10, pRect.left - sRect.width - 2);
                }
                let sTop = pRect.top;
                if (sTop + sRect.height > window.innerHeight) {
                    sTop = Math.max(10, window.innerHeight - sRect.height - 10);
                }
                submenu.style.left = `${sLeft}px`;
                submenu.style.top = `${sTop}px`;
            };

            menu.querySelectorAll('.odinsheet-cols-menuitem:not(#odinsheet-ctx-copy-as):not(#odinsheet-ctx-del-cells):not(#odinsheet-ctx-matrix):not(#odinsheet-ctx-sort-range)').forEach(el => {
                el.addEventListener('mouseenter', () => {
                    if (submenu) submenu.style.display = 'none';
                });
            });

            menu.querySelector('#odinsheet-ctx-copy')?.addEventListener('click', () => { hideAll(); this.copySelection(); });
            menu.querySelector('#odinsheet-ctx-paste')?.addEventListener('click', () => { hideAll(); this.pasteClipboard(); });

            const copyAsEl = menu.querySelector('#odinsheet-ctx-copy-as');
            if (copyAsEl) {
                copyAsEl.addEventListener('mouseenter', () => {
                    showSub(copyAsEl, [
                        {
                            label: this.t('plainTextTsv'), action: () => {
                                const tsv = this.getSelectionAsText('\t');
                                navigator.clipboard?.writeText(tsv);
                            }
                        },
                        {
                            label: this.t('htmlTable'), action: () => {
                                const html = this.getSelectionAsHtml();
                                navigator.clipboard?.writeText(html);
                            }
                        },
                        {
                            label: this.t('csvFormat'), action: () => {
                                const csv = this.getSelectionAsText(',');
                                navigator.clipboard?.writeText(csv);
                            }
                        },
                        {
                            label: this.t('jsonArray'), action: () => {
                                const json = this.getSelectionAsJson();
                                navigator.clipboard?.writeText(json);
                            }
                        }
                    ]);
                });
            }

            menu.querySelector('#odinsheet-ctx-ins-row')?.addEventListener('click', () => { hideAll(); this.insertRow(minR, 1); });
            menu.querySelector('#odinsheet-ctx-ins-col')?.addEventListener('click', () => { hideAll(); this.insertCol(minC, 1); });
            menu.querySelector('#odinsheet-ctx-del-row')?.addEventListener('click', () => { hideAll(); this.deleteRow(minR, maxR - minR + 1); });
            menu.querySelector('#odinsheet-ctx-del-col')?.addEventListener('click', () => { hideAll(); this.deleteCol(minC, maxC - minC + 1); });

            const delCellsEl = menu.querySelector('#odinsheet-ctx-del-cells');
            if (delCellsEl) {
                delCellsEl.addEventListener('mouseenter', () => {
                    showSub(delCellsEl, [
                        { label: this.t('shiftLeft'), action: () => this.shiftCellsLeft() },
                        { label: this.t('shiftUp'), action: () => this.shiftCellsUp() }
                    ]);
                });
            }

            menu.querySelector('#odinsheet-ctx-autofit-col')?.addEventListener('click', () => {
                hideAll();
                this.autoFit('col', { row: [minR, maxR], column: [minC, maxC] });
            });
            menu.querySelector('#odinsheet-ctx-autofit-row')?.addEventListener('click', () => {
                hideAll();
                this.autoFit('row', { row: [minR, maxR], column: [minC, maxC] });
            });

            menu.querySelector('#odinsheet-ctx-clear')?.addEventListener('click', () => { hideAll(); this.clearRange(); });

            const matrixEl = menu.querySelector('#odinsheet-ctx-matrix');
            if (matrixEl) {
                matrixEl.addEventListener('mouseenter', () => {
                    showSub(matrixEl, [
                        { label: this.t('transpose'), action: () => this.transposeSelection() },
                        { label: this.t('flipH'), action: () => this.flipSelectionH() },
                        { label: this.t('flipV'), action: () => this.flipSelectionV() }
                    ]);
                });
            }

            const sortRangeEl = menu.querySelector('#odinsheet-ctx-sort-range');
            if (sortRangeEl) {
                sortRangeEl.addEventListener('mouseenter', () => {
                    showSub(sortRangeEl, [
                        { label: this.t('sortAsc'), action: () => this.sortRange(true, sel.activeC) },
                        { label: this.t('sortDesc'), action: () => this.sortRange(false, sel.activeC) }
                    ]);
                });
            }

            menu.querySelector('#odinsheet-ctx-filter-range')?.addEventListener('click', () => { hideAll(); this.openFilterModal(sel.activeC); });

            menu.querySelector('#odinsheet-ctx-chart')?.addEventListener('click', () => {
                hideAll();
                this.createChartFromSelection();
            });

            menu.querySelector('#odinsheet-ctx-img')?.addEventListener('click', () => {
                hideAll();
                if (this.imgUpload) this.imgUpload.click();
            });

            menu.querySelector('#odinsheet-ctx-link')?.addEventListener('click', () => {
                hideAll();
                this.openInsertLinkModal();
            });

            menu.querySelector('#odinsheet-ctx-postil')?.addEventListener('click', () => {
                hideAll();
                this.showPostilBox(sel.activeR, sel.activeC, true);
            });
            menu.querySelector('#odinsheet-ctx-del-postil')?.addEventListener('click', () => {
                hideAll();
                this.deletePostil(sel.activeR, sel.activeC);
            });
            menu.querySelector('#odinsheet-ctx-toggle-postil')?.addEventListener('click', () => {
                hideAll();
                this.togglePostilShow(sel.activeR, sel.activeC);
            });

            menu.querySelector('#odinsheet-ctx-format')?.addEventListener('click', () => {
                hideAll();
                const fmt = prompt(this.t('promptCustomFormat'), 'General');
                if (fmt) {
                    this.setRangeFormat('ct', { fa: fmt, t: fmt.includes('%') || fmt.includes('0') ? 'n' : 'g' });
                }
            });
        }

        showSheetListMenu() {
            let listMenu = document.getElementById('odinsheet-sheet-list');
            if (!listMenu) {
                listMenu = document.createElement('div');
                listMenu.id = 'odinsheet-sheet-list';
                listMenu.className = 'odinsheet-cols-menu odinsheet-rightgclick-menu odinsheet-mousedown-cancel';
                listMenu.style.cssText = 'position: fixed; z-index: var(--odin-z-dropdown, 1000); min-width: 170px; max-height: 320px; overflow-y: auto; background: #ffffff; border: 1px solid #d4d4d4; box-shadow: 0 4px 16px rgba(0, 0, 0, 0.15); border-radius: 2px; padding: 4px 0;';
                document.body.appendChild(listMenu);
            }
            listMenu.innerHTML = '';
            this.sheetOrder.forEach(sId => {
                const sh = this.sheets.get(sId);
                if (!sh) return;
                const item = document.createElement('div');
                item.className = 'odinsheet-cols-menuitem';
                item.style.cssText = 'display: flex; align-items: center; justify-content: space-between; padding: 6px 14px; cursor: pointer; font-size: 13px;';
                const isActive = (sh.id === this.activeSheetId);
                const esc = (s) => core.escapeHtml
                    ? core.escapeHtml(s)
                    : String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
                const safeName = esc(sh.name);
                const safeColor = sh.color ? esc(sh.color) : '';
                item.innerHTML = `
                    <div style="display:flex;align-items:center;gap:6px;">
                        <span style="width:14px;color:var(--btn-bg);font-weight:bold;font-size:14px;">${isActive ? '✓' : ''}</span>
                        ${safeColor ? `<span style="width:10px;height:10px;border-radius:2px;background:${safeColor};display:inline-block;"></span>` : ''}
                        <span>${safeName}</span>
                    </div>
                    ${sh.hide === 1 ? `<span style="color:#999;font-size:11px;">${core.escapeHtml(this.t('sheetHiddenTag'))}</span>` : ''}
                `;
                item.addEventListener('click', () => {
                    listMenu.style.display = 'none';
                    this.switchSheet(sh.id);
                });
                listMenu.appendChild(item);
            });

            const mBtn = this.sheetMenuBtn;
            if (!mBtn) return;
            const rect = mBtn.getBoundingClientRect();
            listMenu.style.display = 'block';
            listMenu.style.left = `${rect.left}px`;
            listMenu.style.bottom = `${window.innerHeight - rect.top + 4}px`;
            listMenu.style.top = 'auto';

            const onDocClick = (e) => {
                if (!listMenu.contains(e.target) && !mBtn.contains(e.target)) {
                    listMenu.style.display = 'none';
                    document.removeEventListener('mousedown', onDocClick);
                }
            };
            setTimeout(() => document.addEventListener('mousedown', onDocClick), 0);
        }

        applyFormulaToSelection(fnName) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();

            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            if (minR !== maxR || minC !== maxC) {
                const targetRow = maxR + 1;
                for (let c = minC; c <= maxC; c++) {
                    const rangeTxt = formatA1(minR, c, maxR, c);
                    const formula = `=${fnName}(${rangeTxt})`;
                    sheet.setCell(targetRow, c, formula);
                }
                this.selection = { r0: targetRow, c0: minC, r1: targetRow, c1: maxC, activeR: targetRow, activeC: minC, isSelecting: false };
            } else {
                let topR = sel.activeR - 1;
                while (topR >= 0) {
                    const val = sheet.getCell(topR, sel.activeC)?.v;
                    if (val === null || val === undefined || val === '' || isNaN(Number(val))) break;
                    topR--;
                }
                topR++;
                if (topR < sel.activeR) {
                    const rangeTxt = formatA1(topR, sel.activeC, sel.activeR - 1, sel.activeC);
                    sheet.setCell(sel.activeR, sel.activeC, `=${fnName}(${rangeTxt})`);
                } else {
                    sheet.setCell(sel.activeR, sel.activeC, `=${fnName}()`);
                    this.startEdit(sel.activeR, sel.activeC);
                }
            }

            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }

        // --- 多条件筛选与排序 ---
        toggleFilterModal(targetCol = null) {
            const modal = this.container?.querySelector('#odinsheet-filter-modal');
            if (!modal) return;
            if (modal.style.display !== 'none') {
                this.closeFilterModal();
            } else {
                this.openFilterModal(targetCol);
            }
        }

        closeFilterModal() {
            const modal = this.container?.querySelector('#odinsheet-filter-modal');
            if (modal) modal.style.display = 'none';
        }

        openFilterModal(targetCol = null) {
            this.closeAllModals();
            const modal = this.container?.querySelector('#odinsheet-filter-modal');
            if (!modal) return;

            const sheet = this.getActiveSheet();
            if (!sheet) return;

            this.updateModalsI18n();

            modal.style.display = 'block';
            if (!modal._hasCustomPosition) {
                const stageW = this.stage ? this.stage.clientWidth : 640;
                const modalW = modal.offsetWidth || 640;
                const left = Math.max(16, Math.floor((stageW - modalW) / 2));
                modal.style.left = `${left}px`;
                modal.style.top = '65px';
                modal.style.transform = 'none';
            }

            const header = modal.querySelector('.odinsheet-modal-wizard-header');
            this.makeModalDraggable(modal, header);

            const headerR = typeof core.detectHeaderRowIndex === 'function' ? core.detectHeaderRowIndex(sheet) : 0;
            const colOptions = [];
            for (let c = 0; c < sheet.colCount; c++) {
                const cl = sheet.getCell(headerR, c);
                const headerText = cl ? (cl.m != null ? String(cl.m) : (cl.v != null ? String(cl.v) : '')).trim() : '';
                const letter = colIdxToLetter(c);
                const colLabel = `${this.t('filterColLabel', { letter })}${headerText ? ' (' + headerText + ')' : ''}`;
                colOptions.push({
                    col: c,
                    label: colLabel
                });
            }

            const rulesContainer = modal.querySelector('#filter-rules-container');
            rulesContainer.innerHTML = '';

            const existingRules = sheet.filterRules && sheet.filterRules.length > 0 ? sheet.filterRules : null;
            if (existingRules) {
                existingRules.forEach(rule => {
                    this._renderFilterRuleRow(rule, colOptions, rulesContainer);
                });
            } else {
                const defaultCol = targetCol !== null && targetCol !== undefined ? targetCol : (this.selection.activeC || 0);
                this._renderFilterRuleRow({ col: defaultCol, op: 'contains', val: '' }, colOptions, rulesContainer);
            }

            const radios = modal.querySelectorAll('input[name="filter-logic"]');
            const logicPills = modal.querySelectorAll('#filter-logic-pills .odinsheet-fn-cat-btn');
            const setLogic = (mode) => {
                radios.forEach(r => { r.checked = (r.value === mode); });
                logicPills.forEach(btn => {
                    btn.classList.toggle('active', btn.dataset.logic === mode);
                });
            };
            logicPills.forEach(btn => {
                btn.onclick = () => setLogic(btn.dataset.logic);
            });
            setLogic(sheet.filterMatchMode || 'and');

            const scopeTypeSelect = modal.querySelector('#filter-scope-type');
            const scopeCustomWrap = modal.querySelector('#filter-scope-custom-wrap');
            const scopeStartInput = modal.querySelector('#filter-scope-start');
            const scopeEndInput = modal.querySelector('#filter-scope-end');
            const scopePills = modal.querySelectorAll('#filter-scope-pills .odinsheet-fn-cat-btn');

            const setScope = (type) => {
                scopeTypeSelect.value = type;
                scopePills.forEach(btn => {
                    btn.classList.toggle('active', btn.dataset.scope === type);
                });
                scopeCustomWrap.style.display = (type === 'custom') ? 'flex' : 'none';
            };
            scopePills.forEach(btn => {
                btn.onclick = () => setScope(btn.dataset.scope);
            });

            if (sheet.filterScope?.type) {
                setScope(sheet.filterScope.type);
                if (sheet.filterScope.type === 'custom') {
                    scopeStartInput.value = (sheet.filterScope.startR || 1) + 1;
                    scopeEndInput.value = (sheet.filterScope.endR || sheet.rowCount - 1) + 1;
                }
            } else {
                setScope('data');
                scopeStartInput.value = '2';
                scopeEndInput.value = String(Math.min(sheet.rowCount, 100));
            }

            const msgEl = modal.querySelector('#filter-result-msg');
            const statusBadge = modal.querySelector('#filter-status-badge');
            if (sheet.hiddenRows && sheet.hiddenRows.size > 0) {
                statusBadge.style.display = 'inline-block';
                statusBadge.textContent = this.t('filterActiveCount', { count: (sheet.filterRules || []).length });
                const totalScope = (sheet.filterScope?.endR || sheet.rowCount - 1) - (sheet.filterScope?.startR || 1) + 1;
                const hiddenCount = Array.from(sheet.hiddenRows).filter(r => r >= (sheet.filterScope?.startR || 1) && r <= (sheet.filterScope?.endR || sheet.rowCount - 1)).length;
                msgEl.innerHTML = '';
                const summarySpan = document.createElement('span');
                summarySpan.textContent = this.t('filterActiveSummary', { shown: totalScope - hiddenCount, hidden: hiddenCount });
                msgEl.appendChild(summarySpan);
                msgEl.style.color = 'var(--text-color)';
                msgEl.style.background = 'var(--input-bg)';
                msgEl.style.border = '1px solid var(--btn-bg)';
            } else {
                statusBadge.style.display = 'none';
                msgEl.innerHTML = `<span>${this.t('filterHint')}</span>`;
                msgEl.style.color = 'var(--text-color)';
                msgEl.style.background = 'var(--input-bg)';
                msgEl.style.border = '1px solid var(--border-color)';
            }

            const btnClose = modal.querySelector('#filter-modal-close');
            if (btnClose) btnClose.onclick = () => this.closeFilterModal();
            modal.querySelector('#filter-btn-cancel').onclick = () => this.closeFilterModal();

            modal.querySelector('#filter-add-rule-btn').onclick = () => {
                this._renderFilterRuleRow({ col: 0, op: 'contains', val: '' }, colOptions, rulesContainer);
            };

            modal.querySelector('#filter-btn-clear').onclick = () => {
                this.clearFilter();
                statusBadge.style.display = 'none';
                msgEl.innerHTML = `<span>✓ ${core.escapeHtml(this.t('filterClearedMsg'))}</span>`;
                msgEl.style.color = 'var(--text-color)';
                msgEl.style.background = 'var(--input-bg)';
                msgEl.style.border = '1px solid var(--border-color)';
            };

            modal.querySelector('#filter-btn-apply').onclick = () => {
                this.applyFilter();
            };
        }

        _renderFilterRuleRow(rule, colOptions, container) {
            const rowEl = document.createElement('div');
            rowEl.className = 'filter-rule-row';
            rowEl.style.cssText = 'display:flex;align-items:center;gap:8px;background:var(--input-bg,var(--panel-bg));padding:8px 10px;border-radius:8px;border:1px solid var(--border-color);box-shadow:0 1px 3px rgba(0,0,0,0.02);';

            const colSelect = document.createElement('select');
            colSelect.className = 'filter-rule-col';
            colSelect.style.cssText = 'flex:1.2;min-width:110px;height:32px;padding:0 8px;font-size:12px;border:1px solid var(--border-color);border-radius:6px;background:var(--input-bg);color:var(--text-color);outline:none;';
            colOptions.forEach(opt => {
                const optEl = document.createElement('option');
                optEl.value = opt.col;
                optEl.textContent = opt.label;
                if (opt.col === rule.col) optEl.selected = true;
                colSelect.appendChild(optEl);
            });

            const esc = core.escapeHtml;
            const opSelect = document.createElement('select');
            opSelect.className = 'filter-rule-op';
            opSelect.style.cssText = 'flex:1.2;min-width:110px;height:32px;padding:0 8px;font-size:12px;border:1px solid var(--border-color);border-radius:6px;background:var(--input-bg);color:var(--text-color);outline:none;';
            opSelect.innerHTML = `
                <optgroup label="${esc(this.t('filterOpGroupText'))}">
                    <option value="contains">${esc(this.t('filterOpContains'))}</option>
                    <option value="not_contains">${esc(this.t('filterOpNotContains'))}</option>
                    <option value="equals">${esc(this.t('filterOpEquals'))}</option>
                    <option value="not_equals">${esc(this.t('filterOpNotEquals'))}</option>
                    <option value="starts_with">${esc(this.t('filterOpStartsWith'))}</option>
                    <option value="ends_with">${esc(this.t('filterOpEndsWith'))}</option>
                </optgroup>
                <optgroup label="${esc(this.t('filterOpGroupNum'))}">
                    <option value="gt">${esc(this.t('filterOpGt'))}</option>
                    <option value="gte">${esc(this.t('filterOpGte'))}</option>
                    <option value="lt">${esc(this.t('filterOpLt'))}</option>
                    <option value="lte">${esc(this.t('filterOpLte'))}</option>
                    <option value="num_equals">${esc(this.t('filterOpNumEquals'))}</option>
                </optgroup>
                <optgroup label="${esc(this.t('filterOpGroupEmpty'))}">
                    <option value="empty">${esc(this.t('filterOpEmpty'))}</option>
                    <option value="not_empty">${esc(this.t('filterOpNotEmpty'))}</option>
                </optgroup>
            `;
            opSelect.value = rule.op || 'contains';

            const valInput = document.createElement('input');
            valInput.type = 'text';
            valInput.className = 'filter-rule-val';
            valInput.placeholder = this.t('filterValPlaceholder');
            valInput.value = rule.val || '';
            valInput.style.cssText = 'flex:1.2;min-width:90px;height:32px;padding:0 8px;font-size:12px;border:1px solid var(--border-color);border-radius:6px;background:var(--input-bg);color:var(--text-color);outline:none;';

            const updateValState = () => {
                const isBlankOp = opSelect.value === 'empty' || opSelect.value === 'not_empty';
                valInput.disabled = isBlankOp;
                valInput.style.opacity = isBlankOp ? '0.4' : '1';
                valInput.style.background = isBlankOp ? 'var(--bg-color)' : 'var(--input-bg)';
            };
            opSelect.onchange = updateValState;
            updateValState();

            const delBtn = document.createElement('button');
            delBtn.type = 'button';
            delBtn.className = 'filter-rule-del';
            delBtn.title = this.t('filterDeleteRule');
            delBtn.innerHTML = '&times;';
            delBtn.style.cssText = 'border:none;background:transparent;cursor:pointer;color:var(--text-color);opacity:0.65;font-size:18px;width:26px;height:26px;display:flex;align-items:center;justify-content:center;border-radius:50%;line-height:1;transition:all 0.15s;flex-shrink:0;';
            delBtn.onmouseenter = () => { delBtn.style.color = '#ef4444'; delBtn.style.background = 'rgba(239, 68, 68, 0.12)'; delBtn.style.opacity = '1'; };
            delBtn.onmouseleave = () => { delBtn.style.color = 'var(--text-color)'; delBtn.style.background = 'transparent'; delBtn.style.opacity = '0.65'; };
            delBtn.onclick = () => {
                rowEl.remove();
            };

            rowEl.appendChild(colSelect);
            rowEl.appendChild(opSelect);
            rowEl.appendChild(valInput);
            rowEl.appendChild(delBtn);

            container.appendChild(rowEl);
        }

        _evaluateSingleFilterRule(sheet, r, rule) {
            return core.matchesFilterCondition(sheet.getCell(r, rule.col), rule.op, rule.val);
        }

        _resolveFilterCol(sheet, colSpec, headerR = 0) {
            if (typeof colSpec === 'number' && Number.isFinite(colSpec)) {
                return Math.max(0, Math.floor(colSpec));
            }
            if (typeof colSpec === 'string') {
                const s = colSpec.trim();
                const lower = s.toLowerCase();
                for (let c = 0; c < sheet.colCount; c++) {
                    const hCell = sheet.getCell(headerR, c);
                    const hText = hCell ? String(hCell.m ?? hCell.v ?? '').trim().toLowerCase() : '';
                    if (hText && hText === lower) return c;
                }
                if (/^[A-Za-z]+$/.test(s)) {
                    return colLetterToIdx(s);
                }
                if (/^\d+$/.test(s)) {
                    return Math.max(0, parseInt(s, 10));
                }
            }
            return 0;
        }

        filterRange(rulesOrCol, op = 'contains', val = '', setting = {}) {
            let opts = (typeof setting === 'object' && setting !== null) ? setting : {};
            let rawRules = [];

            if (Array.isArray(rulesOrCol)) {
                rawRules = rulesOrCol;
                if (typeof op === 'object' && op !== null) opts = op;
            } else if (typeof rulesOrCol === 'object' && rulesOrCol !== null) {
                opts = rulesOrCol;
                if (Array.isArray(rulesOrCol.rules)) {
                    rawRules = rulesOrCol.rules;
                } else if (rulesOrCol.col !== undefined || rulesOrCol.column !== undefined) {
                    rawRules = [{ col: rulesOrCol.col ?? rulesOrCol.column, op: rulesOrCol.op || rulesOrCol.operator || 'contains', val: rulesOrCol.val ?? rulesOrCol.value ?? '' }];
                }
            } else if (rulesOrCol !== undefined && rulesOrCol !== null) {
                rawRules = [{ col: rulesOrCol, op: op || 'contains', val: val ?? '' }];
            }

            const sheet = this.resolveSheet(opts.sheet || opts.order || opts.name) || this.getActiveSheet();
            if (!sheet) return { success: false, shownCount: 0, hiddenCount: 0 };

            const hasHeader = opts.hasHeader !== false;
            let headerR = 0;
            let startR = hasHeader ? 1 : 0;
            let endR = Math.max(0, sheet.rowCount - 1);

            if (opts.range || opts.cellrange) {
                const rng = this._resolveRange(opts.range || opts.cellrange);
                headerR = Number.isInteger(opts.headerRow) ? opts.headerRow : rng.row[0];
                startR = hasHeader ? Math.min(rng.row[1], rng.row[0] + 1) : rng.row[0];
                endR = rng.row[1];
            } else {
                const bounds = sheet.getDataBounds();
                const lastDataR = bounds.hasData ? bounds.maxR : 0;
                endR = Math.max(startR, lastDataR);
            }

            const logic = String(opts.logic || opts.matchMode || 'and').toLowerCase() === 'or' ? 'or' : 'and';
            const rawMode = String(opts.mode || opts.action || (opts.exclude || opts.hide ? 'hide' : 'keep')).toLowerCase();
            const hideMode = rawMode === 'hide' || rawMode === 'exclude';
            const rules = rawRules.map(item => ({
                col: this._resolveFilterCol(sheet, item.col ?? item.column ?? 0, headerR),
                op: String(item.op || item.operator || 'contains'),
                val: String(item.val ?? item.value ?? '')
            }));

            this.takeSnapshot();
            if (!sheet.hiddenRows) sheet.hiddenRows = new Set();
            sheet.hiddenRows.clear();

            if (rules.length > 0) {
                for (let r = startR; r <= endR; r++) {
                    const rowMatches = rules.map(rule => this._evaluateSingleFilterRule(sheet, r, rule));
                    const passes = (logic === 'and') ? rowMatches.every(Boolean) : rowMatches.some(Boolean);
                    const shouldHide = hideMode ? passes : !passes;
                    if (shouldHide) {
                        sheet.hiddenRows.add(r);
                    }
                }
                let maxC = 0;
                const headerRowArr = sheet.data[headerR] || [];
                for (let c = 0; c < sheet.colCount; c++) {
                    if (headerRowArr[c] && ((headerRowArr[c].v != null && headerRowArr[c].v !== '') || (headerRowArr[c].m != null && headerRowArr[c].m !== ''))) {
                        maxC = c;
                    }
                }
                rules.forEach(rl => { if (typeof rl.col === 'number' && rl.col > maxC) maxC = rl.col; });
                const endC = Math.min(sheet.colCount - 1, Math.max(maxC, 3));
                sheet.filter_select = {
                    row: [headerR, endR],
                    column: [0, endC]
                };
            } else {
                sheet.filter_select = null;
            }

            const INVERT_FILTER_OP = {
                '==': '!=', '!=': '==', '=': '!=', 'eq': '!=', 'neq': '==',
                '>': '<=', '<=': '>', '>=': '<', '<': '>=',
                'gt': '<=', 'lte': '>', 'gte': '<', 'lt': '>=',
                'contains': 'not_contains', 'not_contains': 'contains',
                'empty': 'not_empty', 'not_empty': 'empty'
            };
            const canInvertAll = hideMode && rules.length > 0 && rules.every(r => Object.prototype.hasOwnProperty.call(INVERT_FILTER_OP, r.op.toLowerCase()));
            sheet.filterRules = canInvertAll
                ? rules.map(r => ({ ...r, op: INVERT_FILTER_OP[r.op.toLowerCase()] }))
                : rules;
            sheet.filterScope = { type: 'data', startR, endR };
            sheet.filterMatchMode = canInvertAll ? (logic === 'or' ? 'and' : 'or') : logic;
            sheet.filterMode = (hideMode && !canInvertAll) ? 'hide' : 'keep';

            const totalScope = Math.max(0, endR - startR + 1);
            const hiddenCount = Array.from(sheet.hiddenRows).filter(r => r >= startR && r <= endR).length;
            const shownCount = Math.max(0, totalScope - hiddenCount);

            this.render();
            this._onSelectionChange();
            this.updateFilterOptions();
            if (this.hook?.updated) this.hook.updated();
            return { success: true, totalRows: totalScope, shownCount, hiddenCount, rules };
        }

        applyFilter() {
            const sheet = this.getActiveSheet();
            const modal = this.container?.querySelector('#odinsheet-filter-modal');
            if (!sheet || !modal) return;

            const scopeType = modal.querySelector('#filter-scope-type').value;
            let startR = 1, endR = sheet.rowCount - 1;

            if (scopeType === 'all') {
                startR = 0;
                endR = sheet.rowCount - 1;
            } else if (scopeType === 'selection') {
                startR = Math.min(this.selection.r0, this.selection.r1);
                endR = Math.max(this.selection.r0, this.selection.r1);
            } else if (scopeType === 'custom') {
                const s = parseInt(modal.querySelector('#filter-scope-start').value, 10) - 1;
                const e = parseInt(modal.querySelector('#filter-scope-end').value, 10) - 1;
                startR = Math.max(0, isNaN(s) ? 1 : s);
                endR = Math.min(sheet.rowCount - 1, isNaN(e) ? sheet.rowCount - 1 : e);
            } else {
                startR = 1;
                endR = sheet.rowCount - 1;
            }

            const ruleRows = modal.querySelectorAll('.filter-rule-row');
            const rules = [];
            ruleRows.forEach(row => {
                const col = parseInt(row.querySelector('.filter-rule-col').value, 10);
                const op = row.querySelector('.filter-rule-op').value;
                const val = row.querySelector('.filter-rule-val').value.trim();
                rules.push({ col, op, val });
            });

            const logicEl = modal.querySelector('input[name="filter-logic"]:checked');
            const logic = logicEl ? logicEl.value : 'and';

            this.takeSnapshot();

            if (!sheet.hiddenRows) sheet.hiddenRows = new Set();
            sheet.hiddenRows.clear();

            if (rules.length > 0) {
                for (let r = startR; r <= endR; r++) {
                    const rowMatches = rules.map(rule => this._evaluateSingleFilterRule(sheet, r, rule));
                    const passes = (logic === 'and') ? rowMatches.every(Boolean) : rowMatches.some(Boolean);
                    if (!passes) {
                        sheet.hiddenRows.add(r);
                    }
                }

                const headerR = startR > 0 ? startR - 1 : 0;
                let maxC = 0;
                const headerRowArr = sheet.data[headerR] || [];
                for (let c = 0; c < sheet.colCount; c++) {
                    if (headerRowArr[c] && ((headerRowArr[c].v != null && headerRowArr[c].v !== '') || (headerRowArr[c].m != null && headerRowArr[c].m !== ''))) {
                        maxC = c;
                    }
                }
                rules.forEach(rl => { if (typeof rl.col === 'number' && rl.col > maxC) maxC = rl.col; });
                const endC = Math.min(sheet.colCount - 1, Math.max(maxC, 3));
                sheet.filter_select = {
                    row: [headerR, endR],
                    column: [0, endC]
                };
            } else {
                sheet.filter_select = null;
            }

            sheet.filterRules = rules;
            sheet.filterScope = { type: scopeType, startR, endR };
            sheet.filterMatchMode = logic;

            const totalScope = endR - startR + 1;
            const hiddenCount = Array.from(sheet.hiddenRows).filter(r => r >= startR && r <= endR).length;
            const shownCount = totalScope - hiddenCount;

            const msgEl = modal.querySelector('#filter-result-msg');
            const statusBadge = modal.querySelector('#filter-status-badge');
            if (rules.length > 0) {
                statusBadge.style.display = 'inline-block';
                statusBadge.textContent = this.t('filterActiveCount', { count: rules.length });
                msgEl.textContent = this.t('filterAppliedSummary', { shown: shownCount, hidden: hiddenCount });
                msgEl.style.color = '#0284c7';
            } else {
                statusBadge.style.display = 'none';
                msgEl.textContent = this.t('filterEmptyRules');
                msgEl.style.color = '#64748b';
            }

            this.render();
            this._onSelectionChange();
            this.updateFilterOptions();
            if (this.hook?.updated) this.hook.updated();
        }

        clearFilter() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            if (sheet.hiddenRows) sheet.hiddenRows.clear();
            sheet.filterRules = [];
            sheet.filter_select = null;

            const modal = this.container?.querySelector('#odinsheet-filter-modal');
            if (modal) {
                const statusBadge = modal.querySelector('#filter-status-badge');
                if (statusBadge) statusBadge.style.display = 'none';
                const msgEl = modal.querySelector('#filter-result-msg');
                if (msgEl) {
                    msgEl.textContent = this.t('filterClearedMsg');
                    msgEl.style.color = '#10b981';
                }
            }

            this.render();
            this._onSelectionChange();
            this.updateFilterOptions();
            if (this.hook?.updated) this.hook.updated();
        }

        toggleFilter() {
            this.toggleFilterModal();
        }

        toggleAutoFilter() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            if (sheet.filter_select) {
                sheet.filter_select = null;
                if (sheet.hiddenRows) sheet.hiddenRows.clear();
                sheet.filterRules = [];
            } else {
                const sel = this.selection;
                const r = sel ? Math.min(sel.r0, sel.r1) : 0;
                let c0 = 0, c1 = sheet.colCount - 1;
                if (sel && Math.abs(sel.c1 - sel.c0) > 0) {
                    c0 = Math.min(sel.c0, sel.c1);
                    c1 = Math.max(sel.c0, sel.c1);
                } else {
                    const row = sheet.data[r] || [];
                    let lastC = 0;
                    for (let c = 0; c < sheet.colCount; c++) {
                        if (row[c] && ((row[c].v != null && row[c].v !== '') || (row[c].m != null && row[c].m !== ''))) {
                            lastC = c;
                        }
                    }
                    c1 = Math.max(lastC, 3);
                }
                sheet.filter_select = { row: [r, r], column: [c0, c1] };
            }
            this.updateFilterOptions();
            this.render();
            if (this.hook?.updated) this.hook.updated();
        }

        // --- 查找与替换 ---
        openSearchReplaceModal(tab = 'find') {
            this.closeAllModals();
            const modal = this.container.querySelector('#odinsheet-search-replace-modal');
            if (!modal) return;

            const tabFind = modal.querySelector('#sr-tab-find');
            const tabReplace = modal.querySelector('#sr-tab-replace');
            const rowReplace = modal.querySelector('#sr-replace-row');
            const btnReplace = modal.querySelector('#sr-btn-replace');
            const btnReplaceAll = modal.querySelector('#sr-btn-replace-all');
            const inputFind = modal.querySelector('#sr-find-input');
            const inputReplace = modal.querySelector('#sr-replace-input');
            const chkCase = modal.querySelector('#sr-match-case');
            const chkWhole = modal.querySelector('#sr-match-whole');
            const msgEl = modal.querySelector('#sr-msg');
            const btnNext = modal.querySelector('#sr-btn-next');
            const btnPrev = modal.querySelector('#sr-btn-prev');
            const btnClose = modal.querySelector('#sr-close-btn');

            this.updateModalsI18n();

            const switchTab = (t) => {
                if (t === 'find') {
                    tabFind.classList.add('active');
                    tabReplace.classList.remove('active');
                    rowReplace.style.display = 'none';
                    btnReplace.style.display = 'none';
                    btnReplaceAll.style.display = 'none';
                } else {
                    tabReplace.classList.add('active');
                    tabFind.classList.remove('active');
                    rowReplace.style.display = 'flex';
                    btnReplace.style.display = 'inline-flex';
                    btnReplaceAll.style.display = 'inline-flex';
                }
                msgEl.textContent = '';
                setTimeout(() => {
                    if (typeof inputFind.focus === 'function') inputFind.focus();
                    if (typeof inputFind.select === 'function') inputFind.select();
                }, 30);
            };

            const header = modal.querySelector('.odinsheet-modal-wizard-header');
            this.makeModalDraggable(modal, header);

            tabFind.onclick = () => switchTab('find');
            tabReplace.onclick = () => switchTab('replace');
            btnClose.onclick = () => { modal.style.display = 'none'; };

            modal.style.display = 'block';
            if (!modal._hasCustomPosition) {
                const stageW = this.stage ? this.stage.clientWidth : 600;
                const left = Math.max(30, Math.floor((stageW - 400) / 2));
                modal.style.left = `${left}px`;
                modal.style.top = '70px';
                modal.style.transform = 'none';
            }

            if (!inputFind.value.trim()) {
                const sheet = this.getActiveSheet();
                const curCell = sheet?.getCell(this.selection.activeR, this.selection.activeC);
                const curStr = curCell ? (curCell.m != null ? String(curCell.m) : (curCell.v != null ? String(curCell.v) : '')) : '';
                if (curStr && curStr.length <= 40 && !curStr.includes('\n')) {
                    inputFind.value = curStr;
                }
            }

            switchTab(tab);

            btnNext.onclick = () => {
                const q = inputFind.value;
                if (!q) {
                    msgEl.style.color = '#eab308';
                    msgEl.textContent = this.t('srEnterQuery');
                    return;
                }
                const res = this.findNext(q, chkCase.checked, chkWhole.checked, false);
                if (res && res.found) {
                    msgEl.style.color = 'var(--btn-bg)';
                    msgEl.textContent = this.t('srMatchFound', { index: res.index + 1, count: res.count });
                } else {
                    msgEl.style.color = '#ef4444';
                    msgEl.textContent = this.t('srNoMatch', { query: q });
                }
            };

            btnPrev.onclick = () => {
                const q = inputFind.value;
                if (!q) {
                    msgEl.style.color = '#eab308';
                    msgEl.textContent = this.t('srEnterQuery');
                    return;
                }
                const res = this.findNext(q, chkCase.checked, chkWhole.checked, true);
                if (res && res.found) {
                    msgEl.style.color = 'var(--btn-bg)';
                    msgEl.textContent = this.t('srMatchFound', { index: res.index + 1, count: res.count });
                } else {
                    msgEl.style.color = '#ef4444';
                    msgEl.textContent = this.t('srNoMatch', { query: q });
                }
            };

            btnReplace.onclick = () => {
                const q = inputFind.value;
                const rVal = inputReplace.value;
                if (!q) {
                    msgEl.style.color = '#eab308';
                    msgEl.textContent = this.t('srEnterQuery');
                    return;
                }
                const replaced = this.replaceCurrent(q, rVal, chkCase.checked, chkWhole.checked);
                if (replaced) {
                    msgEl.style.color = '#10b981';
                    msgEl.textContent = this.t('srReplacedNext');
                } else {
                    msgEl.style.color = '#ef4444';
                    msgEl.textContent = this.t('srNoReplaceable');
                }
            };

            btnReplaceAll.onclick = () => {
                const q = inputFind.value;
                const rVal = inputReplace.value;
                if (!q) {
                    msgEl.style.color = '#eab308';
                    msgEl.textContent = this.t('srEnterQuery');
                    return;
                }
                const count = this.replaceAll(q, rVal, chkCase.checked, chkWhole.checked);
                if (count > 0) {
                    msgEl.style.color = '#10b981';
                    msgEl.textContent = this.t('srReplaceAllDone', { count });
                } else {
                    msgEl.style.color = '#ef4444';
                    msgEl.textContent = this.t('srNoMatchReplace');
                }
            };

            inputFind.onkeydown = (e) => {
                if (e.key === 'Enter') {
                    e.preventDefault();
                    if (e.shiftKey) btnPrev.click();
                    else btnNext.click();
                } else if (e.key === 'Escape') {
                    modal.style.display = 'none';
                }
            };

            inputReplace.onkeydown = (e) => {
                if (e.key === 'Enter') {
                    e.preventDefault();
                    btnReplace.click();
                } else if (e.key === 'Escape') {
                    modal.style.display = 'none';
                }
            };
        }

        findNext(text, matchCase, matchWhole, reverse = false) {
            const sheet = this.getActiveSheet();
            if (!sheet || !text) return { found: false, count: 0, index: -1 };

            const matches = [];
            for (let r = 0; r < sheet.rowCount; r++) {
                for (let c = 0; c < sheet.colCount; c++) {
                    const cl = sheet.getCell(r, c);
                    if (!cl) continue;
                    const valStr = cl.m != null ? String(cl.m) : (cl.v != null ? String(cl.v) : '');
                    const fStr = cl.f ? String(cl.f) : '';
                    if (!valStr && !fStr) continue;

                    let isMatch = false;
                    if (matchWhole) {
                        if (matchCase) {
                            isMatch = (valStr === text) || (fStr === text);
                        } else {
                            const lt = text.toLowerCase();
                            isMatch = (valStr.toLowerCase() === lt) || (fStr.toLowerCase() === lt);
                        }
                    } else {
                        if (matchCase) {
                            isMatch = valStr.includes(text) || fStr.includes(text);
                        } else {
                            const lt = text.toLowerCase();
                            isMatch = valStr.toLowerCase().includes(lt) || fStr.toLowerCase().includes(lt);
                        }
                    }
                    if (isMatch) matches.push({ r, c });
                }
            }

            if (matches.length === 0) return { found: false, count: 0, index: -1 };

            const curR = this.selection.activeR;
            const curC = this.selection.activeC;
            let nextMatch = null;
            let matchIdx = -1;

            if (!reverse) {
                const afterIdx = matches.findIndex(m => m.r > curR || (m.r === curR && m.c > curC));
                if (afterIdx >= 0) {
                    nextMatch = matches[afterIdx];
                    matchIdx = afterIdx;
                } else {
                    nextMatch = matches[0];
                    matchIdx = 0;
                }
            } else {
                const revMatches = matches.slice().reverse();
                const beforeRevIdx = revMatches.findIndex(m => m.r < curR || (m.r === curR && m.c < curC));
                if (beforeRevIdx >= 0) {
                    nextMatch = revMatches[beforeRevIdx];
                    matchIdx = matches.length - 1 - beforeRevIdx;
                } else {
                    nextMatch = matches[matches.length - 1];
                    matchIdx = matches.length - 1;
                }
            }

            this.jumpToAddress(formatA1(nextMatch.r, nextMatch.c));
            return { found: true, count: matches.length, index: matchIdx, r: nextMatch.r, c: nextMatch.c };
        }

        replaceCurrent(text, replaceText, matchCase, matchWhole) {
            const sheet = this.getActiveSheet();
            if (!sheet || !text) return false;
            let r = this.selection.activeR;
            let c = this.selection.activeC;
            let cl = sheet.getCell(r, c);

            const checkMatch = (cell) => {
                if (!cell) return null;
                const fStr = cell.f ? String(cell.f) : '';
                const valStr = cell.m != null ? String(cell.m) : (cell.v != null ? String(cell.v) : '');

                if (fStr) {
                    const isM = matchWhole ?
                        (matchCase ? fStr === text : fStr.toLowerCase() === text.toLowerCase()) :
                        (matchCase ? fStr.includes(text) : fStr.toLowerCase().includes(text.toLowerCase()));
                    return isM ? { type: 'formula', str: fStr } : null;
                }
                if (valStr) {
                    const isM = matchWhole ?
                        (matchCase ? valStr === text : valStr.toLowerCase() === text.toLowerCase()) :
                        (matchCase ? valStr.includes(text) : valStr.toLowerCase().includes(text.toLowerCase()));
                    if (isM) return { type: 'value', str: valStr };
                }
                return null;
            };

            let matchInfo = checkMatch(cl);
            if (!matchInfo) {
                const res = this.findNext(text, matchCase, matchWhole, false);
                if (!res || !res.found) return false;
                r = this.selection.activeR;
                c = this.selection.activeC;
                cl = sheet.getCell(r, c);
                matchInfo = checkMatch(cl);
            }
            if (!matchInfo) return false;

            this.takeSnapshot();
            const doReplace = (sourceStr) => {
                if (matchWhole) return replaceText;
                const escaped = text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const regex = new RegExp(escaped, matchCase ? 'g' : 'gi');
                return sourceStr.replace(regex, () => replaceText);
            };

            const newVal = doReplace(matchInfo.str);
            sheet.setCell(r, c, newVal);
            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();

            this.findNext(text, matchCase, matchWhole, false);
            return true;
        }

        replaceAll(text, replaceText, matchCaseOrOpts = false, matchWhole = false) {
            let matchCase = Boolean(matchCaseOrOpts);
            let whole = Boolean(matchWhole);
            let sheet = this.getActiveSheet();
            let rng = null;
            if (typeof matchCaseOrOpts === 'object' && matchCaseOrOpts !== null) {
                matchCase = Boolean(matchCaseOrOpts.matchCase);
                whole = Boolean(matchCaseOrOpts.matchWhole ?? matchCaseOrOpts.wholeCell);
                const hasExplicitRange = Boolean(
                    matchCaseOrOpts.range !== undefined && matchCaseOrOpts.range !== null && matchCaseOrOpts.range !== '' ||
                    (matchCaseOrOpts.row !== undefined && matchCaseOrOpts.column !== undefined)
                );
                const ctx = this._resolveRangeContext(matchCaseOrOpts);
                sheet = ctx.sheet;
                if (hasExplicitRange) rng = ctx.rng;
            }
            if (!sheet || !text) return 0;

            let rStart = 0, rEnd = sheet.rowCount - 1;
            let cStart = 0, cEnd = sheet.colCount - 1;
            if (rng) {
                rStart = Math.max(0, Math.min(sheet.rowCount - 1, rng.row[0]));
                rEnd = Math.max(0, Math.min(sheet.rowCount - 1, rng.row[1]));
                cStart = Math.max(0, Math.min(sheet.colCount - 1, rng.column[0]));
                cEnd = Math.max(0, Math.min(sheet.colCount - 1, rng.column[1]));
            }

            let snapshotTaken = false;
            let count = 0;
            const doReplace = (sourceStr) => {
                if (whole) return replaceText;
                const escaped = text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const regex = new RegExp(escaped, matchCase ? 'g' : 'gi');
                return sourceStr.replace(regex, () => replaceText);
            };

            for (let r = rStart; r <= rEnd; r++) {
                for (let c = cStart; c <= cEnd; c++) {
                    const cl = sheet.getCell(r, c);
                    if (!cl) continue;
                    const fStr = cl.f ? String(cl.f) : '';
                    const valStr = cl.m != null ? String(cl.m) : (cl.v != null ? String(cl.v) : '');

                    if (fStr) {
                        const isM = whole ?
                            (matchCase ? fStr === text : fStr.toLowerCase() === text.toLowerCase()) :
                            (matchCase ? fStr.includes(text) : fStr.toLowerCase().includes(text.toLowerCase()));
                        if (isM) {
                            if (!snapshotTaken) {
                                this.takeSnapshot();
                                snapshotTaken = true;
                            }
                            const newF = doReplace(fStr);
                            sheet.setCell(r, c, newF);
                            count++;
                        }
                        continue;
                    }
                    if (valStr) {
                        const isM = whole ?
                            (matchCase ? valStr === text : valStr.toLowerCase() === text.toLowerCase()) :
                            (matchCase ? valStr.includes(text) : valStr.toLowerCase().includes(text.toLowerCase()));
                        if (isM) {
                            if (!snapshotTaken) {
                                this.takeSnapshot();
                                snapshotTaken = true;
                            }
                            const newV = doReplace(valStr);
                            sheet.setCell(r, c, newV);
                            count++;
                        }
                    }
                }
            }
            if (count > 0) {
                this.recomputeAllFormulas();
                this.render();
                this._onSelectionChange();
                if (this.hook?.updated) this.hook.updated();
            }
            return count;
        }

        transposeSelection() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);
            const rows = maxR - minR + 1;
            const cols = maxC - minC + 1;

            sheet.expandTo(minR + cols, minC + rows);

            const matrix = [];
            for (let r = 0; r < rows; r++) {
                matrix[r] = [];
                for (let c = 0; c < cols; c++) {
                    const cl = sheet.getCell(minR + r, minC + c);
                    matrix[r][c] = cl ? deepClone(cl) : null;
                    if (sheet.data[minR + r]) sheet.data[minR + r][minC + c] = null;
                }
            }

            for (let c = 0; c < cols; c++) {
                for (let r = 0; r < rows; r++) {
                    sheet.data[minR + c] = sheet.data[minR + c] || [];
                    sheet.data[minR + c][minC + r] = matrix[r][c];
                }
            }

            this.selection.r0 = minR;
            this.selection.c0 = minC;
            this.selection.r1 = minR + cols - 1;
            this.selection.c1 = minC + rows - 1;
            this.selections = [this.selection];

            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }

        flipSelectionH() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            for (let r = minR; r <= maxR; r++) {
                let left = minC, right = maxC;
                while (left < right) {
                    const temp = sheet.getCell(r, left);
                    sheet.data[r][left] = sheet.getCell(r, right);
                    sheet.data[r][right] = temp;
                    left++; right--;
                }
            }
            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
        }

        flipSelectionV() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            let top = minR, bottom = maxR;
            while (top < bottom) {
                for (let c = minC; c <= maxC; c++) {
                    const temp = sheet.getCell(top, c);
                    sheet.data[top][c] = sheet.getCell(bottom, c);
                    sheet.data[bottom][c] = temp;
                }
                top++; bottom--;
            }
            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
        }

        shiftCellsLeft() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);
            const count = maxC - minC + 1;

            for (let r = minR; r <= maxR; r++) {
                for (let c = minC; c < sheet.colCount - count; c++) {
                    sheet.data[r][c] = sheet.getCell(r, c + count);
                }
                for (let c = sheet.colCount - count; c < sheet.colCount; c++) {
                    sheet.data[r][c] = null;
                }
            }
            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
        }

        shiftCellsUp() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);
            const count = maxR - minR + 1;

            for (let r = minR; r < sheet.rowCount - count; r++) {
                for (let c = minC; c <= maxC; c++) {
                    sheet.data[r][c] = sheet.getCell(r + count, c);
                }
            }
            for (let r = sheet.rowCount - count; r < sheet.rowCount; r++) {
                for (let c = minC; c <= maxC; c++) {
                    sheet.data[r][c] = null;
                }
            }
            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
        }

        getSelectionAsText(sep = '\t') {
            const sheet = this.getActiveSheet();
            if (!sheet) return '';
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);
            const lines = [];
            for (let r = minR; r <= maxR; r++) {
                const row = [];
                for (let c = minC; c <= maxC; c++) {
                    const cl = sheet.getCell(r, c);
                    row.push(cl?.m ?? cl?.v ?? '');
                }
                lines.push(row.join(sep));
            }
            return lines.join('\n');
        }

        getSelectionAsHtml() {
            const sheet = this.getActiveSheet();
            if (!sheet) return '';
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);
            const esc = (s) => core.escapeHtml
                ? core.escapeHtml(s)
                : String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
            let html = '<table border="1" style="border-collapse:collapse;">';
            for (let r = minR; r <= maxR; r++) {
                html += '<tr>';
                for (let c = minC; c <= maxC; c++) {
                    const cl = sheet.getCell(r, c);
                    html += `<td>${esc(cl?.m ?? cl?.v ?? '')}</td>`;
                }
                html += '</tr>';
            }
            html += '</table>';
            return html;
        }

        getSelectionAsJson() {
            const sheet = this.getActiveSheet();
            if (!sheet) return '[]';
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);
            const res = [];
            for (let r = minR; r <= maxR; r++) {
                const row = [];
                for (let c = minC; c <= maxC; c++) {
                    const cl = sheet.getCell(r, c);
                    row.push(cl?.v ?? null);
                }
                res.push(row);
            }
            return JSON.stringify(res, null, 2);
        }

        copySelection() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            const matrix = [];
            const textRows = [];
            for (let r = minR; r <= maxR; r++) {
                const rowCells = [];
                const rowTexts = [];
                for (let c = minC; c <= maxC; c++) {
                    const cl = sheet.getCell(r, c);
                    rowCells.push(cl ? deepClone(cl) : null);
                    rowTexts.push(cl ? (cl.m !== undefined ? cl.m : (cl.v ?? '')) : '');
                }
                matrix.push(rowCells);
                textRows.push(rowTexts.join('\t'));
            }

            this.clipboardData = { type: 'copy', matrix, minR, maxR, minC, maxC };
            this.copiedRange = { r0: minR, r1: maxR, c0: minC, c1: maxC, isCut: false };
            this.render();
            const text = textRows.join('\n');
            if (navigator.clipboard?.writeText) {
                navigator.clipboard.writeText(text).catch(() => {});
            }
        }

        cutSelection() {
            this.copySelection();
            if (this.clipboardData) {
                this.clipboardData.type = 'cut';
            }
            if (this.copiedRange) {
                this.copiedRange.isCut = true;
                this.render();
            }
        }

        async pasteClipboard() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const sel = this.selection;
            const targetR = Math.min(sel.r0, sel.r1);
            const targetC = Math.min(sel.c0, sel.c1);

            this.takeSnapshot();

            if (this.clipboardData?.matrix) {
                const { matrix, type, minR, maxR, minC, maxC } = this.clipboardData;
                const deltaR = targetR - minR;
                const deltaC = targetC - minC;

                if (type === 'cut') {
                    for (let r = minR; r <= maxR; r++) {
                        for (let c = minC; c <= maxC; c++) {
                            sheet.setCell(r, c, null);
                        }
                    }
                    this.clipboardData = null;
                }

                for (let ri = 0; ri < matrix.length; ri++) {
                    for (let ci = 0; ci < matrix[ri].length; ci++) {
                        const cellVal = matrix[ri][ci];
                        if (cellVal) {
                            const newCell = deepClone(cellVal);
                            if (type === 'copy' && newCell.f) {
                                newCell.f = this._shiftFormula(newCell.f, deltaR, deltaC);
                                newCell.v = null;
                                newCell.m = '';
                            }
                            sheet.ensureCell(targetR + ri, targetC + ci);
                            sheet.data[targetR + ri][targetC + ci] = newCell;
                        } else {
                            sheet.setCell(targetR + ri, targetC + ci, null);
                        }
                    }
                }
                this.copiedRange = null;
                sheet.recomputeFormulas();
                this.render();
                this._onSelectionChange();
                if (this.hook?.updated) this.hook.updated();
                return;
            }

            if (navigator.clipboard?.readText) {
                try {
                    const text = await navigator.clipboard.readText();
                    if (text) {
                        this.copiedRange = null;
                        const lines = text.split(/\r?\n/).filter(l => l.length > 0);
                        for (let ri = 0; ri < lines.length; ri++) {
                            const cols = lines[ri].split('\t');
                            for (let ci = 0; ci < cols.length; ci++) {
                                sheet.setCell(targetR + ri, targetC + ci, cols[ci]);
                            }
                        }
                        sheet.recomputeFormulas();
                        this.render();
                        this._onSelectionChange();
                        if (this.hook?.updated) this.hook.updated();
                    }
                } catch (_) {}
            }
        }

        // 物理插入/删除行列后，统一平移公式引用、边框、条件格式、筛选与冻结视口元数据
        _shiftSheetStructureMeta(sheet, axis, atIdx, delta) {
            if (!sheet || !delta) return;
            const isRow = axis === 'row';
            const delCount = delta < 0 ? -delta : 0;

            const shiftPoint = (idx) => {
                if (delta > 0) return idx >= atIdx ? idx + delta : idx;
                if (idx >= atIdx + delCount) return idx + delta;
                if (idx >= atIdx) return -1;
                return idx;
            };

            const shiftSpan = (s, e) => {
                const lo = Math.min(s, e), hi = Math.max(s, e);
                if (delta > 0) {
                    return [lo >= atIdx ? lo + delta : lo, hi >= atIdx ? hi + delta : hi];
                }
                const rmEnd = atIdx + delCount - 1;
                if (hi < atIdx) return [lo, hi];
                if (lo > rmEnd) return [lo + delta, hi + delta];
                const newLo = lo < atIdx ? lo : atIdx;
                const newHi = hi > rmEnd ? hi + delta : atIdx - 1;
                return newHi >= newLo ? [newLo, newHi] : null;
            };

            const shiftRangeArr = (arr) => {
                if (!Array.isArray(arr)) return [];
                const out = [];
                for (const rng of arr) {
                    if (!rng || !rng.row || !rng.column) continue;
                    const cloned = deepClone(rng);
                    const next = shiftSpan(isRow ? cloned.row[0] : cloned.column[0], isRow ? cloned.row[1] : cloned.column[1]);
                    if (!next) continue;
                    if (isRow) cloned.row = next;
                    else cloned.column = next;
                    out.push(cloned);
                }
                return out;
            };

            const matchesTargetSheet = (q1, q2, bare, sameSheet) => {
                const refName = (q1 || q2 || bare || '').trim();
                return refName ? refName === sheet.name : sameSheet;
            };

            const shiftFormulaRefs = (formula, sameSheet = true) => {
                if (!formula || typeof formula !== 'string' || !formula.startsWith('=')) return formula;
                const stashed = stashFormulaLiterals(formula, '__FSHIFT_LIT_', false);
                const lits = stashed.literals;
                let f = stashed.text;

                const rangeTokens = [];
                f = f.replace(/(?<![A-Za-z0-9_])((?:(?:'([^']+)'|"([^"]+)"|([A-Za-z0-9_$\u4e00-\u9fa5]+))!))?(\$?)([A-Za-z]{1,3})(\$?)(\d+)\s*:\s*(\$?)([A-Za-z]{1,3})(\$?)(\d+)/g,
                    (m, pfx, q1, q2, bare, cL1, col1, rL1, row1, cL2, col2, rL2, row2) => {
                        if (!matchesTargetSheet(q1, q2, bare, sameSheet)) {
                            rangeTokens.push(m);
                            return `__FSHIFT_RNG_${rangeTokens.length - 1}__`;
                        }
                        let r0 = parseInt(row1, 10) - 1, r1 = parseInt(row2, 10) - 1;
                        let c0 = colLetterToIdx(col1), c1 = colLetterToIdx(col2);
                        if (isRow) {
                            const next = shiftSpan(r0, r1);
                            if (!next) { rangeTokens.push('#REF!'); return `__FSHIFT_RNG_${rangeTokens.length - 1}__`; }
                            [r0, r1] = next;
                        } else {
                            const next = shiftSpan(c0, c1);
                            if (!next) { rangeTokens.push('#REF!'); return `__FSHIFT_RNG_${rangeTokens.length - 1}__`; }
                            [c0, c1] = next;
                        }
                        const out = `${pfx || ''}${cL1}${colIdxToLetter(c0)}${rL1}${r0 + 1}:${cL2}${colIdxToLetter(c1)}${rL2}${r1 + 1}`;
                        rangeTokens.push(out);
                        return `__FSHIFT_RNG_${rangeTokens.length - 1}__`;
                    }
                );

                if (!isRow) {
                    f = f.replace(/(?<![A-Za-z0-9_])((?:(?:'([^']+)'|"([^"]+)"|([A-Za-z0-9_$\u4e00-\u9fa5]+))!))?(\$?)([A-Za-z]{1,3})\s*:\s*(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_$\d(])/g,
                        (m, pfx, q1, q2, bare, cL1, col1, cL2, col2) => {
                            if (m.startsWith('__FSHIFT_')) return m;
                            if (!matchesTargetSheet(q1, q2, bare, sameSheet)) {
                                rangeTokens.push(m);
                                return `__FSHIFT_RNG_${rangeTokens.length - 1}__`;
                            }
                            let c0 = colLetterToIdx(col1), c1 = colLetterToIdx(col2);
                            const next = shiftSpan(c0, c1);
                            if (!next) {
                                rangeTokens.push('#REF!');
                                return `__FSHIFT_RNG_${rangeTokens.length - 1}__`;
                            }
                            [c0, c1] = next;
                            const out = `${pfx || ''}${cL1}${colIdxToLetter(c0)}:${cL2}${colIdxToLetter(c1)}`;
                            rangeTokens.push(out);
                            return `__FSHIFT_RNG_${rangeTokens.length - 1}__`;
                        }
                    );
                }

                f = f.replace(/(?<![A-Za-z0-9_])((?:(?:'([^']+)'|"([^"]+)"|([A-Za-z0-9_$\u4e00-\u9fa5]+))!))?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?!\s*\()/g,
                    (m, pfx, q1, q2, bare, cL, col, rL, row) => {
                        if (m.startsWith('__FSHIFT_')) return m;
                        if (!matchesTargetSheet(q1, q2, bare, sameSheet)) return m;
                        let r = parseInt(row, 10) - 1;
                        let c = colLetterToIdx(col);
                        if (isRow) {
                            r = shiftPoint(r);
                            if (r < 0) return '#REF!';
                        } else {
                            c = shiftPoint(c);
                            if (c < 0) return '#REF!';
                        }
                        return `${pfx || ''}${cL}${colIdxToLetter(c)}${rL}${r + 1}`;
                    }
                );

                f = f.replace(/__FSHIFT_RNG_(\d+)__/g, (_, i) => rangeTokens[Number(i)]);
                return f.replace(/__FSHIFT_LIT_(\d+)__/g, (_, i) => lits[Number(i)]);
            };

            const shiftSheetFormulas = (targetSheet, sameSheet) => {
                let changed = false;
                for (let r = 0; r < targetSheet.data.length; r++) {
                    const row = targetSheet.data[r];
                    if (!Array.isArray(row)) continue;
                    for (let c = 0; c < row.length; c++) {
                        const cell = row[c];
                        if (cell && typeof cell.f === 'string' && cell.f.startsWith('=')) {
                            const nextF = shiftFormulaRefs(cell.f, sameSheet);
                            if (nextF !== cell.f) {
                                cell.f = nextF;
                                changed = true;
                            }
                        }
                    }
                }
                return changed;
            };

            shiftSheetFormulas(sheet, true);
            for (const otherSheet of this.sheets.values()) {
                if (otherSheet !== sheet && shiftSheetFormulas(otherSheet, false)) {
                    otherSheet.recomputeFormulas();
                }
            }

            if (Array.isArray(sheet.chart) && sheet.chart.length > 0) {
                sheet.chart = sheet.chart.map(entry => {
                    if (!entry || !entry.sourceRange?.row || !entry.sourceRange?.column) return entry;
                    const sr = deepClone(entry.sourceRange);
                    const nextSpan = shiftSpan(isRow ? sr.row[0] : sr.column[0], isRow ? sr.row[1] : sr.column[1]);
                    if (!nextSpan) return null;
                    if (isRow) sr.row = nextSpan;
                    else {
                        sr.column = nextSpan;
                        if (Array.isArray(sr.selectedColumns)) {
                            const nextSel = sr.selectedColumns.map(shiftPoint).filter(c => c >= 0);
                            if (nextSel.length > 0) sr.selectedColumns = nextSel;
                            else delete sr.selectedColumns;
                        }
                        if (typeof entry.labelColumn === 'string' && /^[A-Za-z]{1,3}$/.test(entry.labelColumn.trim())) {
                            const nc = shiftPoint(colLetterToIdx(entry.labelColumn.trim()));
                            if (nc >= 0) entry.labelColumn = colIdxToLetter(nc);
                        }
                        if (Array.isArray(entry.valueColumns)) {
                            entry.valueColumns = entry.valueColumns.map(v => {
                                if (typeof v === 'string' && /^[A-Za-z]{1,3}$/.test(v.trim())) {
                                    const nc = shiftPoint(colLetterToIdx(v.trim()));
                                    return nc >= 0 ? colIdxToLetter(nc) : null;
                                }
                                return v;
                            }).filter(v => v !== null);
                        }
                    }
                    entry.sourceRange = sr;
                    if (entry.chartOptions) {
                        entry.chartOptions = {
                            ...entry.chartOptions,
                            sourceRange: deepClone(sr),
                            labelColumn: entry.labelColumn,
                            valueColumns: Array.isArray(entry.valueColumns) ? [...entry.valueColumns] : entry.valueColumns
                        };
                    }
                    return entry;
                }).filter(Boolean);

                if (sheet.id === this.activeSheetId) {
                    try { global.OSA?.charts?.ChartService?.syncWithWorkbook?.(this); } catch (_) {}
                }
            }

            if (sheet.id === this.activeSheetId) {
                this._clearPostilDOM();
            }

            if (Array.isArray(sheet.config?.borderInfo)) {
                sheet.config.borderInfo = sheet.config.borderInfo.map(b => {
                    if (!b || !Array.isArray(b.range)) return null;
                    const nextRange = shiftRangeArr(b.range);
                    return nextRange.length > 0 ? { ...b, range: nextRange } : null;
                }).filter(Boolean);
            }

            if (Array.isArray(sheet.conditionFormat)) {
                sheet.conditionFormat = sheet.conditionFormat.map(rule => {
                    if (!rule || !rule.cellrange) return null;
                    const rawList = Array.isArray(rule.cellrange) ? rule.cellrange : [rule.cellrange];
                    const nextRanges = shiftRangeArr(rawList);
                    return nextRanges.length > 0 ? { ...rule, cellrange: nextRanges } : null;
                }).filter(Boolean);
            }

            if (sheet.filter_select && sheet.filter_select.row && sheet.filter_select.column) {
                const arr = shiftRangeArr([sheet.filter_select]);
                sheet.filter_select = arr.length > 0 ? arr[0] : null;
            }

            if (isRow) {
                if (sheet.hiddenRows && sheet.hiddenRows.size > 0) {
                    const nextHidden = new Set();
                    for (const hr of sheet.hiddenRows) {
                        const nr = shiftPoint(hr);
                        if (nr >= 0) nextHidden.add(nr);
                    }
                    sheet.hiddenRows = nextHidden;
                }
                if (sheet.filterScope && typeof sheet.filterScope.startR === 'number' && typeof sheet.filterScope.endR === 'number') {
                    const nextSpan = shiftSpan(sheet.filterScope.startR, sheet.filterScope.endR);
                    if (nextSpan) {
                        sheet.filterScope = { ...sheet.filterScope, startR: nextSpan[0], endR: nextSpan[1] };
                    } else {
                        sheet.filterScope = null;
                    }
                }
            } else if (Array.isArray(sheet.filterRules) && sheet.filterRules.length > 0) {
                sheet.filterRules = sheet.filterRules.map(rule => {
                    const nc = shiftPoint(rule.col);
                    return nc >= 0 ? { ...rule, col: nc } : null;
                }).filter(Boolean);
            }

            if (sheet.frozen?.range) {
                if (isRow && typeof sheet.frozen.range.row_focus === 'number') {
                    const nf = shiftPoint(sheet.frozen.range.row_focus);
                    sheet.frozen.range.row_focus = Math.max(0, nf >= 0 ? nf : atIdx - 1);
                } else if (!isRow && typeof sheet.frozen.range.column_focus === 'number') {
                    const nf = shiftPoint(sheet.frozen.range.column_focus);
                    sheet.frozen.range.column_focus = Math.max(0, nf >= 0 ? nf : atIdx - 1);
                }
            }
        }

        insertRow(r, count = 1, setting = {}) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting) || this.getActiveSheet();
            if (!sheet) return;
            const targetR = Number(r);
            if (Number.isNaN(targetR)) return;
            this.takeSnapshot();

            const actualR = Math.max(0, Math.min(targetR, sheet.rowCount));
            for (let i = 0; i < count; i++) {
                sheet.data.splice(actualR, 0, new Array(sheet.colCount).fill(null));
            }
            sheet.rowCount += count;

            if (sheet.config.merge) {
                const newMerge = {};
                Object.values(sheet.config.merge).forEach(m => {
                    if (m.r >= actualR) {
                        newMerge[`${m.r + count}_${m.c}`] = { ...m, r: m.r + count };
                    } else if (m.r < actualR && m.r + m.rs > actualR) {
                        newMerge[`${m.r}_${m.c}`] = { ...m, rs: m.rs + count };
                    } else {
                        newMerge[`${m.r}_${m.c}`] = { ...m };
                    }
                });
                sheet.config.merge = newMerge;
            }

            if (sheet.config.rowlen) {
                const newRowLen = {};
                Object.keys(sheet.config.rowlen).forEach(k => {
                    const idx = Number(k);
                    if (idx >= actualR) newRowLen[idx + count] = sheet.config.rowlen[k];
                    else newRowLen[idx] = sheet.config.rowlen[k];
                });
                sheet.config.rowlen = newRowLen;
            }

            this._shiftSheetStructureMeta(sheet, 'row', actualR, count);
            sheet.recomputeFormulas();
            this.updateFilterOptions();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        insertCol(c, count = 1, setting = {}) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting) || this.getActiveSheet();
            if (!sheet) return;
            const targetCol = (typeof c === 'string' && /^[A-Za-z]{1,3}$/.test(c.trim())) ? colLetterToIdx(c.trim()) : Number(c);
            if (Number.isNaN(targetCol)) return;
            this.takeSnapshot();

            const actualC = Math.max(0, Math.min(targetCol, sheet.colCount));
            for (let r = 0; r < sheet.rowCount; r++) {
                if (!sheet.data[r]) sheet.data[r] = [];
                sheet.data[r].splice(actualC, 0, ...new Array(count).fill(null));
            }
            sheet.colCount += count;

            if (sheet.config.merge) {
                const newMerge = {};
                Object.values(sheet.config.merge).forEach(m => {
                    if (m.c >= actualC) {
                        newMerge[`${m.r}_${m.c + count}`] = { ...m, c: m.c + count };
                    } else if (m.c < actualC && m.c + m.cs > actualC) {
                        newMerge[`${m.r}_${m.c}`] = { ...m, cs: m.cs + count };
                    } else {
                        newMerge[`${m.r}_${m.c}`] = { ...m };
                    }
                });
                sheet.config.merge = newMerge;
            }

            if (sheet.config.columnlen) {
                const newColLen = {};
                Object.keys(sheet.config.columnlen).forEach(k => {
                    const idx = Number(k);
                    if (idx >= actualC) newColLen[idx + count] = sheet.config.columnlen[k];
                    else newColLen[idx] = sheet.config.columnlen[k];
                });
                sheet.config.columnlen = newColLen;
            }

            this._shiftSheetStructureMeta(sheet, 'col', actualC, count);
            sheet.recomputeFormulas();
            this.updateFilterOptions();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        deleteRow(r, count = 1, setting = {}) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting) || this.getActiveSheet();
            if (!sheet || sheet.rowCount <= count) return;
            const targetRow = Number(r);
            if (Number.isNaN(targetRow)) return;
            this.takeSnapshot();

            const actualR = Math.max(0, Math.min(targetRow, sheet.rowCount - 1));
            const actualCount = Math.min(count, sheet.rowCount - actualR);

            sheet.data.splice(actualR, actualCount);
            sheet.rowCount = Math.max(1, sheet.rowCount - actualCount);

            if (sheet.config.merge) {
                const newMerge = {};
                Object.values(sheet.config.merge).forEach(m => {
                    if (m.r >= actualR + actualCount) {
                        newMerge[`${m.r - actualCount}_${m.c}`] = { ...m, r: m.r - actualCount };
                    } else if (m.r < actualR && m.r + m.rs > actualR) {
                        const overlap = Math.min(m.r + m.rs, actualR + actualCount) - actualR;
                        const newRs = m.rs - overlap;
                        if (newRs > 1) {
                            newMerge[`${m.r}_${m.c}`] = { ...m, rs: newRs };
                        }
                    } else if (!(m.r >= actualR && m.r + m.rs <= actualR + actualCount)) {
                        newMerge[`${m.r}_${m.c}`] = { ...m };
                    }
                });
                sheet.config.merge = newMerge;
            }

            if (sheet.config.rowlen) {
                const newRowLen = {};
                Object.keys(sheet.config.rowlen).forEach(k => {
                    const idx = Number(k);
                    if (idx < actualR) newRowLen[idx] = sheet.config.rowlen[k];
                    else if (idx >= actualR + actualCount) newRowLen[idx - actualCount] = sheet.config.rowlen[k];
                });
                sheet.config.rowlen = newRowLen;
            }

            this._shiftSheetStructureMeta(sheet, 'row', actualR, -actualCount);
            sheet.recomputeFormulas();
            this.updateFilterOptions();
            this.selection.r0 = Math.min(this.selection.r0, sheet.rowCount - 1);
            this.selection.r1 = Math.min(this.selection.r1, sheet.rowCount - 1);
            this.selection.activeR = Math.min(this.selection.activeR, sheet.rowCount - 1);
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        deleteCol(c, count = 1, setting = {}) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting) || this.getActiveSheet();
            if (!sheet || sheet.colCount <= count) return;
            const targetCol = (typeof c === 'string' && /^[A-Za-z]{1,3}$/.test(c.trim())) ? colLetterToIdx(c.trim()) : Number(c);
            if (Number.isNaN(targetCol)) return;
            this.takeSnapshot();

            const actualC = Math.max(0, Math.min(targetCol, sheet.colCount - 1));
            const actualCount = Math.min(count, sheet.colCount - actualC);

            for (let r = 0; r < sheet.rowCount; r++) {
                if (sheet.data[r]) sheet.data[r].splice(actualC, actualCount);
            }
            sheet.colCount = Math.max(1, sheet.colCount - actualCount);

            if (sheet.config.merge) {
                const newMerge = {};
                Object.values(sheet.config.merge).forEach(m => {
                    if (m.c >= actualC + actualCount) {
                        newMerge[`${m.r}_${m.c - actualCount}`] = { ...m, c: m.c - actualCount };
                    } else if (m.c < actualC && m.c + m.cs > actualC) {
                        const overlap = Math.min(m.c + m.cs, actualC + actualCount) - actualC;
                        const newCs = m.cs - overlap;
                        if (newCs > 1) {
                            newMerge[`${m.r}_${m.c}`] = { ...m, cs: newCs };
                        }
                    } else if (!(m.c >= actualC && m.c + m.cs <= actualC + actualCount)) {
                        newMerge[`${m.r}_${m.c}`] = { ...m };
                    }
                });
                sheet.config.merge = newMerge;
            }

            if (sheet.config.columnlen) {
                const newColLen = {};
                Object.keys(sheet.config.columnlen).forEach(k => {
                    const idx = Number(k);
                    if (idx < actualC) newColLen[idx] = sheet.config.columnlen[k];
                    else if (idx >= actualC + actualCount) newColLen[idx - actualCount] = sheet.config.columnlen[k];
                });
                sheet.config.columnlen = newColLen;
            }

            this._shiftSheetStructureMeta(sheet, 'col', actualC, -actualCount);
            sheet.recomputeFormulas();
            this.updateFilterOptions();
            this.selection.c0 = Math.min(this.selection.c0, sheet.colCount - 1);
            this.selection.c1 = Math.min(this.selection.c1, sheet.colCount - 1);
            this.selection.activeC = Math.min(this.selection.activeC, sheet.colCount - 1);
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        sortRange(colOrIsAsc = true, orderOrCol = null, settingOrHasHeader = {}, maybeRange = null, maybeSheet = null) {
            let isAsc = true;
            let sortCol = null;
            let hasHeader = true;
            let targetRange = null;
            let sheetRef = null;

            if (typeof colOrIsAsc === 'boolean') {
                isAsc = colOrIsAsc;
                sortCol = (typeof orderOrCol === 'number') ? orderOrCol : null;
                if (typeof settingOrHasHeader === 'boolean') hasHeader = settingOrHasHeader;
                else if (typeof settingOrHasHeader === 'string') {
                    targetRange = settingOrHasHeader;
                } else if (typeof settingOrHasHeader === 'object' && settingOrHasHeader !== null) {
                    if (settingOrHasHeader.row && settingOrHasHeader.column) {
                        targetRange = settingOrHasHeader;
                    } else {
                        if (settingOrHasHeader.hasHeader !== undefined) hasHeader = Boolean(settingOrHasHeader.hasHeader);
                        if (settingOrHasHeader.range) targetRange = settingOrHasHeader.range;
                        if (settingOrHasHeader.sheet) sheetRef = settingOrHasHeader.sheet;
                    }
                }
            } else if (typeof colOrIsAsc === 'number') {
                sortCol = colOrIsAsc;
                if (typeof orderOrCol === 'string') {
                    isAsc = orderOrCol.toLowerCase() !== 'desc';
                } else if (typeof orderOrCol === 'boolean') {
                    isAsc = orderOrCol;
                }
                if (typeof settingOrHasHeader === 'boolean') hasHeader = settingOrHasHeader;
                else if (typeof settingOrHasHeader === 'string') {
                    targetRange = settingOrHasHeader;
                } else if (typeof settingOrHasHeader === 'object' && settingOrHasHeader !== null) {
                    if (settingOrHasHeader.row && settingOrHasHeader.column) {
                        targetRange = settingOrHasHeader;
                    } else {
                        if (settingOrHasHeader.hasHeader !== undefined) hasHeader = Boolean(settingOrHasHeader.hasHeader);
                        if (settingOrHasHeader.range) targetRange = settingOrHasHeader.range;
                        if (settingOrHasHeader.sheet) sheetRef = settingOrHasHeader.sheet;
                    }
                }
            } else if (typeof colOrIsAsc === 'string') {
                const s = colOrIsAsc.trim();
                const targetSheetModel = this.resolveSheet(maybeSheet || settingOrHasHeader?.sheet);
                const headerR = (targetSheetModel && typeof core.detectHeaderRowIndex === 'function')
                    ? core.detectHeaderRowIndex(targetSheetModel) : 0;
                let hIdx = -1;
                if (targetSheetModel && Array.isArray(targetSheetModel.data[headerR])) {
                    hIdx = targetSheetModel.data[headerR].findIndex(cell => cell && (String(cell.m || cell.v || '').trim().toLowerCase() === s.toLowerCase()));
                }
                if (hIdx >= 0) {
                    sortCol = hIdx;
                } else if (/^[A-Za-z]{1,3}$/.test(s)) {
                    sortCol = colLetterToIdx(s);
                } else if (s !== '' && !isNaN(Number(s))) {
                    sortCol = Number(s);
                }
                if (typeof orderOrCol === 'string') {
                    isAsc = orderOrCol.toLowerCase() !== 'desc';
                } else if (typeof orderOrCol === 'boolean') {
                    isAsc = orderOrCol;
                }
                if (typeof settingOrHasHeader === 'boolean') hasHeader = settingOrHasHeader;
                else if (typeof settingOrHasHeader === 'string') {
                    targetRange = settingOrHasHeader;
                } else if (typeof settingOrHasHeader === 'object' && settingOrHasHeader !== null) {
                    if (settingOrHasHeader.row && settingOrHasHeader.column) {
                        targetRange = settingOrHasHeader;
                    } else {
                        if (settingOrHasHeader.hasHeader !== undefined) hasHeader = Boolean(settingOrHasHeader.hasHeader);
                        if (settingOrHasHeader.range) targetRange = settingOrHasHeader.range;
                        if (settingOrHasHeader.sheet) sheetRef = settingOrHasHeader.sheet;
                    }
                }
            } else if (typeof colOrIsAsc === 'object' && colOrIsAsc !== null) {
                const opts = colOrIsAsc;
                sortCol = Number(opts.col ?? opts.column ?? 0);
                isAsc = String(opts.order || '').toLowerCase() !== 'desc';
                if (opts.hasHeader !== undefined) hasHeader = Boolean(opts.hasHeader);
                if (opts.range) targetRange = opts.range;
                if (opts.sheet) sheetRef = opts.sheet;
            }

            if (maybeRange) targetRange = maybeRange;
            if (maybeSheet) sheetRef = maybeSheet;

            const sheet = this.resolveSheet(sheetRef) || this.getActiveSheet();
            if (!sheet) return false;
            this.takeSnapshot();

            let minR = 0, maxR = 0;
            let minC = null, maxC = null;
            if (targetRange) {
                const rng = this._resolveRange(targetRange);
                minR = rng.row[0];
                maxR = rng.row[1];
                minC = rng.column[0];
                maxC = rng.column[1];
                if (hasHeader && maxR > minR) minR += 1;
            } else {
                const sel = this.selection;
                minR = sel ? Math.min(sel.r0, sel.r1) : 0;
                maxR = sel ? Math.max(sel.r0, sel.r1) : 0;
                if (maxR <= minR) {
                    const bounds = sheet.getDataBounds();
                    const lastFilledRow = bounds.hasData ? bounds.maxR : 0;
                    const headerR = typeof core.detectHeaderRowIndex === 'function' ? core.detectHeaderRowIndex(sheet) : 0;
                    if (lastFilledRow >= 1) {
                        minR = hasHeader ? Math.min(lastFilledRow, headerR + 1) : 0;
                        maxR = lastFilledRow;
                    } else {
                        return false;
                    }
                } else if (hasHeader && maxR > minR) {
                    minR += 1;
                }
            }

            const bounds = sheet.getDataBounds();
            const isPartialCols = minC !== null && maxC !== null && (minC > 0 || (bounds.hasData && maxC < bounds.maxC));
            const c = (sortCol !== null && sortCol !== undefined) ? sortCol : (this.selection ? this.selection.activeC : 0);
            const rows = [];
            for (let r = minR; r <= maxR; r++) {
                const fullRow = sheet.data[r] || [];
                rows.push({
                    origR: r,
                    sortCell: fullRow[c],
                    cells: isPartialCols ? fullRow.slice(minC, maxC + 1) : fullRow
                });
            }

            rows.sort((entryA, entryB) => {
                const cellA = entryA.sortCell;
                const cellB = entryB.sortCell;
                const valA = cellA?.v;
                const valB = cellB?.v;

                if (valA === null || valA === undefined || valA === '') return 1;
                if (valB === null || valB === undefined || valB === '') return -1;

                const numA = Number(valA);
                const numB = Number(valB);
                let res = 0;
                if (!isNaN(numA) && !isNaN(numB)) {
                    res = numA - numB;
                } else {
                    res = String(valA).localeCompare(String(valB), 'zh-CN', { numeric: true });
                }
                return isAsc ? res : -res;
            });

            const shiftMovedRowFormula = (formula, fromRow1, toRow1) => {
                if (!formula || typeof formula !== 'string' || !formula.startsWith('=')) return formula;
                const lits = [];
                let f = formula.replace(/"(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*'(?!\s*!)/g, (m) => {
                    lits.push(m);
                    return `__SSORT_LIT_${lits.length - 1}__`;
                });
                const ranges = [];
                f = f.replace(/(?<![A-Za-z0-9_])((?:(?:'[^']+'|"[^"]+"|[A-Za-z0-9_$\u4e00-\u9fa5]+)!)?)(\$?[A-Za-z]{1,3})(\$?)(\d+)\s*:\s*(\$?[A-Za-z]{1,3})(\$?)(\d+)/g,
                    (m, pfx, col1, rLock1, row1, col2, rLock2, row2) => {
                        const r1Num = parseInt(row1, 10), r2Num = parseInt(row2, 10);
                        // 保护跨多行区间（如 RANK(B2, B2:B10)）；仅平移本表同行未锁定横向区间（如 =SUM(B2:E2)）
                        const shifted = (!pfx && rLock1 !== '$' && rLock2 !== '$' && r1Num === fromRow1 && r2Num === fromRow1)
                            ? `${col1}${toRow1}:${col2}${toRow1}`
                            : m;
                        ranges.push(shifted);
                        return `__SSORT_RNG_${ranges.length - 1}__`;
                    }
                );
                f = f.replace(/(?<![A-Za-z0-9_])((?:(?:'[^']+'|"[^"]+"|[A-Za-z0-9_$\u4e00-\u9fa5]+)!)?)(\$?[A-Za-z]{1,3})(\$?)(\d+)(?!\s*\()/g,
                    (m, pfx, colTok, rLock, rowNum) => {
                        if (m.startsWith('__SSORT_') || pfx || rLock === '$') return m;
                        return parseInt(rowNum, 10) === fromRow1 ? `${colTok}${toRow1}` : m;
                    }
                );
                f = f.replace(/__SSORT_RNG_(\d+)__/g, (_, i) => ranges[Number(i)]);
                return f.replace(/__SSORT_LIT_(\d+)__/g, (_, i) => lits[Number(i)]);
            };

            const origToNewRow = new Map();
            for (let i = 0; i < rows.length; i++) {
                const dstR = minR + i;
                const { origR, cells } = rows[i];
                origToNewRow.set(origR, dstR);
                if (dstR !== origR) {
                    for (let ci = 0; ci < cells.length; ci++) {
                        const cell = cells[ci];
                        if (cell && typeof cell.f === 'string' && cell.f.startsWith('=')) {
                            cell.f = shiftMovedRowFormula(cell.f, origR + 1, dstR + 1);
                        }
                    }
                }
                if (isPartialCols) {
                    if (!sheet.data[dstR]) sheet.data[dstR] = [];
                    for (let ci = 0; ci <= maxC - minC; ci++) {
                        sheet.data[dstR][minC + ci] = cells[ci] ?? null;
                    }
                } else {
                    sheet.data[dstR] = cells;
                }
            }

            if (!isPartialCols && sheet.hiddenRows && sheet.hiddenRows.size > 0) {
                const nextHidden = new Set();
                for (const hr of sheet.hiddenRows) {
                    nextHidden.add(origToNewRow.has(hr) ? origToNewRow.get(hr) : hr);
                }
                sheet.hiddenRows = nextHidden;
            }

            sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
            return true;
        }



        _renameTabInline(tabEl, sheetId) {
            const sheet = this.sheets.get(sheetId);
            if (!sheet) return;
            const oldName = sheet.name;
            const nameEl = tabEl.querySelector('.odinsheet-sheets-item-name');
            if (!nameEl) return;

            const input = document.createElement('input');
            input.type = 'text';
            input.value = oldName;
            input.style.cssText = 'width:80px; padding:1px 3px; font-size:12px; border:1px solid var(--btn-bg, #0188fb); border-radius:2px; outline:none; background:var(--input-bg, #fff); color:var(--text-color);';

            nameEl.replaceWith(input);
            input.focus();
            input.select();

            let isComposing = false;
            input.addEventListener('compositionstart', () => { isComposing = true; });
            input.addEventListener('compositionend', () => { isComposing = false; });

            let isFinished = false;
            const finish = () => {
                if (isFinished) return;
                isFinished = true;
                const newName = input.value.trim() || oldName;
                if (newName !== oldName) {
                    for (const [id, s] of this.sheets.entries()) {
                        if (id !== sheetId && s.name === newName) {
                            this.showToast(this.t('sheetExistsToast', { name: newName }));
                            input.value = oldName;
                            sheet.name = oldName;
                            this._renderTabs();
                            return;
                        }
                    }
                    this.takeSnapshot();
                }
                sheet.name = newName;
                this._renderTabs();
                if (this.hook?.sheetEditNameAfter) this.hook.sheetEditNameAfter();
                if (this.hook?.updated) this.hook.updated();
            };

            input.addEventListener('blur', finish);
            input.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') {
                    if (isComposing || e.isComposing || e.keyCode === 229) return;
                    finish();
                }
                if (e.key === 'Escape') {
                    input.value = oldName;
                    finish();
                }
            });
        }

        addSheet(optionsOrName = {}, isSwitch = true) {
            this.takeSnapshot();
            const options = typeof optionsOrName === 'string'
                ? { name: optionsOrName.trim(), isSwitch }
                : (optionsOrName || {});
            const shouldSwitch = options.isSwitch !== undefined ? Boolean(options.isSwitch) : Boolean(isSwitch);

            let nextIndex = this.sheetOrder.length + 1;
            const baseName = options.name ? String(options.name).trim() : '';
            let name = baseName || `Sheet${nextIndex}`;
            let suffix = 2;
            while ([...this.sheets.values()].some(s => s.name === name)) {
                if (baseName) {
                    name = `${baseName}_${suffix++}`;
                } else {
                    nextIndex++;
                    name = `Sheet${nextIndex}`;
                }
            }

            const id = options.id || options.index || `sheet_${Date.now()}_${Math.floor(Math.random() * 1000)}`;
            const sheet = new OdinSheetModel({
                ...options,
                id,
                name,
                order: this.sheetOrder.length,
                status: shouldSwitch ? 1 : 0,
                row: options.row || options.rowCount || DEFAULT_ROW_COUNT,
                column: options.column || options.colCount || DEFAULT_COL_COUNT,
                celldata: options.celldata || []
            });
            sheet.instance = this;

            this.sheets.set(id, sheet);
            this.sheetOrder.push(id);
            this.recomputeAllFormulas();

            if (shouldSwitch) {
                this.switchSheet(id);
            } else {
                this._renderTabs();
            }
            if (this.hook?.sheetCreateAfter) {
                try { this.hook.sheetCreateAfter(sheet); } catch (_) {}
            }
            if (this.hook?.updated) this.hook.updated();
            return sheet;
        }

        copySheet(sourceRef, newName, isSwitch = true) {
            const sourceSheet = (sourceRef !== undefined && sourceRef !== null)
                ? this.resolveSheet(sourceRef)
                : this.getActiveSheet();
            if (!sourceSheet) return null;

            const copyData = deepClone(sourceSheet.toCanonical());
            delete copyData.id;
            delete copyData.index;

            let targetName = newName ? String(newName).trim() : '';
            if (!targetName) {
                const base = `${sourceSheet.name} (Copy)`;
                targetName = base;
                let suffix = 2;
                while ([...this.sheets.values()].some(s => s.name === targetName)) {
                    targetName = `${sourceSheet.name} (Copy ${suffix++})`;
                }
            }
            copyData.name = targetName;
            if (newName) {
                const existing = [...this.sheets.values()].find(s => s.name === targetName && s !== sourceSheet);
                if (existing) {
                    const b = existing.getDataBounds();
                    const hasContent = b.hasData ||
                        Object.keys(existing.config?.merge || {}).length > 0 ||
                        (Array.isArray(existing.chart) && existing.chart.length > 0) ||
                        (Array.isArray(existing.conditionFormat) && existing.conditionFormat.length > 0);
                    if (!hasContent) {
                        this.takeSnapshot();
                        const cloned = new OdinSheetModel({
                            ...copyData,
                            id: existing.id,
                            name: existing.name,
                            order: existing.order,
                            status: isSwitch ? 1 : existing.status
                        });
                        cloned.instance = this;
                        this.sheets.set(existing.id, cloned);
                        this.recomputeAllFormulas();
                        if (isSwitch) this.switchSheet(existing.id);
                        else this._renderTabs();
                        if (this.hook?.updated) this.hook.updated();
                        return cloned;
                    }
                }
            }
            return this.addSheet(copyData, isSwitch);
        }

        switchSheet(spec) {
            const target = this.resolveSheet(spec);
            if (!target) return;

            this._clearPostilDOM();
            for (const s of this.sheets.values()) {
                s.status = (s.id === target.id) ? 1 : 0;
            }
            this.activeSheetId = target.id;
            this.scrollLeft = 0;
            this.scrollTop = 0;
            this.selection = { r0: 0, c0: 0, r1: 0, c1: 0, activeR: 0, activeC: 0, isSelecting: false };
            this.selections = [this.selection];
            this.selectionAnchor = { r: 0, c: 0 };

            this._renderTabs();
            this._updateFreezeButtonState();
            this.updateFilterOptions();
            this.render();
            this._onSelectionChange();

            if (this.hook && typeof this.hook.sheetActivate === 'function') {
                try { this.hook.sheetActivate(target.id); } catch (_) {}
            }
        }

        deleteSheet(spec) {
            if (this.sheetOrder.length <= 1) {
                alert(this.t('sheetNeedOne'));
                return;
            }
            const target = this.resolveSheet(spec);
            if (!target) return;

            this.takeSnapshot();
            const wasActive = (this.activeSheetId === target.id);
            this.sheets.delete(target.id);
            this.sheetOrder = this.sheetOrder.filter(id => id !== target.id);
            this.recomputeAllFormulas();

            if (wasActive) {
                this._clearPostilDOM();
                const firstVisible = this.sheetOrder.map(id => this.sheets.get(id)).find(s => s && s.hide !== 1);
                const newActive = firstVisible || this.sheets.get(this.sheetOrder[0]);
                this.activeSheetId = newActive ? newActive.id : this.sheetOrder[0];
                if (newActive) newActive.status = 1;
                this.scrollLeft = 0;
                this.scrollTop = 0;
                this.selection = { r0: 0, c0: 0, r1: 0, c1: 0, activeR: 0, activeC: 0, isSelecting: false };
                this.selections = [this.selection];
                this.selectionAnchor = { r: 0, c: 0 };
            }

            this._renderTabs();
            this._updateFreezeButtonState();
            this.updateFilterOptions();
            this.render();
            this._onSelectionChange();
            if (this.hook?.sheetDeleteAfter) {
                try { this.hook.sheetDeleteAfter({ sheet: target }); } catch (_) {}
            }
            if (wasActive && this.hook?.sheetActivate) {
                try { this.hook.sheetActivate(this.activeSheetId); } catch (_) {}
            }
            if (this.hook?.updated) this.hook.updated();
        }

        renameSheet(spec, newName) {
            const sheet = this.resolveSheet(spec);
            if (!sheet) return false;
            const trimmed = String(newName || '').trim();
            if (!trimmed || trimmed === sheet.name) return false;
            for (const [id, s] of this.sheets.entries()) {
                if (id !== sheet.id && s.name === trimmed) return false;
            }
            this.takeSnapshot();
            const oldName = sheet.name;
            sheet.name = trimmed;
            for (const s of this.sheets.values()) {
                let sheetChanged = false;
                for (let r = 0; r < s.data.length; r++) {
                    const row = s.data[r];
                    if (!Array.isArray(row)) continue;
                    for (let c = 0; c < row.length; c++) {
                        const cell = row[c];
                        if (cell && typeof cell.f === 'string' && cell.f.startsWith('=')) {
                            const nextF = rewriteSheetNameInFormula(cell.f, oldName, trimmed);
                            if (nextF !== cell.f) {
                                cell.f = nextF;
                                sheetChanged = true;
                            }
                        }
                    }
                }
                if (sheetChanged) s.recomputeFormulas();
            }
            this._renderTabs();
            if (this.hook?.sheetEditNameAfter) this.hook.sheetEditNameAfter();
            if (this.hook?.updated) this.hook.updated();
            return true;
        }

        _showDropdown(triggerEl, items, onSelect) {
            const menu = this.dropdownMenu;
            if (!menu) return;

            if (menu.style.display === 'block' && menu._lastTrigger === triggerEl) {
                menu.style.display = 'none';
                menu._lastTrigger = null;
                return;
            }
            menu._lastTrigger = triggerEl;

            menu.innerHTML = '';
            const hasAnyCheck = items.some(it => !it.isSep && it.checked !== undefined);
            items.forEach(it => {
                if (it.isSep) {
                    const sep = document.createElement('div');
                    sep.className = 'odinsheet-menuseparator odinsheet-mousedown-cancel';
                    sep.setAttribute('role', 'separator');
                    sep.style.cssText = 'height: 1px; background: #e2e8f0; margin: 4px 0;';
                    menu.appendChild(sep);
                    return;
                }
                const itemEl = document.createElement('div');
                itemEl.className = 'odinsheet-cols-menuitem odinsheet-mousedown-cancel';
                itemEl.style.cssText = 'display:flex; justify-content:space-between; align-items:center; padding: 6px 14px; min-width: 155px; font-size: 13px; cursor: pointer; user-select: none; color: #334155;';
                const checkSlot = hasAnyCheck
                    ? `<span style="width:16px;display:inline-flex;align-items:center;justify-content:center;font-weight:bold;color:#2563eb;margin-right:6px;">${it.checked ? '✓' : ''}</span>`
                    : '';
                const rightSlot = it.isToggle
                    ? `<span class="odinsheet-menu-switch${it.toggleOn ? ' is-on' : ''}" role="switch" aria-checked="${it.toggleOn ? 'true' : 'false'}"></span>`
                    : (it.badge ? `<span class="odinsheet-menu-badge" style="color:#8899a6;font-size:12px;margin-left:auto;padding-left:14px;font-family:sans-serif;">${it.badge}</span>` : '');
                itemEl.innerHTML = `
                    <span class="odinsheet-menu-label" style="display:inline-flex;align-items:center;">${checkSlot}${it.label}</span>
                    ${rightSlot}
                `;
                itemEl.addEventListener('click', (e) => {
                    e.stopPropagation();
                    if (!it.keepOpen) {
                        menu.style.display = 'none';
                        menu._lastTrigger = null;
                        if (this.moreBtnDiv && triggerEl.closest('#odinsheet-icon-morebtn-div')) {
                            this.moreBtnDiv.style.display = 'none';
                        }
                    }
                    if (typeof onSelect === 'function') onSelect(it.value, it, itemEl);
                    if (it.isToggle) {
                        const sw = itemEl.querySelector('.odinsheet-menu-switch');
                        if (sw) sw.setAttribute('aria-checked', it.toggleOn ? 'true' : 'false');
                    }
                });
                menu.appendChild(itemEl);
            });

            const rect = triggerEl.getBoundingClientRect();
            if (this.tooltip) this.tooltip.style.display = 'none';
            menu.style.display = 'block';
            menu.style.zIndex = '10050';
            const menuWidth = Math.max(180, menu.offsetWidth || 180);
            const left = Math.max(8, Math.min(rect.left, window.innerWidth - menuWidth - 10));
            menu.style.left = `${left}px`;
            menu.style.top = `${rect.bottom + 2}px`;

            const onDocClick = (e) => {
                if (!menu.contains(e.target) && !triggerEl.contains(e.target)) {
                    menu.style.display = 'none';
                    menu._lastTrigger = null;
                    document.removeEventListener('mousedown', onDocClick);
                }
            };
            setTimeout(() => document.addEventListener('mousedown', onDocClick), 0);
        }

        _showColorPalette(triggerEl, currentColorOrOnSelect, maybeOnSelect, isBackground = false) {
            const palette = this.colorPalette;
            if (!palette) return;

            let currentColor = '#000000';
            let onSelect = null;
            let isBg = isBackground;

            if (typeof currentColorOrOnSelect === 'function') {
                onSelect = currentColorOrOnSelect;
                const isCellColor = triggerEl?.id && triggerEl.id.includes('cell-color');
                isBg = isCellColor;
                currentColor = isCellColor ? (this.lastBgColor || '#ffffff') : (this.lastTextColor || '#000000');
            } else {
                currentColor = currentColorOrOnSelect;
                onSelect = maybeOnSelect;
            }

            const themeMatrix = [
                '#ffffff', '#000000', '#eeece1', '#1f497d', '#4f81bd', '#c0504d', '#9bbb59', '#8064a2', '#4bacc6', '#f79646',
                '#f2f2f2', '#7f7f7f', '#ddd9c3', '#c6d9f0', '#dbe5f1', '#f2dcdb', '#ebf1dd', '#e5e0ec', '#dbeeef', '#fdeada',
                '#d8d8d8', '#595959', '#c4bd97', '#8db3e2', '#b8cce4', '#e5b9b7', '#d7e3bc', '#ccc1da', '#b7dde8', '#fbd5b5',
                '#bfbfbf', '#3f3f3f', '#938953', '#548dd4', '#95b3d7', '#d99694', '#c3d69b', '#b2a2c7', '#92cddc', '#fac08f',
                '#a5a5a5', '#262626', '#494429', '#17365d', '#366092', '#953734', '#76923c', '#5f497a', '#31859b', '#e36c09',
                '#7f7f7f', '#0c0c0c', '#1d1b10', '#0f243e', '#244062', '#632423', '#4f6128', '#3f3151', '#205867', '#974806'
            ];
            const standardColors = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0'];
            const esc = core.escapeHtml;
            const html = `
                <div class="odin-color-palette-section">
                    <div class="odin-color-palette-title">${esc(this.t('colorThemeTitle'))}</div>
                    <div class="odin-color-grid-10">
                        ${themeMatrix.map(c => `<div class="odin-color-swatch" style="background-color:${c};" data-color="${c}" title="${c}"></div>`).join('')}
                    </div>
                </div>
                <div class="odin-color-palette-section">
                    <div class="odin-color-palette-title">${esc(this.t('colorStandardTitle'))}</div>
                    <div class="odin-color-grid-10">
                        ${standardColors.map(c => `<div class="odin-color-swatch" style="background-color:${c};" data-color="${c}" title="${c}"></div>`).join('')}
                    </div>
                </div>
                <div class="odin-color-palette-footer">
                    <button type="button" class="odin-color-btn odin-color-btn-clear">
                        ${esc(this.t(isBg ? 'colorNoFill' : 'colorDefaultText'))}
                    </button>
                    <div style="display:flex;gap:4px;width:100%;align-items:center;">
                        <input type="text" class="odin-color-hex-input" value="${currentColor || (isBg ? '#ffffff' : '#000000')}" placeholder="#HEX" style="flex:1;min-width:0;">
                        <button type="button" class="odin-color-btn odin-color-btn-apply" style="width:52px;flex-shrink:0;">${esc(this.t('colorApply'))}</button>
                    </div>
                </div>
            `;

            palette.innerHTML = html;
            if (this.tooltip) this.tooltip.style.display = 'none';
            const rect = triggerEl.getBoundingClientRect();
            palette.style.display = 'block';
            palette.style.left = `${Math.min(rect.left, window.innerWidth - 240)}px`;
            palette.style.top = `${rect.bottom + 2}px`;

            const chooseColor = (color) => {
                palette.style.display = 'none';
                if (isBg) {
                    this.lastBgColor = color;
                    this._userCustomCellColor = Boolean(color);
                    const bar = this.container.querySelector('#odinsheet-icon-cell-color .text-color-bar');
                    if (bar) bar.style.backgroundColor = color || this.getThemeColors().light;
                } else {
                    this.lastTextColor = color;
                    const bar = this.container.querySelector('#odinsheet-icon-text-color .text-color-bar');
                    if (bar) bar.style.backgroundColor = color || '#000000';
                }
                if (onSelect) onSelect(color);
            };

            palette.querySelectorAll('.odin-color-swatch').forEach(sw => {
                sw.addEventListener('click', (e) => {
                    e.stopPropagation();
                    chooseColor(sw.dataset.color);
                });
            });

            const hexInput = palette.querySelector('.odin-color-hex-input');
            const applyBtn = palette.querySelector('.odin-color-btn-apply');
            if (applyBtn && hexInput) {
                applyBtn.addEventListener('click', (e) => {
                    e.stopPropagation();
                    chooseColor(hexInput.value.trim() || currentColor);
                });
            }

            const clearBtn = palette.querySelector('.odin-color-btn-clear');
            if (clearBtn) {
                clearBtn.addEventListener('click', (e) => {
                    e.stopPropagation();
                    chooseColor(isBg ? null : '#000000');
                });
            }

            const onDocClick = (e) => {
                if (!palette.contains(e.target) && e.target !== triggerEl) {
                    palette.style.display = 'none';
                    document.removeEventListener('mousedown', onDocClick);
                }
            };
            setTimeout(() => document.addEventListener('mousedown', onDocClick), 0);
        }

        toggleRangeFormat(attr) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const cell = sheet.getCell(this.selection.activeR, this.selection.activeC);
            const curVal = cell?.[attr];
            const newVal = (curVal == 1 || curVal === true) ? 0 : 1;
            this.setRangeFormat(attr, newVal);
            this._onSelectionChange();
        }

        applyQuickFormat(type) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();

            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            const parseCellNumeric = (raw) => {
                if (typeof raw === 'number') return Number.isFinite(raw) ? raw : NaN;
                if (typeof raw === 'string' && raw.trim() !== '') return Number(raw);
                return NaN;
            };

            if (type === 'currency') {
                const activeCell = sheet.getCell(sel.activeR, sel.activeC);
                const isAlreadyCurrency = Boolean(
                    activeCell?.ct?.fa?.includes('¥') ||
                    activeCell?.ct?.fa?.includes('$') ||
                    (typeof activeCell?.m === 'string' && /^[^\d\-+]*[¥$€£]/.test(activeCell.m))
                );

                for (let r = minR; r <= maxR; r++) {
                    for (let c = minC; c <= maxC; c++) {
                        const cl = sheet.getCell(r, c);
                        if (cl && cl.v !== null && cl.v !== undefined && cl.v !== '') {
                            if (isAlreadyCurrency) {
                                cl.ct = { fa: 'General', t: typeof cl.v === 'number' ? 'n' : 'g' };
                                cl.m = formatCellDisplay(cl.v, cl.ct);
                            } else {
                                const num = parseCellNumeric(cl.v);
                                if (!Number.isNaN(num)) {
                                    cl.ct = { fa: '¥#,##0.00', t: 'n' };
                                    cl.m = formatCellDisplay(num, cl.ct);
                                }
                            }
                        }
                    }
                }
            } else if (type === 'percent') {
                const activeCell = sheet.getCell(sel.activeR, sel.activeC);
                const isAlreadyPercent = Boolean(
                    activeCell?.ct?.fa?.includes('%') ||
                    (typeof activeCell?.m === 'string' && activeCell.m.endsWith('%'))
                );

                for (let r = minR; r <= maxR; r++) {
                    for (let c = minC; c <= maxC; c++) {
                        const cl = sheet.getCell(r, c);
                        if (cl && cl.v !== null && cl.v !== undefined && cl.v !== '') {
                            if (isAlreadyPercent) {
                                cl.ct = { fa: 'General', t: typeof cl.v === 'number' ? 'n' : 'g' };
                                cl.m = formatCellDisplay(cl.v, cl.ct);
                            } else {
                                const num = parseCellNumeric(cl.v);
                                if (!Number.isNaN(num)) {
                                    cl.ct = { fa: '0.00%', t: 'n' };
                                    cl.m = formatCellDisplay(num, cl.ct);
                                }
                            }
                        }
                    }
                }
            } else if (type === 'dec-increase' || type === 'dec-decrease') {
                for (let r = minR; r <= maxR; r++) {
                    for (let c = minC; c <= maxC; c++) {
                        const cl = sheet.getCell(r, c);
                        if (!cl || cl.v === null || cl.v === undefined || cl.v === '') continue;
                        const num = parseCellNumeric(cl.v);
                        if (Number.isNaN(num)) continue;

                        const curM = cl.m !== undefined ? String(cl.m) : String(num);
                        const curFa = cl.ct?.fa || '';

                        const isPercent = curM.includes('%') || curFa.includes('%');
                        const currencyMatch = curM.match(/^[^\d\-+]*([¥$€£])/);
                        const hasCurrency = Boolean(currencyMatch || curFa.match(/[¥$€£]/));
                        const currencySymbol = currencyMatch ? currencyMatch[1] : (curFa.match(/[¥$€£]/)?.[0] || '¥');
                        const hasComma = curM.includes(',') || curFa.includes(',');

                        let curDec = 0;
                        if (curM.includes('.')) {
                            const dotMatch = curM.match(/\.(\d+)/);
                            if (dotMatch) curDec = dotMatch[1].length;
                        } else if (curFa.includes('.')) {
                            const dotMatch = curFa.match(/\.(0+|#+)/);
                            if (dotMatch) curDec = dotMatch[1].length;
                        } else if (!isPercent && String(num).includes('.')) {
                            curDec = String(num).split('.')[1].length;
                        }

                        const targetDec = type === 'dec-increase' ? Math.min(20, curDec + 1) : Math.max(0, curDec - 1);
                        const decPart = targetDec > 0 ? '.' + '0'.repeat(targetDec) : '';
                        let nextFa = '';
                        if (isPercent) {
                            nextFa = (hasComma ? '#,##0' : '0') + decPart + '%';
                        } else if (hasCurrency) {
                            nextFa = currencySymbol + (hasComma ? '#,##0' : '0') + decPart;
                        } else if (hasComma) {
                            nextFa = '#,##0' + decPart;
                        } else {
                            nextFa = '0' + decPart;
                        }
                        cl.ct = { fa: nextFa, t: 'n' };
                        cl.m = formatCellDisplay(num, cl.ct);
                    }
                }
            } else if (type === 'sum' || type === 'average' || type === 'count' || type === 'max' || type === 'min') {
                const funcName = type.toUpperCase();
                const rangeStr = formatA1(minR, minC, maxR, maxC);
                const formula = `=${funcName}(${rangeStr})`;
                const targetR = maxR + 1;
                sheet.setCell(targetR, minC, formula);
                sheet.recomputeFormulas();
            }

            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        setRangeBorders(borderType, color = '#000000', style = '1', setting = {}) {
            if (typeof borderType === 'object' && borderType !== null) {
                const opt = borderType;
                borderType = opt.borderType || opt.type || opt.rangeType || 'all';
                color = opt.color || '#000000';
                style = opt.style || '1';
                setting = opt.setting || opt;
            }
            if (typeof style === 'object' && style !== null) {
                setting = style;
                style = '1';
            }
            if (typeof color === 'object' && color !== null) {
                setting = color;
                color = '#000000';
                style = '1';
            }
            const ctx = this._resolveRangeContext(setting);
            const sheet = ctx.sheet || this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();
            if (!sheet.config.borderInfo) sheet.config.borderInfo = [];

            const targetRanges = ctx.ranges;

            const rawType = String(borderType || 'all').trim().toLowerCase();
            const typeAliasMap = {
                'border-all': 'all',
                'border-outside': 'outer',
                'outside': 'outer',
                'border-outer': 'outer',
                'border-thick-outer': 'thick-outer',
                'thick-outside': 'thick-outer',
                'border-top': 'top',
                'border-bottom': 'bottom',
                'border-left': 'left',
                'border-right': 'right',
                'border-none': 'none',
                'border-horizontal': 'all',
                'border-vertical': 'all',
                'border-inside': 'all'
            };
            const normBorderType = typeAliasMap[rawType] || rawType;

            if (normBorderType === 'none') {
                sheet.config.borderInfo = (sheet.config.borderInfo || []).filter(b => {
                    if (!Array.isArray(b.range)) return false;
                    return !b.range.some(rg => {
                        const r0 = rg.row[0], r1 = rg.row[1], c0 = rg.column[0], c1 = rg.column[1];
                        return targetRanges.some(tr => !(r1 < tr.row[0] || r0 > tr.row[1] || c1 < tr.column[0] || c0 > tr.column[1]));
                    });
                });
            } else {
                sheet.config.borderInfo.push({
                    rangeType: 'range',
                    borderType: normBorderType,
                    style: String(style || '1'),
                    color: String(color || '#000000'),
                    range: targetRanges.map(tr => ({ row: [tr.row[0], tr.row[1]], column: [tr.column[0], tr.column[1]] }))
                });
            }

            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
            return true;
        }

        setBorders(borderType, color = '#000000', style = '1', setting = {}) {
            return this.setRangeBorders(borderType, color, style, setting);
        }



        toggleMerge() {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const sel = this.selection;
            const minR = Math.min(sel.r0, sel.r1);
            const maxR = Math.max(sel.r0, sel.r1);
            const minC = Math.min(sel.c0, sel.c1);
            const maxC = Math.max(sel.c0, sel.c1);

            const hasMerge = this.isRangeMerged(sheet, minR, maxR, minC, maxC);

            if (hasMerge) {
                this.cancelRangeMerge();
            } else if (maxR > minR || maxC > minC) {
                this.setRangeMerge('merge-all');
            }
        }

        mergeRange(typeOrRange = 'all', sheetOrSetting) {
            const map = { all: 'merge-all', h: 'merge-horizontal', v: 'merge-vertical' };
            if (typeof typeOrRange === 'string' && map[typeOrRange]) {
                return this.setRangeMerge(map[typeOrRange], sheetOrSetting);
            }
            if (typeof typeOrRange === 'string' && (typeOrRange.startsWith('merge-') || typeOrRange === 'cancel')) {
                return this.setRangeMerge(typeOrRange, sheetOrSetting);
            }
            const setting = (sheetOrSetting && typeof sheetOrSetting === 'object' && !Array.isArray(sheetOrSetting) &&
                sheetOrSetting.data === undefined && sheetOrSetting.id === undefined &&
                (sheetOrSetting.range !== undefined || sheetOrSetting.cellrange !== undefined || sheetOrSetting.sheet !== undefined || sheetOrSetting.order !== undefined))
                ? { ...sheetOrSetting, range: sheetOrSetting.range || typeOrRange }
                : { range: typeOrRange, sheet: sheetOrSetting };
            return this.setRangeMerge('merge-all', setting);
        }

        unmergeRange(rangeOrSetting, sheetRef) {
            if (rangeOrSetting === undefined) return this.cancelRangeMerge();
            const setting = (typeof rangeOrSetting === 'object' && rangeOrSetting !== null &&
                !Array.isArray(rangeOrSetting) && !Array.isArray(rangeOrSetting.row) && !Array.isArray(rangeOrSetting.column) &&
                (rangeOrSetting.range !== undefined || rangeOrSetting.cellrange !== undefined || rangeOrSetting.sheet !== undefined || rangeOrSetting.order !== undefined))
                ? rangeOrSetting
                : { range: rangeOrSetting, sheet: sheetRef };
            return this.cancelRangeMerge(setting);
        }

        createChartFromSelection() {
            if (typeof window.openChartInspector === 'function') {
                window.openChartInspector();
            } else if (global.OSA?.charts?.ChartService?.create) {
                const sheet = this.getActiveSheet();
                if (sheet) {
                    const sel = this.selection;
                    global.OSA.charts.ChartService.create({
                        sheet,
                        range: { row: [Math.min(sel.r0, sel.r1), Math.max(sel.r0, sel.r1)], column: [Math.min(sel.c0, sel.c1), Math.max(sel.c0, sel.c1)] },
                        type: 'column'
                    });
                }
            }
        }

        getScreenshotValidBounds(sheet = this.getActiveSheet(), opts = {}) {
            if (!sheet) return { hasData: false, minR: 0, maxR: 0, minC: 0, maxC: 0 };
            const includeCharts = opts.includeCharts !== undefined ? Boolean(opts.includeCharts) : (this.screenshotIncludeCharts !== false);
            let minR = Infinity, maxR = -1, minC = Infinity, maxC = -1;
            let hasData = false;

            const includeRect = (r0, r1, c0, c1) => {
                if (r0 > r1 || c0 > c1) return;
                const cr0 = Math.max(0, r0);
                const cc0 = Math.max(0, c0);
                const cr1 = Math.min(sheet.rowCount - 1, r1);
                const cc1 = Math.min(sheet.colCount - 1, c1);
                if (cr0 > cr1 || cc0 > cc1) return;
                hasData = true;
                if (cr0 < minR) minR = cr0;
                if (cr1 > maxR) maxR = cr1;
                if (cc0 < minC) minC = cc0;
                if (cc1 > maxC) maxC = cc1;
            };

            const isCellValid = (cell) => {
                if (!cell) return false;
                const hasVal = cell.v !== null && cell.v !== undefined && cell.v !== '';
                const hasDisplay = cell.m !== null && cell.m !== undefined && String(cell.m).trim() !== '';
                return hasVal || hasDisplay || Boolean(cell.f) || Boolean(cell.bg) || Boolean(cell.ps) || Boolean(cell.link);
            };

            sheet.forEachCell((cell, r, c) => {
                if (isCellValid(cell)) {
                    includeRect(r, r, c, c);
                }
            });

            const merges = sheet.config?.merge || {};
            for (const key of Object.keys(merges)) {
                const m = merges[key];
                if (!m) continue;
                const master = sheet.getCell(m.r, m.c);
                if (isCellValid(master)) {
                    includeRect(m.r, m.r + (m.rs || 1) - 1, m.c, m.c + (m.cs || 1) - 1);
                }
            }

            const borders = sheet.config?.borderInfo || [];
            for (const bInfo of borders) {
                if (!bInfo || !bInfo.range || bInfo.borderType === 'none') continue;
                const bRanges = Array.isArray(bInfo.range) ? bInfo.range : [bInfo.range];
                for (const rng of bRanges) {
                    const r0 = rng.row ? rng.row[0] : rng.r0;
                    const r1 = rng.row ? rng.row[1] : rng.r1;
                    const c0 = rng.column ? rng.column[0] : rng.c0;
                    const c1 = rng.column ? rng.column[1] : rng.c1;
                    if (!Number.isFinite(r0) || !Number.isFinite(r1) || !Number.isFinite(c0) || !Number.isFinite(c1)) continue;
                    const bMinR = Math.min(r0, r1), bMaxR = Math.max(r0, r1);
                    const bMinC = Math.min(c0, c1), bMaxC = Math.max(c0, c1);
                    const isFullRowSpan = (bMaxR - bMinR + 1) >= sheet.rowCount;
                    const isFullColSpan = (bMaxC - bMinC + 1) >= sheet.colCount;
                    if (!isFullRowSpan && !isFullColSpan) {
                        includeRect(bMinR, bMaxR, bMinC, bMaxC);
                    }
                }
            }

            // 若开启「包括图表」，将工作表内悬浮图表所覆盖的网格范围也纳入有效边界
            if (includeCharts && Array.isArray(sheet.chart) && sheet.chart.length > 0) {
                const findColAtPx = (px) => {
                    if (px <= 0) return 0;
                    let acc = 0;
                    for (let c = 0; c < sheet.colCount; c++) {
                        acc += sheet.getColWidth(c);
                        if (acc >= px) return c;
                    }
                    return Math.max(0, sheet.colCount - 1);
                };
                const findRowAtPx = (py) => {
                    if (py <= 0) return 0;
                    let acc = 0;
                    for (let r = 0; r < sheet.rowCount; r++) {
                        const h = sheet.getRowHeight(r);
                        if (h <= 0) continue;
                        acc += h;
                        if (acc >= py) return r;
                    }
                    return Math.max(0, sheet.rowCount - 1);
                };

                for (const entry of sheet.chart) {
                    if (!entry) continue;
                    const cw = Number(entry.width) || 0;
                    const ch = Number(entry.height) || 0;
                    if (cw <= 0 || ch <= 0) continue;
                    const x0 = Math.max(0, (Number(entry.left) || 0) - HEADER_COL_WIDTH);
                    const y0 = Math.max(0, (Number(entry.top) || 0) - HEADER_ROW_HEIGHT);
                    const x1 = x0 + cw;
                    const y1 = y0 + ch;
                    includeRect(findRowAtPx(y0), findRowAtPx(y1), findColAtPx(x0), findColAtPx(x1));
                }
            }

            if (!hasData) {
                return { hasData: false, minR: 0, maxR: 0, minC: 0, maxC: 0 };
            }
            return { hasData: true, minR, maxR, minC, maxC };
        }

        resolveScreenshotRange(mode = 'used-bounds', customRange = null, sheet = this.getActiveSheet(), opts = {}) {
            if (!sheet) return null;
            if (mode === 'used-bounds' || mode === 'from-origin') {
                const bounds = this.getScreenshotValidBounds(sheet, opts);
                if (!bounds.hasData) return null;
                return {
                    sheet,
                    r0: mode === 'from-origin' ? 0 : bounds.minR,
                    r1: bounds.maxR,
                    c0: mode === 'from-origin' ? 0 : bounds.minC,
                    c1: bounds.maxC
                };
            }
            if (mode === 'custom') {
                let targetSheet = sheet;
                let r0, r1, c0, c1;
                if (typeof customRange === 'string') {
                    const parsed = parseA1(customRange);
                    if (!parsed) return null;
                    if (parsed.sheet) {
                        const resolved = this.resolveSheet(parsed.sheet);
                        if (resolved) targetSheet = resolved;
                    }
                    r0 = parsed.row[0];
                    r1 = parsed.row[1];
                    c0 = parsed.column[0];
                    c1 = parsed.column[1];
                } else if (customRange && typeof customRange === 'object') {
                    if (Array.isArray(customRange.row) && Array.isArray(customRange.column)) {
                        r0 = Math.min(customRange.row[0], customRange.row[1]);
                        r1 = Math.max(customRange.row[0], customRange.row[1]);
                        c0 = Math.min(customRange.column[0], customRange.column[1]);
                        c1 = Math.max(customRange.column[0], customRange.column[1]);
                    } else if (Number.isFinite(customRange.r0) && Number.isFinite(customRange.r1) && Number.isFinite(customRange.c0) && Number.isFinite(customRange.c1)) {
                        r0 = Math.min(customRange.r0, customRange.r1);
                        r1 = Math.max(customRange.r0, customRange.r1);
                        c0 = Math.min(customRange.c0, customRange.c1);
                        c1 = Math.max(customRange.c0, customRange.c1);
                    } else {
                        return null;
                    }
                } else {
                    return null;
                }
                const clampedR0 = Math.max(0, Math.min(targetSheet.rowCount - 1, Math.floor(r0)));
                const clampedR1 = Math.max(clampedR0, Math.min(targetSheet.rowCount - 1, Math.floor(r1)));
                const clampedC0 = Math.max(0, Math.min(targetSheet.colCount - 1, Math.floor(c0)));
                const clampedC1 = Math.max(clampedC0, Math.min(targetSheet.colCount - 1, Math.floor(c1)));
                return {
                    sheet: targetSheet,
                    r0: clampedR0,
                    r1: clampedR1,
                    c0: clampedC0,
                    c1: clampedC1
                };
            }
            return null;
        }

        _parseRgbaColor(colorStr) {
            if (!colorStr || typeof colorStr !== 'string') return null;
            const s = colorStr.trim().toLowerCase();
            if (s === 'transparent' || s === 'none') return null;
            const rgbaMatch = s.match(/^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)$/);
            if (rgbaMatch) {
                const a = rgbaMatch[4] !== undefined ? Number(rgbaMatch[4]) : 1;
                if (a <= 0.001) return null;
                return { r: Number(rgbaMatch[1]), g: Number(rgbaMatch[2]), b: Number(rgbaMatch[3]), a };
            }
            const hexMatch = s.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/);
            if (hexMatch) {
                let h = hexMatch[1];
                if (h.length === 3) h = h.split('').map(ch => ch + ch).join('');
                const n = parseInt(h, 16);
                return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255, a: 1 };
            }
            return null;
        }

        _getActiveThemeTint() {
            const fallbackMap = {
                blue: 'rgba(52, 152, 219, 0.15)',
                yellow: 'rgba(253, 224, 71, 0.2)',
                green: 'rgba(134, 239, 172, 0.2)',
                pink: 'rgba(244, 114, 182, 0.15)',
                purple: 'rgba(192, 132, 252, 0.15)',
                orange: 'rgba(251, 146, 60, 0.15)'
            };
            try {
                if (typeof window !== 'undefined' && typeof document !== 'undefined') {
                    const hostEl = document.getElementById('odinsheet-container') || this.container;
                    if (hostEl && typeof window.getComputedStyle === 'function') {
                        const afterBg = window.getComputedStyle(hostEl, '::after')?.backgroundColor;
                        if (this._parseRgbaColor(afterBg)) {
                            return afterBg;
                        }
                    }
                    const theme = document.body?.getAttribute('data-theme');
                    if (theme && fallbackMap[theme]) return fallbackMap[theme];
                }
            } catch (_) {}
            return null;
        }

        _blendMultiplyColor(baseColorStr, tintStr) {
            const tint = this._parseRgbaColor(tintStr);
            if (!tint) return baseColorStr;
            const base = this._parseRgbaColor(baseColorStr || '#ffffff');
            if (!base) return baseColorStr;
            const a = Math.max(0, Math.min(1, tint.a));
            const mixCh = (bCh, tCh) => Math.round(bCh * (1 - a) + ((bCh * tCh) / 255) * a);
            const r = mixCh(base.r, tint.r);
            const g = mixCh(base.g, tint.g);
            const b = mixCh(base.b, tint.b);
            return `rgb(${r}, ${g}, ${b})`;
        }

        _renderVisibleToCanvas(opts = {}) {
            if (!this.canvas) return null;
            const includeCharts = opts.includeCharts !== undefined ? Boolean(opts.includeCharts) : (this.screenshotIncludeCharts !== false);
            const includeTheme = opts.includeTheme !== undefined ? Boolean(opts.includeTheme) : (this.screenshotIncludeTheme !== false);
            const out = document.createElement('canvas');
            out.width = this.canvas.width;
            out.height = this.canvas.height;
            const ctx = out.getContext('2d');
            if (!ctx) return this.canvas;
            ctx.drawImage(this.canvas, 0, 0);

            // 在合成图表前按 multiply 混合主题底纹，保持与屏幕 `#odinsheet-container::after` 层次一致
            if (includeTheme) {
                const tint = this._getActiveThemeTint();
                if (tint) {
                    ctx.save();
                    ctx.globalCompositeOperation = 'multiply';
                    ctx.fillStyle = tint;
                    ctx.fillRect(0, 0, out.width, out.height);
                    ctx.restore();
                }
            }

            if (includeCharts && this.chartHostLayer && this.stage) {
                const hosts = this.chartHostLayer.querySelectorAll('.agent-chart-host');
                if (hosts.length > 0) {
                    const stageRect = this.stage.getBoundingClientRect();
                    const dpr = stageRect.width > 0 ? (this.canvas.width / stageRect.width) : (window.devicePixelRatio || 1);
                    hosts.forEach(host => {
                        const style = window.getComputedStyle(host);
                        if (style.display === 'none' || style.visibility === 'hidden') return;
                        const hRect = host.getBoundingClientRect();
                        const hx = (hRect.left - stageRect.left) * dpr;
                        const hy = (hRect.top - stageRect.top) * dpr;
                        const hw = hRect.width * dpr;
                        const hh = hRect.height * dpr;
                        if (hw <= 0 || hh <= 0) return;

                        ctx.save();
                        const chartBg = (style.backgroundColor && style.backgroundColor !== 'rgba(0, 0, 0, 0)' && style.backgroundColor !== 'transparent')
                            ? style.backgroundColor
                            : '#ffffff';
                        const chartBorder = (style.borderTopColor && style.borderTopColor !== 'rgba(0, 0, 0, 0)' && style.borderTopColor !== 'transparent')
                            ? style.borderTopColor
                            : '#cbd5e1';
                        ctx.fillStyle = chartBg;
                        ctx.fillRect(hx, hy, hw, hh);
                        const chartCanvases = host.querySelectorAll('.odin-chart-content canvas');
                        chartCanvases.forEach(cCanvas => {
                            try {
                                const cRect = cCanvas.getBoundingClientRect();
                                const cx = (cRect.left - stageRect.left) * dpr;
                                const cy = (cRect.top - stageRect.top) * dpr;
                                const cw = cRect.width * dpr;
                                const ch = cRect.height * dpr;
                                if (cw > 0 && ch > 0) {
                                    ctx.drawImage(cCanvas, cx, cy, cw, ch);
                                }
                            } catch (_) {}
                        });
                        ctx.strokeStyle = chartBorder;
                        ctx.lineWidth = Math.max(1, dpr);
                        ctx.strokeRect(hx + 0.5, hy + 0.5, Math.max(1, hw - 1), Math.max(1, hh - 1));
                        ctx.restore();
                    });
                }
            }
            return out;
        }

        _renderRangeToCanvas(sheet, range, opts = {}) {
            if (!sheet || !range) return null;
            const includeHeaders = Boolean(opts.includeHeaders);
            const includeGrid = opts.includeGrid !== false;
            const includeCharts = opts.includeCharts !== undefined ? Boolean(opts.includeCharts) : (this.screenshotIncludeCharts !== false);
            const includeTheme = opts.includeTheme !== undefined ? Boolean(opts.includeTheme) : (this.screenshotIncludeTheme !== false);
            const { r0, r1, c0, c1 } = range;

            const prevZoom = this.zoomRatio;
            this.zoomRatio = 1;
            try {
                const colOffsets = [];
                const colWidths = [];
                let contentW = 0;
                for (let c = c0; c <= c1; c++) {
                    const w = this.getColWidth(c, sheet);
                    colOffsets.push(contentW);
                    colWidths.push(w);
                    contentW += w;
                }

                const rowOffsets = [];
                const rowHeights = [];
                let contentH = 0;
                for (let r = r0; r <= r1; r++) {
                    const h = this.getRowHeight(r, sheet);
                    rowOffsets.push(contentH);
                    rowHeights.push(h);
                    contentH += h;
                }

                if (contentW <= 0 || contentH <= 0) return null;

                const headerW = includeHeaders ? this.getHeaderColWidth() : 0;
                const headerH = includeHeaders ? this.getHeaderRowHeight() : 0;
                const width = headerW + contentW + 1;
                const height = headerH + contentH + 1;

                const MAX_DIM = 16000;
                const MAX_AREA = 64000000;
                let scale = Math.min(window.devicePixelRatio || 2, 2);
                if (width * scale > MAX_DIM) scale = MAX_DIM / width;
                if (height * scale > MAX_DIM) scale = Math.min(scale, MAX_DIM / height);
                if (width * height * scale * scale > MAX_AREA) {
                    scale = Math.min(scale, Math.sqrt(MAX_AREA / (width * height)));
                }
                scale = Math.max(0.25, scale);

                const outCanvas = document.createElement('canvas');
                outCanvas.width = Math.max(1, Math.ceil(width * scale));
                outCanvas.height = Math.max(1, Math.ceil(height * scale));
                const ctx = outCanvas.getContext('2d');
                if (!ctx) return null;

                ctx.save();
                ctx.scale(scale, scale);

                ctx.fillStyle = '#ffffff';
                ctx.fillRect(0, 0, width, height);

                const baseColLeft = this.getColLeft(c0, sheet);
                const baseRowTop = this.getRowTop(r0, sheet);
                const merges = sheet.config?.merge || {};
                const isMergedChild = (r, c) => {
                    for (const key of Object.keys(merges)) {
                        const m = merges[key];
                        if (r >= m.r && r < m.r + m.rs && c >= m.c && c < m.c + m.cs) {
                            if (r !== m.r || c !== m.c) return true;
                        }
                    }
                    return false;
                };

                ctx.save();
                ctx.beginPath();
                ctx.rect(headerW, headerH, contentW + 1, contentH + 1);
                ctx.clip();

                for (let r = r0; r <= r1; r++) {
                    const rH = rowHeights[r - r0];
                    if (rH <= 0) continue;
                    const cellY = headerH + rowOffsets[r - r0];
                    for (let c = c0; c <= c1; c++) {
                        const cW = colWidths[c - c0];
                        if (cW <= 0) continue;
                        const cellX = headerW + colOffsets[c - c0];
                        const cell = sheet.getCell(r, c);
                        const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                        const bg = condFmt?.bgColor || cell?.bg || null;
                        if (bg) {
                            ctx.fillStyle = bg;
                            ctx.fillRect(cellX, cellY, cW, rH);
                        }
                        this._drawDataBar(ctx, condFmt, cellX, cellY, cW, rH);
                    }
                }

                if (includeGrid) {
                    ctx.strokeStyle = '#d4d4d4';
                    ctx.lineWidth = 1;
                    ctx.beginPath();
                    for (let r = r0; r <= r1; r++) {
                        if (rowHeights[r - r0] <= 0) continue;
                        const y = Math.floor(headerH + rowOffsets[r - r0]) + 0.5;
                        ctx.moveTo(headerW, y);
                        ctx.lineTo(headerW + contentW + 0.5, y);
                    }
                    const bottomY = Math.floor(headerH + contentH) + 0.5;
                    ctx.moveTo(headerW, bottomY);
                    ctx.lineTo(headerW + contentW + 0.5, bottomY);

                    for (let c = c0; c <= c1; c++) {
                        if (colWidths[c - c0] <= 0) continue;
                        const x = Math.floor(headerW + colOffsets[c - c0]) + 0.5;
                        ctx.moveTo(x, headerH);
                        ctx.lineTo(x, headerH + contentH + 0.5);
                    }
                    const rightX = Math.floor(headerW + contentW) + 0.5;
                    ctx.moveTo(rightX, headerH);
                    ctx.lineTo(rightX, headerH + contentH + 0.5);
                    ctx.stroke();
                }

                const overlappingMerges = [];
                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    const mMaxR = m.r + m.rs - 1;
                    const mMaxC = m.c + m.cs - 1;
                    if (mMaxR >= r0 && m.r <= r1 && mMaxC >= c0 && m.c <= c1) {
                        const bx = headerW + this.getColLeft(m.c, sheet) - baseColLeft;
                        const by = headerH + this.getRowTop(m.r, sheet) - baseRowTop;
                        let bw = 0, bh = 0;
                        for (let c = m.c; c <= mMaxC; c++) bw += this.getColWidth(c, sheet);
                        for (let r = m.r; r <= mMaxR; r++) bh += this.getRowHeight(r, sheet);
                        if (bw <= 0 || bh <= 0) continue;
                        overlappingMerges.push({ m, bx, by, bw, bh });

                        const masterCell = sheet.getCell(m.r, m.c);
                        const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                        const bg = condFmt?.bgColor || masterCell?.bg || null;
                        ctx.fillStyle = bg || '#ffffff';
                        ctx.fillRect(bx + 0.5, by + 0.5, Math.max(0, bw - 1), Math.max(0, bh - 1));
                        this._drawDataBar(ctx, condFmt, bx, by, bw, bh);
                    }
                }

                if (sheet.config?.borderInfo && sheet.config.borderInfo.length > 0) {
                    sheet.config.borderInfo.forEach(bInfo => {
                        if (!bInfo || !bInfo.range || bInfo.borderType === 'none') return;
                        const bColor = bInfo.color || '#000000';
                        const bRanges = Array.isArray(bInfo.range) ? bInfo.range : [bInfo.range];
                        const bType = bInfo.borderType || 'all';
                        ctx.save();
                        ctx.strokeStyle = bColor;
                        ctx.lineWidth = (bInfo.style === '2' || bInfo.style === 'thick' || bInfo.style === 'medium' || bType === 'thick-outer') ? 2 : 1;
                        if (bInfo.style === '3' || bInfo.style === 'dashed') {
                            ctx.setLineDash([4, 3]);
                        } else if (bInfo.style === '4' || bInfo.style === 'dotted') {
                            ctx.setLineDash([1.5, 2]);
                        }
                        bRanges.forEach(rng => {
                            const rr0 = rng.row ? rng.row[0] : rng.r0;
                            const rr1 = rng.row ? rng.row[1] : rng.r1;
                            const cc0 = rng.column ? rng.column[0] : rng.c0;
                            const cc1 = rng.column ? rng.column[1] : rng.c1;
                            const bMinR = Math.min(rr0, rr1);
                            const bMaxR = Math.max(rr0, rr1);
                            const bMinC = Math.min(cc0, cc1);
                            const bMaxC = Math.max(cc0, cc1);
                            if (bMaxR < r0 || bMinR > r1 || bMaxC < c0 || bMinC > c1) return;

                            const bx = headerW + this.getColLeft(bMinC, sheet) - baseColLeft;
                            const by = headerH + this.getRowTop(bMinR, sheet) - baseRowTop;
                            let bw = 0, bh = 0;
                            for (let c = bMinC; c <= bMaxC; c++) bw += this.getColWidth(c, sheet);
                            for (let r = bMinR; r <= bMaxR; r++) bh += this.getRowHeight(r, sheet);

                            if (bType === 'all') {
                                const startRow = Math.max(bMinR, r0);
                                const endRow = Math.min(bMaxR, r1);
                                const startCol = Math.max(bMinC, c0);
                                const endCol = Math.min(bMaxC, c1);
                                for (let r = startRow; r <= endRow; r++) {
                                    const ch = rowHeights[r - r0];
                                    if (ch <= 0) continue;
                                    const cy = headerH + rowOffsets[r - r0];
                                    for (let c = startCol; c <= endCol; c++) {
                                        const cw = colWidths[c - c0];
                                        if (cw <= 0) continue;
                                        const cx = headerW + colOffsets[c - c0];
                                        ctx.strokeRect(cx + 0.5, cy + 0.5, cw, ch);
                                    }
                                }
                            } else if (bType === 'outer' || bType === 'thick-outer') {
                                ctx.strokeRect(bx + 0.5, by + 0.5, bw, bh);
                            } else if (bType === 'top') {
                                ctx.beginPath(); ctx.moveTo(bx, by + 0.5); ctx.lineTo(bx + bw, by + 0.5); ctx.stroke();
                            } else if (bType === 'bottom') {
                                ctx.beginPath(); ctx.moveTo(bx, by + bh + 0.5); ctx.lineTo(bx + bw, by + bh + 0.5); ctx.stroke();
                            } else if (bType === 'left') {
                                ctx.beginPath(); ctx.moveTo(bx + 0.5, by); ctx.lineTo(bx + 0.5, by + bh); ctx.stroke();
                            } else if (bType === 'right') {
                                ctx.beginPath(); ctx.moveTo(bx + bw + 0.5, by); ctx.lineTo(bx + bw + 0.5, by + bh); ctx.stroke();
                            }
                        });
                        ctx.restore();
                    });
                }

                ctx.textBaseline = 'middle';
                for (let r = r0; r <= r1; r++) {
                    const rH = rowHeights[r - r0];
                    if (rH <= 0) continue;
                    const cellY = headerH + rowOffsets[r - r0];
                    for (let c = c0; c <= c1; c++) {
                        if (isMergedChild(r, c) || merges[`${r}_${c}`]) continue;
                        const cell = sheet.getCell(r, c);
                        if (!cell) continue;
                        const cW = colWidths[c - c0];
                        if (cW <= 0) continue;
                        const cellX = headerW + colOffsets[c - c0];
                        const condFmt = this._evaluateCondFormat(sheet, r, c, cell);
                        this._drawCellContent(ctx, sheet, r, c, cell, cellX, cellY, cW, rH, {
                            allowOverflow: true,
                            maxOverflowCol: c1,
                            condTextColor: condFmt?.textColor,
                            ignoreEditing: true
                        });
                    }
                }

                for (const item of overlappingMerges) {
                    const { m, bx, by, bw, bh } = item;
                    const masterCell = sheet.getCell(m.r, m.c);
                    if (!masterCell) continue;
                    const condFmt = this._evaluateCondFormat(sheet, m.r, m.c, masterCell);
                    this._drawCellContent(ctx, sheet, m.r, m.c, masterCell, bx, by, bw, bh, {
                        allowOverflow: false,
                        isMerged: true,
                        condTextColor: condFmt?.textColor,
                        ignoreEditing: true
                    });
                }

                if (includeTheme) {
                    const tint = this._getActiveThemeTint();
                    if (tint) {
                        ctx.save();
                        ctx.globalCompositeOperation = 'multiply';
                        ctx.fillStyle = tint;
                        ctx.fillRect(headerW, headerH, contentW + 1, contentH + 1);
                        ctx.restore();
                    }
                }

                if (includeCharts && this.chartHostLayer && sheet === this.getActiveSheet()) {
                    const sheetChartIds = Array.isArray(sheet.chart)
                        ? new Set(sheet.chart.map(e => e?.chart_id ? `${e.chart_id}_c` : '').filter(Boolean))
                        : null;
                    const hosts = this.chartHostLayer.querySelectorAll('.agent-chart-host');
                    hosts.forEach(host => {
                        if (sheetChartIds && sheetChartIds.size > 0 && !sheetChartIds.has(host.id)) return;
                        const style = window.getComputedStyle(host);
                        if (style.display === 'none' || style.visibility === 'hidden') return;
                        const chartLeft = parseFloat(host.style.left) || 0;
                        const chartTop = parseFloat(host.style.top) || 0;
                        const chartW = parseFloat(host.style.width) || host.offsetWidth || 0;
                        const chartH = parseFloat(host.style.height) || host.offsetHeight || 0;
                        if (chartW <= 0 || chartH <= 0) return;

                        const cx = headerW + (chartLeft - HEADER_COL_WIDTH) - baseColLeft;
                        const cy = headerH + (chartTop - HEADER_ROW_HEIGHT) - baseRowTop;
                        if (cx + chartW <= headerW || cx >= headerW + contentW + 1 || cy + chartH <= headerH || cy >= headerH + contentH + 1) {
                            return;
                        }

                        ctx.save();
                        const chartBg = (style.backgroundColor && style.backgroundColor !== 'rgba(0, 0, 0, 0)' && style.backgroundColor !== 'transparent')
                            ? style.backgroundColor
                            : '#ffffff';
                        const chartBorder = (style.borderTopColor && style.borderTopColor !== 'rgba(0, 0, 0, 0)' && style.borderTopColor !== 'transparent')
                            ? style.borderTopColor
                            : '#cbd5e1';
                        ctx.fillStyle = chartBg;
                        ctx.fillRect(cx, cy, chartW, chartH);
                        const chartCanvases = host.querySelectorAll('.odin-chart-content canvas');
                        chartCanvases.forEach(cCanvas => {
                            try {
                                ctx.drawImage(cCanvas, cx, cy, chartW, chartH);
                            } catch (_) {}
                        });
                        ctx.strokeStyle = chartBorder;
                        ctx.lineWidth = 1;
                        ctx.strokeRect(cx + 0.5, cy + 0.5, Math.max(1, chartW - 1), Math.max(1, chartH - 1));
                        ctx.restore();
                    });
                }

                ctx.restore();

                if (includeHeaders) {
                    const headerFont = '11px Arial, sans-serif';
                    ctx.font = headerFont;
                    ctx.textAlign = 'center';
                    ctx.textBaseline = 'middle';

                    ctx.fillStyle = '#f4f5f8';
                    ctx.fillRect(headerW, 0, contentW + 1, headerH);
                    for (let c = c0; c <= c1; c++) {
                        const w = colWidths[c - c0];
                        if (w <= 0) continue;
                        const x = headerW + colOffsets[c - c0];
                        ctx.fillStyle = '#717477';
                        ctx.fillText(colIdxToLetter(c), x + w / 2, headerH / 2);
                        ctx.strokeStyle = '#d4d4d4';
                        ctx.lineWidth = 1;
                        ctx.beginPath();
                        ctx.moveTo(Math.floor(x + w) + 0.5, 0);
                        ctx.lineTo(Math.floor(x + w) + 0.5, headerH);
                        ctx.stroke();
                    }
                    ctx.strokeStyle = '#d4d4d4';
                    ctx.beginPath();
                    ctx.moveTo(headerW, headerH + 0.5);
                    ctx.lineTo(width, headerH + 0.5);
                    ctx.stroke();

                    ctx.fillStyle = '#f4f5f8';
                    ctx.fillRect(0, headerH, headerW, contentH + 1);
                    for (let r = r0; r <= r1; r++) {
                        const h = rowHeights[r - r0];
                        if (h <= 0) continue;
                        const y = headerH + rowOffsets[r - r0];
                        ctx.fillStyle = '#717477';
                        ctx.fillText(String(r + 1), headerW / 2, y + h / 2);
                        ctx.strokeStyle = '#d4d4d4';
                        ctx.lineWidth = 1;
                        ctx.beginPath();
                        ctx.moveTo(0, Math.floor(y + h) + 0.5);
                        ctx.lineTo(headerW, Math.floor(y + h) + 0.5);
                        ctx.stroke();
                    }
                    ctx.strokeStyle = '#d4d4d4';
                    ctx.beginPath();
                    ctx.moveTo(headerW + 0.5, headerH);
                    ctx.lineTo(headerW + 0.5, height);
                    ctx.stroke();

                    ctx.fillStyle = '#f4f5f8';
                    ctx.fillRect(0, 0, headerW, headerH);
                    ctx.strokeStyle = '#d4d4d4';
                    ctx.beginPath();
                    ctx.moveTo(headerW + 0.5, 0);
                    ctx.lineTo(headerW + 0.5, headerH);
                    ctx.moveTo(0, headerH + 0.5);
                    ctx.lineTo(headerW, headerH + 0.5);
                    ctx.stroke();

                    if (includeTheme) {
                        const tint = this._getActiveThemeTint();
                        if (tint) {
                            ctx.save();
                            ctx.globalCompositeOperation = 'multiply';
                            ctx.fillStyle = tint;
                            ctx.fillRect(0, 0, width, headerH);
                            ctx.fillRect(0, headerH, headerW, height - headerH);
                            ctx.restore();
                        }
                    }
                }

                ctx.restore();
                return outCanvas;
            } finally {
                this.zoomRatio = prevZoom;
            }
        }

        exportCanvasScreenshot(modeOrOpts = 'visible') {
            if (!this.canvas) return false;
            const opts = (typeof modeOrOpts === 'object' && modeOrOpts !== null)
                ? modeOrOpts
                : { mode: modeOrOpts || 'visible' };
            const mode = opts.mode || 'visible';
            const includeCharts = opts.includeCharts !== undefined ? Boolean(opts.includeCharts) : (this.screenshotIncludeCharts !== false);
            const includeTheme = opts.includeTheme !== undefined ? Boolean(opts.includeTheme) : (this.screenshotIncludeTheme !== false);
            const activeSheet = opts.sheet || this.getActiveSheet();
            const safeBase = String(activeSheet?.name || this.title || 'sheet').replace(/[\\/:*?"<>|]+/g, '_');

            try {
                let targetCanvas = null;
                let suffix = 'visible';
                let toastLabel = '';

                if (mode === 'visible') {
                    targetCanvas = this._renderVisibleToCanvas({ includeCharts, includeTheme });
                    suffix = 'visible';
                    toastLabel = this.t('screenshotVisible');
                } else {
                    const resolved = this.resolveScreenshotRange(mode, opts.range, activeSheet, { includeCharts });
                    if (!resolved) {
                        const msg = mode === 'custom'
                            ? this.t('screenshotInvalidRange')
                            : this.t('screenshotEmptySheet');
                        this.showToast(msg, 2800);
                        return false;
                    }
                    targetCanvas = this._renderRangeToCanvas(resolved.sheet, resolved, {
                        includeHeaders: Boolean(opts.includeHeaders),
                        includeGrid: opts.includeGrid !== false,
                        includeCharts,
                        includeTheme
                    });
                    if (!targetCanvas) {
                        this.showToast(this.t('screenshotEmptySheet'), 2800);
                        return false;
                    }
                    const a1 = formatA1(resolved.r0, resolved.c0, resolved.r1, resolved.c1);
                    suffix = a1.replace(/:/g, '-');
                    toastLabel = a1;
                }

                if (!targetCanvas) return false;
                const dataUrl = targetCanvas.toDataURL('image/png');
                const link = document.createElement('a');
                link.download = `${safeBase}_${suffix}.png`;
                link.href = dataUrl;
                link.click();
                this.showToast(`${this.t('screenshotExported')}: ${toastLabel}`, 2200);
                return true;
            } catch (err) {
                alert(this.t('screenshotExportFail', { message: err.message }));
                return false;
            }
        }

        openCustomScreenshotModal() {
            this.closeAllModals();
            const modal = this.container?.querySelector('#odinsheet-screenshot-modal');
            if (!modal) return;
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            this.updateModalsI18n();
            modal.style.display = 'flex';
            if (!modal._hasCustomPosition) {
                const stageW = this.stage ? this.stage.clientWidth : 600;
                const left = Math.max(24, Math.floor((stageW - 400) / 2));
                modal.style.left = `${left}px`;
                modal.style.top = '88px';
                modal.style.transform = 'none';
            }

            const header = modal.querySelector('#screenshot-modal-header');
            this.makeModalDraggable(modal, header);

            const rangeInput = modal.querySelector('#screenshot-range-input');
            const metaEl = modal.querySelector('#screenshot-range-meta');
            const pickBtn = modal.querySelector('#screenshot-pick-range-btn');
            const headersChk = modal.querySelector('#screenshot-opt-headers');
            const gridChk = modal.querySelector('#screenshot-opt-grid');
            const chartsChk = modal.querySelector('#screenshot-opt-charts');
            if (chartsChk) {
                chartsChk.checked = this.screenshotIncludeCharts !== false;
                chartsChk.onchange = () => {
                    this.screenshotIncludeCharts = Boolean(chartsChk.checked);
                };
            }
            const themeChk = modal.querySelector('#screenshot-opt-theme');
            if (themeChk) {
                themeChk.checked = this.screenshotIncludeTheme !== false;
                themeChk.onchange = () => {
                    this.screenshotIncludeTheme = Boolean(themeChk.checked);
                };
            }
            const closeBtn = modal.querySelector('#screenshot-modal-close');
            const cancelBtn = modal.querySelector('#screenshot-btn-cancel');
            const exportBtn = modal.querySelector('#screenshot-btn-export');

            const sel = this.selection || { r0: 0, r1: 0, c0: 0, c1: 0 };
            const selA1 = formatA1(sel.r0, sel.c0, sel.r1, sel.c1);
            if (rangeInput) {
                rangeInput.value = selA1;
            }

            const updateMeta = () => {
                if (!rangeInput || !metaEl) return false;
                const raw = rangeInput.value.trim();
                const resolved = this.resolveScreenshotRange('custom', raw, this.getActiveSheet());
                if (!resolved) {
                    metaEl.classList.add('is-error');
                    metaEl.textContent = this.t('screenshotInvalidRange');
                    if (exportBtn) exportBtn.disabled = true;
                    return false;
                }
                const rows = resolved.r1 - resolved.r0 + 1;
                const cols = resolved.c1 - resolved.c0 + 1;
                const normA1 = formatA1(resolved.r0, resolved.c0, resolved.r1, resolved.c1);
                metaEl.classList.remove('is-error');
                metaEl.textContent = this.t('screenshotSelectedMeta', { range: normA1, rows, cols });
                if (exportBtn) exportBtn.disabled = false;
                return true;
            };
            modal._updateScreenshotMeta = updateMeta;
            updateMeta();

            const triggerExport = () => {
                if (!updateMeta()) return;
                const ok = this.exportCanvasScreenshot({
                    mode: 'custom',
                    range: rangeInput.value.trim(),
                    includeHeaders: Boolean(headersChk?.checked),
                    includeGrid: gridChk ? Boolean(gridChk.checked) : true,
                    includeCharts: chartsChk ? Boolean(chartsChk.checked) : (this.screenshotIncludeCharts !== false),
                    includeTheme: themeChk ? Boolean(themeChk.checked) : (this.screenshotIncludeTheme !== false)
                });
                if (ok) {
                    this.closeCustomScreenshotModal();
                }
            };

            if (rangeInput) {
                rangeInput.oninput = () => updateMeta();
                rangeInput.onkeydown = (e) => {
                    if (e.key === 'Enter') {
                        e.preventDefault();
                        triggerExport();
                    } else if (e.key === 'Escape') {
                        e.preventDefault();
                        this.closeCustomScreenshotModal();
                    }
                };
                setTimeout(() => {
                    rangeInput.focus();
                    rangeInput.select();
                }, 0);
            }

            if (pickBtn) {
                pickBtn.onclick = (e) => {
                    e.stopPropagation();
                    this.startScreenshotRangePick();
                };
            }
            if (closeBtn) closeBtn.onclick = () => this.closeCustomScreenshotModal();
            if (cancelBtn) cancelBtn.onclick = () => this.closeCustomScreenshotModal();
            if (exportBtn) exportBtn.onclick = () => triggerExport();
        }

        closeCustomScreenshotModal() {
            this._screenshotPickingRange = false;
            const modal = this.container?.querySelector('#odinsheet-screenshot-modal');
            if (modal) modal.style.display = 'none';
            const banner = this.container?.querySelector('#odinsheet-screenshot-pick-banner');
            if (banner) banner.style.display = 'none';
            if (this.canvas) this.canvas.style.cursor = 'cell';
            if (this.stage) this.stage.style.cursor = '';
        }

        startScreenshotRangePick() {
            const modal = this.container?.querySelector('#odinsheet-screenshot-modal');
            const banner = this.container?.querySelector('#odinsheet-screenshot-pick-banner');
            if (!modal || !banner) return;

            this._screenshotPickingRange = true;
            this.updateModalsI18n();
            modal.style.display = 'none';
            banner.style.display = 'inline-flex';
            this._updateScreenshotPickBannerRange();

            if (this.canvas) this.canvas.style.cursor = 'crosshair';
            if (this.stage) this.stage.style.cursor = 'crosshair';

            const cancelBtn = banner.querySelector('#screenshot-pick-cancel-btn');
            if (cancelBtn) {
                cancelBtn.onclick = (e) => {
                    e.stopPropagation();
                    this.finishScreenshotRangePick(false);
                };
            }
        }

        _updateScreenshotPickBannerRange(coordStr = null) {
            const liveEl = this.container?.querySelector('#screenshot-pick-live-range');
            if (!liveEl) return;
            const text = coordStr || (this.selection
                ? formatA1(this.selection.r0, this.selection.c0, this.selection.r1, this.selection.c1)
                : 'A1');
            liveEl.textContent = text;
        }

        finishScreenshotRangePick(applySelection = true) {
            if (!this._screenshotPickingRange) return;
            this._screenshotPickingRange = false;

            const banner = this.container?.querySelector('#odinsheet-screenshot-pick-banner');
            if (banner) banner.style.display = 'none';
            if (this.canvas) this.canvas.style.cursor = 'cell';
            if (this.stage) this.stage.style.cursor = '';

            const modal = this.container?.querySelector('#odinsheet-screenshot-modal');
            if (!modal) return;
            modal.style.display = 'flex';

            const rangeInput = modal.querySelector('#screenshot-range-input');
            if (applySelection && rangeInput && this.selection) {
                rangeInput.value = formatA1(this.selection.r0, this.selection.c0, this.selection.r1, this.selection.c1);
            }
            if (typeof modal._updateScreenshotMeta === 'function') {
                modal._updateScreenshotMeta();
            }
            if (rangeInput) {
                rangeInput.focus();
            }
        }

        // --- 打印预览与矢量分页打印 ---
        _getPrintSettings() {
            if (!this._printSettings) {
                this._printSettings = {
                    scope: 'used-bounds',
                    customRange: '',
                    paperSize: 'A4',
                    orientation: 'portrait',
                    marginPreset: 'normal',
                    scaleMode: 'actual',
                    customScalePercent: 100,
                    pagesMode: 'all',
                    pagesExpr: '',
                    includeGrid: true,
                    includeHeaders: false,
                    includeCharts: true,
                    includeTheme: true,
                    includeTitle: false,
                    repeatHeader: true
                };
            }
            return this._printSettings;
        }

        _getPaperMetrics(paperSize = 'A4', orientation = 'portrait', marginPreset = 'normal') {
            const isLetter = String(paperSize).toLowerCase() === 'letter';
            const baseW = isLetter ? 816 : 794;
            const baseH = isLetter ? 1056 : 1123;
            const width = orientation === 'landscape' ? baseH : baseW;
            const height = orientation === 'landscape' ? baseW : baseH;
            const marginMap = {
                narrow: { mm: '5mm', px: 19 },
                normal: { mm: '10mm', px: 38 },
                wide: { mm: '18mm', px: 68 }
            };
            const m = marginMap[marginPreset] || marginMap.normal;
            return {
                width,
                height,
                marginPx: m.px,
                marginCss: m.mm,
                printableWidth: width - m.px * 2,
                printableHeight: height - m.px * 2,
                cssPageSize: `${isLetter ? 'Letter' : 'A4'} ${orientation === 'landscape' ? 'landscape' : 'portrait'}`
            };
        }

        parsePrintPageSelection(expr, totalPages) {
            const total = Math.max(0, Math.floor(Number(totalPages) || 0));
            if (total === 0) return { valid: true, pages: [] };
            const raw = String(expr || '').trim();
            if (!raw) {
                return { valid: true, pages: Array.from({ length: total }, (_, i) => i + 1) };
            }
            const normalized = raw.replace(/[，、；;]/g, ',').replace(/[–—~～]/g, '-');
            const tokens = normalized.split(',').map(s => s.trim()).filter(Boolean);
            if (tokens.length === 0) return { valid: false, pages: [] };

            const picked = new Set();
            for (const tok of tokens) {
                if (/^\d+$/.test(tok)) {
                    const n = parseInt(tok, 10);
                    if (n < 1 || n > total) return { valid: false, pages: [] };
                    picked.add(n);
                } else if (/^\d+\s*-\s*\d+$/.test(tok)) {
                    const [aStr, bStr] = tok.split('-').map(s => s.trim());
                    const a = parseInt(aStr, 10);
                    const b = parseInt(bStr, 10);
                    if (a < 1 || b < 1 || a > total || b > total) return { valid: false, pages: [] };
                    const lo = Math.min(a, b);
                    const hi = Math.max(a, b);
                    for (let p = lo; p <= hi; p++) picked.add(p);
                } else {
                    return { valid: false, pages: [] };
                }
            }
            const pages = Array.from(picked).sort((a, b) => a - b);
            return { valid: pages.length > 0, pages };
        }

        formatPrintPageSelection(pageNums, totalPages) {
            const sorted = Array.from(new Set((pageNums || []).filter(n => n >= 1 && n <= totalPages))).sort((a, b) => a - b);
            if (sorted.length === 0) return '';
            const ranges = [];
            let start = sorted[0], prev = sorted[0];
            for (let i = 1; i < sorted.length; i++) {
                if (sorted[i] === prev + 1) {
                    prev = sorted[i];
                } else {
                    ranges.push(start === prev ? `${start}` : `${start}-${prev}`);
                    start = prev = sorted[i];
                }
            }
            ranges.push(start === prev ? `${start}` : `${start}-${prev}`);
            return ranges.join(', ');
        }

        _collectSheetChartImages(sheet) {
            const results = [];
            if (!this.chartHostLayer || !sheet || sheet !== this.getActiveSheet()) return results;
            const sheetChartIds = Array.isArray(sheet.chart)
                ? new Set(sheet.chart.map(e => e?.chart_id ? `${e.chart_id}_c` : '').filter(Boolean))
                : null;
            const hosts = this.chartHostLayer.querySelectorAll('.agent-chart-host');
            hosts.forEach(host => {
                if (sheetChartIds && sheetChartIds.size > 0 && !sheetChartIds.has(host.id)) return;
                const style = window.getComputedStyle(host);
                if (style.display === 'none' || style.visibility === 'hidden') return;
                const chartCanvases = host.querySelectorAll('.odin-chart-content canvas');
                if (!chartCanvases || chartCanvases.length === 0) return;

                const w = Math.round(parseFloat(host.style.width) || host.offsetWidth || 0);
                const h = Math.round(parseFloat(host.style.height) || host.offsetHeight || 0);
                if (w <= 0 || h <= 0) return;

                try {
                    const dpr = Math.min(window.devicePixelRatio || 2, 2);
                    const tmp = document.createElement('canvas');
                    tmp.width = Math.max(1, Math.round(w * dpr));
                    tmp.height = Math.max(1, Math.round(h * dpr));
                    const ctx = tmp.getContext('2d');
                    if (!ctx) return;
                    const chartBg = (style.backgroundColor && style.backgroundColor !== 'rgba(0, 0, 0, 0)' && style.backgroundColor !== 'transparent')
                        ? style.backgroundColor
                        : '#ffffff';
                    ctx.fillStyle = chartBg;
                    ctx.fillRect(0, 0, tmp.width, tmp.height);
                    chartCanvases.forEach(cCanvas => {
                        try {
                            ctx.drawImage(cCanvas, 0, 0, tmp.width, tmp.height);
                        } catch (_) {}
                    });
                    results.push({
                        src: tmp.toDataURL('image/png'),
                        width: w,
                        height: h
                    });
                } catch (_) {}
            });
            return results;
        }

        resolvePrintRange(settings = this._getPrintSettings(), sheet = this.getActiveSheet()) {
            if (!sheet) return null;
            const scope = settings.scope || 'used-bounds';
            if (scope === 'selection') {
                const sel = this.selection || { r0: 0, r1: 0, c0: 0, c1: 0 };
                return {
                    sheet,
                    r0: Math.max(0, Math.min(sel.r0, sel.r1)),
                    r1: Math.min(sheet.rowCount - 1, Math.max(sel.r0, sel.r1)),
                    c0: Math.max(0, Math.min(sel.c0, sel.c1)),
                    c1: Math.min(sheet.colCount - 1, Math.max(sel.c0, sel.c1))
                };
            }
            if (scope === 'custom') {
                return this.resolveScreenshotRange('custom', settings.customRange || '', sheet, { includeCharts: false });
            }
            // 打印表格主体仅按单元格/合并/边框计算边界，图表单独附在下方，避免拉出大片空白列
            return this.resolveScreenshotRange(scope, null, sheet, { includeCharts: false });
        }

        buildPrintMarkup(sheet, range, settings = this._getPrintSettings(), chartImages = []) {
            if (!sheet) return { html: '', pages: [], pageCount: 0, empty: true, scale: 1, paperBg: '#ffffff', headerBg: '#f4f5f8', gridColor: '#d4d4d4' };
            const esc = (str) => {
                if (typeof core?.escapeHtml === 'function') return core.escapeHtml(str);
                return String(str ?? '')
                    .replace(/&/g, '&amp;')
                    .replace(/</g, '&lt;')
                    .replace(/>/g, '&gt;')
                    .replace(/"/g, '&quot;');
            };

            const metrics = this._getPaperMetrics(settings.paperSize, settings.orientation, settings.marginPreset);
            const includeGrid = settings.includeGrid !== false;
            const includeHeaders = Boolean(settings.includeHeaders);
            const includeTheme = settings.includeTheme !== false;
            const includeTitle = Boolean(settings.includeTitle);
            const repeatHeader = settings.repeatHeader !== false;
            const scaleMode = settings.scaleMode || 'actual';
            const customScalePct = Math.max(25, Math.min(200, Number(settings.customScalePercent) || 100));
            const themeTint = includeTheme ? (settings.themeTint || this._getActiveThemeTint()) : null;
            const paperBg = themeTint ? this._blendMultiplyColor('#ffffff', themeTint) : '#ffffff';
            const headerBg = themeTint ? this._blendMultiplyColor('#f4f5f8', themeTint) : '#f4f5f8';
            const gridColor = themeTint ? this._blendMultiplyColor('#d4d4d4', themeTint) : '#d4d4d4';

            const hasRange = Boolean(range && range.r0 <= range.r1 && range.c0 <= range.c1);
            const visibleRows = [];
            if (hasRange) {
                for (let r = range.r0; r <= range.r1; r++) {
                    if (sheet.getRowHeight(r) > 0) visibleRows.push(r);
                }
            }
            const hasTableContent = visibleRows.length > 0;
            const hasCharts = Array.isArray(chartImages) && chartImages.length > 0;
            if (!hasTableContent && !hasCharts) {
                return { html: '', pages: [], pageCount: 0, empty: true, scale: 1, paperBg, headerBg, gridColor };
            }

            const titleBlockH = includeTitle ? 30 : 0;
            // 留出保守余量，防止 Chrome/Safari 系统打印因亚像素字形高度导致末行溢出多出空白页
            const safePrintableH = Math.max(120, metrics.printableHeight - 22);
            const safePrintableW = Math.max(120, metrics.printableWidth - 10);

            const colWidthMap = new Map();
            let rawTableW = includeHeaders ? HEADER_COL_WIDTH : 0;
            if (hasTableContent) {
                for (let c = range.c0; c <= range.c1; c++) {
                    const w = Math.max(20, sheet.getColWidth(c));
                    colWidthMap.set(c, w);
                    rawTableW += w;
                }
            }

            // 精确估算一行在指定缩放比下的真实 DOM 渲染高度 (包含字号、内边距、边框与自动换行行数)
            const computeRenderedRowH = (r, sc) => {
                const baseH = Math.max(16, sheet.getRowHeight(r)) * sc;
                const padY = Math.max(1, Math.round(1 * sc * 10) / 10);
                let maxContentH = baseH;
                for (let c = range.c0; c <= range.c1; c++) {
                    const cell = sheet.getCell(r, c);
                    if (!cell) continue;
                    const fs = Math.max(8, Math.round(((cell.fs ? Number(cell.fs) : 13) * sc) * 10) / 10);
                    const singleLineH = Math.ceil(fs * 1.18) + padY * 2 + 2;
                    if (cell.tb == 1 || cell.tb === '1' || cell.tb === 'wrap') {
                        const rawTxt = cell.m !== undefined ? String(cell.m) : (cell.v !== null && cell.v !== undefined ? String(cell.v) : '');
                        const cw = Math.max(16, (colWidthMap.get(c) || 73) * sc - 8);
                        const approxCharsPerLine = Math.max(1, Math.floor(cw / Math.max(6, fs * 0.72)));
                        let lines = 0;
                        String(rawTxt).split('\n').forEach(seg => {
                            lines += Math.max(1, Math.ceil(seg.length / approxCharsPerLine));
                        });
                        const wrapH = Math.ceil(lines * fs * 1.22) + padY * 2 + 3;
                        if (wrapH > maxContentH) maxContentH = wrapH;
                    } else if (singleLineH > maxContentH) {
                        maxContentH = singleLineH;
                    }
                }
                // 即使整行空白，td 内 &nbsp; 也按 13px*sc 行高占位，必须计入
                const emptyLineH = Math.ceil(Math.max(8, 13 * sc) * 1.18) + padY * 2 + 2;
                return Math.ceil(Math.max(maxContentH, emptyLineH));
            };

            let scale = 1;
            if (hasTableContent) {
                if (scaleMode === 'custom-scale') {
                    scale = customScalePct / 100;
                } else if (scaleMode === 'fit-width' && rawTableW > safePrintableW) {
                    scale = Math.max(0.25, safePrintableW / rawTableW);
                } else if (scaleMode === 'fit-page') {
                    const sx = rawTableW > safePrintableW ? (safePrintableW / rawTableW) : 1;
                    const estRawH = (includeHeaders ? HEADER_ROW_HEIGHT : 0) + visibleRows.reduce((s, r) => s + computeRenderedRowH(r, 1), 0);
                    const availH = Math.max(80, safePrintableH - titleBlockH);
                    const sy = estRawH > availH ? (availH / estRawH) : 1;
                    scale = Math.max(0.2, Math.min(1, sx, sy));
                }
            }

            const borderMap = new Map();
            if (hasTableContent && Array.isArray(sheet.config?.borderInfo)) {
                const { r0, r1, c0, c1 } = range;
                const setSide = (r, c, side, cssVal) => {
                    const k = `${r}_${c}`;
                    let rec = borderMap.get(k);
                    if (!rec) { rec = {}; borderMap.set(k, rec); }
                    rec[side] = cssVal;
                };
                sheet.config.borderInfo.forEach(bInfo => {
                    if (!bInfo || !bInfo.range || bInfo.borderType === 'none') return;
                    const bColor = bInfo.color || '#000000';
                    const bType = bInfo.borderType || 'all';
                    const bW = (bInfo.style === '2' || bInfo.style === 'thick' || bInfo.style === 'medium' || bType === 'thick-outer') ? '2px' : '1px';
                    const bStyle = (bInfo.style === '3' || bInfo.style === 'dashed') ? 'dashed' : ((bInfo.style === '4' || bInfo.style === 'dotted') ? 'dotted' : 'solid');
                    const cssVal = `${bW} ${bStyle} ${bColor}`;
                    const bRanges = Array.isArray(bInfo.range) ? bInfo.range : [bInfo.range];
                    bRanges.forEach(rng => {
                        const rr0 = rng.row ? rng.row[0] : rng.r0;
                        const rr1 = rng.row ? rng.row[1] : rng.r1;
                        const cc0 = rng.column ? rng.column[0] : rng.c0;
                        const cc1 = rng.column ? rng.column[1] : rng.c1;
                        const bMinR = Math.min(rr0, rr1), bMaxR = Math.max(rr0, rr1);
                        const bMinC = Math.min(cc0, cc1), bMaxC = Math.max(cc0, cc1);
                        if (bMaxR < r0 || bMinR > r1 || bMaxC < c0 || bMinC > c1) return;
                        const sr = Math.max(r0, bMinR), er = Math.min(r1, bMaxR);
                        const sc = Math.max(c0, bMinC), ec = Math.min(c1, bMaxC);
                        if (bType === 'all') {
                            for (let r = sr; r <= er; r++) {
                                for (let c = sc; c <= ec; c++) {
                                    setSide(r, c, 'top', cssVal);
                                    setSide(r, c, 'bottom', cssVal);
                                    setSide(r, c, 'left', cssVal);
                                    setSide(r, c, 'right', cssVal);
                                }
                            }
                        } else if (bType === 'outer' || bType === 'thick-outer') {
                            if (bMinR >= r0 && bMinR <= r1) for (let c = sc; c <= ec; c++) setSide(bMinR, c, 'top', cssVal);
                            if (bMaxR >= r0 && bMaxR <= r1) for (let c = sc; c <= ec; c++) setSide(bMaxR, c, 'bottom', cssVal);
                            if (bMinC >= c0 && bMinC <= c1) for (let r = sr; r <= er; r++) setSide(r, bMinC, 'left', cssVal);
                            if (bMaxC >= c0 && bMaxC <= c1) for (let r = sr; r <= er; r++) setSide(r, bMaxC, 'right', cssVal);
                        } else if (bType === 'top' && bMinR >= r0 && bMinR <= r1) {
                            for (let c = sc; c <= ec; c++) setSide(bMinR, c, 'top', cssVal);
                        } else if (bType === 'bottom' && bMaxR >= r0 && bMaxR <= r1) {
                            for (let c = sc; c <= ec; c++) setSide(bMaxR, c, 'bottom', cssVal);
                        } else if (bType === 'left' && bMinC >= c0 && bMinC <= c1) {
                            for (let r = sr; r <= er; r++) setSide(r, bMinC, 'left', cssVal);
                        } else if (bType === 'right' && bMaxC >= c0 && bMaxC <= c1) {
                            for (let r = sr; r <= er; r++) setSide(r, bMaxC, 'right', cssVal);
                        }
                    });
                });
            }

            const merges = sheet.config?.merge || {};
            const scaledHeaderW = Math.round(HEADER_COL_WIDTH * scale * 10) / 10;
            const scaledHeaderH = Math.round(HEADER_ROW_HEIGHT * scale * 10) / 10;

            // 判断首行是否可作为多页重复表头 (未向下跨行合并)
            let canRepeatFirstRow = false;
            if (hasTableContent && repeatHeader && visibleRows.length > 1) {
                const firstR = visibleRows[0];
                let spansDown = false;
                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    if (m && m.r <= firstR && (m.r + (m.rs || 1) - 1) > firstR && m.c <= range.c1 && (m.c + (m.cs || 1) - 1) >= range.c0) {
                        spansDown = true;
                        break;
                    }
                }
                canRepeatFirstRow = !spansDown;
            }

            const colChunks = [];
            if (hasTableContent) {
                const scaledTotalW = rawTableW * scale;
                if ((scaleMode === 'actual' || scaleMode === 'custom-scale') && scaledTotalW > safePrintableW) {
                    let curStart = range.c0;
                    let curW = includeHeaders ? scaledHeaderW : 0;
                    for (let c = range.c0; c <= range.c1; c++) {
                        const cw = colWidthMap.get(c) * scale;
                        if (c > curStart && curW + cw > safePrintableW) {
                            colChunks.push({ c0: curStart, c1: c - 1 });
                            curStart = c;
                            curW = (includeHeaders ? scaledHeaderW : 0) + cw;
                        } else {
                            curW += cw;
                        }
                    }
                    colChunks.push({ c0: curStart, c1: range.c1 });
                } else {
                    colChunks.push({ c0: range.c0, c1: range.c1 });
                }
            }

            // 按估算 DOM 渲染行高纵向切片，保持预览页数与系统打印一致
            const rowHeightCache = new Map();
            const getRenderedRowH = (r) => {
                if (!rowHeightCache.has(r)) rowHeightCache.set(r, computeRenderedRowH(r, scale));
                return rowHeightCache.get(r);
            };
            const renderedHeaderH = includeHeaders ? Math.ceil(Math.max(scaledHeaderH, 11 * scale * 1.2 + 4)) : 0;

            const rowChunks = [];
            if (hasTableContent) {
                if (scaleMode === 'fit-page') {
                    const totalEstH = titleBlockH + renderedHeaderH + visibleRows.reduce((s, r) => s + getRenderedRowH(r), 0);
                    rowChunks.push({ rows: visibleRows.slice(), usedH: totalEstH });
                } else {
                    const firstR = visibleRows[0];
                    const firstRowH = getRenderedRowH(firstR);
                    const dataStartIdx = canRepeatFirstRow ? 1 : 0;

                    let chunkRows = canRepeatFirstRow ? [firstR] : [];
                    let chunkIdx = 0;
                    let curH = (chunkIdx === 0 ? titleBlockH : 0) + renderedHeaderH + (canRepeatFirstRow ? firstRowH : 0);

                    for (let i = dataStartIdx; i < visibleRows.length; i++) {
                        const r = visibleRows[i];
                        const rh = getRenderedRowH(r);
                        const minRowsInChunk = canRepeatFirstRow ? 1 : 0;
                        if (chunkRows.length > minRowsInChunk && curH + rh > safePrintableH) {
                            rowChunks.push({ rows: chunkRows, usedH: curH });
                            chunkIdx++;
                            chunkRows = canRepeatFirstRow ? [firstR, r] : [r];
                            curH = renderedHeaderH + (canRepeatFirstRow ? firstRowH : 0) + rh;
                        } else {
                            chunkRows.push(r);
                            curH += rh;
                        }
                    }
                    if (chunkRows.length > 0) {
                        rowChunks.push({ rows: chunkRows, usedH: curH });
                    }
                }
            }

            const renderTableSlice = (sliceRows, sc0, sc1, isSliceHasRepeatHeader) => {
                const sliceMergeSpanMap = new Map();
                const sliceMergedSkip = new Set();

                for (const key of Object.keys(merges)) {
                    const m = merges[key];
                    if (!m) continue;
                    const mMaxR = m.r + (m.rs || 1) - 1;
                    const mMaxC = m.c + (m.cs || 1) - 1;
                    if (mMaxC < sc0 || m.c > sc1) continue;
                    const coveredRows = sliceRows.filter(rr => rr >= m.r && rr <= mMaxR);
                    if (coveredRows.length === 0) continue;
                    const mc0 = Math.max(sc0, m.c);
                    const mc1 = Math.min(sc1, mMaxC);
                    const anchorR = coveredRows[0];
                    sliceMergeSpanMap.set(`${anchorR}_${mc0}`, {
                        rowspan: coveredRows.length,
                        colspan: mc1 - mc0 + 1,
                        masterR: m.r,
                        masterC: m.c
                    });
                    for (const rr of coveredRows) {
                        for (let cc = mc0; cc <= mc1; cc++) {
                            if (rr !== anchorR || cc !== mc0) {
                                sliceMergedSkip.add(`${rr}_${cc}`);
                            }
                        }
                    }
                }

                let sliceW = includeHeaders ? scaledHeaderW : 0;
                const colgroup = ['<colgroup>'];
                if (includeHeaders) colgroup.push(`<col style="width:${scaledHeaderW}px;">`);
                for (let c = sc0; c <= sc1; c++) {
                    const w = Math.round(colWidthMap.get(c) * scale * 10) / 10;
                    sliceW += w;
                    colgroup.push(`<col style="width:${w}px;">`);
                }
                colgroup.push('</colgroup>');
                sliceW = Math.round(sliceW * 10) / 10;

                const renderRow = (r) => {
                    const rowH = getRenderedRowH(r);
                    const tds = [];
                    if (includeHeaders) {
                        const hFs = Math.max(8, Math.round(11 * scale * 10) / 10);
                        tds.push(`<th class="odin-print-rh" style="height:${rowH}px;font-size:${hFs}px;background-color:${headerBg};border-color:${gridColor};">${r + 1}</th>`);
                    }
                    for (let c = sc0; c <= sc1; c++) {
                        const key = `${r}_${c}`;
                        if (sliceMergedSkip.has(key)) continue;
                        const span = sliceMergeSpanMap.get(key);
                        const cell = span ? sheet.getCell(span.masterR, span.masterC) : sheet.getCell(r, c);
                        const condFmt = this._evaluateCondFormat(sheet, span ? span.masterR : r, span ? span.masterC : c, cell);
                        const rawBg = condFmt?.bgColor || cell?.bg || '';
                        const bg = themeTint ? this._blendMultiplyColor(rawBg || '#ffffff', themeTint) : rawBg;
                        const fc = condFmt?.textColor || cell?.fc || (cell?.link ? '#1a73e8' : '#000000');
                        const fs = Math.max(8, Math.round(((cell?.fs ? Number(cell.fs) : 13) * scale) * 10) / 10);
                        const safeFontFamily = cell?.ff
                            ? esc(String(cell.ff).replace(/"/g, "'"))
                            : "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
                        const padX = Math.max(2, Math.round(5 * scale * 10) / 10);
                        const padY = Math.max(1, Math.round(1 * scale * 10) / 10);

                        const styles = [
                            `height:${rowH}px`,
                            `font-size:${fs}px`,
                            `line-height:1.15`,
                            `font-family:${safeFontFamily}`,
                            `color:${fc}`,
                            `padding:${padY}px ${padX}px`
                        ];
                        if (bg) styles.push(`background-color:${bg}`);
                        if (cell?.bl) styles.push('font-weight:700');
                        if (cell?.it) styles.push('font-style:italic');
                        const decos = [];
                        if (cell?.un || cell?.link) decos.push('underline');
                        if (cell?.cl) decos.push('line-through');
                        if (decos.length > 0) styles.push(`text-decoration:${decos.join(' ')}`);

                        const isRightAuto = Boolean(span && typeof cell?.v === 'number' && cell?.ht === undefined);
                        if (cell?.ht === '0' || cell?.ht === 0 || cell?.ht === 'center') styles.push('text-align:center');
                        else if (cell?.ht === '2' || cell?.ht === 2 || cell?.ht === 'right' || isRightAuto) styles.push('text-align:right');
                        else styles.push('text-align:left');

                        if (cell?.vt === '1' || cell?.vt === 1 || cell?.vt === 'top') styles.push('vertical-align:top');
                        else if (cell?.vt === '2' || cell?.vt === 2 || cell?.vt === 'bottom') styles.push('vertical-align:bottom');
                        else styles.push('vertical-align:middle');

                        if (cell?.tb == 1 || cell?.tb === '1' || cell?.tb === 'wrap') {
                            styles.push('white-space:pre-wrap;word-break:break-word');
                        } else {
                            styles.push('white-space:nowrap;overflow:hidden;text-overflow:clip');
                        }

                        if (includeGrid) {
                            styles.push(`border:1px solid ${gridColor}`);
                        }
                        const bRec = borderMap.get(key);
                        if (bRec) {
                            if (bRec.top) styles.push(`border-top:${bRec.top}`);
                            if (bRec.right) styles.push(`border-right:${bRec.right}`);
                            if (bRec.bottom) styles.push(`border-bottom:${bRec.bottom}`);
                            if (bRec.left) styles.push(`border-left:${bRec.left}`);
                        }

                        const attrs = [];
                        if (span && span.rowspan > 1) attrs.push(`rowspan="${span.rowspan}"`);
                        if (span && span.colspan > 1) attrs.push(`colspan="${span.colspan}"`);

                        const rawText = cell
                            ? (cell.m !== undefined ? String(cell.m) : (cell.v !== null && cell.v !== undefined ? String(cell.v) : ''))
                            : '';
                        const contentHtml = rawText ? esc(rawText) : '&nbsp;';
                        tds.push(`<td ${attrs.join(' ')} style="${styles.join(';')}">${contentHtml}</td>`);
                    }
                    return `<tr>${tds.join('')}</tr>`;
                };

                const theadRows = [];
                if (includeHeaders) {
                    const hFs = Math.max(8, Math.round(11 * scale * 10) / 10);
                    const ths = [`<th class="odin-print-corner" style="height:${scaledHeaderH}px;font-size:${hFs}px;background-color:${headerBg};border-color:${gridColor};"></th>`];
                    for (let c = sc0; c <= sc1; c++) {
                        ths.push(`<th class="odin-print-ch" style="height:${scaledHeaderH}px;font-size:${hFs}px;background-color:${headerBg};border-color:${gridColor};">${colIdxToLetter(c)}</th>`);
                    }
                    theadRows.push(`<tr>${ths.join('')}</tr>`);
                }

                let bodyStart = 0;
                if (isSliceHasRepeatHeader && sliceRows.length > 0) {
                    theadRows.push(renderRow(sliceRows[0]));
                    bodyStart = 1;
                }
                const tbodyRows = [];
                for (let i = bodyStart; i < sliceRows.length; i++) {
                    tbodyRows.push(renderRow(sliceRows[i]));
                }

                const tableClass = includeGrid ? 'odin-print-table has-grid' : 'odin-print-table';
                return (
                    `<table class="${tableClass}" style="width:${sliceW}px;background-color:${paperBg};">` +
                    colgroup.join('') +
                    (theadRows.length > 0 ? `<thead>${theadRows.join('')}</thead>` : '') +
                    `<tbody>${tbodyRows.join('')}</tbody>` +
                    `</table>`
                );
            };

            const pages = [];
            const titleHtml = includeTitle
                ? `<div class="odin-print-sheet-title">${esc(sheet.name || this.title || 'Sheet1')}</div>`
                : '';

            if (hasTableContent) {
                rowChunks.forEach((rChunk, rIdx) => {
                    colChunks.forEach((cChunk, cIdx) => {
                        const isFirstPage = (rIdx === 0 && cIdx === 0);
                        const sliceHtml = (isFirstPage ? titleHtml : '') +
                            renderTableSlice(rChunk.rows, cChunk.c0, cChunk.c1, canRepeatFirstRow);
                        const sliceA1 = formatA1(
                            rChunk.rows[0],
                            cChunk.c0,
                            rChunk.rows[rChunk.rows.length - 1],
                            cChunk.c1
                        );
                        pages.push({
                            html: sliceHtml,
                            usedH: rChunk.usedH,
                            rangeLabel: sliceA1
                        });
                    });
                });
            }

            if (hasCharts) {
                let curPage = pages.length > 0 ? pages[pages.length - 1] : null;
                chartImages.forEach((img, idx) => {
                    const dispW = Math.min(safePrintableW - 14, img.width || 520);
                    const ratio = (img.width > 0 && img.height > 0) ? (img.height / img.width) : 0.62;
                    const estH = Math.round(dispW * ratio) + 28;
                    const cardHtml = `<div class="odin-print-chart-card"><img src="${img.src}" alt="Chart" style="max-width:100%;height:auto;display:block;" /></div>`;

                    if (curPage && (curPage.usedH + estH <= safePrintableH || scaleMode === 'fit-page')) {
                        curPage.html += `<div class="odin-print-charts-wrap">${cardHtml}</div>`;
                        curPage.usedH += estH;
                    } else {
                        const newPage = {
                            html: (pages.length === 0 && idx === 0 ? titleHtml : '') + `<div class="odin-print-charts-wrap" style="margin-top:0;">${cardHtml}</div>`,
                            usedH: (pages.length === 0 && idx === 0 ? titleBlockH : 0) + estH,
                            rangeLabel: this.t('chart')
                        };
                        pages.push(newPage);
                        curPage = newPage;
                    }
                });
            }

            // 若用户指定了要打印的页码，仅输出选中的页面（预览仍保留全部 pages 供勾选切换）
            const pageSelection = (settings.pagesMode === 'custom')
                ? this.parsePrintPageSelection(settings.pagesExpr, pages.length)
                : { valid: true, pages: pages.map((_, i) => i + 1) };
            const selectedPageNumbers = pageSelection.valid ? pageSelection.pages : [];
            const selectedPages = selectedPageNumbers.map(num => pages[num - 1]).filter(Boolean);

            const combinedHtml = selectedPages.map((p, idx) => {
                const isLast = idx === selectedPages.length - 1;
                return `<section class="odin-print-page${isLast ? ' is-last' : ''}">${p.html}</section>`;
            }).join('');

            return {
                html: `<div class="odin-print-doc">${combinedHtml}</div>`,
                pages,
                pageCount: pages.length,
                selectedPageNumbers,
                selectedPageCount: selectedPages.length,
                pagesSelectionValid: pageSelection.valid,
                empty: pages.length === 0,
                scale,
                paperBg,
                headerBg,
                gridColor
            };
        }

        _getPrintDocumentCSS(cssPageSize = 'A4 portrait', paperBg = '#ffffff', headerBg = '#f4f5f8', gridColor = '#d4d4d4', marginCss = '10mm') {
            return `
                @page { size: ${cssPageSize}; margin: ${marginCss}; }
                * { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
                html, body { margin: 0; padding: 0; background: ${paperBg}; color: #000000; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; }
                .odin-print-doc { width: 100%; }
                .odin-print-page { width: 100%; page-break-after: always; break-after: page; }
                .odin-print-page.is-last { page-break-after: auto; break-after: auto; }
                .odin-print-sheet-title { font-size: 15px; font-weight: 700; color: #0f172a; margin: 0 0 10px 0; }
                .odin-print-table { border-collapse: collapse; table-layout: fixed; background: ${paperBg}; }
                .odin-print-table td, .odin-print-table th { line-height: 1.15; }
                .odin-print-table.has-grid td { border: 1px solid ${gridColor}; }
                .odin-print-table .odin-print-ch,
                .odin-print-table .odin-print-rh,
                .odin-print-table .odin-print-corner { background: ${headerBg}; color: #64748b; font-weight: 500; text-align: center; vertical-align: middle; border: 1px solid ${gridColor}; padding: 0 4px; }
                .odin-print-table tr { break-inside: avoid; page-break-inside: avoid; }
                .odin-print-charts-wrap { margin-top: 14px; display: flex; flex-direction: column; gap: 12px; }
                .odin-print-chart-card { border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px; background: #ffffff; break-inside: avoid; page-break-inside: avoid; max-width: 100%; }
            `;
        }

        buildPrintDocumentHTML(sheet, range, settings = this._getPrintSettings(), chartImages = []) {
            const metrics = this._getPaperMetrics(settings.paperSize, settings.orientation, settings.marginPreset);
            const built = this.buildPrintMarkup(sheet, range, settings, chartImages);
            const titleText = (typeof core?.escapeHtml === 'function')
                ? core.escapeHtml(sheet?.name || this.title || 'OdinSheet')
                : String(sheet?.name || this.title || 'OdinSheet');
            return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${titleText}</title><style>${this._getPrintDocumentCSS(metrics.cssPageSize, built.paperBg, built.headerBg, built.gridColor, metrics.marginCss)}</style></head><body>${built.html}</body></html>`;
        }

        openPrintPreviewModal() {
            this.closeAllModals();
            const overlay = this.container?.querySelector('#odinsheet-print-preview-overlay');
            if (!overlay) {
                window.print();
                return;
            }
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            this.updateModalsI18n();
            const settings = this._getPrintSettings();

            const scopeSelect = overlay.querySelector('#print-scope-select');
            const customWrap = overlay.querySelector('#print-custom-range-wrap');
            const customInput = overlay.querySelector('#print-custom-range-input');
            const paperSelect = overlay.querySelector('#print-paper-select');
            const orientPills = overlay.querySelectorAll('#print-orient-pills button');
            const marginPills = overlay.querySelectorAll('#print-margin-pills button');
            const scalePills = overlay.querySelectorAll('#print-scale-pills button');
            const scaleSlider = overlay.querySelector('#print-scale-slider');
            const scaleInput = overlay.querySelector('#print-scale-percent');
            const pagesPills = overlay.querySelectorAll('#print-pages-pills button');
            const pagesInputWrap = overlay.querySelector('#print-pages-input-wrap');
            const pagesInput = overlay.querySelector('#print-pages-input');
            const pagesError = overlay.querySelector('#print-pages-error');
            const gridChk = overlay.querySelector('#print-opt-grid');
            const headersChk = overlay.querySelector('#print-opt-headers');
            const chartsChk = overlay.querySelector('#print-opt-charts');
            const themeChk = overlay.querySelector('#print-opt-theme');
            const titleChk = overlay.querySelector('#print-opt-title');
            const repeatChk = overlay.querySelector('#print-opt-repeat');
            const cancelBtn = overlay.querySelector('#print-preview-cancel-btn');
            const execBtn = overlay.querySelector('#print-preview-exec-btn');
            const stageEl = overlay.querySelector('#print-preview-stage');
            const badgeEl = overlay.querySelector('#print-preview-meta-badge');

            // 预捕获当前工作表悬浮图表快照，预览与实际打印共用同一份高清图
            const cachedCharts = this._collectSheetChartImages(sheet);

            if (!settings.customRange) {
                const sel = this.selection || { r0: 0, r1: 0, c0: 0, c1: 0 };
                settings.customRange = formatA1(sel.r0, sel.c0, sel.r1, sel.c1);
            }
            if (scopeSelect) scopeSelect.value = settings.scope;
            if (customWrap) customWrap.style.display = settings.scope === 'custom' ? 'block' : 'none';
            if (customInput) customInput.value = settings.customRange;
            if (paperSelect) paperSelect.value = settings.paperSize;
            orientPills.forEach(b => b.classList.toggle('active', b.dataset.orient === settings.orientation));
            marginPills.forEach(b => b.classList.toggle('active', b.dataset.margin === (settings.marginPreset || 'normal')));
            scalePills.forEach(b => b.classList.toggle('active', b.dataset.scale === settings.scaleMode));
            pagesPills.forEach(b => b.classList.toggle('active', b.dataset.pagesMode === (settings.pagesMode || 'all')));
            if (pagesInputWrap) pagesInputWrap.style.display = settings.pagesMode === 'custom' ? 'block' : 'none';
            if (pagesInput) pagesInput.value = settings.pagesExpr || '';
            if (gridChk) gridChk.checked = settings.includeGrid;
            if (headersChk) headersChk.checked = settings.includeHeaders;
            if (chartsChk) chartsChk.checked = settings.includeCharts;
            if (themeChk) themeChk.checked = settings.includeTheme !== false;
            if (titleChk) titleChk.checked = settings.includeTitle;
            if (repeatChk) repeatChk.checked = settings.repeatHeader;

            if (!document.getElementById('odin-print-preview-inline-style')) {
                const st = document.createElement('style');
                st.id = 'odin-print-preview-inline-style';
                st.textContent = `
                    #odinsheet-print-preview-overlay .odin-print-doc { width: 100%; }
                    #odinsheet-print-preview-overlay .odin-print-sheet-title { font-size: 15px; font-weight: 700; color: #0f172a; margin: 0 0 10px 0; }
                    #odinsheet-print-preview-overlay .odin-print-table { border-collapse: collapse; table-layout: fixed; }
                    #odinsheet-print-preview-overlay .odin-print-table td,
                    #odinsheet-print-preview-overlay .odin-print-table th { line-height: 1.25; }
                    #odinsheet-print-preview-overlay .odin-print-table .odin-print-ch,
                    #odinsheet-print-preview-overlay .odin-print-table .odin-print-rh,
                    #odinsheet-print-preview-overlay .odin-print-table .odin-print-corner { color: #64748b; font-weight: 500; text-align: center; vertical-align: middle; border: 1px solid #d4d4d4; padding: 0 4px; }
                    #odinsheet-print-preview-overlay .odin-print-charts-wrap { margin-top: 14px; display: flex; flex-direction: column; gap: 12px; }
                    #odinsheet-print-preview-overlay .odin-print-chart-card { border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px; background: #ffffff; max-width: 100%; }
                `;
                document.head.appendChild(st);
            }

            const renderPreview = () => {
                const metrics = this._getPaperMetrics(settings.paperSize, settings.orientation, settings.marginPreset);
                const resolved = this.resolvePrintRange(settings, sheet);
                const activeCharts = settings.includeCharts ? cachedCharts : [];
                const targetSheet = resolved?.sheet || sheet;
                const built = this.buildPrintMarkup(targetSheet, resolved, settings, activeCharts);
                const scalePct = Math.round((built.scale || 1) * 100);

                if (scaleSlider && document.activeElement !== scaleSlider) {
                    scaleSlider.value = String(Math.max(25, Math.min(200, scalePct)));
                }
                if (scaleInput && document.activeElement !== scaleInput) {
                    scaleInput.value = String(scalePct);
                }
                if (pagesError) {
                    const showErr = settings.pagesMode === 'custom' && !built.empty && !built.pagesSelectionValid;
                    pagesError.style.display = showErr ? 'block' : 'none';
                }

                const selectedSet = new Set(built.selectedPageNumbers || []);

                if (stageEl) {
                    stageEl.innerHTML = '';
                    if (built.empty) {
                        const emptyPaper = document.createElement('div');
                        emptyPaper.className = 'odinsheet-print-paper is-empty';
                        emptyPaper.style.width = `${metrics.width}px`;
                        emptyPaper.style.height = `${metrics.height}px`;
                        emptyPaper.style.padding = `${metrics.marginPx}px`;
                        emptyPaper.style.background = built.paperBg || '#ffffff';
                        emptyPaper.textContent = this.t('printEmpty');
                        stageEl.appendChild(emptyPaper);
                    } else {
                        const total = built.pages.length;
                        built.pages.forEach((pageObj, idx) => {
                            const pageNum = idx + 1;
                            const isIncluded = selectedSet.has(pageNum);

                            const wrap = document.createElement('div');
                            wrap.className = `odinsheet-print-page-wrap${isIncluded ? '' : ' is-excluded'}`;

                            const paper = document.createElement('div');
                            paper.className = 'odinsheet-print-paper';
                            paper.style.width = `${metrics.width}px`;
                            paper.style.height = `${metrics.height}px`;
                            paper.style.padding = `${metrics.marginPx}px`;
                            paper.style.background = built.paperBg || '#ffffff';
                            paper.innerHTML = pageObj.html;

                            const label = document.createElement('label');
                            label.className = 'odinsheet-print-page-label';
                            const chk = document.createElement('input');
                            chk.type = 'checkbox';
                            chk.checked = isIncluded;
                            chk.onchange = () => {
                                const nextSet = new Set(built.selectedPageNumbers || []);
                                if (chk.checked) nextSet.add(pageNum);
                                else nextSet.delete(pageNum);
                                if (nextSet.size === total) {
                                    settings.pagesMode = 'all';
                                    settings.pagesExpr = '';
                                } else {
                                    settings.pagesMode = 'custom';
                                    settings.pagesExpr = this.formatPrintPageSelection(Array.from(nextSet), total);
                                }
                                pagesPills.forEach(b => b.classList.toggle('active', b.dataset.pagesMode === settings.pagesMode));
                                if (pagesInputWrap) pagesInputWrap.style.display = settings.pagesMode === 'custom' ? 'block' : 'none';
                                if (pagesInput) pagesInput.value = settings.pagesExpr;
                                renderPreview();
                            };

                            const rangeHint = pageObj.rangeLabel ? ` · ${pageObj.rangeLabel}` : '';
                            const skipTag = isIncluded ? '' : ` (${this.t('printPageSkipped')})`;
                            const spanTxt = document.createElement('span');
                            spanTxt.textContent = `${this.t('printPageLabel', { page: pageNum, total })}${rangeHint}${skipTag}`;

                            label.appendChild(chk);
                            label.appendChild(spanTxt);
                            wrap.appendChild(paper);
                            wrap.appendChild(label);
                            stageEl.appendChild(wrap);
                        });
                    }
                }
                if (badgeEl) {
                    const rangeLabel = resolved ? formatA1(resolved.r0, resolved.c0, resolved.r1, resolved.c1) : (activeCharts.length > 0 ? this.t('chart') : '-');
                    const total = built.pageCount || 0;
                    const selCount = built.selectedPageCount || 0;
                    const pagesTxt = (settings.pagesMode === 'custom' && selCount !== total)
                        ? this.t('printPagesSelected', { selected: selCount, total })
                        : this.t('printPagesTotal', { total });
                    badgeEl.textContent = `${targetSheet.name || 'Sheet1'} · ${rangeLabel} · ${scalePct}% · ${pagesTxt}`;
                }
                if (execBtn) {
                    execBtn.disabled = Boolean(built.empty || built.selectedPageCount === 0 || !built.pagesSelectionValid);
                }
            };

            if (scopeSelect) {
                scopeSelect.onchange = () => {
                    settings.scope = scopeSelect.value;
                    if (customWrap) customWrap.style.display = settings.scope === 'custom' ? 'block' : 'none';
                    renderPreview();
                };
            }
            if (customInput) {
                customInput.oninput = () => {
                    settings.customRange = customInput.value.trim();
                    renderPreview();
                };
            }
            if (paperSelect) {
                paperSelect.onchange = () => {
                    settings.paperSize = paperSelect.value;
                    renderPreview();
                };
            }
            orientPills.forEach(btn => {
                btn.onclick = () => {
                    settings.orientation = btn.dataset.orient || 'portrait';
                    orientPills.forEach(b => b.classList.toggle('active', b === btn));
                    renderPreview();
                };
            });
            marginPills.forEach(btn => {
                btn.onclick = () => {
                    settings.marginPreset = btn.dataset.margin || 'normal';
                    marginPills.forEach(b => b.classList.toggle('active', b === btn));
                    renderPreview();
                };
            });
            scalePills.forEach(btn => {
                btn.onclick = () => {
                    settings.scaleMode = btn.dataset.scale || 'actual';
                    if (settings.scaleMode === 'actual') settings.customScalePercent = 100;
                    scalePills.forEach(b => b.classList.toggle('active', b === btn));
                    renderPreview();
                };
            });
            const applyCustomScale = (rawPct) => {
                const clamped = Math.max(25, Math.min(200, Math.round(Number(rawPct) || 100)));
                settings.scaleMode = 'custom-scale';
                settings.customScalePercent = clamped;
                scalePills.forEach(b => b.classList.remove('active'));
                if (scaleSlider) scaleSlider.value = String(clamped);
                if (scaleInput) scaleInput.value = String(clamped);
                renderPreview();
            };
            if (scaleSlider) {
                scaleSlider.oninput = () => applyCustomScale(scaleSlider.value);
            }
            if (scaleInput) {
                scaleInput.onchange = () => applyCustomScale(scaleInput.value);
                scaleInput.onkeydown = (e) => {
                    if (e.key === 'Enter') {
                        e.preventDefault();
                        applyCustomScale(scaleInput.value);
                    }
                };
            }
            pagesPills.forEach(btn => {
                btn.onclick = () => {
                    settings.pagesMode = btn.dataset.pagesMode || 'all';
                    pagesPills.forEach(b => b.classList.toggle('active', b === btn));
                    if (pagesInputWrap) pagesInputWrap.style.display = settings.pagesMode === 'custom' ? 'block' : 'none';
                    if (settings.pagesMode === 'custom' && pagesInput) {
                        if (!settings.pagesExpr) {
                            const resolvedNow = this.resolvePrintRange(settings, sheet);
                            const builtNow = this.buildPrintMarkup(resolvedNow?.sheet || sheet, resolvedNow, { ...settings, pagesMode: 'all' }, settings.includeCharts ? cachedCharts : []);
                            settings.pagesExpr = builtNow.pageCount > 1 ? `1-${builtNow.pageCount}` : '1';
                            pagesInput.value = settings.pagesExpr;
                        }
                        setTimeout(() => pagesInput.focus(), 0);
                    }
                    renderPreview();
                };
            });
            if (pagesInput) {
                pagesInput.oninput = () => {
                    settings.pagesMode = 'custom';
                    settings.pagesExpr = pagesInput.value;
                    renderPreview();
                };
            }
            if (gridChk) gridChk.onchange = () => { settings.includeGrid = Boolean(gridChk.checked); renderPreview(); };
            if (headersChk) headersChk.onchange = () => { settings.includeHeaders = Boolean(headersChk.checked); renderPreview(); };
            if (chartsChk) chartsChk.onchange = () => { settings.includeCharts = Boolean(chartsChk.checked); renderPreview(); };
            if (themeChk) themeChk.onchange = () => { settings.includeTheme = Boolean(themeChk.checked); renderPreview(); };
            if (titleChk) titleChk.onchange = () => { settings.includeTitle = Boolean(titleChk.checked); renderPreview(); };
            if (repeatChk) repeatChk.onchange = () => { settings.repeatHeader = Boolean(repeatChk.checked); renderPreview(); };

            if (cancelBtn) cancelBtn.onclick = () => this.closePrintPreviewModal();
            if (execBtn) {
                execBtn.onclick = () => {
                    const resolved = this.resolvePrintRange(settings, sheet);
                    const activeCharts = settings.includeCharts ? cachedCharts : [];
                    const targetSheet = resolved?.sheet || sheet;
                    const docHtml = this.buildPrintDocumentHTML(targetSheet, resolved, settings, activeCharts);
                    this._executeIsolatedPrint(docHtml);
                };
            }

            overlay.style.display = 'flex';
            renderPreview();
        }

        closePrintPreviewModal() {
            const overlay = this.container?.querySelector('#odinsheet-print-preview-overlay');
            if (overlay) overlay.style.display = 'none';
        }

        _executeIsolatedPrint(docHtml) {
            const iframe = document.createElement('iframe');
            iframe.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden;';
            document.body.appendChild(iframe);

            let cleaned = false;
            const cleanup = () => {
                if (cleaned) return;
                cleaned = true;
                try { if (iframe.parentNode) iframe.parentNode.removeChild(iframe); } catch (_) {}
            };

            const doc = iframe.contentDocument || iframe.contentWindow?.document;
            if (!doc) {
                cleanup();
                window.print();
                return;
            }
            doc.open();
            doc.write(docHtml);
            doc.close();

            const runPrint = () => {
                try {
                    const win = iframe.contentWindow;
                    if (!win) { cleanup(); return; }
                    win.addEventListener('afterprint', cleanup, { once: true });
                    win.focus();
                    win.print();
                } catch (_) {
                    cleanup();
                }
                setTimeout(cleanup, 60000);
            };

            const imgs = Array.from(doc.querySelectorAll('img'));
            if (imgs.length === 0) {
                setTimeout(runPrint, 30);
            } else {
                let pending = imgs.length;
                const doneOne = () => {
                    pending--;
                    if (pending <= 0) setTimeout(runPrint, 30);
                };
                imgs.forEach(img => {
                    if (img.complete) doneOne();
                    else {
                        img.onload = doneOne;
                        img.onerror = doneOne;
                    }
                });
            }
        }

        applyNumberFormat(fmtStr, setting = {}) {
            const ctx = this._resolveRangeContext(setting);
            const sheet = ctx.sheet || this.getActiveSheet();
            if (!sheet) return;
            this.takeSnapshot();

            const ranges = ctx.ranges;
            for (const rng of ranges) {
                for (let r = rng.row[0]; r <= rng.row[1]; r++) {
                    for (let c = rng.column[0]; c <= rng.column[1]; c++) {
                        let cl = sheet.getCell(r, c);
                        if (!cl) {
                            sheet.setCell(r, c, { v: '', m: '' });
                            cl = sheet.getCell(r, c);
                        }
                        const val = cl.v;
                        const num = typeof val === 'number' ? val : (typeof val === 'string' && val.trim() !== '' ? Number(val) : NaN);
                        const isNum = Number.isFinite(num);
                        if (fmtStr === 'general' || fmtStr === 'General') {
                            cl.ct = { fa: 'General', t: isNum ? 'n' : 'g' };
                            cl.m = formatCellDisplay(val, cl.ct);
                        } else if (fmtStr === '@') {
                            cl.ct = { fa: '@', t: 's' };
                            cl.m = (val === null || val === undefined) ? '' : String(val);
                        } else if (fmtStr === 'yyyy-MM-dd' || fmtStr === 'hh:mm:ss' || /yyyy|mm|dd|hh/i.test(String(fmtStr))) {
                            cl.ct = { fa: fmtStr, t: 'd' };
                            cl.m = (val === null || val === undefined || val === '') ? '' : formatCellDisplay(val, cl.ct);
                        } else if (isNum) {
                            cl.ct = { fa: fmtStr, t: 'n' };
                            cl.m = formatCellDisplay(num, cl.ct);
                        } else {
                            cl.ct = { fa: fmtStr, t: 'g' };
                            cl.m = (val === null || val === undefined) ? '' : String(val);
                        }
                    }
                }
            }
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        jumpToAddress(addrStr) {
            const parsed = parseA1(addrStr);
            if (!parsed) return;
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            const r = Math.min(parsed.row[0], sheet.rowCount - 1);
            const c = Math.min(parsed.column[0], sheet.colCount - 1);

            this.selection.r0 = r;
            this.selection.c0 = c;
            this.selection.r1 = parsed.row[1] !== undefined ? Math.min(parsed.row[1], sheet.rowCount - 1) : r;
            this.selection.c1 = parsed.column[1] !== undefined ? Math.min(parsed.column[1], sheet.colCount - 1) : c;
            this.selection.activeR = r;
            this.selection.activeC = c;
            this.selections = [this.selection];

            this.scrollCellIntoView(r, c);
            this.render();
            this._onSelectionChange();
        }

        getCellValue(r, c, setting) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting);
            if (!sheet) return null;
            const cell = sheet.getCell(r, c);
            if (!cell) return null;
            if (setting && setting.type === 'm') return cell.m || '';
            return cell.v !== undefined ? cell.v : null;
        }

        setCellValue(r, c, value, setting) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting);
            if (!sheet) return false;
            const cell = sheet.setCell(r, c, value);
            if (cell && setting && typeof setting === 'object' && !Array.isArray(setting)) {
                if (typeof setting.link === 'string' && setting.link.trim()) {
                    cell.link = setting.link.trim();
                }
                if (typeof setting.linkTooltip === 'string' && setting.linkTooltip.trim()) {
                    cell.linkTooltip = setting.linkTooltip.trim();
                }
            }
            if (setting?.recompute !== false) {
                sheet.recomputeFormulas();
            }
            if (setting?.isRefresh !== false) {
                this.render();
                this._onSelectionChange();
            }
            if (this.hook?.cellUpdated) this.hook.cellUpdated(r, c, value);
            if (this.hook?.updated) this.hook.updated();
            return true;
        }

        _resolveRange(rawRange) {
            if (rawRange) {
                if (core?.normalizeRange) {
                    const norm = core.normalizeRange(Array.isArray(rawRange) ? rawRange[0] : rawRange);
                    if (norm) return norm;
                }
                let target = Array.isArray(rawRange) ? rawRange[0] : rawRange;
                if (target && typeof target === 'object' && !Array.isArray(target.row) && (target.range || target.cellrange)) {
                    target = target.range || target.cellrange;
                }
                if (typeof target === 'string') {
                    const parsed = parseA1(target);
                    if (parsed) return parsed;
                } else if (Array.isArray(target?.row) && Array.isArray(target?.column)) {
                    const r0 = Math.min(Number(target.row[0]), Number(target.row[1] ?? target.row[0]));
                    const r1 = Math.max(Number(target.row[0]), Number(target.row[1] ?? target.row[0]));
                    const c0 = Math.min(Number(target.column[0]), Number(target.column[1] ?? target.column[0]));
                    const c1 = Math.max(Number(target.column[0]), Number(target.column[1] ?? target.column[0]));
                    if (Number.isInteger(r0) && Number.isInteger(r1) && Number.isInteger(c0) && Number.isInteger(c1) && r0 >= 0 && c0 >= 0) {
                        return { row: [r0, r1], column: [c0, c1] };
                    }
                }
            }
            return {
                row: [Math.min(this.selection.r0, this.selection.r1), Math.max(this.selection.r0, this.selection.r1)],
                column: [Math.min(this.selection.c0, this.selection.c1), Math.max(this.selection.c0, this.selection.c1)]
            };
        }

        _resolveRangeList(rawRange) {
            if (!rawRange) return [this._resolveRange(null)];
            if (core?.normalizeRangeList) return core.normalizeRangeList(rawRange);
            const list = Array.isArray(rawRange) ? rawRange : [rawRange];
            const out = list.map(item => this._resolveRange(item)).filter(Boolean);
            return out.length > 0 ? out : [this._resolveRange(null)];
        }

        _resolveRangeContext(rawSetting = {}, extraSetting = {}, wholeSheetWhenOmitted = false) {
            let setting = rawSetting;
            if (Array.isArray(setting)) {
                if (setting.length === 1 && setting[0] && typeof setting[0] === 'object' && setting[0].row === undefined) {
                    setting = setting[0];
                } else {
                    setting = { range: setting };
                }
            } else if (
                typeof setting === 'string' ||
                (setting && typeof setting === 'object' && setting.row !== undefined && setting.column !== undefined)
            ) {
                setting = { range: setting };
            }
            if (!setting || typeof setting !== 'object') setting = {};
            if (extraSetting && typeof extraSetting === 'object' && !Array.isArray(extraSetting)) {
                setting = { ...extraSetting, ...setting };
            }

            const rangeSpec = setting.range ?? setting.cellrange;
            const openColSpec = typeof rangeSpec === 'string'
                ? (() => {
                    let s = rangeSpec.trim();
                    let sh = null;
                    const bi = s.lastIndexOf('!');
                    if (bi !== -1) {
                        sh = s.slice(0, bi).trim().replace(/^['"]|['"]$/g, '').replace(/''/g, "'");
                        s = s.slice(bi + 1).trim();
                    }
                    const m = s.match(/^\$?([A-Za-z]{1,3})\$?(\d+)?:\$?([A-Za-z]{1,3})$/);
                    if (!m) return null;
                    const c1 = colLetterToIdx(m[1]);
                    const c2 = colLetterToIdx(m[3]);
                    const r0 = m[2] ? Math.max(0, parseInt(m[2], 10) - 1) : 0;
                    return { r0, c0: Math.min(c1, c2), c1: Math.max(c1, c2), sheet: sh };
                })()
                : null;
            const hasExplicitRange = Boolean(
                rangeSpec !== undefined && rangeSpec !== null && rangeSpec !== '' ||
                (setting.row !== undefined && setting.column !== undefined)
            );
            const ranges = openColSpec
                ? null
                : (hasExplicitRange ? this._resolveRangeList(rangeSpec ?? setting) : null);
            const explicitSheetRef = setting.sheet ?? setting.order ?? setting.name ?? openColSpec?.sheet ?? ranges?.[0]?.sheet ?? (typeof rawSetting === 'string' && !ranges && !openColSpec ? rawSetting : undefined);
            const sheet = this.resolveSheet(explicitSheetRef ?? setting);
            if (!sheet) return { setting, sheet: null, ranges: [], rng: null };

            let finalRanges = ranges;
            if (openColSpec) {
                const bounds = typeof sheet.getDataBounds === 'function' ? sheet.getDataBounds() : { hasData: false, maxR: 0 };
                const r1 = bounds.hasData ? Math.max(openColSpec.r0, bounds.maxR) : openColSpec.r0;
                finalRanges = [{ row: [openColSpec.r0, r1], column: [openColSpec.c0, openColSpec.c1] }];
            } else if (!finalRanges) {
                if (wholeSheetWhenOmitted && (setting.sheet || setting.order || setting.name)) {
                    finalRanges = [{ row: [0, Math.max(0, sheet.rowCount - 1)], column: [0, Math.max(0, sheet.colCount - 1)] }];
                } else {
                    finalRanges = this._resolveRangeList(null);
                }
            }
            return { setting, sheet, ranges: finalRanges, rng: finalRanges[0] };
        }

        _assertValidStyleAttr(attr) {
            if (typeof attr === 'string' && (!core.VALID_STYLE_KEY_SET || core.VALID_STYLE_KEY_SET.has(attr))) {
                return attr;
            }
            const ErrCls = core?.errors?.OperationValidationError || Error;
            const allowed = core.VALID_STYLE_KEYS ? core.VALID_STYLE_KEYS.join(', ') : '';
            const rangeHint = (typeof attr === 'string' && parseA1(attr))
                ? ` (received range '${attr}' as 1st arg; pass range in the 3rd arg: setRangeFormat(attr, val, { range: '${attr}', sheet }))`
                : '';
            throw new ErrCls(`Invalid cell format attribute '${String(attr)}'. Expected (attr, val, setting) where attr is one of: [${allowed}].${rangeHint}`);
        }

        getRangeValue(setting = {}) {
            const ctx = this._resolveRangeContext(setting);
            if (!ctx.sheet || !ctx.rng) return [];
            const { sheet, rng } = ctx;
            const out = [];
            for (let r = rng.row[0]; r <= rng.row[1]; r++) {
                const rowArr = [];
                for (let c = rng.column[0]; c <= rng.column[1]; c++) {
                    const cell = sheet.getCell(r, c);
                    if (cell && typeof cell === 'object') {
                        const wrapped = Object.assign({}, cell);
                        Object.defineProperties(wrapped, {
                            valueOf: { value() { return this.v; }, configurable: true },
                            toString: { value() { return this.m != null && this.m !== '' ? String(this.m) : (this.v == null ? '' : String(this.v)); }, configurable: true }
                        });
                        rowArr.push(wrapped);
                    } else {
                        rowArr.push(cell);
                    }
                }
                out.push(rowArr);
            }
            return out;
        }

        setRangeValue(matrix, setting = {}, extraSetting = {}) {
            if (typeof matrix === 'string' && Array.isArray(setting)) {
                const rangeStr = matrix;
                matrix = setting;
                setting = { ...(typeof extraSetting === 'object' && extraSetting ? extraSetting : {}), range: rangeStr };
                extraSetting = {};
            }
            const ctx = this._resolveRangeContext(setting, extraSetting);
            const { sheet, rng } = ctx;
            setting = ctx.setting;
            if (!sheet || !rng || !Array.isArray(matrix) || matrix.length === 0) return false;

            const r0 = rng.row[0];
            const c0 = rng.column[0];
            const ErrCls = core?.errors?.OperationValidationError || Error;

            const rSpan = rng.row[1] - rng.row[0] + 1;
            const cSpan = rng.column[1] - rng.column[0] + 1;
            const hasSubArray = matrix.some(item => Array.isArray(item));
            let rowsMatrix = matrix;
            if (!hasSubArray) {
                if (rSpan > 1 && cSpan > 1) {
                    throw new ErrCls('Invalid 1D array passed to setRangeValue for a 2D range: pass a 2D array ([[...], [...]]) or target a single row/column.');
                }
                rowsMatrix = (rSpan > 1 && cSpan === 1) ? matrix.map(v => [v]) : [matrix];
            } else {
                for (let ri = 0; ri < matrix.length; ri++) {
                    const rowArr = matrix[ri];
                    if (rowArr === null || rowArr === undefined) continue;
                    if (!Array.isArray(rowArr)) {
                        throw new ErrCls(`Invalid matrix passed to setRangeValue: row ${ri} is not an Array.`);
                    }
                    for (let ci = 0; ci < rowArr.length; ci++) {
                        if (Array.isArray(rowArr[ci])) {
                            throw new ErrCls(`Invalid 2D matrix passed to setRangeValue: element at row ${ri}, col ${ci} is a nested Array. Pass a flat 2D array ([headerRow, row1, row2, ...]).`);
                        }
                    }
                }
            }
            if (rSpan > 1 || cSpan > 1) {
                const maxCols = rowsMatrix.reduce((m, r) => (Array.isArray(r) && r.length > m ? r.length : m), 0);
                if (rowsMatrix.length > rSpan || maxCols > cSpan) {
                    throw new ErrCls(`Matrix dimensions (${rowsMatrix.length}x${maxCols}) exceed target range (${rSpan}x${cSpan}): match matrix shape to the range or pass a single anchor cell.`);
                }
            }

            for (let ri = 0; ri < rowsMatrix.length; ri++) {
                const rowArr = rowsMatrix[ri];
                if (!Array.isArray(rowArr)) continue;
                for (let ci = 0; ci < rowArr.length; ci++) {
                    sheet.setCell(r0 + ri, c0 + ci, rowArr[ci]);
                }
            }

            sheet.recomputeFormulas();

            if (setting?.isRefresh !== false) {
                this.render();
                this._onSelectionChange();
            }
            if (this.hook?.updated) this.hook.updated();
            return true;
        }

        clearCell(r, c, setting) {
            return this.setCellValue(r, c, null, setting);
        }

        clearRange(setting = {}) {
            const ctx = this._resolveRangeContext(setting, {}, true);
            if (!ctx.sheet) return;
            this.takeSnapshot();
            for (const rng of ctx.ranges) {
                for (let r = rng.row[0]; r <= rng.row[1]; r++) {
                    for (let c = rng.column[0]; c <= rng.column[1]; c++) {
                        ctx.sheet.setCell(r, c, null);
                    }
                }
            }
            ctx.sheet.recomputeFormulas();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        _normalizeFormatValue(attr, val) {
            return core.normalizeFormatAttr ? core.normalizeFormatAttr(attr, val) : val;
        }

        _normalizeStyleEntries(attrOrMap, valOrSetting, maybeSetting) {
            if (typeof attrOrMap === 'object' && attrOrMap !== null && !Array.isArray(attrOrMap)) {
                const entries = Object.entries(attrOrMap).map(([k, v]) => [this._assertValidStyleAttr(k), v]);
                if (entries.length === 0) {
                    const ErrCls = core?.errors?.OperationValidationError || Error;
                    throw new ErrCls('Empty style object passed to cell/range format.');
                }
                return { entries, setting: valOrSetting };
            }
            return { entries: [[this._assertValidStyleAttr(attrOrMap), valOrSetting]], setting: maybeSetting };
        }

        setCellFormat(r, c, attrOrMap, valOrSetting, maybeSetting) {
            const { entries, setting } = this._normalizeStyleEntries(attrOrMap, valOrSetting, maybeSetting);
            if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) {
                const ErrCls = core?.errors?.OperationValidationError || RangeError;
                throw new ErrCls(`Invalid cell coordinates (${r}, ${c}): setCellFormat(r, c, attr, val) requires 0-based non-negative integers.`);
            }
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting);
            if (!sheet) return;
            sheet.expandTo(r + 1, c + 1);
            let cell = sheet.getCell(r, c);
            if (!cell) {
                if (entries.every(([, v]) => v === undefined)) return;
                cell = { v: null, m: '' };
                sheet.data[r][c] = cell;
            }
            for (const [attr, val] of entries) {
                const normVal = this._normalizeFormatValue(attr, val);
                if (normVal === undefined) {
                    delete cell[attr];
                } else {
                    cell[attr] = normVal;
                }
                if (attr === 'ct') {
                    if (cell.v !== null && cell.v !== undefined && cell.v !== '') {
                        cell.m = formatCellDisplay(cell.v, cell.ct);
                    } else {
                        cell.m = '';
                    }
                }
            }
            if (setting?.isRefresh !== false) this.render();
            if (this.hook?.updated) this.hook.updated();
        }

        setRangeFormat(attrOrMap, valOrSetting, maybeSetting = {}) {
            const { entries, setting } = this._normalizeStyleEntries(attrOrMap, valOrSetting, maybeSetting);
            const ctx = this._resolveRangeContext(setting);
            if (!ctx.sheet) return;
            this.takeSnapshot();
            const styleMap = Object.fromEntries(entries);
            for (const rng of ctx.ranges) {
                for (let r = rng.row[0]; r <= rng.row[1]; r++) {
                    for (let c = rng.column[0]; c <= rng.column[1]; c++) {
                        this.setCellFormat(r, c, styleMap, { sheet: ctx.sheet, isRefresh: false });
                    }
                }
            }
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }

        getCellFormat(r, c, setting) {
            const sheet = this.resolveSheet(setting?.sheet || setting?.order || setting?.name || setting);
            if (!sheet) return {};
            const cell = sheet.getCell(r, c);
            if (!cell) return {};
            const styleKeys = core.VALID_STYLE_KEYS || ['bg', 'fc', 'ff', 'fs', 'bl', 'it', 'un', 'cl', 'ht', 'vt', 'tr', 'tb', 'ct'];
            const fmt = {};
            styleKeys.forEach(k => {
                if (cell[k] !== undefined) fmt[k] = deepClone(cell[k]);
            });
            return fmt;
        }

        getRangeFormat(setting = {}) {
            const ctx = this._resolveRangeContext(setting);
            if (!ctx.sheet || !ctx.rng) return [];
            const { sheet, rng } = ctx;
            const matrix = [];
            for (let r = rng.row[0]; r <= rng.row[1]; r++) {
                const rowFmt = [];
                for (let c = rng.column[0]; c <= rng.column[1]; c++) {
                    rowFmt.push(this.getCellFormat(r, c, { sheet }));
                }
                matrix.push(rowFmt);
            }
            return matrix;
        }



        setColumnWidth(colOrMap, widthOrEndCol, settingOrWidth, extraSetting) {
            const resolveColToken = v => (typeof v === 'string' && /^[A-Za-z]{1,3}$/.test(v.trim())) ? colLetterToIdx(v.trim()) : v;
            const normCol = (typeof colOrMap === 'object' && colOrMap !== null) ? colOrMap : resolveColToken(colOrMap);
            const normEndOrWidth = typeof settingOrWidth === 'number' ? resolveColToken(widthOrEndCol) : widthOrEndCol;
            const isRangeCall = typeof normCol === 'number' && !isNaN(normCol) && typeof normEndOrWidth === 'number' && !isNaN(normEndOrWidth) && typeof settingOrWidth === 'number';
            const setting = isRangeCall ? extraSetting : settingOrWidth;
            const sheet = this.resolveSheet(setting?.sheet || setting?.order);
            if (!sheet) return;
            this.takeSnapshot();
            if (isRangeCall) {
                const startC = Math.min(normCol, normEndOrWidth);
                const endC = Math.max(normCol, normEndOrWidth);
                for (let c = startC; c <= endC; c++) {
                    sheet.setColWidth(c, settingOrWidth);
                }
            } else if (typeof normCol === 'object' && normCol !== null) {
                for (const [c, w] of Object.entries(normCol)) {
                    const cIdx = /^[A-Za-z]{1,3}$/.test(String(c).trim()) ? colLetterToIdx(String(c).trim()) : Number(c);
                    if (!isNaN(cIdx)) sheet.setColWidth(cIdx, Number(w));
                }
            } else {
                const cIdx = Number(normCol);
                if (!isNaN(cIdx)) sheet.setColWidth(cIdx, Number(normEndOrWidth));
            }
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        setColWidth(colOrMap, widthOrEndCol, settingOrWidth, extraSetting) {
            return this.setColumnWidth(colOrMap, widthOrEndCol, settingOrWidth, extraSetting);
        }

        setRowHeight(rowOrMap, heightOrEndRow, settingOrHeight, extraSetting) {
            const isRangeCall = typeof rowOrMap === 'number' && typeof heightOrEndRow === 'number' && typeof settingOrHeight === 'number';
            const setting = isRangeCall ? extraSetting : settingOrHeight;
            const sheet = this.resolveSheet(setting?.sheet || setting?.order);
            if (!sheet) return;
            this.takeSnapshot();
            if (isRangeCall) {
                for (let r = rowOrMap; r <= heightOrEndRow; r++) {
                    sheet.setRowHeight(r, settingOrHeight);
                }
            } else if (typeof rowOrMap === 'object' && rowOrMap !== null) {
                for (const [r, h] of Object.entries(rowOrMap)) {
                    sheet.setRowHeight(Number(r), Number(h));
                }
            } else {
                sheet.setRowHeight(Number(rowOrMap), Number(heightOrEndRow));
            }
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        setRangeConditionalFormat(type, setting = {}) {
            const sheet = this.resolveSheet(setting.sheet || setting.order);
            if (!sheet) return;
            this.takeSnapshot();
            if (!sheet.conditionFormat) sheet.conditionFormat = [];
            sheet.conditionFormat.push({
                type,
                cellrange: this._resolveRangeList(setting.cellrange || setting.range),
                format: setting.format || {}
            });
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        setRangeConditionalFormatDefault(conditionName, conditionValue, setting = {}) {
            const sheet = this.resolveSheet(setting.sheet || setting.order);
            if (!sheet) return;
            this.takeSnapshot();
            if (!sheet.conditionFormat) sheet.conditionFormat = [];
            sheet.conditionFormat.push({
                type: 'default',
                conditionName,
                conditionValue,
                cellrange: this._resolveRangeList(setting.cellrange || setting.range),
                format: setting.format || { cellColor: '#fee2e2', textColor: '#991b1b' }
            });
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        setFrozen(type, rowFocus = 0, colFocus = 0, sheetRef) {
            if (typeof rowFocus === 'string' && (sheetRef === undefined || sheetRef === null)) {
                sheetRef = rowFocus;
                rowFocus = 0;
                colFocus = 0;
            } else if (typeof rowFocus === 'object' && rowFocus !== null) {
                sheetRef = rowFocus.sheet ?? sheetRef;
                colFocus = rowFocus.colFocus ?? 0;
                rowFocus = rowFocus.rowFocus ?? 0;
            }
            const sheet = this.resolveSheet(sheetRef);
            if (!sheet) return;
            if (type === 'cancel' || type === 'none') {
                return this.cancelFrozen(sheetRef);
            }
            this.takeSnapshot();
            const normType = (type === 'column' || type === 'col') ? 'col' : (type === 'both' ? 'both' : 'row');
            const merges = sheet.config?.merge ? Object.values(sheet.config.merge) : [];
            if ((normType === 'row' || normType === 'both') && merges.length > 0) {
                let expanded = true;
                while (expanded) {
                    expanded = false;
                    for (const m of merges) {
                        if (m && m.r <= rowFocus && m.r + (m.rs || 1) - 1 > rowFocus) {
                            rowFocus = m.r + (m.rs || 1) - 1;
                            expanded = true;
                        }
                    }
                }
            }
            if ((normType === 'col' || normType === 'both') && merges.length > 0) {
                let expanded = true;
                while (expanded) {
                    expanded = false;
                    for (const m of merges) {
                        if (m && m.c <= colFocus && m.c + (m.cs || 1) - 1 > colFocus) {
                            colFocus = m.c + (m.cs || 1) - 1;
                            expanded = true;
                        }
                    }
                }
            }
            sheet.frozen = {
                type: normType,
                range: { row_focus: rowFocus, column_focus: colFocus }
            };
            this._updateFreezeButtonState();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        cancelFrozen(sheetRef) {
            const sheet = this.resolveSheet(sheetRef);
            if (!sheet || !sheet.frozen) return;
            this.takeSnapshot();
            sheet.frozen = null;
            this._updateFreezeButtonState();
            this.render();
            this._onSelectionChange();
            if (this.hook?.updated) this.hook.updated();
        }



        setRangeMerge(type = 'merge-all', setting = {}) {
            const ctx = this._resolveRangeContext(setting);
            if (!ctx.sheet || !ctx.rng) return;
            const sheet = ctx.sheet;
            setting = ctx.setting;
            const rng = ctx.rng;
            const minR = rng.row[0];
            const maxR = rng.row[1];
            const minC = rng.column[0];
            const maxC = rng.column[1];

            if (maxR === minR && maxC === minC) return;
            this.takeSnapshot();

            if (!sheet.config.merge) sheet.config.merge = {};

            this.cancelRangeMerge({ sheet, range: { row: [minR, maxR], column: [minC, maxC] }, isRefresh: false });

            if (type === 'merge-horizontal') {
                for (let r = minR; r <= maxR; r++) {
                    const cs = maxC - minC + 1;
                    sheet.config.merge[`${r}_${minC}`] = { r, c: minC, rs: 1, cs };
                    for (let c = minC; c <= maxC; c++) {
                        const cell = sheet.ensureCell(r, c);
                        if (c === minC) {
                            cell.mc = { r, c: minC, rs: 1, cs };
                        } else {
                            cell.mc = { r, c: minC };
                        }
                    }
                }
            } else if (type === 'merge-vertical') {
                for (let c = minC; c <= maxC; c++) {
                    const rs = maxR - minR + 1;
                    sheet.config.merge[`${minR}_${c}`] = { r: minR, c, rs, cs: 1 };
                    for (let r = minR; r <= maxR; r++) {
                        const cell = sheet.ensureCell(r, c);
                        if (r === minR) {
                            cell.mc = { r: minR, c, rs, cs: 1 };
                        } else {
                            cell.mc = { r: minR, c };
                        }
                    }
                }
            } else {
                const rs = maxR - minR + 1;
                const cs = maxC - minC + 1;
                sheet.config.merge[`${minR}_${minC}`] = { r: minR, c: minC, rs, cs };
                for (let r = minR; r <= maxR; r++) {
                    for (let c = minC; c <= maxC; c++) {
                        const cell = sheet.ensureCell(r, c);
                        if (r === minR && c === minC) {
                            cell.mc = { r: minR, c: minC, rs, cs };
                        } else {
                            cell.mc = { r: minR, c: minC };
                        }
                    }
                }
            }

            if (setting.isRefresh !== false) {
                this.render();
                this._onSelectionChange();
            }
            if (this.hook?.updated) this.hook.updated();
        }

        cancelRangeMerge(setting = {}) {
            const ctx = this._resolveRangeContext(setting);
            if (!ctx.sheet || !ctx.sheet.config.merge || !ctx.rng) return;
            const sheet = ctx.sheet;
            setting = ctx.setting;
            if (setting?.isRefresh !== false) {
                this.takeSnapshot();
            }
            const rng = ctx.rng;
            const minR = rng.row[0];
            const maxR = rng.row[1];
            const minC = rng.column[0];
            const maxC = rng.column[1];

            const keysToDelete = [];
            for (const key of Object.keys(sheet.config.merge)) {
                const m = sheet.config.merge[key];
                const mMaxR = m.r + m.rs - 1;
                const mMaxC = m.c + m.cs - 1;
                if (m.r <= maxR && mMaxR >= minR && m.c <= maxC && mMaxC >= minC) {
                    keysToDelete.push(key);
                    for (let ri = m.r; ri <= mMaxR; ri++) {
                        for (let ci = m.c; ci <= mMaxC; ci++) {
                            const cl = sheet.getCell(ri, ci);
                            if (cl && cl.mc) delete cl.mc;
                        }
                    }
                }
            }
            keysToDelete.forEach(k => delete sheet.config.merge[k]);

            if (setting.isRefresh !== false) {
                this.render();
                this._onSelectionChange();
            }
            if (this.hook?.updated) this.hook.updated();
        }

        getAllSheets() {
            return this.getSheets();
        }

        setSelection(r0, c0, r1 = r0, c1 = c0) {
            this.selection = {
                r0, c0, r1, c1,
                activeR: r0, activeC: c0,
                isSelecting: false
            };
            this.render();
            this._onSelectionChange();
        }

        setCellSelection(r0, c0, r1 = r0, c1 = c0) {
            this.setSelection(r0, c0, r1, c1);
        }

        getSheets() {
            return this.sheetOrder.map(id => this.sheets.get(id)).filter(Boolean);
        }

        getAllSheetsData() {
            return this.sheetOrder.map(id => {
                const s = this.sheets.get(id);
                return s ? s.toCanonical() : null;
            }).filter(Boolean);
        }

        getSheet(setting) {
            const s = this.resolveSheet(setting?.order || setting?.name || setting?.id || setting);
            return s ? s.toCanonical() : null;
        }

        getRange() {
            return [{
                row: [Math.min(this.selection.r0, this.selection.r1), Math.max(this.selection.r0, this.selection.r1)],
                column: [Math.min(this.selection.c0, this.selection.c1), Math.max(this.selection.c0, this.selection.c1)]
            }];
        }

        getRangeByTxt(txt) {
            return parseA1(txt);
        }

        refresh() {
            this.render();
        }

        refreshFormula(setting) {
            this.recomputeAllFormulas();
            this.render();
        }

        scroll(opt = {}) {
            if (opt.scrollLeft !== undefined) this.scrollLeft = Math.max(0, opt.scrollLeft);
            if (opt.scrollTop !== undefined) this.scrollTop = Math.max(0, opt.scrollTop);
            if (this.scrollX) this.scrollX.scrollLeft = this.scrollLeft;
            if (this.scrollY) this.scrollY.scrollTop = this.scrollTop;
            this.render();
        }

        _checkCellHoverTooltip(cCell, clientX, clientY) {
            if (!this.tooltip) return;
            const val = String(cCell?.m !== undefined && cCell?.m !== null ? cCell.m : (cCell?.v ?? '')).trim();
            if (val.startsWith('#') && (val.endsWith('!') || val.endsWith('?'))) {
                const errMap = {
                    '#DIV/0!': this.t('errDiv0'),
                    '#VALUE!': this.t('errValue'),
                    '#REF!': this.t('errRef'),
                    '#NAME?': this.t('errName'),
                    '#N/A': this.t('errNa'),
                    '#NUM!': this.t('errNum'),
                    '#CYCLE!': this.t('errCycle'),
                    '#ERROR!': this.t('errFormula')
                };
                const msg = errMap[val] || `${this.t('errFormula')}: ${val}`;
                this.tooltip.textContent = `⚠️ ${msg}`;
                this.tooltip.style.display = 'block';
                this.tooltip.style.left = `${clientX + 14}px`;
                this.tooltip.style.top = `${clientY + 14}px`;
            } else if (cCell?.link) {
                const hint = cCell.linkTooltip ? `${cCell.linkTooltip} (${cCell.link})` : cCell.link;
                const actionHint = this.t('linkOpenHint');
                this.tooltip.textContent = `🔗 ${hint} · ${actionHint}`;
                this.tooltip.style.display = 'block';
                this.tooltip.style.left = `${clientX + 14}px`;
                this.tooltip.style.top = `${clientY + 14}px`;
            } else {
                this._hideCellHoverTooltip();
            }
        }

        _hideCellHoverTooltip() {
            if (this.tooltip && this.tooltip.textContent && (this.tooltip.textContent.startsWith('⚠️') || this.tooltip.textContent.startsWith('🔗'))) {
                this.tooltip.style.display = 'none';
            }
        }

        _openCellLink(rawLink) {
            if (typeof rawLink !== 'string') return;
            const link = rawLink.trim();
            if (!link) return;
            if (link.startsWith('#')) {
                const targetRef = link.slice(1).trim();
                const bangIdx = targetRef.lastIndexOf('!');
                if (bangIdx !== -1) {
                    const sheetName = targetRef.slice(0, bangIdx).replace(/^['"]|['"]$/g, '').trim();
                    const cellAddr = targetRef.slice(bangIdx + 1).trim();
                    const targetSheet = this.resolveSheet(sheetName);
                    if (targetSheet) {
                        if (String(targetSheet.id) !== String(this.activeSheetId)) {
                            this.switchSheet(targetSheet.id);
                        }
                        if (cellAddr) this.jumpToAddress(cellAddr);
                    }
                } else {
                    this.jumpToAddress(targetRef);
                }
                return;
            }
            if (/^https?:\/\//i.test(link)) {
                window.open(link, '_blank', 'noopener,noreferrer');
            }
        }

        // --- 单元格批注 (Postil) ---
        _showHoverPostil(r, c) {
            if (this._currentEditingPostil && this._currentEditingPostil.r === r && this._currentEditingPostil.c === c) return;
            const sheet = this.getActiveSheet();
            const cell = sheet?.getCell(r, c);
            if (!cell?.ps) return;
            this._hoverPostil = { r, c };
            this.showPostilBox(r, c, false);
        }

        _hideHoverPostil() {
            if (this._hoverPostil) {
                const { r, c } = this._hoverPostil;
                const sheet = this.getActiveSheet();
                const cell = sheet?.getCell(r, c);
                if (cell && !cell.ps?.isShow && (!this._currentEditingPostil || this._currentEditingPostil.r !== r || this._currentEditingPostil.c !== c)) {
                    this.hidePostilBox(r, c);
                }
                this._hoverPostil = null;
            }
        }

        showPostilBox(r, c, isEdit = false) {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const cell = sheet.ensureCell(r, c);
            if (!cell) return;
            if (!cell.ps && isEdit) {
                cell.ps = {
                    value: '',
                    isShow: false,
                    offset: { left: 24, top: -10, width: 140, height: 84 }
                };
            }
            if (!cell.ps) return;

            if (isEdit) {
                this._currentEditingPostil = { r, c };
            }

            if (!cell.ps.offset) {
                cell.ps.offset = { left: 24, top: -10, width: 140, height: 84 };
            }

            if (!this.postilShowBoxs) {
                this.postilShowBoxs = this.container.querySelector('#odinsheet-postil-showBoxs');
            }
            if (!this.postilShowBoxs) return;

            const boxId = `odinsheet-postil-item-${r}-${c}`;
            let itemEl = this.postilShowBoxs.querySelector(`#${boxId}`);
            if (!itemEl) {
                itemEl = document.createElement('div');
                itemEl.id = boxId;
                itemEl.className = 'odinsheet-postil-item';
                itemEl.dataset.r = r;
                itemEl.dataset.c = c;
                itemEl.style.position = 'absolute';
                itemEl.style.inset = '0';
                itemEl.style.pointerEvents = 'none';

                itemEl.innerHTML = `
                    <svg class="odinsheet-postil-arrow-svg" style="position:absolute; width:100%; height:100%; pointer-events:none; overflow:visible;">
                        <defs>
                            <marker id="odinsheet-postil-marker-${r}-${c}" viewBox="0 0 10 10" refX="6" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                                <path d="M 0 1.5 L 10 5 L 0 8.5 z" fill="#333333" />
                            </marker>
                        </defs>
                        <path class="odinsheet-postil-arrow-path" stroke="#333333" stroke-width="1.5" fill="none" marker-end="url(#odinsheet-postil-marker-${r}-${c})" />
                    </svg>
                    <div class="odinsheet-postil-show ${isEdit ? 'odinsheet-postil-show-active' : ''}">
                        <div class="odinsheet-postil-header">
                            <span class="postil-user-title">${this.t('postilTitle') || this.t('postil')}</span>
                            <span class="postil-del-btn" title="${this.t('deletePostil')}">×</span>
                        </div>
                        <textarea class="formula-postil-content" placeholder="${this.t('postilPlaceholder')}"></textarea>
                        <div class="odinsheet-postil-dialog-resize-item resize-lt" data-type="lt"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-mt" data-type="mt"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-rt" data-type="rt"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-lm" data-type="lm"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-rm" data-type="rm"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-lb" data-type="lb"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-mb" data-type="mb"></div>
                        <div class="odinsheet-postil-dialog-resize-item resize-rb" data-type="rb"></div>
                    </div>
                `;
                this.postilShowBoxs.appendChild(itemEl);

                const showBox = itemEl.querySelector('.odinsheet-postil-show');
                const textarea = itemEl.querySelector('textarea.formula-postil-content');
                const delBtn = itemEl.querySelector('.postil-del-btn');
                const header = itemEl.querySelector('.odinsheet-postil-header');

                textarea.addEventListener('input', () => {
                    cell.ps.value = textarea.value;
                    if (this.hook?.updated) this.hook.updated();
                });
                textarea.addEventListener('focus', () => {
                    showBox.classList.add('odinsheet-postil-show-active');
                    this._currentEditingPostil = { r, c };
                });
                textarea.addEventListener('blur', () => {
                    if (!cell.ps.value?.trim()) {
                        this.deletePostil(r, c);
                    } else {
                        this.takeSnapshot();
                        if (this.hook?.updated) this.hook.updated();
                        if (!cell.ps.isShow) {
                            this.hidePostilBox(r, c);
                        }
                    }
                    this._currentEditingPostil = null;
                    showBox.classList.remove('odinsheet-postil-show-active');
                });

                delBtn.addEventListener('click', (e) => {
                    e.stopPropagation();
                    this.deletePostil(r, c);
                });

                header.addEventListener('mousedown', (e) => {
                    e.stopPropagation();
                    e.preventDefault();
                    showBox.classList.add('odinsheet-postil-show-active');
                    this._currentEditingPostil = { r, c };
                    const startX = e.clientX;
                    const startY = e.clientY;
                    const startLeft = cell.ps.offset.left;
                    const startTop = cell.ps.offset.top;

                    const onMouseMove = (ev) => {
                        const dx = ev.clientX - startX;
                        const dy = ev.clientY - startY;
                        cell.ps.offset.left = startLeft + dx;
                        cell.ps.offset.top = startTop + dy;
                        this.updateAllPostilPositions();
                    };
                    const onMouseUp = () => {
                        window.removeEventListener('mousemove', onMouseMove);
                        window.removeEventListener('mouseup', onMouseUp);
                        this.takeSnapshot();
                        if (this.hook?.updated) this.hook.updated();
                    };
                    window.addEventListener('mousemove', onMouseMove);
                    window.addEventListener('mouseup', onMouseUp);
                });

                itemEl.querySelectorAll('.odinsheet-postil-dialog-resize-item').forEach(handle => {
                    handle.addEventListener('mousedown', (e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        showBox.classList.add('odinsheet-postil-show-active');
                        this._currentEditingPostil = { r, c };
                        const type = handle.dataset.type;
                        const startX = e.clientX;
                        const startY = e.clientY;
                        const startW = cell.ps.offset.width;
                        const startH = cell.ps.offset.height;
                        const startLeft = cell.ps.offset.left;
                        const startTop = cell.ps.offset.top;

                        const onResizeMove = (ev) => {
                            const dx = ev.clientX - startX;
                            const dy = ev.clientY - startY;
                            if (type.includes('r')) cell.ps.offset.width = Math.max(90, startW + dx);
                            if (type.includes('b')) cell.ps.offset.height = Math.max(50, startH + dy);
                            if (type.includes('l')) {
                                const newW = Math.max(90, startW - dx);
                                cell.ps.offset.left = startLeft + (startW - newW);
                                cell.ps.offset.width = newW;
                            }
                            if (type.includes('t')) {
                                const newH = Math.max(50, startH - dy);
                                cell.ps.offset.top = startTop + (startH - newH);
                                cell.ps.offset.height = newH;
                            }
                            this.updateAllPostilPositions();
                        };
                        const onResizeUp = () => {
                            window.removeEventListener('mousemove', onResizeMove);
                            window.removeEventListener('mouseup', onResizeUp);
                            this.takeSnapshot();
                            if (this.hook?.updated) this.hook.updated();
                        };
                        window.addEventListener('mousemove', onResizeMove);
                        window.addEventListener('mouseup', onResizeUp);
                    });
                });
            }

            const showBox = itemEl.querySelector('.odinsheet-postil-show');
            const textarea = itemEl.querySelector('textarea.formula-postil-content');
            textarea.value = cell.ps.value || '';

            if (isEdit) {
                showBox.classList.add('odinsheet-postil-show-active');
                setTimeout(() => {
                    if (typeof textarea.focus === 'function') textarea.focus();
                    if (typeof textarea.select === 'function') textarea.select();
                }, 10);
            }

            this.updateAllPostilPositions();
            this.render();
        }

        _clearPostilDOM() {
            if (this.postilShowBoxs) {
                this.postilShowBoxs.innerHTML = '';
            }
            this._currentEditingPostil = null;
            this._hoverPostil = null;
        }

        hidePostilBox(r, c) {
            const itemEl = this.postilShowBoxs?.querySelector(`#odinsheet-postil-item-${r}-${c}`);
            if (itemEl) itemEl.remove();
        }

        deletePostil(r, c) {
            const sheet = this.getActiveSheet();
            const cell = sheet?.getCell(r, c);
            if (cell && cell.ps) {
                this.takeSnapshot();
                delete cell.ps;
                this.hidePostilBox(r, c);
                if (this._currentEditingPostil?.r === r && this._currentEditingPostil?.c === c) {
                    this._currentEditingPostil = null;
                }
                this.render();
                if (this.hook?.updated) this.hook.updated();
            }
        }

        togglePostilShow(r, c) {
            const sheet = this.getActiveSheet();
            const cell = sheet?.getCell(r, c);
            if (!cell || !cell.ps) {
                this.showPostilBox(r, c, true);
                return;
            }
            this.takeSnapshot();
            cell.ps.isShow = !cell.ps.isShow;
            if (cell.ps.isShow) {
                this.showPostilBox(r, c, false);
            } else {
                this.hidePostilBox(r, c);
            }
            this.render();
            if (this.hook?.updated) this.hook.updated();
        }

        updateAllPostilPositions() {
            if (!this.postilShowBoxs) {
                this.postilShowBoxs = this.container.querySelector('#odinsheet-postil-showBoxs');
            }
            if (!this.postilShowBoxs) return;
            const sheet = this.getActiveSheet();
            if (!sheet) return;

            for (let r = 0; r < sheet.rowCount; r++) {
                for (let c = 0; c < sheet.colCount; c++) {
                    const cl = sheet.getCell(r, c);
                    if (cl?.ps && (cl.ps.isShow || (this._currentEditingPostil?.r === r && this._currentEditingPostil?.c === c) || (this._hoverPostil?.r === r && this._hoverPostil?.c === c))) {
                        let itemEl = this.postilShowBoxs.querySelector(`#odinsheet-postil-item-${r}-${c}`);
                        if (!itemEl) {
                            this.showPostilBox(r, c, false);
                            itemEl = this.postilShowBoxs.querySelector(`#odinsheet-postil-item-${r}-${c}`);
                        }
                        if (!itemEl) continue;

                        const cellRect = this.getCellRect(r, c, sheet);
                        const targetX = cellRect.left + cellRect.width;
                        const targetY = cellRect.top;

                        const offset = cl.ps.offset || { left: 24, top: -10, width: 140, height: 84 };
                        const boxLeft = targetX + offset.left;
                        const boxTop = targetY + offset.top;
                        const boxWidth = offset.width || 140;
                        const boxHeight = offset.height || 84;

                        const showBox = itemEl.querySelector('.odinsheet-postil-show');
                        if (showBox) {
                            showBox.style.left = `${boxLeft}px`;
                            showBox.style.top = `${boxTop}px`;
                            showBox.style.width = `${boxWidth}px`;
                            showBox.style.height = `${boxHeight}px`;
                        }

                        const arrowPath = itemEl.querySelector('.odinsheet-postil-arrow-path');
                        if (arrowPath) {
                            arrowPath.setAttribute('d', `M ${boxLeft} ${boxTop} L ${targetX} ${targetY}`);
                        }
                    }
                }
            }
        }

        toggleFreeze(type = 'row') {
            const sheet = this.getActiveSheet();
            if (!sheet) return;
            const normType = (type === 'column' || type === 'col') ? 'col' : (type === 'both' ? 'both' : 'row');
            if (sheet.frozen && (sheet.frozen.type === normType)) {
                this.cancelFrozen();
            } else {
                this.setFrozen(normType);
            }
        }

        unfreeze() {
            this.cancelFrozen();
        }

        _updateFreezeButtonState() {
            const sheet = this.getActiveSheet();
            const btn = this.container.querySelector('#odinsheet-freezen-btn-horizontal');
            if (!btn) return;
            const isFrozen = !!sheet?.frozen;
            const caption = btn.querySelector('.odinsheet-toolbar-menu-button-caption');
            const unfreezeText = this.t('fCancel');
            const freezeCaption = this.t('captionFreeze');
            const freezeTip = this.t('freezeRow');
            if (caption) {
                caption.textContent = isFrozen ? unfreezeText : freezeCaption;
            }
            if (isFrozen) {
                btn.classList.add('odinsheet-toolbar-button-active');
                btn.setAttribute('data-tips', unfreezeText);
            } else {
                btn.classList.remove('odinsheet-toolbar-button-active');
                btn.setAttribute('data-tips', freezeTip);
            }
            this._layoutToolbarOverflow();
        }

        toggleFormatPainter(forceState) {
            const nextState = forceState !== undefined ? forceState : !this.formatPainter.active;
            const btn = this.container.querySelector('#odinsheet-icon-paintformat');
            if (nextState) {
                const sheet = this.getActiveSheet();
                const cell = sheet?.getCell(this.selection.activeR, this.selection.activeC);
                const STYLE_KEYS = ['bg', 'fc', 'ff', 'fs', 'bl', 'it', 'un', 'cl', 'ht', 'vt', 'tr', 'tb', 'ct'];
                const fmt = {};
                STYLE_KEYS.forEach(k => {
                    fmt[k] = (cell && cell[k] !== undefined) ? deepClone(cell[k]) : undefined;
                });
                this.formatPainter = { active: true, format: fmt };
                if (btn) btn.classList.add('odinsheet-toolbar-button-active');
                this.showToast(this.t('formatPainterToast'), 0);
                if (this.stage) this.stage.style.cursor = 'copy';
            } else {
                this.formatPainter = { active: false, format: null };
                if (btn) btn.classList.remove('odinsheet-toolbar-button-active');
                this.hideToast();
                if (this.stage) this.stage.style.cursor = 'cell';
            }
        }

        showToast(msg, duration = 3000) {
            let toast = document.getElementById('odinsheet-toast-banner');
            if (!toast) {
                toast = document.createElement('div');
                toast.id = 'odinsheet-toast-banner';
                toast.className = 'odinsheet-toast-banner';
                document.body.appendChild(toast);
            }
            toast.textContent = msg;
            toast.style.display = 'block';
            toast.style.opacity = '1';
            if (this._toastTimer) clearTimeout(this._toastTimer);
            if (duration > 0) {
                this._toastTimer = setTimeout(() => {
                    this.hideToast();
                }, duration);
            }
        }

        hideToast() {
            const toast = document.getElementById('odinsheet-toast-banner');
            if (toast) {
                toast.style.opacity = '0';
                setTimeout(() => { if (toast.style.opacity === '0') toast.style.display = 'none'; }, 300);
            }
        }

        openInsertLinkModal() {
            this.closeAllModals();
            const modal = this.container.querySelector('#odinsheet-insertLink-dialog');
            if (!modal) return;

            const textInput = modal.querySelector('#link-text-input');
            const typeSelect = modal.querySelector('#link-type-select');
            const extRow = modal.querySelector('#link-external-row');
            const intRow = modal.querySelector('#link-internal-row');
            const addrInput = modal.querySelector('#link-address-input');
            const sheetSelect = modal.querySelector('#link-sheet-select');
            const cellInput = modal.querySelector('#link-cell-input');
            const tipInput = modal.querySelector('#link-tooltip-input');
            const btnCancel = modal.querySelector('#link-cancel-btn');
            const btnConfirm = modal.querySelector('#link-confirm-btn');
            const btnClose = modal.querySelector('#link-close-btn');

            this.updateModalsI18n();

            const sheet = this.getActiveSheet();
            const activeCell = sheet?.getCell(this.selection.activeR, this.selection.activeC);

            if (textInput) textInput.value = activeCell?.m !== undefined ? String(activeCell.m) : (activeCell?.v !== null && activeCell?.v !== undefined ? String(activeCell.v) : '');
            if (addrInput) addrInput.value = (typeof activeCell?.link === 'string' && activeCell.link.startsWith('http')) ? activeCell.link : 'https://';
            if (tipInput) tipInput.value = activeCell?.linkTooltip || '';

            if (sheetSelect) {
                sheetSelect.innerHTML = '';
                this.sheetOrder.forEach(sId => {
                    const sh = this.sheets.get(sId);
                    if (!sh) return;
                    const opt = document.createElement('option');
                    opt.value = sh.name;
                    opt.textContent = sh.name;
                    if (sh.name === sheet.name) opt.selected = true;
                    sheetSelect.appendChild(opt);
                });
            }

            const typePills = modal.querySelectorAll('#link-type-pills .odinsheet-fn-cat-btn');
            const setType = (type) => {
                if (typeSelect) typeSelect.value = type;
                typePills.forEach(p => p.classList.toggle('active', p.dataset.type === type));
                if (type === 'internal') {
                    extRow.style.display = 'none';
                    intRow.style.display = 'flex';
                } else {
                    extRow.style.display = 'flex';
                    intRow.style.display = 'none';
                }
            };
            typePills.forEach(p => { p.onclick = () => setType(p.dataset.type); });
            setType('external');

            const close = () => { modal.style.display = 'none'; };
            if (btnCancel) btnCancel.onclick = close;
            if (btnClose) btnClose.onclick = close;

            btnConfirm.onclick = () => {
                const textVal = textInput.value.trim();
                const tipVal = tipInput.value.trim();
                let targetUrl = '';
                const curType = typeSelect ? typeSelect.value : 'external';
                if (curType === 'internal') {
                    const targetSheet = sheetSelect.value;
                    const targetCell = (cellInput.value || 'A1').trim().toUpperCase();
                    targetUrl = `#${targetSheet}!${targetCell}`;
                } else {
                    let rawUrl = addrInput.value.trim();
                    if (!rawUrl || /^https?:\/\/$/i.test(rawUrl)) {
                        alert(this.t('linkInvalidUrl'));
                        return;
                    }
                    if (/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(rawUrl) && !/^https?:\/\//i.test(rawUrl)) {
                        alert(this.t('linkProtocolBlocked'));
                        return;
                    }
                    targetUrl = /^https?:\/\//i.test(rawUrl) ? rawUrl : `https://${rawUrl}`;
                }

                if (sheet) {
                    this.takeSnapshot();
                    const minR = Math.min(this.selection.r0, this.selection.r1);
                    const maxR = Math.max(this.selection.r0, this.selection.r1);
                    const minC = Math.min(this.selection.c0, this.selection.c1);
                    const maxC = Math.max(this.selection.c0, this.selection.c1);
                    for (let r = minR; r <= maxR; r++) {
                        for (let c = minC; c <= maxC; c++) {
                            const cl = sheet.ensureCell(r, c);
                            if (cl) {
                                cl.link = targetUrl;
                                if (tipVal) cl.linkTooltip = tipVal;
                                if (textVal) {
                                    cl.v = textVal;
                                    cl.m = textVal;
                                }
                                cl.fc = '#1a73e8';
                                cl.un = 1;
                            }
                        }
                    }
                    this.render();
                    this._onSelectionChange();
                    if (this.hook?.updated) this.hook.updated();
                }
                close();
            };

            modal.style.display = 'block';
            if (!modal._hasCustomPosition) {
                const stageW = this.stage ? this.stage.clientWidth : 600;
                const left = Math.max(30, Math.floor((stageW - 390) / 2));
                modal.style.left = `${left}px`;
                modal.style.top = '70px';
                modal.style.transform = 'none';
            }
            this.makeModalDraggable(modal, modal.querySelector('.odinsheet-modal-wizard-header'));
            if (textInput) textInput.focus();
        }

        updateFilterOptions() {
            const sheet = this.getActiveSheet();
            const container = this.container.querySelector('#odinsheet-filter-options-sheet');
            if (!container) return;
            const filterBtn = this.container.querySelector('#odinsheet-icon-autofilter');
            const hasFilter = sheet && ((sheet.hiddenRows && sheet.hiddenRows.size > 0) || (sheet.filterRules && sheet.filterRules.length > 0) || sheet.filter_select);

            if (!sheet || !hasFilter) {
                container.innerHTML = '';
                container.style.display = 'none';
                if (filterBtn) filterBtn.classList.remove('odinsheet-toolbar-button-active');
                return;
            }

            if (filterBtn) filterBtn.classList.add('odinsheet-toolbar-button-active');

            if (!sheet.filter_select) {
                container.innerHTML = '';
                container.style.display = 'none';
                return;
            }

            container.style.display = 'block';
            container.innerHTML = '';

            const filterR = sheet.filter_select.row[0];
            const startC = sheet.filter_select.column[0];
            const endC = sheet.filter_select.column[1];

            for (let c = startC; c <= endC; c++) {
                const rect = this.getCellRect(filterR, c, sheet);
                if (rect.top + rect.height < this.getHeaderRowHeight() || rect.left + rect.width < this.getHeaderColWidth()) {
                    continue;
                }
                const hasColRule = sheet.filterRules?.some(r => r.col === c);
                const badge = document.createElement('div');
                badge.className = 'odinsheet-filter-options';
                badge.dataset.col = c;
                badge.dataset.row = filterR;
                badge.style.left = `${rect.left + rect.width - 20}px`;
                badge.style.top = `${rect.top + 2}px`;
                badge.style.display = 'inline-flex';
                badge.style.alignItems = 'center';
                badge.style.justifyContent = 'center';
                badge.style.pointerEvents = 'auto';
                badge.innerHTML = `<i class="fa fa-caret-down" style="color: ${hasColRule ? 'var(--btn-bg)' : 'var(--text-color)'};"></i>`;

                badge.addEventListener('click', (e) => {
                    e.stopPropagation();
                    this._showDropdown(badge, [
                        { label: this.t('sortAsc'), badge: '↑AZ', value: 'asc' },
                        { label: this.t('sortDesc'), badge: '↓ZA', value: 'desc' },
                        { isSep: true },
                        { label: this.t('menuFilterModal'), badge: '⚡', value: 'filterModal' },
                        { label: this.t('menuClearFilter'), badge: '🧹', value: 'clear' }
                    ], (val) => {
                        if (val === 'asc') this.sortRange(true, c);
                        else if (val === 'desc') this.sortRange(false, c);
                        else if (val === 'filterModal') this.openFilterModal(c);
                        else if (val === 'clear') this.clearFilter();
                    });
                });

                container.appendChild(badge);
            }
        }

        openIfFormulaBuilder() {
            this.closeAllModals();
            if (!this.ifWizardModal) {
                this.ifWizardModal = this.container.querySelector('#odinsheet-if-wizard-modal');
            }
            if (!this.ifWizardModal) return;

            const modal = this.ifWizardModal;
            modal.style.display = 'flex';
            if (!modal._hasCustomPosition) {
                const stageW = this.stage ? this.stage.clientWidth : 600;
                const left = Math.max(30, Math.floor((stageW - 460) / 2));
                modal.style.left = `${left}px`;
                modal.style.top = '70px';
                modal.style.transform = 'none';
            }
            this.makeModalDraggable(modal, modal.querySelector('.odinsheet-modal-wizard-header'));

            const testInput = modal.querySelector('#if-input-cond');
            const trueInput = modal.querySelector('#if-input-true');
            const falseInput = modal.querySelector('#if-input-false');
            const previewEl = modal.querySelector('#if-formula-preview');
            const btnApply = modal.querySelector('#if-btn-apply');
            const btnCancel = modal.querySelector('#if-btn-cancel');
            const btnClose = modal.querySelector('#if-modal-close');

            this.updateModalsI18n();

            testInput.value = '';
            trueInput.value = '';
            falseInput.value = '';

            const updatePreview = () => {
                const t = testInput.value.trim() || 'A1>100';
                const vTrue = trueInput.value.trim() || this.t('ifDefaultTrue');
                const vFalse = falseInput.value.trim() || this.t('ifDefaultFalse');
                previewEl.textContent = `=IF(${t}, ${vTrue}, ${vFalse})`;
            };
            updatePreview();

            testInput.oninput = updatePreview;
            trueInput.oninput = updatePreview;
            falseInput.oninput = updatePreview;

            testInput.focus();

            const apply = () => {
                const t = testInput.value.trim();
                const vTrue = trueInput.value.trim();
                const vFalse = falseInput.value.trim();
                if (!t) {
                    alert(this.t('ifMissingCond'));
                    testInput.focus();
                    return;
                }
                const formula = `=IF(${t}, ${vTrue || '""'}, ${vFalse || '""'})`;
                const sheet = this.getActiveSheet();
                if (sheet) {
                    this.takeSnapshot();
                    sheet.setCell(this.selection.activeR, this.selection.activeC, formula);
                    sheet.recomputeFormulas();
                    this.render();
                    this._onSelectionChange();
                    if (this.hook?.updated) this.hook.updated();
                }
                modal.style.display = 'none';
            };

            if (btnApply) btnApply.onclick = apply;
            if (btnCancel) btnCancel.onclick = () => { modal.style.display = 'none'; };
            if (btnClose) btnClose.onclick = () => { modal.style.display = 'none'; };

            testInput.onkeydown = (e) => { if (e.key === 'Enter') apply(); };
            trueInput.onkeydown = (e) => { if (e.key === 'Enter') apply(); };
            falseInput.onkeydown = (e) => { if (e.key === 'Enter') apply(); };
        }

        openMoreFunctionsModal() {
            this.closeAllModals();
            if (!this.functionsModal) {
                this.functionsModal = this.container.querySelector('#odinsheet-functions-modal');
            }
            if (!this.functionsModal) return;

            const modal = this.functionsModal;
            modal.style.display = 'flex';
            if (!modal._hasCustomPosition) {
                const stageW = this.stage ? this.stage.clientWidth : 600;
                const left = Math.max(30, Math.floor((stageW - 620) / 2));
                modal.style.left = `${left}px`;
                modal.style.top = '50px';
                modal.style.transform = 'none';
            }
            this.makeModalDraggable(modal, modal.querySelector('.odinsheet-modal-wizard-header'));

            const catalog = [
                { name: "SUM", cat: "MATH", desc: this.tFnDesc("SUM"), syntax: "SUM(number1, [number2], ...)", example: "=SUM(A1:A10)", defaultArgs: "A1:A10" },
                { name: "AVERAGE", cat: "STAT", desc: this.tFnDesc("AVERAGE"), syntax: "AVERAGE(number1, [number2], ...)", example: "=AVERAGE(B1:B10)", defaultArgs: "B1:B10" },
                { name: "COUNT", cat: "STAT", desc: this.tFnDesc("COUNT"), syntax: "COUNT(value1, [value2], ...)", example: "=COUNT(C1:C10)", defaultArgs: "C1:C10" },
                { name: "COUNTA", cat: "STAT", desc: this.tFnDesc("COUNTA"), syntax: "COUNTA(value1, [value2], ...)", example: "=COUNTA(A1:A10)", defaultArgs: "A1:A10" },
                { name: "MAX", cat: "STAT", desc: this.tFnDesc("MAX"), syntax: "MAX(number1, [number2], ...)", example: "=MAX(A1:A10)", defaultArgs: "A1:A10" },
                { name: "MIN", cat: "STAT", desc: this.tFnDesc("MIN"), syntax: "MIN(number1, [number2], ...)", example: "=MIN(A1:A10)", defaultArgs: "A1:A10" },
                { name: "MEDIAN", cat: "STAT", desc: this.tFnDesc("MEDIAN"), syntax: "MEDIAN(number1, [number2], ...)", example: "=MEDIAN(B2:B10)", defaultArgs: "B2:B10" },
                { name: "SUMIF", cat: "STAT", desc: this.tFnDesc("SUMIF"), syntax: "SUMIF(range, criteria, [sum_range])", example: "=SUMIF(A2:A10, \"East\", B2:B10)", defaultArgs: "A2:A10, \">100\", B2:B10" },
                { name: "COUNTIF", cat: "STAT", desc: this.tFnDesc("COUNTIF"), syntax: "COUNTIF(range, criteria)", example: "=COUNTIF(B2:B10, \">=60\")", defaultArgs: "B2:B10, \">=60\"" },
                { name: "AVERAGEIF", cat: "STAT", desc: this.tFnDesc("AVERAGEIF"), syntax: "AVERAGEIF(range, criteria, [average_range])", example: "=AVERAGEIF(A2:A10, \"East\", B2:B10)", defaultArgs: "A2:A10, \"East\", B2:B10" },
                { name: "SUMIFS", cat: "STAT", desc: this.tFnDesc("SUMIFS"), syntax: "SUMIFS(sum_range, criteria_range1, criteria1, ...)", example: "=SUMIFS(C2:C10, A2:A10, \"East\", B2:B10, \">100\")", defaultArgs: "C2:C10, A2:A10, \"East\", B2:B10, \">100\"" },
                { name: "COUNTIFS", cat: "STAT", desc: this.tFnDesc("COUNTIFS"), syntax: "COUNTIFS(criteria_range1, criteria1, ...)", example: "=COUNTIFS(A2:A10, \"East\", B2:B10, \">=60\")", defaultArgs: "A2:A10, \"East\", B2:B10, \">=60\"" },
                { name: "AVERAGEIFS", cat: "STAT", desc: this.tFnDesc("AVERAGEIFS"), syntax: "AVERAGEIFS(average_range, criteria_range1, criteria1, ...)", example: "=AVERAGEIFS(C2:C10, A2:A10, \"East\", B2:B10, \">0\")", defaultArgs: "C2:C10, A2:A10, \"East\", B2:B10, \">0\"" },
                { name: "SUMPRODUCT", cat: "MATH", desc: this.tFnDesc("SUMPRODUCT"), syntax: "SUMPRODUCT(array1, [array2], ...)", example: "=SUMPRODUCT(B2:B10, C2:C10)", defaultArgs: "B2:B10, C2:C10" },
                { name: "RANK", cat: "STAT", desc: this.tFnDesc("RANK"), syntax: "RANK(number, ref, [order])", example: "=RANK(B2, B2:B10)", defaultArgs: "B2, B2:B10" },
                { name: "LARGE", cat: "STAT", desc: this.tFnDesc("LARGE"), syntax: "LARGE(array, k)", example: "=LARGE(B2:B20, 2)", defaultArgs: "B2:B20, 2" },
                { name: "SMALL", cat: "STAT", desc: this.tFnDesc("SMALL"), syntax: "SMALL(array, k)", example: "=SMALL(B2:B20, 2)", defaultArgs: "B2:B20, 2" },
                { name: "STDEV.S", cat: "STAT", desc: this.tFnDesc("STDEV.S"), syntax: "STDEV.S(number1, [number2], ...)", example: "=STDEV.S(B2:B20)", defaultArgs: "B2:B20" },
                { name: "STDEV.P", cat: "STAT", desc: this.tFnDesc("STDEV.P"), syntax: "STDEV.P(number1, [number2], ...)", example: "=STDEV.P(B2:B20)", defaultArgs: "B2:B20" },
                { name: "ABS", cat: "MATH", desc: this.tFnDesc("ABS"), syntax: "ABS(number)", example: "=ABS(-15.5)", defaultArgs: "-10" },
                { name: "ROUND", cat: "MATH", desc: this.tFnDesc("ROUND"), syntax: "ROUND(number, num_digits)", example: "=ROUND(3.14159, 2)", defaultArgs: "A1, 2" },
                { name: "ROUNDUP", cat: "MATH", desc: this.tFnDesc("ROUNDUP"), syntax: "ROUNDUP(number, num_digits)", example: "=ROUNDUP(3.141, 2)", defaultArgs: "A1, 2" },
                { name: "ROUNDDOWN", cat: "MATH", desc: this.tFnDesc("ROUNDDOWN"), syntax: "ROUNDDOWN(number, num_digits)", example: "=ROUNDDOWN(3.149, 2)", defaultArgs: "A1, 2" },
                { name: "CEILING", cat: "MATH", desc: this.tFnDesc("CEILING"), syntax: "CEILING(number, significance)", example: "=CEILING(4.2, 1)", defaultArgs: "A1, 1" },
                { name: "FLOOR", cat: "MATH", desc: this.tFnDesc("FLOOR"), syntax: "FLOOR(number, significance)", example: "=FLOOR(4.8, 1)", defaultArgs: "A1, 1" },
                { name: "MOD", cat: "MATH", desc: this.tFnDesc("MOD"), syntax: "MOD(number, divisor)", example: "=MOD(10, 3)", defaultArgs: "A1, 2" },
                { name: "INT", cat: "MATH", desc: this.tFnDesc("INT"), syntax: "INT(number)", example: "=INT(8.9)", defaultArgs: "A1" },
                { name: "POWER", cat: "MATH", desc: this.tFnDesc("POWER"), syntax: "POWER(number, power)", example: "=POWER(2, 8)", defaultArgs: "A1, 2" },
                { name: "SQRT", cat: "MATH", desc: this.tFnDesc("SQRT"), syntax: "SQRT(number)", example: "=SQRT(64)", defaultArgs: "A1" },
                { name: "N", cat: "MATH", desc: this.tFnDesc("N"), syntax: "N(value)", example: "=N(A1)", defaultArgs: "A1" },
                { name: "XLOOKUP", cat: "LOOKUP", desc: this.tFnDesc("XLOOKUP"), syntax: "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])", example: "=XLOOKUP(A2, D2:D10, E2:E10, \"Not Found\")", defaultArgs: "A2, D2:D10, E2:E10, \"Not Found\"" },
                { name: "VLOOKUP", cat: "LOOKUP", desc: this.tFnDesc("VLOOKUP"), syntax: "VLOOKUP(lookup_value, table_array, col_index, [range_lookup])", example: "=VLOOKUP(A2, D1:F10, 2, FALSE)", defaultArgs: "A2, D1:F10, 2, FALSE" },
                { name: "HLOOKUP", cat: "LOOKUP", desc: this.tFnDesc("HLOOKUP"), syntax: "HLOOKUP(lookup_value, table_array, row_index, [range_lookup])", example: "=HLOOKUP(\"Total\", A1:Z10, 5, FALSE)", defaultArgs: "\"Key\", A1:Z10, 2, FALSE" },
                { name: "INDEX", cat: "LOOKUP", desc: this.tFnDesc("INDEX"), syntax: "INDEX(array, row_num, [column_num])", example: "=INDEX(A1:C10, 2, 3)", defaultArgs: "A1:C10, 1, 1" },
                { name: "MATCH", cat: "LOOKUP", desc: this.tFnDesc("MATCH"), syntax: "MATCH(lookup_value, lookup_array, [match_type])", example: "=MATCH(A1, B1:B10, 0)", defaultArgs: "A1, B1:B10, 0" },
                { name: "HYPERLINK", cat: "LOOKUP", desc: this.tFnDesc("HYPERLINK"), syntax: "HYPERLINK(link_location, [friendly_name])", example: this.t('fnExHyperlink'), defaultArgs: "\"https://example.com\", \"Link\"" },
                { name: "IF", cat: "LOGIC", desc: this.tFnDesc("IF"), syntax: "IF(logical_test, value_if_true, [value_if_false])", example: this.t('fnExIf'), defaultArgs: this.t('fnArgsIf') },
                { name: "IFS", cat: "LOGIC", desc: this.tFnDesc("IFS"), syntax: "IFS(logical_test1, value1, [logical_test2, value2], ...)", example: "=IFS(A1>=90, \"A\", A1>=80, \"B\", TRUE, \"C\")", defaultArgs: "A1>=90, \"A\", A1>=80, \"B\", TRUE, \"C\"" },
                { name: "SWITCH", cat: "LOGIC", desc: this.tFnDesc("SWITCH"), syntax: "SWITCH(expression, val1, res1, ..., [default])", example: this.t('fnExSwitch'), defaultArgs: "A1, \"A\", 1, \"B\", 2, 0" },
                { name: "AND", cat: "LOGIC", desc: this.tFnDesc("AND"), syntax: "AND(logical1, [logical2], ...)", example: "=AND(A1>0, B1<100)", defaultArgs: "A1>0, B1>0" },
                { name: "OR", cat: "LOGIC", desc: this.tFnDesc("OR"), syntax: "OR(logical1, [logical2], ...)", example: "=OR(A1=\"YES\", B1=\"OK\")", defaultArgs: "A1>0, B1>0" },
                { name: "NOT", cat: "LOGIC", desc: this.tFnDesc("NOT"), syntax: "NOT(logical)", example: "=NOT(A1>10)", defaultArgs: "A1>10" },
                { name: "IFERROR", cat: "LOGIC", desc: this.tFnDesc("IFERROR"), syntax: "IFERROR(value, value_if_error)", example: "=IFERROR(A1/B1, 0)", defaultArgs: "A1/B1, 0" },
                { name: "IFNA", cat: "LOGIC", desc: this.tFnDesc("IFNA"), syntax: "IFNA(value, value_if_na)", example: "=IFNA(XLOOKUP(A1, B1:B10, C1:C10), 0)", defaultArgs: "XLOOKUP(A1, B1:B10, C1:C10), 0" },
                { name: "ISNUMBER", cat: "LOGIC", desc: this.tFnDesc("ISNUMBER"), syntax: "ISNUMBER(value)", example: "=ISNUMBER(A1)", defaultArgs: "A1" },
                { name: "ISTEXT", cat: "LOGIC", desc: this.tFnDesc("ISTEXT"), syntax: "ISTEXT(value)", example: "=ISTEXT(A1)", defaultArgs: "A1" },
                { name: "ISBLANK", cat: "LOGIC", desc: this.tFnDesc("ISBLANK"), syntax: "ISBLANK(value)", example: "=ISBLANK(A1)", defaultArgs: "A1" },
                { name: "ISERROR", cat: "LOGIC", desc: this.tFnDesc("ISERROR"), syntax: "ISERROR(value)", example: "=ISERROR(A1/B1)", defaultArgs: "A1" },
                { name: "ISNA", cat: "LOGIC", desc: this.tFnDesc("ISNA"), syntax: "ISNA(value)", example: "=ISNA(A1)", defaultArgs: "A1" },
                { name: "CONCATENATE", cat: "TEXT", desc: this.tFnDesc("CONCATENATE"), syntax: "CONCATENATE(text1, [text2], ...)", example: "=CONCATENATE(A1, \" \", B1)", defaultArgs: "A1, B1" },
                { name: "TEXTJOIN", cat: "TEXT", desc: this.tFnDesc("TEXTJOIN"), syntax: "TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)", example: "=TEXTJOIN(\", \", TRUE, A2:A10)", defaultArgs: "\", \", TRUE, A2:A10" },
                { name: "TEXT", cat: "TEXT", desc: this.tFnDesc("TEXT"), syntax: "TEXT(value, format_text)", example: "=TEXT(A2, \"yyyy-mm\")", defaultArgs: "A2, \"0.0%\"" },
                { name: "LEFT", cat: "TEXT", desc: this.tFnDesc("LEFT"), syntax: "LEFT(text, [num_chars])", example: "=LEFT(A1, 3)", defaultArgs: "A1, 2" },
                { name: "RIGHT", cat: "TEXT", desc: this.tFnDesc("RIGHT"), syntax: "RIGHT(text, [num_chars])", example: "=RIGHT(A1, 4)", defaultArgs: "A1, 2" },
                { name: "MID", cat: "TEXT", desc: this.tFnDesc("MID"), syntax: "MID(text, start_num, num_chars)", example: "=MID(A1, 2, 4)", defaultArgs: "A1, 1, 3" },
                { name: "LEN", cat: "TEXT", desc: this.tFnDesc("LEN"), syntax: "LEN(text)", example: "=LEN(A1)", defaultArgs: "A1" },
                { name: "TRIM", cat: "TEXT", desc: this.tFnDesc("TRIM"), syntax: "TRIM(text)", example: "=TRIM(A1)", defaultArgs: "A1" },
                { name: "UPPER", cat: "TEXT", desc: this.tFnDesc("UPPER"), syntax: "UPPER(text)", example: "=UPPER(\"odin\")", defaultArgs: "A1" },
                { name: "LOWER", cat: "TEXT", desc: this.tFnDesc("LOWER"), syntax: "LOWER(text)", example: "=LOWER(\"ODIN\")", defaultArgs: "A1" },
                { name: "PROPER", cat: "TEXT", desc: this.tFnDesc("PROPER"), syntax: "PROPER(text)", example: "=PROPER(\"odin sheet\")", defaultArgs: "A1" },
                { name: "SUBSTITUTE", cat: "TEXT", desc: this.tFnDesc("SUBSTITUTE"), syntax: "SUBSTITUTE(text, old_text, new_text, [instance_num])", example: "=SUBSTITUTE(A1, \"-\", \"/\")", defaultArgs: "A1, \"-\", \"/\"" },
                { name: "REPLACE", cat: "TEXT", desc: this.tFnDesc("REPLACE"), syntax: "REPLACE(old_text, start_num, num_chars, new_text)", example: "=REPLACE(A2, 4, 4, \"****\")", defaultArgs: "A2, 4, 4, \"****\"" },
                { name: "FIND", cat: "TEXT", desc: this.tFnDesc("FIND"), syntax: "FIND(find_text, within_text, [start_num])", example: "=FIND(\"-\", A1)", defaultArgs: "\"-\", A1" },
                { name: "SEARCH", cat: "TEXT", desc: this.tFnDesc("SEARCH"), syntax: "SEARCH(find_text, within_text, [start_num])", example: "=SEARCH(\"abc\", A1)", defaultArgs: "\"abc\", A1" },
                { name: "VALUE", cat: "TEXT", desc: this.tFnDesc("VALUE"), syntax: "VALUE(text)", example: "=VALUE(\"1,250.5\")", defaultArgs: "A1" },
                { name: "TODAY", cat: "DATE", desc: this.tFnDesc("TODAY"), syntax: "TODAY()", example: "=TODAY()", defaultArgs: "" },
                { name: "NOW", cat: "DATE", desc: this.tFnDesc("NOW"), syntax: "NOW()", example: "=NOW()", defaultArgs: "" },
                { name: "DATE", cat: "DATE", desc: this.tFnDesc("DATE"), syntax: "DATE(year, month, day)", example: "=DATE(2026, 5, 15)", defaultArgs: "2026, 1, 1" },
                { name: "YEAR", cat: "DATE", desc: this.tFnDesc("YEAR"), syntax: "YEAR(serial_number)", example: "=YEAR(TODAY())", defaultArgs: "TODAY()" },
                { name: "MONTH", cat: "DATE", desc: this.tFnDesc("MONTH"), syntax: "MONTH(serial_number)", example: "=MONTH(TODAY())", defaultArgs: "TODAY()" },
                { name: "DAY", cat: "DATE", desc: this.tFnDesc("DAY"), syntax: "DAY(serial_number)", example: "=DAY(TODAY())", defaultArgs: "TODAY()" },
                { name: "EDATE", cat: "DATE", desc: this.tFnDesc("EDATE"), syntax: "EDATE(start_date, months)", example: "=EDATE(A2, 6)", defaultArgs: "A2, 1" },
                { name: "EOMONTH", cat: "DATE", desc: this.tFnDesc("EOMONTH"), syntax: "EOMONTH(start_date, months)", example: "=EOMONTH(A2, 0)", defaultArgs: "A2, 0" },
                { name: "DATEDIF", cat: "DATE", desc: this.tFnDesc("DATEDIF"), syntax: "DATEDIF(start_date, end_date, unit)", example: "=DATEDIF(A2, TODAY(), \"Y\")", defaultArgs: "A2, TODAY(), \"D\"" },
                { name: "WEEKDAY", cat: "DATE", desc: this.tFnDesc("WEEKDAY"), syntax: "WEEKDAY(serial_number, [return_type])", example: "=WEEKDAY(A2, 2)", defaultArgs: "A2, 2" },
                { name: "NETWORKDAYS", cat: "DATE", desc: this.tFnDesc("NETWORKDAYS"), syntax: "NETWORKDAYS(start_date, end_date, [holidays])", example: "=NETWORKDAYS(A2, B2)", defaultArgs: "A2, B2" },
                { name: "PMT", cat: "FIN", desc: this.tFnDesc("PMT"), syntax: "PMT(rate, nper, pv, [fv], [type])", example: "=PMT(5%/12, 360, 1000000)", defaultArgs: "5%/12, 360, 1000000" },
                { name: "NPV", cat: "FIN", desc: this.tFnDesc("NPV"), syntax: "NPV(rate, value1, [value2], ...)", example: "=NPV(8%, B2:B6)", defaultArgs: "8%, B2:B6" },
                { name: "IRR", cat: "FIN", desc: this.tFnDesc("IRR"), syntax: "IRR(values, [guess])", example: "=IRR(B2:B7)", defaultArgs: "B2:B7" }
            ];

            let activeCat = 'ALL';
            let selectedFn = catalog[0];

            const searchInput = modal.querySelector('#func-search-input');
            const listContainer = modal.querySelector('#func-list-container');
            const detailContainer = modal.querySelector('#func-detail-container');
            const btnInsert = modal.querySelector('#func-btn-apply');
            const btnCancel = modal.querySelector('#func-btn-cancel');
            const btnClose = modal.querySelector('#func-modal-close');

            this.updateModalsI18n();

            const esc = (s) => core.escapeHtml
                ? core.escapeHtml(s)
                : String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

            const renderDetail = (fn) => {
                selectedFn = fn;
                detailContainer.innerHTML = `
                    <div style="display:flex; justify-content:space-between; align-items:center; border-bottom: 1px solid var(--border-color); padding-bottom: 8px;">
                        <span style="font-size: 16px; font-weight: bold; color: var(--btn-bg);">${esc(fn.name)}</span>
                        <span style="font-size: 11px; padding: 2px 8px; border-radius: 10px; background: var(--bg-color); border: 1px solid var(--border-color); color: var(--btn-bg); font-weight: 600;">${esc(fn.cat)}</span>
                    </div>
                    <div>
                        <div style="font-size: 11px; color: var(--text-color); opacity: 0.8; font-weight: 600; margin-bottom: 2px;">${esc(this.t('funcSyntaxLabel'))}</div>
                        <code style="display: block; font-family: monospace; font-size: 12px; background: var(--input-bg); border: 1px solid var(--border-color); padding: 6px 10px; border-radius: 4px; color: var(--text-color);">${esc(fn.syntax)}</code>
                    </div>
                    <div>
                        <div style="font-size: 11px; color: var(--text-color); opacity: 0.8; font-weight: 600; margin-bottom: 2px;">${esc(this.t('funcDescLabel'))}</div>
                        <div style="font-size: 13px; line-height: 1.5; color: var(--text-color);">${esc(fn.desc)}</div>
                    </div>
                    <div>
                        <div style="font-size: 11px; color: var(--text-color); opacity: 0.8; font-weight: 600; margin-bottom: 2px;">${esc(this.t('funcExampleLabel'))}</div>
                        <code style="display: block; font-family: monospace; font-size: 12px; background: var(--input-bg); border: 1px dashed var(--btn-bg); padding: 6px 10px; border-radius: 4px; color: var(--btn-bg);">${esc(fn.example)}</code>
                    </div>
                `;
            };

            const renderList = () => {
                const query = (searchInput.value || '').trim().toUpperCase();
                listContainer.innerHTML = '';

                const filtered = catalog.filter(it => {
                    const matchCat = (activeCat === 'ALL' || it.cat === activeCat || (activeCat === 'MATH' && it.cat === 'STAT'));
                    const matchQuery = !query || it.name.includes(query) || it.desc.toUpperCase().includes(query);
                    return matchCat && matchQuery;
                });

                filtered.forEach(fn => {
                    const row = document.createElement('div');
                    row.className = `odinsheet-fn-item ${fn.name === selectedFn?.name ? 'selected' : ''}`;
                    row.innerHTML = `
                        <div style="font-weight: 600; font-size: 13px; color: var(--text-color);">${esc(fn.name)}</div>
                        <div style="font-size: 11px; color: var(--text-color); opacity: 0.7; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">${esc(fn.desc)}</div>
                    `;
                    row.addEventListener('click', () => {
                        listContainer.querySelectorAll('.odinsheet-fn-item').forEach(el => el.classList.remove('selected'));
                        row.classList.add('selected');
                        renderDetail(fn);
                    });
                    row.addEventListener('dblclick', () => {
                        insertFn(fn);
                    });
                    listContainer.appendChild(row);
                });

                if (filtered.length > 0 && !filtered.some(f => f.name === selectedFn?.name)) {
                    renderDetail(filtered[0]);
                    const firstEl = listContainer.querySelector('.odinsheet-fn-item');
                    if (firstEl) firstEl.classList.add('selected');
                }
            };

            modal._refreshI18n = () => {
                catalog.forEach(fn => {
                    fn.desc = this.tFnDesc(fn.name);
                });
                renderList();
                if (selectedFn) renderDetail(selectedFn);
            };

            const insertFn = (fn) => {
                const targetFn = fn || selectedFn;
                if (!targetFn) return;
                const formula = `=${targetFn.name}(${targetFn.defaultArgs || ''})`;
                const sheet = this.getActiveSheet();
                if (sheet) {
                    this.takeSnapshot();
                    sheet.setCell(this.selection.activeR, this.selection.activeC, formula);
                    sheet.recomputeFormulas();
                    this.render();
                    this._onSelectionChange();
                    if (this.hook?.updated) this.hook.updated();
                }
                modal.style.display = 'none';
            };

            const catBtns = modal.querySelectorAll('.odinsheet-fn-cat-btn');
            catBtns.forEach(btn => {
                btn.classList.toggle('active', (btn.dataset.cat || '').toUpperCase() === 'ALL');
                btn.onclick = () => {
                    catBtns.forEach(b => b.classList.remove('active'));
                    btn.classList.add('active');
                    activeCat = (btn.dataset.cat || 'ALL').toUpperCase();
                    renderList();
                };
            });

            searchInput.value = '';
            searchInput.oninput = renderList;
            if (btnInsert) btnInsert.onclick = () => insertFn(selectedFn);
            if (btnCancel) btnCancel.onclick = () => { modal.style.display = 'none'; };
            if (btnClose) btnClose.onclick = () => { modal.style.display = 'none'; };

            renderDetail(catalog[0]);
            renderList();
            searchInput.focus();
        }

        closeAllModals() {
            if (this.ifWizardModal) this.ifWizardModal.style.display = 'none';
            if (this.functionsModal) this.functionsModal.style.display = 'none';
            const linkModal = this.container.querySelector('#odinsheet-insertLink-dialog');
            if (linkModal) linkModal.style.display = 'none';
            const srModal = this.container.querySelector('#odinsheet-search-replace-modal');
            if (srModal) srModal.style.display = 'none';
            const filterModal = this.container.querySelector('#odinsheet-filter-modal');
            if (filterModal) filterModal.style.display = 'none';
            this.closeCustomScreenshotModal();
            this.closePrintPreviewModal();
            if (this.dropdownMenu) this.dropdownMenu.style.display = 'none';
            if (this.cellContextMenu) this.cellContextMenu.style.display = 'none';
            if (this.sheetContextMenu) this.sheetContextMenu.style.display = 'none';
            if (this.colorPalette) this.colorPalette.style.display = 'none';
            if (this.moreBtnDiv) this.moreBtnDiv.style.display = 'none';
            if (this._currentEditingPostil) {
                const { r, c } = this._currentEditingPostil;
                const sheet = this.getActiveSheet();
                const cl = sheet?.getCell(r, c);
                if (cl && !cl.ps?.isShow) {
                    this.hidePostilBox(r, c);
                }
                this._currentEditingPostil = null;
            }
            if (this.postilShowBoxs) {
                this.postilShowBoxs.querySelectorAll('.odinsheet-postil-show-active').forEach(b => {
                    b.classList.remove('odinsheet-postil-show-active');
                });
            }
        }

        makeModalDraggable(modalEl, headerEl) {
            if (core?.makeDraggable) {
                core.makeDraggable(modalEl, headerEl);
            }
        }

        destroy() {
            if (this.rafId) cancelAnimationFrame(this.rafId);
            this._cancelTouchMomentum();
            if (this._orientationResizeTimer) {
                clearTimeout(this._orientationResizeTimer);
                this._orientationResizeTimer = 0;
            }
            if (this._abortController) {
                this._abortController.abort();
                this._abortController = null;
            }
            if (this._themeObserver) {
                this._themeObserver.disconnect();
                this._themeObserver = null;
            }
            if (this._toolbarResizeObserver) {
                this._toolbarResizeObserver.disconnect();
                this._toolbarResizeObserver = null;
            }
            if (this.container) this.container.innerHTML = '';
            this.sheets.clear();
            this.sheetOrder = [];
        }
    }

    // =========================================================================
    // 6. 全局单例门面 (window.OdinSheet & window.odinsheet)
    // =========================================================================
    let activeInstance = null;

    const OdinSheet = {
        FONT_SIZES,
        FONT_FAMILIES,
        create(options) {
            if (activeInstance) {
                try { activeInstance.destroy(); } catch (_) {}
            }
            activeInstance = new OdinSheetInstance(options);
            return activeInstance;
        },
        getInstance() {
            return activeInstance;
        }
    };

    global.OdinSheet = OdinSheet;
    global.OdinSheetModel = OdinSheetModel;
    global.OdinSheetInstance = OdinSheetInstance;

    // 透明代理至当前活动实例，使 window.odinsheet 可在重建实例后保持引用有效
    const facadeHandler = {
        get(target, prop) {
            if (prop === 'create') return (opt) => OdinSheet.create(opt);
            if (prop === 'destroy') return () => {
                if (activeInstance) activeInstance.destroy();
                activeInstance = null;
            };
            if (prop === 'getInstance') return () => activeInstance;
            const inst = activeInstance;
            if (inst) {
                if (typeof inst[prop] === 'function') {
                    return inst[prop].bind(inst);
                }
                return inst[prop];
            }
            return undefined;
        },
        set(target, prop, value) {
            if (activeInstance) {
                activeInstance[prop] = value;
                return true;
            }
            target[prop] = value;
            return true;
        }
    };

    global.odinsheet = new Proxy({}, facadeHandler);

})(typeof window !== 'undefined' ? window : globalThis);
