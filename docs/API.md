# OdinSheet Agent (OSA) - API Reference Manual

**English** | [简体中文](./API.zh-CN.md)

> Official technical reference for the **OdinSheet** spreadsheet engine and **OSA (OdinSheet Agent)** privileged capabilities.
> Built around the philosophy of *Great Simplicity*—every API is designed to be cohesive, low-friction, and unambiguous.

---

## 1. Core Addressing & Coordinate Conventions

### 1.1 Unified Sheet Identifiers (Eliminating `index` vs. `order` Drift)
Traditional spreadsheet libraries maintain disconnected string `index` and numeric `order` values that frequently go out of sync. OdinSheet resolves this cleanly:
*   **Immutable Unique ID (`sheet.id`)**: Every worksheet receives a globally unique, immutable ID at creation time (e.g. `sheet_16999_abc`).
*   **Display Name (`sheet.name`)**: Unique user-visible tab name (e.g. `Sheet1`, `Financial Summary`).
*   **Display Position (`sheet.order`)**: Used strictly as the 0-based visual ordering index for bottom tabs.
*   **Polymorphic Sheet Reference (`sheetRef`)**: All sheet-scoped APIs accept an adaptive `sheetRef` parameter:
    1.  If a `string` is passed, matches `id` first, then `name`;
    2.  If a `number` is passed, resolves by `order`;
    3.  If omitted or `null` / `undefined`, targets the current active worksheet (`activeSheet`).

### 1.2 Coordinate Systems
*   **JavaScript APIs**: Strictly **0-based** integer coordinates—Row 1 is `0`, Column A is `0`.
*   **A1 Notation**: Letter column labels (`A=0`, `B=1`, ...) and 1-based row numbers (`1=0`, `2=1`, ...). For example, `A1` maps to `(r=0, c=0)` and `B2:D5` maps to `{ row: [1, 4], column: [1, 3] }`.

---

## 2. OdinSheet Core Spreadsheet APIs

Core operations are exposed on the global singleton `window.odinsheet`.

### 2.1 Cell Operations

#### `getCellValue(row, column, setting)`
Reads the value of a target cell.
*   **Parameters**:
    *   `row` (`number`): 0-based row index.
    *   `column` (`number`): 0-based column index.
    *   `setting` (`object | string | number`, optional):
        *   `type` (`string`): `'v'` (raw value, default) or `'m'` (formatted display text).
        *   `sheet` (`string | number`): Target worksheet reference (also accepts passing a sheet name or index directly).
*   **Returns**: `string | number | boolean | null`
*   **Example**:
    ```javascript
    const val = odinsheet.getCellValue(0, 0); // Raw value of A1
    const txt = odinsheet.getCellValue(0, 0, { type: 'm' });
    const s2Val = odinsheet.getCellValue(0, 0, 'Sheet2'); // Direct sheet name
    ```

#### `readCell(sheetOrR, rOrC, maybeC)`
Fault-tolerant polymorphic cell reader exposed on `OSA.core`, global scope, and the Agent sandbox (not a `window.odinsheet` instance method).
*   **Signatures**:
    *   `readCell("A1")` or `readCell("Sheet1!B2")`: Reads via A1 reference string;
    *   `readCell(r, c)`: Reads a cell object from the active sheet using 0-based coordinates;
    *   `readCell(sheet, r, c)`: Reads a cell object from the specified sheet object or name.
*   **Returns**: `CellObject | null`

#### `getPlainCellText(cellOrSheet, r?, c?)` / `getPlainCellNumber(cellOrSheet, r?, c?)` / `isCellEmpty(cellOrSheet, r?, c?)`
Fast helpers to extract plain display text, valid numbers (strictly excluding booleans and whitespace-only strings), or emptiness checks. Mounted on `OSA.core`, global scope, and the Agent sandbox (not `window.odinsheet` instance methods). Supports three forms:
*   `getPlainCellText(cell)`: Accepts a cell object directly;
*   `getPlainCellText(r, c)`: Uses 0-based coordinates on the active sheet;
*   `getPlainCellText(sheet, r, c)`: Targets a specific sheet (object, name, or index) and 0-based coordinates.

#### `setCellValue(row, column, value, setting)`
Writes a value, formula, or styled cell object. If coordinates exceed current bounds, the engine **expands dynamically** without manual allocation.
*   **Parameters**:
    *   `row` (`number`): 0-based row index.
    *   `column` (`number`): 0-based column index.
    *   `value` (`any`): String, number, formula (starting with `=`), or cell object `{ v, m, f, bg, fc, bl, it, un, cl, fs, ff, ht, vt, tb, tr, ct, ps, link, linkTooltip }`.
    *   `setting` (`object | string | number`, optional): `{ sheet, isRefresh: true }`, or a direct sheet reference.
*   **Formula Engine**: Built-in support for ~80 high-frequency Excel functions (including `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MAX`, `MIN`, `MEDIAN`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `SUMPRODUCT`, `VLOOKUP`, `HLOOKUP`, `XLOOKUP`, `INDEX`, `MATCH`, `IF`, `IFS`, `SWITCH`, `IFERROR`, `IFNA`, `AND`, `OR`, `NOT`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `ABS`, `CEILING`, `FLOOR`, `MOD`, `INT`, `POWER`, `SQRT`, `RANK`, `LARGE`, `SMALL`, `STDEV.S`, `STDEV.P`, text & formatting functions `TEXT`/`TEXTJOIN`/`REPLACE`, date functions `EDATE`/`EOMONTH`/`DATEDIF`/`WEEKDAY`/`NETWORKDAYS`, financial functions `PMT`/`NPV`/`IRR`, type checks, and `HYPERLINK`), covering everyday office, finance, and HR workflows with cross-sheet references and `#CYCLE!` circular-reference detection.
*   **Example**:
    ```javascript
    odinsheet.setCellValue(0, 0, "Total Revenue");
    odinsheet.setCellValue(1, 0, 15000);
    odinsheet.setCellValue(2, 0, "=SUM(A1:A2)"); // Write formula
    odinsheet.setCellValue(0, 0, { v: "Highlight", bg: "#fef08a", bl: 1 }); // Styled cell object
    ```

#### `clearCell(row, column, setting)`
Clears both value and styling of a cell. Accepts `setting` to target a specific sheet.

---

### 2.2 Batch Range Operations

#### `getRangeValue(setting)`
Reads a 2D cell matrix from a range.
*   **Parameters**:
    *   `setting` (`object`): `{ range: { row: [r0, r1], column: [c0, c1] }, sheet }`. Defaults to the current user selection if `range` is omitted.
*   **Returns**: `CellObject[][]`

#### `setRangeValue(matrix, setting)`
High-speed batch write for a 2D cell matrix; also accepts a 1D row or column vector when `range` spans a single row or single column. Strongly preferred over single-cell loops.
*   **Parameters**:
    *   `matrix` (`Array<Array<any>> | Array<any>`): Flat 2D array or single-row/single-column 1D array.
    *   `setting` (`object`): `{ range: { row: [r0, r1] | r, column: [c0, c1] | c }, sheet, isRefresh: true }` (also accepts A1 strings or range arrays).
*   **Example**:
    ```javascript
    const data = [
        ["Month", "Sales", "Net Profit"],
        ["Jan", 12000, 3000],
        ["Feb", 18000, 5200]
    ];
    odinsheet.setRangeValue(data, { range: { row: [0, 2], column: [0, 2] } });
    ```

#### `clearRange(setting)`
Clears values and styles for a specified range, current selection, or entire worksheet (accepts `{ range, sheet }`, an A1 string, or `{ row, column }`; passing `{ sheet }` alone clears the entire target sheet).

#### `setCellFormat(row, column, attrOrMap, value?, setting?)` / `setRangeFormat(attrOrMap, value?, setting?)`
Applies style attributes to a cell or range. Accepts either a single `(attr, val)` pair or a style map `{ bg, fc, bl, tr, ... }` with automatic key validation.
*   **Supported Style Attributes (`attr`)**:
    *   `bg`: Fill background color (e.g. `"#fee2e2"`)
    *   `fc`: Font color (e.g. `"#991b1b"`)
    *   `bl`: Bold (`1` / `true` bold, `0` / `false` regular)
    *   `it`: Italic (`1` / `true` italic, `0` / `false` regular)
    *   `un`: Underline (`1` on, `0` off)
    *   `cl`: Strikethrough (`1` on, `0` off)
    *   `fs`: Font size in pt (e.g. `14`)
    *   `ff`: Font family name (e.g. `"Inter"`, `"Microsoft YaHei"`)
    *   `ht`: Horizontal alignment (`0` / `"center"`, `1` / `"left"`, `2` / `"right"`)
    *   `vt`: Vertical alignment (`0` / `"middle"`, `1` / `"top"`, `2` / `"bottom"`)
    *   `tb`: Text wrapping (`1` / `"wrap"`, `0` / `"overflow"`, `2` / `"clip"`)
    *   `tr`: Text rotation (`0` / `"none"`, `1` / `"up45"` +45°, `2` / `"down45"` -45°, `3` / `"vertical"`, `4` / `"up90"` +90°, `5` / `"down90"` -90°)
    *   `ct`: Number/date format object `{ fa, t }` or format mask string (e.g. `"#,##0.00"`, `"0.00%"`, `"$#,##0.00"`, `"yyyy-MM-dd"`, `"@"`; when set to `"@"`, writing `"=..."` stores literal text without formula evaluation)
    *   `ps`: Cell note/comment `{ value: "Note text", isShow: false }` (also normalizes plain strings)
    *   `link` / `linkTooltip`: Cell hyperlink (e.g. `"#Sheet2!A1"` or `"https://..."`) and hover tooltip
*   **Example**:
    ```javascript
    // Bold the header row with a blue fill (range accepts A1 strings or { row, column } objects)
    odinsheet.setRangeFormat("bg", "#e0e7ff", { range: "A1:F1" });
    odinsheet.setRangeFormat("bl", 1, { range: { row: [0, 0], column: [0, 5] } });
    ```

#### `applyNumberFormat(fmtStr, setting)`
Applies a number or date display format to the selection or target range (e.g. `"#,##0.00"`, `"0.00%"`, `"$#,##0.00"`, `"¥#,##0.00"`, `"yyyy-MM-dd"`, `"@"`, `"general"`).

#### `getCellFormat` / `getRangeFormat`
Reads a dictionary of style attributes (`bg`, `fc`, `ff`, `fs`, `bl`, `it`, `un`, `cl`, `ht`, `vt`, `tr`, `tb`, `ct`) for a cell or range.
*   `odinsheet` instance signatures: `odinsheet.getCellFormat(row, column, setting?)`, `odinsheet.getRangeFormat(setting?)`.
*   Sandbox / `OSA.apis` signatures: `getCellFormat(row, column, sheetRef?)` (also accepts `{ sheet }`), `getRangeFormat(range?, sheetRef?)` (also accepts `{ range, sheet }`).

#### `mergeRange` / `unmergeRange` / `setRangeMerge` / `cancelRangeMerge`
Merges or unmerges cells. Both `odinsheet` and sandbox helpers accept target ranges or merge-mode keywords:
*   **Example**:
    ```javascript
    odinsheet.setRangeMerge("merge-all", { range: { row: [0, 0], column: [0, 3] } });
    odinsheet.mergeRange("A1:D1"); // Or mergeRange("all" | "h" | "v") on current selection
    mergeRange("A1:D1", "Sheet2"); // Sandbox / OSA.apis shorthand
    unmergeRange("A1:D1");
    ```

---

### 2.3 Layout & Worksheet Management

#### `setColumnWidth(colOrMap, widthOrEndCol, settingOrWidth?, extraSetting?)` / `setRowHeight(rowOrMap, heightOrEndRow, settingOrHeight?, extraSetting?)`
Sets column widths or row heights. Supports single index, contiguous range `(startIdx, endIdx, sizePx, setting?)`, or batch index-to-size maps.
*   **Example**:
    ```javascript
    odinsheet.setColumnWidth(0, 120); // Set Column A to 120px
    odinsheet.setColumnWidth(0, 3, 110); // Set Columns A–D to 110px
    odinsheet.setColumnWidth({ 0: 100, 1: 150, 2: 200 }); // Batch map
    odinsheet.setRowHeight(0, 36); // Set Row 1 height to 36px
    ```

#### `setFrozen(type, rowFocus, colFocus, sheetRef)` / `cancelFrozen(sheetRef)`
Freezes or unfreezes panes. If the freeze boundary intersects a merged region, `rowFocus` / `colFocus` automatically expands to avoid splitting merged cells.
*   **Parameters**:
    *   `type` (`string`): `'row'` (freeze top rows), `'col'` (freeze left columns), `'both'` (freeze both), `'cancel'` (unfreeze).
    *   `rowFocus` (`number | string | object`, optional): 0-based inclusive last frozen row index (default `0`, i.e., Row 1). Passing a sheet name (e.g. `'Sheet2'`) or `{ sheet }` automatically resolves as `sheetRef` with default top-row freeze.
    *   `colFocus` (`number`, optional): 0-based inclusive last frozen column index (default `0`, i.e., Column A).
    *   `sheetRef` (`string | number`, optional): Target worksheet reference (defaults to active sheet).

#### `addSheet(name, isSwitch)` / `switchSheet(sheetRef)` / `deleteSheet(sheetRef)` / `renameSheet(oldRef, newName)`
Worksheet lifecycle operations.
*   **Example**:
    ```javascript
    odinsheet.addSheet("Analysis"); // Create and focus
    odinsheet.switchSheet("Sheet1"); // Switch back to Sheet1
    odinsheet.renameSheet("Analysis", "2026 Summary");
    odinsheet.deleteSheet("2026 Summary");
    ```

---

## 3. Privileged APIs

High-level automation primitives designed for LLMs, scripted workflows, and data analysis. Exposed in clean `camelCase` on both `OSA.apis` and the root scope of the Agent execution sandbox.

### 3.1 Worksheet & Viewport Lifecycle

#### `addSheet(name, isSwitch = true)` / `copySheet(sourceSheetRef?, newName?, isSwitch = true)`
Creates a new worksheet or deep-clones an existing worksheet (preserving all cells, formulas, styles, merges, and frozen panes; switches focus to the new sheet unless `isSwitch = false`). Calling `copySheet("Sheet2")` with an existing sheet name clones that sheet with an auto-generated copy name.
*   **Example**:
    ```javascript
    addSheet("2026 Budget");
    copySheet("2026 Budget", "2026 Budget (Copy)"); // Atomic full-sheet clone
    ```

#### `switchSheet(sheetRef)`
Switches the active worksheet by immutable ID, name, or order index, automatically syncing chart visibility.
*   **Example**: `switchSheet("2026 Budget");`

#### `deleteSheet(sheetRef)` / `renameSheet(oldRef, newName)`
Safely deletes or renames a worksheet while updating linked formulas and cleaning up associated charts.

#### `setSheetColor(color, sheetRef?)`
Sets or resets the tab color of the target (or active) worksheet (pass `""`, `null`, `'reset'`, or `'none'` to restore default), recorded in the Undo stack.

#### `hideSheet(sheetRef)` / `showSheet(sheetRef)`
Hides or unhides a worksheet.

#### `setFrozen(type, rowFocus, colFocus, sheetRef)` / `cancelFrozen(sheetRef)`
Freezes panes (`'row' | 'col' | 'both' | 'cancel'`) on the active or specified worksheet.

#### `setColWidth(colIdxOrMap, widthOrEndCol, widthOrSheetRef?, sheetRef?)` / `setRowHeight(rowIdxOrMap, heightOrEndRow, heightOrSheetRef?, sheetRef?)`
Sets column widths or row heights via single index, contiguous range `(startIdx, endIdx, sizePx, sheetRef?)`, or batch map `{ 0: 120, 1: 150 }` with polymorphic `sheetRef`.

---

### 3.2 Structural Row/Column Edits, Sorting & Filtering

#### `insertRow(row, count = 1, sheetRef)` / `deleteRow(row, count = 1, sheetRef)`
Atomically inserts or deletes rows at `row`, automatically shifting downstream cells, merges, row heights, borders, filters, and formula references. `count` defaults to `1`; if omitted, a sheet name can be passed as the 2nd argument (e.g. `insertRow(0, "Sheet2")`).
*   **Example**:
    ```javascript
    insertRow(0, 1); // Insert a blank title row above Row 1
    insertRow(0, "Data"); // Insert 1 row at top of "Data" sheet
    deleteRow(5, 2); // Delete rows 6 and 7 (0-based 5, 6)
    ```

#### `insertCol(col, count = 1, sheetRef)` / `deleteCol(col, count = 1, sheetRef)`
Atomically inserts or deletes columns, shifting column widths, merges, filters, charts, and formulas. `col` accepts a 0-based index or column letter (e.g. `'C'`). `count` defaults to `1`.
*   **Example**:
    ```javascript
    insertCol(2, 1); // Insert a new column before Column C
    insertCol('C', "Data"); // Insert 1 column before Column C on "Data" sheet
    deleteCol('D', 1); // Accepts numeric index or column letter
    ```

#### `sortRange(col, order, optionsOrHasHeader, range, sheetRef)`
Table-aware sorting engine. Sorts ascending (`'asc'`) or descending (`'desc'`) by header name, column letter, or 0-based index. When `range` is omitted, automatically detects the header row and excludes bottom summary/total rows (including unlabeled summary formula rows). When given a partial column slice (e.g. `{ range: 'A2:B10', hasHeader: false }`), sorts only those columns without disturbing side-by-side tables, and shifts/recalculates affected formula references.
*   **Example**:
    ```javascript
    sortRange(3, 'desc'); // Sort main table by Column D descending (protects header & summary rows)
    sortRange('Sales', 'desc'); // Sort by header name
    sortRange('B', 'asc', { range: { row: [5, 20], column: [1, 4] }, hasHeader: false }); // Partial range sort
    ```

#### `filterRange(colOrRules, opOrSetting, val, setting)` / `clearFilter(sheetRef)`
Programmatic multi-condition row filtering and reset.
*   **Parameters**:
    *   `colOrRules`: Column identifier (header name, column letter `'B'`, or 0-based index) for a single condition, or an array of rule objects `[{ col, op, val }, ...]` for multi-condition filters.
    *   `opOrSetting`: Comparison operator for single-rule calls (`'>' | '>=' | '<' | '<=' | '==' | 'equals' | '!=' | 'not_equals' | 'contains' | 'not_contains' | 'starts_with' | 'ends_with' | 'num_equals' | 'empty' | 'not_empty'`); for rule arrays, pass a `setting` object or `'and' | 'or'` followed by `setting` as the 3rd argument.
    *   `val`: Target comparison value for single-rule calls (or `setting` object when 2nd arg is `'and' | 'or'`).
    *   `setting` (`object`, optional): `{ range, logic: 'and' | 'or', hasHeader, sheet }` (auto-aligns to main table bounds when `range` is omitted).
*   **Example**:
    ```javascript
    filterRange('Sales', '>=', 10000);
    filterRange([
        { col: 'Department', op: '==', val: 'Engineering' },
        { col: 'Score', op: '>', val: 85 }
    ], { logic: 'and' });
    filterRange([
        { col: 'Region', op: '==', val: 'East' },
        { col: 'Amount', op: '>=', val: 10000 }
    ], 'or', { range: 'A2:E10', hasHeader: false });
    clearFilter(); // Clear active filter and unhide all rows
    ```

#### `replaceAll(findText, replaceText, options)`
Finds and replaces text across a worksheet or range (pushes an Undo snapshot and recalculates dependent formulas; for formula cells, replaces only when the formula string itself matches without clobbering cached display values).
*   **Parameters**: `options` (`object`, optional) supports `{ sheet, range, matchCase: false, wholeCell: false }` (also accepts `matchWhole`).
*   **Returns**: `number` of replaced cells (creates no Undo snapshot when `0` matches).

#### `autoFit(type, indexOrRange, sheetRef)`
Measures rendered text pixels to auto-fit column widths or row heights and prevent truncation.
*   **Parameters**: `type` is `'col' | 'row' | 'both'`; `indexOrRange` is a single index or range object (omitting it auto-fits all populated columns/rows).
*   **Example**:
    ```javascript
    autoFit('col'); // Auto-fit all populated columns
    autoFit('row', 0); // Auto-fit header row height
    ```

---

### 3.3 Cell Borders

#### `setBorders(borderType, color, style, setting)` / `setBorders(optionsObject)`
Draws standard borders around the selection or specified range. Accepts positional arguments or a single options object.
*   **Parameters**:
    *   `borderType`: `'all' | 'outer' | 'thick-outer' | 'none' | 'top' | 'bottom' | 'left' | 'right'` (also accepts aliases like `'border-all' | 'border-outside'`).
    *   `color`: Stroke color (default `'#000000'`).
    *   `style`: Line style (`'1'` thin solid, `'2'` thick solid, `'3'` dashed).
    *   `setting`: Optional `{ range: "A1:F10" | { row: [r0, r1], column: [c0, c1] }, sheet }`.
*   **Example**:
    ```javascript
    // Positional arguments
    setBorders('all', '#d1d5db', '1', { range: { row: [0, 10], column: [0, 5] } });
    // Options object (recommended)
    setBorders({ borderType: 'outer', color: '#000000', style: '2', range: "A1:F11" });
    ```

---

### 3.4 Data Boundary Detection

#### `getLastDataRow(includeSummaryBool?, sheetRef?)`
Detects the 0-based index of the last populated business-data row, automatically skipping trailing blank rows and optional summary/total rows.
*   **Polymorphic Signatures**:
    *   `getLastDataRow()`: Last data row of active sheet (excluding summary rows)
    *   `getLastDataRow(true)`: Last data row of active sheet (including summary rows)
    *   `getLastDataRow("Sheet2")`: Last data row of `"Sheet2"`
    *   `getLastDataRow("Sheet2", true)` or `getLastDataRow(true, "Sheet2")`: Order-agnostic arguments
*   **Example**:
    ```javascript
    const lastRow = getLastDataRow(); // Excluding summary row
    const totalRow = getLastDataRow(true); // Including summary row
    ```

#### `getLastDataCol(sheetRef?, maxRow?)`
Returns the 0-based index of the rightmost populated column on a sheet.
*   **Polymorphic Signatures**:
    *   `getLastDataCol()`: Rightmost populated column on active sheet
    *   `getLastDataCol(50)`: Limit scan to the first 50 rows
    *   `getLastDataCol("Sheet2", 50)`: Target sheet and row cap

---

### 3.5 Conditional Formatting

#### `setConditionalFormat(ruleType, thresholdValue, range, cellColor, textColor, sheetRef)`
Applies dynamic cell-level conditional formatting (also accepts an options object `{ ruleType, thresholdValue, range, cellColor, textColor, sheet }`). Matched dynamic rules take visual precedence over static fills/font colors (e.g. zebra stripes). `dataBar` renders proportional inline bars; `colorGradation` interpolates smoothly along a red–yellow–green scale.
*   **Parameters**:
    *   `ruleType`: `'>' | 'greaterThan' | '>=' | 'greaterThanOrEqual' | '<' | 'lessThan' | '<=' | 'lessThanOrEqual' | '==' | 'equal' | '!=' | 'notEqual' | 'between' | 'contains' | 'textContains' | 'duplicate' | 'top' | 'bottom' | 'top10' | 'bottom10' | 'aboveAverage' | 'belowAverage' | 'dataBar' | 'colorGradation'`.
    *   `thresholdValue`: Threshold value (pass `N` for `'top'` / `'bottom'`, or `[min, max]` for `'between'`).
    *   `range`: Target range (A1 string like `"B2:B20"` or `{ row: [r0, r1], column: [c0, c1] }`).
    *   `cellColor`: Highlight background hex (e.g. `"#fee2e2"`).
    *   `textColor`: Highlight font hex (e.g. `"#991b1b"`); when omitted, a harmonious high-contrast text color is inferred automatically from `cellColor`.

#### `setRowConditionalFormat(leftCol, operator, rightColOrVal, range, bgColor, textColor, sheetRef)`
Highlights entire rows by comparing one column against another column, a scalar value, or top/bottom/average thresholds (e.g., highlight rows where Column D Sales exceed Column C Budget, Top 2 by Sales, or where Status equals `"Delayed"`).
*   **Note**: Supports numeric comparisons (`>`, `>=`, `<`, `<=`, `==`, `!=`), ranking/average rules (`top`, `bottom`, `aboveAverage`, `belowAverage`), and text/status comparisons (`==`, `!=`, `contains`, `not_contains`, `starts_with`, `ends_with`, `in`, `not_in`, `empty`, `not_empty`). Column references accept valid column letters within data bounds (e.g. `'D'`, `'C'`) or header names; scalar comparisons accept numbers or strings directly. Writes static cell styles (`bg`/`fc`), so it is not cleared by `clearConditionalFormat()`.
*   **Example**:
    ```javascript
    setRowConditionalFormat('D', '>', 'C', null, '#dcfce7', '#166534');
    ```

#### `clearConditionalFormat(sheetRef)`
Removes all dynamic conditional formatting rules from the target or active worksheet.

---

### 3.6 Multi-Dimensional Pivot Engine

#### `createPivotTable(options)`
Automated cross-tab aggregation and slicing engine. Generates or refreshes a formatted pivot worksheet inside `SnapshotManager.runAtomic`, optionally paired with a linked interactive chart.
*   **Options (`options`)**:
    *   `sourceSheet` (`string | number`, optional): Source data worksheet reference (defaults to active sheet).
    *   `rows` (`string[] | number[]`): Row dimension field names or indices (e.g. `["Department", "Team"]`).
    *   `columns` (`string[] | number[]`): Column cross-tab dimension fields.
    *   `values` (`string[] | number[] | Array<{ name, sumType?, sumtype?, agg? }>`): Metric fields (object form accepts `sumType`, `sumtype`, or `agg`).
    *   `filters` (`Array<{ name | col, op?, value | val }> | object`, optional): Slicer filters sharing the unified `filterRange` evaluator (e.g. `[{ col: "Status", op: "==", val: "Closed" }]` or `{ Region: "East" }`; unknown field names throw an explicit error).
    *   `sumType` (`string`): Aggregation mode — `"SUM" | "AVERAGE" | "COUNT" | "MAX" | "MIN"`.
    *   `calculatedFields` (`Array<{ name, formula }>`): Custom derived metrics (supports `[Field]`, `'Field'`, `"Field"`, and bare field names, e.g. `[{ name: "Margin", formula: "Profit / Revenue" }]`).
    *   `showChart` (`boolean`): Whether to generate a paired pivot chart.
    *   `chartType` (`string`): `"column" | "bar" | "line" | "area" | "pie" | "doughnut" | "radar" | "scatter"`.
*   **Returns**: `CellObject[][]` (the generated 2D pivot matrix).
*   **Example**:
    ```javascript
    createPivotTable({
        sourceSheet: "Sheet1",
        rows: ["Region"],
        values: ["Sales"],
        filters: [{ name: "Status", value: "Completed" }],
        sumType: "SUM",
        showChart: true,
        chartType: "column"
    });
    ```

---

### 3.7 Floating Interactive Charts (ECharts)

#### `insertChart(options)` / `createChart(options)`
Creates a floating interactive ECharts visualization on the active or specified worksheet with drag-to-move, resize handles, and live data refresh. **Built-in lazy hydration**: returns a metadata-augmented `Promise` (synchronously attaching `{ chart_id, chartId, id, type, chartType, title, chartInstance }`, resolving to `{ chart_id, chartId, id, chartInstance, host }` once mounted; `chartInstance` is immediately populated if ECharts is already loaded).
*   **Options (`options`)**:
    *   `type` (`string`): `'column'`, `'bar'`, `'line'`, `'area'`, `'pie'`, `'doughnut'`, `'radar'`, `'scatter'`.
    *   `title` (`string`): Chart title.
    *   `range` (`string | object`): Data range (e.g. `"A1:C5"` or `{ row: [r0, r1], column: [c0, c1] }`).
    *   `labelColumn` (`number | string`): Category / X-axis column (0-based offset relative to `range`, or column letter `'A'`).
    *   `valueColumns` (`Array<number | string>`): Metric column offsets or letters (e.g. `[1, 2]` or `['B', 'C']`).
    *   `sheet` (`string | number`, optional): Target worksheet name or ID (defaults to active sheet).
    *   `left`, `top`, `width`, `height` (`number`, optional): Geometry in pixels; omitting `left` / `top` triggers shape-aware automatic placement (docking below wide tables or beside tall tables, grid-snapped inside visible stage bounds, merge-aware, and arranged cleanly for multiple charts).
*   **Example**:
    ```javascript
    insertChart({
        type: "column",
        title: "2026 Quarterly Revenue",
        range: "B1:D5",
        labelColumn: 0,
        valueColumns: [1, 2],
        width: 520,
        height: 320
    });
    ```

#### `createChartFromSelection(options)`
Creates a floating chart directly from the user's current grid selection.

#### `updateChart(chartId, changes)`
Updates an existing chart's title, type, data range, column mappings, or geometry. `changes.labelColumn` and `changes.valueColumns` accept 0-based offsets or column letters (`'B'`, `['C', 'D']`).

#### `updateChartRange(chartId, range)` / `refreshChartData(chartId)`
Updates a chart's data range or re-reads live cells and re-renders.

#### `deleteChart(chartId)` / `clearChart(sheetRef)`
Removes a specific chart or clears all floating charts on a worksheet.

---

## 4. Multi-Format Import & Export Adapters (`OSA.adapter`)

Mounted on `OSA.adapter`:
*   `exportExcel()`: Lazily loads local `ExcelJS` to export `.xlsx` with native styles (underline, strikethrough, text rotation, thick outer borders, cell notes, hidden rows, column widths/row heights, tab colors, hidden sheets, frozen panes, and formulas), plus a hidden `__OSA_SNAPSHOT__` sheet embedding the workbook snapshot and `contentDigest` for lossless OSA round-trips.
*   `exportCSV(sheetRef, filename)`: Zero-dependency programmatic CSV export with UTF-8 BOM (throws on unknown explicit `sheetRef`).
*   `exportJSON(filename)`: Zero-dependency export of the full Canonical workbook JSON snapshot.
*   `exportHTML(sheetRef, filename)`: Zero-dependency standard HTML `<table>` export (throws on unknown explicit `sheetRef`).
*   `exportChatHistory()`: Exports the active `chatHistory` or `codeHistory` as a structured Markdown report.
*   `importFile(file)`: Detects and locally imports `.xlsx` (high-fidelity `ExcelJS` with notes, text rotation, hidden rows, shared-formula expansion, and `__OSA_SNAPSHOT__` `contentDigest` verification that yields to live worksheets after external Excel/WPS edits, gracefully falling back to `SheetJS` on non-standard files), `.xls` (binary BIFF8 and HTML/XML-disguised `.xls`), Apple `.numbers`, `.ods`, `.xlsb`, `.xlsm` (lazy local `SheetJS`), plus `.csv`, `.tsv`, `.txt`, and `.json`. Pushes an Undo snapshot before replacing the workbook and surfaces clear errors for encrypted/corrupted files.
*   `copyRawText(text)`: Cross-platform clipboard helper (Clipboard API with `execCommand` fallback).

---

## 5. Coordinate & Range Utilities (`OSA.core`)

Mounted on `OSA.core` and global helpers:
*   `colIdxToLetter(colIdx)`: Converts a 0-based column index to Excel column letters (e.g. `0 -> "A"`, `25 -> "Z"`, `26 -> "AA"`).
*   `colLetterToIdx(colStr)`: Converts Excel column letters to a 0-based column index (e.g. `"A" -> 0`, `"AA" -> 26`).
*   `parseA1String(a1Str)`: Parses an A1 range string (e.g. `"B2:D5"` or `"Sheet1!A1"`) into `{ row: [r0, r1], column: [c0, c1] }`.
*   `rangeToA1(rangeOrR0, c0, r1, c1)`: Converts a range object or coordinates into standard A1 notation (e.g. `{ row: [0, 4], column: [0, 2] } -> "A1:C5"`).
*   `normalizeRange(input)`: Normalizes polymorphic range inputs into a valid 0-based closed-interval range object.
