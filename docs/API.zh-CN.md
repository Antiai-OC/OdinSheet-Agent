# OdinSheet Agent (OSA) - API 参考手册

[English](./API.md) | **简体中文**

> 本文档为 **OdinSheet** 表格引擎与 **OSA (OdinSheet Agent)** 特权能力的官方权威技术手册。
> 项目遵循“大道至简”原则，所有接口均设计为高聚合、低心智负担、零歧义。

---

## 1. 核心架构设计与寻址规范

### 1.1 单一统一标识符（彻底根除 index vs order 缺陷）
在传统电子表格库中，`index`（字符串）与 `order`（序号）相互割裂且时常错位。在 OdinSheet 中，此问题已彻底根治：
*   **不可变唯一标识 (`sheet.id`)**：每个工作表在创建时被赋予全局唯一的不可变 ID（如 `sheet_16999_abc`）。
*   **业务名称 (`sheet.name`)**：工作表对外显示的唯一名称（如 `Sheet1`, `财务汇总`）。
*   **显示顺序 (`sheet.order`)**：仅作为底部 Tab 视口渲染的 0-based 整数序号。
*   **全态自动寻址 (`sheetRef`)**：所有工作表操作 API 的 `sheetRef` 参数均具备自适应解析能力：
    1.  若传入 `string`，优先匹配 `id`，次优先匹配 `name`；
    2.  若传入 `number`，自动作为 `order` 匹配；
    3.  若省略或传入 `null/undefined`，默认指向当前活动工作表 (`activeSheet`)。

### 1.2 坐标系定义
*   **代码 API**：严格采用 **0-based** 整数坐标，即首行行号为 `0`，首列列号为 `0`。
*   **A1 字符串表示法**：列标为字母（A=0, B=1, ...），行号为 1-based 数字（1=0, 2=1, ...）。例如 `A1` 对应 `(r=0, c=0)`，`B2:D5` 对应 `row: [1, 4], column: [1, 3]`。

---

## 2. OdinSheet 核心表格 API

所有基础操作均挂载在全局单例 `window.odinsheet` 上。

### 2.1 单元格操作

#### `getCellValue(row, column, setting)`
获取指定单元格的值。
*   **参数**：
    *   `row` (`number`)：0-based 行索引。
    *   `column` (`number`)：0-based 列索引。
    *   `setting` (`object | string | number`, 可选)：
        *   `type` (`string`)：`'v'`（原始值，默认）或 `'m'`（格式化后显示文本）。
        *   `sheet` (`string|number`)：目标工作表引用（支持直接传入 sheet 名称或索引）。
*   **返回**：`string | number | boolean | null`
*   **示例**：
    ```javascript
    const val = odinsheet.getCellValue(0, 0); // 获取 A1 的值
    const txt = odinsheet.getCellValue(0, 0, { type: 'm' });
    const s2Val = odinsheet.getCellValue(0, 0, 'Sheet2'); // 直接传入目标表名
    ```

#### `readCell(sheetOrR, rOrC, maybeC)`
全态高容错单元格读取辅助函数，挂载于 `OSA.core`、全局作用域及 Agent 执行沙箱（非 `window.odinsheet` 实例方法）。
*   **多态入参形态**：
    *   `readCell("A1")` 或 `readCell("Sheet1!B2")`：直接传入 A1 格式字符串；
    *   `readCell(r, c)`：直接以 0-based 坐标读取当前活动工作表单元格对象；
    *   `readCell(sheet, r, c)`：读取指定工作表对象或表名对应的单元格对象。
*   **返回**：`CellObject | null`

#### `getPlainCellText(cellOrSheet, r?, c?)` / `getPlainCellNumber(cellOrSheet, r?, c?)` / `isCellEmpty(cellOrSheet, r?, c?)`
快速提取单元格纯文本、有效数值（严格排除布尔值与纯空白字符串）或判空，挂载于 `OSA.core`、全局作用域及 Agent 执行沙箱（非 `window.odinsheet` 实例方法）。支持三种调用方式：
*   `getPlainCellText(cell)`：直接传入单元格对象；
*   `getPlainCellText(r, c)`：传入当前活动表的 0-based 坐标；
*   `getPlainCellText(sheet, r, c)`：传入指定工作表（对象、名称或索引）及 0-based 坐标。

#### `setCellValue(row, column, value, setting)`
设置单元格的值或公式。若写入坐标超出当前表格边界，引擎将**自动动态扩容**，无需申请。
*   **参数**：
    *   `row` (`number`)：0-based 行索引。
    *   `column` (`number`)：0-based 列索引。
    *   `value` (`any`)：字符串、数值、公式（以 `=` 开头）或单元格对象 `{ v, m, f, bg, fc, bl, it, un, cl, fs, ff, ht, vt, tb, tr, ct, ps, link, linkTooltip }`。
    *   `setting` (`object | string | number`, 可选)：`{ sheet, isRefresh: true }`，支持直接传入目标工作表。
*   **公式引擎**：内置近 80 个高频 Excel 函数（含 `SUM`、`AVERAGE`、`COUNT`、`COUNTA`、`MAX`、`MIN`、`MEDIAN`、`SUMIF`、`COUNTIF`、`AVERAGEIF`、`SUMIFS`、`COUNTIFS`、`AVERAGEIFS`、`SUMPRODUCT`、`VLOOKUP`、`HLOOKUP`、`XLOOKUP`、`INDEX`、`MATCH`、`IF`、`IFS`、`SWITCH`、`IFERROR`、`IFNA`、`AND`、`OR`、`NOT`、`ROUND`、`ROUNDUP`、`ROUNDDOWN`、`ABS`、`CEILING`、`FLOOR`、`MOD`、`INT`、`POWER`、`SQRT`、`RANK`、`LARGE`、`SMALL`、`STDEV.S`、`STDEV.P`、文本与格式化函数 `TEXT`/`TEXTJOIN`/`REPLACE` 等、日期计算函数 `EDATE`/`EOMONTH`/`DATEDIF`/`WEEKDAY`/`NETWORKDAYS` 等、基础财务函数 `PMT`/`NPV`/`IRR`、类型判断函数及 `HYPERLINK`），全面覆盖日常办公、财务对账与人事统计场景，支持跨表引用与 `#CYCLE!` 环依赖拦截。
*   **示例**：
    ```javascript
    odinsheet.setCellValue(0, 0, "营收总额");
    odinsheet.setCellValue(1, 0, 15000);
    odinsheet.setCellValue(2, 0, "=SUM(A1:A2)"); // 写入公式
    odinsheet.setCellValue(0, 0, { v: "重点", bg: "#fef08a", bl: 1 }); // 带样式的复合对象
    ```

#### `clearCell(row, column, setting)`
清空指定单元格的数据与格式。支持 `setting` 指定工作表。

---

### 2.2 批量区域操作 (Range Operations)

#### `getRangeValue(setting)`
获取指定区域的二维单元格矩阵。
*   **参数**：
    *   `setting` (`object`)：`{ range: { row: [r0, r1], column: [c0, c1] }, sheet }`。若不传 `range`，默认读取当前鼠标框选的区域。
*   **返回**：`CellObject[][]` 二维数组。

#### `setRangeValue(matrix, setting)`
极速批量写入二维单元格矩阵，亦兼容单行/单列一维数组（当目标 `range` 为单行或单列时自动对齐方向），推荐批量数据操作使用，性能远高于循环单格赋值。
*   **参数**：
    *   `matrix` (`Array<Array<any>> | Array<any>`)：待写入的扁平二维数组或单行/单列一维数组。
    *   `setting` (`object`)：`{ range: { row: [r0, r1] | r, column: [c0, c1] | c }, sheet, isRefresh: true }`（亦支持 A1 字符串或区间数组传参）。
*   **示例**：
    ```javascript
    const data = [
        ["月份", "销售额", "净利润"],
        ["1月", 12000, 3000],
        ["2月", 18000, 5200]
    ];
    odinsheet.setRangeValue(data, { range: { row: [0, 2], column: [0, 2] } });
    ```

#### `clearRange(setting)`
清空指定区域、当前选区或整个工作表内的单元格数据与格式（支持直接传入 `{ range, sheet }`、A1 字符串或 `{ row, column }`；仅传 `{ sheet }` 时清空整张目标工作表）。

#### `setCellFormat(row, column, attrOrMap, value?, setting?)` / `setRangeFormat(attrOrMap, value?, setting?)`
单格或批量为指定区域设置单元格样式属性（支持单个 `(attr, val)` 与样式字典 `{ bg, fc, bl, tr, ... }` 两种传入形式，自动校验属性名合法性）。
*   **常用属性 (`attr`)**：
    *   `bg`：单元格背景色（如 `"#fee2e2"`）
    *   `fc`：字体颜色（如 `"#991b1b"`）
    *   `bl`：是否加粗（`1` / `true` 为加粗，`0` / `false` 为常规）
    *   `it`：是否斜体（`1` / `true` 为斜体，`0` / `false` 为常规）
    *   `un`：是否下划线（`1` 为下划线，`0` 为无）
    *   `cl`：是否删除线（`1` 为删除线，`0` 为无）
    *   `fs`：字号大小（如 `14`）
    *   `ff`：字体名称（如 `"Inter"`, `"Microsoft YaHei"`）
    *   `ht`：水平对齐（`0` / `"center"` 居中, `1` / `"left"` 左对齐, `2` / `"right"` 右对齐）
    *   `vt`：垂直对齐（`0` / `"middle"` 垂直居中, `1` / `"top"` 顶部对齐, `2` / `"bottom"` 底部对齐）
    *   `tb`：文本换行（`1` / `"wrap"` 自动换行, `0` / `"overflow"` 溢出, `2` / `"clip"` 截断）
    *   `tr`：文本旋转（`0` / `"none"` 无旋转, `1` / `"up45"` 向上倾斜 45°, `2` / `"down45"` 向下倾斜 45°, `3` / `"vertical"` 竖排, `4` / `"up90"` 向上 90°, `5` / `"down90"` 向下 90°）
    *   `ct`：数值/日期格式对象 `{ fa, t }` 或格式掩码字符串（如 `"#,##0.00"`, `"0.00%"`, `"¥#,##0.00"`, `"yyyy-MM-dd"`, `"@"`；传 `"@"` 文本格式时写入 `"=..."` 不会强制解析为公式）
    *   `ps`：单元格批注对象 `{ value: "批注内容", isShow: false }`（亦兼容直接传字符串自动规范化）
    *   `link` / `linkTooltip`：单元格超链接（如 `"#Sheet2!A1"` 或 `"https://..."`）与悬浮提示文本
*   **示例**：
    ```javascript
    // 将首行标题加粗并设为蓝色底纹（range 支持 A1 字符串或行列闭区间对象）
    odinsheet.setRangeFormat("bg", "#e0e7ff", { range: "A1:F1" });
    odinsheet.setRangeFormat("bl", 1, { range: { row: [0, 0], column: [0, 5] } });
    ```

#### `applyNumberFormat(fmtStr, setting)`
为选区或指定范围快速套用数值/日期显示格式（如 `"#,##0.00"`, `"0.00%"`, `"¥#,##0.00"`, `"$#,##0.00"`, `"yyyy-MM-dd"`, `"@"`, `"general"`）。

#### `getCellFormat` / `getRangeFormat`
读取指定单元格或区域的样式属性字典（包含 `bg`, `fc`, `ff`, `fs`, `bl`, `it`, `un`, `cl`, `ht`, `vt`, `tr`, `tb`, `ct`）。
*   `odinsheet` 实例签名：`odinsheet.getCellFormat(row, column, setting?)`、`odinsheet.getRangeFormat(setting?)`。
*   沙箱 / `OSA.apis` 签名：`getCellFormat(row, column, sheetRef?)`（亦兼容 `{ sheet }` 对象）、`getRangeFormat(range?, sheetRef?)`（亦兼容 `{ range, sheet }` 对象）。

#### `mergeRange` / `unmergeRange` / `setRangeMerge` / `cancelRangeMerge`
合并或取消合并单元格。`odinsheet` 实例与沙箱均支持直接传目标区域或模式关键字：
*   **示例**：
    ```javascript
    odinsheet.setRangeMerge("merge-all", { range: { row: [0, 0], column: [0, 3] } });
    odinsheet.mergeRange("A1:D1"); // 或 mergeRange("all" | "h" | "v") 作用于当前选区
    mergeRange("A1:D1", "Sheet2"); // 沙箱 / OSA.apis 快捷语法
    unmergeRange("A1:D1");
    ```

---

### 2.3 视口布局与工作表管理

#### `setColumnWidth(colOrMap, widthOrEndCol, settingOrWidth?, extraSetting?)` / `setRowHeight(rowOrMap, heightOrEndRow, settingOrHeight?, extraSetting?)`
调整指定列宽或行高。支持三种灵活入参：单列/单行数值设定、连续区域范围设定 `(startIdx, endIdx, sizePx, setting?)`，以及对象批量映射。
*   **示例**：
    ```javascript
    odinsheet.setColumnWidth(0, 120); // 设置第 1 列宽为 120px
    odinsheet.setColumnWidth(0, 3, 110); // 批量设置 0-3 列为 110px
    odinsheet.setColumnWidth({ 0: 100, 1: 150, 2: 200 }); // 批量映射
    odinsheet.setRowHeight(0, 36); // 设置首行表头高度为 36px
    ```

#### `setFrozen(type, rowFocus, colFocus, sheetRef)` / `cancelFrozen(sheetRef)`
设置或取消冻结窗格。若冻结边界穿过合并单元格区域，将自动外扩 `rowFocus` / `colFocus` 以避免切碎合并区域。
*   **参数**：
    *   `type` (`string`)：`'row'` (冻结首行), `'col'` (冻结首列), `'both'` (冻结首行首列), `'cancel'` (取消)。
    *   `rowFocus` (`number|string|object`, 可选)：0-based 冻结行截止索引（默认 `0`，即冻结第 1 行）。若传入工作表名称（如 `'Sheet2'`）或 `{ sheet }` 对象，将自动识别为 `sheetRef` 且默认首行。
    *   `colFocus` (`number`, 可选)：0-based 冻结列截止索引（默认 `0`，即冻结第 1 列）。
    *   `sheetRef` (`string|number`, 可选)：目标工作表引用（缺省当前表）。

#### `addSheet(name, isSwitch)` / `switchSheet(sheetRef)` / `deleteSheet(sheetRef)` / `renameSheet(oldRef, newName)`
工作表生命周期操作。
*   **示例**：
    ```javascript
    odinsheet.addSheet("数据分析"); // 新增并激活
    odinsheet.switchSheet("Sheet1"); // 切回 Sheet1
    odinsheet.renameSheet("数据分析", "2026年度汇总");
    odinsheet.deleteSheet("2026年度汇总");
    ```

---

## 3. 特权 API (Privileged APIs)

专为大模型、自动化任务及深度分析场景设计的高阶宏能力，统一采用原生纯净小驼峰规范（`camelCase`），直接映射在 `OSA.apis` 及执行沙箱根作用域，零多余前缀，零认知负担。

### 3.1 工作表与视口特权生命周期

#### `addSheet(name, isSwitch = true)` / `copySheet(sourceSheetRef?, newName?, isSwitch = true)`
新建工作表或完整深克隆指定工作表（保留所有矩阵、公式、样式、合并单元格与窗格配置；默认均自动切换至新工作表，传入 `isSwitch = false` 可保持原表焦点）。仅传入单一已存在表名 `copySheet("Sheet2")` 时以该表为源表生成自动命名副本。
*   **示例**：
    ```javascript
    addSheet("2026年度预算");
    copySheet("2026年度预算", "2026年度预算 (副本)"); // 原子克隆整表
    ```

#### `switchSheet(sheetRef)`
按不可变 ID、名称或序号切换当前活动工作表，自动同步图表显隐。
*   **示例**：`switchSheet("2026年度预算");`

#### `deleteSheet(sheetRef)` / `renameSheet(oldRef, newName)`
安全删除或重命名工作表，并自动清理关联图表与联动资源。

#### `setSheetColor(color, sheetRef?)`
设置或重置指定工作表（缺省为当前表）的底部标签颜色（传入空字符串、`null` 或 `'reset'` / `'none'` 可重置恢复默认标签色），并保留 Undo 快照。

#### `hideSheet(sheetRef)` / `showSheet(sheetRef)`
隐藏或显示指定工作表。

#### `setFrozen(type, rowFocus, colFocus, sheetRef)` / `cancelFrozen(sheetRef)`
设置冻结窗格，`type` 可选 `'row' | 'col' | 'both' | 'cancel'`，可指定目标工作表。

#### `setColWidth(colIdxOrMap, widthOrEndCol, widthOrSheetRef?, sheetRef?)` / `setRowHeight(rowIdxOrMap, heightOrEndRow, heightOrSheetRef?, sheetRef?)`
调整指定列宽或行高，支持单列/单行数值设定、连续范围 `(startIdx, endIdx, sizePx, sheetRef?)` 与对象批量映射（如 `{ 0: 120, 1: 150 }`），支持多态指定目标工作表。

---

### 3.2 行列物理结构调整、原生排序与筛选

#### `insertRow(row, count = 1, sheetRef)` / `deleteRow(row, count = 1, sheetRef)`
在指定位置原子插入或删除指定数量的行，自动平移后续矩阵、维护合并单元格区间、行高映射与公式依赖。`count` 缺省为 1，若省略数量可直接将工作表名作为第 2 参数传入（如 `insertRow(0, "Sheet2")`）。
*   **示例**：
    ```javascript
    insertRow(0, 1); // 在第 0 行前插入一个空白行用于写大标题
    insertRow(0, "数据表"); // 快捷指定目标工作表并在第 0 行前插入 1 行
    deleteRow(5, 2); // 连续删除第 5、6 行废弃数据
    ```

#### `insertCol(col, count = 1, sheetRef)` / `deleteCol(col, count = 1, sheetRef)`
在指定位置原子插入或删除指定数量的列，自动维护列宽映射与合并单元格。`col` 支持 0-based 数字索引或字母列标（如 `'C'`）。`count` 缺省为 1，若省略数量可直接传入工作表名。
*   **示例**：
    ```javascript
    insertCol(2, 1); // 在 C 列前插入一个新列
    insertCol('C', "数据表"); // 快捷指定目标工作表并在 C 列前插入 1 列
    deleteCol('D', 1); // 支持传入数字索引或字母列标
    ```

#### `sortRange(col, order, optionsOrHasHeader, range, sheetRef)`
宏观区域数据排序引擎。支持按任意列（表头名称、字母列标或 0-based 列索引）升序 (`'asc'`) 或降序 (`'desc'`) 排序。未指定 `range` 时，自动识别主表表头行并排除底部汇总行（含无标签汇总公式行）；若传入局部列区间（如 `{ range: 'A2:B10', hasHeader: false }`），仅排序该列区间内的单元格而不影响同行其他并列表格，并自动联动重算与平移公式行引用。
*   **示例**：
    ```javascript
    sortRange(3, 'desc'); // 自动按主表第 3 列（D列）降序排列（保护表头与底部汇总行）
    sortRange('销售额', 'desc'); // 直接按表头字段名降序排列
    sortRange('B', 'asc', { range: { row: [5, 20], column: [1, 4] }, hasHeader: false }); // 局部选区排序
    ```

#### `filterRange(colOrRules, opOrSetting, val, setting)` / `clearFilter(sheetRef)`
编程式多条件行筛选引擎与筛选还原接口。
*   **参数**：
    *   `colOrRules`：单条件时传入列标识（表头名、字母列标如 `'B'` 或 0-based 列索引）；多条件时传入规则数组 `[{ col, op, val }, ...]`。
    *   `opOrSetting`：单条件为操作符，支持 `'>' | '>=' | '<' | '<=' | '==' | 'equals' | '!=' | 'not_equals' | 'contains' | 'not_contains' | 'starts_with' | 'ends_with' | 'num_equals' | 'empty' | 'not_empty'`；多条件时可直接传 `setting` 对象，或传 `'and' | 'or'` 后在第 3 个参数传 `setting`。
    *   `val`：单条件比较目标值；多条件第 2 参数为 `'and' | 'or'` 时可作 `setting` 对象。
    *   `setting` (`object`, 可选)：`{ range, logic: 'and' | 'or', hasHeader, sheet }`（未传 `range` 时自动对齐主表表头与数据末行）。
*   **示例**：
    ```javascript
    filterRange('销售额', '>=', 10000); // 筛选“销售额”大于等于 10000 的行
    filterRange([
        { col: '部门', op: '==', val: '研发部' },
        { col: '绩效', op: '>', val: 85 }
    ], { logic: 'and' });
    filterRange([
        { col: '地区', op: '==', val: '华东' },
        { col: '金额', op: '>=', val: 10000 }
    ], 'or', { range: 'A2:E10', hasHeader: false });
    clearFilter(); // 清除筛选，恢复全部隐藏行
    ```

#### `replaceAll(findText, replaceText, options)`
全表或指定区域查找并批量替换单元格文本（保留 Undo 快照并自动重算相关公式；含公式单元格仅在公式文本匹配时替换公式，绝不误覆盖缓存显示值）。
*   **参数**：`options` (`object`, 可选) 支持 `{ sheet, range, matchCase: false, wholeCell: false }`（亦兼容 `matchWhole`）。
*   **返回**：`number` 实际替换的单元格数量（`0` 次匹配时不产生冗余 Undo 快照）。

#### `autoFit(type, indexOrRange, sheetRef)`
根据文本内容实际渲染像素，智能自适应列宽或行高，彻底避免文字内容被省略号截断或遮挡。
*   **参数**：`type` 为 `'col' | 'row' | 'both'`；`indexOrRange` 为单行/单列索引或范围对象（省略则自适应全表有数据的列）。
*   **示例**：
    ```javascript
    autoFit('col'); // 一键自适应整张工作表所有数据列的宽度
    autoFit('row', 0); // 自适应首行表头行高
    ```

---

### 3.3 单元格边框设置

#### `setBorders(borderType, color, style, setting)` / `setBorders(optionsObject)`
为当前选区或指定范围批量绘制标准单元格边框。支持位置参数或单个配置对象传参。
*   **参数**：
    *   `borderType`：`'all' | 'outer' | 'thick-outer' | 'none' | 'top' | 'bottom' | 'left' | 'right'`（亦兼容 `'border-all' | 'border-outside'` 等别名）。
    *   `color`：边框颜色（默认 `'#000000'`）。
    *   `style`：线条样式（`'1'` 实线细线，`'2'` 粗线，`'3'` 虚线）。
    *   `setting`：可选配置 `{ range: "A1:F10" | { row: [r0, r1], column: [c0, c1] }, sheet }`。
*   **示例**：
    ```javascript
    // 方式一：位置参数
    setBorders('all', '#d1d5db', '1', { range: { row: [0, 10], column: [0, 5] } });
    // 方式二：单对象参数（推荐，代码最自解释）
    setBorders({ borderType: 'outer', color: '#000000', style: '2', range: "A1:F11" });
    ```

---

### 3.4 边界嗅探

#### `getLastDataRow(includeSummaryBool?, sheetRef?)`
智能嗅探指定工作表的真实业务数据末行索引，自动忽略末尾空行及“合计/总计/平均”等汇总行。
*   **支持智能多态传参**：
    *   `getLastDataRow()`：获取当前活动表数据末行（排除汇总行）
    *   `getLastDataRow(true)`：获取当前活动表数据末行（包含汇总行）
    *   `getLastDataRow("Sheet2")`：获取指定表数据末行
    *   `getLastDataRow("Sheet2", true)` 或 `getLastDataRow(true, "Sheet2")`：任意参数顺序自适应识别
*   **示例**：
    ```javascript
    const lastRow = getLastDataRow(); // 获取当前活动表业务数据末行
    const totalRow = getLastDataRow(true); // 获取含汇总行在内的末行
    ```

#### `getLastDataCol(sheetRef?, maxRow?)`
获取指定工作表中含有数据的最右侧列索引。
*   **支持智能多态传参**：
    *   `getLastDataCol()`：当前活动表最右侧数据列
    *   `getLastDataCol(50)`：限制嗅探行高至 50 行内
    *   `getLastDataCol("Sheet2", 50)`：指定工作表及行高限制

---

### 3.5 高级条件格式

#### `setConditionalFormat(ruleType, thresholdValue, range, cellColor, textColor, sheetRef)`
单列或区域内置条件格式（亦支持对象式传参 `{ ruleType, thresholdValue, range, cellColor, textColor, sheet }`）。命中的动态条件格式优先覆盖单元格静态底色与字色（如斑马纹）；其中 `dataBar` 按区间数值比例绘制内嵌进度条，`colorGradation` 按红→黄→绿连续插值色阶渲染。
*   **参数**：
    *   `ruleType`：支持比较符号与语义名 `'>' | 'greaterThan' | '>=' | 'greaterThanOrEqual' | '<' | 'lessThan' | '<=' | 'lessThanOrEqual' | '==' | 'equal' | '!=' | 'notEqual' | 'between' | 'contains' | 'textContains' | 'duplicate' | 'top' | 'bottom' | 'top10' | 'bottom10' | 'aboveAverage' | 'belowAverage' | 'dataBar' | 'colorGradation'`。
    *   `thresholdValue`：阈值对比基准（`'top'` / `'bottom'` 传入 `N`，`'between'` 传入 `[min, max]`）。
    *   `range`：生效单元格范围（A1 字符串如 `"B2:B20"` 或 `{ row: [r0, r1], column: [c0, c1] }`）。
    *   `cellColor`：高亮背景颜色（如 `"#fee2e2"`）。
    *   `textColor`：文本颜色（如 `"#991b1b"`）；省略时根据 `cellColor` 自动推导和谐的高对比度字体色。

#### `setRowConditionalFormat(leftCol, operator, rightColOrVal, range, bgColor, textColor, sheetRef)`
跨列、排名/均值或按状态整行对比高亮引擎（如：若 D 列销售额大于 C 列预算额、销售额前 2 名，或“状态”列等于 `"延期"`，则将整行标色提醒）。
*   **注意**：支持数值比较（`>` / `>=` / `<` / `<=` / `==` / `!=`）、排名/均值规则（`top` / `bottom` / `aboveAverage` / `belowAverage`）与文本/状态比较（`==` / `!=` / `contains` / `not_contains` / `starts_with` / `ends_with` / `in` / `not_in` / `empty` / `not_empty`）。列标对比可传入有效数据边界内的列字符（如 `'D'`, `'C'`）或表头字段名；标量对比直接传入数值或字符串。此接口直接写入单元格静态背景/字体色（`bg`/`fc`），不属于动态 `conditionFormat` 规则，因此不会被 `clearConditionalFormat()` 清除。
*   **示例**：
    ```javascript
    setRowConditionalFormat('D', '>', 'C', null, '#dcfce7', '#166534');
    ```

#### `clearConditionalFormat(sheetRef)`
清空指定或当前活动工作表的所有条件格式规则。

---

### 3.6 多维数据透视引擎

#### `createPivotTable(options)`
全自动多维交叉汇总与切片引擎。在 `SnapshotManager.runAtomic` 原子事务保护下生成/刷新透视表工作表并排版，可选同步生成联动交互图表。
*   **参数对象 (`options`)**：
    *   `sourceSheet` (`string|number`, 可选)：源数据工作表引用（缺省使用当前活动表）。
    *   `rows` (`string[] | number[]`)：行维度字段列表（如 `["部门", "团队"]`）。
    *   `columns` (`string[] | number[]`)：列交叉维度字段列表。
    *   `values` (`string[] | number[] | Array<{ name, sumType?, sumtype?, agg? }>`)：度量值字段列表（对象形式兼容 `sumType`、`sumtype` 或 `agg`）。
    *   `filters` (`Array<{name|col, op?, value|val}> | object`, 可选)：数据切片筛选器，与 `filterRange` 共用统一条件求值器（如 `[{col: "状态", op: "==", val: "已成交"}]` 或 `{"地区": "华东"}`；不存在的字段将显式报错）。
    *   `sumType` (`string`)：汇总方式，`"SUM" | "AVERAGE" | "COUNT" | "MAX" | "MIN"`。
    *   `calculatedFields` (`Array<{name, formula}>`)：自定义计算公式度量（支持 `[字段名]`、`'字段名'`、`"字段名"` 与裸字段边界解析，如 `[{name: "利润率", formula: "利润 / 收入"}]`）。
    *   `showChart` (`boolean`)：是否同步渲染透视分析图。
    *   `chartType` (`string`)：`"column" | "bar" | "line" | "area" | "pie" | "doughnut" | "radar" | "scatter"`。
*   **返回**：`CellObject[][]`（生成的透视表二维矩阵）。
*   **示例**：
    ```javascript
    createPivotTable({
        sourceSheet: "Sheet1",
        rows: ["业务部"],
        values: ["销售额"],
        filters: [{ name: "状态", value: "已完成" }],
        sumType: "SUM",
        showChart: true,
        chartType: "column"
    });
    ```

---

### 3.7 交互式悬浮图表 (ECharts)

#### `insertChart(options)` / `createChart(options)`
在当前或指定工作表上创建独立悬浮的交互式 ECharts 图表，支持拖拽移动、拉伸尺寸与切片联动。**内置自动水合机制**：返回带元数据属性的 `Promise`（同步挂载 `{ chart_id, chartId, id, type, chartType, title, chartInstance }`，待挂载完成后 resolve 为 `{ chart_id, chartId, id, chartInstance, host }`；当 ECharts 已就绪时 `chartInstance` 立即可用）。
*   **参数对象 (`options`)**：
    *   `type` (`string`)：`'column'` (柱状图), `'bar'` (横向条形图), `'line'` (折线图), `'area'` (面积图), `'pie'` (饼图), `'doughnut'` (环形图), `'radar'` (雷达图), `'scatter'` (散点图)。
    *   `title` (`string`)：图表标题。
    *   `range` (`string|object`)：数据来源区域（如 `"A1:C5"` 或 `{ row: [r0, r1], column: [c0, c1] }`）。
    *   `labelColumn` (`number|string`)：X 轴或分类标签列（支持相对于 range 首列的偏移量 `0`，或绝对列标 `'A'`/`0`）。
    *   `valueColumns` (`Array<number|string>`)：指标数值列偏移列表（如 `[1, 2]` 或 `['B', 'C']`）。
    *   `sheet` (`string|number`, 可选)：目标工作表名称或 ID（默认当前活动表）。
    *   `left`, `top`, `width`, `height` (`number`, 可选)：绝对位置与尺寸；省略 `left` / `top` 时将按表格宽高比智能避让排版（宽表优先下方对齐停靠、窄长表优先右侧停靠，自动吸附网格线、避让合并区域并支持多图有序排列）。
*   **示例**：
    ```javascript
    insertChart({
        type: "column",
        title: "2026年季度业绩走势",
        range: "B1:D5",
        labelColumn: 0,
        valueColumns: [1, 2],
        width: 520,
        height: 320
    });
    ```

#### `createChartFromSelection(options)`
基于当前表格中框选的局部区域快速创建悬浮图表。

#### `updateChart(chartId, changes)`
动态更新已存在图表的标题、类型、数据源区域、列映射或尺寸几何；`changes.labelColumn` / `changes.valueColumns` 支持 0-based 列偏移数字或字母列标（如 `'B'`, `['C', 'D']`）。

#### `updateChartRange(chartId, range)` / `refreshChartData(chartId)`
更新图表的数据源范围或重新读取表格单元格并刷新渲染。

#### `deleteChart(chartId)` / `clearChart(sheetRef)`
移除指定图表或清空工作表上的全部图表浮层。

---

## 4. 多格式导入导出适配器 (OSA.adapter)

挂载在 `OSA.adapter` 命名空间：
*   `exportExcel()`：依托本地按需加载的 ExcelJS 导出 `.xlsx`（对标准表格原生写入样式含下划线/删除线/文本旋转、粗外边框、批注 Note、隐藏行、列宽行高、工作表标签色与隐藏状态、冻结窗格与公式；并在隐藏 `__OSA_SNAPSHOT__` 工作表内嵌工作簿快照与可见内容摘要 `contentDigest`，以支持 OSA 内跨端无损重导入）。
*   `exportCSV(sheetRef, filename)`：原生零依赖编程式接口，导出标准逗号分隔 CSV 文件（带 UTF-8 BOM；显式传入不存在的 `sheetRef` 时严格报错）。
*   `exportJSON(filename)`：原生零依赖编程式接口，导出全工作簿规范 Canonical 快照 JSON。
*   `exportHTML(sheetRef, filename)`：原生零依赖编程式接口，导出标准 HTML Table 表格文档（显式传入不存在的 `sheetRef` 时严格报错）。
*   `exportChatHistory()`：将当前对话分析记录（`chatHistory`）或操作代码执行记录（`codeHistory`）导出为 Markdown 结构化报告。
*   `importFile(file)`：智能嗅探并本地导入 `.xlsx`（优先 `ExcelJS` 高保真样式、批注/文本旋转/隐藏行与共享公式自动展开；校验 `__OSA_SNAPSHOT__` 内容摘要，未外部修改时无损恢复扩展元数据，若在外部 Excel/WPS 修改过则自动导入最新工作表内容；异常时优雅回退 `SheetJS`）、`.xls`（含二进制 BIFF8 与 HTML/XML 伪装表）、Apple `.numbers`、`.ods`、`.xlsb`、`.xlsm`（按需加载 `SheetJS` 本地解析）以及 `.csv`、`.tsv`、`.txt`、`.json` 格式文件；导入前自动入栈 Undo 快照，加密或损坏文件给出清晰提示。
*   `copyRawText(text)`：跨平台纯文本复制工具（优先 Clipboard API，自动回退 execCommand）。

---

## 5. 核心坐标与范围工具 (OSA.core)

挂载在 `OSA.core` 命名空间及全局辅助：
*   `colIdxToLetter(colIdx)`：将 0-based 列索引转为 Excel 字母列标（例如 `0 -> "A"`, `25 -> "Z"`, `26 -> "AA"`）。
*   `colLetterToIdx(colStr)`：将 Excel 字母列标转为 0-based 列索引（例如 `"A" -> 0`, `"AA" -> 26`）。
*   `parseA1String(a1Str)`：将 A1 格式字符串（如 `"B2:D5"` 或 `"Sheet1!A1"`）解析为 `{ row: [r0, r1], column: [c0, c1] }`。
*   `rangeToA1(rangeOrR0, c0, r1, c1)`：将范围对象或坐标转为标准 A1 字符串（例如 `{row:[0,4], column:[0,2]} -> "A1:C5"`）。
*   `normalizeRange(input)`：自适应解析并归一化任意输入为合法 0-based 闭区间范围对象。
