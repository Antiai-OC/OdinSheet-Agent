# OdinSheet Agent (OSA) - 系统架构设计与工程指南

[English](./ARCHITECTURE.md) | **简体中文**

> 本文档专为核心维护者与 AI 协作设计，系统性阐述 **OSA (OdinSheet Agent)** 的架构定位、设计哲学、系统拓扑与模块职责划分。

---

## 1. 架构定位与核心哲学

**OSA (OdinSheet Agent)** 是运行在现代浏览器环境中的轻量级、确定性电子表格与 AI 数据分析 Agent 系统。

### 核心设计原则：大道至简 (Great Simplicity)
1.  **零构建链路与纯原生技术栈 (Zero Build Overhead)**：
    彻底移除 Webpack/Vite 等重度打包工具，完全依托现代浏览器原生 ES2022+、CSS 变量与 DOM/Canvas 接口，通过线性 `<script>` 标签即开即用。
2.  **物理级轻量化 (Radical Weight Reduction)**：
    基于原生 Canvas 虚拟化视口渲染自研 **OdinSheet** 引擎，内置纯 CSS SVG 矢量图标，不引入 jQuery 或重型前端框架；`ECharts`、`ExcelJS` 与 `SheetJS` 仅在用户触发图表或电子表格导入导出时本地按需异步水合，首屏零第三方库阻塞。
3.  **单源真实性与确定性事务 (Deterministic State Engine)**：
    状态、渲染、执行上下文三权分立，任何对表格状态的变更均受到纯内存只读快照机制的严密保护，撤销/重做达到 5ms 级零闪烁响应。

---

## 2. 系统拓扑与模块职责划分

```text
index.html (挂载入口)
  ├── sw.js           (离线优先应用外壳 Service Worker，支持原子后台更新)
  ├── _headers        (Cloudflare Pages 静态缓存头规则)
  ├── app/odinsheet.css (表格核心样式与内置原生纯 SVG 图标)
  ├── app/app.css       (应用外壳与主题样式)
  │
  ├── vendor/ (按需动态水合基石，首屏零阻塞)
  │    ├── echarts.min.js     (专业悬浮图表，按需动态加载)
  │    ├── exceljs.min.js     (标准 .xlsx 高保真导入导出，按需动态加载)
  │    └── xlsx.full.min.js   (SheetJS 多格式解析：.xls / .numbers / .ods / .xlsb / .xlsm，按需动态加载)
  │
  └── app/ (OdinSheet 引擎 + 8 大高内聚核心模块 + 按需多语言包)
       ├── osa-core.js        [单根命名空间 window.OSA、OSA.i18n 注册与懒加载、坐标/格式化/拖拽原语与 Canonical 模型]
       ├── odinsheet.js       [OdinSheet 虚拟化 Canvas 渲染底座、公式引擎与表格模型]
       ├── osa-state.js       [AppState 单例、SnapshotManager 快照栈、原生 IndexedDB 持久化与跨标签页同步]
       ├── osa-adapter.js     [OdinSheet 实例装配桥梁、ExcelJS/SheetJS/CSV/JSON/HTML 导入导出适配器]
       ├── osa-agent-apis.js  [特权 Agent 自动化能力、排序筛选、多维透视运算引擎、图表桥接]
       ├── osa-charts.js      [ECharts 悬浮图表生命周期、8 类图表渲染、拖拽缩放、切片双向联动]
       ├── osa-prompts.js     [集中式系统提示词与自愈修复模板]
       ├── osa-runtime.js     [AI 客户端、智能上下文采样、沙箱执行注入器、自愈重试状态机]
       ├── osa-ui.js          [界面外壳交互控制器、StructuredLogBus、模态框子系统、initApp]
       └── locales/           [按需懒加载语言包（zh-CN、zh-TW、ja、ko、de、fr、es、pt），内置英文兜底，由 sw.js 自动缓存]
```
