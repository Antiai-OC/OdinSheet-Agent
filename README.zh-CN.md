<h1><img src="./docs/assets/osa-logo.svg" alt="OSA Logo" width="36" height="36" align="absmiddle" /> &nbsp;OdinSheet Agent (OSA)</h1>

> **浏览器里即开即用的免费开源 AI 电子表格 —— 100% 本地隐私、断网可用。**  
> 由 **OdinCode** 出品，遵循“大道至简”原则，基于自研虚拟化 Canvas 表格引擎 **OdinSheet** 构建。

[![在线体验](https://img.shields.io/badge/在线体验-osa.101984.xyz-2563eb?style=for-the-badge)](https://osa.101984.xyz)
[![官网与教程](https://img.shields.io/badge/官网与教程-101984.xyz-0ea5e9?style=for-the-badge)](https://101984.xyz)
[![开源协议](https://img.shields.io/badge/License-AGPL--3.0-16a34a?style=for-the-badge)](./LICENSE)
[![零构建](https://img.shields.io/badge/零构建-原生_JS_%2B_Canvas-0f172a?style=for-the-badge)](#快速开始)

[English](./README.md) | **简体中文**

https://github.com/user-attachments/assets/552e70f3-f000-4353-8d28-ce5e28caa143

---

## 为什么选择 OSA？

| 常见痛点 | OSA 的解决方式 |
| :--- | :--- |
| **敏感报表不敢上传云端** | **100% 本地与离线优先** —— 表格数据仅存于浏览器 IndexedDB；直连本地 `LM Studio`、`Ollama`、`vLLM`（本地 `gpt-oss-20b` 即可游刃有余），无任何自有后端。 |
| **订阅收费、环境折腾劝退** | **免费开源、零构建即开即用** —— 无需 `npm install`、无需 Docker、无需注册登录。打开 [osa.101984.xyz](https://osa.101984.xyz) 或双击 `index.html` 立即使用。 |
| **AI 抽风改乱公式与样式** | **原子事务快照 + 瞬时撤回** —— AI 每次操作均受内存快照保护，自动校验公式并自愈重试，随时一键零闪烁撤回 (Undo) / 重做 (Redo)。 |
| **表格格式五花八门** | **全页智能拖拽导入** —— 直接拖入 `.xlsx`、`.xls`、Apple `.numbers`、`.ods`、`.xlsb`、`.csv`、`.tsv`、`.json` 即可编辑；拖入图片自动挂载为 AI 识表附件。 |
| **只有死板数据、缺少可视化** | **公式 + 透视表 + 交互图表一站搞定** —— 内置覆盖日常办公与财务全场景的常用 Excel 函数、多维数据透视表、条件格式与可拖拽缩放的 ECharts 悬浮图表，支持自由换肤与自定义主题色。 |

![OdinSheet Agent (OSA) — 工作台实景预览](./docs/assets/osa-preview.png)

---

## 核心特性

- **自研极简引擎 (OdinSheet)**：纯原生 JavaScript (ES2022+) 与 HTML5 Canvas 编写，零前端框架依赖、零构建步骤、内置纯 SVG 矢量图标；`ECharts`、`ExcelJS` 与 `SheetJS` 均置于 `vendor/` 按需本地异步懒加载，首屏零阻塞。
- **确定性公式与数据模型**：内置近 80 个高频 Excel 函数，覆盖日常办公、财务对账与人事统计等绝大多数使用场景（涵盖 `SUMIFS`、`COUNTIFS`、`AVERAGEIFS`、`SUMPRODUCT`、`XLOOKUP`、`VLOOKUP`、`INDEX/MATCH`、`IFS`、`SWITCH`、`IFNA`、`IFERROR`、`TEXT`、`TEXTJOIN`、`DATEDIF`、`EOMONTH`、`NETWORKDAYS`、`PMT`、`NPV`、`IRR` 等），支持跨表引用、拓扑按需重算与 `#CYCLE!` 循环依赖拦截。
- **单一不可变 Sheet ID**：彻底告别传统表格库 `index` 与 `order` 错位问题，严格校验工作表引用。
- **微秒级原子快照、卡片内脚本编辑与自愈事务**：AI 每次改表均在原子事务快照保护下执行，后置自动校验公式错误，失败即毫秒级无损回滚并触发自愈重试；也支持在执行卡片内直接微调并重跑脚本，同样享受原子校验与一键零闪烁撤回 (Undo) / 重做 (Redo)（导入新文件前同样自动入栈保护）。
- **全能特权 Agent 与「穆宁」数据分析**：原生兼容任何 OpenAI 协议接口（支持本地离线 `LM Studio` / `Ollama` / `vLLM` 及云端大模型）。操作模式支持选区精准切换、多模态截图识表、动态公式、条件格式、多维数据透视表与交互式 ECharts 悬浮图表；对话模式内置只读数据分析师 **穆宁（Muninn）**，支持结构化解读与一键导出 Markdown。
- **全格式互通、智能拖拽与本地隐私**：工作簿通过浏览器原生 IndexedDB 自动保存，内置跨标签页防覆盖保护与离线优先应用外壳（`sw.js`），API 配置仅存于本地 `localStorage`；支持全页智能拖拽（表格文件直接打开、图片自动挂载为 AI 视觉附件），原生支持 `.xlsx`（`ExcelJS` 高保真样式 + `__OSA_SNAPSHOT__` 无损快照）、`.xls`、Apple `.numbers`、`.ods`、`.xlsb`、`.xlsm`（`SheetJS` 按需本地解析）及 `.csv` / `.tsv` / `.txt` / `.json`。
- **精致多主题、可折叠侧栏与 9 语言国际版**：支持可折叠 AI 侧边栏（`Cmd/Ctrl+\`）及无尽暗、迷雾蓝等多款精致主题与自定义色相滑轨；内置英文零延迟兜底，通过 `app/locales/` 按需懒加载独立语言包（支持 `English`、`简体中文`、`繁體中文`、`日本語`、`한국어`、`Deutsch`、`Français`、`Español`、`Português`），自动匹配浏览器首选语言并同时兼容在线部署与本地双击 `file://`。

---

## 快速开始

无需任何 `npm install`、Webpack 或 Vite 构建步骤：

1. **在线直接体验**：浏览器访问 **[osa.101984.xyz](https://osa.101984.xyz)**（首次加载后自动离线缓存，断网也能用）；
2. **本地直接打开**：下载或克隆仓库后，直接双击根目录下的 `index.html` 即可在现代浏览器中立即使用；
3. **本地静态服务器（可选）**：

```bash
python3 -m http.server 8080
```

随后在浏览器中访问 `http://localhost:8080`，在右侧配置面板填入本地（如 `http://127.0.0.1:1234/v1`）或云端 OpenAI 兼容接口地址与模型即可开始使用。

> **本地大模型推荐**：如需本地离线运行（如通过 `LM Studio`、`Ollama` 或 `vLLM`），推荐使用 **`gpt-oss-20b`**，在表格理解、公式编写与代码生成方面表现均衡出色。  
> **重要提醒（开启 CORS）**：使用本地大模型服务时，**请务必开启 CORS（跨域资源共享）**，否则浏览器会拦截请求，导致无法读取和连接本地大模型：
> - **LM Studio**：在 *Developer → Server Settings* 中开启 **Enable CORS**（命令行：`lms server start --cors`）
> - **Ollama**：配置环境变量 `OLLAMA_ORIGINS="*"`（或指定域名）并重启服务（macOS 桌面版先退出 Ollama 后执行 `launchctl setenv OLLAMA_ORIGINS "*"` 再重开；命令行：`OLLAMA_ORIGINS="*" ollama serve`）
> - **vLLM**：启动时传入 JSON 数组参数 `--allowed-origins '["*"]'`（或 `'["https://osa.101984.xyz"]'`）

---

## 目录结构

```text
.
├── index.html                  # 页面结构与核心装配入口
├── sw.js                       # 离线优先应用外壳 Service Worker（原子后台更新）
├── _headers                    # Cloudflare Pages 静态缓存头配置
├── app/
│   ├── app.css                 # 界面主题（含自定义彩虹色相滑轨）与外壳样式
│   ├── odinsheet.css           # OdinSheet 核心样式与内置原生纯 SVG 图标
│   ├── odinsheet.js            # OdinSheet 虚拟化 Canvas 渲染底座、公式引擎与表格模型
│   ├── osa-core.js             # OSA 命名空间、OSA.i18n 注册与懒加载、坐标/浮点工具与 Canonical 模型
│   ├── osa-state.js            # AppState 状态中心、快照历史栈、IndexedDB 与跨标签页保护
│   ├── osa-adapter.js          # OdinSheet 装配桥梁与 ExcelJS/SheetJS/CSV/JSON/HTML 导入导出
│   ├── osa-agent-apis.js       # 特权 Agent 自动化能力与多维透视运算引擎
│   ├── osa-charts.js           # ECharts 原生悬浮图表核心服务
│   ├── osa-prompts.js          # 集中式系统提示词与自愈修复模板（可直接编辑调优）
│   ├── osa-runtime.js          # 执行上下文注入器、流式客户端与自愈重试状态机
│   ├── osa-ui.js               # 界面外壳控制器、全页拖拽导入与模态框子系统
│   └── locales/                # 按需懒加载语言包（zh-CN、zh-TW、ja、ko、de、fr、es、pt）
├── docs/
│   ├── API.md                  # 官方完整 API 参考手册（English）
│   ├── API.zh-CN.md            # 官方完整 API 参考手册（简体中文）
│   ├── ARCHITECTURE.md         # 系统架构设计与工程指南（English）
│   ├── ARCHITECTURE.zh-CN.md   # 系统架构设计与工程指南（简体中文）
│   └── assets/                 # 文档展示截图
├── vendor/
│   ├── echarts.min.js          # Apache ECharts (Apache-2.0, 按需异步加载)
│   ├── exceljs.min.js          # ExcelJS (MIT, 按需异步加载)
│   └── xlsx.full.min.js        # SheetJS Community Edition (Apache-2.0, 按需异步加载)
├── LICENSE                     # GNU AGPL-3.0 开源协议
└── THIRD-PARTY-NOTICES.md      # 第三方开源组件许可声明
```

---

## 隐私与安全

- 100% 纯前端运行，无自有后端服务器收集数据。
- 工作簿数据保存在本地浏览器 IndexedDB，API Base URL / API Key 仅保存在本地 `localStorage`，仅在您主动发送指令时直接请求您配置的模型接口。

---

## 开源协议

本项目基于 **[GNU AGPL-3.0](./LICENSE)** 协议开源。  
你可以免费使用与自部署 OSA；但如果你修改了源码并将其部署为网络服务，须按 AGPL-3.0 协议公开你的修改内容。如需闭源二次开发、去版权白标或企业商业授权，请通过 [101984.xyz/contact](https://101984.xyz/contact.html) 联系作者。  
项目包含的第三方开源库许可说明详见 [THIRD-PARTY-NOTICES.md](./THIRD-PARTY-NOTICES.md)。

本项目由作者与 Antigravity 协作完成。
