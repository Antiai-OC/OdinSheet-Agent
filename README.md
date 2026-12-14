
<h1><img src="./docs/assets/osa-logo.svg" alt="OSA Logo" width="36" height="36" align="absmiddle" /> &nbsp;OdinSheet Agent (OSA)</h1>

> **A Calm, Private AI Spreadsheet in Your Browser — Free & Open Source.**  
> Built by **OdinCode** around the philosophy of *Great Simplicity*, powered by the custom virtualized Canvas spreadsheet engine **OdinSheet**.

[![Live Demo](https://img.shields.io/badge/Live_Demo-osa.101984.xyz-2563eb?style=for-the-badge)](https://osa.101984.xyz)
[![Website & Guides](https://img.shields.io/badge/Website_%26_Guides-101984.xyz-0ea5e9?style=for-the-badge)](https://101984.xyz)
[![License](https://img.shields.io/badge/License-AGPL--3.0-16a34a?style=for-the-badge)](./LICENSE)
[![Zero Build](https://img.shields.io/badge/Zero_Build-Vanilla_JS_%2B_Canvas-0f172a?style=for-the-badge)](#quick-start)

**English** | [简体中文](./README.zh-CN.md)


https://github.com/user-attachments/assets/552e70f3-f000-4353-8d28-ce5e28caa143


---

## Why OSA?

| Pain Point | How OSA Solves It |
| :--- | :--- |
| **Cloud AI uploads sensitive spreadsheets** | **100% Local & Offline-First** — workbooks stay in browser IndexedDB; connect directly to local `LM Studio`, `Ollama`, or `vLLM` (even `gpt-oss-20b` runs smoothly) with zero backend servers. |
| **Paid subscriptions & bloated setup** | **Free, Open-Source & Zero-Build** — no `npm install`, no Docker, no accounts. Open [osa.101984.xyz](https://osa.101984.xyz) or double-click `index.html` and start immediately. |
| **AI breaks formulas or ruins formatting** | **Atomic Transactions & Instant Undo** — every AI edit runs inside an in-memory snapshot with automatic formula validation, self-healing retries, and zero-flicker Undo / Redo. |
| **Messy file formats** | **Drag & Drop Everything** — drop `.xlsx`, `.xls`, Apple `.numbers`, `.ods`, `.xlsb`, `.csv`, `.tsv`, `.json` directly onto the page, or drop images for AI vision-to-table extraction. |
| **Static tables with no visuals** | **Live Formulas, Pivots & Interactive Charts** — deterministic Excel formulas covering everyday office, finance & HR workflows, multi-dimensional pivot tables, conditional formatting, and draggable floating ECharts visualizations in one workspace. |

![OdinSheet Agent (OSA) — Workspace Overview](./docs/assets/osa-preview.png)

---

## Key Highlights

- **Custom Minimalist Engine (OdinSheet)**: Written in pure vanilla JavaScript (ES2022+) and HTML5 Canvas with zero frontend framework dependencies, zero build steps, and built-in pure SVG icons. `ECharts`, `ExcelJS`, and `SheetJS` are bundled locally under `vendor/` and hydrated asynchronously on demand with zero initial load blocking.
- **Deterministic Formula & Data Engine**: Built-in support for ~80 high-frequency Excel formulas covering everyday business, finance, and HR workflows (including `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `SUMPRODUCT`, `XLOOKUP`, `VLOOKUP`, `INDEX/MATCH`, `IFS`, `SWITCH`, `IFNA`, `IFERROR`, `TEXT`, `TEXTJOIN`, `DATEDIF`, `EOMONTH`, `NETWORKDAYS`, `PMT`, `NPV`, `IRR`, etc.) with cross-sheet references, on-demand topological recalculation, and `#CYCLE!` circular-reference detection.
- **Immutable Single Sheet ID**: Eliminates the classic `index` vs. `order` mismatch across worksheets with strict sheet-reference validation.
- **Microsecond Atomic Snapshots, In-Card Script Editing & Self-Healing Transactions**: Every AI spreadsheet mutation runs inside an atomic transaction guarded by an in-memory snapshot, with post-execution formula validation, instant zero-flicker rollback on error, and automatic self-healing retries. You can also edit and re-run generated JavaScript directly inside any execution card under the same atomic undo/rollback protection (`Ctrl+Z/Y`, including undo before file imports).
- **Privileged Agent Automation & Muninn Analyst**: Works seamlessly with any OpenAI-compatible API endpoint (local offline `LM Studio`, `Ollama`, `vLLM`, or cloud LLMs). Operation mode handles multimodal image-to-table extraction, dynamic formulas, conditional formatting, multi-dimensional pivots, and floating ECharts with selection-aware scope tracking; Chat mode features **Muninn**, a read-only data analyst with structured Markdown export.
- **Multi-Format Interoperability, Drag-and-Drop & Local Privacy**: Workbooks auto-save to local browser IndexedDB with cross-tab conflict protection and an offline-first Service Worker app shell (`sw.js`), while API settings stay strictly in local `localStorage`. Supports full-page drag-and-drop (spreadsheets open directly; images attach to AI vision) and local parsing for `.xlsx` (high-fidelity via `ExcelJS` with lossless `__OSA_SNAPSHOT__`), `.xls`, Apple `.numbers`, `.ods`, `.xlsb`, `.xlsm` (on-demand via `SheetJS`), `.csv`, `.tsv`, `.txt`, and `.json`.
- **Refined Multi-Theme Workspace & 9-Language International UI**: Collapsible AI sidebar (`Cmd/Ctrl+\`) with curated Light & Warm Carbon Dark themes plus a custom hue slider. Built-in English fallback with on-demand lazy-loaded locale packs under `app/locales/` (`English`, `简体中文`, `繁體中文`, `日本語`, `한국어`, `Deutsch`, `Français`, `Español`, `Português`), auto-detecting browser language and working seamlessly both online and via local `file://`.

---

## Quick Start

No `npm install`, Webpack, or Vite build step is required:

1. **Try Online**: Open **[osa.101984.xyz](https://osa.101984.xyz)** directly in your browser (caches automatically for offline use).
2. **Direct Local Launch**: Download or clone the repository and double-click `index.html` in any modern browser.
3. **Local Static Server (Optional)**:

```bash
python3 -m http.server 8080
```

Then open `http://localhost:8080`, enter your local (e.g. `http://127.0.0.1:1234/v1`) or cloud OpenAI-compatible API Base URL, API Key, and model in the right sidebar, and start working.

> **Local LLM Recommendation**: For local offline deployment (e.g. via `LM Studio`, `Ollama`, or `vLLM`), **`gpt-oss-20b`** is recommended for strong spreadsheet reasoning and formula/code generation quality.  
> **Important (CORS)**: Be sure to **enable CORS** in your local LLM server—otherwise the browser will block requests and OSA will not be able to connect to your local model:
> - **LM Studio**: Enable **CORS** in *Developer → Server Settings* (or `lms server start --cors`)
> - **Ollama**: Set `OLLAMA_ORIGINS="*"` (or your OSA origin) in system/service env (e.g. macOS desktop: `launchctl setenv OLLAMA_ORIGINS "*"` then restart Ollama; CLI: `OLLAMA_ORIGINS="*" ollama serve`)
> - **vLLM**: Pass `--allowed-origins '["*"]'` (or `'["https://osa.101984.xyz"]'`) to `vllm serve`

---

## Directory Structure

```text
.
├── index.html                  # Application entry point & script assembly
├── sw.js                       # Offline-first app-shell Service Worker (atomic background updates)
├── _headers                    # Cloudflare Pages caching headers
├── app/
│   ├── app.css                 # Application shell & multi-theme styles (incl. custom hue slider)
│   ├── odinsheet.css           # OdinSheet core styles & native pure-SVG icons
│   ├── odinsheet.js            # OdinSheet virtualized Canvas engine, formula engine & model
│   ├── osa-core.js             # OSA namespace, OSA.i18n registry/loader, coordinate/float utilities & Canonical model
│   ├── osa-state.js            # AppState, SnapshotManager, IndexedDB storage & cross-tab sync
│   ├── osa-adapter.js          # OdinSheet bridge & ExcelJS/SheetJS/CSV/JSON/HTML I/O
│   ├── osa-agent-apis.js       # Privileged Agent APIs & multi-dimensional pivot engine
│   ├── osa-charts.js           # Floating interactive ECharts service
│   ├── osa-prompts.js          # Centralized system prompts & self-healing repair templates
│   ├── osa-runtime.js          # Execution context injector, streaming client & self-healing loop
│   ├── osa-ui.js               # Shell UI controller, smart file drop zone & interactive modals
│   └── locales/                # Lazy-loaded locale packs (zh-CN, zh-TW, ja, ko, de, fr, es, pt)
├── docs/
│   ├── API.md                  # Full API Reference Manual (English)
│   ├── API.zh-CN.md            # Full API Reference Manual (简体中文)
│   ├── ARCHITECTURE.md         # System Architecture & Engineering Guide (English)
│   ├── ARCHITECTURE.zh-CN.md   # System Architecture & Engineering Guide (简体中文)
│   └── assets/                 # Documentation screenshots
├── vendor/
│   ├── echarts.min.js          # Apache ECharts (Apache-2.0, loaded on demand)
│   ├── exceljs.min.js          # ExcelJS (MIT, loaded on demand)
│   └── xlsx.full.min.js        # SheetJS Community Edition (Apache-2.0, loaded on demand)
├── LICENSE                     # GNU AGPL-3.0 License
└── THIRD-PARTY-NOTICES.md      # Third-Party Open Source Licenses
```

---

## Privacy & Security

- Runs 100% client-side in your browser with no proprietary backend server collecting your data.
- Workbooks are stored locally in browser IndexedDB, and API Base URL / API Key are stored solely in local `localStorage`, sent only to the model endpoint you explicitly configure.

---

## License

This project is licensed under the **[GNU Affero General Public License v3.0 (AGPL-3.0)](./LICENSE)**.  
You are free to use, study, and self-host OSA; if you modify OSA and deploy it as a network service, you must make your modified source code available under AGPL-3.0. For closed-source commercial deployment, white-labeling, or enterprise licensing, please contact the author via [101984.xyz/contact](https://101984.xyz/contact.html).  
Third-party open-source components are listed in [THIRD-PARTY-NOTICES.md](./THIRD-PARTY-NOTICES.md).

Co-built with Antigravity.
