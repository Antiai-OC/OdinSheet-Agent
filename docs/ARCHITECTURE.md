# OdinSheet Agent (OSA) - Architecture & Engineering Guide

**English** | [简体中文](./ARCHITECTURE.zh-CN.md)

> Designed for core maintainers and AI collaboration, this guide outlines the architectural positioning, design philosophy, system topology, and module responsibilities of **OSA (OdinSheet Agent)**.

---

## 1. Architecture & Core Philosophy

**OSA (OdinSheet Agent)** is a lightweight, deterministic spreadsheet and AI data-analysis Agent running entirely in modern browsers.

### Core Design Principle: Great Simplicity
1.  **Zero Build Overhead & Native Web Stack**:
    Eliminates heavy bundlers such as Webpack or Vite. Built purely on modern browser ES2022+, CSS custom properties, and native DOM/Canvas APIs, assembled linearly via `<script>` tags for instant launch.
2.  **Radical Weight Reduction**:
    Powered by the custom **OdinSheet** virtualized Canvas viewport engine with built-in pure-CSS SVG vector icons—no jQuery or heavy frontend frameworks. `ECharts`, `ExcelJS`, and `SheetJS` are lazily hydrated locally on demand only when charts or spreadsheet import/export are triggered, leaving zero third-party blocking on initial load.
3.  **Single Source of Truth & Deterministic Transactions**:
    State, rendering, and execution context are cleanly separated. Every mutation to workbook state runs under read-only in-memory snapshot protection, delivering sub-5ms zero-flicker Undo / Redo.

---

## 2. System Topology & Module Responsibilities

```text
index.html (Application entry point)
  ├── sw.js           (Offline-first app-shell Service Worker with atomic background updates)
  ├── _headers        (Cloudflare Pages static caching rules)
  ├── app/odinsheet.css (Core spreadsheet styles & built-in native pure-SVG icons)
  ├── app/app.css       (Application shell & multi-theme styles)
  │
  ├── vendor/ (On-demand local hydration — zero initial load blocking)
  │    ├── echarts.min.js     (Interactive floating charts, loaded on demand)
  │    ├── exceljs.min.js     (High-fidelity .xlsx import/export, loaded on demand)
  │    └── xlsx.full.min.js   (SheetJS multi-format parser: .xls / .numbers / .ods / .xlsb / .xlsm, loaded on demand)
  │
  └── app/ (OdinSheet engine + 8 cohesive core modules + lazy-loaded locale packs)
       ├── osa-core.js        [Single root namespace window.OSA, OSA.i18n registry/loader, coordinate/formatting/drop primitives & Canonical model]
       ├── odinsheet.js       [OdinSheet virtualized Canvas renderer, formula engine & workbook model]
       ├── osa-state.js       [AppState singleton, SnapshotManager stack, native IndexedDB persistence & cross-tab sync]
       ├── osa-adapter.js     [OdinSheet assembly bridge & ExcelJS/SheetJS/CSV/JSON/HTML I/O adapters]
       ├── osa-agent-apis.js  [Privileged Agent APIs, sort/filter, multi-dimensional pivot engine & chart bridge]
       ├── osa-charts.js      [ECharts floating chart lifecycle, 8 chart types, drag/resize & interactive slicing]
       ├── osa-prompts.js     [Centralized system prompts & self-healing repair templates]
       ├── osa-runtime.js     [LLM streaming client, smart context sampling, sandbox injector & self-healing state machine]
       ├── osa-ui.js          [Shell UI controller, StructuredLogBus, modal subsystems & initApp]
       └── locales/           [On-demand locale packs (zh-CN, zh-TW, ja, ko, de, fr, es, pt); English built-in fallback, cached by sw.js]
```
