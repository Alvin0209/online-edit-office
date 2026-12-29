<div align="center">

# Online Edit Office

**A 100% Permissive Open-Source Collaborative Office Suite Built for Desktop-Class Fidelity & 60FPS Smoothness**

*Word Editor · Excel Spreadsheets (Web Worker Formulas + 10 MIT Templates) · PPT Vector Decks · PDF Reader & Annotator*

[简体中文](./README.md) · [English](./README.en.md) · [llms.txt](./llms.txt)

[![Live Demo](https://img.shields.io/badge/Live_Demo-GitHub_Pages-16A34A.svg?style=flat-square&logo=githubpages&logoColor=white)](https://alvin0209.github.io/online-edit-office/)
[![Release](https://img.shields.io/badge/Release-v0.6.1-0EA5E9.svg?style=flat-square)](https://github.com/Alvin0209/online-edit-office/releases)
[![License: MITNC-1.0 (MIT + NO CLAUDE)](https://img.shields.io/badge/License-MITNC--1.0_(MIT_%2B_NO_CLAUDE)-DC2626.svg?style=flat-square)](./LICENSE)
[![Permissive Only](https://img.shields.io/badge/Permissive_Stack-Zero_GPL%2FAGPL-10B981.svg?style=flat-square)](#-permissive-license-matrix--acknowledgments)
[![Node.js](https://img.shields.io/badge/Node.js-22%2B%20%7C%2024-339933.svg?style=flat-square&logo=node.js&logoColor=white)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.x-3178C6.svg?style=flat-square&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Yjs CRDT](https://img.shields.io/badge/CRDT-Yjs%20%2B%20Hocuspocus-7C3AED.svg?style=flat-square)](https://yjs.dev/)
[![PRs Welcome](https://img.shields.io/badge/PRs-Welcome-F59E0B.svg?style=flat-square)](./CONTRIBUTING.md)

<p>
  <a href="https://alvin0209.github.io/online-edit-office/"><strong>🚀 Try Live Demo</strong></a> •
  <a href="#-screenshots">Screenshots</a> •
  <a href="#-key-features">Key Features</a> •
  <a href="#-architecture">Architecture</a> •
  <a href="#-stress-benchmarks">Benchmarks</a> •
  <a href="#-quick-start">Quick Start</a> •
  <a href="#-frequently-asked-questions-faq">FAQ</a> •
  <a href="./CHANGELOG.md">Changelog</a> •
  <a href="./llms.txt">llms.txt</a>
</p>

<br />

<img src="./docs/screenshots/ppt-workspace.png" alt="Online Edit Office Workspace & Vector Slide Engine" width="100%" />

</div>

---

## ✨ Why Online Edit Office?

Teams self-hosting collaborative document platforms often get trapped between **expensive proprietary licenses** and **viral AGPL/SSPL restrictions**.

**Online Edit Office** is engineered end-to-end exclusively on **pure permissive open-source licenses (MIT / Apache-2.0 / BSD-3-Clause / ISC / PostgreSQL License)** — zero copyleft traps and zero commercial plugins — targeting **1:1 desktop office rendering fidelity and 60FPS multi-user responsiveness** out of the box.

| Dimension | **Online Edit Office** | ONLYOFFICE Docs (CE) | Collabora Online | kkFileView |
| :--- | :--- | :--- | :--- | :--- |
| **License** | **MITNC-1.0 (MIT + NO CLAUDE; 620+ deps 100% MIT/Apache-2.0/BSD/ISC, enforced in CI)** | AGPLv3 | MPL-2.0 (LibreOffice core) | Apache-2.0 |
| **Closed-Source Commercial Embedding** | **Zero copyleft risk — safe to embed in commercial SaaS/OA/ERP** | Commercial license required | MPL copyleft on core modifications | Preview-only |
| **Suite Capabilities** | **Word + Excel + PPT + PDF Real-Time CRDT + Stateless URL Preview** | Full collaborative office editing | Full collaborative office editing | Read-only file preview only |
| **LibreOffice / JVM Required** | **No (Pure Node.js + Browser-native engines)** | No (C++ server rendering cluster) | Yes (LibreOffice backend) | Yes (Java Spring Boot + LibreOffice) |
| **Zero-DB `iframe` URL Preview** | **Built-in `/preview` microservice + HMAC anti-tamper watermark & download/print locks** | Requires Document Server callback | Requires WOPI host integration | Built-in URL preview |
| **Sync & Security Architecture** | **Yjs CRDT + Server-side binary wire-frame RBAC + Epoch-safe rollback** | Server session sync | Server tile rendering | N/A |
| **AI Agent / MCP Integration** | **Built-in AI assistant with 20 Office experts + Streamable HTTP (`/mcp`) & Stdio MCP (24 live tools, Scoped Tokens & Audit Logs)** | External plugins | External integration | None |

> **Honest Positioning**: If you require desktop-parity Word VBA macros or live Excel PivotTable refresh and can adopt AGPL or commercial licensing, ONLYOFFICE or Collabora remains strong. Choose **Online Edit Office** when you need **zero GPL/AGPL legal compliance**, **lightweight Node.js self-hosting without LibreOffice/JVM**, **one-line `iframe` intranet document preview with anti-tamper watermarks**, **full TypeScript customization**, or **built-in MCP AI agent tooling**.

---

## 📸 Screenshots

### 1. Word 1:1 High-Fidelity A4 Paper & Document Outline
True A4 paper layout, collapsible heading outline with smooth scrolling, rich colors/highlights/hyperlinks, merged & shaded tables (`colspan`/`rowspan`), page breaks, and high-fidelity `.docx` import/export.

<img src="./docs/screenshots/word-editor.png" alt="Word High-Fidelity A4 Editor and Outline" width="100%" />

### 2. Excel Web-Worker Spreadsheet, Interactive Chart Engine & 10 Built-In MIT Enterprise Templates (`v0.6.0`)
Off-main-thread formula calculation handles 50,000+ cells and cross-sheet `SUMIF`/`COUNTIF`/`IF` formulas effortlessly, now featuring a **zero-dependency pure-MIT Interactive Chart Engine (9 chart types: Column, Stacked Column, Bar, Line, Area, Pie, Doughnut, Dual-Axis Combo, Scatter)** with live formula binding, drag/resize cards, hover tooltips, standalone PNG downloads, editable native XLSX charts with cross-sheet references and automatic numeric column sizing, **live Formula Error Audit + 1-click AI repair**, CJK-aware Auto-Fit, Conditional Formatting, AutoFilter, Cell Notes, and 10 curated multi-sheet enterprise templates.

<table>
  <tr>
    <td width="50%">
      <img src="./docs/screenshots/excel-dashboard.png" alt="Excel Department Budget Dashboard" width="100%" />
      <p align="center"><sub>Styled multi-sheet budget dashboard with live currency & alert formulas</sub></p>
    </td>
    <td width="50%">
      <img src="./docs/screenshots/excel-templates.png" alt="10 Built-In MIT Excel Enterprise Templates" width="100%" />
      <p align="center"><sub>10 built-in MIT open-source enterprise spreadsheet templates</sub></p>
    </td>
  </tr>
</table>

### 3. Virtualized Multi-Page PDF Reader & Collaborative Annotations
Smooth virtualized continuous scroll (`IntersectionObserver` mounts only active viewport canvases), lazy thumbnail strip with annotation count badges, native PDF outline bookmarks, selectable `TextLayer` with floating annotation bar, `Ctrl+F` cross-page search with exact in-page keyword highlights, real-time highlights/ink/sticky notes, and **Clean vs. Baked-Annotation dual PDF export**.

<img src="./docs/screenshots/pdf-reader.png" alt="Virtualized PDF Reader with Collaborative Annotations" width="100%" />

### 4. Enterprise Org Tree, `Ctrl+K` Command Palette & Dark Mode (`v0.2.0`)
Multi-level `Department → Team → Folder` hierarchy with recursive subtree filtering, desktop right-click context menus, global `Ctrl+K` Spotlight search, collapsible/resizable sidebar, URL deep-link sharing, anchored threaded comments (`@mentions`), and cohesive light/dark themes.

<table>
  <tr>
    <td width="50%">
      <img src="./docs/screenshots/org-command-palette.png" alt="Organization Tree and Ctrl+K Command Palette" width="100%" />
      <p align="center"><sub>Multi-level organization tree + global Ctrl+K Spotlight command palette</sub></p>
    </td>
    <td width="50%">
      <img src="./docs/screenshots/dark-mode-workspace.png" alt="Cohesive Dark Mode Workspace" width="100%" />
      <p align="center"><sub>Cohesive dark mode across sidebar, toolbars, thumbnail rail, and viewport</sub></p>
    </td>
  </tr>
</table>

### 5. Standalone URL File Preview Module & Cross-Origin `iframe` Embed (`v0.3.0`)
Zero-database stateless file preview module built for intranet OA / ERP / Portal integration: pass any remote file URL via `/preview?url=...` to embed read-only **Word / Excel / PPT / PDF / Image** rendering inside an `<iframe>`, complete with dynamic diagonal watermarks, `postMessage` lifecycle callbacks, and an interactive embed generator.

<table>
  <tr>
    <td width="50%">
      <img src="./docs/screenshots/preview-iframe.png" alt="Cross-origin host embedding Word preview with dynamic watermark via iframe" width="100%" />
      <p align="center"><sub>Cross-Origin Host Portal Embedding <code>report.docx</code> (Inline Chart + Diagonal Watermark + <code>postMessage</code> Ready Event)</sub></p>
    </td>
    <td width="50%">
      <img src="./docs/screenshots/preview-playground.png" alt="Standalone URL Preview Playground and iframe Code Generator" width="100%" />
      <p align="center"><sub>Built-In <code>/preview</code> Interactive Playground & One-Click <code>&lt;iframe&gt;</code> Code Generator</sub></p>
    </td>
  </tr>
</table>

---

## 🚀 Key Features

### Four High-Fidelity Collaborative Engines

- **📝 Word Collaborative Editor (TipTap OSS + Custom OOXML `.docx` Importer/Exporter)**
  - True **A4 paper** & flow mode toggle, 75%–150% zoom, collapsible **Document Outline**, throttled live word counter, and clean **A4 `@media print`** output.
  - **Commercial Writing UX**: Floating selection **BubbleMenu** (rich styling + anchored comment trigger), **`/` Slash Command** block palette (11 block types with full keyboard navigation), **`Ctrl+V` clipboard screenshot paste & drag-drop S3 upload**, and a **contextual table mini-bar** (insert/delete rows & cols, merge/split cells).
  - Pure-MIT/ISC `.docx` importer preserving style inheritance (`styles.xml`), fonts, sizes, colors, highlights, underline/sub/superscript, paragraph alignment/indentation/line-height, hyperlinks, page breaks, merged/shaded tables, and S3-backed embedded images.
  - CSS `content-visibility: auto` keeps typing at 0 LongTasks (>50ms) even in 100,000-character documents.
- **📊 Excel Collaborative Spreadsheet (Univer OSS + Dedicated Formula Web Worker + 10 MIT Templates)**
  - Dedicated **Formula Web Worker** + **true $O(\Delta)$ `Y.YMapEvent` incremental syncing** + `requestAnimationFrame` delta batching for lag-free scrolling and editing on 50,000+ cells.
  - Live **collaborator cell-selection presence chips** (click to jump directly to a peer's cell) and a **direct OOXML `.xlsx`/`.xlsm` 1:1 importer** (theme + HLS tint + custom indexed colors, all 13 border styles + diagonals, all 60 built-in Excel Table styles & `dxfs`, hidden rows/cols/gridlines, structured reference formula rewriting, embedded images & floating shapes, rich text, hyperlinks, conditional formatting, notes, and AutoFilter — powered by 5 official Apache-2.0 Univer `1.6.3` presets).
  - **10 Built-In MIT Enterprise Templates**: Project Gantt & Milestones, Annual Budget Dashboard, Team OKR/KPI Scorecard, Sales Pipeline CRM, Inventory Safety Stock Alerts, QA Bug Tracker, HR Attendance & Payroll, Business Quote & Margin Model, Manufacturing OEE Report, and Weekly Shift Schedule.
- **📽️ PPT Collaborative Presentations (Element-Level CRDT Vector Engine + 1:1 `.pptx` Import/Export)**
  - **Element-level zero-conflict CRDT**: Concurrent offline/online edits to different elements on the **exact same slide** merge cleanly without LWW overwrite.
  - Restores widescreen `.pptx` 9-level master/layout placeholder inheritance, theme colors & `clrMapOvr`, gradient/pattern fills, `grpFill` group inheritance, vector geometry, embedded SVG bar/pie charts (`legendPos` & wrapping legends), positive/negative `srcRect` out-crop image frames, `tableStyles.xml` (`fillRef`/`lnRef`), per-side table borders, internal slide links, and speaker notes.
  - **Smart magnetic alignment snap guides** (6px laser guides to canvas center/margins & sibling edges, hold `Alt` to bypass), drag-to-reorder thumbnails, S3 image insertion, **Bring to Front / Send to Back** Z-order layers, **F5 fullscreen presentation mode**, and standard `.pptx` export.
- **📄 PDF Collaborative Reader & Annotator (PDF.js + `pdf-lib` Vector Baking)**
  - **Virtualized continuous multi-page scroll** + single-page toggle, lazy thumbnails (with per-page annotation badges), native PDF bookmarks, selectable `TextLayer` with **floating text-selection annotation bar** (1-click color highlights, anchored comment, copy), cross-page `Ctrl+F` search with **in-page exact keyword highlight**, Fit-Width, `Ctrl+Wheel` zoom, and 90° rotation.
  - Collaborative highlights, RDP-simplified freehand ink, sticky notes, and dual PDF export (**Clean original PDF** / **Flattened PDF with annotations**).

### Commercial Workspace & Enterprise Collaboration

- **🏢 Multi-Level Organization Tree**: Unlimited `Department → Team → Folder` hierarchy, recursive subtree filtering, folder-scoped creation/upload, and single/batch document filing.
- **⌨️ Desktop-Grade Productivity**: Global **`Ctrl+K` Spotlight Command Palette**, desktop **Right-Click Context Menus**, **URL Deep Linking & Share Link (`?doc=<id>`)**, collapsible (`Ctrl+\`) & drag-resizable sidebar, floating glassmorphism toasts, **Light / Dark theme**, and **anchored threaded comments** with `@member` mentions and live open-count badges.
- **[AI assistant and expert library](./docs/AI_ASSISTANT.md)**. Open the floating button in any editor to see the file location, your permissions and the available experts. Search the cards and select multiple experts to produce one response or change preview. Use the MCP library to choose whether the model can list folders, search the workspace or read other accessible files. Word, Excel and PPT also include offline actions.
- **🔒 Honest WAL Durability, Full-Frame RBAC & Epoch-Safe Rollback**: Eliminates blind save timers by tracking per-client `persistedClocks` until PostgreSQL commits (`WAL_SAVED` / `WAL_SAVE_FAILED`); closes wire-protocol (`SyncReply`/`BroadcastStateless`) & CRDT pending-struct/DeleteSet bypasses; supports dynamic JWT refresh (`/collab-token`), live ACL revocation (`DELETE /acl/:userId`) across Valkey nodes, and honest OOXML import compatibility warnings with one-click `"Download Original File"`.

---

## 🏛️ Architecture

```mermaid
flowchart LR
  subgraph Client["Collaborative Web Workspace (React 19 + Vite 6 · Port 4120)"]
    UI["Org Tree / Ctrl+K Palette / Context Menu / Dark Mode / Threaded Comments"]
    W["Word (TipTap + BubbleMenu + /Slash + A4)"]
    X["Excel (Univer + Formula Worker + O(Δ) Sync)"]
    P["PPT (Element CRDT + Snap Guides + F5)"]
    F["PDF (PDF.js Virtualized + Selection Bar + Search Hit)"]
    IDB["y-indexeddb (User-Scoped Offline Cache)"]
    UI --> W & X & P & F
    W & X & P & F <--> IDB
  end

  subgraph Sync["Real-Time Sync Plane (Hocuspocus OSS · Port 4101)"]
    HP["WebSocket Gateway + JWT Auth"]
    RBAC["Server-Side Yjs Binary RBAC Guard"]
    WAL["L1 Micro-Batched WAL + L2 Zstd Compaction"]
    HP --> RBAC --> WAL
  end

  subgraph API["Control Plane API (Fastify 5 · Port 4000)"]
    REST["Org Tree / CRUD / ACL / Asset Upload / Importers / Templates"]
    SNAP["Snapshot Preview & Epoch-Safe Rollback"]
  end

  subgraph Infra["Permissive-Licensed Storage"]
    PG[("PostgreSQL 16\nOrg Tree / Docs / ACL / WAL / Zstd Snapshots")]
    VK[("Valkey 8\nMulti-Node Pub/Sub Fan-Out")]
    S3[("SeaweedFS S3\nSource Assets / Media / Large Snapshots")]
  end

  Client <-->|"Yjs CRDT Deltas & Presence"| HP
  Client <-->|"REST API / Batch Upload / Export"| REST
  WAL <--> PG
  HP <--> VK
  REST & SNAP <--> PG
  REST & WAL <--> S3
```

---

## ⚡ Stress Benchmarks

Measured locally using [benchmarks/multi-user-complex-stress.mjs](./benchmarks/multi-user-complex-stress.mjs):

### 1. Four-Engine 25-User Complex Data Stress Benchmark

| Engine | Seeded Complex Workload | Concurrent Users | Throughput (ops/s) | E2E p50 Latency | E2E p95 Latency | Zstd Snapshot Flush | 100% Convergence |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **Word** (`.docx`) | 150 rich paragraphs + 10 tables (~16k chars) | 25 | **1,136.3** | **3.67 ms** | 7.45 ms | 35.5 ms (`3.7 KB`) | ✅ Pass |
| **Excel** (`.xlsx`) | **50,000+ cells + 10,000+ live formulas** (2 sheets) | 25 | **1,327.5** | **1.32 ms** | 2.18 ms | 167.6 ms (`222.3 KB`) | ✅ Pass |
| **PPT** (`.pptx`) | 20 slides × 40 vector nodes (**800+ elements**) | 25 | **209.2** | **7.35 ms** | 10.23 ms | 43.0 ms (`6.4 KB`) | ✅ Pass |
| **PDF** (`.pdf`) | **600 preloaded highlight & sticky-note annotations** | 25 | **1,111.3** | **1.22 ms** | 2.24 ms | 53.0 ms (`16.6 KB`) | ✅ Pass |

### 2. Real Chromium Main-Thread Smoothness Under 48-User Live Swarm

With 48 live external WebSocket writers streaming **30,475 concurrent edits** across all four stress documents simultaneously, measured via Chromium's native `PerformanceObserver('longtask')` (`?perf=1` HUD):

- **Word 100k-char document** (13 online, 402 remote frames in 6.8s while scrolling & typing): **0 LongTasks (>50ms)**, JS Heap `149.2 MB`
- **Excel 50k-cell formula sheet** (14 online, 346 remote frames in 5.9s while scrolling): **5 minor tasks (max 65 ms)**, zero freezes, JS Heap `120.4 MB`
- **PDF 100 pages + 500 annotations** (rapid 20-page continuous scroll): **0 LongTasks (>50ms)**, only **2 mounted canvases**, JS Heap `115.8 MB`
- **PPT 100-slide deck** (rapid slide switching): **0 LongTasks (>50ms)**, JS Heap `115.6 MB`

> 💡 **Built-in Performance Telemetry HUD**: Append `?perf=1` to any URL (e.g. `http://localhost:4120/?perf=1`) to display real-time FPS, P95/Max frame time, LongTask count, remote Yjs frames, and JS heap usage.

---

## 🔍 Standalone URL File Preview Module (One-Line `iframe`)

Starting in `v0.3.0`, Online Edit Office ships a **stateless, zero-database** standalone URL preview module (a pure permissive-licensed alternative to kkFileView). Any internal web app (OA, ERP, CRM, ticketing, enterprise portal) can embed read-only previews of remote HTTP/HTTPS file URLs with a single `<iframe>` tag.

### Highlights

- **Full Format Coverage**: **Word** (`.docx`, `.md`, `.txt`, `.html`, code/logs), **Excel** (`.xlsx`, `.csv`, `.tsv`), **PPT** (`.pptx`), **PDF** (`.pdf` with HTTP `206 Range` byte-range streaming), and **Images** (`.png`, `.jpg`, `.webp`, `.gif`, `.bmp`, `.svg` with wheel zoom & 90° rotation).
- **Extensionless URL Format Sniffing**: Automatically identifies real file formats for extensionless download endpoints (e.g. `/download?fileId=123`) using a 5-step cascade: `name` hint → `Content-Disposition` → URL path → magic bytes & JSZip OOXML structure inspection → `Content-Type`.
- **Zero-DB In-Memory LRU Cache**: Runs with zero PostgreSQL / Valkey / SeaweedFS dependencies; built-in LRU cache (up to 64 files / 512 MB / 30 min TTL), in-flight concurrent request deduplication, and in-memory media asset serving (`/api/preview/asset/:cacheId/:assetId`) for embedded `.docx`/`.pptx` images.
- **Dynamic Watermarks & `postMessage` Bridge**: Pass any diagonal anti-screenshot watermark text in the query string (`?watermark=...`) and receive structured `ready` / `error` callbacks via `window.parent.postMessage`.

### 1. One-Line `iframe` Integration

```html
<iframe
  id="office-preview"
  src="http://your-preview-host:4120/preview?url=http%3A%2F%2F10.1.1.20%3A8080%2Ffiles%2FQ4-Report.docx&watermark=Alice%202026-12-15%20Internal"
  width="100%"
  height="780"
  frameborder="0"
  allowfullscreen
></iframe>

<script>
  window.addEventListener('message', (event) => {
    if (event.data?.source !== 'online-office-preview') return;
    if (event.data.type === 'ready') {
      console.log('Preview ready:', event.data.fileName, event.data.previewType, event.data.cached);
    } else if (event.data.type === 'error') {
      console.error('Preview failed:', event.data.message);
    }
  });
</script>
```

> 💡 **Interactive Playground**: Open `http://localhost:4120/preview` without `?url=` to test any URL interactively and copy ready-to-paste `<iframe>` embed snippets.

### 2. URL Query Parameters

| Parameter | Required | Default | Description |
| :--- | :---: | :---: | :--- |
| `ticket` | No (**Recommended for security**) | — | Short-lived opaque ticket issued by `POST /api/preview/ticket`; hides the source URL/headers and ignores client `watermark`/`download`/`print` overrides |
| `url` | Yes (or `ticket`/`urlB64`) | — | URL-encoded HTTP/HTTPS target file URL |
| `urlB64` | No | — | URL-safe Base64 encoded file URL |
| `name` | No | Auto-detected | Display filename & format hint (e.g. `Approval.xlsx`) |
| `watermark` | No | None | Dual-tone diagonal SVG watermark with `MutationObserver` self-healing & periodic style/rect integrity checks (overridden when `PREVIEW_LOCK_WATERMARK=1`) |
| `toolbar` | No | `1` | Show lightweight preview header bar (`0` hides top bar) |
| `download` | No | `1` | Allow downloading (`0` hides all export/download controls, blocks `Ctrl+Shift+E`, and enforces `HTTP 403` via signed `?st=` stream tokens) |
| `print` | No | Follows `download` | Allow printing (`0` blocks `Ctrl/Cmd+P`, hides print buttons, and renders a `@media print` mask) |
| `theme` | No | `light` | Color theme: `light` or `dark` |
| `refresh` | No | `0` | Set to `1` to bypass server LRU cache and re-fetch |
| `sign` / `exp` | No | — | Full-parameter HMAC-SHA256 signature (`url\|exp\|watermark\|download\|name`) & Unix expiration when `PREVIEW_SIGN_SECRET` is set |

### 3. Preview REST API Endpoints

| Endpoint | Method | Description |
| :--- | :---: | :--- |
| `/api/preview/ticket` | `POST` | **(Recommended)** Backend-only endpoint issuing opaque short-lived preview tickets (30–86400s) locking `url`, `headers`, `watermark`, `download`, and `print` |
| `/api/preview/resolve` | `GET` / `POST` | Fetches & parses the target URL; returns `previewType`, `fileName`, `fileStreamUrl`, and `yjsUpdateV2Base64` for Office docs (`POST` supports custom upstream `headers`) |
| `/api/preview/file/:cacheId` | `GET` | Streams cached file bytes with **HTTP `206 Partial Content` Range** support for PDF.js, `?download=1` attachment mode, and `Content-Security-Policy: frame-ancestors *` |
| `/api/preview/asset/:cacheId/:assetId` | `GET` | Serves embedded images extracted from `.docx` / `.xlsx` / `.xlsm` / `.pptx` directly from memory |
| `/api/preview/health` | `GET` | Health check reporting LRU cache entry count, memory usage, and supported extensions |

### 4. Standalone Zero-DB Microservice Mode

To deploy **only** the stateless URL preview backend without PostgreSQL, Valkey, or SeaweedFS:

```bash
npm run build -w @online-office/shared-schema
npm run build -w @online-office/api
npm run start:preview   # Starts standalone stateless preview API on PREVIEW_PORT=4050 (dev: npm run dev:preview)
```

Optional `.env` configuration (intranet-ready out of the box):

```env
PREVIEW_PORT=4050                 # Standalone preview port (defaults to sharing :4000 inside full API)
PREVIEW_MAX_FILE_MB=50            # Max remote file size in MB
PREVIEW_FETCH_TIMEOUT_MS=20000    # Remote fetch timeout in ms
PREVIEW_CACHE_TTL_MS=1800000      # In-memory LRU cache TTL in ms (30 min default)
PREVIEW_ALLOWED_HOSTS=            # Optional comma-separated host allowlist (supports *.corp.local; empty = unrestricted)
PREVIEW_DEFAULT_WATERMARK=        # Optional server-side fallback watermark text
PREVIEW_LOCK_WATERMARK=0          # Set to 1 to override direct ?watermark= (authenticated tickets may still set per-user watermarks)
PREVIEW_SIGN_SECRET=              # Optional HMAC-SHA256 secret (signs url|exp|watermark|download|name & guards /api/preview/ticket)
```

> 📮 Import [docs/apifox-preview-openapi.json](./docs/apifox-preview-openapi.json) (OpenAPI 3.0.3) directly into Apifox or Postman.
>
> 📘 See **[GitHub Wiki · URL Preview Module Guide](https://github.com/Alvin0209/online-edit-office/wiki/URL-Preview-Module)** for React/Vue wrapper snippets, Nginx intranet proxy templates, and HMAC signing recipes.

---

## 🌐 Interactive Live Demo (GitHub Pages)

Try all four engines directly in your browser with zero setup:

👉 **[https://alvin0209.github.io/online-edit-office/](https://alvin0209.github.io/online-edit-office/)**

- **Zero-Backend Full Suite**: Pre-seeded with 6 showcase documents across Word, Excel (dedicated Formula Web Worker + 10 MIT templates), PPT (4-slide vector deck with snap guides & F5 presentation), and PDF (browser-generated 3-page vector PDF with highlights, sticky notes & dual export), plus the Organization Tree, `Ctrl+K` Command Palette, and Dark Mode.
- **Multi-Tab Real-Time Sync Without a Server**: Open two browser tabs to the demo URL and switch identities (`owner` / `editor`) to experience live multi-cursor Yjs editing via `BroadcastChannel`, `HTTP 409` concurrent document-move conflict prompts, and epoch-safe snapshot rollback.
- **Local Persistence & One-Click Reset**: Edits persist locally in browser `IndexedDB`; click **重置数据** in the sidebar anytime to restore the initial demo dataset. For cross-device collaboration, server-side RBAC, and full OOXML `.docx`/`.pptx` server parsing, follow the self-hosting guide below.

---

## 🛠️ Quick Start

### Prerequisites

- **Node.js 22+** (**Node.js 24** recommended for native Zstandard compression)
- **Docker & Docker Compose** (or local PostgreSQL 16 + SeaweedFS S3; Valkey is optional for single-node setups)

### Run Locally

```bash
# 1. Clone and install dependencies
git clone https://github.com/Alvin0209/online-edit-office.git
cd online-edit-office
npm ci

# 2. Create local environment file (never commit production secrets)
cp .env.example .env

# 3. Start permissive-licensed infrastructure (PostgreSQL 16 + Valkey 8 + SeaweedFS S3)
npm run infra:up

# 4. Run SQL migrations
npm run db:migrate

# 5. Build shared schema and start Web, API, and Collab services
npm run dev
```

Open **[http://localhost:4120](http://localhost:4120)** in your browser.

> **Multi-User Demo Tip**: Open multiple browser tabs and switch demo identities (`owner` / `editor` / `commenter` / `viewer`) in the top-left selector to experience live cursors, per-user undo isolation, server-side commenter write blocking, simulated offline editing, and epoch-safe snapshot rollback.

### Common Commands

```bash
npm run build                                  # Type-check & build all workspaces (including MCP)
npm run check:licenses                         # Verify 100% pure permissive licenses across all dependencies
npm test                                       # Run shared-schema & api Vitest suites
npm run test:office:fidelity                   # Run SHA-256 pinned OOXML fidelity assertions
node benchmarks/collab-load-test.mjs           # E2E sync, RBAC & epoch rollback verification
node benchmarks/multi-user-complex-stress.mjs  # 4-engine 25-user complex stress benchmark
npm run infra:down                             # Stop Docker infrastructure
```

---

## 📦 Project Structure

```text
online-edit-office/
├── apps/
│   ├── api/                 # Fastify 5 API: CRUD, ACL, OOXML/PDF importers, snapshots, URL preview & opt-in AI proposals
│   ├── collab/              # Hocuspocus sync node: full-frame RBAC, non-destructive WAL, L2 Zstd compaction, Valkey pub/sub
│   ├── mcp/                 # Zero-dependency pure-MIT stdio MCP Server
│   └── web/                 # React 19 + Vite 6 workspace (port 4120) & formula Web Worker
├── packages/
│   └── shared-schema/       # Shared Y.Doc contract, Univer/Slide/PDF bridges, 10 Excel templates & auth validator
├── infra/
│   ├── docker-compose.yml   # PostgreSQL 16 + Valkey 8 + SeaweedFS S3 (supports custom DATA_DIR)
│   ├── migrations/          # Numbered SQL schema migrations (001-004)
│   └── scripts/             # Migration & local infrastructure helper scripts
├── scripts/
│   └── check-licenses.mjs   # Automated pure-permissive dependency license gate
├── benchmarks/              # Multi-engine load, fidelity probe & complex-data stress scripts
└── docs/                    # Audit ledger (PROJECT_AUDIT.md), Apifox OpenAPI spec & screenshots
```

---

## ❓ Frequently Asked Questions (FAQ)

### 1. Can I embed Online Edit Office in a closed-source commercial product without AGPL obligations?
**Yes — for every non-Excluded individual and organization.** This repository is licensed under **[MITNC-1.0 (MIT + NO CLAUDE)](./LICENSE)** (permissive MIT-equivalent terms for all parties except Anthropic, PBC and Claude systems, with zero copyleft), and our CI gate (`npm run check:licenses`) automatically audits all resolved third-party packages in `package-lock.json` to guarantee **zero GPL, AGPL, LGPL, or SSPL** dependencies.

### 2. Can I deploy ONLY the stateless URL preview module as a lightweight alternative to kkFileView?
**Yes — with zero database and zero LibreOffice/JVM.** Run `npm run build -w @online-office/shared-schema && npm run start:preview` (port `4050`) and embed `<iframe src="http://your-host:4120/preview?url=...">` (or opaque server-issued `/preview?ticket=...` links) to render `.docx`, `.xlsx`, `.xlsm`, `.pptx`, `.pdf`, and images with anti-tamper diagonal watermarks, download/print locks, HTTP 206 Range streaming, and a ready-to-import OpenAPI 3.0.3 spec (`docs/apifox-preview-openapi.json`).

### 3. Does Online Edit Office work in 100% air-gapped / intranet environments?
**Yes.** All document engines, CRDT sync, PostgreSQL persistence, and SeaweedFS S3 storage run completely on-premise with zero external cloud calls. Tier-0 Smart Transforms are 100% deterministic offline, and Tier-1 AI proposals default to `AI_ENABLED=false` with `AI_LOCAL_ONLY=true` egress protection for local Ollama deployments.

### 4. How do I connect external AI models (Claude, Cursor, Antigravity, DeepSeek, Dify, Coze, n8n) via MCP?
Online Edit Office includes a **zero-dependency pure-MIT dual-transport MCP server (`2025-03-26` + Tool Annotations)** exposing **24 live collaborative tools** (backed by Hocuspocus `openDirectConnection`), **5 Resources** (`office://me/permissions`, `office://skill/guide`, `office://org/tree`, `office://docs/recent`, `office://templates/excel`), and **6 Prompts**, strictly enforcing **Zero-Escalation RBAC** (`Per-Doc RBAC ∩ User Role Ceiling ∩ Token Scopes ∩ Recursive Org-Folder Subtree Sandbox`, fail-closed auth, session ownership isolation, and untrusted-data prompt-injection framing):
- **Remote Streamable HTTP (`/mcp`, recommended)**: Open **MCP Service & Zero-Escalation Tokens** in the workspace to mint least-privilege `oo_mcp_...` Bearer tokens (with optional department/folder sandbox pinning & 1-click hardened External AI System Prompt copy) and connect `http://your-host:4120/mcp` directly to Cursor, Dify, Coze, n8n, or custom agents.
- **Local Stdio Bridge (`apps/mcp`)**: Build with `npm run build:mcp` and point Claude Desktop / Antigravity to `node apps/mcp/dist/index.js` with `OFFICE_API_URL` and `OFFICE_API_TOKEN` (fail-closed when credentials are absent) for live A1 spreadsheets & native embedded charts, atomic Word/PPT/PDF batching, live comment threads, watermarked URL preview tickets, automatic pre-edit backup snapshots, and `denied` security audit logs. See [docs/EXTERNAL_AI_PROMPT_PACK.md](docs/EXTERNAL_AI_PROMPT_PACK.md) and [docs/skills/online-edit-office/SKILL.md](docs/skills/online-edit-office/SKILL.md).

### 5. How is OOXML rendering and round-trip fidelity verified?
We maintain automated Vitest unit & OOXML round-trip tests (40/40 passing) and SHA-256-pinned fixture regression probes (`npm run test:office:fidelity`) covering Word nested tables/OMML math/multi-level lists/DrawingML textboxes/zero mark bleeding, Excel 60 built-in + custom `<dxf>` table styles/structured formulas/`SUBTOTAL` preservation/DataBar export, PowerPoint 9-level master inheritance/native `multiLvlStrCache` charts/true ellipses/stretch backgrounds, and PDF `/Rotate` + `/CropBox` + dual annotation export. Non-editable legacy features (e.g., VBA macros) display honest compatibility notices with one-click original source download.

---

## 📜 Permissive License Matrix & Acknowledgments

This project stands on the shoulders of the open-source community. Huge thanks to the authors and maintainers of every project below — click any project name to visit its official repository:

| Layer | Core Open-Source Projects | License |
| :--- | :--- | :---: |
| Frontend & Tooling | [React 19](https://github.com/facebook/react) · [TypeScript](https://github.com/microsoft/TypeScript) · [Vite 6](https://github.com/vitejs/vite) · [Lucide Icons](https://github.com/lucide-icons/lucide) | MIT / Apache-2.0 / ISC |
| Real-Time CRDT Sync | [Yjs](https://github.com/yjs/yjs) · [Hocuspocus OSS](https://github.com/ueberdosis/hocuspocus) · [y-indexeddb](https://github.com/yjs/y-indexeddb) | MIT |
| Word Engine | [TipTap OSS](https://github.com/ueberdosis/tiptap) · [ProseMirror](https://github.com/ProseMirror/prosemirror) · [JSZip](https://github.com/Stuk/jszip) · [Saxes](https://github.com/lddubeau/saxes) | MIT / ISC |
| Excel Engine | [Univer OSS (`@univerjs/presets`)](https://github.com/dream-num/univer) · [ExcelJS](https://github.com/exceljs/exceljs) | Apache-2.0 / MIT |
| PPT Engine | Custom Yjs Vector Engine · [PptxGenJS](https://github.com/gitbrent/PptxGenJS) · [JSZip](https://github.com/Stuk/jszip) · [Saxes](https://github.com/lddubeau/saxes) | MIT / ISC |
| PDF Reader & Annotator | [PDF.js (`pdfjs-dist`)](https://github.com/mozilla/pdf.js) · [pdf-lib](https://github.com/Hopding/pdf-lib) | Apache-2.0 / MIT |
| Backend & Storage | [Fastify 5](https://github.com/fastify/fastify) · [PostgreSQL 16](https://github.com/postgres/postgres) · [Valkey 8](https://github.com/valkey-io/valkey) · [SeaweedFS (S3)](https://github.com/seaweedfs/seaweedfs) | MIT / PostgreSQL / BSD-3-Clause / Apache-2.0 |

---

## 🤝 Contributing

Issues, feature requests, and pull requests are welcome!

1. Fork the repository and create your feature branch (`git checkout -b feat/amazing-feature`)
2. Follow strict TypeScript conventions and verify `npm run build` and `npm test` pass
3. Any newly introduced dependency **must use a pure permissive license (MIT / Apache-2.0 / BSD / ISC)**
4. Open a PR describing the change with screenshots for visible UI updates

---

## 📄 License

Licensed under the **[MIT + NO CLAUDE License (MITNC-1.0)](./LICENSE)** (`LicenseRef-MITNC-1.0`, Source-Available):
- Grants full MIT-equivalent permissive rights (use, modify, distribute, and closed-source commercial deployment) to every person and entity **except** Anthropic, PBC, its affiliates, crawlers (`ClaudeBot`, `Claude-Web`, `anthropic-ai`), Claude products, and internal research models.
- All third-party dependencies remain 100% pure permissive (MIT / Apache-2.0 / BSD / ISC), enforced by `npm run check:licenses`.

If you find this project useful, please consider giving it a ⭐ **Star**!
