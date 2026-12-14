<div align="center">

# Online Edit Office

**A 100% Permissive Open-Source Collaborative Office Suite (Word / Excel / PPT / PDF) Built for Desktop-Class Fidelity & Smoothness**

[简体中文](./README.md) | [English](./README.en.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Node.js](https://img.shields.io/badge/Node.js-22%2B%20%7C%2024-339933.svg)](https://nodejs.org/)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.x-3178C6.svg)](https://www.typescriptlang.org/)
[![Yjs CRDT](https://img.shields.io/badge/CRDT-Yjs%20%2B%20Hocuspocus-7C3AED.svg)](https://yjs.dev/)

</div>

---

## Overview

**Online Edit Office** is a self-hostable, high-performance real-time collaborative office suite covering **Word documents, Excel spreadsheets, PowerPoint presentations, and PDF readers/annotators** in one unified monorepo.

Every dependency across the entire stack uses a **pure permissive license (MIT / Apache-2.0 / BSD-3-Clause / ISC / PostgreSQL License)** — zero AGPL/GPL/SSPL viral restrictions or proprietary extensions. Designed around **1:1 local desktop fidelity and 60FPS responsiveness**, it combines Yjs CRDT real-time sync, an off-main-thread Web Worker formula engine, 10 built-in enterprise Excel templates, and epoch-safe version rollback.

---

## Key Features

### 1. Four High-Fidelity Collaborative Engines

- **Word Collaborative Editor (TipTap OSS + Custom High-Fidelity `.docx` Import/Export)**
  - True **A4 paper layout** & flow mode toggle, zoom controls (75%–150%), collapsible **Document Outline** with smooth heading jumps, and live word count.
  - Pure-MIT/ISC OOXML `.docx` importer & exporter preserving style inheritance, fonts, sizes, text colors, highlights, underline/sub/superscript, alignment, first-line indentation, line height, hyperlinks, page breaks, merged/shaded tables (`colspan`/`rowspan`), and embedded images stored in S3.
  - Uses CSS `content-visibility: auto` and throttled outline indexing for jank-free typing even in 100,000-character documents.
- **Excel Collaborative Spreadsheet (Univer OSS + Dedicated Formula Web Worker + 10 MIT Templates)**
  - Offloads formula calculation to a dedicated **Web Worker** with `requestAnimationFrame` delta syncing, keeping 50,000+ cells & 10,000+ live formulas smooth during multi-user editing.
  - High-fidelity `.xlsx` import & export preserving fills, fonts, alignment, borders, number/currency formats, column widths, row heights, and frozen panes.
  - **10 Built-In MIT Enterprise Multi-Sheet Templates**: Project Gantt & Milestones, Annual Department Budget Dashboard, Team OKR & KPI Scorecard, Sales Pipeline CRM, Inventory & Safety Stock Alerts, QA Bug Tracker, HR Attendance & Payroll, Business Quote & Margin Model, Manufacturing Line OEE Report, and Weekly Shift Schedule — complete with cross-sheet `SUMIF`/`COUNTIF`/`IF` live formulas.
- **PPT Collaborative Presentations (Custom Yjs Vector Slide Engine + 1:1 `.pptx` Import/Export)**
  - Accurately renders widescreen `.pptx` layouts, master/theme colors, vector geometry (hexagons, chevrons, cards, connectors), embedded SVG bar charts, cropped images (`srcRect`), per-side table borders, internal slide hyperlinks, and speaker notes.
  - Includes live slide thumbnail strip, keyboard shortcuts, **F5 fullscreen presentation mode**, and standard `.pptx` export.
- **PDF Collaborative Reader & Annotator (PDF.js + `pdf-lib` Vector Baking Export)**
  - **Virtualized continuous multi-page scrolling** (`IntersectionObserver` mounts only active viewport pages — keeping memory flat on 100-page PDFs) plus single-page mode.
  - Collapsible lazy-rendered **Thumbnail Sidebar** (with per-page annotation count badges), native **PDF Outline/Bookmarks**, native **`TextLayer` text selection & copy**, cross-page `Ctrl+F` search, Fit-Width, `Ctrl+Wheel` zoom, and 90° rotation.
  - Real-time collaborative highlights, freehand ink (with Ramer-Douglas-Peucker simplification), sticky notes, and dual export (**Clean PDF without annotations** / **Baked PDF with annotations**).

### 2. Enterprise Real-Time Collaboration & Durability

- **Unified `Y.Doc` Contract & Per-User Isolated Undo**: All four engines share a structured `Y.Doc` (`prosemirror`, `workbook`, `slides`, `pdfLayers`, `comments`) with per-user `Y.UndoManager`.
- **Server-Side Namespace RBAC**: Supports `owner / editor / commenter / viewer` roles; Hocuspocus validates Yjs binary updates server-side inside `beforeHandleMessage` so commenters can never tamper with body content.
- **L1 Micro-Batched WAL + L2 Zstd Snapshots + Epoch-Safe Rollback**: High-frequency edits flush via batched WAL and compact into Zstd-compressed snapshots; rolling back creates a safety checkpoint and increments `doc_epoch`, signaling online peers to seamlessly reload and preventing stale offline caches from overwriting restored versions.
- **Offline Continuity & Save Status**: User-scoped `y-indexeddb` caching, live cloud-save status indicator (`Saved / Saving / Offline Cached`), `Ctrl+S` manual checkpointing, and desktop-style keyboard shortcuts.
- **Batch Multi-Format Upload & Trash**: Drag-and-drop batch upload for `.docx`, `.xlsx`, `.pptx`, and `.pdf`, plus soft delete, trash recovery, and permanent purge.

---

## Pure Permissive Tech Stack

| Layer | Technologies | License |
| :--- | :--- | :--- |
| Frontend & Build | React 19 + TypeScript + Vite 6 | MIT |
| CRDT & Sync | Yjs + Hocuspocus OSS + y-indexeddb | MIT |
| Word Engine | TipTap OSS + ProseMirror + JSZip + Saxes | MIT / ISC |
| Excel Engine | Univer OSS (`@univerjs/presets`) + ExcelJS | Apache-2.0 / MIT |
| PPT Engine | Custom Yjs Slide Engine + PptxGenJS + JSZip + Saxes | MIT / ISC |
| PDF Engine | PDF.js (`pdfjs-dist`) + `pdf-lib` | Apache-2.0 / MIT |
| Backend & Infra | Fastify 5 + PostgreSQL 16 + Valkey 8 + SeaweedFS (S3) | MIT / PostgreSQL / BSD-3-Clause / Apache-2.0 |

---

## Multi-User Stress Benchmark

Measured locally with [multi-user-complex-stress.mjs](benchmarks/multi-user-complex-stress.mjs) under **25 concurrent WebSocket editors** on complex loaded documents:

| Engine | Seeded Complex Workload | Concurrent Users | Throughput (ops/s) | E2E p50 Latency | E2E p95 Latency | 100% Convergence |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: |
| **Word** | 150 rich paragraphs + 10 tables (~16k chars) | 25 | 1,136.3 | **3.67 ms** | 7.45 ms | ✅ |
| **Excel** | 50,000+ cells + 10,000+ live formulas (2 sheets) | 25 | 1,327.5 | **1.32 ms** | 2.18 ms | ✅ |
| **PPT** | 20 slides × 40 vector elements (800+ nodes) | 25 | 209.2 | **7.35 ms** | 10.23 ms | ✅ |
| **PDF** | 600 preloaded highlight & sticky-note annotations | 25 | 1,111.3 | **1.22 ms** | 2.24 ms | ✅ |

> Append `?perf=1` to the URL (e.g. `http://localhost:4120/?perf=1`) to enable the opt-in real-time Chromium HUD showing live FPS, Long Tasks (>50ms), remote Yjs sync frames, and JS heap usage.

---

## Project Structure

```text
online-edit-office/
├── apps/
│   ├── api/                 # Fastify REST API: CRUD, RBAC, OOXML/PDF importers, snapshots & epoch rollback
│   ├── collab/              # Hocuspocus sync node: RBAC guard, L1 WAL batching, L2 Zstd compaction, Valkey pub/sub
│   └── web/                 # React + Vite collaborative workspace (port 4120) & formula Web Worker
├── packages/
│   └── shared-schema/       # Shared Y.Doc contract, Univer/Slide/PDF bridges, 10 Excel templates & auth validator
├── infra/
│   ├── docker-compose.yml   # PostgreSQL 16 + Valkey 8 + SeaweedFS (S3)
│   ├── migrations/          # Numbered SQL schema migrations
│   └── scripts/             # Migration & local infrastructure helper scripts
└── benchmarks/              # Multi-engine load, convergence & complex-data stress scripts
```

---

## Quick Start

### Prerequisites

- **Node.js 22+ (Node.js 24 recommended for native Zstandard support)**
- **Docker & Docker Compose** (or local PostgreSQL 16 + SeaweedFS S3; Valkey is optional for single-node setups)

### Run Locally

```bash
# 1. Clone and install dependencies
git clone https://github.com/Alvin0209/online-edit-office.git
cd online-edit-office
npm ci

# 2. Create local environment config (never commit real production secrets)
cp .env.example .env

# 3. Start permissive-licensed infrastructure (PostgreSQL 16 + Valkey 8 + SeaweedFS S3)
npm run infra:up

# 4. Run database migrations
npm run db:migrate

# 5. Build shared schema and start Web, API, and Collab services
npm run dev
```

Open **[http://localhost:4120](http://localhost:4120)** in your browser.

> Tip: Open multiple browser tabs and switch demo identities (`owner` / `editor` / `commenter` / `viewer`) in the sidebar to test real-time presence cursors, commenter permission isolation, offline editing, and epoch-safe snapshot rollback.

### Build, Test & Benchmark

```bash
# Type-check and compile all workspaces
npm run build

# Run shared-schema Vitest unit tests
npm test

# Run 4-engine 25-user complex stress benchmark (with services running)
node benchmarks/multi-user-complex-stress.mjs

# Stop Docker infrastructure
npm run infra:down
```

---

## License

Licensed under the [MIT License](./LICENSE).
