# Online Edit Office — Architecture & Quality Audit Ledger (`v0.4.0`)

> **Scope**: Full-stack CTO / Chief Architect audit & optimization executed across all workspaces (`packages/shared-schema`, `apps/collab`, `apps/api`, `apps/web`, `apps/mcp`, `infra`, `benchmarks`, `.github/workflows`) under the strict **100% Pure Permissive Open-Source License Policy** (MIT / Apache-2.0 / BSD / ISC / PostgreSQL License).

## 1. Benchmark & Competitor Comparison Findings

We compared Online Edit Office against **Microsoft 365**, **Google Workspace**, **WPS 365**, **ONLYOFFICE**, **Feishu Docs (Lark)**, and **Tencent Docs** with a focus on realistic solo-maintainer ROI:

| Capability Area | Industry Best Practice (M365 / Google / Feishu / ONLYOFFICE) | Pre-Audit Gap in Online Edit Office | Implemented Fix (`v0.4.0`) |
| :--- | :--- | :--- | :--- |
| **Save Durability Honesty** | Never display `"Saved"` until durable storage confirms client's mutation clock; surface explicit retry state on failure | Blind 2.5s client timer faked green `"已保存"`; failed `Ctrl+S` also turned green; WAL dropped failed batches | Non-destructive WAL batching + exponential backoff retry + per-client `persistedClocks` ack (`WAL_SAVED` / `WAL_SAVE_FAILED`); removed fake fallback timer |
| **Multi-User ACL & Security** | Wire-level RBAC enforcement across all CRDT frames, live session revocation across nodes, short-lived token refresh | `validateUpdateForRole` missed pending-struct/GC/DeleteSet bypasses; `BroadcastStateless`/`SyncReply` unchecked; static 15m JWT broke long sessions; `broadcast: true` leaked revoked/epoch-1 tabs | Full Yjs update traversal in `validateUpdateForRole`; wire-frame guard (`Sync`/`SyncReply`/`Stateless`); signed JWT epoch + `/collab-token` refresh; multi-node Valkey kickout; `DELETE /acl/:userId` |
| **Office Round-Trip Fidelity** | Transparent format-loss warnings + original file download; style edits must never corrupt formulas/values; high-fidelity `.docx`/`.xlsx`/`.pptx`/`.pdf` export | Excel style edit (`Bold`/`Color`) wiped formulas/values; `remove-row` singular bug; Word/PPT exports dropped images/tables/shapes/charts; PDF ignored intrinsic `/Rotate` & `/CropBox` | Fixed `getCellRaw` + `upsertStyles`, plural `remove-rows` + 25+ Univer mutations, full OOXML `docxExporter` & `pptxExporter`, PDF `/Rotate`+`/CropBox` math, OOXML compatibility warning banner + `GET /source-file` |
| **Commercial UX & Accessibility** | Unified accessible modal system (`Escape` capture, focus trap, clean z-index layering), zero shortcut leakage, full dark-mode parity | BubbleMenu (`z-index: 10500`) sat above modals (`100`); `Ctrl+Enter` in comments inserted Word page breaks; Demo Mode landing doc crashed on Comments; missing dark-mode input contrast | Unified `<ModalShell>` (`z-index: 11000`); scoped editor shortcuts; Excel `Ctrl+Z` routed to `Y.UndoManager`; high-fidelity `SnapshotPreviewModal`; fixed Demo Mode schema & reset race |
| **AI / MCP Extensibility** | Safe, auditable AI edits (diff preview + explicit confirmation + undoable CRDT write) with zero forced cloud data egress | No AI workflow, no MCP integration, no automated CI license/test gate | Offline Tier-0 Smart Transforms + Opt-in Tier-1 BYOK/Ollama proposal drawer (`AI_LOCAL_ONLY=true`); zero-dep pure-MIT stdio MCP Server (`apps/mcp`); CI + `scripts/check-licenses.mjs` |

## 2. Architecture Decisions (Solo-Maintainer Cost Optimized)

1. **Zero Heavy Infrastructure Additions**: Kept PostgreSQL 16 + SeaweedFS S3 (+ optional Valkey 8) with zero new daemons, zero LibreOffice/C++ sidecars, and zero proprietary SDKs.
2. **Removed Unused Heavy Dependencies**: Removed unused `exceljs` from `apps/api/package.json` and deleted 225 lines of dead code from `file-importer.ts` (direct `jszip` + `saxes` OOXML parser is faster and higher fidelity).
3. **Pure-MIT Zero-Dependency MCP Server (`apps/mcp`)**: Built directly on Node.js stdio + JSON-RPC 2.0 + native `fetch` + existing `@online-office/shared-schema` & `yjs` — avoiding third-party MCP runtime lock-in while remaining 100% spec-compliant.
4. **Honest Compatibility Disclosure**: Rather than pretending 100% of proprietary Excel VBA macros, PivotTables, or Word Track Changes execute in browser CRDTs, the importer inspects every uploaded OOXML zip, stores structured `ImportWarning[]` in Y.Doc `meta`, displays a dismissible warning banner, and preserves the exact original binary for one-click `"下载导入原件"`.

## 3. Automated Quality & License Gate

- **License Compliance (`npm run check:licenses`)**: Walks every installed package in `node_modules` and fails CI if any GPL / AGPL / LGPL / SSPL / proprietary license appears.
- **CI Workflow (`.github/workflows/ci.yml`)**: Runs on every push/PR to `main`: `npm ci` → `npm run check:licenses` → `npm run build` → `npm test` → Demo Mode static build (`VITE_DEMO_MODE=true`).
- **Regression Suites (`npm test`)**:
  - `packages/shared-schema/src/__tests__/{schema,auth-validator,models}.test.ts` (21 tests: Y.Doc contract, RBAC bypass guards, Univer/Slide/PDF bridge models & rotation/CropBox math).
  - `apps/api/src/__tests__/preview-and-compression.test.ts` (Fastify `inject()` tests: Brotli/Gzip compression, preview download-lock bypass fix, HMAC verification, SVG sandbox CSP, HTTP `206`/`416` Range, AI `503`/`403` egress guard).
  - `apps/api/src/__tests__/ooxml-roundtrip.test.ts` (Offline synthetic `.docx`/`.xlsx`/`.xlsm`/`.pptx` import & warning verification).
- **Live Verification**: `benchmarks/office-fidelity-probe.mjs` (SHA-256 pinned real Open-XML-SDK fixtures with numeric regression assertions) + `benchmarks/collab-load-test.mjs` (multi-user sync, RBAC denial, WAL persistence, epoch-safe rollback).

## 4. Safe Rollback Procedure

All changes are organized as clean, atomic, non-force-pushed commits on `main`:
- Code rollback: `git revert <commit-sha>` on any individual layer commit (schema/collab/API, 4-engine fidelity, UX/modals, or MCP/CI/docs).
- Database migration `004_indexes_and_fk_safety.sql` is purely additive (indexes + safe FK `ON DELETE SET NULL`), fully backward-compatible with `v0.3.3` binaries, and requires zero destructive rollback.
