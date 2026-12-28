# Changelog

All notable changes to **Online Edit Office** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased] - 2026-12-28

### AI integration hardening and full-suite selection editing

- Added bounded, fail-closed AI transport handling across OpenAI Chat/Responses,
  Azure, Anthropic, Gemini, and local-compatible endpoints. Redirects, malformed
  frames, EOF, timeouts, cancellation, and truncated tool plans no longer apply
  document changes.
- Added authoritative document ID/type/epoch checks for client Yjs snapshots,
  privacy-safe schema projections for all four document types, audit summaries
  without model output, strict CORS and authenticated user handling, and
  production dependency overrides with zero reported audit vulnerabilities.
- Added exact Word text selection replacement with native editor transactions
  and undo, PPT element selection rewriting, and PDF single-page selection
  annotations. Selection context is one-shot, bounded, untrusted, and excluded
  from conversation history.
- Fixed rich-text Word find/replace across marked runs while preserving
  surrounding formatting and atomic undo.
- Added regression coverage for AI context boundaries, provider transport
  failures, malformed requests, stale snapshots, truncation, rich-text editing,
  and selection storage isolation.

## [0.7.0] - 2026-12-24

### Hardened & Upgraded — Zero-Escalation MCP Authorization, 24-Tool External AI Capabilities & Master Prompt Pack
- **Zero-Escalation Authorization Red Lines (`apps/api/src/mcp-routes.ts`, `apps/api/src/index.ts`, `apps/api/src/ai-routes.ts`, `apps/mcp/src/index.ts`)**:
  - **Fail-Closed Auth**: Removed silent Alice/owner fallback on `/mcp` and `apps/mcp/dist/index.js` stdio bridge; unauthenticated requests now strictly return `401`.
  - **4-Layer Effective Permission Intersection**: Enforces `Per-Doc RBAC ∩ User Workspace Role Ceiling ∩ Token Scopes ∩ Recursive Org-Folder Subtree Sandbox` on every request, including real-time scope clamping when a user is demoted after token issuance, and `403` guards blocking `viewer`/`commenter` users from minting elevated tokens or self-promoting via `POST /api/docs`, `/api/docs/import`, `/api/docs/:id/duplicate`, or `/api/assets/upload`.
  - **Session Isolation & Revocation**: Bound `Mcp-Session-Id` to `(userId, tokenId)` on `POST /mcp` & authenticated `DELETE /mcp` (blocking cross-user session hijack with `403` + `denied` audit log) and immediately invalidating active sessions upon token revocation.
  - **Recursive Subtree Org-Folder Sandbox**: Fixed all `allowedOrgNodeIds` bypasses across document creation, move destinations, trash recovery, org-node edits/root deletion, ACL operations, `office_list_org_tree`, and MCP Resources (`office://org/tree`, `office://docs/recent`).
  - **In-App AI Commenter Guard & Prompt-Injection Defense**: Blocked `commenter` from staging `workspaceActions` or spoofing `docType` via `yjsStateV2Base64`, logged all 401/403 denials as `status: 'denied'` in `mcp_audit_logs`, and attached `UNTRUSTED_DOCUMENT_DATA` boundary markers to content-reading tools.
- **Supercharged External Model Capabilities (20 → 24 MCP Tools, 5 Resources, 6 Prompts)**:
  - Added `office_whoami` (session identity & permission envelope preflight), `office_check_doc_access` (per-doc RBAC & sandbox preflight), `office_list_comments`, and `office_add_comment` (`create`/`reply`/`resolve`/`reopen` with new `comment:write` scope).
  - Upgraded `word_edit_blocks`, `slide_edit_elements`, and `pdf_add_annotation` with atomic `operations[]` batching + `dryRun` (100% backward-compatible with legacy single-op args), added `normalizeSheetOperation` tolerance to `sheet_batch_ops`, and added standard MCP `2025-03-26` tool `annotations` (`readOnlyHint`, `destructiveHint`, `idempotentHint`, `openWorldHint`) on all 24 tools.
  - Added MCP Resources `office://me/permissions` and `office://skill/guide`, plus MCP Prompts `sheet_wps_dashboard_builder` and `office_cross_doc_briefing`.
- **External AI Prompt Pack & Upgraded MCP UI (`apps/api/src/ai-skills.ts`, `docs/skills/online-edit-office/SKILL.md`, `docs/EXTERNAL_AI_PROMPT_PACK.md`, `McpIntegrationModal.tsx`)**:
  - Added role-ceiling scope locks, interactive department/folder sandbox picker (`allowedOrgNodeIds`), 1-click External AI System Prompt copy, tool security badges, and distinct `越权拦截 (denied)` audit badges in `McpIntegrationModal`.
- **Verified**: `44/44` Vitest tests, `740/740` pure-permissive license check, 9/9 live PostgreSQL + MCP + compiled stdio bridge zero-escalation E2E checks, and live Chromium UI verification across Owner & Viewer roles (`0` console/network errors).

## [0.6.1] - 2026-12-24

### Upgraded — Native Excel Grid-Embedded Charts (1:1 Cell Anchor, Scroll/Zoom/Clip Lockstep & Y-Axis Polish)
- **Native Univer Grid Embedding (`UniverSheetPane.tsx`, `SheetChartEngine.tsx`, `ChartBuilderModal.tsx`)**:
  - Replaced viewport-floating chart overlay with **native Univer FloatDom cell-anchored embedding** (`fWorksheet.addFloatDomToRange` + `univerAPI.registerComponent('OnlineOfficeSheetChart')` + reactive `SheetChartHostBridge` store & `ResizeObserver`).
  - Charts now anchor directly inside Excel grid cells (`anchorRow`, `anchorCol`, `colSpan`, `rowSpan`), scroll in **exact 1:1 pixel lockstep** with worksheet cells, zoom natively with sheet zoom (`50%`–`200%`), clip cleanly underneath frozen rows & headers, and persist native canvas drag/resize directly back to `Y.Doc` and `.xlsx` export anchors.
- **Smart Non-Overlapping Cell Placement (`packages/shared-schema/src/office-tools.ts`)**:
  - Added `computeSmartChartAnchor()` (plus optional `anchorCell` in `add_chart` / `update_chart` / `ChartBuilderModal`) so new charts automatically dock in empty columns beside the data table (or neatly below wide tables) without covering data cells or frozen headers, and auto-migrates existing legacy charts into clean grid anchors.
- **Chart Visual Polish (`SheetChartEngine.tsx`)**:
  - Fixed mixed-column percentage Y-axis misclassification (`200000000.0%` → `200.00万`), smart-routed dual-axis combo `%` series to the right Y-axis, and staggered adjacent grouped-bar data labels to eliminate horizontal label collisions.
- **Verified**: `43/43` Vitest tests, `740/740` pure-permissive license check, and live Chromium E2E scroll-lockstep proof (`deltaTop = -360px` exact match on `wheel(0, 360)` with 0 console/network errors).

## [0.6.0] - 2026-12-24

### Added & Fixed — WPS-Grade Interactive Excel Chart Engine, Instant Live New-Sheet Sync & Zero-`#VALUE!` AI Guardrails
- **Fixed Live Univer New-Sheet Creation & Formula Recalculation (`UniverSheetPane.tsx`)**:
  - Replaced raw partial `sheet.mutation.insert-sheet` calls (which lacked `mergeWorksheetSnapshotWithDefault` defaults and failed silently until switching documents) with `activeWb.insertSheet(...)` + auto-activating newly AI-created tabs and triggering immediate `SetTriggerFormulaCalculationStartMutation` (`forceCalculation: true`).
  - Added live replay for **AutoFilter** (`SHEET_FILTER_PLUGIN`), **Conditional Formatting** (`SHEET_CONDITIONAL_FORMATTING_PLUGIN`), and **Cell Notes** (`SHEET_NOTE_PLUGIN`) plus active-tab tracking (`sheet.operation.set-worksheet-active`).
- **Zero-Dependency Pure-MIT Interactive Spreadsheet Chart Engine (`SheetChartEngine.tsx`, `ChartBuilderModal.tsx`, `univer-bridge.ts`)**:
  - Supports **9 WPS-grade chart types**: Column (`column`), Stacked Column (`stacked_column`), Horizontal Bar (`bar`), Line (`line`), Area (`area`), Pie (`pie`), Doughnut (`doughnut` with center KPI total), Dual-Axis Combo (`combo`), and Scatter (`scatter`) across 5 color palettes.
  - Real-time formula-backed data binding reading live Univer evaluated cells, draggable & resizable floating chart cards, interactive hover tooltips, 1-click chart-type quick switcher, toolbar show/hide overlay toggle, 2x Retina PNG download, **native embedded chart PNG export into `.xlsx`**, and full CRDT sync + `Ctrl+Z` undo.
- **WPS Pro Spreadsheet Toolbar & Live Formula Error Audit (`UniverSheetPane.tsx`, `CollaborativeWorkspace.tsx`, `SmartTransformDrawer.tsx`)**:
  - Added toolbar buttons for **插入图表** (`ChartBuilderModal`), **显隐图表**, **自适应宽/高** (`computeSheetAutoFit` CJK-aware widths & wrapped row heights), **冻结首行**, **自动筛选**, and live **公式体检** chip (`发现 N 处公式错误 · AI 一键修复`).
  - Added live evaluated formula injection bridge (`office:collect-sheet-live-eval`) so AI always sees Univer's real calculated values and exact `#VALUE!`/`#DIV/0!`/`#REF!` errors without mutating live CRDT state.
- **Upgraded AI Domain Skills, Formula Pitfall Guard & 7 New WPS Spreadsheet Operations (`office-tools.ts`, `ai-skills.ts`, `ai-routes.ts`, `mcp-routes.ts`, `docs/skills/online-edit-office/SKILL.md`)**:
  - Added `add_chart`, `update_chart`, `delete_chart`, `auto_fit`, `set_filter`, `add_conditional_format`, and `set_cell_note` (up to 80 atomic ops per batch, 8 ReAct turns) across both in-app AI Agent and MCP `sheet_batch_ops`.
  - Added automatic CJK sheet-name formula quoting (`sanitizeExcelFormulaSheetRefs`) and static `#VALUE!` string-in-arithmetic pitfall detection (`IFERROR(..., "-")` feeding arithmetic → auto self-corrected in-loop to `IFERROR(..., 0)` + custom number format).
- **Verified**: `43/43` Vitest tests, `740/740` pure-permissive license check, 4/4 real DeepSeek + MCP WPS Excel scenarios (23 atomic ops + 3 charts in 7.6s, `0` `#VALUE!` traps), and live Chromium E2E on `http://localhost:4120` (instant new-sheet tab appearance & activation, live charts with tooltips & doughnut quick-switch, 9-type `ChartBuilderModal`, `.xlsx` export with embedded charts, 0 console/network errors).

## [0.5.1] - 2026-12-24

### Fixed & Upgraded — Real-World DeepSeek Deep Audit, Live Univer Structural Sync & Full-Suite AI Agent
- **Fixed Univer Live Style & Structural CRDT Replay (`UniverSheetPane.tsx`, `SlideDeckPane.tsx`, `PdfAnnotatorPane.tsx`)**:
  - Fixed `syncStylesIntoUniver()` calling `stylesInst.setValue({ [sid]: def })` (which ignored `sid` and generated random IDs so AI/remote cell styles never rendered!) → switched to `stylesInst.addCustomStyle(sid, def)`.
  - Added full live replay in `applyRemoteDeltaToUniver()` for **sheet tab renames** (`set-worksheet-name`), **sheet deletions** (`remove-sheet`), **freeze panes** (`set-frozen`), **cell merges/unmerges** (`add/remove-worksheet-merge`), **column widths** (`set-worksheet-col-width`), and **row heights** (`set-worksheet-row-height`).
  - Added `'local-smart-transform'` to `SlideDeckPane` and `PdfAnnotatorPane` `Y.UndoManager` tracked origins so AI edits across all 4 engines support single-step `Ctrl+Z` undo.
- **Built-In Master Domain Skill & Installable External Agent Skill (`apps/api/src/ai-skills.ts`, `docs/skills/online-edit-office/SKILL.md`, `mcp-routes.ts`)**:
  - Created domain Skill prompt explicitly disambiguating **document title (`rename_document`)** vs **Excel worksheet tab name (`rename_sheet`)**, enforcing dynamic formulas over hardcoded math, providing exact JSON parameter cheatsheets for all 4 engines, and exposed it via MCP `prompts/get` (`online_office_master_skill`).
- **Tolerant Operation Normalizer & No-Op Guards (`packages/shared-schema/src/office-tools.ts`)**:
  - Added `normalizeSheetOperation()` safely accepting common LLM aliases (`set_freeze.cell: "A4"`, `create_sheet.sheetName`, `write_range.range`) while preventing `NaN` freeze corruption and rejecting no-op `rename_sheet` (`newName === currentName`) with an actionable hint pointing to `rename_document`.
  - Added structured multi-op batch executors (`applyWordOperations` with `find_replace`/`insert_table`/`generate_toc`, `applySlideOperations`, `applyPdfOperations`) and `WorkspaceToolAction` (`rename_document`, `move_document`, `create_document`, `create_snapshot`).
- **Unified Full-Suite Multi-Turn AI Agent (`POST /api/ai/agent`, `SmartTransformDrawer.tsx`, `CollaborativeWorkspace.tsx`)**:
  - Upgraded the AI drawer from Excel-only to all 4 suites (**Excel, Word, PPT, PDF**) + **workspace actions** + **cross-document search/read** + **multi-turn chat memory** + optional **Auto-Apply** toggle, and removed false `capturedStateHash` hard-blocks during same-epoch background formula worker recalculations.
- **Verified**: `42/42` Vitest tests, `740/740` pure-permissive license check, 8/8 real DeepSeek multi-suite scenarios (`selfFixCount: 0`), and live Chromium E2E verification on `http://localhost:4120`.

## [0.5.0] - 2026-12-24

### Added — Multi-Model AI Spreadsheet Copilot & Enterprise Streamable HTTP / Stdio MCP Server
- **Live Y.Doc Collaborative Read/Write Primitives (`apps/collab/src/index.ts`, `apps/api/src/db.ts`)**:
  - Added internal endpoints `GET /internal/docs/:docId/live-state` (reads active in-memory `Y.Doc` or replays snapshot + all uncompacted L1 WAL updates) and `POST /internal/docs/:docId/apply-update` using Hocuspocus `openDirectConnection()` with `validateUpdateForRole()` RBAC enforcement, live WebSocket/Valkey broadcast, and immediate L1 WAL flush.
- **Shared A1 Spreadsheet & Multi-Suite Semantic Tool Engine (`packages/shared-schema/src/office-tools.ts`)**:
  - Added deterministic A1 coordinate utilities (`parseA1Cell`, `parseA1Range`, `shiftFormulaReferences` respecting `$` locks and quoted strings), workbook introspection (`getSheetOverview`, `readSheetRange`, `querySheetCells` with formula error detection), and 19 atomic `SheetToolOperation` primitives (`write_range`, `fill_formula`, `clear_range`, `format_range`, `insert/delete_rows/cols`, `merge/unmerge_cells`, `set_column_width/row_height`, `set_freeze`, `create/rename/delete_sheet`, `sort_range`, `deduplicate_rows`, `create_summary_sheet` with live `SUMIF`/`COUNTIF`/`AVERAGEIF` formulas) plus isolated clone `dryRun` diff preview and structured Word/PPT/PDF CRDT mutation helpers.
- **Multi-Model BYOK AI Spreadsheet Copilot (`apps/api/src/ai-routes.ts`, `apps/web/src/components/SmartTransformDrawer.tsx`, `UniverSheetPane.tsx`)**:
  - Added zero-dependency multi-protocol LLM client supporting **OpenAI-compatible** (DeepSeek, Qwen DashScope, Google Gemini, OpenAI, Zhipu GLM, Moonshot Kimi, local Ollama/vLLM), **Anthropic Claude**, and **Gemini native** APIs with `POST /api/ai/test-connection` and `POST /api/ai/sheet-agent` (multi-turn ReAct Tool Calling, SSE live reasoning trace, dry-run validation self-correction, `schema_only` privacy redaction mode, and `AI_LOCAL_ONLY=true` air-gap guard).
  - Upgraded `UniverSheetPane` to report live active sheet & A1 selection range to `SmartTransformDrawer` for context-aware natural-language spreadsheet editing with Diff preview, optional auto-backup snapshot, and single-step `Ctrl+Z` undo.
- **Enterprise Streamable HTTP & Stdio MCP Server (`apps/api/src/mcp-routes.ts`, `apps/mcp/src/index.ts`, `infra/migrations/005_api_tokens_and_mcp_audit.sql`, `McpIntegrationModal.tsx`)**:
  - Added migration `005` (`api_tokens` SHA-256 scoped Bearer tokens with optional org-folder allowlist & expiry + `mcp_audit_logs`).
  - Exposed standard **MCP `2025-03-26` Streamable HTTP** (`POST/GET/DELETE /mcp`) with **20 live collaborative tools** (workspace/org/ACL governance, live Excel A1 read/write/transform/batch ops, Word/PPT/PDF collaborative edits, Epoch-safe snapshots, and `preview_create_link` watermarked ticket issuance), 3 MCP Resources, 3 MCP Prompts, and automatic pre-edit backup snapshots on high-risk writes.
  - Upgraded `apps/mcp` (`stdio`) into a zero-dependency pure-MIT bridge to `/mcp` supporting `OFFICE_API_TOKEN`, and added the **MCP & Open API Token Modal** in the web workspace for token management, one-click Streamable HTTP / Stdio config copy, tool directory, and live audit logs.
- **Regression & E2E Tests**: Added `packages/shared-schema/src/__tests__/office-tools.test.ts` and `apps/api/src/__tests__/ai-and-mcp.test.ts` (40/40 Vitest tests passing, 740/740 pure-permissive packages verified with 0 new dependencies).

## [0.4.1] - 2026-12-23

### Fixed — Four-Engine OOXML Rendering & Round-Trip Fidelity Audit
- **Excel Export Crash & Formula Fidelity (`UniverSheetPane.tsx`, `xlsx-importer.ts`)**:
  - Fixed P0 runtime crash (`Cannot read properties of undefined (reading 'forEach')`) when exporting workbooks containing DataBar conditional formatting rules by emitting valid `cfvo` bounds & color metadata for ExcelJS `DataBarRuleXform`.
  - Fixed structured table export (`ws.addTable` with `totalsRow: true`) overwriting and blanking out `SUBTOTAL(109, ...)` totals row formulas, and preserved raw numeric cached formula results instead of formatted display strings (`20/20` formulas on stress matrix + `24/24` on Vertex42 BOM `Example` sheet verified 100% exact).
  - Fixed OOXML `<dxf><fill><patternFill><bgColor/></patternFill></fill></dxf>` parsing when Excel omits `patternType` on custom table styles and conditional formatting rules.
- **PowerPoint Chart, Ellipse & Background Fidelity (`pptx-importer.ts`, `SlideSurface.tsx`)**:
  - Added `<c:multiLvlStrCache>` parsing in `parseChartXml()` so PowerPoint/PptxGenJS multi-level category axes retain real labels (`Word / Excel / PPT / PDF`) instead of degrading to `1, 2, 3, 4` (`100%` text recall across all 5 PPTX audit decks).
  - Rendered vertical column/line/area SVG chart legends and implemented Microsoft Office's auto-minimum value axis scaling rule when tightly clustered positive series omit `<c:min>`.
  - Removed hardcoded `borderRadius: 9999` on `ellipse` shapes and prioritized `shapeKind === 'ellipse' ? '50%'` in `SlideSurface`, restoring true mathematical ellipses instead of stadium/pill shapes.
  - Changed slide & shape background image sizing from CSS `cover` to `100% 100%` matching ECMA-376 `<a:stretch><a:fillRect/>` (lifting full-bleed background slide AA visual match from `76.02%` to `96.19%` and SSIM from `0.7867` to `0.9206`).
- **Word Mark Bleeding, Nested Tables, OMML, Lists & Print Safety (`docx-importer.ts`, `wordExtensions.ts`, `styles.css`)**:
  - Fixed Yjs `Y.XmlText` inline mark bleeding (`strike`, `highlight`, `italic`, `color`, `link` leaking across subsequent plain runs) by explicitly inserting `null` format-stop attributes for cleared mark keys.
  - Added recursive nested table parsing (`w:tbl` inside `w:tc`) with per-side CSS cell borders (`double`, `dashed`, `dotted`, `solid`), inline OMML math (`<m:oMath>`) extraction, DrawingML textbox (`<w:txbxContent>`) extraction (preferring `<mc:Choice>` over `<mc:Fallback>`), multi-level `w:ilvl` list trees with `listStyleType` (`lower-alpha`, `upper-alpha`, `roman`, `bullet`), style-inherited `pageBreakBefore`, paragraph shading/bottom borders, and document header/footer/footnote rendering.
  - Added `@media print` override forcing `content-visibility: visible !important` on `.ProseMirror > *` so off-screen blocks are never omitted when printing or saving to PDF.
- **Regression Coverage (`apps/api/src/__tests__/ooxml-roundtrip.test.ts`)**: Added 3 targeted OOXML regression suites covering Word mark non-bleeding/nested tables/OMML/multi-level lists, PPTX `multiLvlStrCache`/ellipses, and XLSX `<dxf>` custom table fills (`32/32` Vitest tests + `7/7` SHA-256 fixtures passing).

### Added — Discoverability, GEO/SEO & Community Standards
- Added [`llms.txt`](./llms.txt) (mirrored to `apps/web/public/llms.txt`), `robots.txt`, `sitemap.xml`, OpenGraph preview image (`og-preview.png`), and bilingual SEO + `JSON-LD (SoftwareApplication)` structured metadata in `apps/web/index.html`.
- Expanded `README.md` and `README.en.md` with an objective 4-way comparison matrix (`ONLYOFFICE` / `Collabora` / `kkFileView`) and high-intent FAQs.
- Added `CONTRIBUTING.md`, `SECURITY.md`, and structured GitHub Issue templates (`.github/ISSUE_TEMPLATE/`).

## [0.4.0] - 2026-12-22

### Security & Collaboration Durability (Pillars A & B)
- **Honest Per-Client WAL Save Durability (`apps/collab/src/wal-manager.ts`, `apps/web/src/components/CollaborativeWorkspace.tsx`)**: Replaced destructive WAL drain with non-destructive batching, exponential backoff retry, and `extractPersistedClocksFromV2` per-client clock acknowledgments (`WAL_SAVED` / `WAL_SAVE_FAILED`). Removed the blind 2.5s client fallback timer so the workspace NEVER falsely displays green `"已保存"` before PostgreSQL durably commits the client's clock. Added graceful `SIGINT`/`SIGTERM` shutdown (`stopOnSignals: false`) draining active WAL batches.
- **Closed CRDT RBAC & Wire-Protocol Bypasses (`packages/shared-schema/src/auth-validator.ts`, `apps/collab/src/index.ts`)**: Rewrote `validateUpdateForRole` to decode full Yjs V1/V2 updates via `Y.decodeUpdate`/`Y.decodeUpdateV2`, recursively traversing `parentSub` & pending-struct/DeleteSet/GC bypasses and strictly scoping PDF `commenter` writes to `pdfLayers.annotations`. Added `inspectWireMessage` to block `BroadcastStateless` spoofing, validate both `Sync` and `SyncReply`, enforce signed JWT `docEpoch`, guard Valkey `REDIS_ORIGIN` loops, isolate per-tab `HocuspocusProvider` (`broadcast: false`, `preserveConnection: false`), and add dynamic short-lived JWT refresh (`POST /api/docs/:docId/collab-token`) for long sessions (>15 min).
- **Multi-Node Revocation, Org-Tree RBAC & Storage Hardening (`apps/api/src/index.ts`, `apps/api/src/preview-routes.ts`, `infra/migrations/004_indexes_and_fk_safety.sql`)**: Added `DELETE /api/docs/:docId/acl/:targetUserId` with real-time Valkey `ROLE_UPDATED` / `CLOSE_ROOM` kickout, enforced org-node write RBAC, hardened `GET /api/assets/:assetId` and preview endpoints with UUID checks, SVG/HTML `Content-Security-Policy: sandbox`, HTTP `416` Range validation, closed the Office preview download-lock bypass (blocking both `?download=1` and omitted `download=1` when `allowDownload: false`), added atomic `ON CONFLICT` asset deduplication, out-of-transaction file replacement, and PostgreSQL index + FK safety migration `004`.

### Four-Engine Office Round-Trip Fidelity (Pillar C)
- **Excel (`UniverSheetPane.tsx`, `univer-bridge.ts`, `apps/api/src/index.ts`)**: Fixed style mutation (`Bold` / `Color`) wiping cell values/formulas by reading `rawWs.getCellRaw(row, col)` + persisting shared styles via `model.upsertStyles`; fixed plural `sheet.mutation.remove-rows` + 25+ Univer `1.6.3` structure mutations (merges, widths, heights, freezes, sheet CRUD/reorder); routed `Ctrl+Z` / `Ctrl+Y` cleanly to per-user `Y.UndoManager`; added `POST /api/docs/:docId/replace-sheet`; upgraded `.xlsx` export with cached formula values, boolean `t===3`, embedded drawings, and error reporting; added Web Worker crash recovery banner.
- **Word (`wordExtensions.ts`, `exporters/docxExporter.ts`, `DocTipTapPane.tsx`)**: Replaced legacy flat `.docx` export with a full OOXML exporter supporting embedded images (`word/media/*` + DrawingML + WebP/SVG rasterization), hyperlinks, merged tables (`colspan`/`rowspan` `gridSpan`/`vMerge`), nested bullet/ordered/task numbering (`word/numbering.xml`), and styles (`word/styles.xml`). Scoped editor shortcuts strictly to focused editor state when no modal is open.
- **PPT (`exporters/pptxExporter.ts`, `SlideDeckPane.tsx`)**: Upgraded `.pptx` export to preserve images (including canvas-applied `imageCrop`), charts (`addChart`), gradients/background images, rich styled paragraphs & hyperlinks, all 16+ `SlideShapeKind` geometries, styled tables, custom slide aspect ratios, and speaker notes. Added local `resizePreview` (single atomic Yjs commit on `pointerup`), `flushAllPendingText()` on slide switch/unload, and multi-line speaker notes.
- **PDF (`PdfAnnotatorPane.tsx`, `pdf-bridge.ts`)**: Preserved intrinsic PDF `/Rotate` & `/CropBox` geometry across both interactive annotation rendering and baked `pdf-lib` export; added password-protected & corrupt PDF recovery cards.
- **Honest OOXML Compatibility Warnings & Source Download (`file-importer.ts`, `CollaborativeWorkspace.tsx`, `StandalonePreviewPage.tsx`)**: Removed unused `exceljs` dependency from `apps/api`, detected advanced non-editable OOXML constructs (track changes, VBA macros, pivots, charts, SmartArt, embedded AV/OLE), persisted warnings into Y.Doc `meta`, and added `GET /api/docs/:docId/source-file` (`下载导入原件`).

### Commercial UX, Smart Transform, Pure-MIT MCP & DevOps (Pillars D & E)
- **Accessible Modal Architecture & High-Fidelity Snapshot Preview (`ModalShell.tsx`, `SnapshotPreviewModal.tsx`, `styles.css`)**: Unified all dialogs onto `<ModalShell>` (`role="dialog" aria-modal="true"`, capture-phase `Escape`, Tab focus trap/restore, `z-index: 11000` above Word BubbleMenu). Upgraded `SnapshotPreviewModal` to reuse `createWordBaseExtensions` & `<SlideSurface>` and safely cap Excel previews. Fixed Demo Mode seeded-comment crash (`body`/`authorName`/`avatarColor`), demo reset race, Trash user-switch leak, and dark-mode input/table contrast.
- **Tier-0 Offline Smart Transform & Tier-1 Opt-In Private AI (`SmartTransformDrawer.tsx`, `apps/api/src/ai-routes.ts`)**: Added deterministic zero-LLM transforms (Word TOC & blank-line cleanup, Excel whitespace trim & SUM summary row, PPT element align) plus opt-in BYOK/Ollama proposal endpoint (`AI_ENABLED=false` default, `AI_LOCAL_ONLY=true` egress guard) strictly enforcing `Preview Diff → Stale/Role Check → Confirm → Undoable CRDT Write`.
- **Zero-Dependency Pure-MIT MCP Server (`apps/mcp/`)**: Added stdio JSON-RPC 2.0 MCP server (`office_list_org_tree`, `office_search_docs`, `office_read_doc`, `office_list_snapshots`, `office_list_excel_templates`, plus opt-in `MCP_READ_ONLY=0` write tools `office_create_doc` and `office_create_snapshot`).
- **CI Quality Gate, License Audit & API Tests (`.github/workflows/ci.yml`, `scripts/check-licenses.mjs`, `apps/api/src/__tests__/`)**: Added automated pure-permissive license scanner (`npm run check:licenses`, 740+ packages verified), GitHub Actions CI workflow, assertion-backed `office-fidelity-probe.mjs`, zero-DB Fastify & synthetic OOXML Vitest suites, and `docs/PROJECT_AUDIT.md`.

## [0.3.3] - 2026-12-22

### Added
- **Zero-Dependency Native HTTP Compression (`apps/api/src/http-compression.ts`)**: Added native Node `zlib` Brotli (`br`, quality 4) & Gzip (`level 6`) Fastify `onSend` compression hook across both the main API (`apps/api/src/index.ts`) and standalone preview microservice (`apps/api/src/preview-standalone.ts`) for JSON/text responses ≥ 2 KB (preserving `Vary: Origin, Accept-Encoding` and skipping SSE `/api/events`). Reduces `/api/docs` wire transfer by **89.7%** (45.9 KB → 4.7 KB Brotli / 5.2 KB Gzip) and adds `Cache-Control: public, max-age=300` on `/api/templates/excel`.
- **Global React `ErrorBoundary` & Backend Recovery UX (`ErrorBoundary.tsx`, `main.tsx`, `App.tsx`)**: Prevents blank-screen crashes on unexpected runtime errors or temporary API/PostgreSQL downtime, surfacing a calm recovery view with exact diagnostics and one-click retry (`重新连接服务`).
- **Automated Office Fidelity Regression Probe (`benchmarks/office-fidelity-probe.mjs`, `benchmarks/office-fixtures.json`)**: Added `npm run test:office:fidelity` validating 7 SHA-256-verified MIT Open-XML-SDK `.docx` and `.xlsx` fixtures (up to 37,523-cell workbooks, nested bullets, page breaks, inline images, tables, conditional formatting, and pivot workbooks).
- **Rich Native Excel Export Parity & Collaborative Column Deletion (`univer-bridge.ts`, `xlsx-importer.ts`, `UniverSheetPane.tsx`)**: Added `UniverYjsModel.deleteColumns()` (removing deleted column cells & invalidated merge regions with unit test coverage), preserved Excel structured table metadata (`SHEET_TABLE_PLUGIN`) and page-layout metadata (`pageMargins`, `pageSetup`, `printOptions`, `headerFooter`), and upgraded client-side `.xlsx` export to retain cell styles, borders, rich text, hyperlinks, notes, auto-filters, structured tables, conditional formatting, frozen panes, hidden sheets, and print settings.

### Changed
- **Vite Production Bundle & Dev Cold-Start Optimization (`apps/web/vite.config.ts`)**:
  - Added surgical `pruneUniverHyphenationPlugin` (for both main and Web Worker builds) to stub 75 unused non-EN/ZH TeX hyphenation dictionaries inside `@univerjs/engine-render` while keeping `en-us`, `en-gb`, and `zh-latn-pinyin`. Cuts Vite production build time by **56.6%** (`52.08s` → `22.62s`), removes **73 dead asset files** (`111` → `38`), and trims build output by **4.24 MB (-21.7%)** (`19.52 MB` → `15.28 MB`).
  - Expanded `optimizeDeps.include` to pre-bundle all 5 newly added Univer presets (`drawing`, `hyper-link`, `conditional-formatting`, `filter`, `note` + `zh-CN` locales) for faster dev cold starts.
- **Commercial-Grade Single-Row Workspace Topbar & Streamlined Sidebar (`CollaborativeWorkspace.tsx`, `App.tsx`, `styles.css`, `index.html`)**:
  - Redesigned the 3-row (`~125px`) workspace header into a crisp **single-row `52px` topbar** with clear action hierarchy (`分享` primary CTA, `评论`, `历史`, and an accessible `···` overflow menu for snapshots, ACL, duplicate, shortcuts, offline drill, and delete), plus compact single-row toolbars on Excel/PPT/PDF and matched boot skeleton dimensions (zero CLS).
  - Compacted the sidebar (`276px` default) with a single-row collaborator switcher, 5-column quick-create + template strip, single-row filter pills, harmonized slim dark scrollbars, hover-reveal document actions (doubling idle title readability), and natural Chinese relative timestamps (`formatRelativeTime`) & byte units (`B`/`KB`/`MB`/`GB` in `i18n.ts`).
- **Accessibility, Dark Mode Paper Fidelity & Responsive Breakpoints (`styles.css`, `StandalonePreviewPage.tsx`)**:
  - Added universal `:focus-visible` keyboard focus rings, `@media (prefers-reduced-motion: reduce)`, and responsive breakpoints (`1120px` / `768px`).
  - Upgraded Dark Mode Word editor to use an eye-care paper surface (`#f3f5f8`) over the dark workspace stage so imported `.docx` dark-navy headings and styled tables keep 100% WCAG AAA readability and 1:1 WYSIWYG print fidelity.
  - Refined `/preview` Playground visual hierarchy with format chips, clean non-wrapping buttons (`.btn { text-decoration: none; white-space: nowrap; }`), and cleaner toggle labels.
- **Collab WAL Flush SQL Consolidation & React Memoization (`apps/collab/src/storage.ts`, `OrgTreePanel.tsx`, `CommentsPanel.tsx`)**: Merged two sequential `UPDATE documents` queries in `appendWalBatch()` into one atomic statement and memoized `OrgTreePanel` and `CommentsPanel`.

### Fixed
- **React 19 Sync-Unmount Race on Excel Switch (`UniverSheetPane.tsx`)**: Deferred `univer.dispose()` out of React's active commit phase, eliminating `"Attempted to synchronously unmount a root while React was already rendering"` console errors when switching directly from Excel to PPT/Word/PDF.
- **Word & PDF Horizontal Viewport Clipping (`DocTipTapPane.tsx`, `PdfAnnotatorPane.tsx`, `styles.css`)**: Added `zoom-fit-bound` width clamping on A4 paper at `<= 100%` zoom and auto-fit initial PDF scaling based on stage width, eliminating horizontal clipping at `1440×900` and `1200×760`.
- **Word Image Aspect-Ratio Preservation & Inline Media Fallback (`DocTipTapPane.tsx`, `docx-importer.ts`)**: Used `aspect-ratio` instead of fixed `height` on clamped `DocImageNode` elements to prevent vertical stretching, preserved `lastRenderedPageBreak` pagination markers, and retained embedded `.docx` images inline as Data URIs when no asset store is attached.
- **Excel Export `pageSetup.margins` Overwrite & Type Coercion (`UniverSheetPane.tsx`)**: Merged `pageSetup`, `printOptions`, and `pageMargins` cleanly with numeric/boolean XML attribute coercion instead of overwriting `margins`.
- **API `listUsers` HTTP Status Guard & Native Blocking Dialogs (`api.ts`, `App.tsx`, `DocTipTapPane.tsx`, `SlideDeckPane.tsx`)**: Checked `res.ok` in `listUsers()` to prevent uncaught `TypeError` crashes when the backend is unreachable, and replaced all `window.alert()` / `window.prompt()` calls with non-blocking toasts and inline org-node renaming.

## [0.3.2] - 2026-12-16

### Added
- **Desktop-Class Direct OOXML Excel Importer (`apps/api/src/xlsx-importer.ts`)**: Replaced the ExcelJS-based `.xlsx` loader with a pure-permissive `jszip` + `saxes` direct OOXML SpreadsheetML parser supporting `.xlsx` and `.xlsm`:
  - Full **Theme + exact ECMA-376 HLS `tint` + custom `<indexedColors>` + `rgb`** color engine (preserving intentional `#000000` solid fills and mapping all 13 Univer `BorderStyleTypes` plus diagonal borders).
  - **All 60 built-in Excel Table Styles** (`TableStyleLight1–21`, `TableStyleMedium1–28`, `TableStyleDark1–11`), custom `<tableStyles>`, and `<dxfs>` differential formatting (including the OOXML `dxf` solid-fill `bgColor` quirk and explicit cell-fill overrides).
  - **Exact MDW-calibrated column widths & row heights** (`ia: 0`), hidden rows/columns (`hd: 1`), `showGridLines`, `showRowColHeaders`, `tabColor`, `hidden`/`veryHidden` sheets, `zoomScale`, `rightToLeft`, active `tabSelected`, `date1904`, frozen `pane`, and worksheet background images.
  - **Embedded images & floating shapes**: Parses `twoCellAnchor` / `oneCellAnchor` / `absoluteAnchor` in exact EMU coordinates (deduplicating media via S3 or preview LRU memory, supporting `svgBlip` fallback, skipping `hidden="1"` objects, and rendering `xdr:sp` / `xdr:cxnSp` shapes & connectors as Canvas-safe vector SVGs).
  - **Formula & rich-text fidelity**: Shared formula relative A1 expansion, full Excel **Structured Reference** translation (`Table1[[#This Row],[Qty]]`, `Table1[@Col]`, `[#Totals]`, `[#Headers]`, cross-sheet tables), `_xlfn.`/`_xlws.` prefix stripping, sanitized Excel locale number formats (`[$-409]`, `[$¥-804]`), and multi-run rich text inheriting base cell font styles (ignoring `<rPh>` phonetic noise).
  - **Hyperlinks, Notes, AutoFilter & Conditional Formatting**: External and internal sheet hyperlinks, `xl/comments*.xml` cell notes, worksheet/table `autoFilter`, and `conditionalFormatting` (`cellIs`, text rules, blanks, duplicate/unique, `top10`, `aboveAverage`, formula, `colorScale`, `dataBar`).
- **5 Official Apache-2.0 Univer `1.6.3` Presets (`UniverSheetPane.tsx` & `univer.worker.ts`)**: Integrated `@univerjs/preset-sheets-drawing`, `@univerjs/preset-sheets-hyper-link`, `@univerjs/preset-sheets-conditional-formatting`, `@univerjs/preset-sheets-filter` (plus `worker`), and `@univerjs/preset-sheets-note`, with `CalculationMode.WHEN_EMPTY` (instant Excel cached values on open, live recalculation on edit/empty cells), read-only drawing transform lock, and a clean full-bleed read-only viewer toolbar.
- **Preview Watermark Anti-Tamper & Opaque Ticket Mode**:
  - Added `POST /api/preview/ticket` (short-lived opaque ticket, 30–86400s TTL, protected by `x-preview-secret` / `Authorization: Bearer` when `PREVIEW_SIGN_SECRET` is configured) and `/preview?ticket=<id>` so real file URLs, upstream auth headers, watermarks, and download/print flags never appear in browser URLs.
  - Added `PREVIEW_DEFAULT_WATERMARK` and `PREVIEW_LOCK_WATERMARK` (`.env`), plus signed download-policy stream tokens (`?st=dl.exp.sig`) enforced on `GET /api/preview/file/:cacheId?download=1` (returns `HTTP 403` when `dl=0`, empty/invalid, or missing under `PREVIEW_SIGN_SECRET`).
  - Upgraded `StandalonePreviewPage` watermark to a dual-tone legible SVG overlay with inline `!important` styles, `MutationObserver` + periodic `getComputedStyle` / bounding-rect self-healing, `beforeprint`/`afterprint` multi-page positioning, `print=0` guard (`Ctrl/Cmd+P` block + `@media print` mask), `download=0` hiding of all engine export buttons (including `Ctrl+Shift+E`), and image right-click protection.
- **Apifox OpenAPI 3.0.3 Spec (`docs/apifox-preview-openapi.json`)**: Added ready-to-import OpenAPI documentation separating the single frontend entry (`GET /preview`), secure ticket issuance (`POST /api/preview/ticket`), and internal preview APIs.

### Fixed
- **PPTX OOXML Inheritance, Tables & Image Crops (`apps/api/src/pptx-importer.ts`, `SlideSurface.tsx`)**:
  - Fixed full ECMA-376 §19.3.1.36 9-level placeholder inheritance (`presDefault` < `master txStyles` < `master` < `layout`, defaulting omitted `ph.type` to `obj` / `title`, and preventing sibling layout placeholders with different `idx` values from leaking `anchor="b"` onto siblings). Drops fallback default text elements on the 36-slide `pptx-medium.pptx` benchmark from `74/144` to `0/144`.
  - Added script-separated theme fonts (`major/minor` Latin + EA), `bodyPr` insets/`normAutofit` inheritance, `lnSpc`/`spcBef`/`spcAft` (`spcPct` & `spcPts`), `endParaRPr.sz` empty-line height, `buClr`/`buAutoNum`, `clrMapOvr`, `pattFill`, and `grpSp` `groupFill` propagation.
  - Added `ppt/tableStyles.xml` parsing including `<a:fillRef>`, `<a:lnRef>`, and ECMA-376 region-precedence outer borders (using physical last row/column rather than `lastRow`/`lastCol` accent flags).
  - Fixed **negative OOXML `<a:srcRect>` out-crop/padded image frames** (ECMA-376 §20.1.8.55) and `<p:pic>` `spPr` background fills so padded ribbon screenshots keep exact aspect ratios instead of stretching.
  - Upgraded `SlideChartRenderer` pie/doughnut charts with `legendPos` (`b`/`t` wrapping centered rows, `l`, `r`/`tr`), `firstSliceAng`, `titleColor`, and `titleFontSize`.
- **HMAC Signature Parameter Binding (`preview-routes.ts`)**: Expanded `PREVIEW_SIGN_SECRET` canonical payload to `${url}|${exp}|${watermark}|${download}|${name}` so tampering with `watermark`, `download`, or `name` is rejected with `HTTP 403`.
- **Preview Playground UI**: Removed leftover literal backticks from checkbox labels and fixed ticket-mode reset & signed-URL refresh behavior.

## [0.3.1] - 2026-12-15

### Fixed
- **Word Document Outline & PDF Bookmark Vertical Squishing**: Added `flex-shrink: 0`, `min-height: 28px`, and active highlight styling to `.doc-outline-item` (and `min-height: 0` to `.doc-outline-sidebar` / `.doc-outline-list`), resolving CSS Flexbox §4.5 vertical collapse on 200K-character Word documents with 220+ headings and long PDF bookmark trees.
- **Global Flex-Column List & Toolbar Hardening**: Added `min-height: 0` across 14 scrollable flex-column containers and `flex-shrink: 0` across 25 flex-column list items, toolbars, headers, and modal cards (100-slide PPT thumbnails, 100-page PDF thumbnails, 100+ document sidebar cards, org tree rows, batch upload queue, comments/history drawer, and `Ctrl+K` palette).
- **Word Zoom + `content-visibility: auto` Blank Paragraph Conflict**: Replaced CSS `transform: scale()` / `zoom` on `.editor-paper` with layout-native paper width/padding and `--doc-zoom` typography scaling, eliminating Chromium's off-screen paint skip on zoomed 200K-character documents and improving multi-pass outline jump accuracy.
- **Safe-Center Canvas Zoom Clipping**: Switched PPT `.slide-stage-area`, PDF `.pdf-scroll-stage` / `.pdf-continuous-stage`, and image `.preview-image-stage` from `center` to `safe center` so zooming above 100% never clips top or left edges beyond scrollbar reach.
- **Word A4 Content Overflow Protection**: Added `overflow-wrap: break-word`, responsive image max-width, scrollable `pre` code blocks, and `.tableWrapper` horizontal scrolling so wide tables, large images, and long URLs never break out of A4 paper bounds.
- **Cold-Load Yjs Sync Stall & `?doc=` Deep-Link Race**: Decoupled `HocuspocusProvider` / `Y.Doc` teardown from changing parent callback refs in `CollaborativeWorkspace.tsx`, added immediate `isSynced` check, and added stale-request cancellation (`openSeqRef`) plus explicit deep-link preservation in `App.tsx` (200K-char Word cold load now syncs reliably in ~1.5s).
- **Stateless URL Preview Error Handling**: Fixed unhandled Promise rejection in `apps/api/src/preview-routes.ts` `inFlight` deduplication cleanup when remote URLs fail or time out.
- **Complete Dark Mode Polish**: Added `color-scheme: dark` for native dark scrollbars, plus dark contrast fixes for Word/PDF outlines, Word table headers (`th`), blockquotes, PPT speaker notes bar, `Ctrl+K` active icon & `kbd` chips, modals, and drawers.

## [0.3.0] - 2026-12-15

### Added
- **Standalone URL File Preview Module (`iframe` Integration)**:
  - Stateless backend preview module (`apps/api/src/preview-routes.ts`) and zero-database standalone microservice entrypoint (`apps/api/src/preview-standalone.ts`, `npm run dev:preview` / `npm run start:preview` on `PREVIEW_PORT=4050`).
  - REST endpoints `GET/POST /api/preview/resolve`, `GET /api/preview/file/:cacheId` (with full **HTTP `206 Partial Content` Range** streaming for PDF.js and `Content-Security-Policy: frame-ancestors *`), `GET /api/preview/asset/:cacheId/:assetId`, and `GET /api/preview/health`.
  - 5-stage smart format detection cascade (`name` hint → `Content-Disposition` → URL path → binary magic bytes & JSZip OOXML structure inspection → `Content-Type`) supporting extensionless intranet download URLs.
  - In-memory LRU cache (64 entries / 512 MB cap / 30 min TTL) with concurrent in-flight request deduplication, plus optional `.env` security knobs (`PREVIEW_ALLOWED_HOSTS`, `PREVIEW_SIGN_SECRET`, `PREVIEW_MAX_FILE_MB`, `PREVIEW_FETCH_TIMEOUT_MS`).
  - Dedicated lightweight frontend preview route (`/preview` / `?mode=preview`, `StandalonePreviewPage.tsx`, 5.2 KB gzipped entry) supporting read-only **Word / Excel / PPT / PDF** plus built-in zoomable/rotatable **Image Previewer** (`.png/.jpg/.webp/.gif/.bmp/.svg`).
  - URL query options: `url`, `urlB64`, `name`, `watermark` (diagonal SVG overlay with `pointer-events: none`), `toolbar=0|1`, `download=0|1`, `theme=light|dark`, `refresh=1`, `sign`, and `exp`.
  - Cross-origin `window.parent.postMessage` lifecycle protocol (`source: 'online-office-preview'`, `type: 'ready' | 'error'`) and interactive `/preview` Playground & `<iframe>` embed code generator.
- **Custom Media Asset URL Hook**: Extended `StoredMediaAsset` in `pptx-importer.ts` and `docx-importer.ts` with optional `url` so embedded Word/PPT images stream seamlessly from memory in stateless preview mode while keeping S3 `/api/assets/:id` unchanged for collaborative documents.

## [0.2.2] - 2026-12-14

### Added
- **Zero-Backend GitHub Pages Interactive Live Demo (`VITE_DEMO_MODE=true`)**: Added browser-local persistence (`apps/web/src/demo/localDemoBackend.ts`) pre-seeded with 6 showcase documents across Word, Excel (MIT templates + Formula Web Worker), PPT, and browser-generated `pdf-lib` PDF, plus one-click demo reset.
- **Multi-Tab Pure-Browser Real-Time Sync (`LocalBroadcastProvider`)**: Drop-in `HocuspocusProvider`-compatible CRDT + Awareness provider over browser `BroadcastChannel` (`y-protocols/awareness`) enabling live multi-tab colored cursors, Excel cell chips, cross-tab `409 MOVE_CONFLICT` prompts, and epoch rollback with zero server.
- **Automated GitHub Pages CI/CD Workflow (`.github/workflows/deploy-pages.yml`)**: Automatically runs unit tests, builds the static Demo bundle with subpath `VITE_BASE_PATH=/online-edit-office/`, and deploys to GitHub Pages on every push to `main`.

### Changed
- Extracted shared API types and `ApiError` into `apps/web/src/apiTypes.ts` to maintain a strict acyclic module graph between live and demo API backends.
- Added prominent **Live Demo** links and instructions to `README.md` and `README.en.md`.
## [0.2.1] - 2026-12-14

### Added
- **Real-Time Workspace Event Stream (`GET /api/events`)**: Added a zero-dependency Server-Sent Events (SSE) broadcast hub in `apps/api` and live `EventSource` subscription in `apps/web` so document moves, renames, creations, deletions, and organization tree updates synchronize instantaneously across all online tabs without page reloads or disrupting active Yjs editing.
- **Concurrent Move Conflict Resolution UI**: Upgraded `MoveDocModal` and drag-and-drop filing with an inline amber conflict banner displaying who moved the document and its latest department path, offering **「保留他人调整（同步最新）」** and **「仍移至我选的部门（覆盖）」** (`forceMove: true`) actions.

### Fixed
- **Silent Overwrite on Concurrent Document Moves**: Added optimistic concurrency checks (`expectedParentFolderId` / `expectedParentFolders`) to `PATCH /api/docs/:docId` and `POST /api/docs/batch-move`, returning structured `HTTP 409 MOVE_CONFLICT` instead of silently overwriting competing moves.
- **Move-vs-Delete Folder TOCTOU `HTTP 500` & Fallback Leak**: Enforced strict PostgreSQL global lock ordering (`org_nodes ORDER BY id` -> `documents ORDER BY id`) using `FOR KEY SHARE` on target organization nodes during moves and `FOR UPDATE` on subtrees during `DELETE /api/org-nodes/:nodeId`, plus explicit handling of PostgreSQL foreign key error `23503` as `HTTP 409 ORG_NODE_DELETED`. Eliminated 500 errors and prevented documents from falling back to unassigned during concurrent folder deletion.
## [0.2.0] - 2026-12-14

### Added

#### Enterprise Organization Architecture (`组织架构`)
- Added multi-level organization directory tree (`department / team / folder`) backed by SQL migration `infra/migrations/003_org_structure.sql` (`org_nodes` table & `documents.org_node_id` foreign key).
- Added REST endpoints `GET/POST/PATCH/DELETE /api/org-nodes`, recursive subtree document filtering on `GET /api/docs`, and bulk document filing via `POST /api/docs/batch-move`.
- Added interactive organization sidebar panel (`OrgTreePanel`), node creation/rename/delete flows, document归档/batch filing modal (`MoveDocModal`), and folder-aware creation/upload/template modals.

#### Commercial Workspace UX
- Added URL deep linking (`?doc=<docId>` with browser History Back/Forward support) and one-click **Share Link** (`分享链接`) copy action.
- Added global **`Ctrl+K` Spotlight Command Palette** (`CommandPaletteModal`) for instant fuzzy search across documents (with org path), organization nodes, and workspace quick actions.
- Added viewport-clamped desktop **Right-Click Context Menus** (`ContextMenu`) on both organization tree nodes and document cards.
- Added collapsible (`Ctrl+\`) & drag-resizable (`240px–440px`, persisted) sidebar, document sorting (`最新 / 名称 / 创建`), Shimmer loading skeletons, and non-blocking floating glassmorphism toast stack (`ToastStack`).
- Added cohesive **Light / Dark Theme** toggle (`[data-theme="dark"]`, persisted) covering all four editor toolbars, thumbnail rails, drawers, and dialogs.
- Upgraded `CommentsPanel` to **anchored threaded comments** with `未解决 / 已解决 / 全部` tabs, quoted text anchors (`anchorText`), nested replies, `@member` mention picker/badges, and live open-comment badge on the workspace header.

#### Four-Engine Core UX & Concurrency
- **Excel (`UniverSheetPane`)**: Added true $O(\Delta)$ remote incremental sync via `Y.YMapEvent` + cached `rowId / colId -> index` axis maps, plus live collaborator cell-selection awareness chips (`sheetCursor`) with click-to-jump navigation.
- **PPT (`SlideDeckPane` & `SlidesYjsModel`)**: Upgraded slide sync to **element-level zero-conflict CRDT** (`elemOverlays / elemAdded / elemDeleted / elemOrder`) so concurrent edits to different elements on the same slide merge cleanly without LWW loss. Added smart magnetic alignment laser snap guides (6px threshold, `Alt` to bypass), left thumbnail drag-to-reorder, S3 image insertion (`插图`), and Z-order layer controls (`置于顶层 / 置于底层`).
- **Word (`DocTipTapPane`)**: Added floating selection **BubbleMenu** (format + anchored `评论`), **`/` Slash Command** block menu (11 block types with full keyboard navigation), `Ctrl+V` clipboard screenshot paste & drag-drop S3 image upload, contextual table mini-bar (insert/delete rows & cols, merge/split cells), and clean A4 `@media print` styling.
- **PDF (`PdfAnnotatorPane`)**: Added native `TextLayer` text-selection floating annotation bar (1-click yellow/green/blue CRDT multi-line highlights, anchored comment, copy) and exact in-page amber keyword highlight (`.pdf-text-search-hit`) during `Ctrl+F` search.
- **API (`apps/api`)**: Added `POST /api/assets/upload` image upload endpoint (PNG / JPG / WebP / GIF / SVG up to 15 MB) stored in SeaweedFS S3 for Word & PPT media insertion.

### Fixed
- **Excel Formula Web Worker (`DataCloneError`)**: Normalized legacy `Y.Map` workbook `styles` (and sheet metadata maps) into plain `structuredClone`-safe JSON objects inside `UniverYjsModel.toWorkbookSnapshot()` and initialized new workbooks with plain `styles: {}`. Eliminates `[DataSyncPrimaryController]: Failed to create the remote workbook [object DOMException]` and restores full off-main-thread Web Worker formula calculation on all spreadsheets.
- **Excel Unmount Lifecycle**: Guarded disposed command listeners and delayed formula worker termination after `univer.dispose()` to ensure 0 console errors when rapidly switching documents.

## [0.1.0] - 2026-12-14

### Added
- Initial pure permissive-licensed (MIT / Apache-2.0 / BSD / ISC / PostgreSQL) collaborative office monorepo covering **Word (TipTap OSS)**, **Excel (Univer OSS + Formula Web Worker + 10 MIT Templates)**, **PPT (Custom Yjs Vector Engine)**, and **PDF (PDF.js Virtualized Reader & `pdf-lib` Dual Export)**.
- Unified `Y.Doc` contract, server-side Yjs binary namespace RBAC guard, L1 micro-batched WAL + L2 Zstd snapshot compaction, Epoch-safe version rollback, user-scoped `y-indexeddb` offline persistence, and 4-engine multi-user stress benchmark suite.

[0.3.2]: https://github.com/Alvin0209/online-edit-office/compare/v0.3.1...v0.3.2
[0.3.1]: https://github.com/Alvin0209/online-edit-office/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/Alvin0209/online-edit-office/compare/v0.2.2...v0.3.0
[0.2.2]: https://github.com/Alvin0209/online-edit-office/compare/v0.2.1...v0.2.2
[0.2.1]: https://github.com/Alvin0209/online-edit-office/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/Alvin0209/online-edit-office/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/Alvin0209/online-edit-office/releases/tag/v0.1.0
