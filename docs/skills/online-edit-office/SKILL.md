---
name: online-edit-office
description: Operate Online Edit Office (云协办公) live collaborative Word, Excel, PowerPoint, PDF documents, organization tree, snapshots, and watermarked URL previews via MCP (Streamable HTTP /mcp or stdio).
---

# Online Edit Office Agent Skill

Use this skill whenever operating on documents, spreadsheets, presentations, PDFs, or organization folders in **Online Edit Office** through its MCP server (`POST /mcp` or `apps/mcp/dist/index.js`).

## 1. Critical Concepts (Never Confuse!)

- **Document Title (`title`) vs. Excel Worksheet Tab Name (`sheetName`)**:
  - The file name shown in the sidebar & top bar is the **document title** → change via `office_manage_doc({ action: "update", docId, title })`.
  - The tabs at the bottom of an Excel workbook are **worksheet names** → change via `sheet_batch_ops` with `{ op: "rename_sheet", sheetName, newName }` or `{ op: "create_sheet", name }`.
  - **Never issue a no-op** (e.g. renaming a sheet or document to its existing name).

- **Live Collaborative CRDT State**:
  - `office_read_doc`, `sheet_get_overview`, `sheet_read_range`, `sheet_query_cells`, `sheet_write_range`, `sheet_batch_ops`, `word_edit_blocks`, `slide_edit_elements`, and `pdf_add_annotation` operate on the **live in-memory collaborative `Y.Doc`** via Hocuspocus `openDirectConnection()` and broadcast changes to connected browsers in real time.

## 2. Recommended Workflows

### A. Discovering & Reading Documents
1. Call `office_list_org_tree` to understand departments/teams/folders (`orgNodeId`).
2. Call `office_search_docs` (`q`, `docType`, `orgNodeId`) to locate target `docId`s.
3. For spreadsheets: ALWAYS call `sheet_get_overview(docId)` first, then `sheet_read_range(docId, range)` or `sheet_query_cells(docId, ...)` for exact rows before writing formulas.

### B. Editing Excel Spreadsheets (A1 Coordinates Only!)
- Always use standard 1-based A1 notation (`A1`, `B2:E20`, `'利润表'!C4`). Never use 0-based indices.
- **Prefer live Excel formulas (`=SUM(...)`, `=AVERAGE(...)`, `=IF(...)`, `=SUMIF(...)`) over hardcoded arithmetic**.
- Quote Chinese or spaced sheet names in cross-sheet formulas: `='利润表'!C4`.
- For multi-step edits (creating a sheet + writing headers/formulas + formatting + freezing panes), combine them in **one atomic `sheet_batch_ops`** call:
  ```json
  {
    "docId": "<uuid>",
    "dryRun": false,
    "operations": [
      { "op": "create_sheet", "name": "财务摘要" },
      { "op": "write_range", "sheetName": "财务摘要", "startCell": "A1", "values": [["指标", "本期金额"], ["营业收入", "='利润表'!C4"]] },
      { "op": "format_range", "sheetName": "财务摘要", "range": "A1:B1", "style": { "bold": true, "bgColor": "#EFF6FF", "textColor": "#1E3A8A", "align": "center" } },
      { "op": "set_freeze", "sheetName": "财务摘要", "rows": 1, "cols": 0 }
    ]
  }
  ```
- For risky edits (>30 cells, deleting rows/sheets, clearing ranges), test with `dryRun: true` first or keep `createBackup: true`. High-risk writes automatically mint a pinned `backupSnapshotId` rollback checkpoint.

### C. Editing Word, PowerPoint & PDF
- **Word**: Call `office_read_doc(docId)` first, then `word_edit_blocks({ docId, mode: "append" | "insert_after_heading" | "replace_all", markdown, headingMatch })`.
- **PowerPoint**: Call `office_read_doc(docId)` first, then `slide_edit_elements({ docId, action: "add_slide" | "add_text" | "update_notes", ... })`.
- **PDF**: Call `pdf_add_annotation({ docId, kind: "note" | "highlight", page, x, y, text })` using normalized `0..1` coordinates.

### D. Generating Tamper-Proof Watermarked Previews
- Call `preview_create_link({ url, name, watermark, download: false, print: false, ttlSec: 600 })` to receive an opaque `/preview?ticket=...` URL and ready-to-embed `<iframe>` HTML snippet.
