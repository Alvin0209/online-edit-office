# @online-office/mcp

Pure-MIT, zero-extra-dependency **Model Context Protocol (MCP)** `stdio` server (`JSON-RPC 2.0`, MCP spec `2024-11-05`) for Online Office.

Built exclusively on Node.js 24 built-in APIs (`node:readline`, `fetch`, `process.stdin`/`stdout`), `yjs`, and `@online-office/shared-schema`. Every REST request forwards `X-User-Id` so full server-side RBAC (`doc_acl`) is enforced, and write tools are disabled by default (`MCP_READ_ONLY=1`).

## Build

```bash
npm run build --workspace=@online-office/shared-schema
npx tsc -p apps/mcp/tsconfig.json
```

## Environment Variables

| Variable | Default | Description |
| --- | --- | --- |
| `OFFICE_API_URL` | `http://127.0.0.1:4000` | Base URL of the Online Office API server. |
| `OFFICE_USER_ID` | unset | Optional user UUID sent as `X-User-Id` for local development. The bridge fails closed when neither this value nor `OFFICE_API_TOKEN` is configured. |
| `MCP_READ_ONLY` | `1` | Safe read-only guard. Set explicitly to `0` to expose guarded write tools. |
| `OFFICE_API_TIMEOUT_MS` | `30000` | Per-request HTTP timeout in milliseconds (`2000`–`180000`). |

## Tools

### Read Tools (Always Enabled)

1. `office_list_org_tree` — Lists the organization hierarchy (`department` / `team` / `folder`) with per-node direct and subtree document counts.
2. `office_search_docs` — Searches accessible documents by title (`q`), `docType` (`doc` | `sheet` | `slide` | `pdf`), `orgNodeId`, `starred`, and returns compact metadata.
3. `office_read_doc` — Loads metadata + latest (or specified) Yjs V2 snapshot, reconstructs a read-only `Y.Doc`, and returns bounded structured content:
   - `doc`: clean Markdown + plain-text excerpt (`maxChars`, default `12000`)
   - `sheet`: worksheet list + bounded cell matrix (`sheetName`, `maxRows` default `100`, `maxCols` default `26`)
   - `slide`: structured slide outline (title, elements, tables, charts, speaker notes)
   - `pdf`: collaborative annotation layer (`pageNumber`, `type`, `quote`, `content`)
4. `office_list_snapshots` — Lists document version history (newest first).
5. `office_list_excel_templates` — Lists the 10 built-in MIT enterprise Excel templates.

### Guarded Write Tools (Enabled Only When `MCP_READ_ONLY=0`)

6. `office_create_doc` — Creates a new `doc`, `sheet` (with optional `templateId`), `slide`, or `pdf` document in an optional organization folder.
7. `office_create_snapshot` — Flushes active edits and creates a pinned named milestone snapshot checkpoint before edits.

## Client Setup

### Claude Desktop (`claude_desktop_config.json`)

```json
{
  "mcpServers": {
    "online-office": {
      "command": "node",
      "args": ["E:/project/aiProject/onlineOffice/apps/mcp/dist/index.js"],
      "env": {
        "OFFICE_API_URL": "http://127.0.0.1:4000",
        "OFFICE_USER_ID": "11111111-1111-4111-8111-111111111111",
        "MCP_READ_ONLY": "1"
      }
    }
  }
}
```

### Cursor (`.cursor/mcp.json`)

```json
{
  "mcpServers": {
    "online-office": {
      "command": "node",
      "args": ["E:/project/aiProject/onlineOffice/apps/mcp/dist/index.js"],
      "env": {
        "OFFICE_API_URL": "http://127.0.0.1:4000",
        "OFFICE_USER_ID": "11111111-1111-4111-8111-111111111111",
        "MCP_READ_ONLY": "1"
      }
    }
  }
}
```

### Antigravity (`mcp_config.json`)

```json
{
  "mcpServers": {
    "online-office": {
      "command": "node",
      "args": ["E:/project/aiProject/onlineOffice/apps/mcp/dist/index.js"],
      "env": {
        "OFFICE_API_URL": "http://127.0.0.1:4000",
        "OFFICE_USER_ID": "11111111-1111-4111-8111-111111111111",
        "MCP_READ_ONLY": "1"
      }
    }
  }
}
```

> To allow document creation and snapshot checkpoints, change `"MCP_READ_ONLY": "0"`.

## Local Smoke Test

```powershell
@(
  '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"smoke","version":"1.0.0"}}}'
  '{"jsonrpc":"2.0","method":"notifications/initialized"}'
  '{"jsonrpc":"2.0","id":2,"method":"ping"}'
  '{"jsonrpc":"2.0","id":3,"method":"tools/list"}'
) | node apps/mcp/dist/index.js
```
