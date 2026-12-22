# Repository Guidelines

## Project Structure

- `apps/web/src/` contains the React/Vite workspace (port `4120`). Editor panes, accessible modals, and Smart Transform live in `components/`, native OOXML exporters in `exporters/`, the spreadsheet formula worker in `workers/`, and shared styles in `styles.css`.
- `apps/api/src/` contains the Fastify API for documents, permissions, OOXML/PDF imports, snapshots, stateless URL preview, and opt-in BYOK/Ollama AI proposals. Uploaded assets are stored in SeaweedFS via S3.
- `apps/collab/src/` handles Hocuspocus/Yjs synchronization, wire-frame RBAC validation, non-destructive WAL batching, and L2 Zstd snapshot compaction.
- `apps/mcp/src/` provides a zero-dependency pure-MIT stdio MCP server exposing safe workspace tools.
- `packages/shared-schema/src/` owns the shared `Y.Doc` contract, editor bridges (`UniverYjsModel`, `SlidesYjsModel`, `PdfYjsModel`), Excel templates, and CRDT permission validator.
- `infra/` holds Docker Compose, numbered SQL migrations (`001`–`004`), and setup scripts. `benchmarks/` holds fidelity probes, E2E sync/rollback tests, and load scripts. `scripts/check-licenses.mjs` enforces the pure permissive license policy.

## Build, Test, and Development

- Use **Node.js `>=22.15.0`** (**Node.js 24** recommended) for native Zstandard support (`zlib.zstdCompressSync`). Run `npm ci` from the repository root.
- Use `.env.example` as the template for local `.env` settings. Keep real credentials out of commits. Check `DATA_DIR` / bind mounts in `infra/docker-compose.yml` on machines with a different drive layout.
- Run `npm run infra:up` (Docker) or `npm run infra:local:up` (Windows local E-drive PostgreSQL 16 + SeaweedFS S3) to start infrastructure, then `npm run db:migrate` to apply migrations. Set `DATABASE_URL` in your shell before migrating if you use a custom database URL. Stop the stack with `npm run infra:down` or `npm run infra:local:down`.
- Run `npm run dev` to build the shared schema and start the web, API, and collaboration services together. Press `Ctrl+C` to stop the apps. Open the [web app on port 4120](http://localhost:4120) or the [standalone URL preview on `/preview`](http://localhost:4120/preview).
- Run `npm run build` to compile all workspaces (including `@online-office/mcp`). Run `npm run check:licenses` to verify 100% pure permissive dependencies. To start just one app, build with `npm run build -w @online-office/shared-schema` and run `npm run dev:web`, `npm run dev:api`, `npm run dev:collab`, or `npm run start:preview`.

## Coding Style and Naming

Follow strict TypeScript and match the surrounding code. Use two-space indentation, single quotes, and terminating semicolons. Name React components and their `.tsx` files in PascalCase. Keep `.js` suffixes on relative ESM imports in the API, collaboration service, MCP server, and shared schema. Use `npm run build` for type checking.

## Testing

Run `npm test` to execute both the `@online-office/shared-schema` and `@online-office/api` Vitest suites. Put regression tests in `packages/shared-schema/src/__tests__/` or `apps/api/src/__tests__/` as `*.test.ts`. Run `npm run test:office:fidelity` to verify SHA-256 pinned OOXML fidelity fixtures. With infrastructure, the API, and the collaboration service running, use `node benchmarks/collab-load-test.mjs` to verify real-time sync, RBAC rejection, and epoch-safe rollback.

## Commits and Pull Requests

Prefer short, imperative commit subjects such as `Fix spreadsheet import`. Describe the behavior change and verification in the PR, link relevant issues, and include screenshots for visible UI changes.
