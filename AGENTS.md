# Repository Guidelines

## Project Structure

- `apps/web/src/` contains the React/Vite workspace. Editor panes and dialogs live in `components/`, the spreadsheet worker in `workers/`, and shared styles in `styles.css`.
- `apps/api/src/` contains the Fastify API for documents, permissions, imports, and snapshots. Uploaded assets are stored in SeaweedFS via S3.
- `apps/collab/src/` handles Hocuspocus/Yjs synchronization and persistence. `packages/shared-schema/src/` owns the shared Y.Doc contract, editor bridges, and permission validation.
- `infra/` holds Docker Compose, numbered SQL migrations, and setup scripts. `benchmarks/` holds end-to-end and load scripts.

## Build, Test, and Development

- Use Node.js 24 for native Zstandard support. Run `npm ci` from the repository root.
- Use `.env.example` as the template for local `.env` settings. Keep real credentials out of commits. Check the `E:/data/online-office/` bind mounts in `infra/docker-compose.yml` on machines with a different drive layout.
- Run `npm run infra:up` to start PostgreSQL, Valkey, and SeaweedFS, then `npm run db:migrate` to apply migrations. Set `DATABASE_URL` in your shell before migrating if you use a custom database URL. Stop the stack with `npm run infra:down`.
- Run `npm run dev` to build the shared schema and start the web, API, and collaboration services together. Press `Ctrl+C` to stop the apps. Open the [web app on port 5173](http://localhost:5173).
- Run `npm run build` to compile all workspaces. To start just one app, build with `npm run build -w @online-office/shared-schema` and run `npm run dev:web`, `npm run dev:api`, or `npm run dev:collab`.

## Coding Style and Naming

Follow strict TypeScript and match the surrounding code. Use two-space indentation, single quotes, and terminating semicolons. Name React components and their `.tsx` files in PascalCase. Keep `.js` suffixes on relative ESM imports in the API, collaboration service, and shared schema. Use `npm run build` for type checking.

## Testing

Run `npm test` for the shared-schema Vitest suite. Coverage reporting is optional. Put regression tests in `packages/shared-schema/src/__tests__/` as `*.test.ts`. With infrastructure, the API, and the collaboration service running, use `node benchmarks/collab-load-test.mjs` to check real-time sync and rollback.

## Commits and Pull Requests

Prefer short, imperative commit subjects such as `Fix spreadsheet import`. Describe the behavior change and verification in the PR, link relevant issues, and include screenshots for visible UI changes.
