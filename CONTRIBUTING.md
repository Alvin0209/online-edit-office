# Contributing to Online Edit Office (云协办公)

Thank you for your interest in contributing to **Online Edit Office**! We welcome bug reports, OOXML fidelity test fixtures, feature ideas, documentation improvements, and pull requests.

## License Red Line (Mandatory)

This repository maintains a **100% pure permissive open-source dependency tree** (`MIT`, `Apache-2.0`, `BSD-2-Clause`, `BSD-3-Clause`, `ISC`, `0BSD`, `PostgreSQL`).

- **Never add** GPL, AGPL, LGPL, SSPL, or commercial-only packages.
- Always run `npm run check:licenses` before opening a pull request.

## Local Development Setup

```bash
# Requires Node.js >= 22.15.0 (Node.js 24 recommended)
npm ci
cp .env.example .env
npm run infra:up      # Starts PostgreSQL 16 + Valkey 8 + SeaweedFS S3
npm run db:migrate
npm run dev           # Web :4120, API :4000, Collab :4101
```

## Coding Style

- Strict TypeScript across all workspaces (`apps/*`, `packages/*`).
- 2-space indentation, single quotes, terminating semicolons.
- React components in `PascalCase.tsx`.
- Keep `.js` extensions on relative ESM imports in `apps/api`, `apps/collab`, `apps/mcp`, and `packages/shared-schema`.

## Verification Checklist Before Submitting a PR

```bash
npm run build                  # Compile all 5 workspaces & verify TypeScript
npm test                       # Run shared-schema & api Vitest suites
npm run test:office:fidelity   # Verify SHA-256 pinned OOXML fidelity fixtures
npm run check:licenses         # Confirm 100% pure permissive dependencies
```

## Pull Request Guidelines

- Use a short, imperative commit title (e.g., `Fix Excel DataBar conditional formatting export`).
- Describe what changed, why, and how you verified it.
- Include before/after screenshots for UI or document rendering changes.
- Attach a sanitized minimal `.docx` / `.xlsx` / `.pptx` / `.pdf` repro fixture when fixing OOXML or PDF fidelity issues.
