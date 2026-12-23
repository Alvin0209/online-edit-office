# Security Policy

## Supported Versions

Security fixes are applied to the latest `0.4.x` release on the `main` branch.

## Reporting a Vulnerability

Please **do not** disclose security vulnerabilities in public GitHub issues.

Instead, report vulnerabilities privately via:
- **GitHub Security Advisories**: Open a private report at [Security Advisories](https://github.com/Alvin0209/online-edit-office/security/advisories/new)

Please include:
- A clear description of the vulnerability and affected component (e.g., `apps/collab` Yjs wire RBAC, `apps/api` preview SSRF/ticket signing, `apps/web` CSP/sanitization, or `apps/mcp` tool guardrails).
- Minimal reproduction steps or proof of concept.
- Potential impact and any suggested remediation.

We aim to acknowledge reports within 48 hours and publish coordinated fixes promptly.

## Production Deployment Hardening Checklist

- Never commit `.env` files or real credentials; rotate `JWT_SECRET` and `PREVIEW_SIGN_SECRET` per environment.
- For public-facing `/preview` deployments, configure `PREVIEW_ALLOWED_HOSTS` and `PREVIEW_SIGN_SECRET` (or issue opaque server-side `/preview?ticket=...` tokens) to enforce SSRF and watermark/download policies.
- Keep `AI_ENABLED=false` unless explicitly configured with `AI_LOCAL_ONLY=true` or an approved endpoint.
- Keep `MCP_READ_ONLY=1` (default) when exposing `apps/mcp` to external AI agents unless write operations are explicitly required.
