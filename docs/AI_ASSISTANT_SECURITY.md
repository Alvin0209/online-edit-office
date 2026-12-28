# AI Assistant Security and Selection Contract

This document describes the current AI integration contract for operators,
reviewers, and model gateway maintainers.

## Provider boundary

- The API supports OpenAI Chat/Responses, Azure OpenAI, Anthropic, Gemini
  compatible, and local OpenAI-compatible endpoints.
- AI_LOCAL_ONLY=true permits only loopback and private-network model hosts.
- Client BYOK is rejected when the address or model is incomplete. Invalid
  protocols do not silently fall back.
- Redirects are disabled for model discovery and inference. A client abort,
  timeout, malformed frame, EOF, or truncated result cannot stage a document
  operation.
- The connection test requires actual text or reasoning from the model. An
  empty HTTP 200 response is reported as an upstream failure.

## Context and privacy

privacyMode=schema_only sends only a positive structure projection. Spreadsheet
context includes sheet names, dimensions, first-row text labels, column types,
counts, ranges, merges, error references, and chart counts. Cell values,
formulas, sample rows, titles, notes, comments, and prior answers are excluded.
Word, PowerPoint, and PDF structure mode excludes body text, notes, comments,
annotations, and history.

An explicit text selection is one-shot context capped at 12,000 UTF-16 code
units and marked as untrusted document data. It cannot enable workspace reads.
Word replacements are plain-text editor transactions bound to the exact
current range. PowerPoint replacements are bound to the selected slide and
element ID. PDF selection requests can create a single annotation at the
selected page and canonical coordinates. A structural, stale, or no longer
current selection is read-only.

## Applying changes

The model returns a dry-run preview. The browser checks the document epoch,
live selection, and current document before applying. Automatic apply is
disabled for selection-only changes and high-risk operations. Snapshot backup
failures block high-risk writes. Normal changes remain undoable through the
editor native history.

Client snapshots are bounded and checked against the authoritative database
document ID, document type, and document epoch. A mismatch returns 403 or 409
and no model request is made.

## Verification

The repository test suite covers provider transport failures, five protocol
formats, privacy projections, RBAC, malformed requests, snapshot identity,
truncation, exact Word selection replacement, PPT selection targeting, and PDF
selection annotations. Local verification uses a loopback model stub only. No
third-party model key or user document is sent outside the machine during
these checks.
