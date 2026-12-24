-- 005_api_tokens_and_mcp_audit.sql
-- Scoped API tokens for remote Streamable HTTP / stdio MCP clients & AI Agent audit trail

CREATE TABLE IF NOT EXISTS api_tokens (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id UUID NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  name VARCHAR(120) NOT NULL,
  token_prefix VARCHAR(32) NOT NULL,
  token_hash CHAR(64) NOT NULL UNIQUE,
  scopes TEXT[] NOT NULL DEFAULT ARRAY['read']::TEXT[],
  allowed_org_node_ids UUID[] NULL,
  expires_at TIMESTAMPTZ NULL,
  last_used_at TIMESTAMPTZ NULL,
  revoked_at TIMESTAMPTZ NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_api_tokens_user_active
  ON api_tokens (user_id, created_at DESC)
  WHERE revoked_at IS NULL;

CREATE TABLE IF NOT EXISTS mcp_audit_logs (
  id BIGSERIAL PRIMARY KEY,
  token_id UUID NULL REFERENCES api_tokens(id) ON DELETE SET NULL,
  user_id UUID NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  source VARCHAR(32) NOT NULL,
  tool_name VARCHAR(96) NOT NULL,
  doc_id UUID NULL,
  summary TEXT NULL,
  backup_snapshot_id UUID NULL,
  status VARCHAR(16) NOT NULL DEFAULT 'ok',
  latency_ms INT NOT NULL DEFAULT 0,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_mcp_audit_logs_user_created
  ON mcp_audit_logs (user_id, created_at DESC);

CREATE INDEX IF NOT EXISTS idx_mcp_audit_logs_doc_created
  ON mcp_audit_logs (doc_id, created_at DESC)
  WHERE doc_id IS NOT NULL;
