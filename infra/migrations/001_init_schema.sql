-- Pure-Permissive Collaborative Document System Schema (PostgreSQL 16+)
-- Licenses: PostgreSQL License

CREATE TABLE IF NOT EXISTS schema_migrations (
    version     VARCHAR(64) PRIMARY KEY,
    applied_at  TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- ============================================================================
-- 1. Users (Lightweight Workspace Identities)
-- ============================================================================
CREATE TABLE IF NOT EXISTS users (
    id          UUID PRIMARY KEY,
    email       VARCHAR(255) NOT NULL UNIQUE,
    name        VARCHAR(120) NOT NULL,
    avatar_color VARCHAR(16) NOT NULL DEFAULT '#2563EB',
    created_at  TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- Seed 4 local development identities for instant multi-user collaboration testing
INSERT INTO users (id, email, name, avatar_color) VALUES
    ('11111111-1111-4111-8111-111111111111', 'alice@office.local', '张明（所有者）', '#2563EB'),
    ('22222222-2222-4222-8222-222222222222', 'bob@office.local',   '李华（编辑者）', '#059669'),
    ('33333333-3333-4333-8333-333333333333', 'carol@office.local', '王芳（评论者）', '#D97706'),
    ('44444444-4444-4444-8444-444444444444', 'dave@office.local',  '赵强（只读成员）', '#7C3AED')
ON CONFLICT (id) DO NOTHING;

-- ============================================================================
-- 2. Content-Addressed Binary Assets (PDF originals, inline images, attachments)
-- ============================================================================
CREATE TABLE IF NOT EXISTS document_assets (
    id              UUID PRIMARY KEY,
    workspace_id    UUID NOT NULL,
    sha256          CHAR(64) NOT NULL,
    object_key      TEXT NOT NULL,
    mime_type       VARCHAR(128) NOT NULL,
    byte_size       BIGINT NOT NULL CHECK (byte_size >= 0),
    meta_json       JSONB NOT NULL DEFAULT '{}'::jsonb,
    ref_count       INT NOT NULL DEFAULT 1 CHECK (ref_count >= 0),
    gc_eligible_at  TIMESTAMPTZ NULL,
    created_by      UUID NOT NULL REFERENCES users(id),
    created_at      TIMESTAMPTZ NOT NULL DEFAULT now(),
    CONSTRAINT uq_assets_workspace_sha256 UNIQUE (workspace_id, sha256)
);

CREATE INDEX IF NOT EXISTS idx_assets_gc
    ON document_assets (gc_eligible_at)
    WHERE ref_count = 0 AND gc_eligible_at IS NOT NULL;

-- ============================================================================
-- 3. Documents Master Table
-- ============================================================================
CREATE TABLE IF NOT EXISTS documents (
    id                  UUID PRIMARY KEY,
    workspace_id        UUID NOT NULL,
    parent_folder_id    UUID NULL,
    doc_type            VARCHAR(16) NOT NULL CHECK (doc_type IN ('doc', 'sheet', 'pdf')),
    title               VARCHAR(255) NOT NULL,
    schema_version      VARCHAR(16) NOT NULL DEFAULT '1.0',

    doc_epoch           INT NOT NULL DEFAULT 1,
    latest_version_no   INT NOT NULL DEFAULT 0,
    latest_update_seq   BIGINT NOT NULL DEFAULT 0,
    head_snapshot_id    UUID NULL,
    base_asset_id       UUID NULL REFERENCES document_assets(id),

    is_archived         BOOLEAN NOT NULL DEFAULT FALSE,
    deleted_at          TIMESTAMPTZ NULL,
    created_by          UUID NOT NULL REFERENCES users(id),
    updated_by          UUID NOT NULL REFERENCES users(id),
    created_at          TIMESTAMPTZ NOT NULL DEFAULT now(),
    updated_at          TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_documents_workspace
    ON documents (workspace_id, updated_at DESC)
    WHERE deleted_at IS NULL;

-- ============================================================================
-- 4. Document Access Control List (RBAC per document)
-- ============================================================================
CREATE TABLE IF NOT EXISTS doc_acl (
    doc_id      UUID NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    user_id     UUID NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    role        VARCHAR(16) NOT NULL CHECK (role IN ('owner', 'editor', 'commenter', 'viewer')),
    granted_by  UUID NOT NULL REFERENCES users(id),
    updated_at  TIMESTAMPTZ NOT NULL DEFAULT now(),
    PRIMARY KEY (doc_id, user_id)
);

-- ============================================================================
-- 5. Yjs Incremental WAL (Hot Layer - Micro-batched V2 binary updates)
-- Note: In high-volume production, convert to monthly RANGE partition on created_at.
-- ============================================================================
CREATE TABLE IF NOT EXISTS doc_yjs_updates (
    id                      BIGSERIAL PRIMARY KEY,
    doc_id                  UUID NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    doc_epoch               INT NOT NULL,
    seq                     BIGINT NOT NULL,
    encoding                VARCHAR(16) NOT NULL DEFAULT 'yjs-v2',
    update_data             BYTEA NOT NULL,
    byte_size               INT NOT NULL CHECK (byte_size > 0),
    actor_ids               UUID[] NOT NULL DEFAULT '{}',
    compacted_snapshot_id   UUID NULL,
    created_at              TIMESTAMPTZ NOT NULL DEFAULT now(),
    CONSTRAINT uq_yjs_updates_doc_epoch_seq UNIQUE (doc_id, doc_epoch, seq)
);

CREATE INDEX IF NOT EXISTS idx_yjs_updates_replay
    ON doc_yjs_updates (doc_id, doc_epoch, seq)
    WHERE compacted_snapshot_id IS NULL;

-- ============================================================================
-- 6. Historical Version Snapshots (Warm/Cold Full Checkpoints & Milestones)
-- ============================================================================
CREATE TABLE IF NOT EXISTS doc_snapshots (
    id                          UUID PRIMARY KEY,
    doc_id                      UUID NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    doc_epoch                   INT NOT NULL,
    version_no                  INT NOT NULL,
    parent_snapshot_id          UUID NULL REFERENCES doc_snapshots(id),
    restored_from_snapshot_id   UUID NULL REFERENCES doc_snapshots(id),

    snapshot_kind               VARCHAR(24) NOT NULL CHECK (
        snapshot_kind IN (
            'initial',
            'auto_checkpoint',
            'named_version',
            'pre_restore_backup',
            'approval_freeze'
        )
    ),
    label                       VARCHAR(120) NULL,
    description                 TEXT NULL,
    doc_type                    VARCHAR(16) NOT NULL CHECK (doc_type IN ('doc', 'sheet', 'pdf')),
    schema_version              VARCHAR(16) NOT NULL DEFAULT '1.0',

    compacted_up_to_seq         BIGINT NOT NULL DEFAULT 0,

    -- Dual-mode CRDT state storage (<= 256KB inline in PG, > 256KB in S3/SeaweedFS)
    yjs_encoding                VARCHAR(24) NOT NULL DEFAULT 'yjs-v2-zstd',
    yjs_state_inline            BYTEA NULL,
    yjs_state_object_key        TEXT NULL,
    yjs_state_vector            BYTEA NOT NULL,
    yjs_byte_size               INT NOT NULL CHECK (yjs_byte_size >= 0),
    yjs_sha256                  CHAR(64) NOT NULL,

    -- Canonical projection & summary
    canonical_json_object_key   TEXT NULL,
    plain_text_excerpt          TEXT NULL,

    -- Frozen asset references for GC safety during historical rollback
    asset_manifest              JSONB NOT NULL DEFAULT '[]'::jsonb,

    -- Audit & retention tiering
    author_ids                  UUID[] NOT NULL DEFAULT '{}',
    created_by                  UUID NULL REFERENCES users(id),
    ops_count                   INT NOT NULL DEFAULT 0,
    change_stats                JSONB NOT NULL DEFAULT '{}'::jsonb,
    is_pinned                   BOOLEAN NOT NULL DEFAULT FALSE,
    retention_until             TIMESTAMPTZ NULL,
    created_at                  TIMESTAMPTZ NOT NULL DEFAULT now(),

    CONSTRAINT uq_snapshots_doc_version UNIQUE (doc_id, version_no),
    CONSTRAINT chk_snapshot_payload_xor CHECK (
        (yjs_state_inline IS NOT NULL AND yjs_state_object_key IS NULL)
        OR
        (yjs_state_inline IS NULL AND yjs_state_object_key IS NOT NULL)
    )
);

CREATE INDEX IF NOT EXISTS idx_snapshots_doc_history
    ON doc_snapshots (doc_id, version_no DESC);

CREATE INDEX IF NOT EXISTS idx_snapshots_named
    ON doc_snapshots (doc_id, created_at DESC)
    WHERE snapshot_kind IN ('named_version', 'approval_freeze');

CREATE INDEX IF NOT EXISTS idx_snapshots_retention
    ON doc_snapshots (retention_until)
    WHERE is_pinned = FALSE AND retention_until IS NOT NULL;

DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint WHERE conname = 'fk_documents_head_snapshot'
    ) THEN
        ALTER TABLE documents
            ADD CONSTRAINT fk_documents_head_snapshot
            FOREIGN KEY (head_snapshot_id) REFERENCES doc_snapshots(id)
            DEFERRABLE INITIALLY DEFERRED;
    END IF;
END $$;

-- ============================================================================
-- 7. Structured Snapshot Diff Cache
-- ============================================================================
CREATE TABLE IF NOT EXISTS doc_snapshot_diffs (
    id                  UUID PRIMARY KEY,
    doc_id              UUID NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    from_snapshot_id    UUID NOT NULL REFERENCES doc_snapshots(id) ON DELETE CASCADE,
    to_snapshot_id      UUID NOT NULL REFERENCES doc_snapshots(id) ON DELETE CASCADE,
    diff_format         VARCHAR(24) NOT NULL,
    diff_payload_json   JSONB NULL,
    diff_object_key     TEXT NULL,
    summary_stats       JSONB NOT NULL DEFAULT '{}'::jsonb,
    created_at          TIMESTAMPTZ NOT NULL DEFAULT now(),
    CONSTRAINT uq_snapshot_diff_pair UNIQUE (from_snapshot_id, to_snapshot_id)
);
