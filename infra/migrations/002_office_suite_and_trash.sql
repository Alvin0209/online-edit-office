-- Migration 002: Extend office suite to support slide (PPT) + document starring

ALTER TABLE documents DROP CONSTRAINT IF EXISTS documents_doc_type_check;
ALTER TABLE documents
    ADD CONSTRAINT documents_doc_type_check
    CHECK (doc_type IN ('doc', 'sheet', 'slide', 'pdf'));

ALTER TABLE doc_snapshots DROP CONSTRAINT IF EXISTS doc_snapshots_doc_type_check;
ALTER TABLE doc_snapshots
    ADD CONSTRAINT doc_snapshots_doc_type_check
    CHECK (doc_type IN ('doc', 'sheet', 'slide', 'pdf'));

ALTER TABLE documents
    ADD COLUMN IF NOT EXISTS is_starred BOOLEAN NOT NULL DEFAULT FALSE;

CREATE INDEX IF NOT EXISTS idx_documents_trash
    ON documents (workspace_id, deleted_at DESC)
    WHERE deleted_at IS NOT NULL;
