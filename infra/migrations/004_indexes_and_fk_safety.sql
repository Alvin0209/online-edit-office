-- Migration 004: Performance indexes & FK deletion safety on doc_snapshots

CREATE INDEX IF NOT EXISTS idx_doc_acl_user
    ON doc_acl (user_id, role, doc_id);

CREATE INDEX IF NOT EXISTS idx_documents_base_asset
    ON documents (base_asset_id)
    WHERE base_asset_id IS NOT NULL;

CREATE INDEX IF NOT EXISTS idx_org_nodes_parent
    ON org_nodes (workspace_id, parent_id);

CREATE INDEX IF NOT EXISTS idx_snapshot_diffs_doc
    ON doc_snapshot_diffs (doc_id);

-- Safely alter doc_snapshots self-referencing FKs to ON DELETE SET NULL (idempotent)
DO $$
DECLARE
    rec RECORD;
BEGIN
    FOR rec IN
        SELECT c.conname
          FROM pg_constraint c
          JOIN pg_attribute a
            ON a.attrelid = c.conrelid AND a.attnum = ANY(c.conkey)
         WHERE c.conrelid = 'doc_snapshots'::regclass
           AND c.contype = 'f'
           AND a.attname = 'parent_snapshot_id'
           AND c.confdeltype <> 'n'
    LOOP
        EXECUTE format('ALTER TABLE doc_snapshots DROP CONSTRAINT %I', rec.conname);
    END LOOP;

    IF NOT EXISTS (
        SELECT 1
          FROM pg_constraint c
          JOIN pg_attribute a
            ON a.attrelid = c.conrelid AND a.attnum = ANY(c.conkey)
         WHERE c.conrelid = 'doc_snapshots'::regclass
           AND c.contype = 'f'
           AND a.attname = 'parent_snapshot_id'
           AND c.confdeltype = 'n'
    ) THEN
        ALTER TABLE doc_snapshots
            ADD CONSTRAINT doc_snapshots_parent_snapshot_id_fkey
            FOREIGN KEY (parent_snapshot_id) REFERENCES doc_snapshots(id) ON DELETE SET NULL;
    END IF;

    FOR rec IN
        SELECT c.conname
          FROM pg_constraint c
          JOIN pg_attribute a
            ON a.attrelid = c.conrelid AND a.attnum = ANY(c.conkey)
         WHERE c.conrelid = 'doc_snapshots'::regclass
           AND c.contype = 'f'
           AND a.attname = 'restored_from_snapshot_id'
           AND c.confdeltype <> 'n'
    LOOP
        EXECUTE format('ALTER TABLE doc_snapshots DROP CONSTRAINT %I', rec.conname);
    END LOOP;

    IF NOT EXISTS (
        SELECT 1
          FROM pg_constraint c
          JOIN pg_attribute a
            ON a.attrelid = c.conrelid AND a.attnum = ANY(c.conkey)
         WHERE c.conrelid = 'doc_snapshots'::regclass
           AND c.contype = 'f'
           AND a.attname = 'restored_from_snapshot_id'
           AND c.confdeltype = 'n'
    ) THEN
        ALTER TABLE doc_snapshots
            ADD CONSTRAINT doc_snapshots_restored_from_snapshot_id_fkey
            FOREIGN KEY (restored_from_snapshot_id) REFERENCES doc_snapshots(id) ON DELETE SET NULL;
    END IF;
END $$;
