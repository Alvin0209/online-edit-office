-- Migration 006: Folder-Level RBAC Access Control List (org_node_acl) with nearest-ancestor inheritance

CREATE TABLE IF NOT EXISTS org_node_acl (
    org_node_id  UUID NOT NULL REFERENCES org_nodes(id) ON DELETE CASCADE,
    user_id      UUID NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    role         VARCHAR(16) NOT NULL CHECK (role IN ('owner', 'editor', 'commenter', 'viewer')),
    granted_by   UUID NOT NULL REFERENCES users(id),
    created_at   TIMESTAMPTZ NOT NULL DEFAULT now(),
    updated_at   TIMESTAMPTZ NOT NULL DEFAULT now(),
    PRIMARY KEY (org_node_id, user_id)
);

CREATE INDEX IF NOT EXISTS idx_org_node_acl_user
    ON org_node_acl (user_id, role, org_node_id);

CREATE INDEX IF NOT EXISTS idx_org_node_acl_node
    ON org_node_acl (org_node_id, role);

-- Idempotent demo folder-level RBAC seeds for default org_nodes & SEED_USERS
--   信息部       (a0000000-0000-4000-8000-000000000100): Alice=owner, Bob=editor, Carol=commenter, Dave=viewer
--   产品研发中心 (a0000000-0000-4000-8000-000000000200): Alice=owner, Bob=editor, Carol=viewer (Dave hidden)
--   综合管理部   (a0000000-0000-4000-8000-000000000300): Alice=owner, Bob=viewer (Carol/Dave hidden)
--   财务与预算组 (a0000000-0000-4000-8000-000000000301): Alice=owner (child override -> Bob/Carol/Dave hidden)
INSERT INTO org_node_acl (org_node_id, user_id, role, granted_by)
SELECT v.org_node_id, v.user_id, v.role, v.granted_by
  FROM (
    VALUES
      -- 信息部
      ('a0000000-0000-4000-8000-000000000100'::uuid, '11111111-1111-4111-8111-111111111111'::uuid, 'owner',     '11111111-1111-4111-8111-111111111111'::uuid),
      ('a0000000-0000-4000-8000-000000000100'::uuid, '22222222-2222-4222-8222-222222222222'::uuid, 'editor',    '11111111-1111-4111-8111-111111111111'::uuid),
      ('a0000000-0000-4000-8000-000000000100'::uuid, '33333333-3333-4333-8333-333333333333'::uuid, 'commenter', '11111111-1111-4111-8111-111111111111'::uuid),
      ('a0000000-0000-4000-8000-000000000100'::uuid, '44444444-4444-4444-8444-444444444444'::uuid, 'viewer',    '11111111-1111-4111-8111-111111111111'::uuid),
      -- 产品研发中心
      ('a0000000-0000-4000-8000-000000000200'::uuid, '11111111-1111-4111-8111-111111111111'::uuid, 'owner',     '11111111-1111-4111-8111-111111111111'::uuid),
      ('a0000000-0000-4000-8000-000000000200'::uuid, '22222222-2222-4222-8222-222222222222'::uuid, 'editor',    '11111111-1111-4111-8111-111111111111'::uuid),
      ('a0000000-0000-4000-8000-000000000200'::uuid, '33333333-3333-4333-8333-333333333333'::uuid, 'viewer',    '11111111-1111-4111-8111-111111111111'::uuid),
      -- 综合管理部
      ('a0000000-0000-4000-8000-000000000300'::uuid, '11111111-1111-4111-8111-111111111111'::uuid, 'owner',     '11111111-1111-4111-8111-111111111111'::uuid),
      ('a0000000-0000-4000-8000-000000000300'::uuid, '22222222-2222-4222-8222-222222222222'::uuid, 'viewer',    '11111111-1111-4111-8111-111111111111'::uuid),
      -- 财务与预算组 (child override -> Bob/Carol/Dave hidden)
      ('a0000000-0000-4000-8000-000000000301'::uuid, '11111111-1111-4111-8111-111111111111'::uuid, 'owner',     '11111111-1111-4111-8111-111111111111'::uuid)
  ) AS v(org_node_id, user_id, role, granted_by)
 WHERE EXISTS (SELECT 1 FROM org_nodes n WHERE n.id = v.org_node_id)
   AND EXISTS (SELECT 1 FROM users u WHERE u.id = v.user_id)
   AND EXISTS (SELECT 1 FROM users g WHERE g.id = v.granted_by)
ON CONFLICT (org_node_id, user_id) DO NOTHING;
