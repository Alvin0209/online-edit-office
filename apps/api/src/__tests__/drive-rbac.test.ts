import { describe, expect, it } from 'vitest';
import type { DocRole } from '@online-office/shared-schema';
import {
  type OrgNodeAclInputNode,
  type OrgNodeAclInputRow,
  SEED_USERS,
  resolveFolderAclScopeEntries,
  resolveOrgNodeAccessMap,
  validateOrgNodeAclDelete,
  validateOrgNodeAclUpsert,
} from '../db.js';

const ORG = {
  IT: 'a0000000-0000-4000-8000-000000000100',
  IT_SW: 'a0000000-0000-4000-8000-000000000101',
  IT_SW_ARCH: 'a0000000-0000-4000-8000-000000000111',
  RD: 'a0000000-0000-4000-8000-000000000200',
  RD_DESIGN: 'a0000000-0000-4000-8000-000000000201',
  ADMIN: 'a0000000-0000-4000-8000-000000000300',
  ADMIN_FIN: 'a0000000-0000-4000-8000-000000000301',
  ADMIN_FIN_AUDIT: 'a0000000-0000-4000-8000-000000000311',
  ADMIN_HR: 'a0000000-0000-4000-8000-000000000302',
} as const;

const DEMO_NODES: OrgNodeAclInputNode[] = [
  { id: ORG.IT, parentId: null, name: '信息部', createdBy: SEED_USERS.ALICE },
  { id: ORG.IT_SW, parentId: ORG.IT, name: '软件组', createdBy: SEED_USERS.ALICE },
  { id: ORG.IT_SW_ARCH, parentId: ORG.IT_SW, name: '需求与架构', createdBy: SEED_USERS.ALICE },
  { id: ORG.RD, parentId: null, name: '产品研发中心', createdBy: SEED_USERS.ALICE },
  { id: ORG.RD_DESIGN, parentId: ORG.RD, name: '产品设计组', createdBy: SEED_USERS.ALICE },
  { id: ORG.ADMIN, parentId: null, name: '综合管理部', createdBy: SEED_USERS.ALICE },
  { id: ORG.ADMIN_FIN, parentId: ORG.ADMIN, name: '财务与预算组', createdBy: SEED_USERS.ALICE },
  { id: ORG.ADMIN_FIN_AUDIT, parentId: ORG.ADMIN_FIN, name: '年度审计资料', createdBy: SEED_USERS.ALICE },
  { id: ORG.ADMIN_HR, parentId: ORG.ADMIN, name: '人事行政组', createdBy: SEED_USERS.ALICE },
];

const DEMO_ACL_ROWS: OrgNodeAclInputRow[] = [
  // 信息部: Alice=owner, Bob=editor, Carol=commenter, Dave=viewer
  { orgNodeId: ORG.IT, userId: SEED_USERS.ALICE, role: 'owner' },
  { orgNodeId: ORG.IT, userId: SEED_USERS.BOB, role: 'editor' },
  { orgNodeId: ORG.IT, userId: SEED_USERS.CAROL, role: 'commenter' },
  { orgNodeId: ORG.IT, userId: SEED_USERS.DAVE, role: 'viewer' },
  // 产品研发中心: Alice=owner, Bob=editor, Carol=viewer (Dave hidden)
  { orgNodeId: ORG.RD, userId: SEED_USERS.ALICE, role: 'owner' },
  { orgNodeId: ORG.RD, userId: SEED_USERS.BOB, role: 'editor' },
  { orgNodeId: ORG.RD, userId: SEED_USERS.CAROL, role: 'viewer' },
  // 综合管理部: Alice=owner, Bob=viewer (Carol/Dave hidden)
  { orgNodeId: ORG.ADMIN, userId: SEED_USERS.ALICE, role: 'owner' },
  { orgNodeId: ORG.ADMIN, userId: SEED_USERS.BOB, role: 'viewer' },
  // 财务与预算组: Alice=owner (child override -> Bob/Carol/Dave hidden)
  { orgNodeId: ORG.ADMIN_FIN, userId: SEED_USERS.ALICE, role: 'owner' },
];

describe('Drive Folder-Level RBAC Engine (resolveOrgNodeAccessMap & ACL Invariants)', () => {
  it('resolves multi-level nearest-ancestor inheritance with exact source metadata', () => {
    const bobMap = resolveOrgNodeAccessMap({
      nodes: DEMO_NODES,
      aclRows: DEMO_ACL_ROWS,
      userId: SEED_USERS.BOB,
      userFallbackRole: 'editor',
    });

    const it = bobMap.get(ORG.IT)!;
    expect(it.myRole).toBe('editor');
    expect(it.visible).toBe(true);
    expect(it.isTraverseOnly).toBe(false);
    expect(it.roleInherited).toBe(false);
    expect(it.inheritedFromId).toBeNull();
    expect(it.inheritedFromName).toBeNull();

    const arch = bobMap.get(ORG.IT_SW_ARCH)!;
    expect(arch.myRole).toBe('editor');
    expect(arch.visible).toBe(true);
    expect(arch.isTraverseOnly).toBe(false);
    expect(arch.roleInherited).toBe(true);
    expect(arch.inheritedFromId).toBe(ORG.IT);
    expect(arch.inheritedFromName).toBe('信息部');
    expect(arch.canWrite).toBe(true);
    expect(arch.canUpload).toBe(true);
    expect(arch.canManage).toBe(false);

    const hr = bobMap.get(ORG.ADMIN_HR)!;
    expect(hr.myRole).toBe('viewer');
    expect(hr.visible).toBe(true);
    expect(hr.roleInherited).toBe(true);
    expect(hr.inheritedFromId).toBe(ORG.ADMIN);
    expect(hr.inheritedFromName).toBe('综合管理部');
    expect(hr.canWrite).toBe(false);
    expect(hr.canUpload).toBe(false);
    expect(hr.canManage).toBe(false);
  });

  it('enforces strict child ACL override hiding restricted subfolders & grandchildren without fallback', () => {
    // Bob is viewer on 综合管理部, but omitted from child 财务与预算组;
    // even with userFallbackRole='owner', nearest-ancestor scope MUST deny Bob!
    const bobMap = resolveOrgNodeAccessMap({
      nodes: DEMO_NODES,
      aclRows: DEMO_ACL_ROWS,
      userId: SEED_USERS.BOB,
      userFallbackRole: 'owner',
    });

    expect(bobMap.get(ORG.ADMIN)?.visible).toBe(true);
    expect(bobMap.get(ORG.ADMIN)?.myRole).toBe('viewer');
    expect(bobMap.get(ORG.ADMIN_HR)?.visible).toBe(true);

    const fin = bobMap.get(ORG.ADMIN_FIN)!;
    expect(fin.visible).toBe(false);
    expect(fin.myRole).toBeNull();
    expect(fin.isTraverseOnly).toBe(false);
    expect(fin.canWrite).toBe(false);
    expect(fin.canUpload).toBe(false);
    expect(fin.canManage).toBe(false);
    expect(fin.aclScopeNodeId).toBe(ORG.ADMIN_FIN);

    const audit = bobMap.get(ORG.ADMIN_FIN_AUDIT)!;
    expect(audit.visible).toBe(false);
    expect(audit.myRole).toBeNull();
    expect(audit.canUpload).toBe(false);
    expect(audit.aclScopeNodeId).toBe(ORG.ADMIN_FIN);

    // Dave is hidden from 产品研发中心, 综合管理部, and 财务与预算组
    const daveMap = resolveOrgNodeAccessMap({
      nodes: DEMO_NODES,
      aclRows: DEMO_ACL_ROWS,
      userId: SEED_USERS.DAVE,
      userFallbackRole: 'viewer',
    });
    expect(daveMap.get(ORG.IT)?.visible).toBe(true);
    expect(daveMap.get(ORG.IT_SW_ARCH)?.visible).toBe(true);
    expect(daveMap.get(ORG.RD)?.visible).toBe(false);
    expect(daveMap.get(ORG.RD_DESIGN)?.visible).toBe(false);
    expect(daveMap.get(ORG.ADMIN)?.visible).toBe(false);
    expect(daveMap.get(ORG.ADMIN_FIN)?.visible).toBe(false);
  });

  it('supports child ACL role elevation & inherits from the nearest overriding child instead of root', () => {
    const elevatedAcl: OrgNodeAclInputRow[] = [
      ...DEMO_ACL_ROWS,
      { orgNodeId: ORG.ADMIN_HR, userId: SEED_USERS.ALICE, role: 'owner' },
      { orgNodeId: ORG.ADMIN_HR, userId: SEED_USERS.BOB, role: 'editor' },
    ];
    const nodesWithChild: OrgNodeAclInputNode[] = [
      ...DEMO_NODES,
      { id: 'a0000000-0000-4000-8000-000000000321', parentId: ORG.ADMIN_HR, name: '招聘流程', createdBy: SEED_USERS.ALICE },
    ];

    const bobMap = resolveOrgNodeAccessMap({
      nodes: nodesWithChild,
      aclRows: elevatedAcl,
      userId: SEED_USERS.BOB,
      userFallbackRole: 'viewer',
    });

    expect(bobMap.get(ORG.ADMIN)?.myRole).toBe('viewer');
    expect(bobMap.get(ORG.ADMIN)?.canUpload).toBe(false);

    const hr = bobMap.get(ORG.ADMIN_HR)!;
    expect(hr.myRole).toBe('editor');
    expect(hr.canUpload).toBe(true);
    expect(hr.roleInherited).toBe(false);

    const recruiting = bobMap.get('a0000000-0000-4000-8000-000000000321')!;
    expect(recruiting.myRole).toBe('editor');
    expect(recruiting.canUpload).toBe(true);
    expect(recruiting.roleInherited).toBe(true);
    expect(recruiting.inheritedFromId).toBe(ORG.ADMIN_HR);
    expect(recruiting.inheritedFromName).toBe('人事行政组');
  });

  it('isolates traverse-only ancestors with zero write/upload capability and zero direct doc leakage', () => {
    // Carol is NOT in 综合管理部 (hidden root), NOT in 财务与预算组,
    // but granted editor on a deep descendant folder 年度审计资料.
    const aclRows: OrgNodeAclInputRow[] = [
      ...DEMO_ACL_ROWS,
      { orgNodeId: ORG.ADMIN_FIN_AUDIT, userId: SEED_USERS.ALICE, role: 'owner' },
      { orgNodeId: ORG.ADMIN_FIN_AUDIT, userId: SEED_USERS.CAROL, role: 'editor' },
    ];

    const carolMap = resolveOrgNodeAccessMap({
      nodes: DEMO_NODES,
      aclRows,
      userId: SEED_USERS.CAROL,
      userFallbackRole: 'commenter',
    });

    // Ancestors 综合管理部 and 财务与预算组 MUST be visible ONLY as traverse-only breadcrumbs
    for (const ancestorId of [ORG.ADMIN, ORG.ADMIN_FIN]) {
      const a = carolMap.get(ancestorId)!;
      expect(a.visible).toBe(true);
      expect(a.isTraverseOnly).toBe(true);
      expect(a.myRole).toBeNull();
      expect(a.canWrite).toBe(false);
      expect(a.canUpload).toBe(false);
      expect(a.canManage).toBe(false);
      expect(a.roleInherited).toBe(false);
      expect(a.inheritedFromId).toBeNull();
    }

    // Sibling 人事行政组 stays completely hidden!
    expect(carolMap.get(ORG.ADMIN_HR)?.visible).toBe(false);
    expect(carolMap.get(ORG.ADMIN_HR)?.myRole).toBeNull();

    // Target descendant 年度审计资料 is fully editable by Carol
    const target = carolMap.get(ORG.ADMIN_FIN_AUDIT)!;
    expect(target.visible).toBe(true);
    expect(target.isTraverseOnly).toBe(false);
    expect(target.myRole).toBe('editor');
    expect(target.canWrite).toBe(true);
    expect(target.canUpload).toBe(true);
    expect(target.canManage).toBe(false);

    // Zero doc leakage check: docs residing directly inside traverse-only ancestors have no explicit folder role
    const explicitPermittedFolders = new Set(
      Array.from(carolMap.values())
        .filter((x) => x.aclScopeNodeId !== null && x.myRole !== null)
        .map((x) => x.nodeId),
    );
    expect(explicitPermittedFolders.has(ORG.ADMIN)).toBe(false);
    expect(explicitPermittedFolders.has(ORG.ADMIN_FIN)).toBe(false);
    expect(explicitPermittedFolders.has(ORG.ADMIN_HR)).toBe(false);
    expect(explicitPermittedFolders.has(ORG.ADMIN_FIN_AUDIT)).toBe(true);

    // Also verify accessibleDocFolderIds surfaces restricted folders ONLY as traverse-only (non-writable)
    const daveWithSingleSharedDoc = resolveOrgNodeAccessMap({
      nodes: DEMO_NODES,
      aclRows: DEMO_ACL_ROWS,
      userId: SEED_USERS.DAVE,
      userFallbackRole: 'viewer',
      accessibleDocFolderIds: [ORG.ADMIN_FIN],
    });
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN)?.visible).toBe(true);
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN)?.isTraverseOnly).toBe(true);
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN_FIN)?.visible).toBe(true);
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN_FIN)?.isTraverseOnly).toBe(true);
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN_FIN)?.canUpload).toBe(false);
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN_HR)?.visible).toBe(false);
    expect(daveWithSingleSharedDoc.get(ORG.ADMIN_FIN_AUDIT)?.visible).toBe(false);
  });

  it('applies backward-compatible legacy fallback ONLY when no org_node_acl rows exist on [node ... root]', () => {
    const legacyNodes: OrgNodeAclInputNode[] = [
      { id: ORG.IT, parentId: null, name: '信息部', createdBy: SEED_USERS.ALICE },
      { id: ORG.IT_SW, parentId: ORG.IT, name: '软件组', createdBy: SEED_USERS.BOB },
      { id: ORG.RD, parentId: null, name: '产品研发中心', createdBy: SEED_USERS.ALICE },
    ];

    // 1. Completely empty org_node_acl -> creator gets owner, others get userFallbackRole
    const bobLegacy = resolveOrgNodeAccessMap({
      nodes: legacyNodes,
      aclRows: [],
      userId: SEED_USERS.BOB,
      userFallbackRole: 'viewer',
    });
    expect(bobLegacy.get(ORG.IT)?.myRole).toBe('viewer');
    expect(bobLegacy.get(ORG.IT)?.canUpload).toBe(false);
    expect(bobLegacy.get(ORG.IT)?.aclScopeNodeId).toBeNull();
    // Bob created ORG.IT_SW -> owner via createdBy
    expect(bobLegacy.get(ORG.IT_SW)?.myRole).toBe('owner');
    expect(bobLegacy.get(ORG.IT_SW)?.canManage).toBe(true);
    expect(bobLegacy.get(ORG.IT_SW)?.canUpload).toBe(true);

    // 2. Null fallback hides non-created legacy nodes cleanly
    const strangerLegacy = resolveOrgNodeAccessMap({
      nodes: legacyNodes,
      aclRows: [],
      userId: '55555555-5555-4555-8555-555555555555',
      userFallbackRole: null,
    });
    expect(strangerLegacy.get(ORG.IT)?.visible).toBe(false);
    expect(strangerLegacy.get(ORG.RD)?.visible).toBe(false);

    // 3. Mixed tree: RD has explicit ACL (excluding Bob), IT has no ACL -> fallback applies ONLY to IT
    const mixedAcl: OrgNodeAclInputRow[] = [
      { orgNodeId: ORG.RD, userId: SEED_USERS.ALICE, role: 'owner' },
    ];
    const bobMixed = resolveOrgNodeAccessMap({
      nodes: legacyNodes,
      aclRows: mixedAcl,
      userId: SEED_USERS.BOB,
      userFallbackRole: 'editor',
    });
    expect(bobMixed.get(ORG.IT)?.myRole).toBe('editor');
    expect(bobMixed.get(ORG.IT)?.canUpload).toBe(true);
    expect(bobMixed.get(ORG.RD)?.visible).toBe(false);
    expect(bobMixed.get(ORG.RD)?.myRole).toBeNull();
  });

  it('derives canWrite, canUpload, and canManage accurately for all 4 roles', () => {
    const expectations: Array<{
      userId: string;
      role: DocRole;
      canWrite: boolean;
      canUpload: boolean;
      canManage: boolean;
    }> = [
      { userId: SEED_USERS.ALICE, role: 'owner', canWrite: true, canUpload: true, canManage: true },
      { userId: SEED_USERS.BOB, role: 'editor', canWrite: true, canUpload: true, canManage: false },
      { userId: SEED_USERS.CAROL, role: 'commenter', canWrite: false, canUpload: false, canManage: false },
      { userId: SEED_USERS.DAVE, role: 'viewer', canWrite: false, canUpload: false, canManage: false },
    ];

    for (const tc of expectations) {
      const map = resolveOrgNodeAccessMap({
        nodes: DEMO_NODES,
        aclRows: DEMO_ACL_ROWS,
        userId: tc.userId,
        userFallbackRole: null,
      });
      const access = map.get(ORG.IT_SW_ARCH)!;
      expect(access.myRole).toBe(tc.role);
      expect(access.visible).toBe(true);
      expect(access.isTraverseOnly).toBe(false);
      expect(access.canWrite).toBe(tc.canWrite);
      expect(access.canUpload).toBe(tc.canUpload);
      expect(access.canManage).toBe(tc.canManage);
    }
  });

  it('guards against corrupt parent cycles and dangling parent links without hanging', () => {
    const corruptNodes: OrgNodeAclInputNode[] = [
      // Self-cycle
      { id: 'c0000000-0000-4000-8000-000000000001', parentId: 'c0000000-0000-4000-8000-000000000001', name: 'SelfLoop', createdBy: SEED_USERS.ALICE },
      // 3-node cycle where node 3 has ACL
      { id: 'c0000000-0000-4000-8000-000000000002', parentId: 'c0000000-0000-4000-8000-000000000004', name: 'CycleA', createdBy: SEED_USERS.ALICE },
      { id: 'c0000000-0000-4000-8000-000000000003', parentId: 'c0000000-0000-4000-8000-000000000002', name: 'CycleB', createdBy: SEED_USERS.ALICE },
      { id: 'c0000000-0000-4000-8000-000000000004', parentId: 'c0000000-0000-4000-8000-000000000003', name: 'CycleC', createdBy: SEED_USERS.ALICE },
      // Dangling parent reference
      { id: 'c0000000-0000-4000-8000-000000000005', parentId: 'ffffffff-ffff-4fff-8fff-ffffffffffff', name: 'Orphan', createdBy: SEED_USERS.ALICE },
    ];
    const aclRows: OrgNodeAclInputRow[] = [
      { orgNodeId: 'c0000000-0000-4000-8000-000000000004', userId: SEED_USERS.BOB, role: 'editor' },
    ];

    const bobMap = resolveOrgNodeAccessMap({
      nodes: corruptNodes,
      aclRows,
      userId: SEED_USERS.BOB,
      userFallbackRole: 'viewer',
    });

    expect(bobMap.get('c0000000-0000-4000-8000-000000000001')?.myRole).toBe('viewer');
    expect(bobMap.get('c0000000-0000-4000-8000-000000000002')?.myRole).toBe('editor');
    expect(bobMap.get('c0000000-0000-4000-8000-000000000003')?.myRole).toBe('editor');
    expect(bobMap.get('c0000000-0000-4000-8000-000000000004')?.myRole).toBe('editor');
    expect(bobMap.get('c0000000-0000-4000-8000-000000000005')?.myRole).toBe('viewer');

    // resolveFolderAclScopeEntries must also terminate safely on cycles
    const scopeSelf = resolveFolderAclScopeEntries({
      nodeId: 'c0000000-0000-4000-8000-000000000001',
      nodes: corruptNodes,
      aclRows,
    });
    expect(scopeSelf.scopeNodeId).toBeNull();
    expect(scopeSelf.entries).toEqual([]);

    const scopeCycle = resolveFolderAclScopeEntries({
      nodeId: 'c0000000-0000-4000-8000-000000000003',
      nodes: corruptNodes,
      aclRows,
    });
    expect(scopeCycle.scopeNodeId).toBe('c0000000-0000-4000-8000-000000000004');
    expect(scopeCycle.inherited).toBe(true);
    expect(scopeCycle.entries).toEqual([{ userId: SEED_USERS.BOB, role: 'editor' }]);
  });

  it('enforces last-owner protection and self-revoke invariants on folder ACL mutations', () => {
    const singleOwnerEntries: Array<{ userId: string; role: DocRole }> = [
      { userId: SEED_USERS.ALICE, role: 'owner' },
      { userId: SEED_USERS.BOB, role: 'editor' },
    ];

    // Cannot demote the last owner to editor/commenter/viewer
    for (const lowerRole of ['editor', 'commenter', 'viewer'] as const) {
      const res = validateOrgNodeAclUpsert({
        currentEntries: singleOwnerEntries,
        targetUserId: SEED_USERS.ALICE,
        nextRole: lowerRole,
      });
      expect(res.ok).toBe(false);
      if (!res.ok) expect(res.code).toBe('LAST_OWNER_DEMOTION');
    }

    // Re-affirming owner as owner is allowed
    expect(
      validateOrgNodeAclUpsert({
        currentEntries: singleOwnerEntries,
        targetUserId: SEED_USERS.ALICE,
        nextRole: 'owner',
      }),
    ).toEqual({ ok: true });

    // Promoting Bob to owner is allowed
    expect(
      validateOrgNodeAclUpsert({
        currentEntries: singleOwnerEntries,
        targetUserId: SEED_USERS.BOB,
        nextRole: 'owner',
      }),
    ).toEqual({ ok: true });

    // Self-revoke MUST be blocked even when multiple owners exist
    const twoOwnerEntries: Array<{ userId: string; role: DocRole }> = [
      { userId: SEED_USERS.ALICE, role: 'owner' },
      { userId: SEED_USERS.BOB, role: 'owner' },
      { userId: SEED_USERS.CAROL, role: 'commenter' },
    ];
    const selfRevoke = validateOrgNodeAclDelete({
      currentEntries: twoOwnerEntries,
      actorUserId: SEED_USERS.ALICE,
      targetUserId: SEED_USERS.ALICE,
    });
    expect(selfRevoke.ok).toBe(false);
    if (!selfRevoke.ok) expect(selfRevoke.code).toBe('SELF_REVOKE');

    // Removing last owner by another actor MUST be blocked
    const lastOwnerDelete = validateOrgNodeAclDelete({
      currentEntries: singleOwnerEntries,
      actorUserId: SEED_USERS.BOB,
      targetUserId: SEED_USERS.ALICE,
    });
    expect(lastOwnerDelete.ok).toBe(false);
    if (!lastOwnerDelete.ok) expect(lastOwnerDelete.code).toBe('LAST_OWNER_REMOVAL');

    // Removing a second owner by another owner IS allowed
    expect(
      validateOrgNodeAclDelete({
        currentEntries: twoOwnerEntries,
        actorUserId: SEED_USERS.ALICE,
        targetUserId: SEED_USERS.BOB,
      }),
    ).toEqual({ ok: true });

    // Demoting one owner when >= 2 owners exist IS allowed
    expect(
      validateOrgNodeAclUpsert({
        currentEntries: twoOwnerEntries,
        targetUserId: SEED_USERS.ALICE,
        nextRole: 'editor',
      }),
    ).toEqual({ ok: true });

    // Removing a non-owner member IS allowed
    expect(
      validateOrgNodeAclDelete({
        currentEntries: singleOwnerEntries,
        actorUserId: SEED_USERS.ALICE,
        targetUserId: SEED_USERS.BOB,
      }),
    ).toEqual({ ok: true });
  });
});
