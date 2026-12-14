import type { DocRole, DocType, OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';

export interface WorkspaceUser {
  id: string;
  email: string;
  name: string;
  avatar_color: string;
}

export interface DocListItem {
  id: string;
  docType: DocType;
  title: string;
  docEpoch: number;
  latestVersionNo: number;
  isStarred: boolean;
  baseAssetId: string | null;
  parentFolderId: string | null;
  orgPath: string[];
  updatedAt: string;
  createdAt: string;
  deletedAt: string | null;
  role: DocRole;
  updatedByName: string;
}

export interface OpenDocResponse {
  document: {
    id: string;
    docType: DocType;
    title: string;
    docEpoch: number;
    latestVersionNo: number;
    isStarred: boolean;
    baseAssetId: string | null;
    parentFolderId: string | null;
    orgPath: string[];
    updatedAt: string;
  };
  role: DocRole;
  user: {
    id: string;
    name: string;
    email: string;
    avatarColor: string;
  };
  collabToken: string;
  collabWsUrl: string;
}

export interface AclEntry {
  userId: string;
  role: DocRole;
  name: string;
  email: string;
  avatarColor: string;
}

export interface SnapshotListItem {
  id: string;
  docEpoch: number;
  versionNo: number;
  snapshotKind: string;
  label: string | null;
  description: string | null;
  plainTextExcerpt: string | null;
  yjsByteSize: number;
  opsCount: number;
  isPinned: boolean;
  restoredFromSnapshotId: string | null;
  createdAt: string;
  createdByName: string | null;
}

export interface SnapshotPayloadResponse {
  snapshot: {
    id: string;
    versionNo: number;
    docEpoch: number;
    label: string | null;
    snapshotKind: string;
    docType: DocType;
    plainTextExcerpt: string | null;
    createdAt: string;
  };
  yjsUpdateV2Base64: string;
}

const API_BASE = '';

export interface MoveConflictPayload {
  statusCode: number;
  code: 'MOVE_CONFLICT' | 'ORG_NODE_DELETED' | string;
  message: string;
  docId?: string;
  docTitle?: string;
  currentParentFolderId?: string | null;
  currentOrgPath?: string[];
  movedById?: string | null;
  movedByName?: string;
  updatedAt?: string;
  conflicts?: Array<{
    docId: string;
    docTitle: string;
    currentParentFolderId: string | null;
    currentOrgPath: string[];
    movedById: string | null;
    movedByName: string;
    updatedAt: string;
  }>;
}

export class ApiError extends Error {
  statusCode: number;
  code?: string;
  payload?: MoveConflictPayload;

  constructor(message: string, statusCode: number, payload?: MoveConflictPayload) {
    super(message);
    this.name = 'ApiError';
    this.statusCode = statusCode;
    this.code = payload?.code;
    this.payload = payload;
  }
}

export interface WorkspaceStreamEvent {
  type: 'doc.moved' | 'doc.updated' | 'doc.created' | 'doc.deleted' | 'doc.restored' | 'org.changed';
  actorId: string;
  actorName: string;
  ts: number;
  docIds?: string[];
  docId?: string;
  docTitles?: string[];
  parentFolderId?: string | null;
  orgPath?: string[];
  nodeId?: string;
  nodeName?: string;
  action?: string;
}

export function subscribeWorkspaceEvents(onEvent: (ev: WorkspaceStreamEvent) => void): () => void {
  if (typeof EventSource === 'undefined') return () => {};
  const es = new EventSource(`${API_BASE}/api/events`);
  const handler = (e: MessageEvent) => {
    try {
      const data = JSON.parse(e.data) as WorkspaceStreamEvent;
      if (data && data.type) onEvent(data);
    } catch {
      // ignore malformed SSE chunk
    }
  };
  es.addEventListener('workspace', handler as EventListener);
  return () => {
    es.removeEventListener('workspace', handler as EventListener);
    es.close();
  };
}

async function request<T>(
  path: string,
  userId: string,
  init?: RequestInit,
): Promise<T> {
  const headers: Record<string, string> = {
    'X-User-Id': userId,
    ...((init?.headers as Record<string, string> | undefined) ?? {}),
  };
  if (init?.body !== undefined && !headers['Content-Type']) {
    headers['Content-Type'] = 'application/json';
  }
  const res = await fetch(`${API_BASE}${path}`, {
    ...init,
    headers,
  });
  if (!res.ok) {
    const text = await res.text();
    let detail = text;
    let parsedPayload: MoveConflictPayload | undefined;
    try {
      const parsed = JSON.parse(text) as MoveConflictPayload;
      parsedPayload = parsed;
      if (parsed?.message) detail = parsed.message;
    } catch {
      // keep raw text
    }
    throw new ApiError(detail || `请求失败（状态码 ${res.status}）`, res.status, parsedPayload);
  }
  return (await res.json()) as T;
}

export const api = {
  listUsers: () =>
    fetch(`${API_BASE}/api/users`).then((r) => r.json() as Promise<{ users: WorkspaceUser[] }>),

  listOrgNodes: (userId: string) =>
    request<{ nodes: OrgNodeDto[]; allDocCount: number; unassignedDocCount: number }>(
      '/api/org-nodes',
      userId,
    ),

  createOrgNode: (
    userId: string,
    body: { name: string; parentId?: string | null; nodeType?: OrgNodeType },
  ) =>
    request<{ node: OrgNodeDto }>('/api/org-nodes', userId, {
      method: 'POST',
      body: JSON.stringify(body),
    }),

  updateOrgNode: (
    userId: string,
    nodeId: string,
    patch: { name?: string; parentId?: string | null; nodeType?: OrgNodeType; sortOrder?: number },
  ) =>
    request<{ ok: boolean; node: OrgNodeDto }>(`/api/org-nodes/${nodeId}`, userId, {
      method: 'PATCH',
      body: JSON.stringify(patch),
    }),

  deleteOrgNode: (userId: string, nodeId: string) =>
    request<{ ok: boolean; movedDocCount: number; fallbackParentId: string | null }>(
      `/api/org-nodes/${nodeId}`,
      userId,
      { method: 'DELETE' },
    ),

  listDocs: (
    userId: string,
    opts?: {
      scope?: 'active' | 'trash';
      docType?: DocType | 'all';
      q?: string;
      starred?: boolean;
      orgNodeId?: string | null;
      includeSubtree?: boolean;
    },
  ) => {
    const params = new URLSearchParams();
    if (opts?.scope) params.set('scope', opts.scope);
    if (opts?.docType && opts.docType !== 'all') params.set('docType', opts.docType);
    if (opts?.q?.trim()) params.set('q', opts.q.trim());
    if (opts?.starred) params.set('starred', 'true');
    if (opts?.orgNodeId) params.set('orgNodeId', opts.orgNodeId);
    if (opts?.includeSubtree === false) params.set('includeSubtree', 'false');
    const qs = params.toString();
    return request<{ user: WorkspaceUser; documents: DocListItem[] }>(
      `/api/docs${qs ? `?${qs}` : ''}`,
      userId,
    );
  },

  createDoc: (
    userId: string,
    body: {
      title: string;
      docType: DocType;
      pdfBase64?: string;
      fileName?: string;
      fileBase64?: string;
      templateId?: string;
      parentFolderId?: string | null;
    },
  ) =>
    request<{
      id: string;
      docType: DocType;
      title: string;
      docEpoch: number;
      versionNo: number;
      parentFolderId: string | null;
      importSummary?: string;
    }>('/api/docs', userId, { method: 'POST', body: JSON.stringify(body) }),

  importFile: (
    userId: string,
    body: {
      fileName: string;
      fileBase64: string;
      title?: string;
      docType?: DocType;
      parentFolderId?: string | null;
    },
  ) =>
    request<{
      id: string;
      docType: DocType;
      title: string;
      docEpoch: number;
      versionNo: number;
      parentFolderId: string | null;
      importSummary?: string;
    }>('/api/docs/import', userId, { method: 'POST', body: JSON.stringify(body) }),

  openDoc: (userId: string, docId: string) =>
    request<OpenDocResponse>(`/api/docs/${docId}/open`, userId),

  updateDoc: (
    userId: string,
    docId: string,
    patch: {
      title?: string;
      isStarred?: boolean;
      parentFolderId?: string | null;
      expectedParentFolderId?: string | null;
      forceMove?: boolean;
    },
  ) =>
    request<{
      ok: boolean;
      title: string;
      isStarred: boolean;
      parentFolderId: string | null;
      orgPath?: string[];
      updatedAt?: string;
    }>(`/api/docs/${docId}`, userId, {
      method: 'PATCH',
      body: JSON.stringify(patch),
    }),

  batchMoveDocs: (
    userId: string,
    docIds: string[],
    parentFolderId: string | null,
    opts?: {
      expectedParentFolders?: Record<string, string | null>;
      forceMove?: boolean;
    },
  ) =>
    request<{
      ok: boolean;
      movedCount: number;
      parentFolderId: string | null;
      orgPath?: string[];
    }>('/api/docs/batch-move', userId, {
      method: 'POST',
      body: JSON.stringify({
        docIds,
        parentFolderId,
        ...(opts?.expectedParentFolders ? { expectedParentFolders: opts.expectedParentFolders } : {}),
        ...(opts?.forceMove ? { forceMove: true } : {}),
      }),
    }),

  deleteDoc: (userId: string, docId: string) =>
    request<{ ok: boolean }>(`/api/docs/${docId}`, userId, { method: 'DELETE' }),

  recoverDoc: (userId: string, docId: string) =>
    request<{ ok: boolean }>(`/api/docs/${docId}/recover`, userId, {
      method: 'POST',
      body: '{}',
    }),

  permanentDeleteDoc: (userId: string, docId: string) =>
    request<{ ok: boolean }>(`/api/docs/${docId}/permanent`, userId, { method: 'DELETE' }),

  duplicateDoc: (userId: string, docId: string) =>
    request<{ id: string; docType: DocType; title: string }>(
      `/api/docs/${docId}/duplicate`,
      userId,
      { method: 'POST', body: '{}' },
    ),

  replacePdfAsset: (userId: string, docId: string, pdfBase64: string, title?: string) =>
    request<{ ok: boolean; baseAssetId: string; byteSize: number }>(
      `/api/docs/${docId}/replace-pdf`,
      userId,
      { method: 'POST', body: JSON.stringify({ pdfBase64, title }) },
    ),

  replacePptAsset: (
    userId: string,
    docId: string,
    fileName: string,
    fileBase64: string,
    title?: string,
  ) =>
    request<{ ok: boolean; newEpoch: number; versionNo: number; importSummary: string }>(
      `/api/docs/${docId}/replace-ppt`,
      userId,
      { method: 'POST', body: JSON.stringify({ fileName, fileBase64, title }) },
    ),

  replaceDocFile: (
    userId: string,
    docId: string,
    body: { fileName: string; fileBase64: string; title?: string },
  ) =>
    request<{ ok: boolean; newEpoch: number; versionNo: number; importSummary: string }>(
      `/api/docs/${docId}/replace-doc`,
      userId,
      { method: 'POST', body: JSON.stringify(body) },
    ),

  uploadImageAsset: (
    userId: string,
    body: { fileName: string; mimeType: string; dataBase64: string },
  ) =>
    request<{ assetId: string; url: string; byteSize: number; mimeType: string }>(
      '/api/assets/upload',
      userId,
      { method: 'POST', body: JSON.stringify(body) },
    ),

  listAcl: (userId: string, docId: string) =>
    request<{ entries: AclEntry[] }>(`/api/docs/${docId}/acl`, userId),

  updateAcl: (userId: string, docId: string, targetUserId: string, role: DocRole) =>
    request<{ ok: boolean }>(`/api/docs/${docId}/acl`, userId, {
      method: 'PUT',
      body: JSON.stringify({ userId: targetUserId, role }),
    }),

  listSnapshots: (userId: string, docId: string) =>
    request<{ snapshots: SnapshotListItem[] }>(`/api/docs/${docId}/snapshots`, userId),

  createNamedSnapshot: (userId: string, docId: string, label: string, description?: string) =>
    request<{ id: string; versionNo: number; label: string; yjsByteSize: number }>(
      `/api/docs/${docId}/snapshots`,
      userId,
      { method: 'POST', body: JSON.stringify({ label, description }) },
    ),

  getSnapshotPayload: (userId: string, docId: string, snapshotId: string) =>
    request<SnapshotPayloadResponse>(
      `/api/docs/${docId}/snapshots/${snapshotId}/payload`,
      userId,
    ),

  restoreSnapshot: (userId: string, docId: string, targetSnapshotId: string) =>
    request<{ ok: boolean; newEpoch: number; versionNo: number; snapshotId: string }>(
      `/api/docs/${docId}/restore`,
      userId,
      { method: 'POST', body: JSON.stringify({ targetSnapshotId }) },
    ),
};
