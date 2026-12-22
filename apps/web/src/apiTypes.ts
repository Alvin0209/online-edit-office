import type { DocRole, DocType, ImportWarning } from '@online-office/shared-schema';

export type { ImportWarning };

export interface AiStatusResponse {
  enabled: boolean;
  localOnly: boolean;
  providerHost: string;
  model: string;
}

export interface AiProposeRequest {
  docId: string;
  docType: DocType;
  instruction: string;
  selectionText?: string;
  selectedCells?: Array<{
    row: number;
    col: number;
    v?: string | number | boolean | null;
    f?: string;
  }>;
}

export interface AiProposeResponse {
  mode: 'llm';
  summary: string;
  proposedText?: string;
  proposedCells?: Array<{
    row: number;
    col: number;
    v?: string | number | boolean | null;
    f?: string;
  }>;
}

export interface CollabTokenResponse {
  collabToken: string;
  docEpoch: number;
  role: DocRole;
}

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
