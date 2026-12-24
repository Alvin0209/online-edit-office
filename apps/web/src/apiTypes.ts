import type {
  AiExpertId,
  DocRole,
  DocType,
  ImportWarning,
  PdfToolOperation,
  SheetBatchApplyResult,
  SheetToolOperation,
  SlideToolOperation,
  WordToolOperation,
  WorkspaceToolAction,
} from '@online-office/shared-schema';

export type {
  AiExpertId,
  ImportWarning,
  PdfToolOperation,
  SheetBatchApplyResult,
  SheetToolOperation,
  SlideToolOperation,
  WordToolOperation,
  WorkspaceToolAction,
};

export type AiProviderProtocol = 'openai' | 'anthropic' | 'gemini';

export interface AiProviderConfig {
  protocol: AiProviderProtocol;
  baseUrl: string;
  model: string;
  apiKey?: string;
}

export interface AiProviderPreset {
  id: string;
  label: string;
  protocol: AiProviderProtocol;
  baseUrl: string;
  defaultModel: string;
  requiresKey: boolean;
  isLocal?: boolean;
  hint: string;
}

export interface AiStatusResponse {
  enabled: boolean;
  localOnly: boolean;
  explicitLocalOnly?: boolean;
  allowClientByok?: boolean;
  protocol?: AiProviderProtocol;
  providerHost: string;
  model: string;
  presets?: AiProviderPreset[];
}

export interface AiTestConnectionResponse {
  ok: boolean;
  host: string;
  protocol: AiProviderProtocol;
  model: string;
  latencyMs: number;
  replyExcerpt: string;
}

export interface SheetAgentTraceStep {
  step: number;
  kind: 'tool_call' | 'tool_result' | 'self_fix' | 'final';
  toolName?: string;
  summary: string;
  ok?: boolean;
}

export type AiMcpTool = 'office_list_org_tree' | 'office_search_docs' | 'office_read_doc';

export interface SheetAgentRequest {
  docId: string;
  expertId?: AiExpertId;
  expertIds?: AiExpertId[];
  enabledMcpTools?: AiMcpTool[];
  docType?: DocType;
  documentTitle?: string;
  instruction: string;
  history?: Array<{ role: 'user' | 'assistant'; content: string }>;
  activeSheetName?: string;
  selectedRangeA1?: string;
  privacyMode?: 'full' | 'schema_only';
  stream?: boolean;
  provider?: Partial<AiProviderConfig>;
  yjsStateV2Base64?: string;
}

export interface SheetAgentResponse {
  ok: true;
  outcome?: 'answer' | 'preview' | 'incomplete';
  docType?: DocType;
  model: string;
  protocol: AiProviderProtocol;
  privacyMode: 'full' | 'schema_only';
  summary: string;
  assistantMessage: string;
  operations: SheetToolOperation[];
  wordOperations?: WordToolOperation[];
  slideOperations?: SlideToolOperation[];
  pdfOperations?: PdfToolOperation[];
  workspaceActions?: WorkspaceToolAction[];
  diffPreview: SheetBatchApplyResult | null;
  summaryLines?: string[];
  isHighRisk?: boolean;
  steps: SheetAgentTraceStep[];
}

export interface McpTokenItem {
  id: string;
  name: string;
  tokenPrefix: string;
  scopes: string[];
  allowedOrgNodeIds: string[] | null;
  expiresAt: string | null;
  lastUsedAt: string | null;
  revokedAt: string | null;
  createdAt: string;
}

export interface McpCreateTokenResponse extends McpTokenItem {
  token: string;
}

export interface McpAuditLogItem {
  id: string;
  tokenId: string | null;
  source: string;
  toolName: string;
  docId: string | null;
  summary: string | null;
  backupSnapshotId: string | null;
  status: string;
  latencyMs: number;
  createdAt: string;
}

export interface McpToolAnnotations {
  title: string;
  readOnlyHint: boolean;
  destructiveHint: boolean;
  idempotentHint: boolean;
  openWorldHint: boolean;
}

export interface McpUserWorkspaceProfile {
  highestRole: DocRole | 'none';
  allowedScopes: string[];
  docRoleCounts: Record<DocRole, number>;
  isBootstrapEmptyWorkspace?: boolean;
}

export interface McpToolsCatalogResponse {
  serverName: string;
  serverVersion: string;
  protocolVersion: string;
  scopes: string[];
  userProfile?: McpUserWorkspaceProfile;
  tools: Array<{
    name: string;
    category: string;
    requiredScope: string;
    description: string;
    annotations?: McpToolAnnotations;
  }>;
  resources: Array<{ uri: string; name: string; description: string; mimeType: string }>;
  prompts: Array<{ name: string; description: string }>;
  externalSystemPrompt?: string;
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
  provider?: Partial<AiProviderConfig>;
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
