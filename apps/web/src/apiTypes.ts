import type {
  AiExpertId,
  DocRole,
  DocType,
  ImportWarning,
  OrgNodeAclEntryDto,
  OrgNodeAclResponseDto,
  OrgNodeDto,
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

export type AiProviderProtocol =
  | 'openai'
  | 'openai-responses'
  | 'azure'
  | 'anthropic'
  | 'gemini';

export type AiReasoningEffort = 'low' | 'medium' | 'high';

export interface AiModelPresetInfo {
  id: string;
  label?: string;
  contextWindow: number;
  maxOutputTokens?: number;
  supportsReasoning?: boolean;
  supportsTools?: boolean;
  inputPricePerMTok?: number;
  outputPricePerMTok?: number;
}

export interface AiProviderConfig {
  protocol: AiProviderProtocol;
  baseUrl: string;
  model: string;
  apiKey?: string;
  apiVersion?: string;
  reasoningEffort?: AiReasoningEffort;
  thinkingBudgetTokens?: number;
  maxTokens?: number;
  enablePromptCache?: boolean;
  customHeaders?: Record<string, string>;
}

export interface AiProviderPreset {
  id: string;
  label: string;
  protocol: AiProviderProtocol;
  baseUrl: string;
  defaultModel: string;
  requiresKey: boolean;
  isLocal?: boolean;
  defaultApiVersion?: string;
  hint: string;
  recommendedModels?: AiModelPresetInfo[];
}

export interface AiModelCapabilities {
  isReasoningModel: boolean;
  supportsReasoningEffort: boolean;
  supportsAnthropicThinking: boolean;
  supportsGeminiThinking: boolean;
  useMaxCompletionTokens: boolean;
  omitTemperature: boolean;
  systemRole: 'system' | 'developer';
  minTestTokens: number;
  defaultMaxTokens: number;
  supportsPromptCache: boolean;
  supportsStreamUsage: boolean;
  contextWindow: number;
  inputPricePerMTok?: number;
  outputPricePerMTok?: number;
  cachedInputPricePerMTok?: number;
}

export interface AiUsageMetrics {
  inputTokens: number;
  outputTokens: number;
  reasoningTokens?: number;
  cachedInputTokens?: number;
  cacheCreationTokens?: number;
  totalTokens: number;
  estimatedCostUsd?: number;
  durationMs?: number;
  turns?: number;
  model?: string;
  protocol?: AiProviderProtocol;
}

export interface AiDiscoveredModel {
  id: string;
  label?: string;
  ownedBy?: string;
  contextWindow?: number;
  supportsReasoning?: boolean;
  supportsTools?: boolean;
}

export interface AiListModelsResponse {
  ok: true;
  host: string;
  protocol: AiProviderProtocol;
  source: 'live' | 'preset';
  models: AiDiscoveredModel[];
  note?: string;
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
  capabilities?: AiModelCapabilities;
  usage?: AiUsageMetrics;
}

export interface SheetAgentTraceStep {
  step: number;
  kind: 'tool_call' | 'tool_result' | 'self_fix' | 'final';
  toolName?: string;
  summary: string;
  ok?: boolean;
}

export interface AiAgentStreamCallbacks {
  onStep?: (step: SheetAgentTraceStep) => void;
  onToken?: (delta: string, turn: number) => void;
  onReasoning?: (delta: string, turn: number) => void;
  onUsage?: (usage: AiUsageMetrics) => void;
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
  /** Explicitly selected document/slide text. Sent once and treated as untrusted data. */
  selectionText?: string;
  /** 1-based slide number and selected element id for PPT context. */
  selectedSlide?: { slideIndex: number; elementId: string };
  selectedPdf?: { page: number; x: number; y: number };
  selectionReadOnly?: boolean;
  privacyMode?: 'full' | 'schema_only';
  stream?: boolean;
  provider?: Partial<AiProviderConfig>;
  fallbackProviders?: Array<Partial<AiProviderConfig>>;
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
  reasoning?: string;
  usage?: AiUsageMetrics;
  truncated?: boolean;
  fallbackUsed?: boolean;
  selectionReplacement?: string;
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

export type OrgNodeAclEntry = OrgNodeAclEntryDto;

export type OrgNodeAclResponse = OrgNodeAclResponseDto;

export interface OrgNodesListResponse {
  nodes: OrgNodeDto[];
  allDocCount: number;
  unassignedDocCount: number;
  canCreateRootFolder?: boolean;
  canUploadUnassigned?: boolean;
}

export interface DriveBrowseResponse {
  folder: OrgNodeDto | null;
  currentFolder?: OrgNodeDto | null;
  breadcrumbs: OrgNodeDto[];
  folders: OrgNodeDto[];
  documents: DocListItem[];
  totalCount?: number;
  canCreateFolder?: boolean;
  canUpload?: boolean;
  stats?: {
    folderCount: number;
    documentCount: number;
    totalByteSize: number;
    allDocCount: number;
    unassignedDocCount: number;
    canCreateRootFolder: boolean;
    canUploadUnassigned: boolean;
    canUploadHere: boolean;
  };
}

export interface DocMoveResponse {
  ok: boolean;
  docId?: string;
  parentFolderId: string | null;
  orgPath?: string[];
  updatedAt?: string;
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

export type PrintPaperSize = 'A4' | 'A3' | 'Letter' | 'B5';
export type PrintOrientation = 'portrait' | 'landscape';
export type PrintMarginPreset = 'normal' | 'narrow' | 'wide' | 'none';
export type PrintPageNumberFormat = 'none' | 'simple' | 'of-total';

export interface PrintCapabilitiesResponse {
  serverPdfAvailable: boolean;
  engine: 'chromium-cdp' | 'client-fallback';
  browserName: string | null;
}

export interface PrintPdfRenderOptions {
  paperSize: PrintPaperSize;
  orientation: PrintOrientation;
  margins: PrintMarginPreset;
  scale: number;
  printBackground: boolean;
  showHeaderFooter: boolean;
  headerText?: string;
  footerText?: string;
  pageNumberFormat: PrintPageNumberFormat;
  pageRanges?: string;
  preferCSSPageSize?: boolean;
}

export interface PrintPdfRequest {
  title: string;
  html: string;
  options: PrintPdfRenderOptions;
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
  hint?: string;
  upstreamStatus?: number;
  payload?: MoveConflictPayload;

  constructor(
    message: string,
    statusCode: number,
    payload?: MoveConflictPayload & { hint?: string; upstreamStatus?: number },
  ) {
    super(message);
    this.name = 'ApiError';
    this.statusCode = statusCode;
    this.code = payload?.code;
    this.hint = payload?.hint;
    this.upstreamStatus = payload?.upstreamStatus;
    this.payload = payload;
  }
}

export interface WorkspaceStreamEvent {
  type:
    | 'doc.moved'
    | 'doc.updated'
    | 'doc.created'
    | 'doc.deleted'
    | 'doc.restored'
    | 'org.changed'
    | 'org.acl.changed';
  actorId?: string;
  actorName?: string;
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
