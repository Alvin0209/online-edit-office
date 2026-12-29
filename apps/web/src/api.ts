import type { DocRole, DocType, ImportWarning, OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';
import {
  ApiError,
  type AclEntry,
  type AiAgentStreamCallbacks,
  type AiListModelsResponse,
  type AiProposeRequest,
  type AiProposeResponse,
  type AiProviderConfig,
  type AiStatusResponse,
  type AiTestConnectionResponse,
  type AiUsageMetrics,
  type CollabTokenResponse,
  type DocListItem,
  type DocMoveResponse,
  type McpAuditLogItem,
  type McpCreateTokenResponse,
  type McpTokenItem,
  type McpToolsCatalogResponse,
  type MoveConflictPayload,
  type OpenDocResponse,
  type OrgNodeAclResponse,
  type OrgNodesListResponse,
  type PrintCapabilitiesResponse,
  type PrintPdfRequest,
  type SheetAgentRequest,
  type SheetAgentResponse,
  type SheetAgentTraceStep,
  type SnapshotListItem,
  type SnapshotPayloadResponse,
  type WorkspaceStreamEvent,
  type WorkspaceUser,
} from './apiTypes';
import {
  IS_DEMO_MODE,
  demoApi,
  demoSubscribeWorkspaceEvents,
} from './demo/localDemoBackend';
import { consumeSheetAgentStream } from './aiAgentStream';

export * from './apiTypes';

const API_BASE = '';

export function subscribeWorkspaceEvents(onEvent: (ev: WorkspaceStreamEvent) => void): () => void {
  if (IS_DEMO_MODE) return demoSubscribeWorkspaceEvents(onEvent);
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
  timeoutMs?: number,
): Promise<T> {
  const headers: Record<string, string> = {
    'X-User-Id': userId,
    ...((init?.headers as Record<string, string> | undefined) ?? {}),
  };
  if (init?.body !== undefined && !headers['Content-Type']) {
    headers['Content-Type'] = 'application/json';
  }
  // Model discovery and connection probes can otherwise leave the assistant
  // stuck forever when a configured gateway is unreachable. Keep the caller's
  // abort signal authoritative while adding an opt-in deadline for short AI
  // control-plane requests.
  let timeoutId: ReturnType<typeof setTimeout> | undefined;
  let timeoutController: AbortController | undefined;
  let removeAbortListener: (() => void) | undefined;
  let timedOut = false;
  let requestSignal = init?.signal;
  if (timeoutMs && timeoutMs > 0 && typeof AbortController !== 'undefined') {
    timeoutController = new AbortController();
    const callerSignal = init?.signal;
    if (callerSignal?.aborted) {
      timeoutController.abort();
    } else if (callerSignal) {
      const forwardAbort = () => timeoutController?.abort();
      callerSignal.addEventListener('abort', forwardAbort, { once: true });
      removeAbortListener = () => callerSignal.removeEventListener('abort', forwardAbort);
    }
    timeoutId = setTimeout(() => {
      timedOut = true;
      timeoutController?.abort();
    }, timeoutMs);
    requestSignal = timeoutController.signal;
  }

  try {
    const res = await fetch(`${API_BASE}${path}`, {
      ...init,
      headers,
      signal: requestSignal,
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
  } catch (err) {
    if (timedOut && !init?.signal?.aborted) {
      throw new ApiError('AI 服务请求超时，请检查模型地址、代理或网络连接', 408);
    }
    throw err;
  } finally {
    if (timeoutId) clearTimeout(timeoutId);
    removeAbortListener?.();
  }
}

const liveApi = {
  listUsers: async (): Promise<{ users: WorkspaceUser[] }> => {
    const res = await fetch(`${API_BASE}/api/users`);
    if (!res.ok) {
      const text = await res.text();
      let detail = text;
      try {
        const parsed = JSON.parse(text) as { message?: string };
        if (parsed?.message) detail = parsed.message;
      } catch {
        // keep raw text
      }
      throw new ApiError(detail || `无法连接服务（状态码 ${res.status}）`, res.status);
    }
    const data = (await res.json()) as { users?: WorkspaceUser[] };
    return { users: Array.isArray(data?.users) ? data.users : [] };
  },

  listOrgNodes: (userId: string) =>
    request<OrgNodesListResponse>('/api/org-nodes', userId),

  listOrgNodeAcl: (userId: string, nodeId: string) =>
    request<OrgNodeAclResponse>(`/api/org-nodes/${nodeId}/acl`, userId),

  updateOrgNodeAcl: (
    userId: string,
    nodeId: string,
    targetUserId: string,
    role: DocRole,
    opts?: { applyToDocs?: boolean },
  ) =>
    request<{ ok: boolean; updatedDocCount?: number }>(`/api/org-nodes/${nodeId}/acl`, userId, {
      method: 'PUT',
      body: JSON.stringify({
        userId: targetUserId,
        role,
        ...(opts?.applyToDocs !== undefined ? { applyToDocs: opts.applyToDocs } : {}),
      }),
    }),

  revokeOrgNodeAcl: (userId: string, nodeId: string, targetUserId: string) =>
    request<{ ok: boolean }>(`/api/org-nodes/${nodeId}/acl/${targetUserId}`, userId, {
      method: 'DELETE',
    }),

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
      importWarnings?: ImportWarning[];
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
      importWarnings?: ImportWarning[];
    }>('/api/docs/import', userId, { method: 'POST', body: JSON.stringify(body) }),

  importDocumentFile: (
    userId: string,
    file: File,
    opts?: {
      title?: string;
      docType?: DocType;
      parentFolderId?: string | null;
    },
    onProgress?: (pct: number, phase: 'uploading' | 'parsing') => void,
  ): Promise<{
    id: string;
    docType: DocType;
    title: string;
    docEpoch: number;
    versionNo: number;
    parentFolderId: string | null;
    importSummary?: string;
    importWarnings?: ImportWarning[];
  }> =>
    new Promise((resolve, reject) => {
      const xhr = new XMLHttpRequest();
      xhr.open('POST', `${API_BASE}/api/docs/import-raw`, true);
      xhr.setRequestHeader('X-User-Id', userId);
      xhr.setRequestHeader('Content-Type', 'application/octet-stream');
      xhr.setRequestHeader('X-File-Name', encodeURIComponent(file.name));
      if (opts?.title?.trim()) {
        xhr.setRequestHeader('X-Title', encodeURIComponent(opts.title.trim()));
      }
      if (opts?.docType) {
        xhr.setRequestHeader('X-Doc-Type', opts.docType);
      }
      if (opts?.parentFolderId) {
        xhr.setRequestHeader('X-Org-Node-Id', opts.parentFolderId);
      }

      xhr.upload.onprogress = (ev) => {
        if (!ev.lengthComputable || ev.total <= 0) return;
        const pct = Math.max(1, Math.min(92, Math.round((ev.loaded / ev.total) * 92)));
        onProgress?.(pct, 'uploading');
      };
      xhr.upload.onload = () => {
        onProgress?.(95, 'parsing');
      };

      xhr.onerror = () => {
        reject(new ApiError('上传文件时网络连接中断，请检查网络后重试', 0));
      };
      xhr.onabort = () => {
        reject(new ApiError('文件上传已取消', 0));
      };
      xhr.onload = () => {
        const text = xhr.responseText ?? '';
        let parsed: any = null;
        try {
          parsed = text ? JSON.parse(text) : null;
        } catch {
          // non-JSON error
        }
        if (xhr.status >= 200 && xhr.status < 300 && parsed) {
          onProgress?.(100, 'parsing');
          resolve(parsed);
          return;
        }
        const detail = parsed?.message || text || `文件导入失败（状态码 ${xhr.status}）`;
        reject(new ApiError(detail, xhr.status || 500, parsed ?? undefined));
      };

      xhr.send(file);
    }),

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

  moveDoc: (
    userId: string,
    docId: string,
    parentFolderId: string | null,
    expectedParentFolderId?: string | null,
  ) =>
    request<DocMoveResponse>(`/api/docs/${docId}/move`, userId, {
      method: 'POST',
      body: JSON.stringify({
        parentFolderId,
        ...(expectedParentFolderId !== undefined ? { expectedParentFolderId } : {}),
      }),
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
    request<{
      ok: boolean;
      newEpoch: number;
      versionNo: number;
      importSummary: string;
      importWarnings?: ImportWarning[];
    }>(`/api/docs/${docId}/replace-ppt`, userId, {
      method: 'POST',
      body: JSON.stringify({ fileName, fileBase64, title }),
    }),

  replaceDocFile: (
    userId: string,
    docId: string,
    body: { fileName: string; fileBase64: string; title?: string },
  ) =>
    request<{
      ok: boolean;
      newEpoch: number;
      versionNo: number;
      importSummary: string;
      importWarnings?: ImportWarning[];
    }>(`/api/docs/${docId}/replace-doc`, userId, { method: 'POST', body: JSON.stringify(body) }),

  replaceSheetFile: (
    userId: string,
    docId: string,
    body: { fileName: string; fileBase64: string; title?: string },
  ) =>
    request<{
      ok: boolean;
      newEpoch: number;
      versionNo: number;
      importSummary: string;
      importWarnings?: ImportWarning[];
    }>(`/api/docs/${docId}/replace-sheet`, userId, { method: 'POST', body: JSON.stringify(body) }),

  refreshCollabToken: (userId: string, docId: string) =>
    request<CollabTokenResponse>(`/api/docs/${docId}/collab-token`, userId, {
      method: 'POST',
      body: '{}',
    }),

  downloadSourceFile: async (
    userId: string,
    docId: string,
    fallbackName: string,
  ): Promise<void> => {
    const res = await fetch(`${API_BASE}/api/docs/${docId}/source-file`, {
      headers: { 'X-User-Id': userId },
    });
    if (!res.ok) {
      const text = await res.text();
      let detail = text;
      try {
        const parsed = JSON.parse(text) as { message?: string };
        if (parsed?.message) detail = parsed.message;
      } catch {
        // ignore
      }
      throw new ApiError(detail || `下载导入原件失败（状态码 ${res.status}）`, res.status);
    }
    const blob = await res.blob();
    const cd = res.headers.get('Content-Disposition') ?? '';
    const match = /filename\*=UTF-8''([^;]+)/i.exec(cd);
    const fileName = match ? decodeURIComponent(match[1]) : fallbackName;
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
  },

  fetchSourceFileBytes: async (userId: string, docId: string): Promise<Uint8Array> => {
    const res = await fetch(`${API_BASE}/api/docs/${docId}/source-file`, {
      headers: { 'X-User-Id': userId },
    });
    if (!res.ok) {
      throw new ApiError(`读取导入原件失败（状态码 ${res.status}）`, res.status);
    }
    return new Uint8Array(await res.arrayBuffer());
  },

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

  revokeAcl: (userId: string, docId: string, targetUserId: string) =>
    request<{ ok: boolean }>(`/api/docs/${docId}/acl/${targetUserId}`, userId, {
      method: 'DELETE',
    }),

  getAiStatus: async (): Promise<AiStatusResponse> => {
    const res = await fetch(`${API_BASE}/api/ai/status`);
    if (!res.ok) {
      return { enabled: false, localOnly: true, providerHost: '', model: '' };
    }
    return (await res.json()) as AiStatusResponse;
  },

  proposeAiTransform: (userId: string, body: AiProposeRequest) =>
    request<AiProposeResponse>('/api/ai/propose', userId, {
      method: 'POST',
      body: JSON.stringify(body),
    }),

  testAiConnection: (userId: string, provider?: Partial<AiProviderConfig>) =>
    request<AiTestConnectionResponse>('/api/ai/test-connection', userId, {
      method: 'POST',
      body: JSON.stringify({ provider }),
    }, 30_000),

  listAiModels: (userId: string, provider?: Partial<AiProviderConfig>) =>
    request<AiListModelsResponse>('/api/ai/models', userId, {
      method: 'POST',
      body: JSON.stringify({ provider }),
    }, 30_000),

  runSheetAgentStream: async (
    userId: string,
    body: SheetAgentRequest,
    callbacksOrOnStep?: ((step: SheetAgentTraceStep) => void) | AiAgentStreamCallbacks,
    signal?: AbortSignal,
  ): Promise<SheetAgentResponse> => {
    const callbacks: AiAgentStreamCallbacks =
      typeof callbacksOrOnStep === 'function'
        ? { onStep: callbacksOrOnStep }
        : callbacksOrOnStep ?? {};

    const fetchController = typeof AbortController !== 'undefined' ? new AbortController() : undefined;
    let removeCallerAbort: (() => void) | undefined;
    let headerTimeoutId: ReturnType<typeof setTimeout> | undefined;
    let headerTimedOut = false;
    if (fetchController && signal) {
      const onAbort = () => fetchController.abort(signal.reason);
      if (signal.aborted) onAbort();
      else {
        signal.addEventListener('abort', onAbort, { once: true });
        removeCallerAbort = () => signal.removeEventListener('abort', onAbort);
      }
    }
    if (fetchController) {
      headerTimeoutId = setTimeout(() => {
        headerTimedOut = true;
        fetchController.abort();
      }, 30_000);
    }
    let res: Response;
    try {
      res = await fetch(`${API_BASE}/api/ai/agent`, {
        signal: fetchController?.signal ?? signal,
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-User-Id': userId,
        },
        body: JSON.stringify({ ...body, stream: true }),
      });
    } catch (error) {
      removeCallerAbort?.();
      if (headerTimedOut && !signal?.aborted) {
        throw new ApiError('AI 助手连接超时，服务端未及时响应', 504, {
          statusCode: 504,
          code: 'AI_REQUEST_TIMEOUT',
          message: 'AI 助手连接超时，服务端未及时响应',
        });
      }
      throw error;
    } finally {
      if (headerTimeoutId !== undefined) clearTimeout(headerTimeoutId);
    }
    if (!res.ok) {
      try {
        const text = await res.text();
        let detail = text;
        let parsedPayload: (MoveConflictPayload & { hint?: string; upstreamStatus?: number }) | undefined;
        try {
          const parsed = JSON.parse(text) as MoveConflictPayload & { hint?: string; upstreamStatus?: number };
          parsedPayload = parsed;
          if (parsed?.message) detail = parsed.message;
        } catch {
          // ignore
        }
        throw new ApiError(detail || `AI 助手调用失败（HTTP ${res.status}）`, res.status, parsedPayload);
      } finally {
        removeCallerAbort?.();
      }
    }

    const contentType = (res.headers.get('content-type') ?? '').toLowerCase();
    if (!contentType.includes('text/event-stream') || !res.body) {
      try {
        const payload = await res.json() as unknown;
        if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
          throw new Error('invalid payload');
        }
        return payload as SheetAgentResponse;
      } catch (error) {
        if (signal?.aborted) throw signal.reason ?? error;
        throw new ApiError('AI 助手返回了损坏的 JSON 响应', 502, {
          statusCode: 502,
          code: 'AI_INVALID_JSON',
          message: 'AI 助手返回了损坏的 JSON 响应',
        });
      } finally {
        removeCallerAbort?.();
      }
    }

    try {
      return await consumeSheetAgentStream(res, callbacks, signal);
    } finally {
      removeCallerAbort?.();
    }
  },

  getMcpToolsCatalog: (userId: string) =>
    request<McpToolsCatalogResponse>('/api/mcp/tools', userId),

  listMcpTokens: (userId: string) =>
    request<{ tokens: McpTokenItem[] }>('/api/mcp/tokens', userId),

  createMcpToken: (
    userId: string,
    body: { name: string; scopes: string[]; expiresInDays?: number | null; allowedOrgNodeIds?: string[] | null },
  ) =>
    request<McpCreateTokenResponse>('/api/mcp/tokens', userId, {
      method: 'POST',
      body: JSON.stringify(body),
    }),

  revokeMcpToken: (userId: string, tokenId: string) =>
    request<{ ok: boolean }>(`/api/mcp/tokens/${tokenId}`, userId, {
      method: 'DELETE',
    }),

  listMcpAudit: (userId: string) =>
    request<{ logs: McpAuditLogItem[] }>('/api/mcp/audit', userId),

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

  getPrintCapabilities: async (): Promise<PrintCapabilitiesResponse> => {
    try {
      const res = await fetch(`${API_BASE}/api/print/capabilities`);
      if (!res.ok) {
        return { serverPdfAvailable: false, engine: 'client-fallback', browserName: null };
      }
      return (await res.json()) as PrintCapabilitiesResponse;
    } catch {
      return { serverPdfAvailable: false, engine: 'client-fallback', browserName: null };
    }
  },

  compilePrintPdf: async (
    userId: string,
    body: PrintPdfRequest,
    signal?: AbortSignal,
  ): Promise<Blob> => {
    const res = await fetch(`${API_BASE}/api/print/pdf`, {
      method: 'POST',
      headers: {
        'X-User-Id': userId,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(body),
      signal,
    });
    if (!res.ok) {
      const text = await res.text();
      let detail = text;
      try {
        const parsed = JSON.parse(text) as { message?: string };
        if (parsed?.message) detail = parsed.message;
      } catch {
        // keep raw text
      }
      throw new ApiError(detail || `生成打印 PDF 失败（状态码 ${res.status}）`, res.status);
    }
    return res.blob();
  },
};

export const api: typeof liveApi = IS_DEMO_MODE ? demoApi : liveApi;
