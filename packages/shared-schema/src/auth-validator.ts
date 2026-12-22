import * as Y from 'yjs';
import { type DocRole, type DocType, YDOC_ROOTS } from './types.js';

export interface RoleValidationResult {
  allowed: boolean;
  reason?: string;
  touchedRoots: string[];
}

interface ResolvedRootTarget {
  rootName: string;
  firstSubKey: string | null;
}

const PDF_COMMENTER_ALLOWED_SUBKEYS = new Set<string>(['annotations']);

function idKey(id: Y.ID): string {
  return `${id.client}:${id.clock}`;
}

/**
 * Resolves the top-level Y.Doc root name and first-level map key (e.g. `pdfLayers.annotations`)
 * for an existing shared type inside `currentDoc` in O(depth) time without cloning the document.
 */
function resolveRootFromType(
  doc: Y.Doc,
  type: Y.AbstractType<Y.YEvent<any>>,
): ResolvedRootTarget | null {
  let curr: Y.AbstractType<Y.YEvent<any>> | null = type;
  let childOfRoot: Y.AbstractType<Y.YEvent<any>> | null = null;
  let guard = 0;

  while (curr && curr.parent && guard < 128) {
    guard++;
    const next = curr.parent as Y.AbstractType<Y.YEvent<any>>;
    if (!next.parent) {
      childOfRoot = curr;
    }
    curr = next;
  }
  if (!curr || guard >= 128) return null;

  let rootName: string | null = null;
  for (const [name, rootType] of doc.share.entries()) {
    if (rootType === curr) {
      rootName = name;
      break;
    }
  }
  if (!rootName) return null;

  const firstSubKey = childOfRoot?._item?.parentSub ?? null;
  return { rootName, firstSubKey };
}

/**
 * Looks up an item covering `(client, clock)` in a Yjs StructStore in O(log N) binary search.
 */
function findStructInStore(store: Y.Doc['store'], client: number, clock: number): Y.Item | Y.GC | null {
  const structs = store.clients.get(client);
  if (!structs || structs.length === 0) return null;
  let lo = 0;
  let hi = structs.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >>> 1;
    const st = structs[mid];
    if (clock < st.id.clock) {
      hi = mid - 1;
    } else if (clock >= st.id.clock + st.length) {
      lo = mid + 1;
    } else {
      return st;
    }
  }
  return null;
}

function getClientStateClock(store: Y.Doc['store'], client: number): number {
  const structs = store.clients.get(client);
  if (!structs || structs.length === 0) return 0;
  const last = structs[structs.length - 1];
  return last.id.clock + last.length;
}

/**
 * Resolves the root namespace + first subkey of an incoming `Y.Item` in O(depth),
 * supporting both existing store parents and parents created earlier within the same update.
 * Returns `null` if the parent chain cannot be resolved (e.g. out-of-order / pending struct).
 */
function resolveIncomingItemTarget(
  currentDoc: Y.Doc,
  item: Y.Item,
  batchItemsById: Map<string, Y.Item>,
): ResolvedRootTarget | null {
  let curr: Y.Item | null = item;
  let guard = 0;
  let subKeyFromChild: string | null = item.parentSub ?? null;

  while (curr && guard < 128) {
    guard++;
    const parent = curr.parent;
    if (typeof parent === 'string') {
      return {
        rootName: parent,
        firstSubKey: curr.parentSub ?? subKeyFromChild,
      };
    }
    if (parent instanceof Y.AbstractType) {
      const resolved = resolveRootFromType(currentDoc, parent);
      if (!resolved) return null;
      return {
        rootName: resolved.rootName,
        firstSubKey: resolved.firstSubKey ?? curr.parentSub ?? subKeyFromChild,
      };
    }
    // In Yjs wire updates, items inserted next to an existing neighbor omit `parent`
    // and inherit it from `origin` (left neighbor ID) or `rightOrigin` (right neighbor ID).
    const lookupId: Y.ID | null =
      parent && typeof parent === 'object' && 'client' in parent && 'clock' in parent
        ? (parent as Y.ID)
        : curr.origin ?? curr.rightOrigin ?? null;

    if (lookupId) {
      // Check items created in the same batch first
      const batchRef = batchItemsById.get(idKey(lookupId));
      if (batchRef) {
        subKeyFromChild = curr.parentSub ?? subKeyFromChild;
        curr = batchRef;
        continue;
      }
      // Check existing integrated store in currentDoc
      const storeStruct = findStructInStore(currentDoc.store, lookupId.client, lookupId.clock);
      if (!(storeStruct instanceof Y.Item)) {
        return null;
      }
      const existingParent = storeStruct.parent;
      if (existingParent instanceof Y.AbstractType) {
        const resolved = resolveRootFromType(currentDoc, existingParent);
        if (!resolved) return null;
        return {
          rootName: resolved.rootName,
          firstSubKey: resolved.firstSubKey ?? storeStruct.parentSub ?? subKeyFromChild,
        };
      }
      if (typeof existingParent === 'string') {
        return {
          rootName: existingParent,
          firstSubKey: storeStruct.parentSub ?? subKeyFromChild,
        };
      }
      return null;
    }
    return null;
  }
  return null;
}

function checkTargetAllowedForCommenter(
  target: ResolvedRootTarget,
  docType: DocType,
  allowedRoots: Set<string>,
): string | null {
  if (!allowedRoots.has(target.rootName)) {
    return `Commenter cannot modify root namespace "${target.rootName}"`;
  }
  if (docType === 'pdf' && target.rootName === YDOC_ROOTS.PDF_LAYERS) {
    // Commenters on PDFs may only mutate `pdfLayers.annotations`, not `formFields` or `pageRotations`.
    if (!target.firstSubKey || !PDF_COMMENTER_ALLOWED_SUBKEYS.has(target.firstSubKey)) {
      return `Commenter cannot modify pdfLayers sub-namespace "${target.firstSubKey ?? '(root)'}"`;
    }
  }
  return null;
}

/**
 * Validates whether a Yjs binary update (V1 or V2) is permitted for a given user role.
 * - owner / editor: full write access
 * - viewer: strictly denied
 * - commenter: allowed ONLY on `comments` (and `pdfLayers.annotations` for PDF documents).
 *
 * Security invariants (hardened against pending-struct smuggling & pending-DeleteSet poisoning):
 * - Runs in O(structs * depth + deletedRanges) directly against `currentDoc.store` (no full-doc clone DoS).
 * - Rejects out-of-order structs that would defer into `pendingStructs`.
 * - Rejects `Y.GC` structs and any DeleteSet clock referencing future/non-existent structs (`pendingDs`).
 * - Fails closed on malformed binary payloads or unresolvable parent chains.
 */
export function validateUpdateForRole(
  currentDoc: Y.Doc,
  update: Uint8Array,
  role: DocRole,
  docType: DocType,
  encoding: 'v1' | 'v2' = 'v2',
): RoleValidationResult {
  if (role === 'owner' || role === 'editor') {
    return { allowed: true, touchedRoots: [] };
  }
  if (role === 'viewer') {
    return {
      allowed: false,
      reason: 'Viewer role is strictly read-only',
      touchedRoots: [],
    };
  }

  const allowedRoots = new Set<string>([YDOC_ROOTS.COMMENTS]);
  if (docType === 'pdf') {
    allowedRoots.add(YDOC_ROOTS.PDF_LAYERS);
  }

  let decoded: ReturnType<typeof Y.decodeUpdate>;
  try {
    decoded = encoding === 'v2' ? Y.decodeUpdateV2(update) : Y.decodeUpdate(update);
  } catch {
    return {
      allowed: false,
      reason: 'Malformed CRDT update frame rejected for commenter',
      touchedRoots: [],
    };
  }

  const touchedRoots = new Set<string>();
  const batchItemsById = new Map<string, Y.Item>();
  const expectedNextClockByClient = new Map<number, number>();

  // First pass: check clock continuity (blocks pending-struct smuggling) & index intra-batch items
  for (const struct of decoded.structs) {
    if (!(struct instanceof Y.Item)) {
      return {
        allowed: false,
        reason: 'Non-item CRDT GC structs are not permitted for commenter',
        touchedRoots: Array.from(touchedRoots),
      };
    }

    const client = struct.id.client;
    const baseClock =
      expectedNextClockByClient.get(client) ?? getClientStateClock(currentDoc.store, client);

    // Reject gaps (clock > baseClock) that would park structs in `store.pendingStructs`!
    if (struct.id.clock > baseClock) {
      return {
        allowed: false,
        reason: 'Out-of-order or deferred CRDT structs are not permitted for commenter',
        touchedRoots: Array.from(touchedRoots),
      };
    }

    const nextEnd = struct.id.clock + struct.length;
    if (nextEnd > baseClock) {
      expectedNextClockByClient.set(client, nextEnd);
    }
    batchItemsById.set(idKey(struct.id), struct);
  }

  // Second pass: resolve every incoming item's root namespace & subkey
  for (const struct of decoded.structs) {
    const item = struct as Y.Item;
    const target = resolveIncomingItemTarget(currentDoc, item, batchItemsById);
    if (!target) {
      return {
        allowed: false,
        reason: 'Unresolvable CRDT parent target rejected for commenter',
        touchedRoots: Array.from(touchedRoots),
      };
    }
    touchedRoots.add(target.rootName);
    const denial = checkTargetAllowedForCommenter(target, docType, allowedRoots);
    if (denial) {
      return {
        allowed: false,
        reason: denial,
        touchedRoots: Array.from(touchedRoots),
      };
    }
  }

  // Third pass: inspect every DeleteSet range against integrated store + same-batch items
  // Blocks pending-DeleteSet poisoning (future clocks) & cross-namespace deletes!
  for (const [client, deleteItems] of decoded.ds.clients.entries()) {
    const knownClock =
      expectedNextClockByClient.get(client) ?? getClientStateClock(currentDoc.store, client);

    for (const del of deleteItems) {
      if (del.len <= 0) continue;
      const delEnd = del.clock + del.len;
      if (delEnd > knownClock) {
        return {
          allowed: false,
          reason: 'DeleteSet targeting future or unknown clocks rejected for commenter',
          touchedRoots: Array.from(touchedRoots),
        };
      }

      let cursor = del.clock;
      let stepGuard = 0;
      while (cursor < delEnd && stepGuard < 4096) {
        stepGuard++;
        const storeStruct = findStructInStore(currentDoc.store, client, cursor);
        if (storeStruct instanceof Y.Item) {
          const target = resolveIncomingItemTarget(currentDoc, storeStruct, batchItemsById);
          if (!target) {
            return {
              allowed: false,
              reason: 'DeleteSet targeting unresolvable struct rejected for commenter',
              touchedRoots: Array.from(touchedRoots),
            };
          }
          touchedRoots.add(target.rootName);
          const denial = checkTargetAllowedForCommenter(target, docType, allowedRoots);
          if (denial) {
            return {
              allowed: false,
              reason: denial,
              touchedRoots: Array.from(touchedRoots),
            };
          }
          cursor = Math.max(cursor + 1, storeStruct.id.clock + storeStruct.length);
          continue;
        }

        // Could be deleting an item created within this same update batch
        const batchItem = batchItemsById.get(`${client}:${cursor}`);
        if (batchItem) {
          const target = resolveIncomingItemTarget(currentDoc, batchItem, batchItemsById);
          if (!target) {
            return {
              allowed: false,
              reason: 'DeleteSet targeting unresolvable batch item rejected for commenter',
              touchedRoots: Array.from(touchedRoots),
            };
          }
          touchedRoots.add(target.rootName);
          const denial = checkTargetAllowedForCommenter(target, docType, allowedRoots);
          if (denial) {
            return {
              allowed: false,
              reason: denial,
              touchedRoots: Array.from(touchedRoots),
            };
          }
          cursor = Math.max(cursor + 1, batchItem.id.clock + batchItem.length);
          continue;
        }

        // Existing GC struct (already deleted previously) -> advance safely if within knownClock
        if (storeStruct) {
          cursor = Math.max(cursor + 1, storeStruct.id.clock + storeStruct.length);
          continue;
        }

        return {
          allowed: false,
          reason: 'DeleteSet references missing struct rejected for commenter',
          touchedRoots: Array.from(touchedRoots),
        };
      }
    }
  }

  return { allowed: true, touchedRoots: Array.from(touchedRoots) };
}
