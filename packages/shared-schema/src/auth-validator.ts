import * as Y from 'yjs';
import { type DocRole, type DocType, YDOC_ROOTS } from './types.js';

export interface RoleValidationResult {
  allowed: boolean;
  reason?: string;
  touchedRoots: string[];
}

/**
 * Resolves the top-level Y.Doc root name for any Yjs shared type.
 */
function resolveRootName(doc: Y.Doc, type: Y.AbstractType<Y.YEvent<any>>): string | null {
  let curr: Y.AbstractType<Y.YEvent<any>> | null = type;
  while (curr && curr.parent) {
    curr = curr.parent as Y.AbstractType<Y.YEvent<any>>;
  }
  if (!curr) return null;
  for (const [name, rootType] of doc.share.entries()) {
    if (rootType === curr) {
      return name;
    }
  }
  return null;
}

/**
 * Validates whether a Yjs binary update (V1 or V2) is permitted for a given user role.
 * - owner / editor: full write access
 * - viewer: strictly denied
 * - commenter: allowed ONLY on `comments` (and `pdfLayers` for PDF documents).
 *   Evaluates changes by inspecting changed parent root types in an isolated check.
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

  // Commenter fine-grained namespace validation:
  // Fast O(structs) root check via decoded update first; fallback to shadow doc if nested IDs exist.
  const allowedRoots = new Set<string>([YDOC_ROOTS.COMMENTS]);
  if (docType === 'pdf') {
    allowedRoots.add(YDOC_ROOTS.PDF_LAYERS);
  }

  // Decode update to check whether any struct explicitly targets a forbidden top-level root
  const decoded =
    encoding === 'v2' ? Y.decodeUpdateV2(update) : Y.decodeUpdate(update);

  const touchedRoots = new Set<string>();
  let needsShadowCheck = false;

  for (const struct of decoded.structs) {
    if (struct instanceof Y.Item) {
      if (typeof struct.parent === 'string') {
        touchedRoots.add(struct.parent);
        if (!allowedRoots.has(struct.parent)) {
          return {
            allowed: false,
            reason: `Commenter cannot modify root namespace "${struct.parent}"`,
            touchedRoots: Array.from(touchedRoots),
          };
        }
      } else {
        needsShadowCheck = true;
      }
    }
  }

  if (decoded.ds.clients.size > 0) {
    needsShadowCheck = true;
  }

  if (needsShadowCheck) {
    const shadow = new Y.Doc({ gc: false });
    Y.applyUpdateV2(shadow, Y.encodeStateAsUpdateV2(currentDoc));
    const shadowTouched = new Set<string>();
    const onAfterTx = (tx: Y.Transaction) => {
      tx.changedParentTypes.forEach((_events, parentType) => {
        const rootName = resolveRootName(shadow, parentType);
        if (rootName) shadowTouched.add(rootName);
      });
    };
    shadow.on('afterTransaction', onAfterTx);
    try {
      if (encoding === 'v2') {
        Y.applyUpdateV2(shadow, update, 'role-check');
      } else {
        Y.applyUpdate(shadow, update, 'role-check');
      }
    } finally {
      shadow.off('afterTransaction', onAfterTx);
      shadow.destroy();
    }

    for (const root of shadowTouched) {
      touchedRoots.add(root);
      if (!allowedRoots.has(root)) {
        return {
          allowed: false,
          reason: `Commenter cannot modify root namespace "${root}"`,
          touchedRoots: Array.from(touchedRoots),
        };
      }
    }
  }

  return { allowed: true, touchedRoots: Array.from(touchedRoots) };
}
