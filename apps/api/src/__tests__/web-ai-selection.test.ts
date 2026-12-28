import { afterEach, describe, expect, it, vi } from 'vitest';
import { Doc } from 'yjs';
import { MAX_AI_SELECTION_TEXT, normalizeAiSelection } from '../../../web/src/aiSelection.js';
import {
  captureWordSelection,
  pdfSelectionAnchor,
} from '../../../web/src/aiSelection.js';
import { EditorState, TextSelection } from '@tiptap/pm/state';
import { Schema } from '@tiptap/pm/model';
import { history, undo, undoDepth } from '@tiptap/pm/history';
import {
  LEGACY_BYOK_STORAGE_KEY,
  PROFILES_STORAGE_KEY,
  SESSION_KEYS_STORAGE_KEY,
  persistProfiles,
  publicEndpoint,
  readSessionCredentials,
  restoreCredentials,
  type SavedProfilesState,
} from '../../../web/src/aiProfileStorage.js';
import {
  modelHistory,
  rememberConversation,
  restoreConversation,
  type AssistantTurn,
} from '../../../web/src/components/AssistantConversation.js';

describe('editor AI selections', () => {
  it('preserves newlines and whitespace and rejects oversize UTF-16 input', () => {
    const input = '  第一段\n第二段\n  ';
    expect(normalizeAiSelection(input)).toBe(input);
    expect(normalizeAiSelection('  ')).toBeNull();
    const limit = '🚀'.repeat(MAX_AI_SELECTION_TEXT / 2);
    expect(normalizeAiSelection(limit)).toBe(limit);
    expect(normalizeAiSelection(limit + ' ')).toBeNull();
  });

  it('omits answers that could echo a one-shot selection from every history', () => {
    const normal: AssistantTurn = {
      provider: 'local', expert: 'editor', question: 'Earlier', reply: 'ok', steps: [], status: 'answered',
    };
    const turns = [normal, { ...normal, sensitiveSelection: true, reply: 'secret passage' }];
    const doc = new Doc();
    try {
      rememberConversation(doc, 'file', turns);
      expect(restoreConversation(doc, 'file')).toEqual([normal]);
      expect(modelHistory(turns, normal.provider)).toEqual(modelHistory([normal], normal.provider));
    } finally {
      doc.destroy();
    }
  });

  it('replaces only the captured Word range as literal text and supports undo', () => {
    const schema = new Schema({
      nodes: {
        doc: { content: 'paragraph+' },
        paragraph: { content: 'inline*', group: 'block' },
        text: { group: 'inline' },
        hardBreak: { inline: true, group: 'inline', selectable: false },
      },
    });
    const doc = schema.node('doc', null, [
      schema.node('paragraph', null, [schema.text('alpha beta alpha')]),
    ]);
    let editor!: {
      state: EditorState;
      isDestroyed: boolean;
      isEditable: boolean;
      view: { dispatch(transaction: Parameters<EditorState['apply']>[0]): void };
    };
    const state = EditorState.create({
      schema,
      doc,
      selection: TextSelection.create(doc, 12, 17),
      plugins: [history()],
    });
    editor = {
      state,
      isDestroyed: false,
      isEditable: true,
      view: {
        get state() {
          return editor.state;
        },
        dispatch(transaction) {
          editor.state = editor.state.apply(transaction);
        },
      },
    };
    const captured = captureWordSelection(editor);
    expect(captured.text).toBe('alpha');
    expect(captured.target?.isCurrent()).toBe(true);
    expect(captured.target?.replace('<b>literal</b>')).toBe(true);
    expect(editor.state.doc.textContent).toBe('alpha beta <b>literal</b>');
    expect(captured.target?.isCurrent()).toBe(false);
    expect(captured.target?.replace('again')).toBe(false);
    expect(undoDepth(editor.state)).toBeGreaterThan(0);
    expect(undo(editor.state, (tr) => editor.view.dispatch(tr))).toBe(true);
    expect(editor.state.doc.textContent).toBe('alpha beta alpha');
  });

  it('refuses structural Word selections and clamps valid PDF anchors', () => {
    const schema = new Schema({
      nodes: {
        doc: { content: 'paragraph+' },
        paragraph: { content: 'inline*', group: 'block' },
        text: { group: 'inline' },
      },
    });
    const doc = schema.node('doc', null, [
      schema.node('paragraph', null, [schema.text('one')]),
      schema.node('paragraph', null, [schema.text('two')]),
    ]);
    let editor!: {
      state: EditorState;
      isDestroyed: boolean;
      isEditable: boolean;
      view: { dispatch(transaction: Parameters<EditorState['apply']>[0]): void };
    };
    editor = {
      state: EditorState.create({
        schema,
        doc,
        selection: TextSelection.create(doc, 2, 7),
      }),
      isDestroyed: false,
      isEditable: true,
      view: {
        get state() {
          return editor.state;
        },
        dispatch() {},
      },
    };
    expect(captureWordSelection(editor).target).toBeUndefined();
    expect(pdfSelectionAnchor(0, { x: 0.5, y: 0.5 })).toBeNull();
    expect(pdfSelectionAnchor(2, { x: 2, y: -1 })).toEqual({ page: 2, x: 1, y: 0 });
  });
});

function createStorage() {
  const entries = new Map<string, string>();
  return {
    getItem: (key: string) => entries.get(key) ?? null,
    removeItem: (key: string) => entries.delete(key),
    setItem: (key: string, value: string) => entries.set(key, value),
  };
}

describe('AI profile credential storage', () => {
  const profile = {
    id: 'gateway', presetId: 'custom', protocol: 'openai' as const, name: 'Gateway',
    baseUrl: 'https://client:secret@example.test/v1?tenant=secret#secret',
    apiKey: 'secret-key', model: 'test', customHeadersText: 'X-Internal: secret-tenant',
  };
  const state: SavedProfilesState = {
    version: 2, activeProfileId: profile.id, fallbackProfileId: '', sessionOnlyKeys: true, profiles: [profile],
  };

  afterEach(() => { vi.unstubAllGlobals(); });

  it('keeps all custom headers and URL credentials in this tab only', () => {
    const disk = createStorage();
    const tab = createStorage();
    vi.stubGlobal('localStorage', disk);
    vi.stubGlobal('sessionStorage', tab);
    disk.setItem(LEGACY_BYOK_STORAGE_KEY, 'secret');
    persistProfiles(state);
    const raw = disk.getItem(PROFILES_STORAGE_KEY)!;
    expect(raw).not.toContain('secret');
    expect(raw).not.toContain('X-Internal');
    expect(disk.getItem(LEGACY_BYOK_STORAGE_KEY)).toBeNull();
    const saved = JSON.parse(raw).profiles[0];
    expect(saved.baseUrl).toBe('https://example.test/v1');
    const creds = readSessionCredentials()[profile.id];
    expect({ ...saved, ...restoreCredentials(saved, creds) }).toEqual(profile);
    expect(restoreCredentials({ ...saved, baseUrl: 'https://other.test/' }, creds).apiKey).toBe('');
    tab.removeItem(SESSION_KEYS_STORAGE_KEY);
    expect(restoreCredentials(saved, readSessionCredentials()[profile.id])).toEqual({
      baseUrl: saved.baseUrl, apiKey: '', customHeadersText: '',
    });
  });

  it('scrubs previously persisted keys even if session storage is full', () => {
    const disk = createStorage();
    vi.stubGlobal('localStorage', disk);
    vi.stubGlobal('sessionStorage', { ...createStorage(), setItem: () => { throw new Error('quota'); } });
    persistProfiles({ ...state, sessionOnlyKeys: false });
    expect(disk.getItem(PROFILES_STORAGE_KEY)).toContain('secret-key');
    persistProfiles(state);
    expect(disk.getItem(PROFILES_STORAGE_KEY)).not.toContain('secret');
    expect(publicEndpoint('https://user:secret@')).toBe('');
  });
});
