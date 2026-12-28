import type { AiProviderProtocol, AiReasoningEffort } from './apiTypes';

export const LEGACY_BYOK_STORAGE_KEY = 'online_office_ai_byok_config_v1';
export const PROFILES_STORAGE_KEY = 'online_office_ai_profiles_v2';
export const SESSION_KEYS_STORAGE_KEY = 'online_office_ai_session_keys_v2';

export interface SavedAiProfile {
  id: string;
  name: string;
  presetId: string;
  protocol: AiProviderProtocol;
  baseUrl: string;
  model: string;
  apiKey: string;
  apiVersion?: string;
  reasoningEffort?: AiReasoningEffort | '';
  enablePromptCache?: boolean;
  maxTokens?: string;
  customHeadersText?: string;
}

export interface SavedProfilesState {
  version: 2;
  activeProfileId: string;
  fallbackProfileId: string;
  sessionOnlyKeys: boolean;
  profiles: SavedAiProfile[];
}

type Credentials = Pick<SavedAiProfile, 'apiKey' | 'customHeadersText' | 'baseUrl'>;

// Never retain query parameters, URL credentials or fragment tokens in
// session-only profiles or in the conversation's provider identity.
export function publicEndpoint(raw: string): string {
  try {
    const url = new URL(raw);
    if (url.protocol !== 'http:' && url.protocol !== 'https:') return '';
    return url.origin + url.pathname;
  } catch {
    return '';
  }
}

export function readSessionCredentials(): Record<string, Credentials | string> {
  try {
    const stored = JSON.parse(sessionStorage.getItem(SESSION_KEYS_STORAGE_KEY) ?? '{}');
    if (stored && typeof stored === 'object' && !Array.isArray(stored)) return stored;
  } catch {
    // Private browsing can disable session storage.
  }
  return {};
}

export function restoreCredentials(profile: SavedAiProfile, stored?: Credentials | string): Credentials {
  const baseUrl = typeof profile.baseUrl === 'string' ? profile.baseUrl : '';
  // Earlier builds saved a string per profile and kept headers in localStorage.
  if (typeof stored === 'string') {
    return { baseUrl, apiKey: stored, customHeadersText: profile.customHeadersText ?? '' };
  }
  if (
    stored && typeof stored.baseUrl === 'string' &&
    publicEndpoint(stored.baseUrl) === publicEndpoint(baseUrl)
  ) {
    return {
      baseUrl: stored.baseUrl,
      apiKey: typeof stored.apiKey === 'string' ? stored.apiKey : '',
      customHeadersText: typeof stored.customHeadersText === 'string' ? stored.customHeadersText : '',
    };
  }
  return { baseUrl: publicEndpoint(baseUrl), apiKey: '', customHeadersText: '' };
}

// A custom gateway can use any header for authentication, including a header
// without "key" or "token" in its name. Treat the entire field as sensitive.
export function persistProfiles(state: SavedProfilesState): void {
  const persistent = state.sessionOnlyKeys
    ? {
        ...state,
        profiles: state.profiles.map((p) => ({
          ...p, apiKey: '', customHeadersText: '', baseUrl: publicEndpoint(p.baseUrl),
        })),
      }
    : state;

  // Scrub any previously remembered keys even if sessionStorage is blocked.
  try {
    localStorage.setItem(PROFILES_STORAGE_KEY, JSON.stringify(persistent));
    localStorage.removeItem(LEGACY_BYOK_STORAGE_KEY);
  } catch {
    if (state.sessionOnlyKeys) {
      try {
        localStorage.removeItem(PROFILES_STORAGE_KEY);
        localStorage.removeItem(LEGACY_BYOK_STORAGE_KEY);
      } catch {
        // Storage is unavailable.
      }
    }
  }
  try {
    sessionStorage.removeItem(SESSION_KEYS_STORAGE_KEY);
    if (state.sessionOnlyKeys) {
      const credentials = state.profiles.map(({ id, baseUrl, apiKey, customHeadersText }) =>
        [id, { apiKey, customHeadersText, baseUrl }] as const,
      );
      sessionStorage.setItem(SESSION_KEYS_STORAGE_KEY, JSON.stringify(Object.fromEntries(credentials)));
    }
  } catch {
    // Keep credentials in React only for the lifetime of this drawer.
  }
}
