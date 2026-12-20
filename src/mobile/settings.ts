// Settings for the phone app, kept in the app's private storage on the phone. The
// same functions as src/main/settings.ts, so the shared AI code works unchanged.
import type { AppSettings, AiSettings } from "../shared/types";
import { PROVIDERS } from "../shared/providers";

type StoredSettings = Omit<AppSettings, "ai"> & { ai: Omit<AiSettings, "keys"> };

const SETTINGS_KEY = "asd.settings";
const KEYS_KEY = "asd.apiKeys";
const RECENT_KEY = "asd.recent";

// Keep in step with DEFAULT_SETTINGS in src/main/settings.ts.
export const DEFAULT_SETTINGS: StoredSettings = {
  ai: {
    provider: "anthropic",
    models: Object.fromEntries(PROVIDERS.map((p) => [p.id, p.defaultModel])),
    urls: {},
    freeOnly: false,
  },
  authorName: "",
  autosave: true,
  darkMode: matchMedia?.("(prefers-color-scheme: dark)").matches ?? false,
  spellcheckLanguage: "en-GB",
  defaultTheme: "classic",
  defaultPage: {
    size: "A4",
    orientation: "portrait",
    margins: { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4 },
  },
};

function readJson<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    return raw ? (JSON.parse(raw) as T) : fallback;
  } catch {
    return fallback;
  }
}

function readStored(): StoredSettings {
  const raw = readJson<Partial<StoredSettings>>(SETTINGS_KEY, {});
  return {
    ...DEFAULT_SETTINGS,
    ...raw,
    ai: { ...DEFAULT_SETTINGS.ai, ...(raw.ai ?? {}), models: { ...DEFAULT_SETTINGS.ai.models, ...(raw.ai?.models ?? {}) } },
    defaultPage: { ...DEFAULT_SETTINGS.defaultPage, ...(raw.defaultPage ?? {}) },
  };
}

function readKeys(): Record<string, string> {
  return readJson<Record<string, string>>(KEYS_KEY, {});
}

export async function getSettings(): Promise<AppSettings> {
  const s = readStored();
  const keys = readKeys();
  const has: Record<string, boolean> = {};
  for (const p of PROVIDERS) has[p.id] = !!keys[p.id];
  return { ...s, ai: { ...s.ai, keys: has } };
}

export async function updateSettings(patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> }): Promise<AppSettings> {
  const current = readStored();
  const { keys: _ignored, ...aiPatch } = patch.ai ?? {};
  const next = { ...current, ...patch, ai: { ...current.ai, ...aiPatch } } as StoredSettings;
  localStorage.setItem(SETTINGS_KEY, JSON.stringify(next));
  return getSettings();
}

export async function getApiKey(provider: string): Promise<string | null> {
  return readKeys()[provider] ?? null;
}

/** Keys stay in the app's private storage, which other apps can't read. */
export async function setApiKey(provider: string, key: string | null): Promise<void> {
  const keys = readKeys();
  if (key && key.trim()) keys[provider] = key.trim();
  else delete keys[provider];
  localStorage.setItem(KEYS_KEY, JSON.stringify(keys));
}

export async function getRecent(): Promise<string[]> {
  const list = readJson<unknown>(RECENT_KEY, []);
  return Array.isArray(list) ? list.filter((p): p is string => typeof p === "string").slice(0, 10) : [];
}

export async function addRecent(p: string): Promise<string[]> {
  const list = [p, ...(await getRecent()).filter((x) => x !== p)].slice(0, 10);
  localStorage.setItem(RECENT_KEY, JSON.stringify(list));
  return list;
}
