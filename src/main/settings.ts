// Persistent settings in the user's AppData folder. The Anthropic API key is
// encrypted with Windows DPAPI (Electron safeStorage) and never sent to the renderer.
import { app, safeStorage } from "electron";
import { promises as fs } from "node:fs";
import path from "node:path";
import type { AppSettings, AiSettings } from "../shared/types";

type StoredSettings = Omit<AppSettings, "ai"> & { ai: Omit<AiSettings, "hasApiKey"> };

export const DEFAULT_SETTINGS: StoredSettings = {
  ai: {
    provider: "anthropic",
    anthropicModel: "claude-opus-5-5",
    ollamaUrl: "http://localhost:11434",
    ollamaModel: "",
  },
  authorName: "",
  autosave: true,
  darkMode: false,
  spellcheckLanguage: "en-GB",
  defaultTheme: "classic",
  defaultPage: {
    size: "A4",
    orientation: "portrait",
    margins: { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4 },
  },
};

const settingsFile = () => path.join(app.getPath("userData"), "settings.json");
const keyFile = () => path.join(app.getPath("userData"), "anthropic-key.bin");
const recentFile = () => path.join(app.getPath("userData"), "recent.json");

let cache: StoredSettings | null = null;

async function readStored(): Promise<StoredSettings> {
  if (cache) return cache;
  try {
    const raw = JSON.parse(await fs.readFile(settingsFile(), "utf8"));
    cache = {
      ...DEFAULT_SETTINGS,
      ...raw,
      ai: { ...DEFAULT_SETTINGS.ai, ...(raw.ai ?? {}) },
      defaultPage: { ...DEFAULT_SETTINGS.defaultPage, ...(raw.defaultPage ?? {}) },
    };
  } catch {
    cache = structuredClone(DEFAULT_SETTINGS);
  }
  return cache!;
}

export async function getSettings(): Promise<AppSettings> {
  const s = await readStored();
  return { ...s, ai: { ...s.ai, hasApiKey: (await getApiKey()) !== null } };
}

export async function updateSettings(
  patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> },
): Promise<AppSettings> {
  const current = await readStored();
  const { hasApiKey: _ignored, ...aiPatch } = patch.ai ?? {};
  const next: StoredSettings = {
    ...current,
    ...patch,
    ai: { ...current.ai, ...aiPatch },
  } as StoredSettings;
  cache = next;
  await fs.mkdir(path.dirname(settingsFile()), { recursive: true });
  await fs.writeFile(settingsFile(), JSON.stringify(next, null, 2), "utf8");
  return getSettings();
}

export async function getApiKey(): Promise<string | null> {
  if (process.env.ANTHROPIC_API_KEY) return process.env.ANTHROPIC_API_KEY;
  try {
    const buf = await fs.readFile(keyFile());
    if (!safeStorage.isEncryptionAvailable()) return null;
    return safeStorage.decryptString(buf);
  } catch {
    return null;
  }
}

export async function setApiKey(key: string | null): Promise<void> {
  if (!key) {
    await fs.rm(keyFile(), { force: true });
    return;
  }
  if (!safeStorage.isEncryptionAvailable()) {
    throw new Error("Secure storage is not available on this computer, so the key cannot be saved.");
  }
  await fs.mkdir(path.dirname(keyFile()), { recursive: true });
  await fs.writeFile(keyFile(), safeStorage.encryptString(key.trim()));
}

export async function getRecent(): Promise<string[]> {
  try {
    const list = JSON.parse(await fs.readFile(recentFile(), "utf8"));
    return Array.isArray(list) ? list.filter((p) => typeof p === "string").slice(0, 10) : [];
  } catch {
    return [];
  }
}

export async function addRecent(p: string): Promise<string[]> {
  const list = [p, ...(await getRecent()).filter((x) => x !== p)].slice(0, 10);
  await fs.mkdir(path.dirname(recentFile()), { recursive: true });
  await fs.writeFile(recentFile(), JSON.stringify(list), "utf8");
  if (process.platform === "win32") app.addRecentDocument(p);
  return list;
}
