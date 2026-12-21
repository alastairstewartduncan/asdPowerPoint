// Settings for the phone app, kept in the app's private storage on the phone. API keys are
// encrypted with a key from Android's keystore. The same functions as src/main/settings.ts,
// so the shared AI code works unchanged.
import type { AppSettings, AiSettings } from "../shared/types";
import { PROVIDERS } from "../shared/providers";
import { Native } from "./native";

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
  defaultTheme: "office",
  defaultSize: "16:9",
  presenterView: true,
  spellcheck: true,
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
  };
}

let keysCache: Record<string, string> | null = null;

async function readKeys(): Promise<Record<string, string>> {
  if (keysCache) return keysCache;
  try {
    const { value } = await Native.loadSecret({ name: KEYS_KEY });
    keysCache = value ? (JSON.parse(value) as Record<string, string>) : {};
  } catch {
    keysCache = {};
  }
  return keysCache;
}

export async function getSettings(): Promise<AppSettings> {
  const s = readStored();
  const keys = await readKeys();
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
  return (await readKeys())[provider] ?? null;
}

export async function setApiKey(provider: string, key: string | null): Promise<void> {
  const keys = { ...(await readKeys()) };
  if (key && key.trim()) keys[provider] = key.trim();
  else delete keys[provider];
  await Native.saveSecret({ name: KEYS_KEY, value: JSON.stringify(keys) });
  keysCache = keys;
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
