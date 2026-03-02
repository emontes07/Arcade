import { AGENT_DEPARTMENT_OPTIONS, PROMPT_APP_OPTIONS, dedupeTags } from "../../data/taxonomy";

export type AppSettings = {
  defaultPromptImageUrl: string;
  defaultAgentImageUrl: string;
  departments: string[];
  apps: string[];
  appIcons: Record<string, string>;
};

const DEFAULT_APP_ICONS: Record<string, string> = {
  General: "generic",
  Teams: "teams",
  Outlook: "outlook",
  SharePoint: "sharepoint",
  Word: "word",
  Excel: "excel",
  PowerPoint: "powerpoint",
  OneNote: "onenote",
  Copilot: "copilot",
};

const DEFAULT_SETTINGS: AppSettings = {
  defaultPromptImageUrl: "/prompt-default.png",
  defaultAgentImageUrl: "/default-agent.jpg",
  departments: AGENT_DEPARTMENT_OPTIONS.slice(),
  apps: PROMPT_APP_OPTIONS.slice(),
  appIcons: { ...DEFAULT_APP_ICONS },
};

let cachedSettings: AppSettings = DEFAULT_SETTINGS;

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function parseStringList(input: unknown): string[] {
  if (Array.isArray(input)) {
    return dedupeTags(input.map((item) => String(item ?? "").trim()).filter(Boolean));
  }
  const text = toText(input);
  if (!text) return [];
  if (text.startsWith("[") && text.endsWith("]")) {
    try {
      const parsed = JSON.parse(text) as unknown;
      if (Array.isArray(parsed)) {
        return dedupeTags(parsed.map((item) => String(item ?? "").trim()).filter(Boolean));
      }
    } catch {
      // Fall through.
    }
  }
  return dedupeTags(text.split(/[,\n]+/).map((item) => item.trim()).filter(Boolean));
}

function parseIconMap(input: unknown): Record<string, string> {
  let payload: unknown = input;
  if (typeof input === "string") {
    const text = toText(input);
    if (!text) return {};
    if (text.startsWith("{") && text.endsWith("}")) {
      try {
        payload = JSON.parse(text);
      } catch {
        return {};
      }
    } else {
      return {};
    }
  }

  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    return {};
  }

  const normalized: Record<string, string> = {};
  for (const [appName, iconKeyRaw] of Object.entries(payload as Record<string, unknown>)) {
    const app = toText(appName);
    const iconKey = toText(iconKeyRaw).toLowerCase();
    if (!app || !iconKey) continue;
    normalized[app] = iconKey;
  }
  return normalized;
}

function normalizeIconMap(input: Record<string, string>, apps: string[]): Record<string, string> {
  const merged = { ...DEFAULT_APP_ICONS, ...input };
  const normalized: Record<string, string> = {};
  for (const app of apps) {
    const appName = toText(app);
    if (!appName) continue;
    normalized[appName] = toText(merged[appName]).toLowerCase() || "generic";
  }
  return normalized;
}

export function normalizeAppSettings(input: Partial<AppSettings> | null | undefined): AppSettings {
  const departments = parseStringList(input?.departments);
  const apps = parseStringList(input?.apps);
  const nextApps = apps.length > 0 ? apps : DEFAULT_SETTINGS.apps;
  const appIcons = parseIconMap(input?.appIcons);

  return {
    defaultPromptImageUrl: toText(input?.defaultPromptImageUrl) || DEFAULT_SETTINGS.defaultPromptImageUrl,
    defaultAgentImageUrl: toText(input?.defaultAgentImageUrl) || DEFAULT_SETTINGS.defaultAgentImageUrl,
    departments: departments.length > 0 ? departments : DEFAULT_SETTINGS.departments,
    apps: nextApps,
    appIcons: normalizeIconMap(appIcons, nextApps),
  };
}

export function getDefaultAppSettings(): AppSettings {
  return DEFAULT_SETTINGS;
}

export function getCachedAppSettings(): AppSettings {
  return cachedSettings;
}

export async function fetchAppSettings(): Promise<AppSettings> {
  try {
    const response = await fetch("/api/settings");
    if (!response.ok) {
      return cachedSettings;
    }
    const payload = (await response.json().catch(() => null)) as Partial<AppSettings> | null;
    cachedSettings = normalizeAppSettings(payload);
    return cachedSettings;
  } catch {
    return cachedSettings;
  }
}

export function setCachedAppSettings(settings: Partial<AppSettings>): AppSettings {
  cachedSettings = normalizeAppSettings(settings);
  return cachedSettings;
}
