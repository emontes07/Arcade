import {
  AGENT_DEPARTMENT_OPTIONS,
  PROMPT_APP_OPTIONS,
  normalizeLabel,
} from "../../data/taxonomy";
import { graphFetch } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";

export type AdminSettingsRecord = {
  defaultPromptImageUrl: string;
  defaultAgentImageUrl: string;
  departments: string[];
  apps: string[];
  appIcons: Record<string, string>;
};

type ProviderMode = "local" | "sharepoint";

const ADMIN_SETTINGS_LIST = "AdminSettings";
const DEFAULT_APP_ICON_MAP: Record<string, string> = {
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
const BUILT_IN_ICON_KEYS = new Set<string>([
  "generic",
  "teams",
  "outlook",
  "sharepoint",
  "word",
  "excel",
  "powerpoint",
  "onenote",
  "copilot",
]);
const DEFAULT_SETTINGS: AdminSettingsRecord = {
  defaultPromptImageUrl: "/prompt-default.png",
  defaultAgentImageUrl: "/default-agent.jpg",
  departments: AGENT_DEPARTMENT_OPTIONS.slice(),
  apps: PROMPT_APP_OPTIONS.slice(),
  appIcons: { ...DEFAULT_APP_ICON_MAP },
};

const ALLOWED_SETTINGS_KEYS = new Set<keyof AdminSettingsRecord>([
  "defaultPromptImageUrl",
  "defaultAgentImageUrl",
  "departments",
  "apps",
  "appIcons",
]);

let localSettingsState: AdminSettingsRecord = {
  ...DEFAULT_SETTINGS,
};

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function dedupeList(values: string[]): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const value of values) {
    const normalized = normalizeLabel(value);
    const key = normalized.toLowerCase();
    if (!normalized || seen.has(key)) continue;
    seen.add(key);
    result.push(normalized);
  }
  return result;
}

function parseStringArray(raw: unknown): string[] {
  if (Array.isArray(raw)) {
    return dedupeList(raw.map((item) => String(item ?? "")));
  }

  const text = toText(raw);
  if (!text) return [];
  if (text.startsWith("[") && text.endsWith("]")) {
    try {
      const parsed = JSON.parse(text) as unknown;
      if (Array.isArray(parsed)) {
        return dedupeList(parsed.map((item) => String(item ?? "")));
      }
    } catch {
      // Fall through.
    }
  }

  return dedupeList(text.split(/[,\n]+/));
}

function parseIconMap(raw: unknown): Record<string, string> {
  let payload: unknown = raw;
  if (typeof raw === "string") {
    const text = raw.trim();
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

  const entries = Object.entries(payload as Record<string, unknown>);
  const normalized: Record<string, string> = {};

  for (const [appName, iconKeyRaw] of entries) {
    const appKey = normalizeLabel(appName);
    const iconSetting = normalizeIconSettingValue(iconKeyRaw);
    if (!appKey || !iconSetting) continue;
    normalized[appKey] = iconSetting;
  }

  return normalized;
}

function normalizeIconMap(input: Record<string, string>, apps: string[]): Record<string, string> {
  const merged: Record<string, string> = {
    ...DEFAULT_APP_ICON_MAP,
    ...input,
  };

  const normalized: Record<string, string> = {};
  for (const app of apps) {
    const appName = normalizeLabel(app);
    if (!appName) continue;
    const iconSetting = normalizeIconSettingValue(merged[appName]);
    normalized[appName] = iconSetting || "generic";
  }
  return normalized;
}

function normalizeIconSettingValue(value: unknown): string {
  const raw = toText(value);
  if (!raw) return "";
  const maybeBuiltIn = raw.toLowerCase();
  if (BUILT_IN_ICON_KEYS.has(maybeBuiltIn)) {
    return maybeBuiltIn;
  }
  return raw;
}

function normalizeSettings(input: Partial<AdminSettingsRecord>): AdminSettingsRecord {
  const departments = parseStringArray(input.departments || []);
  const apps = parseStringArray(input.apps || []);
  const appIcons = parseIconMap(input.appIcons || {});

  return {
    defaultPromptImageUrl: toText(input.defaultPromptImageUrl) || DEFAULT_SETTINGS.defaultPromptImageUrl,
    defaultAgentImageUrl: toText(input.defaultAgentImageUrl) || DEFAULT_SETTINGS.defaultAgentImageUrl,
    departments: departments.length > 0 ? departments : DEFAULT_SETTINGS.departments,
    apps: apps.length > 0 ? apps : DEFAULT_SETTINGS.apps,
    appIcons: normalizeIconMap(appIcons, apps.length > 0 ? apps : DEFAULT_SETTINGS.apps),
  };
}

function serializeSettingValue(key: keyof AdminSettingsRecord, value: string | string[]): string {
  if (key === "departments" || key === "apps") {
    const listValue = Array.isArray(value) ? value : parseStringArray(value);
    return JSON.stringify(dedupeList(listValue));
  }

  if (key === "appIcons") {
    const iconMap = parseIconMap(value);
    return JSON.stringify(iconMap);
  }

  return toText(Array.isArray(value) ? value[0] : value);
}

type AdminListItem = {
  id: string;
  key: string;
  value: string;
};

type IAdminSettingsProvider = {
  getSettings: () => Promise<AdminSettingsRecord>;
  updateSettings: (partial: Partial<AdminSettingsRecord>) => Promise<AdminSettingsRecord>;
};

class LocalAdminSettingsProvider implements IAdminSettingsProvider {
  async getSettings(): Promise<AdminSettingsRecord> {
    return normalizeSettings(localSettingsState);
  }

  async updateSettings(partial: Partial<AdminSettingsRecord>): Promise<AdminSettingsRecord> {
    const keys = Object.keys(partial) as Array<keyof AdminSettingsRecord>;
    for (const key of keys) {
      if (!ALLOWED_SETTINGS_KEYS.has(key)) {
        throw new Error(`Unsupported setting key: ${key}`);
      }
    }

    const next: Partial<AdminSettingsRecord> = {
      ...localSettingsState,
    };
    for (const key of keys) {
      const rawValue = partial[key];
      if (typeof rawValue === "undefined") continue;
      const serialized = serializeSettingValue(key, rawValue as string | string[]);
      if (key === "departments" || key === "apps") {
        next[key] = parseStringArray(serialized);
      } else if (key === "appIcons") {
        next[key] = parseIconMap(serialized);
      } else {
        next[key] = serialized;
      }
    }
    localSettingsState = normalizeSettings(next);
    return localSettingsState;
  }
}

class SharePointAdminSettingsProvider implements IAdminSettingsProvider {
  private async getListContext(): Promise<{ siteId: string; listId: string }> {
    const siteId = await getSiteId();
    const listId = await getListId(ADMIN_SETTINGS_LIST);
    return { siteId, listId };
  }

  private async listItems(): Promise<AdminListItem[]> {
    const { siteId, listId } = await this.getListContext();
    const payload = (await graphFetch(
      `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=500`
    )) as { value?: Array<{ id?: unknown; fields?: Record<string, unknown> | null }> } | null;

    const items = Array.isArray(payload?.value) ? payload.value : [];
    return items
      .map((item) => {
        const fields = (item.fields || {}) as Record<string, unknown>;
        const key = toText(fields.Key) || toText(fields.Title);
        const id = toText(item.id);
        const value = toText(fields.Value);
        if (!id || !key) return null;
        return { id, key, value };
      })
      .filter((item): item is AdminListItem => !!item);
  }

  async getSettings(): Promise<AdminSettingsRecord> {
    const items = await this.listItems();
    const map = new Map<string, string>();
    for (const item of items) {
      map.set(item.key.trim().toLowerCase(), item.value);
    }

    return normalizeSettings({
      defaultPromptImageUrl: map.get("defaultpromptimageurl"),
      defaultAgentImageUrl: map.get("defaultagentimageurl"),
      departments: parseStringArray(map.get("departments")),
      apps: parseStringArray(map.get("apps")),
      appIcons: parseIconMap(map.get("appicons")),
    });
  }

  async updateSettings(partial: Partial<AdminSettingsRecord>): Promise<AdminSettingsRecord> {
    const keys = (Object.keys(partial) as Array<keyof AdminSettingsRecord>)
      .filter((key) => typeof partial[key] !== "undefined");
    if (keys.length === 0) {
      return this.getSettings();
    }

    const items = await this.listItems();
    const { siteId, listId } = await this.getListContext();

    const itemByKey = new Map<string, AdminListItem>();
    for (const item of items) {
      itemByKey.set(item.key.trim().toLowerCase(), item);
    }

    for (const key of keys) {
      if (!ALLOWED_SETTINGS_KEYS.has(key)) {
        throw new Error(`Unsupported setting key: ${key}`);
      }
      const serialized = serializeSettingValue(key, partial[key] as string | string[]);
      const existing = itemByKey.get(key.toLowerCase());
      if (existing) {
        await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(existing.id)}/fields`, {
          method: "PATCH",
          body: JSON.stringify({
            Title: key,
            Key: key,
            Value: serialized,
          }),
        });
      } else {
        await graphFetch(`/sites/${siteId}/lists/${listId}/items`, {
          method: "POST",
          body: JSON.stringify({
            fields: {
              Title: key,
              Key: key,
              Value: serialized,
            },
          }),
        });
      }
    }

    return this.getSettings();
  }
}

let localProvider: LocalAdminSettingsProvider | null = null;
let sharePointProvider: SharePointAdminSettingsProvider | null = null;

export function getAdminSettingsProvider(mode: ProviderMode): IAdminSettingsProvider {
  if (mode === "sharepoint") {
    if (!sharePointProvider) {
      sharePointProvider = new SharePointAdminSettingsProvider();
    }
    return sharePointProvider;
  }

  if (!localProvider) {
    localProvider = new LocalAdminSettingsProvider();
  }
  return localProvider;
}

export function getDefaultAdminSettings(): AdminSettingsRecord {
  return normalizeSettings(DEFAULT_SETTINGS);
}

export function isSupportedAdminSettingKey(
  key: string
): key is keyof AdminSettingsRecord {
  return ALLOWED_SETTINGS_KEYS.has(key as keyof AdminSettingsRecord);
}
