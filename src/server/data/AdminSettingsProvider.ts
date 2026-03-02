import {
  AGENT_DEPARTMENT_OPTIONS,
  PROMPT_APP_OPTIONS,
  dedupeTags,
  normalizeLabel,
} from "../../data/taxonomy";
import { graphFetch } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";

export type AdminSettingsRecord = {
  defaultPromptImageUrl: string;
  defaultAgentImageUrl: string;
  departments: string[];
  apps: string[];
};

type ProviderMode = "local" | "sharepoint";

const ADMIN_SETTINGS_LIST = "AdminSettings";
const DEFAULT_SETTINGS: AdminSettingsRecord = {
  defaultPromptImageUrl: "/prompt-default.png",
  defaultAgentImageUrl: "/default-agent.jpg",
  departments: AGENT_DEPARTMENT_OPTIONS.slice(),
  apps: PROMPT_APP_OPTIONS.slice(),
};

const ALLOWED_SETTINGS_KEYS = new Set<keyof AdminSettingsRecord>([
  "defaultPromptImageUrl",
  "defaultAgentImageUrl",
  "departments",
  "apps",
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

function normalizeSettings(input: Partial<AdminSettingsRecord>): AdminSettingsRecord {
  const departments = parseStringArray(input.departments || []);
  const apps = parseStringArray(input.apps || []);

  return {
    defaultPromptImageUrl: toText(input.defaultPromptImageUrl) || DEFAULT_SETTINGS.defaultPromptImageUrl,
    defaultAgentImageUrl: toText(input.defaultAgentImageUrl) || DEFAULT_SETTINGS.defaultAgentImageUrl,
    departments: departments.length > 0 ? departments : DEFAULT_SETTINGS.departments,
    apps: apps.length > 0 ? apps : DEFAULT_SETTINGS.apps,
  };
}

function serializeSettingValue(key: keyof AdminSettingsRecord, value: string | string[]): string {
  if (key === "departments" || key === "apps") {
    const listValue = Array.isArray(value) ? value : parseStringArray(value);
    return JSON.stringify(dedupeTags(listValue));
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
  updateSetting: (key: keyof AdminSettingsRecord, value: string | string[]) => Promise<AdminSettingsRecord>;
};

class LocalAdminSettingsProvider implements IAdminSettingsProvider {
  async getSettings(): Promise<AdminSettingsRecord> {
    return normalizeSettings(localSettingsState);
  }

  async updateSetting(
    key: keyof AdminSettingsRecord,
    value: string | string[]
  ): Promise<AdminSettingsRecord> {
    if (!ALLOWED_SETTINGS_KEYS.has(key)) {
      throw new Error(`Unsupported setting key: ${key}`);
    }

    const serialized = serializeSettingValue(key, value);
    const next: Partial<AdminSettingsRecord> = {
      ...localSettingsState,
    };
    if (key === "departments" || key === "apps") {
      next[key] = parseStringArray(serialized);
    } else {
      next[key] = serialized;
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
    });
  }

  async updateSetting(
    key: keyof AdminSettingsRecord,
    value: string | string[]
  ): Promise<AdminSettingsRecord> {
    if (!ALLOWED_SETTINGS_KEYS.has(key)) {
      throw new Error(`Unsupported setting key: ${key}`);
    }

    const items = await this.listItems();
    const existing = items.find((item) => item.key.trim().toLowerCase() === key.toLowerCase());
    const serialized = serializeSettingValue(key, value);
    const { siteId, listId } = await this.getListContext();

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
