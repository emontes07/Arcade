import fs from "fs";
import path from "path";

import { AGENT_CATALOG } from "../../Tab/data/appCatalog";
import { AgentAttachmentRecord, AgentRecord } from "../../Tab/models/agent";
import { COMMUNITY_DEPARTMENT, dedupeTags, normalizeDepartment, normalizeTag } from "../../data/taxonomy";
import { GraphError, graphFetch } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";

type ProviderMode = "local" | "sharepoint";

type SharePointItem = {
  id?: unknown;
  fields?: Record<string, unknown> | null;
};

type FieldLookup = {
  byName: Map<string, string>;
  byInternal: Map<string, string>;
  byCanonical: Map<string, string>;
  expiresAt: number;
};

const FIELD_LOOKUP_TTL_MS = 10 * 60 * 1000;
const SHAREPOINT_AGENTS_LIST_DEFAULT = "Agents";
const SHAREPOINT_ITEM_ID_PATTERN = /^\d+$/;
const LOCAL_AGENTS_PATH = path.join(process.cwd(), "dist", "uploads", "agents-data.json");
const OFFICIAL_FIELD_MISSING_MESSAGE =
  "Official field missing. Expected Is_x0020_Official or IsOfficial.";

const FIELD_ALIASES = {
  title: ["Title"] as const,
  name: ["Name", "AgentName", "Agent_x0020_Name", "Title"] as const,
  shortDescription: ["ShortDescription", "Short_x0020_Description", "Short"] as const,
  longDescription: ["LongDescription", "Long_x0020_Description"] as const,
  agentUrl: ["AgentUrl", "Agent_x0020_URL", "Agent_x0020_Url", "AgentURL"] as const,
  department: ["Department"] as const,
  tags: ["Tags"] as const,
  requirements: ["Requirements"] as const,
  samplePrompts: ["SamplePrompts", "Sample_x0020_Prompts"] as const,
  isOfficial: ["Is_x0020_Official", "IsOfficial"] as const,
  createdByUpn: ["CreatedByUpn", "CreatedByUPN"] as const,
  createdByName: ["CreatedByName"] as const,
  createdAt: ["CreatedAt"] as const,
  updatedAt: ["UpdatedAt"] as const,
  iconUrl: ["Icon_x0020_URL", "Icon_x0020_URL0"] as const,
  screenshots: ["Screenshot_x0020_URLs"] as const,
  attachments: ["Attachment_x0020_URLs"] as const,
} as const;

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function toBoolean(value: unknown, fallback = false): boolean {
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  const text = toText(value).toLowerCase();
  if (!text) return fallback;
  if (text === "true" || text === "1" || text === "yes") return true;
  if (text === "false" || text === "0" || text === "no") return false;
  return fallback;
}

function normalizeKey(value: string): string {
  return value.trim().toLowerCase();
}

function normalizeAlias(value: string): string {
  return normalizeKey(value).replace(/[^a-z0-9]/g, "");
}

function splitDelimited(input: string): string[] {
  const trimmed = input.trim();
  if (!trimmed) return [];

  if (trimmed.startsWith("[") && trimmed.endsWith("]")) {
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (Array.isArray(parsed)) {
        return parsed
          .map((value) => toText(value))
          .filter(Boolean);
      }
    } catch {
      // Fallback below.
    }
  }

  return trimmed
    .split(/[,\n]+/)
    .map((value) => value.trim())
    .filter(Boolean);
}

function toList(values: unknown): string[] {
  if (Array.isArray(values)) {
    return values.map((item) => toText(item)).filter(Boolean);
  }
  return splitDelimited(toText(values));
}

function normalizeList(values: unknown): string[] {
  return Array.from(
    new Map(
      toList(values)
        .map((value) => value.trim())
        .filter(Boolean)
        .map((value) => [value.toLowerCase(), value] as const)
    ).values()
  );
}

function normalizeTags(values: unknown): string[] {
  return dedupeTags(
    toList(values)
      .map((value) => normalizeTag(value))
      .filter(Boolean)
  );
}

function joinList(values: string[]): string {
  return JSON.stringify(normalizeList(values));
}

function inferSource(isOfficial: boolean): "official" | "community" {
  return isOfficial ? "official" : "community";
}

function safeDate(value: string, fallback: string): string {
  const text = toText(value);
  if (!text) return fallback;
  const date = new Date(text);
  return Number.isNaN(date.getTime()) ? fallback : date.toISOString();
}

function sanitizeTextField(value: string): string {
  const text = toText(value);
  if (!text) return "";
  if (text.startsWith("blob:")) return "";
  if (text.startsWith("data:")) return "";
  return text;
}

function isNotFoundGraphError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const graphError = error as GraphError;
  return graphError.status === 404;
}

function parseUnrecognizedFieldName(error: unknown): string | null {
  if (!error || typeof error !== "object") return null;
  const graphError = error as GraphError;
  const fragments: string[] = [];
  if (typeof graphError.graphMessage === "string") fragments.push(graphError.graphMessage);
  if (typeof graphError.message === "string") fragments.push(graphError.message);
  if (typeof graphError.responseBody === "string") {
    fragments.push(graphError.responseBody);
  } else if (graphError.responseBody && typeof graphError.responseBody === "object") {
    fragments.push(JSON.stringify(graphError.responseBody));
  }
  const text = fragments.join(" ");
  const match = text.match(/Field ['"]([^'"]+)['"] is not recognized/i);
  return match?.[1]?.trim() || null;
}

function graphErrorMessage(error: unknown): string {
  if (error instanceof Error) return error.message;
  return "Graph request failed.";
}

function makeProviderError(code: string, message: string): Error & { code: string } {
  const error = new Error(message) as Error & { code: string };
  error.code = code;
  return error;
}

function ensureUploadsDir(): void {
  fs.mkdirSync(path.dirname(LOCAL_AGENTS_PATH), { recursive: true });
}

function toSeedAgent(agent: (typeof AGENT_CATALOG)[number]): AgentRecord {
  const now = new Date(0).toISOString();
  const isOfficial = agent.source === "official";
  return {
    id: toText(agent.id),
    name: toText(agent.name),
    short: toText(agent.short),
    longDescription: toText(agent.longDescription) || undefined,
    iconUrl: toText(agent.iconUrl) || undefined,
    screenshots: normalizeList(agent.screenshots || []),
    prompts: normalizeList(agent.prompts || []),
    author: isOfficial
      ? toText(agent.author) || "Official"
      : COMMUNITY_DEPARTMENT,
    department: normalizeDepartment(agent.department || COMMUNITY_DEPARTMENT),
    source: inferSource(isOfficial),
    requirements: normalizeList(agent.requirements || []),
    tags: normalizeTags(agent.tags || []),
    agentUrl: toText(agent.agentUrl),
    isOfficial,
    createdByUpn: toText(agent.createdByUpn) || undefined,
    createdByName: toText(agent.createdByName) || toText(agent.author) || undefined,
    createdAt: now,
    updatedAt: now,
    attachments: [],
  };
}

function normalizeAgent(record: Partial<AgentRecord> & Pick<AgentRecord, "id" | "name">): AgentRecord {
  const now = new Date().toISOString();
  const createdAt = safeDate(toText(record.createdAt), now);
  const updatedAt = safeDate(toText(record.updatedAt), createdAt);
  const isOfficial = record.isOfficial === true || record.source === "official";
  const department = normalizeDepartment(toText(record.department) || COMMUNITY_DEPARTMENT);
  const createdByUpn = toText(record.createdByUpn) || undefined;
  const createdByName = toText(record.createdByName) || undefined;
  const author = isOfficial
    ? toText(record.author) || createdByName || createdByUpn || "Official"
    : COMMUNITY_DEPARTMENT;

  return {
    id: toText(record.id),
    name: toText(record.name),
    short: toText(record.short),
    longDescription: toText(record.longDescription) || undefined,
    iconUrl: sanitizeTextField(toText(record.iconUrl)) || undefined,
    screenshots: normalizeList(record.screenshots || []),
    prompts: normalizeList(record.prompts || []),
    author,
    department,
    source: inferSource(isOfficial),
    requirements: normalizeList(record.requirements || []),
    tags: normalizeTags(record.tags || []),
    agentUrl: sanitizeTextField(toText(record.agentUrl)),
    isOfficial,
    createdByUpn,
    createdByName,
    createdAt,
    updatedAt,
    attachments: Array.isArray(record.attachments)
      ? record.attachments.map((attachment) => ({
        id: toText(attachment.id) || `${toText(record.id)}-${toText(attachment.name)}`,
        name: toText(attachment.name),
        contentType: toText(attachment.contentType) || "application/octet-stream",
        url: sanitizeTextField(toText(attachment.url)),
        size: typeof attachment.size === "number" ? attachment.size : undefined,
        uploadedAt: safeDate(toText(attachment.uploadedAt), updatedAt),
        uploadedByUpn: toText(attachment.uploadedByUpn) || createdByUpn || "unknown@unknown",
        uploadedByName: toText(attachment.uploadedByName) || createdByName || "Unknown",
      })).filter((attachment) => !!attachment.name && !!attachment.url)
      : [],
  };
}

function readLocalAgents(): AgentRecord[] {
  ensureUploadsDir();
  try {
    if (!fs.existsSync(LOCAL_AGENTS_PATH)) {
      const seeded = AGENT_CATALOG.map(toSeedAgent).map((agent) => normalizeAgent(agent));
      fs.writeFileSync(LOCAL_AGENTS_PATH, JSON.stringify(seeded, null, 2));
      return seeded;
    }
    const raw = fs.readFileSync(LOCAL_AGENTS_PATH, "utf-8");
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    const normalized = parsed
      .map((item) =>
        item && typeof item === "object"
          ? normalizeAgent(item as Partial<AgentRecord> & Pick<AgentRecord, "id" | "name">)
          : null
      )
      .filter((item): item is AgentRecord => !!item && !!item.id && !!item.name);
    if (normalized.length === 0) {
      const seeded = AGENT_CATALOG.map(toSeedAgent).map((agent) => normalizeAgent(agent));
      fs.writeFileSync(LOCAL_AGENTS_PATH, JSON.stringify(seeded, null, 2));
      return seeded;
    }
    return normalized;
  } catch {
    return AGENT_CATALOG.map(toSeedAgent).map((agent) => normalizeAgent(agent));
  }
}

function writeLocalAgents(items: AgentRecord[]): void {
  ensureUploadsDir();
  fs.writeFileSync(LOCAL_AGENTS_PATH, JSON.stringify(items, null, 2));
}

function localId(): string {
  return `a-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

function resolveFieldFromLookup(lookup: FieldLookup, aliases: readonly string[]): string | null {
  for (const alias of aliases) {
    const lower = normalizeKey(alias);
    if (lookup.byInternal.has(lower)) return lookup.byInternal.get(lower) || null;
    if (lookup.byName.has(lower)) return lookup.byName.get(lower) || null;
    const canonical = normalizeAlias(alias);
    if (lookup.byCanonical.has(canonical)) return lookup.byCanonical.get(canonical) || null;
  }
  return null;
}

function getFieldByAliases(fields: Record<string, unknown>, aliases: readonly string[]): unknown {
  for (const alias of aliases) {
    if (Object.prototype.hasOwnProperty.call(fields, alias)) return fields[alias];
  }

  const byLower = new Map<string, unknown>();
  const byCanonical = new Map<string, unknown>();
  for (const [key, value] of Object.entries(fields)) {
    byLower.set(normalizeKey(key), value);
    byCanonical.set(normalizeAlias(key), value);
  }

  for (const alias of aliases) {
    const lower = normalizeKey(alias);
    if (byLower.has(lower)) return byLower.get(lower);
    const canonical = normalizeAlias(alias);
    if (byCanonical.has(canonical)) return byCanonical.get(canonical);
  }
  return undefined;
}

class LocalAgentsDataProvider {
  async getAgents(): Promise<AgentRecord[]> {
    return readLocalAgents()
      .slice()
      .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt) || b.createdAt.localeCompare(a.createdAt));
  }

  async getAgentById(id: string): Promise<AgentRecord | null> {
    const key = toText(id);
    if (!key) return null;
    return (await this.getAgents()).find((agent) => agent.id === key) || null;
  }

  async createAgent(record: AgentRecord): Promise<AgentRecord> {
    const current = readLocalAgents();
    const now = new Date().toISOString();
    const normalized = normalizeAgent({
      ...record,
      id: localId(),
      createdAt: now,
      updatedAt: now,
      isOfficial: record.isOfficial === true,
    });
    current.unshift(normalized);
    writeLocalAgents(current);
    return normalized;
  }

  async updateAgent(id: string, patch: Partial<AgentRecord>): Promise<AgentRecord | null> {
    const key = toText(id);
    if (!key) return null;
    const current = readLocalAgents();
    let updated: AgentRecord | null = null;
    const next = current.map((agent) => {
      if (agent.id !== key) return agent;
      updated = normalizeAgent({
        ...agent,
        ...patch,
        id: agent.id,
        name: toText(patch.name) || agent.name,
        updatedAt: new Date().toISOString(),
      });
      return updated;
    });
    if (!updated) return null;
    writeLocalAgents(next);
    return updated;
  }

  async deleteAgent(id: string): Promise<boolean> {
    const key = toText(id);
    if (!key) return false;
    const current = readLocalAgents();
    const next = current.filter((agent) => agent.id !== key);
    if (next.length === current.length) return false;
    writeLocalAgents(next);
    return true;
  }

  async setOfficial(id: string, isOfficial: boolean): Promise<AgentRecord | null> {
    return this.updateAgent(id, {
      isOfficial,
      source: inferSource(isOfficial),
      author: isOfficial ? undefined : COMMUNITY_DEPARTMENT,
    });
  }
}

class SharePointAgentsDataProvider {
  private readonly listTitle: string;
  private fieldLookup: FieldLookup | null = null;
  private fieldLookupPromise: Promise<FieldLookup> | null = null;

  constructor() {
    this.listTitle = toText(process.env.SHAREPOINT_AGENTS_LIST) || SHAREPOINT_AGENTS_LIST_DEFAULT;
  }

  private async getContext(): Promise<{ siteId: string; listId: string }> {
    const siteId = await getSiteId();
    const listId = await getListId(this.listTitle);
    return { siteId, listId };
  }

  private async getFieldLookup(forceRefresh = false): Promise<FieldLookup> {
    const now = Date.now();
    if (!forceRefresh && this.fieldLookup && this.fieldLookup.expiresAt > now) {
      return this.fieldLookup;
    }
    if (this.fieldLookupPromise) return this.fieldLookupPromise;

    this.fieldLookupPromise = (async () => {
      const { siteId, listId } = await this.getContext();
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/columns?$top=500`
      )) as { value?: Record<string, unknown>[] } | null;
      const columns = Array.isArray(payload?.value) ? payload.value : [];

      const byName = new Map<string, string>();
      const byInternal = new Map<string, string>();
      const byCanonical = new Map<string, string>();

      const register = (alias: string, internalName: string): void => {
        const lower = normalizeKey(alias);
        if (!lower) return;
        if (!byName.has(lower)) byName.set(lower, internalName);
        const canonical = normalizeAlias(alias);
        if (canonical && !byCanonical.has(canonical)) byCanonical.set(canonical, internalName);
      };

      for (const column of columns) {
        const internalName =
          toText(column.name) || toText(column.internalName) || toText(column.staticName);
        if (!internalName) continue;

        const lowerInternal = normalizeKey(internalName);
        if (lowerInternal && !byInternal.has(lowerInternal)) {
          byInternal.set(lowerInternal, internalName);
        }

        [column.displayName, column.name, column.internalName, column.staticName]
          .map((value) => toText(value))
          .filter(Boolean)
          .forEach((value) => register(value, internalName));
      }

      const lookup: FieldLookup = {
        byName,
        byInternal,
        byCanonical,
        expiresAt: now + FIELD_LOOKUP_TTL_MS,
      };
      this.fieldLookup = lookup;
      return lookup;
    })().finally(() => {
      this.fieldLookupPromise = null;
    });

    return this.fieldLookupPromise;
  }

  private async resolveFieldInternalName(aliases: readonly string[]): Promise<string | null> {
    const lookup = await this.getFieldLookup();
    const resolved = resolveFieldFromLookup(lookup, aliases);
    if (resolved) return resolved;
    const refreshed = await this.getFieldLookup(true);
    return resolveFieldFromLookup(refreshed, aliases);
  }

  private toAgent(item: SharePointItem): AgentRecord | null {
    const id = toText(item.id);
    if (!id) return null;

    const fields = (item.fields || {}) as Record<string, unknown>;
    const name = toText(getFieldByAliases(fields, FIELD_ALIASES.name))
      || toText(getFieldByAliases(fields, FIELD_ALIASES.title));
    if (!name) return null;

    const short = toText(getFieldByAliases(fields, FIELD_ALIASES.shortDescription));
    const longDescription = toText(getFieldByAliases(fields, FIELD_ALIASES.longDescription)) || undefined;
    const department = normalizeDepartment(
      toText(getFieldByAliases(fields, FIELD_ALIASES.department)) || COMMUNITY_DEPARTMENT
    );
    const tags = normalizeTags(getFieldByAliases(fields, FIELD_ALIASES.tags));
    const requirements = normalizeList(getFieldByAliases(fields, FIELD_ALIASES.requirements));
    const prompts = normalizeList(getFieldByAliases(fields, FIELD_ALIASES.samplePrompts));
    const screenshots = normalizeList(getFieldByAliases(fields, FIELD_ALIASES.screenshots));
    const createdByUpn = toText(getFieldByAliases(fields, FIELD_ALIASES.createdByUpn)) || undefined;
    const createdByName = toText(getFieldByAliases(fields, FIELD_ALIASES.createdByName)) || undefined;
    const createdAt = safeDate(
      toText(getFieldByAliases(fields, FIELD_ALIASES.createdAt)),
      new Date().toISOString()
    );
    const updatedAt = safeDate(
      toText(getFieldByAliases(fields, FIELD_ALIASES.updatedAt)),
      createdAt
    );
    const isOfficial = toBoolean(getFieldByAliases(fields, FIELD_ALIASES.isOfficial), false);
    const iconUrl = sanitizeTextField(
      toText(getFieldByAliases(fields, FIELD_ALIASES.iconUrl))
    ) || undefined;
    const agentUrl = sanitizeTextField(
      toText(getFieldByAliases(fields, FIELD_ALIASES.agentUrl))
    );

    let attachments: AgentAttachmentRecord[] = [];
    const attachmentField = getFieldByAliases(fields, FIELD_ALIASES.attachments);
    const attachmentUrls = normalizeList(attachmentField);
    if (attachmentUrls.length > 0) {
      attachments = attachmentUrls.map((url, index) => ({
        id: `${id}-att-${index}`,
        name: url.split("/").pop() || `attachment-${index + 1}`,
        contentType: "application/octet-stream",
        url,
        uploadedAt: updatedAt,
        uploadedByUpn: createdByUpn || "unknown@unknown",
        uploadedByName: createdByName || "Unknown",
      }));
    }

    return normalizeAgent({
      id,
      name,
      short,
      longDescription,
      iconUrl,
      screenshots,
      prompts,
      author: isOfficial
        ? createdByName || createdByUpn || "Official"
        : COMMUNITY_DEPARTMENT,
      department,
      source: inferSource(isOfficial),
      requirements,
      tags,
      agentUrl,
      isOfficial,
      createdByUpn,
      createdByName,
      createdAt,
      updatedAt,
      attachments,
    });
  }

  private async upsertFieldIfExists(
    patch: Record<string, unknown>,
    aliases: readonly string[],
    value: unknown,
    requiredLabel?: string
  ): Promise<void> {
    const field = await this.resolveFieldInternalName(aliases);
    if (!field) {
      if (requiredLabel) {
        throw makeProviderError("MISSING_FIELD", `${requiredLabel} field is missing on Agents list.`);
      }
      return;
    }
    patch[field] = value;
  }

  private ensureSharePointItemId(id: string, action: string): string {
    const key = toText(id);
    if (!SHAREPOINT_ITEM_ID_PATTERN.test(key)) {
      throw makeProviderError("INVALID_SHAREPOINT_ITEM_ID", `Invalid SharePoint item id for ${action}.`);
    }
    return key;
  }

  async getAgents(): Promise<AgentRecord[]> {
    const { siteId, listId } = await this.getContext();
    try {
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=200`
      )) as { value?: SharePointItem[] } | null;
      const items = Array.isArray(payload?.value) ? payload.value : [];
      return items
        .map((item) => this.toAgent(item))
        .filter((item): item is AgentRecord => !!item)
        .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt) || b.createdAt.localeCompare(a.createdAt));
    } catch (error) {
      throw makeProviderError("PROVIDER_ERROR", graphErrorMessage(error));
    }
  }

  async getAgentById(id: string): Promise<AgentRecord | null> {
    const itemId = this.ensureSharePointItemId(id, "getAgentById");
    const { siteId, listId } = await this.getContext();
    try {
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}?$expand=fields`
      )) as SharePointItem | null;
      return payload ? this.toAgent(payload) : null;
    } catch (error) {
      if (isNotFoundGraphError(error)) return null;
      throw makeProviderError("PROVIDER_ERROR", graphErrorMessage(error));
    }
  }

  async createAgent(record: AgentRecord): Promise<AgentRecord> {
    const { siteId, listId } = await this.getContext();
    const now = new Date().toISOString();
    const normalized = normalizeAgent({
      ...record,
      id: "",
      createdAt: record.createdAt || now,
      updatedAt: record.updatedAt || now,
    });

    const fields: Record<string, unknown> = {
      Title: sanitizeTextField(normalized.name),
    };

    try {
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.name, sanitizeTextField(normalized.name));
      await this.upsertFieldIfExists(
        fields,
        FIELD_ALIASES.shortDescription,
        sanitizeTextField(normalized.short)
      );
      await this.upsertFieldIfExists(
        fields,
        FIELD_ALIASES.longDescription,
        sanitizeTextField(normalized.longDescription || "")
      );
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.agentUrl, sanitizeTextField(normalized.agentUrl));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.department, sanitizeTextField(normalized.department));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.tags, joinList(normalized.tags));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.requirements, joinList(normalized.requirements));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.samplePrompts, joinList(normalized.prompts));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.createdByUpn, sanitizeTextField(normalized.createdByUpn || ""));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.createdByName, sanitizeTextField(normalized.createdByName || ""));
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.createdAt, normalized.createdAt);
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.updatedAt, normalized.updatedAt);
      await this.upsertFieldIfExists(fields, FIELD_ALIASES.iconUrl, sanitizeTextField(normalized.iconUrl || ""));
      await this.upsertFieldIfExists(
        fields,
        FIELD_ALIASES.screenshots,
        joinList(normalized.screenshots.filter((value) => !value.startsWith("blob:"))),
        normalized.screenshots.length > 0 ? "Screenshot_x0020_URLs" : undefined
      );
      await this.upsertFieldIfExists(
        fields,
        FIELD_ALIASES.attachments,
        joinList(
          (normalized.attachments || [])
            .map((attachment) => sanitizeTextField(attachment.url))
            .filter(Boolean)
        ),
        (normalized.attachments || []).length > 0 ? "Attachment_x0020_URLs" : undefined
      );

      const officialField = await this.resolveFieldInternalName(FIELD_ALIASES.isOfficial);
      if (officialField) {
        fields[officialField] = normalized.isOfficial === true;
      }

      const created = (await graphFetch(`/sites/${siteId}/lists/${listId}/items`, {
        method: "POST",
        body: JSON.stringify({ fields }),
      })) as SharePointItem | null;

      const createdId = toText(created?.id);
      if (!createdId) {
        throw makeProviderError("PROVIDER_ERROR", "SharePoint create response missing item id.");
      }

      const reloaded = await this.getAgentById(createdId);
      if (!reloaded) {
        throw makeProviderError("PROVIDER_ERROR", "Created agent could not be reloaded.");
      }
      return reloaded;
    } catch (error) {
      const missing = parseUnrecognizedFieldName(error);
      if (missing) {
        throw makeProviderError(
          "SCHEMA_MISMATCH",
          `SharePoint schema mismatch: field ${missing} not found. Re-run provisioning or update schema mapping.`
        );
      }
      if (error instanceof Error && /isofficial/i.test(error.message) && /missing/i.test(error.message)) {
        throw makeProviderError("MISSING_OFFICIAL_FIELD", OFFICIAL_FIELD_MISSING_MESSAGE);
      }
      throw makeProviderError("PROVIDER_ERROR", graphErrorMessage(error));
    }
  }

  async updateAgent(id: string, patch: Partial<AgentRecord>): Promise<AgentRecord | null> {
    const itemId = this.ensureSharePointItemId(id, "updateAgent");
    const current = await this.getAgentById(itemId);
    if (!current) return null;

    const merged = normalizeAgent({
      ...current,
      ...patch,
      id: current.id,
      name: toText(patch.name) || current.name,
      updatedAt: new Date().toISOString(),
    });

    const fieldsPatch: Record<string, unknown> = {};
    const assignText = async (aliases: readonly string[], value: string): Promise<void> => {
      await this.upsertFieldIfExists(fieldsPatch, aliases, sanitizeTextField(value));
    };

    try {
      if (typeof patch.name === "string") {
        fieldsPatch.Title = sanitizeTextField(merged.name);
        await assignText(FIELD_ALIASES.name, merged.name);
      }
      if (typeof patch.short === "string") {
        await assignText(FIELD_ALIASES.shortDescription, merged.short);
      }
      if (typeof patch.longDescription === "string") {
        await assignText(FIELD_ALIASES.longDescription, merged.longDescription || "");
      }
      if (typeof patch.agentUrl === "string") {
        await assignText(FIELD_ALIASES.agentUrl, merged.agentUrl);
      }
      if (typeof patch.department === "string") {
        await assignText(FIELD_ALIASES.department, merged.department);
      }
      if (Array.isArray(patch.tags) || typeof patch.tags === "string") {
        await this.upsertFieldIfExists(fieldsPatch, FIELD_ALIASES.tags, joinList(merged.tags));
      }
      if (Array.isArray(patch.requirements) || typeof patch.requirements === "string") {
        await this.upsertFieldIfExists(fieldsPatch, FIELD_ALIASES.requirements, joinList(merged.requirements));
      }
      if (Array.isArray(patch.prompts) || typeof patch.prompts === "string") {
        await this.upsertFieldIfExists(fieldsPatch, FIELD_ALIASES.samplePrompts, joinList(merged.prompts));
      }
      if (typeof patch.iconUrl === "string") {
        await assignText(FIELD_ALIASES.iconUrl, merged.iconUrl || "");
      }
      if (Array.isArray(patch.screenshots) || typeof patch.screenshots === "string") {
        const screenshotUrls = (merged.screenshots || []).filter((value) => !value.startsWith("blob:"));
        await this.upsertFieldIfExists(
          fieldsPatch,
          FIELD_ALIASES.screenshots,
          joinList(screenshotUrls),
          screenshotUrls.length > 0 ? "Screenshot_x0020_URLs" : undefined
        );
      }
      if (Array.isArray(patch.attachments)) {
        const attachmentUrls = (merged.attachments || [])
          .map((attachment) => sanitizeTextField(attachment.url))
          .filter(Boolean);
        await this.upsertFieldIfExists(
          fieldsPatch,
          FIELD_ALIASES.attachments,
          joinList(attachmentUrls),
          attachmentUrls.length > 0 ? "Attachment_x0020_URLs" : undefined
        );
      }
      await this.upsertFieldIfExists(fieldsPatch, FIELD_ALIASES.updatedAt, merged.updatedAt);
      if (typeof patch.isOfficial === "boolean") {
        const officialField = await this.resolveFieldInternalName(FIELD_ALIASES.isOfficial);
        if (!officialField) {
          throw makeProviderError("MISSING_OFFICIAL_FIELD", OFFICIAL_FIELD_MISSING_MESSAGE);
        }
        fieldsPatch[officialField] = patch.isOfficial;
      }

      if (Object.keys(fieldsPatch).length === 0) {
        return current;
      }

      const { siteId, listId } = await this.getContext();
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}/fields`, {
        method: "PATCH",
        body: JSON.stringify(fieldsPatch),
      });

      return this.getAgentById(itemId);
    } catch (error) {
      const missing = parseUnrecognizedFieldName(error);
      if (missing) {
        throw makeProviderError(
          "SCHEMA_MISMATCH",
          `SharePoint schema mismatch: field ${missing} not found. Re-run provisioning or update schema mapping.`
        );
      }
      if (isNotFoundGraphError(error)) return null;
      if (error instanceof Error && /official field/i.test(error.message)) {
        throw makeProviderError("MISSING_OFFICIAL_FIELD", OFFICIAL_FIELD_MISSING_MESSAGE);
      }
      throw makeProviderError("PROVIDER_ERROR", graphErrorMessage(error));
    }
  }

  async deleteAgent(id: string): Promise<boolean> {
    const itemId = this.ensureSharePointItemId(id, "deleteAgent");
    const { siteId, listId } = await this.getContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}`, {
        method: "DELETE",
      });
      return true;
    } catch (error) {
      if (isNotFoundGraphError(error)) return false;
      throw makeProviderError("PROVIDER_ERROR", graphErrorMessage(error));
    }
  }

  async setOfficial(id: string, isOfficial: boolean): Promise<AgentRecord | null> {
    return this.updateAgent(id, {
      isOfficial,
      source: inferSource(isOfficial),
      updatedAt: new Date().toISOString(),
    });
  }
}

let cachedProviderMode: ProviderMode | null = null;
let cachedProvider: LocalAgentsDataProvider | SharePointAgentsDataProvider | null = null;

export function getAgentsProvider(mode: ProviderMode) {
  if (cachedProvider && cachedProviderMode === mode) return cachedProvider;
  cachedProvider = mode === "sharepoint" ? new SharePointAgentsDataProvider() : new LocalAgentsDataProvider();
  cachedProviderMode = mode;
  return cachedProvider;
}

export type AgentsProvider = ReturnType<typeof getAgentsProvider>;
