import { AgentAttachmentRecord, AgentRecord, AgentSource } from "../models/agent";
import { COMMUNITY_DEPARTMENT, dedupeTags, normalizeDepartment as normalizeDepartmentValue, normalizeLabel } from "../../data/taxonomy";
export const AGENTS_DATA_KEY = "adoptionArcade.agents.data.v1";

type StorageLike = {
  getItem: (key: string) => string | null;
  setItem: (key: string, value: string) => void;
};

type Listener = () => void;

const listeners = new Set<Listener>();
const memoryAgents: AgentRecord[] = [];

function getStorage(): StorageLike | undefined {
  const maybeStorage = (globalThis as { localStorage?: StorageLike }).localStorage;
  return maybeStorage;
}

function normalizeText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function normalizeStringList(items: unknown): string[] {
  if (!Array.isArray(items)) return [];

  const seen = new Set<string>();
  const normalized: string[] = [];

  for (const item of items) {
    const value = normalizeText(item);
    const key = value.toLowerCase();
    if (!value || seen.has(key)) continue;
    seen.add(key);
    normalized.push(value);
  }

  return normalized;
}

function normalizeTagsList(items: unknown): string[] {
  if (!Array.isArray(items)) return [];
  return dedupeTags(
    items
      .map((item) => normalizeText(item))
      .filter(Boolean)
  );
}

function attachmentId(name: string, url: string): string {
  const seed = `${name}-${url}`.toLowerCase().replace(/[^a-z0-9]+/g, "-");
  return seed || `${Date.now()}`;
}

function normalizeAttachmentRecords(items: unknown): AgentAttachmentRecord[] {
  if (!Array.isArray(items)) return [];

  const normalized: AgentAttachmentRecord[] = [];
  for (const item of items) {
    if (!item || typeof item !== "object") continue;

    const maybe = item as Partial<AgentAttachmentRecord> & {
      fileName?: string;
      uploadedByUPN?: string;
    };

    const name = normalizeText(maybe.name) || normalizeText(maybe.fileName);
    const contentType = normalizeText(maybe.contentType) || "application/octet-stream";
    const url = normalizeText(maybe.url);
    const id = normalizeText(maybe.id) || attachmentId(name, url);
    if (!name || !url) continue;

    const size = Number.isFinite(maybe.size) ? Math.max(0, Number(maybe.size)) : undefined;
    const uploadedAt = normalizeText(maybe.uploadedAt) || new Date(0).toISOString();
    const uploadedByUpn = normalizeText(maybe.uploadedByUpn || maybe.uploadedByUPN);
    const uploadedByName = normalizeText(maybe.uploadedByName);

    normalized.push({
      id,
      name,
      contentType,
      url,
      size,
      uploadedAt,
      uploadedByUpn,
      uploadedByName,
    });
  }

  return normalized;
}

function resolveAuthor(rawAuthor: string, createdByName: string, createdByUpn: string): string {
  const candidates = [rawAuthor, createdByName, createdByUpn]
    .map((value) => value.trim())
    .filter(Boolean);

  return candidates[0] || "Unknown";
}

function normalizeSource(source: unknown, createdByUpn: string): AgentSource {
  if (source === "official" || source === "community") {
    return source;
  }
  if (source === "Official") return "official";
  if (source === "Community") return "community";

  const normalizedUpn = createdByUpn.toLowerCase();
  if (normalizedUpn.includes("curated@") || normalizedUpn.endsWith("@seed.local")) {
    return "official";
  }

  return createdByUpn ? "community" : "official";
}

function normalizeDepartmentField(department: unknown, author: string, source: AgentSource): string {
  const normalized = normalizeDepartmentLabel(normalizeText(department));
  if (normalized) return normalized;
  if (author) return normalizeLabel(author);
  return source === "community" ? COMMUNITY_DEPARTMENT : "General";
}

function normalizeDepartmentLabel(value: string): string {
  const normalized = normalizeDepartmentValue(value);
  return normalized || COMMUNITY_DEPARTMENT;
}

function withDefaults(item: unknown): AgentRecord | null {
  if (!item || typeof item !== "object") return null;

  const maybe = item as Partial<AgentRecord> & {
    shortDescription?: string;
    short?: string;
    description?: string;
  };

  const id = normalizeText(maybe.id);
  const name = normalizeText(maybe.name);
  // Backward compatibility for legacy records that used `short` or `description`.
  const short = normalizeText(maybe.short) || normalizeText(maybe.shortDescription) || normalizeText(maybe.description);
  if (!id || !name || !short) return null;
  const longDescription = normalizeText(maybe.longDescription) || undefined;
  const iconUrl = normalizeText((maybe as { iconUrl?: unknown }).iconUrl) || undefined;

  const rawCreatedByUpn = normalizeText(maybe.createdByUpn);
  const rawCreatedByName = normalizeText(maybe.createdByName);
  const source = normalizeSource((maybe as { source?: unknown }).source, rawCreatedByUpn);
  const explicitOfficial = Boolean((maybe as { isOfficial?: unknown }).isOfficial);
  const department = normalizeDepartmentField((maybe as { department?: unknown }).department, normalizeText(maybe.author), source);
  const effectiveSource =
    explicitOfficial
      ? "official"
      : department.toLowerCase() === COMMUNITY_DEPARTMENT.toLowerCase()
        ? "community"
        : source;
  const author =
    effectiveSource === "community"
      ? COMMUNITY_DEPARTMENT
      : resolveAuthor(normalizeText(maybe.author), rawCreatedByName, rawCreatedByUpn);
  const createdAt = normalizeText(maybe.createdAt) || new Date(0).toISOString();
  const updatedAt = normalizeText(maybe.updatedAt) || createdAt;
  const createdByUpn = rawCreatedByUpn || undefined;
  const createdByName = rawCreatedByName || undefined;

  return {
    id,
    name,
    short,
    longDescription,
    iconUrl,
    author,
    department,
    source: effectiveSource,
    agentUrl: normalizeText(maybe.agentUrl),
    screenshots: normalizeStringList(maybe.screenshots),
    prompts: normalizeStringList(maybe.prompts),
    requirements: normalizeStringList(maybe.requirements),
    tags: normalizeTagsList(maybe.tags),
    isOfficial: explicitOfficial || effectiveSource === "official",
    attachments: normalizeAttachmentRecords(maybe.attachments),
    createdByUpn,
    createdByName,
    createdAt,
    updatedAt,
  };
}

function readAll(): AgentRecord[] {
  const storage = getStorage();

  if (!storage) {
    return memoryAgents
      .map((item) => withDefaults(item))
      .filter((item): item is AgentRecord => !!item);
  }

  try {
    const raw = storage.getItem(AGENTS_DATA_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];

    return parsed
      .map((item) => withDefaults(item))
      .filter((item): item is AgentRecord => !!item);
  } catch {
    return [];
  }
}

function writeAll(items: AgentRecord[]) {
  const normalized = items
    .map((item) => withDefaults(item))
    .filter((item): item is AgentRecord => !!item);

  const storage = getStorage();
  if (!storage) {
    memoryAgents.splice(0, memoryAgents.length, ...normalized);
    return;
  }

  storage.setItem(AGENTS_DATA_KEY, JSON.stringify(normalized));
}

function sortByRecency(items: AgentRecord[]): AgentRecord[] {
  return items
    .slice()
    .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt) || b.createdAt.localeCompare(a.createdAt));
}

function notify() {
  listeners.forEach((listener) => listener());
}

export function subscribeAgents(listener: Listener) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function getAllAgents(): AgentRecord[] {
  return sortByRecency(readAll());
}

export function addAgent(record: AgentRecord): AgentRecord {
  const now = new Date().toISOString();
  const createdByName = normalizeText(record.createdByName);
  const createdByUpn = normalizeText(record.createdByUpn);
  const normalized = withDefaults({
    ...record,
    updatedAt: now,
    source: record.isOfficial ? "official" : record.source || "community",
    department: normalizeDepartmentField(record.department, record.author || "", "community"),
    author: resolveAuthor(record.author || "", createdByName, createdByUpn),
  });

  if (!normalized) {
    throw new Error("Invalid agent record.");
  }

  const next = [normalized, ...readAll()];
  writeAll(sortByRecency(next));
  notify();
  return normalized;
}

export function updateAgent(agentId: string, patch: Partial<AgentRecord>): AgentRecord | null {
  const now = new Date().toISOString();
  let updatedRecord: AgentRecord | null = null;

  const next = readAll().map((record) => {
    if (record.id !== agentId) return record;

    const merged = withDefaults({
      ...record,
      ...patch,
      updatedAt: now,
      source: patch.isOfficial ? "official" : patch.source || record.source,
      department: normalizeDepartmentField(patch.department, patch.author || record.author, patch.source || record.source),
      author: resolveAuthor(
        normalizeText(patch.author) || record.author,
        normalizeText(patch.createdByName) || normalizeText(record.createdByName),
        normalizeText(patch.createdByUpn) || normalizeText(record.createdByUpn)
      ),
    });

    if (!merged) return record;
    updatedRecord = merged;
    return merged;
  });

  if (!updatedRecord) return null;

  writeAll(sortByRecency(next));
  notify();
  return updatedRecord;
}

export function removeAgent(agentId: string): boolean {
  const current = readAll();
  const next = current.filter((record) => record.id !== agentId);
  if (next.length === current.length) {
    return false;
  }

  writeAll(sortByRecency(next));
  notify();
  return true;
}

export function seedAgentsIfEmpty(seedAgents: AgentRecord[]) {
  const current = readAll();
  if (current.length > 0) return;

  const normalizedSeed = seedAgents
    .map((item) => withDefaults(item))
    .filter((item): item is AgentRecord => !!item);

  writeAll(sortByRecency(normalizedSeed));
  notify();
}
