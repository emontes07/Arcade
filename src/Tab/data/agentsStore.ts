import { AgentAttachmentRecord, AgentImageRecord, AgentRecord } from "../models/agent";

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

function isAgentFileRecord(item: unknown): item is AgentImageRecord {
  if (!item || typeof item !== "object") return false;
  const value = item as Partial<AgentImageRecord>;

  return (
    typeof value.id === "string" &&
    typeof value.fileName === "string" &&
    typeof value.contentType === "string" &&
    typeof value.size === "number" &&
    typeof value.uploadedAt === "string"
  );
}

function normalizeFileRecords(items: unknown): AgentImageRecord[] {
  if (!Array.isArray(items)) return [];

  return items
    .filter(isAgentFileRecord)
    .map((item) => ({
      id: normalizeText(item.id),
      fileName: normalizeText(item.fileName),
      contentType: normalizeText(item.contentType),
      size: Number.isFinite(item.size) ? Math.max(0, item.size) : 0,
      uploadedAt: normalizeText(item.uploadedAt) || new Date(0).toISOString(),
    }))
    .filter((item) => !!item.id && !!item.fileName);
}

function normalizeAttachmentRecords(items: unknown): AgentAttachmentRecord[] {
  if (!Array.isArray(items)) return [];

  const normalized: AgentAttachmentRecord[] = [];
  for (const item of items) {
    if (!item || typeof item !== "object") continue;
    const maybe = item as Partial<AgentAttachmentRecord> & { fileName?: string };
    const name = normalizeText(maybe.name) || normalizeText(maybe.fileName);
    const contentType = normalizeText(maybe.contentType);
    const url = normalizeText(maybe.url);
    if (!name || !url) continue;
    normalized.push({ name, contentType, url });
  }

  return normalized;
}

function normalizeSource(value: unknown): "curated" | "community" {
  return value === "curated" ? "curated" : "community";
}

function withDefaults(item: unknown): AgentRecord | null {
  if (!item || typeof item !== "object") return null;

  const maybe = item as Partial<AgentRecord> & { description?: string };

  const id = normalizeText(maybe.id);
  const name = normalizeText(maybe.name);
  const short = normalizeText(maybe.short) || normalizeText(maybe.description);
  const createdByUpn = normalizeText(maybe.createdByUpn);
  const createdByName = normalizeText(maybe.createdByName);
  const author =
    normalizeText(maybe.author) ||
    createdByName ||
    createdByUpn ||
    "Unknown";

  const createdAt = normalizeText(maybe.createdAt) || new Date(0).toISOString();
  const updatedAt = normalizeText(maybe.updatedAt) || createdAt;

  if (!id || !name || !short) return null;

  return {
    id,
    name,
    short,
    author,
    agentUrl: normalizeText(maybe.agentUrl),
    screenshots: normalizeStringList(maybe.screenshots),
    prompts: normalizeStringList(maybe.prompts),
    requirements: normalizeStringList(maybe.requirements),
    tags: normalizeStringList(maybe.tags),
    images: normalizeFileRecords(maybe.images),
    attachments: normalizeAttachmentRecords(maybe.attachments),
    source: normalizeSource(maybe.source),
    createdByUpn,
    createdByName,
    createdAt,
    updatedAt,
  };
}

function readAll(): AgentRecord[] {
  const storage = getStorage();

  if (!storage) {
    return memoryAgents.map((item) => withDefaults(item)).filter((item): item is AgentRecord => !!item);
  }

  try {
    const raw = storage.getItem(AGENTS_DATA_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];

    return parsed.map((item) => withDefaults(item)).filter((item): item is AgentRecord => !!item);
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
  const normalized = withDefaults({
    ...record,
    updatedAt: now,
    source: record.source || "community",
  });

  if (!normalized) {
    throw new Error("Invalid agent record.");
  }

  const next = [normalized, ...readAll()];
  writeAll(sortByRecency(next));
  notify();
  return normalized;
}

export function seedAgentsIfEmpty(seedAgents: AgentRecord[]) {
  const current = readAll();
  if (current.length > 0) return;

  const normalizedSeed = seedAgents
    .map((item) =>
      withDefaults({
        ...item,
        source: item.source || "curated",
      })
    )
    .filter((item): item is AgentRecord => !!item);

  writeAll(sortByRecency(normalizedSeed));
  notify();
}
