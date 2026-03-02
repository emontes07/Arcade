import { AttachmentRecord, PromptRecord } from "../models/prompt";
import { dedupeTags } from "../../data/taxonomy";

export const PROMPTS_DATA_KEY = "adoptionArcade.prompts.data.v1";

type StorageLike = {
  getItem: (key: string) => string | null;
  setItem: (key: string, value: string) => void;
};

const memoryPrompts: PromptRecord[] = [];

function getStorage(): StorageLike | undefined {
  const maybeStorage = (globalThis as { localStorage?: StorageLike }).localStorage;
  return maybeStorage;
}

function normalizeUpnList(items: string[]): string[] {
  const seen = new Set<string>();
  const normalized: string[] = [];

  for (const item of items) {
    const value = item.trim();
    const key = value.toLowerCase();
    if (!value || seen.has(key)) continue;
    seen.add(key);
    normalized.push(value);
  }

  return normalized;
}

function normalizeIdentityValue(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function isUnknownIdentity(value: string): boolean {
  const key = value.trim().toLowerCase();
  return !key || key === "unknown" || key === "unknown@unknown";
}

function resolvePromptAuthor(author: string, createdByName: string, createdByUpn: string): string {
  const candidates = [author, createdByName, createdByUpn];
  for (const candidate of candidates) {
    if (!isUnknownIdentity(candidate)) return candidate.trim();
  }
  return "Unknown";
}

function withDefaults(prompt: PromptRecord): PromptRecord {
  const rawAuthor = normalizeIdentityValue((prompt as Partial<PromptRecord>).author);
  const rawCreatedByUpn = normalizeIdentityValue((prompt as Partial<PromptRecord>).createdByUpn);
  const rawCreatedByName = normalizeIdentityValue((prompt as Partial<PromptRecord>).createdByName);

  const createdByUpn = !isUnknownIdentity(rawCreatedByUpn)
    ? rawCreatedByUpn
    : rawAuthor.includes("@")
      ? rawAuthor
      : "unknown@unknown";
  const createdByName = !isUnknownIdentity(rawCreatedByName)
    ? rawCreatedByName
    : !rawAuthor.includes("@") && !isUnknownIdentity(rawAuthor)
      ? rawAuthor
      : "Unknown";
  const author = resolvePromptAuthor(rawAuthor, createdByName, createdByUpn);

  const votersUpn = normalizeUpnList(
    Array.isArray(prompt.votersUpn)
      ? prompt.votersUpn
      : Array.isArray(prompt.votedByUpns)
        ? prompt.votedByUpns
        : []
  );
  const savedByUpns = normalizeUpnList(
    Array.isArray(prompt.savedByUpns)
      ? prompt.savedByUpns
      : []
  );

  const computedVotes =
    typeof prompt.votes === "number"
      ? Math.max(0, prompt.votes)
      : typeof prompt.voteCount === "number"
        ? Math.max(0, prompt.voteCount)
      : Math.max(0, prompt.usage ?? 0);

  const votes =
    votersUpn.length > 0
      ? Math.max(votersUpn.length, computedVotes)
      : computedVotes;
  const isOfficial =
    typeof (prompt as Partial<PromptRecord>).isOfficial === "boolean"
      ? !!(prompt as Partial<PromptRecord>).isOfficial
      : false;

  return {
    ...prompt,
    author,
    createdByUpn,
    createdByName,
    tags: dedupeTags(
      Array.isArray(prompt.tags)
        ? prompt.tags
        : []
    ),
    coverImageSelected:
      typeof (prompt as Partial<PromptRecord>).coverImageSelected === "boolean"
        ? !!(prompt as Partial<PromptRecord>).coverImageSelected
        : !!normalizeIdentityValue((prompt as Partial<PromptRecord>).coverImageUrl),
    attachments: Array.isArray(prompt.attachments)
      ? prompt.attachments.filter(isAttachmentRecord).map(normalizeAttachmentRecord)
      : [],
    isOfficial,
    votes,
    votersUpn,
    votedByUpns: votersUpn,
    voteCount: votes,
    savedByUpns,
  };
}

function isAttachmentRecord(item: unknown): item is AttachmentRecord {
  if (!item || typeof item !== "object") return false;
  const attachment = item as Partial<AttachmentRecord>;
  return (
    typeof attachment.id === "string" &&
    typeof attachment.promptId === "string" &&
    typeof attachment.fileName === "string" &&
    typeof attachment.contentType === "string" &&
    typeof attachment.size === "number" &&
    typeof attachment.url === "string" &&
    typeof attachment.uploadedByUpn === "string" &&
    typeof attachment.uploadedByName === "string" &&
    (typeof attachment.uploadedAt === "string" || typeof attachment.createdAt === "string")
  );
}

function normalizeAttachmentRecord(attachment: AttachmentRecord): AttachmentRecord {
  return {
    ...attachment,
    uploadedAt: attachment.uploadedAt || attachment.createdAt || new Date(0).toISOString(),
  };
}

function isPromptRecord(item: unknown): item is PromptRecord {
  if (!item || typeof item !== "object") return false;
  const prompt = item as Partial<PromptRecord>;
  return (
    typeof prompt.id === "string" &&
    typeof prompt.title === "string" &&
    typeof prompt.app === "string" &&
    typeof prompt.team === "string" &&
    typeof prompt.text === "string" &&
    typeof prompt.author === "string" &&
    typeof prompt.usage === "number" &&
    Array.isArray(prompt.tags) &&
    typeof prompt.createdAt === "string" &&
    typeof prompt.updatedAt === "string"
  );
}

function readAll(): PromptRecord[] {
  const storage = getStorage();

  if (!storage) {
    return memoryPrompts.map(withDefaults);
  }

  try {
    const raw = storage.getItem(PROMPTS_DATA_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(isPromptRecord).map(withDefaults);
  } catch {
    return [];
  }
}

function writeAll(items: PromptRecord[]) {
  const normalized = items.map(withDefaults);
  const storage = getStorage();

  if (!storage) {
    memoryPrompts.splice(0, memoryPrompts.length, ...normalized);
    return;
  }

  storage.setItem(PROMPTS_DATA_KEY, JSON.stringify(normalized));
}

function sortByRecency(items: PromptRecord[]): PromptRecord[] {
  return items
    .slice()
    .sort((a, b) => b.createdAt.localeCompare(a.createdAt) || b.updatedAt.localeCompare(a.updatedAt));
}

type Listener = () => void;
const listeners = new Set<Listener>();

function notify() {
  listeners.forEach((listener) => listener());
}

export function subscribePrompts(listener: Listener) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function listPrompts(): PromptRecord[] {
  return sortByRecency(readAll());
}

export function getAllPrompts(): PromptRecord[] {
  return listPrompts();
}

export function addPrompt(prompt: PromptRecord): PromptRecord {
  const now = new Date().toISOString();
  const created: PromptRecord = withDefaults({
    ...prompt,
    updatedAt: prompt.updatedAt || now,
    votes: typeof prompt.votes === "number" ? Math.max(0, prompt.votes) : 0,
    votersUpn: Array.isArray(prompt.votersUpn)
      ? prompt.votersUpn
      : Array.isArray(prompt.votedByUpns)
        ? prompt.votedByUpns
        : [],
    votedByUpns: Array.isArray(prompt.votedByUpns) ? prompt.votedByUpns : [],
    savedByUpns: Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : [],
  });

  const next = [created, ...readAll()];
  writeAll(sortByRecency(next));
  notify();
  return created;
}

export function updatePrompt(prompt: PromptRecord): PromptRecord | null {
  const now = new Date().toISOString();
  let updatedPrompt: PromptRecord | null = null;

  const updated = readAll().map((current) => {
    if (current.id !== prompt.id) return current;

    updatedPrompt = withDefaults({
      ...current,
      ...prompt,
      id: current.id,
      updatedAt: prompt.updatedAt || now,
    });

    return updatedPrompt;
  });

  if (!updatedPrompt) return null;
  writeAll(updated);
  notify();
  return updatedPrompt;
}

export function deletePrompt(id: string): boolean {
  const current = readAll();
  const updated = current.filter((prompt) => prompt.id !== id);
  if (updated.length === current.length) return false;
  writeAll(updated);
  notify();
  return true;
}

export function updatePromptUsage(id: string, delta = 1): void {
  const now = new Date().toISOString();
  const updated = readAll().map((prompt) => {
    if (prompt.id !== id) return prompt;
    return {
      ...prompt,
      usage: Math.max(0, prompt.usage + delta),
      updatedAt: now,
    };
  });
  writeAll(updated);
  notify();
}

export function togglePromptVote(promptId: string, upn: string): PromptRecord | null {
  const voterKey = upn.trim().toLowerCase();
  if (!voterKey) return null;

  const now = new Date().toISOString();
  const voterValue = upn.trim();

  let votedPrompt: PromptRecord | null = null;
  const updated = readAll().map((prompt) => {
    if (prompt.id !== promptId) return prompt;

    const currentVoters = normalizeUpnList(
      Array.isArray(prompt.votersUpn)
        ? prompt.votersUpn
        : Array.isArray(prompt.votedByUpns)
          ? prompt.votedByUpns
          : []
    );
    const alreadyVoted = currentVoters.some((existing) => existing.toLowerCase() === voterKey);
    const nextVoters = alreadyVoted
      ? currentVoters.filter((existing) => existing.toLowerCase() !== voterKey)
      : [...currentVoters, voterValue];
    const currentVotes =
      typeof prompt.votes === "number"
        ? Math.max(0, prompt.votes)
        : currentVoters.length;
    const nextVotes = Math.max(0, currentVotes + (alreadyVoted ? -1 : 1));

    votedPrompt = {
      ...prompt,
      votes: nextVotes,
      votersUpn: nextVoters,
      votedByUpns: nextVoters,
      voteCount: nextVotes,
      updatedAt: now,
    };

    return votedPrompt;
  });

  if (!votedPrompt) return null;
  writeAll(updated);
  notify();
  return votedPrompt;
}

export function upvotePrompt(promptId: string, upn: string): PromptRecord | null {
  return togglePromptVote(promptId, upn);
}

export function votePrompt(promptId: string, voterUpn: string): PromptRecord | null {
  return togglePromptVote(promptId, voterUpn);
}

export function toggleSavePrompt(promptId: string, upn: string): PromptRecord | null {
  const saverKey = upn.trim().toLowerCase();
  if (!saverKey) return null;

  const saverValue = upn.trim();
  const now = new Date().toISOString();
  let updatedPrompt: PromptRecord | null = null;

  const updated = readAll().map((prompt) => {
    if (prompt.id !== promptId) return prompt;

    const currentSaved = normalizeUpnList(Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : []);
    const alreadySaved = currentSaved.some((value) => value.toLowerCase() === saverKey);
    const nextSaved = alreadySaved
      ? currentSaved.filter((value) => value.toLowerCase() !== saverKey)
      : [...currentSaved, saverValue];

    updatedPrompt = {
      ...prompt,
      savedByUpns: nextSaved,
      updatedAt: now,
    };

    return updatedPrompt;
  });

  if (!updatedPrompt) return null;
  writeAll(updated);
  notify();
  return updatedPrompt;
}

export function getSavedPrompts(upn: string): PromptRecord[] {
  const saverKey = upn.trim().toLowerCase();
  if (!saverKey) return [];

  return listPrompts().filter((prompt) =>
    (Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : []).some(
      (value) => value.trim().toLowerCase() === saverKey
    )
  );
}

export function seedPromptsIfEmpty(seed: PromptRecord[]) {
  const current = readAll();
  if (current.length > 0) return;
  writeAll(sortByRecency(seed));
  notify();
}
