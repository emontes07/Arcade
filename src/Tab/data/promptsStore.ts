import { PromptRecord } from "../models/prompt";

export const PROMPTS_DATA_KEY = "adoptionArcade.prompts.data.v1";

type StorageLike = {
  getItem: (key: string) => string | null;
  setItem: (key: string, value: string) => void;
};

const memoryPrompts: PromptRecord[] = [];
const promptVotes = new Map<string, Set<string>>();

function getStorage(): StorageLike | undefined {
  const maybeStorage = (globalThis as { localStorage?: StorageLike }).localStorage;
  return maybeStorage;
}

function withDefaults(prompt: PromptRecord): PromptRecord {
  const voteCount = typeof prompt.voteCount === "number" ? prompt.voteCount : Math.max(0, prompt.usage ?? 0);
  return {
    ...prompt,
    tags: Array.isArray(prompt.tags) ? prompt.tags : [],
    voteCount,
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
    voteCount: typeof prompt.voteCount === "number" ? prompt.voteCount : 0,
  });

  const next = [created, ...readAll()];
  writeAll(sortByRecency(next));
  notify();
  return created;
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

export function votePrompt(promptId: string, voterUpn: string): PromptRecord | null {
  const voterKey = voterUpn.trim().toLowerCase();
  if (!voterKey) return null;

  const votedByPrompt = promptVotes.get(promptId) ?? new Set<string>();
  const alreadyVoted = votedByPrompt.has(voterKey);
  const now = new Date().toISOString();

  let votedPrompt: PromptRecord | null = null;
  const updated = readAll().map((prompt) => {
    if (prompt.id !== promptId) return prompt;

    if (!alreadyVoted) {
      votedByPrompt.add(voterKey);
      promptVotes.set(promptId, votedByPrompt);
    }

    const nextVoteCount = alreadyVoted
      ? prompt.voteCount ?? Math.max(0, prompt.usage)
      : (prompt.voteCount ?? Math.max(0, prompt.usage)) + 1;

    votedPrompt = {
      ...prompt,
      voteCount: nextVoteCount,
      usage: nextVoteCount,
      updatedAt: now,
    };

    return votedPrompt;
  });

  if (!votedPrompt) return null;

  writeAll(updated);
  notify();
  return votedPrompt;
}

export function seedPromptsIfEmpty(seed: PromptRecord[]) {
  const current = readAll();
  if (current.length > 0) return;
  writeAll(sortByRecency(seed));
  notify();
}
