import { PromptRecord } from "../models/prompt";

export const PROMPTS_DATA_KEY = "adoptionArcade.prompts.data.v1";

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
  try {
    const raw = localStorage.getItem(PROMPTS_DATA_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(isPromptRecord);
  } catch {
    return [];
  }
}

function writeAll(items: PromptRecord[]) {
  localStorage.setItem(PROMPTS_DATA_KEY, JSON.stringify(items));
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

export function getAllPrompts(): PromptRecord[] {
  return sortByRecency(readAll());
}

export function addPrompt(prompt: PromptRecord): void {
  const next = [prompt, ...readAll()];
  writeAll(sortByRecency(next));
  notify();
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

export function seedPromptsIfEmpty(seed: PromptRecord[]) {
  const current = readAll();
  if (current.length > 0) return;
  writeAll(sortByRecency(seed));
  notify();
}
