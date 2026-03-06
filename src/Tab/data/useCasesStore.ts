import { UseCaseRecord } from "../models/useCase";

const KEY = "adoptionArcade.usecases.v2";

function normalizeUpn(value: string): string {
  return (value || "").trim().toLowerCase();
}

function normalizeUpnList(values: unknown): string[] {
  if (!Array.isArray(values)) return [];
  const seen = new Set<string>();
  const normalized: string[] = [];
  for (const value of values) {
    const upn = normalizeUpn(typeof value === "string" ? value : "");
    if (!upn || seen.has(upn)) continue;
    seen.add(upn);
    normalized.push(upn);
  }
  return normalized;
}

function readAll(): UseCaseRecord[] {
  try {
    const raw = localStorage.getItem(KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as UseCaseRecord[];
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function writeAll(items: UseCaseRecord[]) {
  localStorage.setItem(KEY, JSON.stringify(items));
}

function withDefaults(record: UseCaseRecord): UseCaseRecord {
  const createdAt = typeof record.createdAt === "string" && record.createdAt ? record.createdAt : new Date().toISOString();
  const updatedAt =
    typeof record.updatedAt === "string" && record.updatedAt
      ? record.updatedAt
      : createdAt;
  const votersUpn = normalizeUpnList(record.votersUpn);
  const voteCount =
    typeof record.voteCount === "number" && Number.isFinite(record.voteCount)
      ? Math.max(0, record.voteCount)
      : votersUpn.length;

  return {
    ...record,
    createdAt,
    updatedAt,
    createdByUpn: (record.createdByUpn || "").trim(),
    createdByName: (record.createdByName || "").trim(),
    voteCount: Math.max(votersUpn.length, voteCount),
    votersUpn,
    copyCount: typeof record.copyCount === "number" && Number.isFinite(record.copyCount) ? Math.max(0, record.copyCount) : 0,
  };
}

// Small pub/sub so pages refresh when you submit
type Listener = () => void;
const listeners = new Set<Listener>();
function notify() {
  listeners.forEach((l) => l());
}

export function subscribeUseCases(listener: Listener) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function addUseCase(record: UseCaseRecord) {
  const items = readAll().map(withDefaults);
  const created = withDefaults({
    ...record,
    updatedAt: record.updatedAt || record.createdAt || new Date().toISOString(),
    voteCount: typeof record.voteCount === "number" ? record.voteCount : 0,
    votersUpn: Array.isArray(record.votersUpn) ? record.votersUpn : [],
    copyCount: typeof record.copyCount === "number" ? record.copyCount : 0,
  });
  const next = [created, ...items]; // newest first
  writeAll(next);
  notify();
}

export function updateUseCase(id: string, patch: Partial<UseCaseRecord>): UseCaseRecord | null {
  const items = readAll().map(withDefaults);
  let updated: UseCaseRecord | null = null;

  const next = items.map((item) => {
    if (item.id !== id) return item;
    updated = withDefaults({
      ...item,
      ...patch,
      id: item.id,
      createdAt: item.createdAt,
      updatedAt: patch.updatedAt || new Date().toISOString(),
    });
    return updated;
  });

  if (!updated) return null;
  writeAll(next);
  notify();
  return updated;
}

export function getAllUseCases(): UseCaseRecord[] {
  return readAll()
    .map(withDefaults)
    .slice()
    .sort((a, b) => (b.createdAt ?? "").localeCompare(a.createdAt ?? ""));
}

export function getMyUseCases(upn: string): UseCaseRecord[] {
  const key = (upn || "").trim().toLowerCase();
  return getAllUseCases().filter((x) => (x.createdByUpn || "").trim().toLowerCase() === key);
}

export function clearAllUseCases() {
  writeAll([]);
  notify();
}

export function deleteUseCase(id: string): boolean {
  const current = readAll().map(withDefaults);
  const next = current.filter((item) => item.id !== id);
  if (next.length === current.length) return false;
  writeAll(next);
  notify();
  return true;
}

export function incrementUseCaseCopy(id: string): UseCaseRecord | null {
  const current = readAll().map(withDefaults);
  let updated: UseCaseRecord | null = null;

  const next = current.map((item) => {
    if (item.id !== id) return item;
    updated = withDefaults({
      ...item,
      copyCount: (item.copyCount || 0) + 1,
      updatedAt: new Date().toISOString(),
    });
    return updated;
  });

  if (!updated) return null;
  writeAll(next);
  notify();
  return updated;
}

export function toggleUseCaseVote(useCaseId: string, voterUpn: string): UseCaseRecord | null {
  const normalizedVoter = normalizeUpn(voterUpn);
  if (!normalizedVoter) return null;

  const current = readAll().map(withDefaults);
  let updated: UseCaseRecord | null = null;

  const next = current.map((item) => {
    if (item.id !== useCaseId) return item;

    const voters = normalizeUpnList(item.votersUpn);
    const existingIndex = voters.indexOf(normalizedVoter);
    const nextVoters = existingIndex >= 0
      ? voters.filter((value) => value !== normalizedVoter)
      : [...voters, normalizedVoter];

    updated = withDefaults({
      ...item,
      votersUpn: nextVoters,
      voteCount: Math.max(0, nextVoters.length),
      updatedAt: new Date().toISOString(),
    });

    return updated;
  });

  if (!updated) return null;
  writeAll(next);
  notify();
  return updated;
}
