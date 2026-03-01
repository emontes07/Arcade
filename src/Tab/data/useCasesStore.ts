import { UseCaseRecord } from "../models/useCase";

const KEY = "adoptionArcade.usecases.v1";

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
  const items = readAll();
  const next = [record, ...items]; // newest first
  writeAll(next);
  notify();
}

export function updateUseCase(id: string, patch: Partial<UseCaseRecord>): UseCaseRecord | null {
  const items = readAll();
  let updated: UseCaseRecord | null = null;

  const next = items.map((item) => {
    if (item.id !== id) return item;
    updated = {
      ...item,
      ...patch,
      id: item.id,
    };
    return updated;
  });

  if (!updated) return null;
  writeAll(next);
  notify();
  return updated;
}

export function getAllUseCases(): UseCaseRecord[] {
  return readAll().slice().sort((a, b) => (b.createdAt ?? "").localeCompare(a.createdAt ?? ""));
}

export function getMyUseCases(upn: string): UseCaseRecord[] {
  const key = (upn || "").trim().toLowerCase();
  return getAllUseCases().filter((x) => (x.createdByUpn || "").trim().toLowerCase() === key);
}

export function clearAllUseCases() {
  writeAll([]);
  notify();
}
