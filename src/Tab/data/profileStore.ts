import { ProfileRecord } from "../models/profile";

// Local storage key for Profile v1 records (keyed by UPN).
const PROFILE_DATA_KEY = "adoptionArcade.profile.v1";

type StorageLike = {
  getItem: (key: string) => string | null;
  setItem: (key: string, value: string) => void;
};

type Listener = () => void;

const listeners = new Set<Listener>();
const memoryProfiles = new Map<string, ProfileRecord>();

function getStorage(): StorageLike | undefined {
  const maybeStorage = (globalThis as { localStorage?: StorageLike }).localStorage;
  return maybeStorage;
}

function normalizeText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function normalizeUpn(upn: string): string {
  return normalizeText(upn).toLowerCase();
}

function withDefaults(profile: ProfileRecord): ProfileRecord {
  const upn = normalizeText(profile.upn);
  const name = normalizeText(profile.name);
  const updatedAt = normalizeText(profile.updatedAt) || new Date().toISOString();
  const bio = normalizeText(profile.bio);
  const avatarDataUrl = normalizeText(profile.avatarDataUrl);

  return {
    upn,
    name: name || upn || "Unknown",
    bio: bio || undefined,
    avatarDataUrl: avatarDataUrl || undefined,
    updatedAt,
  };
}

function isProfileRecord(value: unknown): value is ProfileRecord {
  if (!value || typeof value !== "object") return false;
  const profile = value as Partial<ProfileRecord>;
  return (
    typeof profile.upn === "string" &&
    typeof profile.name === "string" &&
    typeof profile.updatedAt === "string"
  );
}

function readAll(): Record<string, ProfileRecord> {
  const storage = getStorage();

  if (!storage) {
    return Array.from(memoryProfiles.entries()).reduce<Record<string, ProfileRecord>>((acc, [key, profile]) => {
      acc[key] = withDefaults(profile);
      return acc;
    }, {});
  }

  try {
    const raw = storage.getItem(PROFILE_DATA_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};

    const normalized: Record<string, ProfileRecord> = {};
    for (const [key, value] of Object.entries(parsed)) {
      if (!isProfileRecord(value)) continue;
      const normalizedKey = normalizeUpn(key || value.upn);
      if (!normalizedKey) continue;
      normalized[normalizedKey] = withDefaults(value);
    }
    return normalized;
  } catch {
    return {};
  }
}

function writeAll(items: Record<string, ProfileRecord>) {
  const normalized: Record<string, ProfileRecord> = {};

  for (const [key, value] of Object.entries(items)) {
    const normalizedKey = normalizeUpn(key || value.upn);
    if (!normalizedKey) continue;
    normalized[normalizedKey] = withDefaults(value);
  }

  const storage = getStorage();
  if (!storage) {
    memoryProfiles.clear();
    for (const [key, value] of Object.entries(normalized)) {
      memoryProfiles.set(key, value);
    }
    return;
  }

  storage.setItem(PROFILE_DATA_KEY, JSON.stringify(normalized));
}

function notify() {
  listeners.forEach((listener) => listener());
}

export function subscribeProfile(listener: Listener) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function getProfile(upn: string): ProfileRecord | null {
  const key = normalizeUpn(upn);
  if (!key) return null;

  const all = readAll();
  return all[key] || null;
}

export function upsertProfile(profile: ProfileRecord): void {
  const key = normalizeUpn(profile.upn);
  if (!key) return;

  const all = readAll();
  all[key] = withDefaults({
    ...profile,
    upn: key,
    updatedAt: profile.updatedAt || new Date().toISOString(),
  });
  writeAll(all);
  notify();
}

