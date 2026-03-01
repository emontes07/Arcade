export const COMMUNITY_DEPARTMENT = "Community shared";

export const PROMPT_APP_OPTIONS: string[] = [
  "General",
  "Teams",
  "Outlook",
  "SharePoint",
  "Word",
  "Excel",
  "PowerPoint",
  "OneNote",
  "Copilot",
];

export const PROMPT_DEPARTMENT_OPTIONS: string[] = [
  "General",
  "Sales",
  "Marketing",
  "Finance",
  "HR",
  "IT",
  "Operations",
  "Legal",
];

export const OFFICIAL_DEPARTMENT_OPTIONS: string[] = [
  "IT",
  "HR",
  "Sales",
  "Marketing",
  "Finance",
  "Operations",
  "Customer Service",
  "Other",
];

export const AGENT_DEPARTMENT_OPTIONS: string[] = [
  COMMUNITY_DEPARTMENT,
  ...OFFICIAL_DEPARTMENT_OPTIONS,
];

export const AGENT_TAG_OPTIONS: string[] = [
  "Sales",
  "Email",
  "CRM",
  "HR",
  "Onboarding",
  "IT",
  "Support",
  "Tickets",
  "Finance",
  "Operations",
  "Policy",
  "Knowledge",
];

// Backward-compatible aliases used in existing prompt submit flow.
export const APP_OPTIONS = PROMPT_APP_OPTIONS;
export const DEPARTMENT_OPTIONS = PROMPT_DEPARTMENT_OPTIONS;

function toDisplayWord(word: string): string {
  const cleaned = word.trim();
  if (!cleaned) return "";

  if (/^[a-z]+$/i.test(cleaned) && cleaned.length <= 3) {
    return cleaned.toUpperCase();
  }

  return cleaned.charAt(0).toUpperCase() + cleaned.slice(1).toLowerCase();
}

export function normalizeLabel(value: string): string {
  const cleaned = (value || "").trim().replace(/\s+/g, " ");
  if (!cleaned) return "";

  return cleaned
    .split(" ")
    .map(toDisplayWord)
    .filter(Boolean)
    .join(" ");
}

export function normalizeTag(tag: string): string {
  return normalizeLabel(tag);
}

export function normalizeTags(tags: readonly string[]): string[] {
  const seen = new Set<string>();
  const normalized: string[] = [];

  for (const raw of tags || []) {
    const value = normalizeTag(raw);
    const key = value.toLowerCase();
    if (!value || seen.has(key)) continue;
    seen.add(key);
    normalized.push(value);
  }

  return normalized;
}

export function dedupeTags(tags: readonly string[]): string[] {
  return normalizeTags(tags);
}

export function normalizeDepartment(value: string): string {
  const normalized = normalizeLabel(value);
  if (!normalized) return COMMUNITY_DEPARTMENT;

  const known = AGENT_DEPARTMENT_OPTIONS.find(
    (option) => option.toLowerCase() === normalized.toLowerCase()
  );
  return known || normalized;
}
