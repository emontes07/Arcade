function toDisplayWord(word: string): string {
  const trimmed = word.trim();
  if (!trimmed) return "";

  // Keep short alphabetic tokens as acronyms (IT, HR, CRM).
  if (/^[a-z]+$/i.test(trimmed) && trimmed.length <= 3) {
    return trimmed.toUpperCase();
  }

  return trimmed.charAt(0).toUpperCase() + trimmed.slice(1).toLowerCase();
}

export function normalizeTag(tag: string): string {
  const cleaned = (tag || "").trim().replace(/\s+/g, " ");
  if (!cleaned) return "";

  return cleaned
    .split(" ")
    .map(toDisplayWord)
    .filter(Boolean)
    .join(" ");
}

export function normalizeTags(tags: string[]): string[] {
  const seen = new Set<string>();
  const normalized: string[] = [];

  for (const tag of tags || []) {
    const value = normalizeTag(tag);
    const key = value.toLowerCase();
    if (!value || seen.has(key)) continue;
    seen.add(key);
    normalized.push(value);
  }

  return normalized;
}
