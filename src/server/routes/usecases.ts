import express from "express";
import fs from "fs";
import path from "path";
import { randomUUID } from "crypto";

import {
  BusinessImpact,
  Ease,
  Technology,
  TimeSaved,
  UseCaseCategory,
  UseCaseCommentRecord,
  UseCaseFunction,
  UseCaseRecord,
} from "../../Tab/models/useCase";
import { getDataProviderMode } from "../data/providerFactory";
import { graphFetch } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";

const USECASES_LIST_TITLE = "UseCases";
const COMMENTS_LIST_TITLE = "UseCaseComments";
const CACHE_TTL_MS = 10 * 60 * 1000;
const INVALID_SHAREPOINT_ID_MESSAGE = "Invalid SharePoint item id. This use case is not backed by SharePoint.";
const SHAREPOINT_ITEM_ID_PATTERN = /^\d+$/;

const uploadsDir = path.join(process.cwd(), "dist", "uploads");
const useCasesIndexPath = path.join(uploadsDir, "usecases.json");
const commentsIndexPath = path.join(uploadsDir, "usecase-comments.json");

const USE_CASE_FUNCTIONS: readonly UseCaseFunction[] = [
  "People Leader",
  "Sales",
  "Marketing",
  "Finance",
  "HR",
  "IT",
  "Operations",
  "Customer Service",
  "Other",
];

const USE_CASE_CATEGORIES: readonly UseCaseCategory[] = [
  "Personal Productivity",
  "Customer Experience",
  "Process Automation",
  "Knowledge Management",
  "Communication",
  "Reporting & Analytics",
  "Other",
];

const TECHNOLOGY_VALUES: readonly Technology[] = [
  "Microsoft 365 Copilot",
  "Copilot in Teams",
  "Copilot in Outlook",
  "Copilot in Word",
  "Copilot in Excel",
  "Copilot in PowerPoint",
  "Copilot Studio",
  "Power Automate",
  "SharePoint",
  "Other",
];

const TIME_SAVED_VALUES: readonly TimeSaved[] = [
  "< 1 hour",
  "1–2 hours",
  "3–5 hours",
  "6–10 hours",
  "10+ hours",
];

const EASE_VALUES: readonly Ease[] = [
  "Easy (no setup)",
  "Medium (some setup)",
  "Hard (technical / change mgmt)",
];

const BUSINESS_IMPACT_VALUES: readonly BusinessImpact[] = ["Low", "Medium", "High", "Critical"];

type SharePointListItem = {
  id?: unknown;
  fields?: Record<string, unknown> | null;
};

type LocalIndex = {
  useCases: UseCaseRecord[];
  comments: UseCaseCommentRecord[];
};

type UseCasesFieldMap = {
  title: "Title";
  useCaseName?: string;
  summary?: string;
  problem?: string;
  challenge?: string;
  solution?: string;
  impact?: string;
  promptActivity?: string;
  department?: string;
  function?: string;
  category?: string;
  tags?: string;
  createdByUpn?: string;
  createdByName?: string;
  createdAt?: string;
  updatedAt?: string;
  upvoteCount?: string;
  votersUpn?: string;
  copyCount?: string;
  arcadeId?: string;
  isOfficial?: string;
  technology?: string;
  timeSavedPerWeek?: string;
  easeOfImplementation?: string;
  businessImpact?: string;
};

type CommentsFieldMap = {
  useCaseId: string;
  commentText: string;
  createdByUpn: string;
  createdByName: string;
  createdAt: string;
};

type UseCasesFieldCache = {
  fields: UseCasesFieldMap;
  expiresAt: number;
};

type CommentsFieldCache = {
  fields: CommentsFieldMap;
  expiresAt: number;
};

let useCasesFieldCache: UseCasesFieldCache | null = null;
let commentsFieldCache: CommentsFieldCache | null = null;

function makeId(): string {
  if (typeof randomUUID === "function") return randomUUID();
  return `uc-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function toInt(value: unknown, fallback = 0): number {
  if (typeof value === "number" && Number.isFinite(value)) return Math.max(0, Math.round(value));
  if (typeof value === "string") {
    const parsed = Number.parseInt(value, 10);
    if (Number.isFinite(parsed)) return Math.max(0, parsed);
  }
  return fallback;
}

function normalizeFieldKey(value: string): string {
  return value.trim().toLowerCase();
}

function isSharePointId(value: string): boolean {
  return SHAREPOINT_ITEM_ID_PATTERN.test(value);
}

function splitDelimited(input: string): string[] {
  const trimmed = input.trim();
  if (!trimmed) return [];

  if (trimmed.startsWith("[") && trimmed.endsWith("]")) {
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (Array.isArray(parsed)) {
        return parsed
          .map((item) => String(item ?? "").trim())
          .filter(Boolean);
      }
    } catch {
      // Fall through to delimiter split.
    }
  }

  return trimmed
    .split(/[,\n]+/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function dedupeStrings(values: string[]): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const value of values) {
    const normalized = toText(value);
    const key = normalized.toLowerCase();
    if (!normalized || seen.has(key)) continue;
    seen.add(key);
    result.push(normalized);
  }
  return result;
}

function parseStringArray(value: unknown): string[] {
  if (Array.isArray(value)) {
    return dedupeStrings(value.map((item) => String(item ?? "")));
  }
  return dedupeStrings(splitDelimited(toText(value)));
}

function serializeStringArray(values: string[]): string {
  return JSON.stringify(dedupeStrings(values));
}

function normalizeUseCaseFunction(value: string): UseCaseFunction {
  const trimmed = toText(value);
  const match = USE_CASE_FUNCTIONS.find((item) => item.toLowerCase() === trimmed.toLowerCase());
  return match || "Other";
}

function normalizeUseCaseCategory(value: string): UseCaseCategory {
  const trimmed = toText(value);
  const match = USE_CASE_CATEGORIES.find((item) => item.toLowerCase() === trimmed.toLowerCase());
  return match || "Other";
}

function normalizeEnumValue<T extends string>(value: string, options: readonly T[]): T | undefined {
  const trimmed = toText(value);
  if (!trimmed) return undefined;
  return options.find((item) => item.toLowerCase() === trimmed.toLowerCase());
}

function normalizeUpnList(values: unknown): string[] {
  return dedupeStrings(parseStringArray(values));
}

function sortByCreatedAtDesc<T extends { createdAt: string }>(items: T[]): T[] {
  return items.slice().sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

function ensureUploadsDir() {
  fs.mkdirSync(uploadsDir, { recursive: true });
}

function readLocalIndex(): LocalIndex {
  ensureUploadsDir();
  const index: LocalIndex = { useCases: [], comments: [] };

  try {
    if (fs.existsSync(useCasesIndexPath)) {
      const raw = fs.readFileSync(useCasesIndexPath, "utf-8");
      const parsed = JSON.parse(raw) as unknown;
      if (Array.isArray(parsed)) {
        index.useCases = parsed.map((item) => normalizeUseCaseRecord(item as Partial<UseCaseRecord>));
      }
    }
  } catch {
    index.useCases = [];
  }

  try {
    if (fs.existsSync(commentsIndexPath)) {
      const raw = fs.readFileSync(commentsIndexPath, "utf-8");
      const parsed = JSON.parse(raw) as unknown;
      if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
        const record = parsed as Record<string, unknown>;
        index.comments = Object.values(record)
          .flatMap((value) => (Array.isArray(value) ? value : []))
          .filter(isUseCaseCommentRecord)
          .map(normalizeCommentRecord);
      } else if (Array.isArray(parsed)) {
        index.comments = parsed.filter(isUseCaseCommentRecord).map(normalizeCommentRecord);
      }
    }
  } catch {
    index.comments = [];
  }

  return index;
}

function writeLocalUseCases(items: UseCaseRecord[]) {
  ensureUploadsDir();
  fs.writeFileSync(useCasesIndexPath, JSON.stringify(items, null, 2));
}

function writeLocalComments(items: UseCaseCommentRecord[]) {
  ensureUploadsDir();
  const grouped = items.reduce<Record<string, UseCaseCommentRecord[]>>((acc, comment) => {
    const key = comment.useCaseId;
    if (!acc[key]) acc[key] = [];
    acc[key].push(comment);
    return acc;
  }, {});
  fs.writeFileSync(commentsIndexPath, JSON.stringify(grouped, null, 2));
}

function normalizeUseCaseRecord(value: Partial<UseCaseRecord>): UseCaseRecord {
  const votersUpn = normalizeUpnList(value.votersUpn || []);
  const createdAt = toText(value.createdAt) || new Date().toISOString();
  const updatedAt = toText(value.updatedAt) || createdAt;

  return {
    id: toText(value.id) || makeId(),
    createdAt,
    updatedAt,
    createdByUpn: toText(value.createdByUpn) || "unknown@unknown",
    createdByName: toText(value.createdByName) || "Unknown",
    voteCount: Math.max(votersUpn.length, toInt(value.voteCount, votersUpn.length)),
    votersUpn,
    copyCount: toInt(value.copyCount, 0),
    function: normalizeUseCaseFunction(toText(value.function)),
    category: normalizeUseCaseCategory(toText(value.category)),
    useCaseName: toText(value.useCaseName) || "Untitled use case",
    challenge: toText(value.challenge),
    solution: toText(value.solution),
    promptActivity: toText(value.promptActivity),
    technology: normalizeEnumValue(toText(value.technology), TECHNOLOGY_VALUES),
    timeSavedPerWeek: normalizeEnumValue(toText(value.timeSavedPerWeek), TIME_SAVED_VALUES),
    easeOfImplementation: normalizeEnumValue(toText(value.easeOfImplementation), EASE_VALUES),
    businessImpact: normalizeEnumValue(toText(value.businessImpact), BUSINESS_IMPACT_VALUES),
    notes: Array.isArray(value.notes) ? value.notes : undefined,
  };
}

function normalizeCommentRecord(value: UseCaseCommentRecord): UseCaseCommentRecord {
  return {
    id: toText(value.id) || makeId(),
    useCaseId: toText(value.useCaseId),
    commentText: toText(value.commentText),
    createdByUpn: toText(value.createdByUpn) || "unknown@unknown",
    createdByName: toText(value.createdByName) || "Unknown",
    createdAt: toText(value.createdAt) || new Date().toISOString(),
  };
}

function isUseCaseCommentRecord(value: unknown): value is UseCaseCommentRecord {
  if (!value || typeof value !== "object") return false;
  const item = value as Partial<UseCaseCommentRecord>;
  return (
    typeof item.id === "string"
    && typeof item.useCaseId === "string"
    && typeof item.commentText === "string"
    && typeof item.createdByUpn === "string"
    && typeof item.createdByName === "string"
    && typeof item.createdAt === "string"
  );
}

function listLocalUseCases(): UseCaseRecord[] {
  return sortByCreatedAtDesc(readLocalIndex().useCases.map(normalizeUseCaseRecord));
}

function createLocalUseCase(record: UseCaseRecord): UseCaseRecord {
  const index = readLocalIndex();
  const created = normalizeUseCaseRecord(record);
  const next = [created, ...index.useCases.map(normalizeUseCaseRecord).filter((item) => item.id !== created.id)];
  writeLocalUseCases(next);
  return created;
}

function updateLocalUseCase(id: string, patch: Partial<UseCaseRecord>): UseCaseRecord | null {
  const index = readLocalIndex();
  let updated: UseCaseRecord | null = null;

  const next = index.useCases.map((item) => {
    if (item.id !== id) return normalizeUseCaseRecord(item);
    updated = normalizeUseCaseRecord({
      ...item,
      ...patch,
      id: item.id,
      createdAt: item.createdAt,
      updatedAt: new Date().toISOString(),
    });
    return updated;
  });

  if (!updated) return null;
  writeLocalUseCases(next);
  return updated;
}

function deleteLocalUseCase(id: string): boolean {
  const index = readLocalIndex();
  const nextUseCases = index.useCases.filter((item) => item.id !== id);
  if (nextUseCases.length === index.useCases.length) return false;
  writeLocalUseCases(nextUseCases);

  const nextComments = index.comments.filter((comment) => comment.useCaseId !== id);
  writeLocalComments(nextComments);
  return true;
}

function toggleLocalUseCaseVote(id: string, voterUpn: string): UseCaseRecord | null {
  const normalizedVoter = toText(voterUpn).toLowerCase();
  if (!normalizedVoter) return null;

  const index = readLocalIndex();
  let updated: UseCaseRecord | null = null;

  const next = index.useCases.map((item) => {
    if (item.id !== id) return normalizeUseCaseRecord(item);
    const voters = normalizeUpnList(item.votersUpn);
    const exists = voters.includes(normalizedVoter);
    const nextVoters = exists
      ? voters.filter((value) => value !== normalizedVoter)
      : [...voters, normalizedVoter];
    updated = normalizeUseCaseRecord({
      ...item,
      votersUpn: nextVoters,
      voteCount: nextVoters.length,
      updatedAt: new Date().toISOString(),
    });
    return updated;
  });

  if (!updated) return null;
  writeLocalUseCases(next);
  return updated;
}

function listLocalComments(useCaseId: string): UseCaseCommentRecord[] {
  const comments = readLocalIndex().comments.filter((comment) => comment.useCaseId === useCaseId);
  return sortByCreatedAtDesc(comments.map(normalizeCommentRecord));
}

function appendLocalComment(comment: UseCaseCommentRecord): UseCaseCommentRecord {
  const normalized = normalizeCommentRecord(comment);
  const index = readLocalIndex();
  const next = [...index.comments, normalized];
  writeLocalComments(next);
  return normalized;
}

function mapColumnsByDisplayAndName(
  columns: Array<{ name?: unknown; displayName?: unknown }>
): { byDisplay: Map<string, string>; byName: Map<string, string> } {
  const byDisplay = new Map<string, string>();
  const byName = new Map<string, string>();

  for (const column of columns) {
    const name = toText(column.name);
    const displayName = toText(column.displayName);
    if (name) {
      byName.set(normalizeFieldKey(name), name);
    }
    if (displayName && name) {
      byDisplay.set(normalizeFieldKey(displayName), name);
    }
  }

  return { byDisplay, byName };
}

function resolveColumnName(
  maps: { byDisplay: Map<string, string>; byName: Map<string, string> },
  candidates: string[],
  label: string,
  required = true
): string | undefined {
  for (const candidate of candidates) {
    const key = normalizeFieldKey(candidate);
    if (maps.byDisplay.has(key)) return maps.byDisplay.get(key)!;
    if (maps.byName.has(key)) return maps.byName.get(key)!;
  }
  if (!required) return undefined;
  throw new Error(`UseCases schema mismatch: missing required field "${label}".`);
}

function sanitizeWritableFieldName(fieldName: string): string {
  const normalized = normalizeFieldKey(fieldName);
  if (normalized === "linktitle" || normalized === "linktitlenomenu") {
    return "Title";
  }
  return fieldName;
}

function assertNoReadOnlyTitleField(fields: Record<string, unknown>) {
  const invalid = Object.keys(fields).find((key) => {
    const normalized = normalizeFieldKey(key);
    return normalized === "linktitle" || normalized === "linktitlenomenu";
  });
  if (invalid) {
    throw new Error(`Refusing to write read-only field '${invalid}'. Use Title instead.`);
  }
}

async function resolveUseCasesFieldMap(siteId: string, listId: string): Promise<UseCasesFieldMap> {
  const now = Date.now();
  if (useCasesFieldCache && useCasesFieldCache.expiresAt > now) {
    return useCasesFieldCache.fields;
  }

  const columnsPayload = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/columns?$select=name,displayName&$top=200`
  )) as { value?: Array<{ name?: unknown; displayName?: unknown }> } | null;
  const columns = Array.isArray(columnsPayload?.value) ? columnsPayload.value : [];
  const maps = mapColumnsByDisplayAndName(columns);

  const resolvedTitle =
    resolveColumnName(maps, ["Title"], "Title")
    || "Title";

  const fields: UseCasesFieldMap = {
    title: sanitizeWritableFieldName(resolvedTitle) as "Title",
    useCaseName: resolveColumnName(maps, ["UseCaseName", "Use Case Name"], "UseCaseName", false),
    summary: resolveColumnName(maps, ["Summary"], "Summary", false),
    problem: resolveColumnName(maps, ["Problem"], "Problem", false),
    challenge: resolveColumnName(maps, ["Challenge"], "Challenge", false),
    solution: resolveColumnName(maps, ["Solution"], "Solution", false),
    impact: resolveColumnName(maps, ["Impact"], "Impact", false),
    promptActivity: resolveColumnName(maps, ["PromptActivity", "Prompt Activity"], "PromptActivity", false),
    department: resolveColumnName(maps, ["Department"], "Department", false),
    function: resolveColumnName(maps, ["Function"], "Function", false),
    category: resolveColumnName(maps, ["Category"], "Category", false),
    tags: resolveColumnName(maps, ["Tags"], "Tags", false),
    createdByUpn: resolveColumnName(maps, ["CreatedByUpn", "Created By UPN"], "CreatedByUpn", false),
    createdByName: resolveColumnName(maps, ["CreatedByName", "Created By Name"], "CreatedByName", false),
    createdAt: resolveColumnName(maps, ["CreatedAt", "Created At"], "CreatedAt", false),
    updatedAt: resolveColumnName(maps, ["UpdatedAt", "Updated At"], "UpdatedAt", false),
    upvoteCount: resolveColumnName(maps, ["UpvoteCount", "Upvote Count"], "UpvoteCount", false),
    votersUpn: resolveColumnName(maps, ["VotersUpn", "Voters UPN"], "VotersUpn", false),
    copyCount: resolveColumnName(maps, ["CopyCount", "UsageCount"], "CopyCount", false),
    arcadeId: resolveColumnName(maps, ["ArcadeId", "Arcade Id"], "ArcadeId", false),
    isOfficial: resolveColumnName(maps, ["IsOfficial", "Is_x0020_Official"], "IsOfficial", false),
    technology: resolveColumnName(maps, ["Technology"], "Technology", false),
    timeSavedPerWeek: resolveColumnName(maps, ["TimeSavedPerWeek", "Time Saved Per Week"], "TimeSavedPerWeek", false),
    easeOfImplementation: resolveColumnName(maps, ["EaseOfImplementation", "Ease Of Implementation"], "EaseOfImplementation", false),
    businessImpact: resolveColumnName(maps, ["BusinessImpact", "Business Impact"], "BusinessImpact", false),
  };

  useCasesFieldCache = {
    fields,
    expiresAt: now + CACHE_TTL_MS,
  };

  return fields;
}

async function resolveCommentsFieldMap(siteId: string, listId: string): Promise<CommentsFieldMap> {
  const now = Date.now();
  if (commentsFieldCache && commentsFieldCache.expiresAt > now) {
    return commentsFieldCache.fields;
  }

  const columnsPayload = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/columns?$select=name,displayName&$top=200`
  )) as { value?: Array<{ name?: unknown; displayName?: unknown }> } | null;
  const columns = Array.isArray(columnsPayload?.value) ? columnsPayload.value : [];
  const maps = mapColumnsByDisplayAndName(columns);

  const fields: CommentsFieldMap = {
    useCaseId: resolveColumnName(maps, ["UseCaseId", "Use Case Id"], "UseCaseId")!,
    commentText: resolveColumnName(maps, ["CommentText", "Comment Text"], "CommentText")!,
    createdByUpn: resolveColumnName(maps, ["CreatedByUpn", "Created By UPN"], "CreatedByUpn")!,
    createdByName: resolveColumnName(maps, ["CreatedByName", "Created By Name"], "CreatedByName")!,
    createdAt: resolveColumnName(maps, ["CreatedAt", "Created At"], "CreatedAt")!,
  };

  commentsFieldCache = {
    fields,
    expiresAt: now + CACHE_TTL_MS,
  };

  return fields;
}

function fieldValue(fields: Record<string, unknown>, fieldName?: string): unknown {
  if (!fieldName) return undefined;
  return fields[fieldName];
}

function buildUseCaseFromBody(body: Record<string, unknown>, existing?: UseCaseRecord): UseCaseRecord {
  const tags = parseStringArray(body.tags);
  const functionValue = toText(body.function) || toText(body.department) || existing?.function || "Other";
  const categoryValue = toText(body.category) || tags[0] || existing?.category || "Other";
  const useCaseName = toText(body.useCaseName) || toText(body.title) || toText(body.summary) || existing?.useCaseName || "";
  const challenge = toText(body.challenge) || toText(body.problem) || existing?.challenge || "";
  const solution = toText(body.solution) || existing?.solution || "";
  const promptActivity = toText(body.promptActivity) || toText(body.impact) || existing?.promptActivity || "";
  const createdAt = existing?.createdAt || toText(body.createdAt) || new Date().toISOString();

  return normalizeUseCaseRecord({
    ...existing,
    id: existing?.id || toText(body.id) || makeId(),
    function: normalizeUseCaseFunction(functionValue),
    category: normalizeUseCaseCategory(categoryValue),
    useCaseName,
    challenge,
    solution,
    promptActivity,
    technology:
      normalizeEnumValue(toText(body.technology), TECHNOLOGY_VALUES)
      || existing?.technology,
    timeSavedPerWeek:
      normalizeEnumValue(toText(body.timeSavedPerWeek), TIME_SAVED_VALUES)
      || existing?.timeSavedPerWeek,
    easeOfImplementation:
      normalizeEnumValue(toText(body.easeOfImplementation), EASE_VALUES)
      || existing?.easeOfImplementation,
    businessImpact:
      normalizeEnumValue(toText(body.businessImpact), BUSINESS_IMPACT_VALUES)
      || existing?.businessImpact,
    createdByUpn: toText(body.createdByUpn) || existing?.createdByUpn || "",
    createdByName: toText(body.createdByName) || existing?.createdByName || "",
    createdAt,
    updatedAt: new Date().toISOString(),
    voteCount: toInt(body.voteCount ?? body.upvoteCount, existing?.voteCount || 0),
    votersUpn: parseStringArray(body.votersUpn).length > 0 ? parseStringArray(body.votersUpn) : existing?.votersUpn || [],
    copyCount: toInt(body.copyCount, existing?.copyCount || 0),
  });
}

function validateCreatePayload(record: UseCaseRecord): string[] {
  const required: string[] = [];
  if (!toText(record.useCaseName)) required.push("useCaseName");
  if (!toText(record.challenge)) required.push("challenge");
  if (!toText(record.solution)) required.push("solution");
  if (!toText(record.promptActivity)) required.push("promptActivity");
  if (!toText(record.createdByUpn)) required.push("createdByUpn");
  if (!toText(record.createdByName)) required.push("createdByName");
  return required;
}

function mapSharePointUseCase(item: SharePointListItem, fieldsMap: UseCasesFieldMap): UseCaseRecord | null {
  const fields = item.fields && typeof item.fields === "object" ? item.fields : null;
  if (!fields) return null;

  const title = toText(fieldValue(fields, fieldsMap.title));
  const useCaseName = toText(fieldValue(fields, fieldsMap.useCaseName));
  const summary = toText(fieldValue(fields, fieldsMap.summary));
  const problem = toText(fieldValue(fields, fieldsMap.problem));
  const challenge = toText(fieldValue(fields, fieldsMap.challenge));
  const solution = toText(fieldValue(fields, fieldsMap.solution));
  const impact = toText(fieldValue(fields, fieldsMap.impact));
  const promptActivity = toText(fieldValue(fields, fieldsMap.promptActivity));

  const tags = parseStringArray(fieldValue(fields, fieldsMap.tags));
  const functionValue = toText(fieldValue(fields, fieldsMap.function))
    || toText(fieldValue(fields, fieldsMap.department));
  const categoryValue = toText(fieldValue(fields, fieldsMap.category)) || tags[0];

  const votersUpn = normalizeUpnList(fieldValue(fields, fieldsMap.votersUpn));
  const createdAt = toText(fieldValue(fields, fieldsMap.createdAt)) || new Date().toISOString();
  const updatedAt = toText(fieldValue(fields, fieldsMap.updatedAt)) || createdAt;

  const arcadeId = toText(fieldValue(fields, fieldsMap.arcadeId));
  const itemId = toText(item.id);
  const modelId = itemId || arcadeId || makeId();

  return normalizeUseCaseRecord({
    id: modelId,
    createdAt,
    updatedAt,
    createdByUpn: toText(fieldValue(fields, fieldsMap.createdByUpn)),
    createdByName: toText(fieldValue(fields, fieldsMap.createdByName)),
    voteCount: toInt(fieldValue(fields, fieldsMap.upvoteCount), votersUpn.length),
    votersUpn,
    copyCount: toInt(fieldValue(fields, fieldsMap.copyCount), 0),
    function: normalizeUseCaseFunction(functionValue),
    category: normalizeUseCaseCategory(categoryValue),
    useCaseName: useCaseName || title || summary || "Untitled use case",
    challenge: challenge || problem || summary || "",
    solution: solution || "",
    promptActivity: promptActivity || impact || solution || "",
    technology: normalizeEnumValue(toText(fieldValue(fields, fieldsMap.technology)), TECHNOLOGY_VALUES),
    timeSavedPerWeek: normalizeEnumValue(toText(fieldValue(fields, fieldsMap.timeSavedPerWeek)), TIME_SAVED_VALUES),
    easeOfImplementation: normalizeEnumValue(toText(fieldValue(fields, fieldsMap.easeOfImplementation)), EASE_VALUES),
    businessImpact: normalizeEnumValue(toText(fieldValue(fields, fieldsMap.businessImpact)), BUSINESS_IMPACT_VALUES),
  });
}

function toSharePointUseCaseFields(
  record: UseCaseRecord,
  fieldsMap: UseCasesFieldMap,
  mode: "create" | "update"
): Record<string, unknown> {
  const fields: Record<string, unknown> = {
    Title: record.useCaseName,
  };

  if (fieldsMap.useCaseName) fields[sanitizeWritableFieldName(fieldsMap.useCaseName)] = record.useCaseName;
  if (fieldsMap.summary) fields[sanitizeWritableFieldName(fieldsMap.summary)] = record.useCaseName;
  if (fieldsMap.problem) fields[sanitizeWritableFieldName(fieldsMap.problem)] = record.challenge;
  if (fieldsMap.challenge) fields[sanitizeWritableFieldName(fieldsMap.challenge)] = record.challenge;
  if (fieldsMap.solution) fields[sanitizeWritableFieldName(fieldsMap.solution)] = record.solution;
  if (fieldsMap.impact) fields[sanitizeWritableFieldName(fieldsMap.impact)] = record.promptActivity;
  if (fieldsMap.promptActivity) fields[sanitizeWritableFieldName(fieldsMap.promptActivity)] = record.promptActivity;
  if (fieldsMap.department) fields[sanitizeWritableFieldName(fieldsMap.department)] = record.function;
  if (fieldsMap.function) fields[sanitizeWritableFieldName(fieldsMap.function)] = record.function;
  if (fieldsMap.category) fields[sanitizeWritableFieldName(fieldsMap.category)] = record.category;
  if (fieldsMap.tags) fields[sanitizeWritableFieldName(fieldsMap.tags)] = serializeStringArray([record.category]);
  if (fieldsMap.createdByUpn && (mode === "create" || toText(record.createdByUpn))) {
    fields[sanitizeWritableFieldName(fieldsMap.createdByUpn)] = record.createdByUpn;
  }
  if (fieldsMap.createdByName && (mode === "create" || toText(record.createdByName))) {
    fields[sanitizeWritableFieldName(fieldsMap.createdByName)] = record.createdByName;
  }
  if (fieldsMap.createdAt && mode === "create") fields[sanitizeWritableFieldName(fieldsMap.createdAt)] = record.createdAt;
  if (fieldsMap.updatedAt) fields[sanitizeWritableFieldName(fieldsMap.updatedAt)] = new Date().toISOString();
  if (fieldsMap.upvoteCount) fields[sanitizeWritableFieldName(fieldsMap.upvoteCount)] = record.voteCount;
  if (fieldsMap.votersUpn) fields[sanitizeWritableFieldName(fieldsMap.votersUpn)] = serializeStringArray(record.votersUpn || []);
  if (fieldsMap.copyCount) fields[sanitizeWritableFieldName(fieldsMap.copyCount)] = record.copyCount || 0;
  if (fieldsMap.arcadeId && !isSharePointId(record.id)) fields[sanitizeWritableFieldName(fieldsMap.arcadeId)] = record.id;
  if (fieldsMap.technology && record.technology) fields[sanitizeWritableFieldName(fieldsMap.technology)] = record.technology;
  if (fieldsMap.timeSavedPerWeek && record.timeSavedPerWeek) fields[sanitizeWritableFieldName(fieldsMap.timeSavedPerWeek)] = record.timeSavedPerWeek;
  if (fieldsMap.easeOfImplementation && record.easeOfImplementation) fields[sanitizeWritableFieldName(fieldsMap.easeOfImplementation)] = record.easeOfImplementation;
  if (fieldsMap.businessImpact && record.businessImpact) fields[sanitizeWritableFieldName(fieldsMap.businessImpact)] = record.businessImpact;

  assertNoReadOnlyTitleField(fields);

  return fields;
}

async function listSharePointUseCases(): Promise<UseCaseRecord[]> {
  const siteId = await getSiteId();
  const listId = await getListId(USECASES_LIST_TITLE);
  const fieldsMap = await resolveUseCasesFieldMap(siteId, listId);
  const payload = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=500`
  )) as { value?: SharePointListItem[] } | null;
  const items = Array.isArray(payload?.value) ? payload.value : [];
  const useCases = items
    .map((item) => mapSharePointUseCase(item, fieldsMap))
    .filter((item): item is UseCaseRecord => !!item);
  return sortByCreatedAtDesc(useCases);
}

async function getSharePointUseCaseById(id: string): Promise<UseCaseRecord | null> {
  const siteId = await getSiteId();
  const listId = await getListId(USECASES_LIST_TITLE);
  const fieldsMap = await resolveUseCasesFieldMap(siteId, listId);

  const item = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/items/${id}?$expand=fields`
  )) as SharePointListItem | null;
  return item ? mapSharePointUseCase(item, fieldsMap) : null;
}

async function createSharePointUseCase(record: UseCaseRecord): Promise<UseCaseRecord> {
  const siteId = await getSiteId();
  const listId = await getListId(USECASES_LIST_TITLE);
  const fieldsMap = await resolveUseCasesFieldMap(siteId, listId);
  const fields = toSharePointUseCaseFields(record, fieldsMap, "create");

  const created = (await graphFetch(`/sites/${siteId}/lists/${listId}/items?$expand=fields`, {
    method: "POST",
    body: JSON.stringify({ fields }),
  })) as SharePointListItem | null;

  const mapped = created ? mapSharePointUseCase(created, fieldsMap) : null;
  if (!mapped) {
    throw new Error("Failed to create use case in SharePoint.");
  }
  return mapped;
}

async function updateSharePointUseCase(id: string, patch: Partial<UseCaseRecord>): Promise<UseCaseRecord | null> {
  const existing = await getSharePointUseCaseById(id);
  if (!existing) return null;

  const merged = normalizeUseCaseRecord({
    ...existing,
    ...patch,
    id: existing.id,
    createdAt: existing.createdAt,
    createdByUpn: toText(patch.createdByUpn) || existing.createdByUpn,
    createdByName: toText(patch.createdByName) || existing.createdByName,
  });

  const siteId = await getSiteId();
  const listId = await getListId(USECASES_LIST_TITLE);
  const fieldsMap = await resolveUseCasesFieldMap(siteId, listId);
  const fields = toSharePointUseCaseFields(merged, fieldsMap, "update");

  await graphFetch(`/sites/${siteId}/lists/${listId}/items/${id}/fields`, {
    method: "PATCH",
    body: JSON.stringify(fields),
  });

  return getSharePointUseCaseById(id);
}

async function deleteSharePointUseCase(id: string): Promise<void> {
  const siteId = await getSiteId();
  const listId = await getListId(USECASES_LIST_TITLE);
  await graphFetch(`/sites/${siteId}/lists/${listId}/items/${id}`, {
    method: "DELETE",
  });
}

async function toggleSharePointUseCaseVote(id: string, voterUpn: string): Promise<UseCaseRecord | null> {
  const existing = await getSharePointUseCaseById(id);
  if (!existing) return null;
  const voter = toText(voterUpn).toLowerCase();
  if (!voter) return existing;

  const voters = normalizeUpnList(existing.votersUpn);
  const hasVoted = voters.includes(voter);
  const nextVoters = hasVoted ? voters.filter((value) => value !== voter) : [...voters, voter];

  const updated = await updateSharePointUseCase(id, {
    votersUpn: nextVoters,
    voteCount: nextVoters.length,
    updatedAt: new Date().toISOString(),
  });
  return updated;
}

function mapSharePointComment(item: SharePointListItem, fieldsMap: CommentsFieldMap): UseCaseCommentRecord | null {
  const fields = item.fields && typeof item.fields === "object" ? item.fields : null;
  if (!fields) return null;

  const useCaseId = toText(fieldValue(fields, fieldsMap.useCaseId));
  const commentText = toText(fieldValue(fields, fieldsMap.commentText));
  if (!useCaseId || !commentText) return null;

  return normalizeCommentRecord({
    id: toText(item.id) || makeId(),
    useCaseId,
    commentText,
    createdByUpn: toText(fieldValue(fields, fieldsMap.createdByUpn)),
    createdByName: toText(fieldValue(fields, fieldsMap.createdByName)),
    createdAt: toText(fieldValue(fields, fieldsMap.createdAt)),
  });
}

async function listSharePointComments(useCaseId: string): Promise<UseCaseCommentRecord[]> {
  const siteId = await getSiteId();
  const listId = await getListId(COMMENTS_LIST_TITLE);
  const fieldsMap = await resolveCommentsFieldMap(siteId, listId);

  const payload = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=500`
  )) as { value?: SharePointListItem[] } | null;
  const items = Array.isArray(payload?.value) ? payload.value : [];

  const comments = items
    .map((item) => mapSharePointComment(item, fieldsMap))
    .filter((item): item is UseCaseCommentRecord => !!item)
    .filter((comment) => comment.useCaseId === useCaseId);

  return sortByCreatedAtDesc(comments);
}

async function createSharePointComment(input: UseCaseCommentRecord): Promise<UseCaseCommentRecord> {
  const siteId = await getSiteId();
  const listId = await getListId(COMMENTS_LIST_TITLE);
  const fieldsMap = await resolveCommentsFieldMap(siteId, listId);
  const normalized = normalizeCommentRecord(input);

  const payload = {
    fields: {
      Title: `${normalized.useCaseId} comment`,
      [fieldsMap.useCaseId]: normalized.useCaseId,
      [fieldsMap.commentText]: normalized.commentText,
      [fieldsMap.createdByUpn]: normalized.createdByUpn,
      [fieldsMap.createdByName]: normalized.createdByName,
      [fieldsMap.createdAt]: normalized.createdAt,
    },
  };

  const created = (await graphFetch(`/sites/${siteId}/lists/${listId}/items?$expand=fields`, {
    method: "POST",
    body: JSON.stringify(payload),
  })) as SharePointListItem | null;

  const mapped = created ? mapSharePointComment(created, fieldsMap) : null;
  return mapped || normalized;
}

function ensureSharePointIdOrThrow(id: string): string {
  const trimmed = toText(id);
  if (!isSharePointId(trimmed)) {
    throw new Error(INVALID_SHAREPOINT_ID_MESSAGE);
  }
  return trimmed;
}

function isInvalidSharePointIdError(error: unknown): boolean {
  return error instanceof Error && error.message === INVALID_SHAREPOINT_ID_MESSAGE;
}

function getMode() {
  return getDataProviderMode();
}

function setProviderHeader(res: express.Response, mode: "local" | "sharepoint") {
  res.setHeader("x-data-provider", mode);
}

export function registerUseCasesRoutes(ex: any) {
  const router = express.Router();
  router.use(express.json({ limit: "1mb" }));

  router.get("/usecases", async (_req, res) => {
    const mode = getMode();
    setProviderHeader(res, mode);
    try {
      const useCases = mode === "sharepoint"
        ? await listSharePointUseCases()
        : listLocalUseCases();
      return res.status(200).json(sortByCreatedAtDesc(useCases));
    } catch (error) {
      const message = error instanceof Error ? error.message : "Could not load use cases.";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/usecases", async (req, res) => {
    const mode = getMode();
    setProviderHeader(res, mode);

    try {
      const record = buildUseCaseFromBody((req.body || {}) as Record<string, unknown>);
      const missing = validateCreatePayload(record);
      if (missing.length > 0) {
        return res.status(400).json({ error: "Validation failed", required: missing });
      }

      const created = mode === "sharepoint"
        ? await createSharePointUseCase(record)
        : createLocalUseCase(record);
      return res.status(201).json(created);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Could not create use case.";
      return res.status(500).json({ error: message });
    }
  });

  router.put("/usecases/:id", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Use case id is required" });
    }

    const mode = getMode();
    setProviderHeader(res, mode);

    try {
      if (mode === "sharepoint") {
        const sharePointId = ensureSharePointIdOrThrow(id);
        const existing = await getSharePointUseCaseById(sharePointId);
        if (!existing) return res.status(404).json({ error: "Use case not found" });
        const patch = buildUseCaseFromBody((req.body || {}) as Record<string, unknown>, existing);
        const updated = await updateSharePointUseCase(sharePointId, patch);
        if (!updated) return res.status(404).json({ error: "Use case not found" });
        return res.status(200).json(updated);
      }

      const existing = listLocalUseCases().find((item) => item.id === id) || null;
      if (!existing) return res.status(404).json({ error: "Use case not found" });
      const patch = buildUseCaseFromBody((req.body || {}) as Record<string, unknown>, existing);
      const updated = updateLocalUseCase(id, patch);
      if (!updated) return res.status(404).json({ error: "Use case not found" });
      return res.status(200).json(updated);
    } catch (error) {
      if (isInvalidSharePointIdError(error)) {
        return res.status(400).json({ error: INVALID_SHAREPOINT_ID_MESSAGE });
      }
      const message = error instanceof Error ? error.message : "Could not update use case.";
      return res.status(500).json({ error: message });
    }
  });

  router.delete("/usecases/:id", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Use case id is required" });
    }

    const mode = getMode();
    setProviderHeader(res, mode);

    try {
      if (mode === "sharepoint") {
        const sharePointId = ensureSharePointIdOrThrow(id);
        await deleteSharePointUseCase(sharePointId);
        return res.status(200).json({ deleted: true, id: sharePointId });
      }

      const deleted = deleteLocalUseCase(id);
      if (!deleted) return res.status(404).json({ error: "Use case not found" });
      return res.status(200).json({ deleted: true, id });
    } catch (error) {
      if (isInvalidSharePointIdError(error)) {
        return res.status(400).json({ error: INVALID_SHAREPOINT_ID_MESSAGE });
      }
      const message = error instanceof Error ? error.message : "Could not delete use case.";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/usecases/:id/vote", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) return res.status(400).json({ error: "Use case id is required" });

    const voterUpn = toText((req.body || {}).voterUpn)
      || toText(req.header("x-user-upn"))
      || toText(req.header("x-ms-upn"));
    if (!voterUpn) {
      return res.status(400).json({ error: "voterUpn is required" });
    }

    const mode = getMode();
    setProviderHeader(res, mode);

    try {
      if (mode === "sharepoint") {
        const sharePointId = ensureSharePointIdOrThrow(id);
        const updated = await toggleSharePointUseCaseVote(sharePointId, voterUpn);
        if (!updated) return res.status(404).json({ error: "Use case not found" });
        return res.status(200).json(updated);
      }

      const updated = toggleLocalUseCaseVote(id, voterUpn);
      if (!updated) return res.status(404).json({ error: "Use case not found" });
      return res.status(200).json(updated);
    } catch (error) {
      if (isInvalidSharePointIdError(error)) {
        return res.status(400).json({ error: INVALID_SHAREPOINT_ID_MESSAGE });
      }
      const message = error instanceof Error ? error.message : "Could not update vote.";
      return res.status(500).json({ error: message });
    }
  });

  router.get("/usecases/:id/comments", async (req, res) => {
    const useCaseId = toText(req.params.id);
    if (!useCaseId) {
      return res.status(400).json({ error: "Use case id is required" });
    }

    const mode = getMode();
    setProviderHeader(res, mode);

    try {
      const comments = mode === "sharepoint"
        ? await listSharePointComments(useCaseId)
        : listLocalComments(useCaseId);
      return res.status(200).json(sortByCreatedAtDesc(comments));
    } catch (error) {
      const message = error instanceof Error ? error.message : "Could not load use case comments.";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/usecases/:id/comments", async (req, res) => {
    const useCaseId = toText(req.params.id);
    if (!useCaseId) {
      return res.status(400).json({ error: "Use case id is required" });
    }

    const commentText = toText((req.body || {}).commentText);
    const createdByUpn = toText((req.body || {}).createdByUpn);
    const createdByName = toText((req.body || {}).createdByName);

    const required: string[] = [];
    if (!commentText) required.push("commentText");
    if (!createdByUpn) required.push("createdByUpn");
    if (!createdByName) required.push("createdByName");
    if (required.length > 0) {
      return res.status(400).json({ error: "Validation failed", required });
    }

    const mode = getMode();
    setProviderHeader(res, mode);

    const record: UseCaseCommentRecord = {
      id: makeId(),
      useCaseId,
      commentText,
      createdByUpn,
      createdByName,
      createdAt: new Date().toISOString(),
    };

    try {
      const created = mode === "sharepoint"
        ? await createSharePointComment(record)
        : appendLocalComment(record);
      return res.status(201).json(created);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Could not create use case comment.";
      return res.status(500).json({ error: message });
    }
  });

  ex.use("/api", router);
  // eslint-disable-next-line no-console
  console.info("[usecases] mounted");
  return router;
}
