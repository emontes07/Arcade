import express from "express";
import fs from "fs";
import path from "path";
import { randomUUID } from "crypto";

import { UseCaseCommentRecord } from "../../Tab/models/useCase";
import { getDataProviderMode } from "../data/providerFactory";
import { graphFetch } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";

const COMMENTS_LIST_TITLE = "UseCaseComments";
const COMMENTS_CACHE_TTL_MS = 10 * 60 * 1000;
const commentsIndexPath = path.join(process.cwd(), "dist", "uploads", "usecase-comments.json");
const uploadsDir = path.dirname(commentsIndexPath);

type CommentsIndex = Record<string, UseCaseCommentRecord[]>;

type SharePointListItem = {
  id?: unknown;
  fields?: Record<string, unknown> | null;
};

type CommentsFieldMap = {
  useCaseId: string;
  commentText: string;
  createdByUpn: string;
  createdByName: string;
  createdAt: string;
};

type CommentsFieldCache = {
  fields: CommentsFieldMap;
  expiresAt: number;
};

let commentsFieldCache: CommentsFieldCache | null = null;

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function makeId(): string {
  if (typeof randomUUID === "function") return randomUUID();
  return `uc-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

function normalizeComment(comment: UseCaseCommentRecord): UseCaseCommentRecord {
  return {
    id: toText(comment.id) || makeId(),
    useCaseId: toText(comment.useCaseId),
    commentText: toText(comment.commentText),
    createdByUpn: toText(comment.createdByUpn) || "unknown@unknown",
    createdByName: toText(comment.createdByName) || "Unknown",
    createdAt: toText(comment.createdAt) || new Date().toISOString(),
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

function ensureUploadsDir() {
  fs.mkdirSync(uploadsDir, { recursive: true });
}

function readCommentsIndex(): CommentsIndex {
  ensureUploadsDir();
  try {
    if (!fs.existsSync(commentsIndexPath)) return {};
    const raw = fs.readFileSync(commentsIndexPath, "utf-8");
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object") return {};
    const record = parsed as Record<string, unknown>;

    return Object.fromEntries(
      Object.entries(record).map(([useCaseId, comments]) => [
        useCaseId,
        Array.isArray(comments)
          ? comments.filter(isUseCaseCommentRecord).map(normalizeComment)
          : [],
      ])
    );
  } catch {
    return {};
  }
}

function writeCommentsIndex(index: CommentsIndex) {
  ensureUploadsDir();
  fs.writeFileSync(commentsIndexPath, JSON.stringify(index, null, 2));
}

function listLocalComments(useCaseId: string): UseCaseCommentRecord[] {
  const index = readCommentsIndex();
  const comments = Array.isArray(index[useCaseId]) ? index[useCaseId] : [];
  return comments.slice().sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

function appendLocalComment(comment: UseCaseCommentRecord): UseCaseCommentRecord {
  const normalized = normalizeComment(comment);
  const index = readCommentsIndex();
  const current = Array.isArray(index[normalized.useCaseId]) ? index[normalized.useCaseId] : [];
  index[normalized.useCaseId] = [...current, normalized];
  writeCommentsIndex(index);
  return normalized;
}

function normalizeFieldKey(value: string): string {
  return value.trim().toLowerCase();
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
  label: string
): string {
  for (const candidate of candidates) {
    const key = normalizeFieldKey(candidate);
    if (maps.byDisplay.has(key)) return maps.byDisplay.get(key)!;
    if (maps.byName.has(key)) return maps.byName.get(key)!;
  }
  throw new Error(`UseCaseComments list is missing required field "${label}". Re-run provisioning.`);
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
    useCaseId: resolveColumnName(maps, ["UseCaseId", "Use Case Id"], "UseCaseId"),
    commentText: resolveColumnName(maps, ["CommentText", "Comment Text"], "CommentText"),
    createdByUpn: resolveColumnName(maps, ["CreatedByUpn", "Created By UPN"], "CreatedByUpn"),
    createdByName: resolveColumnName(maps, ["CreatedByName", "Created By Name"], "CreatedByName"),
    createdAt: resolveColumnName(maps, ["CreatedAt", "Created At"], "CreatedAt"),
  };

  commentsFieldCache = {
    fields,
    expiresAt: now + COMMENTS_CACHE_TTL_MS,
  };

  return fields;
}

function sortCommentsNewestFirst(comments: UseCaseCommentRecord[]): UseCaseCommentRecord[] {
  return comments.slice().sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

function mapSharePointComment(item: SharePointListItem, fieldsMap: CommentsFieldMap): UseCaseCommentRecord | null {
  const fields = item.fields && typeof item.fields === "object" ? item.fields : null;
  if (!fields) return null;

  const useCaseId = toText(fields[fieldsMap.useCaseId]);
  const commentText = toText(fields[fieldsMap.commentText]);
  if (!useCaseId || !commentText) return null;

  return normalizeComment({
    id: toText(item.id) || makeId(),
    useCaseId,
    commentText,
    createdByUpn: toText(fields[fieldsMap.createdByUpn]),
    createdByName: toText(fields[fieldsMap.createdByName]),
    createdAt: toText(fields[fieldsMap.createdAt]),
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

  return sortCommentsNewestFirst(comments);
}

async function createSharePointComment(input: UseCaseCommentRecord): Promise<UseCaseCommentRecord> {
  const siteId = await getSiteId();
  const listId = await getListId(COMMENTS_LIST_TITLE);
  const fieldsMap = await resolveCommentsFieldMap(siteId, listId);
  const normalized = normalizeComment(input);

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

export function registerUseCasesRoutes(ex: any) {
  const router = express.Router();
  router.use(express.json({ limit: "1mb" }));

  router.get("/usecases/:id/comments", async (req, res) => {
    const useCaseId = toText(req.params.id);
    if (!useCaseId) {
      return res.status(400).json({ error: "Use case id is required" });
    }

    const mode = getDataProviderMode();
    res.setHeader("x-data-provider", mode);

    try {
      const comments = mode === "sharepoint"
        ? await listSharePointComments(useCaseId)
        : listLocalComments(useCaseId);
      return res.status(200).json(sortCommentsNewestFirst(comments));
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

    const createdAt = new Date().toISOString();
    const record: UseCaseCommentRecord = {
      id: makeId(),
      useCaseId,
      commentText,
      createdByUpn,
      createdByName,
      createdAt,
    };

    const mode = getDataProviderMode();
    res.setHeader("x-data-provider", mode);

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
  return router;
}
