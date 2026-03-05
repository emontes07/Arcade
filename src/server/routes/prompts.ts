import express from "express";
import fs from "fs";
import multer from "multer";
import path from "path";

import { AttachmentRecord, PromptComment, PromptRecord } from "../../Tab/models/prompt";
import { dedupeTags } from "../../data/taxonomy";
import { getDataProvider, getDataProviderMode } from "../data/providerFactory";
import { uploadFileToLibrary } from "../sharepoint/fileUpload";
import { GraphError, graphFetch } from "../sharepoint/graphClient";
import { getDriveIdForLibrary, getListId, getSiteId } from "../sharepoint/sharepointIds";

const MAX_ATTACHMENT_SIZE_BYTES = 4 * 1024 * 1024;
const DEFAULT_COMMENTS_LIMIT = 20;
const MAX_COMMENTS_LIMIT = 100;
const ALLOWED_ATTACHMENT_TYPES = new Set(["application/pdf"]);
const ALLOWED_ATTACHMENT_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".gif", ".pdf"]);
const PROMPTS_JSON_LIMIT = "150mb";
const SHAREPOINT_ATTACHMENTS_LIBRARY = "Attachments";
const SHAREPOINT_ATTACHMENT_URLS_FIELD = "AttachmentUrls";
const SHAREPOINT_ITEM_ID_PATTERN = /^\d+$/;
const INVALID_SHAREPOINT_ID_MESSAGE =
  "Invalid SharePoint item id. This prompt is not backed by SharePoint.";
const uploadsDir = path.join(process.cwd(), "dist", "uploads");
const attachmentsIndexPath = path.join(uploadsDir, "attachments.json");
const commentsIndexPath = path.join(uploadsDir, "comments.json");

type AttachmentIndex = Record<string, AttachmentRecord[]>;
type CommentsIndex = Record<string, PromptComment[]>;

function ensureUploadsDir() {
  fs.mkdirSync(uploadsDir, { recursive: true });
}

function normalizeFileName(originalName: string): string {
  const cleaned = path.basename(originalName).replace(/[^\w.-]+/g, "-");
  return cleaned.replace(/-+/g, "-").replace(/^-|-$/g, "") || "attachment";
}

function isSupportedAttachmentType(contentType: string): boolean {
  if (!contentType) return false;
  return contentType.startsWith("image/") || ALLOWED_ATTACHMENT_TYPES.has(contentType.toLowerCase());
}

function extensionFromName(fileName: string): string {
  return path.extname(fileName || "").toLowerCase();
}

const uploadLimits = {
  fileSize: MAX_ATTACHMENT_SIZE_BYTES,
};

const uploadFilter: multer.Options["fileFilter"] = (_req, file, cb) => {
  const hasAllowedType = isSupportedAttachmentType(file.mimetype || "");
  const hasAllowedExtension = ALLOWED_ATTACHMENT_EXTENSIONS.has(extensionFromName(file.originalname));
  if (!hasAllowedType || !hasAllowedExtension) {
    cb(new Error("Only image and PDF attachments are allowed."));
    return;
  }
  cb(null, true);
};

const uploadLocal = multer({
  storage: multer.diskStorage({
    destination: (_req, _file, cb) => {
      ensureUploadsDir();
      cb(null, uploadsDir);
    },
    filename: (_req, file, cb) => {
      const safeName = normalizeFileName(file.originalname);
      const ext = path.extname(safeName);
      const stem = ext ? safeName.slice(0, -ext.length) : safeName;
      const unique = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
      cb(null, `${stem}-${unique}${ext}`);
    },
  }),
  limits: uploadLimits,
  fileFilter: uploadFilter,
});

const uploadSharePoint = multer({
  storage: multer.memoryStorage(),
  limits: uploadLimits,
  fileFilter: uploadFilter,
});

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

function readAttachmentIndex(): AttachmentIndex {
  ensureUploadsDir();

  try {
    if (!fs.existsSync(attachmentsIndexPath)) return {};
    const raw = fs.readFileSync(attachmentsIndexPath, "utf-8");
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object") return {};
    const index = parsed as Record<string, unknown>;

    return Object.fromEntries(
      Object.entries(index).map(([promptId, attachments]) => [
        promptId,
        Array.isArray(attachments)
          ? attachments.filter(isAttachmentRecord).map(normalizeAttachmentRecord)
          : [],
      ])
    );
  } catch {
    return {};
  }
}

function writeAttachmentIndex(index: AttachmentIndex) {
  ensureUploadsDir();
  fs.writeFileSync(attachmentsIndexPath, JSON.stringify(index, null, 2));
}

function listPromptAttachments(promptId: string): AttachmentRecord[] {
  const index = readAttachmentIndex();
  const items = Array.isArray(index[promptId]) ? index[promptId] : [];

  return items
    .slice()
    .sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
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

function dedupeUrlList(urls: string[]): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const value of urls) {
    const url = value.trim();
    const key = url.toLowerCase();
    if (!url || seen.has(key)) continue;
    seen.add(key);
    result.push(url);
  }
  return result;
}

function parseSharePointAttachmentUrls(value: unknown): string[] {
  const text = typeof value === "string" ? value.trim() : "";
  if (!text) return [];
  return dedupeUrlList(splitDelimited(text));
}

function serializeSharePointAttachmentUrls(urls: string[]): string {
  return JSON.stringify(dedupeUrlList(urls));
}

function inferContentTypeFromFileName(fileName: string): string {
  const ext = path.extname(fileName || "").toLowerCase();
  if (ext === ".png") return "image/png";
  if (ext === ".jpg" || ext === ".jpeg") return "image/jpeg";
  if (ext === ".gif") return "image/gif";
  if (ext === ".webp") return "image/webp";
  if (ext === ".pdf") return "application/pdf";
  return "application/octet-stream";
}

function fileNameFromUrl(url: string): string {
  try {
    const parsed = new URL(url);
    return decodeURIComponent(parsed.pathname.split("/").pop() || "attachment");
  } catch {
    return normalizeFileName(url.split("/").pop() || "attachment");
  }
}

function toSharePointAttachmentRecord(
  promptId: string,
  url: string,
  uploadedByUpn: string,
  uploadedByName: string,
  uploadedAt: string,
  size = 0
): AttachmentRecord {
  const fileName = fileNameFromUrl(url);
  return {
    id: makeId(),
    promptId,
    fileName,
    contentType: inferContentTypeFromFileName(fileName),
    size,
    url,
    uploadedByUpn,
    uploadedByName,
    uploadedAt,
  };
}

function isGraphNotFound(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const graphError = error as GraphError;
  return graphError.status === 404;
}

function parseUnrecognizedFieldName(error: unknown): string {
  if (!error || typeof error !== "object") return "";
  const graphError = error as GraphError;
  const fragments: string[] = [];
  if (typeof graphError.message === "string") fragments.push(graphError.message);
  if (typeof graphError.graphMessage === "string") fragments.push(graphError.graphMessage);
  if (typeof graphError.responseBody === "string") {
    fragments.push(graphError.responseBody);
  } else if (graphError.responseBody && typeof graphError.responseBody === "object") {
    fragments.push(JSON.stringify(graphError.responseBody));
  }
  const match = fragments.join(" ").match(/Field ['"]([^'"]+)['"] is not recognized/i);
  return match?.[1]?.trim() || "";
}

function isPromptComment(item: unknown): item is PromptComment {
  if (!item || typeof item !== "object") return false;
  const comment = item as Partial<PromptComment>;
  return (
    typeof comment.id === "string" &&
    typeof comment.promptId === "string" &&
    typeof comment.text === "string" &&
    typeof comment.createdByUpn === "string" &&
    typeof comment.createdByName === "string" &&
    typeof comment.createdAt === "string"
  );
}

function readCommentsIndex(): CommentsIndex {
  ensureUploadsDir();

  try {
    if (!fs.existsSync(commentsIndexPath)) return {};
    const raw = fs.readFileSync(commentsIndexPath, "utf-8");
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object") return {};
    const index = parsed as Record<string, unknown>;

    return Object.fromEntries(
      Object.entries(index).map(([promptId, comments]) => [
        promptId,
        Array.isArray(comments) ? comments.filter(isPromptComment) : [],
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

function listPromptCommentsNewestFirst(promptId: string): PromptComment[] {
  const index = readCommentsIndex();
  const comments = Array.isArray(index[promptId]) ? index[promptId] : [];

  return comments
    .slice()
    .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

function appendPromptComment(comment: PromptComment) {
  const index = readCommentsIndex();
  const current = Array.isArray(index[comment.promptId]) ? index[comment.promptId].filter(isPromptComment) : [];
  index[comment.promptId] = [...current, comment];
  writeCommentsIndex(index);
}

function removePromptArtifacts(promptId: string) {
  const attachmentsIndex = readAttachmentIndex();
  const promptAttachments = Array.isArray(attachmentsIndex[promptId]) ? attachmentsIndex[promptId] : [];

  for (const attachment of promptAttachments) {
    const relativePath = (attachment.url || "").replace(/^\/+/, "");
    if (!relativePath) continue;
    const absolutePath = path.join(process.cwd(), "dist", relativePath);
    try {
      if (fs.existsSync(absolutePath)) {
        fs.unlinkSync(absolutePath);
      }
    } catch {
      // Best effort cleanup for dev storage.
    }
  }

  if (promptId in attachmentsIndex) {
    delete attachmentsIndex[promptId];
    writeAttachmentIndex(attachmentsIndex);
  }

  const commentsIndex = readCommentsIndex();
  if (promptId in commentsIndex) {
    delete commentsIndex[promptId];
    writeCommentsIndex(commentsIndex);
  }
}

function toInt(value: unknown, fallback: number): number {
  if (typeof value !== "string") return fallback;
  const parsed = Number.parseInt(value, 10);
  return Number.isFinite(parsed) ? parsed : fallback;
}

type CreatePromptBody = {
  title?: unknown;
  promptText?: unknown;
  text?: unknown;
  app?: unknown;
  agentId?: unknown;
  agentName?: unknown;
  agentUrl?: unknown;
  team?: unknown;
  coverImageUrl?: unknown;
  coverImageIncluded?: unknown;
  description?: unknown;
  tags?: unknown;
  createdByUpn?: unknown;
  createdByName?: unknown;
};

type UpdateOfficialBody = {
  isOfficial?: unknown;
};

function isValidationError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const maybe = error as { code?: string };
  return maybe.code === "VALIDATION_ERROR";
}

function toNonEmptyString(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function parseAdminUpnAllowlist(): string[] {
  return (process.env.ADMIN_UPNS || "")
    .split(",")
    .map((value) => value.trim().toLowerCase())
    .filter(Boolean);
}

const OFFICIAL_FIELD_MISSING_MESSAGE =
  "Official field missing. Expected Is_x0020_Official or IsOfficial.";

function isAdminRequest(req: express.Request): boolean {
  const upn = toNonEmptyString(
    req.header("x-user-upn")
    || req.header("x-ms-upn")
    || req.header("x-upn")
    || req.header("x-user-principal-name")
  ).toLowerCase();

  if (!upn) return false;
  return parseAdminUpnAllowlist().includes(upn);
}

function toTags(value: unknown): string[] {
  const seen = new Set<string>();

  const add = (raw: unknown, output: string[]) => {
    const text =
      typeof raw === "string"
        ? raw
        : raw && typeof raw === "object" && "value" in raw
          ? String((raw as { value?: unknown }).value ?? "")
          : raw && typeof raw === "object" && "text" in raw
            ? String((raw as { text?: unknown }).text ?? "")
            : String(raw ?? "");
    const tag = text.trim();
    const key = tag.toLowerCase();
    if (!tag || seen.has(key)) return;
    seen.add(key);
    output.push(tag);
  };

  if (Array.isArray(value)) {
    const output: string[] = [];
    value.forEach((item) => add(item, output));
    return dedupeTags(output);
  }

  if (typeof value === "string") {
    const output: string[] = [];
    value
      .split(",")
      .forEach((item) => add(item, output));
    return dedupeTags(output);
  }

  return [];
}

function makeId() {
  const maybeCrypto = globalThis.crypto as { randomUUID?: () => string } | undefined;
  return maybeCrypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

export function registerPromptsRoutes(ex: any) {
  const router = express.Router();
  const provider = getDataProvider();
  const providerMode = getDataProviderMode();
  const sharePointListTitle = (process.env.SHAREPOINT_PROMPTS_LIST || "Prompts").trim() || "Prompts";

  router.use(express.json({ limit: PROMPTS_JSON_LIMIT }));
  router.use((_req, res, next) => {
    res.setHeader("x-data-provider", providerMode);
    next();
  });

  function isNotFoundError(error: unknown): boolean {
    if (!error || typeof error !== "object") return false;
    const maybe = error as { code?: string; message?: string };
    return maybe.code === "NOT_FOUND" || (maybe.message || "").toLowerCase().includes("not found");
  }

  function isInvalidSharePointItemId(promptId: string): boolean {
    return !SHAREPOINT_ITEM_ID_PATTERN.test(promptId);
  }

  function guardSharePointPromptId(
    req: express.Request,
    res: express.Response,
    promptId: string,
    routeName: string
  ): boolean {
    if (providerMode !== "sharepoint") return true;
    if (!isInvalidSharePointItemId(promptId)) return true;

    console.warn("[prompts] invalid sharepoint item id", {
      route: routeName,
      promptId,
      method: req.method,
      path: req.originalUrl || req.path,
    });
    res.status(400).json({ error: INVALID_SHAREPOINT_ID_MESSAGE });
    return false;
  }

  function isMissingIsOfficialFieldError(error: unknown): boolean {
    if (!error || typeof error !== "object") return false;
    const maybe = error as { code?: string; message?: string };
    if (maybe.code === "MISSING_OFFICIAL_FIELD" || maybe.code === "MISSING_IS_OFFICIAL_FIELD") return true;
    const message = (maybe.message || "").toLowerCase();
    return message.includes("official field missing");
  }

  function getGraphErrorDetails(error: unknown):
    | {
      status?: number;
      path?: string;
      code?: string;
      message?: string;
    }
    | undefined {
    if (!error || typeof error !== "object") return undefined;
    const graphError = error as GraphError;
    if (
      typeof graphError.status !== "number"
      && typeof graphError.path !== "string"
      && typeof graphError.graphCode !== "string"
      && typeof graphError.graphMessage !== "string"
    ) {
      return undefined;
    }
    return {
      status: typeof graphError.status === "number" ? graphError.status : undefined,
      path: typeof graphError.path === "string" ? graphError.path : undefined,
      code: typeof graphError.graphCode === "string" ? graphError.graphCode : undefined,
      message: typeof graphError.graphMessage === "string" ? graphError.graphMessage : undefined,
    };
  }

  async function promptExists(promptId: string): Promise<boolean> {
    const prompt = await provider.getPromptById(promptId);
    return !!prompt;
  }

  async function getSharePointPromptItem(promptId: string): Promise<{ fields: Record<string, unknown> }> {
    const siteId = await getSiteId();
    const listId = await getListId(sharePointListTitle);
    const payload = (await graphFetch(
      `/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(promptId)}?$expand=fields`
    )) as { fields?: Record<string, unknown> | null } | null;
    const fields = payload?.fields;
    if (!fields || typeof fields !== "object") {
      throw new Error("Prompt fields are missing from SharePoint response");
    }
    return { fields };
  }

  async function listSharePointPromptAttachments(promptId: string): Promise<AttachmentRecord[]> {
    const prompt = await provider.getPromptById(promptId);
    if (!prompt) {
      const error = new Error("Prompt not found") as Error & { code: string };
      error.code = "NOT_FOUND";
      throw error;
    }

    if (Array.isArray(prompt.attachments) && prompt.attachments.length > 0) {
      return prompt.attachments
        .slice()
        .sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
    }

    const uploadedByUpn = (prompt.createdByUpn || "").trim() || "unknown@unknown";
    const uploadedByName = (prompt.createdByName || "").trim() || "Unknown";
    const uploadedAt = prompt.updatedAt || prompt.createdAt || new Date().toISOString();

    // Fallback to raw SharePoint field if prompt payload doesn't include attachments.
    const item = await getSharePointPromptItem(promptId);
    return parseSharePointAttachmentUrls(item.fields[SHAREPOINT_ATTACHMENT_URLS_FIELD]).map((url) =>
      toSharePointAttachmentRecord(promptId, url, uploadedByUpn, uploadedByName, uploadedAt)
    );
  }

  async function uploadSharePointPromptAttachment(
    promptId: string,
    file: Express.Multer.File,
    uploadedByUpn: string,
    uploadedByName: string
  ): Promise<AttachmentRecord> {
    const siteId = await getSiteId();
    const listId = await getListId(sharePointListTitle);
    const driveId = await getDriveIdForLibrary(SHAREPOINT_ATTACHMENTS_LIBRARY);
    const uploadedAt = new Date().toISOString();
    const safeName = normalizeFileName(file.originalname || "attachment");

    const uploadedUrl = await uploadFileToLibrary({
      siteId,
      driveId,
      folderPath: `Prompts/${promptId}`,
      fileName: safeName,
      buffer: file.buffer,
    });

    const item = await getSharePointPromptItem(promptId);
    const currentUrls = parseSharePointAttachmentUrls(item.fields[SHAREPOINT_ATTACHMENT_URLS_FIELD]);
    const nextUrls = dedupeUrlList([...currentUrls, uploadedUrl]);

    await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(promptId)}/fields`, {
      method: "PATCH",
      body: JSON.stringify({
        [SHAREPOINT_ATTACHMENT_URLS_FIELD]: serializeSharePointAttachmentUrls(nextUrls),
        UpdatedAt: uploadedAt,
      }),
    });

    return {
      id: makeId(),
      promptId,
      fileName: safeName,
      contentType: file.mimetype || "application/octet-stream",
      size: file.size,
      url: uploadedUrl,
      uploadedByUpn,
      uploadedByName,
      uploadedAt,
    };
  }

  router.get("/", async (_req, res) => {
    try {
      const prompts = await provider.getPrompts();
      return res.status(200).json(prompts);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to list prompts";
      const details = getGraphErrorDetails(error);
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.post("/", async (req, res) => {
    const body = (req.body ?? {}) as CreatePromptBody;

    const title = toNonEmptyString(body.title);
    const promptText = toNonEmptyString(body.promptText || body.text);
    const createdByUpn = toNonEmptyString(body.createdByUpn);
    const createdByName = toNonEmptyString(body.createdByName);
    const author = createdByName.trim() || createdByUpn.trim();
    const app = toNonEmptyString(body.app);
    const agentId = toNonEmptyString(body.agentId) || undefined;
    const agentName = toNonEmptyString(body.agentName) || undefined;
    const agentUrl = toNonEmptyString(body.agentUrl) || undefined;
    const team = toNonEmptyString(body.team);
    const coverImageUrl = toNonEmptyString(body.coverImageUrl) || undefined;
    const coverImageIncluded =
      typeof body.coverImageIncluded === "boolean"
        ? body.coverImageIncluded
        : !!coverImageUrl;

    if (!title || !promptText || !createdByUpn || !createdByName || !app || !team) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["title", "promptText", "createdByUpn", "createdByName", "app", "team"],
      });
    }

    const now = new Date().toISOString();
    const record: PromptRecord = {
      id: makeId(),
      title,
      app,
      agentId,
      agentName,
      agentUrl,
      team,
      text: promptText,
      promptText,
      coverImageUrl: coverImageIncluded ? coverImageUrl : undefined,
      coverImageSelected: coverImageIncluded && !!coverImageUrl,
      description: toNonEmptyString(body.description) || undefined,
      author,
      createdByUpn,
      createdByName,
      usage: 0,
      votes: 0,
      votersUpn: [],
      votedByUpns: [],
      voteCount: 0,
      isOfficial: false,
      tags: toTags(body.tags),
      attachments: [],
      createdAt: now,
      updatedAt: now,
    };

    try {
      const created = await provider.createPrompt(record);
      return res.status(201).json(created);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to create prompt";
      const details = getGraphErrorDetails(error);
      if (isValidationError(error)) {
        return res.status(400).json(details ? { error: message, details } : { error: message });
      }
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.put("/:id", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "updatePrompt")) {
      return;
    }

    const current = await provider.getPromptById(promptId);
    if (!current) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    const body = (req.body ?? {}) as CreatePromptBody;
    const title = toNonEmptyString(body.title);
    const promptText = toNonEmptyString(body.promptText || body.text);
    const app = toNonEmptyString(body.app);
    const team = toNonEmptyString(body.team);
    const hasAgentIdField = Object.prototype.hasOwnProperty.call(body, "agentId");
    const hasAgentNameField = Object.prototype.hasOwnProperty.call(body, "agentName");
    const hasAgentUrlField = Object.prototype.hasOwnProperty.call(body, "agentUrl");
    const agentId = toNonEmptyString(body.agentId);
    const agentName = toNonEmptyString(body.agentName);
    const agentUrl = toNonEmptyString(body.agentUrl);

    if (!title || !promptText || !app || !team) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["title", "promptText", "app", "team"],
      });
    }

    const explicitCoverFlag =
      typeof body.coverImageIncluded === "boolean" ? body.coverImageIncluded : null;
    const hasCoverField = typeof body.coverImageUrl === "string";
    const nextCoverImageUrl = (() => {
      if (explicitCoverFlag === false) return undefined;
      if (hasCoverField) return toNonEmptyString(body.coverImageUrl) || undefined;
      return current.coverImageUrl;
    })();
    const nextCoverImageSelected = (() => {
      if (explicitCoverFlag === false) return false;
      if (explicitCoverFlag === true && hasCoverField) return !!nextCoverImageUrl;
      if (typeof current.coverImageSelected === "boolean" && !hasCoverField) return current.coverImageSelected;
      return !!nextCoverImageUrl;
    })();

    try {
      await provider.updatePrompt(promptId, {
        title,
        app,
        ...(hasAgentIdField ? { agentId } : {}),
        ...(hasAgentNameField ? { agentName } : {}),
        ...(hasAgentUrlField ? { agentUrl } : {}),
        team,
        text: promptText,
        promptText,
        coverImageUrl: nextCoverImageUrl,
        coverImageSelected: nextCoverImageSelected,
        tags: Array.isArray(body.tags) || typeof body.tags === "string" ? toTags(body.tags) : current.tags,
        updatedAt: new Date().toISOString(),
      });

      const updated = await provider.getPromptById(promptId);
      if (!updated) {
        return res.status(404).json({ error: "Prompt not found" });
      }

      return res.status(200).json(updated);
    } catch (error) {
      if (isNotFoundError(error)) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      const message = error instanceof Error ? error.message : "Failed to update prompt";
      const details = getGraphErrorDetails(error);
      if (isValidationError(error)) {
        return res.status(400).json(details ? { error: message, details } : { error: message });
      }
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.patch("/:id/official", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "toggleOfficial")) {
      return;
    }

    if (!isAdminRequest(req)) {
      return res.status(403).json({ error: "Access denied" });
    }

    const body = (req.body ?? {}) as UpdateOfficialBody;
    if (typeof body.isOfficial !== "boolean") {
      return res.status(400).json({ error: "Validation failed", required: ["isOfficial"] });
    }

    const current = await provider.getPromptById(promptId);
    if (!current) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    try {
      await provider.updatePrompt(promptId, {
        isOfficial: body.isOfficial,
        updatedAt: new Date().toISOString(),
      });

      const updated = await provider.getPromptById(promptId);
      if (!updated) {
        return res.status(404).json({ error: "Prompt not found" });
      }

      return res.status(200).json(updated);
    } catch (error) {
      if (isNotFoundError(error)) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      if (isMissingIsOfficialFieldError(error)) {
        return res.status(500).json({ error: OFFICIAL_FIELD_MISSING_MESSAGE });
      }
      const message = error instanceof Error ? error.message : "Failed to update official status";
      const details = getGraphErrorDetails(error);
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.delete("/:id", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "deletePrompt")) {
      return;
    }

    try {
      await provider.deletePrompt(promptId);
      removePromptArtifacts(promptId);
      return res.status(200).json({ ok: true, id: promptId });
    } catch (error) {
      if (isNotFoundError(error)) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      const message = error instanceof Error ? error.message : "Failed to delete prompt";
      const details = getGraphErrorDetails(error);
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.post("/:id/vote", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    const body = (req.body ?? {}) as { voterUpn?: unknown };
    const voterUpn =
      toNonEmptyString(body.voterUpn) || toNonEmptyString(req.header("x-user-upn")) || toNonEmptyString(req.header("x-ms-upn"));

    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "votePrompt")) {
      return;
    }

    if (!voterUpn) {
      return res.status(400).json({ error: "Missing voterUpn" });
    }

    try {
      await provider.upvotePrompt(promptId, voterUpn);
      const updated = await provider.getPromptById(promptId);
      if (!updated) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      return res.status(200).json(updated);
    } catch (error) {
      if (isNotFoundError(error)) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      const message = error instanceof Error ? error.message : "Failed to update vote";
      const details = getGraphErrorDetails(error);
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.post("/:id/usage", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "incrementUsage")) {
      return;
    }

    try {
      await provider.incrementUsage(promptId);
      const updated = await provider.getPromptById(promptId);
      if (!updated) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      return res.status(200).json(updated);
    } catch (error) {
      if (isNotFoundError(error)) {
        return res.status(404).json({ error: "Prompt not found" });
      }
      const message = error instanceof Error ? error.message : "Failed to increment usage";
      const details = getGraphErrorDetails(error);
      return res.status(500).json(details ? { error: message, details } : { error: message });
    }
  });

  router.get("/:id/attachments", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "listAttachments")) {
      return;
    }

    if (providerMode === "sharepoint") {
      try {
        const attachments = await listSharePointPromptAttachments(promptId);
        return res.status(200).json(attachments);
      } catch (error) {
        if (isNotFoundError(error) || isGraphNotFound(error)) {
          return res.status(404).json({ error: "Prompt not found" });
        }
        const message = error instanceof Error ? error.message : "Could not load attachments.";
        const details = getGraphErrorDetails(error);
        return res.status(500).json(details ? { error: message, details } : { error: message });
      }
    }

    return res.status(200).json(listPromptAttachments(promptId));
  });

  router.post("/:id/attachments", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "uploadAttachment")) {
      return;
    }

    const middleware = providerMode === "sharepoint" ? uploadSharePoint.single("file") : uploadLocal.single("file");
    return middleware(req, res, async (error) => {
      if (error instanceof multer.MulterError) {
        if (error.code === "LIMIT_FILE_SIZE") {
          return res.status(413).json({ error: "File too large (max 4MB)." });
        }
        return res.status(400).json({ error: error.message || "Upload failed" });
      }

      if (error) {
        const message = error instanceof Error && error.message ? error.message : "Upload failed";
        return res.status(400).json({ error: message });
      }

      const file = (req as express.Request & { file?: Express.Multer.File }).file;
      if (!file) {
        return res.status(400).json({ error: "Missing file" });
      }

      const uploadedByUpn =
        toNonEmptyString((req.body as { uploadedByUpn?: unknown })?.uploadedByUpn) ||
        toNonEmptyString(req.header("x-user-upn")) ||
        toNonEmptyString(req.header("x-ms-upn")) ||
        "unknown@unknown";
      const uploadedByName =
        toNonEmptyString((req.body as { uploadedByName?: unknown })?.uploadedByName) || "Unknown";

      const uploadedAt = new Date().toISOString();
      if (providerMode === "sharepoint") {
        try {
          if (!(await promptExists(promptId))) {
            return res.status(404).json({ error: "Prompt not found" });
          }
          const memoryFile = file.buffer ? file : { ...file, buffer: Buffer.alloc(0) };
          if (!memoryFile.buffer || memoryFile.buffer.length === 0) {
            return res.status(400).json({ error: "Missing file content" });
          }

          const attachment = await uploadSharePointPromptAttachment(
            promptId,
            memoryFile,
            uploadedByUpn,
            uploadedByName
          );
          return res.status(201).json(attachment);
        } catch (uploadError) {
          if (isNotFoundError(uploadError) || isGraphNotFound(uploadError)) {
            return res.status(404).json({ error: "Prompt not found" });
          }
          const unknownField = parseUnrecognizedFieldName(uploadError);
          if (unknownField.toLowerCase() === SHAREPOINT_ATTACHMENT_URLS_FIELD.toLowerCase()) {
            return res.status(500).json({
              error: "AttachmentUrls field missing on Prompts list. Re-run SharePoint provisioning.",
            });
          }
          const message =
            uploadError instanceof Error && uploadError.message
              ? uploadError.message
              : "Upload failed";
          const details = getGraphErrorDetails(uploadError);
          return res.status(500).json(details ? { error: message, details } : { error: message });
        }
      }

      const attachment: AttachmentRecord = {
        id: makeId(),
        promptId,
        fileName: file.originalname,
        contentType: file.mimetype || "application/octet-stream",
        size: file.size,
        url: `/uploads/${file.filename}`,
        uploadedByUpn,
        uploadedByName,
        uploadedAt,
      };

      const index = readAttachmentIndex();
      const current = Array.isArray(index[promptId]) ? index[promptId].filter(isAttachmentRecord) : [];
      index[promptId] = [attachment, ...current];
      writeAttachmentIndex(index);

      return res.status(201).json(attachment);
    });
  });

  router.get("/:id/comments", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "listComments")) {
      return;
    }

    if (!(await promptExists(promptId))) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    const skip = Math.max(0, toInt(req.query.skip, toInt(req.query.cursor, 0)));
    const requestedTake = toInt(req.query.take, toInt(req.query.limit, DEFAULT_COMMENTS_LIMIT));
    const take = Math.min(MAX_COMMENTS_LIMIT, Math.max(1, requestedTake));

    const ordered = listPromptCommentsNewestFirst(promptId);
    const items = ordered.slice(skip, skip + take);
    const nextSkip = skip + items.length < ordered.length ? skip + items.length : null;

    return res.status(200).json({
      items,
      nextSkip,
    });
  });

  router.post("/:id/comments", async (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }
    if (!guardSharePointPromptId(req, res, promptId, "createComment")) {
      return;
    }

    if (!(await promptExists(promptId))) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    const body = (req.body ?? {}) as {
      text?: unknown;
      createdByUpn?: unknown;
      createdByName?: unknown;
    };

    const text = toNonEmptyString(body.text);
    const createdByUpn = toNonEmptyString(body.createdByUpn);
    const createdByName = toNonEmptyString(body.createdByName);

    if (!text || !createdByUpn || !createdByName) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["text", "createdByUpn", "createdByName"],
      });
    }

    const comment: PromptComment = {
      id: makeId(),
      promptId,
      text,
      createdByUpn,
      createdByName,
      createdAt: new Date().toISOString(),
    };

    appendPromptComment(comment);
    return res.status(201).json(comment);
  });

  ex.use("/api/prompts", router);
  return router;
}

export default registerPromptsRoutes;
