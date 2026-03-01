import express from "express";
import fs from "fs";
import multer from "multer";
import path from "path";

import { PROMPTS_SEED } from "../../Tab/data/promptsSeed";
import {
  addPrompt,
  deletePrompt as deletePromptRecord,
  listPrompts,
  seedPromptsIfEmpty,
  updatePrompt as updatePromptRecord,
  votePrompt,
} from "../../Tab/data/promptsStore";
import { AttachmentRecord, PromptComment, PromptRecord } from "../../Tab/models/prompt";
import { dedupeTags } from "../../data/taxonomy";

const MAX_ATTACHMENT_SIZE_BYTES = 25 * 1024 * 1024;
const DEFAULT_COMMENTS_LIMIT = 20;
const MAX_COMMENTS_LIMIT = 100;
const ALLOWED_ATTACHMENT_TYPES = new Set(["application/pdf"]);
const PROMPTS_JSON_LIMIT = "150mb";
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

const upload = multer({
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
  limits: {
    fileSize: MAX_ATTACHMENT_SIZE_BYTES,
  },
  fileFilter: (_req, file, cb) => {
    if (!isSupportedAttachmentType(file.mimetype || "")) {
      cb(new Error("Only image and PDF attachments are allowed."));
      return;
    }
    cb(null, true);
  },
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

function promptExists(promptId: string): boolean {
  return listPrompts().some((prompt) => prompt.id === promptId);
}

function getPromptById(promptId: string): PromptRecord | null {
  return listPrompts().find((prompt) => prompt.id === promptId) ?? null;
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
  team?: unknown;
  coverImageUrl?: unknown;
  description?: unknown;
  tags?: unknown;
  createdByUpn?: unknown;
  createdByName?: unknown;
};

function toNonEmptyString(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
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

  router.use(express.json({ limit: PROMPTS_JSON_LIMIT }));
  seedPromptsIfEmpty(PROMPTS_SEED);

  router.get("/", (_req, res) => {
    return res.status(200).json(listPrompts());
  });

  router.post("/", (req, res) => {
    const body = (req.body ?? {}) as CreatePromptBody;

    const title = toNonEmptyString(body.title);
    const promptText = toNonEmptyString(body.promptText || body.text);
    const createdByUpn = toNonEmptyString(body.createdByUpn);
    const createdByName = toNonEmptyString(body.createdByName);
    const author = createdByName.trim() || createdByUpn.trim();
    const app = toNonEmptyString(body.app);
    const team = toNonEmptyString(body.team);
    const coverImageUrl = toNonEmptyString(body.coverImageUrl) || undefined;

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
      team,
      text: promptText,
      promptText,
      coverImageUrl,
      description: toNonEmptyString(body.description) || undefined,
      author,
      createdByUpn,
      createdByName,
      usage: 0,
      votes: 0,
      votersUpn: [],
      votedByUpns: [],
      voteCount: 0,
      tags: toTags(body.tags),
      attachments: [],
      createdAt: now,
      updatedAt: now,
    };

    const created = addPrompt(record);
    return res.status(201).json(created);
  });

  router.put("/:id", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    const current = getPromptById(promptId);
    if (!current) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    const body = (req.body ?? {}) as CreatePromptBody;
    const title = toNonEmptyString(body.title);
    const promptText = toNonEmptyString(body.promptText || body.text);
    const app = toNonEmptyString(body.app);
    const team = toNonEmptyString(body.team);

    if (!title || !promptText || !app || !team) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["title", "promptText", "app", "team"],
      });
    }

    const coverImageUrl =
      typeof body.coverImageUrl === "string"
        ? toNonEmptyString(body.coverImageUrl) || undefined
        : current.coverImageUrl;

    const updated = updatePromptRecord({
      ...current,
      title,
      app,
      team,
      text: promptText,
      promptText,
      coverImageUrl,
      tags: Array.isArray(body.tags) || typeof body.tags === "string" ? toTags(body.tags) : current.tags,
      updatedAt: new Date().toISOString(),
    });

    if (!updated) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    return res.status(200).json(updated);
  });

  router.delete("/:id", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    const deleted = deletePromptRecord(promptId);
    if (!deleted) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    removePromptArtifacts(promptId);
    return res.status(200).json({ ok: true, id: promptId });
  });

  router.post("/:id/vote", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    const body = (req.body ?? {}) as { voterUpn?: unknown };
    const voterUpn =
      toNonEmptyString(body.voterUpn) || toNonEmptyString(req.header("x-user-upn")) || toNonEmptyString(req.header("x-ms-upn"));

    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    if (!voterUpn) {
      return res.status(400).json({ error: "Missing voterUpn" });
    }

    const updated = votePrompt(promptId, voterUpn);
    if (!updated) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    return res.status(200).json(updated);
  });

  router.get("/:id/attachments", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    return res.status(200).json(listPromptAttachments(promptId));
  });

  router.post("/:id/attachments", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    return upload.single("file")(req, res, (error) => {
      if (error instanceof multer.MulterError) {
        if (error.code === "LIMIT_FILE_SIZE") {
          return res.status(413).json({ error: "File exceeds 25MB limit" });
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

  router.get("/:id/comments", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    if (!promptExists(promptId)) {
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

  router.post("/:id/comments", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    if (!promptExists(promptId)) {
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
