import express from "express";
import fs from "fs";
import multer from "multer";
import path from "path";

import { PROMPTS_SEED } from "../../Tab/data/promptsSeed";
import { addPrompt, listPrompts, seedPromptsIfEmpty, votePrompt } from "../../Tab/data/promptsStore";
import { AttachmentRecord, PromptRecord } from "../../Tab/models/prompt";

const MAX_ATTACHMENT_SIZE_BYTES = 25 * 1024 * 1024;
const uploadsDir = path.join(process.cwd(), "dist", "uploads");
const attachmentsIndexPath = path.join(uploadsDir, "attachments.json");

type AttachmentIndex = Record<string, AttachmentRecord[]>;

function ensureUploadsDir() {
  fs.mkdirSync(uploadsDir, { recursive: true });
}

function normalizeFileName(originalName: string): string {
  const cleaned = path.basename(originalName).replace(/[^\w.-]+/g, "-");
  return cleaned.replace(/-+/g, "-").replace(/^-|-$/g, "") || "attachment";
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
    typeof attachment.createdAt === "string"
  );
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
        Array.isArray(attachments) ? attachments.filter(isAttachmentRecord) : [],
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
    .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

function promptExists(promptId: string): boolean {
  return listPrompts().some((prompt) => prompt.id === promptId);
}

type CreatePromptBody = {
  title?: unknown;
  promptText?: unknown;
  text?: unknown;
  description?: unknown;
  tags?: unknown;
  createdByUpn?: unknown;
  createdByName?: unknown;
};

function toNonEmptyString(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function toTags(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value
      .filter((item): item is string => typeof item === "string")
      .map((item) => item.trim())
      .filter(Boolean);
  }

  if (typeof value === "string") {
    return value
      .split(",")
      .map((item) => item.trim())
      .filter(Boolean);
  }

  return [];
}

function makeId() {
  const maybeCrypto = globalThis.crypto as { randomUUID?: () => string } | undefined;
  return maybeCrypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

export function registerPromptsRoutes(ex: any) {
  const router = express.Router();

  router.use(express.json());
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

    if (!title || !promptText || !createdByUpn || !createdByName) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["title", "promptText", "createdByUpn", "createdByName"],
      });
    }

    const now = new Date().toISOString();
    const record: PromptRecord = {
      id: makeId(),
      title,
      app: "General",
      team: "General",
      text: promptText,
      promptText,
      description: toNonEmptyString(body.description) || undefined,
      author: createdByName,
      createdByUpn,
      createdByName,
      usage: 0,
      votes: 0,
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

    if (!promptExists(promptId)) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    return res.status(200).json(listPromptAttachments(promptId));
  });

  router.post("/:id/attachments", (req, res) => {
    const promptId = toNonEmptyString(req.params.id);
    if (!promptId) {
      return res.status(400).json({ error: "Missing prompt id" });
    }

    if (!promptExists(promptId)) {
      return res.status(404).json({ error: "Prompt not found" });
    }

    return upload.single("file")(req, res, (error) => {
      if (error instanceof multer.MulterError) {
        if (error.code === "LIMIT_FILE_SIZE") {
          return res.status(413).json({ error: "File exceeds 25MB limit" });
        }
        return res.status(400).json({ error: error.message || "Upload failed" });
      }

      if (error) {
        return res.status(400).json({ error: "Upload failed" });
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

      const createdAt = new Date().toISOString();
      const attachment: AttachmentRecord = {
        id: makeId(),
        promptId,
        fileName: file.originalname,
        contentType: file.mimetype || "application/octet-stream",
        size: file.size,
        url: `/uploads/${file.filename}`,
        uploadedByUpn,
        uploadedByName,
        createdAt,
      };

      const index = readAttachmentIndex();
      const current = Array.isArray(index[promptId]) ? index[promptId].filter(isAttachmentRecord) : [];
      index[promptId] = [attachment, ...current];
      writeAttachmentIndex(index);

      return res.status(201).json(attachment);
    });
  });

  ex.use("/api/prompts", router);
  return router;
}

export default registerPromptsRoutes;
