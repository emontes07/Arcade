import express from "express";
import fs from "fs";
import multer from "multer";
import path from "path";

import { AgentRecord } from "../../Tab/models/agent";
import { COMMUNITY_DEPARTMENT, dedupeTags, normalizeDepartment, normalizeTag } from "../../data/taxonomy";
import { isAdminRequest } from "../auth/adminAccess";
import { getAgentsProvider } from "../data/AgentsDataProvider";
import { getDataProviderMode } from "../data/providerFactory";
import { uploadFileToLibrary } from "../sharepoint/fileUpload";
import { getSiteId, resolveAttachmentsDriveId } from "../sharepoint/sharepointIds";
import { GraphError } from "../sharepoint/graphClient";

type CreateAgentBody = {
  name?: unknown;
  short?: unknown;
  longDescription?: unknown;
  iconUrl?: unknown;
  screenshots?: unknown;
  prompts?: unknown;
  author?: unknown;
  department?: unknown;
  source?: unknown;
  requirements?: unknown;
  tags?: unknown;
  agentUrl?: unknown;
  isOfficial?: unknown;
  createdByUpn?: unknown;
  createdByName?: unknown;
  createdAt?: unknown;
  updatedAt?: unknown;
  attachments?: unknown;
};

type UpdateOfficialBody = {
  isOfficial?: unknown;
};

const MAX_UPLOAD_SIZE_BYTES = 4 * 1024 * 1024;
const SHAREPOINT_ITEM_ID_PATTERN = /^\d+$/;
const uploadsDir = path.join(process.cwd(), "dist", "uploads");
const TRANSIENT_GRAPH_STATUS_PATTERN = /\((429|500|502|503|504)\)/;
const ALLOWED_IMAGE_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".webp", ".gif"]);
const ALLOWED_ATTACHMENT_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".webp", ".gif", ".pdf", ".md"]);

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function toList(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value
      .map((item) => toText(item))
      .filter(Boolean);
  }
  if (typeof value === "string") {
    const text = value.trim();
    if (!text) return [];
    if (text.startsWith("[") && text.endsWith("]")) {
      try {
        const parsed = JSON.parse(text) as unknown;
        if (Array.isArray(parsed)) {
          return parsed
            .map((item) => toText(item))
            .filter(Boolean);
        }
      } catch {
        // Fall through.
      }
    }
    return text
      .split(/[,\n]+/)
      .map((item) => item.trim())
      .filter(Boolean);
  }
  return [];
}

function normalizeList(value: unknown): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const item of toList(value)) {
    const normalized = item.trim();
    const key = normalized.toLowerCase();
    if (!normalized || seen.has(key)) continue;
    seen.add(key);
    result.push(normalized);
  }
  return result;
}

function normalizeTags(value: unknown): string[] {
  return dedupeTags(
    toList(value)
      .map((item) => normalizeTag(item))
      .filter(Boolean)
  );
}

function normalizeSource(value: unknown, isOfficial: boolean): "official" | "community" {
  if (isOfficial) return "official";
  const text = toText(value).toLowerCase();
  if (text === "official") return "official";
  return "community";
}

function normalizeAttachments(value: unknown) {
  if (!Array.isArray(value)) return [];
  return value
    .map((item) => {
      if (!item || typeof item !== "object") return null;
      const maybe = item as Record<string, unknown>;
      const name = toText(maybe.name);
      const url = toText(maybe.url);
      if (!name || !url) return null;
      const size =
        typeof maybe.size === "number" && Number.isFinite(maybe.size)
          ? Math.max(0, maybe.size)
          : undefined;
      return {
        id: toText(maybe.id) || `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        name,
        contentType: toText(maybe.contentType) || "application/octet-stream",
        url,
        size,
        uploadedAt: toText(maybe.uploadedAt) || new Date().toISOString(),
        uploadedByUpn: toText(maybe.uploadedByUpn) || "unknown@unknown",
        uploadedByName: toText(maybe.uploadedByName) || "Unknown",
      };
    })
    .filter((item): item is NonNullable<typeof item> => !!item);
}

function normalizeAgentBody(body: CreateAgentBody, existing?: AgentRecord): AgentRecord {
  const now = new Date().toISOString();
  const isOfficial = typeof body.isOfficial === "boolean"
    ? body.isOfficial
    : existing?.isOfficial === true;

  const createdByUpn = toText(body.createdByUpn) || existing?.createdByUpn || "unknown@unknown";
  const createdByName = toText(body.createdByName) || existing?.createdByName || "Unknown";
  const department = normalizeDepartment(
    toText(body.department) || existing?.department || COMMUNITY_DEPARTMENT
  );
  const source = normalizeSource(body.source, isOfficial);
  const author = source === "official"
    ? toText(body.author) || existing?.author || createdByName || createdByUpn
    : COMMUNITY_DEPARTMENT;

  return {
    id: existing?.id || "",
    name: toText(body.name) || existing?.name || "",
    short: toText(body.short) || existing?.short || "",
    longDescription: toText(body.longDescription) || existing?.longDescription || undefined,
    iconUrl: toText(body.iconUrl) || existing?.iconUrl || undefined,
    screenshots: normalizeList(body.screenshots ?? existing?.screenshots ?? []),
    prompts: normalizeList(body.prompts ?? existing?.prompts ?? []),
    author,
    department,
    source,
    requirements: normalizeList(body.requirements ?? existing?.requirements ?? []),
    tags: normalizeTags(body.tags ?? existing?.tags ?? []),
    agentUrl: toText(body.agentUrl) || existing?.agentUrl || "",
    isOfficial,
    createdByUpn,
    createdByName,
    createdAt: toText(body.createdAt) || existing?.createdAt || now,
    updatedAt: toText(body.updatedAt) || now,
    attachments: normalizeAttachments(body.attachments ?? existing?.attachments ?? []),
  };
}

function isValidationError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const maybe = error as { code?: string };
  return maybe.code === "VALIDATION_ERROR";
}

function isSchemaMismatch(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const maybe = error as { code?: string };
  return maybe.code === "SCHEMA_MISMATCH";
}

function ensureUploadsDir() {
  fs.mkdirSync(uploadsDir, { recursive: true });
}

function normalizeFileName(originalName: string): string {
  const safeName = path.basename(originalName || "").replace(/[^\w.-]+/g, "-");
  const normalized = safeName.replace(/-+/g, "-").replace(/^-|-$/g, "");
  return normalized || "file";
}

function extensionFromName(fileName: string): string {
  return path.extname(fileName || "").toLowerCase();
}

function isSupportedUploadType(contentType: string): boolean {
  const lower = (contentType || "").toLowerCase();
  if (!lower) return true;
  return lower.startsWith("image/")
    || lower === "application/pdf"
    || lower === "text/markdown"
    || lower === "text/plain"
    || lower === "application/octet-stream";
}

function isAllowedImageExtension(fileName: string): boolean {
  return ALLOWED_IMAGE_EXTENSIONS.has(extensionFromName(fileName));
}

function isAllowedAttachmentExtension(fileName: string): boolean {
  return ALLOWED_ATTACHMENT_EXTENSIONS.has(extensionFromName(fileName));
}

function createLocalUploadMiddleware() {
  return multer({
    storage: multer.diskStorage({
      destination: (_req, _file, cb) => {
        ensureUploadsDir();
        cb(null, uploadsDir);
      },
      filename: (_req, file, cb) => {
        const safe = normalizeFileName(file.originalname || "file");
        const ext = path.extname(safe);
        const stem = ext ? safe.slice(0, -ext.length) : safe;
        const unique = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
        cb(null, `${stem}-${unique}${ext}`);
      },
    }),
    limits: { fileSize: MAX_UPLOAD_SIZE_BYTES },
    fileFilter: (_req, _file, cb) => cb(null, true),
  });
}

function createSharePointUploadMiddleware() {
  return multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: MAX_UPLOAD_SIZE_BYTES },
    fileFilter: (_req, _file, cb) => cb(null, true),
  });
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

function schemaMessageForUpload(error: unknown, fallback: string): string {
  const unknownField = parseUnrecognizedFieldName(error).toLowerCase();
  if (unknownField === "attachmenturls" || unknownField === "attachment_x0020_urls") {
    return "Attachment_x0020_URLs field missing on Agents list. Re-run SharePoint provisioning.";
  }
  if (
    unknownField === "screenshoturls"
    || unknownField === "screenshots"
    || unknownField === "screenshot_x0020_urls"
  ) {
    return "Screenshot_x0020_URLs field missing on Agents list. Re-run SharePoint provisioning.";
  }
  return fallback;
}

function isSharePointId(value: string): boolean {
  return SHAREPOINT_ITEM_ID_PATTERN.test(value);
}

function isImageUploadType(contentType: string): boolean {
  const lower = (contentType || "").toLowerCase();
  return lower.startsWith("image/");
}

function isTransientGraphFailure(error: unknown): boolean {
  if (error && typeof error === "object") {
    const graphError = error as GraphError;
    if (typeof graphError.status === "number") {
      return graphError.status === 429
        || graphError.status === 500
        || graphError.status === 502
        || graphError.status === 503
        || graphError.status === 504;
    }
  }
  const message = error instanceof Error ? error.message : "";
  return TRANSIENT_GRAPH_STATUS_PATTERN.test(message)
    || /service unavailable/i.test(message)
    || /throttl/i.test(message);
}

async function sleep(ms: number): Promise<void> {
  await new Promise((resolve) => setTimeout(resolve, ms));
}

async function updateAgentWithTransientRetry(
  provider: ReturnType<typeof getAgentsProvider>,
  agentId: string,
  patch: Partial<AgentRecord>
): Promise<AgentRecord | null> {
  const maxAttempts = 6;
  let lastError: unknown = null;
  for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
    try {
      return await provider.updateAgent(agentId, patch);
    } catch (error) {
      lastError = error;
      if (!isTransientGraphFailure(error) || attempt === maxAttempts) {
        throw error;
      }
      const delayMs = Math.min(700 * (2 ** (attempt - 1)), 12000);
      // eslint-disable-next-line no-console
      console.warn("[agents] transient SharePoint update failure, retrying", {
        agentId,
        attempt,
        maxAttempts,
        delayMs,
      });
      await sleep(delayMs);
    }
  }
  throw lastError instanceof Error ? lastError : new Error("Could not update agent right now.");
}

function createAttachmentRecord(
  fileName: string,
  contentType: string,
  url: string,
  size: number,
  uploadedByUpn: string,
  uploadedByName: string
) {
  return {
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    name: fileName,
    contentType: contentType || "application/octet-stream",
    url,
    size,
    uploadedAt: new Date().toISOString(),
    uploadedByUpn,
    uploadedByName,
  };
}

export function registerAgentsRoutes(ex: any) {
  const router = express.Router();
  const uploadLocal = createLocalUploadMiddleware();
  const uploadSharePoint = createSharePointUploadMiddleware();

  router.use(express.json({ limit: "20mb" }));
  router.use((_req, res, next) => {
    res.setHeader("x-data-provider", getDataProviderMode());
    next();
  });

  router.get("/", async (_req, res) => {
    try {
      const provider = getAgentsProvider(getDataProviderMode());
      const agents = await provider.getAgents();
      return res.status(200).json(agents);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to list agents";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/", async (req, res) => {
    const body = (req.body || {}) as CreateAgentBody;
    const normalized = normalizeAgentBody(body);

    if (!normalized.name || !normalized.short || !normalized.agentUrl) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["name", "short", "agentUrl"],
      });
    }
    if (!normalized.tags || normalized.tags.length === 0) {
      return res.status(400).json({
        error: "Validation failed",
        required: ["tags"],
      });
    }

    try {
      const provider = getAgentsProvider(getDataProviderMode());
      const created = await provider.createAgent(normalized);
      return res.status(201).json(created);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to create agent";
      if (isValidationError(error)) {
        return res.status(400).json({ error: message });
      }
      if (isSchemaMismatch(error)) {
        return res.status(500).json({ error: message });
      }
      return res.status(500).json({ error: message });
    }
  });

  router.put("/:id", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    try {
      const provider = getAgentsProvider(getDataProviderMode());
      const current = await provider.getAgentById(id);
      if (!current) {
        return res.status(404).json({ error: "Agent not found" });
      }

      const body = (req.body || {}) as CreateAgentBody;
      const normalized = normalizeAgentBody(body, current);

      if (!normalized.name || !normalized.short || !normalized.agentUrl) {
        return res.status(400).json({
          error: "Validation failed",
          required: ["name", "short", "agentUrl"],
        });
      }
      if (!normalized.tags || normalized.tags.length === 0) {
        return res.status(400).json({
          error: "Validation failed",
          required: ["tags"],
        });
      }

      const updated = await provider.updateAgent(id, normalized);
      if (!updated) {
        return res.status(404).json({ error: "Agent not found" });
      }
      return res.status(200).json(updated);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to update agent";
      if (isValidationError(error)) {
        return res.status(400).json({ error: message });
      }
      if (isSchemaMismatch(error)) {
        return res.status(500).json({ error: message });
      }
      return res.status(500).json({ error: message });
    }
  });

  router.delete("/:id", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    try {
      const provider = getAgentsProvider(getDataProviderMode());
      const deleted = await provider.deleteAgent(id);
      if (!deleted) {
        return res.status(404).json({ error: "Agent not found" });
      }
      return res.status(200).json({ ok: true, id });
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to delete agent";
      return res.status(500).json({ error: message });
    }
  });

  router.patch("/:id/official", async (req, res) => {
    if (!isAdminRequest(req)) {
      return res.status(403).json({ error: "Access denied" });
    }

    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    const body = (req.body || {}) as UpdateOfficialBody;
    if (typeof body.isOfficial !== "boolean") {
      return res.status(400).json({ error: "Validation failed", required: ["isOfficial"] });
    }

    try {
      const provider = getAgentsProvider(getDataProviderMode());
      const updated = await provider.setOfficial(id, body.isOfficial);
      if (!updated) {
        return res.status(404).json({ error: "Agent not found" });
      }
      return res.status(200).json(updated);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to update official status";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/:id/icon", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    const providerMode = getDataProviderMode();
    if (providerMode === "sharepoint" && !isSharePointId(id)) {
      return res.status(400).json({ error: "Invalid SharePoint item id for icon upload." });
    }

    const middleware = providerMode === "sharepoint"
      ? uploadSharePoint.single("file")
      : uploadLocal.single("file");

    return middleware(req as any, res as any, async (error: unknown) => {
      if (error instanceof multer.MulterError) {
        const message = error.code === "LIMIT_FILE_SIZE"
          ? "File too large (max 4MB)."
          : error.message;
        return res.status(400).json({ error: message });
      }
      if (error instanceof Error) {
        return res.status(400).json({ error: error.message });
      }

      const file = (req as express.Request & { file?: Express.Multer.File }).file;
      if (!file) {
        return res.status(400).json({ error: "No file uploaded." });
      }
      if (!isAllowedImageExtension(file.originalname || "") || !isImageUploadType(file.mimetype || "")) {
        return res.status(400).json({ error: "Only image files are supported for the icon." });
      }

      try {
        const provider = getAgentsProvider(providerMode);
        const current = await provider.getAgentById(id);
        if (!current) {
          return res.status(404).json({ error: "Agent not found" });
        }

        let iconUrl = "";
        if (providerMode === "sharepoint") {
          const buffer = file.buffer;
          if (!buffer || buffer.length === 0) {
            return res.status(400).json({ error: "Uploaded file is empty." });
          }
          const siteId = await getSiteId();
          const driveId = await resolveAttachmentsDriveId(siteId);
          iconUrl = await uploadFileToLibrary({
            siteId,
            driveId,
            folderPath: `Agents/${id}/Icon`,
            fileName: `icon-${normalizeFileName(file.originalname || "icon")}`,
            buffer,
          });
        } else {
          const localName = (file as Express.Multer.File & { filename?: string }).filename;
          if (!localName) {
            return res.status(500).json({ error: "Uploaded file did not persist." });
          }
          iconUrl = `/uploads/${localName}`;
        }

        const updated = await updateAgentWithTransientRetry(provider, id, {
          iconUrl,
          updatedAt: new Date().toISOString(),
        });
        if (!updated) {
          return res.status(404).json({ error: "Agent not found" });
        }
        return res.status(200).json(updated);
      } catch (uploadError) {
        if (isGraphNotFound(uploadError)) {
          return res.status(404).json({ error: "Agent or SharePoint library not found." });
        }
        const baseMessage = uploadError instanceof Error ? uploadError.message : "Could not upload icon right now.";
        const message = schemaMessageForUpload(uploadError, baseMessage);
        return res.status(500).json({ error: message });
      }
    });
  });

  router.post("/:id/attachments", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    const providerMode = getDataProviderMode();
    if (providerMode === "sharepoint" && !isSharePointId(id)) {
      return res.status(400).json({ error: "Invalid SharePoint item id for attachment upload." });
    }

    const middleware = providerMode === "sharepoint"
      ? uploadSharePoint.single("file")
      : uploadLocal.single("file");

    return middleware(req as any, res as any, async (error: unknown) => {
      if (error instanceof multer.MulterError) {
        const message = error.code === "LIMIT_FILE_SIZE"
          ? "File too large (max 4MB)."
          : error.message;
        return res.status(400).json({ error: message });
      }
      if (error instanceof Error) {
        return res.status(400).json({ error: error.message });
      }

      const file = (req as express.Request & { file?: Express.Multer.File }).file;
      if (!file) {
        return res.status(400).json({ error: "No file uploaded." });
      }
      if (!isAllowedAttachmentExtension(file.originalname || "") || !isSupportedUploadType(file.mimetype || "")) {
        return res.status(400).json({ error: "Only images, PDF, or Markdown files are supported for attachments." });
      }

      const uploadedByUpn = toText(req.header("x-user-upn")) || "unknown@unknown";
      const uploadedByName = toText(req.header("x-user-name")) || "Unknown";

      try {
        const provider = getAgentsProvider(providerMode);
        const current = await provider.getAgentById(id);
        if (!current) {
          return res.status(404).json({ error: "Agent not found" });
        }

        let url = "";
        if (providerMode === "sharepoint") {
          const buffer = file.buffer;
          if (!buffer || buffer.length === 0) {
            return res.status(400).json({ error: "Uploaded file is empty." });
          }
          const siteId = await getSiteId();
          const driveId = await resolveAttachmentsDriveId(siteId);
          url = await uploadFileToLibrary({
            siteId,
            driveId,
            folderPath: `Agents/${id}/Attachments`,
            fileName: normalizeFileName(file.originalname || "attachment"),
            buffer,
          });
        } else {
          const localName = (file as Express.Multer.File & { filename?: string }).filename;
          if (!localName) {
            return res.status(500).json({ error: "Uploaded file did not persist." });
          }
          url = `/uploads/${localName}`;
        }

        const attachment = createAttachmentRecord(
          normalizeFileName(file.originalname || "attachment"),
          file.mimetype || "application/octet-stream",
          url,
          file.size,
          uploadedByUpn,
          uploadedByName
        );

        const nextAttachments = [...(current.attachments || []), attachment];
        const updated = await updateAgentWithTransientRetry(provider, id, {
          attachments: nextAttachments,
          updatedAt: new Date().toISOString(),
        });

        if (!updated) {
          return res.status(404).json({ error: "Agent not found" });
        }
        return res.status(200).json(updated);
      } catch (uploadError) {
        if (isGraphNotFound(uploadError)) {
          return res.status(404).json({ error: "Agent or SharePoint library not found." });
        }
        const baseMessage = uploadError instanceof Error ? uploadError.message : "Could not upload attachment right now.";
        const message = schemaMessageForUpload(uploadError, baseMessage);
        return res.status(500).json({ error: message });
      }
    });
  });

  router.post("/:id/screenshots", async (req, res) => {
    const id = toText(req.params.id);
    if (!id) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    const providerMode = getDataProviderMode();
    if (providerMode === "sharepoint" && !isSharePointId(id)) {
      return res.status(400).json({ error: "Invalid SharePoint item id for screenshot upload." });
    }

    const middleware = providerMode === "sharepoint"
      ? uploadSharePoint.single("file")
      : uploadLocal.single("file");

    return middleware(req as any, res as any, async (error: unknown) => {
      if (error instanceof multer.MulterError) {
        const message = error.code === "LIMIT_FILE_SIZE"
          ? "File too large (max 4MB)."
          : error.message;
        return res.status(400).json({ error: message });
      }
      if (error instanceof Error) {
        return res.status(400).json({ error: error.message });
      }

      const file = (req as express.Request & { file?: Express.Multer.File }).file;
      if (!file) {
        return res.status(400).json({ error: "No file uploaded." });
      }
      if (!isImageUploadType(file.mimetype || "") || !isAllowedImageExtension(file.originalname || "")) {
        return res.status(400).json({ error: "Only image files are supported for screenshots." });
      }

      try {
        const provider = getAgentsProvider(providerMode);
        const current = await provider.getAgentById(id);
        if (!current) {
          return res.status(404).json({ error: "Agent not found" });
        }

        let screenshotUrl = "";
        if (providerMode === "sharepoint") {
          const buffer = file.buffer;
          if (!buffer || buffer.length === 0) {
            return res.status(400).json({ error: "Uploaded file is empty." });
          }
          const siteId = await getSiteId();
          const driveId = await resolveAttachmentsDriveId(siteId);
          screenshotUrl = await uploadFileToLibrary({
            siteId,
            driveId,
            folderPath: `Agents/${id}/Screenshots`,
            fileName: `screenshot-${normalizeFileName(file.originalname || "screenshot")}`,
            buffer,
          });
        } else {
          const localName = (file as Express.Multer.File & { filename?: string }).filename;
          if (!localName) {
            return res.status(500).json({ error: "Uploaded file did not persist." });
          }
          screenshotUrl = `/uploads/${localName}`;
        }

        const nextScreenshots = Array.from(
          new Map(
            [...(current.screenshots || []), screenshotUrl]
              .map((value) => value.trim())
              .filter(Boolean)
              .map((value) => [value.toLowerCase(), value] as const)
          ).values()
        );

        const updated = await updateAgentWithTransientRetry(provider, id, {
          screenshots: nextScreenshots,
          updatedAt: new Date().toISOString(),
        });

        if (!updated) {
          return res.status(404).json({ error: "Agent not found" });
        }
        return res.status(200).json(updated);
      } catch (uploadError) {
        if (isGraphNotFound(uploadError)) {
          return res.status(404).json({ error: "Agent or SharePoint library not found." });
        }
        const baseMessage = uploadError instanceof Error ? uploadError.message : "Could not upload screenshot right now.";
        const message = schemaMessageForUpload(uploadError, baseMessage);
        return res.status(500).json({ error: message });
      }
    });
  });

  ex.use("/api/agents", router);
  return router;
}
