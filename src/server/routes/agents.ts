import express from "express";

import { AgentRecord } from "../../Tab/models/agent";
import { COMMUNITY_DEPARTMENT, dedupeTags, normalizeDepartment, normalizeTag } from "../../data/taxonomy";
import { isAdminRequest } from "../auth/adminAccess";
import { getAgentsProvider } from "../data/AgentsDataProvider";
import { getDataProviderMode } from "../data/providerFactory";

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

export function registerAgentsRoutes(ex: any) {
  const router = express.Router();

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

  ex.use("/api/agents", router);
  return router;
}
