import express from "express";

import { addPrompt, listPrompts, votePrompt } from "../../Tab/data/promptsStore";
import { PromptRecord } from "../../Tab/models/prompt";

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

  ex.use("/api/prompts", router);
  return router;
}

export default registerPromptsRoutes;
