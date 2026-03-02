import { dedupeTags } from "../../data/taxonomy";
import { PromptRecord } from "../../Tab/models/prompt";
import { graphFetch, GraphError } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";
import { IDataProvider, Prompt } from "./IDataProvider";

type SharePointItem = {
  id?: unknown;
  fields?: Record<string, unknown> | null;
};

function makeProviderError(message: string, code = "PROVIDER_ERROR"): Error & { code: string } {
  const error = new Error(message) as Error & { code: string };
  error.code = code;
  return error;
}

function makeNotFoundError(message = "Prompt not found"): Error & { code: string } {
  return makeProviderError(message, "NOT_FOUND");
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

function splitCsv(input: string): string[] {
  if (!input) return [];
  return dedupeTags(
    input
      .split(",")
      .map((item) => item.trim())
      .filter(Boolean)
  );
}

function joinCsv(values: string[]): string {
  return dedupeTags(values).join(",");
}

function normalizeUpnList(values: string[]): string[] {
  const seen = new Set<string>();
  const result: string[] = [];

  for (const value of values) {
    const upn = toText(value);
    const key = upn.toLowerCase();
    if (!upn || seen.has(key)) continue;
    seen.add(key);
    result.push(upn);
  }

  return result;
}

function parseVoters(value: unknown): string[] {
  return normalizeUpnList(splitCsv(toText(value)));
}

function isLikelyInlineBase64(value: string): boolean {
  const trimmed = value.trim();
  if (!trimmed) return false;

  if (trimmed.toLowerCase().startsWith("data:image/")) return true;
  if (trimmed.toLowerCase().includes("base64,")) return true;
  if (
    trimmed.length > 2048 &&
    !/^https?:\/\//i.test(trimmed) &&
    !trimmed.startsWith("/")
  ) {
    return /^[A-Za-z0-9+/=\r\n]+$/.test(trimmed);
  }

  return false;
}

function sanitizeFieldValue(value: unknown): string {
  const text = toText(value);
  if (!text) return "";
  return isLikelyInlineBase64(text) ? "" : text;
}

function itemIdValue(item: SharePointItem): string {
  return toText(item.id);
}

function toPrompt(item: SharePointItem): PromptRecord {
  const fields = (item.fields || {}) as Record<string, unknown>;
  const id = itemIdValue(item);
  const title = toText(fields.Title);
  const promptText = toText(fields.PromptText);
  const app = toText(fields.App) || "General";
  const team = toText(fields.Department) || "General";
  const tags = dedupeTags(splitCsv(toText(fields.Tags)));
  const createdByUpn = toText(fields.CreatedByUpn) || "unknown@unknown";
  const createdByName = toText(fields.CreatedByName) || "Unknown";
  const createdAt = toText(fields.CreatedAt) || new Date().toISOString();
  const updatedAt = toText(fields.UpdatedAt) || createdAt;
  const votes = toInt(fields.UpvoteCount, 0);
  const votersUpn = parseVoters(fields.VotersUpn);
  const usage = toInt(fields.UsageCount, 0);
  const author = createdByName || createdByUpn || "Unknown";

  return {
    id,
    title,
    app,
    team,
    text: promptText,
    promptText,
    author,
    createdByUpn,
    createdByName,
    usage,
    votes,
    voteCount: votes,
    votersUpn,
    votedByUpns: votersUpn,
    tags,
    coverImageUrl: undefined,
    attachments: [],
    createdAt,
    updatedAt,
  };
}

function isNotFoundGraphError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const graphError = error as GraphError;
  return graphError.status === 404;
}

function asGraphMessage(error: unknown): string {
  if (error instanceof Error) return error.message;
  return "SharePoint Graph operation failed";
}

export class SharePointDataProvider implements IDataProvider {
  private readonly listTitle: string;

  constructor() {
    this.listTitle = toText(process.env.SHAREPOINT_PROMPTS_LIST) || "Prompts";
    // Validate base config early.
    if (!toText(process.env.SITE_URL)) {
      throw makeProviderError("SITE_URL is required when DATA_PROVIDER=sharepoint", "CONFIG_ERROR");
    }
    if (!toText(process.env.TENANT_ID) || !toText(process.env.CLIENT_ID) || !toText(process.env.CLIENT_SECRET)) {
      throw makeProviderError(
        "TENANT_ID, CLIENT_ID, and CLIENT_SECRET are required when DATA_PROVIDER=sharepoint",
        "CONFIG_ERROR"
      );
    }
  }

  private async getGraphContext(): Promise<{ siteId: string; listId: string }> {
    const siteId = await getSiteId();
    const listId = await getListId(this.listTitle);
    return { siteId, listId };
  }

  private async getItemByIdOrNull(id: string): Promise<SharePointItem | null> {
    const itemId = toText(id);
    if (!itemId) return null;
    const { siteId, listId } = await this.getGraphContext();

    try {
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}?$expand=fields`
      )) as SharePointItem | null;
      return payload && typeof payload === "object" ? payload : null;
    } catch (error) {
      if (isNotFoundGraphError(error)) {
        return null;
      }
      throw makeProviderError(asGraphMessage(error));
    }
  }

  private toSharePointFields(prompt: Prompt): Record<string, unknown> {
    return {
      Title: sanitizeFieldValue(prompt.title),
      PromptText: sanitizeFieldValue(prompt.promptText || prompt.text || ""),
      App: sanitizeFieldValue(prompt.app),
      Department: sanitizeFieldValue(prompt.team),
      Tags: sanitizeFieldValue(joinCsv(prompt.tags || [])),
      CreatedByUpn: sanitizeFieldValue(prompt.createdByUpn),
      CreatedByName: sanitizeFieldValue(prompt.createdByName),
      CreatedAt: sanitizeFieldValue(prompt.createdAt || new Date().toISOString()),
      UpdatedAt: sanitizeFieldValue(prompt.updatedAt || new Date().toISOString()),
      UpvoteCount: toInt(prompt.votes, 0),
      UsageCount: toInt(prompt.usage, 0),
      VotersUpn: sanitizeFieldValue(joinCsv(prompt.votersUpn || prompt.votedByUpns || [])),
      HeroImageUrl: "",
    };
  }

  async getPrompts(): Promise<Prompt[]> {
    const { siteId, listId } = await this.getGraphContext();

    try {
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=5000`
      )) as { value?: SharePointItem[] } | null;

      const items = Array.isArray(payload?.value) ? payload!.value : [];
      return items
        .map((item) => toPrompt(item))
        .sort((a, b) => b.createdAt.localeCompare(a.createdAt) || b.updatedAt.localeCompare(a.updatedAt));
    } catch (error) {
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async getPromptById(id: string): Promise<Prompt | null> {
    const item = await this.getItemByIdOrNull(id);
    if (!item) return null;
    return toPrompt(item);
  }

  async createPrompt(prompt: Prompt): Promise<Prompt> {
    const { siteId, listId } = await this.getGraphContext();
    const normalizedPrompt: Prompt = {
      ...prompt,
      createdAt: prompt.createdAt || new Date().toISOString(),
      updatedAt: prompt.updatedAt || prompt.createdAt || new Date().toISOString(),
      tags: Array.isArray(prompt.tags) ? prompt.tags : [],
      votersUpn: Array.isArray(prompt.votersUpn)
        ? prompt.votersUpn
        : Array.isArray(prompt.votedByUpns)
          ? prompt.votedByUpns
          : [],
      votedByUpns: Array.isArray(prompt.votedByUpns)
        ? prompt.votedByUpns
        : Array.isArray(prompt.votersUpn)
          ? prompt.votersUpn
          : [],
      coverImageUrl: undefined,
      attachments: [],
    };

    try {
      const payload = (await graphFetch(`/sites/${siteId}/lists/${listId}/items`, {
        method: "POST",
        body: JSON.stringify({
          fields: this.toSharePointFields(normalizedPrompt),
        }),
      })) as SharePointItem | null;

      const createdId = payload ? itemIdValue(payload) : "";
      if (!createdId) {
        throw makeProviderError("SharePoint create response missing item id");
      }

      const reloaded = await this.getItemByIdOrNull(createdId);
      if (!reloaded) {
        throw makeProviderError("Created prompt could not be reloaded from SharePoint");
      }

      return toPrompt(reloaded);
    } catch (error) {
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async updatePrompt(id: string, patch: Partial<Prompt>): Promise<void> {
    const current = await this.getPromptById(id);
    if (!current) {
      throw makeNotFoundError();
    }

    const merged: Prompt = {
      ...current,
      ...patch,
      id: current.id,
      text: patch.text ?? patch.promptText ?? current.text,
      promptText: patch.promptText ?? patch.text ?? current.promptText ?? current.text,
      tags: Array.isArray(patch.tags) ? patch.tags : current.tags,
      votersUpn: Array.isArray(patch.votersUpn)
        ? patch.votersUpn
        : Array.isArray(patch.votedByUpns)
          ? patch.votedByUpns
          : current.votersUpn,
      votedByUpns: Array.isArray(patch.votedByUpns)
        ? patch.votedByUpns
        : Array.isArray(patch.votersUpn)
          ? patch.votersUpn
          : current.votedByUpns,
      updatedAt: patch.updatedAt || new Date().toISOString(),
      coverImageUrl: undefined,
      attachments: [],
    };

    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(id)}/fields`, {
        method: "PATCH",
        body: JSON.stringify(this.toSharePointFields(merged)),
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) {
        throw makeNotFoundError();
      }
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async deletePrompt(id: string): Promise<void> {
    const itemId = toText(id);
    if (!itemId) {
      throw makeNotFoundError();
    }

    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}`, {
        method: "DELETE",
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) {
        throw makeNotFoundError();
      }
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async upvotePrompt(id: string, userUpn: string): Promise<void> {
    const prompt = await this.getPromptById(id);
    if (!prompt) {
      throw makeNotFoundError();
    }

    const voter = toText(userUpn);
    const voterKey = voter.toLowerCase();
    if (!voterKey) {
      throw makeProviderError("Missing voter UPN", "VALIDATION_ERROR");
    }

    const currentVoters = normalizeUpnList(prompt.votersUpn || prompt.votedByUpns || []);
    const alreadyVoted = currentVoters.some((item) => item.toLowerCase() === voterKey);
    if (alreadyVoted) {
      return;
    }

    const nextVoters = [...currentVoters, voter];
    const nextVotes = Math.max(0, toInt(prompt.votes, currentVoters.length) + 1);

    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(id)}/fields`, {
        method: "PATCH",
        body: JSON.stringify({
          UpvoteCount: nextVotes,
          VotersUpn: joinCsv(nextVoters),
          UpdatedAt: new Date().toISOString(),
        }),
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) {
        throw makeNotFoundError();
      }
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async incrementUsage(id: string): Promise<void> {
    const prompt = await this.getPromptById(id);
    if (!prompt) {
      throw makeNotFoundError();
    }

    const nextUsage = Math.max(0, toInt(prompt.usage, 0) + 1);
    const { siteId, listId } = await this.getGraphContext();

    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(id)}/fields`, {
        method: "PATCH",
        body: JSON.stringify({
          UsageCount: nextUsage,
          UpdatedAt: new Date().toISOString(),
        }),
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) {
        throw makeNotFoundError();
      }
      throw makeProviderError(asGraphMessage(error));
    }
  }
}

