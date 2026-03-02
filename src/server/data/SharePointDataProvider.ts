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
      // fall through to delimiter split
    }
  }

  return trimmed
    .split(/[,\n]+/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function parseTags(value: unknown): string[] {
  const text = toText(value);
  if (!text) return [];
  return dedupeTags(splitDelimited(text));
}

function joinTags(values: string[]): string {
  return dedupeTags(values || []).join(",");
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
  return normalizeUpnList(splitDelimited(toText(value)));
}

function joinVoters(values: string[]): string {
  return normalizeUpnList(values || []).join(",");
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

function isNotFoundGraphError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const graphError = error as GraphError;
  return graphError.status === 404;
}

function asGraphMessage(error: unknown): string {
  if (error instanceof Error) return error.message;
  return "SharePoint Graph operation failed";
}

function toPrompt(item: SharePointItem): PromptRecord {
  const fields = (item.fields || {}) as Record<string, unknown>;
  const id = itemIdValue(item);
  const title = toText(fields.Title);
  const promptText = toText(fields.PromptText);
  const app = toText(fields.App) || "General";
  const team = toText(fields.Department) || "General";
  const tags = parseTags(fields.Tags);
  const createdByUpn = toText(fields.CreatedByUpn) || "unknown@unknown";
  const createdByName = toText(fields.CreatedByName) || "Unknown";
  const createdAt = toText(fields.CreatedAt) || new Date().toISOString();
  const updatedAt = toText(fields.UpdatedAt) || createdAt;
  const votes = toInt(fields.UpvoteCount, 0);
  const usage = toInt(fields.UsageCount, 0);
  const votersUpn = parseVoters(fields.VotersUpn);
  const coverImageUrl = toText(fields.HeroImageUrl) || undefined;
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
    coverImageUrl,
    attachments: [],
    createdAt,
    updatedAt,
  };
}

export class SharePointDataProvider implements IDataProvider {
  private readonly listTitle: string;

  constructor() {
    this.listTitle = toText(process.env.SHAREPOINT_PROMPTS_LIST) || "Prompts";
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
      if (isNotFoundGraphError(error)) return null;
      throw makeProviderError(asGraphMessage(error));
    }
  }

  private toCreateFields(prompt: Prompt): Record<string, unknown> {
    return {
      Title: sanitizeFieldValue(prompt.title),
      PromptText: sanitizeFieldValue(prompt.promptText || prompt.text || ""),
      App: sanitizeFieldValue(prompt.app),
      Department: sanitizeFieldValue(prompt.team),
      Tags: sanitizeFieldValue(joinTags(prompt.tags || [])),
      CreatedByUpn: sanitizeFieldValue(prompt.createdByUpn),
      CreatedByName: sanitizeFieldValue(prompt.createdByName),
      CreatedAt: sanitizeFieldValue(prompt.createdAt || new Date().toISOString()),
      UpdatedAt: sanitizeFieldValue(prompt.updatedAt || new Date().toISOString()),
      UpvoteCount: 0,
      UsageCount: 0,
      VotersUpn: "",
      ArcadeId: sanitizeFieldValue(prompt.id || ""),
      HeroImageUrl: "",
    };
  }

  async getPrompts(): Promise<Prompt[]> {
    const { siteId, listId } = await this.getGraphContext();
    try {
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=200`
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
    return item ? toPrompt(item) : null;
  }

  async createPrompt(prompt: Prompt): Promise<Prompt> {
    const { siteId, listId } = await this.getGraphContext();
    const normalized: Prompt = {
      ...prompt,
      createdAt: prompt.createdAt || new Date().toISOString(),
      updatedAt: prompt.updatedAt || prompt.createdAt || new Date().toISOString(),
      tags: Array.isArray(prompt.tags) ? prompt.tags : [],
      coverImageUrl: undefined,
      attachments: [],
    };

    try {
      const payload = (await graphFetch(`/sites/${siteId}/lists/${listId}/items`, {
        method: "POST",
        body: JSON.stringify({ fields: this.toCreateFields(normalized) }),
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
    if (!current) throw makeNotFoundError();

    const merged: Prompt = {
      ...current,
      ...patch,
      id: current.id,
      text: patch.text ?? patch.promptText ?? current.text,
      promptText: patch.promptText ?? patch.text ?? current.promptText ?? current.text,
      tags: Array.isArray(patch.tags) ? patch.tags : current.tags,
      updatedAt: patch.updatedAt || new Date().toISOString(),
      coverImageUrl: undefined,
      attachments: [],
    };

    const fieldsPatch: Record<string, unknown> = {
      UpdatedAt: sanitizeFieldValue(merged.updatedAt || new Date().toISOString()),
    };
    if (typeof patch.title === "string") fieldsPatch.Title = sanitizeFieldValue(merged.title);
    if (typeof patch.promptText === "string" || typeof patch.text === "string") {
      fieldsPatch.PromptText = sanitizeFieldValue(merged.promptText || merged.text || "");
    }
    if (typeof patch.app === "string") fieldsPatch.App = sanitizeFieldValue(merged.app);
    if (typeof patch.team === "string") fieldsPatch.Department = sanitizeFieldValue(merged.team);
    if (Array.isArray(patch.tags) || typeof patch.tags === "string") {
      fieldsPatch.Tags = sanitizeFieldValue(joinTags(merged.tags || []));
    }

    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(id)}/fields`, {
        method: "PATCH",
        body: JSON.stringify(fieldsPatch),
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) throw makeNotFoundError();
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async deletePrompt(id: string): Promise<void> {
    const itemId = toText(id);
    if (!itemId) throw makeNotFoundError();

    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}`, {
        method: "DELETE",
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) throw makeNotFoundError();
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async upvotePrompt(id: string, userUpn: string): Promise<void> {
    const prompt = await this.getPromptById(id);
    if (!prompt) throw makeNotFoundError();

    const voter = toText(userUpn);
    const voterKey = voter.toLowerCase();
    if (!voterKey) throw makeProviderError("Missing voter UPN", "VALIDATION_ERROR");

    const currentVoters = normalizeUpnList(prompt.votersUpn || prompt.votedByUpns || []);
    const alreadyVoted = currentVoters.some((item) => item.toLowerCase() === voterKey);
    const nextVoters = alreadyVoted
      ? currentVoters.filter((item) => item.toLowerCase() !== voterKey)
      : [...currentVoters, voter];
    const currentVotes = Math.max(0, toInt(prompt.votes, currentVoters.length));
    const nextVotes = Math.max(0, currentVotes + (alreadyVoted ? -1 : 1));

    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(id)}/fields`, {
        method: "PATCH",
        body: JSON.stringify({
          UpvoteCount: nextVotes,
          VotersUpn: joinVoters(nextVoters),
          UpdatedAt: new Date().toISOString(),
        }),
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) throw makeNotFoundError();
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async incrementUsage(id: string): Promise<void> {
    const prompt = await this.getPromptById(id);
    if (!prompt) throw makeNotFoundError();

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
      if (isNotFoundGraphError(error)) throw makeNotFoundError();
      throw makeProviderError(asGraphMessage(error));
    }
  }
}

