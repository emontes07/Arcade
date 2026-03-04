import path from "path";

import { dedupeTags } from "../../data/taxonomy";
import { AttachmentRecord, PromptRecord } from "../../Tab/models/prompt";
import { uploadFileToLibrary } from "../sharepoint/fileUpload";
import { graphFetch, GraphError } from "../sharepoint/graphClient";
import { getDriveIdForLibrary, getListId, getSiteId } from "../sharepoint/sharepointIds";
import { IDataProvider, Prompt } from "./IDataProvider";

type SharePointItem = {
  id?: unknown;
  fields?: Record<string, unknown> | null;
};

type ParsedDataUrl = {
  mimeType: string;
  extension: string;
  buffer: Buffer;
};

type PromptFieldLookup = {
  byName: Map<string, string>;
  byInternal: Map<string, string>;
  byCanonical: Map<string, string>;
  expiresAt: number;
};

const ATTACHMENTS_LIBRARY_NAME = "Attachments";
const ATTACHMENT_URLS_FIELD = "AttachmentUrls";
const OFFICIAL_FIELDS = ["Is_x0020_Official", "IsOfficial"] as const;
const AGENT_ID_FIELD_ALIASES = ["Agent_x0020_Id", "AgentId", "Agent Id", "AgentID"] as const;
const AGENT_NAME_FIELD_ALIASES = ["Agent_x0020_Name", "AgentName", "Agent Name"] as const;
const AGENT_URL_FIELD_ALIASES = ["Agent_x0020_URL", "Agent_x0020_Url", "AgentUrl", "Agent URL"] as const;
const SHAREPOINT_ITEM_ID_PATTERN = /^\d+$/;
const OFFICIAL_FIELD_MISSING_MESSAGE =
  "Official field missing. Expected Is_x0020_Official or IsOfficial.";
const FIELD_LOOKUP_TTL_MS = 10 * 60 * 1000;
const MAX_HERO_IMAGE_BYTES = 1_500_000;
const ALLOWED_HERO_MIME_TYPES = new Set(["image/png", "image/jpeg", "image/jpg", "image/webp"]);
const HERO_IMAGE_TOO_LARGE_MESSAGE = "Cover image too large (max 1.5MB). Please choose a smaller image.";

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

function toBoolean(value: unknown, fallback = false): boolean {
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();
    if (!normalized) return fallback;
    if (normalized === "true" || normalized === "1" || normalized === "yes") return true;
    if (normalized === "false" || normalized === "0" || normalized === "no") return false;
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
      // Fall through to delimiter split.
    }
  }

  return trimmed
    .split(/[,\n]+/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function dedupeUrls(urls: string[]): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const value of urls) {
    const url = toText(value);
    const key = url.toLowerCase();
    if (!url || seen.has(key)) continue;
    seen.add(key);
    result.push(url);
  }
  return result;
}

function parseAttachmentUrls(value: unknown): string[] {
  const text = toText(value);
  if (!text) return [];

  if (text.startsWith("[") && text.endsWith("]")) {
    try {
      const parsed = JSON.parse(text) as unknown;
      if (Array.isArray(parsed)) {
        return dedupeUrls(
          parsed
            .map((item) => (typeof item === "string" ? item : ""))
            .map((item) => item.trim())
        );
      }
    } catch {
      // Fall through to simple split.
    }
  }

  return dedupeUrls(splitDelimited(text));
}

function serializeAttachmentUrls(urls: string[]): string {
  return JSON.stringify(dedupeUrls(urls));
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
  if (trimmed.length > 2048 && !/^https?:\/\//i.test(trimmed) && !trimmed.startsWith("/")) {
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

function ensureSharePointItemId(id: string, routeLabel: string): string {
  const trimmed = toText(id);
  if (!SHAREPOINT_ITEM_ID_PATTERN.test(trimmed)) {
    throw makeProviderError(
      `Invalid SharePoint item id. This prompt is not backed by SharePoint. (${routeLabel})`,
      "INVALID_SHAREPOINT_ITEM_ID"
    );
  }
  return trimmed;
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

function hasProviderCode(error: unknown): error is Error & { code: string } {
  return !!error && typeof error === "object" && typeof (error as { code?: unknown }).code === "string";
}

function isMissingIsOfficialFieldError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const graphError = error as GraphError;
  const message = [
    typeof graphError.graphMessage === "string" ? graphError.graphMessage : "",
    typeof graphError.message === "string" ? graphError.message : "",
    typeof graphError.responseBody === "string" ? graphError.responseBody : "",
  ]
    .join(" ")
    .toLowerCase();

  const hasOfficialFieldToken =
    message.includes("isofficial")
    || message.includes("is_x0020_official")
    || message.includes("official field missing on prompts list");
  if (!hasOfficialFieldToken) return false;

  return (
    message.includes("field") ||
    message.includes("column") ||
    message.includes("not recognized") ||
    message.includes("invalid request") ||
    message.includes("property")
  );
}

function resolveOfficialFieldValue(fields: Record<string, unknown>): boolean {
  const directValue = fields[OFFICIAL_FIELDS[0]] ?? fields[OFFICIAL_FIELDS[1]];
  if (typeof directValue !== "undefined" && directValue !== null) {
    return toBoolean(directValue, false);
  }

  const officialKey = Object.keys(fields).find((key) => /^is_x0020_official\d*$/i.test(key));
  if (officialKey) {
    return toBoolean(fields[officialKey], false);
  }

  return false;
}

function getFieldValueByAliases(fields: Record<string, unknown>, aliases: readonly string[]): unknown {
  for (const alias of aliases) {
    if (Object.prototype.hasOwnProperty.call(fields, alias)) {
      return fields[alias];
    }
  }

  const lowerMap = new Map<string, unknown>();
  const canonicalMap = new Map<string, unknown>();
  for (const [key, value] of Object.entries(fields)) {
    lowerMap.set(normalizeKey(key), value);
    canonicalMap.set(normalizeFieldAlias(key), value);
  }

  for (const alias of aliases) {
    const exact = normalizeKey(alias);
    if (lowerMap.has(exact)) return lowerMap.get(exact);
    const canonical = normalizeFieldAlias(alias);
    if (canonicalMap.has(canonical)) return canonicalMap.get(canonical);
  }

  return undefined;
}

function normalizeKey(value: string): string {
  return value.trim().toLowerCase();
}

function normalizeFieldAlias(value: string): string {
  return normalizeKey(value).replace(/[^a-z0-9]/g, "");
}

function parseUnrecognizedFieldName(error: unknown): string | null {
  if (!error || typeof error !== "object") return null;
  const graphError = error as GraphError;
  const fragments: string[] = [];

  if (typeof graphError.graphMessage === "string") fragments.push(graphError.graphMessage);
  if (typeof graphError.message === "string") fragments.push(graphError.message);
  if (typeof graphError.responseBody === "string") {
    fragments.push(graphError.responseBody);
  } else if (graphError.responseBody && typeof graphError.responseBody === "object") {
    fragments.push(JSON.stringify(graphError.responseBody));
  }

  const text = fragments.join(" ");
  const match = text.match(/Field ['"]([^'"]+)['"] is not recognized/i);
  return match?.[1]?.trim() || null;
}

function findResolvedFieldInLookup(
  lookup: PromptFieldLookup,
  candidates: readonly string[]
): string | null {
  for (const candidate of candidates) {
    const exact = normalizeKey(candidate);
    if (lookup.byInternal.has(exact)) {
      return lookup.byInternal.get(exact) || null;
    }
    if (lookup.byName.has(exact)) {
      return lookup.byName.get(exact) || null;
    }
    const canonical = normalizeFieldAlias(candidate);
    if (lookup.byCanonical.has(canonical)) {
      return lookup.byCanonical.get(canonical) || null;
    }
  }
  return null;
}

function sanitizeFileName(originalName: string): string {
  const baseName = path.basename(originalName || "").trim();
  const cleaned = baseName.replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, " ").trim();
  return cleaned || `file-${Date.now()}`;
}

function inferMimeFromFileName(fileName: string): string {
  const ext = path.extname(fileName).toLowerCase();
  if (ext === ".png") return "image/png";
  if (ext === ".jpg" || ext === ".jpeg") return "image/jpeg";
  if (ext === ".gif") return "image/gif";
  if (ext === ".webp") return "image/webp";
  if (ext === ".pdf") return "application/pdf";
  return "application/octet-stream";
}

function inferExtensionFromMime(mimeType: string): string {
  const normalized = mimeType.toLowerCase();
  if (normalized === "image/jpeg" || normalized === "image/jpg") return "jpg";
  if (normalized === "image/png") return "png";
  if (normalized === "image/gif") return "gif";
  if (normalized === "image/webp") return "webp";
  if (normalized === "application/pdf") return "pdf";
  return "bin";
}

function isAllowedHeroMimeType(mimeType: string): boolean {
  return ALLOWED_HERO_MIME_TYPES.has(mimeType.toLowerCase());
}

function parseDataUrl(value: string): ParsedDataUrl | null {
  const match = value.match(/^data:([^;,]+);base64,(.+)$/i);
  if (!match) return null;
  const mimeType = toText(match[1]).toLowerCase();
  const base64Payload = toText(match[2]);
  if (!mimeType || !base64Payload) return null;

  try {
    const buffer = Buffer.from(base64Payload, "base64");
    if (!buffer.length) return null;
    return {
      mimeType,
      extension: inferExtensionFromMime(mimeType),
      buffer,
    };
  } catch {
    return null;
  }
}

function parseHeroDataUrl(value: string): ParsedDataUrl {
  const parsed = parseDataUrl(value);
  if (!parsed) {
    throw makeProviderError("Invalid cover image payload", "VALIDATION_ERROR");
  }
  if (!isAllowedHeroMimeType(parsed.mimeType)) {
    throw makeProviderError("Cover image must be PNG, JPG, or WEBP.", "VALIDATION_ERROR");
  }
  if (parsed.buffer.byteLength > MAX_HERO_IMAGE_BYTES) {
    throw makeProviderError(HERO_IMAGE_TOO_LARGE_MESSAGE, "VALIDATION_ERROR");
  }
  return parsed;
}

function attachmentFromUrl(
  promptId: string,
  url: string,
  createdByUpn: string,
  createdByName: string,
  createdAt: string
): AttachmentRecord {
  const safeUrl = toText(url);
  const nameFromUrl = (() => {
    try {
      const parsed = new URL(safeUrl);
      const last = decodeURIComponent(parsed.pathname.split("/").pop() || "");
      return last || "attachment";
    } catch {
      return sanitizeFileName(safeUrl.split("/").pop() || "attachment");
    }
  })();

  return {
    id: `${promptId}-${nameFromUrl}`.replace(/[^\w.-]+/g, "-"),
    promptId,
    fileName: nameFromUrl,
    contentType: inferMimeFromFileName(nameFromUrl),
    size: 0,
    url: safeUrl,
    uploadedByUpn: createdByUpn || "unknown@unknown",
    uploadedByName: createdByName || "Unknown",
    uploadedAt: createdAt || new Date().toISOString(),
  };
}

function toPrompt(item: SharePointItem): PromptRecord {
  const fields = (item.fields || {}) as Record<string, unknown>;
  const id = itemIdValue(item);
  const arcadeId = toText(fields.ArcadeId) || undefined;
  const title = toText(fields.Title);
  const promptText = toText(fields.PromptText);
  const app = toText(fields.App) || "General";
  const agentId = toText(getFieldValueByAliases(fields, AGENT_ID_FIELD_ALIASES)) || undefined;
  const agentName = toText(getFieldValueByAliases(fields, AGENT_NAME_FIELD_ALIASES)) || undefined;
  const agentUrl = toText(getFieldValueByAliases(fields, AGENT_URL_FIELD_ALIASES)) || undefined;
  const team = toText(fields.Department) || "General";
  const tags = parseTags(fields.Tags);
  const createdByUpn = toText(fields.CreatedByUpn) || "unknown@unknown";
  const createdByName = toText(fields.CreatedByName) || "Unknown";
  const createdAt = toText(fields.CreatedAt) || new Date().toISOString();
  const updatedAt = toText(fields.UpdatedAt) || createdAt;
  const votes = toInt(fields.UpvoteCount, 0);
  const usage = toInt(fields.UsageCount, 0);
  const votersUpn = parseVoters(fields.VotersUpn);
  const isOfficial = resolveOfficialFieldValue(fields);
  const coverImageUrl = toText(fields.HeroImageUrl) || undefined;
  const attachmentUrls = parseAttachmentUrls(fields[ATTACHMENT_URLS_FIELD]);
  const attachments = attachmentUrls.map((url) =>
    attachmentFromUrl(id, url, createdByUpn, createdByName, updatedAt)
  );
  const author = createdByName || createdByUpn || "Unknown";

  return {
    id,
    title,
    app,
    agentId,
    agentName,
    agentUrl,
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
    isOfficial,
    coverImageUrl,
    coverImageSelected: !!coverImageUrl,
    attachments,
    arcadeId,
    createdAt,
    updatedAt,
  };
}

export class SharePointDataProvider implements IDataProvider {
  private readonly listTitle: string;
  private promptFieldLookup: PromptFieldLookup | null = null;
  private promptFieldLookupPromise: Promise<PromptFieldLookup> | null = null;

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

  private async getPromptFieldLookup(forceRefresh = false): Promise<PromptFieldLookup> {
    const now = Date.now();
    if (!forceRefresh && this.promptFieldLookup && this.promptFieldLookup.expiresAt > now) {
      return this.promptFieldLookup;
    }

    if (this.promptFieldLookupPromise) {
      return this.promptFieldLookupPromise;
    }

    this.promptFieldLookupPromise = (async () => {
      const { siteId, listId } = await this.getGraphContext();
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/columns?$top=500`
      )) as { value?: Record<string, unknown>[] } | null;
      const columns = Array.isArray(payload?.value) ? payload.value : [];

      const byName = new Map<string, string>();
      const byInternal = new Map<string, string>();
      const byCanonical = new Map<string, string>();

      const registerAlias = (alias: string, internalName: string): void => {
        const normalized = normalizeKey(alias);
        const canonical = normalizeFieldAlias(alias);
        if (normalized && !byName.has(normalized)) {
          byName.set(normalized, internalName);
        }
        if (canonical && !byCanonical.has(canonical)) {
          byCanonical.set(canonical, internalName);
        }
      };

      for (const column of columns) {
        const internalName = toText(column.name) || toText(column.internalName) || toText(column.staticName);
        if (!internalName) continue;

        const internalKey = normalizeKey(internalName);
        if (internalKey && !byInternal.has(internalKey)) {
          byInternal.set(internalKey, internalName);
        }

        const aliases = [
          toText(column.displayName),
          toText(column.name),
          toText(column.internalName),
          toText(column.staticName),
        ].filter(Boolean);
        for (const alias of aliases) {
          registerAlias(alias, internalName);
        }
      }

      const lookup: PromptFieldLookup = {
        byName,
        byInternal,
        byCanonical,
        expiresAt: now + FIELD_LOOKUP_TTL_MS,
      };
      this.promptFieldLookup = lookup;
      return lookup;
    })()
      .finally(() => {
        this.promptFieldLookupPromise = null;
      });

    return this.promptFieldLookupPromise;
  }

  private async resolvePromptFieldInternalName(candidates: readonly string[]): Promise<string | null> {
    if (!candidates.length) return null;
    const cachedLookup = await this.getPromptFieldLookup();
    const cachedMatch = findResolvedFieldInLookup(cachedLookup, candidates);
    if (cachedMatch) return cachedMatch;

    const refreshedLookup = await this.getPromptFieldLookup(true);
    return findResolvedFieldInLookup(refreshedLookup, candidates);
  }

  private async resolveOfficialFieldInternalName(): Promise<string | null> {
    return this.resolvePromptFieldInternalName(OFFICIAL_FIELDS);
  }

  private async setOptionalPromptField(
    fields: Record<string, unknown>,
    preferredLabel: string,
    aliases: readonly string[],
    value: unknown
  ): Promise<void> {
    const resolved = await this.resolvePromptFieldInternalName(aliases);
    if (!resolved) {
      // eslint-disable-next-line no-console
      console.warn(`[sharepoint] field missing: ${preferredLabel}`);
      return;
    }
    fields[resolved] = value;
  }

  private async getItemByIdOrNull(id: string): Promise<SharePointItem | null> {
    const itemId = ensureSharePointItemId(id, "getPromptById");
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

  private toCreateFields(prompt: Prompt, officialFieldInternalName: string | null): Record<string, unknown> {
    const coverImageSelected =
      typeof prompt.coverImageSelected === "boolean"
        ? prompt.coverImageSelected
        : !!toText(prompt.coverImageUrl);
    const safeCoverImageUrl = coverImageSelected
      ? sanitizeFieldValue(prompt.coverImageUrl || "")
      : "";
    const fields: Record<string, unknown> = {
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
      ArcadeId: sanitizeFieldValue(prompt.arcadeId || prompt.id || ""),
      HeroImageUrl: safeCoverImageUrl,
      AttachmentUrls: "[]",
    };

    if (officialFieldInternalName) {
      fields[officialFieldInternalName] = false;
    }

    return fields;
  }

  private async uploadPromptFile(
    siteId: string,
    driveId: string,
    promptId: string,
    fileName: string,
    buffer: Buffer
  ): Promise<string> {
    return uploadFileToLibrary({
      siteId,
      driveId,
      folderPath: `Prompts/${promptId}`,
      fileName,
      buffer,
    });
  }

  private async uploadPromptDataUrlAsFile(
    siteId: string,
    driveId: string,
    promptId: string,
    dataUrl: string,
    preferredName: string
  ): Promise<string | null> {
    const parsed = parseDataUrl(dataUrl);
    if (!parsed) return null;

    const safeName = sanitizeFileName(preferredName);
    const extension = path.extname(safeName).slice(1).toLowerCase() || parsed.extension;
    const stem = extension ? safeName.slice(0, -(extension.length + 1)) : safeName;
    const finalName = `${stem || "file"}.${extension || parsed.extension}`;

    return this.uploadPromptFile(siteId, driveId, promptId, finalName, parsed.buffer);
  }

  private async uploadPromptHeroDataUrlAsFile(
    siteId: string,
    driveId: string,
    promptId: string,
    dataUrl: string
  ): Promise<string> {
    const parsed = parseHeroDataUrl(dataUrl);
    const finalName = `hero-image.${parsed.extension}`;
    return this.uploadPromptFile(siteId, driveId, promptId, finalName, parsed.buffer);
  }

  async getPrompts(): Promise<Prompt[]> {
    const { siteId, listId } = await this.getGraphContext();
    try {
      const payload = (await graphFetch(
        `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=200`
      )) as { value?: SharePointItem[] } | null;
      const items = Array.isArray(payload?.value) ? payload.value : [];
      return items
        .map((item) => toPrompt(item))
        .filter((prompt) => {
          const valid = SHAREPOINT_ITEM_ID_PATTERN.test(toText(prompt.id));
          if (!valid) {
            console.warn("[sharepoint] skipping prompt with non-numeric list item id", {
              id: prompt.id,
              title: prompt.title,
              arcadeId: prompt.arcadeId,
            });
          }
          return valid;
        })
        .sort((a, b) => b.createdAt.localeCompare(a.createdAt) || b.updatedAt.localeCompare(a.updatedAt));
    } catch (error) {
      if (hasProviderCode(error)) throw error;
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async getPromptById(id: string): Promise<Prompt | null> {
    const item = await this.getItemByIdOrNull(id);
    return item ? toPrompt(item) : null;
  }

  async createPrompt(prompt: Prompt): Promise<Prompt> {
    const { siteId, listId } = await this.getGraphContext();
    const officialFieldInternalName = await this.resolveOfficialFieldInternalName();
    const now = new Date().toISOString();
    const explicitHeroFlag = (prompt as Prompt & { coverImageIncluded?: unknown }).coverImageIncluded;
    const coverImageIncluded =
      typeof explicitHeroFlag === "boolean"
        ? explicitHeroFlag
        : typeof prompt.coverImageSelected === "boolean"
          ? prompt.coverImageSelected
          : !!toText(prompt.coverImageUrl);
    const normalizedAttachments = Array.isArray(prompt.attachments) ? prompt.attachments : [];
    const normalized: Prompt = {
      ...prompt,
      createdAt: prompt.createdAt || now,
      updatedAt: prompt.updatedAt || prompt.createdAt || now,
      tags: Array.isArray(prompt.tags) ? prompt.tags : [],
      coverImageUrl: coverImageIncluded ? prompt.coverImageUrl : "",
      coverImageSelected: coverImageIncluded,
      attachments: normalizedAttachments,
    };

    if (
      coverImageIncluded
      && toText(normalized.coverImageUrl).toLowerCase().startsWith("data:image/")
    ) {
      parseHeroDataUrl(normalized.coverImageUrl || "");
    }

    try {
      const createFields = this.toCreateFields(normalized, officialFieldInternalName);
      await this.setOptionalPromptField(
        createFields,
        "AgentId",
        AGENT_ID_FIELD_ALIASES,
        sanitizeFieldValue(normalized.agentId || "")
      );
      await this.setOptionalPromptField(
        createFields,
        "AgentName",
        AGENT_NAME_FIELD_ALIASES,
        sanitizeFieldValue(normalized.agentName || "")
      );
      await this.setOptionalPromptField(
        createFields,
        "AgentUrl",
        AGENT_URL_FIELD_ALIASES,
        sanitizeFieldValue(normalized.agentUrl || "")
      );

      const payload = (await graphFetch(`/sites/${siteId}/lists/${listId}/items`, {
        method: "POST",
        body: JSON.stringify({ fields: createFields }),
      })) as SharePointItem | null;

      const createdId = payload ? itemIdValue(payload) : "";
      if (!createdId) {
        throw makeProviderError("SharePoint create response missing item id");
      }

      const driveId =
        toText(normalized.coverImageUrl).toLowerCase().startsWith("data:image/")
        || normalizedAttachments.length > 0
          ? await getDriveIdForLibrary(ATTACHMENTS_LIBRARY_NAME)
          : "";

      let nextHeroImageUrl = sanitizeFieldValue(normalized.coverImageUrl || "");
      if (coverImageIncluded && driveId && toText(normalized.coverImageUrl).toLowerCase().startsWith("data:image/")) {
        const uploadedHeroUrl = await this.uploadPromptHeroDataUrlAsFile(
          siteId,
          driveId,
          createdId,
          normalized.coverImageUrl || ""
        );
        nextHeroImageUrl = uploadedHeroUrl || "";
      }

      const attachmentUrls: string[] = [];
      for (const attachment of normalizedAttachments) {
        const inlineUrl = toText(attachment.url);
        if (!inlineUrl.toLowerCase().startsWith("data:")) continue;
        if (!driveId) continue;
        const uploadedUrl = await this.uploadPromptDataUrlAsFile(
          siteId,
          driveId,
          createdId,
          inlineUrl,
          attachment.fileName || "attachment"
        );
        if (uploadedUrl) {
          attachmentUrls.push(uploadedUrl);
        }
      }

      const patchFields: Record<string, unknown> = {
        UpdatedAt: new Date().toISOString(),
        HeroImageUrl: nextHeroImageUrl,
      };
      if (attachmentUrls.length > 0) {
        patchFields[ATTACHMENT_URLS_FIELD] = serializeAttachmentUrls(attachmentUrls);
      }

      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(createdId)}/fields`, {
        method: "PATCH",
        body: JSON.stringify(patchFields),
      });

      const reloaded = await this.getItemByIdOrNull(createdId);
      if (!reloaded) {
        throw makeProviderError("Created prompt could not be reloaded from SharePoint");
      }
      return toPrompt(reloaded);
    } catch (error) {
      if (isMissingIsOfficialFieldError(error)) {
        throw makeProviderError(OFFICIAL_FIELD_MISSING_MESSAGE, "MISSING_OFFICIAL_FIELD");
      }
      const unknownField = parseUnrecognizedFieldName(error);
      if (unknownField) {
        throw makeProviderError(
          `SharePoint schema mismatch: field ${unknownField} not found. Re-run provisioning or update schema mapping.`,
          "SCHEMA_MISMATCH"
        );
      }
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async updatePrompt(id: string, patch: Partial<Prompt>): Promise<void> {
    const itemId = ensureSharePointItemId(id, "updatePrompt");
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
      attachments: Array.isArray(current.attachments) ? current.attachments : [],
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
      if (typeof patch.agentId === "string") {
        await this.setOptionalPromptField(
          fieldsPatch,
          "AgentId",
          AGENT_ID_FIELD_ALIASES,
          sanitizeFieldValue(merged.agentId || "")
        );
      }
      if (typeof patch.agentName === "string") {
        await this.setOptionalPromptField(
          fieldsPatch,
          "AgentName",
          AGENT_NAME_FIELD_ALIASES,
          sanitizeFieldValue(merged.agentName || "")
        );
      }
      if (typeof patch.agentUrl === "string") {
        await this.setOptionalPromptField(
          fieldsPatch,
          "AgentUrl",
          AGENT_URL_FIELD_ALIASES,
          sanitizeFieldValue(merged.agentUrl || "")
        );
      }

      if (typeof patch.isOfficial === "boolean") {
        const officialFieldKey = await this.resolveOfficialFieldInternalName();
        if (!officialFieldKey) {
          throw makeProviderError(OFFICIAL_FIELD_MISSING_MESSAGE, "MISSING_OFFICIAL_FIELD");
        }
        fieldsPatch[officialFieldKey] = !!patch.isOfficial;
      }

      if (typeof patch.coverImageUrl === "string") {
        const coverImageUrl = toText(patch.coverImageUrl);
        if (coverImageUrl.toLowerCase().startsWith("data:image/")) {
          const driveId = await getDriveIdForLibrary(ATTACHMENTS_LIBRARY_NAME);
          const uploadedHeroUrl = await this.uploadPromptHeroDataUrlAsFile(
            siteId,
            driveId,
            itemId,
            coverImageUrl
          );
          fieldsPatch.HeroImageUrl = uploadedHeroUrl || "";
        } else {
          fieldsPatch.HeroImageUrl = sanitizeFieldValue(coverImageUrl);
        }
      } else if (patch.coverImageSelected === false) {
        fieldsPatch.HeroImageUrl = "";
      }

      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}/fields`, {
        method: "PATCH",
        body: JSON.stringify(fieldsPatch),
      });
    } catch (error) {
      if (isNotFoundGraphError(error)) throw makeNotFoundError();
      if (typeof patch.isOfficial === "boolean" && isMissingIsOfficialFieldError(error)) {
        throw makeProviderError(OFFICIAL_FIELD_MISSING_MESSAGE, "MISSING_OFFICIAL_FIELD");
      }
      const unknownField = parseUnrecognizedFieldName(error);
      if (unknownField) {
        throw makeProviderError(
          `SharePoint schema mismatch: field ${unknownField} not found. Re-run provisioning or update schema mapping.`,
          "SCHEMA_MISMATCH"
        );
      }
      if (hasProviderCode(error)) throw error;
      throw makeProviderError(asGraphMessage(error));
    }
  }

  async deletePrompt(id: string): Promise<void> {
    const itemId = ensureSharePointItemId(id, "deletePrompt");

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
    const itemId = ensureSharePointItemId(id, "upvotePrompt");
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
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}/fields`, {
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
    const itemId = ensureSharePointItemId(id, "incrementUsage");
    const prompt = await this.getPromptById(id);
    if (!prompt) throw makeNotFoundError();

    const nextUsage = Math.max(0, toInt(prompt.usage, 0) + 1);
    const { siteId, listId } = await this.getGraphContext();
    try {
      await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(itemId)}/fields`, {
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
