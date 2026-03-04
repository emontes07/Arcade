import express from "express";
import fs from "fs";
import path from "path";

import { AGENT_CATALOG } from "../../Tab/data/appCatalog";
import { isAdminRequest } from "../auth/adminAccess";
import { getDataProviderMode } from "../data/providerFactory";
import { graphFetch } from "../sharepoint/graphClient";
import { getListId, getSiteId } from "../sharepoint/sharepointIds";

type SharePointAgentItem = {
  id?: unknown;
  fields?: Record<string, unknown> | null;
};

type AgentRecordResponse = {
  id: string;
  name: string;
  agentUrl: string;
  isOfficial: boolean;
  source: "official" | "community";
};

type ToggleOfficialBody = {
  isOfficial?: unknown;
};

const LOCAL_OVERRIDES_PATH = path.join(
  process.cwd(),
  "dist",
  "uploads",
  "agents-official-overrides.json"
);
const SHAREPOINT_ITEM_ID_PATTERN = /^\d+$/;
const DEFAULT_AGENTS_LIST = "Agents";
const AGENT_URL_FIELD_ALIASES = ["AgentUrl", "Agent_x0020_URL", "Agent_x0020_Url"] as const;
const OFFICIAL_FIELD_ALIASES = ["IsOfficial", "Is_x0020_Official"] as const;
const FIELD_LOOKUP_TTL_MS = 10 * 60 * 1000;
const OFFICIAL_FIELD_MISSING_MESSAGE =
  "Official field missing. Expected Is_x0020_Official or IsOfficial.";

let cachedOfficialField: { value: string | null; expiresAt: number } | null = null;

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function toBoolean(value: unknown, fallback = false): boolean {
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  const text = toText(value).toLowerCase();
  if (!text) return fallback;
  if (text === "true" || text === "1" || text === "yes") return true;
  if (text === "false" || text === "0" || text === "no") return false;
  return fallback;
}

function ensureLocalOverridesDir(): void {
  fs.mkdirSync(path.dirname(LOCAL_OVERRIDES_PATH), { recursive: true });
}

function readLocalOfficialOverrides(): Record<string, boolean> {
  ensureLocalOverridesDir();
  try {
    if (!fs.existsSync(LOCAL_OVERRIDES_PATH)) return {};
    const raw = fs.readFileSync(LOCAL_OVERRIDES_PATH, "utf-8");
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};
    return Object.fromEntries(
      Object.entries(parsed as Record<string, unknown>)
        .map(([id, value]) => [toText(id), toBoolean(value)])
        .filter(([id]) => !!id)
    );
  } catch {
    return {};
  }
}

function writeLocalOfficialOverrides(next: Record<string, boolean>): void {
  ensureLocalOverridesDir();
  fs.writeFileSync(LOCAL_OVERRIDES_PATH, JSON.stringify(next, null, 2));
}

function getLocalAgents(): AgentRecordResponse[] {
  const overrides = readLocalOfficialOverrides();
  return AGENT_CATALOG.map((agent) => {
    const id = toText(agent.id);
    const name = toText(agent.name);
    const agentUrl = toText(agent.agentUrl);
    const isOfficial =
      Object.prototype.hasOwnProperty.call(overrides, id)
        ? toBoolean(overrides[id])
        : agent.source === "official";
    const source: AgentRecordResponse["source"] = isOfficial ? "official" : "community";
    return {
      id,
      name,
      agentUrl,
      isOfficial,
      source,
    };
  }).filter((agent) => !!agent.id && !!agent.name);
}

function getFieldValueByAliases(fields: Record<string, unknown>, aliases: readonly string[]): unknown {
  for (const alias of aliases) {
    if (Object.prototype.hasOwnProperty.call(fields, alias)) {
      return fields[alias];
    }
  }
  const lowered = new Map<string, unknown>();
  for (const [key, value] of Object.entries(fields)) {
    lowered.set(key.trim().toLowerCase(), value);
  }
  for (const alias of aliases) {
    const value = lowered.get(alias.trim().toLowerCase());
    if (typeof value !== "undefined") return value;
  }
  return undefined;
}

function resolveOfficialValue(fields: Record<string, unknown>): boolean {
  const direct = fields.Is_x0020_Official ?? fields.IsOfficial;
  if (typeof direct !== "undefined" && direct !== null) {
    return toBoolean(direct, false);
  }
  const fallbackKey = Object.keys(fields).find((key) => /^is(_x0020_)?official\d*$/i.test(key));
  if (fallbackKey) return toBoolean(fields[fallbackKey], false);
  return false;
}

function toAgentResponse(item: SharePointAgentItem): AgentRecordResponse | null {
  const id = toText(item.id);
  const fields = (item.fields || {}) as Record<string, unknown>;
  const name = toText(fields.Name) || toText(fields.Title) || (id ? `Agent ${id}` : "");
  if (!id || !name) return null;
  const agentUrl = toText(getFieldValueByAliases(fields, AGENT_URL_FIELD_ALIASES));
  const isOfficial = resolveOfficialValue(fields);
  return {
    id,
    name,
    agentUrl,
    isOfficial,
    source: isOfficial ? "official" : "community",
  };
}

async function getSharePointContext(): Promise<{ siteId: string; listId: string }> {
  const siteId = await getSiteId();
  const listName = toText(process.env.SHAREPOINT_AGENTS_LIST) || DEFAULT_AGENTS_LIST;
  const listId = await getListId(listName);
  return { siteId, listId };
}

async function resolveAgentsOfficialFieldInternalName(
  siteId: string,
  listId: string
): Promise<string | null> {
  const now = Date.now();
  if (cachedOfficialField && cachedOfficialField.expiresAt > now) {
    return cachedOfficialField.value;
  }

  const payload = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/columns?$select=name,displayName,internalName,staticName&$top=500`
  )) as { value?: Record<string, unknown>[] } | null;
  const columns = Array.isArray(payload?.value) ? payload.value : [];

  const allNames: string[] = [];
  for (const column of columns) {
    const candidates = [
      toText(column.name),
      toText(column.internalName),
      toText(column.staticName),
      toText(column.displayName),
    ].filter(Boolean);
    allNames.push(...candidates);
  }

  let resolved: string | null = null;
  const lowered = new Map<string, string>();
  for (const name of allNames) {
    const key = name.toLowerCase();
    if (!lowered.has(key)) lowered.set(key, name);
  }

  for (const alias of OFFICIAL_FIELD_ALIASES) {
    const match = lowered.get(alias.toLowerCase());
    if (match) {
      resolved = match;
      break;
    }
  }

  if (!resolved) {
    const fallback = allNames.find((name) => /^is(_x0020_)?official\d*$/i.test(name));
    if (fallback) resolved = fallback;
  }

  cachedOfficialField = {
    value: resolved,
    expiresAt: now + FIELD_LOOKUP_TTL_MS,
  };
  return resolved;
}

async function getSharePointAgents(): Promise<AgentRecordResponse[]> {
  const { siteId, listId } = await getSharePointContext();
  const payload = (await graphFetch(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=500`
  )) as { value?: SharePointAgentItem[] } | null;
  const items = Array.isArray(payload?.value) ? payload.value : [];
  return items
    .map((item) => toAgentResponse(item))
    .filter((agent): agent is AgentRecordResponse => !!agent)
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
}

export function registerAgentsRoutes(ex: any) {
  const router = express.Router();
  router.use(express.json({ limit: "1mb" }));

  router.get("/", async (_req, res) => {
    try {
      const mode = getDataProviderMode();
      const agents = mode === "sharepoint" ? await getSharePointAgents() : getLocalAgents();
      return res.status(200).json(agents);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to list agents";
      return res.status(500).json({ error: message });
    }
  });

  router.patch("/:id/official", async (req, res) => {
    if (!isAdminRequest(req)) {
      return res.status(403).json({ error: "Access denied" });
    }

    const agentId = toText(req.params.id);
    if (!agentId) {
      return res.status(400).json({ error: "Missing agent id" });
    }

    const body = (req.body || {}) as ToggleOfficialBody;
    if (typeof body.isOfficial !== "boolean") {
      return res.status(400).json({ error: "Validation failed", required: ["isOfficial"] });
    }

    const mode = getDataProviderMode();

    if (mode === "sharepoint") {
      if (!SHAREPOINT_ITEM_ID_PATTERN.test(agentId)) {
        return res
          .status(400)
          .json({ error: "Invalid SharePoint item id. This agent is not backed by SharePoint." });
      }

      try {
        const { siteId, listId } = await getSharePointContext();
        const officialField = await resolveAgentsOfficialFieldInternalName(siteId, listId);
        if (!officialField) {
          return res.status(500).json({ error: OFFICIAL_FIELD_MISSING_MESSAGE });
        }

        await graphFetch(`/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(agentId)}/fields`, {
          method: "PATCH",
          body: JSON.stringify({ [officialField]: body.isOfficial }),
        });

        const payload = (await graphFetch(
          `/sites/${siteId}/lists/${listId}/items/${encodeURIComponent(agentId)}?$expand=fields`
        )) as SharePointAgentItem | null;
        const mapped = payload ? toAgentResponse(payload) : null;
        if (!mapped) {
          return res.status(404).json({ error: "Agent not found" });
        }
        return res.status(200).json(mapped);
      } catch (error) {
        const message = error instanceof Error ? error.message : "Failed to update official status";
        if (/not found/i.test(message)) {
          return res.status(404).json({ error: "Agent not found" });
        }
        return res.status(500).json({ error: message });
      }
    }

    const localAgents = getLocalAgents();
    const current = localAgents.find((agent) => agent.id === agentId);
    if (!current) {
      return res.status(404).json({ error: "Agent not found" });
    }

    const overrides = readLocalOfficialOverrides();
    overrides[agentId] = body.isOfficial;
    writeLocalOfficialOverrides(overrides);

    const updated = getLocalAgents().find((agent) => agent.id === agentId) || {
      ...current,
      isOfficial: body.isOfficial,
      source: body.isOfficial ? "official" as const : "community" as const,
    };

    return res.status(200).json(updated);
  });

  ex.use("/api/agents", router);
  return router;
}
