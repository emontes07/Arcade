import { graphFetch } from "./graphClient";

let cachedSiteId: string | null = null;
const listIdCache = new Map<string, string>();

function requiredSiteUrl(): URL {
  const value = (process.env.SITE_URL || "").trim();
  if (!value) {
    throw new Error("SITE_URL is required when DATA_PROVIDER=sharepoint");
  }

  try {
    return new URL(value);
  } catch {
    throw new Error(`Invalid SITE_URL: ${value}`);
  }
}

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

export async function getSiteId(): Promise<string> {
  if (cachedSiteId) return cachedSiteId;

  const siteUrl = requiredSiteUrl();
  const hostname = siteUrl.hostname;
  const sitePath = siteUrl.pathname.replace(/\/+$/, "");

  if (!hostname || !sitePath || sitePath === "/") {
    throw new Error(`SITE_URL must include a site path, got: ${siteUrl.toString()}`);
  }

  const payload = (await graphFetch(
    `/sites/${hostname}:${encodeURI(sitePath)}?$select=id`
  )) as { id?: unknown } | null;
  const id = toText(payload?.id);
  if (!id) {
    throw new Error(`Could not resolve site id for SITE_URL=${siteUrl.toString()}`);
  }

  cachedSiteId = id;
  return id;
}

export async function getListId(listName: string): Promise<string> {
  const key = listName.trim().toLowerCase();
  if (!key) throw new Error("List name is required");
  if (listIdCache.has(key)) return listIdCache.get(key)!;

  const siteId = await getSiteId();
  const escapedName = listName.replace(/'/g, "''");
  const filter = encodeURIComponent(`displayName eq '${escapedName}'`);
  const payload = (await graphFetch(
    `/sites/${siteId}/lists?$select=id,displayName&$filter=${filter}`
  )) as { value?: Array<{ id?: unknown; displayName?: unknown }> } | null;

  const match = Array.isArray(payload?.value) ? payload!.value[0] : null;
  const id = toText(match?.id);
  if (!id) {
    throw new Error(`Could not find SharePoint list "${listName}" in site ${siteId}`);
  }

  listIdCache.set(key, id);
  return id;
}

