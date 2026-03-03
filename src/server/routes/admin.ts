import express from "express";

import {
  AdminSettingsRecord,
  getAdminSettingsProvider,
  isSupportedAdminSettingKey,
} from "../data/AdminSettingsProvider";

type ProviderMode = "local" | "sharepoint";

type ResolvedUser = {
  upn: string;
  displayName: string;
  isAdmin: boolean;
};

type UpdateSettingBody = {
  key?: unknown; // Backward-compatible payload support.
  value?: unknown; // Backward-compatible payload support.
  departments?: unknown;
  apps?: unknown;
  defaultPromptImageUrl?: unknown;
  defaultAgentImageUrl?: unknown;
  appIcons?: unknown;
};

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function parseAdminUpnAllowlist(): string[] {
  return (process.env.ADMIN_UPNS || "")
    .split(",")
    .map((value) => value.trim().toLowerCase())
    .filter(Boolean);
}

function resolveRequestUser(req: express.Request): ResolvedUser {
  const upn = toText(
    req.header("x-user-upn")
    || req.header("x-ms-upn")
    || req.header("x-upn")
    || req.header("x-user-principal-name")
  ) || "unknown@unknown";

  const displayName = toText(
    req.header("x-user-name")
    || req.header("x-ms-user-name")
    || req.header("x-display-name")
  ) || "Unknown";

  const upnKey = upn.toLowerCase();
  const isAdmin = !!upnKey && parseAdminUpnAllowlist().includes(upnKey);
  return { upn, displayName, isAdmin };
}

function normalizeValueInput(value: unknown): string | string[] {
  if (Array.isArray(value)) {
    return value.map((item) => String(item ?? "").trim()).filter(Boolean);
  }
  if (typeof value === "string") {
    return value;
  }
  return "";
}

function normalizeStringList(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value.map((item) => String(item ?? "").trim()).filter(Boolean);
  }

  if (typeof value === "string") {
    return value
      .split(/\r?\n|,/)
      .map((item) => item.trim())
      .filter(Boolean);
  }

  return [];
}

function normalizeIconMapInput(value: unknown): Record<string, string> {
  if (value && typeof value === "object" && !Array.isArray(value)) {
    return Object.fromEntries(
      Object.entries(value as Record<string, unknown>)
        .map(([key, icon]) => [key.trim(), toText(icon)] as const)
        .filter(([key, icon]) => !!key && !!icon)
    );
  }

  if (typeof value === "string") {
    const text = value.trim();
    if (!text) return {};
    try {
      const parsed = JSON.parse(text) as unknown;
      return normalizeIconMapInput(parsed);
    } catch {
      return {};
    }
  }

  return {};
}

function normalizeSettingsUpdate(body: UpdateSettingBody): Partial<AdminSettingsRecord> {
  if (body.key && isSupportedAdminSettingKey(toText(body.key))) {
    const key = toText(body.key);
    const value =
      key === "appIcons"
        ? normalizeIconMapInput(body.value)
        : normalizeValueInput(body.value);
    return { [key]: value } as Partial<AdminSettingsRecord>;
  }

  const patch: Partial<AdminSettingsRecord> = {};

  if (typeof body.defaultPromptImageUrl !== "undefined") {
    patch.defaultPromptImageUrl = toText(body.defaultPromptImageUrl);
  }
  if (typeof body.defaultAgentImageUrl !== "undefined") {
    patch.defaultAgentImageUrl = toText(body.defaultAgentImageUrl);
  }
  if (typeof body.apps !== "undefined") {
    patch.apps = normalizeStringList(body.apps);
  }
  if (typeof body.departments !== "undefined") {
    patch.departments = normalizeStringList(body.departments);
  }
  if (typeof body.appIcons !== "undefined") {
    patch.appIcons = normalizeIconMapInput(body.appIcons);
  }

  return patch;
}

function requireAdmin(req: express.Request, res: express.Response, next: express.NextFunction) {
  const me = resolveRequestUser(req);
  if (!me.isAdmin) {
    return res.status(403).json({ error: "Access denied" });
  }
  res.locals.me = me;
  return next();
}

export function registerAdminRoutes(ex: any, mode: ProviderMode) {
  const router = express.Router();
  const provider = getAdminSettingsProvider(mode);

  router.use(express.json({ limit: "1mb" }));

  router.get("/me", (req, res) => {
    const me = resolveRequestUser(req);
    return res.status(200).json(me);
  });

  router.get("/settings", async (_req, res) => {
    try {
      const settings = await provider.getSettings();
      return res.status(200).json(settings);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to load admin settings";
      return res.status(500).json({ error: message });
    }
  });

  router.get("/admin/settings", requireAdmin, async (_req, res) => {
    try {
      const settings = await provider.getSettings();
      return res.status(200).json(settings);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to load admin settings";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/admin/settings", requireAdmin, async (req, res) => {
    const body = (req.body || {}) as UpdateSettingBody;
    const patch = normalizeSettingsUpdate(body);
    if (Object.keys(patch).length === 0) {
      return res.status(400).json({ error: "No valid settings provided" });
    }

    try {
      const updated = await provider.updateSettings(patch);
      return res.status(200).json(updated);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to update admin setting";
      return res.status(500).json({ error: message });
    }
  });

  router.put("/admin/settings", requireAdmin, async (req, res) => {
    const body = (req.body || {}) as UpdateSettingBody;
    const patch = normalizeSettingsUpdate(body);
    if (Object.keys(patch).length === 0) {
      return res.status(400).json({ error: "No valid settings provided" });
    }

    try {
      const updated = await provider.updateSettings(patch);
      return res.status(200).json(updated);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to update admin setting";
      return res.status(500).json({ error: message });
    }
  });

  ex.use("/api", router);
  return router;
}

export type { AdminSettingsRecord };
