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
  key?: unknown;
  value?: unknown;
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

export function registerAdminRoutes(ex: any, mode: ProviderMode) {
  const router = express.Router();
  const provider = getAdminSettingsProvider(mode);

  router.use(express.json({ limit: "1mb" }));

  router.get("/me", (req, res) => {
    const me = resolveRequestUser(req);
    return res.status(200).json(me);
  });

  router.get("/admin/settings", async (_req, res) => {
    try {
      const settings = await provider.getSettings();
      return res.status(200).json(settings);
    } catch (error) {
      const message = error instanceof Error ? error.message : "Failed to load admin settings";
      return res.status(500).json({ error: message });
    }
  });

  router.post("/admin/settings", async (req, res) => {
    const me = resolveRequestUser(req);
    if (!me.isAdmin) {
      return res.status(403).json({ error: "Access denied" });
    }

    const body = (req.body || {}) as UpdateSettingBody;
    const key = toText(body.key);
    if (!key || !isSupportedAdminSettingKey(key)) {
      return res.status(400).json({ error: "Invalid setting key" });
    }

    try {
      const updated = await provider.updateSetting(key, normalizeValueInput(body.value));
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
