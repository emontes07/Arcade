import express from "express";

export type ResolvedUser = {
  upn: string;
  displayName: string;
  isAdmin: boolean;
};

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

export function parseAdminUpnAllowlist(): string[] {
  return (process.env.ADMIN_UPNS || "")
    .split(",")
    .map((value) => value.trim().toLowerCase())
    .filter(Boolean);
}

export function resolveRequestUser(req: express.Request): ResolvedUser {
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

export function isAdminRequest(req: express.Request): boolean {
  return resolveRequestUser(req).isAdmin;
}

export function requireAdmin(req: express.Request, res: express.Response, next: express.NextFunction) {
  if (!isAdminRequest(req)) {
    return res.status(403).json({ error: "Access denied" });
  }
  return next();
}
