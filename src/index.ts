import fs from "fs";
import https from "https";
import path from "path";

import { App, HttpPlugin, IPlugin } from "@microsoft/teams.apps";
import { ConsoleLogger } from "@microsoft/teams.common/logging";
import { DevtoolsPlugin } from "@microsoft/teams.dev";
import { registerPromptsRoutes } from "./server/routes/prompts";
import { getDataProviderMode } from "./server/data/providerFactory";
import { registerAdminRoutes } from "./server/routes/admin";
import { AGENT_CATALOG } from "./Tab/data/appCatalog";

// Use require to avoid needing @types/express for d.ts builds
const express: any = require("express");

function fileExists(p?: string) {
  return !!p && fs.existsSync(p);
}

const plugins: IPlugin[] = [new DevtoolsPlugin()];

// Try HTTPS if certs are present, otherwise fall back to default server
const keyPath = process.env.SSL_KEY_FILE;
const crtPath = process.env.SSL_CRT_FILE;

if (fileExists(keyPath) && fileExists(crtPath)) {
  const sslOptions = {
    key: fs.readFileSync(keyPath!),
    cert: fs.readFileSync(crtPath!),
  };
  plugins.push(new HttpPlugin(https.createServer(sslOptions)));
} else {
  // Don't crash; just log. F5/Teams will likely need HTTPS, but this prevents "nothing listening".
  // If F5 needs HTTPS, ensure SSL_* env vars are actually present in the process env.
  // eslint-disable-next-line no-console
  console.warn(
    "[WARN] SSL_KEY_FILE / SSL_CRT_FILE not found in env or files missing. Starting without explicit HTTPS server."
  );
}

const app = new App({
  logger: new ConsoleLogger("tab", { level: "debug" }),
  plugins,
});

// ---------- TAB STATIC HOSTING (serves dist/client) ----------
const clientDir = path.join(process.cwd(), "dist", "client");
const indexHtml = path.join(clientDir, "index.html");
const uploadsDir = path.join(process.cwd(), "dist", "uploads");
fs.mkdirSync(uploadsDir, { recursive: true });

const ex = (app.http as any).express;
registerPromptsRoutes(ex);
registerAdminRoutes(ex, getDataProviderMode());

// Health check
ex.get("/health", (_req: any, res: any) => {
  res.json({
    ok: true,
    https: !!(fileExists(keyPath) && fileExists(crtPath)),
    time: new Date().toISOString(),
  });
});

ex.get("/api/config", (_req: any, res: any) => {
  const mode = getDataProviderMode();
  res.json({
    providerMode: mode,
    dataProvider: mode,
  });
});

ex.get("/api/agents", (_req: any, res: any) => {
  const seen = new Set<string>();
  const agents = AGENT_CATALOG
    .map((agent) => ({
      id: String(agent.id || "").trim(),
      name: String(agent.name || "").trim(),
      agentUrl: String(agent.agentUrl || "").trim(),
    }))
    .filter((agent) => {
      if (!agent.id || !agent.name) return false;
      const key = agent.id.toLowerCase();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });

  res.json(agents);
});

// Serve built assets (Vite build outputs dist/client/assets/* when base="/")
ex.use("/assets", express.static(path.join(clientDir, "assets")));
ex.use("/uploads", express.static(uploadsDir));
// Serve Vite public assets copied to dist/client (e.g. /prompt-default.png)
ex.use(express.static(clientDir, { index: false }));

// Redirect root to tab home
ex.get("/", (_req: any, res: any) => res.redirect(302, "/tabs/home/"));

// Redirect /tabs/home -> /tabs/home/
ex.get(/^\/tabs\/home$/, (_req: any, res: any) => res.redirect(301, "/tabs/home/"));

// SPA fallback for any /tabs/*
ex.get("/tabs/*", (_req: any, res: any) => {
  if (fs.existsSync(indexHtml)) return res.sendFile(indexHtml);
  return res.status(500).send("Tab UI not built. Run `npm run build:frontend`.");
});

// Keep Teams tab registration
app.tab("home", path.join(__dirname, "./client"));

(async () => {
  await app.start(Number(process.env.PORT || 3978));
})();
