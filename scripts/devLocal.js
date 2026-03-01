#!/usr/bin/env node

const fs = require("fs");
const path = require("path");
const { spawn } = require("child_process");

const rootDir = process.cwd();
const keyFile = process.env.SSL_KEY_FILE;
const crtFile = process.env.SSL_CRT_FILE;

function exists(filePath) {
  if (!filePath) return false;
  try {
    return fs.existsSync(path.resolve(filePath));
  } catch {
    return false;
  }
}

if (!keyFile || !crtFile) {
  console.error("[dev:local] Missing SSL env vars.");
  console.error("[dev:local] Expected SSL_KEY_FILE and SSL_CRT_FILE from .localConfigs.");
  console.error("[dev:local] Run: npm run dev:local");
  process.exit(1);
}

if (!exists(keyFile) || !exists(crtFile)) {
  console.error("[dev:local] SSL certificate files were not found.");
  console.error(`- SSL_KEY_FILE: ${keyFile}`);
  console.error(`- SSL_CRT_FILE: ${crtFile}`);
  console.error("[dev:local] Ensure .localConfigs points to valid local cert files.");
  process.exit(1);
}

console.log("[dev:local] Starting local dev server with .localConfigs env...");

const npmCmd = process.platform === "win32" ? "npm.cmd" : "npm";
const child = spawn(npmCmd, ["run", "dev"], {
  cwd: rootDir,
  env: process.env,
  stdio: "inherit",
});

child.on("exit", (code, signal) => {
  if (signal) {
    process.kill(process.pid, signal);
    return;
  }
  process.exit(code || 0);
});

