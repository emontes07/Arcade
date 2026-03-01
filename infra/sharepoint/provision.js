#!/usr/bin/env node

const fs = require("fs");
const path = require("path");
const readline = require("readline");
const { spawnSync } = require("child_process");

const ROOT_DIR = path.resolve(__dirname, "..", "..");
const SCHEMA_PATH = path.join(__dirname, "schema.json");
const OUTPUT_PATH = path.join(__dirname, "output.json");

function runM365(args, options = {}) {
  const result = spawnSync("m365", args, {
    cwd: ROOT_DIR,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "pipe"],
  });

  const stdout = (result.stdout || "").trim();
  const stderr = (result.stderr || "").trim();
  const ok = result.status === 0;

  if (!ok && !options.allowFailure) {
    const command = ["m365", ...args].join(" ");
    throw new Error(`Command failed (${result.status}): ${command}\n${stderr || stdout}`);
  }

  let json = null;
  if (stdout) {
    try {
      json = JSON.parse(stdout);
    } catch {
      json = null;
    }
  }

  return {
    ok,
    status: result.status,
    stdout,
    stderr,
    json,
  };
}

function parseSiteUrl(input) {
  const value = (input || "").trim();
  if (!value) return "";
  try {
    const url = new URL(value);
    if (!/^https?:$/i.test(url.protocol)) return "";
    return url.toString().replace(/\/$/, "");
  } catch {
    return "";
  }
}

function promptSiteUrl() {
  return new Promise((resolve) => {
    const rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout,
    });

    rl.question("Enter SITE_URL (e.g. https://contoso.sharepoint.com/sites/AdoptionArcade): ", (answer) => {
      rl.close();
      resolve(answer);
    });
  });
}

function readSchema() {
  if (!fs.existsSync(SCHEMA_PATH)) {
    throw new Error(`Schema not found: ${SCHEMA_PATH}`);
  }

  const raw = fs.readFileSync(SCHEMA_PATH, "utf8");
  const parsed = JSON.parse(raw);

  if (!Array.isArray(parsed.lists) || !Array.isArray(parsed.libraries)) {
    throw new Error("Invalid schema.json: expected lists[] and libraries[]");
  }

  return parsed;
}

function getListId(payload) {
  if (!payload || typeof payload !== "object") return "";
  if (typeof payload.Id === "string") return payload.Id;
  if (payload.Id && typeof payload.Id === "object" && typeof payload.Id.Guid === "string") return payload.Id.Guid;
  if (typeof payload.id === "string") return payload.id;
  return "";
}

function isAlreadyExistsError(text) {
  const value = (text || "").toLowerCase();
  return (
    value.includes("already exists") ||
    value.includes("duplicate") ||
    value.includes("a duplicate field name") ||
    value.includes("cannot complete this action")
  );
}

function getListByTitle(siteUrl, title) {
  const result = runM365([
    "spo",
    "list",
    "get",
    "--webUrl",
    siteUrl,
    "--title",
    title,
    "--output",
    "json",
  ], { allowFailure: true });

  if (!result.ok || !result.json) {
    return null;
  }

  return result.json;
}

function ensureList(siteUrl, listDef) {
  let list = getListByTitle(siteUrl, listDef.title);
  if (list) {
    return {
      title: listDef.title,
      id: getListId(list),
      kind: listDef.template,
      status: "exists",
    };
  }

  runM365([
    "spo",
    "list",
    "add",
    "--webUrl",
    siteUrl,
    "--title",
    listDef.title,
    "--baseTemplate",
    listDef.template,
    "--description",
    listDef.description || "",
    "--output",
    "json",
  ]);

  list = getListByTitle(siteUrl, listDef.title);
  return {
    title: listDef.title,
    id: getListId(list),
    kind: listDef.template,
    status: "created",
  };
}

function ensureField(siteUrl, listTitle, field) {
  const result = runM365([
    "spo",
    "field",
    "add",
    "--webUrl",
    siteUrl,
    "--listTitle",
    listTitle,
    "--xml",
    field.xml,
    "--output",
    "json",
  ], { allowFailure: true });

  if (result.ok) {
    return "created";
  }

  const combined = `${result.stderr}\n${result.stdout}`;
  if (isAlreadyExistsError(combined)) {
    return "exists";
  }

  throw new Error(`Failed to ensure field '${field.name}' in list '${listTitle}': ${combined}`);
}

function escapeODataValue(value) {
  return String(value || "").replace(/'/g, "''");
}

function adminSettingExists(siteUrl, key) {
  const filter = `Key eq '${escapeODataValue(key)}'`;
  const result = runM365([
    "spo",
    "listitem",
    "list",
    "--webUrl",
    siteUrl,
    "--listTitle",
    "AdminSettings",
    "--filter",
    filter,
    "--fields",
    "ID,Title,Key",
    "--output",
    "json",
  ], { allowFailure: true });

  if (!result.ok || !Array.isArray(result.json)) return false;
  return result.json.length > 0;
}

function ensureAdminSetting(siteUrl, item) {
  if (adminSettingExists(siteUrl, item.key)) {
    return "exists";
  }

  const addResult = runM365([
    "spo",
    "listitem",
    "add",
    "--webUrl",
    siteUrl,
    "--listTitle",
    "AdminSettings",
    "--Title",
    item.key,
    "--Key",
    item.key,
    "--Value",
    item.value,
    "--output",
    "json",
  ], { allowFailure: true });

  if (addResult.ok) {
    return "created";
  }

  const combined = `${addResult.stderr}\n${addResult.stdout}`;
  if (isAlreadyExistsError(combined)) {
    return "exists";
  }

  throw new Error(`Failed to seed AdminSettings key '${item.key}': ${combined}`);
}

async function resolveSiteUrl() {
  const fromEnv = parseSiteUrl(process.env.SITE_URL);
  if (fromEnv) return fromEnv;

  if (!process.stdin.isTTY) {
    throw new Error("SITE_URL is required. Set env var SITE_URL before running provision script.");
  }

  const answer = await promptSiteUrl();
  const parsed = parseSiteUrl(answer);
  if (!parsed) {
    throw new Error("Invalid SITE_URL.");
  }

  return parsed;
}

async function main() {
  const schema = readSchema();
  const siteUrl = await resolveSiteUrl();

  console.log(`[sharepoint] Site: ${siteUrl}`);
  runM365(["--version"]);

  const loginStatus = runM365(["status", "--output", "json"], { allowFailure: true });
  if (!loginStatus.ok || !loginStatus.json || !loginStatus.json.connectedAs) {
    throw new Error("Not logged in. Run 'm365 login' and retry.");
  }

  runM365(["spo", "web", "get", "--url", siteUrl, "--output", "json"]);

  const artifacts = [];

  for (const listDef of schema.lists) {
    const info = ensureList(siteUrl, listDef);
    artifacts.push(info);
    console.log(`[sharepoint] ${info.status.toUpperCase()} list: ${listDef.title}`);

    const fields = Array.isArray(listDef.fields) ? listDef.fields : [];
    for (const field of fields) {
      const status = ensureField(siteUrl, listDef.title, field);
      console.log(`  - ${status === "created" ? "created" : "exists"} field: ${field.name}`);
    }

    if (listDef.title === "AdminSettings" && Array.isArray(listDef.seed)) {
      for (const item of listDef.seed) {
        const status = ensureAdminSetting(siteUrl, item);
        console.log(`  - ${status === "created" ? "created" : "exists"} setting: ${item.key}`);
      }
    }
  }

  for (const libraryDef of schema.libraries) {
    const info = ensureList(siteUrl, libraryDef);
    artifacts.push(info);
    console.log(`[sharepoint] ${info.status.toUpperCase()} library: ${libraryDef.title}`);
  }

  const output = {
    siteUrl,
    timestamp: new Date().toISOString(),
    lists: artifacts.filter((item) => item.kind === "GenericList").map((item) => ({ name: item.title, id: item.id })),
    libraries: artifacts.filter((item) => item.kind === "DocumentLibrary").map((item) => ({ name: item.title, id: item.id })),
  };

  fs.writeFileSync(OUTPUT_PATH, `${JSON.stringify(output, null, 2)}\n`, "utf8");

  console.log("\n[sharepoint] Provisioning summary:");
  console.table(
    artifacts.map((item) => ({
      Name: item.title,
      Type: item.kind,
      Status: item.status,
      Id: item.id || "(pending)",
    }))
  );
  console.log(`[sharepoint] Wrote output: ${path.relative(ROOT_DIR, OUTPUT_PATH)}`);
}

main().catch((error) => {
  console.error("[sharepoint] Provisioning failed:");
  console.error(error instanceof Error ? error.message : error);
  process.exit(1);
});
