#!/usr/bin/env node

const fs = require("fs");
const path = require("path");
const readline = require("readline");
const { spawnSync } = require("child_process");

const ROOT_DIR = path.resolve(__dirname, "..", "..");
const SCHEMA_PATH = path.join(__dirname, "schema.json");
const OUTPUT_PATH = path.join(__dirname, "output.json");

const REQUIRED_PROMPTS_FIELDS = [
  "PromptText",
  "App",
  "Department",
  "Tags",
  "CreatedByUpn",
  "CreatedByName",
  "CreatedAt",
  "UpdatedAt",
  "UpvoteCount",
  "IsOfficial",
  "UsageCount",
  "VotersUpn",
  "ArcadeId",
  "HeroImageUrl",
  "AttachmentUrls",
];

function parseJson(text) {
  if (!text) return null;
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}

function run(args) {
  const result = spawnSync("m365", args, {
    cwd: ROOT_DIR,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "pipe"],
  });

  const stdout = (result.stdout || "").trim();
  const stderr = (result.stderr || "").trim();
  const status = typeof result.status === "number" ? result.status : 1;

  if (status !== 0) {
    const command = ["m365", ...args].join(" ");
    throw new Error(
      `[sharepoint] Command failed (${status})\n` +
      `Command: ${command}\n` +
      `stdout:\n${stdout || "(empty)"}\n` +
      `stderr:\n${stderr || "(empty)"}`
    );
  }

  return {
    status,
    stdout,
    stderr,
    json: parseJson(stdout),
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

function normalizeName(value) {
  return String(value || "").trim().toLowerCase();
}

function getFieldInternalName(field) {
  if (!field || typeof field !== "object") return "";
  return (
    String(field.InternalName || "").trim() ||
    String(field.Name || "").trim() ||
    String(field.StaticName || "").trim() ||
    String(field.EntityPropertyName || "").trim() ||
    ""
  );
}

function getFieldMetaFromXml(xml, fallbackName) {
  const source = String(xml || "");
  const nameMatch = source.match(/\bName="([^"]+)"/i);
  const displayNameMatch = source.match(/\bDisplayName="([^"]+)"/i);
  const typeMatch = source.match(/\bType="([^"]+)"/i);

  const internalName = (fallbackName || (nameMatch ? nameMatch[1] : "") || "").trim();
  if (!internalName) {
    throw new Error(`Field definition is missing Name/internal name. XML: ${source}`);
  }

  return {
    internalName,
    displayName: (displayNameMatch ? displayNameMatch[1] : internalName).trim(),
    type: (typeMatch ? typeMatch[1] : "Unknown").trim(),
  };
}

function listAllLists(siteUrl) {
  const result = run(["spo", "list", "list", "--webUrl", siteUrl, "--output", "json"]);
  return Array.isArray(result.json) ? result.json : [];
}

function getListByTitle(siteUrl, title) {
  const lists = listAllLists(siteUrl);
  const key = normalizeName(title);
  return lists.find((item) => normalizeName(item.Title || item.title) === key) || null;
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

  run([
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
  if (!list) {
    throw new Error(`List '${listDef.title}' creation could not be verified.`);
  }

  return {
    title: listDef.title,
    id: getListId(list),
    kind: listDef.template,
    status: "created",
  };
}

function listFields(siteUrl, listTitle) {
  const result = run([
    "spo",
    "field",
    "list",
    "--webUrl",
    siteUrl,
    "--listTitle",
    listTitle,
    "--output",
    "json",
  ]);

  return Array.isArray(result.json) ? result.json : [];
}

function fieldExists(fields, internalName) {
  const key = normalizeName(internalName);
  return fields.some((field) => normalizeName(getFieldInternalName(field)) === key);
}

function ensureListField({ siteUrl, listTitle, internalName, displayName, type, xml }) {
  const fieldsBefore = listFields(siteUrl, listTitle);
  if (fieldExists(fieldsBefore, internalName)) {
    return "exists";
  }

  run([
    "spo",
    "field",
    "add",
    "--webUrl",
    siteUrl,
    "--listTitle",
    listTitle,
    "--xml",
    xml,
    "--output",
    "json",
  ]);

  const fieldsAfter = listFields(siteUrl, listTitle);
  if (!fieldExists(fieldsAfter, internalName)) {
    throw new Error(
      `Field '${internalName}' (${displayName}, ${type}) was reported as added but was not found on list '${listTitle}'.`
    );
  }

  return "created";
}

function ensurePromptsSchemaCoverage(listDef) {
  if (listDef.title !== "Prompts") return;

  const fieldNames = new Set(
    (Array.isArray(listDef.fields) ? listDef.fields : [])
      .map((field) => String(field && field.name ? field.name : "").trim())
      .filter(Boolean)
  );

  const missing = REQUIRED_PROMPTS_FIELDS.filter((name) => !fieldNames.has(name));
  if (missing.length > 0) {
    throw new Error(
      `schema.json Prompts list is missing required fields: ${missing.join(", ")}`
    );
  }
}

function escapeODataValue(value) {
  return String(value || "").replace(/'/g, "''");
}

function adminSettingExists(siteUrl, key) {
  const filter = `Key eq '${escapeODataValue(key)}'`;
  const result = run([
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
  ]);

  return Array.isArray(result.json) && result.json.length > 0;
}

function ensureAdminSetting(siteUrl, item) {
  if (adminSettingExists(siteUrl, item.key)) {
    return "exists";
  }

  run([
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
  ]);

  if (!adminSettingExists(siteUrl, item.key)) {
    throw new Error(`AdminSettings key '${item.key}' was not found after creation.`);
  }

  return "created";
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

function validateM365Login() {
  run(["--version"]);
  const statusResult = run(["status", "--output", "json"]);
  if (!statusResult.json || typeof statusResult.json !== "object" || !statusResult.json.connectedAs) {
    throw new Error("Not logged in. Run 'm365 login' and retry.");
  }
}

async function main() {
  const schema = readSchema();
  const siteUrl = await resolveSiteUrl();

  console.log(`[sharepoint] Site: ${siteUrl}`);
  validateM365Login();
  run(["spo", "web", "get", "--url", siteUrl, "--output", "json"]);

  const artifacts = [];

  for (const listDef of schema.lists) {
    ensurePromptsSchemaCoverage(listDef);
    const info = ensureList(siteUrl, listDef);
    artifacts.push(info);
    console.log(`[sharepoint] ${info.status.toUpperCase()} list: ${listDef.title}`);

    const fields = Array.isArray(listDef.fields) ? listDef.fields : [];
    for (const fieldDef of fields) {
      const meta = getFieldMetaFromXml(fieldDef.xml, fieldDef.name);
      const status = ensureListField({
        siteUrl,
        listTitle: listDef.title,
        internalName: meta.internalName,
        displayName: meta.displayName,
        type: meta.type,
        xml: fieldDef.xml,
      });
      console.log(`  - ${status} field: ${meta.internalName}`);
    }

    if (listDef.title === "AdminSettings" && Array.isArray(listDef.seed)) {
      for (const item of listDef.seed) {
        const status = ensureAdminSetting(siteUrl, item);
        console.log(`  - ${status} setting: ${item.key}`);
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
    lists: artifacts
      .filter((item) => item.kind === "GenericList")
      .map((item) => ({ name: item.title, id: item.id })),
    libraries: artifacts
      .filter((item) => item.kind === "DocumentLibrary")
      .map((item) => ({ name: item.title, id: item.id })),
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

  console.log("\n[sharepoint] Validation commands:");
  console.log(`m365 spo field list --webUrl "${siteUrl}" --listTitle "Prompts" --output json`);
}

main().catch((error) => {
  console.error("[sharepoint] Provisioning failed:");
  console.error(error instanceof Error ? error.message : error);
  process.exit(1);
});
