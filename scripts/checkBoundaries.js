#!/usr/bin/env node

const fs = require("fs");
const path = require("path");

const ROOT = process.cwd();
const SRC_DIR = path.join(ROOT, "src");
const TAB_DIR = path.join(SRC_DIR, "Tab");

const SOURCE_EXTENSIONS = new Set([
  ".ts",
  ".tsx",
  ".js",
  ".jsx",
  ".mjs",
  ".cjs",
  ".mts",
  ".cts",
]);

const IMPORT_FROM_TAB_RE = /\bfrom\s+["'][^"']*\/Tab\/[^"']*["']/;
const REQUIRE_TAB_RE = /\brequire\(\s*["'][^"']*\/Tab\/[^"']*["']\s*\)/;
const DIST_TAB_RE = /dist\/Tab\//;

function listSourceFiles(dir) {
  const entries = fs.readdirSync(dir, { withFileTypes: true });
  const files = [];

  for (const entry of entries) {
    const absolute = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      if (absolute === TAB_DIR) continue;
      files.push(...listSourceFiles(absolute));
      continue;
    }

    if (entry.isFile() && SOURCE_EXTENSIONS.has(path.extname(entry.name))) {
      files.push(absolute);
    }
  }

  return files;
}

function main() {
  if (!fs.existsSync(SRC_DIR)) {
    console.log("[check:boundaries] src directory not found. Skipping.");
    process.exit(0);
  }

  const files = listSourceFiles(SRC_DIR);
  const warnings = [];

  for (const filePath of files) {
    const content = fs.readFileSync(filePath, "utf8");
    const lines = content.split(/\r?\n/);

    lines.forEach((line, index) => {
      if (IMPORT_FROM_TAB_RE.test(line) || REQUIRE_TAB_RE.test(line) || DIST_TAB_RE.test(line)) {
        warnings.push({
          filePath,
          lineNumber: index + 1,
          snippet: line.trim(),
        });
      }
    });
  }

  if (warnings.length === 0) {
    console.log("[check:boundaries] OK - no boundary warnings found.");
    process.exit(0);
  }

  console.warn("[check:boundaries] WARNING - potential boundary crossings detected:\n");
  warnings.forEach((warning) => {
    const relative = path.relative(ROOT, warning.filePath);
    console.warn(`- ${relative}:${warning.lineNumber}`);
    console.warn(`  ${warning.snippet}`);
  });
  console.warn("\n[check:boundaries] Non-blocking warning only (exit 0).");
  process.exit(0);
}

main();
