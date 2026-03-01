#!/usr/bin/env node

const fs = require("fs");
const path = require("path");

const ROOT = process.cwd();
const TAB_DIR = path.join(ROOT, "src", "Tab");

const HOOK_CALL_PATTERNS = [
  /\buseCurrentUser\s*\(/,
  /\buseState\s*\(/,
  /\buseEffect\s*\(/,
  /\buseMemo\s*\(/,
  /\buseCallback\s*\(/,
  /\buseReducer\s*\(/,
  /\buseRef\s*\(/,
  /\buseContext\s*\(/,
  /\bReact\.useState\s*\(/,
  /\bReact\.useEffect\s*\(/,
  /\bReact\.useMemo\s*\(/,
  /\bReact\.useCallback\s*\(/,
  /\bReact\.useReducer\s*\(/,
  /\bReact\.useRef\s*\(/,
  /\bReact\.useContext\s*\(/,
];

const COMPONENT_DECLARATION = /^\s*(export\s+default\s+)?function\s+[A-Z]\w*\s*\(|^\s*const\s+[A-Z]\w*\s*=\s*\(|^\s*const\s+[A-Z]\w*\s*=\s*\(/;

function listTsxFiles(dir) {
  const entries = fs.readdirSync(dir, { withFileTypes: true });
  const files = [];

  for (const entry of entries) {
    const absolute = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      files.push(...listTsxFiles(absolute));
      continue;
    }
    if (entry.isFile() && absolute.endsWith(".tsx")) {
      files.push(absolute);
    }
  }

  return files;
}

function stripCommentsAndStrings(source) {
  let result = "";
  let state = "code";
  let quote = "";
  let escaped = false;

  for (let i = 0; i < source.length; i += 1) {
    const ch = source[i];
    const next = source[i + 1];

    if (state === "lineComment") {
      if (ch === "\n") {
        state = "code";
        result += "\n";
      } else {
        result += " ";
      }
      continue;
    }

    if (state === "blockComment") {
      if (ch === "*" && next === "/") {
        state = "code";
        result += "  ";
        i += 1;
      } else {
        result += ch === "\n" ? "\n" : " ";
      }
      continue;
    }

    if (state === "string") {
      if (ch === "\n" && quote !== "`") {
        state = "code";
        escaped = false;
        result += "\n";
        continue;
      }

      if (!escaped && ch === "\\") {
        escaped = true;
        result += " ";
        continue;
      }

      if (!escaped && ch === quote) {
        state = "code";
        quote = "";
      }

      escaped = false;
      result += ch === "\n" ? "\n" : " ";
      continue;
    }

    if (ch === "/" && next === "/") {
      state = "lineComment";
      result += "  ";
      i += 1;
      continue;
    }

    if (ch === "/" && next === "*") {
      state = "blockComment";
      result += "  ";
      i += 1;
      continue;
    }

    if (ch === "'" || ch === "\"" || ch === "`") {
      state = "string";
      quote = ch;
      escaped = false;
      result += " ";
      continue;
    }

    result += ch;
  }

  return result;
}

function countChar(input, char) {
  let count = 0;
  for (let i = 0; i < input.length; i += 1) {
    if (input[i] === char) count += 1;
  }
  return count;
}

function firstHookMatch(line) {
  for (const pattern of HOOK_CALL_PATTERNS) {
    const match = line.match(pattern);
    if (match && typeof match.index === "number") {
      return { index: match.index, text: match[0] };
    }
  }
  return null;
}

function checkFile(filePath) {
  const original = fs.readFileSync(filePath, "utf8");
  const cleaned = stripCommentsAndStrings(original);
  const rawLines = original.split(/\r?\n/);
  const lines = cleaned.split(/\r?\n/);

  let braceDepth = 0;
  let hasSeenComponentDeclaration = false;
  const violations = [];

  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i];
    const rawLine = rawLines[i] || "";
    const trimmed = line.trim();

    if (!hasSeenComponentDeclaration && COMPONENT_DECLARATION.test(trimmed)) {
      hasSeenComponentDeclaration = true;
    }

    const hook = firstHookMatch(line);
    if (hook) {
      const beforeHook = line.slice(0, hook.index);
      const effectiveDepth =
        braceDepth + countChar(beforeHook, "{") - countChar(beforeHook, "}");

      const isTopLevel = effectiveDepth === 0;
      const beforeAnyComponent = !hasSeenComponentDeclaration && isTopLevel;

      if (isTopLevel || beforeAnyComponent) {
        violations.push({
          filePath,
          lineNumber: i + 1,
          snippet: rawLine.trim(),
          hook: hook.text,
        });
      }
    }

    braceDepth += countChar(line, "{");
    braceDepth -= countChar(line, "}");
  }

  return violations;
}

function main() {
  if (!fs.existsSync(TAB_DIR)) {
    console.log("[checkHooksUsage] No src/Tab directory found. Skipping.");
    process.exit(0);
  }

  const files = listTsxFiles(TAB_DIR);
  const violations = files.flatMap((filePath) => checkFile(filePath));

  if (violations.length === 0) {
    console.log("[checkHooksUsage] OK - no module-scope hook usage detected.");
    process.exit(0);
  }

  console.error("[checkHooksUsage] Hook usage violations detected:\n");
  for (const violation of violations) {
    const relative = path.relative(ROOT, violation.filePath);
    console.error(`- ${relative}:${violation.lineNumber}`);
    console.error(`  ${violation.snippet}`);
    console.error(`  Detected: ${violation.hook}`);
    console.error("  Guidance: Hooks must be called inside React components or custom hooks.\n");
  }

  process.exit(1);
}

main();
