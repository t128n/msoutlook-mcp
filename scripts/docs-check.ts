#!/usr/bin/env tsx
/**
 * Automated documentation checks for Perfect Docs:
 *   1. examples    - TypeScript blocks compile with tsc, JSON blocks parse cleanly.
 *   2. coverage    - Bidirectional check between source public surface and Reference entries.
 *   3. cross-links - Every export mention in Learn/Guides/Quick Starts links to Reference;
 *                    every Reference entry links to Learn.
 *   4. links       - All internal markdown links and #anchors resolve.
 *   5. redirects   - Committed docs/urls.json matches current URLs, and removed URLs have
 *                    valid targets in docs/redirects.json.
 */

import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import { DEFAULT_CONFIG } from "../src/config/config.js";
import { DIAGNOSTIC_CODES } from "../src/diagnostics/catalog.js";
import { Guardrails } from "../src/config/guardrails.js";
import { appPaths } from "../src/config/paths.js";
import { EVENT_TYPES } from "../src/events/event-types.js";
import { createTools } from "../src/tools/index.js";

const ROOT = process.cwd();
const DOCS_DIR = path.join(ROOT, "docs");
const URLS_FILE = path.join(DOCS_DIR, "urls.json");
const REDIRECTS_FILE = path.join(DOCS_DIR, "redirects.json");

const NON_CODE_LANGS = new Set(["bash", "sh", "shell", "text", "output", "console", "pseudocode", "mermaid"]);

const ENV_VARS = [
  "OUTLOOK_EVENTS",
  "OUTLOOK_EVENTS_INTERVAL_MS",
  "OUTLOOK_BROWSER",
  "MSOUTLOOK_MCP_HOME",
  "LOG_LEVEL",
];

const MCP_RESOURCES = ["outlook://status"];

interface Finding {
  check: string;
  file: string;
  message: string;
}

function walkDocs(dir: string): string[] {
  const out: string[] = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name === "release-notes" || (dir === DOCS_DIR && entry.name === "agents")) continue;
      out.push(...walkDocs(full));
    } else if (entry.isFile() && entry.name.endsWith(".md") && entry.name !== "release.md") {
      out.push(full);
    }
  }
  return out.sort();
}

function rel(filePath: string): string {
  return path.relative(ROOT, filePath).split(path.sep).join("/");
}

function stripFrontmatter(markdown: string): string {
  return markdown.replace(/^---\r?\n[\s\S]*?\r?\n---(?:\r?\n|$)/, (match) =>
    match.replace(/[^\r\n]/g, "")
  );
}

/** GitHub-compatible heading slug. */
function slugify(heading: string): string {
  return heading
    .trim()
    .toLowerCase()
    .replace(/`([^`]+)`/g, "$1")
    .replace(/\[([^\]]+)\]\([^)]+\)/g, "$1")
    .replace(/[^\w\s-]/g, "")
    .replace(/\s+/g, "-");
}

function extractAnchors(markdown: string): Set<string> {
  const anchors = new Set<string>();
  const lines = stripFrontmatter(markdown).split(/\r?\n/);
  let inFence = false;
  for (const line of lines) {
    if (/^```/.test(line.trim())) {
      inFence = !inFence;
      continue;
    }
    if (inFence) continue;
    const headingMatch = line.match(/^#{1,6}\s+(.+)$/);
    if (headingMatch) {
      anchors.add(slugify(headingMatch[1]));
    }
    for (const idMatch of line.matchAll(/<a\s+id=["']([^"']+)["']\s*>/g)) {
      anchors.add(idMatch[1]);
    }
  }
  return anchors;
}

function getPublicSurface(): {
  tools: Set<string>;
  configKeys: Set<string>;
  envVars: Set<string>;
  resources: Set<string>;
  events: Set<string>;
  errorCodes: Set<string>;
  all: Set<string>;
} {
  const registry = createTools({
    guardrails: new Guardrails(DEFAULT_CONFIG),
    paths: appPaths(),
    version: "0.3.1",
    now: () => new Date(),
  });
  const tools = new Set(registry.list().map((t) => t.name));
  const configKeys = new Set(Object.keys(DEFAULT_CONFIG));
  const envVars = new Set(ENV_VARS);
  const resources = new Set(MCP_RESOURCES);
  const events = new Set(EVENT_TYPES.map((e) => e.name));
  const errorCodes = new Set(DIAGNOSTIC_CODES.map((c) => String(c)));
  const all = new Set([...tools, ...configKeys, ...envVars, ...resources, ...events, ...errorCodes]);
  return { tools, configKeys, envVars, resources, events, errorCodes, all };
}

function extractFencedBlocks(markdown: string): { lang: string; code: string; line: number }[] {
  const blocks: { lang: string; code: string; line: number }[] = [];
  const lines = stripFrontmatter(markdown).split(/\r?\n/);
  let inFence = false;
  let lang = "";
  let startLine = 0;
  let buf: string[] = [];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!inFence) {
      const open = line.match(/^```(\S*)\s*$/);
      if (open) {
        inFence = true;
        lang = open[1];
        startLine = i + 1;
        buf = [];
      }
    } else if (/^```\s*$/.test(line)) {
      blocks.push({ lang, code: buf.join("\n"), line: startLine });
      inFence = false;
    } else {
      buf.push(line);
    }
  }
  return blocks;
}

function checkExamples(files: string[]): Finding[] {
  const findings: Finding[] = [];
  const tmpRoot = path.join(ROOT, ".docs-check-tmp");
  const tsFiles: string[] = [];

  try {
    fs.rmSync(tmpRoot, { recursive: true, force: true });

    for (const file of files) {
      const content = fs.readFileSync(file, "utf8");
      const blocks = extractFencedBlocks(content);
      blocks.forEach((block, idx) => {
        const lang = block.lang.toLowerCase();
        if (!lang) {
          findings.push({
            check: "examples",
            file: rel(file),
            message: `Line ${block.line}: code block is missing a language tag`,
          });
          return;
        }
        if (NON_CODE_LANGS.has(lang)) return;

        if (lang === "json") {
          try {
            JSON.parse(block.code);
          } catch (err) {
            findings.push({
              check: "examples",
              file: rel(file),
              message: `Line ${block.line}: invalid JSON (${err instanceof Error ? err.message : String(err)})`,
            });
          }
          return;
        }

        if (lang === "ts" || lang === "typescript") {
          const relFile = path.relative(ROOT, file);
          const outFile = path.join(tmpRoot, relFile.replace(/\.md$/, `-${idx}.ts`));
          fs.mkdirSync(path.dirname(outFile), { recursive: true });
          // Rewrite relative imports so ../../src/... from tmpRoot/docs/x/y.ts resolves to ROOT/src/...
          const rewritten = block.code.replace(
            /from\s+(['"])(\.\.?\/[^'"]+)\1/g,
            (_m, q, spec) => {
              const resolved = path.resolve(path.dirname(file), spec);
              let relToTmp = path.relative(path.dirname(outFile), resolved).split(path.sep).join("/");
              if (!relToTmp.startsWith(".")) relToTmp = "./" + relToTmp;
              return `from ${q}${relToTmp}${q}`;
            },
          );
          fs.writeFileSync(outFile, rewritten, "utf8");
          tsFiles.push(outFile);
          return;
        }

        findings.push({
          check: "examples",
          file: rel(file),
          message: `Line ${block.line}: unsupported code block language "${block.lang}"`,
        });
      });
    }

    if (tsFiles.length > 0) {
      const tsconfigPath = path.join(tmpRoot, "tsconfig.json");
      fs.writeFileSync(
        tsconfigPath,
        JSON.stringify(
          {
            compilerOptions: {
              target: "ES2022",
              module: "NodeNext",
              moduleResolution: "NodeNext",
              esModuleInterop: true,
              strict: true,
              skipLibCheck: true,
              noEmit: true,
              resolveJsonModule: true,
            },
            include: tsFiles.map((f) => path.relative(tmpRoot, f).split(path.sep).join("/")),
          },
          null,
          2,
        ),
        "utf8",
      );

      try {
        execFileSync(path.join(ROOT, "node_modules", ".bin", "tsc"), ["-p", tsconfigPath], {
          cwd: ROOT,
          stdio: "pipe",
        });
      } catch (err) {
        const output =
          err && typeof err === "object" && "stdout" in err
            ? String((err as { stdout: Buffer }).stdout)
            : String(err);
        findings.push({
          check: "examples",
          file: "docs/",
          message: `TypeScript check failed:\n${output.trim()}`,
        });
      }
    }
  } finally {
    fs.rmSync(tmpRoot, { recursive: true, force: true });
  }

  return findings;
}

function extractH3Entries(markdown: string): { name: string; body: string }[] {
  const entries: { name: string; body: string }[] = [];
  const lines = stripFrontmatter(markdown).split(/\r?\n/);
  let current: { name: string; lines: string[] } | null = null;
  let inFence = false;

  for (const line of lines) {
    if (/^```/.test(line.trim())) {
      inFence = !inFence;
    }
    if (!inFence) {
      const h2 = line.match(/^##\s+/);
      const h3 = line.match(/^###\s+(.+)$/);
      if (h2) {
        if (current) {
          entries.push({ name: current.name, body: current.lines.join("\n") });
          current = null;
        }
        continue;
      }
      if (h3) {
        if (current) {
          entries.push({ name: current.name, body: current.lines.join("\n") });
        }
        current = { name: h3[1].trim(), lines: [] };
        continue;
      }
    }
    if (current) {
      current.lines.push(line);
    }
  }
  if (current) {
    entries.push({ name: current.name, body: current.lines.join("\n") });
  }
  return entries;
}

function checkCoverage(surface: ReturnType<typeof getPublicSurface>): Finding[] {
  const findings: Finding[] = [];
  const toolsMd = path.join(DOCS_DIR, "reference", "tools.md");
  const configMd = path.join(DOCS_DIR, "reference", "configuration.md");

  const toolEntries = extractH3Entries(fs.readFileSync(toolsMd, "utf8")).map((e) => e.name);
  const configEntries = extractH3Entries(fs.readFileSync(configMd, "utf8")).map((e) => e.name);

  const documentedTools = new Set(toolEntries);
  for (const t of surface.tools) {
    if (!documentedTools.has(t)) {
      findings.push({ check: "coverage", file: rel(toolsMd), message: `Missing tool entry: ${t}` });
    }
  }
  for (const t of toolEntries) {
    if (!surface.tools.has(t)) {
      findings.push({ check: "coverage", file: rel(toolsMd), message: `Stale tool entry (not in source): ${t}` });
    }
  }

  const expectedConfig = new Set([
    ...surface.configKeys,
    ...surface.envVars,
    ...surface.resources,
    ...surface.events,
  ]);
  const documentedConfig = new Set(configEntries);
  for (const item of expectedConfig) {
    if (!documentedConfig.has(item)) {
      findings.push({ check: "coverage", file: rel(configMd), message: `Missing configuration/env/event entry: ${item}` });
    }
  }
  for (const item of configEntries) {
    if (!expectedConfig.has(item)) {
      findings.push({ check: "coverage", file: rel(configMd), message: `Stale configuration entry (not in source): ${item}` });
    }
  }

  const errorsMd = path.join(DOCS_DIR, "reference", "errors.md");
  if (!fs.existsSync(errorsMd)) {
    findings.push({ check: "coverage", file: rel(errorsMd), message: "Missing docs/reference/errors.md" });
  } else {
    const errorEntries = extractH3Entries(fs.readFileSync(errorsMd, "utf8")).map((e) => e.name);
    const documentedErrors = new Set(errorEntries);
    for (const code of surface.errorCodes) {
      if (!documentedErrors.has(code)) {
        findings.push({ check: "coverage", file: rel(errorsMd), message: `Missing error code entry: ${code}` });
      }
    }
    for (const code of errorEntries) {
      if (!surface.errorCodes.has(code)) {
        findings.push({ check: "coverage", file: rel(errorsMd), message: `Stale error code entry (not in catalog): ${code}` });
      }
    }
  }

  return findings;
}

function checkCrossLinks(files: string[], surface: ReturnType<typeof getPublicSurface>): Finding[] {
  const findings: Finding[] = [];

  for (const file of files) {
    const r = rel(file);
    const content = stripFrontmatter(fs.readFileSync(file, "utf8"));

    if (r === "docs/learn.md" || r.startsWith("docs/quick-start-") || r.startsWith("docs/guides/")) {
      const lines = content.split(/\r?\n/);
      let inFence = false;
      for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        if (/^```/.test(line.trim())) {
          inFence = !inFence;
          continue;
        }
        if (inFence) continue;

        // Find every inline-code span `name` and check whether it is inside `[`name`](...)`.
        const re = /`([^`]+)`/g;
        let match: RegExpExecArray | null;
        while ((match = re.exec(line)) !== null) {
          const token = match[1];
          if (!surface.all.has(token)) continue;
          const before = line.slice(0, match.index);
          const after = line.slice(match.index + match[0].length);
          const isLinked = before.endsWith("[") && /^\]\([^)]*reference\/(tools|configuration|errors)\.md#[^)]+\)/.test(after);
          if (!isLinked) {
            findings.push({
              check: "cross-links",
              file: r,
              message: `Line ${i + 1}: unlinked export mention \`${token}\` (must link to Reference)`,
            });
          }
        }
      }

      if (r.startsWith("docs/guides/") && !/\]\(\.\.\/learn\.md#[^)]+\)/.test(content)) {
        findings.push({
          check: "cross-links",
          file: r,
          message: `Guide does not link to any Learn section`,
        });
      }
    }

    if (r.startsWith("docs/reference/")) {
      const entries = extractH3Entries(content);
      for (const entry of entries) {
        if (!/\]\(\.\.\/learn\.md#[^)]+\)/.test(entry.body)) {
          findings.push({
            check: "cross-links",
            file: r,
            message: `Reference entry "${entry.name}" has no link to Learn`,
          });
        }
      }
    }
  }

  return findings;
}

function checkLinks(files: string[]): Finding[] {
  const findings: Finding[] = [];
  const anchorCache = new Map<string, Set<string>>();

  const getAnchors = (filePath: string): Set<string> => {
    const cached = anchorCache.get(filePath);
    if (cached) return cached;
    const anchors = extractAnchors(fs.readFileSync(filePath, "utf8"));
    anchorCache.set(filePath, anchors);
    return anchors;
  };

  for (const file of files) {
    const content = stripFrontmatter(fs.readFileSync(file, "utf8"));
    const lines = content.split(/\r?\n/);
    let inFence = false;
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (/^```/.test(line.trim())) {
        inFence = !inFence;
        continue;
      }
      if (inFence) continue;

      for (const match of line.matchAll(/\[[^\]]+\]\(([^)\s]+)\)/g)) {
        const href = match[1];
        if (/^(https?:|mailto:)/.test(href)) continue;
        const [targetPart, anchorPart] = href.split("#");
        const targetFile = targetPart ? path.resolve(path.dirname(file), targetPart) : file;
        if (!fs.existsSync(targetFile)) {
          findings.push({
            check: "links",
            file: rel(file),
            message: `Line ${i + 1}: broken link target "${href}"`,
          });
          continue;
        }
        if (anchorPart) {
          const anchors = getAnchors(targetFile);
          if (!anchors.has(anchorPart)) {
            findings.push({
              check: "links",
              file: rel(file),
              message: `Line ${i + 1}: broken anchor "#${anchorPart}" in ${rel(targetFile)}`,
            });
          }
        }
      }
    }
  }

  return findings;
}

function buildUrlList(files: string[]): string[] {
  const urls: string[] = [];
  for (const file of files) {
    const page = rel(file);
    urls.push(page);
    const anchors = extractAnchors(fs.readFileSync(file, "utf8"));
    for (const anchor of [...anchors].sort()) {
      urls.push(`${page}#${anchor}`);
    }
  }
  return urls.sort();
}

function checkRedirects(files: string[], updateUrls: boolean): Finding[] {
  const findings: Finding[] = [];
  const currentUrls = buildUrlList(files);
  const currentSet = new Set(currentUrls);

  if (updateUrls) {
    fs.writeFileSync(URLS_FILE, JSON.stringify(currentUrls, null, 2) + "\n", "utf8");
    return findings;
  }

  if (!fs.existsSync(URLS_FILE)) {
    findings.push({
      check: "redirects",
      file: rel(URLS_FILE),
      message: `Missing committed URL list (run with --update-urls to generate)`,
    });
    return findings;
  }

  const committedUrls = JSON.parse(fs.readFileSync(URLS_FILE, "utf8")) as string[];
  const redirects: Record<string, string> = fs.existsSync(REDIRECTS_FILE)
    ? (JSON.parse(fs.readFileSync(REDIRECTS_FILE, "utf8")) as Record<string, string>)
    : {};

  for (const oldUrl of committedUrls) {
    if (!currentSet.has(oldUrl)) {
      const target = redirects[oldUrl];
      if (!target) {
        findings.push({
          check: "redirects",
          file: rel(REDIRECTS_FILE),
          message: `Removed URL "${oldUrl}" has no redirect or alias in docs/redirects.json`,
        });
      } else if (!currentSet.has(target)) {
        findings.push({
          check: "redirects",
          file: rel(REDIRECTS_FILE),
          message: `Redirect target "${target}" for "${oldUrl}" does not exist`,
        });
      }
    }
  }

  for (const [from, to] of Object.entries(redirects)) {
    if (!currentSet.has(to)) {
      findings.push({
        check: "redirects",
        file: rel(REDIRECTS_FILE),
        message: `Redirect "${from}" -> "${to}" points to a missing URL`,
      });
    }
  }

  const committedSet = new Set(committedUrls);
  for (const url of currentUrls) {
    if (!committedSet.has(url)) {
      findings.push({
        check: "redirects",
        file: rel(URLS_FILE),
        message: `New URL "${url}" is not in docs/urls.json (run npm run docs:urls)`,
      });
    }
  }

  return findings;
}

function main() {
  const updateUrls = process.argv.includes("--update-urls");
  const files = walkDocs(DOCS_DIR);
  const surface = getPublicSurface();

  const findings: Finding[] = [
    ...checkExamples(files),
    ...checkCoverage(surface),
    ...checkCrossLinks(files, surface),
    ...checkLinks(files),
    ...checkRedirects(files, updateUrls),
  ];

  if (findings.length > 0) {
    for (const f of findings) {
      console.error(`[${f.check}] ${f.file}: ${f.message}`);
    }
    console.error(`\nDocs check failed with ${findings.length} finding(s).`);
    process.exit(1);
  }

  console.log(`Docs check passed (${files.length} pages, ${surface.all.size} public items).`);
}

main();
