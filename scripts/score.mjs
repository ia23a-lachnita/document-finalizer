import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { extname, join, resolve } from "node:path";

const root = resolve(import.meta.dirname, "..");
const file = process.argv[2];

if (!file) {
  console.error("usage: node scripts/score.mjs <file>");
  process.exit(2);
}

const target = resolve(file);
if (!existsSync(target)) {
  console.error(`not found: ${target}`);
  process.exit(2);
}

const isWindows = process.platform === "win32";
const bin = (name) =>
  isWindows ? join(root, "node_modules", ".bin", `${name}.cmd`) : join(root, "node_modules", ".bin", name);

function run(cmd, args) {
  return execFileSync(cmd, args, {
    cwd: root,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "pipe"],
    timeout: 120000,
    shell: isWindows,
    maxBuffer: 20 * 1024 * 1024,
  });
}

function sloptrim() {
  try {
    const py = isWindows ? "python" : "python3";
    const out = run(py, [".opencode/skills/sloptrim/scripts/detect.py", target]);
    const data = JSON.parse(out);
    const m = data._metrics ?? {};
    return {
      score: m.ai_tell_score ?? null,
      band: m.ai_tell_band ?? null,
      patterns: m.patterns_flagged ?? null,
      invisibleChars: m.invisible_chars ?? null,
      nonstandardSpaces: m.nonstandard_spaces ?? null,
    };
  } catch (err) {
    return { error: String(err.message ?? err).slice(0, 300) };
  }
}

function avoidAiWriting() {
  const tempDir = mkdtempSync(join(tmpdir(), "df-score-"));
  const tempFile = join(tempDir, "text.md");
  try {
    const ext = extname(target).toLowerCase();
    if (ext === ".docx") {
      const md = run("docx", ["read", target]);
      writeFileSync(tempFile, md, "utf8");
    } else if ([".md", ".markdown", ".txt", ".rst", ".html"].includes(ext)) {
      writeFileSync(tempFile, readFileSync(target, "utf8"), "utf8");
    } else {
      return { skipped: `unsupported for text scoring: ${ext}` };
    }
    const out = run(bin("avoid-ai-writing"), [tempFile]);
    const data = JSON.parse(out);
    return {
      score: data.score ?? null,
      label: data.label ?? null,
      issues: Array.isArray(data.issues) ? data.issues.length : null,
    };
  } catch (err) {
    return { error: String(err.message ?? err).slice(0, 300) };
  } finally {
    rmSync(tempDir, { recursive: true, force: true });
  }
}

const result = {
  file: target,
  sloptrim: sloptrim(),
  avoidAiWriting: avoidAiWriting(),
};

console.log(JSON.stringify(result, null, 2));
