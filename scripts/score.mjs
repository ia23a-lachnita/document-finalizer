import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { extname, join, resolve } from "node:path";

const root = resolve(import.meta.dirname, "..");
const argv = process.argv.slice(2);
const flags = new Set(argv.filter((a) => a.startsWith("--")));
const positional = argv.filter((a) => !a.startsWith("--"));
const file = positional[0];

if (!file) {
  console.error("usage: node scripts/score.mjs <file> [--no-neural] [--external]");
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
const venvPython = isWindows
  ? join(root, ".venv", "Scripts", "python.exe")
  : join(root, ".venv", "bin", "python");

function run(cmd, args, timeout = 120000) {
  return execFileSync(cmd, args, {
    cwd: root,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "pipe"],
    timeout,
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

function neuralDetector() {
  if (flags.has("--no-neural") || flags.has("--fast")) {
    return { skipped: "disabled via flag" };
  }
  if (!existsSync(venvPython)) {
    return { skipped: "local neural .venv not installed" };
  }
  try {
    const out = run(venvPython, ["scripts/detect_neural.py", target, "--json"], 300000);
    const data = JSON.parse(out);
    if (data.error) return { error: data.error };
    const zs = data.signals?.zeroshot ?? {};
    return {
      aiProbability: data.aiProbability ?? null,
      band: data.band ?? null,
      language: data.language ?? null,
      words: data.words ?? null,
      device: data.device ?? null,
      tokensEvaluated: zs.tokensEvaluated ?? null,
      totalTokens: zs.totalTokens ?? null,
      maxTokens: zs.maxTokens ?? null,
      truncated: zs.truncated ?? null,
      coveragePct: zs.coveragePct ?? null,
      votes: data.votes ?? null,
      flaggedSentenceCount: data.flaggedSentenceCount ?? null,
      totalSentenceCount: data.totalSentenceCount ?? null,
      topFlaggedSentences: (data.topFlaggedSentences ?? []).slice(0, 5),
    };
  } catch (err) {
    return { error: String(err.message ?? err).slice(0, 300) };
  }
}

function externalApi() {
  // Require explicit --external opt-in so routine local scoring never uploads
  // document text or consumes API credits merely because an env key exists.
  if (!flags.has("--external")) {
    return undefined;
  }
  try {
    const py = isWindows ? "python" : "python3";
    const out = run(py, ["scripts/detect_external.py", target, "--json"], 90000);
    return JSON.parse(out);
  } catch (err) {
    return { error: String(err.message ?? err).slice(0, 300) };
  }
}

const result = {
  file: target,
  sloptrim: sloptrim(),
  avoidAiWriting: avoidAiWriting(),
  neural: neuralDetector(),
};

const extRes = externalApi();
if (extRes !== undefined) {
  result.external = extRes;
}

console.log(JSON.stringify(result, null, 2));
