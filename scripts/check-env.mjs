import { execFileSync } from "node:child_process";
import { existsSync, readdirSync } from "node:fs";
import { join, resolve } from "node:path";

const root = resolve(import.meta.dirname, "..");
const checks = [];

function run(cmd, args = []) {
  try {
    return execFileSync(cmd, args, {
      cwd: root,
      encoding: "utf8",
      stdio: ["ignore", "pipe", "pipe"],
      timeout: 15000,
      shell: process.platform === "win32",
    }).trim();
  } catch {
    return null;
  }
}

function add(name, ok, detail) {
  checks.push({ name, ok, detail });
}

const node = process.versions.node;
add("Node.js >= 18", Number(node.split(".")[0]) >= 18, `v${node}`);

const python = run("python", ["--version"]);
add("Python >= 3.10", Boolean(python), python ?? "not found");

const bun = run("bun", ["--version"]);
add("Bun >= 1.3", Boolean(bun), bun ?? "run: https://bun.sh/install");

const docx = run("docx", ["--version"]);
add("docx CLI", Boolean(docx), docx ?? "run: npm i -g bun-docx (needs Bun)");

const detector = process.platform === "win32"
  ? join(root, "node_modules", ".bin", "avoid-ai-writing.cmd")
  : join(root, "node_modules", ".bin", "avoid-ai-writing");
add("avoid-ai-writing detector", existsSync(detector), existsSync(detector) ? "installed" : "run: npm install");

const slop = join(root, ".opencode", "skills", "sloptrim", "scripts", "detect.py");
add("sloptrim detector", existsSync(slop), existsSync(slop) ? "installed" : "missing");

const wm = join(root, "vendor", "watermarks-remover", "service", "scripts", "inspect_file.py");
add("watermarks service scripts", existsSync(wm), existsSync(wm) ? "installed" : "missing");

const venvPy = process.platform === "win32"
  ? join(root, ".venv", "Scripts", "python.exe")
  : join(root, ".venv", "bin", "python");
const neuralScript = join(root, "scripts", "detect_neural.py");
const hasNeuralVenv = existsSync(venvPy) && existsSync(neuralScript);
add(
  "Neural multilingual detector (optional GPU)",
  hasNeuralVenv,
  hasNeuralVenv ? "installed in .venv (Qwen2.5 + DeBERTa/XLM-R)" : "not installed - optional local GPU detector",
);

const skillsDir = join(root, ".opencode", "skills");
const skills = existsSync(skillsDir)
  ? readdirSync(skillsDir).filter((name) => existsSync(join(skillsDir, name, "SKILL.md")))
  : [];
add("Skills loaded", skills.length >= 6, `${skills.length} found: ${skills.join(", ")}`);

let serviceUp = false;
try {
  const res = await fetch("http://127.0.0.1:8765/health", { signal: AbortSignal.timeout(2000) });
  serviceUp = res.ok;
} catch {
  serviceUp = false;
}
add(
  "Watermarks service (optional)",
  serviceUp,
  serviceUp ? "running on 127.0.0.1:8765" : "not running - start with: npm run watermarks:serve",
);

let failed = 0;
for (const c of checks) {
  const tag = c.ok ? "OK  " : c.name.includes("optional") ? "WARN" : "FAIL";
  if (!c.ok && tag === "FAIL") failed += 1;
  console.log(`[${tag}] ${c.name}: ${c.detail}`);
}

console.log(failed === 0 ? "\nEnvironment ready." : `\n${failed} required check(s) failed.`);
process.exit(failed === 0 ? 0 : 1);
