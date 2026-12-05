import { execFileSync, spawnSync } from "node:child_process";
import { appendFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const sizeScript = join(root, "scripts/size.mjs");

const run = (command, args, cwd) => {
  const result = spawnSync(command, args, {
    cwd,
    encoding: "utf8",
  });
  if (result.error) throw result.error;
  if (result.status !== 0) {
    process.stdout.write(result.stdout ?? "");
    process.stderr.write(result.stderr ?? "");
    throw new Error(`${command} ${args.join(" ")} failed in ${cwd}`);
  }
};

const measure = (sourceRoot, outputPath) => {
  run(process.execPath, [sizeScript, "--root", sourceRoot, "--json", outputPath], root);
  return JSON.parse(readFileSync(outputPath, "utf8"));
};

const formatBytes = (bytes) => (bytes < 1024 ? `${bytes} B` : `${(bytes / 1024).toFixed(2)} KiB`);

const formatDelta = (base, current) => {
  const delta = current - base;
  if (delta === 0) return "0 B (0.0%)";
  const sign = delta > 0 ? "+" : "-";
  const percent = (Math.abs(delta) / base) * 100;
  return `${sign}${formatBytes(Math.abs(delta))} (${sign}${percent.toFixed(1)}%)`;
};

const baseBranch = process.env.GITHUB_BASE_REF;
if (!process.argv[2] && baseBranch)
  run(
    "git",
    ["fetch", "--no-tags", "origin", `+${baseBranch}:refs/remotes/origin/${baseBranch}`],
    root,
  );
const baseRef = process.argv[2] ?? (baseBranch ? `origin/${baseBranch}` : "HEAD^");
const revision = execFileSync("git", ["rev-parse", "--verify", `${baseRef}^{commit}`], {
  cwd: root,
  encoding: "utf8",
}).trim();

const workspace = mkdtempSync(join(root, ".size-diff-"));
try {
  const current = measure(root, join(workspace, "current.json"));
  const baselineRoot = join(workspace, "baseline");
  mkdirSync(baselineRoot);

  const archive = execFileSync("git", ["archive", revision], {
    cwd: root,
    maxBuffer: 64 * 1024 * 1024,
  });
  execFileSync("tar", ["-x", "-C", baselineRoot], { input: archive });

  run("pnpm", ["install", "--frozen-lockfile"], baselineRoot);
  run("pnpm", ["--filter", "@orim/core", "build"], baselineRoot);
  run("pnpm", ["--filter", "@orim/react", "build"], baselineRoot);

  const baseline = measure(baselineRoot, join(workspace, "baseline.json"));
  const currentSizes = new Map(current.map(({ name, bytes }) => [name, bytes]));
  const baselineSizes = new Map(baseline.map(({ name, bytes }) => [name, bytes]));
  const names = [...new Set([...baselineSizes.keys(), ...currentSizes.keys()])];
  const rows = names.map((name) => {
    const base = baselineSizes.get(name);
    const size = currentSizes.get(name);
    if (base === undefined) return `| ${name} | — | ${formatBytes(size)} | new |`;
    if (size === undefined) return `| ${name} | ${formatBytes(base)} | — | removed |`;
    return `| ${name} | ${formatBytes(base)} | ${formatBytes(size)} | ${formatDelta(base, size)} |`;
  });
  const report = [
    "## Bundle size report",
    "",
    `Base: \`${revision.slice(0, 7)}\` (${baseRef})`,
    "",
    "| Measurement | Base | Current | Change |",
    "| --- | ---: | ---: | ---: |",
    ...rows,
    "",
  ].join("\n");
  process.stdout.write(report);
  if (process.env.GITHUB_STEP_SUMMARY)
    appendFileSync(process.env.GITHUB_STEP_SUMMARY, `${report}\n`);
} finally {
  rmSync(workspace, { recursive: true, force: true });
}
