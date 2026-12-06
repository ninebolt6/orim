import { execFileSync, spawnSync } from "node:child_process";
import {
  appendFileSync,
  copyFileSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";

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

const measure = (sourceRoot, outputPath, allowMissing = false) => {
  const script = join(sourceRoot, "scripts/size.mjs");
  const args = [script, "--json", outputPath];
  if (allowMissing) args.push("--allow-missing");
  run(process.execPath, args, sourceRoot);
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

const { values, positionals } = parseArgs({
  options: {
    report: { type: "string" },
  },
  allowPositionals: true,
});

const baseRef = positionals[0];
if (!baseRef)
  throw new Error(
    "Pass the base ref to compare against, for example: pnpm run size:diff origin/main",
  );
const revision = execFileSync("git", ["rev-parse", "--verify", `${baseRef}^{commit}`], {
  cwd: root,
  encoding: "utf8",
}).trim();
const baseSuffix = /^[0-9a-f]{7,40}$/i.test(baseRef) ? "" : ` (${baseRef})`;
const headRevision =
  process.env.ORIM_HEAD_SHA ||
  execFileSync("git", ["rev-parse", "HEAD"], { cwd: root, encoding: "utf8" }).trim();
const actionsRunUrl = process.env.ORIM_ACTIONS_RUN_URL;

const workspace = mkdtempSync(join(root, ".size-diff-"));
try {
  const current = measure(root, join(workspace, "current.json"), true);
  if (current.length === 0)
    throw new Error("No current bundle measurements; run pnpm run build first.");
  const baselineRoot = join(workspace, "baseline");
  mkdirSync(baselineRoot);

  const archive = execFileSync("git", ["archive", revision], {
    cwd: root,
    maxBuffer: 64 * 1024 * 1024,
  });
  execFileSync("tar", ["-x", "-C", baselineRoot], { input: archive });
  copyFileSync(sizeScript, join(baselineRoot, "scripts/size.mjs"));

  run("pnpm", ["install", "--frozen-lockfile"], baselineRoot);
  run("pnpm", ["--filter", "@orim/core", "build"], baselineRoot);
  run("pnpm", ["--filter", "@orim/react", "build"], baselineRoot);

  const baseline = measure(baselineRoot, join(workspace, "baseline.json"), true);
  const baselineSizes = new Map(baseline.map(({ name, bytes }) => [name, bytes]));
  const currentSizes = new Map(current.map(({ name, bytes }) => [name, bytes]));
  const rows = current.map(({ name, bytes: size }) => {
    const base = baselineSizes.get(name);
    if (base === undefined) return `| ${name} | — | ${formatBytes(size)} | new |`;
    return `| ${name} | ${formatBytes(base)} | ${formatBytes(size)} | ${formatDelta(base, size)} |`;
  });
  for (const { name, bytes: base } of baseline)
    if (!currentSizes.has(name)) rows.push(`| ${name} | ${formatBytes(base)} | — | removed |`);
  const report = [
    "## Bundle size report",
    "",
    `Base: \`${revision.slice(0, 7)}\`${baseSuffix}`,
    `Head: \`${headRevision.slice(0, 7)}\`${actionsRunUrl ? ` · [CI run](${actionsRunUrl})` : ""}`,
    "",
    "| Measurement | Base | Current | Change |",
    "| --- | ---: | ---: | ---: |",
    ...rows,
    "",
  ].join("\n");
  process.stdout.write(report);
  if (values.report) writeFileSync(values.report, report);
  if (process.env.GITHUB_STEP_SUMMARY)
    appendFileSync(process.env.GITHUB_STEP_SUMMARY, `${report}\n`);
} finally {
  rmSync(workspace, { recursive: true, force: true });
}
