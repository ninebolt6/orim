import { spawn } from "node:child_process";
import { performance } from "node:perf_hooks";
import { createInterface } from "node:readline";

const [baseRef] = process.argv.slice(2).filter((argument) => argument !== "--");
if (!baseRef) {
  throw new Error("Pass the base ref for the bundle size comparison.");
}

const seconds = (started) => `${((performance.now() - started) / 1000).toFixed(1)}s`;

const writeLines = (stream, output, taskName) => {
  const lines = createInterface({ input: stream });
  lines.on("line", (line) => output.write(`[${taskName}] ${line}\n`));
};

const runCommand = (taskName, command, args) =>
  new Promise((resolve, reject) => {
    const started = performance.now();
    const child = spawn(command, args, {
      env: process.env,
      stdio: ["ignore", "pipe", "pipe"],
    });
    writeLines(child.stdout, process.stdout, taskName);
    writeLines(child.stderr, process.stderr, taskName);
    console.log(`[${taskName}] $ ${command} ${args.join(" ")}`);
    child.on("error", reject);
    child.on("close", (code, signal) => {
      if (code === 0) {
        console.log(`[${taskName}] ${command} ${args[0] ?? ""} finished in ${seconds(started)}`);
        resolve();
      } else {
        reject(
          new Error(
            `[${taskName}] ${command} ${args.join(" ")} failed with ${
              signal ? `signal ${signal}` : `exit code ${code}`
            }`,
          ),
        );
      }
    });
  });

const runTask = async ({ name, commands }) => {
  const started = performance.now();
  for (const [command, args] of commands) await runCommand(name, command, args);
  console.log(`[${name}] completed in ${seconds(started)}`);
};

const tasks = [
  {
    name: "lint",
    commands: [
      ["pnpm", ["exec", "vp", "check"]],
      ["pnpm", ["run", "dead-code"]],
    ],
  },
  {
    name: "types-core",
    commands: [["pnpm", ["exec", "tsc", "--noEmit", "-p", "packages/core/tsconfig.json"]]],
  },
  {
    name: "types-react",
    commands: [["pnpm", ["exec", "tsc", "--noEmit", "-p", "packages/react/tsconfig.json"]]],
  },
  {
    name: "types-demo",
    commands: [["pnpm", ["exec", "tsc", "--noEmit", "-p", "apps/demo/tsconfig.json"]]],
  },
  {
    name: "bundle",
    commands: [
      ["pnpm", ["run", "build"]],
      ["pnpm", ["run", "size:diff", baseRef, "--report", "bundle-size-report.md"]],
    ],
  },
  {
    name: "unit",
    commands: [["pnpm", ["exec", "vp", "test", "--project", "!browser"]]],
  },
  {
    name: "browser",
    commands: [
      ["pnpm", ["exec", "playwright", "install", "--only-shell", "chromium"]],
      ["pnpm", ["run", "ci:chromium"]],
      ["pnpm", ["exec", "vp", "test", "--project", "*browser*"]],
    ],
  },
];

const results = await Promise.allSettled(tasks.map(runTask));
const failures = results.filter((result) => result.status === "rejected");
for (const failure of failures) console.error(failure.reason.message);
if (failures.length > 0) process.exitCode = 1;
