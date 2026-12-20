import { spawnSync } from "node:child_process";
import { chromium } from "playwright";

const launch = async () => {
  const browser = await chromium.launch({ headless: true });
  await browser.close();
};

try {
  await launch();
  console.log("Chromium launch check passed.");
} catch (error) {
  console.warn("Chromium launch check failed; installing system dependencies.");
  console.warn(error instanceof Error ? error.message : error);
  const result = spawnSync("pnpm", ["exec", "playwright", "install-deps", "chromium"], {
    stdio: "inherit",
  });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exit(result.status ?? 1);
  await launch();
  console.log("Chromium launch check passed after installing system dependencies.");
}
