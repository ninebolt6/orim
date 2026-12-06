import { readFileSync } from "node:fs";

const bundle = readFileSync(new URL("../packages/react/dist/index.js", import.meta.url), "utf8");
for (const specifier of ["@orim/core/docx", "@orim/core/xlsx", "@orim/core/pptx"]) {
  const escaped = specifier.replaceAll("/", "\\/");
  if (!new RegExp(`from\\s*["']${escaped}["']`).test(bundle)) {
    throw new Error(`@orim/react must keep ${specifier} external in its packed bundle.`);
  }
}
