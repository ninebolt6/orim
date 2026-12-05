import { readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { parseArgs } from "node:util";
import { gzipSync } from "node:zlib";
import { build, minifySync } from "vite-plus";

const assets = (directory) =>
  readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) return assets(path);
    return /\.(?:js|css)$/.test(entry.name) ? [path] : [];
  });

const gzip = (content) => gzipSync(content).byteLength;

const measureConsumer = async (root, name, exports) => {
  const entryId = resolve(root, `virtual:orim-${name}`);
  const virtualEntryId = `\0${entryId}`;
  const coreDist = resolve(root, "packages/core/dist/index.js");
  const source = `export { ${exports.join(", ")} } from ${JSON.stringify(coreDist)};`;
  const result = await build({
    configFile: false,
    logLevel: "silent",
    plugins: [
      {
        name: `orim-${name}-size-entry`,
        resolveId: (id) => (id === entryId ? virtualEntryId : null),
        load: (id) => (id === virtualEntryId ? source : null),
      },
    ],
    build: {
      write: false,
      minify: true,
      target: "es2022",
      lib: { entry: entryId, formats: ["es"], fileName: "bundle" },
      rollupOptions: { output: { codeSplitting: false } },
    },
  });
  const outputs = Array.isArray(result) ? result.flatMap((item) => item.output) : result.output;
  const chunks = outputs.filter((item) => item.type === "chunk");
  if (chunks.length !== 1) throw new Error(`Expected one ${name} consumer bundle.`);
  const minified = minifySync(`${name.toLowerCase()}-consumer.js`, chunks[0].code, {
    module: true,
    compress: true,
    mangle: true,
  });
  if (minified.errors.length) throw minified.errors[0];
  return gzip(minified.code);
};

const measure = async (root) => {
  const measurements = [];
  const add = (name, bytes) => {
    measurements.push({ name, bytes });
    console.log(`${name}: ${bytes.toLocaleString()} bytes gzip`);
  };

  for (const pkg of [
    { name: "@orim/core", directory: "packages/core/dist" },
    { name: "@orim/react", directory: "packages/react/dist" },
  ]) {
    const directory = resolve(root, pkg.directory);
    const files = assets(directory).filter((file) => file.endsWith(".js"));
    if (files.length === 0)
      throw new Error(`No packed JavaScript found in ${directory}; run pnpm run build first.`);
    add(
      `${pkg.name} dist JS`,
      files.reduce((sum, file) => sum + gzip(readFileSync(file)), 0),
    );
  }

  add(
    "DOCX consumer bundle",
    await measureConsumer(root, "DOCX", ["parseDocx", "renderDocument", "renderDocx"]),
  );
  add(
    "XLSX consumer bundle",
    await measureConsumer(root, "XLSX", ["parseXlsx", "renderWorkbook", "renderXlsx"]),
  );
  add(
    "PPTX consumer bundle",
    await measureConsumer(root, "PPTX", ["parsePptx", "renderPresentation", "renderPptx"]),
  );

  for (const [name, path] of [
    ["docx.css", "packages/core/dist/docx.css"],
    ["xlsx.css", "packages/core/dist/xlsx.css"],
    ["pptx.css", "packages/core/dist/pptx.css"],
  ]) {
    add(name, gzip(readFileSync(resolve(root, path))));
  }
  return measurements;
};

const { values } = parseArgs({
  options: {
    root: { type: "string", default: "." },
    json: { type: "string" },
  },
});

const measurements = await measure(resolve(values.root));
if (values.json) writeFileSync(values.json, `${JSON.stringify(measurements, null, 2)}\n`);
