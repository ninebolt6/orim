import { existsSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { parseArgs } from "node:util";
import { gzipSync } from "node:zlib";
import { build, minifySync } from "vite-plus";

const assets = (directory) =>
  readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) return assets(path);
    return entry.name.endsWith(".js") ? [path] : [];
  });

const gzip = (content) => gzipSync(content).byteLength;

const buildConsumer = async (name, entry, exports, codeSplitting) => {
  const entryId = resolve(`virtual:orim-${name}`);
  const virtualEntryId = `\0${entryId}`;
  const coreEntry = resolve(entry);
  const source = `export { ${exports.join(", ")} } from ${JSON.stringify(coreEntry)};`;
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
      rollupOptions: { output: { codeSplitting } },
    },
  });
  const outputs = Array.isArray(result) ? result.flatMap((item) => item.output) : result.output;
  return outputs.filter((item) => item.type === "chunk");
};

const chunkSize = (name, chunk) => {
  const minified = minifySync(`${name.toLowerCase()}-consumer.js`, chunk.code, {
    module: true,
    compress: true,
    mangle: true,
  });
  if (minified.errors.length) throw minified.errors[0];
  return gzip(minified.code);
};

const measureConsumer = async (name, entry, exports) => {
  const chunks = await buildConsumer(name, entry, exports, false);
  if (chunks.length !== 1) throw new Error(`Expected one ${name} consumer bundle.`);
  return chunkSize(name, chunks[0]);
};

const measureInitialConsumer = async (name, entry, exports) => {
  const chunks = await buildConsumer(name, entry, exports, true);
  const entryChunk = chunks.find((chunk) => chunk.isEntry);
  if (!entryChunk) throw new Error(`Expected a ${name} consumer entry chunk.`);
  const sizes = new Map(chunks.map((chunk) => [chunk.fileName, chunkSize(name, chunk)]));
  const byFileName = new Map(chunks.map((chunk) => [chunk.fileName, chunk]));
  const initialFiles = new Set();
  const addWithStaticImports = (fileName) => {
    if (initialFiles.has(fileName)) return;
    initialFiles.add(fileName);
    for (const imported of byFileName.get(fileName)?.imports ?? []) addWithStaticImports(imported);
  };
  addWithStaticImports(entryChunk.fileName);
  return [...initialFiles].reduce((sum, fileName) => sum + (sizes.get(fileName) ?? 0), 0);
};

const measure = async (allowMissing) => {
  const measurements = [];
  const add = (name, bytes) => {
    measurements.push({ name, bytes });
    console.log(`${name}: ${bytes.toLocaleString()} bytes gzip`);
  };

  for (const pkg of [
    { name: "@orim/core", directory: "packages/core/dist" },
    { name: "@orim/react", directory: "packages/react/dist" },
  ]) {
    const directory = resolve(pkg.directory);
    const files = existsSync(directory) ? assets(directory) : [];
    if (files.length === 0) {
      if (!allowMissing)
        throw new Error(`No packed JavaScript found in ${directory}; run pnpm run build first.`);
      continue;
    }
    add(
      `${pkg.name} dist JS`,
      files.reduce((sum, file) => sum + gzip(readFileSync(file)), 0),
    );
  }

  const addConsumer = async (name, entry, exports, measureChunk = measureConsumer) => {
    if (allowMissing && !existsSync(resolve(entry))) return;
    try {
      add(name, await measureChunk(name, entry, exports));
    } catch (error) {
      const missingExports =
        Array.isArray(error?.errors) &&
        error.errors.length > 0 &&
        error.errors.every((item) => item.code === "MISSING_EXPORT");
      if (!allowMissing || !missingExports) throw error;
    }
  };
  await addConsumer(
    "parseOffice initial bundle",
    "packages/core/dist/index.js",
    ["parseOffice"],
    measureInitialConsumer,
  );
  await addConsumer("DOCX consumer bundle", "packages/core/dist/docx/index.js", [
    "parseDocx",
    "renderDocument",
    "renderDocx",
  ]);
  await addConsumer("XLSX consumer bundle", "packages/core/dist/xlsx/index.js", [
    "parseXlsx",
    "renderWorkbook",
    "renderXlsx",
  ]);
  await addConsumer("PPTX consumer bundle", "packages/core/dist/pptx/index.js", [
    "parsePptx",
    "renderPresentation",
    "renderPptx",
  ]);

  for (const [name, path] of [
    ["docx.css", "packages/core/dist/docx.css"],
    ["xlsx.css", "packages/core/dist/xlsx.css"],
    ["pptx.css", "packages/core/dist/pptx.css"],
  ]) {
    const file = resolve(path);
    if (allowMissing && !existsSync(file)) continue;
    add(name, gzip(readFileSync(file)));
  }
  return measurements;
};

const { values } = parseArgs({
  options: {
    "allow-missing": { type: "boolean" },
    json: { type: "string" },
  },
});

const measurements = await measure(values["allow-missing"]);
if (values.json) writeFileSync(values.json, `${JSON.stringify(measurements, null, 2)}\n`);
