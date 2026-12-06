import { defineConfig } from "vite-plus";

export default defineConfig({
  pack: {
    entry: ["src/index.ts", "src/docx/index.ts", "src/xlsx/index.ts", "src/pptx/index.ts"],
    format: "esm",
    dts: true,
    minify: true,
    publint: true,
    attw: { entrypoints: [".", "./docx", "./xlsx", "./pptx"] },
    outDir: "dist",
    platform: "browser",
    target: "es2022",
    copy: [
      { from: "src/docx/render/styles.css", rename: () => "docx.css" },
      { from: "src/xlsx/render/styles.css", rename: () => "xlsx.css" },
      { from: "src/pptx/render/styles.css", rename: () => "pptx.css" },
    ],
  },
});
