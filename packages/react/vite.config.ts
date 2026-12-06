import { defineConfig } from "vite-plus";

export default defineConfig({
  pack: {
    entry: ["src/index.ts"],
    format: "esm",
    dts: true,
    minify: true,
    outDir: "dist",
    platform: "browser",
    target: "es2022",
    inputOptions: {
      external: (id) =>
        id === "react" ||
        id === "react-dom" ||
        id === "react/jsx-runtime" ||
        id === "@orim/core" ||
        id.startsWith("@orim/core/"),
    },
    deps: {
      neverBundle: true,
    },
    jsx: "react-jsx",
  },
});
