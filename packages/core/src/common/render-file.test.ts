import { describe, expect, it } from "vite-plus/test";
import { renderParsed } from "./render-file";

describe("renderParsed cancellation", () => {
  it("rejects promptly when aborted before parsing settles", async () => {
    const container = document.createElement("div");
    const controller = new AbortController();
    let finishLoad!: () => void;
    const load = new Promise<object>((resolve) => {
      finishLoad = () => resolve({});
    });
    const pending = renderParsed(
      () => load,
      container,
      controller.signal,
      (model) => model,
    );

    controller.abort();

    await expect(pending).rejects.toMatchObject({ name: "AbortError" });
    finishLoad();
  });

  it("rejects promptly when a newer render replaces an in-flight parse", async () => {
    const container = document.createElement("div");
    let finishLoad!: () => void;
    const load = new Promise<object>((resolve) => {
      finishLoad = () => resolve({});
    });
    const pending = renderParsed(
      () => load,
      container,
      undefined,
      (model) => model,
    );

    const replacement = renderParsed(
      () => Promise.resolve({ replacement: true }),
      container,
      undefined,
      (model) => model,
    );

    await expect(pending).rejects.toMatchObject({ name: "AbortError" });
    await expect(replacement).resolves.toEqual({ replacement: true });
    finishLoad();
  });
});
