import { expect, it } from "vite-plus/test";
import { zipSync } from "fflate";
import { openZip } from "./zip";

it("bounds cumulative decompression across reads", async () => {
  const content = new Uint8Array(64 * 1024 * 1024);
  const bytes = zipSync(
    { a: content, b: content, c: content, d: content, e: new Uint8Array([1]) },
    { level: 1 },
  );
  const archive = openZip(bytes);
  for (const path of ["a", "b", "c", "d"])
    expect((await archive.read(path)).length).toBe(content.length);
  await expect(archive.read("e")).rejects.toThrow(
    "ZIP entry exceeds the decompressed size limit: e",
  );
  expect(await openZip(bytes).read("e")).toEqual(new Uint8Array([1]));
}, 30000);
