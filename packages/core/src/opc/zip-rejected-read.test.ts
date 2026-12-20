import { expect, it } from "vite-plus/test";
import { zipSync } from "fflate";
import { openZip } from "./zip";

it("keeps the remaining budget after rejecting an oversized read", async () => {
  const content = new Uint8Array(64 * 1024 * 1024);
  const one = new Uint8Array([1]);
  const bytes = zipSync({ a: content, b: content, c: content, d: content, s: one, t: one });
  const archive = openZip(bytes);
  for (const path of ["s", "b", "c", "d"]) await archive.read(path);
  await expect(archive.read("a")).rejects.toThrow(
    "ZIP entry exceeds the decompressed size limit: a",
  );
  expect(await archive.read("t")).toEqual(one);
}, 30000);
