import { describe, expect, it } from "vite-plus/test";
import { strToU8, zipSync } from "fflate";
import { openZip } from "./zip";

const LARGE_ZIP_ENTRY_SIZE = 64 * 1024 * 1024;

let budgetArchiveBytes: Uint8Array | undefined;

const budgetArchive = (): Uint8Array => {
  if (!budgetArchiveBytes) {
    const content = new Uint8Array(LARGE_ZIP_ENTRY_SIZE);
    const one = new Uint8Array([1]);
    budgetArchiveBytes = zipSync(
      { a: content, b: content, c: content, d: content, e: one, s: one, t: one },
      { level: 1 },
    );
  }
  return budgetArchiveBytes;
};

describe("ZIP reader", () => {
  it("explains legacy or encrypted Office containers for byte views and buffers", () => {
    const signature = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    const padded = new Uint8Array([0, ...signature, 0]);
    for (const input of [signature.buffer, padded.subarray(1, 9)]) {
      expect(() => openZip(input)).toThrow(
        "Unsupported file: this is a legacy binary Office file (.doc/.xls/.ppt) or a password-protected document. Save it as .docx/.xlsx/.pptx without a password.",
      );
    }
    for (const input of [new Uint8Array(), signature.subarray(0, 7)]) {
      expect(() => openZip(input)).toThrow(
        "Invalid ZIP: end-of-central-directory record not found.",
      );
    }
  });

  it("reads stored and deflated files", async () => {
    const stored = zipSync({ "stored.txt": strToU8("stored") }, { level: 0 });
    const deflated = zipSync({ "deflated.txt": strToU8("deflated content") }, { level: 6 });
    const archive = openZip(new Uint8Array(stored));
    expect(await archive.text("stored.txt")).toBe("stored");
    expect(await openZip(new Uint8Array(deflated)).text("deflated.txt")).toBe("deflated content");
  });

  it("rejects stored and deflated entries whose CRC does not match", async () => {
    const stored = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const storedLocal = findSignature(stored, 0x04034b50);
    const storedView = new DataView(stored.buffer, stored.byteOffset, stored.byteLength);
    const storedData =
      storedLocal +
      30 +
      storedView.getUint16(storedLocal + 26, true) +
      storedView.getUint16(storedLocal + 28, true);
    stored[storedData]! ^= 0xff;
    await expect(openZip(stored).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry CRC: file.txt",
    );

    const deflated = new Uint8Array(
      zipSync({ "file.txt": strToU8("deflated content") }, { level: 6 }),
    );
    const central = findSignature(deflated, 0x02014b50);
    const view = new DataView(deflated.buffer, deflated.byteOffset, deflated.byteLength);
    view.setUint32(central + 16, view.getUint32(central + 16, true) ^ 1, true);
    await expect(openZip(deflated).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry CRC: file.txt",
    );
  });

  it("reports a missing file clearly", async () => {
    const archive = openZip(new Uint8Array(zipSync({ "present.txt": strToU8("ok") })));
    await expect(archive.read("missing.txt")).rejects.toThrow("ZIP entry not found: missing.txt");
  });

  it("bounds cumulative decompression across reads", async () => {
    const bytes = budgetArchive();
    const archive = openZip(bytes);
    for (const path of ["a", "b", "c", "d"])
      expect((await archive.read(path)).length).toBe(LARGE_ZIP_ENTRY_SIZE);
    await expect(archive.read("e")).rejects.toThrow(
      "ZIP entry exceeds the decompressed size limit: e",
    );
    expect(await openZip(bytes).read("e")).toEqual(new Uint8Array([1]));
  }, 30000);

  it("keeps the remaining budget after rejecting an oversized read", async () => {
    const bytes = budgetArchive();
    const one = new Uint8Array([1]);
    const archive = openZip(bytes);
    for (const path of ["s", "b", "c", "d"]) await archive.read(path);
    await expect(archive.read("a")).rejects.toThrow(
      "ZIP entry exceeds the decompressed size limit: a",
    );
    expect(await archive.read("t")).toEqual(one);
  }, 30000);

  it("rejects unsupported compression methods", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    const local = findSignature(bytes, 0x04034b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    view.setUint16(central + 10, 12, true);
    view.setUint16(local + 8, 12, true);
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Unsupported ZIP compression method 12: file.txt",
    );
  });

  it("rejects deflated output larger than its declared size", async () => {
    const bytes = new Uint8Array(
      zipSync({ "file.txt": strToU8("expanded content") }, { level: 6 }),
    );
    const central = findSignature(bytes, 0x02014b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    view.setUint32(central + 24, 1, true);
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Unable to decompress this ZIP entry with deflate-raw.",
    );
  });

  it("does not apply the deflate cap to stored entries", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(
      central + 24,
      64 * 1024 * 1024 + 1,
      true,
    );
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry size: file.txt",
    );
  });

  it("rejects deflated entries over the 64 MiB limit", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 9 }));
    const central = findSignature(bytes, 0x02014b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(
      central + 24,
      64 * 1024 * 1024 + 1,
      true,
    );

    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "ZIP entry exceeds the decompressed size limit: file.txt",
    );
  });

  it("rejects encrypted entries", () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    new DataView(bytes.buffer).setUint16(
      central + 8,
      new DataView(bytes.buffer).getUint16(central + 8, true) | 1,
      true,
    );
    expect(() => openZip(bytes)).toThrow("Encrypted ZIP entries are not supported.");
  });

  it("rejects central directory entries outside the declared directory", () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint16(
      central + 30,
      0xffff,
      true,
    );
    expect(() => openZip(bytes)).toThrow("Invalid ZIP central directory.");
  });

  it("rejects central directory entries overlapping the end record", () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    const eocd = findSignature(bytes, 0x06054b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    view.setUint16(central + 30, 1, true);
    view.setUint32(eocd + 12, view.getUint32(eocd + 12, true) + 1, true);
    expect(() => openZip(bytes)).toThrow("Invalid ZIP central directory.");
  });

  it("ignores a central directory digital signature", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const eocd = findSignature(bytes, 0x06054b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const length = 8;
    const output = new Uint8Array(bytes.byteLength + length);
    output.set(bytes.subarray(0, eocd));
    output.set(bytes.subarray(eocd), eocd + length);
    const outputView = new DataView(output.buffer, output.byteOffset, output.byteLength);
    outputView.setUint32(eocd, 0x05054b50, true);
    outputView.setUint16(eocd + 4, 2, true);
    output[eocd + 6] = 1;
    output[eocd + 7] = 2;
    outputView.setUint32(eocd + length + 12, view.getUint32(eocd + 12, true) + length, true);
    expect(await openZip(output).text("file.txt")).toBe("content");
  });

  it("accepts a consistent ZIP64 end record and locator tail", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const eocd = findSignature(bytes, 0x06054b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const length = 76;
    const output = new Uint8Array(bytes.byteLength + length);
    output.set(bytes.subarray(0, eocd));
    output.set(bytes.subarray(eocd), eocd + length);
    const outputView = new DataView(output.buffer, output.byteOffset, output.byteLength);
    const set64 = (offset: number, value: number): void => {
      outputView.setUint32(offset, value, true);
      outputView.setUint32(offset + 4, 0, true);
    };
    outputView.setUint32(eocd, 0x06064b50, true);
    set64(eocd + 4, 44);
    outputView.setUint16(eocd + 12, 45, true);
    outputView.setUint16(eocd + 14, 45, true);
    outputView.setUint32(eocd + 16, 0, true);
    outputView.setUint32(eocd + 20, 0, true);
    set64(eocd + 24, 1);
    set64(eocd + 32, 1);
    set64(eocd + 40, view.getUint32(eocd + 12, true));
    set64(eocd + 48, view.getUint32(eocd + 16, true));
    outputView.setUint32(eocd + 56, 0x07064b50, true);
    outputView.setUint32(eocd + 60, 0, true);
    set64(eocd + 64, eocd);
    outputView.setUint32(eocd + 72, 1, true);
    expect(await openZip(output).text("file.txt")).toBe("content");
  });

  it("rejects trailing bytes inside the declared central directory", () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const eocd = findSignature(bytes, 0x06054b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const output = new Uint8Array(bytes.byteLength + 1);
    output.set(bytes.subarray(0, eocd));
    output.set(bytes.subarray(eocd), eocd + 1);
    new DataView(output.buffer, output.byteOffset, output.byteLength).setUint32(
      eocd + 1 + 12,
      view.getUint32(eocd + 12, true) + 1,
      true,
    );
    expect(() => openZip(output)).toThrow("Invalid ZIP central directory.");
  });

  it("rejects inconsistent central directory entry counts", () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const eocd = findSignature(bytes, 0x06054b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint16(eocd + 8, 0, true);
    expect(() => openZip(bytes)).toThrow("Invalid ZIP central directory entry count.");
  });

  it("rejects local headers outside the archive", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(
      central + 42,
      bytes.byteLength,
      true,
    );
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP local header: file.txt",
    );
  });

  it("rejects local header names that differ from the central directory", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const local = findSignature(bytes, 0x04034b50);
    bytes[local + 30] = "X".charCodeAt(0);
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP local header name: file.txt",
    );
  });

  it("rejects local compression methods that differ from the central directory", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const local = findSignature(bytes, 0x04034b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint16(local + 8, 8, true);
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP local compression method: file.txt",
    );
  });

  it("rejects local data descriptor flags that differ from the central directory", async () => {
    for (const descriptor of [false, true]) {
      const bytes = descriptor
        ? withDataDescriptor(
            new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 })),
            false,
          )
        : new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
      const local = findSignature(bytes, 0x04034b50);
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      view.setUint16(local + 6, view.getUint16(local + 6, true) ^ 8, true);
      await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
        "Invalid ZIP local data descriptor flag: file.txt",
      );
    }
  });

  it("rejects entry data outside the archive", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(
      central + 20,
      bytes.byteLength,
      true,
    );
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry data: file.txt",
    );
  });

  it("rejects entry data overlapping the central directory", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    const local = findSignature(bytes, 0x04034b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const dataStart =
      local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    const overlappingSize = bytes.byteLength - dataStart;
    view.setUint32(central + 20, overlappingSize, true);
    view.setUint32(central + 24, overlappingSize, true);
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry data: file.txt",
    );
  });

  it("rejects entry data overlapping another local header", async () => {
    const bytes = new Uint8Array(
      zipSync({ "a.txt": strToU8("alpha"), "b.txt": strToU8("bravo") }, { level: 0 }),
    );
    const central = findSignature(bytes, 0x02014b50);
    const [firstLocal, secondLocal] = findSignatures(bytes, 0x04034b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const dataStart =
      firstLocal +
      30 +
      view.getUint16(firstLocal + 26, true) +
      view.getUint16(firstLocal + 28, true);
    const overlappingSize = secondLocal - dataStart + 1;
    view.setUint32(central + 20, overlappingSize, true);
    view.setUint32(central + 24, overlappingSize, true);
    await expect(openZip(bytes).read("a.txt")).rejects.toThrow("Invalid ZIP: overlapping entries.");
  });

  it("rejects entries sharing a local header", async () => {
    const bytes = new Uint8Array(
      zipSync({ "a.txt": strToU8("alpha"), "b.txt": strToU8("bravo") }, { level: 0 }),
    );
    const centrals = findSignatures(bytes, 0x02014b50);
    const firstLocal = findSignature(bytes, 0x04034b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    // Duplicate the second name so filename validation does not preempt the overlap check.
    bytes[firstLocal + 30] = "b".charCodeAt(0);
    bytes[centrals[0]! + 46] = "b".charCodeAt(0);
    view.setUint32(centrals[1]! + 42, firstLocal, true);
    await expect(openZip(bytes).read("b.txt")).rejects.toThrow("Invalid ZIP: overlapping entries.");
  });

  it("reads valid archives whose central order differs from local order", async () => {
    const bytes = new Uint8Array(
      zipSync({ "a.txt": strToU8("alpha"), "b.txt": strToU8("bravo") }, { level: 0 }),
    );
    const centrals = findSignatures(bytes, 0x02014b50);
    const firstLength = centrals[1]! - centrals[0]!;
    const eocd = findSignature(bytes, 0x06054b50);
    const secondLength = eocd - centrals[1]!;
    expect(secondLength).toBe(firstLength);
    const first = bytes.slice(centrals[0]!, centrals[1]!);
    bytes.copyWithin(centrals[0]!, centrals[1]!, eocd);
    bytes.set(first, centrals[1]!);
    const archive = openZip(bytes);
    await expect(archive.text("a.txt")).resolves.toBe("alpha");
    await expect(archive.text("b.txt")).resolves.toBe("bravo");
  });

  it("reads entries with a data descriptor before the central directory", async () => {
    for (const signed of [false, true]) {
      const bytes = withDataDescriptor(
        new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 })),
        signed,
      );
      await expect(openZip(bytes).text("file.txt")).resolves.toBe("content");
    }
  });

  it("rejects a signed data descriptor overlapped by the central directory", async () => {
    const bytes = withDataDescriptor(
      new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 })),
      true,
      false,
    );
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry data: file.txt",
    );
  });

  it("rejects entries without room for their declared data descriptor", async () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const central = findSignature(bytes, 0x02014b50);
    const local = findSignature(bytes, 0x04034b50);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    view.setUint16(central + 8, view.getUint16(central + 8, true) | 8, true);
    view.setUint16(local + 6, view.getUint16(local + 6, true) | 8, true);
    await expect(openZip(bytes).read("file.txt")).rejects.toThrow(
      "Invalid ZIP entry data: file.txt",
    );
  });

  it("rejects ZIP64 archives explicitly", () => {
    const bytes = new Uint8Array(zipSync({ "file.txt": strToU8("content") }, { level: 0 }));
    const eocd = findSignature(bytes, 0x06054b50);
    new DataView(bytes.buffer).setUint16(eocd + 10, 0xffff, true);
    expect(() => openZip(bytes)).toThrow("ZIP64 and multi-disk archives are not supported.");
  });
});

const findSignatures = (bytes: Uint8Array, signature: number): number[] => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const offsets: number[] = [];
  for (let offset = 0; offset <= bytes.byteLength - 4; offset++)
    if (view.getUint32(offset, true) === signature) offsets.push(offset);
  if (!offsets.length) throw new Error("Signature not found.");
  return offsets;
};

const findSignature = (bytes: Uint8Array, signature: number): number =>
  findSignatures(bytes, signature)[0]!;

const withDataDescriptor = (bytes: Uint8Array, signed: boolean, complete = true): Uint8Array => {
  const central = findSignature(bytes, 0x02014b50);
  const local = findSignature(bytes, 0x04034b50);
  const eocd = findSignature(bytes, 0x06054b50);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const dataStart =
    local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
  const compressedSize = view.getUint32(central + 20, true);
  const dataEnd = dataStart + compressedSize;
  if (dataEnd !== central) throw new Error("Test fixture expected packed ZIP records.");
  const length = signed && complete ? 16 : 12;
  const output = new Uint8Array(bytes.byteLength + length);
  output.set(bytes.subarray(0, dataEnd));
  output.set(bytes.subarray(dataEnd), dataEnd + length);
  const outputView = new DataView(output.buffer, output.byteOffset, output.byteLength);
  const fields = dataEnd + (signed ? 4 : 0);
  if (signed) outputView.setUint32(dataEnd, 0x08074b50, true);
  outputView.setUint32(fields, view.getUint32(central + 16, true), true);
  outputView.setUint32(fields + 4, compressedSize, true);
  if (complete) outputView.setUint32(fields + 8, view.getUint32(central + 24, true), true);
  outputView.setUint16(local + 6, outputView.getUint16(local + 6, true) | 8, true);
  outputView.setUint16(
    central + length + 8,
    outputView.getUint16(central + length + 8, true) | 8,
    true,
  );
  outputView.setUint32(eocd + length + 16, view.getUint32(eocd + 16, true) + length, true);
  return output;
};
