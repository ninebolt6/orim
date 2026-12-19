const decoder = new TextDecoder();
const MAX_ENTRY_SIZE = 64 * 1024 * 1024;
const END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06054b50;
const CENTRAL_DIRECTORY_SIGNATURE = 0x02014b50;
const CENTRAL_DIRECTORY_DIGITAL_SIGNATURE = 0x05054b50;
const ZIP64_END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06064b50;
const ZIP64_END_OF_CENTRAL_DIRECTORY_LOCATOR_SIGNATURE = 0x07064b50;
const LOCAL_FILE_SIGNATURE = 0x04034b50;
const END_OF_CENTRAL_DIRECTORY_LENGTH = 22;
const CENTRAL_DIRECTORY_HEADER_LENGTH = 46;
const LOCAL_FILE_HEADER_LENGTH = 30;
const DATA_DESCRIPTOR_SIGNATURE = 0x08074b50;
const DATA_DESCRIPTOR_MINIMUM_LENGTH = 12;

const bomEncoding = (bytes: Uint8Array): string | undefined => {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return "utf-16le";
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return "utf-16be";
  return undefined;
};

const xmlSniffedEncoding = (bytes: Uint8Array): string => {
  const bom = bomEncoding(bytes);
  if (bom) return bom;
  if (bytes[0] === 0x3c && bytes[1] === 0 && bytes[2] === 0x3f && bytes[3] === 0) return "utf-16le";
  if (bytes[0] === 0 && bytes[1] === 0x3c && bytes[2] === 0 && bytes[3] === 0x3f) return "utf-16be";
  return "utf-8";
};

const decodeText = (bytes: Uint8Array): string => {
  const sniffed = xmlSniffedEncoding(bytes);
  const text = new TextDecoder(sniffed).decode(bytes);
  const declared = /^<\?xml\s[^?]*?\bencoding\s*=\s*["']([^"']+)["']/i.exec(text)?.[1];
  if (!declared) return text;
  if (!/^[A-Za-z][A-Za-z0-9._-]*$/.test(declared))
    throw new Error(`Unsupported XML encoding: ${declared}`);
  const label = declared.toLowerCase().replace(/^csutf/, "utf-");
  if (label === "iso-10646-ucs-2" || label === "ucs-2" || label === "csunicode")
    throw new Error(`Unsupported XML encoding: ${declared}`);
  let encoding: string;
  try {
    encoding = new TextDecoder(label).encoding;
  } catch {
    throw new Error(`Unsupported XML encoding: ${declared}`);
  }
  if (
    (encoding === "utf-8" && sniffed === "utf-8") ||
    (encoding.startsWith("utf-16") &&
      sniffed.startsWith("utf-16") &&
      (label === "utf-16" || encoding === sniffed))
  )
    return text;
  throw new Error(`Unsupported XML encoding: ${declared}`);
};

const u16 = (view: DataView, offset: number): number => {
  return view.getUint16(offset, true);
};

const u32 = (view: DataView, offset: number): number => {
  return view.getUint32(offset, true);
};

const u64 = (view: DataView, offset: number): number =>
  u32(view, offset) + u32(view, offset + 4) * 0x100000000;

const crcTable = new Uint32Array(256);
for (let value = 0; value < 256; value++) {
  let crc = value;
  for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
  crcTable[value] = crc >>> 0;
}

const crc32 = (bytes: Uint8Array): number => {
  let crc = 0xffffffff;
  for (let index = 0; index < bytes.length; index++)
    crc = crcTable[(crc ^ bytes[index]!) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
};

const inflateRaw = async (bytes: Uint8Array, declaredSize: number): Promise<Uint8Array> => {
  if (typeof DecompressionStream === "undefined") {
    throw new Error("This browser does not support ZIP deflate decompression.");
  }
  const chunks: Uint8Array[] = [];
  let total = 0;
  const limit = Math.min(declaredSize, MAX_ENTRY_SIZE);
  let reader: ReadableStreamDefaultReader<Uint8Array> | undefined;
  try {
    const stream = new Blob([new Uint8Array(bytes).buffer])
      .stream()
      .pipeThrough(new DecompressionStream("deflate-raw" as CompressionFormat));
    reader = stream.getReader();
    for (;;) {
      const result = await reader.read();
      if (result.done) break;
      total += result.value.byteLength;
      if (total > limit) throw new Error();
      chunks.push(result.value);
    }
  } catch {
    reader?.cancel().catch(() => undefined);
    throw new Error("Unable to decompress this ZIP entry with deflate-raw.");
  }
  const output = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    output.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return output;
};

export interface ZipArchive {
  has(path: string): boolean;
  read(path: string): Promise<Uint8Array>;
  text(path: string): Promise<string>;
  paths(): string[];
}

type CentralEntry = {
  readonly name: string;
  readonly nameBytes: Uint8Array;
  readonly method: number;
  readonly crc: number;
  readonly size: number;
  readonly compressedSize: number;
  readonly offset: number;
  readonly dataDescriptor: boolean;
};

type LocalLayout = {
  readonly entry: CentralEntry;
  readonly dataStart: number;
  readonly requiredEnd: number;
};

type EndOfCentralDirectory = {
  readonly offset: number;
  readonly count: number;
  readonly directoryOffset: number;
  readonly directorySize: number;
  readonly directoryEnd: number;
};

type CentralDirectory = {
  readonly entries: ReadonlyMap<string, CentralEntry>;
  readonly centralEntries: readonly CentralEntry[];
};

const withinArchive = (byteLength: number, offset: number, length: number): boolean =>
  offset >= 0 && length >= 0 && offset <= byteLength - length;

const validZip64Tail = (view: DataView, end: EndOfCentralDirectory): boolean => {
  if (end.offset - end.directoryEnd < 76) return false;
  const locator = end.offset - 20;
  if (
    u32(view, locator) !== ZIP64_END_OF_CENTRAL_DIRECTORY_LOCATOR_SIGNATURE ||
    u32(view, locator + 4) !== 0 ||
    u64(view, locator + 8) !== end.directoryEnd ||
    u32(view, locator + 16) !== 1 ||
    u32(view, end.directoryEnd) !== ZIP64_END_OF_CENTRAL_DIRECTORY_SIGNATURE
  )
    return false;
  const recordLength = 12 + u64(view, end.directoryEnd + 4);
  return (
    recordLength >= 56 &&
    end.directoryEnd + recordLength === locator &&
    u32(view, end.directoryEnd + 16) === 0 &&
    u32(view, end.directoryEnd + 20) === 0 &&
    u64(view, end.directoryEnd + 24) === end.count &&
    u64(view, end.directoryEnd + 32) === end.count &&
    u64(view, end.directoryEnd + 40) === end.directorySize &&
    u64(view, end.directoryEnd + 48) === end.directoryOffset
  );
};

const endOfCentralDirectory = (view: DataView): EndOfCentralDirectory => {
  const minOffset = Math.max(0, view.byteLength - END_OF_CENTRAL_DIRECTORY_LENGTH - 0xffff);
  let offset = -1;
  for (
    let cursor = view.byteLength - END_OF_CENTRAL_DIRECTORY_LENGTH;
    cursor >= minOffset;
    cursor--
  ) {
    if (u32(view, cursor) === END_OF_CENTRAL_DIRECTORY_SIGNATURE) {
      offset = cursor;
      break;
    }
  }
  if (offset < 0) throw new Error("Invalid ZIP: end-of-central-directory record not found.");
  const disk = u16(view, offset + 4);
  const directoryDisk = u16(view, offset + 6);
  const entriesOnDisk = u16(view, offset + 8);
  const count = u16(view, offset + 10);
  const directorySize = u32(view, offset + 12);
  const directoryOffset = u32(view, offset + 16);
  if (disk || directoryDisk || count === 0xffff || directoryOffset === 0xffffffff) {
    throw new Error("ZIP64 and multi-disk archives are not supported.");
  }
  if (entriesOnDisk !== count) throw new Error("Invalid ZIP central directory entry count.");
  if (!withinArchive(view.byteLength, directoryOffset, directorySize)) {
    throw new Error("Invalid ZIP: central directory is outside the archive.");
  }
  const directoryEnd = directoryOffset + directorySize;
  const end: EndOfCentralDirectory = {
    offset,
    count,
    directoryOffset,
    directorySize,
    directoryEnd,
  };
  if (directoryEnd !== offset && !validZip64Tail(view, end))
    throw new Error("Invalid ZIP central directory.");
  return end;
};

const centralEntry = (
  bytes: Uint8Array,
  view: DataView,
  cursor: number,
  directoryEnd: number,
): { readonly entry: CentralEntry; readonly nextCursor: number } => {
  const flags = u16(view, cursor + 8);
  if (flags & 1) throw new Error("Encrypted ZIP entries are not supported.");
  const method = u16(view, cursor + 10);
  const crc = u32(view, cursor + 16);
  const compressedSize = u32(view, cursor + 20);
  const size = u32(view, cursor + 24);
  const nameLength = u16(view, cursor + 28);
  const extraLength = u16(view, cursor + 30);
  const commentLength = u16(view, cursor + 32);
  const localOffset = u32(view, cursor + 42);
  if (size === 0xffffffff || compressedSize === 0xffffffff || localOffset === 0xffffffff) {
    throw new Error("ZIP64 archives are not supported.");
  }
  const entryLength = CENTRAL_DIRECTORY_HEADER_LENGTH + nameLength + extraLength + commentLength;
  if (cursor + entryLength > directoryEnd) throw new Error("Invalid ZIP central directory.");
  const nameBytes = bytes.subarray(
    cursor + CENTRAL_DIRECTORY_HEADER_LENGTH,
    cursor + CENTRAL_DIRECTORY_HEADER_LENGTH + nameLength,
  );
  const entry: CentralEntry = {
    name: decoder.decode(nameBytes),
    nameBytes,
    method,
    crc,
    size,
    compressedSize,
    offset: localOffset,
    dataDescriptor: (flags & 8) !== 0,
  };
  return { entry, nextCursor: cursor + entryLength };
};

const centralDirectory = (
  bytes: Uint8Array,
  view: DataView,
  end: EndOfCentralDirectory,
): CentralDirectory => {
  const entries = new Map<string, CentralEntry>();
  const centralEntries: CentralEntry[] = [];
  let cursor = end.directoryOffset;
  for (let index = 0; index < end.count; index++) {
    if (
      cursor > end.directoryEnd - CENTRAL_DIRECTORY_HEADER_LENGTH ||
      u32(view, cursor) !== CENTRAL_DIRECTORY_SIGNATURE
    )
      throw new Error("Invalid ZIP central directory.");
    const parsed = centralEntry(bytes, view, cursor, end.directoryEnd);
    centralEntries.push(parsed.entry);
    entries.set(parsed.entry.name, parsed.entry);
    cursor = parsed.nextCursor;
  }
  if (cursor !== end.directoryEnd) {
    if (
      !withinArchive(view.byteLength, cursor, 6) ||
      u32(view, cursor) !== CENTRAL_DIRECTORY_DIGITAL_SIGNATURE
    )
      throw new Error("Invalid ZIP central directory.");
    const signatureLength = u16(view, cursor + 4);
    cursor += 6 + signatureLength;
    if (cursor !== end.directoryEnd) throw new Error("Invalid ZIP central directory.");
  }
  return { entries, centralEntries };
};

const dataDescriptorLength = (view: DataView, entry: CentralEntry, dataEnd: number): number => {
  if (!entry.dataDescriptor) return 0;
  const unsignedDescriptor =
    withinArchive(view.byteLength, dataEnd, DATA_DESCRIPTOR_MINIMUM_LENGTH) &&
    u32(view, dataEnd) === entry.crc &&
    u32(view, dataEnd + 4) === entry.compressedSize &&
    u32(view, dataEnd + 8) === entry.size;
  const signedDescriptor =
    withinArchive(view.byteLength, dataEnd, 4) && u32(view, dataEnd) === DATA_DESCRIPTOR_SIGNATURE;
  // An unsigned descriptor can start with the signature value when the CRC collides with it.
  return signedDescriptor && !unsignedDescriptor
    ? DATA_DESCRIPTOR_MINIMUM_LENGTH + 4
    : DATA_DESCRIPTOR_MINIMUM_LENGTH;
};

const localLayout = (
  bytes: Uint8Array,
  view: DataView,
  entry: CentralEntry,
  directoryOffset: number,
): LocalLayout => {
  const local = entry.offset;
  if (
    !withinArchive(view.byteLength, local, LOCAL_FILE_HEADER_LENGTH) ||
    u32(view, local) !== LOCAL_FILE_SIGNATURE
  )
    throw new Error(`Invalid ZIP local header: ${entry.name}`);
  const flags = u16(view, local + 6);
  if (u16(view, local + 8) !== entry.method)
    throw new Error(`Invalid ZIP local compression method: ${entry.name}`);
  if (((flags & 8) !== 0) !== entry.dataDescriptor)
    throw new Error(`Invalid ZIP local data descriptor flag: ${entry.name}`);
  const nameLength = u16(view, local + 26);
  const extraLength = u16(view, local + 28);
  const dataOffset = local + LOCAL_FILE_HEADER_LENGTH;
  if (nameLength + extraLength > view.byteLength - dataOffset)
    throw new Error(`Invalid ZIP local header: ${entry.name}`);
  const dataStart = dataOffset + nameLength + extraLength;
  const nameBytes = bytes.subarray(dataOffset, dataOffset + nameLength);
  if (
    nameBytes.length !== entry.nameBytes.length ||
    entry.nameBytes.some((byte, index) => nameBytes[index] !== byte)
  )
    throw new Error(`Invalid ZIP local header name: ${entry.name}`);
  const dataEnd = dataStart + entry.compressedSize;
  const descriptorLength = dataDescriptorLength(view, entry, dataEnd);
  if (entry.compressedSize + descriptorLength > directoryOffset - dataStart)
    throw new Error(`Invalid ZIP entry data: ${entry.name}`);
  return {
    entry,
    dataStart,
    requiredEnd: dataEnd + descriptorLength,
  };
};

const localLayouts = (
  bytes: Uint8Array,
  view: DataView,
  centralEntries: readonly CentralEntry[],
  directoryOffset: number,
): ReadonlyMap<CentralEntry, LocalLayout> => {
  const ordered = centralEntries
    .map((entry) => localLayout(bytes, view, entry, directoryOffset))
    .sort((left, right) => left.entry.offset - right.entry.offset);
  for (let index = 1; index < ordered.length; index++) {
    if (ordered[index]!.entry.offset < ordered[index - 1]!.requiredEnd)
      throw new Error("Invalid ZIP: overlapping entries.");
  }
  return new Map(ordered.map((layout) => [layout.entry, layout]));
};

const decodeEntry = async (
  entry: CentralEntry,
  compressed: Uint8Array,
  path: string,
): Promise<Uint8Array> => {
  if (entry.method === 0) return compressed.slice();
  if (entry.method === 8) return inflateRaw(compressed, entry.size);
  throw new Error(`Unsupported ZIP compression method ${entry.method}: ${path}`);
};

export const openZip = (input: ArrayBuffer | Uint8Array): ZipArchive => {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (
    [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((byte, index) => bytes[index] === byte)
  )
    throw new Error(
      "Unsupported file: this is a legacy binary Office file (.doc/.xls/.ppt) or a password-protected document. Save it as .docx/.xlsx/.pptx without a password.",
    );
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const end = endOfCentralDirectory(view);
  const directory = centralDirectory(bytes, view, end);

  let layouts: ReadonlyMap<CentralEntry, LocalLayout> | undefined;
  const entryLayouts = (): ReadonlyMap<CentralEntry, LocalLayout> => {
    layouts ??= localLayouts(bytes, view, directory.centralEntries, end.directoryOffset);
    return layouts;
  };

  let remaining = Math.max(256 * 1024 * 1024, bytes.byteLength * 8);
  return {
    has: (path) => directory.entries.has(path),
    paths: () => directory.centralEntries.map((entry) => entry.name),
    async read(path) {
      const entry = directory.entries.get(path);
      if (!entry) throw new Error(`ZIP entry not found: ${path}`);
      if ((entry.method === 8 && entry.size > MAX_ENTRY_SIZE) || entry.size > remaining)
        throw new Error(`ZIP entry exceeds the decompressed size limit: ${path}`);
      remaining -= entry.size;
      const layout = entryLayouts().get(entry)!;
      const compressed = bytes.subarray(layout.dataStart, layout.dataStart + entry.compressedSize);
      const content = await decodeEntry(entry, compressed, path);
      if (content.byteLength !== entry.size) throw new Error(`Invalid ZIP entry size: ${path}`);
      if (crc32(content) !== entry.crc) throw new Error(`Invalid ZIP entry CRC: ${path}`);
      return content;
    },
    async text(path) {
      return decodeText(await this.read(path));
    },
  };
};
