import { openZip, type ZipArchive } from "./zip";
import { attr, descendants } from "../common/xml";
import type { MediaPart } from "../common/media";
import type { OfficeSource } from "../source";

export type PackageInput = OfficeSource;

export interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

export interface OpcPackage {
  zip: ZipArchive;
  xml(path: string): Promise<Document>;
  bytes(path: string): Promise<Uint8Array>;
  relationships(path: string): Promise<ReadonlyMap<string, Relationship>>;
  resolve(source: string, target: string): string;
  mime(path: string): Promise<string>;
}

const officeRelationshipPrefixes = [
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
  "http://purl.oclc.org/ooxml/officeDocument/relationships/",
];

export const findRelationship = (
  relationships: ReadonlyMap<string, Relationship>,
  type: string,
): Relationship | undefined => {
  for (const relationship of relationships.values())
    if (
      !relationship.external &&
      officeRelationshipPrefixes.some((prefix) => relationship.type === `${prefix}${type}`)
    )
      return relationship;
  return undefined;
};

const normalize = (path: string): string => {
  const parts: string[] = [];
  for (const part of path.split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") parts.pop();
    else parts.push(part);
  }
  return parts.join("/");
};

const hasParserError = (doc: Document): boolean => {
  const walker = doc.createTreeWalker(doc, NodeFilter.SHOW_ELEMENT);
  for (let node = walker.nextNode(); node; node = walker.nextNode())
    if ((node as Element).localName === "parsererror") return true;
  return false;
};

const asciiLowercase = (value: string): string =>
  value.replace(/[A-Z]/g, (letter) => letter.toLowerCase());

type PartNameNode = {
  path?: string;
  children: Map<string, PartNameNode>;
};

const partNameNode = (): PartNameNode => ({ children: new Map() });

const rejectInvalidPartNames = (zip: ZipArchive): void => {
  const entries = zip.paths().map((path) => ({
    path,
    segments: asciiLowercase(path).split("/"),
  }));
  const root = partNameNode();
  for (const { path, segments } of entries) {
    let node = root;
    for (const segment of segments) {
      let child = node.children.get(segment);
      if (!child) {
        child = partNameNode();
        node.children.set(segment, child);
      }
      node = child;
    }
    if (node.path !== undefined) throw new Error(`Invalid OPC duplicate part name: ${node.path}`);
    node.path = path;
  }
  for (const { path, segments } of entries) {
    let node = root;
    for (let index = 0; index < segments.length - 1; index++) {
      node = node.children.get(segments[index]!)!;
      if (node.path !== undefined) throw new Error(`Invalid OPC derived part name: ${path}`);
    }
  }
};

export const openOpc = (input: ArrayBuffer | Uint8Array): OpcPackage => {
  const zip = openZip(input);
  rejectInvalidPartNames(zip);
  const xml = async (path: string): Promise<Document> => {
    const doc = new DOMParser().parseFromString(
      (await zip.text(normalize(path))).replace(/^<\?xml[^]*?\?>/, ""),
      "application/xml",
    );
    if (doc.doctype || hasParserError(doc)) throw new Error(`Invalid XML part: ${path}`);
    return doc;
  };
  const relCache = new Map<string, Promise<ReadonlyMap<string, Relationship>>>();
  const contentTypes = new Map<string, string>();
  const typesPath = "[Content_Types].xml";
  let types: Promise<void> | undefined;

  const relPath = (source: string): string => {
    const normalized = normalize(source);
    if (!normalized) return "_rels/.rels";
    const path = normalized.split("/");
    const file = path.pop() ?? "";
    return [...path, "_rels", `${file}.rels`].join("/");
  };

  return {
    zip,
    async bytes(path) {
      return zip.read(normalize(path));
    },
    xml,
    resolve(source, target) {
      if (target.startsWith("/")) return normalize(target);
      const base = source.split("/").slice(0, -1).join("/");
      return normalize(`${base}/${target}`);
    },
    relationships(source) {
      let pending = relCache.get(source);
      if (!pending) {
        pending = (async () => {
          const out = new Map<string, Relationship>();
          const path = relPath(source);
          if (!zip.has(path)) return out;
          const doc = await this.xml(path);
          for (const rel of descendants(doc, "Relationship")) {
            const id = attr(rel, "Id");
            const type = attr(rel, "Type");
            const target = attr(rel, "Target");
            if (id && type && target) {
              out.set(id, {
                id,
                type,
                target,
                external: attr(rel, "TargetMode") === "External",
              });
            }
          }
          return out;
        })();
        relCache.set(source, pending);
      }
      return pending;
    },
    async mime(path) {
      await (types ??= zip.has(typesPath)
        ? xml(typesPath).then((doc) => {
            for (const node of descendants(doc, "Default")) {
              const ext = attr(node, "Extension");
              const type = attr(node, "ContentType");
              if (ext && type) contentTypes.set(`.${ext.toLowerCase()}`, type);
            }
            for (const node of descendants(doc, "Override")) {
              const part = attr(node, "PartName");
              const type = attr(node, "ContentType");
              if (part && type) contentTypes.set(normalize(part), type);
            }
          })
        : Promise.resolve());
      return (
        contentTypes.get(normalize(path)) ??
        contentTypes.get(path.slice(path.lastIndexOf(".")).toLowerCase()) ??
        "application/octet-stream"
      );
    },
  };
};

export const loadOpc = async (input: PackageInput): Promise<OpcPackage> => {
  return openOpc(
    typeof Blob !== "undefined" && input instanceof Blob
      ? await input.arrayBuffer()
      : (input as ArrayBuffer | Uint8Array),
  );
};

export const readMedia = async (
  opc: OpcPackage,
  paths: Iterable<string>,
): Promise<Readonly<Record<string, MediaPart>>> => {
  const entries: [string, MediaPart][] = [];
  await Promise.all(
    [...new Set(paths)].map(async (path) => {
      try {
        const [bytes, mime] = await Promise.all([opc.bytes(path), opc.mime(path)]);
        entries.push([path, { bytes, mime }]);
      } catch {}
    }),
  );
  return Object.fromEntries(entries);
};

/** Resolves the first internal part related to `source` by relationship `type`. */
export const relatedPart = async (
  opc: OpcPackage,
  source: string,
  type: string,
): Promise<string | undefined> => {
  const relationship = findRelationship(await opc.relationships(source), type);
  return relationship && opc.resolve(source, relationship.target);
};

export const optionalXml = async (
  opc: OpcPackage,
  path: string | undefined,
): Promise<Document | undefined> => {
  return path && opc.zip.has(path) ? opc.xml(path) : undefined;
};
