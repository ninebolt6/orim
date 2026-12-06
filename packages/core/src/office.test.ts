import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vite-plus/test";
import { parseOffice } from "./office";

const fixture = (path: string): Uint8Array => new Uint8Array(readFileSync(path));

const replaceMainType = (input: Uint8Array, mainPath: string, contentType: string): Uint8Array => {
  const archive = unzipSync(input);
  const typesPath = "[Content_Types].xml";
  const xml = strFromU8(archive[typesPath]!);
  const pattern = new RegExp(`(PartName="/${mainPath}" ContentType=")[^"]+`);
  const replaced = xml.replace(pattern, `$1${contentType}`);
  expect(replaced).not.toBe(xml);
  archive[typesPath] = strToU8(replaced);
  return zipSync(archive, { level: 0 });
};

const strictRootRelationship = (input: Uint8Array): Uint8Array => {
  const archive = unzipSync(input);
  const path = "_rels/.rels";
  archive[path] = strToU8(
    strFromU8(archive[path]!).replace(
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
      "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
    ),
  );
  return zipSync(archive, { level: 0 });
};

const prependCustomOfficeRelationship = (input: Uint8Array): Uint8Array => {
  const archive = unzipSync(input);
  const path = "_rels/.rels";
  const xml = strFromU8(archive[path]!);
  archive[path] = strToU8(
    xml.replace(
      /(<Relationships[^>]*>)/,
      '$1<Relationship Id="custom" Type="https://example.com/officeDocument" Target="missing.xml"/>',
    ),
  );
  return zipSync(archive, { level: 0 });
};

describe("parseOffice", () => {
  it("parses DOCX, XLSX and PPTX into a discriminated result", async () => {
    const docx = await parseOffice(fixture("fixtures/sample.docx"));
    if (docx.kind !== "docx") throw new Error("Expected DOCX result");
    expect(docx.document.sections.length).toBeGreaterThan(0);

    const xlsx = await parseOffice(fixture("fixtures/sample.xlsx"));
    if (xlsx.kind !== "xlsx") throw new Error("Expected XLSX result");
    expect(xlsx.workbook.sheets.length).toBeGreaterThan(0);

    const pptx = await parseOffice(fixture("fixtures/sample.pptx"));
    if (pptx.kind !== "pptx") throw new Error("Expected PPTX result");
    expect(pptx.presentation.width).toBeGreaterThan(0);
  });

  it("accepts macro-enabled, template and slideshow main-part variants", async () => {
    const variants = [
      {
        path: "fixtures/sample.docx",
        mainPath: "word/document.xml",
        contentType: "application/vnd.ms-word.document.macroEnabled.main+xml",
        kind: "docx",
      },
      {
        path: "fixtures/sample.xlsx",
        mainPath: "excel/book.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
        kind: "xlsx",
      },
      {
        path: "fixtures/sample.pptx",
        mainPath: "ppt/presentation.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
        kind: "pptx",
      },
    ] as const;

    for (const variant of variants) {
      const parsed = await parseOffice(
        replaceMainType(fixture(variant.path), variant.mainPath, variant.contentType),
      );
      expect(parsed.kind).toBe(variant.kind);
    }
  });

  it("matches main-part media types case-insensitively", async () => {
    const input = replaceMainType(
      fixture("fixtures/sample.docx"),
      "word/document.xml",
      "APPLICATION/VND.OPENXMLFORMATS-OFFICEDOCUMENT.WORDPROCESSINGML.DOCUMENT.MAIN+XML",
    );
    const parsed = await parseOffice(input);
    expect(parsed.kind).toBe("docx");
  });

  it("ignores custom relationships ending in officeDocument", async () => {
    const parsed = await parseOffice(
      prependCustomOfficeRelationship(fixture("fixtures/sample.docx")),
    );
    if (parsed.kind !== "docx") throw new Error("Expected DOCX result");
    expect(parsed.document.sections.length).toBeGreaterThan(0);
  });

  it("parses strict-namespace spreadsheets", async () => {
    const parsed = await parseOffice(fixture("packages/core/test/fixtures/strict.xlsx"));
    expect(parsed.kind).toBe("xlsx");
  });

  it("rejects strict Word and PowerPoint packages clearly", async () => {
    for (const path of ["fixtures/sample.docx", "fixtures/sample.pptx"]) {
      await expect(parseOffice(strictRootRelationship(fixture(path)))).rejects.toThrow(
        "Strict OOXML is supported only for spreadsheets",
      );
    }
  });

  it("rejects unsupported main-part content types", async () => {
    const input = replaceMainType(
      fixture("fixtures/sample.docx"),
      "word/document.xml",
      "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
    );
    await expect(parseOffice(input)).rejects.toThrow("Unsupported Office document content type");
  });

  it("rejects packages without an office document relationship", async () => {
    const input = zipSync(
      {
        "[Content_Types].xml": strToU8(
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        ),
        "_rels/.rels": strToU8(
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        ),
      },
      { level: 0 },
    );
    await expect(parseOffice(input)).rejects.toThrow("office document relationship not found");
  });
});
