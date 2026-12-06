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

describe("parseOffice", () => {
  it("parses DOCX, XLSX and PPTX into a discriminated result", async () => {
    const docx = await parseOffice(fixture("fixtures/sample.docx"));
    if (docx.type !== "docx") throw new Error("Expected DOCX result");
    expect(docx.model.sections.length).toBeGreaterThan(0);

    const xlsx = await parseOffice(fixture("fixtures/sample.xlsx"));
    if (xlsx.type !== "xlsx") throw new Error("Expected XLSX result");
    expect(xlsx.model.sheets.length).toBeGreaterThan(0);

    const pptx = await parseOffice(fixture("fixtures/sample.pptx"));
    if (pptx.type !== "pptx") throw new Error("Expected PPTX result");
    expect(pptx.model.width).toBeGreaterThan(0);
  });

  it("accepts macro-enabled, template and slideshow main-part variants", async () => {
    const variants = [
      {
        path: "fixtures/sample.docx",
        mainPath: "word/document.xml",
        contentType: "application/vnd.ms-word.document.macroEnabled.main+xml",
        type: "docx",
      },
      {
        path: "fixtures/sample.xlsx",
        mainPath: "excel/book.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
        type: "xlsx",
      },
      {
        path: "fixtures/sample.pptx",
        mainPath: "ppt/presentation.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
        type: "pptx",
      },
    ] as const;

    for (const variant of variants) {
      const parsed = await parseOffice(
        replaceMainType(fixture(variant.path), variant.mainPath, variant.contentType),
      );
      expect(parsed.type).toBe(variant.type);
    }
  });

  it("parses strict-namespace spreadsheets", async () => {
    const parsed = await parseOffice(fixture("packages/core/test/fixtures/strict.xlsx"));
    expect(parsed.type).toBe("xlsx");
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
