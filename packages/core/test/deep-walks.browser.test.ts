import { describe, expect, it } from "vite-plus/test";
import { parseOffice } from "../src/office";
import { buildDocx } from "./docx";
import { buildPptx, shape } from "./pptx";

const deepGroupShapes = (depth: number): string => {
  const xfrm =
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm>';
  const open =
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm}</p:grpSpPr>`.repeat(
      depth,
    );
  return `${open}${shape({ id: 5000, xfrm: [0, 0, 914400, 914400] })}${"</p:grpSp>".repeat(depth)}`;
};

describe("deep OOXML parser walks in Chromium", () => {
  it("parses a browser-parsable PPTX with 2,500 nested groups", async () => {
    const depth = 2500;
    const result = await parseOffice(buildPptx({ slides: [{ shapes: deepGroupShapes(depth) }] }));
    if (result.kind !== "pptx") throw new Error("Expected PPTX result");

    let element = result.presentation.slides[0]?.elements[0];
    for (let level = 0; level < depth; level++) {
      if (element?.kind !== "group") throw new Error(`Expected group at level ${level}`);
      element = element.children[0];
    }
    expect(element?.kind).toBe("shape");
  });

  it("parses browser-parsable DOCX inline content nested 2,400 levels deep", async () => {
    const depth = 2400;
    const open = "<w:smartTag>".repeat(depth);
    const close = "</w:smartTag>".repeat(depth);
    const result = await parseOffice(
      buildDocx({
        document: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${open}<w:r><w:t>deep</w:t></w:r>${close}</w:p><w:sectPr/></w:body></w:document>`,
      }),
    );
    if (result.kind !== "docx") throw new Error("Expected DOCX result");

    expect(result.document.sections[0]?.blocks[0]).toMatchObject({
      type: "paragraph",
      runs: [{ type: "text", text: "deep" }],
    });
  });

  it("parses a browser-parsable DOCX with 1,500 nested tables", async () => {
    const depth = 1500;
    const open = "<w:tbl><w:tr><w:tc>".repeat(depth);
    const close = "</w:tc></w:tr></w:tbl>".repeat(depth);
    const result = await parseOffice(
      buildDocx({
        document: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${open}<w:p><w:r><w:t>deep table</w:t></w:r></w:p>${close}<w:sectPr/></w:body></w:document>`,
      }),
    );
    if (result.kind !== "docx") throw new Error("Expected DOCX result");

    let block = result.document.sections[0]?.blocks[0];
    for (let level = 0; level < depth; level++) {
      if (block?.type !== "table") throw new Error(`Expected table at level ${level}`);
      block = block.rows[0]?.cells[0]?.blocks[0];
    }
    expect(block).toMatchObject({
      type: "paragraph",
      runs: [{ type: "text", text: "deep table" }],
    });
  });
});
