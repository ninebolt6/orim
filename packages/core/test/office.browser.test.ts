import { describe, expect, it } from "vite-plus/test";
import { parseOffice } from "../src/office";
import docxUrl from "../../../fixtures/sample.docx?url";
import xlsxUrl from "../../../fixtures/sample.xlsx?url";
import pptxUrl from "../../../fixtures/sample.pptx?url";

const blob = async (url: string): Promise<Blob> => (await fetch(url)).blob();

describe("parseOffice in Chromium", () => {
  it("parses real sample packages into discriminated models", async () => {
    const docx = await parseOffice(await blob(docxUrl));
    if (docx.kind !== "docx") throw new Error("Expected DOCX result");
    expect(docx.document.sections.length).toBeGreaterThan(0);

    const xlsx = await parseOffice(await blob(xlsxUrl));
    if (xlsx.kind !== "xlsx") throw new Error("Expected XLSX result");
    expect(xlsx.workbook.sheets.length).toBeGreaterThan(0);

    const pptx = await parseOffice(await blob(pptxUrl));
    if (pptx.kind !== "pptx") throw new Error("Expected PPTX result");
    expect(pptx.presentation.slides.length).toBeGreaterThan(0);
  });
});
