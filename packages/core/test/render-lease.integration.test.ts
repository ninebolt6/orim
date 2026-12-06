import { describe, expect, it } from "vite-plus/test";
import { renderDocument } from "../src/docx/render/document";
import { renderPresentation } from "../src/pptx/render/presentation";
import { renderWorkbook } from "../src/xlsx/render/workbook";
import { renderWorksheet } from "../src/xlsx/render/worksheet";
import type { DocxDocument } from "../src/docx/model";
import type { PptxPresentation } from "../src/pptx/model";
import type { XlsxWorkbook } from "../src/xlsx/model";

const docx: DocxDocument = {
  sections: [
    {
      properties: {
        width: 595,
        height: 842,
        orientation: "portrait",
        margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
      },
      blocks: [],
    },
  ],
  comments: [],
  imageParts: {},
};

const xlsx: XlsxWorkbook = {
  activeSheet: 0,
  date1904: false,
  sheets: [
    {
      name: "Sheet",
      state: "visible",
      rows: [],
      columns: [],
      merges: [],
      hyperlinks: [],
      defaultColumnWidth: 70,
      defaultRowHeight: 15,
      frozen: { rows: 0, columns: 0 },
      showGridLines: true,
      showHeaders: true,
    },
  ],
};

const pptx: PptxPresentation = {
  width: 400,
  height: 300,
  slides: [],
  media: {},
};

const foreign = (className: string, text: string): HTMLSpanElement => {
  const element = document.createElement("span");
  element.className = className;
  element.append(document.createTextNode(text));
  return element;
};

describe("renderer host ownership", () => {
  const renderers: ReadonlyArray<{
    name: string;
    root: string;
    render: (container: HTMLElement) => { destroy(): void };
  }> = [
    {
      name: "DOCX document",
      root: ".orim-root",
      render: (container) => renderDocument(docx, container),
    },
    {
      name: "XLSX workbook",
      root: ".orim-xlsx-book",
      render: (container) => renderWorkbook(xlsx, container),
    },
    {
      name: "XLSX worksheet",
      root: ".orim-xlsx",
      render: (container) => renderWorksheet(xlsx, 0, container),
    },
    {
      name: "PPTX presentation",
      root: ".orim-pptx",
      render: (container) => renderPresentation(pptx, container),
    },
  ];

  for (const { name, root, render } of renderers) {
    it(`keeps foreign siblings when rendering and destroying a ${name}`, () => {
      const container = document.createElement("div");
      const before = foreign("foreign-before", "before");
      const after = foreign("foreign-after", "after");
      container.append(before);

      const rendered = render(container);
      container.append(after);

      const renderedRoot = container.querySelector(root);
      expect(renderedRoot).not.toBeNull();
      expect(Array.from(container.children)).toEqual([before, renderedRoot, after]);
      rendered.destroy();
      expect(Array.from(container.children)).toEqual([before, after]);
    });
  }

  it("cancels a previous render in the same host without removing foreign siblings", () => {
    const container = document.createElement("div");
    const before = foreign("foreign-before", "before");
    const after = foreign("foreign-after", "after");
    container.append(before);

    const renderedDocx = renderDocument(docx, container);
    container.append(after);
    expect(container.querySelector(".orim-root")).not.toBeNull();

    const renderedXlsx = renderWorksheet(xlsx, 0, container);
    expect(container.querySelector(".orim-root")).toBeNull();
    expect(container.querySelector(".orim-xlsx")).not.toBeNull();
    expect(container.contains(before)).toBe(true);
    expect(container.contains(after)).toBe(true);

    const renderedPptx = renderPresentation(pptx, container);
    expect(container.querySelector(".orim-xlsx")).toBeNull();
    expect(container.querySelector(".orim-pptx")).not.toBeNull();
    expect(container.contains(before)).toBe(true);
    expect(container.contains(after)).toBe(true);

    const nextDocx = renderDocument(docx, container);
    expect(container.querySelector(".orim-pptx")).toBeNull();
    expect(container.querySelector(".orim-root")).not.toBeNull();
    expect(container.contains(before)).toBe(true);
    expect(container.contains(after)).toBe(true);

    renderedDocx.destroy();
    renderedXlsx.destroy();
    renderedPptx.destroy();
    nextDocx.destroy();
    expect(Array.from(container.children)).toEqual([before, after]);
  });
});
