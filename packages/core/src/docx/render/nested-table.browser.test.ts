import { expect, it } from "vite-plus/test";
import type { Block, DocxDocument } from "../model";
import { renderDocument } from "./document";
import "./styles.css";

const deepTableDocument = (depth: number): DocxDocument => {
  let block: Block = {
    type: "paragraph",
    properties: {},
    runs: [{ type: "text", text: "deep table render" }],
  };
  for (let level = 0; level < depth; level++) {
    block = {
      type: "table",
      widths: [],
      rows: [
        {
          cells: [{ gridSpan: 1, rowSpan: 1, blocks: [block] }],
        },
      ],
    };
  }
  return {
    sections: [
      {
        properties: {
          width: 595,
          height: 842,
          orientation: "portrait",
          margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
        },
        blocks: [block],
      },
    ],
    comments: [],
    imageParts: {},
  };
};

it("renders deeply nested tables without recursion", () => {
  const container = document.createElement("div");
  document.body.append(container);
  let rendered: ReturnType<typeof renderDocument> | undefined;
  try {
    rendered = renderDocument(deepTableDocument(800), container, { comments: false, zoom: 1 });
    expect(container.querySelectorAll(".orim-table")).toHaveLength(800);
    expect(container.textContent).toContain("deep table render");
  } finally {
    rendered?.destroy();
    container.remove();
  }
});
