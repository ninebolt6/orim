import { expect, it } from "vite-plus/test";
import type { Block, Table } from "../model";
import { createObjectUrls } from "../../common/media";
import type { RenderContext } from "./context";
import { renderParagraph } from "./paragraph";
import { renderTable } from "./table";

const context = (): RenderContext => ({
  doc: { sections: [], comments: [], imageParts: {} },
  comments: false,
  changes: "markup",
  objectUrls: createObjectUrls(),
  colors: new Map(),
  fields: [],
  commentAnchors: new Map(),
  commentBalloons: new Map(),
  commentReferences: new Map(),
});

const deepTable = (depth: number): Table => {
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
  return block as Table;
};

it("renders deeply nested tables without recursive DOM construction", () => {
  const depth = 2000;
  const renderAny = (block: Block, renderContext: RenderContext): HTMLElement =>
    block.type === "paragraph"
      ? renderParagraph(block, renderContext)
      : renderTable(block, renderContext, renderAny);
  const root = renderTable(deepTable(depth), context(), renderAny);

  let tables = 0;
  let sawText = false;
  const pending: Node[] = [root];
  while (pending.length) {
    const node = pending.pop()!;
    if (node instanceof Element) {
      if (node.localName === "table") tables++;
      if (node.localName === "p" && node.textContent?.includes("deep table render")) sawText = true;
    }
    for (let index = node.childNodes.length - 1; index >= 0; index--)
      pending.push(node.childNodes[index]!);
  }
  expect(tables).toBe(depth);
  expect(sawText).toBe(true);
});
