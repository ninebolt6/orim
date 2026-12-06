import { afterEach, expect, it, vi } from "vite-plus/test";
import type { DocxDocument } from "../model";
import { paginate } from "./paginate";

const rect = (bottom: number): DOMRect =>
  ({
    x: 0,
    y: 0,
    top: 0,
    left: 0,
    width: 100,
    height: bottom,
    right: 100,
    bottom,
    toJSON: () => ({}),
  }) as DOMRect;

afterEach(() => vi.restoreAllMocks());

it("paginates a table across many pages without recursion", () => {
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (
    this: HTMLElement,
  ) {
    if (this.classList.contains("orim-content")) return rect(10);
    if (this instanceof HTMLTableElement) return rect(this.rows.length * 20);
    if (this instanceof HTMLTableRowElement) return rect((this.sectionRowIndex + 1) * 20);
    return rect(0);
  });

  const rowCount = 500;
  const table = document.createElement("table");
  const body = document.createElement("tbody");
  for (let index = 0; index < rowCount; index++) body.append(document.createElement("tr"));
  table.append(body);
  const doc: DocxDocument = {
    sections: [
      {
        properties: {
          width: 100,
          height: 10,
          orientation: "portrait",
          margins: { top: 0, right: 0, bottom: 0, left: 0, header: 0, footer: 0 },
        },
        blocks: [{ type: "table", rows: [], widths: [] }],
      },
    ],
    comments: [],
    imageParts: {},
  };
  const root = document.createElement("div");

  // Leave only enough stack for ordinary DOM work so recursive pagination overflows quickly.
  const measureStack = (depth: number): number => {
    try {
      return measureStack(depth + 1);
    } catch {
      return depth;
    }
  };
  const withReducedStack = <T>(remaining: number, run: () => T): T =>
    remaining ? withReducedStack(remaining - 1, run) : run();
  const pages = withReducedStack(measureStack(0) - 500, () =>
    paginate(root, doc, "markup", () => table, false, []),
  );

  expect(pages).toHaveLength(rowCount);
  expect(root.querySelectorAll("tr")).toHaveLength(rowCount);
});
