import { describe, expect, it } from "vite-plus/test";
import { zipSync } from "fflate";
import { openOpc } from "../../opc/package";
import { shape } from "../../../test/pptx";
import { xmlRoot } from "../../../test/xml";
import type { GroupElement, SlideElement } from "../model";
import type { ShapeContext } from "./context";
import { parseTree, type TreeOptions } from "./shapes";

const PML = "http://schemas.openxmlformats.org/presentationml/2006/main";
const DML = "http://schemas.openxmlformats.org/drawingml/2006/main";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const xfrm: readonly [number, number, number, number] = [0, 0, 12700, 12700];

const context: ShapeContext = {
  scheme: () => undefined,
  fonts: {},
  formats: { fills: [], lines: [], backgrounds: [] },
  slideNumber: 1,
  defaultText: [],
  tableStyles: new Map(),
  slidePaths: new Map(),
  part: { opc: openOpc(zipSync({})), path: "ppt/slides/slide1.xml", rels: new Map() },
};

const options: TreeOptions = {
  template: false,
  inherit: () => ({ sources: [] }),
  defaultText: [],
};

const spTree = (content: string): Element =>
  xmlRoot(
    `<p:spTree xmlns:p="${PML}" xmlns:a="${DML}" xmlns:mc="${MC}"><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${content}</p:spTree>`,
  );

const group = (id: number, name: string, content: string): string =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/><a:chOff x="0" y="0"/><a:chExt cx="12700" cy="12700"/></a:xfrm></p:grpSpPr>` +
  `${content}</p:grpSp>`;

const alternate = (choice: string, fallback = ""): string =>
  `<mc:AlternateContent><mc:Choice Requires="p">${choice}</mc:Choice>${fallback ? `<mc:Fallback>${fallback}</mc:Fallback>` : ""}</mc:AlternateContent>`;

const labels = (elements: readonly SlideElement[]): string[] =>
  elements.map((element) => `${element.kind}:${element.name}`);

describe("parseTree traversal characterization", () => {
  it("preserves depth-first document order across nested group siblings", () => {
    const parsed = parseTree(
      spTree(
        shape({ id: 2, name: "before", xfrm }) +
          group(
            3,
            "outer",
            shape({ id: 4, name: "outer-first", xfrm }) +
              group(5, "inner", shape({ id: 6, name: "inner", xfrm })) +
              shape({ id: 7, name: "outer-last", xfrm }),
          ) +
          shape({ id: 8, name: "after", xfrm }),
      ),
      context,
      options,
    );

    expect(labels(parsed)).toEqual(["shape:before", "group:outer", "shape:after"]);
    const outer = parsed[1] as GroupElement;
    expect(labels(outer.children)).toEqual([
      "shape:outer-first",
      "group:inner",
      "shape:outer-last",
    ]);
    const inner = outer.children[1] as GroupElement;
    expect(labels(inner.children)).toEqual(["shape:inner"]);
  });

  it("expands AlternateContent groups in place inside their containing group", () => {
    const parsed = parseTree(
      spTree(
        group(
          2,
          "outer",
          shape({ id: 3, name: "before-choice", xfrm }) +
            alternate(
              shape({ id: 4, name: "from-choice", xfrm }) +
                group(5, "choice-group", shape({ id: 6, name: "inside-choice-group", xfrm })),
            ) +
            shape({ id: 7, name: "after-choice", xfrm }),
        ),
      ),
      context,
      options,
    );

    expect(labels(parsed)).toEqual(["group:outer"]);
    const outer = parsed[0] as GroupElement;
    expect(labels(outer.children)).toEqual([
      "shape:before-choice",
      "shape:from-choice",
      "group:choice-group",
      "shape:after-choice",
    ]);
    const choiceGroup = outer.children[2] as GroupElement;
    expect(labels(choiceGroup.children)).toEqual(["shape:inside-choice-group"]);
  });

  it("prefers Fallback over Choice in AlternateContent", () => {
    const parsed = parseTree(
      spTree(
        alternate(
          shape({ id: 2, name: "from-choice", xfrm }),
          shape({ id: 3, name: "from-fallback", xfrm }),
        ),
      ),
      context,
      options,
    );

    expect(labels(parsed)).toEqual(["shape:from-fallback"]);
  });
});
