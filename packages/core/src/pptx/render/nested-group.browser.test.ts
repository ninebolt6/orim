import { expect, it } from "vite-plus/test";
import type { GroupElement, SlideElement } from "../model";
import { renderPresentation } from "./presentation";
import "./styles.css";

const deepGroup = (depth: number): SlideElement => {
  const transform = {
    x: 0,
    y: 0,
    width: 100,
    height: 100,
    rotation: 0,
    flipH: false,
    flipV: false,
  };
  let element: SlideElement = {
    kind: "shape",
    id: "leaf",
    name: "Leaf",
    transform,
    geometry: { preset: "rect", adjust: {} },
  };
  for (let level = 0; level < depth; level++) {
    const group: GroupElement = {
      kind: "group",
      id: `group-${level}`,
      name: `Group ${level}`,
      transform,
      childBounds: { x: 0, y: 0, width: 100, height: 100 },
      children: [element],
    };
    element = group;
  }
  return element;
};

it("renders deeply nested groups without recursion", () => {
  const container = document.createElement("div");
  document.body.append(container);
  const depth = 5000;
  const rendered = renderPresentation(
    {
      width: 400,
      height: 300,
      slides: [{ number: 1, hidden: false, elements: [deepGroup(depth)] }],
      media: {},
    },
    container,
  );
  expect(container.querySelectorAll(".orim-pptx-group")).toHaveLength(depth);
  expect(container.querySelectorAll(".orim-pptx-shape")).toHaveLength(1);
  rendered.destroy();
  container.remove();
});
