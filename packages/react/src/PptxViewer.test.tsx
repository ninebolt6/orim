import { afterEach, describe, expect, it, vi } from "vite-plus/test";
import { cleanup, render } from "@testing-library/react";
import * as core from "@orim/core/pptx";
import { PptxViewer } from "./PptxViewer";
import type { PptxPresentation, RenderedPresentation } from "@orim/core/pptx";

const presentation: PptxPresentation = {
  width: 400,
  height: 300,
  slides: [
    { number: 1, hidden: false, elements: [] },
    { number: 2, hidden: true, elements: [] },
  ],
  media: {},
};

describe("PptxViewer", () => {
  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("renders into a dedicated inner mount and preserves children across rerenders", () => {
    const renderPresentation = vi.spyOn(core, "renderPresentation");
    const view = render(
      <PptxViewer presentation={presentation} hiddenSlides={false}>
        <span>Companion content</span>
      </PptxViewer>,
    );
    const first = renderPresentation.mock.results[0].value as RenderedPresentation;
    const update = vi.spyOn(first, "update");
    const destroy = vi.spyOn(first, "destroy");

    expect(view.container.querySelector(".orim-pptx-mount > .orim-pptx")).not.toBeNull();
    expect(view.container.querySelectorAll(".orim-pptx-slide")).toHaveLength(1);
    expect(view.getByText("Companion content")).not.toBeNull();

    view.rerender(
      <PptxViewer presentation={presentation} hiddenSlides>
        <span>Companion content</span>
      </PptxViewer>,
    );

    expect(renderPresentation).toHaveBeenCalledOnce();
    expect(update).toHaveBeenCalledWith({ hiddenSlides: true });
    expect(destroy).not.toHaveBeenCalled();
    expect(view.container.querySelectorAll(".orim-pptx-slide")).toHaveLength(2);
    expect(view.container.querySelector(".orim-pptx-mount > .orim-pptx")).not.toBeNull();
    expect(view.getByText("Companion content")).not.toBeNull();
  });

  it("empties its inner mount when the presentation becomes null or unmounts", () => {
    const view = render(<PptxViewer presentation={presentation} />);
    const mount = view.container.querySelector(".orim-pptx-mount") as HTMLElement;
    expect(mount.childElementCount).toBe(1);

    view.rerender(<PptxViewer presentation={null} />);
    expect(mount.childElementCount).toBe(0);

    view.rerender(<PptxViewer presentation={presentation} />);
    expect(mount.childElementCount).toBe(1);
    view.unmount();
    expect(mount.childElementCount).toBe(0);
  });
});
