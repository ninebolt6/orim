import { afterEach, describe, expect, it, vi } from "vite-plus/test";
import { StrictMode } from "react";
import { cleanup, render } from "@testing-library/react";
import * as core from "@orim/core/docx";
import { DocxViewer } from "./DocxViewer";
import type { DocxDocument, RenderedDocument } from "@orim/core/docx";

const createDocumentModel = (text: string): DocxDocument => {
  return {
    sections: [
      {
        properties: {
          width: 595,
          height: 842,
          orientation: "portrait",
          margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
        },
        blocks: [
          {
            type: "paragraph",
            properties: {},
            runs: [{ type: "text", text }],
          },
        ],
      },
    ],
    comments: [],
    imageParts: {},
  };
};

describe("DocxViewer", () => {
  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("updates changed view options without recreating the renderer", () => {
    const model = createDocumentModel("React viewer");
    const renderDocument = vi.spyOn(core, "renderDocument");
    const view = render(<DocxViewer document={model} changes="markup" comments />);
    const previous = renderDocument.mock.results[0].value as RenderedDocument;
    const update = vi.spyOn(previous, "update");
    const destroy = vi.spyOn(previous, "destroy");

    view.rerender(
      <DocxViewer document={model} changes="final" comments={false} zoom="fit-width" />,
    );

    expect(renderDocument).toHaveBeenCalledOnce();
    expect(update).toHaveBeenCalledWith({ changes: "final", comments: false });
    expect(destroy).not.toHaveBeenCalled();
    expect(view.container.querySelector(".orim-root")?.classList.contains("orim-final")).toBe(true);
  });

  it("recreates the renderer when mount-time-only zoom changes", () => {
    const model = createDocumentModel("Zoom changing viewer");
    const renderDocument = vi.spyOn(core, "renderDocument");
    const view = render(<DocxViewer document={model} zoom="fit-width" />);
    const previous = renderDocument.mock.results[0].value as RenderedDocument;
    const destroy = vi.spyOn(previous, "destroy");

    view.rerender(<DocxViewer document={model} zoom={1.25} />);

    expect(renderDocument).toHaveBeenCalledTimes(2);
    expect(renderDocument.mock.calls[1][2]).toEqual({
      changes: "markup",
      comments: true,
      zoom: 1.25,
    });
    expect(destroy).toHaveBeenCalledOnce();
  });

  it("passes fixed numeric zoom to the renderer", () => {
    const renderDocument = vi.spyOn(core, "renderDocument");
    render(<DocxViewer document={createDocumentModel("Zoomed viewer")} zoom={1.25} />);

    expect(renderDocument.mock.calls[0][2]).toEqual({
      changes: "markup",
      comments: true,
      zoom: 1.25,
    });
  });

  it("renders into a dedicated inner mount and preserves children across rerenders", () => {
    const model = createDocumentModel("Mounted viewer");
    const view = render(
      <DocxViewer document={model} changes="markup">
        <span>Companion content</span>
      </DocxViewer>,
    );

    expect(view.container.querySelector(".orim-docx-mount > .orim-root")).not.toBeNull();
    expect(view.getByText("Companion content")).not.toBeNull();

    view.rerender(
      <DocxViewer document={model} changes="final">
        <span>Companion content</span>
      </DocxViewer>,
    );

    expect(view.container.querySelector(".orim-docx-mount > .orim-root")).not.toBeNull();
    expect(view.getByText("Companion content")).not.toBeNull();
  });

  it("replaces rendered pages when the document changes", () => {
    const renderDocument = vi.spyOn(core, "renderDocument");
    const firstModel = createDocumentModel("Previous document");
    const nextModel = createDocumentModel("Latest document");
    const view = render(<DocxViewer document={firstModel} />);
    const previous = renderDocument.mock.results[0].value as RenderedDocument;
    const destroy = vi.spyOn(previous, "destroy");

    view.rerender(<DocxViewer document={nextModel} />);

    expect(destroy).toHaveBeenCalledOnce();
    expect(view.container.textContent).toContain("Latest document");
    expect(view.container.textContent).not.toContain("Previous document");
    expect(view.container.querySelectorAll(".orim-root")).toHaveLength(1);
  });

  it("empties its inner mount when the document becomes null", () => {
    const view = render(<DocxViewer document={createDocumentModel("Remove me")} />);
    const mount = view.container.querySelector(".orim-docx-mount") as HTMLElement;
    expect(mount.childElementCount).toBe(1);

    view.rerender(<DocxViewer document={null} />);

    expect(mount.childElementCount).toBe(0);
  });

  it("destroys the rendered document and empties its container on unmount", () => {
    const renderDocument = vi.spyOn(core, "renderDocument");
    const view = render(<DocxViewer document={createDocumentModel("Unmount me")} />);
    const rendered = renderDocument.mock.results[0].value as RenderedDocument;
    const destroy = vi.spyOn(rendered, "destroy");
    const mount = view.container.querySelector(".orim-docx-mount") as HTMLElement;

    view.unmount();

    expect(destroy).toHaveBeenCalledOnce();
    expect(mount.childElementCount).toBe(0);
    expect(view.container.childElementCount).toBe(0);
  });

  it("leaves exactly one rendered root under StrictMode", () => {
    const view = render(
      <StrictMode>
        <DocxViewer document={createDocumentModel("Strict mode")} />
      </StrictMode>,
    );
    expect(view.container.querySelectorAll(".orim-root")).toHaveLength(1);
  });
});
