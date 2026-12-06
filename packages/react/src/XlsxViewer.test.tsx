import { afterEach, describe, expect, it, vi } from "vite-plus/test";
import { StrictMode } from "react";
import { cleanup, fireEvent, render } from "@testing-library/react";
import * as core from "@orim/core/xlsx";
import { XlsxViewer } from "./XlsxViewer";
import type { XlsxWorkbook } from "@orim/core/xlsx";

const workbook: XlsxWorkbook = {
  activeSheet: 0,
  date1904: false,
  sheets: [
    {
      name: "Summary",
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
    {
      name: "Hidden",
      state: "hidden",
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
    {
      name: "Data",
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

describe("XlsxViewer", () => {
  it("shows an empty notice for zero sheets and all-hidden sheets, including replacements", () => {
    const view = render(<XlsxViewer workbook={workbook} />);
    for (const sheets of [
      [],
      workbook.sheets.map((sheet) => ({ ...sheet, state: "hidden" as const })),
    ]) {
      view.rerender(<XlsxViewer workbook={{ ...workbook, sheets }} />);
      expect(view.container.querySelector(".orim-xlsx-sheet > .orim-xlsx-note")?.textContent).toBe(
        "No visible worksheets.",
      );
      expect(view.queryAllByRole("tab")).toHaveLength(0);
      view.rerender(<XlsxViewer workbook={workbook} />);
      expect(view.container.querySelector(".orim-xlsx-note")).toBeNull();
      expect(view.container.querySelector(".orim-xlsx-grid")).not.toBeNull();
    }
  });

  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("renders only visible tabs and switches the rendered worksheet", () => {
    const onSheetChange = vi.fn();
    const view = render(<XlsxViewer workbook={workbook} onSheetChange={onSheetChange} />);
    expect(view.getAllByRole("tab").map((tab) => tab.textContent)).toEqual(["Summary", "Data"]);
    expect(view.container.querySelector(".orim-xlsx-grid")).not.toBeNull();
    fireEvent.click(view.getByRole("tab", { name: "Data" }));
    expect(onSheetChange).toHaveBeenCalledWith(2);
    expect(view.getByRole("tab", { name: "Data" }).getAttribute("aria-selected")).toBe("true");
  });

  it("preserves children when switching worksheets", () => {
    const view = render(
      <XlsxViewer workbook={workbook}>
        <span>Companion content</span>
      </XlsxViewer>,
    );

    fireEvent.click(view.getByRole("tab", { name: "Data" }));

    expect(view.container.querySelector(".orim-xlsx-sheet > .orim-xlsx")).not.toBeNull();
    expect(view.getByText("Companion content")).not.toBeNull();
  });

  it("uses controlled selection and destroys the previous worksheet", () => {
    const spy = vi.spyOn(core, "renderWorksheet");
    const view = render(<XlsxViewer workbook={workbook} sheetIndex={0} />);
    const first = spy.mock.results[0]!.value;
    const destroy = vi.spyOn(first, "destroy");
    view.rerender(<XlsxViewer workbook={workbook} sheetIndex={2} />);
    expect(destroy).toHaveBeenCalledOnce();
    expect(spy.mock.calls.map(([, sheet]) => sheet)).toEqual([0, 2]);
    expect(view.getByRole("tab", { name: "Data" }).getAttribute("aria-selected")).toBe("true");
  });

  it("does not switch controlled selection on tab click until the prop changes", () => {
    const onSheetChange = vi.fn();
    const view = render(
      <XlsxViewer workbook={workbook} sheetIndex={0} onSheetChange={onSheetChange} />,
    );

    fireEvent.click(view.getByRole("tab", { name: "Data" }));

    expect(onSheetChange).toHaveBeenCalledWith(2);
    expect(view.getByRole("tab", { name: "Summary" }).getAttribute("aria-selected")).toBe("true");
    view.rerender(<XlsxViewer workbook={workbook} sheetIndex={2} onSheetChange={onSheetChange} />);
    expect(view.getByRole("tab", { name: "Data" }).getAttribute("aria-selected")).toBe("true");
  });

  it("uses defaultSheetIndex only as the initial uncontrolled selection", () => {
    const view = render(<XlsxViewer workbook={workbook} defaultSheetIndex={2} />);
    expect(view.getByRole("tab", { name: "Data" }).getAttribute("aria-selected")).toBe("true");

    view.rerender(<XlsxViewer workbook={workbook} defaultSheetIndex={0} />);
    expect(view.getByRole("tab", { name: "Data" }).getAttribute("aria-selected")).toBe("true");

    fireEvent.click(view.getByRole("tab", { name: "Summary" }));
    expect(view.getByRole("tab", { name: "Summary" }).getAttribute("aria-selected")).toBe("true");
  });

  it("falls back to the first visible sheet when the active sheet is hidden", () => {
    const hiddenActive = { ...workbook, activeSheet: 1 };
    const view = render(<XlsxViewer workbook={hiddenActive} />);

    expect(view.getByRole("tab", { name: "Summary" }).getAttribute("aria-selected")).toBe("true");
  });

  it("applies defaultSheetIndex when a replacement workbook is first shown", () => {
    const view = render(<XlsxViewer workbook={workbook} defaultSheetIndex={2} />);
    const replacement = { ...workbook, activeSheet: 0 };

    view.rerender(<XlsxViewer workbook={replacement} defaultSheetIndex={2} />);

    expect(view.getByRole("tab", { name: "Data" }).getAttribute("aria-selected")).toBe("true");
  });

  it("rejects hidden and invalid explicit sheet indexes", () => {
    for (const sheetIndex of [1, 3, -1, 0.5, Number.NaN]) {
      expect(() => render(<XlsxViewer workbook={workbook} sheetIndex={sheetIndex} />)).toThrow(
        RangeError,
      );
      cleanup();
    }
    expect(() => render(<XlsxViewer workbook={workbook} defaultSheetIndex={1} />)).toThrow(
      RangeError,
    );
  });

  it("rejects simultaneous controlled and uncontrolled initial selection props", () => {
    expect(() =>
      render(<XlsxViewer workbook={workbook} sheetIndex={0} defaultSheetIndex={2} />),
    ).toThrow(TypeError);
  });

  it("does not render a missing workbook and cleans up on unmount", () => {
    const spy = vi.spyOn(core, "renderWorksheet");
    const view = render(<XlsxViewer workbook={null} />);
    expect(spy).not.toHaveBeenCalled();
    view.rerender(<XlsxViewer workbook={workbook} />);
    const rendered = spy.mock.results[0]!.value;
    const destroy = vi.spyOn(rendered, "destroy");
    view.unmount();
    expect(destroy).toHaveBeenCalledOnce();
  });

  it("resets uncontrolled selection to a replacement workbook's active sheet", () => {
    const view = render(<XlsxViewer workbook={workbook} />);
    fireEvent.click(view.getByRole("tab", { name: "Data" }));
    const replacement = { ...workbook, activeSheet: 0 };
    view.rerender(<XlsxViewer workbook={replacement} />);
    expect(view.getByRole("tab", { name: "Summary" }).getAttribute("aria-selected")).toBe("true");
  });

  it("keeps one grid under React StrictMode", () => {
    const view = render(
      <StrictMode>
        <XlsxViewer workbook={workbook} />
      </StrictMode>,
    );
    expect(view.container.querySelectorAll(".orim-xlsx-grid")).toHaveLength(1);
  });
});
