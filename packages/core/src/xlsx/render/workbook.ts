import { acquireContainerLease } from "../../common/lease";
import { renderParsed } from "../../common/render-file";
import type { OfficeSource } from "../../source";
import type { XlsxWorkbook } from "../model";
import { parseXlsx } from "../parse";
import { renderWorksheet, type RenderedWorksheet } from "./worksheet";

/** Workbook rendering options that can be merged into an existing render handle. */
export interface UpdateWorkbookOptions {
  /** Visible zero-based index into `workbook.sheets`; hidden sheets count, but the target must be visible. */
  readonly sheetIndex?: number;
}

export interface RenderedWorkbook {
  readonly workbook: XlsxWorkbook;
  /** The selected zero-based index into `workbook.sheets`. */
  readonly sheetIndex: number;
  /** Merges updateable options; omitted values keep their current state. No-op after `destroy()`. */
  update(next: UpdateWorkbookOptions): void;
  /** Idempotently removes the renderer-owned root and resources. */
  destroy(): void;
}

export interface RenderWorkbookOptions extends UpdateWorkbookOptions {
  /** Called after a user selects a visible worksheet tab. Mount-time only. */
  readonly onSheetChange?: (sheetIndex: number) => void;
}

export interface RenderXlsxOptions extends RenderWorkbookOptions {
  /** Cancels creation before a handle exists; it does not affect a mounted render. */
  readonly signal?: AbortSignal;
}

const validateSheet = (workbook: XlsxWorkbook, index: number): void => {
  if (
    !Number.isInteger(index) ||
    index < 0 ||
    index >= workbook.sheets.length ||
    workbook.sheets[index]?.state !== "visible"
  )
    throw new RangeError("Worksheet index is out of range or hidden.");
};

export const renderWorkbook = (
  workbook: XlsxWorkbook,
  container: HTMLElement,
  options: RenderWorkbookOptions = {},
): RenderedWorkbook => {
  const visibleSheets = workbook.sheets.flatMap((item, index) =>
    item.state === "visible" ? [{ item, index }] : [],
  );
  const fallback =
    visibleSheets.find(({ index }) => index === workbook.activeSheet)?.index ??
    visibleSheets[0]?.index ??
    -1;
  if (options.sheetIndex !== undefined) validateSheet(workbook, options.sheetIndex);
  let sheetIndex = options.sheetIndex ?? fallback;
  let root: HTMLDivElement | undefined;
  let worksheetView: RenderedWorksheet | undefined;
  const lease = acquireContainerLease(container, () => {
    worksheetView?.destroy();
    root?.remove();
  });
  try {
    const document = container.ownerDocument;
    root = document.createElement("div");
    root.className = "orim-xlsx-book";
    const worksheetContainer = document.createElement("div");
    worksheetContainer.className = "orim-xlsx-sheet";
    const tabs = document.createElement("div");
    tabs.className = "orim-xlsx-tabs";
    tabs.setAttribute("role", "tablist");
    tabs.setAttribute("aria-label", "Worksheets");
    const buttons = new Map<number, HTMLButtonElement>();
    const setSelected = (index: number): void => {
      for (const [buttonIndex, button] of buttons) {
        const selected = buttonIndex === index;
        button.setAttribute("aria-selected", String(selected));
        button.tabIndex = selected ? 0 : -1;
      }
    };
    const selectSheet = (index: number, notify: boolean): void => {
      if (!lease.active) return;
      validateSheet(workbook, index);
      if (sheetIndex === index && worksheetView) {
        setSelected(index);
        if (notify) options.onSheetChange?.(index);
        return;
      }
      worksheetView?.destroy();
      sheetIndex = index;
      try {
        worksheetView = renderWorksheet(workbook, index, worksheetContainer);
      } catch (error) {
        lease.cancel();
        throw error;
      }
      setSelected(index);
      if (notify) options.onSheetChange?.(index);
    };
    for (const [position, { item, index }] of visibleSheets.entries()) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "orim-xlsx-tab";
      button.setAttribute("role", "tab");
      button.setAttribute("aria-selected", String(index === sheetIndex));
      button.tabIndex = index === sheetIndex ? 0 : -1;
      button.append(document.createTextNode(item.name));
      button.addEventListener("click", () => selectSheet(index, true));
      button.addEventListener("keydown", (event) => {
        const next =
          event.key === "ArrowLeft"
            ? (position - 1 + visibleSheets.length) % visibleSheets.length
            : event.key === "ArrowRight"
              ? (position + 1) % visibleSheets.length
              : event.key === "Home"
                ? 0
                : event.key === "End"
                  ? visibleSheets.length - 1
                  : undefined;
        if (next === undefined || !lease.active) return;
        event.preventDefault();
        const target = visibleSheets[next]!.index;
        selectSheet(target, true);
        buttons.get(target)?.focus();
      });
      buttons.set(index, button);
      tabs.append(button);
    }
    root.append(worksheetContainer, tabs);
    if (sheetIndex < 0) {
      const note = document.createElement("div");
      note.className = "orim-xlsx-note";
      note.append(document.createTextNode("No visible worksheets."));
      worksheetContainer.append(note);
    }
    container.append(root);
    if (sheetIndex >= 0) worksheetView = renderWorksheet(workbook, sheetIndex, worksheetContainer);
    return {
      workbook,
      get sheetIndex() {
        return sheetIndex;
      },
      update: (next) => {
        if (!lease.active || next.sheetIndex === undefined) return;
        selectSheet(next.sheetIndex, false);
      },
      destroy: () => lease.cancel(),
    };
  } catch (error) {
    lease.cancel();
    throw error;
  }
};

export const renderXlsx = async (
  input: OfficeSource,
  container: HTMLElement,
  options: RenderXlsxOptions = {},
): Promise<RenderedWorkbook> => {
  return renderParsed(
    () => parseXlsx(input),
    container,
    options.signal,
    (workbook) =>
      renderWorkbook(workbook, container, {
        sheetIndex: options.sheetIndex,
        onSheetChange: options.onSheetChange,
      }),
  );
};
