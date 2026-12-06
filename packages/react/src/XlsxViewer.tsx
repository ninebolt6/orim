import { useLayoutEffect, useRef, useState } from "react";
import type { HTMLAttributes, JSX } from "react";
import { renderWorksheet } from "@orim/core/xlsx";
import type { XlsxWorkbook } from "@orim/core/xlsx";

export interface XlsxViewerProps extends HTMLAttributes<HTMLDivElement> {
  workbook: XlsxWorkbook | null | undefined;
  /** Controlled index into `workbook.sheets`, including hidden worksheets in the count. The target must be visible. */
  sheetIndex?: number;
  /** Initial uncontrolled index used when each workbook object is first shown. */
  defaultSheetIndex?: number;
  onSheetChange?: (sheetIndex: number) => void;
}

const validateSheetIndex = (workbook: XlsxWorkbook, sheetIndex: number): number => {
  if (
    !Number.isInteger(sheetIndex) ||
    sheetIndex < 0 ||
    sheetIndex >= workbook.sheets.length ||
    workbook.sheets[sheetIndex]?.state !== "visible"
  )
    throw new RangeError("sheetIndex must be a visible index into workbook.sheets.");
  return sheetIndex;
};

const initialSheetIndex = (workbook: XlsxWorkbook, sheetIndex: number | undefined): number => {
  const visibleSheets = workbook.sheets.flatMap((item, index) =>
    item.state === "visible" ? [{ item, index }] : [],
  );
  if (sheetIndex !== undefined) return validateSheetIndex(workbook, sheetIndex);
  return (
    visibleSheets.find(({ index }) => index === workbook.activeSheet)?.index ??
    visibleSheets[0]?.index ??
    -1
  );
};

export const XlsxViewer = ({
  workbook,
  sheetIndex,
  defaultSheetIndex,
  onSheetChange,
  className,
  children,
  ...rest
}: XlsxViewerProps): JSX.Element => {
  const element = useRef<HTMLDivElement>(null);
  const controlled = sheetIndex !== undefined;
  if (controlled && defaultSheetIndex !== undefined)
    throw new TypeError(
      "Pass either controlled sheetIndex or uncontrolled defaultSheetIndex, not both.",
    );
  const [selection, setSelection] = useState<{ workbook: XlsxWorkbook; index: number }>();
  if (!controlled && workbook && selection?.workbook !== workbook) {
    setSelection({ workbook, index: initialSheetIndex(workbook, defaultSheetIndex) });
  }
  const visibleSheets = workbook?.sheets.flatMap((item, index) =>
    item.state === "visible" ? [{ item, index }] : [],
  );
  const uncontrolled = controlled
    ? -1
    : selection && selection.workbook === workbook
      ? selection.index
      : workbook
        ? initialSheetIndex(workbook, defaultSheetIndex)
        : -1;
  const current = workbook && controlled ? validateSheetIndex(workbook, sheetIndex) : uncontrolled;

  useLayoutEffect(() => {
    const container = element.current;
    if (!workbook || !container || current < 0) return;
    const rendered = renderWorksheet(workbook, current, container);
    return () => rendered.destroy();
  }, [workbook, current]);

  return (
    <div {...rest} className={["orim-xlsx-react", className].filter(Boolean).join(" ")}>
      <div className="orim-xlsx-sheet" key={current < 0 ? "empty" : "sheet"} ref={element}>
        {workbook && current < 0 && <div className="orim-xlsx-note">No visible worksheets.</div>}
      </div>
      {workbook && (
        <div className="orim-xlsx-tabs" role="tablist" aria-label="Worksheets">
          {visibleSheets?.map(({ item, index }, position) => (
            <button
              aria-selected={current === index}
              className="orim-xlsx-tab"
              key={index}
              onClick={() => {
                if (!controlled) setSelection({ workbook, index });
                onSheetChange?.(index);
              }}
              role="tab"
              onKeyDown={(event) => {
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
                if (next === undefined) return;
                event.preventDefault();
                const target = visibleSheets[next]!.index;
                if (!controlled) setSelection({ workbook, index: target });
                onSheetChange?.(target);
                event.currentTarget.parentElement
                  ?.querySelectorAll<HTMLButtonElement>('[role="tab"]')
                  [next]?.focus();
              }}
              tabIndex={current === index ? 0 : -1}
              type="button"
            >
              {item.name}
            </button>
          ))}
        </div>
      )}
      {children}
    </div>
  );
};
