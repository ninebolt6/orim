import { validColor } from "../../common/sanitize";
import {
  hasValue,
  type BorderLine,
  type Cell,
  type CellStyle,
  type CellValue,
  type XlsxWorkbook,
} from "../model";
import { columnName } from "../ref";
import { computeLayout, HEADER_WIDTH, layoutKey, visibleSpan } from "../layout";
import { formatCellValue } from "../format";
import { defaultCellStyle } from "../parse/styles";
import { acquireContainerLease } from "../../common/lease";
import {
  boundedSpillWidth,
  mergeCrossesFreeze,
  scanSpillRange,
  stickyColumnOffsets,
} from "./worksheet-math";

const MIN_COLUMN_WIDTH = 8;

export interface RenderedWorksheet {
  readonly workbook: XlsxWorkbook;
  readonly sheetIndex: number;
  /** Idempotently removes the renderer-owned root and resources. */
  destroy(): void;
}

const borderStyles: Readonly<Record<BorderLine, { width: number; style: string }>> = {
  thin: { width: 1, style: "solid" },
  medium: { width: 2, style: "solid" },
  thick: { width: 3, style: "solid" },
  dashed: { width: 1, style: "dashed" },
  dotted: { width: 1, style: "dotted" },
  double: { width: 3, style: "double" },
  hair: { width: 1, style: "solid" },
  mediumDashed: { width: 2, style: "dashed" },
  dashDot: { width: 1, style: "dashed" },
  mediumDashDot: { width: 2, style: "dashed" },
  dashDotDot: { width: 1, style: "dashed" },
  mediumDashDotDot: { width: 2, style: "dashed" },
  slantDashDot: { width: 1, style: "dashed" },
};

const isBorderLine = (value: string): value is BorderLine => Object.hasOwn(borderStyles, value);

const borderStyle = (line: string): { width: number; style: string } => {
  if (isBorderLine(line)) return borderStyles[line];
  return {
    width: line.startsWith("medium") ? 2 : 1,
    style: line.includes("ash") ? "dashed" : "solid",
  };
};

const fontFamily = (name: string | undefined): string | undefined => {
  if (!name) return undefined;
  const clean = name.replace(/[\r\n"\\]/g, "");
  return clean ? `"${clean}", sans-serif` : undefined;
};

const fontStyle = (element: HTMLElement, font: Partial<CellStyle["font"]>): void => {
  const family = fontFamily(font.name);
  if (family) element.style.fontFamily = family;
  if (font.size !== undefined && Number.isFinite(font.size) && font.size > 0)
    element.style.fontSize = `${font.size}pt`;
  if (font.bold) element.style.fontWeight = "bold";
  if (font.italic) element.style.fontStyle = "italic";
  const decorations = [font.underline ? "underline" : "", font.strike ? "line-through" : ""].filter(
    Boolean,
  );
  if (decorations.length) {
    element.style.textDecorationLine = decorations.join(" ");
    if (font.underline === "double") element.style.textDecorationStyle = "double";
  }
  if (font.vertAlign)
    element.style.verticalAlign = font.vertAlign === "superscript" ? "super" : "sub";
  const color = validColor(font.color);
  if (color) element.style.color = color;
};

const setBorder = (
  cell: HTMLTableCellElement,
  side: "top" | "right" | "bottom" | "left",
  border: CellStyle["border"][keyof CellStyle["border"]],
): void => {
  if (!border) return;
  const style = borderStyle(border.line);
  const color = validColor(border.color) ?? "#000000";
  cell.style.setProperty(`border-${side}`, `${style.width}px ${style.style} ${color}`);
};

const renderText = (
  container: HTMLElement,
  cell: Cell | undefined,
  value: CellValue,
  formatted: ReturnType<typeof formatCellValue>,
): void => {
  if (cell?.runs && value.type === "string") {
    for (const run of cell.runs) {
      const span = container.ownerDocument.createElement("span");
      fontStyle(span, run.font ?? {});
      span.append(container.ownerDocument.createTextNode(run.text));
      container.append(span);
    }
    return;
  }
  container.append(container.ownerDocument.createTextNode(formatted.text));
  const color = validColor(formatted.color);
  if (color) container.style.color = color;
};

const effectiveAlignment = (
  style: CellStyle,
  value: CellValue,
): "left" | "center" | "right" | "justify" => {
  const alignment = style.alignment.horizontal;
  if (alignment === "fill") return "left";
  if (alignment === "centerContinuous") return "center";
  if (alignment === "distributed" || alignment === "justify") return "justify";
  if (alignment === "left" || alignment === "center" || alignment === "right") return alignment;
  if (value.type === "number") return "right";
  if (value.type === "boolean" || value.type === "error") return "center";
  return "left";
};

const applyStickyZIndex = (
  element: HTMLElement,
  isHeader: boolean,
  stickyTop: boolean,
  stickyLeft: boolean,
): void => {
  if (!stickyTop && !stickyLeft) return;
  element.style.zIndex = String((isHeader ? 4 : 0) + (stickyTop ? 2 : 0) + (stickyLeft ? 1 : 0));
};

const createColumnHeader = (
  document: Document,
  column: { readonly index: number; readonly stickyLeft?: number },
  columnIndex: number,
  widths: readonly number[],
  resizeColumn: (columnIndex: number, width: number) => void,
): { readonly header: HTMLTableCellElement; readonly handle: HTMLDivElement } => {
  const header = document.createElement("th");
  header.className = "orim-xlsx-column-header";
  header.scope = "col";
  header.append(document.createTextNode(columnName(column.index)));
  if (column.stickyLeft !== undefined) header.style.left = `${column.stickyLeft}px`;
  applyStickyZIndex(header, true, true, column.stickyLeft !== undefined);
  const handle = document.createElement("div");
  handle.className = "orim-xlsx-resize";
  handle.setAttribute("role", "separator");
  handle.setAttribute("aria-orientation", "vertical");
  handle.setAttribute("aria-label", `Resize column ${columnName(column.index)}`);
  handle.tabIndex = 0;
  handle.setAttribute(
    "aria-valuemin",
    String(Math.min(MIN_COLUMN_WIDTH, Math.round(widths[columnIndex]!))),
  );
  handle.setAttribute("aria-valuenow", String(Math.round(widths[columnIndex]!)));
  handle.addEventListener("keydown", (event: KeyboardEvent) => {
    if (event.key === "ArrowRight") resizeColumn(columnIndex, widths[columnIndex]! + 8);
    else if (event.key === "ArrowLeft") resizeColumn(columnIndex, widths[columnIndex]! - 8);
    else return;
    event.preventDefault();
  });
  let activePointer: number | undefined;
  let startX = 0;
  let startWidth = 0;
  handle.addEventListener("pointerdown", (event: PointerEvent) => {
    event.preventDefault();
    activePointer = event.pointerId;
    startX = event.clientX;
    startWidth = widths[columnIndex]!;
    handle.setPointerCapture(event.pointerId);
  });
  handle.addEventListener("pointermove", (event: PointerEvent) => {
    if (activePointer !== event.pointerId) return;
    resizeColumn(columnIndex, Math.max(MIN_COLUMN_WIDTH, startWidth + event.clientX - startX));
  });
  const stopResizing = (event: PointerEvent): void => {
    if (activePointer !== event.pointerId) return;
    if (handle.hasPointerCapture(event.pointerId)) handle.releasePointerCapture(event.pointerId);
    activePointer = undefined;
  };
  handle.addEventListener("pointerup", stopResizing);
  handle.addEventListener("pointercancel", stopResizing);
  header.append(handle);
  return { header, handle };
};

const createRowHeader = (
  document: Document,
  row: { readonly index: number; readonly stickyTop?: number },
): HTMLTableCellElement => {
  const header = document.createElement("th");
  header.className = "orim-xlsx-row-header";
  header.scope = "row";
  header.append(document.createTextNode(String(row.index + 1)));
  header.style.width = `${HEADER_WIDTH}px`;
  header.style.position = "sticky";
  header.style.left = "0";
  if (row.stickyTop !== undefined) header.style.top = `${row.stickyTop}px`;
  applyStickyZIndex(header, true, row.stickyTop !== undefined, true);
  return header;
};

interface CellDomInput {
  readonly cell: Cell | undefined;
  readonly style: CellStyle;
  readonly value: CellValue;
  readonly merge?: { readonly rowSpan: number; readonly columnSpan: number };
  readonly spanHeight: number;
  readonly hyperlink: string | undefined;
  readonly showGridLines: boolean;
  readonly date1904: boolean;
}

const createCell = (
  document: Document,
  input: CellDomInput,
): {
  readonly td: HTMLTableCellElement;
  readonly content: HTMLDivElement;
  readonly alignment: ReturnType<typeof effectiveAlignment>;
  readonly fill: string | undefined;
} => {
  const { cell, style, value, merge, spanHeight, hyperlink, showGridLines, date1904 } = input;
  const alignment = effectiveAlignment(style, value);
  const formatted = formatCellValue(value, style.numberFormat, date1904);
  const td = document.createElement("td");
  td.className = "orim-xlsx-cell";
  if (merge) {
    td.rowSpan = merge.rowSpan;
    td.colSpan = merge.columnSpan;
  }
  const fill = validColor(style.fill);
  if (fill) td.style.backgroundColor = fill;
  if (showGridLines && !fill) td.classList.add("orim-xlsx-gridline");
  if (style.border) {
    setBorder(td, "top", style.border.top);
    setBorder(td, "right", style.border.right);
    setBorder(td, "bottom", style.border.bottom);
    setBorder(td, "left", style.border.left);
  }
  fontStyle(td, style.font);
  const renderedColor = validColor(formatted.color);
  if (renderedColor) td.style.color = renderedColor;
  td.style.textAlign = alignment;
  td.style.verticalAlign = style.alignment.vertical ?? "bottom";
  td.style.whiteSpace = style.alignment.wrap ? "pre-wrap" : "pre";
  if (style.alignment.indent > 0) td.style.paddingLeft = `${style.alignment.indent * 9}px`;
  const content = document.createElement("div");
  content.className = "orim-xlsx-content";
  content.style.height = `${spanHeight}pt`;
  content.style.overflow = "visible clip";
  if (hyperlink) {
    const anchor = document.createElement("a");
    anchor.href = hyperlink;
    anchor.target = "_blank";
    anchor.rel = "noopener noreferrer";
    renderText(anchor, cell, value, formatted);
    content.append(anchor);
  } else {
    renderText(content, cell, value, formatted);
  }
  td.append(content);
  return { td, content, alignment, fill };
};

const createTruncationNote = (
  document: Document,
  rowCount: number,
  columnCount: number,
): HTMLDivElement => {
  const note = document.createElement("div");
  note.className = "orim-xlsx-note";
  note.append(
    document.createTextNode(`Showing the first ${rowCount} rows and ${columnCount} columns.`),
  );
  return note;
};

export const renderWorksheet = (
  workbook: XlsxWorkbook,
  sheetIndex: number,
  container: HTMLElement,
): RenderedWorksheet => {
  const worksheet = workbook.sheets[sheetIndex];
  if (!worksheet) throw new RangeError("Worksheet index is out of range.");
  const layout = computeLayout(worksheet);
  const truncated = layout.truncated;
  const worksheetRows = new Map(worksheet.rows.map((row) => [row.index, row]));
  const worksheetCells = new Map<string, Cell>();
  for (const row of worksheet.rows)
    for (const cell of row.cells) worksheetCells.set(layoutKey(row.index, cell.column), cell);
  let root: HTMLDivElement | undefined;
  const lease = acquireContainerLease(container, () => {
    root?.remove();
  });
  try {
    const document = container.ownerDocument;
    root = document.createElement("div");
    root.className = "orim-xlsx";
    const scroll = document.createElement("div");
    scroll.className = "orim-xlsx-scroll";
    const table = document.createElement("table");
    table.className = "orim-xlsx-grid";
    table.style.tableLayout = "fixed";
    table.style.borderCollapse = "collapse";
    const showHeaders = worksheet.showHeaders;
    const headerWidth = showHeaders ? HEADER_WIDTH : 0;
    const widths = layout.columns.map((column) => column.width);
    const columnElements: HTMLTableColElement[] = [];
    const resizeHandles: HTMLDivElement[] = [];
    table.style.width = `${headerWidth + widths.reduce((total, width) => total + width, 0)}px`;
    const colgroup = document.createElement("colgroup");
    if (showHeaders) {
      const rowHeaderColumn = document.createElement("col");
      rowHeaderColumn.style.width = `${HEADER_WIDTH}px`;
      colgroup.append(rowHeaderColumn);
    }
    for (const [columnIndex] of layout.columns.entries()) {
      const col = document.createElement("col");
      col.style.width = `${widths[columnIndex]}px`;
      colgroup.append(col);
      columnElements.push(col);
    }
    table.append(colgroup);
    const stickyCellsByColumn = layout.columns.map((): HTMLElement[] => []);
    type BoundedSpill = { content: HTMLElement; from: number; to: number; inset: number };
    const boundedSpillsByColumn = layout.columns.map((): BoundedSpill[] => []);
    const resizeColumn = (columnIndex: number, width: number): void => {
      const resizedWidth = Math.max(MIN_COLUMN_WIDTH, width);
      widths[columnIndex] = resizedWidth;
      columnElements[columnIndex]!.style.width = `${resizedWidth}px`;
      resizeHandles[columnIndex]?.setAttribute("aria-valuenow", String(Math.round(resizedWidth)));
      table.style.width = `${headerWidth + widths.reduce((total, current) => total + current, 0)}px`;
      for (const spill of boundedSpillsByColumn[columnIndex]!) {
        spill.content.style.maxWidth = `${boundedSpillWidth(widths, spill.from, spill.to, spill.inset)}px`;
      }
      if (layout.columns[columnIndex]!.stickyLeft === undefined) return;
      const stickyOffsets = stickyColumnOffsets(layout.columns, widths, headerWidth);
      for (let stickyIndex = columnIndex + 1; stickyIndex < layout.columns.length; stickyIndex++) {
        const left = stickyOffsets[stickyIndex];
        if (left === undefined) break;
        for (const element of stickyCellsByColumn[stickyIndex]!) element.style.left = `${left}px`;
      }
    };
    if (showHeaders) {
      const head = document.createElement("thead");
      const row = document.createElement("tr");
      row.className = "orim-xlsx-header-row";
      const corner = document.createElement("th");
      corner.className = "orim-xlsx-corner";
      corner.scope = "col";
      corner.style.width = `${HEADER_WIDTH}px`;
      applyStickyZIndex(corner, true, true, true);
      row.append(corner);
      for (const [columnIndex, column] of layout.columns.entries()) {
        const { header, handle } = createColumnHeader(
          document,
          column,
          columnIndex,
          widths,
          resizeColumn,
        );
        if (column.stickyLeft !== undefined) stickyCellsByColumn[columnIndex]!.push(header);
        resizeHandles[columnIndex] = handle;
        row.append(header);
      }
      head.append(row);
      table.append(head);
    }
    const body = document.createElement("tbody");
    const rowHeightPrefix: number[] = [0];
    for (const row of layout.rows)
      rowHeightPrefix.push(rowHeightPrefix[rowHeightPrefix.length - 1]! + row.height);
    for (const rowLayout of layout.rows) {
      const rowElement = document.createElement("tr");
      rowElement.className = "orim-xlsx-row";
      rowElement.style.height = `${rowLayout.height}pt`;
      if (showHeaders) {
        rowElement.append(createRowHeader(document, rowLayout));
      }
      for (let columnIndex = 0; columnIndex < layout.columns.length; columnIndex++) {
        const columnLayout = layout.columns[columnIndex]!;
        const key = layoutKey(rowLayout.index, columnLayout.index);
        if (layout.covered.has(key)) continue;
        const merge = layout.mergeAt.get(key);
        const cell = merge?.cell ?? worksheetCells.get(key);
        const cellRow = merge
          ? worksheetRows.get(merge.range.top)
          : worksheetRows.get(rowLayout.index);
        const columnStyle = columnLayout.style;
        const style = cell?.style ?? cellRow?.style ?? columnStyle ?? defaultCellStyle;
        const value = cell?.value ?? { type: "empty" as const };
        let spanHeight = rowLayout.height;
        if (merge) {
          const [from, to] = visibleSpan(layout.rows, merge.range.top, merge.range.bottom);
          spanHeight = rowHeightPrefix[to]! - rowHeightPrefix[from]!;
        }
        const { td, content, alignment, fill } = createCell(document, {
          cell,
          style,
          value,
          merge,
          spanHeight,
          hyperlink: layout.hyperlinks.get(key),
          showGridLines: worksheet.showGridLines,
          date1904: workbook.date1904,
        });
        const crossesFreeze =
          merge !== undefined && mergeCrossesFreeze(merge.range, worksheet.frozen);
        const rowSticky = !crossesFreeze ? rowLayout.stickyTop : undefined;
        const columnSticky = !crossesFreeze ? columnLayout.stickyLeft : undefined;
        if (rowSticky !== undefined || columnSticky !== undefined) {
          td.style.position = "sticky";
          if (rowSticky !== undefined) td.style.top = `${rowSticky}px`;
          if (columnSticky !== undefined) {
            td.style.left = `${columnSticky}px`;
            stickyCellsByColumn[columnIndex]!.push(td);
          }
          td.style.backgroundColor = fill ?? "#ffffff";
          applyStickyZIndex(td, false, rowSticky !== undefined, columnSticky !== undefined);
        }
        const canSpill =
          value.type === "string" &&
          value.value.length > 0 &&
          !style.alignment.wrap &&
          alignment === "left" &&
          !merge;
        if (canSpill) {
          const spillRange = scanSpillRange(
            columnIndex,
            layout.columns.length,
            (nextColumnIndex) => {
              const nextColumn = layout.columns[nextColumnIndex]!;
              const nextKey = layoutKey(rowLayout.index, nextColumn.index);
              return (
                layout.covered.has(nextKey) ||
                layout.mergeAt.has(nextKey) ||
                hasValue(worksheetCells.get(nextKey)?.value ?? { type: "empty" })
              );
            },
          );
          const spillTo = spillRange.to;
          if (spillTo > columnIndex) {
            td.classList.add("orim-xlsx-spill");
            if (spillRange.bounded) {
              const inset = style.alignment.indent * 9;
              content.style.maxWidth = `${boundedSpillWidth(widths, columnIndex, spillTo, inset)}px`;
              content.style.minWidth = "0";
              content.style.overflowX = "hidden";
              const spill = { content, from: columnIndex, to: spillTo, inset };
              for (let index = columnIndex; index <= spillTo; index++) {
                boundedSpillsByColumn[index]!.push(spill);
              }
            }
          }
        }
        rowElement.append(td);
      }
      body.append(rowElement);
    }
    table.append(body);
    scroll.append(table);
    if (truncated) {
      scroll.append(createTruncationNote(document, layout.rows.length, layout.columns.length));
    }
    root.append(scroll);
    container.append(root);
    return {
      workbook,
      sheetIndex,
      destroy: () => lease.cancel(),
    };
  } catch (error) {
    lease.cancel();
    throw error;
  }
};
