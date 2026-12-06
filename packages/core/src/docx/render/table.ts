import type { Block, Table, TableCell, TableRow } from "../model";
import type { RenderContext } from "./context";
import { validColor } from "../../common/sanitize";
import { changeColor } from "./text-style";
import { revisionVisibility } from "./revisions";

type RenderBlock = (block: Block, context: RenderContext) => HTMLElement;

type TableWork =
  | {
      readonly type: "row";
      readonly table: Table;
      readonly body: HTMLTableSectionElement;
      readonly row: TableRow;
      readonly rowIndex: number;
    }
  | {
      readonly type: "cell";
      readonly table: Table;
      readonly tr: HTMLTableRowElement;
      readonly row: TableRow;
      readonly rowIndex: number;
      readonly cell: TableCell;
      readonly cellIndex: number;
    }
  | { readonly type: "block"; readonly block: Block; readonly target: HTMLElement };

const createTableShell = (
  block: Table,
): { table: HTMLTableElement; body: HTMLTableSectionElement } => {
  const table = document.createElement("table");
  table.className = "orim-table";
  if (block.width) table.style.width = block.width;
  if (block.align === "center") table.style.marginInline = "auto";
  else if (block.align === "right") table.style.marginLeft = "auto";
  else if (block.indent) table.style.marginLeft = `${block.indent}pt`;
  const colgroup = document.createElement("colgroup");
  for (const width of block.widths) {
    const col = document.createElement("col");
    if (width) col.style.width = width;
    colgroup.append(col);
  }
  if (block.widths.length) table.append(colgroup);
  const body = document.createElement("tbody");
  table.append(body);
  return { table, body };
};

export const renderTable = (
  block: Table,
  context: RenderContext,
  renderBlock: RenderBlock,
): HTMLTableElement => {
  const root = createTableShell(block);
  const work: TableWork[] = [];
  const pushRows = (source: Table, body: HTMLTableSectionElement): void => {
    for (let index = source.rows.length - 1; index >= 0; index--)
      work.push({ type: "row", table: source, body, row: source.rows[index]!, rowIndex: index });
  };
  const pushBlocks = (blocks: readonly Block[], target: HTMLElement): void => {
    for (let index = blocks.length - 1; index >= 0; index--)
      work.push({ type: "block", block: blocks[index]!, target });
  };
  pushRows(block, root.body);
  while (work.length) {
    const item = work.pop()!;
    if (item.type === "row") {
      const visibility = item.row.change
        ? revisionVisibility(item.row.change.kind, context.changes)
        : "plain";
      if (visibility === "hidden") continue;
      const tr = document.createElement("tr");
      if (item.row.header) tr.dataset.orimHeader = "true";
      if (item.row.height) tr.style.height = `${item.row.height}pt`;
      if (item.row.change && visibility === "marked") {
        tr.classList.add("orim-table-row--change", `orim-table-row--${item.row.change.kind}`);
        if (item.row.change.kind === "ins" || item.row.change.kind === "del")
          tr.style.setProperty("--orim-change-color", changeColor(item.row.change, context.colors));
        tr.title = `${item.row.change.kind === "ins" ? "Inserted" : "Deleted"} by ${item.row.change.author}`;
      }
      item.body.append(tr);
      for (let index = item.row.cells.length - 1; index >= 0; index--)
        work.push({
          type: "cell",
          table: item.table,
          tr,
          row: item.row,
          rowIndex: item.rowIndex,
          cell: item.row.cells[index]!,
          cellIndex: index,
        });
      continue;
    }
    if (item.type === "cell") {
      if (item.cell.rowSpan === 0) continue;
      const td = document.createElement("td");
      td.className = "orim-table-cell";
      if (item.cell.gridSpan > 1) td.colSpan = item.cell.gridSpan;
      if (item.cell.rowSpan > 1) td.rowSpan = item.cell.rowSpan;
      if (item.cell.width) td.style.width = item.cell.width;
      const bg = validColor(item.cell.shading);
      if (bg) td.style.backgroundColor = bg;
      if (item.cell.verticalAlign) td.style.verticalAlign = item.cell.verticalAlign;
      for (const side of ["top", "right", "bottom", "left"] as const) {
        const tableSide =
          side === "top"
            ? item.rowIndex === 0
              ? "top"
              : "insideH"
            : side === "bottom"
              ? item.rowIndex === item.table.rows.length - 1
                ? "bottom"
                : "insideH"
              : side === "left"
                ? item.cellIndex === 0
                  ? "left"
                  : "insideV"
                : item.cellIndex === item.row.cells.length - 1
                  ? "right"
                  : "insideV";
        const border = item.cell.borders?.[side] ?? item.table.borders?.[tableSide];
        if (border) td.style.setProperty(`border-${side}`, border);
        const margin =
          item.cell.margins?.[side] ??
          item.table.margins?.[side] ??
          (side === "left" || side === "right" ? 5.4 : 0);
        td.style.setProperty(`padding-${side}`, `${margin}pt`);
      }
      item.tr.append(td);
      pushBlocks(item.cell.blocks, td);
      continue;
    }
    if (item.block.type === "paragraph") {
      item.target.append(renderBlock(item.block, context));
      continue;
    }
    const nested = createTableShell(item.block);
    item.target.append(nested.table);
    pushRows(item.block, nested.body);
  }
  return root.table;
};
