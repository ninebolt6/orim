import { attr, children, elements, first } from "../xml";
import type { Block, Table, TableCell, TableRow } from "../model";
import type { ParseContext } from "./context";
import { border } from "../borders";
import { cssWidth, twips } from "../units";
import { applyContextualSpacing, blockNodes, splitAtPageBreaks } from "./blocks";
import { changeFrom } from "./inline";
import { parseParagraph } from "./paragraph";

const color = (value: string | undefined): string | undefined => {
  return value && /^[\da-f]{6}$/i.test(value) ? `#${value}` : undefined;
};

type MergeCell = Pick<TableCell, "gridSpan" | "rowSpan">;
type MergeRow = { readonly cells: readonly MergeCell[] };

export const computeRowSpans = (rows: readonly MergeRow[]): number[][] => {
  const gridStarts: number[][] = [];
  for (const row of rows) {
    const starts: number[] = [];
    let column = 0;
    for (const cell of row.cells) {
      starts.push(column);
      column += cell.gridSpan;
    }
    gridStarts.push(starts);
  }
  return rows.map((row, rowIndex) =>
    row.cells.map((cell: MergeCell, cellIndex) => {
      if (cell.rowSpan !== -1) return cell.rowSpan;
      const start = gridStarts[rowIndex][cellIndex];
      const continues = rows
        .slice(rowIndex + 1)
        .map((nextRow, offset) =>
          nextRow.cells.some(
            (candidate, candidateIndex) =>
              gridStarts[rowIndex + offset + 1][candidateIndex] === start &&
              candidate.rowSpan === 0 &&
              candidate.gridSpan === cell.gridSpan,
          ),
        );
      const interrupted = continues.findIndex((continuesMerge) => !continuesMerge);
      return 1 + (interrupted < 0 ? continues.length : interrupted);
    }),
  );
};

type CellFrame = {
  readonly blockChildren: Element[];
  blockIndex: number;
  readonly parts: Block[];
  readonly base: Omit<TableCell, "blocks">;
};

type RowFrame = {
  readonly cellNodes: Element[];
  cellIndex: number;
  readonly cells: TableCell[];
  cell?: CellFrame;
  readonly header: boolean;
  readonly height: TableRow["height"];
  readonly change: TableRow["change"];
};

type TableFrame = {
  readonly rowNodes: Element[];
  rowIndex: number;
  readonly rows: TableRow[];
  row?: RowFrame;
  readonly widths: Table["widths"];
  readonly width: Table["width"];
  readonly indent: Table["indent"];
  readonly align: Table["align"];
  readonly borders: Table["borders"];
  readonly margins: NonNullable<Table["margins"]>;
  readonly cellShading: TableCell["shading"];
};

export const parseTable = (node: Element, context: ParseContext): Table => {
  const sides = ["top", "right", "bottom", "left"] as const;
  const startTable = (tableNode: Element): TableFrame => {
    const styles = context.config.styles;
    const tblPr = first(tableNode, "tblPr");
    const styleId = attr(first(tblPr, "tblStyle"), "val");
    const style = styles.table(styleId);
    const grid = first(tableNode, "tblGrid");
    const directTableMargins = first(tblPr, "tblCellMar");
    const directMargins = Object.fromEntries(
      sides.flatMap((side) => {
        const item = first(directTableMargins, side);
        const value = item ? twips(attr(item, "w"), 0) : undefined;
        return value === undefined ? [] : [[side, value] as const];
      }),
    );
    const tableMargins = { ...style.margins, ...directMargins };
    const tblBorders = first(tblPr, "tblBorders");
    const borderSides = [...sides, "insideH", "insideV"] as const;
    const tableBorders = Object.fromEntries(
      borderSides.flatMap((side) => {
        const value = border(first(tblBorders, side)) ?? style.borders[side];
        return value === undefined ? [] : [[side, value] as const];
      }),
    );
    return {
      rowNodes: elements(tableNode, "tr"),
      rowIndex: 0,
      rows: [],
      widths: elements(grid, "gridCol").map((col) => cssWidth(col)),
      width: cssWidth(first(tblPr, "tblW")),
      indent: twips(attr(first(tblPr, "tblInd"), "w"), 0),
      align: attr(first(tblPr, "jc"), "val"),
      borders: tableBorders,
      margins: tableMargins,
      cellShading: style.cellShading,
    };
  };
  const startRow = (rowNode: Element): RowFrame => {
    const trPr = first(rowNode, "trPr");
    return {
      cellNodes: elements(rowNode, "tc"),
      cellIndex: 0,
      cells: [],
      header: !!first(trPr, "tblHeader"),
      height: twips(attr(first(trPr, "trHeight"), "val"), 0),
      change: first(trPr, "ins")
        ? changeFrom(first(trPr, "ins")!, "ins")
        : first(trPr, "del")
          ? changeFrom(first(trPr, "del")!, "del")
          : undefined,
    };
  };
  const startCell = (cellNode: Element, table: TableFrame): CellFrame => {
    const tcPr = first(cellNode, "tcPr");
    const span = Number(attr(first(tcPr, "gridSpan"), "val") ?? 1);
    const merge = first(tcPr, "vMerge");
    const val = attr(merge, "val");
    const shading = attr(first(tcPr, "shd"), "fill");
    const tcW = first(tcPr, "tcW");
    const cellMargins = first(tcPr, "tcMar");
    const cellBorders = first(tcPr, "tcBorders");
    const borders = Object.fromEntries(
      sides.flatMap((side) => {
        const value = border(first(cellBorders, side));
        return value === undefined ? [] : [[side, value] as const];
      }),
    );
    const marginValue = (side: string): number | undefined => {
      const item = first(cellMargins, side);
      return item ? twips(attr(item, "w"), 0) : table.margins[side as keyof typeof table.margins];
    };
    return {
      blockChildren: blockNodes(children(cellNode)),
      blockIndex: 0,
      parts: [],
      base: {
        gridSpan: Math.max(1, span),
        rowSpan: val === "restart" ? -1 : val === "continue" || merge ? 0 : 1,
        width: cssWidth(tcW),
        shading: (shading && shading !== "auto" ? color(shading) : undefined) ?? table.cellShading,
        borders,
        margins: {
          top: marginValue("top"),
          right: marginValue("right"),
          bottom: marginValue("bottom"),
          left: marginValue("left"),
        },
        verticalAlign: attr(first(tcPr, "vAlign"), "val"),
      },
    };
  };
  const finishRow = (row: RowFrame): TableRow => ({
    cells: row.cells,
    header: row.header,
    height: row.height,
    change: row.change,
  });
  const finishTable = (table: TableFrame): Table => {
    const rowSpans = computeRowSpans(table.rows);
    const mergedRows = table.rows.map((row, rowIndex) => ({
      ...row,
      cells: row.cells.map((cell, cellIndex) => ({
        ...cell,
        rowSpan: rowSpans[rowIndex][cellIndex],
      })),
    }));
    return {
      type: "table",
      rows: mergedRows,
      widths: table.widths,
      width: table.width,
      indent: table.indent,
      align: table.align,
      borders: table.borders,
      margins: table.margins,
    };
  };

  const stack: TableFrame[] = [startTable(node)];
  for (;;) {
    const table = stack.at(-1);
    if (!table) throw new Error("Invalid nested table parser state.");
    const row = table.row;
    if (row) {
      const cell = row.cell;
      if (cell) {
        const child = cell.blockChildren[cell.blockIndex];
        if (child) {
          cell.blockIndex++;
          if (child.localName === "p")
            cell.parts.push(...splitAtPageBreaks(parseParagraph(child, context)));
          else if (child.localName === "tbl") stack.push(startTable(child));
          continue;
        }
        row.cells.push({ ...cell.base, blocks: applyContextualSpacing(cell.parts) });
        row.cell = undefined;
        row.cellIndex++;
        continue;
      }
      if (row.cellIndex < row.cellNodes.length) {
        row.cell = startCell(row.cellNodes[row.cellIndex]!, table);
        continue;
      }
      table.rows.push(finishRow(row));
      table.row = undefined;
      table.rowIndex++;
      continue;
    }
    if (table.rowIndex < table.rowNodes.length) {
      table.row = startRow(table.rowNodes[table.rowIndex]!);
      continue;
    }
    const assembled = finishTable(table);
    stack.pop();
    const parent = stack.at(-1);
    if (!parent) return assembled;
    const parentCell = parent.row?.cell;
    if (!parentCell) throw new Error("Invalid nested table parser state.");
    parentCell.parts.push(assembled);
  }
};
