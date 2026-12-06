import type { Block, Paragraph, Table, TableCell, TableRow } from "./model";

type RebuildWork =
  | { readonly type: "block"; readonly block: Block; readonly target: Block[] }
  | {
      readonly type: "assembleTable";
      readonly source: Table;
      readonly rows: TableRow[];
      readonly target: Block[];
    }
  | {
      readonly type: "assembleRow";
      readonly source: TableRow;
      readonly cells: TableCell[];
      readonly target: TableRow[];
    }
  | {
      readonly type: "assembleCell";
      readonly source: TableCell;
      readonly blocks: Block[];
      readonly target: TableCell[];
    };

export const rebuildNestedBlocks = (
  input: readonly Block[],
  visitParagraph: (paragraph: Paragraph) => Paragraph,
  finishBlocks: (blocks: Block[]) => Block[],
): Block[] => {
  const out: Block[] = [];
  const work: RebuildWork[] = [];
  const pushBlocks = (blocks: readonly Block[], target: Block[]): void => {
    for (let index = blocks.length - 1; index >= 0; index--)
      work.push({ type: "block", block: blocks[index]!, target });
  };
  pushBlocks(input, out);
  while (work.length) {
    const item = work.pop()!;
    switch (item.type) {
      case "block": {
        if (item.block.type === "paragraph") {
          item.target.push(visitParagraph(item.block));
          break;
        }
        const rows: TableRow[] = [];
        work.push({ type: "assembleTable", source: item.block, rows, target: item.target });
        for (let rowIndex = item.block.rows.length - 1; rowIndex >= 0; rowIndex--) {
          const row = item.block.rows[rowIndex]!;
          const cells: TableCell[] = [];
          work.push({ type: "assembleRow", source: row, cells, target: rows });
          for (let cellIndex = row.cells.length - 1; cellIndex >= 0; cellIndex--) {
            const cell = row.cells[cellIndex]!;
            const cellBlocks: Block[] = [];
            work.push({ type: "assembleCell", source: cell, blocks: cellBlocks, target: cells });
            pushBlocks(cell.blocks, cellBlocks);
          }
        }
        break;
      }
      case "assembleTable":
        item.target.push({ ...item.source, rows: item.rows });
        break;
      case "assembleRow":
        item.target.push({ ...item.source, cells: item.cells });
        break;
      case "assembleCell":
        item.target.push({ ...item.source, blocks: finishBlocks(item.blocks) });
        break;
    }
  }
  return finishBlocks(out);
};
