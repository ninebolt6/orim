import type {
  Block,
  ChangeKind,
  DocxDocument,
  Paragraph,
  SectionProperties,
  Table,
  TableCell,
  TableRow,
} from "../model";
import type { ChangesMode } from "./document";

export const revisionVisibility = (
  kind: ChangeKind,
  mode: ChangesMode,
): "hidden" | "marked" | "plain" => {
  if (mode === "markup") return "marked";
  const accepted = kind === "ins" || kind === "moveTo";
  if (mode === "final") return accepted ? "plain" : "hidden";
  return accepted ? "hidden" : "plain";
};

type ResolveWork =
  | { readonly type: "block"; readonly block: Block; readonly target: Block[] }
  | {
      readonly type: "assembleTable";
      readonly source: Table;
      readonly rows: TableRow[];
      readonly target: Block[];
    }
  | { readonly type: "row"; readonly row: TableRow; readonly target: TableRow[] }
  | {
      readonly type: "assembleRow";
      readonly source: TableRow;
      readonly cells: TableCell[];
      readonly target: TableRow[];
    }
  | { readonly type: "cell"; readonly cell: TableCell; readonly target: TableCell[] }
  | {
      readonly type: "assembleCell";
      readonly source: TableCell;
      readonly blocks: Block[];
      readonly target: TableCell[];
    };

const finishBlocks = (resolved: Block[], mode: ChangesMode): Block[] => {
  if (mode === "markup") return resolved;

  const output: Block[] = [];
  for (let index = 0; index < resolved.length; index++) {
    const block = resolved[index];
    const visibility =
      block.type === "paragraph" && block.properties.change
        ? revisionVisibility(block.properties.change.kind, mode)
        : "plain";
    if (block.type !== "paragraph" || visibility !== "hidden") {
      output.push(block);
      continue;
    }

    let current: Paragraph = block;
    const runs = [...block.runs];
    let nextIndex = index + 1;
    while (resolved[nextIndex]?.type === "paragraph") {
      const next = resolved[nextIndex] as Paragraph;
      runs.push(...next.runs);
      current = next;
      nextIndex++;
      const nextVisibility = next.properties.change
        ? revisionVisibility(next.properties.change.kind, mode)
        : "plain";
      if (nextVisibility !== "hidden") break;
    }
    if (nextIndex > index + 1) {
      output.push({ ...current, runs });
      index = nextIndex - 1;
    } else output.push(block);
  }
  return output;
};

export const resolveParagraphMarks = (blocks: readonly Block[], mode: ChangesMode): Block[] => {
  const out: Block[] = [];
  const work: ResolveWork[] = [];
  const pushBlocks = (input: readonly Block[], target: Block[]): void => {
    for (let index = input.length - 1; index >= 0; index--)
      work.push({ type: "block", block: input[index]!, target });
  };
  pushBlocks(blocks, out);
  while (work.length) {
    const item = work.pop()!;
    switch (item.type) {
      case "block": {
        if (item.block.type === "paragraph") {
          item.target.push(item.block);
          break;
        }
        const rows: TableRow[] = [];
        work.push({ type: "assembleTable", source: item.block, rows, target: item.target });
        for (let index = item.block.rows.length - 1; index >= 0; index--)
          work.push({ type: "row", row: item.block.rows[index]!, target: rows });
        break;
      }
      case "assembleTable":
        item.target.push({ ...item.source, rows: item.rows });
        break;
      case "row": {
        const cells: TableCell[] = [];
        work.push({ type: "assembleRow", source: item.row, cells, target: item.target });
        for (let index = item.row.cells.length - 1; index >= 0; index--)
          work.push({ type: "cell", cell: item.row.cells[index]!, target: cells });
        break;
      }
      case "assembleRow":
        item.target.push({ ...item.source, cells: item.cells });
        break;
      case "cell": {
        const cellBlocks: Block[] = [];
        work.push({
          type: "assembleCell",
          source: item.cell,
          blocks: cellBlocks,
          target: item.target,
        });
        pushBlocks(item.cell.blocks, cellBlocks);
        break;
      }
      case "assembleCell":
        item.target.push({ ...item.source, blocks: finishBlocks(item.blocks, mode) });
        break;
    }
  }
  return finishBlocks(out, mode);
};

const resolveDecoration = (blocks: readonly Block[] | undefined, mode: ChangesMode) => {
  return blocks ? resolveParagraphMarks(blocks, mode) : undefined;
};

export const resolveDocumentParagraphMarks = (
  doc: DocxDocument,
  mode: ChangesMode,
): DocxDocument => {
  const resolveProperties = (properties: SectionProperties): SectionProperties => ({
    ...properties,
    header: resolveDecoration(properties.header, mode),
    firstHeader: resolveDecoration(properties.firstHeader, mode),
    evenHeader: resolveDecoration(properties.evenHeader, mode),
    footer: resolveDecoration(properties.footer, mode),
    firstFooter: resolveDecoration(properties.firstFooter, mode),
    evenFooter: resolveDecoration(properties.evenFooter, mode),
  });
  return {
    ...doc,
    sections: doc.sections.map((section) => ({
      ...section,
      blocks: resolveParagraphMarks(section.blocks, mode),
      properties: resolveProperties(section.properties),
    })),
  };
};
