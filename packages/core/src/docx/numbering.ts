import { alphabetic, roman } from "../common/numbering";
import { attr, descendants, elements, first } from "./xml";
import type { Block, Table, TableCell, TableRow } from "./model";

interface NumberLevel {
  readonly format: string;
  readonly text: string;
  readonly start: number;
  readonly left?: number;
  readonly hanging?: number;
  readonly font?: string;
  readonly suffix?: "tab" | "space" | "nothing";
}

interface NumberMarker {
  readonly text: string;
  readonly left?: number;
  readonly hanging?: number;
  readonly format: string;
  readonly suffix?: "tab" | "space" | "nothing";
  readonly counters: readonly number[];
}

export interface Numbering {
  level(numId: string, level: number): NumberLevel;
  marker(numId: string, level: number, counters?: readonly number[]): NumberMarker;
}

const integerValue = (value: unknown): number => {
  if (typeof value === "number") return value;
  if (typeof value === "string" && /^[+-]?\d+$/.test(value.trim())) return Number(value);
  return NaN;
};

const validListLevel = (value: unknown): number | undefined => {
  const level = integerValue(value);
  return Number.isInteger(level) && level >= 0 && level <= 8 ? level : undefined;
};

export const safeListLevel = (value: unknown): number => validListLevel(value) ?? 0;

export const safeListStart = (value: unknown): number => {
  const start = integerValue(value);
  return Number.isSafeInteger(start) ? start : 1;
};

const readLevel = (node: Element): NumberLevel => {
  const pPr = first(node, "pPr");
  const ind = first(pPr, "ind");
  const rFonts = first(first(node, "rPr"), "rFonts");
  const left = attr(ind, "left") ?? attr(ind, "start");
  const hanging = attr(ind, "hanging");
  const suffix = attr(first(node, "suff"), "val");
  return {
    format: attr(first(node, "numFmt"), "val") ?? "decimal",
    text: attr(first(node, "lvlText"), "val") ?? "%1.",
    start: safeListStart(attr(first(node, "start"), "val") ?? 1),
    left: left === undefined ? undefined : Number(left) / 20,
    hanging: hanging === undefined ? undefined : Number(hanging) / 20,
    font: attr(rFonts, "ascii") ?? attr(rFonts, "hAnsi"),
    suffix: suffix === "space" || suffix === "nothing" || suffix === "tab" ? suffix : "tab",
  };
};

const formatNumber = (number: number, format: string): string => {
  switch (format) {
    case "bullet":
      return "•";
    case "lowerLetter":
      return alphabetic(number, false);
    case "upperLetter":
      return alphabetic(number, true);
    case "lowerRoman":
      return roman(number).toLowerCase();
    case "upperRoman":
      return roman(number);
    case "decimalFullWidth":
      return String(number).replace(/\d/g, (digit) =>
        String.fromCharCode(digit.charCodeAt(0) + 0xfee0),
      );
    case "japaneseCounting":
      return String(number);
    default:
      return String(number);
  }
};

export const parseNumbering = (doc: Document | undefined): Numbering => {
  const abstract = new Map<string, Map<number, NumberLevel>>();
  const nums = new Map<string, string>();
  const overrides = new Map<string, Map<number, NumberLevel>>();
  if (doc) {
    for (const node of descendants(doc, "abstractNum")) {
      const id = attr(node, "abstractNumId");
      if (!id) continue;
      const levels = new Map<number, NumberLevel>();
      for (const level of elements(node, "lvl")) {
        const index = validListLevel(attr(level, "ilvl") ?? 0);
        if (index !== undefined) levels.set(index, readLevel(level));
      }
      abstract.set(id, levels);
    }
    for (const node of descendants(doc, "num")) {
      const id = attr(node, "numId");
      const abstractId = attr(first(node, "abstractNumId"), "val");
      if (id && abstractId) {
        nums.set(id, abstractId);
        const levels = new Map<number, NumberLevel>();
        for (const override of elements(node, "lvlOverride")) {
          const index = validListLevel(attr(override, "ilvl") ?? 0);
          if (index === undefined) continue;
          const level = first(override, "lvl");
          const start = first(override, "startOverride");
          const value = level ? readLevel(level) : abstract.get(abstractId)?.get(index);
          if (value)
            levels.set(index, {
              ...value,
              start: safeListStart(attr(start, "val") ?? value.start),
            });
        }
        overrides.set(id, levels);
      }
    }
  }
  const level = (numId: string, levelIndex: number): NumberLevel => {
    const index = safeListLevel(levelIndex);
    const abstractId = nums.get(numId);
    return (
      overrides.get(numId)?.get(index) ??
      abstract.get(abstractId ?? "")?.get(index) ?? {
        format: "decimal",
        text: `%${index + 1}.`,
        start: 1,
      }
    );
  };
  return {
    level,
    marker(numId, levelIndex, counters = []) {
      const index = safeListLevel(levelIndex);
      const currentLevel = level(numId, index);
      const values = [...counters];
      if (values[index] === undefined) values[index] = currentLevel.start - 1;
      values[index]++;
      values.length = index + 1;
      const label = currentLevel.text.replace(/%([1-9])/g, (_match, index: string) => {
        const which = Number(index) - 1;
        const referencedLevel = level(numId, which);
        return formatNumber(values[which] ?? referencedLevel.start, referencedLevel.format);
      });
      const bullets: Readonly<Record<string, string>> = {
        "\uf0a7": "▪",
        "\uf0a8": "•",
        "\uf0b7": "•",
        "\uf0d8": "➢",
        "\uf076": "❖",
        "\uf0fc": "✓",
      };
      const marker =
        currentLevel.format === "bullet"
          ? label.replace(/[\ue000-\uf8ff]/gu, (char) => bullets[char] ?? "•")
          : label;
      return {
        text: marker,
        left: currentLevel.left,
        hanging: currentLevel.hanging,
        format: currentLevel.format,
        suffix: currentLevel.suffix,
        counters: values,
      };
    },
  };
};

type MarkerWork =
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

export const assignListMarkers = (blocks: readonly Block[], numbering: Numbering): Block[] => {
  const counters = new Map<string, readonly number[]>();
  const out: Block[] = [];
  const work: MarkerWork[] = [];
  const pushBlocks = (input: readonly Block[], target: Block[]): void => {
    for (let index = input.length - 1; index >= 0; index--)
      work.push({ type: "block", block: input[index]!, target });
  };
  pushBlocks(blocks, out);
  while (work.length) {
    const item = work.pop()!;
    switch (item.type) {
      case "block": {
        const block = item.block;
        if (block.type === "paragraph") {
          if (!block.list) {
            item.target.push(block);
            break;
          }
          const marker = numbering.marker(
            block.list.numId,
            block.list.level,
            counters.get(block.list.numId),
          );
          counters.set(block.list.numId, marker.counters);
          item.target.push({ ...block, list: { ...block.list, marker: marker.text } });
          break;
        }
        const rows: TableRow[] = [];
        work.push({ type: "assembleTable", source: block, rows, target: item.target });
        for (let index = block.rows.length - 1; index >= 0; index--)
          work.push({ type: "row", row: block.rows[index]!, target: rows });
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
        item.target.push({ ...item.source, blocks: item.blocks });
        break;
    }
  }
  return out;
};
