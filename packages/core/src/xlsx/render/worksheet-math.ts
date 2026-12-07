import type { CellRange } from "../model";

export interface SpillRange {
  readonly to: number;
  readonly bounded: boolean;
}

export const scanSpillRange = (
  from: number,
  columnCount: number,
  isBlocked: (columnIndex: number) => boolean,
): SpillRange => {
  let to = from;
  let bounded = false;
  while (to + 1 < columnCount) {
    if (isBlocked(to + 1)) {
      bounded = true;
      break;
    }
    to += 1;
  }
  return { to, bounded };
};

export const boundedSpillWidth = (
  widths: readonly number[],
  from: number,
  to: number,
  inset: number,
): number => {
  let width = -inset;
  for (let index = from; index <= to; index++) width += widths[index]!;
  return Math.max(0, width);
};

export const stickyColumnOffsets = (
  columns: readonly { readonly stickyLeft?: number }[],
  widths: readonly number[],
  headerWidth: number,
): readonly (number | undefined)[] => {
  const offsets: (number | undefined)[] = Array.from({ length: columns.length });
  let left = headerWidth;
  for (let index = 0; index < columns.length; index++) {
    if (columns[index]!.stickyLeft === undefined) break;
    offsets[index] = left;
    left += widths[index]!;
  }
  return offsets;
};

export const mergeCrossesFreeze = (
  range: CellRange,
  frozen: { readonly rows: number; readonly columns: number },
): boolean =>
  (range.top < frozen.rows && range.bottom >= frozen.rows) ||
  (range.left < frozen.columns && range.right >= frozen.columns);
