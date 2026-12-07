import { safeHref } from "../common/sanitize";
import { hasValue, type Cell, type CellRange, type CellStyle, type Worksheet } from "./model";

export const MAX_ROWS = 5000;
export const MAX_COLUMNS = 200;
export const MAX_CELLS = 20_000;
export const HEADER_HEIGHT = 24;
export const HEADER_WIDTH = 48;

interface LayoutRow {
  readonly index: number;
  readonly height: number;
  readonly stickyTop?: number;
}

interface LayoutColumn {
  readonly index: number;
  readonly width: number;
  readonly style?: CellStyle;
  readonly stickyLeft?: number;
}

interface LayoutMerge {
  readonly range: CellRange;
  readonly anchorRow: number;
  readonly anchorColumn: number;
  readonly rowSpan: number;
  readonly columnSpan: number;
  readonly cell?: Cell;
}

export interface WorksheetLayout {
  readonly rows: readonly LayoutRow[];
  readonly columns: readonly LayoutColumn[];
  readonly merges: readonly LayoutMerge[];
  readonly truncated: boolean;
  readonly rowAt: ReadonlyMap<number, LayoutRow>;
  readonly columnAt: ReadonlyMap<number, LayoutColumn>;
  readonly mergeAt: ReadonlyMap<string, LayoutMerge>;
  readonly covered: ReadonlySet<string>;
  readonly hyperlinks: ReadonlyMap<string, string>;
}

export const visibleSpan = (
  items: readonly { readonly index: number }[],
  start: number,
  end: number,
): readonly [from: number, to: number] => {
  let low = 0;
  let high = items.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (items[middle]!.index < start) low = middle + 1;
    else high = middle;
  }
  const from = low;
  high = items.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (items[middle]!.index <= end) low = middle + 1;
    else high = middle;
  }
  return [from, low];
};

const key = (row: number, column: number): string => `${row}:${column}`;

interface VisibleRangeProjection {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
}

const projectVisibleRange = (
  rows: readonly LayoutRow[],
  columns: readonly LayoutColumn[],
  range: CellRange,
): VisibleRangeProjection | undefined => {
  const [top, bottom] = visibleSpan(rows, range.top, range.bottom);
  const [left, right] = visibleSpan(columns, range.left, range.right);
  return top < bottom && left < right ? { top, bottom, left, right } : undefined;
};

const hasStyledExtent = (style: CellStyle | undefined): boolean =>
  Boolean(style?.fill || (style && Object.keys(style.border).length));

const extendsExtent = (cell: Cell): boolean => hasValue(cell.value) || hasStyledExtent(cell.style);

const cellMap = (worksheet: Worksheet): Map<string, Cell> => {
  const result = new Map<string, Cell>();
  for (const row of worksheet.rows)
    for (const cell of row.cells) result.set(key(row.index, cell.column), cell);
  return result;
};

const columnRange = (worksheet: Worksheet, column: number) => {
  return worksheet.columns.find((range) => range.min <= column && column <= range.max);
};

interface WorksheetExtent {
  readonly bottom: number;
  readonly right: number;
}

const worksheetExtent = (worksheet: Worksheet): WorksheetExtent => {
  let bottom = Math.max(-1, worksheet.frozen.rows - 1);
  let right = Math.max(-1, worksheet.frozen.columns - 1);
  let styledExtent = false;
  for (const range of worksheet.merges) {
    bottom = Math.max(bottom, range.bottom);
    right = Math.max(right, range.right);
  }
  for (const row of worksheet.rows) {
    if (hasStyledExtent(row.style)) {
      styledExtent = true;
      bottom = Math.max(bottom, row.index);
    }
    for (const cell of row.cells) {
      if (extendsExtent(cell)) {
        bottom = Math.max(bottom, row.index);
        right = Math.max(right, cell.column);
      }
    }
  }
  for (const range of worksheet.columns) {
    if (range.max < 16383 && hasStyledExtent(range.style)) {
      styledExtent = true;
      right = Math.max(right, range.max);
    }
  }
  if (styledExtent && bottom >= 0 && right < 0) right = 0;
  if (styledExtent && right >= 0 && bottom < 0) bottom = 0;
  return { bottom, right };
};

interface VisibleAxes {
  readonly rows: readonly LayoutRow[];
  readonly columns: readonly LayoutColumn[];
  readonly truncated: boolean;
}

const buildVisibleAxes = (worksheet: Worksheet, extent: WorksheetExtent): VisibleAxes => {
  let truncated = worksheet.truncated === true;
  const columns: LayoutColumn[] = [];
  for (let index = 0; index <= extent.right; index++) {
    if (index >= MAX_COLUMNS) {
      truncated = true;
      break;
    }
    const source = columnRange(worksheet, index);
    if (source?.hidden) continue;
    columns.push({
      index,
      width: source?.width ?? worksheet.defaultColumnWidth,
      ...(source?.style ? { style: source.style } : {}),
    });
  }
  const maxRows = Math.min(
    MAX_ROWS,
    Math.max(1, Math.floor(MAX_CELLS / Math.max(1, columns.length))),
  );
  const rowsByIndex = new Map(worksheet.rows.map((row) => [row.index, row]));
  const rows: LayoutRow[] = [];
  for (let index = 0; index <= extent.bottom; index++) {
    if (rowsByIndex.get(index)?.hidden) continue;
    if (rows.length >= maxRows) {
      truncated = true;
      break;
    }
    const source = rowsByIndex.get(index);
    rows.push({
      index,
      height: source?.height ?? worksheet.defaultRowHeight,
    });
  }
  return { rows, columns, truncated };
};

interface FrozenAxes extends VisibleAxes {
  readonly rowAt: ReadonlyMap<number, LayoutRow>;
  readonly columnAt: ReadonlyMap<number, LayoutColumn>;
}

const applyFrozenOffsets = (axes: VisibleAxes, worksheet: Worksheet): FrozenAxes => {
  let topOffset = worksheet.showHeaders ? HEADER_HEIGHT : 0;
  const rows = axes.rows.map((row) => {
    if (row.index >= worksheet.frozen.rows) return row;
    const frozenRow = { ...row, stickyTop: topOffset };
    topOffset += (row.height * 4) / 3;
    return frozenRow;
  });
  let leftOffset = worksheet.showHeaders ? HEADER_WIDTH : 0;
  const columns = axes.columns.map((column) => {
    if (column.index >= worksheet.frozen.columns) return column;
    const frozenColumn = { ...column, stickyLeft: leftOffset };
    leftOffset += column.width;
    return frozenColumn;
  });
  return {
    rows,
    columns,
    truncated: axes.truncated,
    rowAt: new Map(rows.map((row) => [row.index, row])),
    columnAt: new Map(columns.map((column) => [column.index, column])),
  };
};

interface MergeProjection {
  readonly merges: readonly LayoutMerge[];
  readonly mergeAt: ReadonlyMap<string, LayoutMerge>;
  readonly covered: ReadonlySet<string>;
  readonly truncated: boolean;
}

const projectMerges = (
  worksheet: Worksheet,
  rows: readonly LayoutRow[],
  columns: readonly LayoutColumn[],
  cells: ReadonlyMap<string, Cell>,
  truncated: boolean,
): MergeProjection => {
  const merges: LayoutMerge[] = [];
  const mergeAt = new Map<string, LayoutMerge>();
  const covered = new Set<string>();
  const cellCount = rows.length * columns.length;
  const occupied = new Uint8Array(cellCount);
  // Valid merge ranges do not overlap, so their visible areas fit within the grid.
  let mergeScans = 0;
  let mergeTruncated = truncated;
  for (const range of worksheet.merges) {
    const projection = projectVisibleRange(rows, columns, range);
    if (!projection) continue;
    const rowSpan = projection.bottom - projection.top;
    const columnSpan = projection.right - projection.left;
    const area = rowSpan * columnSpan;
    if (mergeScans + area > cellCount) {
      mergeTruncated = true;
      break;
    }
    mergeScans += area;
    let overlaps = false;
    for (let rowPosition = projection.top; rowPosition < projection.bottom; rowPosition++) {
      for (
        let columnPosition = projection.left;
        columnPosition < projection.right;
        columnPosition++
      ) {
        if (occupied[rowPosition * columns.length + columnPosition]) {
          overlaps = true;
          break;
        }
      }
      if (overlaps) break;
    }
    if (overlaps) continue;
    const anchorRow = rows[projection.top]!.index;
    const anchorColumn = columns[projection.left]!.index;
    const merge: LayoutMerge = {
      range,
      anchorRow,
      anchorColumn,
      rowSpan,
      columnSpan,
      cell: cells.get(key(range.top, range.left)),
    };
    merges.push(merge);
    mergeAt.set(key(anchorRow, anchorColumn), merge);
    for (let rowPosition = projection.top; rowPosition < projection.bottom; rowPosition++) {
      const rowIndex = rows[rowPosition]!.index;
      for (
        let columnPosition = projection.left;
        columnPosition < projection.right;
        columnPosition++
      ) {
        occupied[rowPosition * columns.length + columnPosition] = 1;
        if (rowPosition !== projection.top || columnPosition !== projection.left) {
          covered.add(key(rowIndex, columns[columnPosition]!.index));
        }
      }
    }
  }
  return { merges, mergeAt, covered, truncated: mergeTruncated };
};

interface HyperlinkProjection {
  readonly hyperlinks: ReadonlyMap<string, string>;
  readonly truncated: boolean;
}

const projectHyperlinks = (
  worksheet: Worksheet,
  rows: readonly LayoutRow[],
  columns: readonly LayoutColumn[],
  covered: ReadonlySet<string>,
  truncated: boolean,
): HyperlinkProjection => {
  const hyperlinks = new Map<string, string>();
  const cellCount = rows.length * columns.length;
  // Allow limited overlapping hyperlink ranges while bounding pathological rescanning.
  const hyperlinkScanLimit = cellCount * 4;
  let hyperlinkScans = 0;
  let hyperlinkTruncated = truncated;
  for (const link of worksheet.hyperlinks) {
    if (hyperlinks.size >= cellCount - covered.size) break;
    const href = safeHref(link.href);
    if (!href) continue;
    const projection = projectVisibleRange(rows, columns, link.range);
    if (!projection) continue;
    const area = (projection.bottom - projection.top) * (projection.right - projection.left);
    if (hyperlinkScans + area > hyperlinkScanLimit) {
      hyperlinkTruncated = true;
      break;
    }
    hyperlinkScans += area;
    for (let rowPosition = projection.top; rowPosition < projection.bottom; rowPosition++) {
      const rowIndex = rows[rowPosition]!.index;
      for (
        let columnPosition = projection.left;
        columnPosition < projection.right;
        columnPosition++
      ) {
        const cellKey = key(rowIndex, columns[columnPosition]!.index);
        if (!covered.has(cellKey) && !hyperlinks.has(cellKey)) hyperlinks.set(cellKey, href);
      }
    }
  }
  return { hyperlinks, truncated: hyperlinkTruncated };
};

export const computeLayout = (worksheet: Worksheet): WorksheetLayout => {
  const axes = applyFrozenOffsets(
    buildVisibleAxes(worksheet, worksheetExtent(worksheet)),
    worksheet,
  );
  const mergeProjection = projectMerges(
    worksheet,
    axes.rows,
    axes.columns,
    cellMap(worksheet),
    axes.truncated,
  );
  const hyperlinkProjection = projectHyperlinks(
    worksheet,
    axes.rows,
    axes.columns,
    mergeProjection.covered,
    mergeProjection.truncated,
  );
  return {
    rows: axes.rows,
    columns: axes.columns,
    merges: mergeProjection.merges,
    truncated: hyperlinkProjection.truncated,
    rowAt: axes.rowAt,
    columnAt: axes.columnAt,
    mergeAt: mergeProjection.mergeAt,
    covered: mergeProjection.covered,
    hyperlinks: hyperlinkProjection.hyperlinks,
  };
};

export const layoutKey = key;
