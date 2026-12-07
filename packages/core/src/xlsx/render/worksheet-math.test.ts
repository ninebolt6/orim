import { describe, expect, it } from "vite-plus/test";
import {
  boundedSpillWidth,
  mergeCrossesFreeze,
  scanSpillRange,
  stickyColumnOffsets,
} from "./worksheet-math";

describe("XLSX worksheet render math", () => {
  it("scans a spill range until a blocking cell and reports unbounded ends", () => {
    const blocked = scanSpillRange(0, 5, (column) => column === 3);
    expect(blocked).toEqual({ to: 2, bounded: true });
    expect(scanSpillRange(0, 3, () => false)).toEqual({ to: 2, bounded: false });
    expect(scanSpillRange(2, 3, () => false)).toEqual({ to: 2, bounded: false });
  });

  it("computes bounded spill width across all spanned columns minus indentation", () => {
    expect(boundedSpillWidth([40, 50, 60], 0, 2, 9)).toBe(141);
    expect(boundedSpillWidth([4, 3], 0, 1, 20)).toBe(0);
  });

  it("computes cumulative sticky offsets until the first non-sticky column", () => {
    const columns = [{ stickyLeft: 48 }, { stickyLeft: 88 }, {}, { stickyLeft: 999 }];
    expect(stickyColumnOffsets(columns, [40, 55, 70, 90], 48)).toEqual([
      48,
      88,
      undefined,
      undefined,
    ]);
  });

  it("detects merges crossing either freeze boundary", () => {
    const frozen = { rows: 2, columns: 3 };
    expect(mergeCrossesFreeze({ top: 1, left: 0, bottom: 2, right: 0 }, frozen)).toBe(true);
    expect(mergeCrossesFreeze({ top: 0, left: 2, bottom: 0, right: 3 }, frozen)).toBe(true);
    expect(mergeCrossesFreeze({ top: 0, left: 0, bottom: 1, right: 2 }, frozen)).toBe(false);
    expect(mergeCrossesFreeze({ top: 2, left: 3, bottom: 3, right: 4 }, frozen)).toBe(false);
  });
});
