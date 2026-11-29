import { describe, expect, it } from "vite-plus/test";
import { border } from "./borders";
import { mergeLayers, paragraphProperties, parseRunProperties, parseStyles } from "./styles";

describe("DOCX styles", () => {
  it("applies doc defaults, basedOn, and direct run overrides in order", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/><w:i/></w:rPr></w:rPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Base"><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/><w:rPr><w:i w:val="0"/></w:rPr></w:style>
      </w:styles>`,
      "application/xml",
    );
    const styles = parseStyles(doc);
    expect(styles.run("Child")).toMatchObject({ bold: true, italic: false, fontSize: 14 });
    expect(styles.run("Child", undefined, { bold: false })).toMatchObject({
      bold: false,
      fontSize: 14,
    });
  });

  it("lets w:u none cancel an inherited underline", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Underlined"><w:rPr><w:u w:val="single"/></w:rPr></w:style></w:styles>`,
      "application/xml",
    );
    const direct = new DOMParser().parseFromString(
      `<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:u w:val="none"/></w:rPr>`,
      "application/xml",
    ).documentElement;

    expect(
      parseStyles(doc).run("Underlined", undefined, parseRunProperties(direct)).underline,
    ).toBe("none");
  });

  it("falls back to level zero for an out-of-range style list level", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="List"><w:pPr><w:numPr><w:ilvl w:val="999999999999"/><w:numId w:val="4"/></w:numPr></w:pPr></w:style></w:styles>`,
      "application/xml",
    );

    expect(parseStyles(doc).numbering("List")).toEqual({ numId: "4", level: 0 });
  });

  it("resolves theme font references", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="character" w:styleId="Theme"><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/></w:rPr></w:style></w:styles>`,
      "application/xml",
    );
    expect(
      parseStyles(doc, {
        major: "Aptos Display",
        minor: "Aptos",
        majorEastAsia: "Yu Gothic",
        minorEastAsia: "Noto Sans JP",
      }).run(undefined, "Theme").fontFamily,
    ).toBe("Aptos Display");
    expect(
      parseStyles(
        new DOMParser().parseFromString(
          `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="character" w:styleId="EastAsia"><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia"/></w:rPr></w:style></w:styles>`,
          "application/xml",
        ),
        { minorEastAsia: "Noto Sans JP" },
      ).run(undefined, "EastAsia").fontFamily,
    ).toBe("Noto Sans JP");
  });

  it("resolves non-East-Asian theme references used in the East Asian slot", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="character" w:styleId="EastAsia"><w:rPr><w:rFonts w:eastAsiaTheme="minorHAnsi"/></w:rPr></w:style></w:styles>`,
      "application/xml",
    );

    expect(
      parseStyles(doc, { minor: "Aptos", minorEastAsia: "Noto Sans JP" }).run(undefined, "EastAsia")
        .fontFamily,
    ).toBe("Aptos");
  });

  it("cascades Latin and East Asian fonts independently", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>
        <w:style w:type="character" w:styleId="EastAsia"><w:rPr><w:rFonts w:eastAsia="MS Mincho"/></w:rPr></w:style>
      </w:styles>`,
      "application/xml",
    );
    expect(parseStyles(doc, { minor: "Aptos" }).run(undefined, "EastAsia").fontFamily).toBe(
      "Calibri,MS Mincho",
    );
    expect(
      parseStyles(
        new DOMParser().parseFromString(
          `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="character" w:styleId="Empty"><w:rPr><w:b/></w:rPr></w:style></w:styles>`,
          "application/xml",
        ),
        { minor: "Aptos" },
      ).run(undefined, "Empty").fontFamily,
    ).toBe("Aptos");
  });

  it("lets a direct fontFamily override inherited script fonts", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
      "application/xml",
    );
    expect(parseStyles(doc).run(undefined, undefined, { fontFamily: "Arial" }).fontFamily).toBe(
      "Arial",
    );
  });

  it("merges typed nested property layers without replacing inherited sides", () => {
    interface Properties {
      color?: string;
      borders?: { top?: string; left?: string };
    }
    expect(
      mergeLayers<Properties>(
        [
          { color: "red", borders: { top: "solid" } },
          { color: "blue", borders: { left: "dashed" } },
        ],
        ["borders"],
      ),
    ).toEqual({ color: "blue", borders: { top: "solid", left: "dashed" } });
  });

  it("preserves inherited paragraph attributes and defaults a line to auto", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Normal"><w:pPr><w:spacing w:before="100" w:after="120" w:line="300"/></w:pPr></w:style></w:styles>`,
      "application/xml",
    );
    const direct = new DOMParser().parseFromString(
      `<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:spacing w:after="0"/></w:pPr>`,
      "application/xml",
    ).documentElement;
    expect(parseStyles(doc).paragraph("Normal", paragraphProperties(direct))).toMatchObject({
      before: 5,
      after: 0,
      line: 1.25,
      lineRule: "auto",
    });
  });

  it("resolves every style in a deep inheritance chain without repeated ancestor walks", () => {
    const count = 1500;
    const styleNodes = [
      `<w:style w:type="paragraph" w:styleId="S0"><w:rPr><w:sz w:val="20"/></w:rPr></w:style>`,
      ...Array.from({ length: count - 1 }, (_value, index) => {
        const id = index + 1;
        return `<w:style w:type="paragraph" w:styleId="S${id}"><w:basedOn w:val="S${id - 1}"/><w:rPr><w:b w:val="${id % 2}"/></w:rPr></w:style>`;
      }),
    ].join("");
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${styleNodes}</w:styles>`,
      "application/xml",
    );
    let lookups = 0;
    const styles = parseStyles(doc, {}, { onStyleLookup: () => lookups++ });

    for (let index = 0; index < count; index++) expect(styles.run(`S${index}`).fontSize).toBe(10);
    expect(styles.run(`S${count - 1}`).bold).toBe(Boolean((count - 1) % 2));
    expect(lookups).toBeGreaterThan(0);
    expect(lookups).toBeLessThanOrEqual(count * 4);
  });

  it("resolves malformed cyclic style inheritance deterministically", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="B"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="A"/><w:rPr><w:i/></w:rPr></w:style></w:styles>`,
      "application/xml",
    );
    const first = parseStyles(doc);
    const firstA = first.run("A");
    const firstB = first.run("B");
    const second = parseStyles(doc);
    const secondB = second.run("B");
    const secondA = second.run("A");

    expect(firstA).toMatchObject({ bold: true });
    expect(secondA).toEqual(firstA);
    expect(secondB).toEqual(firstB);
  });

  it("resolves shared borders and table-style inheritance", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="table" w:styleId="Base"><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="auto"/><w:right w:val="double" w:sz="8"/></w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tcPr><w:shd w:fill="ABCDEF"/></w:tcPr></w:style><w:style w:type="table" w:default="1" w:styleId="TableGrid"><w:basedOn w:val="Base"/><w:tblPr><w:tblBorders><w:top w:val="nil"/></w:tblBorders></w:tblPr></w:style></w:styles>`,
      "application/xml",
    );
    const styles = parseStyles(doc);
    expect(styles.table("").borders).toEqual({});
    expect(styles.table("").margins).toEqual({});
    const table = styles.table();
    expect(table.borders).toMatchObject({
      top: "none",
      right: expect.stringContaining("double"),
    });
    expect(table.margins?.left).toBe(5.4);
    expect(table.cellShading).toBe("#ABCDEF");
    expect(border(undefined)).toBeUndefined();
    const right = doc.getElementsByTagName("w:right")[0];
    const inheritedTop = doc.getElementsByTagName("w:top")[1];
    expect(border(right)).toContain("currentColor");
    expect(border(right)).toContain("double");
    expect(border(inheritedTop)).toBe("none");
  });

  it("returns copies of cached table and numbering results", () => {
    const doc = new DOMParser().parseFromString(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="List"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr></w:style><w:style w:type="table" w:default="1" w:styleId="TableGrid"><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/></w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`,
      "application/xml",
    );
    const styles = parseStyles(doc);
    const table = styles.table();
    const numbering = styles.numbering("List");
    table.borders.top = "mutated";
    table.margins.left = 99;
    numbering.numId = "mutated";

    expect(styles.table().borders.top).toContain("solid");
    expect(styles.table().margins.left).toBe(5.4);
    expect(styles.numbering("List").numId).toBe("4");
  });
});
