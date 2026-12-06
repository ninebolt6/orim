import { describe, expect, it } from "vite-plus/test";
import { parseDocx } from "../parse";
import type { DocxDocument } from "../model";
import { renderDocument } from "../index";
import "./styles.css";
import sampleUrl from "../../../../../fixtures/sample.docx?url";

const sampleDocument = async (): Promise<DocxDocument> => {
  const response = await fetch(sampleUrl);
  return parseDocx(await response.blob());
};

const createContainer = (): HTMLDivElement => {
  const container = document.createElement("div");
  document.body.append(container);
  return container;
};

const singlePageDocument = (): DocxDocument => ({
  sections: [
    {
      properties: {
        width: 595,
        height: 842,
        orientation: "portrait",
        margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
      },
      blocks: [
        {
          type: "paragraph",
          properties: {},
          runs: [{ type: "text", text: "A page that should fit its container." }],
        },
      ],
    },
  ],
  comments: [],
  imageParts: {},
});

const twoShortPageDocument = (): DocxDocument => {
  const paragraph = (text: string, pageBreakBefore = false) => ({
    type: "paragraph" as const,
    properties: pageBreakBefore ? { pageBreakBefore: true } : {},
    runs: [{ type: "text" as const, text }],
  });
  return {
    sections: [
      {
        properties: {
          width: 595,
          height: 400,
          orientation: "portrait",
          margins: { top: 30, right: 30, bottom: 30, left: 30, header: 10, footer: 10 },
        },
        blocks: [
          ...Array.from({ length: 10 }, () => paragraph("page one fill ".repeat(12))),
          paragraph("page two fill ".repeat(12), true),
          ...Array.from({ length: 9 }, () => paragraph("page two fill ".repeat(12))),
        ],
      },
    ],
    comments: [],
    imageParts: {},
  };
};

const shortPageDocument = (height = 260): DocxDocument => ({
  sections: [
    {
      properties: {
        width: 595,
        height,
        orientation: "portrait",
        margins: { top: 30, right: 30, bottom: 30, left: 30, header: 10, footer: 10 },
      },
      blocks: [
        {
          type: "paragraph",
          properties: {},
          runs: [{ type: "text", text: "A short page that scales with its container." }],
        },
      ],
    },
  ],
  comments: [],
  imageParts: {},
});

const commentedShortPageDocument = (): DocxDocument => {
  const document = shortPageDocument();
  return {
    ...document,
    sections: [
      {
        ...document.sections[0],
        blocks: [
          {
            type: "paragraph",
            properties: {},
            runs: [{ type: "text", text: "A commented short page.", comments: ["0"] }],
          },
        ],
      },
    ],
    comments: [
      {
        id: "0",
        author: "Aiko",
        paragraphs: [
          {
            type: "paragraph",
            properties: {},
            runs: [{ type: "text", text: "Review this passage." }],
          },
        ],
      },
    ],
  };
};

const deletedParagraphDocument = (): DocxDocument => ({
  sections: [
    {
      properties: {
        width: 595,
        height: 260,
        orientation: "portrait",
        margins: { top: 30, right: 30, bottom: 30, left: 30, header: 10, footer: 10 },
      },
      blocks: Array.from({ length: 20 }, () => ({
        type: "paragraph" as const,
        properties: { change: { kind: "del" as const, author: "Aiko", date: "" } },
        runs: [
          {
            type: "text" as const,
            text: "deleted text ".repeat(8),
            change: { kind: "del" as const, author: "Aiko", date: "" },
          },
        ],
      })),
    },
  ],
  comments: [],
  imageParts: {},
});

const deletedTextDocument = (): DocxDocument => {
  return {
    sections: [
      {
        properties: {
          width: 595,
          height: 842,
          orientation: "portrait",
          margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
        },
        blocks: Array.from({ length: 80 }, () => ({
          type: "paragraph" as const,
          properties: {},
          runs: [
            {
              type: "text" as const,
              text: "Deleted content fills this paragraph with enough repeated words to wrap across several lines. ".repeat(
                5,
              ),
              change: { kind: "del" as const, author: "Aiko", date: "" },
            },
          ],
        })),
      },
    ],
    comments: [],
    imageParts: {},
  };
};

const tableAfterContentDocument = (): DocxDocument => {
  const paragraph = (text: string) => ({
    type: "paragraph" as const,
    properties: {},
    runs: [{ type: "text" as const, text }],
  });
  return {
    sections: [
      {
        properties: {
          width: 595,
          height: 842,
          orientation: "portrait",
          margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
        },
        blocks: [
          ...Array.from({ length: 24 }, (_, index) =>
            paragraph(`Leading paragraph ${index + 1} `.repeat(8)),
          ),
          {
            type: "table",
            widths: ["50%", "50%"],
            rows: [
              {
                header: true,
                cells: [
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph("Header A")] },
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph("Header B")] },
                ],
              },
              ...Array.from({ length: 30 }, (_, index) => ({
                cells: [
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph(`Body row ${index + 1}`)] },
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph(`Value ${index + 1}`)] },
                ],
              })),
            ],
          },
        ],
      },
    ],
    comments: [],
    imageParts: {},
  };
};

const longTableDocument = (): DocxDocument => {
  const paragraph = (text: string) => ({
    type: "paragraph" as const,
    properties: {},
    runs: [{ type: "text" as const, text }],
  });
  return {
    sections: [
      {
        properties: {
          width: 595,
          height: 842,
          orientation: "portrait",
          margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
        },
        blocks: [
          {
            type: "table",
            widths: ["50%", "50%"],
            rows: [
              {
                header: true,
                cells: [
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph("Header")] },
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph("Value")] },
                ],
              },
              ...Array.from({ length: 300 }, (_, index) => ({
                cells: [
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph(`Body row ${index + 1}`)] },
                  { gridSpan: 1, rowSpan: 1, blocks: [paragraph(`Value ${index + 1}`)] },
                ],
              })),
            ],
          },
        ],
      },
    ],
    comments: [],
    imageParts: {},
  };
};

const interleavedHeaderDocument = (
  bodyRowCount = 300,
  withLeadingParagraph = false,
): DocxDocument => {
  const base = longTableDocument();
  const section = base.sections[0]!;
  const table = section.blocks[0];
  if (table?.type !== "table") throw new Error("Expected a table block.");
  const bodyRows = table.rows.slice(1, bodyRowCount + 1);
  const paragraph = (text: string) => ({
    type: "paragraph" as const,
    properties: {},
    runs: [{ type: "text" as const, text }],
  });
  const middleHeader = {
    header: true,
    cells: [
      { gridSpan: 1, rowSpan: 1, blocks: [paragraph("Middle header")] },
      { gridSpan: 1, rowSpan: 1, blocks: [paragraph("Middle value")] },
    ],
  };
  const middleIndex = Math.floor(bodyRows.length / 2);
  const blocks = [
    ...(withLeadingParagraph
      ? [
          {
            type: "paragraph" as const,
            properties: { after: 80 },
            runs: [{ type: "text" as const, text: "Preceding paragraph" }],
          },
        ]
      : []),
    {
      ...table,
      rows: [
        table.rows[0]!,
        ...bodyRows.slice(0, middleIndex),
        middleHeader,
        ...bodyRows.slice(middleIndex),
      ],
    },
  ];
  return {
    ...base,
    sections: [
      {
        ...section,
        properties: withLeadingParagraph
          ? {
              ...section.properties,
              height: 120,
              margins: { ...section.properties.margins, top: 10, bottom: 10 },
            }
          : section.properties,
        blocks,
      },
    ],
  };
};

describe("sample DOCX in Chromium", () => {
  it("uses portrait and landscape page geometry without overflow", async () => {
    const container = createContainer();
    const rendered = renderDocument(await sampleDocument(), container);
    const pages = Array.from(container.querySelectorAll<HTMLElement>(".orim-page"));
    expect(pages).toHaveLength(7);
    expect(pages[0].offsetWidth).toBeLessThan(pages[0].offsetHeight);
    expect(pages.at(-1)!.offsetWidth).toBeGreaterThan(pages.at(-1)!.offsetHeight);
    expect(Math.abs(pages[0].offsetWidth - (595.3 * 96) / 72)).toBeLessThan(2);
    for (const page of pages) {
      const content = page.querySelector<HTMLElement>(".orim-content")!;
      expect(content.scrollHeight).toBeLessThanOrEqual(content.clientHeight + 1);
    }
    rendered.destroy();
    container.remove();
  });

  it("scales pages down to fit the container width and follows resizing", async () => {
    const container = createContainer();
    container.style.width = "420px";
    const rendered = renderDocument(singlePageDocument(), container, {
      comments: false,
    });
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const wrapper = container.querySelector<HTMLElement>(".orim-page-wrap")!;
    const availableWidth = () => {
      const style = getComputedStyle(pagesRoot);
      return pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    };
    const naturalWidth = (595 * 96) / 72;
    const scale = () => Number.parseFloat(wrapper.style.getPropertyValue("--orim-fit-scale"));
    expect(Math.abs(wrapper.getBoundingClientRect().width - availableWidth())).toBeLessThan(1);
    expect(scale()).toBeCloseTo(availableWidth() / naturalWidth, 3);

    container.style.width = "620px";
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(Math.abs(wrapper.getBoundingClientRect().width - availableWidth())).toBeLessThan(1);
    expect(scale()).toBeCloseTo(availableWidth() / naturalWidth, 3);

    rendered.destroy();
    container.remove();
  });

  it("applies a fixed numeric zoom independently of resizing", async () => {
    const container = createContainer();
    container.style.width = "620px";
    const rendered = renderDocument(singlePageDocument(), container, {
      comments: false,
      zoom: 0.5,
    });
    const wrapper = container.querySelector<HTMLElement>(".orim-page-wrap")!;
    const scale = () => Number.parseFloat(wrapper.style.getPropertyValue("--orim-fit-scale"));
    const naturalWidth = (595 * 96) / 72;
    expect(scale()).toBeCloseTo(0.5, 5);
    expect(Math.abs(wrapper.getBoundingClientRect().width - naturalWidth * 0.5)).toBeLessThan(1);

    container.style.width = "420px";
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(scale()).toBeCloseTo(0.5, 5);
    expect(Math.abs(wrapper.getBoundingClientRect().width - naturalWidth * 0.5)).toBeLessThan(1);
    rendered.destroy();
    container.remove();
  });

  it("scales mixed-orientation pages by their own width", async () => {
    const container = createContainer();
    container.style.width = "620px";
    const rendered = renderDocument(await sampleDocument(), container, {
      comments: false,
      zoom: "fit-width",
    });
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const wrappers = Array.from(container.querySelectorAll<HTMLElement>(".orim-page-wrap"));
    const portrait = wrappers[0];
    const landscape = wrappers.at(-1)!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const scaleOf = (wrapper: HTMLElement) =>
      Number.parseFloat(wrapper.style.getPropertyValue("--orim-fit-scale"));

    expect(Math.abs(portrait.getBoundingClientRect().width - available)).toBeLessThan(1);
    expect(Math.abs(landscape.getBoundingClientRect().width - available)).toBeLessThan(1);
    expect(scaleOf(portrait)).toBeGreaterThan(scaleOf(landscape));
    rendered.destroy();
    container.remove();
  });

  it("uses a stable scrollbar-independent width in fixed-height embeds", async () => {
    const container = createContainer();
    container.style.width = "420px";
    container.style.height = "310px";
    container.style.boxSizing = "border-box";
    container.style.overflowY = "auto";
    const rendered = renderDocument(deletedParagraphDocument(), container, {
      comments: false,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 100));
    const markupScale = scale();
    const scrollbarWidth = container.offsetWidth - container.clientWidth;

    rendered.update({ changes: "final" });
    await new Promise((resolve) => setTimeout(resolve, 100));
    const finalScale = scale();
    await new Promise((resolve) => setTimeout(resolve, 50));

    expect(scale()).toBeCloseTo(finalScale, 5);
    if (scrollbarWidth > 0) expect(finalScale).toBeGreaterThan(markupScale);
    else expect(finalScale).toBeCloseTo(markupScale, 5);
    expect(container.scrollWidth).toBeLessThanOrEqual(container.clientWidth + 1);
    rendered.destroy();
    container.remove();
  });

  it("expands the initial scale when the wider width fits", async () => {
    const container = createContainer();
    container.style.width = "420px";
    container.style.height = "310px";
    container.style.boxSizing = "border-box";
    container.style.overflowY = "auto";
    const rendered = renderDocument(shortPageDocument(), container, {
      comments: false,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 250));

    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    expect(scale()).toBeCloseTo(available / ((595 * 96) / 72), 3);
    expect(container.scrollWidth).toBeLessThanOrEqual(container.clientWidth + 1);
    rendered.destroy();
    container.remove();
  });

  it("follows small host width increases", async () => {
    const container = createContainer();
    container.style.width = "420px";
    const rendered = renderDocument(shortPageDocument(), container, {
      comments: false,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 100));
    const initialScale = scale();

    container.style.width = "440px";
    await new Promise((resolve) => setTimeout(resolve, 100));
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    expect(scale()).toBeGreaterThan(initialScale);
    expect(scale()).toBeCloseTo(available / ((595 * 96) / 72), 3);
    rendered.destroy();
    container.remove();
  });

  it("uses the wider width after comments are hidden", async () => {
    const container = createContainer();
    container.style.width = "420px";
    container.style.height = "310px";
    container.style.boxSizing = "border-box";
    container.style.overflowY = "auto";
    const rendered = renderDocument(commentedShortPageDocument(), container, {
      comments: true,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 150));

    rendered.update({ comments: false });
    await new Promise((resolve) => setTimeout(resolve, 150));
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    expect(scale()).toBeCloseTo(available / ((595 * 96) / 72), 3);
    expect(container.scrollWidth).toBeLessThanOrEqual(container.clientWidth + 1);
    rendered.destroy();
    container.remove();
  });

  it("settles after one width probe in max-height embeds", async () => {
    const container = createContainer();
    container.style.width = "420px";
    container.style.maxHeight = "310px";
    container.style.boxSizing = "border-box";
    container.style.overflowY = "auto";
    const rendered = renderDocument(shortPageDocument(430), container, {
      comments: false,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 350));
    const changes: string[] = [];
    let lastScale = scale();
    const mutationObserver = new MutationObserver(() => {
      const nextScale = scale();
      if (nextScale !== lastScale) {
        changes.push(`${lastScale}:${nextScale}`);
        lastScale = nextScale;
      }
    });
    mutationObserver.observe(container, {
      subtree: true,
      attributes: true,
      attributeFilter: ["style"],
    });
    await new Promise((resolve) => setTimeout(resolve, 300));
    mutationObserver.disconnect();

    expect(changes).toEqual([]);
    const probe = document.createElement("div");
    probe.style.cssText =
      "position:absolute;visibility:hidden;width:100px;height:100px;overflow:scroll";
    document.body.append(probe);
    const classicScrollbarWidth = probe.offsetWidth - probe.clientWidth;
    probe.remove();
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const naturalWidth = (595 * 96) / 72;
    expect(scale()).toBeCloseTo((available - classicScrollbarWidth) / naturalWidth, 3);
    expect(container.scrollWidth).toBeLessThanOrEqual(container.clientWidth + 1);
    rendered.destroy();
    container.remove();
  });

  it("keeps a stable scale with page scrolling", async () => {
    const container = createContainer();
    container.style.width = "100%";
    const probe = document.createElement("div");
    probe.style.cssText =
      "position:absolute;visibility:hidden;width:100px;height:100px;overflow:scroll";
    document.body.append(probe);
    const classicScrollbarWidth = probe.offsetWidth - probe.clientWidth;
    probe.remove();

    const pagesPadding = 48;
    const viewportScrollbarWidth = Math.max(
      0,
      window.innerWidth - document.documentElement.clientWidth,
    );
    const fullWidth = container.clientWidth - pagesPadding + viewportScrollbarWidth;
    const naturalWidth = fullWidth * 1.2;
    const fullScale = fullWidth / naturalWidth;
    const heightOutsideViewer =
      container.getBoundingClientRect().top +
      window.scrollY +
      (parseFloat(getComputedStyle(document.body).marginBottom) || 0);
    const viewportCapacity = window.innerHeight - heightOutsideViewer;
    const naturalHeight = Math.max(100, (viewportCapacity + 4 - pagesPadding) / fullScale);
    const dynamicPageDocument: DocxDocument = {
      sections: [
        {
          properties: {
            width: (naturalWidth * 72) / 96,
            height: (naturalHeight * 72) / 96,
            orientation: "portrait",
            margins: { top: 48, right: 48, bottom: 48, left: 48, header: 20, footer: 20 },
          },
          blocks: [
            {
              type: "paragraph",
              properties: {},
              runs: [{ type: "text", text: "A page sized to the viewport scrolling threshold." }],
            },
          ],
        },
      ],
      comments: [],
      imageParts: {},
    };

    const rendered = renderDocument(dynamicPageDocument, container, {
      comments: false,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 100));
    const samples = [scale()];
    for (let index = 0; index < 10; index++) {
      await new Promise((resolve) => setTimeout(resolve, 20));
      samples.push(scale());
    }

    expect(new Set(samples).size).toBe(1);
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    expect(scale()).toBeCloseTo((available - classicScrollbarWidth) / naturalWidth, 3);
    expect(document.documentElement.scrollWidth).toBeLessThanOrEqual(
      document.documentElement.clientWidth + 1,
    );
    rendered.destroy();
    container.remove();
  });

  it("keeps a stable scale inside an outer scroller", async () => {
    const outer = createContainer();
    outer.style.width = "420px";
    outer.style.height = "560px";
    outer.style.boxSizing = "border-box";
    outer.style.overflowY = "auto";
    const container = document.createElement("div");
    container.style.width = "100%";
    outer.append(container);
    const rendered = renderDocument(twoShortPageDocument(), container, {
      comments: false,
      zoom: "fit-width",
    });
    const scale = () =>
      Number.parseFloat(
        container
          .querySelector<HTMLElement>(".orim-page-wrap")!
          .style.getPropertyValue("--orim-fit-scale"),
      );
    await new Promise((resolve) => setTimeout(resolve, 100));
    const samples = [scale()];
    for (let index = 0; index < 10; index++) {
      await new Promise((resolve) => setTimeout(resolve, 20));
      samples.push(scale());
    }

    expect(new Set(samples).size).toBe(1);
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const naturalWidth = (595 * 96) / 72;
    const probe = document.createElement("div");
    probe.style.cssText =
      "position:absolute;visibility:hidden;width:100px;height:100px;overflow:scroll";
    document.body.append(probe);
    const classicScrollbarWidth = probe.offsetWidth - probe.clientWidth;
    probe.remove();
    const expectedWidth = available - classicScrollbarWidth;
    expect(scale()).toBeCloseTo(expectedWidth / naturalWidth, 3);
    expect(container.scrollWidth).toBeLessThanOrEqual(container.clientWidth + 1);
    if (classicScrollbarWidth > 0) {
      outer.style.height = "580px";
      await new Promise((resolve) => setTimeout(resolve, 100));
      expect(scale()).toBeCloseTo(available / naturalWidth, 3);
    }
    rendered.destroy();
    outer.remove();
  });

  it("includes the comment lane when fitting pages to the container width", () => {
    const container = createContainer();
    container.style.width = "420px";
    const rendered = renderDocument(singlePageDocument(), container, { zoom: "fit-width" });
    const pagesRoot = container.querySelector<HTMLElement>(".orim-pages")!;
    const wrapper = container.querySelector<HTMLElement>(".orim-page-wrap")!;
    const lane = container.querySelector<HTMLElement>(".orim-page-comments")!;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);

    expect(Math.abs(wrapper.getBoundingClientRect().width - available)).toBeLessThan(1);
    expect(lane.getBoundingClientRect().right).toBeLessThanOrEqual(
      wrapper.getBoundingClientRect().right + 1,
    );
    rendered.destroy();
    container.remove();
  });

  it("continues the long table and repeats its header", async () => {
    const container = createContainer();
    const rendered = renderDocument(await sampleDocument(), container);
    const tableParts = Array.from(container.querySelectorAll<HTMLTableElement>(".orim-table"));
    expect(tableParts.length).toBeGreaterThanOrEqual(2);
    expect(
      tableParts.filter((table) => table.querySelector('[data-orim-header="true"]')).length,
    ).toBeGreaterThanOrEqual(2);
    rendered.destroy();
    container.remove();
  });

  it("conserves table body rows when a table follows preceding content", async () => {
    const container = createContainer();
    const rendered = renderDocument(tableAfterContentDocument(), container);
    const tables = Array.from(container.querySelectorAll<HTMLTableElement>(".orim-table"));
    const rows = tables.flatMap((table) =>
      Array.from(table.rows)
        .filter((row) => row.dataset.orimHeader !== "true")
        .map((row) => row.textContent?.trim() ?? ""),
    );
    expect(tables.length).toBeGreaterThan(1);
    expect(
      tables.filter((table) => table.querySelector('[data-orim-header="true"]')).length,
    ).toBeGreaterThan(1);
    expect(rows).toEqual(
      Array.from({ length: 30 }, (_, index) => `Body row ${index + 1}Value ${index + 1}`),
    );
    expect(new Set(rows).size).toBe(30);
    rendered.destroy();
    container.remove();
  });

  it("conserves and fills pages when splitting a 300-row table", () => {
    const container = createContainer();
    const rendered = renderDocument(longTableDocument(), container);
    const tables = Array.from(container.querySelectorAll<HTMLTableElement>(".orim-table"));
    const bodyRows = tables.flatMap((table) =>
      Array.from(table.rows)
        .filter((row) => row.dataset.orimHeader !== "true")
        .map((row) => row.textContent?.trim() ?? ""),
    );
    expect(tables.length).toBeGreaterThan(1);
    expect(bodyRows).toEqual(
      Array.from({ length: 300 }, (_, index) => `Body row ${index + 1}Value ${index + 1}`),
    );
    expect(new Set(bodyRows).size).toBe(300);
    for (const table of tables) {
      const content = table.closest<HTMLElement>(".orim-content")!;
      expect(table.querySelector('[data-orim-header="true"]')?.textContent).toBe("HeaderValue");
      expect(table.getBoundingClientRect().bottom).toBeLessThanOrEqual(
        content.getBoundingClientRect().bottom + 1,
      );
    }
    for (const table of tables.slice(0, -1)) {
      expect(
        Array.from(table.rows).filter((row) => row.dataset.orimHeader !== "true").length,
      ).toBeGreaterThanOrEqual(2);
    }
    rendered.destroy();
    container.remove();
  });

  it("preserves body row order with a header in the middle of a table", () => {
    const container = createContainer();
    const rendered = renderDocument(interleavedHeaderDocument(), container);
    const tables = Array.from(container.querySelectorAll<HTMLTableElement>(".orim-table"));
    const bodyRows = tables.flatMap((table) =>
      Array.from(table.rows)
        .filter((row) => row.dataset.orimHeader !== "true")
        .map((row) => row.textContent?.trim() ?? ""),
    );
    expect(tables.length).toBeGreaterThan(1);
    expect(bodyRows).toEqual(
      Array.from({ length: 300 }, (_, index) => `Body row ${index + 1}Value ${index + 1}`),
    );
    for (const table of tables) {
      expect(
        Array.from(table.rows)
          .filter((row) => row.dataset.orimHeader === "true")
          .map((row) => row.textContent?.trim()),
      ).toEqual(["HeaderValue", "Middle headerMiddle value"]);
    }
    rendered.destroy();
    container.remove();
  });

  it("restores row order when moving a table after preceding content", () => {
    const container = createContainer();
    const rendered = renderDocument(interleavedHeaderDocument(30, true), container);
    const paragraph = Array.from(container.querySelectorAll<HTMLElement>(".orim-paragraph")).find(
      (item) => item.textContent === "Preceding paragraph",
    )!;
    const tables = Array.from(container.querySelectorAll<HTMLTableElement>(".orim-table"));
    const bodyRows = tables.flatMap((table) =>
      Array.from(table.rows)
        .filter((row) => row.dataset.orimHeader !== "true")
        .map((row) => row.textContent?.trim() ?? ""),
    );
    expect(tables.length).toBeGreaterThan(1);
    expect(tables[0]!.closest(".orim-content")).not.toBe(paragraph.closest(".orim-content"));
    expect(bodyRows).toEqual(
      Array.from({ length: 30 }, (_, index) => `Body row ${index + 1}Value ${index + 1}`),
    );
    rendered.destroy();
    container.remove();
  });

  it("keeps the bullet marker visible inside the page", async () => {
    const container = createContainer();
    const rendered = renderDocument(await sampleDocument(), container, { zoom: 1 });
    const paragraph = Array.from(container.querySelectorAll<HTMLElement>(".orim-paragraph")).find(
      (item) => item.textContent?.includes("Bullet item"),
    )!;
    const list = rendered.document.sections
      .flatMap((section) => section.blocks)
      .find(
        (block) =>
          block.type === "paragraph" &&
          block.runs.some((run) => run.type === "text" && run.text.includes("Bullet item")),
      );
    if (list?.type !== "paragraph" || !list.list?.left || list.list.hanging === undefined)
      throw new Error("The fixture bullet needs explicit left and hanging indents.");
    const marker = paragraph.querySelector<HTMLElement>(".orim-list-marker")!;
    const page = paragraph.closest<HTMLElement>(".orim-page")!;
    const content = paragraph.closest<HTMLElement>(".orim-content")!;
    const markerRect = marker.getBoundingClientRect();
    const pageRect = page.getBoundingClientRect();
    const contentRect = content.getBoundingClientRect();
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    let bulletText: Text | undefined;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (node.textContent?.includes("Bullet item")) {
        bulletText = node as Text;
        break;
      }
    }
    expect(bulletText).toBeDefined();
    const range = document.createRange();
    range.setStart(bulletText!, bulletText!.textContent!.indexOf("Bullet item"));
    range.setEnd(bulletText!, bulletText!.textContent!.indexOf("Bullet item") + 1);
    const textRect = range.getBoundingClientRect();
    expect(markerRect.width).toBeGreaterThan(0);
    expect(markerRect.height).toBeGreaterThan(0);
    expect(markerRect.right).toBeGreaterThan(pageRect.left);
    expect(markerRect.left).toBeLessThan(pageRect.right);
    expect(markerRect.bottom).toBeGreaterThan(pageRect.top);
    expect(markerRect.top).toBeLessThan(pageRect.bottom);
    expect(markerRect.left).toBeGreaterThanOrEqual(contentRect.left - 0.5);
    expect(
      Math.abs(
        markerRect.left - (contentRect.left + ((list.list.left - list.list.hanging) * 96) / 72),
      ),
    ).toBeLessThanOrEqual(1);
    expect(
      Math.abs(textRect.left - (contentRect.left + (list.list.left * 96) / 72)),
    ).toBeLessThanOrEqual(1);
    rendered.destroy();
    container.remove();
  });

  it("keeps comment balloons near their anchors inside their page", async () => {
    const container = createContainer();
    const rendered = renderDocument(await sampleDocument(), container);
    const balloons = Array.from(
      container.querySelectorAll<HTMLElement>(".orim-page-comments > .orim-comment"),
    );
    expect(balloons.length).toBeGreaterThan(0);
    const previousByPage = new Map<HTMLElement, DOMRect>();
    for (const balloon of balloons) {
      const wrapper = balloon.closest<HTMLElement>(".orim-page-wrap")!;
      const page = wrapper.querySelector<HTMLElement>(".orim-page")!;
      const commentId = balloon.dataset.comment;
      const anchor = Array.from(
        page.querySelectorAll<HTMLElement>(".orim-comment-anchor[data-c]"),
      ).find((item) => item.dataset.c?.split(" ").includes(commentId ?? ""))!;
      const balloonRect = balloon.getBoundingClientRect();
      const anchorRect = anchor.getBoundingClientRect();
      const wrapperRect = wrapper.getBoundingClientRect();
      expect(balloonRect.top).toBeGreaterThanOrEqual(anchorRect.top - 2);
      expect(balloonRect.top).toBeGreaterThanOrEqual(wrapperRect.top - 1);
      expect(balloonRect.bottom).toBeLessThanOrEqual(wrapperRect.bottom + 1);
      const previous = previousByPage.get(wrapper);
      if (!previous || anchorRect.top >= previous.bottom + 8)
        expect(Math.abs(balloonRect.top - anchorRect.top)).toBeLessThanOrEqual(4);
      previousByPage.set(wrapper, balloonRect);
    }
    rendered.destroy();
    container.remove();
  });

  it("starts the paragraph after an explicit page break at the next page top", async () => {
    const container = createContainer();
    const rendered = renderDocument(await sampleDocument(), container);
    const paragraphs = Array.from(container.querySelectorAll<HTMLElement>(".orim-paragraph"));
    const before = paragraphs.find((paragraph) =>
      paragraph.textContent?.includes("Before inline page break"),
    )!;
    const after = paragraphs.find((paragraph) =>
      paragraph.textContent?.includes("After inline page break"),
    )!;
    expect(before.closest(".orim-page-wrap")).not.toBe(after.closest(".orim-page-wrap"));
    expect(after.closest(".orim-content")?.firstElementChild).toBe(after);
    rendered.destroy();
    container.remove();
  });

  it("repaginates deleted text when switching to Final mode", async () => {
    const container = createContainer();
    const rendered = renderDocument(deletedTextDocument(), container);
    const markupPages = container.querySelectorAll(".orim-page").length;
    rendered.update({ changes: "final" });
    const finalPages = container.querySelectorAll(".orim-page").length;
    expect(markupPages).toBeGreaterThan(1);
    expect(finalPages).toBeLessThan(markupPages);
    rendered.destroy();
    container.remove();
  });

  it("keeps insertion decoration visible when a run removes underline", () => {
    const source = deletedTextDocument();
    const doc: DocxDocument = {
      ...source,
      sections: [
        {
          ...source.sections[0]!,
          blocks: [
            {
              type: "paragraph",
              properties: {},
              runs: [
                {
                  type: "text",
                  text: "inserted without underline",
                  style: { underline: "none" },
                  change: { kind: "ins", author: "Aiko", date: "" },
                },
              ],
            },
          ],
        },
      ],
    };
    const container = createContainer();
    const rendered = renderDocument(doc, container);
    const marked = container.querySelector<HTMLElement>(".orim-change--ins")!;
    expect(getComputedStyle(marked).textDecorationLine).toContain("underline");

    rendered.update({ changes: "final" });
    const plain = Array.from(container.querySelectorAll<HTMLElement>(".orim-text")).find(
      (element) => element.textContent === "inserted without underline",
    )!;
    expect(getComputedStyle(plain).textDecorationLine).toBe("none");
    rendered.destroy();
    container.remove();
  });
});
