# orim

orim is a small TypeScript DOCX, XLSX and PPTX viewer for modern browsers. It reads `.docx`, `.xlsx` and `.pptx` files directly in the browser without server conversion or runtime dependencies.

## Packages

- `@orim/core` parses OOXML and renders DOCX documents, XLSX worksheets and PPTX slides into a DOM container.
- `@orim/react` provides the `DocxViewer`, `XlsxViewer` and `PptxViewer` components and treats React as a peer dependency.

Import `@orim/core/docx.css`, `@orim/core/xlsx.css` and/or `@orim/core/pptx.css` once to apply the corresponding renderer styles.

The workspace demo in `apps/demo` shows all formats with generated Word, spreadsheet and presentation samples.

## Viewer host ownership

Each renderer appends one renderer-owned root element to the host element you pass. `destroy()`, cancellation and replacement remove only that root and renderer-created resources; existing foreign child nodes are left in place. orim renders remain exclusive within a host, so starting a newer render in the same host still cancels the older one. Use separate nested hosts when composing multiple viewers or when sibling ordering must remain stable.

React viewers use the same contract through dedicated inner mount nodes, so React-managed children outside that mount are not removed by imperative rendering.

## Render handle lifecycle

`renderDocx`, `renderXlsx` and `renderPptx` resolve after parsing and initial rendering produce a mounted handle. Their `signal` applies only while creation is pending: aborting rejects the promise with `AbortError` and prevents mounting, using the same cancellation path as replacement by a newer render in the host. The signal does not interrupt ZIP parsing or decompression; that work may continue in the background after the promise rejects. The signal does nothing after the handle is created. Call `destroy()` for a mounted handle; `destroy()` is idempotent.

`renderDocument`, `renderWorkbook` and `renderPresentation` create handles synchronously from parsed models and follow the same update/destroy contract. Handles with updateable view state expose `update(partial)`. `update` always merges: omitted fields keep their current values, and calling it after `destroy()` is a no-op. The update types name the updateable surface: `UpdateDocumentOptions` (`changes`, `comments`), `UpdateWorkbookOptions` (`sheetIndex`) and `UpdatePresentationOptions` (`hiddenSlides`). Options outside those types are mount-time-only: DOCX `zoom` and XLSX `onSheetChange`; recreate the renderer to change them. Validation errors, such as an invalid `sheetIndex`, are thrown before touching the current view. If an update redraw itself fails, the handle destroys itself rather than leaving partial output.

## Parsing Office files

`parseOffice` detects DOCX, XLSX and PPTX from the package's office-document relationship and main-part content type rather than the file name or extension. It opens the package once and returns a discriminated result whose narrowed `document`, `workbook` or `presentation` field is the immutable parsed model:

```ts
import { parseOffice } from "@orim/core";

const parsed = await parseOffice(file);
if (parsed.kind === "docx") console.log(parsed.document.sections.length);
```

Word document/template, Excel workbook/template and PowerPoint presentation/template/slideshow main parts are supported, including macro-enabled variants; embedded macros are never executed. Strict OOXML is supported for spreadsheets. Strict Word and PowerPoint packages and unsupported main-part content types fail with explicit errors. Format-specific `parseDocx`, `parseXlsx` and `parsePptx` remain available when the format is already known; import them from `@orim/core/docx`, `@orim/core/xlsx` and `@orim/core/pptx` respectively.

## Module layout and migration

The `@orim/core` root is intentionally small: it exports `parseOffice`, `ParsedOffice` and `OfficeSource`. Format-specific parsing, rendering and model types live in subpath modules that act as namespaces:

```ts
import { parseDocx, renderDocx, type RenderDocxOptions } from "@orim/core/docx";
import { parseXlsx, renderWorkbook, type XlsxWorkbook } from "@orim/core/xlsx";
import { parsePptx, renderPresentation, type PptxPresentation } from "@orim/core/pptx";
```

When consuming several formats together, namespace imports keep nested model names unambiguous:

```ts
import * as docx from "@orim/core/docx";
import * as xlsx from "@orim/core/xlsx";

const openDocument = async (file: Blob): Promise<docx.DocxDocument | xlsx.XlsxWorkbook> => {
  // ...
};
```

The previous flat root imports move as follows:

```ts
// Before
import { parseDocx, renderDocument, type RenderOptions } from "@orim/core";
import { parseXlsx, renderWorksheet, type XlsxWorkbook } from "@orim/core";

// After
import { parseDocx, renderDocument, type RenderDocxOptions } from "@orim/core/docx";
import { parseXlsx, renderWorksheet, type XlsxWorkbook } from "@orim/core/xlsx";
```

`RenderOptions` is now `RenderDocxOptions`, matching `RenderXlsxOptions` and `RenderPptxOptions`. `renderWorksheet(workbook, sheetIndex, container)` is the supported advanced XLSX API for rendering one worksheet without workbook tab chrome; its handle exposes the same index as `sheetIndex`. Use `renderXlsx`/`renderWorkbook` for the normal workbook UI. Internal utilities such as `COMMENT_LANE_WIDTH_PT`, `columnName` and `formatCellValue` are no longer public.

`@orim/react` re-exports only the model types used by its component props (`DocxDocument`, `XlsxWorkbook`, `PptxPresentation` and `ChangesMode`). Advanced core types should be imported from their format subpaths:

```tsx
// Before
import type { DocxDocument, RenderedDocument } from "@orim/react";

// After
import type { DocxDocument } from "@orim/react";
import type { RenderedDocument } from "@orim/core/docx";
```

React parsing and model flow are unchanged: parse at the application boundary and pass the parsed model to `DocxViewer`, `XlsxViewer` or `PptxViewer`.

XLSX selection uses `sheetIndex` everywhere. It is a zero-based index into the parsed `workbook.sheets` array, so hidden worksheets count even though workbook viewers never render them as targets. For example, with visible `Summary`, hidden `Hidden`, then visible `Data`, the `Data` sheet is `sheetIndex` 2, not visible-position 1.

```ts
// Before: core
renderXlsx(file, container, { sheet: 2 });
rendered.update({ sheet: 2 });

// After: core
renderXlsx(file, container, { sheetIndex: 2 });
rendered.update({ sheetIndex: 2 });
```

```tsx
// Before: React controlled selection
<XlsxViewer workbook={workbook} sheet={sheet} onSheetChange={setSheet} />

// After: controlled selection
<XlsxViewer workbook={workbook} sheetIndex={sheetIndex} onSheetChange={setSheetIndex} />

// After: uncontrolled initial selection
<XlsxViewer workbook={workbook} defaultSheetIndex={2} />
```

Explicit hidden, fractional or out-of-range indexes throw `RangeError`. When no explicit index is given, the viewer selects the workbook's active sheet if it is visible, otherwise the first visible sheet; if none are visible it shows an empty notice. In React, pass controlled `sheetIndex` or uncontrolled `defaultSheetIndex`, never both. Controlled tab/keyboard interaction calls `onSheetChange` without changing the visible sheet until the parent updates `sheetIndex`; uncontrolled interaction changes the viewer immediately. `defaultSheetIndex` is evaluated when each workbook object is first shown, and changing it does not move the current workbook's selection. The vanilla core API is imperative rather than controlled/uncontrolled: `update({ sheetIndex })` is an explicit programmatic selection.

## DOCX (vanilla)

Add the controls below, then run the TypeScript in your browser entry module.

```html
<input id="file" type="file" accept=".docx" aria-label="Open DOCX" />
<p id="error" role="alert"></p>
<div id="viewer"></div>
```

```ts
import { renderDocx } from "@orim/core/docx";
import type { RenderedDocument } from "@orim/core/docx";
import "@orim/core/docx.css";

const input = document.querySelector<HTMLInputElement>("#file")!;
const container = document.querySelector<HTMLElement>("#viewer")!;
const error = document.querySelector<HTMLElement>("#error")!;
let controller = new AbortController();
let rendered: RenderedDocument | undefined;

input.addEventListener("change", async () => {
  const file = input.files?.[0];
  input.value = "";
  if (!file) return;
  input.disabled = true;
  error.textContent = "";
  const signal = controller.signal;
  try {
    rendered = await renderDocx(file, container, {
      changes: "markup",
      comments: true,
      signal,
    });
  } catch (reason) {
    if (!signal.aborted)
      error.textContent = reason instanceof Error ? reason.message : String(reason);
  } finally {
    input.disabled = false;
  }
});

const teardown = () => {
  controller.abort();
  rendered?.destroy();
  controller = new AbortController();
};
```

The handle stays alive while viewing; use `rendered.update({ changes: "final" })` to change revision display. By default, `zoom: "fit-width"` scales each page down when it is wider than its container, which is useful in narrow embedded panels. Pass a positive number such as `zoom: 1.25` for a fixed scale instead (`1` is natural size). It is mount-time-only (recreate the renderer to change it), and in flex layouts the host must be width-constrained with `min-width: 0` so the unscaled page cannot stretch the flex item before measurement. Call `teardown()` when your app removes the viewer (route change/unmount); it covers both a pending render and a mounted handle, and resetting the controller makes it reusable.

## XLSX (vanilla)

This is a separate page/example with its own controls.

```html
<input id="file" type="file" accept=".xlsx" aria-label="Open XLSX" />
<p id="error" role="alert"></p>
<div id="viewer"></div>
```

```ts
import { renderXlsx } from "@orim/core/xlsx";
import type { RenderedWorkbook } from "@orim/core/xlsx";
import "@orim/core/xlsx.css";

const input = document.querySelector<HTMLInputElement>("#file")!;
const container = document.querySelector<HTMLElement>("#viewer")!;
const error = document.querySelector<HTMLElement>("#error")!;
let controller = new AbortController();
let rendered: RenderedWorkbook | undefined;

input.addEventListener("change", async () => {
  const file = input.files?.[0];
  input.value = "";
  if (!file) return;
  input.disabled = true;
  error.textContent = "";
  const signal = controller.signal;
  try {
    rendered = await renderXlsx(file, container, { signal });
  } catch (reason) {
    if (!signal.aborted)
      error.textContent = reason instanceof Error ? reason.message : String(reason);
  } finally {
    input.disabled = false;
  }
});

const teardown = () => {
  controller.abort();
  rendered?.destroy();
  controller = new AbortController();
};
```

Worksheet tabs switch sheets. With a tab focused, ArrowLeft/ArrowRight wrap between visible sheets; Home/End select the first/last. This also works in React. To select a sheet programmatically, use `rendered.update({ sheetIndex })`. The index is zero-based into `workbook.sheets`, including hidden worksheets in the count; explicit hidden or out-of-range targets throw `RangeError`.

## PPTX (vanilla)

`renderPptx` parses a presentation and renders its visible slides stacked vertically. Slides scale to the container width (CSS container query units), so give the container a width.

```ts
import { renderPptx } from "@orim/core/pptx";
import type { RenderedPresentation } from "@orim/core/pptx";
import "@orim/core/pptx.css";

const container = document.querySelector<HTMLElement>("#viewer")!;
let rendered: RenderedPresentation | undefined;
const controller = new AbortController();

const open = async (file: File) => {
  rendered?.destroy();
  rendered = await renderPptx(file, container, { signal: controller.signal });
};
```

Pass `{ hiddenSlides: true }` to also render slides marked hidden, or update a mounted handle with `rendered.update({ hiddenSlides: true })`. `parsePptx` returns the immutable `PptxPresentation` model, which `renderPresentation(presentation, container)` renders without re-parsing. Links to other slides scroll to the target slide. Presentations are limited to 1,000 slide-list entries, including hidden slides, and duplicate references to the same slide part are rejected.

## React

Render this component from your React application. Parsing happens in the file-change handler; the viewers receive parsed models and clean up their rendering on unmount.

```tsx
import { useRef, useState } from "react";
import type { ChangeEvent } from "react";
import { parseOffice } from "@orim/core";
import type { ParsedOffice } from "@orim/core";
import { DocxViewer, PptxViewer, XlsxViewer } from "@orim/react";
import "@orim/core/docx.css";
import "@orim/core/pptx.css";
import "@orim/core/xlsx.css";

type View = ParsedOffice;

export const OfficeViewer = () => {
  const [view, setView] = useState<View | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const requestId = useRef(0);

  const openFile = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.currentTarget.files?.[0];
    event.currentTarget.value = "";
    if (!file) return;
    const request = ++requestId.current;
    setLoading(true);
    setError("");
    try {
      const next = await parseOffice(file);
      if (request === requestId.current) setView(next);
    } catch (reason) {
      if (request === requestId.current)
        setError(reason instanceof Error ? reason.message : String(reason));
    } finally {
      if (request === requestId.current) setLoading(false);
    }
  };

  return (
    <>
      <input
        type="file"
        accept=".docx,.xlsx,.pptx"
        aria-label="Open Office file"
        onChange={openFile}
      />
      {loading && <p role="status">Loading file…</p>}
      {error && <p role="alert">{error}</p>}
      {view?.kind === "docx" && <DocxViewer document={view.document} changes="markup" comments />}
      {view?.kind === "xlsx" && <XlsxViewer workbook={view.workbook} />}
      {view?.kind === "pptx" && <PptxViewer presentation={view.presentation} />}
    </>
  );
};
```

## What is rendered

DOCX page dimensions and margins come from section properties; text, tables, images, comments, basic lists, headers/footers, hyperlinks and tracked changes are rendered from OOXML parts. XLSX rendering includes worksheets, sparse cells, styles, merges, frozen panes and safe external hyperlinks. PPTX rendering includes slide masters, layouts and placeholder inheritance, theme colors and fonts (with color map overrides), backgrounds, common preset and custom geometries, solid/gradient/image fills, lines with dashes and arrowheads, rotation and flips, text with bullets, automatic numbering, autofit and hyperlinks, cropped pictures, groups and tables with table styles.

## Supported files / errors

Only `.docx`, `.xlsx` and `.pptx` are supported. Legacy `.doc`/`.xls`/`.ppt` and password-protected Office containers throw a clear error asking you to save in an OOXML format without a password. Catch parsing/rendering errors and show their messages to the user, as above; the file picker's `accept` filter is not validation. The React example keeps the previous document visible on error and ignores results from older requests.

## Limitations

- Layout is page-level rather than line-level: a single block taller than a page can overflow that page. Tables split at row boundaries.
- Floating objects render inline. VML, charts, SmartArt, conditional table-style formatting, paragraph-mark merging and exact Word font metrics are not implemented.
- The ZIP reader supports stored and deflate entries, not ZIP64, encryption or multi-disk archives. Deflated files require `DecompressionStream('deflate-raw')`.
- Deflated parts are limited to 64 MiB uncompressed and must not exceed their declared size.
- Page geometry and typography approximate Word; detailed pagination should be checked in Chrome.
- XLSX display is a worksheet grid rather than a full Excel calculation engine. Formula cells show cached values; unsupported or invalid number formats fall back to General. Rendering is capped at 5,000 rows and 200 columns per worksheet.
- PPTX slides are static: animations, transitions, media playback, charts, SmartArt, effects (shadows, glow, 3D), WordArt transforms and speaker notes are not rendered. Uncommon preset shapes fall back to rectangles, and text metrics depend on locally available fonts.

## Development

This repository uses Vite+ and pnpm. The project-local CLI works with `pnpm exec vp`.

```sh
pnpm install
pnpm exec vp check
pnpm exec vp test
pnpm run build
pnpm run size:diff origin/main
pnpm --filter @orim/demo dev
pnpm run fixtures
```

The demo loads the committed sample document by default. The fixture generator uses `fflate` as a development-only dependency; the core package has no runtime dependencies.
