import type { Block, DocxDocument } from "../model";
import type { RenderContext } from "./context";
import { addComments } from "./comments";
import { renderParagraph } from "./paragraph";
import { renderTable } from "./table";
import { parseDocx } from "../parse";
import { COMMENT_LANE_WIDTH_PT, paginate, type Page } from "./paginate";
import { resolveDocumentParagraphMarks } from "./revisions";
import { acquireContainerLease } from "../../common/lease";
import { createObjectUrls } from "../../common/media";
import { renderParsed } from "../../common/render-file";
import type { PackageInput } from "../../opc/package";

export type ChangesMode = "markup" | "final" | "original";

export interface RenderDocumentOptions {
  changes?: ChangesMode;
  comments?: boolean;
  /** Scale each page down when it is wider than its container. Render-time only. */
  fitToWidth?: boolean;
}

export interface RenderOptions extends RenderDocumentOptions {
  signal?: AbortSignal;
}

export interface RenderedDocument {
  readonly document: DocxDocument;
  update(options: { changes?: ChangesMode; comments?: boolean }): void;
  destroy(): void;
}

const PT_TO_PX = 96 / 72;

const naturalPageWidth = (page: Page, includeComments: boolean): number =>
  (page.properties.width + (includeComments ? COMMENT_LANE_WIDTH_PT : 0)) * PT_TO_PX;

// Scaled content changes height, which can add or remove a vertical scrollbar and feed
// back into the measured width. Small width increases are therefore treated as scrollbar
// release rather than a host resize; page updates and viewport/scroller resizes force a fresh measurement.
const SCROLLBAR_WIDTH_ALLOWANCE_PX = 24;

const isVerticalScrollOverflow = (overflowY: string): boolean =>
  overflowY === "auto" || overflowY === "scroll" || overflowY === "overlay";

const verticalScrollerFor = (element: HTMLElement): HTMLElement | undefined => {
  for (
    let current: HTMLElement | null = element;
    current && current !== document.body && current !== document.documentElement;
    current = current.parentElement
  ) {
    if (isVerticalScrollOverflow(getComputedStyle(current).overflowY)) return current;
  }
  return undefined;
};

const renderBlock = (
  block: Block,
  context: RenderContext,
  pageNumber?: number,
  decoration = false,
): HTMLElement => {
  const scopedContext = decoration ? { ...context, decorationPageNumber: pageNumber } : context;
  if (block.type === "paragraph") return renderParagraph(block, scopedContext);
  return renderTable(block, scopedContext, (nested, nestedContext) =>
    renderBlock(nested, nestedContext, pageNumber, decoration),
  );
};

export const renderDocument = (
  doc: DocxDocument,
  container: HTMLElement,
  options: RenderDocumentOptions = {},
): RenderedDocument => {
  const objectUrls = createObjectUrls();
  const fields: RenderContext["fields"] = [];
  const commentAnchors: RenderContext["commentAnchors"] = new Map();
  const commentBalloons: RenderContext["commentBalloons"] = new Map();
  const commentReferences: RenderContext["commentReferences"] = new Map();
  let cancelled = false;
  let root: HTMLDivElement | undefined;
  let removeCommentListeners = () => {};
  const fitToWidth = options.fitToWidth === true;
  let context: RenderContext = {
    doc,
    comments: options.comments !== false,
    changes: options.changes ?? "markup",
    objectUrls,
    colors: new Map(),
    fields,
    commentAnchors,
    commentBalloons,
    commentReferences,
  };
  let renderedPages: Page[] = [];
  let scaleWidth: number | undefined;
  let remeasureFrame: number | undefined;
  const updateScale = (): void => {
    if (!fitToWidth || !root || !renderedPages.length) return;
    const pagesRoot = root.querySelector<HTMLElement>(".orim-pages");
    if (!pagesRoot) return;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    if (
      scaleWidth === undefined ||
      available < scaleWidth - 0.5 ||
      available > scaleWidth + SCROLLBAR_WIDTH_ALLOWANCE_PX
    ) {
      scaleWidth = available;
    }
    for (const page of renderedPages) {
      const naturalWidth = naturalPageWidth(page, context.comments);
      const scale = scaleWidth > 0 && naturalWidth > scaleWidth ? scaleWidth / naturalWidth : 1;
      page.wrapper.style.setProperty("--orim-fit-scale", `${scale}`);
    }
  };
  const remeasureScaleWidth = (): void => {
    if (!fitToWidth) return;
    if (remeasureFrame !== undefined) cancelAnimationFrame(remeasureFrame);
    remeasureFrame = requestAnimationFrame(() => {
      remeasureFrame = undefined;
      scaleWidth = undefined;
      updateScale();
    });
  };
  const verticalScroller = fitToWidth ? verticalScrollerFor(container) : undefined;
  let scrollerHeight = verticalScroller?.getBoundingClientRect().height;
  const resizeObserver =
    fitToWidth && typeof ResizeObserver !== "undefined"
      ? new ResizeObserver(() => {
          const height = verticalScroller?.getBoundingClientRect().height;
          if (
            verticalScroller &&
            scrollerHeight !== undefined &&
            height !== undefined &&
            Math.abs(height - scrollerHeight) > 0.5
          ) {
            scrollerHeight = height;
            remeasureScaleWidth();
            return;
          }
          scrollerHeight = height;
          updateScale();
        })
      : undefined;
  resizeObserver?.observe(container);
  if (verticalScroller && verticalScroller !== container) resizeObserver?.observe(verticalScroller);
  if (fitToWidth) window.addEventListener("resize", remeasureScaleWidth);
  const lease = acquireContainerLease(container, () => {
    cancelled = true;
    resizeObserver?.disconnect();
    if (remeasureFrame !== undefined) cancelAnimationFrame(remeasureFrame);
    if (fitToWidth) window.removeEventListener("resize", remeasureScaleWidth);
    removeCommentListeners();
    if (root?.parentElement === container) container.replaceChildren();
    objectUrls.revoke();
  });

  try {
    root = document.createElement("div");
    if (doc.defaultTabStop !== undefined)
      root.style.setProperty("--orim-tab-size", `${doc.defaultTabStop}pt`);
    fields.length = 0;
    commentAnchors.clear();
    commentBalloons.clear();
    commentReferences.clear();
    const draw = () => {
      removeCommentListeners();
      fields.length = 0;
      commentAnchors.clear();
      commentBalloons.clear();
      commentReferences.clear();
      root!.className = `orim-root orim-${context.changes}`;
      const resolvedDoc = resolveDocumentParagraphMarks(doc, context.changes);
      const pages = paginate(
        root!,
        resolvedDoc,
        context.changes,
        (block, pageNumber, decoration) => renderBlock(block, context, pageNumber, decoration),
        context.comments,
        fields,
      );
      if (context.comments)
        removeCommentListeners = addComments(
          pages,
          doc.comments,
          commentAnchors,
          commentBalloons,
          root!,
        );
      const hadRenderedPages = renderedPages.length > 0;
      renderedPages = pages;
      updateScale();
      if (hadRenderedPages) remeasureScaleWidth();
    };
    container.replaceChildren(root);
    draw();
    return {
      document: doc,
      destroy() {
        lease.cancel();
      },
      update(next) {
        if (cancelled || !lease.active) return;
        const changes = next.changes ?? context.changes;
        const comments = next.comments ?? context.comments;
        if (changes === context.changes && comments === context.comments) return;
        context = { ...context, changes, comments };
        draw();
      },
    };
  } catch (error) {
    lease.cancel();
    throw error;
  }
};

export const renderDocx = async (
  input: PackageInput,
  container: HTMLElement,
  options: RenderOptions = {},
): Promise<RenderedDocument> => {
  return renderParsed(
    () => parseDocx(input),
    container,
    options.signal,
    (doc) =>
      renderDocument(doc, container, {
        changes: options.changes,
        comments: options.comments,
        fitToWidth: options.fitToWidth,
      }),
  );
};
