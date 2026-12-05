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

// A width increase can be either a real host resize or the release of a vertical
// scrollbar. Try it once; if the larger scale quickly brings the scrollbar (and the
// narrower width) back, ignore that width until the document is repaginated.
const PROBE_FAILURE_WINDOW_MS = 100;
const WIDTH_MATCH_TOLERANCE_PX = 1;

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
  let scaleUpdateFrame: number | undefined;
  let lastScaleChangeAt = 0;
  let blockedWidths: number[] = [];
  let pendingProbe: { width: number; expiresAt: number } | undefined;
  const isBlockedWidth = (width: number): boolean =>
    blockedWidths.some((blocked) => Math.abs(blocked - width) <= WIDTH_MATCH_TOLERANCE_PX);
  const resetWidthProbes = (): void => {
    blockedWidths = [];
    pendingProbe = undefined;
  };
  const updateScale = (): void => {
    if (!fitToWidth || !root || !renderedPages.length) return;
    const pagesRoot = root.querySelector<HTMLElement>(".orim-pages");
    if (!pagesRoot) return;
    const style = getComputedStyle(pagesRoot);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    if (scaleWidth === undefined) {
      scaleWidth = available;
      lastScaleChangeAt = performance.now();
    } else if (available < scaleWidth - 0.5) {
      const now = performance.now();
      if (pendingProbe && now <= pendingProbe.expiresAt && !isBlockedWidth(pendingProbe.width)) {
        blockedWidths.push(pendingProbe.width);
      }
      pendingProbe = undefined;
      scaleWidth = available;
      lastScaleChangeAt = performance.now();
    } else if (available > scaleWidth + 0.5 && !isBlockedWidth(available)) {
      scaleWidth = available;
      lastScaleChangeAt = performance.now();
      pendingProbe = {
        width: available,
        expiresAt: performance.now() + PROBE_FAILURE_WINDOW_MS,
      };
    }
    for (const page of renderedPages) {
      const naturalWidth = naturalPageWidth(page, context.comments);
      const scale = scaleWidth > 0 && naturalWidth > scaleWidth ? scaleWidth / naturalWidth : 1;
      page.wrapper.style.setProperty("--orim-fit-scale", `${scale}`);
    }
  };
  const scheduleScaleUpdate = (): void => {
    if (!fitToWidth || scaleUpdateFrame !== undefined) return;
    scaleUpdateFrame = requestAnimationFrame(() => {
      scaleUpdateFrame = undefined;
      updateScale();
    });
  };
  const reevaluateFitWidth = (): void => {
    resetWidthProbes();
    scheduleScaleUpdate();
  };
  const verticalScroller = fitToWidth ? verticalScrollerFor(container) : undefined;
  let scrollerHeight = verticalScroller?.getBoundingClientRect().height;
  const resizeObserver =
    fitToWidth && typeof ResizeObserver !== "undefined"
      ? new ResizeObserver(() => {
          const height = verticalScroller?.getBoundingClientRect().height;
          const heightChanged =
            height !== undefined &&
            scrollerHeight !== undefined &&
            Math.abs(height - scrollerHeight) > 0.5;
          scrollerHeight = height;
          if (heightChanged && performance.now() - lastScaleChangeAt > PROBE_FAILURE_WINDOW_MS) {
            reevaluateFitWidth();
            return;
          }
          scheduleScaleUpdate();
        })
      : undefined;
  resizeObserver?.observe(container);
  if (verticalScroller && verticalScroller !== container) resizeObserver?.observe(verticalScroller);
  if (fitToWidth) window.addEventListener("resize", reevaluateFitWidth);
  const lease = acquireContainerLease(container, () => {
    cancelled = true;
    resizeObserver?.disconnect();
    if (scaleUpdateFrame !== undefined) cancelAnimationFrame(scaleUpdateFrame);
    if (fitToWidth) window.removeEventListener("resize", reevaluateFitWidth);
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
      if (renderedPages.length > 0) resetWidthProbes();
      renderedPages = pages;
      updateScale();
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
