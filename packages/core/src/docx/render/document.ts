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
import type { OfficeSource } from "../../source";

export type ChangesMode = "markup" | "final" | "original";

/** Document rendering options that can be merged into an existing render handle. */
export interface UpdateDocumentOptions {
  readonly changes?: ChangesMode;
  readonly comments?: boolean;
}

export interface RenderDocumentOptions extends UpdateDocumentOptions {
  /** Page zoom: `"fit-width"` scales wide pages down to the container; a number is a fixed scale. Mount-time only. */
  readonly zoom?: number | "fit-width";
}

export interface RenderDocxOptions extends RenderDocumentOptions {
  /** Cancels creation before a handle exists; it does not affect a mounted render. */
  readonly signal?: AbortSignal;
}

export interface RenderedDocument {
  readonly document: DocxDocument;
  /** Merges updateable options; omitted values keep their current state. No-op after `destroy()`. */
  update(options: UpdateDocumentOptions): void;
  /** Idempotently removes the renderer-owned root and resources. */
  destroy(): void;
}

const PT_TO_PX = 96 / 72;

const naturalPageWidth = (page: Page, includeComments: boolean): number =>
  (page.properties.width + (includeComments ? COMMENT_LANE_WIDTH_PT : 0)) * PT_TO_PX;

// Width can depend on a vertical scrollbar while the scaled height controls whether
// that scrollbar exists. Test wider measurements synchronously and keep the narrower
// width when expansion immediately brings the scrollbar back; the probe is reverted
// in the same task, before anything can paint or oscillate.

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
  const zoom = options.zoom ?? "fit-width";
  const validZoom =
    zoom === "fit-width" || (typeof zoom === "number" && Number.isFinite(zoom) && zoom > 0);
  if (!validZoom) throw new Error('zoom must be a positive finite number or "fit-width"');
  const fitToWidth = zoom === "fit-width";
  const fixedScale = typeof zoom === "number" ? zoom : 1;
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
  const updateScale = (): void => {
    if (!root || !renderedPages.length) return;
    const pagesRoot = root.querySelector<HTMLElement>(".orim-pages");
    if (!pagesRoot) return;
    const style = getComputedStyle(pagesRoot);
    const measureAvailable = (): number =>
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const applyScale = (): void => {
      if (fitToWidth && scaleWidth === undefined) return;
      for (const page of renderedPages) {
        const naturalWidth = naturalPageWidth(page, context.comments);
        const width = scaleWidth;
        const scale = fitToWidth
          ? width !== undefined && width > 0 && naturalWidth > width
            ? width / naturalWidth
            : 1
          : fixedScale;
        page.wrapper.style.setProperty("--orim-fit-scale", `${scale}`);
      }
    };
    if (!fitToWidth) {
      applyScale();
      return;
    }
    const available = measureAvailable();
    if (scaleWidth === undefined || available < scaleWidth - 0.5) {
      scaleWidth = available;
    } else if (available > scaleWidth + 0.5) {
      scaleWidth = available;
      applyScale();
      const probedAvailable = measureAvailable();
      if (probedAvailable < available - 0.5) scaleWidth = probedAvailable;
    }
    applyScale();
  };
  const scheduleScaleUpdate = (): void => {
    if (!fitToWidth || scaleUpdateFrame !== undefined) return;
    scaleUpdateFrame = requestAnimationFrame(() => {
      scaleUpdateFrame = undefined;
      updateScale();
    });
  };
  const verticalScroller = fitToWidth ? verticalScrollerFor(container) : undefined;
  const resizeObserver =
    fitToWidth && typeof ResizeObserver !== "undefined"
      ? new ResizeObserver(() => scheduleScaleUpdate())
      : undefined;
  resizeObserver?.observe(container);
  if (verticalScroller && verticalScroller !== container) resizeObserver?.observe(verticalScroller);
  if (fitToWidth) window.addEventListener("resize", scheduleScaleUpdate);
  const lease = acquireContainerLease(container, () => {
    cancelled = true;
    resizeObserver?.disconnect();
    if (scaleUpdateFrame !== undefined) cancelAnimationFrame(scaleUpdateFrame);
    if (fitToWidth) window.removeEventListener("resize", scheduleScaleUpdate);
    removeCommentListeners();
    root?.remove();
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
      renderedPages = pages;
      updateScale();
    };
    container.append(root);
    resizeObserver?.observe(root);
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
        try {
          draw();
        } catch (error) {
          lease.cancel();
          throw error;
        }
      },
    };
  } catch (error) {
    lease.cancel();
    throw error;
  }
};

export const renderDocx = async (
  input: OfficeSource,
  container: HTMLElement,
  options: RenderDocxOptions = {},
): Promise<RenderedDocument> => {
  return renderParsed(
    () => parseDocx(input),
    container,
    options.signal,
    (doc) =>
      renderDocument(doc, container, {
        changes: options.changes,
        comments: options.comments,
        zoom: options.zoom,
      }),
  );
};
