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

export interface RenderOptions {
  changes?: ChangesMode;
  comments?: boolean;
  /** Scale pages down when the document is wider than its container. */
  fitToWidth?: boolean;
  signal?: AbortSignal;
}

export interface RenderDocumentOptions {
  changes?: ChangesMode;
  comments?: boolean;
  /** Scale pages down when the document is wider than its container. */
  fitToWidth?: boolean;
}

export interface RenderedDocument {
  readonly document: DocxDocument;
  update(options: { changes?: ChangesMode; comments?: boolean; fitToWidth?: boolean }): void;
  destroy(): void;
}

const PT_TO_PX = 96 / 72;

const naturalPageWidth = (page: Page, includeComments: boolean): number =>
  (page.properties.width + (includeComments ? COMMENT_LANE_WIDTH_PT : 0)) * PT_TO_PX;

const naturalPageHeight = (page: Page): number => page.properties.height * PT_TO_PX;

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
  let fitToWidth = options.fitToWidth === true;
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
  let resizeObserver: ResizeObserver | undefined;
  const updateScale = (): void => {
    if (!root || !renderedPages.length) return;
    const pagesRoot = root.querySelector<HTMLElement>(".orim-pages");
    if (!pagesRoot) return;
    let scale = 1;
    if (fitToWidth) {
      const style = getComputedStyle(pagesRoot);
      const available =
        pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
      const widest = renderedPages.reduce(
        (width, page) => Math.max(width, naturalPageWidth(page, context.comments)),
        0,
      );
      if (available > 0 && widest > available) scale = Math.min(1, available / widest);
    }
    for (const page of renderedPages) {
      if (scale === 1) {
        page.wrapper.style.width = "";
        page.wrapper.style.height = "";
        page.frame.style.transform = "";
      } else {
        page.wrapper.style.width = `${naturalPageWidth(page, context.comments) * scale}px`;
        page.wrapper.style.height = `${naturalPageHeight(page) * scale}px`;
        page.frame.style.transform = `scale(${scale})`;
      }
    }
  };
  const syncResizeObserver = (): void => {
    if (!fitToWidth || typeof ResizeObserver === "undefined") {
      resizeObserver?.disconnect();
      resizeObserver = undefined;
      return;
    }
    resizeObserver ??= new ResizeObserver(() => updateScale());
    resizeObserver.observe(container);
  };
  const lease = acquireContainerLease(container, () => {
    cancelled = true;
    resizeObserver?.disconnect();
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
      renderedPages = pages;
      updateScale();
    };
    container.replaceChildren(root);
    syncResizeObserver();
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
        const nextFitToWidth = next.fitToWidth ?? fitToWidth;
        if (
          changes === context.changes &&
          comments === context.comments &&
          nextFitToWidth === fitToWidth
        )
          return;
        const repaginate = changes !== context.changes || comments !== context.comments;
        context = { ...context, changes, comments };
        fitToWidth = nextFitToWidth;
        syncResizeObserver();
        if (repaginate) draw();
        else updateScale();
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
