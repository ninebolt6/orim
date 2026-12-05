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

const naturalPageHeight = (page: Page): number => page.properties.height * PT_TO_PX;

type FitWidthPage = { width: number; height: number };

export const chooseFitWidth = (
  widthWithoutScrollbar: number,
  scrollbarWidth: number,
  overflowY: string,
  viewportHeight: number,
  fixedHeight: number,
  pages: readonly FitWidthPage[],
): number => {
  const widthWithScrollbar = Math.max(0, widthWithoutScrollbar - scrollbarWidth);
  const heightAt = (width: number): number =>
    fixedHeight +
    pages.reduce((height, page) => {
      const scale = width > 0 && page.width > width ? width / page.width : 1;
      return height + page.height * scale;
    }, 0);
  if (overflowY === "scroll") return widthWithScrollbar;
  if (overflowY !== "auto" && overflowY !== "overlay") return widthWithoutScrollbar;
  return heightAt(widthWithoutScrollbar) <= viewportHeight + 1
    ? widthWithoutScrollbar
    : widthWithScrollbar;
};

let measuredScrollbarWidth: number | undefined;
const measureScrollbarWidth = (): number => {
  if (measuredScrollbarWidth !== undefined) return measuredScrollbarWidth;
  const probe = document.createElement("div");
  probe.style.cssText =
    "position:absolute;visibility:hidden;width:100px;height:100px;overflow:scroll";
  document.body.append(probe);
  measuredScrollbarWidth = probe.offsetWidth - probe.clientWidth;
  probe.remove();
  return measuredScrollbarWidth;
};

const isVerticalScrollOverflow = (overflowY: string): boolean =>
  overflowY === "auto" || overflowY === "scroll" || overflowY === "overlay";

const verticalScrollerFor = (element: HTMLElement): HTMLElement | undefined => {
  for (let current: HTMLElement | null = element; current; current = current.parentElement) {
    if (isVerticalScrollOverflow(getComputedStyle(current).overflowY)) return current;
  }
  return undefined;
};

const scrollbarWidthOf = (element: HTMLElement): number => {
  const style = getComputedStyle(element);
  const borderX = parseFloat(style.borderLeftWidth) + parseFloat(style.borderRightWidth);
  return Math.max(0, element.offsetWidth - element.clientWidth - borderX);
};

const scrollContentHeight = (element: HTMLElement): number => {
  const style = getComputedStyle(element);
  const rect = element.getBoundingClientRect();
  const borderTop = parseFloat(style.borderTopWidth) || 0;
  const paddingTop = parseFloat(style.paddingTop) || 0;
  const paddingBottom = parseFloat(style.paddingBottom) || 0;
  const contentTop = rect.top + borderTop + paddingTop;
  let contentBottom = contentTop;
  for (const child of element.children) {
    if (!(child instanceof HTMLElement)) continue;
    const childStyle = getComputedStyle(child);
    const marginBottom = parseFloat(childStyle.marginBottom) || 0;
    contentBottom = Math.max(contentBottom, child.getBoundingClientRect().bottom + marginBottom);
  }
  return paddingTop + Math.max(0, contentBottom - contentTop) + paddingBottom;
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
  const updateScale = (): void => {
    if (!fitToWidth || !root || !renderedPages.length) return;
    const pagesRoot = root.querySelector<HTMLElement>(".orim-pages");
    if (!pagesRoot) return;
    const style = getComputedStyle(pagesRoot);
    const containerStyle = getComputedStyle(container);
    const available =
      pagesRoot.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const scroller = verticalScrollerFor(container);
    const scrollerStyle = scroller ? getComputedStyle(scroller) : containerStyle;
    const currentScrollbarWidth = scroller ? scrollbarWidthOf(scroller) : 0;
    const widthWithoutScrollbar = available + currentScrollbarWidth;
    const overflowY = scrollerStyle.overflowY;
    const scrollbarWidth =
      overflowY === "auto" || overflowY === "scroll"
        ? Math.max(currentScrollbarWidth, measureScrollbarWidth())
        : 0;
    const rowGap = parseFloat(style.rowGap) || 0;
    const fixedHeight =
      parseFloat(style.paddingTop) +
      parseFloat(style.paddingBottom) +
      Math.max(0, renderedPages.length - 1) * rowGap +
      parseFloat(containerStyle.paddingTop) +
      parseFloat(containerStyle.paddingBottom);
    let viewportHeight = container.clientHeight;
    if (scroller && scroller !== container) {
      const heightOutsideViewer = Math.max(
        0,
        scrollContentHeight(scroller) - container.getBoundingClientRect().height,
      );
      viewportHeight = scroller.clientHeight - heightOutsideViewer;
    }
    const width = chooseFitWidth(
      widthWithoutScrollbar,
      scrollbarWidth,
      overflowY,
      viewportHeight,
      fixedHeight,
      renderedPages.map((page) => ({
        width: naturalPageWidth(page, context.comments),
        height: naturalPageHeight(page),
      })),
    );
    for (const page of renderedPages) {
      const naturalWidth = naturalPageWidth(page, context.comments);
      const scale = width > 0 && naturalWidth > width ? width / naturalWidth : 1;
      page.wrapper.style.setProperty("--orim-fit-scale", `${scale}`);
    }
  };
  const resizeObserver =
    fitToWidth && typeof ResizeObserver !== "undefined"
      ? new ResizeObserver(() => updateScale())
      : undefined;
  resizeObserver?.observe(container);
  const verticalScroller = verticalScrollerFor(container);
  if (verticalScroller && verticalScroller !== container) resizeObserver?.observe(verticalScroller);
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
