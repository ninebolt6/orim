import { useLayoutEffect, useRef } from "react";
import type { HTMLAttributes, JSX } from "react";
import { renderDocument } from "@orim/core";
import type { ChangesMode, DocxDocument } from "@orim/core";

export interface DocxViewerProps extends HTMLAttributes<HTMLDivElement> {
  document: DocxDocument | null | undefined;
  changes?: ChangesMode;
  comments?: boolean;
  /** Scale each page down when it is wider than its container. Render-time only. */
  fitToWidth?: boolean;
}

export const DocxViewer = ({
  document,
  changes = "markup",
  comments = true,
  fitToWidth = false,
  ...rest
}: DocxViewerProps): JSX.Element => {
  const element = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    const container = element.current;
    if (!document || !container) return;
    const rendered = renderDocument(document, container, { changes, comments, fitToWidth });
    return () => rendered.destroy();
  }, [document, changes, comments, fitToWidth]);

  return <div {...rest} ref={element} />;
};
