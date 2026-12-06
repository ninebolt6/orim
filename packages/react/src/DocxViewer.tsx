import { useLayoutEffect, useRef } from "react";
import type { HTMLAttributes, JSX } from "react";
import { renderDocument } from "@orim/core/docx";
import type { ChangesMode, DocxDocument } from "@orim/core/docx";

export interface DocxViewerProps extends HTMLAttributes<HTMLDivElement> {
  document: DocxDocument | null | undefined;
  changes?: ChangesMode;
  comments?: boolean;
  /** Page zoom: `"fit-width"` scales wide pages down to the container; a number is a fixed scale. Render-time only. */
  zoom?: number | "fit-width";
}

export const DocxViewer = ({
  document,
  changes = "markup",
  comments = true,
  zoom = "fit-width",
  children,
  ...rest
}: DocxViewerProps): JSX.Element => {
  const element = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    const container = element.current;
    if (!document || !container) return;
    const rendered = renderDocument(document, container, { changes, comments, zoom });
    return () => rendered.destroy();
  }, [document, changes, comments, zoom]);

  return (
    <div {...rest}>
      <div className="orim-docx-mount" ref={element} />
      {children}
    </div>
  );
};
