import { useLayoutEffect, useRef } from "react";
import type { HTMLAttributes, JSX } from "react";
import { renderDocument } from "@orim/core/docx";
import type { ChangesMode, DocxDocument, RenderedDocument } from "@orim/core/docx";

export interface DocxViewerProps extends HTMLAttributes<HTMLDivElement> {
  document: DocxDocument | null | undefined;
  changes?: ChangesMode;
  comments?: boolean;
  /** Page zoom: `"fit-width"` scales wide pages down to the container; a number is a fixed scale. Changing it remounts the renderer. */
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
  const rendered = useRef<
    { document: DocxDocument; zoom: number | "fit-width"; handle: RenderedDocument } | undefined
  >(undefined);

  useLayoutEffect(() => {
    const container = element.current;
    const existing = rendered.current;
    if (!document || !container) {
      existing?.handle.destroy();
      rendered.current = undefined;
      return;
    }
    if (existing?.document === document && existing.zoom === zoom) {
      existing.handle.update({ changes, comments });
      return;
    }
    existing?.handle.destroy();
    rendered.current = {
      document,
      zoom,
      handle: renderDocument(document, container, { changes, comments, zoom }),
    };
  }, [document, changes, comments, zoom]);

  useLayoutEffect(
    () => () => {
      rendered.current?.handle.destroy();
      rendered.current = undefined;
    },
    [],
  );

  return (
    <div {...rest}>
      <div className="orim-docx-mount" ref={element} />
      {children}
    </div>
  );
};
