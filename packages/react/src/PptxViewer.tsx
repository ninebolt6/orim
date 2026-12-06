import { useLayoutEffect, useRef } from "react";
import type { HTMLAttributes, JSX } from "react";
import { renderPresentation } from "@orim/core/pptx";
import type { PptxPresentation, RenderedPresentation } from "@orim/core/pptx";

export interface PptxViewerProps extends HTMLAttributes<HTMLDivElement> {
  presentation: PptxPresentation | null | undefined;
  /** Render slides marked hidden in the deck; updates in place. */
  hiddenSlides?: boolean;
}

export const PptxViewer = ({
  presentation,
  hiddenSlides = false,
  children,
  ...rest
}: PptxViewerProps): JSX.Element => {
  const element = useRef<HTMLDivElement>(null);
  const rendered = useRef<
    { presentation: PptxPresentation; handle: RenderedPresentation } | undefined
  >(undefined);

  useLayoutEffect(() => {
    const container = element.current;
    const existing = rendered.current;
    if (!presentation || !container) {
      existing?.handle.destroy();
      rendered.current = undefined;
      return;
    }
    if (existing?.presentation === presentation) {
      existing.handle.update({ hiddenSlides });
      return;
    }
    existing?.handle.destroy();
    rendered.current = {
      presentation,
      handle: renderPresentation(presentation, container, { hiddenSlides }),
    };
  }, [presentation, hiddenSlides]);

  useLayoutEffect(
    () => () => {
      rendered.current?.handle.destroy();
      rendered.current = undefined;
    },
    [],
  );

  return (
    <div {...rest}>
      <div className="orim-pptx-mount" ref={element} />
      {children}
    </div>
  );
};
