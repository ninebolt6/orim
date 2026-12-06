export { parsePptx } from "./parse";
export {
  renderPptx,
  renderPresentation,
  type RenderedPresentation,
  type RenderPptxOptions,
  type RenderPresentationOptions,
} from "./render/presentation";
export type {
  Bounds,
  Bullet,
  CellBorders,
  Crop,
  Fill,
  Geometry,
  GeometryPath,
  GradientStop,
  GroupElement,
  Insets,
  LineBreak,
  LineStyle,
  PathCommand,
  PictureElement,
  PptxPresentation,
  RunStyle,
  ShapeElement,
  Slide,
  SlideElement,
  Spacing,
  TableCell,
  TableElement,
  TableRow,
  TextBody,
  TextParagraph,
  TextRun,
  Transform,
} from "./model";
export type { MediaPart } from "../common/media";
export type { OfficeSource } from "../source";
