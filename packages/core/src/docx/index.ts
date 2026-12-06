export { parseDocx } from "./parse";
export { renderDocx, renderDocument } from "./render/document";
export type {
  ChangesMode,
  RenderDocumentOptions,
  RenderDocxOptions,
  RenderedDocument,
  UpdateDocumentOptions,
} from "./render/document";
export type {
  Block,
  ChangeKind,
  ChangeMark,
  DocxComment,
  DocxDocument,
  DocxSection,
  ImagePart,
  Inline,
  Paragraph,
  ParagraphProperties,
  RevisionInfo,
  SectionProperties,
  Table,
  TableCell,
  TableRow,
  TextStyle,
} from "./model";
export type { OfficeSource } from "../source";
