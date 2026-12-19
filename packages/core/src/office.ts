import { findRelationship, loadOpc, type OpcPackage } from "./opc/package";
import type { OfficeSource } from "./source";
import type { DocxDocument } from "./docx/model";
import type { PptxPresentation } from "./pptx/model";
import type { XlsxWorkbook } from "./xlsx/model";

export type ParsedOffice =
  | { readonly kind: "docx"; readonly document: DocxDocument }
  | { readonly kind: "xlsx"; readonly workbook: XlsxWorkbook }
  | { readonly kind: "pptx"; readonly presentation: PptxPresentation };

type OfficeType = ParsedOffice["kind"];

const mainPartTypes = new Map<string, OfficeType>([
  ["application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "docx"],
  ["application/vnd.ms-word.document.macroenabled.main+xml", "docx"],
  ["application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml", "docx"],
  ["application/vnd.ms-word.template.macroenabledtemplate.main+xml", "docx"],
  ["application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "xlsx"],
  ["application/vnd.ms-excel.sheet.macroenabled.main+xml", "xlsx"],
  ["application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml", "xlsx"],
  ["application/vnd.ms-excel.template.macroenabled.main+xml", "xlsx"],
  ["application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml", "pptx"],
  ["application/vnd.ms-powerpoint.presentation.macroenabled.main+xml", "pptx"],
  ["application/vnd.openxmlformats-officedocument.presentationml.template.main+xml", "pptx"],
  ["application/vnd.ms-powerpoint.template.macroenabled.main+xml", "pptx"],
  ["application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml", "pptx"],
  ["application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml", "pptx"],
]);

const strictOfficeDocument =
  "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";

const detectOfficeType = async (opc: OpcPackage): Promise<OfficeType> => {
  const officeDocument = findRelationship(await opc.relationships(""), "officeDocument");
  if (!officeDocument)
    throw new Error("Not an Office Open XML package: office document relationship not found.");
  const mainPart = opc.resolve("", officeDocument.target);
  const mime = await opc.mime(mainPart);
  const type = mainPartTypes.get(mime.toLowerCase());
  if (!type) throw new Error(`Unsupported Office document content type: ${mime}.`);
  if (type !== "xlsx" && officeDocument.type === strictOfficeDocument)
    throw new Error(
      "Strict OOXML is supported only for spreadsheets; convert this Word or PowerPoint file to transitional OOXML.",
    );
  return type;
};

export const parseOffice = async (input: OfficeSource): Promise<ParsedOffice> => {
  const opc = await loadOpc(input);
  const type = await detectOfficeType(opc);
  if (type === "docx") {
    const { parseDocxOpc } = await import("./docx/parse/document");
    return { kind: type, document: await parseDocxOpc(opc) };
  }
  if (type === "xlsx") {
    const { parseXlsxOpc } = await import("./xlsx/parse");
    return { kind: type, workbook: await parseXlsxOpc(opc) };
  }
  const { parsePptxOpc } = await import("./pptx/parse/presentation");
  return { kind: type, presentation: await parsePptxOpc(opc) };
};
