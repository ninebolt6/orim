import type { OfficeSource } from "../source";
import type { DocxDocument } from "./model";
import { parseDocxModel } from "./parse/document";

export const parseDocx = async (input: OfficeSource): Promise<DocxDocument> => {
  return parseDocxModel(input);
};
