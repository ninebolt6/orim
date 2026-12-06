import type { OfficeSource } from "../source";
import type { PptxPresentation } from "./model";
import { parsePptxModel } from "./parse/presentation";

export const parsePptx = (input: OfficeSource): Promise<PptxPresentation> => parsePptxModel(input);
