import { type Workbook, type Worksheet, type CellValue } from "./model.js";
import { type XmlNode } from "./xml.js";
type TemplatePart = {
    path: string;
    xml: string;
    document: XmlNode;
};
export type TemplateRow = {
    node: XmlNode;
    cells: Map<number, XmlNode>;
};
export type TemplateSheet = TemplatePart & {
    sheet: Worksheet;
    rows: Map<number, TemplateRow>;
    values: Map<string, string>;
    presentation: string;
};
type Template = {
    parts: Map<string, Uint8Array>;
    sheets: TemplateSheet[];
    date1904: boolean;
    dateStyles: boolean[];
    workbook: TemplatePart;
    core?: TemplatePart;
    metadata: string;
    calculation: string;
    bookPresentation: string;
};
export declare const templates: WeakMap<Workbook, Template>;
export declare function valueKey(value: CellValue): string;
export declare const metadataKey: (book: Workbook) => string;
export declare function presentationKey(sheet: Worksheet): string;
export declare function workbookPresentationKey(book: Workbook): string;
export declare function templateArchive(book: Workbook): Map<string, string | Uint8Array> | undefined;
export {};
