import { Workbook, Worksheet, type Style } from './model.js';
import { type XmlNode } from './xml.js';
type Extents = {
    rows: number;
    columns: number;
    cells: number;
};
export declare function readRowPresentation(row: ReturnType<Worksheet['getRow']>, node: XmlNode, styles: Style[]): void;
export declare function readWorksheetPresentation(sheet: Worksheet, document: XmlNode, styles: Style[], limits: Extents): void;
export declare function readWorkbookPresentation(book: Workbook, document: XmlNode): void;
export {};
