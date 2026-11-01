import { type Workbook, type Worksheet, type Style } from './model.js';
import { type XmlNode } from './xml.js';
export type FeatureReadContext = {
    hasPart(path: string): boolean;
    readXml(path: string): Promise<XmlNode>;
    readBytes(path: string): Promise<Uint8Array>;
    resolveTarget(owner: string, target: string): string;
    differentialStyles: Style[];
    limits?: {
        rows: number;
        columns: number;
        cells: number;
    };
};
export declare function readWorksheetFeatures(book: Workbook, sheet: Worksheet, document: XmlNode, owner: string, context: FeatureReadContext): Promise<void>;
