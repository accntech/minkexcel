import type { Worksheet, Style, Cell } from './model.js';
import { type XmlNode } from './xml.js';
export type FeatureFragments = {
    sheetProtection: string;
    conditionalFormatting: string;
    dataValidations: string;
    hyperlinks: string;
    drawing: string;
    legacyDrawing: string;
    picture: string;
    tableParts: string;
    extLst: string;
};
export type FeaturePackage = {
    parts: Map<string, string | Uint8Array>;
    contentTypes: Array<{
        PartName: string;
        ContentType: string;
    }>;
    fragments: FeatureFragments;
};
export type FeatureStyles = {
    dxf(style: Style): number;
};
export type FeatureRelationship = {
    Id: string;
    Type: string;
    Target: string;
    TargetMode?: 'External';
};
export declare function relationshipsXml(entries: FeatureRelationship[]): string;
export declare function relationshipPath(owner: string): string;
export declare function relationshipId(node: XmlNode): string | undefined;
export declare function collectFeatureCells(sheet: Worksheet): {
    validations: Cell[];
    hyperlinks: Cell[];
    notes: Cell[];
};
