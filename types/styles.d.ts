import type { Style, Font, Color } from './model.js';
import { type XmlNode } from './xml.js';
export declare function colorXml(tag: string, color?: Color): string;
export declare function parseColor(node?: XmlNode): Color | undefined;
export declare function fontContent(font: Partial<Font>): string;
export declare function parseFont(node: XmlNode): Font;
export declare class StyleTable {
    private fonts;
    private fills;
    private borders;
    private formats;
    private records;
    private differentials;
    private indexes;
    private numberFormatIds;
    private register;
    dxf(style: Style): number;
    id(style: Style): number;
    private styleId;
    toXml(): string;
}
export declare function readStyleTable(root: XmlNode): {
    styles: Style[];
    differentialStyles: Style[];
    dateStyles: boolean[];
};
