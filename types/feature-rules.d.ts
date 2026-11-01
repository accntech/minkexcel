import type { Worksheet, Style, ConditionalFormattingRule, SheetProtection } from './model.js';
import { type XmlNode } from './xml.js';
import type { FeatureStyles } from './feature-common.js';
export declare function protectionXml(protection?: SheetProtection): string;
export declare function readProtection(node?: XmlNode): SheetProtection | undefined;
export declare function conditionalFormattingXml(sheet: Worksheet, styles: FeatureStyles): string;
export declare function readConditionalFormatting(document: XmlNode, differentialStyles: Style[]): {
    ref: string;
    rules: ConditionalFormattingRule[];
}[];
export declare function conditionalFormattingExtensionsXml(sheet: Worksheet): string;
