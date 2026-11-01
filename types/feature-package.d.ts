import { type Workbook, type Worksheet, type Cell } from './model.js';
import { type FeaturePackage, type FeatureRelationship, type FeatureStyles } from './feature-common.js';
export declare function writeFeatureParts(book: Workbook, sheet: Worksheet, index: number, styles: FeatureStyles, result: FeaturePackage, relationships: FeatureRelationship[], notes: Cell[]): void;
