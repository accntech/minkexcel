import { type Workbook, type Worksheet } from './model.js';
import { type FeaturePackage, type FeatureStyles } from './feature-common.js';
export { readWorksheetFeatures } from './feature-read.js';
export declare function writeWorksheetFeatures(book: Workbook, sheet: Worksheet, index: number, styles: FeatureStyles): FeaturePackage;
