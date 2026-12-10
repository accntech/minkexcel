import { type ArchiveLimits } from './zip.js';
import { Workbook } from './model.js';
type Limits = ArchiveLimits & {
    rows: number;
    columns: number;
    cells: number;
};
export type ReadLimits = Partial<Limits>;
export type ReadOptions = ReadLimits & {
    preserveTemplate?: boolean;
    preservePresentation?: boolean;
    /** Retain number formats, workbook date system and legacy formula markers for import validation. */
    validationMetadata?: boolean;
    /** Read only these worksheets, by exact name or zero-based index. */
    sheetSelection?: readonly (string | number)[];
};
/** Imports XLSX workbooks and Excel 97–2003 (.xls) worksheet values. Preservation options apply to XLSX. */
export declare function readWorkbook(bytes: Uint8Array, options?: ReadOptions, signal?: AbortSignal): Promise<Workbook>;
export {};
