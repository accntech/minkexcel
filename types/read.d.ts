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
};
/** Value-oriented import; preserveTemplate retains the archive for cell value edits. */
export declare function readWorkbook(bytes: Uint8Array, options?: ReadOptions, signal?: AbortSignal): Promise<Workbook>;
export {};
