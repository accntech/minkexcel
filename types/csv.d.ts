import { Workbook, type Worksheet, type CellValue } from './model.js';
export type CsvReadOptions = {
    delimiter?: string;
    sheetName?: string;
    /** Skip the first source record; mapped row numbers start at one after it. */
    headers?: boolean;
    map?: (value: string, column: number, row: number) => CellValue;
    fileBytes?: number;
    rows?: number;
    columns?: number;
    cells?: number;
};
export type CsvWriteOptions = {
    delimiter?: string;
    lineEnding?: '\n' | '\r\n';
    includeEmptyRows?: boolean;
    bom?: boolean;
    map?: (value: CellValue, row: number, column: number) => string;
};
/** Import literal CSV text; conversion happens only through an explicit map callback. */
export declare function readCsv(input: string | Uint8Array, options?: CsvReadOptions, signal?: AbortSignal): Promise<Workbook>;
/** Export displayed scalar content and formula caches without evaluating formulas. */
export declare function writeCsv(sheet: Worksheet, options?: CsvWriteOptions, signal?: AbortSignal): Promise<string>;
