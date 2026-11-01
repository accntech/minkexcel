import { type CellValue } from './model.js';
export type RandomAccessSource = {
    size: number;
    read(offset: number, length: number): Promise<Uint8Array>;
};
export type StreamSource = RandomAccessSource | Uint8Array | Blob;
export type StreamReadOptions = {
    fileBytes?: number;
    entries?: number;
    entryBytes?: number;
    totalBytes?: number;
    compressionRatio?: number;
    rows?: number;
    columns?: number;
    cells?: number;
    sharedStringsBytes?: number;
    metadataBytes?: number;
    rowBytes?: number;
    chunkBytes?: number;
    sharedFormulas?: number;
};
export type StreamWriteOptions = {
    creator?: string;
    date1904?: boolean;
    sharedFormulas?: number;
};
export type StreamingWorksheet = {
    name: string;
    rows: Iterable<readonly CellValue[]> | AsyncIterable<readonly CellValue[]>;
};
/** Values are zero-based and sparse; consumers must exhaust the iterator to validate entry CRCs. */
export type WorkbookRow = {
    sheetName: string;
    rowNumber: number;
    values: CellValue[];
};
/** Incremental STORE ZIP output; only the current row, sheet names and shared masters are retained. */
export declare function writeWorkbookStream(sheets: Iterable<StreamingWorksheet> | AsyncIterable<StreamingWorksheet>, options?: StreamWriteOptions, signal?: AbortSignal): AsyncGenerator<Uint8Array>;
/** Incremental worksheet values; exhaust iteration to certify XML and CRC validation. */
export declare function readWorkbookRows(input: StreamSource, options?: StreamReadOptions, signal?: AbortSignal): AsyncGenerator<WorkbookRow>;
