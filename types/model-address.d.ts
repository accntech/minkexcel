export type Address = {
    row: number;
    column: number;
};
export declare function validateRow(row: number): void;
export declare function validateColumn(column: number): void;
export declare class XlsxError extends Error {
    readonly _tag = "XlsxError";
}
export declare class XlsxLimitError extends XlsxError {
}
export declare function columnLetter(column: number): string;
export declare function cellAddress(row: number, column: number): string;
export declare function parseAddress(address: string): Address;
