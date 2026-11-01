import type { Row, Worksheet } from './model.js';
type Axis = 'row' | 'column';
export declare function checkStructure(sheet: Worksheet): void;
export declare function shiftedMerges(sheet: Worksheet, axis: Axis, start: number, count: number, inserts: number): string[];
export declare function validateSplice(start: number, count: number, maximum: number): void;
export declare function moveRows(sheet: Worksheet, start: number, count: number, inserts: number): number;
export declare function moveColumns(sheet: Worksheet, start: number, count: number, inserts: number): void;
export declare function cloneRow(source: Row, target: Row): void;
export declare function unmergeMembers(sheet: Worksheet, start: {
    row: number;
    column: number;
}, end: {
    row: number;
    column: number;
}): void;
export {};
