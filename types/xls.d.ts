import type { Workbook } from './model.js';
import type { ReadLimits, ReadOptions } from './read.js';

export declare function readXls(bytes: Uint8Array, limits: Required<ReadLimits>, signal?: AbortSignal, options?: Pick<ReadOptions, 'validationMetadata' | 'sheetSelection'>): Promise<Workbook>;
