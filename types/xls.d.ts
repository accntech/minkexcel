import type { Workbook } from './model.js';
import type { ReadLimits } from './read.js';

export declare function readXls(bytes: Uint8Array, limits: Required<ReadLimits>, signal?: AbortSignal): Promise<Workbook>;
