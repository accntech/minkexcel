import type { ReadLimits } from './read.js';

export declare function isCompoundFile(bytes: Uint8Array): boolean;
export declare function readCompoundWorkbook(bytes: Uint8Array, limits: Required<ReadLimits>, signal?: AbortSignal): Promise<Uint8Array>;
