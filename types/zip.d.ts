export type ArchiveLimits = {
    fileBytes: number;
    entries: number;
    entryBytes: number;
    totalBytes: number;
    compressionRatio: number;
};
export declare function crc32(bytes: Uint8Array): number;
/** ZIP32, methods STORE and DEFLATE. All offsets are bounded before access. */
export declare class ZipArchive {
    private bytes;
    private limits;
    private entries;
    constructor(bytes: Uint8Array, limits: ArchiveLimits);
    read(name: string, maximum?: number, signal?: AbortSignal): Promise<Uint8Array>;
    names(): string[];
}
/** Write DEFLATE-compressed ZIP entries with the platform compression API. */
export declare function writeZip(parts: ReadonlyMap<string, string | Uint8Array>, signal?: AbortSignal): Promise<Uint8Array>;
