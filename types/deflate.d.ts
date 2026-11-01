/** CompressionStream's zlib envelope has a two-byte header and four-byte Adler32 trailer.
 * Its dictionary flag is unsupported, so removing that envelope yields raw ZIP DEFLATE.
 */
export declare function deflate(input: Uint8Array<ArrayBuffer>, signal?: AbortSignal): Promise<Uint8Array>;
