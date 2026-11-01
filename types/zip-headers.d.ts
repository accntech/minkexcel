export type CentralHeader = {
    flags: number;
    method: number;
    crc: number;
    compressed: number;
    size: number;
    local: number;
    nameLength: number;
    next: number;
};
/** Decode and bound a ZIP32 central-directory header independently of its storage source. */
export declare function readCentralHeader(view: DataView, cursor: number, end: number): CentralHeader;
