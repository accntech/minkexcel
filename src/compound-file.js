import { XlsxError, XlsxLimitError } from './model-address.js';
import { checkpoint } from './async.js';

const endOfChain = 0xfffffffe;
const freeEntry = 0xffffffff;

export function isCompoundFile(bytes) {
    return bytes.length >= 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf &&
        bytes[2] === 0x11 && bytes[3] === 0xe0 && bytes[4] === 0xa1 &&
        bytes[5] === 0xb1 && bytes[6] === 0x1a && bytes[7] === 0xe1;
}

function invalid() {
    throw new XlsxError('Invalid .xls compound file.');
}

function viewOf(bytes) {
    return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

class CompoundFile {
    constructor(bytes) {
        const header = viewOf(bytes.subarray(0, 512));
        if (header.byteLength !== 512)
            invalid();
        this.version = header.getUint16(26, true);
        const shift = header.getUint16(30, true);
        if (!((this.version === 3 && shift === 9) || (this.version === 4 && shift === 12)) ||
            header.getUint16(28, true) !== 0xfffe || header.getUint16(32, true) !== 6 ||
            header.getUint32(56, true) !== 4096)
            invalid();
        this.bytes = bytes;
        this.header = header;
        this.sectorSize = 1 << shift;
        this.sectorCount = bytes.length / this.sectorSize - 1;
        if (!Number.isInteger(this.sectorCount) || this.sectorCount < 1)
            invalid();
        this.used = new Set();
        this.fat = this.readFat();
    }

    takeSector(id) {
        if (id >= this.sectorCount || this.used.has(id))
            invalid();
        this.used.add(id);
        const start = (id + 1) * this.sectorSize;
        return this.bytes.subarray(start, start + this.sectorSize);
    }

    readFat() {
        const header = this.header;
        const count = header.getUint32(44, true);
        const difatCount = header.getUint32(72, true);
        if (!count || count + difatCount > this.sectorCount)
            invalid();
        const fat = [];
        const addEntries = (view, start, end) => {
            for (let offset = start; offset < end; offset += 4) {
                const id = view.getUint32(offset, true);
                if (id === freeEntry)
                    continue;
                if (fat.length >= count)
                    invalid();
                fat.push(viewOf(this.takeSector(id)));
            }
        };
        addEntries(header, 76, 512);
        let id = header.getUint32(68, true);
        for (let index = 0; index < difatCount; index++) {
            const difat = viewOf(this.takeSector(id));
            addEntries(difat, 0, this.sectorSize - 4);
            id = difat.getUint32(this.sectorSize - 4, true);
        }
        if (fat.length !== count || (difatCount && id !== endOfChain))
            invalid();
        return fat;
    }

    nextSector(id) {
        const entries = this.sectorSize / 4;
        const block = this.fat[Math.floor(id / entries)];
        if (!block)
            invalid();
        return block.getUint32((id % entries) * 4, true);
    }

    *chain(start) {
        for (let id = start; id !== endOfChain; id = this.nextSector(id))
            yield this.takeSector(id);
    }

    readStream(start, size) {
        if (size > this.bytes.length - this.sectorSize)
            invalid();
        const result = new Uint8Array(size);
        let offset = 0;
        for (const sector of this.chain(start)) {
            if (offset >= size)
                invalid();
            result.set(sector.subarray(0, size - offset), offset);
            offset += sector.length;
        }
        if (offset < size)
            invalid();
        return result;
    }

    async directory(limits, signal) {
        const sectors = [];
        for (const sector of this.chain(this.header.getUint32(48, true))) {
            if (signal && sectors.length % 128 === 0)
                await checkpoint(signal);
            sectors.push(viewOf(sector));
        }
        if (!sectors.length || (this.version === 4 && sectors.length !== this.header.getUint32(40, true)))
            invalid();
        const entriesPerSector = this.sectorSize / 128;
        const entryAt = id => {
            const block = sectors[Math.floor(id / entriesPerSector)];
            if (!block)
                invalid();
            return new DataView(block.buffer, block.byteOffset + (id % entriesPerSector) * 128, 128);
        };
        const root = entryAt(0);
        if (root.getUint8(66) !== 5)
            invalid();
        const streams = new Map();
        const seen = new Set([0]);
        const pending = [{ id: root.getUint32(76, true), atRoot: true }];
        while (pending.length) {
            const { id, atRoot } = pending.pop();
            if (id === freeEntry)
                continue;
            if (seen.has(id))
                invalid();
            if (seen.size > limits.entries)
                throw new XlsxLimitError(`The .xls file exceeds the ${limits.entries}-entry import limit.`);
            seen.add(id);
            const entry = entryAt(id);
            const type = entry.getUint8(66);
            if (type !== 1 && type !== 2)
                invalid();
            for (const offset of [68, 72])
                pending.push({ id: entry.getUint32(offset, true), atRoot });
            if (type === 1)
                pending.push({ id: entry.getUint32(76, true), atRoot: false });
            if (atRoot && type === 2) {
                const name = entryName(entry);
                if (streams.has(name))
                    invalid();
                streams.set(name, entry);
            }
        }
        const workbook = streams.get('workbook') ?? streams.get('book');
        if (!workbook)
            throw new XlsxError('Missing .xls workbook stream.');
        return { root, workbook };
    }

    size(entry) {
        const size = this.version === 3 ? entry.getUint32(120, true) : Number(entry.getBigUint64(120, true));
        if (size > this.bytes.length - this.sectorSize)
            invalid();
        return size;
    }

    readMiniStream(root, start, size) {
        const fatSize = this.header.getUint32(64, true) * this.sectorSize;
        const miniFat = viewOf(this.readStream(this.header.getUint32(60, true), fatSize));
        const miniStream = this.readStream(root.getUint32(116, true), this.size(root));
        const result = new Uint8Array(size);
        const seen = new Set();
        let id = start;
        for (let offset = 0; offset < size; offset += 64) {
            if (id >= miniFat.byteLength / 4 || id >= Math.floor(miniStream.length / 64) || seen.has(id))
                invalid();
            seen.add(id);
            result.set(miniStream.subarray(id * 64, id * 64 + Math.min(64, size - offset)), offset);
            id = miniFat.getUint32(id * 4, true);
        }
        if (id !== endOfChain)
            invalid();
        return result;
    }
}

function entryName(entry) {
    const length = entry.getUint16(64, true);
    if (length < 2 || length > 64 || length % 2 || entry.getUint16(length - 2, true) !== 0)
        invalid();
    let name = '';
    for (let offset = 0; offset < length - 2; offset += 2)
        name += String.fromCharCode(entry.getUint16(offset, true));
    return name.toLowerCase();
}

export async function readCompoundWorkbook(bytes, limits, signal) {
    const file = new CompoundFile(bytes);
    const { root, workbook } = await file.directory(limits, signal);
    const size = file.size(workbook);
    if (size > limits.entryBytes || size > limits.totalBytes)
        throw new XlsxLimitError(`The .xls workbook stream exceeds the ${Math.min(limits.entryBytes, limits.totalBytes)} bytes import limit.`);
    const start = workbook.getUint32(116, true);
    return size < 4096 ? file.readMiniStream(root, start, size) : file.readStream(start, size);
}
