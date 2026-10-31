import { XlsxError } from './model-address.js';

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
function invalid(): never { throw new XlsxError('The file is not a valid .xlsx workbook archive.'); }

/** Decode and bound a ZIP32 central-directory header independently of its storage source. */
export function readCentralHeader(view: DataView, cursor: number, end: number): CentralHeader {
	if (cursor + 46 > end || view.getUint32(cursor, true) !== 0x02014b50) invalid();
	const nameLength = view.getUint16(cursor + 28, true);
	const header: CentralHeader = {
		flags: view.getUint16(cursor + 8, true),
		method: view.getUint16(cursor + 10, true),
		crc: view.getUint32(cursor + 16, true),
		compressed: view.getUint32(cursor + 20, true),
		size: view.getUint32(cursor + 24, true),
		local: view.getUint32(cursor + 42, true),
		nameLength,
		next: cursor + 46 + nameLength + view.getUint16(cursor + 30, true) + view.getUint16(cursor + 32, true)
	};
	if (header.next > end || header.flags & 0x2041 ||
		(header.method !== 0 && header.method !== 8) || header.compressed === 0xffffffff ||
		header.size === 0xffffffff || header.local === 0xffffffff || view.getUint16(cursor + 34, true) !== 0)
		invalid();
	return header;
}
