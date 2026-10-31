export type Address = { row: number; column: number };
const columnLetters = /* @__PURE__ */ new Map<number, string>();

export function validateRow(row: number): void {
	if (!Number.isInteger(row) || row < 1 || row > 1_048_576)
		throw new XlsxError('Invalid worksheet row.');
}

export function validateColumn(column: number): void {
	if (!Number.isInteger(column) || column < 1 || column > 16_384)
		throw new XlsxError('Invalid worksheet column.');
}

export class XlsxError extends Error {
	readonly _tag = 'XlsxError';
}

export class XlsxLimitError extends XlsxError {}

export function columnLetter(column: number): string {
	validateColumn(column);
	const cached = columnLetters.get(column);
	if (cached !== undefined) return cached;
	let result = '';
	for (let value = column; value > 0; value = Math.floor((value - 1) / 26))
		result = String.fromCharCode(65 + ((value - 1) % 26)) + result;
	columnLetters.set(column, result);
	return result;
}

export function cellAddress(row: number, column: number): string {
	validateRow(row);
	return columnLetter(column) + row;
}

export function parseAddress(address: string): Address {
	const match = /^([A-Z]+)([1-9]\d*)$/.exec(address);
	if (!match) throw new XlsxError('Invalid cell address.');
	let column = 0;
	for (let index = 0; index < match[1].length; index++)
		column = column * 26 + match[1].charCodeAt(index) - 64;
	const row = Number(match[2]);
	validateRow(row);
	validateColumn(column);
	return { row, column };
}

