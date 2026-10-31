import { cellAddress } from './model-address.js';

type Position = { row: number; column: number };
type Reference = { row?: number; column?: number; absoluteRow: boolean; absoluteColumn: boolean };

function bracketEnd(formula: string, index: number): number {
	let depth = 1;
	while (depth && index < formula.length) {
		const next = formula[index++];
		// Structured column headers escape special characters with an apostrophe.
		if (next === "'") { index = Math.min(index + 1, formula.length); continue; }
		if (next === '[') depth++;
		if (next === ']') depth--;
	}
	return index;
}

function formulaTokens(formula: string): string[] {
	const tokens: string[] = [];
	const pattern = /"(?:[^"]|"")*"|'(?:[^']|'')*'|[\p{L}\p{N}_.$\\]+|\s+|./suy;
	for (let index = 0; index < formula.length;) {
		const start = index;
		if (formula[index] === '[') index = bracketEnd(formula, index + 1);
		else {
			pattern.lastIndex = index;
			pattern.exec(formula);
			index = pattern.lastIndex;
		}
		tokens.push(formula.slice(start, index));
	}
	return tokens;
}

function reference(token: string): Reference | undefined {
	const cell = /^(\$?)([A-Z]{1,3})(?:(\$?)([1-9]\d*))?$/i.exec(token);
	if (cell) {
		const column = [...cell[2].toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
		const row = cell[4] === undefined ? undefined : Number(cell[4]);
		if (column > 16_384 || (row !== undefined && row > 1_048_576)) return undefined;
		return { column, row, absoluteColumn: !!cell[1], absoluteRow: !!cell[3] };
	}
	const row = /^(\$?)([1-9]\d*)$/.exec(token);
	if (!row || Number(row[2]) > 1_048_576) return undefined;
	return { row: Number(row[2]), absoluteRow: !!row[1], absoluteColumn: false };
}

function shiftedAxis(value: number | undefined, absolute: boolean, delta: number): number | undefined {
	if (value === undefined) return undefined;
	return value + (absolute ? 0 : delta);
}

function axisText(value: string | number | undefined, absolute: boolean): string {
	if (value === undefined) return '';
	return (absolute ? '$' : '') + value;
}

function shiftReference(ref: Reference, from: Position, to: Position): string {
	const column = shiftedAxis(ref.column, ref.absoluteColumn, to.column - from.column);
	const row = shiftedAxis(ref.row, ref.absoluteRow, to.row - from.row);
	if (column !== undefined && (column < 1 || column > 16_384)) return '#REF!';
	if (row !== undefined && (row < 1 || row > 1_048_576)) return '#REF!';
	const letters = column === undefined ? undefined : cellAddress(1, column).slice(0, -1);
	return axisText(letters, ref.absoluteColumn) + axisText(row, ref.absoluteRow);
}

function neighbor(tokens: string[], index: number, direction: number): number {
	do { index += direction; } while (index >= 0 && index < tokens.length && /^\s+$/.test(tokens[index]));
	return index;
}

function shiftToken(tokens: string[], index: number, from: Position, to: Position): string {
	const token = tokens[index];
	const next = neighbor(tokens, index, 1), previous = neighbor(tokens, index, -1);
	// A cell-like sheet name (including a 3D sheet range) is not a cell reference.
	if (tokens[next] === '!' || tokens[next] === '(' ||
		(tokens[next] === ':' && tokens[neighbor(tokens, neighbor(tokens, next, 1), 1)] === '!')) return token;
	const ref = reference(token);
	if (!ref) return token;
	if (ref.row === undefined || ref.column === undefined) {
		const partnerIndex = tokens[next] === ':' ? neighbor(tokens, next, 1) : neighbor(tokens, previous, -1);
		if (tokens[next] !== ':' && tokens[previous] !== ':') return token;
		const partner = reference(tokens[partnerIndex] ?? '');
		if (!partner || (ref.row === undefined) !== (partner.row === undefined) ||
			(ref.column === undefined) !== (partner.column === undefined)) return token;
	}
	return shiftReference(ref, from, to);
}

/** Parse once per master and shift only references, preserving strings and table selectors. */
export function sharedFormula(formula: string, from: Position): (to: Position) => string {
	const tokens = formulaTokens(formula);
	return (to) => tokens.map((_, index) => shiftToken(tokens, index, from, to)).join('');
}
