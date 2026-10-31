import { cellAddress, parseAddress, XlsxError } from './model-address.js';
import type { Cell, Column, Row, Worksheet } from './model.js';

type Axis = 'row' | 'column';
function formulaCell(cell: Cell): boolean { const value = cell.value; return !!value && typeof value === 'object' && ('formula' in value || 'sharedFormula' in value); }
function hasPresentationReferences(sheet: Worksheet): boolean {
	return !!(sheet.tables.size || sheet.conditionalFormattings.length || sheet.images.length || sheet.autoFilter || sheet.pageSetup.printArea || sheet.pageSetup.printTitlesRow || sheet.pageSetup.printTitlesColumn);
}
export function checkStructure(sheet: Worksheet): void {
	const sheets = sheet.workbook?.worksheets ?? [sheet];
	if (sheet.workbook?.definedNames.model.length) throw new XlsxError('Structural edits with defined-name references are unsupported.');
	for (const candidate of sheets) {
		if (hasPresentationReferences(candidate)) throw new XlsxError('Structural edits with presentation references are unsupported.');
		for (const row of candidate.rows.values()) for (const cell of row.cells.values()) {
			if (formulaCell(cell) || cell.dataValidation) throw new XlsxError('Structural edits with formula or validation references are unsupported.');
		}
	}
}
function shifted(index: number, start: number, count: number, inserts: number): number | undefined {
	if (index < start) return index;
	if (index < start + count) return undefined;
	return index + inserts - count;
}
function mergeRange(range: string, axis: Axis, start: number, count: number, inserts: number): string | undefined {
	const [first, last] = range.split(':').map(parseAddress); const low = first[axis], high = last[axis];
	if (!count && start > low && start <= high && inserts) throw new XlsxError('Structural edits cannot split merged ranges.');
	const overlap = count && start <= high && start + count > low;
	if (overlap && (start > low || start + count <= high)) throw new XlsxError('Structural edits cannot split merged ranges.');
	const a = shifted(low, start, count, inserts), b = shifted(high, start, count, inserts);
	if (a === undefined || b === undefined) return undefined;
	first[axis] = a; last[axis] = b; return `${cellAddress(first.row, first.column)}:${cellAddress(last.row, last.column)}`;
}
export function shiftedMerges(sheet: Worksheet, axis: Axis, start: number, count: number, inserts: number): string[] {
	return sheet.merges.map(range => mergeRange(range, axis, start, count, inserts)).filter((range): range is string => range !== undefined);
}
export function validateSplice(start: number, count: number, maximum: number): void {
	if (!Number.isInteger(start) || start < 1 || start > maximum || !Number.isInteger(count) || count < 0 || start + count > maximum + 1) throw new XlsxError('Invalid splice range.');
}
export function moveRows(sheet: Worksheet, start: number, count: number, inserts: number): number {
	const moved = new Map<number, Row>();
	for (const [number, row] of sheet.rows) {
		const target = shifted(number, start, count, inserts); if (target === undefined) continue;
		cellAddress(target, 1); moved.set(target, row);
	}
	sheet.rows.clear(); let last = 0;
	for (const [number, row] of moved) { row.number = number; sheet.rows.set(number, row); last = Math.max(last, number); }
	return last;
}
function moveCells(row: Row, start: number, count: number, inserts: number): void {
	const moved = new Map<number, Cell>();
	for (const [number, cell] of row.cells) { const target = shifted(number, start, count, inserts); if (target !== undefined) { cellAddress(1, target); moved.set(target, cell); } }
	row.cells.clear(); for (const [number, cell] of moved) { cell.column = number; row.cells.set(number, cell); }
}
export function moveColumns(sheet: Worksheet, start: number, count: number, inserts: number): void {
	const moved = new Map<number, Column>();
	for (const [number, column] of sheet.columnDefinitions) { const target = shifted(number, start, count, inserts); if (target !== undefined) { cellAddress(1, target); moved.set(target, column); } }
	// Validate every target before mutating any cells.
	for (const row of sheet.rows.values()) for (const number of row.cells.keys()) { const target = shifted(number, start, count, inserts); if (target !== undefined) cellAddress(1, target); }
	for (const row of sheet.rows.values()) moveCells(row, start, count, inserts);
	sheet.columnDefinitions.clear(); for (const [number, column] of moved) { column.number = number; sheet.columnDefinitions.set(number, column); }
}
export function cloneRow(source: Row, target: Row): void {
	target.style = structuredClone(source.style); target.height = source.height; target.hidden = source.hidden; target.outlineLevel = source.outlineLevel;
	for (const [number, cell] of source.cells) { const copy = target.getCell(number); copy.value = structuredClone(cell.value); copy.style = structuredClone(cell.style); copy.note = structuredClone(cell.note); copy.dataValidation = structuredClone(cell.dataValidation); }
}

export function unmergeMembers(sheet: Worksheet, start: { row: number; column: number }, end: { row: number; column: number }): void {
	for (let row = start.row; row <= end.row; row++) for (let column = start.column; column <= end.column; column++) {
		const cell = sheet.getCell(row, column); const member = cell.master !== undefined; cell.master = undefined; if (member) cell.value = null;
	}
}
