import { expect, test } from 'bun:test';
import { Workbook, XlsxError,                } from '../src/model.js';

test('array row input preserves sparse positions and skips nullish entries', () => {
	const sheet = new Workbook().addWorksheet('Sparse');
	const values            = ['A', , 'C', null, undefined, 0, false, ''];
	const row = sheet.addRow(values);
	expect(row.getCell(1).value).toBe('A');
	expect(row.cells.has(2)).toBe(false);
	expect(row.getCell(3).value).toBe('C');
	expect(row.cells.has(4)).toBe(false);
	expect(row.cells.has(5)).toBe(false);
	expect(row.getCell(6).value).toBe(0);
	expect(row.getCell(7).value).toBe(false);
	expect(row.getCell(8).value).toBe('');
});

test('array row input snapshots accessor values once before validation', () => {
	const sheet = new Workbook().addWorksheet('Accessors');
	let reads = 0;
	const values            = [];
	Object.defineProperty(values, 0, {
		get() { reads++; return reads === 1 ? '00123' : { invalid: true }; },
		configurable: true,
	});
	values.length = 1;
	const row = sheet.addRow(values);
	expect(reads).toBe(1);
	expect(row.getCell(1).value).toBe('00123');
});

for (const value of [{ invalid: true }, [], Symbol('unsupported'), 1n, () => 'unsupported']) {
	test(`invalid array input rejects atomically: ${typeof value}`, () => {
		const row = new Workbook().addWorksheet('Atomic').addRow(['Keep', 42]);
		const originalCell = row.getCell(1);
		originalCell.font = { bold: true };
		originalCell.note = 'Keep note';
		expect(() => { row.values = ['Replacement', value]; }).toThrow(XlsxError);
		expect(row.getCell(1)).toBe(originalCell);
		expect(row.getCell(1).value).toBe('Keep');
		expect(row.getCell(1).font).toEqual({ bold: true });
		expect(row.getCell(1).note).toBe('Keep note');
		expect(row.getCell(2).value).toBe(42);
	});
}

test('array row input retains all supported value objects without cloning', () => {
	const date = new Date('2026-11-01T00:00:00Z');
	const values              = [
		'00123', 0, false, date, { formula: '1+1', result: 2 },
		{ formula: 'A1:A2*2', shareType: 'array', ref: 'F1:F2', result: 2 },
		{ sharedFormula: 'E1', result: 2 }, { error: '#N/A' },
		{ richText: [{ text: 'Rich', font: { bold: true } }] },
		{ text: 'Site', hyperlink: 'https://example.com', tooltip: 'Visit' },
	];
	const row = new Workbook().addWorksheet('Values').addRow(values);
	values.forEach((value, index) => expect(row.getCell(index + 1).value).toBe(value));
});

test('keyed object rows retain own-key mapping and validation atomicity', () => {
	const sheet = new Workbook().addWorksheet('Keyed');
	sheet.columns = [{ key: 'id' }, { key: 'amount' }, { key: 'ignored' }];
	const input = Object.assign(Object.create({ ignored: 'Prototype value' }), { id: '00123', amount: 0 });
	const row = sheet.addRow(input);
	expect(row.values.slice(1)).toEqual(['00123', 0]);
	expect(row.cells.has(3)).toBe(false);
	expect(() => { row.values = { id: 'Replacement', amount: { invalid: true } }; }).toThrow(XlsxError);
	expect(row.values.slice(1)).toEqual(['00123', 0]);
});
