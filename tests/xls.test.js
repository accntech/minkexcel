import { test, expect } from 'bun:test';
import { readWorkbook, writeWorkbook, XlsxError, XlsxLimitError } from '../src/index.js';

const fixture = new URL('./fixtures/xlwt-1904.xls', import.meta.url);
const legacyBytes = () => Bun.file(fixture).bytes();

test('imports Excel 97–2003 values through readWorkbook', async () => {
	const bytes = await legacyBytes();
	const padded = new Uint8Array(bytes.length + 10);
	padded.set(bytes, 5);
	const workbook = await readWorkbook(padded.subarray(5, 5 + bytes.length));
	expect(workbook.worksheets.map(sheet => sheet.name)).toEqual(['Données', 'Second']);
	const data = workbook.getWorksheet('Données');
	expect(data.getCell('A1').value).toBeNull();
	expect(data.getRow(3).values.slice(1)).toEqual([
		'001234567', 'α & <Co> 🧾', -12.25, 42, false, 'éα'.repeat(5000),
		new Date('2026-10-08T12:30:00Z'), { error: '#DIV/0!' }
	]);
	expect(workbook.getWorksheet('Second').getCell('A1').value).toBe('001234567');
	const reopened = await readWorkbook(await writeWorkbook(workbook));
	expect(reopened.getWorksheet('Données').getRow(3).values).toEqual(data.getRow(3).values);
});

test('applies byte and worksheet import limits to legacy files', async () => {
	const bytes = await legacyBytes();
	for (const options of [
		{ fileBytes: bytes.length - 1 }, { entryBytes: 1 }, { totalBytes: 1 },
		{ entries: 0 }, { rows: 1 }, { columns: 7 }, { cells: 23 }
	]) {
		await expect(readWorkbook(bytes, options)).rejects.toBeInstanceOf(XlsxLimitError);
	}
});

test('reports preservation modes unavailable for legacy files', async () => {
	const bytes = await legacyBytes();
	for (const options of [{ preserveTemplate: true }, { preservePresentation: true }])
		await expect(readWorkbook(bytes, options)).rejects.toThrow(/\.xls.*preserv/i);
});

test('rejects a truncated legacy compound file', async () => {
	const bytes = await legacyBytes();
	await expect(readWorkbook(bytes.subarray(0, bytes.length - 1))).rejects.toBeInstanceOf(XlsxError);
});

test('imports cached formula values from an XLS workbook in the mini stream', async () => {
	const bytes = await Bun.file(new URL('./fixtures/libreoffice-formulas.xls', import.meta.url)).bytes();
	const workbook = await readWorkbook(bytes);
	const customers = workbook.getWorksheet('Customers');
	expect(customers.getCell('C3').value).toBe(3);
	expect(customers.getCell('F3').value).toEqual(new Date('2026-10-08T12:30:00Z'));
	expect(workbook.getWorksheet('Formula results').getRow(1).values.slice(1)).toEqual([
		'α β', true, { error: '#DIV/0!' }, ''
	]);
});

test('preserves the abort reason during a legacy import', async () => {
	const bytes = await legacyBytes();
	const controller = new AbortController();
	const pending = readWorkbook(bytes, {}, controller.signal);
	const reason = new Error('Cancel legacy import');
	controller.abort(reason);
	await expect(pending).rejects.toBe(reason);
});
