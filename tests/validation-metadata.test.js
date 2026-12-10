import { expect, test } from 'bun:test';
import { Workbook, readWorkbook, writeWorkbook, XlsxError } from '../src/index.js';

const legacy = name => Bun.file(new URL(`./fixtures/${name}.xls`, import.meta.url)).bytes();

test('retains BIFF8 formulas and numeric dates only when validation metadata is requested', async () => {
	const formulas = await legacy('libreoffice-formulas');
	const ordinary = await readWorkbook(formulas);
	const normal = ordinary.getWorksheet('Formula results').getCell('D1');
	expect(normal.value).toBe('');
	expect(normal.legacyFormula).toBeUndefined();

	const validated = await readWorkbook(formulas, { validationMetadata: true });
	const results = validated.getWorksheet('Formula results');
	expect(results.getRow(1).values.slice(1)).toEqual(['α β', true, { error: '#DIV/0!' }, '']);
	for (const address of ['A1', 'B1', 'C1', 'D1']) {
		expect(results.getCell(address).legacyFormula).toBe(true);
	}

	const dates = await readWorkbook(await legacy('xlwt-1904'), { validationMetadata: true });
	const cell = dates.getWorksheet('Données').getCell('G3');
	expect(dates.properties.date1904).toBe(true);
	expect(cell.value).toEqual(new Date('2026-10-08T12:30:00Z'));
	expect(cell.importDateSerial).toBeCloseTo(44841.520833333336);
	expect(cell.numFmt).toBe('YYYY-MM-DD HH:MM');
	expect(cell.legacyFormula).toBeUndefined();
});

test('retains XLSX number formats and original numeric date serials for validation', async () => {
	const original = new Workbook();
	original.properties.date1904 = true;
	const sheet = original.addWorksheet('Records');
	sheet.getCell('A1').value = 123;
	sheet.getCell('A1').numFmt = '00000';
	sheet.getCell('B1').value = 1;
	sheet.getCell('B1').numFmt = 'yyyy-mm-dd';
	const bytes = await writeWorkbook(original);
	const ordinary = (await readWorkbook(bytes)).getWorksheet('Records');
	expect(ordinary.getCell('A1').numFmt).toBe('General');
	expect(ordinary.getCell('B1').importDateSerial).toBeUndefined();

	for (const options of [{}, { preservePresentation: true }]) {
		const workbook = await readWorkbook(bytes, { ...options, validationMetadata: true });
		const validated = workbook.getWorksheet('Records');
		expect(workbook.properties.date1904).toBe(true);
		expect(validated.getCell('A1').value).toBe(123);
		expect(validated.getCell('A1').numFmt).toBe('00000');
		expect(validated.getCell('B1').value).toEqual(new Date('1904-01-02T00:00:00Z'));
		expect(validated.getCell('B1').importDateSerial).toBe(1);
	}
});

test('selects worksheets by exact name or ordinal in workbook order', async () => {
	const workbook = new Workbook();
	workbook.addWorksheet('Large').getCell('A10').value = 'skip';
	workbook.addWorksheet('Second').getCell('A1').value = 'read';
	workbook.addWorksheet('Third').getCell('A1').value = 'read';
	const xlsx = await writeWorkbook(workbook);
	const selected = await readWorkbook(xlsx, { sheetSelection: ['Third', 1, 'Second'], rows: 1 });
	expect(selected.worksheets.map(sheet => sheet.name)).toEqual(['Second', 'Third']);
	expect((await readWorkbook(xlsx, { sheetSelection: ['second'] })).worksheets).toEqual([]);

	const xls = await legacy('xlwt-1904');
	const selectedLegacy = await readWorkbook(xls, { sheetSelection: [1, 'Second'], rows: 1 });
	expect(selectedLegacy.worksheets.map(sheet => sheet.name)).toEqual(['Second']);
	expect(selectedLegacy.getWorksheet('Second').getCell('A1').value).toBe('001234567');
});

test('rejects invalid validation metadata and worksheet selection options', async () => {
	const workbook = new Workbook();
	workbook.addWorksheet('Records');
	const bytes = await writeWorkbook(workbook);
	for (const options of [
		{ validationMetadata: 1 },
		{ sheetSelection: 'Records' },
		{ sheetSelection: [-1] },
		{ sheetSelection: [null] },
		{ sheetSelection: [0], preserveTemplate: true },
		{ sheetSelection: [0], preservePresentation: true },
	]) {
		await expect(readWorkbook(bytes, options)).rejects.toBeInstanceOf(XlsxError);
	}
});
