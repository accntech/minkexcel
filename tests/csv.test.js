import { expect, test } from 'bun:test';
import { Workbook, XlsxError, XlsxLimitError } from '../src/model.js';
import { readCsv, writeCsv } from '../src/csv.js';

const data = (book          ) => [...book.worksheets[0].rows.values()].map(row => row.values.slice(1));

test('imports CSV as literal strings, preserving identifiers, empty fields and formula-like text', async () => {
	const book = await readCsv('id,amount,flag\r\n00123,12.50,false\r\n=1+1,,0\r\n');
	expect(data(book)).toEqual([['id', 'amount', 'flag'], ['00123', '12.50', 'false'], ['=1+1', '', '0']]);
});

test('reads escaped quotes, delimiters and multiline quoted values', async () => {
	const book = await readCsv('"a,b","a""b","line1\r\nline2"\n"",end,');
	expect(data(book)).toEqual([['a,b', 'a"b', 'line1\r\nline2'], ['', 'end', '']]);
});

test('decodes UTF-8 bytes and BOM and supports custom delimiters and sheet names', async () => {
	const book = await readCsv(new TextEncoder().encode('\uFEFF名前;値\r日本;001'), { delimiter: ';', sheetName: 'Import' });
	expect(book.worksheets[0].name).toBe('Import');
	expect(data(book)).toEqual([['名前', '値'], ['日本', '001']]);
});

for (const [input, expected] of [['', []], ['\uFEFF', []], ['\n', [['']]], [',', [['', '']]], ['a\n\n', [['a'], ['']]], ['a\r\nb', [['a'], ['b']]]]         ) {
	test(`handles empty records and endings ${JSON.stringify(input)}`, async () => {
		expect(data(await readCsv(input))).toEqual(expected);
	});
}

test('supports explicit value mapping and skipping an initial header record', async () => {
	const seen            = [];
	const book = await readCsv('id,n\n001,4', { headers: true, map: (value, column, row) => {
		seen.push([value, column, row]);
		return column === 2 ? Number(value) : value;
	} });
	expect(data(book)).toEqual([['001', 4]]);
	expect(seen).toEqual([['001', 1, 1], ['4', 2, 1]]);
});

for (const input of ['a"b,c', '"open', '"closed"oops,c', '"closed" ,c']) {
	test(`rejects malformed quoted CSV ${JSON.stringify(input)}`, async () => {
		await expect(readCsv(input)).rejects.toBeInstanceOf(XlsxError);
	});
}

test('rejects invalid UTF-8 bytes', async () => {
	await expect(readCsv(Uint8Array.of(0xff))).rejects.toThrow('UTF-8');
});

for (const options of [{ rows: 1 }, { columns: 1 }, { cells: 3 }, { fileBytes: 3 }]) {
	test(`enforces CSV import bounds ${JSON.stringify(options)}`, async () => {
		await expect(readCsv('a,b\nc,d', options)).rejects.toBeInstanceOf(XlsxLimitError);
	});
}

for (const options of [{ rows: -1 }, { columns: NaN }, { cells: 1.5 }, { fileBytes: Infinity }, { delimiter: '' }, { delimiter: '||' }, { delimiter: '"' }, { delimiter: '\n' }]) {
	test(`rejects invalid CSV options ${JSON.stringify(options)}`, async () => {
		await expect(readCsv('a', options)).rejects.toBeInstanceOf(XlsxError);
	});
}

test('exports scalars and cached formula results with RFC4180 escaping', async () => {
	const sheet = new Workbook().addWorksheet('Data');
	sheet.addRow(['001', 'a,b', 'a"b', 'line\nnext']);
	sheet.addRow([false, 0, { formula: '1+1', result: 2 }, { error: '#N/A' }]);
	sheet.addRow([new Date('2026-11-01T12:00:00Z'), { formula: 'NA()', result: { error: '#N/A' } }, { formula: '1+1' }, null]);
	expect(await writeCsv(sheet)).toBe('001,"a,b","a""b","line\nnext"\r\nfalse,0,2,#N/A\r\n2026-11-01T12:00:00.000Z,#N/A,,');
});

test('exports sparse rows and configurable empty-row handling, delimiter, ending and BOM', async () => {
	const sheet = new Workbook().addWorksheet('Data');
	sheet.getCell('B1').value = 'a;b';
	sheet.getCell('B3').value = '003';
	expect(await writeCsv(sheet, { delimiter: ';', lineEnding: '\n', bom: true })).toBe('\uFEFF;"a;b"\n;\n;003');
	expect(await writeCsv(sheet, { includeEmptyRows: false })).toBe(',a;b\r\n,003');
});

test('export mapping gets the original typed value and one-based coordinates', async () => {
	const sheet = new Workbook().addWorksheet('Data');
	sheet.addRow([3, false]);
	expect(await writeCsv(sheet, { map: (value, row, column) => `${row}:${column}:${value}` })).toBe('1:1:3,1:2:false');
});

test('CSV import/export roundtrips text content including Unicode and literal quotes', async () => {
	const sheet = new Workbook().addWorksheet('Data');
	sheet.addRow(['  spaces  ', 'a\rb\nc', '"', '日本', '']);
	expect(data(await readCsv(await writeCsv(sheet)))).toEqual([['  spaces  ', 'a\rb\nc', '"', '日本', '']]);
});

test('preserves pre-aborted and asynchronous cancellation reasons', async () => {
	const controller = new AbortController();
	const reason = { reason: 'cancelled' };
	controller.abort(reason);
	const sheet = new Workbook().addWorksheet('Data');
	await expect(readCsv('a', {}, controller.signal)).rejects.toBe(reason);
	await expect(writeCsv(sheet, {}, controller.signal)).rejects.toBe(reason);
	const active = new AbortController();
	const pending = readCsv('a\n'.repeat(5000), {}, active.signal);
	setTimeout(() => active.abort(reason), 0);
	await expect(pending).rejects.toBe(reason);
});

test('exports rich text runs and hyperlink display text', async () => {
	const sheet = new Workbook().addWorksheet('Rich');
	sheet.getCell('A1').value = { richText: [{ text: 'Bold', font: { bold: true } }, { text: ', plain' }] };
	sheet.getCell('B1').value = { text: 'Visit', hyperlink: 'https://example.com' };
	expect(await writeCsv(sheet)).toBe('"Bold, plain",Visit');
});

for (const options of [{ delimiter: '::' }, { lineEnding: '\r' }, { map: () => 1 }]) {
	test(`rejects invalid export options ${JSON.stringify(options)}`, async () => {
		const sheet = new Workbook().addWorksheet('Data');
		sheet.addRow(['a']);
		await expect(writeCsv(sheet, options         )).rejects.toBeInstanceOf(XlsxError);
	});
}

test('preserves a final single empty field instead of confusing it with a trailing line ending', async () => {
	const sheet = new Workbook().addWorksheet('Empty fields');
	sheet.addRow(['first']); sheet.addRow(['']);
	expect(await writeCsv(sheet)).toBe('first\r\n""');
	expect(data(await readCsv(await writeCsv(sheet)))).toEqual([['first'], ['']]);
});

test('exports an empty single-cell record explicitly', async () => {
	const sheet = new Workbook().addWorksheet('Empty'); sheet.addRow(['']);
	expect(await writeCsv(sheet)).toBe('""');
	expect(data(await readCsv(await writeCsv(sheet)))).toEqual([['']]);
});
