import { expect, test } from 'bun:test';
import { Workbook, XlsxError, XlsxLimitError } from '../src/model.js';
import { readWorkbookRows, writeWorkbookStream } from '../src/stream.js';
import { writeZip } from '../src/zip.js';
import { fixture, unzip, modifiedFixture } from './helpers.js';

async function collect(chunks                           ) {
	const all               = []; let size = 0;
	for await (const chunk of chunks) { all.push(chunk); size += chunk.length; }
	const bytes = new Uint8Array(size); let offset = 0;
	for (const chunk of all) { bytes.set(chunk, offset); offset += chunk.length; }
	return bytes;
}
async function rows(source                                        , options                                         ) {
	const output = [];
	for await (const row of readWorkbookRows(source, options)) output.push(row);
	return output;
}

test('streams valid XLSX bytes from iterable rows with typed values', async () => {
	const values = [['00123', 12.5, false, new Date('2026-11-01T12:00:00Z'), { formula: '1+2', result: 3 }, { error: '#N/A' }, null]];
	const bytes = await collect(writeWorkbookStream([{ name: 'Data', rows: values }]));
	const output = await rows(bytes);
	expect(output[0].values.slice(0, 6)).toEqual(values[0].slice(0, 6));
	expect(unzip(bytes).get('xl/worksheets/sheet1.xml')).toContain('inlineStr');
});

test('stream writer consumes rows only as demanded and closes producers on early return', async () => {
	let produced = 0, closed = false;
	async function* source() { try { for (;;) { produced++; yield [produced]; } } finally { closed = true; } }
	const iterator = writeWorkbookStream([{ name: 'Lazy', rows: source() }]);
	for (let chunk = await iterator.next(); !chunk.done; chunk = await iterator.next()) {
		if (new TextDecoder().decode(chunk.value).includes('<row')) break;
	}
	expect(produced).toBe(1);
	await iterator.return(undefined);
	expect(closed).toBe(true);
});

test('stream reader yields rows using bounded random access rather than loading a worksheet', async () => {
	const values = Array.from({ length: 1000 }, (_, i) => [i, 'x'.repeat(100)]);
	const bytes = await collect(writeWorkbookStream([{ name: 'Rows', rows: values }]));
	const calls                          = [];
	const iterator = readWorkbookRows({ size: bytes.length, async read(offset, length) { calls.push([offset, length]); return bytes.slice(offset, offset + length); } }, { chunkBytes: 1024 });
	expect(await iterator.next()).toEqual({ done: false, value: { sheetName: 'Rows', rowNumber: 1, values: [0, 'x'.repeat(100)] } });
	expect(calls.every(([, length]) => length <= 65_557)).toBe(true);
	expect(calls.reduce((total, [, length]) => total + length, 0)).toBeLessThan(bytes.length);
	await iterator.return(undefined);
});

test('stream reader reads compressed independent ExcelJS data, shared strings and dates', async () => {
	const output = await rows(await fixture());
	const third = output.find(row => row.rowNumber === 3) ;
	expect(third.sheetName).toBe('Customers');
	expect(third.values).toEqual(['001234567', 'Ana & Co', { formula: '1+2', result: 3 }, false, 'Website', new Date('2026-10-08T12:30:00Z')]);
});

test('supports Blob input and date1904 streaming output', async () => {
	const bytes = await collect(writeWorkbookStream([{ name: 'Dates', rows: [[new Date('1904-01-02T00:00:00Z')]] }], { date1904: true }));
	expect((await rows(new Blob([bytes])))[0].values).toEqual([new Date('1904-01-02T00:00:00Z')]);
});

test('streams multiple worksheets and zero-based sparse row values', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="5"><c r="C5" t="inlineStr"><is><t>last</t></is></c></row></sheetData></worksheet>' });
	const output = await rows(bytes);
	expect(output).toEqual([{ sheetName: 'Customers', rowNumber: 5, values: [,, 'last'] }]);
});

test('resolves shared formula followers from preceding masters and preserves caches', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:B1">A2+$B$3</f><v>1</v></c><c r="B1"><f t="shared" si="0"/><v>2</v></c></row></sheetData></worksheet>' });
	expect((await rows(bytes))[0].values).toEqual([{ formula: 'A2+$B$3', result: 1 }, { formula: 'B2+$B$3', result: 2 }]);
});

test('rejects forward shared formula masters rather than returning an empty expression', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0"/><v>1</v></c></row></sheetData></worksheet>' });
	await expect(rows(bytes)).rejects.toThrow('shared formula');
});

test('retains array formula type and range', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="array" ref="A1:B1">SUM(C1:D1)</f><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData></worksheet>' });
	expect((await rows(bytes))[0].values).toEqual([{ formula: 'SUM(C1:D1)', shareType: 'array', ref: 'A1:B1', result: 1 }, 2]);
});

for (const options of [{ fileBytes: 1 }, { entryBytes: 1 }, { totalBytes: 1 }, { rows: 1 }, { columns: 1 }, { cells: 1 }, { sharedStringsBytes: 1 }]) {
	test(`stream reader enforces ${JSON.stringify(options)}`, async () => {
		await expect(rows(await fixture(), options)).rejects.toBeInstanceOf(XlsxLimitError);
	});
}

test('validates CRC on completed entry consumption', async () => {
	const bytes = await collect(writeWorkbookStream([{ name: 'CRC', rows: [['find-me']] }]));
	const marker = new TextEncoder().encode('find-me');
	let offset = -1;
	for (let i = 0; i < bytes.length; i++) if (marker.every((byte, j) => bytes[i + j] === byte)) { offset = i; break; }
	bytes[offset] ^= 1;
	await expect(rows(bytes)).rejects.toThrow('checksum');
});

for (const xml of ['<worksheet><sheetData><row></sheetData></worksheet>', '<!DOCTYPE worksheet><worksheet><sheetData/></worksheet>', '<worksheet><sheetData/><sheetData/></worksheet>']) {
	test(`rejects invalid streamed worksheet XML ${xml}`, async () => {
		await expect(rows(await modifiedFixture({ 'xl/worksheets/sheet1.xml': xml }))).rejects.toBeInstanceOf(XlsxError);
	});
}

test('stream writer and reader preserve cancellation reasons', async () => {
	const controller = new AbortController(); const reason = { cancelled: true }; controller.abort(reason);
	await expect(collect(writeWorkbookStream([{ name: 'Data', rows: [['x']] }], {}, controller.signal))).rejects.toBe(reason);
	const bytes = await fixture();
	const output = (async () => { for await (const _ of readWorkbookRows(bytes, {}, controller.signal)) {} })();
	await expect(output).rejects.toBe(reason);
});

test('streams shared and array formula values without losing their meanings', async () => {
	const bytes = await collect(writeWorkbookStream([{ name: 'Formulas', rows: [[
		{ formula: 'A2+1', shareType: 'shared', ref: 'A1:B1', result: 3 },
		{ sharedFormula: 'A1', result: 4 },
		{ formula: 'SUM(D1:E1)', shareType: 'array', ref: 'C1:D1', result: 5 }
	]] }]));
	expect((await rows(bytes))[0].values).toEqual([{ formula: 'A2+1', result: 3 }, { formula: 'B2+1', result: 4 }, { formula: 'SUM(D1:E1)', shareType: 'array', ref: 'C1:D1', result: 5 }]);
});

test('rejects unknown streamed cell objects instead of emitting undefined formulas', async () => {
	await expect(collect(writeWorkbookStream([{ name: 'Invalid', rows: [[{ unknown: true }         ]] }]))).rejects.toThrow('cell value');
});

test('bounds streaming shared-master caches', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:B1">A2</f></c><c r="B1"><f t="shared" si="0"/></c></row></sheetData></worksheet>' });
	await expect(rows(bytes, { sharedFormulas: 0 })).rejects.toBeInstanceOf(XlsxLimitError);
});

test('handles XML tokens, entities, namespace prefixes and Unicode split across tiny reads', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><!-- &lt;row&gt; --><s:sheetData><s:row r="1"><s:c r="A1" t="inlineStr"><s:is><s:t>日本 &amp; 🧾</s:t></s:is></s:c></s:row></s:sheetData></s:worksheet>' });
	expect((await rows(bytes, { chunkBytes: 1 }))[0].values).toEqual(['日本 & 🧾']);
});

for (const options of [{ chunkBytes: 0 }, { chunkBytes: -1 }, { rows: NaN }, { entries: 0.5 }, { compressionRatio: 0 }]) {
	test(`rejects invalid stream limits ${JSON.stringify(options)}`, async () => {
		await expect(rows(await fixture(), options)).rejects.toBeInstanceOf(XlsxLimitError);
	});
}

for (const options of [{ sharedFormulas: -1 }, { sharedFormulas: 1.5 }, { date1904: 'yes' }, { creator: 42 }]) {
	test(`rejects invalid streaming export options ${JSON.stringify(options)}`, async () => {
		await expect(collect(writeWorkbookStream([{ name: 'Data', rows: [['a']] }], options         ))).rejects.toBeInstanceOf(XlsxError);
	});
}

test('does not read a whole small file just to locate a comment-free ZIP end record', async () => {
	const bytes = await collect(writeWorkbookStream([{ name: 'Data', rows: [['a']] }]));
	const reads           = [];
	await rows({ size: bytes.length, async read(offset, length) { reads.push(length); return bytes.slice(offset, offset + length); } });
	expect(reads[0]).toBe(22);
	expect(reads.every(length => length < bytes.length)).toBe(true);
});

test('rejects a streaming shared follower outside its master range', async () => {
	await expect(collect(writeWorkbookStream([{ name: 'Data', rows: [[{ formula: 'A2', shareType: 'shared', ref: 'A1:B1' }], [{ sharedFormula: 'A1' }]] }]))).rejects.toThrow('range');
});

test('rejects invalid shared master ranges during streaming export', async () => {
	await expect(collect(writeWorkbookStream([{ name: 'Data', rows: [[{ formula: 'A2', shareType: 'shared', ref: 'B1:C1' }]] }]))).rejects.toThrow('range');
});

test('bounds XML nesting outside streamed rows', async () => {
	const xml = '<worksheet><sheetData/>' + '<x>'.repeat(100) + '</x>'.repeat(100) + '</worksheet>';
	await expect(rows(await modifiedFixture({ 'xl/worksheets/sheet1.xml': xml }))).rejects.toThrow('deeply');
});

test('bounds complete XML tokens as well as partial chunk tails', async () => {
	const xml = '<worksheet note="' + 'a'.repeat(500) + '"><sheetData/></worksheet>';
	await expect(rows(await modifiedFixture({ 'xl/worksheets/sheet1.xml': xml }), { rowBytes: 100 })).rejects.toBeInstanceOf(XlsxLimitError);
});

for (const index of ['', ' ', '1e0']) {
	test(`rejects malformed shared-string index ${JSON.stringify(index)}`, async () => {
		const xml = `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>${index}</v></c></row></sheetData></worksheet>`;
		await expect(rows(await modifiedFixture({ 'xl/worksheets/sheet1.xml': xml }))).rejects.toThrow('shared-string');
	});
}

test('rejects missing or duplicate streaming worksheet names and empty workbooks', async () => {
	const parts = unzip(await fixture()), original = parts.get('xl/workbook.xml') ;
	const sheet = /<sheet\b[^>]*\/>/.exec(original) [0];
	for (const sheets of [sheet.replace(/\sname="[^"]*"/, ''), sheet + sheet, '']) {
		const workbook = original.replace(/<sheets>[\s\S]*?<\/sheets>/, `<sheets>${sheets}</sheets>`);
		await expect(rows(await modifiedFixture({ 'xl/workbook.xml': workbook }))).rejects.toBeInstanceOf(XlsxError);
	}
});

test('rejects multiple worksheet records pointing to the same XML part', async () => {
	const original = unzip(await fixture()).get('xl/workbook.xml') ;
	const sheet = /<sheet\b[^>]*\/>/.exec(original) [0];
	const workbook = original.replace(/<sheets>[\s\S]*?<\/sheets>/, `<sheets>${sheet}${sheet.replace(/name="[^"]*"/, 'name="Second"')}</sheets>`);
	await expect(rows(await modifiedFixture({ 'xl/workbook.xml': workbook }))).rejects.toThrow('worksheet');
});

test('enforces the XLSX hard column limit for omitted cell addresses', async () => {
	const xml = '<worksheet><sheetData><row r="1">' + '<c/>'.repeat(16_385) + '</row></sheetData></worksheet>';
	await expect(rows(await modifiedFixture({ 'xl/worksheets/sheet1.xml': xml }), { columns: 20_000, compressionRatio: 10_000 })).rejects.toThrow('column');
});


test('reports malformed streamed UTF-8 through the workbook error boundary', async () => {
	const parts = new Map                             (unzip(await fixture()));
	const prefix = new TextEncoder().encode('<worksheet><sheetData><row r="1"><c t="inlineStr"><is><t>');
	const suffix = new TextEncoder().encode('</t></is></c></row></sheetData></worksheet>');
	parts.set('xl/worksheets/sheet1.xml', Uint8Array.of(...prefix, 255, ...suffix));
	await expect(rows(await writeZip(parts))).rejects.toBeInstanceOf(XlsxError);
});
