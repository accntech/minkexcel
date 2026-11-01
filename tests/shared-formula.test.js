import { expect, test } from 'bun:test';
import { Workbook, readWorkbook, writeWorkbook } from '../src/index.js';
import { modifiedFixture, unzip } from './helpers.js';
import { writeZip } from '../src/zip.js';
import { xml } from '../src/xml.js';

async function shared(formula        ) {
	return modifiedFixture({ 'xl/worksheets/sheet1.xml': `<worksheet><sheetData>
	<row r="3"><c r="C3"><f t="shared" si="0" ref="C3:D4">${xml(formula)}</f><v>3</v></c></row>
	<row r="4"><c r="D4"><f t="shared" si="0"/><v>9</v></c></row>
	</sheetData></worksheet>` });
}
for (const options of [{}, { preserveTemplate: true }]) {
	for (const withSignal of [false, true]) {
		test(`resolves shared formulas and caches ${JSON.stringify(options)} signal=${withSignal}`, async () => {
			const bytes = await shared('A1+$B1+C$1+$D$1+SUM(A1:B2)');
			const book = await readWorkbook(bytes, options, withSignal ? new AbortController().signal : undefined);
			expect(book.worksheets[0].getCell('D4').value).toEqual({ formula: 'B2+$B2+D$1+$D$1+SUM(B2:C3)', result: 9 });
			const output = await writeWorkbook(book);
			expect((await readWorkbook(output)).worksheets[0].getCell('D4').value).toEqual(book.worksheets[0].getCell('D4').value);
			if (options.preserveTemplate) expect(unzip(output).get('xl/worksheets/sheet1.xml')).toBe(unzip(bytes).get('xl/worksheets/sheet1.xml'));
		});
	}
}
for (const [formula, expected] of [
	['IF(A1="A1""B2",LOG10(A1),A1_name+_A1)', 'IF(B2="A1""B2",LOG10(B2),A1_name+_A1)'],
	["'A1'!B2+'Bob''s A1'!$C2+A1!D2", "'A1'!C3+'Bob''s A1'!$C3+A1!E3"],
	['Table1[A1]+Table1[[#Headers],[B2]]+[Book.xlsx]Sheet1!A1', 'Table1[A1]+Table1[[#Headers],[B2]]+[Book.xlsx]Sheet1!B2'],
	['SUM(A:C,$A:B,1:3,$1:2)+a1+1E10+XFE1', 'SUM(B:D,$A:C,2:4,$1:3)+B2+1E10+XFE1'],
	['XFD1+A1048576+$XFD$1048576', '#REF!+#REF!+$XFD$1048576'],
	["Table1[Cost']A1]+A1", "Table1[Cost']A1]+B2"],
	["Table1[[Cost'[A1]]+A1", "Table1[[Cost'[A1]]+B2"],
	['A1:B2!C3+LOG10 (A1)', 'A1:B2!D4+LOG10 (B2)']
]) test(`translates references without changing other formula tokens: ${formula}`, async () => {
	const book = await readWorkbook(await shared(formula));
	expect(book.worksheets[0].getCell('D4').value).toEqual({ formula: expected, result: 9 });
});

test('resolves a follower encountered before its master', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="1"/><v>1</v></c><c r="B1"><f t="shared" si="1" ref="A1:B1">B2+$C$3</f><v>2</v></c></row></sheetData></worksheet>' });
	expect((await readWorkbook(bytes)).worksheets[0].getCell('A1').value).toEqual({ formula: 'A2+$C$3', result: 1 });
});
for (const [label, cells] of [
	['missing master', '<c r="A1"><f t="shared" si="0"/></c>'],
	['missing index', '<c r="A1"><f t="shared" ref="A1:B1">1</f></c>'],
	['invalid index', '<c r="A1"><f t="shared" si="-1">1</f></c>'],
	['duplicate master', '<c r="A1"><f t="shared" si="0" ref="A1:B1">1</f></c><c r="B1"><f t="shared" si="0" ref="B1:C1">2</f></c>'],
	['follower outside range', '<c r="A1"><f t="shared" si="0" ref="A1:A1">1</f></c><c r="B1"><f t="shared" si="0"/></c>']
]) test(`rejects shared formulas with ${label}`, async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': `<worksheet><sheetData><row r="1">${cells}</row></sheetData></worksheet>` });
	await expect(readWorkbook(bytes)).rejects.toThrow('shared formula');
});

// A follower's own expression is ignored in favor of its group's master.
test('uses the shared master when a follower also contains formula text', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:B1">A2</f><v>1</v></c><c r="B1"><f t="shared" si="0">999</f><v>2</v></c></row></sheetData></worksheet>' });
	expect((await readWorkbook(bytes)).worksheets[0].getCell('B1').value).toEqual({ formula: 'B2', result: 2 });
});

test('rejects a shared group without a master range', async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0">1</f></c></row></sheetData></worksheet>' });
	await expect(readWorkbook(bytes)).rejects.toThrow('shared formula');
});

test('bounds expanded shared formula text by the totalBytes budget', async () => {
	const formula = Array(1000).fill('A1').join('+');
	const rows = Array.from({ length: 101 }, (_, i) => `<row r="${i + 1}"><c r="C${i + 1}"><f t="shared" si="0"${i ? '' : ' ref="C1:C101"'}>${i ? '' : formula}</f><v>1</v></c></row>`).join('');
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': `<worksheet><sheetData>${rows}</sheetData></worksheet>` });
	await expect(readWorkbook(bytes, { totalBytes: 50_000 })).rejects.toThrow('Expanded shared formula');
});

for (const [type, cache, expected] of [
	['str', 'cached text', 'cached text'], ['b', '0', false], ['e', '#N/A', { error: '#N/A' }], ['', undefined, undefined]
]         ) test(`retains shared formula cache type ${type || 'missing'}`, async () => {
	const bytes = await modifiedFixture({ 'xl/worksheets/sheet1.xml': `<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:B1">A2</f></c><c r="B1"${type ? ` t="${type}"` : ''}><f t="shared" si="0"/>${cache === undefined ? '' : `<v>${cache}</v>`}</c></row></sheetData></worksheet>` });
	const value = (await readWorkbook(bytes)).worksheets[0].getCell('B1').value;
	expect(value).toEqual(expected === undefined ? { formula: 'B2' } : { formula: 'B2', result: expected });
});

test('scopes shared formula indices to each worksheet', async () => {
	const book = new Workbook(); book.addWorksheet('First'); book.addWorksheet('Second');
	const parts = unzip(await writeWorkbook(book));
	for (const index of [1, 2]) parts.set(`xl/worksheets/sheet${index}.xml`, `<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:B1">A2+${index}</f></c><c r="B1"><f t="shared" si="0"/></c></row></sheetData></worksheet>`);
	const imported = await readWorkbook(await writeZip(parts));
	expect(imported.worksheets.map(sheet => sheet.getCell('B1').value)).toEqual([{ formula: 'B2+1' }, { formula: 'B2+2' }]);
});

test('template edits retain shared XML and reject changes to resolved followers', async () => {
	const bytes = await shared('A1+B1');
	const book = await readWorkbook(bytes, { preserveTemplate: true });
	book.worksheets[0].getCell('A1').value = 10;
	const output = await writeWorkbook(book);
	expect(unzip(output).get('xl/worksheets/sheet1.xml')).toContain('<f t="shared" si="0"/>');
	book.worksheets[0].getCell('D4').value = { formula: '1+1', result: 2 };
	await expect(writeWorkbook(book)).rejects.toThrow('shared');
});
