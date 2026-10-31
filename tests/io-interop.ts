import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import ExcelJS from '../tools/node_modules/exceljs/excel.js';
import { Workbook } from '../src/model.js';
import { readCsv, writeCsv } from '../src/csv.js';
import { readWorkbookRows, writeWorkbookStream } from '../src/stream.js';

// This standalone suite uses optional developer tooling, never runtime dependencies.
const textRows = [['ID', 'description', 'note'], ['00123', 'a,b', 'a"b'], ['日本', 'line1\r\nline2', '  spaces  '], ['', '=SUM(A1)', '0']];
const own = new Workbook(), sheet = own.addWorksheet('CSV');
for (const row of textRows) sheet.addRow(row);
const csv = await writeCsv(sheet);
const csvReference = new ExcelJS.Workbook();
const imported = await csvReference.csv.read(Readable.from([csv]), { map: value => value });
for (let row = 1; row <= textRows.length; row++) for (let column = 1; column <= 3; column++)
	assert.equal(imported.getCell(row, column).value, textRows[row - 1][column - 1]);
const foreignCsv = await csvReference.csv.writeBuffer();
const reopenedCsv = (await readCsv(new Uint8Array(foreignCsv))).worksheets[0];
for (let row = 1; row <= textRows.length; row++) for (let column = 1; column <= 3; column++)
	assert.equal(reopenedCsv.getCell(row, column).value, textRows[row - 1][column - 1]);
console.log('CSV interoperability: 24 text-cell comparisons passed in both directions.');

async function* streamedRows() {
	for (let row = 1; row <= 2000; row++) yield [String(row).padStart(6, '0'), row, !!(row % 2), new Date(Date.UTC(2026, 10, 1)), { formula: `B${row}+1`, result: row + 1 }];
}
const chunks: Uint8Array[] = []; let size = 0;
for await (const chunk of writeWorkbookStream([{ name: 'Rows', rows: streamedRows() }, { name: 'Second', rows: [['last']] }], { creator: 'Stream interoperability' })) {
	chunks.push(chunk); size += chunk.length;
}
const bytes = new Uint8Array(size); let offset = 0;
for (const chunk of chunks) { bytes.set(chunk, offset); offset += chunk.length; }
const reference = new ExcelJS.Workbook(); await reference.xlsx.load(bytes);
assert.equal(reference.creator, 'Stream interoperability'); assert.equal(reference.worksheets.length, 2);
for (let row = 1; row <= 2000; row++) {
	const actual = reference.worksheets[0];
	assert.equal(actual.getCell(row, 1).value, String(row).padStart(6, '0'));
	assert.equal(actual.getCell(row, 2).value, row);
	assert.equal(actual.getCell(row, 3).value, !!(row % 2));
	assert.equal((actual.getCell(row, 4).value as Date).toISOString(), '2026-11-01T00:00:00.000Z');
	assert.equal(actual.getCell(row, 5).formula, `B${row}+1`);
	assert.equal(actual.getCell(row, 5).result, row + 1);
}
reference.worksheets[0].fillFormula('F1:F2000', 'B1+$B$1', row => row + 1);
const compressed = new Uint8Array(await reference.xlsx.writeBuffer());
let checked = 0;
for await (const row of readWorkbookRows(new Blob([compressed]))) {
	if (row.sheetName !== 'Rows') continue;
	assert.equal(row.values[0], String(row.rowNumber).padStart(6, '0'));
	assert.deepEqual(row.values[5], { formula: `B${row.rowNumber}+$B$1`, result: row.rowNumber + 1 });
	checked++;
}
assert.equal(checked, 2000);
console.log('XLSX stream interoperability: ExcelJS verified 12,000 writer scalar/date/formula assertions; MinkExcel verified 2,000 compressed shared formulas.');
