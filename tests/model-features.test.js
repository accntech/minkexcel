import { expect, test } from 'bun:test';
import { Workbook, XlsxError } from '../src/model.js';
import { createHash } from 'node:crypto';

test('rich text and hyperlink values expose readable text', () => {
	const sheet = new Workbook().addWorksheet('Data');
	sheet.addRow([{ richText: [{ text: 'Bold', font: { bold: true } }, { text: ' text' }] }, { text: 'Site', hyperlink: 'https://example.com' }]);
	expect(sheet.getCell('A1').text).toBe('Bold text'); expect(sheet.getCell('B1').text).toBe('Site');
	expect(sheet.getCell('B1').hyperlink).toBe('https://example.com');
});
test('keyed columns map object rows and column references', () => {
	const sheet = new Workbook().addWorksheet('Data');
	sheet.columns = [{ header: 'Name', key: 'name', width: 20 }, { header: 'Amount', key: 'amount' }];
	sheet.addRow({ amount: 0, name: 'Ana' });
	expect(sheet.getCell('A1').value).toBe('Name'); expect(sheet.getCell('A2').value).toBe('Ana');
	expect(sheet.getColumn('amount').number).toBe(2); expect(sheet.getRow(2).getCell('name').value).toBe('Ana');
});
test('stable sheet ids survive removal without changing positional lookup', () => {
	const book = new Workbook(); const first = book.addWorksheet('First'), second = book.addWorksheet('Second');
	book.removeWorksheet(first.id); const third = book.addWorksheet('Third');
	expect(second.id).toBe(2); expect(third.id).toBe(3); expect(book.getWorksheet(1)).toBe(second);
	expect(book.getWorksheetById(3)).toBe(third); const ids           = []; book.eachSheet((_s, id) => ids.push(id)); expect(ids).toEqual([2, 3]);
});
test('names support named cells, range collections and removals', () => {
	const book = new Workbook(), sheet = book.addWorksheet('Data'); sheet.getCell('A1').name = 'Amount';
	book.definedNames.add("'Data'!$B$1:$B$3", 'Items');
	expect(sheet.getCell('A1').names).toEqual(['Amount']);
	expect(book.definedNames.getRanges('Items')).toEqual({ name: 'Items', ranges: ["'Data'!$B$1:$B$3"] });
	sheet.getCell('A1').removeName('Amount'); expect(sheet.getCell('A1').names).toEqual([]);
});
test('validation notes and cell protection are editable', () => {
	const cell = new Workbook().addWorksheet('Data').getCell('A1');
	cell.dataValidation = { type: 'list', formulae: ['"Yes,No"'], allowBlank: true }; cell.note = 'Choose one'; cell.protection = { locked: false, hidden: true };
	expect(cell.style.protection).toEqual({ locked: false, hidden: true }); expect(cell.note).toBe('Choose one');
});
test('tables materialize data and support row/column edits', () => {
	const sheet = new Workbook().addWorksheet('Data');
	const table = sheet.addTable({ name: 'Items', ref: 'B2', headerRow: true, totalsRow: true, columns: [{ name: 'Item', totalsRowLabel: 'Total' }, { name: 'Price', totalsRowFunction: 'sum' }], rows: [['A', 10], ['B', 20]] });
	expect(sheet.getCell('B2').value).toBe('Item'); expect(sheet.getCell('C4').value).toBe(20);
	expect(sheet.getCell('C5').value).toEqual({ formula: 'SUBTOTAL(109,Items[Price])' });
	table.addRow(['C', 30]); table.removeRows(0, 1); table.addColumn({ name: 'Tax' }, [1, 2]); table.commit();
	expect(sheet.getCell('D3').value).toBe(1); expect(table.model.rows).toEqual([['B', 20, 1], ['C', 30, 2]]);
	expect(sheet.getTable('Items')).toBe(table); sheet.removeTable('Items'); expect(sheet.getTables()).toEqual([]);
});
test('conditional formatting can be added and removed', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.addConditionalFormatting({ ref: 'A1:A10', rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [0], style: { font: { bold: true } } }] });
	expect(sheet.conditionalFormattings).toHaveLength(1); sheet.removeConditionalFormatting(0); expect(sheet.conditionalFormattings).toHaveLength(0);
});
test('images are registered once and positioned on worksheets', () => {
	const book = new Workbook(), sheet = book.addWorksheet('Data'); const id = book.addImage({ extension: 'png', buffer: Uint8Array.from([1, 2, 3]) });
	sheet.addImage(id, 'A1:C4'); sheet.addBackgroundImage(id);
	expect(book.getImage(id).extension).toBe('png'); expect(sheet.getImages()).toEqual([{ imageId: id, range: 'A1:C4' }]); expect(sheet.getBackgroundImageId()).toBe(id);
});
test('worksheet options retain views, properties and header/footer controls', () => {
	const sheet = new Workbook().addWorksheet('Data', { state: 'veryHidden', properties: { tabColor: { theme: 2 }, outlineLevelRow: 1 }, views: [{ state: 'frozen', xSplit: 1, ySplit: 2, showGridLines: false }], headerFooter: { firstHeader: 'Title', differentFirst: true } });
	expect(sheet.state).toBe('veryHidden'); expect(sheet.properties.outlineLevelRow).toBe(1); expect(sheet.headerFooter.firstHeader).toBe('Title');
	sheet.getRow(2).outlineLevel = 1; expect(sheet.getRow(2).collapsed).toBe(true);
});
test('row insertion and deletion move values, styles and intact merge ranges', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.addRows([['A'], ['B'], ['C']]); sheet.getCell('A3').font.bold = true; sheet.mergeCells('A3:B3');
	sheet.insertRow(2, ['Inserted']); expect(sheet.getCell('A4').value).toBe('C'); expect(sheet.merges).toEqual(['A4:B4']); expect(sheet.getCell('B4').value).toBe('C');
	sheet.spliceRows(2, 1); expect(sheet.getCell('A3').font.bold).toBe(true); expect(sheet.merges).toEqual(['A3:B3']);
	sheet.unMergeCells('B3'); expect(sheet.merges).toEqual([]); expect(sheet.getCell('B3').master).toBeUndefined();
});
test('column insertion and deletion move definitions and cell metadata', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.columns = [{ key: 'name', width: 20 }, { key: 'amount', width: 10 }]; sheet.addRow({ name: 'A', amount: 10 }); sheet.getCell('B1').note = 'Keep';
	sheet.spliceColumns(1, 0, ['New']); expect(sheet.getCell('C1').value).toBe(10); expect(sheet.getColumn('amount').number).toBe(3); expect(sheet.getCell('C1').note).toBe('Keep');
	sheet.spliceColumns(1, 1); expect(sheet.getCell('B1').value).toBe(10);
});
test('duplicate rows copy metadata independently', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.addRows([['A'], ['B']]); sheet.getCell('A1').font.bold = true; sheet.duplicateRow(1, 2, true);
	expect(sheet.getCell('A3').value).toBe('A'); expect(sheet.getCell('A4').value).toBe('B'); sheet.getCell('A2').font.italic = true; expect(sheet.getCell('A1').font.italic).toBeUndefined();
});
test('structural edits reject formula-bearing workbooks atomically', () => {
	const book = new Workbook(), sheet = book.addWorksheet('Data'); sheet.addRows([['A'], ['B']]); book.addWorksheet('Other').getCell('A1').value = { formula: 'Data!A2' };
	expect(() => sheet.insertRow(1, ['New'])).toThrow('reference'); expect(sheet.getCell('A1').value).toBe('A'); expect(sheet.rowCount).toBe(2);
});
test('formula filling translates references and supports array masters', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.fillFormula('C1:C3', 'A1+$B$1', [1, 2, 3]);
	expect(sheet.getCell('C3').value).toEqual({ formula: 'A3+$B$1', result: 3 });
	sheet.fillFormula('D1:D2', 'A1:A2*2', [2, 4], 'array'); expect(sheet.getCell('D1').value).toEqual({ formula: 'A1:A2*2', result: 2, shareType: 'array', ref: 'D1:D2' }); expect(sheet.getCell('D2').value).toBe(4);
});
test('sheet protection generates OOXML-compatible SHA512 hashes', async () => {
	const sheet = new Workbook().addWorksheet('Data'); await sheet.protect('secret', { spinCount: 2, selectLockedCells: false });
	const protection = sheet.sheetProtection ; expect(protection.algorithmName).toBe('SHA-512'); expect(protection.spinCount).toBe(2);
	let hash = createHash('sha512').update(Buffer.from(protection.saltValue , 'base64')).update(Buffer.from('secret', 'utf16le')).digest();
	for (let i = 0; i < 2; i++) { const iterator = Buffer.alloc(4); iterator.writeUInt32LE(i); hash = createHash('sha512').update(hash).update(iterator).digest(); }
	expect(protection.hashValue).toBe(hash.toString('base64')); sheet.unprotect(); expect(sheet.sheetProtection).toBeUndefined();
});

test('table hydration preserves existing formula caches until an explicit commit', async () => {
	const { Table } = await import('../src/model-features.js'); const sheet = new Workbook().addWorksheet('Data');
	sheet.getCell('A1').value = 'Imported'; sheet.getCell('A2').value = { formula: '1+2', result: 3 };
	const table = new Table(sheet, { name: 'Hydrated', ref: 'A1', headerRow: true, columns: [{ name: 'Header' }], rows: [[{ formula: '1+2', result: 3 }]] }, false);
	expect(sheet.getCell('A1').value).toBe('Imported'); expect(sheet.getCell('A2').value).toEqual({ formula: '1+2', result: 3 });
	table.removeRows(0); table.commit(); expect(sheet.getCell('A2').value).toBeNull();
});
test('invalid structural edits do not partially shift existing cells', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.getCell('A1').value = 'Keep';
	expect(() => sheet.spliceColumns(1, 0, Array(1_048_577).fill(null))).toThrow('row'); expect(sheet.getCell('A1').value).toBe('Keep');
});

test('new worksheet ids do not collide with imported stable ids', () => {
	const book = new Workbook(), sheet = book.addWorksheet('Imported'); sheet.id = 10;
	expect(book.addWorksheet('Next').id).toBe(11);
});

test('worksheet rename validates names and duplicates atomically', () => {
	const book = new Workbook(), sheet = book.addWorksheet('Data'); book.addWorksheet('Other');
	for (const name of ['', 'other', 'A/B', "'Start"]) { expect(() => { sheet.name = name; }).toThrow(XlsxError); expect(sheet.name).toBe('Data'); }
	sheet.name = 'Renamed'; expect(book.getWorksheet('Renamed')).toBe(sheet);
	sheet.getCell('A1').value = { formula: '1+1' }; expect(() => { sheet.name = 'Again'; }).toThrow('reference'); expect(sheet.name).toBe('Renamed');
});
test('row and worksheet iteration include empty entries only when requested', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.getCell('C3').value = 0;
	const rows           = []; sheet.eachRow({ includeEmpty: true }, (_row, number) => rows.push(number)); expect(rows).toEqual([1, 2, 3]);
	const cells           = []; sheet.getRow(3).eachCell({ includeEmpty: true }, (_cell, column) => cells.push(column)); expect(cells).toEqual([1, 2, 3]);
	expect(sheet.getRow(3).actualCellCount).toBe(1);
});

test('removing a worksheet rejects dangling workbook references', () => {
	const book = new Workbook(), data = book.addWorksheet('Data'); book.addWorksheet('Summary').getCell('A1').value = { formula: 'Data!A1' };
	expect(() => book.removeWorksheet(data.id)).toThrow('reference'); expect(book.getWorksheet('Data')).toBe(data);
});

test('unmerging clears hidden former member values', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.addRow(['Master', 'Old member']); sheet.mergeCells('A1:B1'); sheet.unMergeCells('A1:B1');
	expect(sheet.getCell('A1').value).toBe('Master'); expect(sheet.getCell('B1').value).toBeNull();
});

test('fill and protection conveniences inherit across row and column styles', () => {
	const sheet = new Workbook().addWorksheet('Data'); sheet.getColumn(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF112233' } }; sheet.getRow(1).protection = { locked: false };
	const cell = sheet.getCell('A1'); expect(cell.fill).toEqual({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF112233' } }); expect(cell.protection.locked).toBe(false);
	cell.fill = { type: 'gradient', gradient: 'angle', degree: 90, stops: [{ position: 0, color: { theme: 1 } }, { position: 1, color: { indexed: 4 } }] };
	expect(sheet.getCell('A2').fill?.type).toBe('pattern');
});

test('defined names compare case-insensitively and match unquoted cell locations', () => {
	const book = new Workbook(), sheet = book.addWorksheet('Data');
	book.definedNames.add('Data!$A$1', 'Amount'); book.definedNames.add("'Data'!$A$1", 'amount');
	expect(book.definedNames.model).toHaveLength(1); expect(sheet.getCell('A1').names).toEqual(['Amount']); expect(book.definedNames.getRanges('AMOUNT').ranges).toHaveLength(1);
});
