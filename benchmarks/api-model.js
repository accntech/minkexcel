import assert from 'node:assert/strict';
import { Workbook, Worksheet, Row, Cell, Column, Table, DefinedNames, XlsxError, XlsxLimitError } from '../dist/index.js';

// A case is a workload, not a promise that each covered member has an isolated timing.
// Every mutation receives fresh state for every sample. Assertions stay outside run().
                                                                                                                                                       
export const modelCases         = [];
const add = (id        , covers          , setup               , run             , verify                , operations = 1) => modelCases.push({ id, covers, operations, setup, run, verify });
const sheet = () => new Workbook().addWorksheet('Data');
const populated = () => { const s = sheet(); s.addRows(Array.from({ length: 100 }, (_, i) => [i, `row-${i}`, i * 2])); return s; };
const tableModel = () => ({ name: 'Records', ref: 'A1', columns: [{ name: 'Item' }, { name: 'Amount' }], rows: [['a', 1], ['b', 2]] });

add('model/workbook/construct-1000', ['Workbook.constructor'], () => null,
	() => Array.from({ length: 1000 }, () => new Workbook()), (_, books) => { assert.equal(books.length, 1000); assert(books.every((b     ) => b.worksheets.length === 0)); }, 1000);
add('model/worksheet/construct-1000', ['Worksheet.constructor', 'Worksheet.workbook', 'Worksheet.id'], () => new Workbook(),
	b => Array.from({ length: 1000 }, (_, i) => { const s = new Worksheet(`Sheet${i}`, { state: 'hidden' }, b, i + 1); return { sheet: s, workbook: s.workbook, id: s.id }; }),
	(b, sheets) => { assert.equal(sheets.length, 1000); assert.equal(sheets[999].id, 1000); assert.equal(sheets[0].workbook, b); assert.equal(sheets[0].sheet.state, 'hidden'); }, 1000);
add('model/row/construct-1000', ['Row.constructor', 'Row.sheet', 'Row.number'], sheet,
	s => Array.from({ length: 1000 }, (_, i) => { const r = new Row(s, i + 1); return { row: r, sheet: r.sheet, number: r.number }; }), (s, rows) => { assert.equal(rows[999].number, 1000); assert.equal(rows[0].sheet, s); }, 1000);
add('model/column/construct-1000', ['Column.constructor', 'Column.sheet', 'Column.number', 'Column.letter'], sheet,
	s => Array.from({ length: 1000 }, (_, i) => { const c = new Column(i + 1, s); return { column: c, sheet: c.sheet, number: c.number, letter: c.letter }; }), (s, columns) => { assert.equal(columns[999].number, 1000); assert.equal(columns[0].sheet, s); assert.equal(columns[25].letter, 'Z'); }, 1000);
add('model/cell/construct-1000', ['Cell.constructor', 'Cell.row', 'Cell.column', 'Cell.address'], () => sheet().getRow(1),
	r => Array.from({ length: 1000 }, (_, i) => { const c = new Cell(r, i + 1); return { cell: c, row: c.row, column: c.column, address: c.address }; }), (r, cells) => { assert.equal(cells[999].address, 'ALL1'); assert.equal(cells[0].row, r); assert.equal(cells[999].column, 1000); }, 1000);
for (const [name, ErrorClass] of [['XlsxError', XlsxError], ['XlsxLimitError', XlsxLimitError]]         ) {
	add(`model/errors/${name}-construct-1000`, [`${name}.constructor`, `${name}._tag`], () => null,
		() => Array.from({ length: 1000 }, () => { const error = new ErrorClass('Benchmark limit'); return { error, tag: error._tag }; }),
		(_, errors) => { assert.equal(errors.length, 1000); assert(errors[0].error instanceof ErrorClass); assert.equal(errors[0].error.message, 'Benchmark limit'); assert.equal(errors[0].tag, 'XlsxError'); }, 1000);
}

const metadata = { creator: 'Benchmark', lastModifiedBy: 'Benchmark', created: new Date('2020-01-01'), modified: new Date('2020-01-02'), lastPrinted: new Date('2020-01-03'), title: 'API suite', subject: 'Performance', description: 'Metadata assignment', keywords: 'api,bench', category: 'Tests', company: 'Mink', manager: 'Test', calcProperties: { fullCalcOnLoad: false }, properties: { date1904: true }, views: [{ activeTab: 0 }], theme: '<a:theme/>' };
add('model/workbook/metadata', Object.keys(metadata).map(k => `Workbook.${k}`), () => new Workbook(),
	b => { Object.assign(b, metadata); return Object.keys(metadata).map(k => b[k]); },
	(b, values) => { assert.deepEqual(values, Object.values(metadata)); assert.equal(b.properties.date1904, true); });
add('model/workbook/sheets-add-100', ['Workbook.addWorksheet', 'Workbook.worksheets'], () => new Workbook(),
	b => { for (let i = 0; i < 100; i++) b.addWorksheet(`Sheet${i}`); return b.worksheets.length; }, (b, count) => { assert.equal(count, 100); assert.equal(b.worksheets.length, 100); assert.equal(b.worksheets[99].id, 100); }, 100);
add('model/workbook/sheets-lookup', ['Workbook.getWorksheet', 'Workbook.getWorksheetById'], () => { const b = new Workbook(); for (let i = 0; i < 100; i++) b.addWorksheet(`Sheet${i}`); return b; },
	b => { const found = []; for (let i = 1; i <= 100; i++) found.push(b.getWorksheet(i), b.getWorksheet(`Sheet${i - 1}`), b.getWorksheetById(i)); return found; },
	(b, found) => { assert.equal(found.length, 300); found.forEach((s     , i        ) => assert.equal(s, b.worksheets[Math.floor(i / 3)])); }, 300);
add('model/workbook/eachSheet-100', ['Workbook.eachSheet'], () => { const b = new Workbook(); for (let i = 0; i < 100; i++) b.addWorksheet(`Sheet${i}`); return b; },
	b => { let sum = 0; b.eachSheet((s     , id        ) => { sum += id + s.id; }); return sum; }, (_, sum) => assert.equal(sum, 10100));
add('model/workbook/removeWorksheet', ['Workbook.removeWorksheet'], () => { const b = new Workbook(); b.addWorksheet('First'); b.addWorksheet('Second'); return b; },
	b => b.removeWorksheet(1), b => { assert.equal(b.worksheets.length, 1); assert.equal(b.worksheets[0].name, 'Second'); });
add('model/worksheet/rename', ['Worksheet.name'], sheet, s => { s.name = 'Renamed'; return s.name; }, (s, name) => { assert.equal(name, 'Renamed'); assert.equal(s.workbook.getWorksheet(name), s); });

const layout = { views: [{ state: 'frozen', ySplit: 1 }], pageSetup: { orientation: 'landscape', printArea: 'A1:C100' }, headerFooter: { oddHeader: '&CReport' }, properties: { outlineLevelRow: 2, outlineLevelCol: 2, tabColor: { argb: 'FFFF0000' } }, state: 'hidden', rowBreaks: [{ id: 50 }], colBreaks: [{ id: 2 }], autoFilter: { from: 'A1', to: 'C100' } };
add('model/worksheet/layout', Object.keys(layout).map(k => `Worksheet.${k}`), populated,
	s => { Object.assign(s, layout); return Object.keys(layout).map(k => s[k]); }, (_, values) => assert.deepEqual(values, Object.values(layout)));
add('model/worksheet/getRow-create-1000', ['Worksheet.getRow', 'Worksheet.rows'], sheet,
	s => { for (let i = 1; i <= 1000; i++) s.getRow(i); return s.rows.size; }, (s, count) => { assert.equal(count, 1000); assert.equal(s.rows.size, 1000); assert.equal(s.rowCount, 1000); }, 1000);
add('model/worksheet/addRow-array-100', ['Worksheet.addRow'], sheet,
	s => { for (let i = 0; i < 100; i++) s.addRow([i, `row-${i}`]); }, s => { assert.equal(s.rowCount, 100); assert.equal(s.getCell('B100').value, 'row-99'); }, 100);
add('model/worksheet/addRow-keyed-100', ['Worksheet.addRow'], () => { const s = sheet(); s.columns = [{ key: 'id' }, { key: 'text' }]; return s; },
	s => { for (let i = 0; i < 100; i++) s.addRow({ id: i, text: `row-${i}` }); }, s => { assert.equal(s.getCell('A100').value, 99); assert.equal(s.getCell('B100').value, 'row-99'); }, 100);
add('model/worksheet/addRows-100', ['Worksheet.addRows'], () => ({ s: sheet(), rows: Array.from({ length: 100 }, (_, i) => [i, `row-${i}`]) }),
	({ s, rows }) => s.addRows(rows), ({ s }, rows) => { assert.equal(rows.length, 100); assert.equal(s.getCell('A100').value, 99); });
add('model/worksheet/getCell-address-and-position', ['Worksheet.getCell'], populated,
	s => { const cells = []; for (let i = 1; i <= 100; i++) cells.push(s.getCell(`A${i}`), s.getCell(i, 1)); return cells; },
	(_, cells) => { assert.equal(cells.length, 200); cells.forEach((c     , i        ) => assert.equal(c.value, Math.floor(i / 2))); }, 200);
add('model/worksheet/columns', ['Worksheet.columns', 'Worksheet.columnDefinitions', 'Worksheet.getColumn'], sheet,
	s => { s.columns = [{ header: ['ID', 'Number'], key: 'id', width: 12 }, { header: 'Text', key: 'text' }]; return [s.columns, s.getColumn(1), s.getColumn('id'), s.getColumn('A'), s.columnDefinitions.size]; },
	(s, [columns, a, b, c, definitionCount]) => { assert.equal(definitionCount, 2); assert.equal(columns.length, 2); assert.equal(a, b); assert.equal(b, c); assert.equal(s.columnDefinitions.size, 2); assert.equal(s.getCell('A2').value, 'Number'); });
add('model/worksheet/dimensions-100-rows', ['Worksheet.rowCount', 'Worksheet.actualRowCount', 'Worksheet.columnCount', 'Worksheet.actualColumnCount'], populated,
	s => [s.rowCount, s.actualRowCount, s.columnCount, s.actualColumnCount], (_, counts) => assert.deepEqual(counts, [100, 100, 3, 3]));
for (const includeEmpty of [false, true]) {
	add(`model/worksheet/eachRow-${includeEmpty ? 'includeEmpty' : 'populated'}`, ['Worksheet.eachRow'], () => { const s = sheet(); s.getCell('A100').value = 99; return s; },
		s => { const seen           = []; const visit = (_     , n        ) => seen.push(n); if (includeEmpty) s.eachRow({ includeEmpty }, visit); else s.eachRow(visit); return seen; },
		(_, seen) => { assert.equal(seen.length, includeEmpty ? 100 : 1); assert.equal(seen.at(-1), 100); });
}
for (const method of ['insertRow', 'insertRows', 'spliceRows', 'spliceColumns', 'duplicateRow']         ) {
	add(`model/worksheet/${method}-100-rows`, [`Worksheet.${method}`], populated,
		s => { if (method === 'insertRow') s.insertRow(2, [999]); else if (method === 'insertRows') s.insertRows(2, [[999], [998]]); else if (method === 'spliceRows') s.spliceRows(2, 1, [999]); else if (method === 'spliceColumns') s.spliceColumns(2, 1, Array(100).fill(999)); else s.duplicateRow(1, 2, true); },
		s => { if (method === 'spliceColumns') assert.equal(s.getCell('B100').value, 999); else if (method === 'duplicateRow') { assert.equal(s.getCell('A2').value, 0); assert.equal(s.rowCount, 102); } else { assert.equal(s.getCell('A2').value, 999); assert.equal(s.rowCount, method === 'insertRow' ? 101 : method === 'insertRows' ? 102 : 100); } });
}
for (const numeric of [false, true]) {
	add(`model/worksheet/merge-${numeric ? 'positions' : 'range'}`, ['Worksheet.mergeCells', 'Worksheet.merges', 'Cell.master'], sheet,
		s => { s.getCell('A1').value = 'merged'; if (numeric) s.mergeCells(1, 1, 10, 3); else s.mergeCells('A1:C10'); const cell = s.getCell('C10'); return { cell, merges: [...s.merges], master: cell.master }; },
		(s, { cell, merges, master }) => { assert.deepEqual(merges, ['A1:C10']); assert.equal(master, s.getCell('A1')); assert.equal(cell.value, 'merged'); });
}
add('model/worksheet/unMergeCells', ['Worksheet.unMergeCells'], () => { const s = sheet(); s.getCell('A1').value = 'merged'; s.mergeCells('A1:C10'); return s; },
	s => s.unMergeCells('A1:C10'), s => { assert.equal(s.merges.length, 0); assert.equal(s.getCell('C10').master, undefined); assert.equal(s.getCell('A1').value, 'merged'); });
add('model/worksheet/conditionalFormatting-add-remove', ['Worksheet.addConditionalFormatting', 'Worksheet.removeConditionalFormatting', 'Worksheet.conditionalFormattings'], sheet,
	s => { const f = { ref: 'A1:A100', rules: [{ type: 'expression', formulae: ['A1>0'] }] }; s.addConditionalFormatting(f); s.addConditionalFormatting(f); s.removeConditionalFormatting(0); const left = s.conditionalFormattings.length; s.removeConditionalFormatting(); return left; },
	(s, left) => { assert.equal(left, 1); assert.equal(s.conditionalFormattings.length, 0); });
for (const mode of ['flat', 'matrix', 'callback', 'array']         ) {
	add(`model/worksheet/fillFormula-${mode}-100`, ['Worksheet.fillFormula'], sheet,
		s => s.fillFormula('B1:B100', 'A1*2', mode === 'matrix' ? Array.from({ length: 100 }, (_, i) => [i * 2]) : mode === 'callback' ? (r        ) => (r - 1) * 2 : Array.from({ length: 100 }, (_, i) => i * 2), mode === 'array' ? 'array' : 'shared'),
		s => { assert.equal(s.getCell('B1').value.formula, 'A1*2'); if (mode === 'array') { assert.equal(s.getCell('B100').value, 198); assert.equal(s.getCell('B1').value.ref, 'B1:B100'); } else assert.deepEqual(s.getCell('B100').value, { formula: 'A100*2', result: 198 }); });
}

add('model/row/values-array-100', ['Row.values', 'Row.cells', 'Row.getCell', 'Row.cellCount', 'Row.actualCellCount'], () => sheet().getRow(1),
	r => { r.values = Array.from({ length: 100 }, (_, i) => i); return [r.values, r.cells.size, r.cellCount, r.actualCellCount, r.getCell(100).value]; },
	(_, [values, size, extent, count, last]) => { assert.equal(values[1], 0); assert.equal(values[100], 99); assert.deepEqual([size, extent, count, last], [100, 100, 100, 99]); });
add('model/row/values-keyed', ['Row.values', 'Row.getCell'], () => { const s = sheet(); s.columns = [{ key: 'id' }, { key: 'label' }]; return s.getRow(1); },
	r => { r.values = { id: 42, label: 'keyed' }; return r.getCell('label').value; }, (r, value) => { assert.equal(value, 'keyed'); assert.equal(r.values[1], 42); });
add('model/row/layout-pageBreak', ['Row.height', 'Row.hidden', 'Row.outlineLevel', 'Row.collapsed', 'Row.addPageBreak'], () => sheet().getRow(1),
	r => { r.height = 25; r.hidden = true; r.outlineLevel = 2; r.addPageBreak(); return [r.height, r.hidden, r.outlineLevel, r.collapsed]; },
	(r, layout) => { assert.deepEqual(layout, [25, true, 2, true]); assert.equal(r.sheet.rowBreaks[0].id, 1); });
add('model/column/layout', ['Column.width', 'Column.key', 'Column.header', 'Column.hidden', 'Column.outlineLevel', 'Column.collapsed'], () => sheet().getColumn(1),
	c => { c.width = 20; c.key = 'value'; c.header = ['Value']; c.hidden = true; c.outlineLevel = 2; return [c.width, c.key, c.header, c.hidden, c.outlineLevel, c.collapsed]; },
	(_, layout) => assert.deepEqual(layout, [20, 'value', ['Value'], true, 2, true]));
for (const type of ['Row', 'Column']         ) for (const includeEmpty of [false, true]) {
	add(`model/${type.toLowerCase()}/eachCell-${includeEmpty ? 'includeEmpty' : 'populated'}`, [`${type}.eachCell`], () => { const s = sheet(); s.getCell(type === 'Row' ? 'CV1' : 'A100').value = 99; return type === 'Row' ? s.getRow(1) : s.getColumn(1); },
		obj => { const seen           = []; const visit = (_     , n        ) => seen.push(n); if (includeEmpty) obj.eachCell({ includeEmpty }, visit); else obj.eachCell(visit); return seen; },
		(_, seen) => { assert.equal(seen.length, includeEmpty ? 100 : 1); assert.equal(seen.at(-1), 100); });
}
for (const type of ['Cell', 'Row', 'Column']         ) {
	const styles = { font: { bold: true, size: 12 }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } }, alignment: { horizontal: 'center' }, numFmt: '0.00', border: { bottom: { style: 'thin' } }, protection: { locked: false } };
	add(`model/${type.toLowerCase()}/style-accessors`, ['style', ...Object.keys(styles)].map(k => `${type}.${k}`), () => { const s = sheet(); return type === 'Cell' ? s.getCell('A1') : type === 'Row' ? s.getRow(1) : s.getColumn(1); },
		obj => { obj.style = {}; for (const [k, value] of Object.entries(styles)) obj[k] = value; return Object.keys(styles).map(k => obj[k]); },
		(obj, values) => { assert.deepEqual(values, Object.values(styles)); assert.deepEqual(obj.style, styles); });
}
add('model/cell/inherited-style', ['Cell.resolvedStyle'], () => { const s = sheet(); s.getColumn(1).font = { bold: true }; s.getRow(1).numFmt = '0.00'; return s.getCell('A1'); },
	c => c.resolvedStyle, (_, style) => { assert.deepEqual(style.font, { bold: true }); assert.equal(style.numFmt, '0.00'); });
const cellValues = [null, 'hello', 42, true, new Date('2020-01-01'), { formula: '1+1', result: 2 }, { sharedFormula: 'A1', result: 3 }, { error: '#N/A' }, { richText: [{ text: 'rich' }, { text: 'text' }] }, { text: 'link', hyperlink: 'https://example.com' }];
add('model/cell/value-text-variants', ['Cell.value', 'Cell.text', 'Cell.hyperlink'], () => sheet().getCell('A1'),
	c => cellValues.map(value => { c.value = value; return [c.value, c.text, c.hyperlink]; }),
	(_, results) => { assert.deepEqual(results.map((x     ) => x[0]), cellValues); assert.deepEqual(results.map((x     ) => x[1]), ['', 'hello', '42', 'true', String(cellValues[4]), '2', '3', '#N/A', 'richtext', 'link']); assert.equal(results[9][2], 'https://example.com'); }, cellValues.length);
add('model/cell/validation-note', ['Cell.dataValidation', 'Cell.note'], () => sheet().getCell('A1'),
	c => { c.dataValidation = { type: 'whole', operator: 'between', formulae: [1, 100] }; c.note = { texts: [{ text: 'Benchmark note' }] }; return [c.dataValidation, c.note]; },
	(_, values) => { assert.equal(values[0].type, 'whole'); assert.equal(values[1].texts[0].text, 'Benchmark note'); });
add('model/cell/names', ['Cell.names', 'Cell.name', 'Cell.addName', 'Cell.removeName', 'Cell.removeAllNames', 'Workbook.definedNames'], () => sheet().getCell('A1'),
	c => { c.name = 'First'; c.addName('Second'); const first = [c.name, c.names]; c.removeName('First'); c.names = ['Third', 'Fourth']; const next = c.names; c.removeAllNames(); return [first, next, c.names, c.row.sheet.workbook.definedNames.model.length]; },
	(c, result) => { assert.deepEqual(result, [['First', ['First', 'Second']], ['Third', 'Fourth'], [], 0]); assert.deepEqual(c.row.sheet.workbook.definedNames.model, []); });

add('model/definedNames/construct-1000', ['DefinedNames.constructor'], () => null,
	() => Array.from({ length: 1000 }, () => new DefinedNames()), (_, names) => { assert.equal(names.length, 1000); assert.deepEqual(names[0].model, []); }, 1000);
add('model/definedNames/add-lookup-remove', ['DefinedNames.model', 'DefinedNames.add', 'DefinedNames.remove', 'DefinedNames.getRanges', 'DefinedNames.getNames', 'DefinedNames.addEx', 'DefinedNames.getNamesEx', 'DefinedNames.removeEx', 'DefinedNames.removeAllNames'], () => new DefinedNames(),
	n => { const a = { sheetName: 'Data', address: 'A1' }; n.add("'Data'!$A$1", 'First'); n.addEx(a, 'Second'); const ranges = n.getRanges('First'); const plain = n.getNames("'Data'!$A$1"); const ex = n.getNamesEx(a); n.remove("'Data'!$A$1", 'First'); n.removeEx(a, 'Second'); n.addEx(a, 'Third'); n.removeAllNames(a); return [ranges, plain, ex, n.model]; },
	(_, result) => assert.deepEqual(result, [{ name: 'First', ranges: ["'Data'!$A$1"] }, ['First', 'Second'], ['First', 'Second'], []]));
add('model/worksheet/table-lifecycle', ['Worksheet.addTable', 'Worksheet.getTable', 'Worksheet.getTables', 'Worksheet.removeTable', 'Worksheet.tables'], sheet,
	s => { const table = s.addTable(tableModel()); const found = [s.getTable('Records') === table, s.getTables().length, s.tables.size]; s.removeTable('Records'); return found; },
	(s, result) => { assert.deepEqual(result, [true, 1, 1]); assert.equal(s.tables.size, 0); assert.equal(s.getCell('A2').value, 'a'); });
add('model/table/construct', ['Table.constructor', 'Table.sheet', 'Table.model', 'Table.name'], sheet,
	s => { const t = new Table(s, tableModel()); return { table: t, sheet: t.sheet, model: t.model, name: t.name }; }, (s, t) => { assert.equal(t.sheet, s); assert.equal(t.model.rows.length, 2); assert.equal(t.name, 'Records'); assert.equal(s.getCell('B3').value, 2); });
add('model/table/configure-commit', ['Table.ref', 'Table.headerRow', 'Table.totalsRow', 'Table.style', 'Table.commit', 'Table.getColumn'], () => new Table(sheet(), tableModel()),
	t => { t.ref = 'D1'; t.headerRow = false; t.totalsRow = true; t.style = { theme: 'TableStyleMedium2', showRowStripes: true }; t.getColumn(1).totalsRowFunction = 'sum'; t.commit(); return [t.ref, t.headerRow, t.totalsRow, t.style]; },
	(t, result) => { assert.deepEqual(result, ['D1', false, true, { theme: 'TableStyleMedium2', showRowStripes: true }]); assert.equal(t.sheet.getCell('D1').value, 'a'); assert.equal(t.sheet.getCell('A1').value, null); assert.match(t.sheet.getCell('E3').value.formula, /SUBTOTAL/); });
for (const method of ['addRow', 'removeRows', 'addColumn', 'removeColumns']         ) {
	add(`model/table/${method}`, [`Table.${method}`], () => new Table(sheet(), tableModel()),
		t => { if (method === 'addRow') t.addRow(['new', 3], 1); else if (method === 'removeRows') t.removeRows(0, 1); else if (method === 'addColumn') t.addColumn({ name: 'Extra' }, [10, 20], 1); else t.removeColumns(0, 1); return t.model; },
		(_, m) => { if (method === 'addRow') assert.deepEqual(m.rows[1], ['new', 3]); else if (method === 'removeRows') assert.deepEqual(m.rows, [['b', 2]]); else if (method === 'addColumn') { assert.equal(m.columns[1].name, 'Extra'); assert.deepEqual(m.rows[0], ['a', 10, 1]); } else { assert.equal(m.columns[0].name, 'Amount'); assert.deepEqual(m.rows, [[1], [2]]); } });
}
add('model/images/registration-and-placement', ['Workbook.addImage', 'Workbook.getImage', 'Workbook.media', 'Worksheet.addImage', 'Worksheet.getImages', 'Worksheet.images', 'Worksheet.addBackgroundImage', 'Worksheet.getBackgroundImageId', 'Worksheet.backgroundImageId'], () => ({ b: new Workbook(), data: new Uint8Array([137, 80, 78, 71]) }),
	({ b, data }) => { const s = b.addWorksheet('Images'); const id = b.addImage({ extension: 'png', buffer: data }); const base64Id = b.addImage({ extension: 'gif', base64: 'R0lGODlhAQABAIAAAA==' }); s.addImage(id, 'A1:C3'); s.addImage(base64Id, { tl: { col: 3, row: 0 }, ext: { width: 20, height: 20 } }); s.addBackgroundImage(id); return { s, id, image: b.getImage(id), images: s.getImages(), background: s.getBackgroundImageId(), mediaCount: b.media.length, imageCount: s.images.length, backgroundField: s.backgroundImageId }; },
	({ b, data }, { s, id, image, images, background, mediaCount, imageCount, backgroundField }) => { assert.equal(mediaCount, 2); assert.equal(imageCount, 2); assert.equal(backgroundField, id); assert.equal(b.media.length, 2); assert.equal(image.buffer, data); assert.equal(images, s.images); assert.equal(images.length, 2); assert.equal(background, id); assert.equal(s.backgroundImageId, id); });
add('model/worksheet/protect-sha512-spin100', ['Worksheet.protect', 'Worksheet.sheetProtection'], sheet,
	async s => { await s.protect('benchmark', { spinCount: 100, selectLockedCells: false }); return s.sheetProtection; },
	(_, p) => { assert.equal(p.spinCount, 100); assert.equal(p.algorithmName, 'SHA-512'); assert.equal(p.selectLockedCells, false); assert.equal(p.hashValue.length, 88); assert.equal(p.sheet, true); });
add('model/worksheet/unprotect', ['Worksheet.unprotect'], () => { const s = sheet(); s.sheetProtection = { sheet: true }; return s; },
	s => s.unprotect(), s => assert.equal(s.sheetProtection, undefined));
