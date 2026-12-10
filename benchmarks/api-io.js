import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { Workbook, readWorkbook, writeWorkbook, readCsv, writeCsv,
 readWorkbookRows, writeWorkbookStream, XlsxLimitError } from '../dist/index.js';
                                                

async function collect(chunks                           ) {
 const parts               = []; let size = 0;
 for await (const part of chunks) { parts.push(part); size += part.length; }
 const bytes = new Uint8Array(size); let offset = 0;
 for (const part of parts) { bytes.set(part, offset); offset += part.length; }
 return bytes;
}
export async function makeIoCases(count = 1000)                     {
 const date = new Date('2026-01-01T00:00:00Z');
 const rows = Array.from({ length: count }, (_, index) =>
  [index, `line ${index},\n"quoted" 日本`, index % 2 === 0, date, { formula: `A${index + 1}+1`, result: index + 1 }]);
 const book = new Workbook(); book.creator = 'API benchmark';
 book.created = book.modified = date;
 const sheet = book.addWorksheet('Data'); sheet.addRows(rows);
 sheet.getColumn(4).numFmt = 'yyyy-mm-dd';
 sheet.getCell('A1').font = { bold: true };
 const compressed = await writeWorkbook(book);
 const streamInput = [{ name: 'Data', rows }];
 const stored = await collect(writeWorkbookStream(streamInput));
 const csv = await writeCsv(sheet);
 const csvBytes = new TextEncoder().encode(csv);
 const legacy = await readFile(new URL('../tests/fixtures/libreoffice-formulas.xls', import.meta.url));
 const checkBook = (result          , presentation = false) => {
  const actual = result.worksheets[0]; assert.equal(actual.rowCount, count);
  for (let index = 0; index < count; index++) for (let column = 0; column < 5; column++)
   assert.deepEqual(actual.getCell(index + 1, column + 1).value, rows[index][column]);
  if (presentation) assert.equal(actual.getCell('A1').font.bold, true);
 };
 const checkCsv = (result          ) => {
  assert.equal(result.worksheets[0].rowCount, count);
  for (let index = 0; index < count; index++) {
   assert.equal(result.worksheets[0].getCell(index + 1, 1).value, String(index));
   assert.equal(result.worksheets[0].getCell(index + 1, 2).value, rows[index][1]);
   assert.equal(result.worksheets[0].getCell(index + 1, 5).value, String(index + 1));
  }
 };
 const cases            = [];
 const add = (id        , covers          , setup                  , run                , verify                   , operations = count) =>
  cases.push({ id: `${id}/${count}`, covers, setup, run, verify, operations });
 add('xlsx/write', ['writeWorkbook'], () => book, state => writeWorkbook(state), async (_, result) => checkBook(await readWorkbook(result), false));
 for (const mode of ['values','template','presentation']) {
  const options = mode === 'template' ? { preserveTemplate: true } : mode === 'presentation' ? { preservePresentation: true } : {};
  add(`xlsx/read-${mode}`, ['readWorkbook'], () => compressed, bytes => readWorkbook(bytes, options), (_, result) => checkBook(result, mode === 'presentation'));
 }
 add('xls/read-validation-metadata', ['readWorkbook', 'Cell.importDateSerial', 'Cell.legacyFormula'], () => legacy,
  bytes => readWorkbook(bytes, { validationMetadata: true, sheetSelection: ['Customers'] }), (_, result) => {
   assert.deepEqual(result.worksheets.map(sheet => sheet.name), ['Customers']);
   assert.equal(result.worksheets[0].getCell('C3').legacyFormula, true);
   assert.equal(result.worksheets[0].getCell('F3').importDateSerial, 46303.520833333336);
  }, 1);
 add('xlsx/template-edit-write', ['readWorkbook','writeWorkbook'], () => readWorkbook(compressed, { preserveTemplate: true }), async state => {
  state.worksheets[0].getCell('A1').value = -1; return writeWorkbook(state);
 }, async (_, result) => {
  const actual = await readWorkbook(result, { preservePresentation: true });
  assert.equal(actual.worksheets[0].getCell('A1').value, -1);
  assert.equal(actual.worksheets[0].getCell('A1').font.bold, true);
  for (let index = 1; index < count; index++) assert.equal(actual.worksheets[0].getCell(index + 1, 1).value, index);
 });
 for (const input of ['string','bytes']) add(`csv/read-${input}`, ['readCsv'], () => input === 'string' ? csv : csvBytes,
  value => readCsv(value), (_, result) => checkCsv(result));
 add('csv/write', ['writeCsv'], () => sheet, value => writeCsv(value), (_, result) => assert.equal(result, csv));
 const mapped = `header;value\r\n${Array.from({length: count}, (_, index) => `${index};item${index}`).join('\r\n')}`;
 add('csv/read-options-map', ['readCsv'], () => mapped,
  value => readCsv(value, { delimiter: ';', headers: true, sheetName: 'Mapped', map: (value, column) => column === 1 ? Number(value) : value }),
  (_, result) => { assert.equal(result.worksheets[0].name, 'Mapped'); assert.equal(result.worksheets[0].rowCount, count);
   for (let index=0;index<count;index++) assert.equal(result.worksheets[0].getCell(index+1,1).value,index); });
 add('csv/write-options-map', ['writeCsv'], () => sheet, value => writeCsv(value, { delimiter: ';', lineEnding: '\n', bom: true, includeEmptyRows: true, map: (_value,row,column) => `${row}:${column}` }),
  (_, result) => assert.equal(result, '\ufeff' + Array.from({length: count},(_, index) => [1,2,3,4,5].map(column => `${index+1}:${column}`).join(';')).join('\n')));
 for (const asynchronous of [false,true]) add(`stream/write-${asynchronous?'async':'sync'}-producer`, ['writeWorkbookStream'],
  () => asynchronous ? (async function* () { yield {name: 'Data', rows: (async function* () { yield* rows; })()}; })() : streamInput,
  source => collect(writeWorkbookStream(source, {creator: 'API benchmark',date1904:false})),
  async (_, result) => checkBook(await readWorkbook(result)));
 for (const archive of ['stored','deflated']) for (const sourceKind of ['bytes','blob','random-access']) {
  const bytes = archive === 'stored' ? stored : compressed;
  add(`stream/read-${archive}-${sourceKind}`, ['readWorkbookRows'], () => sourceKind === 'bytes' ? bytes : sourceKind === 'blob' ? new Blob([bytes]) :
   {size: bytes.length, read: async (offset        ,length        ) => bytes.slice(offset,offset+length)},
   async source => { const result = []; for await (const row of readWorkbookRows(source)) result.push(row); return result; },
   (_, result) => { assert.equal(result.length, count);
    for (let index=0;index<count;index++) { assert.equal(result[index].sheetName,'Data'); assert.equal(result[index].rowNumber,index+1); assert.deepEqual(result[index].values,rows[index]); } });
 }
 // Rejections are separate one-call workloads; never mix their timings with successful I/O.
 const aborted = AbortSignal.abort(new Error('benchmark abort'));
 for (const [id, api, run] of [
  ['xlsx/read-aborted','readWorkbook', () => readWorkbook(compressed, {}, aborted)],
  ['xlsx/write-aborted','writeWorkbook', () => writeWorkbook(book, aborted)],
  ['csv/read-aborted','readCsv', () => readCsv(csv, {}, aborted)],
  ['csv/write-aborted','writeCsv', () => writeCsv(sheet, {}, aborted)],
  ['stream/read-aborted','readWorkbookRows', async () => { for await (const _ of readWorkbookRows(stored, {}, aborted)) {} }],
  ['stream/write-aborted','writeWorkbookStream', () => collect(writeWorkbookStream(streamInput, {}, aborted))]
 ]         ) add(id, [api], () => null, async () => { try { await run(); return null; } catch(error) { return error; } },
  (_, result) => assert.equal(result, aborted.reason), 1);
 for (const [id, api, run] of [
  ['xlsx/read-limit','readWorkbook', () => readWorkbook(compressed, {fileBytes: 1})],
  ['csv/read-limit','readCsv', () => readCsv(csv, {fileBytes: 1})],
  ['stream/read-limit','readWorkbookRows', async () => { for await (const _ of readWorkbookRows(stored, {fileBytes: 1})) {} }]
 ]         ) add(id, [api], () => null, async () => { try { await run(); return null; } catch(error) { return error; } },
  (_, result) => assert.ok(result instanceof XlsxLimitError), 1);
 return cases;
}
