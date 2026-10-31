import { expect, test } from 'bun:test';
import { Workbook } from '../src/model.js';
import { parseXml, child, children } from '../src/xml.js';

import * as codecs from '../src/features.js';
const styles = { dxf: () => 0 };
function workbook() {
 const book = new Workbook(), sheet = book.addWorksheet('Features');
 Object.assign(sheet, { tables: new Map(), conditionalFormattings: [], images: [] });
 Object.assign(book, { media: [] });
 return { book, sheet };
}
function context(parts: Map<string, string | Uint8Array>) {
 return {
  hasPart: (path: string) => parts.has(path),
  readXml: async (path: string) => parseXml(String(parts.get(path))),
  readBytes: async (path: string) => parts.get(path) as Uint8Array,
  resolveTarget: (owner: string, target: string) => {
   const parts = owner.split('/').slice(0, -1);
   for (const segment of target.split('/')) { if (segment === '..') parts.pop(); else if (segment !== '.') parts.push(segment); }
   return parts.join('/');
  },
  differentialStyles: [{ font: { bold: true } }]
 };
}
function document(fragments: Record<string, string>) {
 return parseXml(`<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${Object.values(fragments).join('')}</worksheet>`);
}
test('writes validation prompts and formulas with escaped text', () => {
 expect(typeof codecs.writeWorksheetFeatures).toBe('function');
 const { book, sheet } = workbook();
 sheet.getCell('A1').dataValidation = { type: 'list', formulae: ['"A&B,C"'], showErrorMessage: true, error: 'Choose <one>' };
 const result = codecs.writeWorksheetFeatures(book, sheet, 0, styles);
 const validation = child(child(document(result.fragments), 'dataValidations')!, 'dataValidation')!;
 expect(validation.attributes.sqref).toBe('A1');
 expect(validation.attributes.error).toBe('Choose <one>');
 expect(child(validation, 'formula1')!.text).toBe('"A&B,C"');
});
test('hyperlink relationships and internal locations round trip without external fetching', async () => {
 expect(typeof codecs.writeWorksheetFeatures).toBe('function');
 const { book, sheet } = workbook();
 sheet.getCell('A1').value = { text: 'Site', hyperlink: 'https://example.com?q=1&x=2', tooltip: 'Visit' };
 sheet.getCell('B1').value = { text: 'Next', hyperlink: "#'Sheet 2'!A1" };
 const result = codecs.writeWorksheetFeatures(book, sheet, 0, styles);
 const target = workbook(); target.sheet.getCell('A1').value = 'Site'; target.sheet.getCell('B1').value = 'Next';
 await codecs.readWorksheetFeatures(target.book, target.sheet, document(result.fragments), 'xl/worksheets/sheet1.xml', context(result.parts));
 expect(target.sheet.getCell('A1').value).toEqual(sheet.getCell('A1').value);
 expect(target.sheet.getCell('B1').value).toEqual(sheet.getCell('B1').value);
});
test('serializes every standard conditional formatting family and differential styles', () => {
 expect(typeof codecs.writeWorksheetFeatures).toBe('function');
 const { book, sheet } = workbook();
 sheet.conditionalFormattings = [{ ref: 'A1:A5', rules: [
  { type: 'expression', formulae: ['A1>0'], style: { font: { bold: true } } },
  { type: 'cellIs', operator: 'between', formulae: [1, 10] },
  { type: 'top10', rank: 3, percent: true }, { type: 'aboveAverage', aboveAverage: false },
  { type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'max' }], color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }] },
  { type: 'iconSet', iconSet: '3TrafficLights1', cfvo: [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }] },
  { type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: [{ argb: 'FF0000FF' }] },
  { type: 'containsText', operator: 'containsText', text: '"yes"' }, { type: 'timePeriod', timePeriod: 'today' }
 ] }];
 const result = codecs.writeWorksheetFeatures(book, sheet, 0, styles);
 const rules = children(child(document(result.fragments), 'conditionalFormatting')!, 'cfRule');
 expect(rules).toHaveLength(9);
 expect(rules[0].attributes.dxfId).toBe('0');
 expect(child(rules[7], 'formula')!.text).toContain('""yes""');
 expect(child(rules[8], 'formula')!.text).toContain('TODAY()');
});
test('sheet protection permission semantics round trip', async () => {
 expect(typeof codecs.writeWorksheetFeatures).toBe('function');
 const { book, sheet } = workbook();
 sheet.sheetProtection = { sheet: true, formatCells: true, selectLockedCells: false, algorithmName: 'SHA-512', hashValue: 'hash', saltValue: 'salt', spinCount: 2 };
 const result = codecs.writeWorksheetFeatures(book, sheet, 0, styles);
 const protection = child(document(result.fragments), 'sheetProtection')!;
 expect(protection.attributes.formatCells).toBe('0');
 expect(protection.attributes.selectLockedCells).toBe('1');
 const target = workbook();
 await codecs.readWorksheetFeatures(target.book, target.sheet, document(result.fragments), 'xl/worksheets/sheet1.xml', context(result.parts));
 expect(target.sheet.sheetProtection).toEqual(sheet.sheetProtection);
});
test('writes comments, tables, drawing and background image package relationships', async () => {
 expect(typeof codecs.writeWorksheetFeatures).toBe('function');
 const { book, sheet } = workbook();
 sheet.getCell('A1').note = { texts: [{ text: 'Bold', font: { bold: true } }, { text: ' note' }] };
 const table = { name: 'Items', ref: 'C1', columns: [{ name: 'Item' }, { name: 'Count', totalsRowFunction: 'sum' }], rows: [['Desk', 2]], headerRow: true, totalsRow: true, style: { theme: 'TableStyleMedium2', showRowStripes: true } };
 sheet.tables.set('Items', { model: table });
 sheet.getCell('C1').value = 'Item'; sheet.getCell('D1').value = 'Count'; sheet.getCell('C2').value = 'Desk'; sheet.getCell('D2').value = 2;
 book.media.push({ extension: 'png', buffer: Uint8Array.from([1, 2, 3]) });
 sheet.images.push({ imageId: 0, range: { tl: { col: 1, row: 2 }, ext: { width: 64, height: 32 } } });
 sheet.backgroundImageId = 0;
 const result = codecs.writeWorksheetFeatures(book, sheet, 0, styles);
 expect(result.parts.has('xl/comments1.xml')).toBe(true);
 expect(result.parts.has('xl/tables/table1.xml')).toBe(true);
 expect(result.parts.has('xl/drawings/drawing1.xml')).toBe(true);
 expect(result.parts.get('xl/media/image1.png')).toEqual(Uint8Array.from([1, 2, 3]));
 expect(child(parseXml(result.parts.get('xl/tables/table1.xml') as string), 'tableColumns')!.attributes.count).toBe('2');
 expect(result.fragments.picture).toContain('r:id=');
 const target = workbook();
 target.sheet.getCell('C1').value='Item'; target.sheet.getCell('D1').value='Count'; target.sheet.getCell('C2').value='Desk'; target.sheet.getCell('D2').value=2;
 await codecs.readWorksheetFeatures(target.book,target.sheet,document(result.fragments),'xl/worksheets/sheet1.xml',context(result.parts));
 expect(target.sheet.tables.get('Items')!.model.rows).toEqual([['Desk',2]]);
 expect(target.sheet.images[0].range).toMatchObject({tl:{col:1,row:2},ext:{width:64,height:32}});
 expect(target.sheet.backgroundImageId).toBe(0);
 expect(target.book.media).toHaveLength(1);
});
test('rejects validation ranges exceeding caller limits before expanding cells', async () => {
 expect(typeof codecs.readWorksheetFeatures).toBe('function');
 const { book, sheet } = workbook();
 const root = parseXml('<worksheet><dataValidations><dataValidation type="whole" sqref="A1:XFD1048576"><formula1>1</formula1></dataValidation></dataValidations></worksheet>');
 await expect(codecs.readWorksheetFeatures(book, sheet, root, 'xl/worksheets/sheet1.xml', context(new Map()))).rejects.toThrow('limit');
 expect(sheet.rowCount).toBe(0);
});

test('advanced data bar flags and colors survive the x14 extension round trip', async () => {
 const { book, sheet } = workbook();
 sheet.addConditionalFormatting({ ref: 'A1:A9', rules: [{ type: 'dataBar', gradient: false, border: true, direction: 'rightToLeft', axisPosition: 'middle', negativeBarColorSameAsPositive: false, negativeBarBorderColorSameAsPositive: false, borderColor: { argb: 'FF123456' }, negativeFillColor: { argb: 'FFFF0000' }, negativeBorderColor: { argb: 'FF880000' }, axisColor: { argb: 'FF000000' }, cfvo: [{ type: 'min' }, { type: 'max' }] }] });
 const result = codecs.writeWorksheetFeatures(book, sheet, 0, styles);
 expect(result.fragments.extLst).toContain('x14:dataBar');
 const target = workbook();
 await codecs.readWorksheetFeatures(target.book, target.sheet, document(result.fragments), 'xl/worksheets/sheet1.xml', context(result.parts));
 expect(target.sheet.conditionalFormattings[0].rules[0]).toMatchObject(sheet.conditionalFormattings[0].rules[0]);
});
test('unsupported extended icon sets fail explicitly', () => {
 const { book, sheet } = workbook();
 sheet.addConditionalFormatting({ ref: 'A1:A3', rules: [{ type: 'iconSet', iconSet: '3Stars' }] });
 expect(() => codecs.writeWorksheetFeatures(book, sheet, 0, styles)).toThrow('icon');
});


test('note layout defaults and movement modes roundtrip without changing centimetre units', async () => {
 const {book,sheet} = workbook();
 for (const [index,editAs] of ['absolute','oneCells','twoCells'].entries()) sheet.getCell(index + 1,1).note = {texts:[{text:editAs}],editAs,margins:{insetmode:'custom',inset:[0.1,0.2,0.3,0.4]},protection:{locked:false,lockText:true}};
 const result = codecs.writeWorksheetFeatures(book,sheet,0,styles), target = workbook();
 await codecs.readWorksheetFeatures(target.book,target.sheet,document(result.fragments),'xl/worksheets/sheet1.xml',context(result.parts));
 for (const [index,editAs] of ['absolute','oneCells','twoCells'].entries()) expect(target.sheet.getCell(index + 1,1).note).toMatchObject({texts:[{text:editAs}],editAs,margins:{inset:[0.1,0.2,0.3,0.4]},protection:{locked:'False',lockText:'True'}});
});
test('external comment parts are rejected without reading their bytes', async () => {
 const {book,sheet} = workbook();
 const parts = new Map([['xl/worksheets/_rels/sheet1.xml.rels','<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="https://example.com/comments.xml" TargetMode="External"/></Relationships>']]);
 await expect(codecs.readWorksheetFeatures(book,sheet,parseXml('<worksheet/>'),'xl/worksheets/sheet1.xml',context(parts))).rejects.toThrow('External');
});

test('date validation respects workbook date systems and rejects invalid dates', () => {
 const {book,sheet}=workbook();
 sheet.getCell('A1').dataValidation={type:'date',operator:'greaterThan',formulae:[new Date('1900-03-01T00:00:00Z')]};
 expect(codecs.writeWorksheetFeatures(book,sheet,0,styles).fragments.dataValidations).toContain('<formula1>61</formula1>');
 book.properties.date1904=true;
 sheet.getCell('A1').dataValidation.formulae=[new Date('1904-01-01T00:00:00Z')];
 expect(codecs.writeWorksheetFeatures(book,sheet,0,styles).fragments.dataValidations).toContain('<formula1>0</formula1>');
 sheet.getCell('A1').dataValidation.formulae=[new Date(NaN)];
 expect(()=>codecs.writeWorksheetFeatures(book,sheet,0,styles)).toThrow('Invalid validation date');
});

test('date validation numeric bounds hydrate as dates in each date system while expressions remain formulas', async () => {
 for (const date1904 of [false,true]) {
  const {book,sheet}=workbook(); book.properties.date1904=date1904;
  const serial=date1904?0:61;
  const root=parseXml(`<worksheet><dataValidations><dataValidation type="date" operator="between" sqref="A1"><formula1>${serial}</formula1><formula2>DATE(2026,1,1)</formula2></dataValidation></dataValidations></worksheet>`);
  await codecs.readWorksheetFeatures(book,sheet,root,'xl/worksheets/sheet1.xml',context(new Map()));
  expect(sheet.getCell('A1').dataValidation!.formulae).toEqual([new Date(date1904?'1904-01-01T00:00:00Z':'1900-03-01T00:00:00Z'),'DATE(2026,1,1)']);
 }
});
