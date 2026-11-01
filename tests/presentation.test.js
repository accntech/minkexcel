import { expect, test } from 'bun:test';
import { Workbook, readWorkbook, writeWorkbook } from '../src/index.js';
import { modifiedFixture, unzip } from './helpers.js';

test('exports and imports rich formatting through an editable presentation model', async () => {
 const book = new Workbook(), sheet = book.addWorksheet('Styled');
 sheet.getCell('A1').value = 'Styled';
 sheet.getCell('A1').style = {
  font: { name: 'Arial', underline: 'double', strike: true, vertAlign: 'superscript', color: { theme: 2, tint: 0.25 } },
  fill: { type: 'gradient', gradient: 'angle', degree: 45, stops: [{position:0,color:{argb:'FFFF0000'}},{position:1,color:{argb:'FF0000FF'}}] },
  border: { diagonal: { style: 'thin', up: true, color: { indexed: 3 } } },
  alignment: { horizontal: 'justify', textRotation: 30, indent: 2, shrinkToFit: true },
  numFmt: '#,##0.000', protection: { locked: false, hidden: true }
 }       ;
 const bytes = await writeWorkbook(book);
 const styles = unzip(bytes).get('xl/styles.xml') ;
 expect(styles).toContain('<gradientFill'); expect(styles).toContain('diagonalUp="1"'); expect(styles).toContain('<u val="double"/>');
 const imported = await readWorkbook(bytes, { preservePresentation: true }       );
 expect(imported.worksheets[0].getCell('A1').style).toEqual(sheet.getCell('A1').style);
 const second = await readWorkbook(await writeWorkbook(imported), { preservePresentation: true }       );
 expect(second.worksheets[0].getCell('A1').style).toEqual(sheet.getCell('A1').style);
});

test('roundtrips rich text and hyperlink values without changing value-only defaults', async () => {
 const book = new Workbook(), sheet = book.addWorksheet('Cells');
 sheet.addRow([{ richText: [{ text: 'Bold', font: { bold: true } }, {text:' plain'}] }, {text:'Website',hyperlink:'https://example.com/?a=1&b=2',tooltip:'Visit'}]);
 const bytes = await writeWorkbook(book);
 const plain = (await readWorkbook(bytes)).worksheets[0];
 expect(plain.getCell('A1').value).toBe('Bold plain'); expect(plain.getCell('B1').value).toBe('Website');
 const rich = (await readWorkbook(bytes, { preservePresentation: true }       )).worksheets[0];
 expect(rich.getCell('A1').value).toEqual(sheet.getCell('A1').value); expect(rich.getCell('B1').value).toEqual(sheet.getCell('B1').value);
});

for (const storage of ['shared', 'inline']) {
 for (const prefix of ['', 'prefix &amp; _x005F_x0041_ ']) {
  test(`preserves ${prefix ? 'nonempty' : 'empty'} plain text before ${storage} rich-text runs`, async () => {
   const content = `<t xml:space="preserve">${prefix}</t><r><rPr><b/></rPr><t>rich</t></r><r><t xml:space="preserve"> tail</t></r>`;
   const cell = storage === 'shared' ? '<c r="A1" t="s"><v>0</v></c>' : `<c r="A1" t="inlineStr"><is>${content}</is></c>`;
   const bytes = await modifiedFixture({
    'xl/sharedStrings.xml': `<sst count="1" uniqueCount="1"><si>${content}</si></sst>`,
    'xl/worksheets/sheet1.xml': `<worksheet><sheetData><row r="1">${cell}</row></sheetData></worksheet>`
   });
   const plainPrefix = prefix ? 'prefix & _x0041_ ' : '';
   const expected = { richText: [{ text: plainPrefix }, { text: 'rich', font: { bold: true } }, { text: ' tail' }] };
   expect((await readWorkbook(bytes)).worksheets[0].getCell('A1').value).toBe(`${plainPrefix}rich tail`);
   for (const signal of [undefined, new AbortController().signal]) {
    const imported = await readWorkbook(bytes, { preservePresentation: true }, signal);
    expect(imported.worksheets[0].getCell('A1').value).toEqual(expected);
    const exported = await writeWorkbook(imported);
    expect((await readWorkbook(exported, { preservePresentation: true })).worksheets[0].getCell('A1').value).toEqual(expected);
    expect((await readWorkbook(exported)).worksheets[0].getCell('A1').value).toBe(`${plainPrefix}rich tail`);
   }
  });
 }
}

test('roundtrips workbook, view and print controls with editable layout', async () => {
 const book=new Workbook();book.properties.date1904=true;book.title='Report';book.company='Company';book.lastPrinted=new Date('2026-11-01T00:00:00Z');
 book.views=[{x:10,y:20,width:800,height:600,activeTab:1}];
 const sheet=book.addWorksheet('Report',{state:'hidden',properties:{tabColor:{theme:3},outlineLevelRow:2,defaultColWidth:12},
  views:[{state:'frozen',xSplit:1,ySplit:2,showGridLines:false,rightToLeft:true,zoomScale:125}],
  headerFooter:{differentFirst:true,firstHeader:'Title',evenFooter:'Even'},
  pageSetup:{orientation:'landscape',scale:80,verticalCentered:true,printTitlesColumn:'A:B',printTitlesRow:'1:2',printArea:'A1:B3&&D1:E3'}});
 sheet.addRows([[new Date('2026-11-01T12:00:00Z'),'Text']]);sheet.getColumn(2).width=24;sheet.getColumn(2).hidden=true;sheet.getRow(1).height=26;sheet.getRow(1).outlineLevel=2;sheet.getRow(1).addPageBreak();
 sheet.mergeCells('A3:B3');sheet.getCell('A3').value='Merged';book.definedNames.add("'Report'!$B$1",'Label');
 const bytes=await writeWorkbook(book), imported=await readWorkbook(bytes,{preservePresentation:true});const actual=imported.worksheets[0];
 expect(imported.properties.date1904).toBe(true);expect(imported.views[0]).toEqual(book.views[0]);expect(imported.title).toBe('Report');expect(imported.company).toBe('Company');expect(imported.lastPrinted).toEqual(book.lastPrinted);
 expect(actual.getCell('A1').value).toEqual(sheet.getCell('A1').value);expect(actual.getColumn(2).hidden).toBe(true);expect(actual.getColumn(2).width).toBe(24);expect(actual.getRow(1).height).toBe(26);expect(actual.getRow(1).outlineLevel).toBe(2);
 expect(actual.merges).toEqual(['A3:B3']);expect(actual.getCell('B3').value).toBe('Merged');expect(actual.state).toBe('hidden');expect(actual.views?.[0]).toMatchObject(sheet.views [0]);
 expect(actual.pageSetup).toMatchObject(sheet.pageSetup);expect(actual.headerFooter).toEqual(sheet.headerFooter);expect(actual.rowBreaks).toEqual(sheet.rowBreaks);expect(imported.definedNames.model).toEqual(book.definedNames.model);
 actual.getCell('A3').font={underline:true};await expect(writeWorkbook(imported)).resolves.toBeInstanceOf(Uint8Array);
});

test('split panes accept fractional split positions',async()=>{
 const book=new Workbook();book.addWorksheet('Split',{views:[{state:'split',xSplit:1234.5,ySplit:567.5}]});
 const bytes=await writeWorkbook(book);expect(unzip(bytes).get('xl/worksheets/sheet1.xml')).toContain('xSplit="1234.5"');
});

test('converts alignment API values to OOXML encodings and back',async()=>{
 const book=new Workbook(),sheet=book.addWorksheet('Alignment');
 sheet.addRow(['Vertical','Rotated']);sheet.getCell('A1').alignment={readingOrder:'rtl',textRotation:'vertical'};sheet.getCell('B1').alignment={readingOrder:'ltr',textRotation:-45};
 sheet.getCell('A1').font={condense:true,extend:false};
 const bytes=await writeWorkbook(book),styles=unzip(bytes).get('xl/styles.xml') ;
 expect(styles).toContain('textRotation="255"');expect(styles).toContain('textRotation="135"');expect(styles).toContain('readingOrder="2"');expect(styles).toContain('<condense/>');
 const imported=(await readWorkbook(bytes,{preservePresentation:true})).worksheets[0];
 expect(imported.getCell('A1').alignment).toEqual(sheet.getCell('A1').alignment);expect(imported.getCell('B1').alignment).toEqual(sheet.getCell('B1').alignment);expect(imported.getCell('A1').font).toEqual(sheet.getCell('A1').font);
});

test('blank noted cells carry an explicit style so Excel readers retain them',async()=>{
 const book=new Workbook();book.addWorksheet('Notes').getCell('B2').note='Note';
 const bytes=await writeWorkbook(book);expect(unzip(bytes).get('xl/worksheets/sheet1.xml')).toMatch(/<c r="B2" s="[1-9]\d*"\/>/);
 const cell=(await readWorkbook(bytes,{preservePresentation:true})).worksheets[0].getCell('B2');expect(cell.value).toBeNull();expect(cell.note).toBeDefined();
});

test('combines repeated print-area definitions used by ExcelJS',async()=>{
 const { writeZip }=await import('../src/zip.js');const book=new Workbook();book.addWorksheet('Print');
 const parts=unzip(await writeWorkbook(book));parts.set('xl/workbook.xml',parts.get('xl/workbook.xml') .replace('<calcPr','<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Print!$A$1:$B$3</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Print!$D$1:$E$3</definedName></definedNames><calcPr'));
 const sheet=(await readWorkbook(await writeZip(parts),{preservePresentation:true})).worksheets[0];expect(sheet.pageSetup.printArea).toBe('A1:B3&&D1:E3');
});

test('writes separate print-area definitions for ExcelJS compatibility',async()=>{
 const book=new Workbook();book.addWorksheet('Print',{pageSetup:{printArea:'A1:B3&&D1:E3'}});
 const workbook=unzip(await writeWorkbook(book)).get('xl/workbook.xml') ;expect(workbook.match(/name="_xlnm.Print_Area"/g)).toHaveLength(2);
});

test('maps print gridlines and headings to their OOXML names',async()=>{
 const book=new Workbook();book.addWorksheet('Print',{pageSetup:{showGridLines:true,showRowColHeaders:true}});
 const bytes=await writeWorkbook(book);expect(unzip(bytes).get('xl/worksheets/sheet1.xml')).toContain('<printOptions gridLines="1" headings="1"/>');
 const sheet=(await readWorkbook(bytes,{preservePresentation:true})).worksheets[0];expect(sheet.pageSetup.showGridLines).toBe(true);expect(sheet.pageSetup.showRowColHeaders).toBe(true);
});

test('retains explicitly disabled underlines within the public font type',async()=>{
 const book=new Workbook();book.addWorksheet('Font').getCell('A1').font={underline:false};
 const bytes=await writeWorkbook(book);expect((await readWorkbook(bytes,{preservePresentation:true})).worksheets[0].getCell('A1').font.underline).toBe(false);
});

test('bounds the combined extent of presentation merges before allocation',async()=>{
 const {writeZip}=await import('../src/zip.js');const book=new Workbook();book.addWorksheet('Merge');const parts=unzip(await writeWorkbook(book));
 parts.set('xl/worksheets/sheet1.xml',parts.get('xl/worksheets/sheet1.xml') .replace('<pageMargins','<mergeCells count="2"><mergeCell ref="A1:A10"/><mergeCell ref="B1:B10"/></mergeCells><pageMargins'));
 await expect(readWorkbook(await writeZip(parts),{preservePresentation:true,cells:10,rows:100,columns:10})).rejects.toThrow('limit');
});

test('preserves custom theme XML and theme color references',async()=>{
 const book=new Workbook();book.addWorksheet('Theme').getCell('A1').font={color:{theme:4}};
 const first=unzip(await writeWorkbook(book));expect(first.has('xl/theme/theme1.xml')).toBe(true);
 book.theme=first.get('xl/theme/theme1.xml') .replace('4F81BD','123456');
 const bytes=await writeWorkbook(book),imported=await readWorkbook(bytes,{preservePresentation:true});
 expect(imported.theme).toBe(book.theme);expect(unzip(await writeWorkbook(imported)).get('xl/theme/theme1.xml')).toBe(book.theme);expect(imported.worksheets[0].getCell('A1').font.color).toEqual({theme:4});
});

test('retains worksheet font descent extension properties',async()=>{
 const book=new Workbook();book.addWorksheet('Metrics',{properties:{dyDescent:55}});
 const bytes=await writeWorkbook(book);expect(unzip(bytes).get('xl/worksheets/sheet1.xml')).toContain('x14ac:dyDescent="55"');
 const sheet=(await readWorkbook(bytes,{preservePresentation:true})).worksheets[0];expect(sheet.properties.dyDescent).toBe(55);
});

for(const id of [undefined,'0','NaN','1.5'])test(`rejects invalid imported worksheet id ${id}`,async()=>{
 const {writeZip}=await import('../src/zip.js');const book=new Workbook();book.addWorksheet('Sheet');const parts=unzip(await writeWorkbook(book));
 parts.set('xl/workbook.xml',parts.get('xl/workbook.xml') .replace('sheetId="1"',id===undefined?'':`sheetId="${id}"`));
 await expect(readWorkbook(await writeZip(parts),{preservePresentation:true})).rejects.toThrow('worksheet');
});

test('rejects duplicate imported worksheet IDs and invalid states',async()=>{
 const {writeZip}=await import('../src/zip.js');const book=new Workbook();book.addWorksheet('First');book.addWorksheet('Second');const parts=unzip(await writeWorkbook(book));const source=parts.get('xl/workbook.xml') ;
 parts.set('xl/workbook.xml',source.replace('sheetId="2"','sheetId="1"'));await expect(readWorkbook(await writeZip(parts),{preservePresentation:true})).rejects.toThrow('worksheet');
 parts.set('xl/workbook.xml',source.replace('sheetId="1"','sheetId="1" state="invalid"'));await expect(readWorkbook(await writeZip(parts),{preservePresentation:true})).rejects.toThrow('worksheet');
});

test('reused images have one content-type declaration across worksheets',async()=>{
 const book=new Workbook();const image=book.addImage({extension:'png',buffer:new Uint8Array([1,2,3])});
 book.addWorksheet('First').addImage(image,'A1:B2');book.addWorksheet('Second').addImage(image,'A1:B2');
 const parts=unzip(await writeWorkbook(book));expect(parts.get('[Content_Types].xml') .match(/PartName="\/xl\/media\/image1.png"/g)).toHaveLength(1);
});
