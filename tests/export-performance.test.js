import {writeWorkbook,readWorkbook} from '../src/index.js';
import { expect, test } from 'bun:test';
import { Workbook } from '../src/model.js';
import { writeWorksheetFeatures } from '../src/features.js';

test('feature discovery examines each cell once while retaining annotations', () => {
 const book=new Workbook(),sheet=book.addWorksheet('Features');
 sheet.addRows([[1,2,3],[4,5,6]]);
 sheet.getCell('A1').dataValidation={type:'whole',operator:'greaterThan',formulae:[0]};
 sheet.getCell('B2').value={text:'Site',hyperlink:'https://example.com'};
 sheet.getCell('C2').note='Keep note';
 let inspected=0;
 for(const row of sheet.rows.values()){
  const original=row.cells.values.bind(row.cells);
  row.cells.values=function*(){for(const cell of original()){inspected++;yield cell;}};
 }
 const result=writeWorksheetFeatures(book,sheet,0,{dxf:()=>0});
 expect(result.fragments.dataValidations).toContain('sqref="A1"');expect(result.fragments.hyperlinks).toContain('ref="B2"');expect(result.parts.get('xl/comments1.xml')).toContain('Keep note');
 expect(inspected).toBe(6);
});

test('repeated exports observe format and annotation changes without stale caches',async()=>{
 const {readWorkbook,writeWorkbook}=await import('../src/index.js');
 const book=new Workbook(),sheet=book.addWorksheet('Mutable');sheet.addRows([[1.25,2.5],[3.75,4.5]]);sheet.getColumn(2).numFmt='0.00';
 const first=await writeWorkbook(book);expect((await readWorkbook(first,{preservePresentation:true})).worksheets[0].getCell('B1').numFmt).toBe('0.00');
 sheet.getColumn(2).numFmt='#,##0.000';sheet.getCell('B1').font={underline:'double'};sheet.getCell('A1').note='Added later';sheet.getCell('A2').dataValidation={type:'whole',formulae:[0,10]};sheet.getCell('B2').value={text:'Link',hyperlink:'https://example.com'};
 const second=(await readWorkbook(await writeWorkbook(book),{preservePresentation:true})).worksheets[0];expect(second.getCell('B1').numFmt).toBe('#,##0.000');expect(second.getCell('B1').font.underline).toBe('double');expect(second.getCell('A1').note).toBeDefined();expect(second.getCell('A2').dataValidation?.formulae).toEqual([0,10]);expect(second.getCell('B2').hyperlink).toBe('https://example.com');
 sheet.getCell('A1').note=undefined;sheet.getCell('A2').dataValidation=undefined;sheet.getCell('B2').value='Plain';
 const third=(await readWorkbook(await writeWorkbook(book),{preservePresentation:true})).worksheets[0];expect(third.getCell('A1').note).toBeUndefined();expect(third.getCell('A2').dataValidation).toBeUndefined();expect(third.getCell('B2').hyperlink).toBeUndefined();
});

test('format-only pooling observes mutations within one style table',async()=>{
 const {StyleTable,readStyleTable}=await import('../src/styles.js');const {parseXml}=await import('../src/xml.js');
 const table=new StyleTable(),style={numFmt:'0.00'};const first=table.id(style);style.numFmt='0.000';const second=table.id(style);style.numFmt='0.00';expect(table.id(style)).toBe(first);expect(second).not.toBe(first);
 const parsed=readStyleTable(parseXml(table.toXml()));expect(parsed.styles[first].numFmt).toBe('0.00');expect(parsed.styles[second].numFmt).toBe('0.000');
});

test('format pooling preserves inherited and non-enumerable formatting',async()=>{
 const {StyleTable,readStyleTable}=await import('../src/styles.js');const {parseXml}=await import('../src/xml.js');
 const table=new StyleTable();table.id({numFmt:'0.00'});
 const inherited=Object.assign(Object.create({font:{bold:true}}),{numFmt:'0.00'});
 const hidden={numFmt:'0.00'};Object.defineProperty(hidden,'alignment',{value:{wrapText:true}});
 const first=table.id(inherited),second=table.id(hidden),parsed=readStyleTable(parseXml(table.toXml()));
 expect(parsed.styles[first].font?.bold).toBe(true);expect(parsed.styles[second].alignment?.wrapText).toBe(true);
});

test('ordinary export rows bypass generic optional-attribute enumeration',async()=>{
 const book=new Workbook();book.addWorksheet('Data').addRows([[1],[2],[3]]);
 const original=Object.hasOwn;let optionalRows=0;
 Object.hasOwn=function(object,key){if(key==='customHeight')optionalRows++;return original(object,key);};
 let bytes;
 try{bytes=await writeWorkbook(book);}finally{Object.hasOwn=original;}
 expect(optionalRows).toBe(0);
 expect((await readWorkbook(bytes)).worksheets[0].getCell('A3').value).toBe(3);
});
