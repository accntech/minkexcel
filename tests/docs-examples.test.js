import {test,expect} from 'bun:test';
import {readFileSync} from 'node:fs';
const readme=readFileSync(new URL('../README.md',import.meta.url),'utf8');
function snippet(heading){return readme.split(`### ${heading}\n`)[1].match(/```js\n([\s\S]*?)```/)[1].replaceAll('from "minkexcel"',`from "${new URL('../src/index.js',import.meta.url).href}"`);}
async function execute(code){return import('data:text/javascript;base64,'+Buffer.from(code).toString('base64'));}
test('documented table and name example creates committed rows',async()=>{
 const result=await execute(snippet('Tables, names and model edits')+'\nexport {sheet,book};');
 expect(result.sheet.getCell('A3').value).toBe('00456');expect(result.book.definedNames.getRanges('ProductSku').ranges).toHaveLength(1);
});
test('documented CSV example maps actual newline-separated records',async()=>{
 const result=await execute(snippet('CSV import and export')+'\nexport {sheet,csv};');
 expect(result.sheet.getCell('A1').value).toBe('00123');expect(result.sheet.getCell('B1').value).toBe(12.5);expect(result.csv).toBe('\ufeff00123;12.5');
});
test('documented streaming example produces a readable archive',async()=>{
 const result=await execute(snippet('Incremental XLSX rows')+'\nexport {file};');
 const {readWorkbookRows}=await import('../src/index.js');const rows=[];
 for await(const row of readWorkbookRows(result.file))rows.push(row.values);
 expect(rows).toEqual([['SKU','Price'],['00123',12.5]]);
});
