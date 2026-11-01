import assert from 'node:assert/strict';
import {pathToFileURL} from 'node:url';
import {resolve} from 'node:path';
import {writeFile} from 'node:fs/promises';
import {cpus} from 'node:os';
import * as after from '../src/index.js';
import {ZipArchive} from '../src/zip.js';
const limits={fileBytes:50e6,entries:1000,entryBytes:50e6,totalBytes:100e6,compressionRatio:10000};
async function parts(bytes){const archive=new ZipArchive(bytes,limits),result=new Map();for(const name of archive.names())result.set(name,await archive.read(name));return result;}
// Supply a snapshot of the pre-optimization JavaScript src directory.
if(!process.argv[2])throw new Error('Usage: node benchmarks/export-js-optimization.js /path/to/baseline/src');
const before=await import(pathToFileURL(resolve(process.argv[2],'index.js')).href);
const count=10000,iterations=11,date=new Date('2026-01-01T00:00:00Z');
function fixture(api,kind){
 const book=new api.Workbook();book.created=book.modified=date;book.creator='Controlled export';
 const sheet=book.addWorksheet('Data',{views:[{state:'frozen',ySplit:1}]});
 sheet.columns=Array.from({length:8},()=>({width:20}));sheet.addRow(['a','b','c','d','e','f','g','h']).font={bold:true};
 for(let row=1;row<=count;row++)sheet.addRow(kind==='numeric'?[row,row/10,-row,0,row%100,row*2,row/3,row%2]:kind==='text'?[String(row).padStart(9,'0'),`Item ${row%200}`,'α & <Co> 🧾','=1+1','literal_text','  spaces  ',`line\n${row}`,'"quoted"']:[String(row).padStart(9,'0'),`Item ${row}`,date,row%2===0,row/10,{formula:`E${row+1}*2`,result:row/5},null,{error:'#N/A'}]);
 if(kind==='numeric')sheet.getColumn(2).numFmt='#,##0.00';
 if(kind==='mixed')sheet.getColumn(3).numFmt='yyyy-mm-dd';
 return book;
}
const median=a=>[...a].sort((a,b)=>a-b)[Math.floor(a.length/2)];
const results=[];
for(const kind of ['numeric','text','mixed']){
 const books={before:fixture(before,kind),after:fixture(after,kind)},apis={before,after};
 const samples={before:[],after:[]};let reference,referenceParts,compressedIdentical=true;
 for(let index=-2;index<iterations;index++){
  for(const key of index%2===0?['before','after']:['after','before']){
   const start=performance.now();const bytes=await apis[key].writeWorkbook(books[key]);const ms=performance.now()-start;
   if(reference){
    if(!Buffer.from(bytes).equals(Buffer.from(reference))){compressedIdentical=false;assert.deepEqual(await parts(bytes),referenceParts,`${kind} changed archive contents`);}
   }else {reference=bytes;referenceParts=await parts(bytes);}
   if(index>=0)samples[key].push(ms);
  }
 }
 const beforeMs=median(samples.before),afterMs=median(samples.after);
 results.push({workload:kind,rows:count,beforeMs,afterMs,reductionPercent:(1-afterMs/beforeMs)*100,bytes:reference.length,compressedIdentical,archiveContentsIdentical:true,samples});
 console.log(kind,beforeMs.toFixed(2),afterMs.toFixed(2),results.at(-1).reductionPercent.toFixed(1)+'%');
}
const report={metadata:{date:new Date().toISOString(),runtime:process.versions.bun?`Bun ${process.versions.bun}`:`Node ${process.versions.node}`,cpu:cpus()[0]?.model,iterations,warmups:2,order:'alternating',scope:'write only; prebuilt equivalent fixtures; output bytes compared; when platform compression varies, every decompressed archive part compared outside timing',baseline:'JavaScript migration before export optimization'},results};
await writeFile(new URL(process.versions.bun?'./export-js-optimization-bun.json':'./export-js-optimization-node.json',import.meta.url),JSON.stringify(report,null,2)+'\n');
