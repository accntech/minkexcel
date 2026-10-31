import { expect, test } from 'bun:test';
import { Workbook } from '../src/model.js';
import { presentationKey } from '../src/template.js';

for (const [label, change] of [
 ['notes', (s:any)=>{ s.getCell('A1').note='Note'; }],
 ['validation', (s:any)=>{ s.getCell('A1').dataValidation={type:'list',formulae:['"Yes,No"']}; }],
 ['hidden rows', (s:any)=>{ s.getRow(1).hidden=true; }],
 ['hidden columns', (s:any)=>{ s.getColumn(1).hidden=true; }],
 ['worksheet properties', (s:any)=>{ s.properties.tabColor={argb:'FFFF0000'}; }],
 ['worksheet state', (s:any)=>{ s.state='hidden'; }],
 ['protection', (s:any)=>{ s.sheetProtection={sheet:true}; }],
 ['conditional formatting', (s:any)=>{ s.addConditionalFormatting({ref:'A1',rules:[{type:'expression',formulae:['1']} ]}); }],
 ['page breaks', (s:any)=>{ s.getRow(1).addPageBreak(); }]
] as const) test(`template fingerprint detects ${label}`,()=>{
 const sheet=new Workbook().addWorksheet('Data'); sheet.addRow(['Data']);
 const before=presentationKey(sheet);change(sheet);expect(presentationKey(sheet)).not.toBe(before);
});
