import {test,expect} from 'bun:test';
import {xml,excelText} from '../src/xml.js';

test('safe XML strings avoid replacement allocation in export hot paths',()=>{
 const original=String.prototype.replace;let replacements=0;
 String.prototype.replace=function(...args){replacements++;return original.apply(this,args);};
 try{expect(xml('AAA10000')).toBe('AAA10000');expect(xml(12345)).toBe('12345');expect(replacements).toBe(0);}
 finally{String.prototype.replace=original;}
});
test('escaping still handles every entity and Excel escape sequence',()=>{
 expect(xml('&<>"\'')).toBe('&amp;&lt;&gt;&quot;&apos;');
 expect(excelText('_x0041_\r&')).toBe('_x005F_x0041__x000D_&amp;');
});
