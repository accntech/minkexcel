import { test, expect } from 'bun:test';
import { readdir, readFile, mkdtemp, cp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

test('runtime source is native JavaScript and builds without installed tooling', async () => {
 const root = new URL('../', import.meta.url);
 const sources = await readdir(new URL('src/', root));
 expect(sources.some(name => name.endsWith('.ts'))).toBe(false);
 expect(sources).toContain('index.js');
 const directory = await mkdtemp(join(tmpdir(), 'minkexcel-js-build-'));
 try {
  for (const name of ['src','types','scripts','package.json']) await cp(new URL(name, root), join(directory,name), {recursive:true});
  const child = Bun.spawn(['node','scripts/build.mjs'],{cwd:directory,stdout:'pipe',stderr:'pipe'});
  const error = await new Response(child.stderr).text();
  expect(await child.exited, error).toBe(0);
  expect(await readFile(join(directory,'dist/index.js'),'utf8')).toContain('Workbook');
  expect(await readFile(join(directory,'dist/index.d.ts'),'utf8')).toContain('Workbook');
  const { Workbook, writeWorkbook, readWorkbook } = await import(join(directory,'dist/index.js'));
  const book = new Workbook(); book.addWorksheet('Data').addRow(['plain JS', 42]);
  const reopened = await readWorkbook(await writeWorkbook(book));
  expect(reopened.worksheets[0].getCell('B1').value).toBe(42);
 } finally { await rm(directory,{recursive:true,force:true}); }
});
