import { readdir, readFile, mkdir, rm, copyFile } from 'node:fs/promises';

// Preserve ES modules as separate files so bundlers can remove unused exports.
// Declarations are maintained alongside the JavaScript; no compiler is required.
const root = new URL('../', import.meta.url);
const runtime = await readdir(new URL('src/', root));
const declarations = await readdir(new URL('types/', root));
const files = runtime.filter(name => name.endsWith('.js'));
if (!files.includes('index.js')) throw new Error('Missing JavaScript entry point.');
for (const name of files) {
 if (!declarations.includes(name.replace(/\.js$/, '.d.ts')))
  throw new Error(`Missing declaration file for ${name}.`);
}
const manifest = JSON.parse(await readFile(new URL('package.json', root), 'utf8'));
if (manifest.type !== 'module' || manifest.sideEffects !== false)
 throw new Error('The package must retain tree-shakeable ESM metadata.');
const output = new URL('dist/', root);
await rm(output, { recursive: true, force: true });
await mkdir(output, { recursive: true });
for (const name of files) await copyFile(new URL(`src/${name}`, root), new URL(name, output));
for (const name of declarations.filter(name => name.endsWith('.d.ts')))
 await copyFile(new URL(`types/${name}`, root), new URL(name, output));
console.log(`Built ${files.length} JavaScript modules and ${declarations.length} declaration files → dist`);
