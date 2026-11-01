import { writeFile, readFile } from 'node:fs/promises';
import { execFileSync } from 'node:child_process';
import { cpus } from 'node:os';
import { measureCase } from './api-harness.ts';
import { modelCases } from './api-model.ts';
import { makeIoCases } from './api-io.ts';
import { publicApiInventory, validateCoverage } from './api-inventory.ts';

const iterations = Number(process.env.XLSX_BENCH_ITERATIONS ?? 7);
if (!Number.isInteger(iterations) || iterations < 1) throw new Error('XLSX_BENCH_ITERATIONS must be a positive integer.');
const sizes = (process.env.XLSX_API_BENCH_ROWS ?? '100,1000,10000').split(',').map(Number);
if (!sizes.length || new Set(sizes).size !== sizes.length || sizes.some(n => !Number.isInteger(n) || n < 1 || n > 10000))
 throw new Error('XLSX_API_BENCH_ROWS must contain distinct integers from 1 to 10000.');
const cases = [...modelCases];
for (const size of sizes) cases.push(...await makeIoCases(size));
const inventory = publicApiInventory();
validateCoverage(inventory, cases);
const results = [];
for (const entry of cases) {
 const result = await measureCase(entry, { iterations, warmups: 1 });
 results.push(result);
 console.log(`${entry.id}: ${result.medianMs.toFixed(4)} ms (${entry.operations} workload units)`);
}
const bun = Boolean(process.versions.bun);
const path = new URL(bun ? './api-results.json' : './api-results-node.json', import.meta.url);
const pkg = JSON.parse(await readFile(new URL('../package.json', import.meta.url), 'utf8'));
const report = {
 metadata: { date: new Date().toISOString(), runtime: bun ? `Bun ${process.versions.bun}` : `Node ${process.versions.node}`,
  platform: `${process.platform} ${process.arch}`, cpu: cpus()[0]?.model, version: pkg.version,
  commit: execFileSync('git',['rev-parse','HEAD'],{encoding:'utf8'}).trim(),
  dirty: Boolean(execFileSync('git',['status','--porcelain'],{encoding:'utf8'}).trim()),
  iterations, warmups: 1, sizes, timing: 'run only; fresh setup and verification outside timing; serial execution',
  units: 'nsPerOperation is per declared workload unit, not per covered member; grouped cases cannot isolate individual member costs',
  scope: 'runtime exports and public class members; overloads grouped, types erased; no timing thresholds or ExcelJS comparison' },
 coverage: { members: inventory.length, cases: cases.length, inventory }, results
};
await writeFile(path, JSON.stringify(report,null,2)+'\n');
console.log(`Verified ${inventory.length} public API entries in ${cases.length} cases. Saved ${path.pathname}`);
