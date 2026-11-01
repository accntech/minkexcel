import { test, expect } from 'bun:test';
import { existsSync } from 'node:fs';

test('I/O benchmarks cover all six exported functions and validate each workload', async () => {
 expect(existsSync(new URL('../benchmarks/api-io.js', import.meta.url))).toBe(true);
 const { makeIoCases } = await import('../benchmarks/api-io.js');
 const cases = await makeIoCases(8);
 const covered = new Set(cases.flatMap(entry => entry.covers));
 for (const name of ['readWorkbook','writeWorkbook','readCsv','writeCsv','readWorkbookRows','writeWorkbookStream'])
  expect(covered.has(name)).toBe(true);
 expect(new Set(cases.map(entry => entry.id)).size).toBe(cases.length);
 for (const entry of cases) {
  const state = await entry.setup();
  await entry.verify(state, await entry.run(state));
 }
});
