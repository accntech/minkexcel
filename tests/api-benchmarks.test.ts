import { describe, expect, test } from 'bun:test';
import { measureCase } from '../benchmarks/api-harness.ts';
import { publicApiInventory, validateCoverage } from '../benchmarks/api-inventory.ts';
import { modelCases } from '../benchmarks/api-model.ts';
import { makeIoCases } from '../benchmarks/api-io.ts';

describe('public API benchmark harness', () => {
	test('uses fresh fixtures and verifies every warmup and measured result outside timing', async () => {
		const events: string[] = [];
		let fixtures = 0;
		const times = [0, 99, 100, 104, 200, 202];
		const result = await measureCase({
			id: 'fixture', covers: ['Fixture.run'], operations: 2,
			setup: () => { events.push('setup'); return { id: ++fixtures, value: 0 }; },
			run: state => { events.push('run'); return ++state.value; },
			verify: (state, value) => { events.push('verify'); expect(state.value).toBe(1); expect(value).toBe(1); }
		}, { warmups: 1, iterations: 2, clock: () => { events.push('clock'); return times.shift()!; } });
		expect(fixtures).toBe(3);
		expect(events).toEqual(Array(3).fill(['setup', 'clock', 'run', 'clock', 'verify']).flat());
		expect(result.samplesMs).toEqual([4, 2]);
		expect(result.medianMs).toBe(3);
		expect(result.nsPerOperation).toBe(1_500_000);
	});

	test('awaits asynchronous work and propagates failed correctness checks', async () => {
		await expect(measureCase({ id: 'async', covers: ['read'], operations: 1,
			setup: async () => ({ finished: false }),
			run: async state => { await Promise.resolve(); state.finished = true; return 7; },
			verify: (state, result) => { expect(state.finished).toBe(true); expect(result).toBe(7); throw new Error('bad fixture'); }
		}, { warmups: 0, iterations: 1 })).rejects.toThrow('bad fixture');
	});

	test('rejects invalid sample and operation counts', async () => {
		const item = { id: 'invalid', covers: ['run'], operations: 1, setup() {}, run() {}, verify() {} };
		for (const iterations of [0, -1, 1.5, NaN])
			await expect(measureCase(item, { warmups: 0, iterations })).rejects.toThrow();
		await expect(measureCase({ ...item, operations: 0 }, { warmups: 0, iterations: 1 })).rejects.toThrow();
	});
});

describe('public API benchmark coverage', () => {
	test('detects missing members, unknown claims and duplicate case IDs', () => {
		expect(() => validateCoverage(['A.run', 'A.value'], [{ id: 'run', covers: ['A.run'] }])).toThrow('A.value');
		expect(() => validateCoverage(['A.run'], [{ id: 'run', covers: ['A.run', 'Private.helper'] }])).toThrow('Private.helper');
		expect(() => validateCoverage(['A.run'], [{ id: 'same', covers: ['A.run'] }, { id: 'same', covers: ['A.run'] }])).toThrow('same');
		expect(() => validateCoverage(['A.run'], [{ id: 'one', covers: ['A.run'] }, { id: 'two', covers: ['A.run'] }])).not.toThrow();
	});

	test('discovers public constructors, optional fields and inherited style members', () => {
		const inventory = publicApiInventory();
		for (const name of ['Workbook.constructor', 'Workbook.theme', 'Cell.note', 'Row.font', 'Column.protection', 'Table.commit', 'XlsxLimitError.constructor', 'readWorkbookRows'])
			expect(inventory).toContain(name);
		for (const name of ['Styled.font', 'Cell.fullAddress', 'Workbook.nextSheetId', 'parseAddress', 'protectionHash'])
			expect(inventory).not.toContain(name);
	});
});


test('every public runtime API has an executable benchmark with passing result checks', async () => {
	const cases = [...modelCases, ...await makeIoCases(8)];
	validateCoverage(publicApiInventory(), cases);
	for (const item of cases) {
		try { await measureCase(item, { warmups: 0, iterations: 1 }); }
		catch (cause) { throw new Error(`Benchmark correctness failed: ${item.id}`, { cause }); }
	}
});
