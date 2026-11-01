/** Setup and correctness checks are outside every timed interval. */
export type ApiCase = {
 id: string; covers: string[]; operations: number;
 setup: () => any | Promise<any>;
 run: (state: any) => any | Promise<any>;
 verify: (state: any, result: any) => void | Promise<void>;
};
export async function measureCase(entry: ApiCase, options: {
 iterations: number; warmups: number; clock?: () => number;
}) {
 const { iterations, warmups, clock = () => performance.now() } = options;
 if (!Number.isInteger(iterations) || iterations < 1 || !Number.isInteger(warmups) || warmups < 0)
  throw new Error('Iterations must be positive and warmups nonnegative integers.');
 if (!Number.isInteger(entry.operations) || entry.operations < 1) throw new Error('Operations must be a positive integer.');
 const samplesMs: number[] = [];
 for (let index = -warmups; index < iterations; index++) {
  const state = await entry.setup();
  const start = clock();
  const pending = entry.run(state);
  const result = pending && typeof pending.then === 'function' ? await pending : pending;
  const elapsed = clock() - start;
  await entry.verify(state, result);
  if (index >= 0) samplesMs.push(elapsed);
 }
 const sorted = [...samplesMs].sort((a, b) => a - b);
 const middle = Math.floor(sorted.length / 2);
 const medianMs = sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
 return { id: entry.id, covers: entry.covers, operations: entry.operations, samplesMs, medianMs,
  nsPerOperation: medianMs * 1e6 / entry.operations };
}
