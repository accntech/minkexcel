# Public API benchmarks

Run from the repository root, sequentially on an idle machine:

```sh
npm run bench:api
npm run bench:api:node
```

Both commands build the package first. They require the existing TypeScript developer tooling in `tools`; the benchmark itself uses only the built package and runtime builtins. No ExcelJS installation is needed for this suite. Bun writes `api-results.json`, Node writes `api-results-node.json`.

The suite covers 174 public runtime entries in 144 workloads: 63 model cases and 27 I/O cases at each of 100, 1,000 and 10,000 rows. Entries include exported functions, constructors, fields, accessors and inherited style members of public classes. Get/set pairs and method overloads share an inventory entry; representative overloads are exercised. Type aliases/interfaces are erased at runtime and have no independent timing. Native `Error` members are excluded. This is API coverage, not exhaustive combinations of every option or feature.

`api-inventory.ts` discovers exported API names from source and rejects missing coverage, unknown claims and duplicate workload IDs before execution. The inventory was independently cross-checked against the TypeScript compiler AST when introduced. Update the scanner if the declaration syntax changes substantially. Every case checks results outside its timed interval, including warmups. The integration test executes every case at a small I/O size and fails if coverage is incomplete.

Each sample has fresh setup, a timed `run`, and untimed verification. Fixtures and compressed input archives are prepared outside timing. Some immutable input fixtures are reused; mutation cases create fresh state. The runner uses one warmup and seven measured samples by default, reports the median, and preserves samples in execution order. Async I/O includes full completion; streamed reads are exhausted to validate CRCs. Stream writes include collecting chunks into one output buffer. Model cases batch cheap operations or group related configuration assignments; their cost includes loop/allocation overhead. `operations` counts declared workload units, so `nsPerOperation` is **not an isolated cost for each covered member**. Individual field reads can fall below useful timer resolution.

I/O includes values/template/presentation XLSX reads, ordinary and template-edit writes, string/byte CSV reads, CSV mapping/options, sync/async streaming producers, and stored/deflated streaming reads through bytes, Blob and random-access sources. Cancellation and limit rejection have separate one-call cases. Protection deliberately uses 100 SHA-512 spins, not the default 100,000; its case name records that parameter.

Configure runs with `XLSX_BENCH_ITERATIONS=11` and/or `XLSX_API_BENCH_ROWS=100,1000`. Row sizes must be distinct positive integers up to 10,000. The small correctness suite runs after building:

```sh
npm run build
bun test tests/api-benchmarks.test.ts tests/api-io-benchmarks.test.ts
```

JSON records package version, commit, dirty state, runtime, CPU, platform, workload sizes and raw samples. These are local measurements, with no timing thresholds, memory measurements or ExcelJS comparisons. The existing matrix and template suites retain their separate comparison scopes. A dirty state is expected when recording results before committing the suite.
