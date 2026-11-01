# Contributing to MinkExcel

Please read and follow the [Code of Conduct](CODE_OF_CONDUCT.md) when
participating in the project. It describes community expectations and how to
report concerns.

The library manifest has no runtime, development or peer dependencies.
Playwright, Istanbul instrumentation and the ExcelJS benchmark
reference are isolated in `tools/package.json`, with their own lockfile. Unit tests use Bun's built-in
runner and Node's built-in compressor/inflater as independent DEFLATE references.

## Commit conventions

Follow the repository's existing commit message format:

```text
type: short description
```

Use a lowercase type and a concise, imperative description, such as
`perf: enable tree-shaking and verify consumer bundles`. Existing types include
`feat`, `perf`, `chore`, `bench`, `ci` and `design`; use `fix` for bug fixes,
`docs` for documentation and `test` for test changes.

Keep each commit focused on one logical change. Separate unrelated changes into
their own commits, and use the commit body when the reason or tradeoffs need
more explanation.

### Verified commits

All commits submitted in a pull request must be signed and show **Verified** on
GitHub. Configure a GPG, SSH or S/MIME signing key using
[GitHub's commit signature verification guide](https://docs.github.com/en/authentication/managing-commit-signature-verification/about-commit-signature-verification).
For GPG or SSH, add the public signing key to your GitHub account and configure
Git to use it.

After configuring your signing key, enable signing for this repository or sign
each commit explicitly:

```sh
git config commit.gpgsign true
git commit -S -m "docs: document contribution requirements"
```

After pushing your branch, check that every commit in the pull request's
**Commits** tab has the **Verified** badge. Recheck after amending or rebasing
commits, since those operations create new commits that also need signatures.
A `Signed-off-by` trailer (`git commit -s`) does not provide a cryptographic
signature and does not satisfy this requirement. See
[GitHub's signing instructions](https://docs.github.com/en/authentication/managing-commit-signature-verification/signing-commits)
for setup and signing details.

## Build and unit tests

Run from the repository root. The build needs Node.js; unit tests and the
browser/benchmark scripts need Bun. The current release workflow uses Node.js 24
and Bun 1.4.0.

```sh
npm run build
bun run test
```

The build uses Node.js builtins to copy plain JavaScript ES modules from `src/`
and maintained TypeScript declarations from `types/` into a clean `dist/`. It requires
no package installation, compiler or bundler. Keep `types/` aligned with changes
to the JavaScript public API; declarations are maintained separately. The build
checks that every source module has a matching declaration file, but it does not
type-check declaration contents or generate them. A successful copy build alone
does not prove the declarations match runtime behavior.
Install optional tools with `bun install --cwd tools --frozen-lockfile --ignore-scripts`
when running browser, interoperability or instrumented coverage checks.
Unit tests and synthetic workbook fixtures live in `tests/`; unit tests can also
run without installing the optional tools.

Run `bun run test:coverage` to inspect unit-test coverage. Tests are grouped by
the public worksheet model, import, export, cancellation, XML and ZIP/DEFLATE
handling. Worksheet import cases exercise both the visitor-based path without
a signal and the cancellable path with a signal. Independent ExcelJS fixtures,
a stored ZIP fixture and Node's zlib help catch reader/writer defects that a
roundtrip through MinkExcel alone could hide.

## Source health checks

With Fallow 3.30.0 available on your PATH, run:

```sh
bun run test:health
```

This runs the unit suite against instrumented temporary copies of `src/` and
`tests/` and their benchmark/package fixtures, then checks `src/` for unused
code, duplication and health findings.
The original source files stay untouched. Istanbul records statement, function
and branch hits against the original source paths in
`build/coverage/coverage-final.json`. The report is generated from scratch;
failing tests stop the health check.

Create a local `fallow.toml` (ignored by Git) to supply this measured coverage
to Fallow's CRAP calculation:

```toml
[health]
coverage = "build/coverage/coverage-final.json"
```

The default complexity, cognitive complexity, function-size and CRAP thresholds
remain unchanged. Run `bun run test:coverage:json` to refresh coverage before
calling `fallow src` directly after source edits. Generated coverage stays out
of Git and the published package. Fallow's historical churn and file-splitting
recommendations are advisory, separate from threshold findings.

## Browser and Web Worker checks

Install Chromium before running the harness:

```sh
bun tools/node_modules/@playwright/test/cli.js install chromium
bun run test:browser
```

`tests/browser.js` builds through a consumer entry and tests compressed import/export,
a Blob roundtrip, scalar values and a module Web Worker. It uses a local server
and Playwright's Chromium. This harness does not verify Firefox or Safari.

## ExcelJS interoperability and integrity

```sh
bun run build
bun run test:interop
bun run test:interop:features
bun run test:interop:io
```

This checks the built package against the pinned ExcelJS version in `tools/`.
Both readers verify text preservation from both writers. Identical malformed
files exercise CRC32, truncated ZIP, reserved XML namespace and DTD handling.
ExcelJS independently verifies report borders, print centering, modifier metadata
and edited synthetic payroll templates with comments, protection and layout.
The command asserts MinkExcel's expected behavior and records the comparison in
`benchmarks/reliability.json`.

Push, pull request and release package workflows run build, unit, tree-shaking,
the basic interoperability/integrity command, browser and packaging checks.
Run `test:interop:features` and `test:interop:io` explicitly for the broader
presentation, CSV and streaming comparisons. The separate documentation workflow
runs the site browser checks. Timing benchmarks run separately because hardware
and runtime load affect results.

## Benchmarks

For coverage of every public runtime API, run `npm run bench:api` and then
`npm run bench:api:node`. See [API benchmark methodology](benchmarks/API.md)
for the coverage inventory, workload units, options and raw result files.
Build before running the benchmark integration tests.

Run on an otherwise idle machine after building. Run commands sequentially;
concurrent benchmarks distort timings. Set `XLSX_BENCH_ITERATIONS` to change the
sample count (default seven for the workload matrix). The recorded comparisons
use seven samples after one warmup for the matrices and template workflows:

```sh
bun run build
XLSX_BENCH_ITERATIONS=7 bun run bench:matrix
XLSX_BENCH_ITERATIONS=7 npm run bench:node
XLSX_BENCH_ITERATIONS=7 bun run bench:template
XLSX_BENCH_ITERATIONS=7 bun run bench:template:node
```

`benchmarks/matrix.js` tests numeric, text and mixed data at 100, 1,000 and
10,000 rows with eight columns. It imports the built ES modules, includes
workbook construction in export timing and feeds identical compressed input to
both readers. Headers include borders, print settings include horizontal centering,
and last-modifier metadata is independent of the creator. Every data cell is verified with both readers outside timings,
including a MinkExcel roundtrip. Node runs the JavaScript benchmark directly;
the command was verified with Node 24.12.0.

Bun writes `benchmarks/matrix.json`; Node writes
`benchmarks/matrix-node.json`. JSON includes raw
timing samples and output sizes. Review runtime, hardware, warmups, sample count
and scope differences with each result. No AbortSignal is supplied. MinkExcel
imports values; ExcelJS also builds a richer presentation model. These checks
do not measure streaming, peak memory or browser speed.

`benchmarks/template.js` measures value-only import, template-preserving import
and the complete import/edit/export payroll workflow at 100, 1,000 and 10,000
employees. It uses the independent synthetic ExcelJS fixture in
`benchmarks/template-fixture.js`. Every edited value and the preserved formatting,
merges, comments, protection and layout are independently checked outside timings.
Results and raw samples are saved to `benchmarks/template.json` on Bun and
`benchmarks/template-node.json` on Node. Template mode retains archive
parts for value editing; it does not expose ExcelJS's full presentation model.

The original mixed report fixture remains available for comparison with the
pre-optimization measurements in `benchmarks/baseline.json`:

```sh
XLSX_BENCH_ITERATIONS=11 bun run bench
```

It updates `benchmarks/results.json`. Keep the
historical baseline unchanged when recording a new result.

## Browser bundle size

Run this from the repository root to check tree-shaking and measure consumer
bundles with Bun's browser ESM bundler and minifier. Gzip uses Node's built-in
compressor defaults:

```sh
bun run build
bun run test:treeshaking
```

`tests/treeshaking.js` copies the built package and its manifest into a temporary
consumer's `node_modules/`. It checks model-only, export-only, import-only,
unused-import and full bundles through the public `minkexcel` entry point,
asserts that unused code is absent and roundtrips values between the separate
model, writer and reader bundles. The temporary files are removed afterward.

Keep module initialization free of externally visible side effects to preserve
the package's `sideEffects: false` declaration. Pure annotations belong only on
local initialization that can safely be omitted when its result is unused.

Record the bundler version and measurement date alongside size claims.
This measures JavaScript, excluding TypeScript declarations and the icon.

## Documentation site

Run `npm run docs:build` to build the static site into `build/docs/`, then
`npm run docs:preview` to serve it at `http://127.0.0.1:4173/minkexcel/`.
No site build dependencies are required. After installing the optional tools
and Chromium, run `npm run test:docs` for navigation, benchmark-data and browser
checks. See [docs/site/README.md](docs/site/README.md) for content editing and the GitHub
Pages workflow.

## Format references

ZIP layout follows the
[PKWARE APPNOTE](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT);
DEFLATE follows [RFC 1951](https://www.rfc-editor.org/rfc/rfc1951).
Export compression uses the
[Compression Standard](https://compression.spec.whatwg.org/#supported-formats).
