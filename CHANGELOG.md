# Changelog

## [0.4.1]

### Added

- Use `readWorkbook(bytes, { validationMetadata: true })` to retain worksheet number formats, the original numeric date serials, and BIFF8 formula markers for import validation.
- Select worksheets by exact name or zero-based index with `sheetSelection`.

## [0.4.0] — 2026-12-11

### Added

- Import Excel 97–2003 (`.xls`, BIFF8) worksheet values through `readWorkbook`. Formula cells import as cached values. Save the imported data as `.xlsx` with `writeWorkbook`.

## [0.3.1] — 2026-11-01

### Fixed

- Preserve mixed plain text and rich text when importing shared strings and inline strings.
- Recognize regional built-in Excel date formats when importing workbooks, including streaming imports.

### Changed

- Expanded API guides, documentation examples and published benchmark coverage.
- Updated the package icon.

## [0.3.0] — 2026-11-01

### Changed

- Migrated the runtime, tests, benchmarks and coverage tooling to native JavaScript ES modules.
- Replaced TypeScript compilation with a Node.js build that copies separate ES modules and maintained declarations to `dist/`. Building the package requires no installed tooling.
- Preserved the public API, TypeScript consumer declarations, zero runtime dependencies and `sideEffects: false` tree-shaking metadata. Declarations now live in `types/` and must be maintained alongside JavaScript changes.
- Updated documentation examples, source links, API inventory discovery and CI paths for JavaScript.
- Verify the release tag matches the package version before staging on npm.
- Build before tests in the release workflow so tests importing the built package also work on a fresh checkout.

### Performance

- Ordinary worksheet rows bypass generic optional-attribute serialization. Rows with heights, styles, visibility or outline metadata retain the existing serialization path.
- XML escaping skips replacement for strings without escapable characters.
- ZIP CRC32 processes four bytes per iteration, with scalar handling for remaining bytes and sliced views.
- Controlled alternating comparisons of prebuilt 10,000-row workbooks measured 24–27% lower write times on Node.js 24.12.0 and 24–26% lower times on Bun 1.4.0. Full export benchmarks including workbook construction measured 17–21% lower Node times and 23–26% lower Bun times against the preceding JavaScript runs. These are local Apple M4 Pro measurements, not universal guarantees.
- Archive contents remained identical in controlled comparisons. Node compressed output also matched; Bun compression can vary, so decompressed parts were compared when compressed bytes differed.
- The CRC lookup table grows from 1 KiB to 4 KiB. The full minified bundle measures 136,469 bytes and 43,653 bytes gzipped, an increase of 177 gzip bytes. Unused-import output remains 32 bytes in the Bun consumer test.

### Validation

- 417 unit tests pass, including independent CRC reference checks and export fast-path regression checks.
- Feature/presentation, CSV and streaming interoperability, browser/Web Worker, tree-shaking, documentation and code-health checks pass.
- Refreshed the ExcelJS comparison, template workflow and 144 public API benchmark workloads on Bun and Node. Performance gains come from algorithm changes; converting TypeScript source to JavaScript alone did not accelerate the runtime.
- Benchmark JSON retains the package version and Git state at measurement time; those runs preceded the 0.3.0 version bump.

See [benchmark methodology](benchmarks/API.md), [controlled Node samples](benchmarks/export-js-optimization-node.json), [controlled Bun samples](benchmarks/export-js-optimization-bun.json) and [before/after validation](benchmarks/export-js-optimization.json).

[0.4.1]: https://github.com/accntech/minkexcel/compare/v0.4.0...v0.4.1
[0.4.0]: https://github.com/accntech/minkexcel/compare/v0.3.1...v0.4.0
[0.3.1]: https://github.com/accntech/minkexcel/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/accntech/minkexcel/compare/v0.2.0...v0.3.0
