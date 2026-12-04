# ExcelExportKit 2.2.0 — proposed release notes (unreleased)

Proposed additive minor release, subject to compatibility review and explicit approval. The source version remains 2.1.0; never publish the candidate under the already published version.

## What's new

- Staged file conversion, output byte limits, operation summaries, bounded validation warnings, column aliases and typed value conversion.
- Forward-only raw XLSX extraction with disk-backed shared strings, input archive limits, sparse coordinates and streaming CSV/TSV/JSON/HTML conversion.
- Workbook and worksheet inspection, typed records, nested groups and hierarchical JSON.
- Configurable PDF/DOCX layouts, trusted TrueType font registration and standalone HTML reports.
- Explicit schema-bound record mapping and bundled compile-time constructor binder with no Roslyn runtime dependency.
- Custom-format registry, projected providers, staged-file telemetry and ordered bounded parallel extraction.

## Migration

Existing APIs remain available; compatibility is checked against published 2.1.0. The raw reader is a distinct engine: it does not reproduce Excel display formatting, calculate formulas or infer dates from serial numbers. Use buffered conversion for display-oriented reports. Reference-type nullability requires application validation. See [development guide](DEVELOPMENT_GUIDE.md) and [production guidance](PRODUCTION_GUIDE.md). Targets net8.0 and net10.0; deploy on a supported runtime. No whole-library AOT or pixel-perfect Office fidelity claim.

## Evidence

[Stress](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47300321590), [core and installed examples](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47300321707), [cross-package integration](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47300321518), and [release comparison](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47296395954). Three million stress records and six million release-comparison records were processed in the scoped workloads. No 25% review flag in the cited comparison. These are historical results, not evidence of the future versioned commit.

See [final acceptance checklist](PHASE_6H_RELEASE_READINESS.md). No release date, tag or publication is authorized.
