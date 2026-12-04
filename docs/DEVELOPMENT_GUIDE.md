# ExcelExportKit development guide (unreleased)

Published NuGet v2.1.0 remains the stable version. This guide describes the unreleased development candidate. Both .NET 8 and .NET 10 are supported; the examples use C# 12 or later. The source version is unchanged; test the locally packed candidate before release.

## Select the right engine

| Goal | Candidate API | Boundary |
| --- | --- | --- |
| Convert with Excel display formatting | ConvertFileAsync / ToCSVAsync / ToJsonAsync | ClosedXML buffered workbook |
| Large raw worksheet extraction | ReadRowsStreamingAsync | Sparse physical coordinates, raw values |
| Streaming CSV/TSV/JSON/HTML | ConvertStreamingFileAsync | Bounded shared strings, explicit header row |
| Inspect workbook and cell kinds | InspectWorkbookAsync / InspectWorksheetAsync | Bounded inspection, not complete validation |
| Extract typed rows | ReadRecordsAsync / ReadBoundRecordsAsync | Explicit schema-bound selectors |
| Generated constructor binder | BindExcelRecord | Exact native types, checked Int32 conversion |
| Nested JSON | JsonNestDottedNames / ColumnMappings | Explicit dotted aliases, reject path conflicts |
| PDF and DOCX | ConvertFileAsync with PdfReportLayout / WordReportLayout | Buffered renderer; not exact Office fidelity |
| Custom formats | ExcelFormatRegistry / projected providers | Trusted in-process code |
| Telemetry | ConversionTelemetry | Staged file boundary |
| Parallel extraction | ReadParallelRecordsAsync / ExcelParallel.SelectAsync | Ordered, bounded in-flight records |

Raw streaming does not apply Excel display formats or convert serial dates automatically. Formula cells are rejected by default; opt-in uses cached values, not calculation. Physical header row and column bounds are explicit. Table extraction fills interior gaps but does not synthesize trailing rows. The buffered engine remains suitable for display-oriented exports. For large worksheets, cap compressed and expanded archive size, entry count, physical and logical cells, shared-string count/length/store bytes, and output bytes.

## Runnable example

[Program.cs.txt](../examples/DevelopmentPreview/Program.cs.txt) creates a synthetic XLSX fixture and exercises generated binding, schema filtering, nested JSON, staged conversion and HTML. It verifies record contents and temporary-directory cleanup. Run from the repository root with Bash and .NET 8/10 SDKs:

```bash
dotnet pack ExcelExportKit.csproj -c Release -o artifacts
bash .github/scripts/test-local-package.sh
```

Use a fresh artifacts folder. The script installs the exact local candidate, executes both the original consumer and the example on each framework, and checks negative compiler diagnostics. The bundled analyzer needs a compatible Roslyn 4.8 or newer compiler. Generated binding does not prove full-library trimming or AOT compatibility; see [scoped AOT assessment](PHASE_5C_AOT_ASSESSMENT.md).

## Production integration and migration

Existing v2.1 APIs remain supported. Prefer safe-file conversion for replacing files. Direct stream output may be partial on failure. Use private application-owned paths, reject untrusted filenames, preserve input/output separation, enforce authorization and quotas, and isolate hostile parsing in a least-privilege process. Limits do not constitute a sandbox or bound every allocation. Staged output byte caps do not bound PDF/DOCX scratch files. Cancellation is cooperative; await completion before publishing. Use trusted fonts and templates, keep formula protection enabled for CSV/TSV, and avoid logging sensitive cell contents. Reference-type nullability is not enforced by generated binders; validate nulls explicitly. For parallel work, callbacks must be cooperative, trusted and not retain mutable input. See [production guide](PRODUCTION_GUIDE.md).

## Reference and acceptance

- [Mapping](PHASE_1C_COLUMN_MAPPING.md), [schema policies](PHASE_1F_VALIDATION_MODES.md), [summaries](PHASE_1G_OPERATION_SUMMARIES.md), [raw reader](PHASE_2C_STREAMING_READER.md), [shared strings](PHASE_2D_SHARED_STRINGS.md), [streaming conversion](PHASE_2E_STREAMING_CONVERSION.md).
- [Typed records](PHASE_3C_TYPED_RECORDS.md), [nested groups](PHASE_3D_NESTED_RECORDS.md), [nested JSON](PHASE_3E_JSON_SHAPING.md), [inspection](PHASE_3F_INSPECTION.md).
- [PDF](PHASE_4C_PDF_LAYOUT.md), [DOCX](PHASE_4D_WORD_LAYOUT.md), [fonts](PHASE_4E_REPORT_FONTS.md), [HTML](PHASE_4F_HTML.md), [rendering](PHASE_4G_RENDERING.md).
- [Explicit](PHASE_5A_EXPLICIT_MAPPING.md) and [generated binding](PHASE_5B_GENERATED_MAPPING.md), [registry](PHASE_5D_FORMAT_REGISTRY.md), [projected providers](PHASE_5E_PROJECTED_PROVIDERS.md), [telemetry](PHASE_5F_TELEMETRY.md), [parallel processing](PHASE_5G_PARALLEL.md).
- [Stress](PHASE_6A_STRESS.md), [fuzz](PHASE_6B_FUZZ.md), [security](PHASE_6C_SECURITY.md), [cross-package integration](PHASE_6D_INTEGRATION.md), [analyzer packaging](PHASE_6E_ANALYZER.md), [release comparison](PHASE_6F_REGRESSION.md).

Verified [release comparison run 47296395954](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47296395954) measured the same buffered conversion APIs against published v2.1.0 on 100,000-row workbooks. Median time changes ranged from -5.12% to +3.04%, managed allocation changes from -0.01% to +0.54%, peak working set from -1.50% to +2.58%; no 25% review flag. These figures are workload-specific, not a universal speed claim. New raw streaming APIs are evaluated separately; see [Phase 2 benchmarks](PHASE_2G_BENCHMARKS.md).
