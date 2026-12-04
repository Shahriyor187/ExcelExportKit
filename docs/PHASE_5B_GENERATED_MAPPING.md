# Phase 5B — generated Excel record binding (unreleased)

Reference ExcelExportKit normally and add the optional non-packable compiler project as an analyzer with OutputItemType="Analyzer" ReferenceOutputAssembly="false". Roslyn 4.8 is build-only. This describes the historical Phase 5 project-reference workflow; Phase 6E bundles the analyzer within the existing candidate NuGet package. See [installed analyzer acceptance](PHASE_6E_ANALYZER.md).

    [GenerateExcelRecordMap]
    public partial class Student
    {
        public int Id { get; }
        [ExcelRecordConstructor]
        public Student([ExcelMapColumn("Id")] int id) => Id = id;
    }

    await foreach (var student in ExcelConverter.ReadBoundRecordsAsync("students.xlsx", Student.BindExcelRecord))
    { /* use student */ }

The generated static binder resolves explicitly named projected columns once, including empty row windows. A single marked constructor is required; all parameters need unique names. Int32 and nullable Int32 use checked native integral conversion; all other arguments use existing exact Get<T> semantics (reference-type nullability is not enforced at runtime). Additional conversions can be supplied through existing projection converters. No reflection, automatic constructor discovery, fallback defaults, implicit date parsing or recursive object construction. Only top-level non-generic partial non-abstract classes/records/structs supported. EEX001–EEX003 report unsupported models, constructors and parameters. Ordinary C# compiler rules (including required members) still apply. Positive compiler integration tests on both frameworks; negative compile fixtures and installed analyzer distribution checks subsequently passed in Phase 6E. No runtime dependency changes or package release.
