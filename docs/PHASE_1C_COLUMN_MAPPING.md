# Phase 1C: column projection

CSV, TSV, JSON, plain table PDF and DOCX use the same selection pipeline. ColumnMappings chooses and orders columns by normalized (blank/duplicate headers are made unique) case-insensitive source header or zero-based index relative to the selected range. Exactly one selector is required per entry; duplicate sources, empty maps, unknown names and case-insensitive output collisions fail. HeaderRowNumber is an optional one-based physical worksheet row within the original range; rows above it are ignored. RowOffset and MaxRows apply after this header. SkipEmptyRows evaluates projected columns. The original range still determines the existing input cell-limit check.

```csharp
var options = new ExcelConversionOptions {
    HeaderRowNumber = 2,
    ColumnMappings = [new(SourceHeader: "Score", OutputHeader: "Points"),
                      new(SourceIndex: 0, OutputHeader: "Student")]
};
await ExcelConverter.ToJsonAsync("input.xlsx", "output.json", options);
```

Styled/print-layout PDF explicitly rejects these options: arbitrary reordering can invalidate merges, pictures, print titles and page breaks. Existing behavior is unchanged when neither option is set. Batch APIs currently retain their existing options surface. Multi-row header detection is a future enhancement.
