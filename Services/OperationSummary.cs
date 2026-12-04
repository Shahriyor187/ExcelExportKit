namespace ExportFiles.Services;

/// <summary>Immutable statistics for one successfully published conversion.</summary>
public sealed class OperationSummary
{
    internal OperationSummary(string format, long? selected, long? written, long? empty, SchemaValidationReport report)
    {
        Format = format;
        RowsSelected = selected;
        RowsWritten = written;
        RowsSkippedByEmptyFilter = empty;
        RowsSkippedBySchema = selected.HasValue ? report.SkippedRows : null;
        ValidationMode = report.Mode;
        InvalidCells = report.InvalidCells;
        OmittedWarnings = report.OmittedWarnings;
        Warnings = Array.AsReadOnly(report.Warnings.ToArray());
    }
    /// <summary>Normalized output format.</summary>
    public string Format { get; }
    /// <summary>Selected physical data rows after slicing; null for layout-preserving PDF.</summary>
    public long? RowsSelected { get; }
    /// <summary>Emitted logical data rows excluding headers; null for layout-preserving PDF.</summary>
    public long? RowsWritten { get; }
    /// <summary>Rows discarded by schema validation; null for layout-preserving PDF.</summary>
    public long? RowsSkippedBySchema { get; }
    /// <summary>Rows discarded by the empty-row filter after schema filtering; null for layout-preserving PDF.</summary>
    public long? RowsSkippedByEmptyFilter { get; }
    /// <summary>Validation policy used.</summary>
    public SchemaValidationMode ValidationMode { get; }
    /// <summary>Invalid source cells observed.</summary>
    public long InvalidCells { get; }
    /// <summary>Warnings omitted by the cap.</summary>
    public long OmittedWarnings { get; }
    /// <summary>Read-only bounded snapshot of this operation's warnings.</summary>
    public IReadOnlyList<SchemaWarning> Warnings { get; }
}

// Capture final counts synchronously, independent of asynchronous caller progress delivery.
internal sealed class OperationCapture(IProgress<ExportProgress>? downstream, SchemaValidationReport? report,
    string format, bool layoutPdf) : IProgress<ExportProgress>
{
    private long selected, written, empty;
    internal SchemaValidationReport Report { get; } = SchemaValidationReport.ForOperation(report);
    internal void SelectRow() => selected++;
    internal void SkipEmptyRow() => empty++;
    void IProgress<ExportProgress>.Report(ExportProgress value)
    {
        written = value.RowsWritten;
        downstream?.Report(value);
    }
    internal OperationSummary Snapshot() => layoutPdf
        ? new(format, null, null, null, Report)
        : new(format, selected, written, empty, Report);
}
