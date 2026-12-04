using System.Diagnostics;
using System.Diagnostics.Metrics;

namespace ExportFiles.Services;

/// <summary>Opt-in diagnostics for staged file operations; no network transport is installed.</summary>
public static class ConversionTelemetry
{
    /// <summary>Name of the activity source for diagnostic subscriptions.</summary>
    public const string ActivitySourceName = "ExcelExportKit";
    /// <summary>Name of the meter for diagnostic subscriptions.</summary>
    public const string MeterName = "ExcelExportKit";

    // Keep observer-triggering initialization inside guarded calls.
    private static class Traces
    {
        static Traces() { }
        internal static readonly ActivitySource Source = new(ActivitySourceName);
    }

    private static class Instruments
    {
        static Instruments() { }
        internal static readonly Meter Meter = new(MeterName);
        internal static readonly Counter<long> Operations = Meter.CreateCounter<long>("excelexportkit.file.operations", "{operation}");
        internal static readonly Histogram<double> Duration = Meter.CreateHistogram<double>("excelexportkit.file.duration", "s");
        internal static readonly Counter<long> Bytes = Meter.CreateCounter<long>("excelexportkit.file.bytes", "By");
        internal static readonly Counter<long> Rows = Meter.CreateCounter<long>("excelexportkit.file.rows", "{row}");
        internal static readonly Counter<long> InvalidCells = Meter.CreateCounter<long>("excelexportkit.file.invalid_cells", "{cell}");
    }

    internal static Activity? Start()
    {
        var previous = Activity.Current;
        try { return Traces.Source.StartActivity("excelexportkit.file", ActivityKind.Internal); }
        catch (Exception) { try { Activity.Current = previous; } catch (Exception) { } return null; }
    }

    private static string Format(OperationSummary? summary) => summary?.Format switch
    {
        "csv" => "csv", "tsv" => "tsv", "json" => "json", "html" => "html",
        "pdf" => "pdf", "docx" => "docx", _ => "unknown"
    };

    internal static void End(Activity? activity, long started, string outcome, long? bytes, OperationSummary? summary)
    {
        var tags = new TagList { { "outcome", outcome }, { "format", Format(summary) } };
        double seconds = Stopwatch.GetElapsedTime(started).TotalSeconds;
        try
        {
            if (activity is not null)
            {
                activity.SetTag("outcome", outcome);
                activity.SetTag("format", Format(summary));
                if (bytes.HasValue) activity.SetTag("output.bytes", bytes.Value);
                if (summary is not null)
                {
                    if (summary.RowsWritten is long rows) activity.SetTag("rows.written", rows);
                    activity.SetTag("invalid.cells", summary.InvalidCells);
                }
                if (outcome == "failure") activity.SetStatus(ActivityStatusCode.Error);
                else if (outcome == "success") activity.SetStatus(ActivityStatusCode.Ok);
            }
        }
        catch (Exception) { }
        try { Instruments.Operations.Add(1, tags); } catch (Exception) { }
        try { Instruments.Duration.Record(seconds, tags); } catch (Exception) { }
        if (bytes.HasValue) { try { Instruments.Bytes.Add(bytes.Value, tags); } catch (Exception) { } }
        if (summary is not null)
        {
            if (summary.RowsWritten is long rows) { try { Instruments.Rows.Add(rows, tags); } catch (Exception) { } }
            try { Instruments.InvalidCells.Add(summary.InvalidCells, tags); } catch (Exception) { }
        }
        try { activity?.Dispose(); } catch (Exception) { }
    }
}
