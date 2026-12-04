using System.Runtime.CompilerServices;

namespace ExportFiles.Services;

public static partial class ExcelConverter
{
    /// <summary>Projects worksheet rows sequentially, then transforms accepted row snapshots concurrently.
    /// Results and progress are delivered in source order. The input remains caller-owned.</summary>
    public static async IAsyncEnumerable<T> ReadParallelRecordsAsync<T>(Stream input,
        Func<ExcelRecord, CancellationToken, ValueTask<T>> mapper, int maxConcurrency = 4,
        StreamingTableOptions? options = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(mapper);
        if (maxConcurrency is < 1 or > 64) throw new ArgumentOutOfRangeException(nameof(maxConcurrency));
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new StreamingTableOptions();
        var mappings = SnapshotMappings(options.ColumnMappings);
        var report = SchemaValidationReport.ForOperation(options.ValidationReport);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, null, cancellationToken);
        var rows = ReadProjectedRowsAsync(input, options, report, null, mappings, null, cancellationToken);
        await foreach (var result in ExcelParallel.SelectAsync(rows, mapper, maxConcurrency, cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            progress?.RowWritten();
            yield return result;
        }
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Path overload; enumeration owns the workbook file handle.</summary>
    public static async IAsyncEnumerable<T> ReadParallelRecordsAsync<T>(string inputFile,
        Func<ExcelRecord, CancellationToken, ValueTask<T>> mapper, int maxConcurrency = 4,
        StreamingTableOptions? options = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentNullException.ThrowIfNull(mapper);
        if (maxConcurrency is < 1 or > 64) throw new ArgumentOutOfRangeException(nameof(maxConcurrency));
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        await foreach (var result in ReadParallelRecordsAsync(input, mapper, maxConcurrency, options, cancellationToken).ConfigureAwait(false))
            yield return result;
    }
}
