using System.Runtime.CompilerServices;

namespace ExportFiles.Services;

/// <summary>Immutable projected row container. Custom converter values may themselves be mutable.</summary>
public sealed class ExcelRecord
{
    private readonly object?[] values;
    private readonly string[] headers;
    internal ExcelRecord(long rowNumber, string[] headers, object?[] values)
    {
        RowNumber = rowNumber;
        this.headers = headers;
        this.values = values;
        Values = Array.AsReadOnly(values);
        Headers = Array.AsReadOnly(headers);
    }
    /// <summary>One-based physical source row number.</summary>
    public long RowNumber { get; }
    public IReadOnlyList<string> Headers { get; }
    public IReadOnlyList<object?> Values { get; }
    public object? this[int index] => values[index];
    public object? this[string name] => values[Find(name)];
    /// <summary>Exact type access, with no implicit conversion or culture inference.</summary>
    public T Get<T>(string name) => Get<T>(Find(name));
    public T Get<T>(int index)
    {
        var value = values[index];
        if (value is T typed) return typed;
        if (value is null && default(T) is null) return default!;
        throw new InvalidDataException($"Unexpected value type at row {RowNumber}, column '{headers[index]}'.");
    }
    /// <summary>Explicit checked conversion of a native integral Excel number to Int32.</summary>
    public int GetInt32(string name)
    {
        int index = Find(name);
        if (values[index] is int i) return i;
        if (values[index] is double d && double.IsFinite(d) && d == Math.Truncate(d) &&
            d >= int.MinValue && d <= int.MaxValue) return (int)d;
        throw new InvalidDataException($"Expected an integral Int32 at row {RowNumber}, column '{headers[index]}'.");
    }
    private int Find(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        for (int i = 0; i < headers.Length; i++)
            if (string.Equals(headers[i], name, StringComparison.OrdinalIgnoreCase)) return i;
        throw new KeyNotFoundException($"Unknown projected column '{name}'.");
    }
}

public static partial class ExcelConverter
{
    /// <summary>Streams strongly typed records using a caller-supplied mapping delegate.
    /// Uses the raw-value table pipeline; the caller owns the input stream.</summary>
    public static async IAsyncEnumerable<T> ReadRecordsAsync<T>(Stream input, Func<ExcelRecord, T> mapper,
        StreamingTableOptions? options = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(mapper);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new StreamingTableOptions();
        var mappings = SnapshotMappings(options.ColumnMappings);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, null, cancellationToken);
        await foreach (var row in ReadProjectedRowsAsync(input, options, options.ValidationReport, null,
            mappings, null, cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var result = mapper(row);
            cancellationToken.ThrowIfCancellationRequested();
            progress?.RowWritten();
            yield return result;
        }
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Streams strongly typed records from a path. Enumeration owns the file handle.</summary>
    public static async IAsyncEnumerable<T> ReadRecordsAsync<T>(string inputFile, Func<ExcelRecord, T> mapper,
        StreamingTableOptions? options = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentNullException.ThrowIfNull(mapper);
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        await foreach (var record in ReadRecordsAsync(input, mapper, options, cancellationToken).ConfigureAwait(false))
            yield return record;
    }
}
