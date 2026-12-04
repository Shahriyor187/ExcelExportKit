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
    /// <summary>Ordered names of fields in this record.</summary>
    public IReadOnlyList<string> Headers { get; }
    /// <summary>Values in the same order as the headers.</summary>
    public IReadOnlyList<object?> Values { get; }
    /// <summary>Gets a field by its zero-based ordinal.</summary>
    public object? this[int index] => values[index];
    /// <summary>Gets a field by its header name.</summary>
    public object? this[string name] => values[Find(name)];
    /// <summary>Exact type access, with no implicit conversion or culture inference.</summary>
    public T Get<T>(string name) => Get<T>(Find(name));
    /// <summary>Gets a field at the specified ordinal as the requested type.</summary>
    public T Get<T>(int index)
    {
        var value = values[index];
        if (value is T typed) return typed;
        if (value is null && default(T) is null) return default!;
        throw new InvalidDataException($"Unexpected value type at row {RowNumber}, column '{headers[index]}'.");
    }
    /// <summary>Explicit checked conversion of a native integral Excel number to Int32.</summary>
    public int GetInt32(string name) => GetInt32(Find(name));

    /// <summary>Checked integral conversion at a zero-based projected column ordinal.</summary>
    public int GetInt32(int index)
    {
        if (values[index] is int i) return i;
        if (values[index] is double d && double.IsFinite(d) && d == Math.Truncate(d) &&
            d >= int.MinValue && d <= int.MaxValue) return (int)d;
        throw new InvalidDataException($"Expected an integral Int32 at row {RowNumber}, column '{headers[index]}'.");
    }
    /// <summary>Returns the projected fields under a dot-delimited prefix, stripping that prefix.
    /// Names are matched case-insensitively. No automatic object construction or recursive traversal.</summary>
    public ExcelRecord Group(string prefix)
    {
        if (!TryGroup(prefix, out var group))
            throw new KeyNotFoundException($"Unknown projected group '{prefix}'.");
        return group!;
    }

    /// <summary>Returns false if no projected columns belong to the prefix. An all-null group still exists.</summary>
    public bool TryGroup(string prefix, out ExcelRecord? group)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(prefix);
        if (prefix.Length > 1024 || prefix.Split('.').Length > 16 ||
            prefix.Split('.').Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("Group prefixes require 1..16 nonempty segments and at most 1024 characters.", nameof(prefix));
        string marker = prefix + ".";
        var names = new List<string>();
        var selected = new List<object?>();
        for (int i = 0; i < headers.Length; i++)
        {
            if (!headers[i].StartsWith(marker, StringComparison.OrdinalIgnoreCase)) continue;
            string name = headers[i][marker.Length..];
            if (string.IsNullOrWhiteSpace(name)) continue;
            names.Add(name);
            selected.Add(values[i]);
        }
        group = names.Count == 0 ? null : new ExcelRecord(RowNumber, names.ToArray(), selected.ToArray());
        return group is not null;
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
