using System.Runtime.CompilerServices;

namespace ExportFiles.Services;

/// <summary>Immutable projected column schema for a single worksheet enumeration.</summary>
public sealed class ExcelRecordSchema
{
    private readonly Dictionary<string, int> ordinals;
    /// <summary>Ordered headers in this record schema.</summary>
    public IReadOnlyList<string> Headers { get; }

    internal ExcelRecordSchema(string[] headers)
    {
        Headers = Array.AsReadOnly((string[])headers.Clone());
        ordinals = new Dictionary<string, int>(headers.Length, StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < headers.Length; i++)
            ordinals.Add(headers[i], i);
    }

    /// <summary>Resolves a projected header once to a zero-based ordinal.</summary>
    public int GetOrdinal(string name)
    {
        if (TryGetOrdinal(name, out int ordinal)) return ordinal;
        throw new KeyNotFoundException($"Unknown projected column '{name}'.");
    }

    /// <summary>Looks up the zero-based ordinal of a header.</summary>
    public bool TryGetOrdinal(string name, out int ordinal)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (ordinals.TryGetValue(name, out ordinal)) return true;
        ordinal = -1;
        return false;
    }
}

public static partial class ExcelConverter
{
    /// <summary>Binds a mapper once against the projected header, including empty row windows.</summary>
    public static async IAsyncEnumerable<T> ReadBoundRecordsAsync<T>(Stream input,
        Func<ExcelRecordSchema, Func<ExcelRecord, T>> bind,
        StreamingTableOptions? options = null,
        [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(bind);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new StreamingTableOptions();
        var mappings = SnapshotMappings(options.ColumnMappings);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, null, cancellationToken);
        Func<ExcelRecord, T>? mapper = null;
        await foreach (var row in ReadProjectedRowsAsync(input, options, options.ValidationReport, null,
            mappings, headers =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                mapper = bind(new ExcelRecordSchema(headers)) ??
                    throw new ArgumentException("The schema binder must return a mapping delegate.", nameof(bind));
                cancellationToken.ThrowIfCancellationRequested();
            }, cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var result = mapper!(row);
            cancellationToken.ThrowIfCancellationRequested();
            progress?.RowWritten();
            yield return result;
        }
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Path overload; enumeration owns the opened file.</summary>
    public static async IAsyncEnumerable<T> ReadBoundRecordsAsync<T>(string inputFile,
        Func<ExcelRecordSchema, Func<ExcelRecord, T>> bind,
        StreamingTableOptions? options = null,
        [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentNullException.ThrowIfNull(bind);
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        await foreach (var record in ReadBoundRecordsAsync(input, bind, options, cancellationToken).ConfigureAwait(false))
            yield return record;
    }
}
