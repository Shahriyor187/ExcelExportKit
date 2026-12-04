namespace ExportFiles.Services;

/// <summary>One custom writer session. Implementations must leave the output open.</summary>
public interface IProjectedExcelWriter : IAsyncDisposable
{
    /// <summary>Writes the ordered output column names.</summary>
    Task WriteHeaderAsync(IReadOnlyList<string> headers, CancellationToken cancellationToken);
    /// <summary>Writes a projected row in header order.</summary>
    Task WriteRowAsync(IReadOnlyList<object?> values, CancellationToken cancellationToken);
    /// <summary>Finishes writing before reporting completion.</summary>
    Task CompleteAsync(CancellationToken cancellationToken);
}

/// <summary>A provider using the library's buffered or raw streaming projection pipeline.</summary>
public interface IProjectedExcelFormatProvider : IExcelFormatProvider
{
    /// <summary>Creates a new operation-scoped writer for the supplied stream.</summary>
    IProjectedExcelWriter CreateWriter(Stream output);

    Task IExcelFormatProvider.WriteAsync(Stream input, Stream output, ExcelConversionOptions options,
        CancellationToken cancellationToken) =>
        ExcelConverter.WriteBufferedProjectedAsync(input, output, this, options, cancellationToken);
}

public static partial class ExcelConverter
{
    private static void ValidateProjectedOutput(Stream input, Stream output, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(output);
        if (ReferenceEquals(input, output) || !output.CanWrite ||
            output.CanSeek && (output.Position != 0 || output.Length != 0))
            throw new ArgumentException("Output must be distinct, writable and, if seekable, empty at zero.", nameof(output));
    }

    internal static async Task WriteBufferedProjectedAsync(Stream input, Stream output,
        IProjectedExcelFormatProvider provider, ExcelConversionOptions options, CancellationToken token)
    {
        ValidateProjectedOutput(input, output, token);
        var effective = options.WithProjectedProviderDefaults();
        ExportProgressTracker.Create(null, effective.ProgressIntervalRows, null, token);
        await using var lease = await PrepareWorkbookInputAsync(input, effective, token).ConfigureAwait(false);
        var sheet = ReadWorksheet(lease.Stream, effective, token);
        var progress = ExportProgressTracker.Create(effective.Progress, effective.ProgressIntervalRows, sheet.TypedRows.Count, token);
        await using (var writer = provider.CreateWriter(output) ?? throw new InvalidOperationException("Provider returned no writer."))
        {
            await writer.WriteHeaderAsync(Array.AsReadOnly(sheet.Headers.ToArray()), token).ConfigureAwait(false);
            foreach (var values in sheet.TypedRows)
            {
                token.ThrowIfCancellationRequested();
                await writer.WriteRowAsync(Array.AsReadOnly(values.ToArray()), token).ConfigureAwait(false);
                progress?.RowWritten();
            }
            token.ThrowIfCancellationRequested();
            await writer.CompleteAsync(token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
        }
        await output.FlushAsync(token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Streams normalized headers and accepted raw projected rows to a custom writer.</summary>
    public static async Task WriteProjectedAsync(Stream input, Stream output,
        IProjectedExcelFormatProvider provider, StreamingTableOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ValidateProjectedOutput(input, output, cancellationToken);
        ArgumentNullException.ThrowIfNull(provider);
        options ??= new();
        var mappings = SnapshotMappings(options.ColumnMappings);
        var report = SchemaValidationReport.ForOperation(options.ValidationReport);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, null, cancellationToken);
        string[]? headers = null;
        await using (var rows = ReadProjectedRowsAsync(input, options, report, null, mappings,
            h => headers = h, cancellationToken).GetAsyncEnumerator())
        {
            bool hasRow = await rows.MoveNextAsync().ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            await using (var writer = provider.CreateWriter(output) ?? throw new InvalidOperationException("Provider returned no writer."))
            {
                await writer.WriteHeaderAsync(Array.AsReadOnly(headers!), cancellationToken).ConfigureAwait(false);
                while (hasRow)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    await writer.WriteRowAsync(rows.Current.Values, cancellationToken).ConfigureAwait(false);
                    progress?.RowWritten();
                    hasRow = await rows.MoveNextAsync().ConfigureAwait(false);
                }
                cancellationToken.ThrowIfCancellationRequested();
                await writer.CompleteAsync(cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
            }
        }
        await output.FlushAsync(cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Streams a custom conversion to a safely staged output file.</summary>
    public static Task<ConversionFileResult> WriteProjectedFileAsync(string inputFile, string outputFile,
        IProjectedExcelFormatProvider provider, StreamingTableOptions? options = null,
        long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputFile);
        ArgumentNullException.ThrowIfNull(provider);
        cancellationToken.ThrowIfCancellationRequested();
        if (string.Equals(Path.GetFullPath(inputFile), Path.GetFullPath(outputFile),
            OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
            throw new ArgumentException("Input and output paths must be distinct.", nameof(outputFile));
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, async (output, token) =>
        {
            await using var input = File.OpenRead(inputFile);
            await WriteProjectedAsync(input, output, provider, options, token).ConfigureAwait(false);
        }, cancellationToken, () => null);
    }
}
