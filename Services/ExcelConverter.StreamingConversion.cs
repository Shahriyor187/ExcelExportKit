using System.Globalization;
using System.Text;
using System.Text.Json;

namespace ExportFiles.Services;

/// <summary>Settings for opt-in raw-value streaming table conversion.</summary>
public sealed class StreamingTableOptions
{
    /// <summary>Worksheet selection and input limits. FirstRow is the required physical header row.
    /// Shared-string resolution is always enabled for table conversion.</summary>
    public StreamingWorksheetOptions Reader { get; init; } = new();
    /// <summary>Table width relative to FirstColumn. Null infers width from the last stored header cell.</summary>
    public int? ColumnCount { get; init; }
    /// <summary>Physical data rows to skip after the header.</summary>
    public long RowOffset { get; init; }
    /// <summary>Maximum physical data rows selected before schema and empty-row filtering.</summary>
    public long? MaxRows { get; init; }
    /// <summary>Maximum logical source cells selected, including synthesized interior gaps and header.</summary>
    public long MaxLogicalCells { get; init; } = 1_000_000;
    /// <summary>Optional ordered column mappings and transformations.</summary>
    public IReadOnlyList<ExcelColumnMapping>? ColumnMappings { get; init; }
    /// <summary>Optional report collecting schema-validation results.</summary>
    public SchemaValidationReport? ValidationReport { get; init; }
    /// <summary>Whether to skip rows with no selected data.</summary>
    public bool SkipEmptyRows { get; init; }
    /// <summary>Whether to retain raw value types in JSON output.</summary>
    public bool PreserveJsonTypes { get; init; }
    /// <summary>Interpret dotted projected column names as nested JSON objects.</summary>
    public bool JsonNestDottedNames { get; init; }
    /// <summary>Optional standalone HTML report appearance.</summary>
    public HtmlReportOptions? HtmlReport { get; init; }
    /// <summary>Delimiter used for CSV output.</summary>
    public char CsvDelimiter { get; init; } = ',';
    /// <summary>Whether to protect CSV text from spreadsheet formula interpretation.</summary>
    public bool CsvProtectFormulas { get; init; } = true;
    /// <summary>Optional progress observer.</summary>
    public IProgress<ExportProgress>? Progress { get; init; }
    /// <summary>Number of written rows between progress updates.</summary>
    public int ProgressIntervalRows { get; init; } = 1000;
}

public static partial class ExcelConverter
{
    /// <summary>Converts a workbook to CSV, TSV, JSON or HTML using the forward-only raw-value reader.
    /// Both streams remain open. A failure can leave partial output.</summary>
    public static Task ConvertStreamingAsync(Stream input, Stream output, string format,
        StreamingTableOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new StreamingTableOptions();
        return ConvertStreamingCoreAsync(input, output, NormalizeStreamingFormat(format), options,
            options.ValidationReport, options.Progress, null, SnapshotMappings(options.ColumnMappings), cancellationToken);
    }

    /// <summary>Converts a workbook file to a caller-owned output stream using raw values.</summary>
    public static async Task ConvertStreamingAsync(string inputFile, Stream output, string format,
        StreamingTableOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        await ConvertStreamingAsync(input, output, format, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts to a staged CSV, TSV, JSON or HTML file with an optional output byte cap.
    /// Successful publication returns operation-specific row statistics.</summary>
    public static Task<ConversionFileResult> ConvertStreamingFileAsync(string inputFile, string outputFile,
        string format, StreamingTableOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputFile);
        if (string.Equals(Path.GetFullPath(inputFile), Path.GetFullPath(outputFile),
            OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
            throw new ArgumentException("Input and output paths must be distinct.", nameof(outputFile));
        options ??= new StreamingTableOptions();
        var normalized = NormalizeStreamingFormat(format);
        var capture = new OperationCapture(options.Progress, options.ValidationReport, normalized, false);
        var mappings = SnapshotMappings(options.ColumnMappings);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, async (output, token) =>
        {
            await using var input = File.OpenRead(inputFile);
            await ConvertStreamingCoreAsync(input, output, normalized, options, capture.Report, capture, capture,
                mappings, token).ConfigureAwait(false);
        }, cancellationToken, capture.Snapshot);
    }

    private static ExcelColumnMapping[]? SnapshotMappings(IReadOnlyList<ExcelColumnMapping>? mappings) =>
        mappings?.Select(m => m is null ? null! : m with
        { Culture = m.Culture is null ? null : CultureInfo.ReadOnly((CultureInfo)m.Culture.Clone()) }).ToArray();

    private static string NormalizeStreamingFormat(string format)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(format);
        var value = format.ToLowerInvariant();
        if (value is not ("csv" or "tsv" or "json" or "html"))
            throw new ArgumentOutOfRangeException(nameof(format), "Streaming conversion supports CSV, TSV, JSON and HTML.");
        return value;
    }

    private static StreamingWorksheetOptions TableReader(StreamingTableOptions options)
    {
        var source = options.Reader ?? throw new ArgumentException("Reader options are required.", nameof(options));
        ValidateRawReaderOptions(source);
        if (options.RowOffset < 0 || options.MaxRows is < 0 || options.MaxLogicalCells <= 0 ||
            options.ColumnCount is <= 0 || options.ColumnCount > source.LastColumn - source.FirstColumn + 1)
            throw new ArgumentException("Invalid streaming table bounds or limits.", nameof(options));
        // Clamp without adding arbitrary long offsets, and retain the header even for a zero-row window.
        long available = source.LastRow - source.FirstRow;
        long skipped = Math.Min(available, options.RowOffset);
        long selected = Math.Min(available - skipped, options.MaxRows ?? long.MaxValue);
        int last = selected == 0 ? source.FirstRow : source.FirstRow + (int)(skipped + selected);
        return new StreamingWorksheetOptions
        {
            WorksheetName = source.WorksheetName, WorksheetIndex = source.WorksheetIndex,
            FirstRow = source.FirstRow, LastRow = last, FirstColumn = source.FirstColumn,
            LastColumn = options.ColumnCount is int width ? source.FirstColumn + width - 1 : source.LastColumn,
            AllowCachedFormulas = source.AllowCachedFormulas, ResolveSharedStrings = true,
            MaxSharedStrings = source.MaxSharedStrings, MaxSharedStringStoreBytes = source.MaxSharedStringStoreBytes,
            MaxSharedStringLength = source.MaxSharedStringLength, MaxWorkbookFileBytes = source.MaxWorkbookFileBytes,
            MaxUncompressedWorkbookBytes = source.MaxUncompressedWorkbookBytes,
            MaxWorkbookArchiveEntries = source.MaxWorkbookArchiveEntries, MaxCells = source.MaxCells,
            InputBufferingMode = source.InputBufferingMode, MaxBufferedInputBytes = source.MaxBufferedInputBytes,
            TemporaryDirectory = source.TemporaryDirectory
        };
    }

    private static object? StreamingNative(StreamingCell cell) => cell.Kind switch
    {
        StreamingCellKind.Blank => null,
        StreamingCellKind.Number => double.Parse(cell.RawValue!, CultureInfo.InvariantCulture),
        StreamingCellKind.Boolean => cell.RawValue == "1",
        StreamingCellKind.Text or StreamingCellKind.Error or StreamingCellKind.IsoDate => cell.RawValue,
        _ => throw new InvalidDataException("Unresolved or unsupported streaming cell kind.")
    };

    private static string StreamingDisplay(object? value) =>
        Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;

    private static async Task ConvertStreamingCoreAsync(Stream input, Stream output, string format,
        StreamingTableOptions options, SchemaValidationReport? report, IProgress<ExportProgress>? subscriber,
        OperationCapture? capture, ExcelColumnMapping[]? mappings, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(output);
        if (ReferenceEquals(input, output) || !output.CanWrite)
            throw new ArgumentException("Output must be writable and distinct from input.", nameof(output));
        if (output.CanSeek && (output.Position != 0 || output.Length != 0))
            throw new ArgumentException("Seekable output must be empty and positioned at zero.", nameof(output));
        bool json = format == "json";
        bool html = format == "html";
        var htmlOptions = options.HtmlReport ?? new HtmlReportOptions();
        if (html) HtmlReportWriter.Validate(htmlOptions);
        var htmlWriter = html ? new HtmlReportWriter(output, htmlOptions, token) : null;
        char delimiter = format == "tsv" ? '\t' : options.CsvDelimiter;
        if (!json && !html) ValidateCsvDelimiter(delimiter);
        var progress = ExportProgressTracker.Create(subscriber, options.ProgressIntervalRows, null, token);
        var buffer = new StringBuilder();
        bool first = true;
        string[]? headers = null;
        await using var rows = ReadProjectedRowsAsync(input, options, report, capture, mappings,
            h =>
            {
                if (json && options.JsonNestDottedNames) JsonHierarchy.Validate(h);
                headers = h;
            }, token).GetAsyncEnumerator();
        bool hasRow = await rows.MoveNextAsync().ConfigureAwait(false);
        if (json) await output.WriteAsync(new byte[] { (byte)'[' }, token).ConfigureAwait(false);
        else if (html) await htmlWriter!.Start(headers!).ConfigureAwait(false);
        else await WriteDelimited(headers!).ConfigureAwait(false);
        while (hasRow)
        {
            var row = rows.Current;
            if (json)
            {
                if (!first) await output.WriteAsync(new byte[] { (byte)',' }, token).ConfigureAwait(false);
                var record = new Dictionary<string, object?>(headers!.Length, StringComparer.Ordinal);
                for (int i = 0; i < headers.Length; i++)
                    record.Add(headers[i], options.PreserveJsonTypes ? row[i] : StreamingDisplay(row[i]));
                await JsonSerializer.SerializeAsync<object>(output, options.JsonNestDottedNames ? (object)JsonHierarchy.Shape(record) : record, cancellationToken: token).ConfigureAwait(false);
                first = false;
            }
            else if (html) await htmlWriter!.Row(row.Values.Select(StreamingDisplay)).ConfigureAwait(false);
            else await WriteDelimited(row.Values.Select(StreamingDisplay)).ConfigureAwait(false);
            progress?.RowWritten();
            hasRow = await rows.MoveNextAsync().ConfigureAwait(false);
        }
        token.ThrowIfCancellationRequested();
        if (json) await output.WriteAsync(new byte[] { (byte)']' }, token).ConfigureAwait(false);
        if (html) await htmlWriter!.Finish().ConfigureAwait(false);
        else await output.FlushAsync(token).ConfigureAwait(false);
        progress?.Finish();

        async Task WriteDelimited(IEnumerable<string> values)
        {
            buffer.Clear();
            AppendSelectedCsvRow(buffer, values.Select(value => SafeCsvValue(value, options.CsvProtectFormulas)), delimiter);
            await output.WriteAsync(Utf8WithoutBom.GetBytes(buffer.ToString()), token).ConfigureAwait(false);
        }

    }

    private static async IAsyncEnumerable<ExcelRecord> ReadProjectedRowsAsync(Stream input, StreamingTableOptions options,
        SchemaValidationReport? report, OperationCapture? capture, ExcelColumnMapping[]? mappings,
        Action<string[]>? onHeaders, [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken token)
    {
        var reader = TableReader(options);
        await using var rows = ReadRowsStreamingAsync(input, reader, token).GetAsyncEnumerator();
        if (!await rows.MoveNextAsync().ConfigureAwait(false) || rows.Current.RowNumber != reader.FirstRow)
            throw new InvalidDataException("The selected physical header row is missing.");

        int width = options.ColumnCount ?? (rows.Current.Cells.Count == 0 ? 0 :
            rows.Current.Cells[^1].ColumnNumber - reader.FirstColumn + 1);
        if (width <= 0) throw new InvalidDataException("The header does not define a table width.");
        long logicalCells = width;
        if (logicalCells > options.MaxLogicalCells)
            throw new InvalidDataException("Selected logical cells exceed the configured limit.");
        var headerValues = new string[width];
        Array.Fill(headerValues, string.Empty);
        foreach (var cell in rows.Current.Cells)
            headerValues[cell.ColumnNumber - reader.FirstColumn] = StreamingDisplay(StreamingNative(cell)).Trim();
        var sourceHeaders = MakeUniqueHeaders(headerValues);
        var projection = ResolveColumnProjection(sourceHeaders, mappings);
        var headers = projection.Select(p => p.Header).ToArray();
        onHeaders?.Invoke(headers);
        long firstData = reader.FirstRow + 1L + Math.Min(options.RowOffset, (long)reader.LastRow - reader.FirstRow);
        long next = firstData;
        while (await rows.MoveNextAsync().ConfigureAwait(false))
        {
            token.ThrowIfCancellationRequested();
            var row = rows.Current;
            if (row.RowNumber < firstData) continue;
            // Materialize interior physical gaps only. Do not synthesize trailing rows after the last stored row.
            while (next < row.RowNumber)
                {
                var gap = Project(next++, Array.Empty<StreamingCell>());
                if (gap is not null) yield return gap;
            }
            var projected = Project(row.RowNumber, row.Cells);
            if (projected is not null) yield return projected;
            next = (long)row.RowNumber + 1;
        }
        token.ThrowIfCancellationRequested();

        ExcelRecord? Project(long rowNumber, IReadOnlyList<StreamingCell> cells)
        {
            token.ThrowIfCancellationRequested();
            if (width > options.MaxLogicalCells - logicalCells)
                throw new InvalidDataException("Selected logical cells exceed the configured limit.");
            logicalCells += width;
            capture?.SelectRow();
            var values = new object?[width];
            foreach (var cell in cells)
            {
                int index = cell.ColumnNumber - reader.FirstColumn;
                if (index >= width)
                {
                    if (cell.Kind != StreamingCellKind.Blank)
                        throw new InvalidDataException("A data cell extends beyond the inferred header width. Specify ColumnCount.");
                    continue;
                }
                values[index] = StreamingNative(cell);
            }
            bool invalid = false;
            var display = new string[projection.Length];
            var typed = new object?[projection.Length];
            for (int i = 0; i < projection.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var column = projection[i];
                object? value = values[column.Index];
                if (column.Mapping?.Schema is { } schema &&
                    !schema.Check(value, true, rowNumber, sourceHeaders[column.Index], report))
                {
                    invalid = true;
                    value = null;
                }
                else if (column.Mapping is { HasValuePolicy: true } mapping)
                    value = mapping.Transform(value);
                typed[i] = value;
                display[i] = StreamingDisplay(value);
            }
            if (report?.ShouldSkip(invalid) == true) return null;
            if (options.SkipEmptyRows && display.All(string.IsNullOrWhiteSpace))
            {
                capture?.SkipEmptyRow();
                return null;
            }
            return new ExcelRecord(rowNumber, headers, typed);
        }
    }
}
