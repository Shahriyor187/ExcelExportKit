using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExportFiles.Services;

/// <summary>Raw SpreadsheetML cell value kind; number formats are not interpreted.</summary>
public enum StreamingCellKind
{
    /// <summary>Stored blank cell.</summary>
    Blank,
    /// <summary>Raw numeric value.</summary>
    Number,
    /// <summary>Raw Boolean value.</summary>
    Boolean,
    /// <summary>Text value.</summary>
    Text,
    /// <summary>Unresolved index into the shared-string table.</summary>
    SharedStringIndex,
    /// <summary>Stored spreadsheet error.</summary>
    Error,
    /// <summary>Stored ISO date value.</summary>
    IsoDate
}

/// <summary>One physically stored cell. ColumnNumber is one-based. RawValue is the stored lexical value,
/// or concatenated text. With ResolveSharedStrings enabled, shared strings are emitted as Text.</summary>
public sealed record StreamingCell(int ColumnNumber, StreamingCellKind Kind, string? RawValue,
    uint? StyleIndex, bool HasFormula);

/// <summary>One physically stored worksheet row. Gaps are not synthesized.</summary>
public sealed record StreamingWorksheetRow(int RowNumber, IReadOnlyList<StreamingCell> Cells);

/// <summary>Options for the raw, forward-only worksheet reader. All row and column coordinates are one-based.</summary>
public sealed class StreamingWorksheetOptions
{
    /// <summary>Optional case-insensitive worksheet name; takes precedence over the worksheet index.</summary>
    public string? WorksheetName { get; init; }
    /// <summary>Zero-based worksheet index used when no name is specified.</summary>
    public int WorksheetIndex { get; init; }
    /// <summary>First one-based worksheet row to include.</summary>
    public int FirstRow { get; init; } = 1;
    /// <summary>Last one-based worksheet row to include.</summary>
    public int LastRow { get; init; } = 1_048_576;
    /// <summary>First one-based worksheet column to include.</summary>
    public int FirstColumn { get; init; } = 1;
    /// <summary>Last one-based worksheet column to include.</summary>
    public int LastColumn { get; init; } = 16_384;
    /// <summary>Allow formula cells, returning only their stored cached values, which may be missing or stale.</summary>
    public bool AllowCachedFormulas { get; init; }
    /// <summary>Resolve shared-string indexes using a private bounded on-disk store. Default retains raw indexes.</summary>
    public bool ResolveSharedStrings { get; init; }
    /// <summary>Maximum number of shared-string entries indexed when resolution is enabled.</summary>
    public int MaxSharedStrings { get; init; } = 2_000_000;
    /// <summary>Maximum combined logical bytes of the shared-string index and UTF-8 data files.</summary>
    public long MaxSharedStringStoreBytes { get; init; } = 256L * 1024 * 1024;
    /// <summary>Maximum UTF-16 code units in one resolved string. Checked after reading one XML item.</summary>
    public int MaxSharedStringLength { get; init; } = 32_767;
    /// <summary>Maximum workbook file size in bytes.</summary>
    public long MaxWorkbookFileBytes { get; init; } = 64L * 1024 * 1024;
    /// <summary>Maximum total expanded workbook archive size in bytes.</summary>
    public long MaxUncompressedWorkbookBytes { get; init; } = 256L * 1024 * 1024;
    /// <summary>Maximum number of workbook archive entries.</summary>
    public int MaxWorkbookArchiveEntries { get; init; } = 4096;
    /// <summary>Maximum number of physically stored cells emitted across selected rows.</summary>
    public long MaxCells { get; init; } = 1_000_000;
    /// <summary>Controls whether non-seekable input may be buffered.</summary>
    public InputBufferingMode InputBufferingMode { get; init; } = InputBufferingMode.RejectNonSeekable;
    /// <summary>Maximum bytes permitted when buffering non-seekable input.</summary>
    public long MaxBufferedInputBytes { get; init; } = 64L * 1024 * 1024;
    /// <summary>Optional trusted directory for temporary input and shared-string storage.</summary>
    public string? TemporaryDirectory { get; init; }
}

public static partial class ExcelConverter
{
    /// <summary>Reads a selected worksheet row by row from a file. Enumeration owns the file handle.</summary>
    public static async IAsyncEnumerable<StreamingWorksheetRow> ReadRowsStreamingAsync(string inputFile,
        StreamingWorksheetOptions? options = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        await foreach (var row in ReadRowsStreamingAsync(input, options, cancellationToken).ConfigureAwait(false))
            yield return row;
    }

    /// <summary>Reads a worksheet without materializing its entire cell tree. The input stays open.
    /// Open XML reads and ZIP preflight are synchronous; cancellation is cooperative.</summary>
    public static async IAsyncEnumerable<StreamingWorksheetRow> ReadRowsStreamingAsync(Stream input,
        StreamingWorksheetOptions? options = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        options ??= new StreamingWorksheetOptions();
        ValidateRawReaderOptions(options);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = new ExcelConversionOptions
        {
            MaxWorkbookFileBytes = options.MaxWorkbookFileBytes,
            MaxUncompressedWorkbookBytes = options.MaxUncompressedWorkbookBytes,
            MaxWorkbookArchiveEntries = options.MaxWorkbookArchiveEntries,
            MaxBufferedInputBytes = options.MaxBufferedInputBytes,
            InputBufferingMode = options.InputBufferingMode,
            TemporaryDirectory = options.TemporaryDirectory
        };
        await using var lease = await PrepareWorkbookInputAsync(input, limits, cancellationToken).ConfigureAwait(false);
        ValidateWorkbookInput(lease.Stream, limits, cancellationToken, rejectDuplicateEntries: true);
        using var document = SpreadsheetDocument.Open(new BorrowedStream(lease.Stream), false);
        var workbook = document.WorkbookPart ?? throw new InvalidDataException("Workbook part is missing.");
        var sheets = workbook.Workbook?.Sheets?.Elements<Sheet>().ToArray()
            ?? throw new InvalidDataException("Workbook sheet list is missing.");
        var sheet = options.WorksheetName is not null
            ? sheets.FirstOrDefault(s => string.Equals(s.Name?.Value, options.WorksheetName, StringComparison.OrdinalIgnoreCase))
            : sheets.ElementAtOrDefault(options.WorksheetIndex);
        if (sheet?.Id?.Value is not string id)
            throw new ArgumentException("Requested worksheet was not found.", nameof(options));
        if (workbook.GetPartById(id) is not WorksheetPart part)
            throw new NotSupportedException("The requested sheet is not a worksheet.");

        using var strings = options.ResolveSharedStrings && workbook.SharedStringTablePart is { } stringPart
            ? SharedStringStore.Build(stringPart, options, cancellationToken) : null;
        using var reader = OpenXmlReader.Create(part);
        int previousRow = 0;
        long emittedCells = 0;
        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!reader.IsStartElement || reader.ElementType != typeof(Row)) continue;
            // Load only the current row; never access WorksheetPart.Worksheet.
            var row = reader.LoadCurrentElement() as Row
                ?? throw new InvalidDataException("Worksheet row could not be read.");
            if (row.RowIndex?.Value is uint explicitIndex && explicitIndex > 1_048_576)
                throw new InvalidDataException("Worksheet row index exceeds Excel bounds.");
            int rowNumber = row.RowIndex?.Value is uint index
                ? (int)index : checked(previousRow + 1);
            if (rowNumber <= previousRow || rowNumber > 1_048_576)
                throw new InvalidDataException("Invalid or out-of-order worksheet row index.");
            previousRow = rowNumber;
            if (rowNumber > options.LastRow) yield break;
            if (rowNumber < options.FirstRow) continue;

            var cells = new List<StreamingCell>();
            int previousColumn = 0;
            foreach (var cell in row.Elements<Cell>())
            {
                cancellationToken.ThrowIfCancellationRequested();
                int column = cell.CellReference?.Value is string reference
                    ? ParseRawCellReference(reference, rowNumber) : checked(previousColumn + 1);
                if (column <= previousColumn || column > 16_384)
                    throw new InvalidDataException("Invalid or out-of-order worksheet column index.");
                previousColumn = column;
                if (column < options.FirstColumn || column > options.LastColumn) continue;
                if (emittedCells >= options.MaxCells)
                    throw new InvalidDataException("Selected stored cells exceed the configured limit.");
                emittedCells++;
                var raw = ReadRawCell(cell, column, options.AllowCachedFormulas);
                if (options.ResolveSharedStrings && raw.Kind == StreamingCellKind.SharedStringIndex)
                {
                    if (strings is null) throw new InvalidDataException("Shared string table is missing.");
                    var value = strings.Get(int.Parse(raw.RawValue!, CultureInfo.InvariantCulture), cancellationToken);
                    raw = raw with { Kind = StreamingCellKind.Text, RawValue = value };
                }
                cells.Add(raw);
            }
            yield return new StreamingWorksheetRow(rowNumber, cells.AsReadOnly());
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static void ValidateRawReaderOptions(StreamingWorksheetOptions options)
    {
        if (options.WorksheetIndex < 0 || (options.WorksheetName is not null && string.IsNullOrWhiteSpace(options.WorksheetName)))
            throw new ArgumentException("Invalid worksheet selector.", nameof(options));
        if (options.FirstRow < 1 || options.LastRow > 1_048_576 || options.LastRow < options.FirstRow ||
            options.FirstColumn < 1 || options.LastColumn > 16_384 || options.LastColumn < options.FirstColumn)
            throw new ArgumentException("Invalid worksheet bounds.", nameof(options));
        if (options.ResolveSharedStrings &&
            (options.MaxSharedStrings <= 0 || options.MaxSharedStringStoreBytes <= 0 || options.MaxSharedStringLength <= 0))
            throw new ArgumentException("Shared string resource limits must be positive.", nameof(options));
        if (options.MaxWorkbookFileBytes <= 0 || options.MaxUncompressedWorkbookBytes <= 0 ||
            options.MaxWorkbookArchiveEntries <= 0 || options.MaxBufferedInputBytes <= 0 || options.MaxCells <= 0)
            throw new ArgumentException("Reader resource limits must be positive.", nameof(options));
    }

    private static int ParseRawCellReference(string reference, int rowNumber)
    {
        int i = 0, column = 0;
        while (i < reference.Length && reference[i] is >= 'A' and <= 'Z')
        {
            if (i >= 3) throw new InvalidDataException("Invalid cell reference.");
            column = column * 26 + reference[i++] - 'A' + 1;
        }
        if (column < 1 || column > 16_384 || i == reference.Length ||
            !int.TryParse(reference.AsSpan(i), NumberStyles.None, CultureInfo.InvariantCulture, out int parsedRow) ||
            parsedRow != rowNumber)
            throw new InvalidDataException("Cell reference does not match its worksheet row.");
        return column;
    }

    private static StreamingCell ReadRawCell(Cell cell, int column, bool allowCachedFormulas)
    {
        bool hasFormula = cell.CellFormula is not null;
        if (hasFormula && !allowCachedFormulas)
            throw new InvalidDataException("Formula cells are disabled in the raw worksheet reader.");
        string? value = cell.CellValue?.Text;
        var type = cell.DataType?.Value;
        StreamingCellKind kind;
        if (type == CellValues.InlineString)
        {
            // Include only visible string runs, not phonetic annotations.
            value = cell.InlineString is null ? "" : string.Concat(cell.InlineString.ChildElements
                .Select(e => e is Text t ? t.Text : e is Run run ? run.Text?.Text : null));
            kind = StreamingCellKind.Text;
        }
        else if (type == CellValues.SharedString)
        {
            if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out _))
                throw new InvalidDataException("Invalid shared string index.");
            kind = StreamingCellKind.SharedStringIndex;
        }
        else if (value is null) kind = StreamingCellKind.Blank;
        else if (type == CellValues.Boolean)
        {
            if (value is not ("0" or "1")) throw new InvalidDataException("Invalid boolean cell value.");
            kind = StreamingCellKind.Boolean;
        }
        else if (type == CellValues.Error) kind = StreamingCellKind.Error;
        else if (type == CellValues.String) kind = StreamingCellKind.Text;
        else if (type == CellValues.Date) kind = StreamingCellKind.IsoDate;
        else if (type is null || type == CellValues.Number)
        {
            if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) || !double.IsFinite(number))
                throw new InvalidDataException("Invalid numeric cell value.");
            kind = StreamingCellKind.Number;
        }
        else throw new InvalidDataException("Unsupported cell type.");
        return new StreamingCell(column, kind, value, cell.StyleIndex?.Value, hasFormula);
    }
}
