using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExportFiles.Services;

/// <summary>Workbook sheet metadata, without reading worksheet cells.</summary>
public sealed record WorkbookSheetInspection(int Index, string Name, string Visibility, bool IsWorksheet);

/// <summary>Metadata for a validated workbook archive.</summary>
public sealed record WorkbookInspectionResult(long WorkbookBytes, IReadOnlyList<WorkbookSheetInspection> Sheets);

/// <summary>Bounds for a raw worksheet sample. Reader options control the physical range and archive limits.</summary>
public sealed class WorksheetInspectionOptions
{
    /// <summary>Raw worksheet reader options used for the inspection.</summary>
    public StreamingWorksheetOptions Reader { get; init; } = new();
    /// <summary>Maximum number of physical rows to inspect.</summary>
    public int MaxRows { get; init; } = 10_000;
    /// <summary>Maximum number of observed columns.</summary>
    public int MaxColumns { get; init; } = 1024;
}

/// <summary>Statistics for one observed physical column. Absent cells and stored blank cells are separate.</summary>
public sealed record WorksheetColumnInspection(int ColumnNumber, long StoredCells, long MissingCells,
    long BlankCells, long FormulaCells, long ErrorCells, int MaxTextLength,
    IReadOnlyList<StreamingCellKind> ObservedKinds)
{
    /// <summary>Single observed cell kind, or null when none or multiple kinds were observed.</summary>
    public StreamingCellKind? InferredKind => ObservedKinds.Count == 1 ? ObservedKinds[0] : null;
}

/// <summary>A sample of physically stored rows, including coordinates but no cell values.</summary>
public sealed record WorksheetInspectionResult(long RowsInspected, bool RowLimitReached,
    int? FirstObservedRow, int? LastObservedRow, long StoredCells,
    IReadOnlyList<WorksheetColumnInspection> Columns);

public static partial class ExcelConverter
{
    /// <summary>Inspects sheet metadata using the same bounded archive preflight as the streaming reader.</summary>
    public static async Task<WorkbookInspectionResult> InspectWorkbookAsync(string inputFile,
        StreamingWorksheetOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        return await InspectWorkbookAsync(input, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Inspects sheet metadata without loading a worksheet DOM. Caller input stays open.</summary>
    public static async Task<WorkbookInspectionResult> InspectWorkbookAsync(Stream input,
        StreamingWorksheetOptions? options = null, CancellationToken cancellationToken = default)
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
        long bytes = lease.Stream.Length;
        using var document = SpreadsheetDocument.Open(new BorrowedStream(lease.Stream), false);
        var workbook = document.WorkbookPart ?? throw new InvalidDataException("Workbook part is missing.");
        var sheets = workbook.Workbook?.Sheets ?? throw new InvalidDataException("Workbook sheet list is missing.");
        var result = new List<WorkbookSheetInspection>();
        foreach (var sheet in sheets.Elements<Sheet>())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (result.Count >= options.MaxWorkbookArchiveEntries)
                throw new InvalidDataException("Workbook sheet metadata exceeds configured entry limit.");
            if (sheet.Id?.Value is not string id || sheet.Name?.Value is not string name || name.Length > 1024)
                throw new InvalidDataException("Invalid workbook sheet metadata.");
            result.Add(new WorkbookSheetInspection(result.Count, name,
                sheet.State?.InnerText ?? "visible", workbook.GetPartById(id) is WorksheetPart));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return new WorkbookInspectionResult(bytes, result.AsReadOnly());
    }

    /// <summary>Profiles raw worksheet cells within a bounded physical row sample.</summary>
    public static async Task<WorksheetInspectionResult> InspectWorksheetAsync(string inputFile,
        WorksheetInspectionOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        cancellationToken.ThrowIfCancellationRequested();
        await using var input = File.OpenRead(inputFile);
        return await InspectWorksheetAsync(input, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Profiles physically stored rows without retaining cell values. Caller input stays open.</summary>
    public static async Task<WorksheetInspectionResult> InspectWorksheetAsync(Stream input,
        WorksheetInspectionOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        options ??= new WorksheetInspectionOptions();
        var reader = options.Reader ?? throw new ArgumentException("Reader options are required.", nameof(options));
        ValidateRawReaderOptions(reader);
        if (options.MaxRows is < 1 or > 1_048_576 || options.MaxColumns is < 1 or > 16_384)
            throw new ArgumentOutOfRangeException(nameof(options));
        cancellationToken.ThrowIfCancellationRequested();
        var columns = new SortedDictionary<int, WorksheetColumnStats>();
        long rows = 0, cells = 0;
        int? first = null, last = null;
        await foreach (var row in ReadRowsStreamingAsync(input, reader, cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            first ??= row.RowNumber;
            last = row.RowNumber;
            rows++;
            foreach (var cell in row.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!columns.TryGetValue(cell.ColumnNumber, out var stats))
                {
                    if (columns.Count >= options.MaxColumns)
                        throw new InvalidDataException("Worksheet inspection column limit exceeded.");
                    stats = new WorksheetColumnStats();
                    columns.Add(cell.ColumnNumber, stats);
                }
                cells++;
                stats.Stored++;
                if (cell.HasFormula) stats.Formulas++;
                if (cell.Kind == StreamingCellKind.Blank) stats.Blanks++;
                else stats.Kinds.Add(cell.Kind);
                if (cell.Kind == StreamingCellKind.Error) stats.Errors++;
                if (cell.Kind == StreamingCellKind.Text)
                    stats.MaxTextLength = Math.Max(stats.MaxTextLength, cell.RawValue?.Length ?? 0);
            }
            if (rows >= options.MaxRows) break;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return new WorksheetInspectionResult(rows, rows >= options.MaxRows, first, last, cells,
            Array.AsReadOnly(columns.Select(p => new WorksheetColumnInspection(p.Key, p.Value.Stored,
                rows - p.Value.Stored, p.Value.Blanks, p.Value.Formulas, p.Value.Errors, p.Value.MaxTextLength,
                Array.AsReadOnly(p.Value.Kinds.OrderBy(k => k).ToArray()))).ToArray()));
    }

    private sealed class WorksheetColumnStats
    {
        internal long Stored, Blanks, Formulas, Errors;
        internal int MaxTextLength;
        internal HashSet<StreamingCellKind> Kinds { get; } = new();
    }
}
