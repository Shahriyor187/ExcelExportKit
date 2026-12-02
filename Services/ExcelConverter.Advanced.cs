using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using System.Globalization;
using System.Text;
using System.Text.Json;
using TerraPDF.Core;
using TerraPDF.Helpers;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace ExportFiles.Services;

public static partial class ExcelConverter
{
    private static void ValidateRowWindow(ExcelConversionOptions options)
    {
        ExportProgressTracker.Validate(options.ProgressIntervalRows, null);
        if (options.RowOffset < 0) throw new ArgumentOutOfRangeException(nameof(options.RowOffset));
        if (options.MaxRows is < 0) throw new ArgumentOutOfRangeException(nameof(options.MaxRows));
    }

    // The inclusive physical row window is computed without overflowing even
    // when the caller supplies long.MaxValue. An empty window has end < start.
    private static (int Start, int End) SelectDataRows(int headerRow, int lastRow, ExcelConversionOptions options)
    {
        ValidateRowWindow(options);
        var available = Math.Max(0, lastRow - headerRow);
        var skip = (int)Math.Min(options.RowOffset, available);
        var count = (int)Math.Min(options.MaxRows ?? long.MaxValue, available - skip);
        return (headerRow + 1 + skip, headerRow + skip + count);
    }

    /// <summary>Converts the selected worksheet to CSV.</summary>
    public static Task ToCSVAsync(string inputFile, string outputFile, ExcelConversionOptions options) =>
        ToCSVAsync(inputFile, outputFile, options, CancellationToken.None);

    /// <summary>Converts a workbook to CSV with cooperative cancellation and staged destination replacement when cancellation or progress is enabled.</summary>
    public static Task ToCSVAsync(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken) =>
        ConvertWithCancellationAsync(outputFile, cancellationToken,
            path => ToCSVAsyncCore(inputFile, path, options, cancellationToken), options?.Progress is not null);

    /// <summary>Converts a selected worksheet to TSV, using tab separators and CSV-style quoting.</summary>
    public static Task ToTSVAsync(string inputFile, string outputFile,
        ExcelConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        ConvertWithCancellationAsync(outputFile, cancellationToken,
            path => ToCSVAsyncCore(inputFile, path, options ?? new ExcelConversionOptions(), cancellationToken, '\t'), options?.Progress is not null);

    private static async Task ToCSVAsyncCore(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken, char? delimiterOverride = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(options);
        var delimiter = delimiterOverride ?? options.CsvDelimiter;
        ValidateCsvDelimiter(delimiter);
        var sheet = ReadWorksheet(inputFile, options, cancellationToken);
        await using var output = new FileStream(outputFile, FileMode.Create, FileAccess.Write, FileShare.None, 8192, useAsync: true);
        await WriteSelectedDelimitedAsync(sheet, output, options, delimiter, cancellationToken).ConfigureAwait(false);
    }

    private static async Task WriteSelectedDelimitedAsync(SelectedWorksheet sheet, Stream output, ExcelConversionOptions options, char delimiter, CancellationToken cancellationToken)
    {
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, sheet.Rows.Count, cancellationToken);
        // Keep only one CSV row in the output buffer instead of duplicating the
        // entire workbook as a single StringBuilder in memory.
        await using var writer = new StreamWriter(output, Utf8WithoutBom, 8192, leaveOpen: true);
        var buffer = new StringBuilder();
        AppendSelectedCsvRow(buffer, sheet.Headers.Select(
            heading => SafeCsvValue(heading, options.CsvProtectFormulas)), delimiter);
        await writer.WriteAsync(buffer.ToString().AsMemory(), cancellationToken).ConfigureAwait(false);
        foreach (var row in sheet.Rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            buffer.Clear();
            AppendSelectedCsvRow(buffer, row.Select(
                value => SafeCsvValue(value, options.CsvProtectFormulas)), delimiter);
            await writer.WriteAsync(buffer.ToString().AsMemory(), cancellationToken).ConfigureAwait(false);
            progress?.RowWritten();
        }
        await writer.FlushAsync(cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Converts the selected worksheet to JSON with optional native numbers and booleans.</summary>
    public static Task ToJsonAsync(string inputFile, string outputFile, ExcelConversionOptions options) =>
        ToJsonAsync(inputFile, outputFile, options, CancellationToken.None);

    /// <summary>Converts a workbook to JSON with cooperative cancellation and staged destination replacement when cancellation or progress is enabled.</summary>
    public static Task ToJsonAsync(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken) =>
        ConvertWithCancellationAsync(outputFile, cancellationToken,
            path => ToJsonAsyncCore(inputFile, path, options, cancellationToken), options?.Progress is not null);

    private static async Task ToJsonAsyncCore(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(options);
        var sheet = ReadWorksheet(inputFile, options, cancellationToken);
        if (options.JsonNestDottedNames) JsonHierarchy.Validate(sheet.Headers);
        await using var stream = new FileStream(
            outputFile, FileMode.Create, FileAccess.Write, FileShare.None,
            bufferSize: 64 * 1024, useAsync: true);
        await WriteSelectedJsonAsync(sheet, stream, options, cancellationToken).ConfigureAwait(false);
    }

    private static async Task WriteSelectedJsonAsync(SelectedWorksheet sheet, Stream stream, ExcelConversionOptions options, CancellationToken cancellationToken)
    {
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, sheet.Rows.Count, cancellationToken);
        if (options.JsonNestDottedNames) JsonHierarchy.Validate(sheet.Headers);
        // Stream JSON records directly to the destination.
        using var jsonWriter = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = true });
        jsonWriter.WriteStartArray();
        if (options.PreserveJsonTypes)
        {
            foreach (var row in sheet.TypedRows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (options.JsonNestDottedNames)
                    JsonSerializer.Serialize(jsonWriter, JsonHierarchy.Shape(sheet.Headers.Select((name, i) => new KeyValuePair<string, object?>(name, row[i]))), JsonOptions);
                else
                {
                    jsonWriter.WriteStartObject();
                    for (var i = 0; i < sheet.Headers.Count; i++)
                    {
                        jsonWriter.WritePropertyName(sheet.Headers[i]);
                        JsonSerializer.Serialize(jsonWriter, row[i], JsonOptions);
                    }
                    jsonWriter.WriteEndObject();
                }
                progress?.RowWritten();
            }
        }
        else
        {
            foreach (var row in sheet.Rows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (options.JsonNestDottedNames)
                    JsonSerializer.Serialize(jsonWriter, JsonHierarchy.Shape(sheet.Headers.Select((name, i) => new KeyValuePair<string, string>(name, row[i]))), JsonOptions);
                else
                {
                    jsonWriter.WriteStartObject();
                    for (var i = 0; i < sheet.Headers.Count; i++)
                        jsonWriter.WriteString(sheet.Headers[i], row[i]);
                    jsonWriter.WriteEndObject();
                }
                progress?.RowWritten();
            }
        }
        jsonWriter.WriteEndArray();
        await jsonWriter.FlushAsync(cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    /// <summary>Exports the selected worksheet as a paginated PDF with repeated table headers.</summary>
    public static Task ToPDFAsync(string inputFile, string outputFile, ExcelConversionOptions options) =>
        ToPDFAsync(inputFile, outputFile, options, CancellationToken.None);

    /// <summary>Converts a workbook to PDF with cooperative cancellation and staged destination replacement when cancellation or progress is enabled.</summary>
    public static Task ToPDFAsync(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken) =>
        ConvertWithCancellationAsync(outputFile, cancellationToken,
            path => ToPDFAsyncCore(inputFile, path, options, cancellationToken), options?.Progress is not null || options?.PdfReportLayout is not null);

    private static Task ToPDFAsyncCore(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(options);
        ValidateRowWindow(options);
        ValidatePdfReportLayout(options);
        if (options.PdfUseWorksheetPrintSettings)
            return WriteWorksheetPrintPdfAsync(inputFile, outputFile, options, cancellationToken);
        if (options.PdfIncludeEmbeddedImages && !options.PdfPreserveCellFormatting)
            throw new ArgumentException(
                "PdfIncludeEmbeddedImages requires PdfPreserveCellFormatting.", nameof(options));
        if (options.PdfPreserveCellFormatting)
            return WriteFormattingAwarePdfAsync(inputFile, outputFile, options, cancellationToken);

        var sheet = ReadWorksheet(inputFile, options, cancellationToken);
        return RenderSelectedPdfAsync(sheet, outputFile, options, cancellationToken);
    }

    private static Task RenderSelectedPdfAsync(SelectedWorksheet sheet, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken)
    {
        ValidatePdfReportLayout(options, sheet.Headers.Count);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, sheet.Rows.Count, cancellationToken);
        return Task.Run(() =>
        {
            TerraPDF.Core.Document.Create(document =>
            {
                document.Page(page =>
                {
                    var layout = options.PdfReportLayout;
                    var paper = layout?.Paper == PdfReportPaper.Letter ? PageSize.Letter : PageSize.A4;
                    page.Size(options.PdfLandscape ? PageSize.Landscape(paper) : paper);
                    page.Margin(layout?.MarginCentimetres ?? 1.5f, Unit.Centimetre);
                    page.DefaultTextStyle(style =>
                    {
                        var configured = style.FontSize(layout?.BodyFontSize ?? 9);
                        return layout?.FontFamily is string family
                            ? configured.FontFamily(PdfReportFonts.Resolve(family)!) : configured;
                    });
                    page.Header().Text(ReportHeading(options)).Bold().FontSize(layout?.TitleFontSize ?? 14);
                    if (layout is null || layout.ShowPageNumbers || !string.IsNullOrEmpty(layout.FooterText))
                        page.Footer().AlignCenter().Text(text =>
                        {
                            if (!string.IsNullOrEmpty(layout?.FooterText))
                            {
                                text.Span(layout.FooterText);
                                if (layout.ShowPageNumbers) text.Span("  |  ");
                            }
                            if (layout is null || layout.ShowPageNumbers)
                            {
                                text.Span("Page ");
                                text.CurrentPageNumber();
                                text.Span(" / ");
                                text.TotalPages();
                            }
                        });
                    page.Content().Table(table =>
                    {
                        table.ColumnsDefinition(columns =>
                        {
                            for (int i = 0; i < sheet.Headers.Count; i++)
                                columns.RelativeColumn(layout?.ColumnWeights?[i] ?? 1);
                        });
                        table.HeaderRow(row =>
                        {
                            foreach (var heading in sheet.Headers)
                                row.Cell().Background(layout?.HeaderColor ?? "#1a4a8a").Padding(layout?.CellPadding ?? 5)
                                    .Text(heading).Bold().FontColor(Color.White);
                        });
                        int rowIndex = 0;
                        foreach (var values in sheet.Rows)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            table.Row(row =>
                            {
                                foreach (var value in values)
                                {
                                    var cell = row.Cell();
                                    if (rowIndex % 2 == 1 && layout?.AlternateRowColor is string stripe)
                                        cell = cell.Background(stripe);
                                    cell.BorderBottom(0.5, "#dddddd").Padding(layout?.CellPadding ?? 5).Text(value);
                                }
                            });
                            rowIndex++;
                            progress?.RowWritten();
                        }
                    });
                });
            }).PublishPdf(outputFile);
            cancellationToken.ThrowIfCancellationRequested();
            progress?.Finish();
        }, cancellationToken);
    }

    /// <summary>Converts the selected worksheet to a DOCX table with configurable title and style.</summary>
    public static Task ToWordAsync(string inputFile, string outputFile, ExcelConversionOptions options) =>
        ToWordAsync(inputFile, outputFile, options, CancellationToken.None);

    /// <summary>Converts a workbook to DOCX with cooperative cancellation and staged destination replacement when cancellation or progress is enabled.</summary>
    public static Task ToWordAsync(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken) =>
        ConvertWithCancellationAsync(outputFile, cancellationToken,
            path => ToWordAsyncCore(inputFile, path, options, cancellationToken), options?.Progress is not null || options?.WordReportLayout is not null);

    private static Task ToWordAsyncCore(string inputFile, string outputFile, ExcelConversionOptions options, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(options);
        ValidateWordReportLayout(options);
        var sheet = ReadWorksheet(inputFile, options, cancellationToken);
        return Task.Run(() => WriteStyledWordDocument(sheet, outputFile, options, cancellationToken), cancellationToken);
    }

    // Keep existing files intact on cancellation or synchronous progress callback failure.
    internal static async Task ConvertWithCancellationAsync(string outputFile, CancellationToken cancellationToken,
        Func<string, Task> convert, bool forceStaging = false)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!cancellationToken.CanBeCanceled && !forceStaging)
        {
            await convert(outputFile).ConfigureAwait(false);
            return;
        }
        ArgumentException.ThrowIfNullOrWhiteSpace(outputFile);
        var fullPath = Path.GetFullPath(outputFile);
        // Stage on the destination filesystem: a rename must not cross volumes.
        var stageDirectory = CreatePrivateStageDirectory(Path.GetDirectoryName(fullPath)!);
        var temporary = Path.Combine(stageDirectory, "output" + Path.GetExtension(fullPath));
        try
        {
            await convert(temporary).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            File.Move(temporary, fullPath, overwrite: true);
        }
        finally
        {
            Directory.Delete(stageDirectory, recursive: true);
        }
    }

    /// <summary>Converts every worksheet to a separate file in the requested format.</summary>
    public static async Task<IReadOnlyList<ExcelConversionResult>> ConvertAllSheetsAsync(
        string inputFile, string outputDirectory, string format, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
        ArgumentException.ThrowIfNullOrWhiteSpace(format);
        var normalized = format.ToLowerInvariant();
        if (normalized is not ("csv" or "tsv" or "json" or "pdf" or "docx" or "html"))
            throw new ArgumentException("Format must be csv, tsv, json, html, pdf, or docx.", nameof(format));
        if (!File.Exists(inputFile))
            throw new FileNotFoundException("Workbook not found.", inputFile);

        using var workbook = new XLWorkbook(inputFile);
        cancellationToken.ThrowIfCancellationRequested();
        var sheets = workbook.Worksheets.Select(w => w.Name).ToList();
        Directory.CreateDirectory(outputDirectory);
        var results = new List<ExcelConversionResult>(sheets.Count);

        foreach (var sheetName in sheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var safeName = SanitizeFileName(sheetName);
            var destination = Path.Combine(outputDirectory, safeName + "." + normalized);
            var suffix = 2;
            while (File.Exists(destination) || results.Any(r => string.Equals(r.OutputFile, destination, StringComparison.OrdinalIgnoreCase)))
                destination = Path.Combine(outputDirectory, safeName + "_" + suffix++ + "." + normalized);

            var options = new ExcelConversionOptions { WorksheetName = sheetName };
            try
            {
                switch (normalized)
                {
                    case "csv": await ToCSVAsync(inputFile, destination, options, cancellationToken).ConfigureAwait(false); break;
                    case "tsv": await ToTSVAsync(inputFile, destination, options, cancellationToken).ConfigureAwait(false); break;
                    case "json": await ToJsonAsync(inputFile, destination, options, cancellationToken).ConfigureAwait(false); break;
                    case "html": await ToHtmlAsync(inputFile, destination, options, cancellationToken).ConfigureAwait(false); break;
                    case "pdf": await ToPDFAsync(inputFile, destination, options, cancellationToken).ConfigureAwait(false); break;
                    case "docx": await ToWordAsync(inputFile, destination, options, cancellationToken).ConfigureAwait(false); break;
                }
                results.Add(new ExcelConversionResult(inputFile, destination, true, null));
            }
            catch (Exception error) when (error is not OperationCanceledException)
            {
                results.Add(new ExcelConversionResult(inputFile, null, false, $"{sheetName}: {error.Message}"));
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return results;
    }

    /// <summary>Converts several workbooks while reporting individual failures.</summary>
    public static async Task<IReadOnlyList<ExcelConversionResult>> ConvertBatchAsync(
        IEnumerable<string> inputFiles, string outputDirectory, string format, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(inputFiles);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
        var normalized = format?.ToLowerInvariant() ?? throw new ArgumentNullException(nameof(format));
        if (normalized is not ("csv" or "tsv" or "json" or "pdf" or "docx" or "html"))
            throw new ArgumentException("Format must be csv, tsv, json, html, pdf, or docx.", nameof(format));
        Directory.CreateDirectory(outputDirectory);
        var results = new List<ExcelConversionResult>();
        foreach (var file in inputFiles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var baseName = SanitizeFileName(Path.GetFileNameWithoutExtension(file));
            var path = Path.Combine(outputDirectory, baseName + "." + normalized);
            var counter = 2;
            while (File.Exists(path) || results.Any(r => string.Equals(r.OutputFile, path, StringComparison.OrdinalIgnoreCase)))
                path = Path.Combine(outputDirectory, baseName + "_" + counter++ + "." + normalized);
            try
            {
                switch (normalized)
                {
                    case "csv": await ToCSVAsync(file, path, new ExcelConversionOptions { CsvProtectFormulas = false }, cancellationToken).ConfigureAwait(false); break;
                    case "tsv": await ToTSVAsync(file, path, new ExcelConversionOptions(), cancellationToken).ConfigureAwait(false); break;
                    case "json": await ToJsonAsync(file, path, new ExcelConversionOptions(), cancellationToken).ConfigureAwait(false); break;
                    case "html": await ToHtmlAsync(file, path, new ExcelConversionOptions(), cancellationToken).ConfigureAwait(false); break;
                    case "pdf": await ToPDFAsync(file, path, new ExcelConversionOptions(), cancellationToken).ConfigureAwait(false); break;
                    case "docx": await ToWordAsync(file, path, new ExcelConversionOptions(), cancellationToken).ConfigureAwait(false); break;
                }
                results.Add(new ExcelConversionResult(file, path, true, null));
            }
            catch (Exception error) when (error is not OperationCanceledException)
            {
                results.Add(new ExcelConversionResult(file, null, false, error.Message));
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return results;
    }

    internal static SelectedWorksheet ReadWorksheet(string filePath, ExcelConversionOptions options, CancellationToken cancellationToken,
        Action? workbookLoaded = null, Action<int>? rowExtracted = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        if (!File.Exists(filePath))
            throw new FileNotFoundException("The Excel input file was not found.", filePath);
        using var input = File.OpenRead(filePath);
        return ReadWorksheet(input, options, cancellationToken, workbookLoaded, rowExtracted);
    }

    private static SelectedWorksheet ReadWorksheet(Stream input, ExcelConversionOptions options, CancellationToken cancellationToken,
        Action? workbookLoaded = null, Action<int>? rowExtracted = null)
    {
        ValidateRowWindow(options);
        ValidateWorkbookInput(input, options, cancellationToken);
        using var workbook = new XLWorkbook(new BorrowedStream(input));
        workbookLoaded?.Invoke();
        cancellationToken.ThrowIfCancellationRequested();
        if (workbook.Worksheets.Count == 0)
            throw new InvalidDataException("The workbook contains no worksheets.");
        if (options.WorksheetIndex < 0)
            throw new ArgumentOutOfRangeException(nameof(options.WorksheetIndex));
        var worksheet = options.WorksheetName is not null
            ? workbook.Worksheets.FirstOrDefault(w => string.Equals(w.Name, options.WorksheetName, StringComparison.OrdinalIgnoreCase))
            : workbook.Worksheets.Skip(options.WorksheetIndex).FirstOrDefault();
        if (worksheet is null)
            throw new ArgumentException("The selected worksheet does not exist.", nameof(options));
        var usedRange = string.IsNullOrWhiteSpace(options.RangeAddress)
            ? worksheet.RangeUsed()
            : worksheet.Range(options.RangeAddress);
        if (usedRange is null || usedRange.IsEmpty())
            throw new InvalidDataException("The selected worksheet range does not contain any data.");
        var firstRow = usedRange.RangeAddress.FirstAddress.RowNumber;
        var lastRow = usedRange.RangeAddress.LastAddress.RowNumber;
        var firstColumn = usedRange.RangeAddress.FirstAddress.ColumnNumber;
        var lastColumn = usedRange.RangeAddress.LastAddress.ColumnNumber;
        ValidateSelectedCells(firstRow, lastRow, firstColumn, lastColumn, options);
        if (options.HeaderRowNumber is int headerRow)
        {
            if (headerRow < firstRow || headerRow > lastRow)
                throw new ArgumentOutOfRangeException(nameof(options.HeaderRowNumber));
            firstRow = headerRow;
        }
        var rawHeaders = Enumerable.Range(firstColumn, lastColumn - firstColumn + 1)
            .Select(col => worksheet.Cell(firstRow, col).GetFormattedString(CultureInfo.InvariantCulture).Trim())
            .ToList();
        var sourceHeaders = MakeUniqueHeaders(rawHeaders);
        var projection = ResolveColumnProjection(sourceHeaders, options.ColumnMappings);
        var headers = projection.Select(p => p.Header).ToArray();
        var displayRows = new List<IReadOnlyList<string>>();
        // Only native JSON needs the second, typed representation. CSV, PDF,
        // Word and default JSON should not allocate a duplicate cell matrix.
        List<IReadOnlyList<object?>>? typedRows = options.PreserveJsonTypes
            ? new List<IReadOnlyList<object?>>() : null;

        var (dataStart, dataEnd) = SelectDataRows(firstRow, lastRow, options);
        for (var row = dataStart; row <= dataEnd; row++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            options.Capture?.SelectRow();
            bool invalid = false;
            var display = new List<string>();
            List<object?>? typed = typedRows is null ? null : new List<object?>();
            foreach (var column in projection)
            {
                var cell = worksheet.Cell(row, firstColumn + column.Index);
                if (column.Mapping is { } mapping && (mapping.HasValuePolicy || mapping.Schema is not null))
                {
                    object? native = cell.DataType switch
                    {
                        XLDataType.Number => cell.GetDouble(),
                        XLDataType.Boolean => cell.GetBoolean(),
                        XLDataType.DateTime => cell.GetDateTime(),
                        XLDataType.TimeSpan => cell.GetTimeSpan(),
                        XLDataType.Blank => null,
                        _ => cell.GetFormattedString(CultureInfo.InvariantCulture)
                    };
                    if (mapping.Schema is not null && !mapping.Schema.Check(native, true, row, sourceHeaders[column.Index], options.ValidationReport))
                    {
                        invalid = true;
                        display.Add(string.Empty);
                        typed?.Add(null);
                    }
                    else if (mapping.HasValuePolicy)
                    {
                        var transformed = mapping.Transform(native);
                        display.Add(Convert.ToString(transformed, CultureInfo.InvariantCulture) ?? string.Empty);
                        typed?.Add(transformed);
                    }
                    else
                    {
                        // Validation alone must not alter the original display or typed serialization.
                        display.Add(cell.GetFormattedString(CultureInfo.InvariantCulture));
                        typed?.Add(native is TimeSpan span ? span.ToString() : native);
                    }
                }
                else
                {
                    var formatted = cell.GetFormattedString(CultureInfo.InvariantCulture);
                    display.Add(formatted);
                    if (typed is not null)
                        typed.Add(cell.DataType switch
                        {
                            XLDataType.Number => cell.GetDouble(),
                            XLDataType.Boolean => cell.GetBoolean(),
                            XLDataType.DateTime => cell.GetDateTime(),
                            XLDataType.TimeSpan => cell.GetTimeSpan().ToString(),
                            XLDataType.Blank => null,
                            _ => formatted
                        });
                }
            }
            rowExtracted?.Invoke(row);
            if (options.ValidationReport?.ShouldSkip(invalid) == true) continue;
            if (options.SkipEmptyRows && display.All(string.IsNullOrWhiteSpace))
            {
                options.Capture?.SkipEmptyRow();
                continue;
            }
            displayRows.Add(display);
            if (typed is not null)
                typedRows!.Add(typed);
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (headers.Length == 0)
            throw new InvalidDataException("The worksheet has no columns.");
        return new SelectedWorksheet(headers, displayRows,
            typedRows is null
                ? (IReadOnlyList<IReadOnlyList<object?>>)Array.Empty<IReadOnlyList<object?>>()
                : typedRows);
    }

    private static string SafeCsvValue(string input, bool protect)
    {
        if (protect)
        {
            var trimmed = input.AsSpan().TrimStart();
            if (!trimmed.IsEmpty && trimmed[0] is '=' or '+' or '-' or '@')
                return "'" + input;
        }
        return input;
    }

    private static void ValidateCsvDelimiter(char delimiter)
    {
        if (delimiter is '\0' or '\r' or '\n' or '"')
            throw new ArgumentException("Delimiter cannot be a newline or quote.", nameof(delimiter));
    }

    private static void AppendSelectedCsvRow(StringBuilder builder, IEnumerable<string> values, char delimiter)
    {
        builder.AppendJoin(delimiter, values.Select(value =>
            value.IndexOfAny([delimiter, '"', '\r', '\n']) < 0
                ? value
                : "\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\""));
        builder.AppendLine();
    }

    private static string SanitizeFileName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars();
        var result = new string(name.Select(c => invalid.Contains(c) || c is '/' or '\\' ? '_' : c).ToArray()).Trim();
        return string.IsNullOrWhiteSpace(result) ? "worksheet" : result;
    }

    private static void WriteStyledWordDocument(SelectedWorksheet sheet, string outputPath, ExcelConversionOptions options, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.WordReportLayout is not null)
        {
            WriteProfessionalWordDocument(sheet, outputPath, options, cancellationToken);
            return;
        }
        if (options.WordColumnWidthTwips is <= 0)
            throw new ArgumentOutOfRangeException(nameof(options.WordColumnWidthTwips));

        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, sheet.Rows.Count, cancellationToken);
        using var word = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);
        var mainPart = word.AddMainDocumentPart();
        mainPart.Document = new Wp.Document(new Wp.Body());
        var body = mainPart.Document.Body!;

        if (!string.IsNullOrWhiteSpace(options.DocumentTitle))
        {
            var title = new Wp.Paragraph(new Wp.Run(new Wp.RunProperties(new Wp.Bold()),
                new Wp.Text(options.DocumentTitle)));
            body.Append(title);
        }

        var table = new Wp.Table();
        if (!string.IsNullOrWhiteSpace(options.WordTableStyle))
            table.Append(new Wp.TableProperties(new Wp.TableStyle { Val = options.WordTableStyle }));

        if (options.WordColumnWidthTwips is int width)
        {
            var grid = new Wp.TableGrid();
            foreach (var _ in sheet.Headers)
                grid.Append(new Wp.GridColumn { Width = width.ToString(CultureInfo.InvariantCulture) });
            table.Append(grid);
        }

        AddStyledWordRow(table, sheet.Headers, isHeader: true, options.WordColumnWidthTwips);
        foreach (var row in sheet.Rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            AddStyledWordRow(table, row, isHeader: false, options.WordColumnWidthTwips);
            progress?.RowWritten();
        }
        body.Append(table);

        var section = new Wp.SectionProperties();
        if (!string.IsNullOrWhiteSpace(options.WordHeaderText))
        {
            var header = mainPart.AddNewPart<HeaderPart>();
            header.Header = new Wp.Header(new Wp.Paragraph(new Wp.Run(new Wp.Text(options.WordHeaderText))));
            header.Header.Save();
            section.Append(new Wp.HeaderReference
            {
                Type = Wp.HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(header)
            });
        }

        if (!string.IsNullOrWhiteSpace(options.WordFooterText))
        {
            var footer = mainPart.AddNewPart<FooterPart>();
            footer.Footer = new Wp.Footer(new Wp.Paragraph(new Wp.Run(new Wp.Text(options.WordFooterText))));
            footer.Footer.Save();
            section.Append(new Wp.FooterReference
            {
                Type = Wp.HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(footer)
            });
        }

        if (options.WordLandscape)
        {
            section.Append(new Wp.PageSize
            {
                Width = 16838,
                Height = 11906,
                Orient = Wp.PageOrientationValues.Landscape
            });
        }

        if (section.HasChildren)
            body.Append(section);
        cancellationToken.ThrowIfCancellationRequested();
        mainPart.Document.Save();
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Finish();
    }

    private static void AddStyledWordRow(
        Wp.Table table, IReadOnlyList<string> values, bool isHeader, int? columnWidthTwips)
    {
        var tableRow = new Wp.TableRow();
        foreach (var value in values)
        {
            var run = new Wp.Run();
            if (isHeader)
                run.Append(new Wp.RunProperties(new Wp.Bold()));
            run.Append(new Wp.Text(value) { Space = SpaceProcessingModeValues.Preserve });
            var cell = new Wp.TableCell(new Wp.Paragraph(run));
            if (columnWidthTwips is int width)
            {
                cell.PrependChild(new Wp.TableCellProperties(new Wp.TableCellWidth
                {
                    Width = width.ToString(CultureInfo.InvariantCulture),
                    Type = Wp.TableWidthUnitValues.Dxa
                }));
            }
            tableRow.Append(cell);
        }
        table.Append(tableRow);
    }

    internal sealed record SelectedWorksheet(
        IReadOnlyList<string> Headers,
        IReadOnlyList<IReadOnlyList<string>> Rows,
        IReadOnlyList<IReadOnlyList<object?>> TypedRows);
}
