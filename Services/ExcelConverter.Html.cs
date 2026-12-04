namespace ExportFiles.Services;

public static partial class ExcelConverter
{
    /// <summary>Converts a workbook stream to standalone HTML. Caller streams remain open.</summary>
    public static Task ToHtmlAsync(Stream input, Stream output, ExcelConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertStreamAsync(input, output, StreamFormat.Html, options, cancellationToken);

    /// <summary>Converts a workbook file to a caller-owned HTML output stream.</summary>
    public static Task ToHtmlAsync(string inputFile, Stream output, ExcelConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertPathToStreamAsync(inputFile, output, StreamFormat.Html, options, cancellationToken);

    /// <summary>Converts a workbook stream to a staged HTML file.</summary>
    public static Task ToHtmlAsync(Stream input, string outputFile, ExcelConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertStreamToPathAsync(input, outputFile, StreamFormat.Html, options, cancellationToken);

    /// <summary>Converts a workbook file to a staged HTML file.</summary>
    public static async Task ToHtmlAsync(string inputFile, string outputFile, ExcelConversionOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        await ConvertFileAsync(inputFile, outputFile, "html", options, cancellationToken: cancellationToken).ConfigureAwait(false);
    }

    private static async Task WriteSelectedHtmlAsync(SelectedWorksheet sheet, Stream output, ExcelConversionOptions options,
        CancellationToken token)
    {
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, sheet.Rows.Count, token);
        var writer = new HtmlReportWriter(output, options.HtmlReport ?? new(), token);
        await writer.Start(sheet.Headers).ConfigureAwait(false);
        foreach (var row in sheet.Rows)
        {
            token.ThrowIfCancellationRequested();
            await writer.Row(row).ConfigureAwait(false);
            progress?.RowWritten();
        }
        await writer.Finish().ConfigureAwait(false);
        progress?.Finish();
    }
}
