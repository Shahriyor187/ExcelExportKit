using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class OperationSummaryTests : IDisposable
{
    private readonly string directory = Directory.CreateTempSubdirectory("excel-summary-").FullName;
    private string Input()
    {
        var path = Path.Combine(directory, "input.xlsx");
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Score";
        sheet.Cell("B1").Value = "Name";
        sheet.Cell("A2").Value = 1;
        sheet.Cell("B2").Value = "Good";
        sheet.Cell("A3").Value = -1;
        sheet.Cell("B3").Value = "Bad";
        sheet.Cell("A5").Value = 2;
        sheet.Cell("B5").Value = "Good2";
        workbook.SaveAs(path);
        return path;
    }

    private static ExcelColumnMapping[] Maps() =>
        [new(SourceHeader: "Score") { Schema = new() { Minimum = 0 } }, new(SourceHeader: "Name")];

    [Theory]
    [InlineData("csv")]
    [InlineData("tsv")]
    [InlineData("json")]
    [InlineData("pdf")]
    [InlineData("docx")]
    public async Task SummaryDistinguishesSchemaAndEmptyFiltering(string format)
    {
        var input = Input();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var result = await ExcelConverter.ConvertFileAsync(input, Path.Combine(directory, "out." + format), format,
            new ExcelConversionOptions { ColumnMappings = Maps(), SkipEmptyRows = true, ValidationReport = report });
        var summary = Assert.IsType<OperationSummary>(result.Summary);
        Assert.Equal(format, summary.Format);
        Assert.Equal(4, summary.RowsSelected);
        Assert.Equal(2, summary.RowsWritten);
        Assert.Equal(1, summary.RowsSkippedBySchema);
        Assert.Equal(1, summary.RowsSkippedByEmptyFilter);
        Assert.Equal(1, summary.InvalidCells);
        Assert.Equal(3, Assert.Single(summary.Warnings).RowNumber);
        Assert.Equal(new FileInfo(result.OutputPath).Length, result.OutputBytes);
    }

    [Fact]
    public async Task CallerReportAccumulatesButSummaryDoesNot()
    {
        var input = Input();
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell, 1);
        var options = new ExcelConversionOptions { ColumnMappings = Maps(), ValidationReport = report };
        var first = Assert.IsType<OperationSummary>((await ExcelConverter.ConvertFileAsync(input, Path.Combine(directory, "a.json"), "json", options)).Summary);
        var second = Assert.IsType<OperationSummary>((await ExcelConverter.ConvertFileAsync(input, Path.Combine(directory, "b.json"), "json", options)).Summary);
        Assert.Equal(1, first.InvalidCells);
        Assert.Equal(1, second.InvalidCells);
        Assert.Equal(0, second.OmittedWarnings);
        Assert.Equal(2, report.InvalidCells);
        Assert.Equal(1, report.OmittedWarnings);
        Assert.Single(second.Warnings);
    }

    [Fact]
    public async Task ZeroSelectionAndFormatNormalization()
    {
        var result = await ExcelConverter.ConvertFileAsync(Input(), Path.Combine(directory, "out.json"), "JSON",
            new ExcelConversionOptions { MaxRows = 0 });
        var summary = Assert.IsType<OperationSummary>(result.Summary);
        Assert.Equal("json", summary.Format);
        Assert.Equal(0, summary.RowsSelected);
        Assert.Equal(0, summary.RowsWritten);
        Assert.Equal(0, summary.RowsSkippedByEmptyFilter);
        Assert.Empty(summary.Warnings);
    }

    [Fact]
    public async Task LayoutPdfDoesNotClaimLogicalRowCounts()
    {
        var result = await ExcelConverter.ConvertFileAsync(Input(), Path.Combine(directory, "out.pdf"), "pdf",
            new ExcelConversionOptions { PdfPreserveCellFormatting = true });
        var summary = Assert.IsType<OperationSummary>(result.Summary);
        Assert.Null(summary.RowsSelected);
        Assert.Null(summary.RowsWritten);
        Assert.Null(summary.RowsSkippedBySchema);
        Assert.Null(summary.RowsSkippedByEmptyFilter);
        Assert.True(result.OutputBytes > 0);
    }

    [Fact]
    public async Task CallerProgressStillReceivesFinalCount()
    {
        var progress = new Capture();
        var result = await ExcelConverter.ConvertFileAsync(Input(), Path.Combine(directory, "out.csv"), "csv",
            new ExcelConversionOptions { Progress = progress, ProgressIntervalRows = 2 });
        Assert.Equal(new long[] { 2, 4 }, progress.Rows);
        Assert.Equal(4, result.Summary!.RowsWritten);
    }

    private sealed class Capture : IProgress<ExportProgress>
    {
        public List<long> Rows { get; } = new();
        public void Report(ExportProgress value) => Rows.Add(value.RowsWritten);
    }
    public void Dispose() => Directory.Delete(directory, recursive: true);
}
