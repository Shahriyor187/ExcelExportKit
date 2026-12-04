using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class Phase1AcceptanceTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory("excel-acceptance-").FullName;
    private string PathFor(string name) => Path.Combine(dir, name);
    private string Input(int count = 5)
    {
        var path = PathFor("input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell(1, 1).Value = "Score";
        sheet.Cell(1, 2).Value = "Secret";
        for (var i = 0; i < count; i++)
        {
            sheet.Cell(i + 2, 1).Value = -1;
            sheet.Cell(i + 2, 2).Value = "private";
        }
        book.SaveAs(path);
        return path;
    }
    private static ExcelColumnMapping[] Maps() => [new(SourceHeader: "Score") { Schema = new() { Minimum = 0 } }];

    [Fact]
    public async Task WarningCapUnderLargeInvalidWorksheet()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, 3);
        var result = await ExcelConverter.ConvertFileAsync(Input(10000), PathFor("out.csv"), "csv",
            new ExcelConversionOptions { ColumnMappings = Maps(), ValidationReport = report }, maxOutputBytes: 1024);
        Assert.Equal(10000, result.Summary!.RowsSelected);
        Assert.Equal(0, result.Summary.RowsWritten);
        Assert.Equal(10000, result.Summary.RowsSkippedBySchema);
        Assert.Equal(9997, result.Summary.OmittedWarnings);
        Assert.Equal(3, result.Summary.Warnings.Count);
        Assert.Equal("Score", File.ReadAllText(result.OutputPath).Trim());
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task IndependentConversionsSharingReport()
    {
        var input = Input();
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell, 2);
        var options = new ExcelConversionOptions { ColumnMappings = Maps(), ValidationReport = report };
        var results = await Task.WhenAll(
            ExcelConverter.ConvertFileAsync(input, PathFor("a.csv"), "csv", options),
            ExcelConverter.ConvertFileAsync(input, PathFor("b.json"), "json", options));
        Assert.All(results, result => Assert.Equal(5, result.Summary!.InvalidCells));
        Assert.Equal(10, report.InvalidCells);
        Assert.Equal(8, report.OmittedWarnings);
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task MappingChangesDuringConversionDoNotChangeProjection()
    {
        var maps = new List<ExcelColumnMapping>();
        maps.Add(new(SourceHeader: "Score") { ValueConverter = v => { maps.Clear(); return v; } });
        maps.Add(new(SourceHeader: "Secret") { ValueConverter = _ => "[redacted]" });
        var result = await ExcelConverter.ConvertFileAsync(Input(), PathFor("out.csv"), "csv",
            new ExcelConversionOptions { ColumnMappings = maps });
        Assert.Equal(5, result.Summary!.RowsWritten);
        Assert.DoesNotContain("private", File.ReadAllText(result.OutputPath));
        Assert.Contains("[redacted]", File.ReadAllText(result.OutputPath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ProgressFailurePreservesDestination(bool cancel)
    {
        var input = Input();
        var path = PathFor("out.csv");
        File.WriteAllText(path, "original");
        using var cts = new CancellationTokenSource();
        var options = new ExcelConversionOptions
        {
            ProgressIntervalRows = 1,
            Progress = new InlineProgress(_ => { if (cancel) cts.Cancel(); else throw new InvalidOperationException("callback"); })
        };
        if (cancel)
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ExcelConverter.ConvertFileAsync(input, path, "csv", options, cancellationToken: cts.Token));
        else
            await Assert.ThrowsAsync<InvalidOperationException>(() => ExcelConverter.ConvertFileAsync(input, path, "csv", options));
        Assert.Equal("original", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task TransformedValuesAndAliasesRemainFormulaProtected()
    {
        var result = await ExcelConverter.ConvertFileAsync(Input(), PathFor("out.tsv"), "tsv",
            new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Secret", OutputHeader: "=Header") { ValueConverter = _ => " =unsafe" }] });
        var text = File.ReadAllText(result.OutputPath);
        Assert.Contains("'=Header", text);
        Assert.Contains("' =unsafe", text);
        Assert.DoesNotContain("private", text);
        Assert.Equal(5, result.Summary!.RowsWritten);
    }

    private sealed class InlineProgress(Action<ExportProgress> callback) : IProgress<ExportProgress>
    { public void Report(ExportProgress value) => callback(value); }
    public void Dispose() => Directory.Delete(dir, recursive: true);
}
