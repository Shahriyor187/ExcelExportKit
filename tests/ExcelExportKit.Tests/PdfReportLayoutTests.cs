using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class PdfReportLayoutTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Name"; sheet.Cell("B1").Value = "Score";
        for (int i = 2; i <= 100; i++) { sheet.Cell(i, 1).Value = "Student " + i; sheet.Cell(i, 2).Value = i; }
        book.SaveAs(path);
        return path;
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CustomReportRendersOnBothEngines(bool styled)
    {
        var output = Path.Combine(dir, "report.pdf");
        var result = await ExcelConverter.ConvertFileAsync(Input(), output, "pdf", new ExcelConversionOptions
        {
            PdfPreserveCellFormatting = styled, PdfLandscape = true, DocumentTitle = "Report",
            PdfReportLayout = new() { Paper = PdfReportPaper.Letter, MarginCentimetres = 2,
                Subtitle = "December", FooterText = "Internal", ShowPageNumbers = false,
                ColumnWeights = styled ? null : [2, 1], AlternateRowColor = styled ? null : "#eeeeee" }
        });
        Assert.Equal("%PDF-", System.Text.Encoding.ASCII.GetString(File.ReadAllBytes(output), 0, 5));
    }
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public async Task InvalidLayoutPreservesDestination(int kind)
    {
        var output = Path.Combine(dir, "report.pdf"); File.WriteAllText(output, "old");
        var layout = kind switch
        {
            0 => new PdfReportLayoutOptions { MarginCentimetres = float.NaN },
            1 => new PdfReportLayoutOptions { ColumnWeights = [1] },
            2 => new PdfReportLayoutOptions { HeaderColor = "invalid" },
            _ => new PdfReportLayoutOptions()
        };
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToPDFAsync(Input(), output,
            new ExcelConversionOptions { PdfReportLayout = layout, PdfUseWorksheetPrintSettings = kind == 3 }));
        Assert.Equal("old", File.ReadAllText(output));
    }
    public void Dispose() => Directory.Delete(dir, true);
}
