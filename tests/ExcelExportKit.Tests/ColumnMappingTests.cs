using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class ColumnMappingTests
{
    private static MemoryStream Workbook()
    {
        var stream = new MemoryStream();
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("B1").Value = "Title";
        sheet.Cell("B2").Value = "Name";
        sheet.Cell("C2").Value = "Score";
        sheet.Cell("D2").Value = "Secret";
        sheet.Cell("B3").Value = "Amina";
        sheet.Cell("C3").Value = 1450;
        sheet.Cell("D3").Value = "hidden";
        workbook.SaveAs(stream);
        stream.Position = 0;
        return stream;
    }

    private static ExcelConversionOptions Options() => new()
    {
        RangeAddress = "B1:D3",
        HeaderRowNumber = 2,
        PreserveJsonTypes = true,
        ColumnMappings = [new(SourceHeader: "score", OutputHeader: "Points"), new(SourceIndex: 0, OutputHeader: "Student")]
    };

    [Fact]
    public async Task JsonPreservesTypesAndProjection()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await ExcelConverter.ToJsonAsync(input, output, Options());
        using var json = JsonDocument.Parse(output.ToArray());
        var row = json.RootElement[0];
        Assert.Equal(new[] { "Points", "Student" }, row.EnumerateObject().Select(p => p.Name).ToArray());
        Assert.Equal(1450, row.GetProperty("Points").GetInt32());
        Assert.Equal("Amina", row.GetProperty("Student").GetString());
        Assert.Equal(1, json.RootElement.GetArrayLength());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DelimitedSupportsHeaderRowAndAliases(bool tsv)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        if (tsv) await ExcelConverter.ToTSVAsync(input, output, Options());
        else await ExcelConverter.ToCSVAsync(input, output, Options());
        string sep = tsv ? "\t" : ",";
        var lines = Encoding.UTF8.GetString(output.ToArray()).Split('\n');
        Assert.Equal("Points" + sep + "Student", lines[0].TrimEnd('\r'));
        Assert.Equal("1450" + sep + "Amina", lines[1].TrimEnd('\r'));
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(3)]
    public async Task InvalidIndexRejected(int index)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ColumnMappings = [new(SourceIndex: index)] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task DuplicateSourceRejectedAcrossNameAndIndex()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { HeaderRowNumber = 2,
                ColumnMappings = [new(SourceHeader: "Name"), new(SourceIndex: 0, OutputHeader: "Other")] }));
    }

    [Fact]
    public async Task DuplicateAliasRejected()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { HeaderRowNumber = 2,
                ColumnMappings = [new(SourceIndex: 0, OutputHeader: "Value"), new(SourceIndex: 1, OutputHeader: "value")] }));
    }

    [Fact]
    public async Task OutOfRangeHeaderRejected()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { RangeAddress = "B2:D3", HeaderRowNumber = 1 }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task LayoutPreservingPdfRejectsProjection(bool printLayout)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToPDFAsync(input, output,
            new ExcelConversionOptions { PdfPreserveCellFormatting = true, PdfUseWorksheetPrintSettings = printLayout,
                ColumnMappings = [new(SourceIndex: 0)] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task UnknownHeaderRejected()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToCSVAsync(input, output,
            new ExcelConversionOptions { HeaderRowNumber = 2, ColumnMappings = [new(SourceHeader: "Missing")] }));
    }
}
