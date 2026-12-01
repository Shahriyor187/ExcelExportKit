using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class LenientSchemaTests
{
    private static MemoryStream Workbook()
    {
        var stream = new MemoryStream();
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("B2").Value = "Score";
        sheet.Cell("C2").Value = "Name";
        sheet.Cell("B3").Value = -1;
        sheet.Cell("C3").Value = "InvalidOne";
        sheet.Cell("B4").Value = 2;
        sheet.Cell("C4").Value = "ValidOne";
        sheet.Cell("B5").Value = -3;
        sheet.Cell("C5").Value = "InvalidTwo";
        workbook.SaveAs(stream);
        stream.Position = 0;
        return stream;
    }

    private static ExcelColumnMapping[] Maps() =>
        [new(SourceHeader: "Score") { Schema = new() { Minimum = 0 } }, new(SourceHeader: "Name")];

    [Theory]
    [InlineData("csv")]
    [InlineData("tsv")]
    [InlineData("json")]
    [InlineData("pdf")]
    [InlineData("docx")]
    public async Task SkipInvalidRowsAcrossFormats(string format)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, 1);
        var options = new ExcelConversionOptions { ColumnMappings = Maps(), ValidationReport = report };
        await (format switch
        {
            "csv" => ExcelConverter.ToCSVAsync(input, output, options),
            "tsv" => ExcelConverter.ToTSVAsync(input, output, options),
            "json" => ExcelConverter.ToJsonAsync(input, output, options),
            "pdf" => ExcelConverter.ToPDFAsync(input, output, options),
            _ => ExcelConverter.ToWordAsync(input, output, options)
        });
        Assert.Equal(2, report.InvalidCells);
        Assert.Equal(2, report.SkippedRows);
        Assert.Equal(1, report.OmittedWarnings);
        Assert.Equal(3, Assert.Single(report.Warnings).RowNumber);
        Assert.True(output.Length > 0);
        if (format is "csv" or "tsv" or "json")
        {
            var text = Encoding.UTF8.GetString(output.ToArray());
            Assert.Contains("ValidOne", text);
            Assert.DoesNotContain("InvalidOne", text);
            Assert.DoesNotContain("InvalidTwo", text);
        }
    }

    [Fact]
    public async Task ReplaceInvalidCellBypassesConverterAndPreservesTypedNull()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell, 0);
        int calls = 0;
        await ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions
        {
            PreserveJsonTypes = true, ValidationReport = report,
            ColumnMappings = [Maps()[0] with { ValueConverter = v => { calls++; return v; }, NullText = "not used" }]
        });
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal(JsonValueKind.Null, json.RootElement[0].GetProperty("Score").ValueKind);
        Assert.Equal(2d, json.RootElement[1].GetProperty("Score").GetDouble());
        Assert.Equal(1, calls);
        Assert.Equal(2, report.InvalidCells);
        Assert.Equal(0, report.SkippedRows);
        Assert.Equal(2, report.OmittedWarnings);
        Assert.Empty(report.Warnings);
    }

    [Fact]
    public async Task RowWindowBeforeValidation()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        await ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions
        { ColumnMappings = Maps(), ValidationReport = report, RowOffset = 1, MaxRows = 1 });
        Assert.Equal(0, report.InvalidCells);
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Single(json.RootElement.EnumerateArray());
    }

    [Fact]
    public async Task StrictReportRecordsThenThrows()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport();
        await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ColumnMappings = Maps(), ValidationReport = report }));
        Assert.Equal(1, report.InvalidCells);
        Assert.Equal(3, Assert.Single(report.Warnings).RowNumber);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task StructuralErrorsStillFailInLenientMode()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ValidationReport = report,
                ColumnMappings = [new(SourceHeader: "Unknown") { Schema = new() { Required = true } }] }));
        Assert.Equal(0, report.InvalidCells);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task ConverterErrorsStillFailInLenientMode()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell);
        await Assert.ThrowsAsync<InvalidOperationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ValidationReport = report,
                ColumnMappings = [new(SourceHeader: "Name") { ValueConverter = _ => throw new InvalidOperationException() }] }));
        Assert.Equal(0, report.InvalidCells);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(10001)]
    public void WarningLimitIsBounded(int cap) => Assert.Throws<ArgumentOutOfRangeException>(() => new SchemaValidationReport(maxWarnings: cap));
}
