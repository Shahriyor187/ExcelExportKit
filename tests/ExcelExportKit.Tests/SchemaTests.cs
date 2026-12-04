using System.Globalization;
using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class SchemaTests
{
    private static MemoryStream Workbook()
    {
        var stream = new MemoryStream();
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("B2").Value = "Score";
        sheet.Cell("C2").Value = "Name";
        sheet.Cell("D2").Value = "Blank";
        sheet.Cell("B3").Value = 1234.5;
        sheet.Cell("B3").Style.NumberFormat.Format = "0.00";
        sheet.Cell("C3").Value = "private-name";
        sheet.Cell("B4").Value = 2000;
        sheet.Cell("C4").Value = "Other";
        workbook.SaveAs(stream);
        stream.Position = 0;
        return stream;
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("tsv")]
    [InlineData("json")]
    [InlineData("pdf")]
    [InlineData("docx")]
    public async Task ValidationPrecedesValueConversion(string format)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        int calls = 0;
        var options = new ExcelConversionOptions
        {
            ColumnMappings = [new(SourceHeader: "Score", OutputHeader: "Alias")
            { Schema = new() { Maximum = 1000 }, ValueConverter = _ => { calls++; return 1; } }]
        };
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => format switch
        {
            "csv" => ExcelConverter.ToCSVAsync(input, output, options),
            "tsv" => ExcelConverter.ToTSVAsync(input, output, options),
            "json" => ExcelConverter.ToJsonAsync(input, output, options),
            "pdf" => ExcelConverter.ToPDFAsync(input, output, options),
            _ => ExcelConverter.ToWordAsync(input, output, options)
        });
        Assert.Equal(SchemaErrorCode.NumericRange, error.Code);
        Assert.Equal(3, error.RowNumber);
        Assert.Equal("Score", error.Column);
        Assert.Equal(0, calls);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RequiredMissingSelectorFailsEvenWithNoDataRows(bool byIndex)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var map = byIndex ? new ExcelColumnMapping(SourceIndex: 99) : new ExcelColumnMapping(SourceHeader: "Missing");
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { MaxRows = 0, ColumnMappings = [map with { Schema = new() { Required = true } }] }));
        Assert.Equal(SchemaErrorCode.MissingField, error.Code);
        Assert.Equal(0, error.RowNumber);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task PresentBlankIsNullNotMissingColumn()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Blank") { Schema = new() { Required = true, AllowNull = false } }] }));
        Assert.Equal(SchemaErrorCode.NullNotAllowed, error.Code);
        Assert.Equal(3, error.RowNumber);
    }

    [Fact]
    public async Task NumericCellsAreDoubleAndNotImplicitlyCoerced()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Score") { Schema = new() { ExpectedType = typeof(int) } }] }));
        Assert.Equal(SchemaErrorCode.TypeMismatch, error.Code);
    }

    [Fact]
    public async Task SourceRowRemainsPhysicalAfterSlicing()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { RowOffset = 1, ColumnMappings = [new(SourceIndex: 0) { Schema = new() { Maximum = 1500 } }] }));
        Assert.Equal(4, error.RowNumber);
        Assert.Equal("Score", error.Column);
    }

    [Fact]
    public async Task ValidationAlonePreservesFormattedText()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await ExcelConverter.ToCSVAsync(input, output, new ExcelConversionOptions
        { ColumnMappings = [new(SourceHeader: "Score") { Schema = new() { ExpectedType = typeof(double), Minimum = 0 } }] });
        Assert.Contains("1234.50", Encoding.UTF8.GetString(output.ToArray()));
    }

    [Fact]
    public async Task ValidationAlonePreservesNativeJsonNumber()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions
        { PreserveJsonTypes = true, ColumnMappings = [new(SourceHeader: "Score") { Schema = new() { ExpectedType = typeof(double), Minimum = 0 } }] });
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal(1234.5, json.RootElement[0].GetProperty("Score").GetDouble());
    }

    [Fact]
    public async Task InvalidDefinitionRejectedOnEmptySelection()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions
        { MaxRows = 0, ColumnMappings = [new(SourceHeader: "Score") { Schema = new() { Minimum = 5, Maximum = 1 } }] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task PredicateFailureDoesNotIncludeCellValue()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Name") { Schema = new() { Predicate = _ => false } }] }));
        Assert.Equal(SchemaErrorCode.CustomRule, error.Code);
        Assert.DoesNotContain("private-name", error.Message);
    }

    [Fact]
    public async Task StagedDestinationSurvivesSchemaFailure()
    {
        var dir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var source = Path.Combine(dir, "source.xlsx");
            var destination = Path.Combine(dir, "output.csv");
            using (var workbook = Workbook()) File.WriteAllBytes(source, workbook.ToArray());
            File.WriteAllText(destination, "original");
            var error = await Assert.ThrowsAsync<SchemaValidationException>(() => ExcelConverter.ConvertFileAsync(source, destination, "csv",
                new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Name") { Schema = new() { MaxLength = 1 } }] }));
            Assert.Equal(SchemaErrorCode.StringLength, error.Code);
            Assert.Equal("original", File.ReadAllText(destination));
            Assert.Empty(Directory.GetDirectories(dir));
        }
        finally { Directory.Delete(dir, recursive: true); }
    }
}
