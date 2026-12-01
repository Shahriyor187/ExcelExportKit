using System.Globalization;
using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class ValuePolicyTests
{
    private static MemoryStream Workbook()
    {
        var output = new MemoryStream();
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Amount";
        sheet.Cell("B1").Value = "Email";
        sheet.Cell("C1").Value = "Missing";
        sheet.Cell("D1").Value = "Count";
        sheet.Cell("E1").Value = "At";
        sheet.Cell("A2").Value = 12.5;
        sheet.Cell("B2").Value = "private@example.test";
        sheet.Cell("D2").Value = 2;
        sheet.Cell("E2").Value = new DateTime(2026, 1, 1);
        workbook.SaveAs(output);
        output.Position = 0;
        return output;
    }
    private static ExcelColumnMapping[] Maps() =>
    [
        new(SourceHeader: "Amount") { Format = "F2", Culture = CultureInfo.GetCultureInfo("de-DE") },
        new(SourceHeader: "Email") { ValueConverter = _ => "[redacted]" },
        new(SourceHeader: "Missing") { NullText = "N/A" },
        new(SourceHeader: "Count") { ValueConverter = v => (double)v! + 1 }
    ];

    [Fact]
    public async Task JsonRetainsNativeTypesAndFormatsExplicitText()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions { ColumnMappings = Maps(), PreserveJsonTypes = true });
        using var json = JsonDocument.Parse(output.ToArray());
        var row = json.RootElement[0];
        Assert.Equal("12,50", row.GetProperty("Amount").GetString());
        Assert.Equal("[redacted]", row.GetProperty("Email").GetString());
        Assert.Equal("N/A", row.GetProperty("Missing").GetString());
        Assert.Equal(3d, row.GetProperty("Count").GetDouble());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DelimitedTransformsAndProtectsFormulas(bool tsv)
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var options = new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Email") { ValueConverter = _ => "=unsafe" }, Maps()[0]] };
        if (tsv) await ExcelConverter.ToTSVAsync(input, output, options);
        else await ExcelConverter.ToCSVAsync(input, output, options);
        var text = Encoding.UTF8.GetString(output.ToArray());
        Assert.Contains(tsv ? "'=unsafe\t12,50" : "'=unsafe,\"12,50\"", text);
        Assert.DoesNotContain("private@example.test", text);
    }

    [Fact]
    public async Task DateWithExplicitSourceZoneCanBeFormatted()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        var zone = TimeZoneInfo.CreateCustomTimeZone("Test+05", TimeSpan.FromHours(5), "Test+05", "Test+05");
        await ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions
        {
            PreserveJsonTypes = true,
            ColumnMappings = [new(SourceHeader: "At") {
                ValueConverter = v => DateTime.SpecifyKind((DateTime)v!, DateTimeKind.Utc),
                TimeZone = zone, Format = "HH:mm zzz" }]
        });
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal("05:00 +05:00", json.RootElement[0].GetProperty("At").GetString());
    }

    [Fact]
    public async Task ConverterRunsOnceForTypedAndDisplayValues()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        int calls = 0;
        await ExcelConverter.ToJsonAsync(input, output, new ExcelConversionOptions
        {
            PreserveJsonTypes = true,
            ColumnMappings = [new(SourceHeader: "Count") { ValueConverter = v => { calls++; return v; } }]
        });
        Assert.Equal(1, calls);
    }

    [Fact]
    public async Task ConverterFailurePreservesExistingFile()
    {
        var dir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var source = Path.Combine(dir, "input.xlsx");
            var destination = Path.Combine(dir, "report.csv");
            using (var input = Workbook()) File.WriteAllBytes(source, input.ToArray());
            File.WriteAllText(destination, "original");
            await Assert.ThrowsAsync<InvalidOperationException>(() => ExcelConverter.ConvertFileAsync(source, destination, "csv",
                new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "Email") { ValueConverter = _ => throw new InvalidOperationException() }] }));
            Assert.Equal("original", File.ReadAllText(destination));
            Assert.Empty(Directory.GetDirectories(dir));
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public async Task UnknownSourceDateKindRejected()
    {
        using var input = Workbook();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToJsonAsync(input, output,
            new ExcelConversionOptions { ColumnMappings = [new(SourceHeader: "At") { TimeZone = TimeZoneInfo.Utc }] }));
        Assert.Equal(0, output.Length);
    }
}
