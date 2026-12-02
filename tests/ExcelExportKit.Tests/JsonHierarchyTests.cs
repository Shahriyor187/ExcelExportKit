using ClosedXML.Excel;
using ExportFiles.Services;
using System.Text.Json;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class JsonHierarchyTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input(bool conflict = false)
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = conflict ? "Address" : "Id";
        sheet.Cell("B1").Value = "Address.City";
        sheet.Cell("C1").Value = "address.Zip";
        sheet.Cell("D1").Value = "Active";
        sheet.Cell("A2").Value = 7;
        sheet.Cell("B2").Value = "Tashkent";
        sheet.Cell("C2").Value = 100000;
        sheet.Cell("D2").Value = true;
        book.SaveAs(path);
        return path;
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task BothEnginesShapeJsonAndRespectValueMode(bool streaming, bool typed)
    {
        var input = Input();
        var path = Path.Combine(dir, "out.json");
        var result = streaming
            ? await ExcelConverter.ConvertStreamingFileAsync(input, path, "json", new StreamingTableOptions
                { JsonNestDottedNames = true, PreserveJsonTypes = typed })
            : await ExcelConverter.ConvertFileAsync(input, path, "json", new ExcelConversionOptions
                { JsonNestDottedNames = true, PreserveJsonTypes = typed });
        Assert.Equal(1, result.Summary!.RowsWritten);
        using var json = JsonDocument.Parse(File.ReadAllText(path));
        var row = json.RootElement[0];
        var address = row.GetProperty("Address");
        Assert.Equal("Tashkent", address.GetProperty("City").GetString());
        if (typed)
        {
            Assert.Equal(100000d, address.GetProperty("Zip").GetDouble());
            Assert.True(row.GetProperty("Active").GetBoolean());
        }
        else Assert.Equal("100000", address.GetProperty("Zip").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ConflictFailsEvenForZeroRowsAndPreservesDestination(bool streaming)
    {
        var input = Input(true);
        var path = Path.Combine(dir, "out.json");
        File.WriteAllText(path, "original");
        if (streaming)
            await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ConvertStreamingFileAsync(input, path, "json",
                new StreamingTableOptions { JsonNestDottedNames = true, MaxRows = 0 }));
        else
            await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ConvertFileAsync(input, path, "json",
                new ExcelConversionOptions { JsonNestDottedNames = true, MaxRows = 0 }));
        Assert.Equal("original", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task DefaultPreservesLiteralNames()
    {
        using var output = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(Input(), output, "json");
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal("Tashkent", json.RootElement[0].GetProperty("Address.City").GetString());
    }

    [Fact]
    public async Task AliasAndNullReplacementShapeAfterValidation()
    {
        using var output = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(Input(), output, "json", new StreamingTableOptions
        {
            JsonNestDottedNames = true, PreserveJsonTypes = true,
            ValidationReport = new(SchemaValidationMode.ReplaceInvalidCell),
            ColumnMappings = [new(SourceHeader: "Address.City", OutputHeader: "Customer.City"),
                new(SourceHeader: "Id", OutputHeader: "Customer.Id") { Schema = new() { Minimum = 10 } }]
        });
        using var json = JsonDocument.Parse(output.ToArray());
        var customer = json.RootElement[0].GetProperty("Customer");
        Assert.Equal("Tashkent", customer.GetProperty("City").GetString());
        Assert.Equal(JsonValueKind.Null, customer.GetProperty("Id").ValueKind);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MalformedUnicodeAliasPreservesDestination(bool streaming)
    {
        var input = Input();
        var path = Path.Combine(dir, "out.json");
        File.WriteAllText(path, "original");
        ExcelColumnMapping[] maps = [new(SourceHeader: "Id", OutputHeader: "Group.\uD800")];
        if (streaming)
            await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ConvertStreamingFileAsync(input, path, "json",
                new StreamingTableOptions { JsonNestDottedNames = true, ColumnMappings = maps }));
        else
            await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ConvertFileAsync(input, path, "json",
                new ExcelConversionOptions { JsonNestDottedNames = true, ColumnMappings = maps }));
        Assert.Equal("original", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ValidSupplementaryUnicodeAliasRoundTrips(bool streaming)
    {
        var input = Input();
        var path = Path.Combine(dir, "out.json");
        ExcelColumnMapping[] maps = [new(SourceHeader: "Id", OutputHeader: "Group.\U0001F600")];
        if (streaming)
            await ExcelConverter.ConvertStreamingFileAsync(input, path, "json",
                new StreamingTableOptions { JsonNestDottedNames = true, PreserveJsonTypes = true, ColumnMappings = maps });
        else
            await ExcelConverter.ConvertFileAsync(input, path, "json",
                new ExcelConversionOptions { JsonNestDottedNames = true, PreserveJsonTypes = true, ColumnMappings = maps });
        using var json = JsonDocument.Parse(File.ReadAllText(path));
        Assert.Equal(7, json.RootElement[0].GetProperty("Group").GetProperty("\U0001F600").GetInt32());
    }

    [Fact]
    public async Task CaseInsensitiveHierarchyConflictFailsBeforeStreamingOutput()
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ConvertStreamingAsync(Input(), output, "json",
            new StreamingTableOptions { JsonNestDottedNames = true,
                ColumnMappings = [new(SourceHeader: "Id", OutputHeader: "Customer"),
                    new(SourceHeader: "Active", OutputHeader: "customer.Active")] }));
        Assert.Equal(0, output.Length);
    }

    public void Dispose() => Directory.Delete(dir, true);
}
