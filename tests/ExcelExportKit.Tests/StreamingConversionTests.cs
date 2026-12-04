using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class StreamingConversionTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory("stream-table-").FullName;

    private string Workbook()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("B2").Value = "Name";
        sheet.Cell("C2").Value = "Score";
        sheet.Cell("D2").Value = "Active";
        sheet.Cell("B3").Value = "Amina";
        sheet.Cell("C3").Value = 1450;
        sheet.Cell("D3").Value = true;
        sheet.Cell("B5").Value = "Invalid";
        sheet.Cell("C5").Value = -1;
        sheet.Cell("B6").Value = "Sara";
        sheet.Cell("C6").Value = 1520;
        book.SaveAs(path);
        return path;
    }

    private static StreamingWorksheetOptions Reader() => new()
    { WorksheetName = "Data", FirstRow = 2, FirstColumn = 2, LastColumn = 4 };

    [Theory]
    [InlineData("csv", ",")]
    [InlineData("tsv", "\t")]
    public async Task DelimitedProjectionAndProtection(string format, string sep)
    {
        using var output = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(Workbook(), output, format, new StreamingTableOptions
        {
            Reader = Reader(), SkipEmptyRows = true,
            ColumnMappings = [new(SourceHeader: "Score", OutputHeader: "Points"),
                new(SourceIndex: 0, OutputHeader: "=Student") { ValueConverter = _ => "=masked" }]
        });
        var text = Encoding.UTF8.GetString(output.ToArray());
        Assert.StartsWith("Points" + sep + "'=Student", text);
        Assert.Contains("1450" + sep + "'=masked", text);
        Assert.DoesNotContain("Amina", text);
        Assert.True(output.CanWrite);
    }

    [Fact]
    public async Task JsonPreservesNativeTypesAndSparseRows()
    {
        using var output = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(Workbook(), output, "json", new StreamingTableOptions
        { Reader = Reader(), PreserveJsonTypes = true });
        using var json = JsonDocument.Parse(output.ToArray());
        var root = json.RootElement;
        Assert.Equal(4, root.GetArrayLength());
        Assert.Equal("Amina", root[0].GetProperty("Name").GetString());
        Assert.Equal(1450, root[0].GetProperty("Score").GetDouble());
        Assert.True(root[0].GetProperty("Active").GetBoolean());
        Assert.Equal(JsonValueKind.Null, root[1].GetProperty("Name").ValueKind);
    }

    [Fact]
    public async Task SafeSummaryDistinguishesSchemaAndEmptyRows()
    {
        var input = Workbook();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var result = await ExcelConverter.ConvertStreamingFileAsync(input, Path.Combine(dir, "out.json"), "json",
            new StreamingTableOptions { Reader = Reader(), SkipEmptyRows = true, PreserveJsonTypes = true,
                ValidationReport = report,
                ColumnMappings = [new(SourceHeader: "Score") { Schema = new() { Minimum = 0 } }, new(SourceHeader: "Name")] });
        Assert.Equal(4, result.Summary!.RowsSelected);
        Assert.Equal(2, result.Summary.RowsWritten);
        Assert.Equal(1, result.Summary.RowsSkippedBySchema);
        Assert.Equal(1, result.Summary.RowsSkippedByEmptyFilter);
        Assert.Equal(5, Assert.Single(result.Summary.Warnings).RowNumber);
        Assert.Equal(new FileInfo(result.OutputPath).Length, result.OutputBytes);
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task PhysicalWindowIncludesInteriorGap()
    {
        using var output = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(Workbook(), output, "json", new StreamingTableOptions
        { Reader = Reader(), RowOffset = 1, MaxRows = 2, PreserveJsonTypes = true });
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal(2, json.RootElement.GetArrayLength());
        Assert.Equal(JsonValueKind.Null, json.RootElement[0].GetProperty("Name").ValueKind);
        Assert.Equal("Invalid", json.RootElement[1].GetProperty("Name").GetString());
    }

    [Fact]
    public async Task ZeroWindowWritesEmptyJson()
    {
        using var output = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(Workbook(), output, "json", new StreamingTableOptions
        { Reader = Reader(), MaxRows = 0 });
        Assert.Equal("[]", Encoding.UTF8.GetString(output.ToArray()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task LogicalOrOutputLimitPreservesDestination(bool logical)
    {
        var input = Workbook();
        var destination = Path.Combine(dir, "out.csv");
        File.WriteAllText(destination, "old");
        var options = new StreamingTableOptions { Reader = Reader(), MaxLogicalCells = logical ? 4 : 100 };
        if (logical)
            await Assert.ThrowsAsync<InvalidDataException>(() => ExcelConverter.ConvertStreamingFileAsync(input, destination, "csv", options));
        else
            await Assert.ThrowsAnyAsync<IOException>(() => ExcelConverter.ConvertStreamingFileAsync(input, destination, "csv", options, maxOutputBytes: 1));
        Assert.Equal("old", File.ReadAllText(destination));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task BorrowedInputStaysOpenAndUnsupportedFormatFails()
    {
        using var input = File.OpenRead(Workbook());
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(async () => await ExcelConverter.ConvertStreamingAsync(input, output, "pdf"));
        await ExcelConverter.ConvertStreamingAsync(input, output, "csv", new StreamingTableOptions { Reader = Reader() });
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
    }

    [Fact]
    public async Task InferredWidthRejectsUnexpectedDataColumn()
    {
        var path = Path.Combine(dir, "wide.xlsx");
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Data");
            sheet.Cell("A1").Value = "Name";
            sheet.Cell("A2").Value = "Amina";
            sheet.Cell("B2").Value = "extra";
            book.SaveAs(path);
        }
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<InvalidDataException>(() => ExcelConverter.ConvertStreamingAsync(path, output, "json"));
        using var other = new MemoryStream();
        await ExcelConverter.ConvertStreamingAsync(path, other, "json", new StreamingTableOptions { ColumnCount = 2 });
        using var json = JsonDocument.Parse(other.ToArray());
        Assert.Equal("extra", json.RootElement[0].GetProperty("Column2").GetString());
    }

    public void Dispose() => Directory.Delete(dir, true);
}
