using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

[GenerateExcelRecordMap]
internal partial class GeneratedStudent
{
    public int Id { get; }
    public string? Name { get; }
    public int? Score { get; }
    public bool Active { get; }

    [ExcelRecordConstructor]
    private GeneratedStudent([ExcelMapColumn("Key")] int id, [ExcelMapColumn("Name")] string? name,
        [ExcelMapColumn("Score")] int? score, [ExcelMapColumn("Active")] bool active)
    { Id = id; Name = name; Score = score; Active = active; }
}

[GenerateExcelRecordMap]
internal readonly partial struct GeneratedMeasure
{
    public double Value { get; }
    [ExcelRecordConstructor]
    public GeneratedMeasure([ExcelMapColumn("Value")] double value) => Value = value;
}

public sealed class GeneratedMappingTests
{
    private static MemoryStream Workbook(bool missing = false, bool fractional = false)
    {
        var stream = new MemoryStream();
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Name";
        sheet.Cell("B1").Value = "Score";
        sheet.Cell("C1").Value = "Id";
        sheet.Cell("D1").Value = missing ? "Other" : "Active";
        sheet.Cell("A2").Value = "Amina"; sheet.Cell("B2").Value = 1450;
        sheet.Cell("C2").Value = fractional ? 7.5 : 7; sheet.Cell("D2").Value = true;
        sheet.Cell("C3").Value = 8; sheet.Cell("D3").Value = false;
        book.SaveAs(stream); stream.Position = 0;
        return stream;
    }
    private static StreamingTableOptions Options(long? max = null) => new()
    {
        MaxRows = max,
        ColumnMappings = [new(SourceHeader: "Id", OutputHeader: "Key"), new(SourceHeader: "Name"),
            new(SourceHeader: "Score"), new(SourceHeader: "Active")]
    };
    private static async Task<List<T>> Collect<T>(IAsyncEnumerable<T> rows)
    {
        var results = new List<T>();
        await foreach (var row in rows) results.Add(row);
        return results;
    }

    [Fact]
    public async Task GeneratedConstructorBindsAliasesAndHandlesNullableIntegers()
    {
        using var input = Workbook();
        var rows = await Collect(ExcelConverter.ReadBoundRecordsAsync(input, GeneratedStudent.BindExcelRecord, Options()));
        Assert.Equal(2, rows.Count);
        Assert.Equal(7, rows[0].Id);
        Assert.Equal("Amina", rows[0].Name);
        Assert.Equal(1450, rows[0].Score);
        Assert.True(rows[0].Active);
        Assert.Null(rows[1].Name);
        Assert.Null(rows[1].Score);
        Assert.False(rows[1].Active);
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task MissingHeaderFailsEvenWithZeroDataRows()
    {
        using var input = Workbook(missing: true);
        await Assert.ThrowsAsync<KeyNotFoundException>(() => Collect(ExcelConverter.ReadBoundRecordsAsync(input,
            GeneratedStudent.BindExcelRecord, new StreamingTableOptions
            {
                MaxRows = 0, ColumnMappings = [new(SourceHeader: "Id", OutputHeader: "Key"), new(SourceHeader: "Name"),
                    new(SourceHeader: "Score"), new(SourceHeader: "Other")]
            })));
    }

    [Fact]
    public async Task FractionalIntegerRejected()
    {
        using var input = Workbook(fractional: true);
        await Assert.ThrowsAsync<InvalidDataException>(() => Collect(
            ExcelConverter.ReadBoundRecordsAsync(input, GeneratedStudent.BindExcelRecord, Options())));
    }

    [Fact]
    public async Task ReadonlyStructUsesExactNativeValue()
    {
        using var input = Workbook(fractional: true);
        var rows = await Collect(ExcelConverter.ReadBoundRecordsAsync(input, GeneratedMeasure.BindExcelRecord,
            new StreamingTableOptions { MaxRows = 1, ColumnMappings = [new(SourceHeader: "Id", OutputHeader: "Value")] }));
        Assert.Equal(7.5, Assert.Single(rows).Value);
    }
}
