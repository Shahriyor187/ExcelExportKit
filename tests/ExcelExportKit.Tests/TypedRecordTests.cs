using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class TypedRecordTests
{
    private sealed record Student(int Id, string? Name, bool Active);
    private static MemoryStream Workbook()
    {
        var stream = new MemoryStream();
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Id"; sheet.Cell("B1").Value = "Name"; sheet.Cell("C1").Value = "Active";
        sheet.Cell("A2").Value = 1; sheet.Cell("B2").Value = "Amina"; sheet.Cell("C2").Value = true;
        sheet.Cell("A3").Value = -2; sheet.Cell("C3").Value = false;
        sheet.Cell("A5").Value = 3; sheet.Cell("B5").Value = "Sara"; sheet.Cell("C5").Value = true;
        book.SaveAs(stream); stream.Position = 0;
        return stream;
    }
    private static async Task<List<T>> Collect<T>(IAsyncEnumerable<T> rows)
    {
        var result = new List<T>();
        await foreach (var row in rows) result.Add(row);
        return result;
    }
    [Fact]
    public async Task TypedMappingAndSchemaFiltering()
    {
        using var input = Workbook();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var options = new StreamingTableOptions
        {
            SkipEmptyRows = true, ValidationReport = report,
            ColumnMappings = [new(SourceHeader: "Id", OutputHeader: "Key") { Schema = new() { Minimum = 0 } },
                new(SourceHeader: "Name"), new(SourceHeader: "Active")]
        };
        var rows = await Collect(ExcelConverter.ReadRecordsAsync(input,
            r => new Student(r.GetInt32("key"), r.Get<string?>("Name"), r.Get<bool>("Active")), options));
        Assert.Equal(new[] { new Student(1, "Amina", true), new Student(3, "Sara", true) }, rows);
        Assert.Equal(3, Assert.Single(report.Warnings).RowNumber);
        Assert.True(input.CanRead);
    }
    [Fact]
    public async Task RetainedRowsAreStableAndExposePhysicalCoordinates()
    {
        using var input = Workbook();
        var rows = await Collect(ExcelConverter.ReadRecordsAsync(input, r => r));
        Assert.Equal(new long[] { 2, 3, 4, 5 }, rows.Select(r => r.RowNumber));
        Assert.Equal("Amina", rows[0].Get<string>("Name"));
        Assert.Null(rows[1].Get<string?>("Name"));
        Assert.Null(rows[2].Get<double?>("Id"));
        Assert.Throws<InvalidDataException>(() => rows[0].Get<int>("Id"));
        Assert.Throws<KeyNotFoundException>(() => rows[0].Get<string>("Unknown"));
    }
    [Fact]
    public async Task CheckedIntegerConversionRejectsFractionalValue()
    {
        using var input = Workbook();
        await Assert.ThrowsAsync<InvalidDataException>(() => Collect(ExcelConverter.ReadRecordsAsync(input,
            r => r.GetInt32("Id"), new StreamingTableOptions
            { ColumnMappings = [new(SourceHeader: "Id") { ValueConverter = _ => 1.5d }] })));
    }
    [Fact]
    public async Task ZeroWindowDoesNotCallMapper()
    {
        using var input = Workbook();
        var rows = await Collect(ExcelConverter.ReadRecordsAsync<int>(input, _ => throw new InvalidOperationException(),
            new StreamingTableOptions { MaxRows = 0 }));
        Assert.Empty(rows);
    }
    [Fact]
    public async Task MapperFailureIsFatalAndReleasesTemporaryStore()
    {
        using var input = Workbook();
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            await Assert.ThrowsAsync<InvalidOperationException>(() => Collect(ExcelConverter.ReadRecordsAsync<int>(input,
                _ => throw new InvalidOperationException("mapper"), new StreamingTableOptions
                { Reader = new StreamingWorksheetOptions { TemporaryDirectory = dir.FullName } })));
            Assert.Empty(dir.EnumerateFileSystemInfos());
            Assert.True(input.CanRead);
        }
        finally { dir.Delete(true); }
    }
    [Fact]
    public async Task EarlyExitAndCancellation()
    {
        using var input = Workbook();
        using var cts = new CancellationTokenSource();
        await using (var rows = ExcelConverter.ReadRecordsAsync(input, r => r, cancellationToken: cts.Token).GetAsyncEnumerator())
        {
            Assert.True(await rows.MoveNextAsync());
            cts.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => { await rows.MoveNextAsync(); });
        }
        Assert.True(input.CanRead);
    }

    private sealed record Address(string? City, int PostalCode);
    private sealed record Customer(int Id, Address Address);

    [Fact]
    public async Task NestedRecordsAreConstructedFromExplicitGroups()
    {
        using var input = Workbook();
        var options = new StreamingTableOptions
        {
            MaxRows = 1,
            ColumnMappings = [
                new(SourceHeader: "Id"),
                new(SourceHeader: "Name", OutputHeader: "Address.City"),
                new(SourceHeader: "Active", OutputHeader: "Address.PostalCode") { ValueConverter = _ => 100000 }
            ]
        };
        var result = await Collect(ExcelConverter.ReadRecordsAsync(input, r =>
        {
            var address = r.Group("address");
            Assert.Equal(r.RowNumber, address.RowNumber);
            Assert.Equal("Amina", r.Get<string>("Address.City"));
            return new Customer(r.GetInt32("Id"), new Address(address.Get<string>("City"), address.GetInt32("PostalCode")));
        }, options));
        Assert.Equal(new Customer(1, new Address("Amina", 100000)), Assert.Single(result));
    }

    [Fact]
    public async Task GroupsRetainNullValuesAndUseSegmentBoundaries()
    {
        using var input = Workbook();
        var rows = await Collect(ExcelConverter.ReadRecordsAsync(input, r => r,
            new StreamingTableOptions { ColumnMappings = [
                new(SourceHeader: "Name", OutputHeader: "Address.Location.City"),
                new(SourceHeader: "Id", OutputHeader: "Addresses.Id"),
                new(SourceHeader: "Active", OutputHeader: "Address.Active")
            ] }));
        var group = rows[1].Group("Address");
        Assert.Equal(new[] { "Location.City", "Active" }, group.Headers);
        Assert.Null(group.Group("location").Get<string?>("City"));
        Assert.False(group.TryGroup("Missing", out var missing));
        Assert.Null(missing);
        Assert.Throws<KeyNotFoundException>(() => group.Group("Missing"));
        Assert.Equal(2, rows[0].Group("Address").Headers.Count);
        Assert.Equal("Amina", rows[0].Group("Address.Location").Get<string>("City"));
        Assert.Equal("Amina", rows[0].Group("Address").Group("Location").Get<string>("City"));
    }

    [Theory]
    [InlineData("")]
    [InlineData("A..B")]
    [InlineData(".A")]
    [InlineData("A.")]
    public async Task InvalidGroupPrefixesAreRejected(string prefix)
    {
        using var input = Workbook();
        var rows = await Collect(ExcelConverter.ReadRecordsAsync(input, r => r,
            new StreamingTableOptions { MaxRows = 1 }));
        Assert.ThrowsAny<ArgumentException>(() => rows[0].Group(prefix));
    }
}
