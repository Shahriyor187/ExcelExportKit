using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class BoundMappingTests
{
    private sealed record Student(int Id, string? Name);
    private static MemoryStream Workbook(bool reversed = false)
    {
        var stream = new MemoryStream();
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        int id = reversed ? 2 : 1, name = reversed ? 1 : 2;
        sheet.Cell(1, id).Value = "Id"; sheet.Cell(1, name).Value = "Name";
        sheet.Cell(2, id).Value = 7; sheet.Cell(2, name).Value = "Amina";
        sheet.Cell(3, id).Value = 8;
        book.SaveAs(stream); stream.Position = 0;
        return stream;
    }

    private static async Task<List<T>> Collect<T>(IAsyncEnumerable<T> rows)
    {
        var results = new List<T>();
        await foreach (var row in rows) results.Add(row);
        return results;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task BindsOnceAndSupportsReorderedColumns(bool reversed)
    {
        using var input = Workbook(reversed);
        int binds = 0, maps = 0;
        var rows = await Collect(ExcelConverter.ReadBoundRecordsAsync<Student>(input, schema =>
        {
            binds++;
            int id = schema.GetOrdinal("id"), name = schema.GetOrdinal("NAME");
            Assert.False(schema.TryGetOrdinal("Missing", out int missing));
            Assert.Equal(-1, missing);
            return row => { maps++; return new Student(row.GetInt32(id), row.Get<string?>(name)); };
        }));
        Assert.Equal(1, binds);
        Assert.Equal(2, maps);
        Assert.Equal(new[] { new Student(7, "Amina"), new Student(8, null) }, rows);
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task BindsAgainstAliasesAndFiltersBeforeMapping()
    {
        using var input = Workbook();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var rows = await Collect(ExcelConverter.ReadBoundRecordsAsync<int>(input, schema =>
        {
            Assert.Equal(new[] { "Student", "Key" }, schema.Headers);
            int id = schema.GetOrdinal("Key");
            return row => row.GetInt32(id);
        }, new StreamingTableOptions
        {
            ColumnMappings = [new(SourceHeader: "Name", OutputHeader: "Student"),
                new(SourceHeader: "Id", OutputHeader: "Key") { Schema = new() { Minimum = 8 } }],
            ValidationReport = report
        }));
        Assert.Equal(8, Assert.Single(rows));
        Assert.Single(report.Warnings);
    }

    [Fact]
    public async Task EmptyWindowStillBindsAndRejectsMissingHeaders()
    {
        using var input = Workbook();
        int binds = 0;
        var result = await Collect(ExcelConverter.ReadBoundRecordsAsync<int>(input, schema =>
        {
            binds++;
            Assert.Equal(0, schema.GetOrdinal("Id"));
            return _ => throw new InvalidOperationException("Must not map");
        }, new StreamingTableOptions { MaxRows = 0 }));
        Assert.Empty(result);
        Assert.Equal(1, binds);
        input.Position = 0;
        await Assert.ThrowsAsync<KeyNotFoundException>(() => Collect(ExcelConverter.ReadBoundRecordsAsync<int>(
            input, schema => { schema.GetOrdinal("Missing"); return _ => 0; },
            new StreamingTableOptions { MaxRows = 0 })));
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task NullMapperFailsAndLeavesInputOpen()
    {
        using var input = Workbook();
        await Assert.ThrowsAsync<ArgumentException>(() => Collect(
            ExcelConverter.ReadBoundRecordsAsync<int>(input, _ => null!)));
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task CancellationReleasesReader()
    {
        using var input = Workbook();
        using var cts = new CancellationTokenSource();
        await using (var rows = ExcelConverter.ReadBoundRecordsAsync<int>(input, schema =>
        {
            int id = schema.GetOrdinal("Id");
            return row => row.GetInt32(id);
        }, cancellationToken: cts.Token).GetAsyncEnumerator())
        {
            Assert.True(await rows.MoveNextAsync());
            Assert.Equal(7, rows.Current);
            cts.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => { await rows.MoveNextAsync(); });
        }
        Assert.True(input.CanRead);
    }
}
