using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class StreamingWorksheetTests
{
    private static MemoryStream Workbook(bool formula = false, bool invalid = false, string sharedIndex = "0", bool includeTable = true)
    {
        var input = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(input, SpreadsheetDocumentType.Workbook))
        {
            var book = doc.AddWorkbookPart();
            book.Workbook = new Workbook();
            var sheet = book.AddNewPart<WorksheetPart>();
            var data = new SheetData();
            data.Append(new Row(
                new Cell { CellReference = "A2", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("Alpha")) },
                new Cell { CellReference = "C2", CellValue = new CellValue("12.5") },
                new Cell { CellReference = "D2", DataType = CellValues.Boolean, CellValue = new CellValue("1") },
                new Cell { CellReference = "E2", DataType = CellValues.SharedString, CellValue = new CellValue(sharedIndex) }
            ) { RowIndex = 2 });
            var last = new Cell { CellReference = invalid ? "A3" : "A5", CellValue = new CellValue("42") };
            if (formula) last.CellFormula = new CellFormula("40+2");
            data.Append(new Row(last) { RowIndex = 5 });
            sheet.Worksheet = new Worksheet(data);
            if (includeTable)
            {
                var strings = book.AddNewPart<SharedStringTablePart>();
                strings.SharedStringTable = new SharedStringTable(
                    new SharedStringItem(new Text("Shared")),
                    new SharedStringItem(new Run(new Text("  café ") { Space = SpaceProcessingModeValues.Preserve }), new Run(new Text("世界"))),
                    new SharedStringItem(new Text("")));
            }
            book.Workbook.Append(new Sheets(new Sheet { Id = book.GetIdOfPart(sheet), SheetId = 1, Name = "Data" }));
            book.Workbook.Save();
        }
        input.Position = 0;
        return input;
    }

    private static async Task<List<StreamingWorksheetRow>> Read(Stream input, StreamingWorksheetOptions? options = null)
    {
        var result = new List<StreamingWorksheetRow>();
        await foreach (var row in ExcelConverter.ReadRowsStreamingAsync(input, options)) result.Add(row);
        return result;
    }

    [Fact]
    public async Task SparseRowsAndCellsPreserveCoordinatesAndKinds()
    {
        using var input = Workbook();
        var rows = await Read(input);
        Assert.Equal(new[] { 2, 5 }, rows.Select(r => r.RowNumber));
        Assert.Equal(new[] { 1, 3, 4, 5 }, rows[0].Cells.Select(c => c.ColumnNumber));
        Assert.Equal(new[] { StreamingCellKind.Text, StreamingCellKind.Number, StreamingCellKind.Boolean, StreamingCellKind.SharedStringIndex }, rows[0].Cells.Select(c => c.Kind));
        Assert.Equal(new[] { "Alpha", "12.5", "1", "0" }, rows[0].Cells.Select(c => c.RawValue));
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task PhysicalSelectionDoesNotSynthesizeGaps()
    {
        using var input = Workbook();
        var rows = await Read(input, new StreamingWorksheetOptions { WorksheetName = "data", FirstRow = 2, LastRow = 3, FirstColumn = 2, LastColumn = 4 });
        Assert.Equal(new[] { 3, 4 }, Assert.Single(rows).Cells.Select(c => c.ColumnNumber));
    }

    [Fact]
    public async Task FormulaDefaultRejectsAndExplicitOptInReturnsCachedValue()
    {
        using var input = Workbook(formula: true);
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input));
        input.Position = 0;
        var rows = await Read(input, new StreamingWorksheetOptions { AllowCachedFormulas = true });
        Assert.True(Assert.Single(rows[1].Cells).HasFormula);
        Assert.Equal("42", rows[1].Cells[0].RawValue);
    }

    [Fact]
    public async Task RejectsInconsistentCellCoordinates()
    {
        using var input = Workbook(invalid: true);
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input));
    }

    [Fact]
    public async Task EnforcesCellAndArchiveLimits()
    {
        using var input = Workbook();
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input, new StreamingWorksheetOptions { MaxCells = 3 }));
        input.Position = 0;
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input, new StreamingWorksheetOptions { MaxUncompressedWorkbookBytes = 1 }));
    }

    [Fact]
    public async Task EarlyDisposalLeavesBorrowedStreamOpen()
    {
        using var input = Workbook();
        await foreach (var row in ExcelConverter.ReadRowsStreamingAsync(input))
        {
            Assert.Equal(2, row.RowNumber);
            break;
        }
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task CancellationBetweenRows()
    {
        using var input = Workbook();
        using var source = new CancellationTokenSource();
        await using var iterator = ExcelConverter.ReadRowsStreamingAsync(input, cancellationToken: source.Token).GetAsyncEnumerator();
        Assert.True(await iterator.MoveNextAsync());
        source.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => { await iterator.MoveNextAsync(); });
    }

    [Fact]
    public async Task UnknownSheetFails()
    {
        using var input = Workbook();
        await Assert.ThrowsAsync<ArgumentException>(() => Read(input, new StreamingWorksheetOptions { WorksheetName = "missing" }));
    }

    [Fact]
    public async Task PathEnumerationReleasesFileAfterBreak()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(dir.FullName, "input.xlsx");
            using (var input = Workbook()) File.WriteAllBytes(path, input.ToArray());
            await foreach (var row in ExcelConverter.ReadRowsStreamingAsync(path)) { Assert.Equal(2, row.RowNumber); break; }
            using var exclusive = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Assert.True(exclusive.CanRead);
        }
        finally { dir.Delete(true); }
    }

    [Theory]
    [InlineData("0", "Shared")]
    [InlineData("1", "  café 世界")]
    [InlineData("2", "")]
    public async Task ResolvesSharedTextIncludingRichRunsAndEmptyStrings(string id, string expected)
    {
        using var input = Workbook(sharedIndex: id);
        var rows = await Read(input, new StreamingWorksheetOptions { ResolveSharedStrings = true });
        var cell = rows[0].Cells.Single(c => c.ColumnNumber == 5);
        Assert.Equal(StreamingCellKind.Text, cell.Kind);
        Assert.Equal(expected, cell.RawValue);
        Assert.True(input.CanRead);
    }

    [Theory]
    [InlineData("3", true)]
    [InlineData("0", false)]
    public async Task RejectsUnresolvableSharedString(string id, bool table)
    {
        using var input = Workbook(sharedIndex: id, includeTable: table);
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input, new StreamingWorksheetOptions { ResolveSharedStrings = true }));
    }

    [Theory]
    [InlineData(2, 1000, 100)]
    [InlineData(10, 12, 100)]
    [InlineData(10, 1000, 5)]
    public async Task LimitsAndBuildFailureCleanUp(int count, long bytes, int length)
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            using var input = Workbook();
            await Assert.ThrowsAsync<InvalidDataException>(() => Read(input, new StreamingWorksheetOptions
            {
                ResolveSharedStrings = true, MaxSharedStrings = count,
                MaxSharedStringStoreBytes = bytes, MaxSharedStringLength = length,
                TemporaryDirectory = dir.FullName
            }));
            Assert.Empty(dir.EnumerateFileSystemInfos());
            Assert.True(input.CanRead);
        }
        finally { dir.Delete(true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StoreCleanupOnEarlyExitOrCancellation(bool cancel)
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            using var input = Workbook();
            using var cts = new CancellationTokenSource();
            await using (var iterator = ExcelConverter.ReadRowsStreamingAsync(input,
                new StreamingWorksheetOptions { ResolveSharedStrings = true, TemporaryDirectory = dir.FullName },
                cts.Token).GetAsyncEnumerator())
            {
                Assert.True(await iterator.MoveNextAsync());
                Assert.Single(dir.GetDirectories());
                if (cancel)
                {
                    cts.Cancel();
                    await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => { await iterator.MoveNextAsync(); });
                }
            }
            Assert.Empty(dir.EnumerateFileSystemInfos());
            Assert.True(input.CanRead);
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public async Task RawModeDoesNotCreateStoreOrEnforceResolutionLimits()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            using var input = Workbook();
            var rows = await Read(input, new StreamingWorksheetOptions { MaxSharedStrings = 1, TemporaryDirectory = dir.FullName });
            Assert.Equal(StreamingCellKind.SharedStringIndex, rows[0].Cells.Last().Kind);
            Assert.Empty(dir.EnumerateFileSystemInfos());
        }
        finally { dir.Delete(true); }
    }

    [Theory]
    [InlineData("")]
    [InlineData("-1")]
    [InlineData("2147483648")]
    public async Task MalformedSharedIndexFailsWithoutLeakingStore(string index)
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            using var input = Workbook(sharedIndex: index);
            await Assert.ThrowsAsync<InvalidDataException>(() => Read(input, new StreamingWorksheetOptions
            { ResolveSharedStrings = true, TemporaryDirectory = dir.FullName }));
            Assert.Empty(dir.EnumerateFileSystemInfos());
            Assert.True(input.CanRead);
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public async Task MissingSharedIndexValueIsNotSilentlyBlank()
    {
        using var input = Workbook();
        using (var doc = SpreadsheetDocument.Open(input, true))
        {
            var sheet = doc.WorkbookPart!.WorksheetParts.Single();
            var worksheet = Assert.IsType<Worksheet>(sheet.Worksheet);
            var cell = worksheet.Descendants<Cell>().Single(c => c.CellReference?.Value == "E2");
            cell.CellValue = null;
            worksheet.Save();
        }
        input.Position = 0;
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input, new StreamingWorksheetOptions { ResolveSharedStrings = true }));
    }

    [Fact]
    public async Task RejectsOutOfBoundsUnsignedRowIndex()
    {
        using var input = Workbook();
        using (var doc = SpreadsheetDocument.Open(input, true))
        {
            var sheet = doc.WorkbookPart!.WorksheetParts.Single();
            var worksheet = Assert.IsType<Worksheet>(sheet.Worksheet);
            worksheet.Descendants<Row>().Last().RowIndex = uint.MaxValue;
            worksheet.Save();
        }
        input.Position = 0;
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input));
    }

    [Fact]
    public async Task RejectsAmbiguousDuplicateArchiveEntries()
    {
        using var input = Workbook();
        using (var zip = new System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Update, true))
        {
            zip.CreateEntry("xl/workbook.xml");
        }
        input.Position = 0;
        await Assert.ThrowsAsync<InvalidDataException>(() => Read(input));
        Assert.True(input.CanRead);
    }
}
