using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class StreamingWorksheetTests
{
    private static MemoryStream Workbook(bool formula = false, bool invalid = false)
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
                new Cell { CellReference = "E2", DataType = CellValues.SharedString, CellValue = new CellValue("0") }
            ) { RowIndex = 2 });
            var last = new Cell { CellReference = invalid ? "A3" : "A5", CellValue = new CellValue("42") };
            if (formula) last.CellFormula = new CellFormula("40+2");
            data.Append(new Row(last) { RowIndex = 5 });
            sheet.Worksheet = new Worksheet(data);
            var strings = book.AddNewPart<SharedStringTablePart>();
            strings.SharedStringTable = new SharedStringTable(new SharedStringItem(new Text("Shared")));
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
}
