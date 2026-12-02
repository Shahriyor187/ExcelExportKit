using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class WorkbookInspectionTests
{
    private static MemoryStream Input()
    {
        var stream = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = doc.AddWorkbookPart();
            book.Workbook = new Workbook();
            var part = book.AddNewPart<WorksheetPart>();
            var data = new SheetData(
                new Row(new Cell { CellReference = "A2", CellValue = new CellValue("1") },
                    new Cell { CellReference = "C2", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("hello")) }) { RowIndex = 2 },
                new Row(new Cell { CellReference = "A5", DataType = CellValues.Boolean, CellValue = new CellValue("1") },
                    new Cell { CellReference = "B5" },
                    new Cell { CellReference = "C5", DataType = CellValues.Error, CellValue = new CellValue("#N/A") }) { RowIndex = 5 },
                new Row(new Cell { CellReference = "A6", CellFormula = new CellFormula("1+1"), CellValue = new CellValue("2") }) { RowIndex = 6 });
            part.Worksheet = new Worksheet(data);
            var hidden = book.AddNewPart<WorksheetPart>();
            hidden.Worksheet = new Worksheet(new SheetData());
            book.Workbook.Append(new Sheets(
                new Sheet { Name = "Data", SheetId = 1, Id = book.GetIdOfPart(part) },
                new Sheet { Name = "Hidden", SheetId = 2, Id = book.GetIdOfPart(hidden), State = SheetStateValues.Hidden }));
            book.Workbook.Save();
        }
        stream.Position = 0;
        return stream;
    }

    [Fact]
    public async Task MetadataIncludesHiddenSheetsWithoutReadingFormulaCells()
    {
        using var input = Input();
        var result = await ExcelConverter.InspectWorkbookAsync(input);
        Assert.Equal(input.Length, result.WorkbookBytes);
        Assert.Equal(new[] { "Data", "Hidden" }, result.Sheets.Select(s => s.Name));
        Assert.Equal("hidden", result.Sheets[1].Visibility);
        Assert.All(result.Sheets, s => Assert.True(s.IsWorksheet));
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task CountsSparseColumnsAndMixedKindsWithoutReadingBeyondCap()
    {
        using var input = Input();
        var result = await ExcelConverter.InspectWorksheetAsync(input, new() { MaxRows = 2 });
        Assert.Equal(2, result.RowsInspected);
        Assert.True(result.RowLimitReached);
        Assert.Equal(2, result.FirstObservedRow);
        Assert.Equal(5, result.LastObservedRow);
        Assert.Equal(5, result.StoredCells);
        var a = result.Columns[0];
        Assert.Equal(new[] { StreamingCellKind.Number, StreamingCellKind.Boolean }, a.ObservedKinds);
        Assert.Null(a.InferredKind);
        var b = result.Columns[1];
        Assert.Equal(1, b.MissingCells);
        Assert.Equal(1, b.BlankCells);
        Assert.Null(b.InferredKind);
        var c = result.Columns[2];
        Assert.Equal(1, c.ErrorCells);
        Assert.Equal(5, c.MaxTextLength);
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task FormulaPolicyAndCounts()
    {
        using var input = Input();
        await Assert.ThrowsAsync<InvalidDataException>(() => ExcelConverter.InspectWorksheetAsync(input));
        input.Position = 0;
        var result = await ExcelConverter.InspectWorksheetAsync(input,
            new() { Reader = new() { AllowCachedFormulas = true } });
        Assert.Equal(3, result.RowsInspected);
        Assert.Equal(1, result.Columns[0].FormulaCells);
        Assert.False(result.RowLimitReached);
    }

    [Fact]
    public async Task EmptySheetAndColumnLimits()
    {
        using var input = Input();
        var result = await ExcelConverter.InspectWorksheetAsync(input, new() { Reader = new() { WorksheetName = "Hidden" } });
        Assert.Equal(0, result.RowsInspected);
        Assert.Null(result.FirstObservedRow);
        Assert.Empty(result.Columns);
        input.Position = 0;
        await Assert.ThrowsAsync<InvalidDataException>(() => ExcelConverter.InspectWorksheetAsync(input, new() { MaxColumns = 1 }));
    }

    [Fact]
    public async Task MetadataRespectsArchiveLimits()
    {
        using var input = Input();
        await Assert.ThrowsAsync<InvalidDataException>(() => ExcelConverter.InspectWorkbookAsync(input,
            new StreamingWorksheetOptions { MaxUncompressedWorkbookBytes = 1 }));
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task CancellationIsHonored()
    {
        using var input = Input();
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ExcelConverter.InspectWorksheetAsync(input, cancellationToken: cts.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ExcelConverter.InspectWorkbookAsync(input, cancellationToken: cts.Token));
    }
}
