using ClosedXML.Excel;
using ExportFiles.Services;
using System.Text.Json;

var root = Path.Combine(Path.GetTempPath(), "ExcelExportKit-consumer-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(root);
try
{
    var source = Path.Combine(root, "sample.xlsx");
    using (var book = new XLWorkbook())
    {
        var ws = book.AddWorksheet("Scores");
        ws.Cell("A1").Value = "Student";
        ws.Cell("B1").Value = "Score";
        ws.Cell("A2").Value = "Amina";
        ws.Cell("B2").Value = 1450;
        ws.Cell("A3").Value = "Ali";
        ws.Cell("B3").Value = 1400;
        book.SaveAs(source);
    }

    var csv = Path.Combine(root, "result.csv");
    var json = Path.Combine(root, "result.json");
    var pdf = Path.Combine(root, "result.pdf");
    var docx = Path.Combine(root, "result.docx");
    var settings = new ExcelConversionOptions
    {
        WorksheetName = "Scores",
        PreserveJsonTypes = true,
        PdfPreserveCellFormatting = true,
        MaxWorkbookFileBytes = 4 * 1024 * 1024,
        MaxUncompressedWorkbookBytes = 8 * 1024 * 1024,
        MaxWorkbookArchiveEntries = 512,
        MaxSelectedCells = 100
    };
    await ExcelConverter.ToCSVAsync(source, csv, settings);
    await ExcelConverter.ToJsonAsync(source, json, settings);
    await ExcelConverter.ToPDFAsync(source, pdf, settings);
    await ExcelConverter.ToWordAsync(source, docx, settings);
    if (!File.ReadAllText(csv).Contains("Amina,1450", StringComparison.Ordinal))
        throw new Exception("CSV consumer output mismatch.");
    using (var data = JsonDocument.Parse(File.ReadAllText(json)))
    {
        if (data.RootElement.GetArrayLength() != 2 ||
            data.RootElement[0].GetProperty("Score").GetInt32() != 1450)
            throw new Exception("Typed JSON consumer output mismatch.");
    }
    var pdfHeader = new byte[5];
    using (var file = File.OpenRead(pdf))
    {
        if (file.Read(pdfHeader) != 5 ||
            System.Text.Encoding.ASCII.GetString(pdfHeader) != "%PDF-")
            throw new Exception("Invalid PDF package output.");
    }
    if (new FileInfo(docx).Length < 100)
        throw new Exception("DOCX package output is missing.");

    var validation = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, maxWarnings: 1);
    var safePath = Path.Combine(root, "safe.json");
    var safe = await ExcelConverter.ConvertFileAsync(source, safePath, "json", new ExcelConversionOptions
    {
        PreserveJsonTypes = true,
        ValidationReport = validation,
        ColumnMappings = [
            new(SourceHeader: "Score", OutputHeader: "Points") { Schema = new() { Minimum = 1420 } },
            new(SourceHeader: "Student") { ValueConverter = _ => "[redacted]" }
        ]
    }, maxOutputBytes: 4096);
    if (safe.Summary is not { RowsSelected: 2, RowsWritten: 1, RowsSkippedBySchema: 1, InvalidCells: 1 } ||
        safe.OutputBytes != new FileInfo(safePath).Length || validation.Warnings.Count != 1)
        throw new Exception("Safe file summary mismatch.");
    using (var result = JsonDocument.Parse(File.ReadAllText(safePath)))
    {
        var row = result.RootElement[0];
        if (result.RootElement.GetArrayLength() != 1 || row.GetProperty("Points").GetDouble() != 1450 ||
            row.GetProperty("Student").GetString() != "[redacted]")
            throw new Exception("Safe file content mismatch.");
    }
    var original = File.ReadAllBytes(safePath);
    try
    {
        await ExcelConverter.ConvertFileAsync(source, safePath, "json", maxOutputBytes: 1);
        throw new Exception("Expected output limit rejection.");
    }
    catch (IOException) { }
    if (!original.SequenceEqual(File.ReadAllBytes(safePath)))
        throw new Exception("Safe operation replaced prior destination on failure.");

    Console.WriteLine("Packed ExcelExportKit consumer OK: " +
        System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription);
}
finally
{
    Directory.Delete(root, recursive: true);
}
