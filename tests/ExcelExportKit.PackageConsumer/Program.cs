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

    var metadata = await ExcelConverter.InspectWorkbookAsync(source);
    if (metadata.Sheets.Count != 1 || metadata.Sheets[0].Name != "Scores")
        throw new Exception("Workbook metadata mismatch.");
    var inspection = await ExcelConverter.InspectWorksheetAsync(source, new WorksheetInspectionOptions
    {
        Reader = new StreamingWorksheetOptions { FirstRow = 2, ResolveSharedStrings = true }
    });
    if (inspection.RowsInspected != 2 || inspection.Columns[1].InferredKind != StreamingCellKind.Number)
        throw new Exception("Worksheet inspection mismatch.");
    var streaming = new StreamingTableOptions
    {
        PreserveJsonTypes = true, JsonNestDottedNames = true,
        ColumnMappings = [
            new(SourceHeader: "Student", OutputHeader: "Result.Name"),
            new(SourceHeader: "Score", OutputHeader: "Result.Score") { Schema = new() { Minimum = 0 } }
        ]
    };
    var typed = new List<(string Name, int Score)>();
    await foreach (var record in ExcelConverter.ReadRecordsAsync(source, row =>
    {
        var group = row.Group("Result");
        return (group.Get<string>("Name"), group.GetInt32("Score"));
    }, streaming))
        typed.Add(record);
    if (typed.Count != 2 || typed[0] != ("Amina", 1450))
        throw new Exception("Typed extraction mismatch.");
    var streamed = await ExcelConverter.ConvertStreamingFileAsync(source, Path.Combine(root, "nested.json"), "json", streaming);
    using (var result = JsonDocument.Parse(File.ReadAllText(streamed.OutputPath)))
    {
        if (streamed.Summary?.RowsWritten != 2 ||
            result.RootElement[0].GetProperty("Result").GetProperty("Score").GetInt32() != 1450)
            throw new Exception("Hierarchical streaming conversion mismatch.");
    }

    var reportPdf = await ExcelConverter.ConvertFileAsync(source, Path.Combine(root, "professional.pdf"), "pdf",
        new ExcelConversionOptions
        {
            DocumentTitle = "Results",
            PdfReportLayout = new() { Paper = PdfReportPaper.Letter, ColumnWeights = [2, 1],
                FontFamily = "Helvetica", FooterText = "Internal" }
        });
    if (!System.Text.Encoding.ASCII.GetString(File.ReadAllBytes(reportPdf.OutputPath), 0, 5).Equals("%PDF-"))
        throw new Exception("Professional PDF mismatch.");
    var reportWord = await ExcelConverter.ConvertFileAsync(source, Path.Combine(root, "professional.docx"), "docx",
        new ExcelConversionOptions
        {
            DocumentTitle = "Results",
            WordReportLayout = new() { Paper = WordReportPaper.Letter, FontFamily = "DejaVu Sans",
                Language = "en-US", ColumnWeights = [2, 1] }
        });
    using (var archive = System.IO.Compression.ZipFile.OpenRead(reportWord.OutputPath))
    using (var reader = new StreamReader(archive.GetEntry("word/document.xml")!.Open()))
    {
        var content = reader.ReadToEnd();
        if (!content.Contains("DejaVu Sans") || !content.Contains("Amina") || !content.Contains("tblHeader"))
            throw new Exception("Professional DOCX mismatch.");
    }
    var htmlReport = new HtmlReportOptions { Title = "<Results>" };
    foreach (bool forward in new[] { false, true })
    {
        string destination = Path.Combine(root, forward ? "forward.html" : "buffered.html");
        var report = forward
            ? await ExcelConverter.ConvertStreamingFileAsync(source, destination, "html", new() { HtmlReport = htmlReport })
            : await ExcelConverter.ConvertFileAsync(source, destination, "html", new() { HtmlReport = htmlReport });
        if (report.Summary?.RowsWritten != 2 || !File.ReadAllText(destination).Contains("&lt;Results&gt;"))
            throw new Exception("HTML reporting mismatch.");
    }

    var bound = new List<(string Name, int Score)>();
    await foreach (var record in ExcelConverter.ReadBoundRecordsAsync<(string Name, int Score)>(source, schema =>
    {
        int name = schema.GetOrdinal("Student"), score = schema.GetOrdinal("Score");
        return row => (row.Get<string>(name), row.GetInt32(score));
    })) bound.Add(record);
    if (!bound.SequenceEqual(new[] { ("Amina", 1450), ("Ali", 1400) }))
        throw new Exception("Bound mapping mismatch.");
    var parallel = new List<int>();
    await foreach (var score in ExcelConverter.ReadParallelRecordsAsync(source,
        (row, _) => ValueTask.FromResult(row.GetInt32("Score") + 1), 2)) parallel.Add(score);
    if (!parallel.SequenceEqual(new[] {1451, 1401}))
        throw new Exception("Parallel mapping mismatch.");
    var registry = new ExcelFormatRegistry();
    var registryFile = await registry.ConvertStreamingFileAsync(source, Path.Combine(root, "registry.csv"), "csv");
    if (registryFile.Summary?.RowsWritten != 2 || !File.ReadAllText(registryFile.OutputPath).Contains("Amina,1450"))
        throw new Exception("Registry conversion mismatch.");
    var generated = new List<GeneratedStudent>();
    await foreach (var student in ExcelConverter.ReadBoundRecordsAsync(source, GeneratedStudent.BindExcelRecord))
        generated.Add(student);
    if (generated.Count != 2 || generated[0].Name != "Amina" || generated[0].Score != 1450 ||
        generated[1].Name != "Ali" || generated[1].Score != 1400)
        throw new Exception("Installed generator mapping mismatch.");
    if (File.Exists(Path.Combine(AppContext.BaseDirectory, "ExcelExportKit.Generator.dll")))
        throw new Exception("Compiler extension leaked into runtime output.");
    Console.WriteLine("Packed ExcelExportKit consumer OK: " +
        System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription);
}
finally
{
    Directory.Delete(root, recursive: true);
}

[GenerateExcelRecordMap]
internal partial class GeneratedStudent
{
    public string Name { get; }
    public int Score { get; }
    [ExcelRecordConstructor]
    private GeneratedStudent([ExcelMapColumn("Student")] string name, [ExcelMapColumn("Score")] int score)
    { Name = name; Score = score; }
}
