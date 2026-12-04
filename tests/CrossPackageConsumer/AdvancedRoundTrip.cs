using System.Text;
using System.Text.Json;
using DataExportPackage;
using ExportFiles.Services;

[GenerateExportMap]
[GenerateExcelRecordMap]
internal partial record TransferRecord
{
    [ExportMapField(Order = 0)]
    public int Id { get; }
    [ExportMapField(Order = 1)]
    public string Name { get; }
    [ExportMapField(Order = 2)]
    public bool Active { get; }
    public string Secret => throw new InvalidOperationException("Unmarked property accessed.");

    [ExcelRecordConstructor]
    public TransferRecord([ExcelMapColumn("Id")] int id,
        [ExcelMapColumn("Name")] string name, [ExcelMapColumn("Active")] bool active)
    { Id = id; Name = name; Active = active; }
}

internal static class AdvancedRoundTrip
{
    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidDataException(message);
    }

    private static async IAsyncEnumerable<TransferRecord> Records()
    {
        yield return new TransferRecord(1, "Ўзбекистон", true);
        await Task.Yield();
        yield return new TransferRecord(2, "  =1+1", false);
        yield return new TransferRecord(3, "A, B", true);
    }

    public static async Task RunAsync()
    {
        string root = Directory.CreateTempSubdirectory("cross-package-").FullName;
        try
        {
            string workbook = Path.Combine(root, "transfer.xlsx");
            string jsonPath = Path.Combine(root, "transfer.json");
            string csvPath = Path.Combine(root, "transfer.csv");
            var map = TransferRecord.GeneratedExportMap;
            Check(map.Columns.SequenceEqual(new[] { "Id", "Name", "Active" }), "Generated field order");
            var prepared = ExportParallel.SelectAsync(Records(), (r, _) =>
                ValueTask.FromResult(new TransferRecord(r.Id + 10, r.Name, r.Active)), 2);
            // Generate a forward-only workbook from the installed DataExport package.
            await using (var output = File.Create(workbook))
                await DataExporter.WriteExcelStreamingAsync(map.ProjectAsync(prepared), output,
                    new StreamingExcelOptions { Columns = map.Columns });
            var typed = new List<TransferRecord>();
            await foreach (var record in ExcelConverter.ReadBoundRecordsAsync<TransferRecord>(
                workbook, TransferRecord.BindExcelRecord)) typed.Add(record);
            Check(typed.Select(r => r.Id).SequenceEqual(new[] { 11, 12, 13 }), "Generated binder order");
            Check(typed[0].Name == "Ўзбекистон" && typed[0].Active &&
                typed[1].Name == "  =1+1" && !typed[1].Active && typed[2].Name == "A, B", "Typed workbook content");

            var registry = new ExcelFormatRegistry();
            var converted = await registry.ConvertStreamingFileAsync(workbook, jsonPath, "json", new StreamingTableOptions
            {
                PreserveJsonTypes = true, JsonNestDottedNames = true, RowOffset = 1, MaxRows = 2,
                ColumnMappings = [new("Id", OutputHeader: "student.id"),
                    new("Name", OutputHeader: "student.name"), new("Active", OutputHeader: "student.active")]
            });
            Check(converted.Summary?.RowsWritten == 2, "Conversion summary");
            using (var document = JsonDocument.Parse(File.ReadAllBytes(jsonPath)))
            {
                var rows = document.RootElement;
                Check(rows.GetArrayLength() == 2 && rows[0].GetProperty("student").GetProperty("id").GetInt32() == 12 &&
                    rows[0].GetProperty("student").GetProperty("name").GetString() == "  =1+1" &&
                    !rows[0].GetProperty("student").GetProperty("active").GetBoolean(), "Nested JSON projection");
            }
            // Feed validated worksheet records directly back into DataExport.
            var transformed = ExcelConverter.ReadParallelRecordsAsync(workbook, (row, _) =>
                ValueTask.FromResult(new TransferRecord(row.GetInt32("Id"), row.Get<string>("Name"), row.Get<bool>("Active"))), 2);
            var result = await DataExporter.WriteDelimitedFileAsync(map.ProjectAsync(transformed), csvPath,
                options: new DataExportOptions { Columns = map.Columns });
            Check(result.Summary?.RowsWritten == 3, "Reverse streaming summary");
            string csv = File.ReadAllText(csvPath).Replace("\r\n", "\n");
            Check(csv == "Id,Name,Active\n11,Ўзбекистон,True\n12,'  =1+1,False\n13,\"A, B\",True\n", "Reverse streaming CSV");
            byte[] previous = File.ReadAllBytes(csvPath);
            try
            {
                await DataExporter.WriteDelimitedFileAsync(map.ProjectAsync(ExcelConverter.ReadParallelRecordsAsync(
                    workbook, (row, _) => ValueTask.FromResult(new TransferRecord(row.GetInt32("Id"),
                        row.Get<string>("Name"), row.Get<bool>("Active"))), 2)), csvPath,
                    options: new DataExportOptions { Columns = map.Columns }, maxOutputBytes: 1);
                throw new InvalidOperationException("Expected output budget rejection.");
            }
            catch (IOException) { }
            Check(previous.SequenceEqual(File.ReadAllBytes(csvPath)), "Previous destination preservation");
            Check(!Directory.EnumerateDirectories(root).Any(), "Staging cleanup");
            Console.WriteLine("Advanced cross-package streaming and generated mapping verified.");
        }
        finally { Directory.Delete(root, true); }
    }
}
