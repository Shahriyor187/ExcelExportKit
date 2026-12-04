using ClosedXML.Excel;
using ExportFiles.Services;
using System.Diagnostics;
using System.Diagnostics.Metrics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

[GenerateExcelRecordMap]
internal partial record BenchStudent
{
    public int Id { get; }
    public string Name { get; }
    [ExcelRecordConstructor]
    public BenchStudent([ExcelMapColumn("Id")] int id, [ExcelMapColumn("Name")] string name)
    { Id = id; Name = name; }
}

internal static class Phase5Benchmark
{
    private const int Count = 20000;
    private static BenchStudent Map(ExcelRecord row) => new(row.GetInt32("Id"), row.Get<string>("Name"));
    private static BenchStudent Transform(BenchStudent row)
    {
        uint value = (uint)row.Id;
        for (int i = 0; i < 2000; i++) value = unchecked(value * 1664525u + 1013904223u);
        return new BenchStudent((int)(value & 0x7fffffff), row.Name);
    }
    private static async Task<string> Consume(IAsyncEnumerable<BenchStudent> rows)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        int count = 0;
        await foreach (var row in rows)
        {
            hash.AppendData(Encoding.UTF8.GetBytes(row.Id.ToString(System.Globalization.CultureInfo.InvariantCulture) + "," + row.Name + "\n"));
            count++;
        }
        if (count != Count) throw new InvalidDataException("Row count mismatch.");
        return Convert.ToHexString(hash.GetHashAndReset());
    }
    public static async Task RunAsync()
    {
        string dir = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string input = Path.Combine(dir, "source.xlsx"), output = Path.Combine(dir, "report.csv");
            using (var book = new XLWorkbook())
            {
                var sheet = book.AddWorksheet("Data");
                for (int c = 1; c <= 12; c++) sheet.Cell(1, c).Value = "Extra" + c;
                sheet.Cell(1, 13).Value = "Name"; sheet.Cell(1, 14).Value = "Id";
                for (int i = 0; i < Count; i++)
                {
                    sheet.Cell(i+2, 13).Value = "Student " + i;
                    sheet.Cell(i+2, 14).Value = i;
                }
                book.SaveAs(input);
            }
            async Task<string> FileRun(bool observe)
            {
                using var listener = new MeterListener();
                using var traces = new ActivityListener
                {
                    ShouldListenTo = s => s.Name == ConversionTelemetry.ActivitySourceName,
                    Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllData
                };
                if (observe)
                {
                    listener.InstrumentPublished = (i,l) => { if (i.Meter.Name == ConversionTelemetry.MeterName) l.EnableMeasurementEvents(i); };
                    listener.SetMeasurementEventCallback<long>((_,_,_,_) => {});
                    listener.SetMeasurementEventCallback<double>((_,_,_,_) => {});
                    listener.Start();
                    ActivitySource.AddActivityListener(traces);
                }
                var result = await ExcelConverter.ConvertStreamingFileAsync(input, output, "csv");
                if (result.Summary?.RowsWritten != Count) throw new InvalidDataException("Conversion row count mismatch.");
                return Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(output)));
            }
            var cases = new (string Group, string Name, Func<Task<string>> Run)[]
            {
                ("mapping", "name-lookup", () => Consume(ExcelConverter.ReadRecordsAsync(input, Map))),
                ("mapping", "bound", () => Consume(ExcelConverter.ReadBoundRecordsAsync<BenchStudent>(input, schema =>
                {
                    int id = schema.GetOrdinal("Id"), name = schema.GetOrdinal("Name");
                    return row => new BenchStudent(row.GetInt32(id), row.Get<string>(name));
                }))),
                ("mapping", "generated", () => Consume(ExcelConverter.ReadBoundRecordsAsync<BenchStudent>(input, BenchStudent.BindExcelRecord))),
                ("transform", "sequential", () => Consume(ExcelConverter.ReadRecordsAsync(input, row => Transform(Map(row))))),
                ("transform", "parallel-1", () => Consume(ExcelConverter.ReadParallelRecordsAsync(input, (row,_) => ValueTask.FromResult(Transform(Map(row))), 1))),
                ("transform", "parallel-4", () => Consume(ExcelConverter.ReadParallelRecordsAsync(input, (row,_) => ValueTask.FromResult(Transform(Map(row))), 4))),
                ("telemetry", "no-listener", () => FileRun(false)),
                ("telemetry", "listeners", () => FileRun(true))
            };
            var expected = new Dictionary<string,string>();
            var results = new List<object>();
            foreach (var c in cases)
            {
                string hash = await c.Run();
                if (expected.TryGetValue(c.Group, out var prior) && prior != hash) throw new InvalidDataException("Output mismatch: " + c.Name);
                expected[c.Group] = hash;
            }
            for (int trial = 0; trial < 5; trial++)
            for (int i = 0; i < cases.Length; i++)
            {
                var c = cases[(i+trial)%cases.Length];
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                long allocated = GC.GetTotalAllocatedBytes(true), started = Stopwatch.GetTimestamp();
                string hash = await c.Run();
                double ms = Stopwatch.GetElapsedTime(started).TotalMilliseconds;
                long bytes = GC.GetTotalAllocatedBytes(true)-allocated;
                if (hash != expected[c.Group]) throw new InvalidDataException("Output changed: " + c.Name);
                results.Add(new { c.Group, c.Name, trial, rows = Count, milliseconds = ms, allocatedBytes = bytes, rowsPerSecond = Count*1000/ms, sha256 = hash });
            }
            Console.WriteLine(JsonSerializer.Serialize(new { runtime = Environment.Version.ToString(), processors = Environment.ProcessorCount, results }, new JsonSerializerOptions { WriteIndented = true }));
        }
        finally { Directory.Delete(dir, true); }
    }
}
