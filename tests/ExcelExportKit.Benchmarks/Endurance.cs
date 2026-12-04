using ExportFiles.Services;
using System.Diagnostics;
using System.Text.Json;

internal static class Endurance
{
    private sealed class Progress(Action<ExportProgress> callback) : IProgress<ExportProgress>
    {
        public void Report(ExportProgress value) => callback(value);
    }

    internal static async Task RunAsync(string[] args)
    {
        if (args.Length != 4 || args[1] is not ("large" or "repeat") ||
            !int.TryParse(args[3], out int count) || count is < 1 or > 1_000_000)
            throw new ArgumentException("Usage: --endurance <large|repeat> <input.xlsx> <rows>");
        string root = Directory.CreateTempSubdirectory("excel-endurance-").FullName;
        string temp = Path.Combine(root, "reader-temp");
        Directory.CreateDirectory(temp);
        string path = Path.Combine(root, "report.csv");
        StreamingTableOptions Options(IProgress<ExportProgress>? progress = null, long? storeBytes = null) => new()
        {
            Reader = new StreamingWorksheetOptions
            {
                LastColumn = 2, LastRow = count + 1, MaxCells = 2L * (count+1),
                MaxSharedStrings = count, MaxSharedStringStoreBytes = storeBytes ?? 64L*1024*1024,
                TemporaryDirectory = temp
            },
            MaxLogicalCells = 2L*(count+1),
            Progress = progress, ProgressIntervalRows = 1000
        };
        void CheckCleanup()
        {
            if (Directory.EnumerateFileSystemEntries(temp).Any() ||
                Directory.EnumerateDirectories(root).Any(d => d != temp))
                throw new InvalidDataException("Temporary reader or staging resources leaked.");
        }
        void VerifyCsv()
        {
            using var reader = File.OpenText(path);
            if (reader.ReadLine() != "Id,Name") throw new InvalidDataException("Header mismatch.");
            for (int i=0; i<count; i++)
                if (reader.ReadLine() != $"{i},Student {i}") throw new InvalidDataException("CSV row mismatch at " + i);
            if (reader.ReadLine() != null) throw new InvalidDataException("Unexpected CSV rows.");
        }
        var results = new List<object>();
        try
        {
            for (int round=0; round<(args[1]=="large"?1:5); round++)
            {
                long started=Stopwatch.GetTimestamp(), allocated=GC.GetTotalAllocatedBytes(true);
                var result = await ExcelConverter.ConvertStreamingFileAsync(args[2], path, "csv", Options());
                if (result.Summary?.RowsWritten != count || result.OutputBytes != new FileInfo(path).Length)
                    throw new InvalidDataException("File summary mismatch.");
                VerifyCsv();
                CheckCleanup();
                int seen=0;
                await foreach (var row in ExcelConverter.ReadParallelRecordsAsync(args[2], (record,_) =>
                    ValueTask.FromResult((record.GetInt32("Id"),record.Get<string>("Name"))),4,Options()))
                {
                    if (row.Item1 != seen || row.Item2 != "Student "+seen)
                        throw new InvalidDataException("Ordered record mismatch.");
                    seen++;
                }
                if (seen!=count) throw new InvalidDataException("Record count mismatch.");
                CheckCleanup();
                if (args[1]=="repeat")
                {
                    using var cts = new CancellationTokenSource();
                    try
                    {
                        await ExcelConverter.ConvertStreamingFileAsync(args[2],path,"csv",
                            Options(new Progress(p => { if(p.RowsWritten>=5000) cts.Cancel(); })),cancellationToken:cts.Token);
                        throw new InvalidOperationException("Expected cancellation.");
                    }
                    catch (OperationCanceledException) when(cts.IsCancellationRequested) { }
                    CheckCleanup();
                    try
                    {
                        await ExcelConverter.ConvertStreamingFileAsync(args[2],path,"csv",Options(),maxOutputBytes:10000);
                        throw new InvalidOperationException("Expected output byte limit.");
                    }
                    catch(IOException) { }
                    CheckCleanup();
                    try
                    {
                        await ExcelConverter.ConvertStreamingFileAsync(args[2],path,"csv",Options(storeBytes:32));
                        throw new InvalidOperationException("Expected shared-string store limit.");
                    }
                    catch(InvalidDataException) { }
                    CheckCleanup();
                    await foreach (var row in ExcelConverter.ReadParallelRecordsAsync(args[2],
                        (record,_)=>ValueTask.FromResult(record.GetInt32("Id")),4,Options()))
                    { if(row!=0) throw new InvalidDataException("Early read mismatch."); break; }
                    CheckCleanup();
                    VerifyCsv();
                }
                File.Delete(path);
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                using var process=Process.GetCurrentProcess();
                long peak=process.PeakWorkingSet64;
                if(peak>1024L*1024*1024) throw new InvalidDataException("Peak working set exceeded 1024 MiB.");
                results.Add(new {round, rows=2L*count, seconds=Stopwatch.GetElapsedTime(started).TotalSeconds,
                    allocatedBytes=GC.GetTotalAllocatedBytes(true)-allocated, liveManagedBytes=GC.GetTotalMemory(false),
                    workingSetBytes=process.WorkingSet64,peakWorkingSetBytes=peak,verified=true});
            }
            Console.WriteLine("ENDURANCE "+JsonSerializer.Serialize(new {mode=args[1],rounds=results}));
        }
        finally { Directory.Delete(root,true); }
    }
}
