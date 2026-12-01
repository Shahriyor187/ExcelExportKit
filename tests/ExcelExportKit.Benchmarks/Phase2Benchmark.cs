using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using ClosedXML.Excel;
using ExportFiles.Services;

internal static class Phase2Benchmark
{
    public static async Task RunAsync(string[] args)
    {
        if (args.Length == 4 && args[1] == "generate" && int.TryParse(args[2], out int count) && count is >= 1 and <= 100_000)
        {
            using var book = new XLWorkbook();
            var sheet = book.AddWorksheet("Data");
            string[] headers = ["Id", "Name", "Score", "Active"];
            for (int j = 0; j < headers.Length; j++) sheet.Cell(1, j + 1).Value = headers[j];
            for (int i = 0; i < count; i++)
            {
                sheet.Cell(i + 2, 1).Value = i;
                sheet.Cell(i + 2, 2).Value = "Student " + i.ToString(CultureInfo.InvariantCulture);
                sheet.Cell(i + 2, 3).Value = 800 + i % 800;
                sheet.Cell(i + 2, 4).Value = i % 2 == 0;
            }
            book.SaveAs(args[3]);
            Console.WriteLine(JsonSerializer.Serialize(new { rows = count, bytes = new FileInfo(args[3]).Length }));
            return;
        }

        if (args.Length != 7 || args[1] != "measure" || args[2] is not ("buffered" or "streaming") ||
            args[3] is not ("csv" or "tsv" or "json") || !int.TryParse(args[4], out int rows) || rows is < 1 or > 100_000)
            throw new ArgumentException("Usage: --phase2 measure <buffered|streaming> <csv|tsv|json> <rows> <input.xlsx> <output>");
        var engine = args[2];
        var format = args[3];
        var input = args[5];
        var output = args[6];
        // Warm up with a separate small fixture rather than a full conversion that inflates peak RSS.
        var warm = output + ".warm.xlsx";
        var warmOutput = output + ".warm";
        try
        {
            using (var book = new XLWorkbook())
            {
                var sheet = book.AddWorksheet("Data");
                sheet.Cell("A1").Value = "Id";
                sheet.Cell("A2").Value = 1;
                book.SaveAs(warm);
            }
            await Convert(warm, warmOutput);
            File.Delete(warm);
            File.Delete(warmOutput);
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            using var process = Process.GetCurrentProcess();
            process.Refresh();
            long baseline = process.WorkingSet64;
            long allocated = GC.GetTotalAllocatedBytes(true);
            var timer = Stopwatch.StartNew();
            var result = await Convert(input, output);
            timer.Stop();
            allocated = GC.GetTotalAllocatedBytes(true) - allocated;
            process.Refresh();
            if (result.Summary?.RowsWritten != rows) throw new InvalidDataException("Incorrect conversion summary row count.");
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                engine, format, rows, elapsedMs = timer.Elapsed.TotalMilliseconds,
                rowsPerSecond = rows / timer.Elapsed.TotalSeconds, allocatedBytes = allocated,
                baselineWorkingSetBytes = baseline, peakWorkingSetBytes = process.PeakWorkingSet64,
                outputBytes = result.OutputBytes, dotnet = Environment.Version.ToString(),
                processorCount = Environment.ProcessorCount
            }));
        }
        finally
        {
            File.Delete(warm);
            File.Delete(warmOutput);
        }

        Task<ConversionFileResult> Convert(string source, string target) => engine == "streaming"
            ? ExcelConverter.ConvertStreamingFileAsync(source, target, format,
                new StreamingTableOptions { PreserveJsonTypes = true })
            : ExcelConverter.ConvertFileAsync(source, target, format,
                new ExcelConversionOptions { PreserveJsonTypes = true });
    }
}
