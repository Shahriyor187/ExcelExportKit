using ExportFiles.Services;
using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
CultureInfo.CurrentUICulture = CultureInfo.InvariantCulture;
string mode = args[0];
int count = int.Parse(args[1], CultureInfo.InvariantCulture);
string root = Directory.CreateTempSubdirectory("release-comparison-").FullName;
try
{
    string path = Path.Combine(root, "output." + mode);
    async Task Run(string inputFile)
    {
        await using var input = File.OpenRead(inputFile);
        await using var output = File.Create(path);
        var options = new ExcelConversionOptions { PreserveJsonTypes = true };
        if (mode == "csv") await ExcelConverter.ToCSVAsync(input, output, options);
        else if (mode == "tsv") await ExcelConverter.ToTSVAsync(input, output, options);
        else if (mode == "json") await ExcelConverter.ToJsonAsync(input, output, options);
        else throw new ArgumentException("Unknown workload.");
    }
    await Run(args[3]);
    GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
    using var process = Process.GetCurrentProcess();
    process.Refresh();
    long baseline = process.WorkingSet64, allocated = GC.GetTotalAllocatedBytes(true), start = Stopwatch.GetTimestamp();
    await Run(args[2]);
    double ms = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
    long allocation = GC.GetTotalAllocatedBytes(true) - allocated;
    process.Refresh();
    long peak = process.PeakWorkingSet64, bytes = new FileInfo(path).Length;
    using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    void Verify(int i, double id, string? text)
    {
        if (id != i || text != "Student " + i) throw new InvalidDataException("Row mismatch: " + i);
        hash.AppendData(Encoding.UTF8.GetBytes($"{i}:{text}\n"));
    }
    if (mode == "json")
    {
        await using var input = File.OpenRead(path);
        using var doc = await JsonDocument.ParseAsync(input);
        if (doc.RootElement.GetArrayLength() != count) throw new InvalidDataException("JSON row count mismatch.");
        int i = 0;
        foreach (var row in doc.RootElement.EnumerateArray())
        {
            if (row.EnumerateObject().Count() != 2) throw new InvalidDataException("JSON column count mismatch.");
            Verify(i++, row.GetProperty("Id").GetDouble(), row.GetProperty("Name").GetString());
        }
    }
    else
    {
        char delimiter = mode == "csv" ? ',' : '\t';
        using var reader = File.OpenText(path);
        if (reader.ReadLine() != $"Id{delimiter}Name") throw new InvalidDataException("Header mismatch.");
        for (int i=0; i<count; i++)
        {
            var cells = (reader.ReadLine() ?? throw new InvalidDataException("Missing row.")).Split(delimiter);
            if (cells.Length != 2) throw new InvalidDataException("Unexpected columns.");
            Verify(i, double.Parse(cells[0], CultureInfo.InvariantCulture), cells[1]);
        }
        if (reader.ReadLine() != null) throw new InvalidDataException("Extra row.");
    }
    Console.WriteLine(JsonSerializer.Serialize(new {mode, rows=count, milliseconds=ms, allocatedBytes=allocation,
        baselineWorkingSetBytes=baseline, peakWorkingSetBytes=peak, outputBytes=bytes,
        sha256=Convert.ToHexString(hash.GetHashAndReset()), runtime=Environment.Version.ToString()}));
}
finally { Directory.Delete(root,true); }
