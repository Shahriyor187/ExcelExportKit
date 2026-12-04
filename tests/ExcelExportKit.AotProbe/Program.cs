using ExportFiles.Services;
using System.Runtime.CompilerServices;

if (args.Length != 2 || args[0] is not ("native" or "trimmed"))
    throw new ArgumentException("Expected execution mode and workbook fixture path.");
if ((args[0] == "native") == RuntimeFeature.IsDynamicCodeSupported)
    throw new InvalidOperationException("Unexpected runtime mode.");

await using var input = File.OpenRead(args[1]);
var rows = new List<Student>();
await foreach (var row in ExcelConverter.ReadBoundRecordsAsync(input, Student.BindExcelRecord,
    new StreamingTableOptions { ColumnMappings = [
        new(SourceHeader: "Id", OutputHeader: "Key"), new(SourceHeader: "Name"),
        new(SourceHeader: "Score"), new(SourceHeader: "Active")
    ] }))
    rows.Add(row);
if (rows.Count != 2 || rows[0] != new Student(7, "Ўзбекистон", 1450, true) ||
    rows[1] != new Student(8, null, null, false))
    throw new InvalidDataException("Generated record output mismatch.");
if (!input.CanRead) throw new InvalidOperationException("Input stream was closed.");
Console.WriteLine("PASS: " + args[0] + " generated record extraction");

[GenerateExcelRecordMap]
internal partial record Student
{
    public int Id { get; }
    public string? Name { get; }
    public int? Score { get; }
    public bool Active { get; }

    [ExcelRecordConstructor]
    public Student([ExcelMapColumn("Key")] int id, [ExcelMapColumn("Name")] string? name,
        [ExcelMapColumn("Score")] int? score, [ExcelMapColumn("Active")] bool active)
    { Id = id; Name = name; Score = score; Active = active; }
}
