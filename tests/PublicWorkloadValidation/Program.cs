using System.Globalization;
using System.Text.Json;
using ClosedXML.Excel;
using DataExportPackage;
using ExportFiles.Services;

var records = JsonSerializer.Deserialize<PriceRecord[]>(File.ReadAllText(args[0]))
    ?? throw new InvalidDataException("Missing input records.");
if (records.Length < 100) throw new InvalidDataException("Too few records.");
var root = args[2];
Directory.CreateDirectory(root);
var workbook = Path.Combine(root, "roundtrip.xlsx");
await using (var output = File.Create(workbook))
    await DataExporter.WriteExcelStreamingAsync(Rows(records), output,
        new StreamingExcelOptions { Columns = ["Date", "Price"] });
var outputJson = Path.Combine(root, "roundtrip.json");
var result = await ExcelConverter.ConvertStreamingFileAsync(workbook, outputJson, "json",
    new StreamingTableOptions { PreserveJsonTypes = true });
if (result.Summary?.RowsWritten != records.Length) throw new InvalidDataException("Row count mismatch.");
var actual = JsonSerializer.Deserialize<PriceRecord[]>(File.ReadAllText(outputJson))
    ?? throw new InvalidDataException("Missing round-trip result.");
if (!records.SequenceEqual(actual)) throw new InvalidDataException("Round-trip value or order mismatch.");

using var source = new XLWorkbook(args[1]);
var dateHeader = source.Worksheets.SelectMany(s => s.RowsUsed().Take(50).SelectMany(row => row.CellsUsed()))
    .FirstOrDefault(c => c.DataType == XLDataType.Text && c.GetString().Trim().Equals("Date", StringComparison.OrdinalIgnoreCase))
    ?? throw new InvalidDataException("Date header not found in public workbook.");
var sheet = dateHeader.Worksheet;
var firstRow = dateHeader.Address.RowNumber + 1;
var priceColumn = dateHeader.Address.ColumnNumber + 1;
var expected = sheet.RowsUsed().Where(row => row.RowNumber() >= firstRow)
    .Where(row => row.Cell(priceColumn).DataType == XLDataType.Number)
    .ToDictionary(row => row.RowNumber(), row => row.Cell(priceColumn).GetDouble());
if (expected.Count < 100) throw new InvalidDataException("Too few numeric observations in public workbook.");
var seen = new HashSet<int>();
await foreach (var row in ExcelConverter.ReadRowsStreamingAsync(args[1], new StreamingWorksheetOptions
{
    WorksheetName = sheet.Name, FirstRow = firstRow, FirstColumn = priceColumn, LastColumn = priceColumn,
    ResolveSharedStrings = true, AllowCachedFormulas = true
}))
{
    if (!expected.TryGetValue(row.RowNumber, out var value)) continue;
    var cell = row.Cells.Single(c => c.ColumnNumber == priceColumn);
    if (cell.Kind != StreamingCellKind.Number ||
        !double.TryParse(cell.RawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out var price) ||
        Math.Abs(price - value) > 1e-10 || !seen.Add(row.RowNumber))
        throw new InvalidDataException("Public workbook numeric value mismatch.");
}
if (seen.Count != expected.Count) throw new InvalidDataException("Missing public workbook observations.");
Console.WriteLine(JsonSerializer.Serialize(new { framework = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
    csvRoundTripRecords = records.Length, originalWorkbookNumericObservations = seen.Count, success = true }));
static async IAsyncEnumerable<PriceRecord> Rows(IEnumerable<PriceRecord> values)
{
    foreach (var value in values) yield return value;
    await Task.CompletedTask;
}
sealed record PriceRecord(string Date, double Price);
