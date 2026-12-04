using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Text.Json;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class SeededWorkbookFuzzTests
{
    private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private sealed record Record(int Id, string? Name, bool? Active);
    private static readonly string[] Tokens =
    [
        "a", " ", ",", ";", "\t", "\"", "\r", "\n", "<", ">", "&", "'", "=", "+", "-", "@",
        "é", "\u0301", "Ўзбекистон", "漢字", "😀", "\u00a0", "مرحبا"
    ];

    private static string Escape(string value) => SecurityElement.Escape(value)!.Replace("\r", "&#13;");
    private static string TextNode(string value) => "<t xml:space=\"preserve\">" + Escape(value) + "</t>";
    private static string Inline(string coordinate, string value) =>
        $"<c r=\"{coordinate}\" t=\"inlineStr\"><is>{TextNode(value)}</is></c>";
    private static string Header() => "<row r=\"1\">" + Inline("A1", "Id") + Inline("B1", "Name") + Inline("C1", "Active") + "</row>";
    private static string Number(string coordinate, string value) => $"<c r=\"{coordinate}\"><v>{value}</v></c>";

    // Generate OPC parts directly, independent of the worksheet libraries under test.
    private static void Workbook(string path, string rows, string sharedItems, bool duplicate = false)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string name, string value)
        {
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(value);
        }
        Entry("[Content_Types].xml", """
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
            </Types>
            """);
        Entry("_rels/.rels", """
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>
            """);
        Entry("xl/workbook.xml", $"""
            <workbook xmlns="{Ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>
            """);
        Entry("xl/_rels/workbook.xml.rels", """
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
            <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
            </Relationships>
            """);
        Entry("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{Ns}\"><sheetData>{rows}</sheetData></worksheet>");
        Entry("xl/sharedStrings.xml", $"<sst xmlns=\"{Ns}\">{sharedItems}</sst>");
        if (duplicate) Entry("XL/WORKSHEETS/SHEET1.XML", "<duplicate/>");
    }

    // Independent strict delimited parser: preserves quoted newlines, doubled quotes,
    // whitespace and empty fields. Does not use any exporter parsing or escaping code.
    private static List<string[]> ParseDelimited(string input, char delimiter)
    {
        var rows = new List<string[]>();
        var fields = new List<string>();
        var field = new StringBuilder();
        bool quoted = false, closed = false, started = false;
        for (int i = 0; i < input.Length; i++)
        {
            char c = input[i];
            if (quoted)
            {
                if (c == '"')
                {
                    if (i + 1 < input.Length && input[i + 1] == '"') { field.Append('"'); i++; }
                    else { quoted = false; closed = true; }
                }
                else field.Append(c);
                continue;
            }
            if (c == delimiter || c is '\r' or '\n')
            {
                fields.Add(field.ToString()); field.Clear(); closed = false; started = false;
                if (c != delimiter)
                {
                    if (c == '\r' && i + 1 < input.Length && input[i + 1] == '\n') i++;
                    rows.Add(fields.ToArray()); fields.Clear();
                }
                continue;
            }
            if (closed) throw new InvalidDataException("Characters after closing quote.");
            if (c == '"')
            {
                if (started) throw new InvalidDataException("Quote inside unquoted field.");
                quoted = true; started = true;
            }
            else { field.Append(c); started = true; }
        }
        if (quoted) throw new InvalidDataException("Unclosed quote.");
        if (started || closed || fields.Count != 0)
        {
            fields.Add(field.ToString());
            rows.Add(fields.ToArray());
        }
        return rows;
    }

    private static string Protected(string? text, bool enabled)
    {
        var value = text ?? "";
        if (!enabled) return value;
        var first = value.FirstOrDefault(c => !char.IsWhiteSpace(c));
        return first is '=' or '+' or '-' or '@' ? "'" + value : value;
    }


    [Theory]
    [InlineData(17)]
    [InlineData(813)]
    [InlineData(2026)]
    [InlineData(65537)]
    public async Task GeneratedWorksheetRoundTrips(int seed)
    {
        var random = new Random(seed);
        string root = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string input = Path.Combine(root, "input.xlsx");
            var rows = new StringBuilder(Header());
            var strings = new StringBuilder();
            var expected = new List<Record>();
            int stringIndex = 0;
            for (int i = 0; i < 256; i++)
            {
                int n = i + 2;
                int id = i % 7 == 0 ? -i-1 : i;
                string? name = i % 11 == 0 ? null :
                    string.Concat(Enumerable.Range(0, random.Next(1, 16)).Select(_ => Tokens[random.Next(Tokens.Length)]));
                bool? active = i % 5 == 0 ? null : random.Next(2) == 0;
                expected.Add(new(id, name, active));
                rows.Append($"<row r=\"{n}\">").Append(Number($"A{n}", id.ToString(CultureInfo.InvariantCulture)));
                if (name is not null)
                {
                    if (i % 2 == 0) rows.Append(Inline($"B{n}", name));
                    else
                    {
                        strings.Append("<si>").Append(TextNode(name)).Append("</si>");
                        rows.Append($"<c r=\"B{n}\" t=\"s\"><v>{stringIndex++}</v></c>");
                    }
                }
                if (active.HasValue) rows.Append($"<c r=\"C{n}\" t=\"b\"><v>{(active.Value ? 1 : 0)}</v></c>");
                rows.Append("</row>");
            }
            Workbook(input, rows.ToString(), strings.ToString());
            int offset = random.Next(0, 20), take = random.Next(200, 237);
            var selected = expected.Skip(offset).Take(take).ToArray();
            var accepted = selected.Where(r => r.Id >= 0).ToArray();
            StreamingTableOptions Options(SchemaValidationReport report, bool protect = true, char delimiter = ',') => new()
            {
                Reader = new StreamingWorksheetOptions { TemporaryDirectory = root },
                RowOffset = offset, MaxRows = take, PreserveJsonTypes = true, JsonNestDottedNames = true,
                CsvDelimiter = delimiter, CsvProtectFormulas = protect,
                ValidationReport = report,
                ColumnMappings = [new("Name", OutputHeader: "record.name"),
                    new("Id", OutputHeader: "record.id") { Schema = new() { Minimum = 0 } },
                    new("Active", OutputHeader: "record.active")]
            };
            var validation = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
            using var output = new MemoryStream();
            await ExcelConverter.ConvertStreamingAsync(input, output, "json", Options(validation));
            using var json = JsonDocument.Parse(output.ToArray());
            Assert.Equal(accepted.Length, json.RootElement.GetArrayLength());
            Assert.Equal(selected.Length - accepted.Length, validation.SkippedRows);
            for (int i = 0; i < accepted.Length; i++)
            {
                var record = json.RootElement[i].GetProperty("record");
                Assert.Equal(accepted[i].Id, record.GetProperty("id").GetInt32());
                Assert.True(accepted[i].Name == record.GetProperty("name").GetString(), $"seed={seed}, row={i}, text");
                bool? active = record.GetProperty("active").ValueKind == JsonValueKind.Null ? null : record.GetProperty("active").GetBoolean();
                Assert.Equal(accepted[i].Active, active);
            }
            Assert.Empty(Directory.GetDirectories(root));

            foreach (char delimiter in new[] { ',', ';', '\t', '|' })
            foreach (bool protect in new[] { false, true })
            {
                using var csv = new MemoryStream();
                await ExcelConverter.ConvertStreamingAsync(input, csv, delimiter == '\t' ? "tsv" : "csv",
                    Options(new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow), protect, delimiter));
                var parsed = ParseDelimited(Encoding.UTF8.GetString(csv.ToArray()), delimiter);
                Assert.Equal(accepted.Length + 1, parsed.Count);
                Assert.Equal(new[] { "record.name", "record.id", "record.active" }, parsed[0]);
                for (int i = 0; i < accepted.Length; i++)
                    Assert.True(parsed[i+1].SequenceEqual(new[] { Protected(accepted[i].Name, protect),
                        accepted[i].Id.ToString(CultureInfo.InvariantCulture), accepted[i].Active?.ToString() ?? "" }),
                        $"seed={seed}, row={i}, delimiter={(int)delimiter}, protect={protect}");
                Assert.True(csv.CanWrite);
                Assert.Empty(Directory.GetDirectories(root));
            }
        }
        finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData(17)]
    [InlineData(813)]
    [InlineData(2026)]
    [InlineData(65537)]
    public async Task GeneratedMalformedWorkbooksPreserveDestination(int seed)
    {
        var random = new Random(seed);
        string root = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string input = Path.Combine(root, "input.xlsx"), output = Path.Combine(root, "out.json");
            File.WriteAllText(output, "previous");
            for (int i = 0; i < 32; i++)
            {
                int id = random.Next(1, 1000000);
                string prefix = Header() + $"<row r=\"2\">{Number("A2", id.ToString(CultureInfo.InvariantCulture))}</row>";
                string cell = (i % 8) switch
                {
                    0 => Number("A4", "42"),
                    1 => Number("XFE3", "42"),
                    2 => Number("A3", "42") + Number("A3", "43"),
                    3 => $"<c r=\"B3\" t=\"s\"><v>{id}</v></c>",
                    4 => "<c r=\"B3\" t=\"s\"><v>2147483648</v></c>",
                    5 => "<c r=\"C3\" t=\"b\"><v>2</v></c>",
                    6 => Number("A3", "1e9999"),
                    _ => Number("A3", "42")
                };
                Workbook(input, prefix + $"<row r=\"3\">{cell}</row>", "<si><t>ok</t></si>", duplicate: i % 8 == 7);
                await Assert.ThrowsAsync<InvalidDataException>(() => ExcelConverter.ConvertStreamingFileAsync(input, output, "json",
                    new StreamingTableOptions { Reader = new StreamingWorksheetOptions { TemporaryDirectory = root }, PreserveJsonTypes = true }));
                Assert.Equal("previous", File.ReadAllText(output));
                Assert.Empty(Directory.GetDirectories(root));
                File.Delete(input);
            }
        }
        finally { Directory.Delete(root, true); }
    }
}
