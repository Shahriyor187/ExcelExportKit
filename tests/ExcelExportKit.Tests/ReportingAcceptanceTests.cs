using ClosedXML.Excel;
using ExportFiles.Services;
using System.Buffers.Binary;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class ReportingAcceptanceTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public void MalformedTrueTypeDirectoryRejectedBeforeRegistration(int mode)
    {
        byte[] bytes = new byte[96];
        bytes[1] = 1;
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(4), mode == 0 ? (ushort)256 : (ushort)2);
        void Entry(int position, uint tag, uint offset, uint length)
        {
            BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(position), tag);
            BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(position+8), offset);
            BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(position+12), length);
        }
        Entry(12, 0x68656164, 48, 24);
        Entry(28, mode == 1 ? 0x68656164u : 0x636D6170u,
            mode == 2 ? uint.MaxValue : mode == 3 ? 64u : 72u,
            mode == 4 ? uint.MaxValue : 16u);
        using var stream = new MemoryStream(bytes);
        string family = "MalformedFixture" + mode;
        Assert.Throws<ArgumentException>(() => PdfReportFonts.Register(family, stream));
        Assert.Throws<ArgumentException>(() => PdfReportFonts.Resolve(family));
        Assert.True(stream.CanRead);
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(false, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public async Task MalformedHtmlConverterTextDoesNotReplaceDestination(bool streaming, int mode)
    {
        string input = Path.Combine(dir, "source.xlsx");
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Data");
            sheet.Cell("A1").Value = "Name"; sheet.Cell("A2").Value = "Alice";
            book.SaveAs(input);
        }
        string output = Path.Combine(dir, "report.html");
        File.WriteAllText(output, "original");
        string invalid = "sensitive" + (mode == 0 ? '\uD800' : mode == 1 ? '\0' : '\u0085');
        ExcelColumnMapping[] maps = [new("Name") { ValueConverter = _ => invalid }];
        async Task Convert()
        {
            if (streaming) await ExcelConverter.ConvertStreamingFileAsync(input, output, "html",
                new StreamingTableOptions { ColumnMappings = maps });
            else await ExcelConverter.ConvertFileAsync(input, output, "html",
                new ExcelConversionOptions { ColumnMappings = maps });
        }
        var error = await Assert.ThrowsAsync<InvalidDataException>(Convert);
        Assert.DoesNotContain("sensitive", error.Message);
        Assert.Equal("original", File.ReadAllText(output));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
