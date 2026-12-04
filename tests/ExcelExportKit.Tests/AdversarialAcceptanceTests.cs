using ExportFiles.Services;
using ClosedXML.Excel;
using System.IO.Compression;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class AdversarialAcceptanceTests : IDisposable
{
    private readonly string root = Directory.CreateTempSubdirectory().FullName;
    private string Destination => Path.Combine(root, "report");
    private string Source()
    {
        string path = Path.Combine(root, "input.xlsx");
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Id";
        sheet.Cell("A2").Value = 7;
        workbook.SaveAs(path);
        return path;
    }

    private sealed class Provider(Func<Stream, CancellationToken, Task> write) : IExcelFormatProvider
    {
        public string FormatId => "adversarial";
        public Task WriteAsync(Stream input, Stream output, ExcelConversionOptions options, CancellationToken token)
            => write(output, token);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(6)]
    public async Task RecoveredByteLimitViolationCannotPublish(int method)
    {
        File.WriteAllText(Destination, "previous");
        bool rejected = false;
        var registry = new ExcelFormatRegistry(new[] { new Provider(async (output, token) =>
        {
            output.WriteByte(1);
            try
            {
                switch (method)
                {
                    case 0: output.SetLength(9); break;
                    case 1: output.Position = 8; output.WriteByte(2); break;
                    case 2: output.Write(new byte[8], 0, 8); break;
                    case 3: output.Write(new byte[8].AsSpan()); break;
                    case 4: await output.WriteAsync(new byte[8], 0, 8, token); break;
                    case 5: await output.WriteAsync(new byte[8].AsMemory(), token); break;
                    case 6: output.Seek(8, SeekOrigin.Begin); output.WriteByte(2); break;
                }
            }
            catch (IOException) { rejected = true; }
            // Swallow the limit exception and return normally. Publication must still fail.
            output.Position = 0;
        }) });
        await Assert.ThrowsAsync<IOException>(() => registry.ConvertFileAsync(Source(), Destination, "adversarial", maxOutputBytes: 8));
        Assert.True(rejected);
        Assert.Equal("previous", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Fact]
    public async Task ProviderCancellationAfterLastWritePreservesDestination()
    {
        File.WriteAllText(Destination, "previous");
        using var cts = new CancellationTokenSource();
        var registry = new ExcelFormatRegistry(new[] { new Provider(async (output, token) =>
        {
            await output.WriteAsync("new output"u8.ToArray(), token);
            cts.Cancel();
        }) });
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => registry.ConvertFileAsync(Source(), Destination,
            "adversarial", cancellationToken: cts.Token));
        Assert.Equal("previous", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Fact]
    public async Task SeekAndOverwriteWithinBudgetPublishesExactlyEightBytes()
    {
        var registry = new ExcelFormatRegistry(new[] { new Provider((output, _) =>
        {
            output.SetLength(8);
            output.Seek(7, SeekOrigin.Begin);
            output.WriteByte(42);
            output.Position = 0;
            output.WriteByte(7);
            return Task.CompletedTask;
        }) });
        var result = await registry.ConvertFileAsync(Source(), Destination, "adversarial", maxOutputBytes: 8);
        Assert.Equal(8, result.OutputBytes);
        Assert.Equal(new byte[] { 7, 0, 0, 0, 0, 0, 0, 42 }, File.ReadAllBytes(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public async Task ArchiveLimitsRejectBeforeCustomProviderInvocation(int mode)
    {
        string input = Source();
        using (var archive = ZipFile.Open(input, ZipArchiveMode.Update))
        {
            if (mode == 1)
            {
                using var stream = archive.CreateEntry("extra.bin", CompressionLevel.Optimal).Open();
                stream.Write(new byte[256 * 1024]);
            }
            if (mode == 3)
            {
                using var stream = archive.CreateEntry("XL/WORKBOOK.XML").Open();
                stream.WriteByte(1);
            }
        }
        var options = new ExcelConversionOptions
        {
            MaxWorkbookFileBytes = mode == 0 ? 1 : 64L * 1024 * 1024,
            MaxUncompressedWorkbookBytes = mode == 1 ? 128L * 1024 : 256L * 1024 * 1024,
            MaxWorkbookArchiveEntries = mode == 2 ? 1 : 4096
        };
        int calls = 0;
        var registry = new ExcelFormatRegistry(new[] { new Provider((_, _) =>
        { calls++; return Task.CompletedTask; }) });
        File.WriteAllText(Destination, "previous");
        await Assert.ThrowsAsync<InvalidDataException>(() => registry.ConvertFileAsync(input, Destination, "adversarial", options));
        Assert.Equal(0, calls);
        Assert.Equal("previous", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
        using var exclusive = File.Open(input, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Assert.True(exclusive.CanRead);
    }

    [Fact]
    public async Task BufferedProviderCannotWriteToBorrowedInput()
    {
        string path = Source();
        byte[] original = File.ReadAllBytes(path);
        using var input = new MemoryStream(original.ToArray(), writable: true);
        using var output = new MemoryStream();
        var registry = new ExcelFormatRegistry(new[] { new ReadOnlyProbe() });
        await registry.ConvertAsync(input, output, "probe");
        Assert.Equal(original, input.ToArray());
        Assert.True(input.CanWrite);
        Assert.True(input.CanRead);
        Assert.Equal(1, output.Length);
    }

    private sealed class ReadOnlyProbe : IExcelFormatProvider
    {
        public string FormatId => "probe";
        public Task WriteAsync(Stream input, Stream output, ExcelConversionOptions options, CancellationToken token)
        {
            Assert.False(input.CanWrite);
            Assert.Throws<NotSupportedException>(() => input.WriteByte(0));
            Assert.Throws<NotSupportedException>(() => input.SetLength(0));
            input.Dispose();
            output.WriteByte(7);
            return Task.CompletedTask;
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3)]
    public async Task InvalidRowFloodKeepsWarningStorageBounded(int cap)
    {
        const int count = 20000;
        string path = Path.Combine(root, "flood.xlsx");
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Data");
            sheet.Cell("A1").Value = "Value";
            for (int i = 0; i < count; i++) sheet.Cell(i + 2, 1).Value = "secret-" + i;
            workbook.SaveAs(path);
        }
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, cap);
        var result = await ExcelConverter.ConvertStreamingFileAsync(path, Destination, "json", new StreamingTableOptions
        {
            Reader = new StreamingWorksheetOptions { TemporaryDirectory = root },
            ValidationReport = report,
            ColumnMappings = [new("Value") { Schema = new() { MaxLength = 1 } }]
        });
        Assert.Equal(count, result.Summary!.RowsSelected);
        Assert.Equal(0, result.Summary.RowsWritten);
        Assert.Equal(count, result.Summary.InvalidCells);
        Assert.Equal(count, result.Summary.RowsSkippedBySchema);
        Assert.Equal(count - cap, result.Summary.OmittedWarnings);
        Assert.Equal(cap, result.Summary.Warnings.Count);
        Assert.Equal(cap, report.Warnings.Count);
        Assert.DoesNotContain("secret-", System.Text.Json.JsonSerializer.Serialize(result.Summary.Warnings));
        Assert.Equal("[]", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    public void Dispose() => Directory.Delete(root, true);
}
