using ClosedXML.Excel;
using ExportFiles.Services;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class ProjectedProviderTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var s = book.AddWorksheet("Data");
        s.Cell("A1").Value = "Id"; s.Cell("B1").Value = "Name";
        s.Cell("A2").Value = 0; s.Cell("B2").Value = "skip";
        s.Cell("A3").Value = -1; s.Cell("B3").Value = "invalid";
        s.Cell("A4").Value = 7; s.Cell("B4").Value = "private";
        s.Cell("A5").Value = 8; s.Cell("B5").Value = "outside";
        book.SaveAs(path); return path;
    }
    private sealed class Provider : IProjectedExcelFormatProvider
    {
        public string FormatId => "projected";
        public List<Writer> Sessions { get; } = [];
        public bool Fail { get; init; }
        public IProjectedExcelWriter CreateWriter(Stream output)
        { var writer = new Writer(output, Fail); Sessions.Add(writer); return writer; }
    }
    private sealed class Writer(Stream output, bool fail) : IProjectedExcelWriter
    {
        public IReadOnlyList<string>? Headers { get; private set; }
        public List<IReadOnlyList<object?>> Rows { get; } = [];
        public bool Completed { get; private set; }
        public bool Disposed { get; private set; }
        public Task WriteHeaderAsync(IReadOnlyList<string> headers, CancellationToken token)
        { Headers = headers; return Task.CompletedTask; }
        public async Task WriteRowAsync(IReadOnlyList<object?> values, CancellationToken token)
        {
            Rows.Add(values);
            await output.WriteAsync(new byte[] { 7 }, token);
            if (fail) throw new InvalidOperationException("writer failed");
        }
        public Task CompleteAsync(CancellationToken token) { Completed = true; return Task.CompletedTask; }
        public ValueTask DisposeAsync() { Disposed = true; return ValueTask.CompletedTask; }
    }
    private sealed class Progress : IProgress<ExportProgress>
    {
        public long Last { get; private set; }
        public void Report(ExportProgress progress) => Last = progress.RowsWritten;
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task BothEnginesProjectValidateAndMaskBeforeWriter(bool streaming)
    {
        var provider = new Provider();
        var registry = new ExcelFormatRegistry(new[] { provider });
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var progress = new Progress();
        ExcelColumnMapping[] mappings = [new("Name", OutputHeader: "Customer") { ValueConverter = _ => "masked" },
            new("Id", OutputHeader: "Key") { Schema = new() { Minimum = 0 } }];
        using var input = File.OpenRead(Input());
        using var output = new MemoryStream();
        if (streaming)
            await registry.ConvertStreamingAsync(input, output, "projected", new()
            { RowOffset = 1, MaxRows = 2, ColumnMappings = mappings, ValidationReport = report, Progress = progress });
        else
            await registry.ConvertAsync(input, output, "projected", new()
            { RowOffset = 1, MaxRows = 2, ColumnMappings = mappings, ValidationReport = report, Progress = progress });
        var session = Assert.Single(provider.Sessions);
        Assert.Equal(new[] { "Customer", "Key" }, session.Headers);
        Assert.Equal(new object?[] { "masked", 7d }, Assert.Single(session.Rows));
        Assert.Equal(1, report.SkippedRows);
        Assert.Equal(1, progress.Last);
        Assert.True(session.Completed);
        Assert.True(session.Disposed);
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EmptyWindowStillCreatesHeaderAndCompletes(bool streaming)
    {
        var provider = new Provider();
        var registry = new ExcelFormatRegistry(new[] { provider });
        using var input = File.OpenRead(Input());
        using var output = new MemoryStream();
        if (streaming) await registry.ConvertStreamingAsync(input, output, "projected", new() { MaxRows = 0 });
        else await registry.ConvertAsync(input, output, "projected", new() { MaxRows = 0 });
        var session = Assert.Single(provider.Sessions);
        Assert.Equal(new[] { "Id", "Name" }, session.Headers);
        Assert.Empty(session.Rows);
        Assert.True(session.Completed);
        Assert.True(session.Disposed);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FailureDisposesWriterWithoutPublishing(bool streaming)
    {
        var provider = new Provider { Fail = true };
        var registry = new ExcelFormatRegistry(new[] { provider });
        string input = Input(), path = Path.Combine(dir, "result");
        File.WriteAllText(path, "old");
        await Assert.ThrowsAsync<InvalidOperationException>(() => streaming
            ? registry.ConvertStreamingFileAsync(input, path, "projected")
            : registry.ConvertFileAsync(input, path, "projected"));
        var session = Assert.Single(provider.Sessions);
        Assert.False(session.Completed);
        Assert.True(session.Disposed);
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task StreamingFileDispatchRetainsBuiltInsAndCustomByteLimit()
    {
        var provider = new Provider();
        var registry = new ExcelFormatRegistry(new[] { provider });
        string input = Input(), path = Path.Combine(dir, "result");
        var builtIn = await registry.ConvertStreamingFileAsync(input, path, "csv");
        Assert.Equal(4, builtIn.Summary!.RowsWritten);
        var previous = File.ReadAllBytes(path);
        await Assert.ThrowsAnyAsync<IOException>(() => registry.ConvertStreamingFileAsync(input, path,
            "projected", maxOutputBytes: 1));
        Assert.Equal(previous, File.ReadAllBytes(path));
        var result = await registry.ConvertStreamingFileAsync(input, path, "projected", maxOutputBytes: 4);
        Assert.Null(result.Summary);
        Assert.Equal(4, result.OutputBytes);
        Assert.Equal(2, provider.Sessions.Count);
    }
    public void Dispose() => Directory.Delete(dir, true);
}
