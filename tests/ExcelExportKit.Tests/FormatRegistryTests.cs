using ClosedXML.Excel;
using ExportFiles.Services;
using System.Text;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class FormatRegistryTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Id"; sheet.Cell("A2").Value = 7;
        book.SaveAs(path);
        return path;
    }

    private sealed class Provider(string id, Func<Stream, Stream, ExcelConversionOptions, CancellationToken, Task> write) : IExcelFormatProvider
    {
        public string FormatId => id;
        public Task WriteAsync(Stream input, Stream output, ExcelConversionOptions options, CancellationToken token)
            => write(input, output, options, token);
    }
    private static Provider Text(string id) => new(id, (_, output, _, token) =>
        output.WriteAsync("custom"u8.ToArray(), token).AsTask());

    [Fact]
    public async Task BuiltInDispatchPreservesSummary()
    {
        var registry = new ExcelFormatRegistry();
        Assert.True(registry.Supports("CSV"));
        Assert.Contains("docx", registry.SupportedFormats);
        var result = await registry.ConvertFileAsync(Input(), Path.Combine(dir, "data.csv"), "CSV");
        Assert.Equal(1, result.Summary!.RowsWritten);
        Assert.Contains("7", File.ReadAllText(result.OutputPath));
    }

    [Fact]
    public async Task CustomRegistrationIsLocalAndInputIsPreflightedAndBorrowed()
    {
        var providers = new List<IExcelFormatProvider> { new Provider("Example", async (input, output, options, token) =>
        {
            Assert.True(input.CanRead);
            Assert.False(input.CanWrite);
            Assert.Equal(0, input.Position);
            Assert.NotNull(options.MaxWorkbookFileBytes);
            Assert.Equal("Data", options.WorksheetName);
            input.Dispose();
            await output.WriteAsync("custom"u8.ToArray(), token);
        }) };
        var registry = new ExcelFormatRegistry(providers);
        providers.Clear();
        Assert.False(new ExcelFormatRegistry().Supports("example"));
        Assert.True(registry.Supports("EXAMPLE"));
        using var input = File.OpenRead(Input());
        using var output = new MemoryStream();
        await registry.ConvertAsync(input, output, "example", new() { WorksheetName = "Data" });
        Assert.Equal("custom", Encoding.UTF8.GetString(output.ToArray()));
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData("CSV")]
    [InlineData("DOCX")]
    [InlineData("../txt")]
    public void InvalidRegistrationRejected(string id)
        => Assert.Throws<ArgumentException>(() => new ExcelFormatRegistry(new[] { Text(id) }));

    [Fact]
    public void DuplicateCustomIdsRejected()
        => Assert.Throws<ArgumentException>(() => new ExcelFormatRegistry(new[] { Text("abc"), Text("ABC") }));

    [Fact]
    public async Task CustomPublicationIsBoundedAndUnknownFormatDoesNotTouchDestination()
    {
        var input = Input();
        var registry = new ExcelFormatRegistry(new[] { Text("example") });
        var path = Path.Combine(dir, "output"); File.WriteAllText(path, "old");
        await Assert.ThrowsAnyAsync<IOException>(() => registry.ConvertFileAsync(input, path, "example", maxOutputBytes: 2));
        await Assert.ThrowsAsync<NotSupportedException>(async () => await registry.ConvertFileAsync(input, path, "unknown"));
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
        var result = await registry.ConvertFileAsync(input, path, "example", maxOutputBytes: 6);
        Assert.Null(result.Summary);
        Assert.Equal(6, result.OutputBytes);
        Assert.Equal("custom", File.ReadAllText(path));
    }

    [Fact]
    public async Task InvalidInputAndArchiveLimitFailBeforeProviderInvocation()
    {
        int calls = 0;
        var registry = new ExcelFormatRegistry(new[] { new Provider("example", (_, _, _, _) =>
        { calls++; return Task.CompletedTask; }) });
        using var invalid = new MemoryStream("not a workbook"u8.ToArray());
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<InvalidDataException>(() => registry.ConvertAsync(invalid, output, "example"));
        using var valid = File.OpenRead(Input());
        await Assert.ThrowsAsync<InvalidDataException>(() => registry.ConvertAsync(valid, output, "example",
            new() { MaxUncompressedWorkbookBytes = 1 }));
        Assert.Equal(0, calls);
        Assert.Equal(0, output.Length);
        Assert.True(valid.CanRead);
    }

    [Fact]
    public async Task ProviderFailureCancellationAndSamePathDoNotPublish()
    {
        var input = Input();
        var original = File.ReadAllBytes(input);
        var registry = new ExcelFormatRegistry(new[] { new Provider("fail", async (_, output, _, token) =>
        {
            await output.WriteAsync("partial"u8.ToArray(), token);
            throw new InvalidOperationException("provider failed");
        }) });
        string path = Path.Combine(dir, "output"); File.WriteAllText(path, "old");
        await Assert.ThrowsAsync<InvalidOperationException>(() => registry.ConvertFileAsync(input, path, "fail"));
        await Assert.ThrowsAsync<ArgumentException>(async () => await registry.ConvertFileAsync(input, input, "fail"));
        using var cts = new CancellationTokenSource(); cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
            await registry.ConvertFileAsync(input, path, "fail", cancellationToken: cts.Token));
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Equal(original, File.ReadAllBytes(input));
        Assert.Empty(Directory.GetDirectories(dir));
    }
    public void Dispose() => Directory.Delete(dir, true);
}
