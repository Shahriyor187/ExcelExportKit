using ClosedXML.Excel;
using ExportFiles.Services;
using System.Text;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class HtmlReportTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input()
    {
        var path = Path.Combine(dir, "source.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Name";
        sheet.Cell("B1").Value = "Score";
        sheet.Cell("A2").Value = "<script>alert(1)</script>";
        sheet.Cell("B2").Value = 7;
        sheet.Cell("A3").Value = "A&B";
        sheet.Cell("B3").Value = -1;
        book.SaveAs(path);
        return path;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task BothEnginesEncodeMappedTextAndReportFilteredRows(bool streaming)
    {
        var path = Path.Combine(dir, "report.html");
        var html = new HtmlReportOptions { Title = "<Report>", Subtitle = "A&B", AccentColor = "#123456" };
        ExcelColumnMapping[] maps = [new("Name", OutputHeader: "<Name>"), new("Score") { Schema = new() { Minimum = 0 } }];
        var validation = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var result = streaming
            ? await ExcelConverter.ConvertStreamingFileAsync(Input(), path, "HTML", new StreamingTableOptions
                { HtmlReport = html, ColumnMappings = maps, ValidationReport = validation })
            : await ExcelConverter.ConvertFileAsync(Input(), path, "HTML", new ExcelConversionOptions
                { HtmlReport = html, ColumnMappings = maps, ValidationReport = validation });
        string text = File.ReadAllText(path);
        Assert.Contains("&lt;Report&gt;", text);
        Assert.Contains("&lt;Name&gt;", text);
        Assert.Contains("A&amp;B", text);
        Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", text);
        Assert.DoesNotContain("<script>", text);
        Assert.DoesNotContain("<td>-1</td>", text);
        Assert.Contains("<td>7</td>", text);
        Assert.Contains("Content-Security-Policy", text);
        Assert.Contains("@media screen and (max-width:600px){th{overflow-wrap:normal}}", text);
        Assert.Contains("#123456", text);
        Assert.EndsWith("</html>", text);
        Assert.Equal(2, result.Summary!.RowsSelected);
        Assert.Equal(1, result.Summary.RowsWritten);
        Assert.Equal(1, result.Summary.RowsSkippedBySchema);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ZeroRowsStillWritesHeadersAndKeepsCallerStreamsOpen(bool streaming)
    {
        using var input = File.OpenRead(Input());
        using var output = new MemoryStream();
        if (streaming)
            await ExcelConverter.ConvertStreamingAsync(input, output, "html", new StreamingTableOptions { MaxRows = 0 });
        else await ExcelConverter.ToHtmlAsync(input, output, new ExcelConversionOptions { MaxRows = 0 });
        var html = Encoding.UTF8.GetString(output.ToArray());
        Assert.Contains("<th scope=\"col\">Name</th>", html);
        Assert.DoesNotContain("<td>", html);
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task InvalidThemeAndOversizedCellPreserveDestination(bool streaming)
    {
        var input = Input();
        var output = Path.Combine(dir, "report.html");
        File.WriteAllText(output, "old");
        async Task Convert(HtmlReportOptions html, long? limit = null)
        {
            if (streaming) await ExcelConverter.ConvertStreamingFileAsync(input, output, "html",
                new StreamingTableOptions { HtmlReport = html }, maxOutputBytes: limit);
            else await ExcelConverter.ConvertFileAsync(input, output, "html",
                new ExcelConversionOptions { HtmlReport = html }, maxOutputBytes: limit);
        }
        await Assert.ThrowsAsync<ArgumentException>(() => Convert(new() { AccentColor = "#fff;}" }));
        await Assert.ThrowsAsync<InvalidDataException>(() => Convert(new() { MaxCellCharacters = 10 }));
        await Assert.ThrowsAnyAsync<IOException>(() => Convert(new(), 10));
        Assert.Equal("old", File.ReadAllText(output));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task PathAndAllSheetApisSupportHtml()
    {
        var input = Input();
        var output = Path.Combine(dir, "single.html");
        await ExcelConverter.ToHtmlAsync(input, output);
        Assert.Contains("<td>7</td>", File.ReadAllText(output));
        var batch = await ExcelConverter.ConvertAllSheetsAsync(input, Path.Combine(dir, "batch"), "html");
        Assert.True(Assert.Single(batch).Success);
        Assert.Contains("<td>7</td>", File.ReadAllText(batch[0].OutputFile!));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
