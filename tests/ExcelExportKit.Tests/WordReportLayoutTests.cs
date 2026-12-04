using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using ExportFiles.Services;
using Wp = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class WordReportLayoutTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Name"; sheet.Cell("B1").Value = "Score";
        sheet.Cell("A2").Value = "Alice\nSecond line"; sheet.Cell("B2").Value = 1450;
        sheet.Cell("A3").Value = "Bob"; sheet.Cell("B3").Value = 1400;
        book.SaveAs(path);
        return path;
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ProfessionalLayoutIsValidOpenXml(bool streaming)
    {
        var input = Input();
        var output = Path.Combine(dir, "report.docx");
        var options = new ExcelConversionOptions
        {
            DocumentTitle = "Results", WordLandscape = true, WordHeaderText = "School", WordFooterText = "Internal",
            WordReportLayout = new() { Paper = WordReportPaper.Letter, MarginTwips = 720, Subtitle = "December", ColumnWeights = [2, 1] }
        };
        if (streaming)
        {
            await using var source = File.OpenRead(input);
            await ExcelConverter.ToWordAsync(source, output, options);
            Assert.True(source.CanRead);
        }
        else await ExcelConverter.ConvertFileAsync(input, output, "docx", options);
        using var doc = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(doc));
        var main = doc.MainDocumentPart!;
        var document = Assert.IsType<Wp.Document>(main.Document);
        var body = Assert.IsType<Wp.Body>(document.Body);
        var page = body.Descendants<Wp.PageSize>().Single();
        Assert.Equal(15840u, page.Width!.Value);
        Assert.Equal(12240u, page.Height!.Value);
        Assert.Equal(720u, body.Descendants<Wp.PageMargin>().Single().Left!.Value);
        var rows = body.Descendants<Wp.TableRow>().ToArray();
        Assert.Equal(3, rows.Length);
        Assert.Single(rows[0].Descendants<Wp.TableHeader>());
        Assert.All(rows, row => Assert.Single(row.Descendants<Wp.CantSplit>()));
        Assert.Equal("24466B", rows[0].Descendants<Wp.Shading>().First().Fill!.Value);
        Assert.Equal("F1F5F9", rows[2].Descendants<Wp.Shading>().First().Fill!.Value);
        Assert.Equal(new[] { "9600", "4800" }, body.Descendants<Wp.GridColumn>().Select(c => c.Width!.Value));
        Assert.Single(rows[1].Descendants<Wp.Break>());
        Assert.Equal(new[] { "PAGE", "NUMPAGES" }, Assert.IsType<Wp.Footer>(main.FooterParts.Single().Footer).Descendants<Wp.SimpleField>().Select(f => f.Instruction!.Value!.Trim()));
    }

    [Fact]
    public async Task OptionalControlsCanBeDisabled()
    {
        var output = Path.Combine(dir, "report.docx");
        await ExcelConverter.ToWordAsync(Input(), output, new ExcelConversionOptions
        {
            WordReportLayout = new() { ShowPageNumbers = false, RepeatTableHeader = false, PreventRowSplit = false, AlternateRowColor = null }
        });
        using var doc = WordprocessingDocument.Open(output, false);
        var main = doc.MainDocumentPart!;
        Assert.Empty(main.FooterParts);
        var document = Assert.IsType<Wp.Document>(main.Document);
        Assert.Empty(document.Descendants<Wp.TableHeader>());
        Assert.Empty(document.Descendants<Wp.CantSplit>());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public async Task InvalidLayoutPreservesExistingDestination(int kind)
    {
        var output = Path.Combine(dir, "report.docx"); File.WriteAllText(output, "old");
        var layout = kind switch
        {
            0 => new WordReportLayoutOptions { MarginTwips = -1 },
            1 => new WordReportLayoutOptions { ColumnWeights = [1] },
            2 => new WordReportLayoutOptions { HeaderColor = "bad" },
            _ => new WordReportLayoutOptions()
        };
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToWordAsync(Input(), output,
            new ExcelConversionOptions { WordReportLayout = layout, WordColumnWidthTwips = kind == 3 ? 1000 : null }));
        Assert.Equal("old", File.ReadAllText(output));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
