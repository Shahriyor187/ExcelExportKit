using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using ExportFiles.Services;
using Wp = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class ReportFontTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Input()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Name";
        sheet.Cell("A2").Value = "Ўзбекистон — Привет — Ελληνικά";
        book.SaveAs(path);
        return path;
    }

    [Fact]
    public async Task WordPreservesUnicodeAndFontMetadata()
    {
        var path = Path.Combine(dir, "out.docx");
        await ExcelConverter.ToWordAsync(Input(), path, new ExcelConversionOptions
        {
            WordReportLayout = new() { FontFamily = "Noto Sans", Language = "uz-Latn-UZ" }
        });
        using var doc = WordprocessingDocument.Open(path, false);
        Assert.Empty(new OpenXmlValidator().Validate(doc));
        var document = Assert.IsType<Wp.Document>(doc.MainDocumentPart!.Document);
        var body = Assert.IsType<Wp.Body>(document.Body);
        Assert.Contains("Ўзбекистон — Привет — Ελληνικά", body.InnerText);
        Assert.All(body.Descendants<Wp.RunFonts>(), f =>
        {
            Assert.Equal("Noto Sans", f.Ascii!.Value);
            Assert.Equal("Noto Sans", f.ComplexScript!.Value);
        });
        Assert.Contains(body.Descendants<Wp.Languages>(), l => l.Val!.Value == "uz-Latn-UZ");
        Assert.NotEmpty(body.Descendants<Wp.RunFonts>());
    }

    [Fact]
    public async Task CustomPdfFontRendersBothModes()
    {
        // CI installs the fixture explicitly. Local runs without a font fixture
        // still exercise the validation tests below.
        var path = Environment.GetEnvironmentVariable("EXCELEXPORTKIT_TEST_FONT");
        if (string.IsNullOrEmpty(path)) return;
        using var font = File.OpenRead(path);
        PdfReportFonts.Register("ReportFixture", font);
        Assert.True(font.CanRead);
        Assert.Equal("ReportFixture", PdfReportFonts.Resolve("reportfixture"));
        Assert.Throws<InvalidOperationException>(() => PdfReportFonts.Register("ReportFixture", font));
        var input = Input();
        foreach (bool styled in new[] { false, true })
        {
            var output = Path.Combine(dir, $"out-{styled}.pdf");
            await ExcelConverter.ToPDFAsync(input, output, new ExcelConversionOptions
            {
                DocumentTitle = "Привет",
                PdfPreserveCellFormatting = styled,
                PdfReportLayout = new() { FontFamily = "ReportFixture" }
            });
            var pdf = System.Text.Encoding.Latin1.GetString(File.ReadAllBytes(output));
            Assert.StartsWith("%PDF-", pdf);
            Assert.Contains("/FontFile2", pdf);
            Assert.Contains("/ToUnicode", pdf);
        }
    }

    [Fact]
    public void InvalidFontsAreRejectedWithoutTakingOwnership()
    {
        using var invalid = new MemoryStream(new byte[12]);
        Assert.Throws<ArgumentException>(() => PdfReportFonts.Register("InvalidFixture", invalid));
        Assert.True(invalid.CanRead);
        Assert.Throws<ArgumentException>(() => PdfReportFonts.Register("Times", invalid));
        Assert.Throws<ArgumentException>(() => PdfReportFonts.Register("NoRegularFace", invalid, bold: true));
        Assert.Throws<ArgumentException>(() => PdfReportFonts.Resolve("UnknownFixture"));
    }

    [Fact]
    public async Task UnknownFontPreservesDestination()
    {
        var output = Path.Combine(dir, "out.pdf");
        File.WriteAllText(output, "original");
        await Assert.ThrowsAsync<ArgumentException>(() => ExcelConverter.ToPDFAsync(Input(), output,
            new ExcelConversionOptions { PdfReportLayout = new() { FontFamily = "UnknownFixture" } }));
        Assert.Equal("original", File.ReadAllText(output));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
