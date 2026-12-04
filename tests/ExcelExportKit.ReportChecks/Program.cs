using ClosedXML.Excel;
using ExportFiles.Services;

if (args.Length != 2) throw new ArgumentException("Expected output directory and trusted DejaVu font directory.");
string root = Path.GetFullPath(args[0]);
Directory.CreateDirectory(root);
string PathFor(string name) => Path.Combine(root, name);

using (var regular = File.OpenRead(Path.Combine(args[1], "DejaVuSans.ttf")))
    PdfReportFonts.Register("VisualFixture", regular);
using (var bold = File.OpenRead(Path.Combine(args[1], "DejaVuSans-Bold.ttf")))
    PdfReportFonts.Register("VisualFixture", bold, bold: true);

string input = PathFor("source.xlsx");
using (var book = new XLWorkbook())
{
    var sheet = book.AddWorksheet("Report");
    sheet.Cell("A1").Value = "Name"; sheet.Cell("B1").Value = "Amount";
    sheet.Range("A1:B1").Style.Fill.BackgroundColor = XLColor.FromHtml("#24466B");
    sheet.Range("A1:B1").Style.Font.FontColor = XLColor.White;
    sheet.Range("A1:B1").Style.Font.Bold = true;
    sheet.Column(1).Width = 36; sheet.Column(2).Width = 18;
    sheet.Cell("A2").Value = "Ўзбекистон";
    sheet.Cell("A3").Value = "<script>window.fixtureExecuted=true</script>";
    sheet.Cell("B2").Value = 1; sheet.Cell("B3").Value = 2;
    for (int i = 3; i <= 100; i++)
    {
        sheet.Cell(i+1, 1).Value = "Row " + i;
        sheet.Cell(i+1, 2).Value = i;
        if (i % 2 == 0) sheet.Range(i+1, 1, i+1, 2).Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
    }
    book.SaveAs(input);
}
foreach (bool styled in new[] { false, true })
{
    await ExcelConverter.ConvertFileAsync(input, PathFor(styled ? "styled.pdf" : "plain.pdf"), "pdf", new()
    {
        DocumentTitle = "Professional report", PdfLandscape = true, PdfPreserveCellFormatting = styled,
        PdfReportLayout = new()
        {
            Paper = PdfReportPaper.Letter, FontFamily = "VisualFixture", Subtitle = "Quarterly results",
            FooterText = "Internal report", MarginCentimetres = 2,
            HeaderColor = styled ? "#1a4a8a" : "#24466B",
            AlternateRowColor = styled ? null : "#F1F5F9", ColumnWeights = styled ? null : [2, 1]
        }
    });
}
await ExcelConverter.ConvertFileAsync(input, PathFor("word.docx"), "docx", new()
{
    DocumentTitle = "Professional report", WordLandscape = true,
    WordHeaderText = "Company reporting", WordFooterText = "Internal report",
    WordReportLayout = new()
    {
        Paper = WordReportPaper.Letter, FontFamily = "DejaVu Sans", Language = "uz-Latn-UZ",
        Subtitle = "Quarterly results", ColumnWeights = [2, 1], MarginTwips = 1080
    }
});
var html = new HtmlReportOptions { Title = "Browser report", Subtitle = "Unicode and print", AccentColor = "#24466B" };
await ExcelConverter.ConvertFileAsync(input, PathFor("buffered.html"), "html", new() { HtmlReport = html });
await ExcelConverter.ConvertStreamingFileAsync(input, PathFor("streaming.html"), "html", new() { HtmlReport = html });
