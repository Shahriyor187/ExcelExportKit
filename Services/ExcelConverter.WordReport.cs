using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using System.Globalization;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace ExportFiles.Services;

/// <summary>Supported report paper sizes.</summary>
public enum WordReportPaper
{
    /// <summary>ISO A4 paper.</summary>
    A4,
    /// <summary>US Letter paper.</summary>
    Letter
}

/// <summary>Opt-in DOCX report appearance. Word performs pagination and field calculation.</summary>
public sealed class WordReportLayoutOptions
{
    /// <summary>Paper size of the generated document.</summary>
    public WordReportPaper Paper { get; init; }
    /// <summary>Page margins in twentieths of a point.</summary>
    public int MarginTwips { get; init; } = 1080;
    /// <summary>Header and footer distance from the page edge in twentieths of a point.</summary>
    public int HeaderFooterDistanceTwips { get; init; } = 360;
    /// <summary>Body text size in points.</summary>
    public int BodyFontSizePoints { get; init; } = 10;
    /// <summary>Font family requested from the document viewer; fonts are not embedded.</summary>
    public string? FontFamily { get; init; }
    /// <summary>Optional language tag, such as uz-Latn-UZ or ru-RU.</summary>
    public string? Language { get; init; }
    /// <summary>Title text size in points.</summary>
    public int TitleFontSizePoints { get; init; } = 20;
    /// <summary>Optional report subtitle.</summary>
    public string? Subtitle { get; init; }
    /// <summary>Hexadecimal table header fill color.</summary>
    public string HeaderColor { get; init; } = "#24466B";
    /// <summary>Optional hexadecimal alternating row fill color.</summary>
    public string? AlternateRowColor { get; init; } = "#F1F5F9";
    /// <summary>Hexadecimal table border color.</summary>
    public string BorderColor { get; init; } = "#D5DCE5";
    /// <summary>Repeats the table header on subsequent pages.</summary>
    public bool RepeatTableHeader { get; init; } = true;
    /// <summary>Requests that table rows stay together across page breaks.</summary>
    public bool PreventRowSplit { get; init; } = true;
    /// <summary>Whether to show page numbers.</summary>
    public bool ShowPageNumbers { get; init; } = true;
    /// <summary>Positive relative widths for projected columns. Null divides available width equally.</summary>
    public IReadOnlyList<int>? ColumnWeights { get; init; }
}

public static partial class ExcelConverter
{
    internal static void ValidateWordReportLayout(ExcelConversionOptions options)
    {
        if (options.WordReportLayout is not { } layout) return;
        static bool Color(string? value) => value is { Length: 7 } && value[0] == '#' && value.Skip(1).All(Uri.IsHexDigit);
        if (!Enum.IsDefined(layout.Paper) || layout.MarginTwips is < 360 or > 2880 ||
            layout.HeaderFooterDistanceTwips < 0 || layout.HeaderFooterDistanceTwips >= layout.MarginTwips ||
            layout.BodyFontSizePoints is < 6 or > 24 || layout.TitleFontSizePoints is < 8 or > 36 ||
            !Color(layout.HeaderColor) || !Color(layout.BorderColor) ||
            layout.AlternateRowColor is not null && !Color(layout.AlternateRowColor) ||
            layout.Subtitle?.Length > 512 || options.DocumentTitle?.Length > 512 ||
            options.WordHeaderText?.Length > 512 || options.WordFooterText?.Length > 512)
            throw new ArgumentException("Invalid Word report layout.", nameof(options));
        if (layout.FontFamily is string family && (string.IsNullOrWhiteSpace(family) ||
            family.Length > 128 || family.Any(char.IsControl)))
            throw new ArgumentException("Invalid Word font family.", nameof(options));
        if (layout.Language is string language && (language.Length > 64 ||
            !System.Text.RegularExpressions.Regex.IsMatch(language, @"\A[A-Za-z]{2,8}(-[A-Za-z0-9]{1,8})*\z")))
            throw new ArgumentException("Invalid Word language tag.", nameof(options));
        if (options.WordColumnWidthTwips is not null ||
            !string.Equals(options.WordTableStyle, "TableGrid", StringComparison.Ordinal))
            throw new ArgumentException("Professional Word layout uses direct table styling and relative column widths.", nameof(options));
        if (layout.ColumnWeights is { } weights &&
            (weights.Count is < 1 or > 63 || weights.Any(w => w is < 1 or > 1000)))
            throw new ArgumentException("Invalid Word report column weights.", nameof(options));
    }

    private static string Invariant(int value) => value.ToString(CultureInfo.InvariantCulture);
    private static string Hex(string color) => color[1..];

    private static void WriteProfessionalWordDocument(SelectedWorksheet sheet, string outputPath,
        ExcelConversionOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ValidateWordReportLayout(options);
        var layout = options.WordReportLayout!;
        int columns = sheet.Headers.Count;
        if (columns is < 1 or > 63)
            throw new ArgumentException("Professional Word reports require 1 to 63 projected columns.");
        int pageWidth = layout.Paper == WordReportPaper.Letter ? 12240 : 11906;
        int pageHeight = layout.Paper == WordReportPaper.Letter ? 15840 : 16838;
        if (options.WordLandscape) (pageWidth, pageHeight) = (pageHeight, pageWidth);
        int available = pageWidth - 2 * layout.MarginTwips;
        int[] weights = layout.ColumnWeights?.ToArray() ?? Enumerable.Repeat(1, columns).ToArray();
        if (weights.Length != columns || weights.Any(w => w is < 1 or > 1000))
            throw new ArgumentException("Word report weights must match projected columns.");
        int sum = weights.Sum(), allocated = 0, cumulative = 0;
        var widths = new int[columns];
        // Use cumulative integer division so the widths sum exactly to printable page width.
        for (int i = 0; i < columns; i++)
        {
            cumulative += weights[i];
            int end = (int)((long)available * cumulative / sum);
            widths[i] = end - allocated;
            allocated = end;
            if (widths[i] < 120) throw new ArgumentException("A Word report column is too narrow.");
        }

        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows, sheet.Rows.Count, token);
        using var word = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);
        var main = word.AddMainDocumentPart();
        main.Document = new Wp.Document(new Wp.Body());
        var body = main.Document.Body!;
        Wp.Run TextRun(string value, int size, bool bold = false, string? color = null)
        {
            var properties = new Wp.RunProperties();
            if (layout.FontFamily is string family)
                properties.Append(new Wp.RunFonts { Ascii = family, HighAnsi = family, EastAsia = family, ComplexScript = family });
            if (bold) properties.Append(new Wp.Bold());
            if (color is not null) properties.Append(new Wp.Color { Val = color });
            properties.Append(new Wp.FontSize { Val = Invariant(size * 2) });
            if (layout.FontFamily is not null) properties.Append(new Wp.FontSizeComplexScript { Val = Invariant(size * 2) });
            if (layout.Language is string language) properties.Append(new Wp.Languages { Val = language });
            var run = new Wp.Run(properties);
            // Word requires explicit line breaks; normalize CRLF without losing whitespace.
            var lines = value.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                if (i != 0) run.Append(new Wp.Break());
                run.Append(new Wp.Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve });
            }
            return run;
        }
        if (!string.IsNullOrWhiteSpace(options.DocumentTitle))
            body.Append(new Wp.Paragraph(new Wp.ParagraphProperties(new Wp.KeepNext()),
                TextRun(options.DocumentTitle, layout.TitleFontSizePoints, true)));
        if (!string.IsNullOrWhiteSpace(layout.Subtitle))
            body.Append(new Wp.Paragraph(new Wp.ParagraphProperties(new Wp.KeepNext()),
                TextRun(layout.Subtitle, layout.BodyFontSizePoints, color: "475569")));

        var borders = new Wp.TableBorders(
            new Wp.TopBorder { Val = Wp.BorderValues.Single, Size = 4, Color = Hex(layout.BorderColor) },
            new Wp.LeftBorder { Val = Wp.BorderValues.Single, Size = 4, Color = Hex(layout.BorderColor) },
            new Wp.BottomBorder { Val = Wp.BorderValues.Single, Size = 4, Color = Hex(layout.BorderColor) },
            new Wp.RightBorder { Val = Wp.BorderValues.Single, Size = 4, Color = Hex(layout.BorderColor) },
            new Wp.InsideHorizontalBorder { Val = Wp.BorderValues.Single, Size = 4, Color = Hex(layout.BorderColor) },
            new Wp.InsideVerticalBorder { Val = Wp.BorderValues.Single, Size = 4, Color = Hex(layout.BorderColor) });
        var table = new Wp.Table(new Wp.TableProperties(
            new Wp.TableWidth { Width = Invariant(available), Type = Wp.TableWidthUnitValues.Dxa },
            borders, new Wp.TableLayout { Type = Wp.TableLayoutValues.Fixed }));
        var grid = new Wp.TableGrid();
        foreach (int width in widths) grid.Append(new Wp.GridColumn { Width = Invariant(width) });
        table.Append(grid);
        void AddRow(IReadOnlyList<string> values, bool header, int index)
        {
            token.ThrowIfCancellationRequested();
            var row = new Wp.TableRow();
            var rowProperties = new Wp.TableRowProperties();
            if (layout.PreventRowSplit) rowProperties.Append(new Wp.CantSplit());
            if (header && layout.RepeatTableHeader) rowProperties.Append(new Wp.TableHeader());
            if (rowProperties.HasChildren) row.Append(rowProperties);
            for (int i = 0; i < columns; i++)
            {
                token.ThrowIfCancellationRequested();
                var properties = new Wp.TableCellProperties(new Wp.TableCellWidth
                    { Width = Invariant(widths[i]), Type = Wp.TableWidthUnitValues.Dxa });
                string? fill = header ? layout.HeaderColor : index % 2 == 1 ? layout.AlternateRowColor : null;
                if (fill is not null)
                    properties.Append(new Wp.Shading { Val = Wp.ShadingPatternValues.Clear, Color = "auto", Fill = Hex(fill) });
                row.Append(new Wp.TableCell(properties,
                    new Wp.Paragraph(TextRun(values[i], layout.BodyFontSizePoints, header, header ? "FFFFFF" : null))));
            }
            table.Append(row);
        }

        AddRow(sheet.Headers, true, 0);
        for (int i = 0; i < sheet.Rows.Count; i++)
        {
            AddRow(sheet.Rows[i], false, i);
            progress?.RowWritten();
        }
        body.Append(table);
        var section = new Wp.SectionProperties();
        if (!string.IsNullOrWhiteSpace(options.WordHeaderText))
        {
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new Wp.Header(new Wp.Paragraph(TextRun(options.WordHeaderText, layout.BodyFontSizePoints)));
            header.Header.Save();
            section.Append(new Wp.HeaderReference { Type = Wp.HeaderFooterValues.Default, Id = main.GetIdOfPart(header) });
        }
        if (layout.ShowPageNumbers || !string.IsNullOrWhiteSpace(options.WordFooterText))
        {
            var footer = main.AddNewPart<FooterPart>();
            var paragraph = new Wp.Paragraph(new Wp.ParagraphProperties(new Wp.Justification { Val = Wp.JustificationValues.Center }));
            if (!string.IsNullOrWhiteSpace(options.WordFooterText))
                paragraph.Append(TextRun(options.WordFooterText, layout.BodyFontSizePoints));
            if (layout.ShowPageNumbers)
            {
                paragraph.Append(TextRun(string.IsNullOrWhiteSpace(options.WordFooterText) ? "Page " : "  |  Page ", layout.BodyFontSizePoints));
                paragraph.Append(new Wp.SimpleField(TextRun("1", layout.BodyFontSizePoints)) { Instruction = " PAGE " });
                paragraph.Append(TextRun(" / ", layout.BodyFontSizePoints));
                paragraph.Append(new Wp.SimpleField(TextRun("1", layout.BodyFontSizePoints)) { Instruction = " NUMPAGES " });
            }
            footer.Footer = new Wp.Footer(paragraph);
            footer.Footer.Save();
            section.Append(new Wp.FooterReference { Type = Wp.HeaderFooterValues.Default, Id = main.GetIdOfPart(footer) });
        }
        section.Append(new Wp.PageSize { Width = (uint)pageWidth, Height = (uint)pageHeight,
            Orient = options.WordLandscape ? Wp.PageOrientationValues.Landscape : Wp.PageOrientationValues.Portrait });
        section.Append(new Wp.PageMargin { Top = layout.MarginTwips, Bottom = layout.MarginTwips,
            Left = (uint)layout.MarginTwips, Right = (uint)layout.MarginTwips,
            Header = (uint)layout.HeaderFooterDistanceTwips, Footer = (uint)layout.HeaderFooterDistanceTwips, Gutter = 0 });
        body.Append(section);
        token.ThrowIfCancellationRequested();
        main.Document.Save();
        token.ThrowIfCancellationRequested();
        progress?.Finish();
    }
}
