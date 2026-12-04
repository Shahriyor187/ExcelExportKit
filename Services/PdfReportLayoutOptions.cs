namespace ExportFiles.Services;

/// <summary>Supported report paper sizes.</summary>
public enum PdfReportPaper
{
    /// <summary>ISO A4 paper.</summary>
    A4,
    /// <summary>US Letter paper.</summary>
    Letter
}

/// <summary>Opt-in report appearance. Table styling applies to plain PDF mode only.</summary>
public sealed class PdfReportLayoutOptions
{
    /// <summary>Paper size of the generated PDF.</summary>
    public PdfReportPaper Paper { get; init; }
    /// <summary>Page margins in centimetres.</summary>
    public float MarginCentimetres { get; init; } = 1.5f;
    /// <summary>Body text font size.</summary>
    public float BodyFontSize { get; init; } = 9;
    /// <summary>Built-in PDF family or a custom family registered through PdfReportFonts.</summary>
    public string? FontFamily { get; init; }
    /// <summary>Title font size.</summary>
    public float TitleFontSize { get; init; } = 14;
    /// <summary>Optional report subtitle.</summary>
    public string? Subtitle { get; init; }
    /// <summary>Optional text in the page footer.</summary>
    public string? FooterText { get; init; }
    /// <summary>Whether to show page numbers.</summary>
    public bool ShowPageNumbers { get; init; } = true;
    /// <summary>Hexadecimal table header color.</summary>
    public string HeaderColor { get; init; } = "#1a4a8a";
    /// <summary>Optional hexadecimal alternating row color.</summary>
    public string? AlternateRowColor { get; init; }
    /// <summary>Padding inside table cells.</summary>
    public float CellPadding { get; init; } = 5;
    /// <summary>Relative weights used to allocate column widths.</summary>
    public IReadOnlyList<float>? ColumnWeights { get; init; }
}

public static partial class ExcelConverter
{
    private static string ReportHeading(ExcelConversionOptions options) =>
        string.IsNullOrEmpty(options.PdfReportLayout?.Subtitle) ? options.DocumentTitle :
        options.DocumentTitle + "\n" + options.PdfReportLayout.Subtitle;

    internal static void ValidatePdfReportLayout(ExcelConversionOptions options, int? columns = null)
    {
        if (options.PdfReportLayout is not { } layout) return;
        _ = PdfReportFonts.Resolve(layout.FontFamily);
        if (options.PdfUseWorksheetPrintSettings)
            throw new ArgumentException("Custom PDF report layout cannot be combined with worksheet print settings.", nameof(options));
        static bool Within(float value, float min, float max) => float.IsFinite(value) && value >= min && value <= max;
        static bool Color(string? value) => value is { Length: 7 } && value[0] == '#' && value.Skip(1).All(Uri.IsHexDigit);
        if (!Enum.IsDefined(layout.Paper) || !Within(layout.MarginCentimetres, 0.5f, 3) ||
            !Within(layout.BodyFontSize, 6, 18) || !Within(layout.TitleFontSize, 8, 24) ||
            !Within(layout.CellPadding, 0, 12) || !Color(layout.HeaderColor) ||
            layout.AlternateRowColor is not null && !Color(layout.AlternateRowColor) ||
            layout.Subtitle?.Length > 256 || layout.FooterText?.Length > 256 || options.DocumentTitle?.Length > 256)
            throw new ArgumentException("Invalid PDF report layout.", nameof(options));
        if (options.PdfPreserveCellFormatting &&
            (layout.ColumnWeights is not null || layout.AlternateRowColor is not null ||
             layout.HeaderColor != "#1a4a8a" || layout.CellPadding != 5))
            throw new ArgumentException("Custom table styling is only supported in plain PDF mode.", nameof(options));
        if (layout.ColumnWeights is { } weights &&
            (weights.Count is < 1 or > 16_384 || columns.HasValue && weights.Count != columns ||
             weights.Any(w => !Within(w, 0.1f, 100))))
            throw new ArgumentException("Invalid PDF column weights.", nameof(options));
    }
}
