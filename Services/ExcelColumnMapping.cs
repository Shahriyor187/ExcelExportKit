using System.Globalization;

namespace ExportFiles.Services;

/// <summary>Selects exactly one source column by normalized header or zero-based index, with an optional alias.</summary>
/// <param name="SourceHeader">Case-insensitive normalized source header; null when selecting by index.</param>
/// <param name="SourceIndex">Zero-based index relative to the selected range; null when selecting by header.</param>
/// <param name="OutputHeader">Optional output name; null preserves the normalized source header.</param>
public sealed record ExcelColumnMapping(string? SourceHeader = null, int? SourceIndex = null, string? OutputHeader = null)
{
    /// <summary>Optional synchronous transformation, including null. Exceptions propagate.</summary>
    public Func<object?, object?>? ValueConverter { get; init; }
    /// <summary>Explicit .NET format string; produces text in every format.</summary>
    public string? Format { get; init; }
    /// <summary>Optional text formatting culture; specifying it produces text.</summary>
    public CultureInfo? Culture { get; init; }
    /// <summary>Replacement for null after conversion.</summary>
    public string? NullText { get; init; }
    /// <summary>Target zone for UTC DateTime or DateTimeOffset values.</summary>
    public TimeZoneInfo? TimeZone { get; init; }

    /// <summary>Optional strict validation of the original native cell value before conversion.</summary>
    public ColumnSchema? Schema { get; init; }

    internal bool HasValuePolicy => ValueConverter is not null || Format is not null ||
        Culture is not null || NullText is not null || TimeZone is not null;

    internal object? Transform(object? value)
    {
        if (!HasValuePolicy) return value;
        if (value is DBNull) value = null;
        if (ValueConverter is not null) value = ValueConverter(value);
        if (value is null or DBNull) return NullText;
        if (TimeZone is not null)
            value = value switch
            {
                DateTimeOffset offset => TimeZoneInfo.ConvertTime(offset, TimeZone),
                DateTime date when date.Kind == DateTimeKind.Utc => TimeZoneInfo.ConvertTime(new DateTimeOffset(date), TimeZone),
                _ => throw new ArgumentException("Time zone conversion requires UTC DateTime or DateTimeOffset.")
            };
        if (Format is null && Culture is null) return value;
        var culture = Culture ?? CultureInfo.InvariantCulture;
        if (value is IFormattable formattable) return formattable.ToString(Format, culture);
        if (Format is not null) throw new FormatException("A format string requires an IFormattable value.");
        return Convert.ToString(value, culture);
    }
}

public static partial class ExcelConverter
{
    private static (int Index, string Header, ExcelColumnMapping? Mapping)[] ResolveColumnProjection(IReadOnlyList<string> headers,
        IReadOnlyList<ExcelColumnMapping>? mappings)
    {
        if (mappings is null)
            return headers.Select((header, index) => (index, header, (ExcelColumnMapping?)null)).ToArray();
        if (mappings.Count == 0)
            throw new ArgumentException("ColumnMappings cannot be empty.", nameof(mappings));
        var lookup = headers.Select((header, index) => (header, index))
            .ToDictionary(x => x.header, x => x.index, StringComparer.OrdinalIgnoreCase);
        var usedSources = new HashSet<int>();
        var usedHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var projection = new (int Index, string Header, ExcelColumnMapping? Mapping)[mappings.Count];
        for (int i = 0; i < mappings.Count; i++)
        {
            var map = mappings[i];
            if (map is null || (map.SourceHeader is null) == (map.SourceIndex is null))
                throw new ArgumentException("Choose exactly one source header or index.", nameof(mappings));
            map.Schema?.ValidateDefinition();
            int index;
            if (map.SourceIndex is int selectedIndex)
            {
                if (selectedIndex < 0 || selectedIndex >= headers.Count)
                {
                    if (map.Schema?.Required == true)
                        throw new SchemaValidationException(SchemaErrorCode.MissingField, 0, $"Index {selectedIndex}");
                    throw new ArgumentException("Source column index is outside the selected range.", nameof(mappings));
                }
                index = selectedIndex;
            }
            else if (!lookup.TryGetValue(map.SourceHeader!, out index))
            {
                if (map.Schema?.Required == true)
                    throw new SchemaValidationException(SchemaErrorCode.MissingField, 0, map.SourceHeader!);
                throw new ArgumentException("Unknown source header.", nameof(mappings));
            }
            var output = map.OutputHeader ?? headers[index];
            if (string.IsNullOrWhiteSpace(output) || !usedSources.Add(index) || !usedHeaders.Add(output))
                throw new ArgumentException("Source columns and nonempty output headers must be unique.", nameof(mappings));
            projection[i] = (index, output, map);
        }
        return projection;
    }

    private static void RejectLayoutProjection(ExcelConversionOptions options)
    {
        if (options.ColumnMappings is not null || options.HeaderRowNumber is not null)
            throw new ArgumentException("ColumnMappings and HeaderRowNumber are not supported in layout-preserving PDF modes.", nameof(options));
    }
}
