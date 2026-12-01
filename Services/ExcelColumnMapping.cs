namespace ExportFiles.Services;

/// <summary>Selects exactly one source column by normalized header or zero-based index, with an optional alias.</summary>
/// <param name="SourceHeader">Case-insensitive normalized source header; null when selecting by index.</param>
/// <param name="SourceIndex">Zero-based index relative to the selected range; null when selecting by header.</param>
/// <param name="OutputHeader">Optional output name; null preserves the normalized source header.</param>
public sealed record ExcelColumnMapping(string? SourceHeader = null, int? SourceIndex = null, string? OutputHeader = null);

public static partial class ExcelConverter
{
    private static (int Index, string Header)[] ResolveColumnProjection(IReadOnlyList<string> headers,
        IReadOnlyList<ExcelColumnMapping>? mappings)
    {
        if (mappings is null)
            return headers.Select((header, index) => (index, header)).ToArray();
        if (mappings.Count == 0)
            throw new ArgumentException("ColumnMappings cannot be empty.", nameof(mappings));
        var lookup = headers.Select((header, index) => (header, index))
            .ToDictionary(x => x.header, x => x.index, StringComparer.OrdinalIgnoreCase);
        var usedSources = new HashSet<int>();
        var usedHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var projection = new (int Index, string Header)[mappings.Count];
        for (int i = 0; i < mappings.Count; i++)
        {
            var map = mappings[i];
            if (map is null || (map.SourceHeader is null) == (map.SourceIndex is null))
                throw new ArgumentException("Choose exactly one source header or index.", nameof(mappings));
            int index;
            if (map.SourceIndex is int selectedIndex)
            {
                if (selectedIndex < 0 || selectedIndex >= headers.Count)
                    throw new ArgumentException("Source column index is outside the selected range.", nameof(mappings));
                index = selectedIndex;
            }
            else if (!lookup.TryGetValue(map.SourceHeader!, out index))
                throw new ArgumentException("Unknown source header.", nameof(mappings));
            var output = map.OutputHeader ?? headers[index];
            if (string.IsNullOrWhiteSpace(output) || !usedSources.Add(index) || !usedHeaders.Add(output))
                throw new ArgumentException("Source columns and nonempty output headers must be unique.", nameof(mappings));
            projection[i] = (index, output);
        }
        return projection;
    }

    private static void RejectLayoutProjection(ExcelConversionOptions options)
    {
        if (options.ColumnMappings is not null || options.HeaderRowNumber is not null)
            throw new ArgumentException("ColumnMappings and HeaderRowNumber are not supported in layout-preserving PDF modes.", nameof(options));
    }
}
