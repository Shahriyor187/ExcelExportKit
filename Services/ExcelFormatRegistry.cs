namespace ExportFiles.Services;

/// <summary>A trusted custom workbook conversion implementation. Do not retain either stream
/// after completion. Honor selection options, cancellation and caller stream ownership.</summary>
public interface IExcelFormatProvider
{
    /// <summary>Identifier used to select this provider.</summary>
    string FormatId { get; }
    /// <summary>Converts the input to the requested format in the caller-owned output.</summary>
    Task WriteAsync(Stream input, Stream output, ExcelConversionOptions options, CancellationToken cancellationToken);
}

/// <summary>Immutable, instance-scoped dispatch for built-in and explicitly registered formats.</summary>
public sealed class ExcelFormatRegistry
{
    private static readonly HashSet<string> BuiltIns = new(StringComparer.OrdinalIgnoreCase)
        { "csv", "tsv", "json", "html", "pdf", "docx" };
    private readonly Dictionary<string, IExcelFormatProvider> custom = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Canonical identifiers of built-in and registered formats.</summary>
    public IReadOnlyList<string> SupportedFormats { get; }

    /// <summary>Creates a registry with optional trusted custom providers.</summary>
    public ExcelFormatRegistry(IEnumerable<IExcelFormatProvider>? providers = null)
    {
        if (providers is not null)
            foreach (var provider in providers)
            {
                ArgumentNullException.ThrowIfNull(provider);
                string id = ValidateId(provider.FormatId);
                if (custom.Count >= 64 || BuiltIns.Contains(id) || !custom.TryAdd(id, provider))
                    throw new ArgumentException("Duplicate, reserved or excessive format registrations.", nameof(providers));
            }
        SupportedFormats = Array.AsReadOnly(BuiltIns.Concat(custom.Keys.Select(id => id.ToLowerInvariant()))
            .OrderBy(id => id, StringComparer.Ordinal).ToArray());
    }

    private static string ValidateId(string id)
    {
        ArgumentNullException.ThrowIfNull(id);
        if (id.Length is < 1 or > 32 || !char.IsAsciiLetter(id[0]) ||
            id.Any(c => !(char.IsAsciiLetterOrDigit(c) || c is '-' or '_')))
            throw new ArgumentException("Format ID must be an ASCII identifier of 1 to 32 characters.", nameof(id));
        return id;
    }

    /// <summary>Returns whether a valid format identifier is supported.</summary>
    public bool Supports(string formatId)
    {
        string id = ValidateId(formatId);
        return BuiltIns.Contains(id) || custom.ContainsKey(id);
    }

    /// <summary>Dispatches raw streaming built-ins or a registered projected writer.</summary>
    public Task ConvertStreamingAsync(Stream input, Stream output, string formatId,
        StreamingTableOptions? options = null, CancellationToken cancellationToken = default)
    {
        string id = ValidateId(formatId).ToLowerInvariant();
        if (id is "csv" or "tsv" or "json" or "html")
            return ExcelConverter.ConvertStreamingAsync(input, output, id, options, cancellationToken);
        return ExcelConverter.WriteProjectedAsync(input, output, ResolveProjected(id), options, cancellationToken);
    }

    /// <summary>Dispatches raw streaming built-ins or projected writers with staged publication.</summary>
    public Task<ConversionFileResult> ConvertStreamingFileAsync(string inputFile, string outputFile, string formatId,
        StreamingTableOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        string id = ValidateId(formatId).ToLowerInvariant();
        if (id is "csv" or "tsv" or "json" or "html")
            return ExcelConverter.ConvertStreamingFileAsync(inputFile, outputFile, id, options, maxOutputBytes, cancellationToken);
        return ExcelConverter.WriteProjectedFileAsync(inputFile, outputFile, ResolveProjected(id),
            options, maxOutputBytes, cancellationToken);
    }

    private IProjectedExcelFormatProvider ResolveProjected(string id) =>
        custom.TryGetValue(id, out var provider) && provider is IProjectedExcelFormatProvider projected
            ? projected : throw new NotSupportedException("The requested format does not support projected streaming conversion.");

    private IExcelFormatProvider ResolveCustom(string id) =>
        custom.TryGetValue(id, out var provider) ? provider :
            throw new NotSupportedException("The requested conversion format is not registered.");

    /// <summary>Converts a caller-owned workbook stream to a caller-owned output stream.</summary>
    public Task ConvertAsync(Stream input, Stream output, string formatId,
        ExcelConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(output);
        cancellationToken.ThrowIfCancellationRequested();
        if (ReferenceEquals(input, output))
            throw new ArgumentException("Input and output streams must be distinct.", nameof(output));
        if (!output.CanWrite || output.CanSeek && (output.Position != 0 || output.Length != 0))
            throw new ArgumentException("Output must be writable and, if seekable, empty and positioned at zero.", nameof(output));
        string id = ValidateId(formatId).ToLowerInvariant();
        return id switch
        {
            "csv" => ExcelConverter.ToCSVAsync(input, output, options, cancellationToken),
            "tsv" => ExcelConverter.ToTSVAsync(input, output, options, cancellationToken),
            "json" => ExcelConverter.ToJsonAsync(input, output, options, cancellationToken),
            "html" => ExcelConverter.ToHtmlAsync(input, output, options, cancellationToken),
            "pdf" => ExcelConverter.ToPDFAsync(input, output, options, cancellationToken),
            "docx" => ExcelConverter.ToWordAsync(input, output, options, cancellationToken),
            _ => ExcelConverter.WriteCustomProviderAsync(ResolveCustom(id), input, output, options, cancellationToken)
        };
    }

    /// <summary>Publishes through the safe-file engine; custom providers have no built-in row summary.</summary>
    public Task<ConversionFileResult> ConvertFileAsync(string inputFile, string outputFile, string formatId,
        ExcelConversionOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputFile);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputFile);
        cancellationToken.ThrowIfCancellationRequested();
        string id = ValidateId(formatId);
        string source = Path.GetFullPath(inputFile);
        string destination = Path.GetFullPath(outputFile);
        if (string.Equals(source, destination,
            OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
            throw new ArgumentException("Input and output paths must be distinct.", nameof(outputFile));
        if (BuiltIns.Contains(id))
            return ExcelConverter.ConvertFileAsync(source, destination, id, options, maxOutputBytes, cancellationToken);
        var provider = ResolveCustom(id);
        return SafeFileOutput.WriteAsync(destination, maxOutputBytes, async (output, token) =>
        {
            await using var input = File.OpenRead(source);
            await ExcelConverter.WriteCustomProviderAsync(provider, input, output, options, token).ConfigureAwait(false);
        }, cancellationToken, () => null);
    }
}

public static partial class ExcelConverter
{
    internal static async Task WriteCustomProviderAsync(IExcelFormatProvider provider, Stream input, Stream output,
        ExcelConversionOptions? options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var effective = (options ?? new ExcelConversionOptions()).WithStreamSafetyDefaults();
        ValidateRowWindow(effective);
        ValidateInputLimits(effective);
        await using var lease = await PrepareWorkbookInputAsync(input, effective, token).ConfigureAwait(false);
        ValidateWorkbookInput(lease.Stream, effective, token, rejectDuplicateEntries: true);
        using var borrowed = new BorrowedStream(lease.Stream);
        await provider.WriteAsync(borrowed, output, effective, token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        await output.FlushAsync(token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
    }
}
