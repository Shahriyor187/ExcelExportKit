using System.Buffers.Binary;
using TerraPDF.Helpers;

namespace ExportFiles.Services;

/// <summary>Explicit startup registration of trusted TrueType fonts for professional PDF reports.
/// Registrations are process-wide and retained for the lifetime of the process.</summary>
public static class PdfReportFonts
{
    private const int MaxFontBytes = 16 * 1024 * 1024;
    private const int MaxFamilies = 16;
    private const long MaxTotalBytes = 64L * 1024 * 1024;
    private static readonly object Gate = new();
    private static readonly Dictionary<string, Family> Families = new(StringComparer.OrdinalIgnoreCase);
    private static long registeredBytes;
    private sealed class Family(string name)
    {
        internal string Name { get; } = name;
        internal HashSet<int> Variants { get; } = [];
    }

    /// <summary>Registers one trusted TrueType face from a readable stream, starting at its current position.
    /// Register the regular face first. Does not dispose the stream. Duplicate variants are rejected.</summary>
    public static void Register(string familyName, Stream font, bool bold = false, bool italic = false)
    {
        ArgumentNullException.ThrowIfNull(familyName);
        ArgumentNullException.ThrowIfNull(font);
        if (familyName.Length is < 1 or > 64 || !char.IsAsciiLetter(familyName[0]) ||
            familyName.Any(c => !(char.IsAsciiLetterOrDigit(c) || c is ' ' or '-' or '_')) ||
            familyName != familyName.Trim() || BuiltIn(familyName) is not null ||
            familyName.StartsWith("Times", StringComparison.OrdinalIgnoreCase) ||
            familyName.StartsWith("Courier", StringComparison.OrdinalIgnoreCase) ||
            familyName.StartsWith("Helvetica", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Invalid or reserved PDF font family name.", nameof(familyName));
        if (!font.CanRead) throw new ArgumentException("Font stream must be readable.", nameof(font));
        int variant = (bold ? 1 : 0) | (italic ? 2 : 0);
        lock (Gate)
        {
            bool existing = Families.TryGetValue(familyName, out var family);
            if (!existing && variant != 0)
                throw new ArgumentException("Register the regular font first.", nameof(familyName));
            if (!existing && Families.Count >= MaxFamilies)
                throw new InvalidOperationException("PDF font family limit reached.");
            if (family?.Variants.Contains(variant) == true)
                throw new InvalidOperationException("PDF font variant already registered.");

            long remaining = Math.Min(MaxFontBytes, MaxTotalBytes - registeredBytes);
            if (remaining < 12) throw new InvalidOperationException("PDF font registration byte limit reached.");
            using var buffer = new MemoryStream();
            byte[] chunk = new byte[8192];
            while (true)
            {
                int read = font.Read(chunk, 0, (int)Math.Min(chunk.Length, remaining - buffer.Length + 1));
                if (read == 0) break;
                if (buffer.Length + read > remaining) throw new ArgumentException("Font exceeds registration byte limit.", nameof(font));
                buffer.Write(chunk, 0, read);
            }
            byte[] bytes = buffer.ToArray();
            // Only standalone TrueType sfnt files are supported. Reject collections and CFF.
            if (bytes.Length < 12 || bytes[0] != 0 || bytes[1] != 1 || bytes[2] != 0 || bytes[3] != 0)
                throw new ArgumentException("Expected a standalone TrueType font.", nameof(font));
            ValidateTableDirectory(bytes);
            family ??= new Family(familyName);
            FontFamily.Register(family.Name, bytes, bold, italic);
            family.Variants.Add(variant);
            if (!existing) Families.Add(family.Name, family);
            registeredBytes += bytes.Length;
        }
    }

    // Check directory geometry before invoking the renderer's font parser.
    // This is deliberately not a full TrueType sanitizer.
    private static void ValidateTableDirectory(ReadOnlySpan<byte> bytes)
    {
        int count = BinaryPrimitives.ReadUInt16BigEndian(bytes.Slice(4, 2));
        int directoryEnd = 12 + count * 16;
        if (count is < 1 or > 256 || directoryEnd > bytes.Length)
            throw new ArgumentException("Invalid TrueType table directory.");
        var tags = new HashSet<uint>();
        var ranges = new List<(long Start, long End)>();
        for (int i = 0; i < count; i++)
        {
            var entry = bytes.Slice(12 + i * 16, 16);
            uint tag = BinaryPrimitives.ReadUInt32BigEndian(entry);
            long offset = BinaryPrimitives.ReadUInt32BigEndian(entry.Slice(8, 4));
            long length = BinaryPrimitives.ReadUInt32BigEndian(entry.Slice(12, 4));
            if (!tags.Add(tag) || offset < directoryEnd || offset > bytes.Length ||
                length > bytes.Length - offset || (offset & 3) != 0)
                throw new ArgumentException("Invalid TrueType table entry.");
            if (length != 0) ranges.Add((offset, offset + length));
        }
        ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
        for (int i = 1; i < ranges.Count; i++)
            if (ranges[i].Start < ranges[i - 1].End)
                throw new ArgumentException("Overlapping TrueType tables.");
        // TrueType outline and metrics tables required by this font path.
        foreach (uint required in new uint[]
        {
            0x636D6170, // cmap
            0x68656164, // head
            0x68686561, // hhea
            0x686D7478, // hmtx
            0x6D617870, // maxp
            0x6C6F6361, // loca
            0x676C7966  // glyf
        })
            if (!tags.Contains(required))
                throw new ArgumentException("Required TrueType table is missing.");
    }

    private static string? BuiltIn(string name) =>
        new[] { "Helvetica", "Times", "Courier" }.FirstOrDefault(n => n.Equals(name, StringComparison.OrdinalIgnoreCase));

    internal static string? Resolve(string? name)
    {
        if (name is null) return null;
        if (BuiltIn(name) is string builtIn) return builtIn;
        lock (Gate)
        {
            if (Families.TryGetValue(name, out var family)) return family.Name;
        }
        throw new ArgumentException("Unknown PDF font family. Register a trusted font at startup.", nameof(name));
    }
}
