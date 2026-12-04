using System.Buffers.Binary;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExportFiles.Services;

public static partial class ExcelConverter
{
    // Fixed-width on-disk index: 8-byte offset + 4-byte byte length per entry.
    // No in-memory table, index list or unbounded cache.
    private sealed class SharedStringStore : IDisposable
    {
        private const int RecordSize = 12;
        private static readonly UTF8Encoding Utf8 = new(false, true);
        private readonly string directory;
        private readonly FileStream index;
        private readonly FileStream data;
        private int count;
        private SharedStringStore(string directory, FileStream index, FileStream data)
        {
            this.directory = directory;
            this.index = index;
            this.data = data;
        }

        internal static SharedStringStore Build(SharedStringTablePart part, StreamingWorksheetOptions options, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var directory = CreatePrivateStageDirectory(options.TemporaryDirectory ?? Path.GetTempPath());
            FileStream? index = null, data = null;
            try
            {
                index = OpenStoreFile(Path.Combine(directory, "index"));
                data = OpenStoreFile(Path.Combine(directory, "text"));
                var store = new SharedStringStore(directory, index, data);
                using var reader = OpenXmlReader.Create(part);
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested();
                    if (!reader.IsStartElement || reader.ElementType != typeof(SharedStringItem)) continue;
                    if (store.count >= options.MaxSharedStrings)
                        throw new InvalidDataException("Shared string count exceeds configured limit.");
                    var item = reader.LoadCurrentElement() as SharedStringItem
                        ?? throw new InvalidDataException("Shared string item could not be read.");
                    // Exclude phonetic annotation text, preserve whitespace and rich text run order.
                    var text = string.Concat(item.ChildElements.Select(e => e is Text t ? t.Text : e is Run run ? run.Text?.Text : null));
                    if (text.Length > options.MaxSharedStringLength)
                        throw new InvalidDataException("Shared string length exceeds configured limit.");
                    store.Add(text, options.MaxSharedStringStoreBytes, token);
                }
                token.ThrowIfCancellationRequested();
                index.Flush();
                data.Flush();
                return store;
            }
            catch
            {
                try { index?.Dispose(); }
                finally { try { data?.Dispose(); } finally { Cleanup(directory); } }
                throw;
            }
        }

        private static FileStream OpenStoreFile(string path)
        {
            var options = new FileStreamOptions
            {
                Mode = FileMode.CreateNew, Access = FileAccess.ReadWrite, Share = FileShare.None,
                BufferSize = 8192, Options = FileOptions.DeleteOnClose
            };
            if (!OperatingSystem.IsWindows())
                options.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
            return new FileStream(path, options);
        }

        private void Add(string value, long budget, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            int bytes = Utf8.GetByteCount(value);
            long used = checked(index.Length + data.Length);
            if (used > budget || RecordSize > budget - used || bytes > budget - used - RecordSize)
                throw new InvalidDataException("Shared string store exceeds configured byte limit.");
            Span<byte> entry = stackalloc byte[RecordSize];
            BinaryPrimitives.WriteInt64LittleEndian(entry, data.Position);
            BinaryPrimitives.WriteInt32LittleEndian(entry[8..], bytes);
            index.Write(entry);
            if (bytes != 0) data.Write(Utf8.GetBytes(value));
            count++;
        }

        internal string Get(int id, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (id < 0 || id >= count)
                throw new InvalidDataException("Shared string index is outside the table.");
            Span<byte> entry = stackalloc byte[RecordSize];
            index.Position = (long)id * RecordSize;
            index.ReadExactly(entry);
            long offset = BinaryPrimitives.ReadInt64LittleEndian(entry);
            int length = BinaryPrimitives.ReadInt32LittleEndian(entry[8..]);
            if (offset < 0 || length < 0 || offset > data.Length || length > data.Length - offset)
                throw new InvalidDataException("Shared string store index is invalid.");
            if (length == 0) return string.Empty;
            var bytes = new byte[length];
            data.Position = offset;
            data.ReadExactly(bytes);
            token.ThrowIfCancellationRequested();
            return Utf8.GetString(bytes);
        }

        private static void Cleanup(string directory)
        {
            try { Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        public void Dispose()
        {
            try { index.Dispose(); }
            finally { try { data.Dispose(); } finally { Cleanup(directory); } }
        }
    }
}
