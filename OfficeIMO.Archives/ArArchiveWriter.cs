using System.Globalization;
using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Metadata settings for writing an ordinary ar archive.</summary>
public sealed class ArArchiveWriterOptions : ArchiveWriterOptions {
}

/// <summary>Writes deterministic ordinary ar archives with one flat set of files. Long names use BSD inline name records.</summary>
/// <remarks>Output contains no linker index. The bytes of each file are stored without compression or checksums.</remarks>
public static class ArArchiveWriter {
    private const long MaximumMemberBytes = 9_999_999_999L;
    private static readonly byte[] Signature = Encoding.ASCII.GetBytes("!<arch>\n");

    /// <summary>Writes to the current position of a writable stream and leaves it open. The stream need not seek.
    /// Member preparation finishes before the first destination write. An output I/O failure can leave a partial result.</summary>
    public static void Create(Stream destination, IEnumerable<ArchiveWriteEntry> entries,
        ArArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) =>
        StoredArchiveWriter.Create(destination, output => Write(output, entries, options, cancellationToken), cancellationToken);

    /// <summary>Atomically writes a new ar archive. An existing file is not overwritten.</summary>
    public static void Create(string destinationPath, IEnumerable<ArchiveWriteEntry> entries,
        ArArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) =>
        StoredArchiveWriter.Create(destinationPath, output => Write(output, entries, options, cancellationToken), cancellationToken);

    private static void Write(Stream output, IEnumerable<ArchiveWriteEntry> entries, ArArchiveWriterOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(entries);
        options ??= new ArArchiveWriterOptions();
        var paths = options.CreatePaths();
        var buffer = new byte[65536];
        output.Write(Signature, 0, Signature.Length);
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            if (entry.IsDirectory) throw new NotSupportedException("Ar creation accepts regular files only.");
            string name = paths.Add(entry.Path);
            if (name.IndexOf('/') >= 0) throw new NotSupportedException("Ar creation accepts flat member names only.");
            if (ArArchiveDirectory.IsBsdSymbolIndex(name)) throw new NotSupportedException("The name is reserved for a BSD ar linker index: " + name);
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            bool shortName = name != "#1" && nameBytes.Length <= 15 && nameBytes.All(value => value > 32 && value < 127);
            int nameSize = shortName ? 0 : nameBytes.Length;
            string identifier = shortName ? name + "/" : "#1/" + nameSize.ToString(CultureInfo.InvariantCulture);
            long seconds = options.Resolve(entry.LastWriteTime)?.ToUnixTimeSeconds() ?? 0;
            if (seconds < 0) throw new InvalidDataException("This ar profile requires modification times at or after the Unix epoch.");
            string time = seconds.ToString(CultureInfo.InvariantCulture);
            string mode = Convert.ToString(0x8000 | 0x1a4 | entry.UnixExecuteBits, 8);
            long storedSize = 0;
            StoredArchiveWriter.WritePayload(output, entry, MaximumMemberBytes - nameSize, false, buffer, (length, _) => {
                storedSize = length + nameSize;
                WriteHeader(output, identifier, time, mode, storedSize);
                if (!shortName) output.Write(nameBytes, 0, nameBytes.Length);
            }, token);
            if ((storedSize & 1) != 0) output.WriteByte((byte)'\n');
        }
        token.ThrowIfCancellationRequested();
    }

    private static void WriteHeader(Stream output, string identifier, string time, string mode, long size) {
        string header = identifier.PadRight(16) + time.PadRight(12) + "0     0     " + mode.PadRight(8)
            + size.ToString(CultureInfo.InvariantCulture).PadRight(10) + (char)96 + "\n";
        byte[] bytes = Encoding.ASCII.GetBytes(header);
        output.Write(bytes, 0, bytes.Length);
    }
}
