using System.Globalization;
using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Metadata settings for writing an ordinary ar archive.</summary>
internal sealed class ArArchiveWriterOptions : ArchiveWriterOptions {
    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new ArArchiveWriterOptions());
}

/// <summary>Writes deterministic ordinary ar archives with one flat set of files. Long names use BSD inline name records.</summary>
/// <remarks>Output contains no linker index. The bytes of each file are stored without compression or checksums.</remarks>
internal sealed class ArArchiveWriter : BufferedArchiveWriter {
    private const long MaximumMemberBytes = 9_999_999_999L;
    private static readonly byte[] Signature = Encoding.ASCII.GetBytes("!<arch>\n");

    private readonly ArArchiveWriterOptions _options;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="ArchiveWriter.Complete"/> or Dispose; file content is copied when it is added.</summary>
    public ArArchiveWriter(Stream destination, ArArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.Ar, options, destination, leaveOpen) {
        _options = options ?? new ArArchiveWriterOptions();
    }

    private protected override void CheckMember(ArchiveWriteEntry entry) {
        if (entry.Kind != ArchiveEntryKind.File) throw new NotSupportedException("Ar creation accepts regular files only.");
    }

    private protected override void WriteEntries(Stream destination, IReadOnlyList<ArchiveWriteEntry> entries, CancellationToken token) =>
        StoredArchiveWriter.Create(destination, staged => Write(staged, entries, token), token);

    private void Write(Stream output, IReadOnlyList<ArchiveWriteEntry> entries, CancellationToken token) {
        var paths = _options.CreatePaths();
        var buffer = new byte[65536];
        output.Write(Signature, 0, Signature.Length);
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            string name = paths.Add(entry.Path);
            if (name.IndexOf('/') >= 0) throw new NotSupportedException("Ar creation accepts flat member names only.");
            if (ArArchiveDirectory.IsBsdSymbolIndex(name)) throw new NotSupportedException("The name is reserved for a BSD ar linker index: " + name);
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            bool shortName = name != "#1" && nameBytes.Length <= 15 && nameBytes.All(value => value > 32 && value < 127);
            int nameSize = shortName ? 0 : nameBytes.Length;
            string identifier = shortName ? name + "/" : "#1/" + nameSize.ToString(CultureInfo.InvariantCulture);
            long seconds = _options.Resolve(entry.LastWriteTime)?.ToUnixTimeSeconds() ?? 0;
            if (seconds < 0) throw new InvalidDataException("This ar profile requires modification times at or after the Unix epoch.");
            string time = seconds.ToString(CultureInfo.InvariantCulture);
            string mode = Convert.ToString(0x8000 | entry.Mode, 8);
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
