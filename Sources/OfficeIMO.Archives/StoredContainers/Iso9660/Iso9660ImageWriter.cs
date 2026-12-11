using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>Plans every image address before writing descriptors, directory sectors and shared file data.</summary>
internal sealed partial class Iso9660ImageWriter {
    private static readonly DateTimeOffset DefaultTime = DateTimeOffset.FromUnixTimeSeconds(0);
    private readonly Iso9660ArchiveWriterOptions _options;
    private readonly CancellationToken _token;
    private readonly Node _root = new(string.Empty, true);
    private readonly List<Node> _files = new();
    private readonly byte[] _buffer = new byte[65536];

    private Iso9660ImageWriter(Iso9660ArchiveWriterOptions options, CancellationToken token) {
        _options = options; _token = token;
    }

    internal static void Write(Stream output, IEnumerable<ArchiveWriteEntry> entries, Iso9660ArchiveWriterOptions? options,
        CancellationToken token) {
        ArgumentNullException.ThrowIfNull(entries);
        options ??= new Iso9660ArchiveWriterOptions();
        if (options.Level is not (Iso9660InterchangeLevel.Level1 or Iso9660InterchangeLevel.Level2))
            throw new ArgumentOutOfRangeException(nameof(options.Level));
        var writer = new Iso9660ImageWriter(options, token);
        writer.BuildTree(entries);
        using var content = new ArchiveSpillStream();
        writer.StageFiles(content);
        writer.WriteImage(output, content);
    }

    internal static void CheckFileSize(long length) {
        if (length > uint.MaxValue)
            throw new NotSupportedException("ISO 9660 writing supports files smaller than 4 GiB. Multi-extent writing is unsupported.");
    }

    private void BuildTree(IEnumerable<ArchiveWriteEntry> entries) {
        var paths = _options.CreatePaths();
        foreach (ArchiveWriteEntry entry in entries) {
            _token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            if (entry.Kind == ArchiveEntryKind.HardLink || entry.Kind == ArchiveEntryKind.SymbolicLink && !_options.RockRidge)
                entry.ThrowIfLink(entry.Kind == ArchiveEntryKind.HardLink ? "ISO 9660" : "ISO 9660 without Rock Ridge");
            string path = entry.IsDirectory ? paths.AddDirectory(entry.Path.TrimEnd('/', '\\')) : paths.Add(entry.Path);
            string[] parts = path.Split('/');
            if (parts.Length - (entry.IsDirectory ? 0 : 1) > 7)
                throw new NotSupportedException("ISO 9660 writing supports up to seven directory levels below the root.");
            Node parent = _root;
            for (int i = 0; i < parts.Length; i++) {
                string name = parts[i];
                bool last = i == parts.Length - 1;
                if (!parent.Children.TryGetValue(name, out Node? child)) {
                    child = new Node(name, !last || entry.IsDirectory);
                    parent.Children.Add(name, child);
                }
                if (last) child.Entry = entry;
                parent = child;
            }
        }
        var pending = new Queue<Node>();
        pending.Enqueue(_root);
        while (pending.Count != 0) {
            _token.ThrowIfCancellationRequested();
            Node node = pending.Dequeue();
            node.Time = _options.Resolve(node.Entry?.LastWriteTime) ?? DefaultTime;
            if (node.Directory) foreach (Node child in node.Children.Values) pending.Enqueue(child);
            else _files.Add(node);
        }
    }

    private void StageFiles(Stream storage) {
        foreach (Node file in _files) {
            _token.ThrowIfCancellationRequested();
            // The common stored-source path checks for early EOF and source length changes.
            file.SourceOffset = storage.Position;
            // A symbolic link has no data; its target lives in the Rock Ridge SL fields.
            if (file.Entry!.Kind == ArchiveEntryKind.SymbolicLink) continue;
            try {
                StoredArchiveWriter.WritePayload(storage, file.Entry!, uint.MaxValue, checksum: false, _buffer,
                    (length, _) => file.Length = (uint)length, _token);
            } catch (ArchiveCorruptionException error) {
                throw new NotSupportedException("ISO 9660 writing supports files smaller than 4 GiB: " + file.Entry!.Path, error);
            }
        }
    }

    private void WriteImage(Stream output, Stream content) {
        Layout primary = BuildLayout(false);
        Layout? joliet = _options.Joliet ? BuildLayout(true) : null;
        long cursor = FirstDescriptor + (joliet == null ? 2 : 3) * Sector;
        primary.AssignBlocks(ref cursor);
        joliet?.AssignBlocks(ref cursor);
        foreach (Node file in _files) {
            file.Block = BlockAt(cursor);
            cursor += RoundUp(file.Length);
        }
        uint blocks = BlockAt(cursor);
        WriteZeros(output, FirstDescriptor);
        WriteDescriptor(output, primary, blocks);
        if (joliet != null) WriteDescriptor(output, joliet, blocks);
        WriteHeader(output, 255);
        WriteLayout(output, primary);
        if (joliet != null) WriteLayout(output, joliet);
        foreach (Node file in _files) {
            content.Position = file.SourceOffset;
            long left = file.Length;
            while (left > 0) {
                _token.ThrowIfCancellationRequested();
                int count = content.Read(_buffer, 0, (int)Math.Min(left, _buffer.Length));
                if (count == 0) throw new IOException("The staged ISO 9660 file ended early.");
                output.Write(_buffer, 0, count);
                left -= count;
            }
            WriteZeros(output, RoundUp(file.Length) - file.Length);
        }
        _token.ThrowIfCancellationRequested();
    }

    private static uint BlockAt(long offset) {
        long block = offset / Sector;
        if (block > uint.MaxValue) throw new NotSupportedException("The ISO 9660 image exceeds its 32-bit block address space.");
        return (uint)block;
    }

    private static readonly byte[] Zeros = new byte[FirstDescriptor];

    private static void WriteZeros(Stream output, long count) {
        while (count > 0) {
            int amount = (int)Math.Min(count, Zeros.Length);
            output.Write(Zeros, 0, amount);
            count -= amount;
        }
    }

    private sealed class Node {
        internal Node(string name, bool directory) { Name = name; Directory = directory; }
        internal string Name { get; }
        internal bool Directory { get; }
        internal SortedDictionary<string, Node> Children { get; } = new(StringComparer.Ordinal);
        internal ArchiveWriteEntry? Entry;
        internal DateTimeOffset Time;
        internal long SourceOffset;
        internal uint Block;
        internal uint Length;
    }
}
