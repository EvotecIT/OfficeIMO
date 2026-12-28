using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal sealed class MsgParserState {
    internal MsgParserState(EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, EmailProcessingBudget? budget = null) {
        Options = options;
        Diagnostics = diagnostics;
        CancellationToken = cancellationToken;
        Budget = budget ?? new EmailProcessingBudget(options);
    }

    internal EmailLoadOptions Options { get; }

    internal IList<EmailDiagnostic> Diagnostics { get; }

    internal CancellationToken CancellationToken { get; }

    internal EmailProcessingBudget Budget { get; }

    internal int PropertyCount { get; private set; }

    internal long DecodedPropertyBytes { get; private set; }

    internal long RemainingDecodedPropertyBytes => Options.MaxDecodedPropertyBytes - DecodedPropertyBytes;

    internal int AttachmentCount { get; private set; }

    internal long TotalAttachmentBytes { get; private set; }

    internal int TnefAttributeCount { get; private set; }

    // Damaged files can name an attachment twice, and both would then return the same stream.
    private readonly HashSet<byte[]> _takenStreams = new HashSet<byte[]>();

    /// <summary>The bytes of a stream for the caller alone, which is the stream itself the first time.</summary>
    internal byte[] TakeStream(byte[] stream) => _takenStreams.Add(stream) ? stream : (byte[])stream.Clone();

    // An embedded object is found by its path; indexing the directory once keeps that constant for every attachment.
    private OfficeCompoundFile? _storageOwner;
    private HashSet<string>? _storages;

    internal bool HasStorage(OfficeCompoundFile compound, string path) {
        if (_storages == null || !ReferenceEquals(_storageOwner, compound)) {
            _storages = new HashSet<string>(compound.Entries.Where(entry => entry.IsStorage).Select(entry => entry.Path),
                StringComparer.OrdinalIgnoreCase);
            _storageOwner = compound;
        }
        return _storages.Contains(path);
    }

    // Each embedded message asks for its recipient and attachment storages and for its size. Indexing the directory once
    // answers those by path, where reading every entry for each message made the work grow with their square.
    private OfficeCompoundFile? _childStorageOwner;
    private List<string>? _rootStorages;
    private Dictionary<string, List<string>>? _childStorages;
    private OfficeCompoundFile? _storageLengthOwner;
    private Dictionary<string, long>? _storageLengths;
    private OfficeCompoundFile? _streamPathOwner;
    private string[]? _streamPaths;

    /// <summary>
    /// The names of the storages directly inside <paramref name="parentPath"/>, or inside the root when it is empty, in
    /// directory order.
    /// </summary>
    internal IReadOnlyList<string> GetChildStorageNames(OfficeCompoundFile compound, string parentPath) {
        if (_rootStorages == null || _childStorages == null || !ReferenceEquals(_childStorageOwner, compound)) {
            _childStorages = IndexChildStorages(compound, out _rootStorages);
            _childStorageOwner = compound;
        }
        if (parentPath.Length == 0) return _rootStorages;
        if (_childStorages.TryGetValue(parentPath, out List<string>? names)) return names;
        return Array.Empty<string>();
    }

    /// <summary>The total length of the streams anywhere inside <paramref name="storagePath"/>.</summary>
    internal long GetStorageLength(OfficeCompoundFile compound, string storagePath) {
        if (_storageLengths == null || !ReferenceEquals(_storageLengthOwner, compound)) {
            _storageLengths = IndexStorageLengths(compound);
            _storageLengthOwner = compound;
        }
        if (_storageLengths.TryGetValue(storagePath, out long length)) return length;
        return 0;
    }

    /// <summary>The streams anywhere inside <paramref name="storagePath"/>, in path order.</summary>
    internal IEnumerable<KeyValuePair<string, byte[]>> GetStreamsInside(OfficeCompoundFile compound, string storagePath) {
        if (_streamPaths == null || !ReferenceEquals(_streamPathOwner, compound)) {
            _streamPaths = compound.Streams.Keys.ToArray();
            Array.Sort(_streamPaths, StringComparer.OrdinalIgnoreCase);
            _streamPathOwner = compound;
        }
        // Sorted paths keep everything that starts with the prefix together.
        string prefix = string.Concat(storagePath, "/");
        int index = Array.BinarySearch(_streamPaths, prefix, StringComparer.OrdinalIgnoreCase);
        for (index = index < 0 ? ~index : index; index < _streamPaths.Length
            && _streamPaths[index].StartsWith(prefix, StringComparison.OrdinalIgnoreCase); index++) {
            yield return new KeyValuePair<string, byte[]>(_streamPaths[index], compound.Streams[_streamPaths[index]]);
        }
    }

    // A damaged file can give a storage an empty name, so the root keeps its own list rather than sharing the empty path.
    private static Dictionary<string, List<string>> IndexChildStorages(OfficeCompoundFile compound,
        out List<string> rootStorages) {
        var children = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        rootStorages = new List<string>();
        foreach (string path in compound.StoragePaths) {
            int slash = path.LastIndexOf('/');
            if (slash < 0) {
                rootStorages.Add(path);
                continue;
            }
            string parent = path.Substring(0, slash);
            if (!children.TryGetValue(parent, out List<string>? names)) {
                names = new List<string>();
                children.Add(parent, names);
            }
            names.Add(path.Substring(slash + 1));
        }
        return children;
    }

    // A stream counts towards every storage its path passes through. Adding each stream to its parent, then each storage
    // to its parent from the deepest level up, makes one path per storage rather than one per stream and level.
    private static Dictionary<string, long> IndexStorageLengths(OfficeCompoundFile compound) {
        var lengths = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        var levels = new List<List<string>>();
        foreach (KeyValuePair<string, byte[]> stream in compound.Streams) {
            long length = compound.LeftOutLengths != null && compound.LeftOutLengths.TryGetValue(stream.Key, out long leftOut) ? leftOut : stream.Value.LongLength;
            AddToParent(stream.Key, length, lengths, levels);
        }
        for (int depth = levels.Count - 1; depth >= 0; depth--) {
            List<string> storages = levels[depth];
            for (int index = 0; index < storages.Count; index++) {
                AddToParent(storages[index], lengths[storages[index]], lengths, levels);
            }
        }
        return lengths;
    }

    private static void AddToParent(string path, long length, Dictionary<string, long> lengths, List<List<string>> levels) {
        int slash = path.LastIndexOf('/');
        if (slash < 0) return;
        string parent = path.Substring(0, slash);
        if (lengths.TryGetValue(parent, out long total)) {
            lengths[parent] = checked(total + length);
            return;
        }
        lengths.Add(parent, length);
        int depth = 0;
        for (int index = 0; index < slash; index++) {
            if (parent[index] == '/') depth++;
        }
        while (levels.Count <= depth) levels.Add(new List<string>());
        levels[depth].Add(parent);
    }

    internal void CountProperty(int bytes) {
        ThrowIfCancellationRequested();
        Budget.CountProperty(bytes);
        PropertyCount++;
        DecodedPropertyBytes = checked(DecodedPropertyBytes + bytes);
    }

    internal void CountDecodedBytes(int bytes) {
        ThrowIfCancellationRequested();
        Budget.CountDecodedPropertyBytes(bytes);
        DecodedPropertyBytes = checked(DecodedPropertyBytes + bytes);
    }

    internal void EnsureDecodedPropertyBytesWithinLimits(long bytes) {
        ThrowIfCancellationRequested();
        Budget.EnsureDecodedPropertyBytes(bytes);
    }

    internal void CountAttachment(long bytes) {
        ThrowIfCancellationRequested();
        Budget.CountAttachment(bytes);
        AttachmentCount++;
        TotalAttachmentBytes = checked(TotalAttachmentBytes + bytes);
    }

    internal void EnsureAttachmentBytesWithinLimits(long bytes, long pendingTotalBytes = 0) {
        ThrowIfCancellationRequested();
        Budget.EnsureAttachmentBytes(bytes, pendingTotalBytes);
    }

    internal void CountTnefAttribute() {
        ThrowIfCancellationRequested();
        Budget.CountTnefAttribute();
        TnefAttributeCount++;
    }

    internal void ThrowIfCancellationRequested() {
        CancellationToken.ThrowIfCancellationRequested();
    }
}
