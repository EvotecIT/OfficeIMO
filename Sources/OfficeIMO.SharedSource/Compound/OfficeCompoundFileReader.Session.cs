namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeCompoundFileReader {
        /// <summary>Indexes one immutable seekable compound source once. Views share the source cursor;
        /// this session and its views are for sequential use by one operation, not concurrent reads.</summary>
        internal sealed partial class ReadSession : IDisposable {
            private readonly Stream _source;
            private readonly bool _leaveOpen;
            private readonly CancellationToken _token;
            private readonly long _basePosition;
            private readonly int _sectorSize;
            private readonly int _physicalSectorCount;
            private readonly uint _miniCutoff;
            private readonly long _rootSize;
            private readonly uint _rootStartSector;
            private readonly List<uint> _fatSectorIds;
            private readonly Dictionary<uint, byte[]> _fatCache = new Dictionary<uint, byte[]>();
            private readonly Dictionary<string, DirectoryEntry> _streams = new Dictionary<string, DirectoryEntry>(StringComparer.Ordinal);
            private readonly uint[] _miniFat;
            private readonly List<uint> _rootChain;
            private readonly List<uint> _directoryChain = new List<uint>();
            private readonly int _rootIndex;
            private Dictionary<string, List<uint>>? _validatedRegularChains;
            private Dictionary<string, List<uint>>? _validatedMiniChains;
            private bool _disposed;

            /// <summary>The source remains caller-owned on constructor failure. Ownership on success
            /// follows leaveOpen; disposing this session invalidates every outstanding view.</summary>
            internal ReadSession(Stream source, OfficeCompoundReadOptions options, bool leaveOpen, CancellationToken token,
                bool requireCanonicalHeader = false) {
                ArgumentNullException.ThrowIfNull(source);
                ArgumentNullException.ThrowIfNull(options);
                if (!source.CanRead || !source.CanSeek) throw new ArgumentException("Compound sessions require a readable seekable source.", nameof(source));
                _source = source; _leaveOpen = leaveOpen; _token = token; _basePosition = source.Position;
                try {
                    token.ThrowIfCancellationRequested();
                    long remaining = checked(source.Length - _basePosition);
                    if (remaining < HeaderSize) throw Corrupt(remaining, "The compound input is shorter than its header or exceeds the configured byte limit.");
                    if (remaining > options.MaxTotalStreamBytes)
                        throw AdmissionFailure("MaxTotalStreamBytes", remaining, options.MaxTotalStreamBytes, options.PreserveResourceLimits,
                            "The compound input is shorter than its header or exceeds the configured byte limit.");
                    byte[] header = ReadAt(source, _basePosition, HeaderSize, token);
                    if (!HasSignature(header)) throw Corrupt(0, "The compound signature is invalid.");
                    ushort major = ReadUInt16(header, 26);
                    ushort shift = ReadUInt16(header, 30);
                    if (shift != 9 && shift != 12)
                        throw Corrupt(SectorShiftField, "Unsupported compound file sector sizes.");
                    if (ReadUInt16(header, 32) != 6)
                        throw Corrupt(MiniSectorShiftField, "Unsupported compound file sector sizes.");
                    _sectorSize = 1 << shift;
                    if (!((major == 3 && shift == 9) || (major == 4 && shift == 12)))
                        throw Corrupt(VersionField, "Unsupported compound file version or byte order.");
                    if (remaining < _sectorSize) throw Corrupt(remaining, "The compound input is shorter than its header sector.");
                    if (ReadUInt16(header, 28) != 0xfffe)
                        throw Corrupt(ByteOrderField, "Unsupported compound file version or byte order.");
                    _physicalSectorCount = checked((int)((remaining - _sectorSize) / _sectorSize));
                    int fatCount = checked((int)ReadUInt32(header, 44));
                    uint miniFatStart = ReadUInt32(header, 60);
                    int miniFatCount = checked((int)ReadUInt32(header, 64));
                    uint difatStart = ReadUInt32(header, 68);
                    int difatCount = checked((int)ReadUInt32(header, 72));
                    _miniCutoff = ReadUInt32(header, 56);
                    if (requireCanonicalHeader && _miniCutoff != 4096)
                        throw Corrupt(MiniCutoffField, "The compound mini-stream cutoff must be 4096 bytes.");
                    ValidateAllocationTableCounts(fatCount, difatCount, miniFatCount, _physicalSectorCount, _sectorSize, options.MaxTotalStreamBytes, options.PreserveResourceLimits);
                    _fatSectorIds = ReadFatSectorIds(source, _basePosition, header, _sectorSize, _physicalSectorCount,
                        difatStart, difatCount, fatCount, token);
                    byte[] directory = ReadDirectoryStream(source, _basePosition, ReadUInt32(header, 48), _sectorSize,
                        _physicalSectorCount, _fatSectorIds, options.MaxDirectoryEntries, token, options.PreserveResourceLimits, _directoryChain);
                    List<DirectoryEntry> entries = ReadDirectoryEntries(directory, major, options.MaxDirectoryEntries, token, options.PreserveResourceLimits);
                    DirectoryEntry? root = entries.FirstOrDefault(entry => entry.ObjectType == 5);
                    if (root == null) throw Corrupt(DirectoryStartField, "Compound root directory entry is missing.");
                    _rootIndex = root.Index;
                    RootEntry = CreateCompoundEntry(root, string.Empty);
                    DirectoryEntry? extraRoot = entries.FirstOrDefault(entry => entry.ObjectType == 5 && entry.Index != root.Index);
                    HasCanonicalRootDirectory = root.Index == 0 && string.Equals(root.Name, "Root Entry", StringComparison.Ordinal)
                        && extraRoot == null;
                    // A second root is what breaks a well-placed one; otherwise the root itself is misplaced or misnamed.
                    NonCanonicalRootOffset = HasCanonicalRootDirectory ? -1 : EntryOffset(extraRoot != null && root.Index == 0
                        && string.Equals(root.Name, "Root Entry", StringComparison.Ordinal) ? extraRoot.Index : root.Index);
                    long physicalBytes = checked((long)_physicalSectorCount * _sectorSize);
                    if (root.Size < 0 || root.Size > physicalBytes)
                        throw Corrupt(EntryOffset(root.Index) + EntrySizeField, "Compound mini stream exceeds configured or physical bounds.");
                    if (root.Size > options.MaxTotalStreamBytes)
                        throw AdmissionFailure("MaxTotalStreamBytes", root.Size, options.MaxTotalStreamBytes, options.PreserveResourceLimits,
                            "Compound mini stream exceeds configured or physical bounds.");
                    _rootSize = root.Size;
                    _rootStartSector = root.StartSector;
                    Entries = BuildCompoundEntries(entries, out int invalidTreeEntry, token);
                    HasInvalidDirectoryTree = invalidTreeEntry >= 0;
                    InvalidDirectoryTreeOffset = HasInvalidDirectoryTree ? EntryOffset(invalidTreeEntry) : -1;
                    IReadOnlyDictionary<int, string> paths = BuildCompoundEntryPaths(entries, token);
                    long total = 0;
                    foreach (DirectoryEntry entry in entries.Where(entry => entry.ObjectType == 2)) {
                        token.ThrowIfCancellationRequested();
                        string path = paths.TryGetValue(entry.Index, out string? qualified) ? qualified : entry.Name;
                        if (_streams.Count >= options.MaxStreamCount)
                            throw AdmissionFailure("MaxStreamCount", (long)_streams.Count + 1, options.MaxStreamCount, options.PreserveResourceLimits,
                                "Compound stream count exceeds the configured limit.");
                        if (_streams.ContainsKey(path)) throw Corrupt(EntryOffset(entry.Index), "Compound stream paths are ambiguous.");
                        if (entry.Size < 0) throw Corrupt(EntryOffset(entry.Index) + EntrySizeField, "Compound stream exceeds its configured byte limit.");
                        ValidateRegularStreamPhysicalBounds(path, entry.Size, _miniCutoff, physicalBytes, EntryOffset(entry.Index) + EntrySizeField);
                        if (entry.Size > options.MaxStreamBytes)
                            throw AdmissionFailure("MaxStreamBytes", entry.Size, options.MaxStreamBytes, options.PreserveResourceLimits,
                                "Compound stream exceeds its configured byte limit.");
                        total = checked(total + entry.Size);
                        if (total > options.MaxTotalStreamBytes)
                            throw AdmissionFailure("MaxTotalStreamBytes", total, options.MaxTotalStreamBytes, options.PreserveResourceLimits,
                                "Compound streams exceed the aggregate byte limit.");
                        options.StreamSizeValidator?.Invoke(path, entry.Size);
                        _streams.Add(path, entry);
                    }
                    _miniFat = miniFatStart == EndOfChain || miniFatCount == 0 ? Array.Empty<uint>()
                        : BytesToUInt32Array(ReadRegularChain(source, _basePosition, miniFatStart,
                            checked((long)miniFatCount * _sectorSize), _sectorSize, _physicalSectorCount, _fatSectorIds, _fatCache, token,
                            MiniFatStartField), token);
                    _rootChain = root.StartSector == EndOfChain || root.Size == 0 ? new List<uint>()
                        : GetRegularSectorChain(source, _basePosition, root.StartSector, root.Size, _sectorSize,
                            _physicalSectorCount, _fatSectorIds, _fatCache, token, EntryOffset(root.Index) + EntryStartField);
                } catch (Exception exception) when (exception is OverflowException || exception is IndexOutOfRangeException ||
                    exception is ArgumentException || exception is EndOfStreamException) {
                    throw new InvalidDataException("The compound index contains invalid bounds or truncated allocation metadata.", exception);
                } finally { source.Position = _basePosition; }
            }

            internal IReadOnlyList<OfficeCompoundFileEntry> Entries { get; }

            /// <summary>Where the directory entry for <paramref name="entry"/> starts, counted from the start of the compound
            /// file, or the header's directory start field when the entry was not read from the directory.</summary>
            internal long DirectoryEntryOffset(OfficeCompoundFileEntry entry) =>
                entry.DirectoryId < 0 ? DirectoryStartField : EntryOffset(entry.DirectoryId);

            private long EntryOffset(int index) => ChainOffset(_directoryChain, (long)index * DirectoryEntrySize, _sectorSize);

            /// <summary>The physical root whose allocation and child tree this session uses.</summary>
            internal OfficeCompoundFileEntry RootEntry { get; }

            /// <summary>True when one active root exists at directory ID zero and is named Root Entry.</summary>
            internal bool HasCanonicalRootDirectory { get; }

            /// <summary>Byte offset of the directory entry that makes the root non-canonical, or -1 when it is canonical.</summary>
            internal long NonCanonicalRootOffset { get; }

            /// <summary>True for unreachable entries, cycles, shared nodes, invalid links or invalid entry roles.
            /// Compatibility lookups remain available; strict formats must reject this structure.</summary>
            internal bool HasInvalidDirectoryTree { get; }

            /// <summary>Byte offset of the first directory entry that breaks the tree, or -1 when the tree is valid.</summary>
            internal long InvalidDirectoryTreeOffset { get; }

            internal long GetStreamLength(string path) {
                ThrowIfDisposed(); _token.ThrowIfCancellationRequested();
                if (!_streams.TryGetValue(path, out DirectoryEntry? entry)) throw new InvalidDataException("Required compound stream is missing: " + path);
                return entry.Size;
            }

            /// <summary>Opens an exact, case-sensitive path without rescanning the directory or buffering its payload.</summary>
            internal Stream OpenStream(string path) => OpenStream(path, _token);

            /// <summary>Opens a view with an independent read token after construction has completed.</summary>
            internal Stream OpenStream(string path, CancellationToken token) {
                ThrowIfDisposed(); token.ThrowIfCancellationRequested();
                if (!_streams.TryGetValue(path, out DirectoryEntry? entry)) throw new InvalidDataException("Required compound stream is missing: " + path);
                List<uint>? regular = null; List<uint>? mini = null;
                if (_validatedRegularChains != null && _validatedMiniChains != null) {
                    _validatedRegularChains.TryGetValue(path, out regular);
                    _validatedMiniChains.TryGetValue(path, out mini);
                } else if (entry.Size >= _miniCutoff) regular = GetRegularSectorChain(_source, _basePosition, entry.StartSector,
                    entry.Size, _sectorSize, _physicalSectorCount, _fatSectorIds, _fatCache, token);
                else if (entry.Size > 0) mini = GetMiniSectorChain(entry.StartSector, entry.Size, _miniFat);
                return new CompoundEntryStream(_source, _basePosition, _sectorSize, entry.Size, regular, mini,
                    _rootChain, _rootSize, leaveOpen: true, token, () => _disposed);
            }

            public void Dispose() {
                if (_disposed) return;
                _disposed = true; _streams.Clear(); _fatCache.Clear();
                if (!_leaveOpen) _source.Dispose();
            }
            private void ThrowIfDisposed() { if (_disposed) throw new ObjectDisposedException(nameof(ReadSession)); }
        }
    }
}
