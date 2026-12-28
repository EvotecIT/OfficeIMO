using OfficeIMO.Archives.Compression;
using OfficeIMO.Archives.LinuxPackages;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Archives.Xar;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

/// <summary>An immutable passive inventory with serialized, bounded member reads. Dispose releases its input and decoder indexes.</summary>
public sealed partial class ArchiveReader : IDisposable {
    private Stream? _snapshot;
    private SevenZipArchive? _sevenZip;
    private Rar5Archive? _rar5;
    private PackageArchiveIndex? _package;
    // Where the TAR inside a Debian package starts in the snapshot.
    private long _tarOffset;
    private bool HasIndependentMembers => _tar != null || _package != null || _rarLegacy != null;

    private readonly object _gate = new();
    private readonly ArchiveLimits _limits;
    private readonly int _directoryRecords;
    private readonly Dictionary<string, OfficeCabinetArchiveReader.ICabinetInspection> _cabinets = new(StringComparer.Ordinal);
    private MsiPackageReader? _database;
    private MemoryStream? _databaseSource;
    private long _readBytes;
    private bool _disposed;
    private long _retiredContainerWork;
    // Streams on a seekable file keep charging it after the reader is disposed.
    private ZstandardSeekableWork? _seekableWork;

    internal ArchiveReader(byte[] input, ArchiveLimits limits, int directoryRecords, CancellationToken token, ArchiveFormatKind format) {
        _limits = limits; _directoryRecords = directoryRecords; InputLength = input.LongLength;
        Kind = format;
        StorageStreams = Array.Empty<ArchiveStorageStream>();
        try {
            var budget = new OfficeCabinetDirectoryBudget(directoryRecords);
            if (Kind == ArchiveFormatKind.Cab) {
                var cabinet = OfficeCabinetArchiveReader.Inspect(input, limits.Expanded, int.MaxValue, limits.Entries, budget, token);
                Entries = AddCabinetInventory(cabinet, token);
            } else Entries = ReadMsiInventory(input, budget, directoryRecords, token);
            token.ThrowIfCancellationRequested();
        } catch (OfficeCabinetException exception) { Dispose(); throw _limits.Translate(exception, directoryMaximum: _directoryRecords); }
        catch { Dispose(); throw; }
    }

    internal ArchiveReader(IReadOnlyList<byte[]> volumes, long inputLength, ArchiveLimits limits,
        int directoryRecords, CancellationToken token) {
        _limits = limits; _directoryRecords = directoryRecords; InputLength = inputLength;
        Kind = ArchiveFormatKind.Cab;
        VolumeCount = volumes.Count;
        StorageStreams = Array.Empty<ArchiveStorageStream>();
        var budget = new OfficeCabinetDirectoryBudget(directoryRecords);
        try {
            var cabinet = OfficeCabinetArchiveReader.InspectSet(volumes, limits.Expanded, int.MaxValue, limits.Entries, budget, token);
            Entries = AddCabinetInventory(cabinet, token);
            token.ThrowIfCancellationRequested();
        } catch (OfficeCabinetException exception) { Dispose(); throw _limits.Translate(exception, directoryMaximum: _directoryRecords); }
        catch { Dispose(); throw; }
    }

    private IReadOnlyList<ArchiveEntry> AddCabinetInventory(OfficeCabinetArchiveReader.ICabinetInspection cabinet,
        CancellationToken token) {
        _limits.Operation.AdmitEntries(cabinet.Members.Count);
        _cabinets.Add(string.Empty, cabinet);
        var entries = new List<ArchiveEntry>(cabinet.Members.Count);
        foreach (OfficeCabinetMemberInfo member in cabinet.Members) {
            token.ThrowIfCancellationRequested();
            entries.Add(Entry(member, member.Ordinal, null, null, null, null));
        }
        return entries.AsReadOnly();
    }

    internal static bool IsUnsafePath(string path) => OfficeIMO.Core.Internal.OfficeArchiveSafety.IsUnsafePath(path);

    internal static bool UsesStreamInventory(ArchiveFormatKind format) =>
        format is not (ArchiveFormatKind.Cab or ArchiveFormatKind.Msi);

    /// <summary>Takes ownership of an immutable, seekable snapshot without rematerializing its bytes.</summary>
    internal ArchiveReader(Stream snapshot, ArchiveLimits limits, int directoryRecords, CancellationToken token,
        ArchiveFormatKind format = ArchiveFormatKind.Zip, string? sourceName = null, bool boundDeclaredTarMembers = true,
        IReadOnlyList<long>? zipVolumeStarts = null, int volumeCount = 1) {
        _limits = limits; _directoryRecords = directoryRecords; InputLength = snapshot.Length;
        Kind = format; StorageStreams = Array.Empty<ArchiveStorageStream>();
        _snapshot = snapshot;
        VolumeCount = zipVolumeStarts?.Count ?? volumeCount;
        try {
            if (format == ArchiveFormatKind.Zip) Entries = ReadZipInventory(snapshot, token, zipVolumeStarts);
            else if (format == ArchiveFormatKind.SevenZip) {
                _sevenZip = SevenZipArchive.Open(snapshot, limits, token, validatePaths: false);
                Entries = ReadSevenZipInventory(_sevenZip, token);
            } else if (format == ArchiveFormatKind.Rar5) {
                _rar5 = Rar5Archive.Open(snapshot, limits, token);
                Entries = ReadRar5Inventory(_rar5, token);
            } else if (format == ArchiveFormatKind.RarLegacy) {
                _rarLegacy = RarLegacyArchive.Open(new[] { snapshot }, limits, token, validatePaths: false);
                Entries = ReadRarLegacyInventory(_rarLegacy, token);
            } else if (format == ArchiveFormatKind.Rpm) {
                var rpm = new RpmPackage(snapshot, limits, token);
                _package = rpm.OpenPayload(boundDeclaredTarMembers, token, out Stream payload);
                Entries = _package.Entries;
                // The index reads the decompressed payload, so the package itself is no longer needed.
                _snapshot = payload;
                snapshot.Dispose();
            } else if (format == ArchiveFormatKind.Ar && limits.OpenPackagesAsInstalledFiles && DebPackage.HasSignature(snapshot, token)) {
                Kind = ArchiveFormatKind.Deb;
                var deb = new DebPackage(snapshot, limits, token);
                _tar = deb.OpenData(token);
                _tarOffset = deb.DataOffset;
                _tarWorkBytes = deb.Work;
                Entries = ReadTarInventory(_tar, _tar.Codec, sourceName, boundDeclaredTarMembers, token);
            } else if (format == ArchiveFormatKind.Xar) {
                _package = PackageArchiveIndex.Open(snapshot, limits, format, boundDeclaredMembers: false, token);
                if (limits.OpenPackagesAsInstalledFiles && InstallerPackage.IsPackage(_package)) {
                    Kind = ArchiveFormatKind.Pkg;
                    _package = InstallerPackage.Open(_package, limits, boundDeclaredTarMembers, token, out Stream payload);
                    // The index reads the decompressed payloads, so the package itself is no longer needed.
                    _snapshot = payload;
                    snapshot.Dispose();
                } else if (boundDeclaredTarMembers) {
                    _package.BoundDeclaredMembers(token);
                }
                Entries = _package.Entries;
            } else if (format is ArchiveFormatKind.Ar or ArchiveFormatKind.Cpio or ArchiveFormatKind.Iso9660 or ArchiveFormatKind.Wim) {
                _package = PackageArchiveIndex.Open(snapshot, limits, format, boundDeclaredTarMembers, token);
                Entries = _package.Entries;
            } else {
                _tar = TarSource.OpenContent(snapshot, limits, token,
                    format is ArchiveFormatKind.LzmaAlone or ArchiveFormatKind.Brotli or ArchiveFormatKind.TarBrotli
                        ? StreamCodecs.Of(format) : StreamCodec.None,
                    namedBrotliTar: format == ArchiveFormatKind.TarBrotli, inventory: true);
                _tarWorkBytes = _tar.DecodeWork;
                _seekableWork = _tar.SeekableWork;
                StreamCodec codec = _tar.Codec;
                if (codec == StreamCodec.None && !_tar.IsTar) throw new NotSupportedException("A TAR archive is required.");
                Kind = _tar.IsTar ? StreamCodecs.TarFormat(codec) : StreamCodecs.FileFormat(codec);
                Entries = ReadTarInventory(_tar, codec, sourceName, boundDeclaredTarMembers, token);
            }
            token.ThrowIfCancellationRequested();
        } catch { Dispose(); throw; }
    }

    /// <summary>Snapshot of cumulative resource charges for this inspection and related containers.</summary>
    public ArchiveResourceUsage ResourceUsage => _limits.Operation.Usage;
    /// <summary>The shared operation budget. Pass CreateNested() when opening a member as another container.</summary>
    public ArchiveOperationBudget OperationBudget => _limits.Operation;
    /// <summary>The detected container format.</summary>
    public ArchiveFormat Format => ArchiveFormat.From(Kind);
    internal ArchiveFormatKind Kind { get; }
    /// <summary>Complete input snapshot size.</summary>
    public long InputLength { get; }
    /// <summary>Number of input volumes in the logical archive. Single-input inspections report one.</summary>
    public int VolumeCount { get; } = 1;
    /// <summary>Authored ZIP/CAB records or MSI File rows in source order, including aliases and unsupported source profiles.</summary>
    public IReadOnlyList<ArchiveEntry> Entries { get; }
    /// <summary>Inert raw MSI storage streams in compound directory traversal order; empty for ZIP/CAB.</summary>
    public IReadOnlyList<ArchiveStorageStream> StorageStreams { get; private set; }
    /// <summary>Cumulative charged ZIP member, CAB folder and raw stream bytes, including attempted reads that fail.</summary>
    internal long ReadBytes { get { lock (_gate) return _readBytes; } }
    /// <summary>Cumulative CAB frame or ZIP processing work charged across member reads, including failed attempts after charging.
    /// Units bound frame setup and processing rather than exact CPU time or expanded payload size.</summary>
    internal long DecompressionWorkBytes { get { lock (_gate) return ContainerWork + (_seekableWork?.Total ?? 0); } }

    // A stream from OpenRead decodes outside the lock, so a batch measures this rather than the reader's total.
    private long MemberReadWork => ContainerWork + _seekableReadWork;

    private long ContainerWork => _limits.DecompressionWork.ConsumedBytes + _zipWorkBytes + _tarWorkBytes
        + (_sevenZip?.Work ?? 0) + (_rar5?.Work ?? 0) + (_rarLegacy?.Work ?? 0) + (_package?.Work ?? 0) + _retiredContainerWork;

    /// <summary>Returns a read-only stream containing one complete length-validated member. Every nonzero CAB frame checksum
    /// in its containing folder is checked; absent checksums do not establish authenticity. The source ordinal selects duplicate names
    /// independently. The entire containing CAB folder is decoded and charged before returning; no prefix or partial bytes escape.
    /// The returned stream is caller-owned and remains valid after this inspection is disposed.</summary>
    /// <exception cref="NotSupportedException">The entry's declared source or compression cannot be read.</exception>
    /// <exception cref="OfficeLimitExceededException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">Decoded content is corrupt.</exception>
    public Stream OpenRead(int ordinal, CancellationToken cancellationToken = default) =>
        OpenMember(ordinal, cancellationToken, allowSpill: true);

    /// <summary>Opens the member with this path. See <see cref="FindEntry"/> for how paths are compared.</summary>
    /// <param name="path">The member's path, such as <c>docs/readme.txt</c>.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <returns>A read-only stream with the complete, checked member. The caller disposes it.</returns>
    /// <exception cref="FileNotFoundException">No member has this path.</exception>
    /// <exception cref="InvalidOperationException">Several members have this path.</exception>
    public Stream OpenRead(string path, CancellationToken cancellationToken = default) =>
        OpenRead((FindEntry(path) ?? throw new FileNotFoundException("The archive has no member '" + path + "'.", path)).Ordinal, cancellationToken);

    /// <summary>Opens one member. An in-memory batch passes <paramref name="allowSpill"/> false so its members stay in memory.</summary>
    private Stream OpenMember(int ordinal, CancellationToken cancellationToken, bool allowSpill) {
        try {
            lock (_gate) {
                ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Entries.Count);
                ArchiveEntry entry = Entries[ordinal];
                ThrowIfRarLegacyStructureInvalid(entry);
                ThrowIfRar5StructureInvalid(entry);
                if (entry.Diagnostic != null && entry.Diagnostic.Code is not
                    (ZipArchiveContent.PasswordRequired or SevenZipAes.PasswordRequired or Rar5EncryptionRecord.PasswordRequired or RarLegacyArchive.PasswordRequired))
                    throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                // A view keeps the snapshot alive, so it is only returned where the caller did not ask for the bytes in memory.
                if (allowSpill && OpenStoredRange(ordinal, cancellationToken) is { } range) return range;
                // Large members go through a private temporary file instead of one array when MaxTemporaryBytes leaves room,
                // so their size is bounded by MaxEntryBytes rather than by process memory or the 2 GB array limit.
                if (allowSpill && entry.Length > ArchiveSpillStream.DefaultMemoryLimit && entry.Kind == ArchiveEntryKind.File
                    && entry.Length + SpoolFolderTemporaryBytes(entry) <= _limits.TemporaryBytes) {
                    // A TAR member reserved with its selection is charged once, whichever way it is read.
                    bool reserved = _tar != null && _reservedTarOrdinals?.Remove(ordinal) == true;
                    return new ArchiveReadOnlyStream(SpoolMember(entry, cancellationToken, reserved));
                }
                if (Kind == ArchiveFormatKind.Zip) return OpenZipMember(ordinal, cancellationToken);
                if (_tar != null) return OpenTarMember(ordinal, cancellationToken);
                if (_package != null) return OpenPackageMember(ordinal, cancellationToken);
                if (_rar5 != null) return OpenRar5Member(ordinal, cancellationToken);
                if (_rarLegacy != null) return OpenRarLegacyMember(ordinal, cancellationToken);
                if (_sevenZip != null) return OpenSevenZipMember(ordinal, cancellationToken);
                var cabinet = ReserveCabinetRead(entry, out long remaining);
                try {
                    byte[] payload = cabinet.ReadMember(entry.CabinetOrdinal!.Value, remaining, _limits.DecompressionWork, cancellationToken);
                    if (payload.LongLength != entry.Length) throw ArchiveCorruption.Create("Member length differs from its declared complete size.");
                    return new MemoryStream(payload, writable: false);
                } catch (OfficeCabinetException exception) { throw _limits.Translate(exception, remaining, directoryMaximum: _directoryRecords); }
            }
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    private OfficeCabinetArchiveReader.ICabinetInspection ReserveCabinetRead(ArchiveEntry entry, out long remaining,
        long? selectedBytes = null) {
        string key = entry.CabinetName == null ? string.Empty : entry.CabinetName.Substring(1);
        var cabinet = _cabinets[key];
        long bytes = entry.FolderExpandedBytes!.Value;
        _limits.CheckEntry(entry.Length);
        remaining = _limits.Expanded - _readBytes;
        if (bytes > remaining) throw ArchiveLimits.Exceeded("MaxExpandedBytes", _limits.Expanded);
        _limits.Operation.Select(selectedBytes ?? entry.Length);
        // Reserve the full attempted decode, including gaps and siblings, before invoking the decoder.
        ArchiveLimits.Add(ref _readBytes, bytes, _limits.Expanded, "MaxExpandedBytes");
        return cabinet;
    }

    /// <summary>Returns all bytes of one inert raw MSI stream, without interpreting or executing its content.
    /// Per-member and cumulative read limits apply, and the returned caller-owned stream survives inspection disposal.</summary>
    public Stream OpenStorageStream(int ordinal, CancellationToken cancellationToken = default) {
        try {
            lock (_gate) {
                ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, StorageStreams.Count);
                ArchiveStorageStream entry = StorageStreams[ordinal];
                _limits.CheckEntry(entry.Length);
                ArchiveLimits.Check(entry.Length, Math.Min(_limits.Entry, int.MaxValue), "MaxEntryBytes");
                ArchiveLimits.Check(entry.Length, _limits.Expanded - _readBytes, "MaxExpandedBytes");
                _limits.Operation.ReserveRead(entry.Length, entry.Length, entry.Length);
                ArchiveLimits.Add(ref _readBytes, entry.Length, _limits.Expanded, "MaxExpandedBytes");
                using Stream source = _database!.OpenRawStream(entry.RawName, cancellationToken);
                byte[] payload = OfficeArchiveSafety.ReadEntryBytes(source, entry.Length, _limits.Entry, cancellationToken);
                if (payload.LongLength != entry.Length) throw ArchiveCorruption.Create("MSI raw stream length differs from its declared complete size.");
                cancellationToken.ThrowIfCancellationRequested();
                return new MemoryStream(payload, writable: false);
            }
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Whether the archive holds 7z AES-encrypted folders, which a rewrite could not keep encrypted.</summary>
    internal bool HasEncryptedSevenZipFolders => _sevenZip?.HasEncryptedFolders == true;

    /// <summary>Releases the input snapshot and indexes. Already returned member streams and immutable inventory metadata remain usable.</summary>
    public void Dispose() {
        lock (_gate) {
            if (_disposed) return;
            _limits.ForgetPasswords();
            _disposed = true; _database?.Dispose(); _databaseSource?.Dispose();
            _database = null; _databaseSource = null; _cabinets.Clear();
            _tar?.Dispose(); _tar = null; _tarMembers = null;
            _retiredContainerWork = (_sevenZip?.Work ?? 0) + (_rar5?.Work ?? 0) + (_rarLegacy?.Work ?? 0) + (_package?.Work ?? 0);
            _rarLegacy?.Dispose();
            _rarLegacy = null;
            _rarLegacySnapshots?.Dispose();
            _rarLegacySnapshots = null;
            _package = null;
            ForgetKeptFolder();
            _sevenZip?.Dispose();
            _sevenZip = null; _rar5 = null;
            _rar5VolumeSnapshots?.Dispose(); _rar5VolumeSnapshots = null;
            // Range streams already returned keep a shared snapshot open until they are disposed too.
            if (_lease != null) _lease.Release();
            else (_snapshot ?? _zipSource)?.Dispose();
            _lease = null; _snapshot = null; _zipSource = null; _zipRecords = null;
        }
    }
    private void ThrowIfDisposed() { if (_disposed) throw new ObjectDisposedException(nameof(ArchiveReader)); }
    private static ArchiveEntry Entry(OfficeCabinetMemberInfo member, int ordinal, string? rawFileName,
        string? path, string? cabinet, int? sequence) {
        int method = member.Compression & 15;
        ArchiveCompression compression = method == 0 ? ArchiveCompression.Stored : method == 1 ? ArchiveCompression.MsZip
            : method == 2 ? ArchiveCompression.Quantum : method == 3 ? ArchiveCompression.Lzx : ArchiveCompression.Unknown;
        var diagnostic = member.UnsupportedCode == null ? null : new ArchiveDiagnostic(member.UnsupportedCode,
            "The declared ZIP member or CAB folder compression or its parameters are unsupported.");
        return new ArchiveEntry(ordinal, member.Name, rawFileName, path, member.Length, cabinet,
            member.Ordinal, sequence, compression, member.Compression, member.FolderOrdinal,
            member.FolderCompressedBytes, member.FolderExpandedBytes, member.FolderFrameCount, member.FolderChecksumFrameCount, diagnostic,
            lastWriteTime: ArchiveTimestamp.ReadCabinet(member.Timestamp).Value);
    }
}
