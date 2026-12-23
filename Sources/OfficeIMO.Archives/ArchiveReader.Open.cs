using OfficeIMO.Core.Internal;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

/// <summary>Creates bounded archive inventories and verifies complete member reads without extracting files or executing installer actions.</summary>
public sealed partial class ArchiveReader {
    private const long MaximumInMemorySnapshotBytes = 64L * 1024 * 1024;
    /// <summary>Snapshots one complete CAB set in explicit volume order and lists its logical members.
    /// Streams are consumed from their current positions and left open. The combined input and cabinet-count limits apply.
    /// Embedded cabinet links are metadata and never select additional sources.</summary>
    internal static ArchiveReader OpenCabinetVolumes(IReadOnlyList<Stream> orderedVolumes, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(orderedVolumes);
        var requested = options ?? new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(requested);
        byte[][] parts = CabinetVolumeSources.Snapshot(orderedVolumes, limits, cancellationToken, out long length);
        return new ArchiveReader(parts, length, limits, requested.MaxDirectoryRecords, cancellationToken);
    }

    /// <summary>Snapshots a complete legacy RAR set in explicit volume order and lists its authored members.
    /// Each stream is consumed from its current position through EOF and left open. The combined snapshot
    /// spills to private temporary storage above 8 MiB.</summary>
    internal static ArchiveReader OpenRarLegacyVolumes(IReadOnlyList<Stream> volumes, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        var requested = options ?? new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(requested);
        RarLegacyVolumeSources snapshots = RarLegacyVolumeSources.Snapshot(volumes, limits, cancellationToken);
        return new ArchiveReader(snapshots, limits, requested.MaxDirectoryRecords, cancellationToken);
    }

    /// <summary>Snapshots one package and indexes its authored members. A .lzma path selects LZMA-alone.
    /// A .br or .tar.br path selects Brotli. ZIP input above 64 MiB uses private temporary storage.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The input is malformed or inconsistent.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported container or metadata profile.</exception>
    public static ArchiveReader Open(string path, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            return Open(source, options, cancellationToken, options?.SourceName ?? Path.GetFileName(path));
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Snapshots a readable seekable stream from its beginning, restores its original position on success or failure,
    /// and leaves it open. Nonseekable streams are consumed from their current position through EOF under the input limit.
    /// Later reads use the immutable snapshot and their own cancellation tokens. <see cref="ArchiveReaderOptions.SourceName"/>
    /// names a stream whose format or member name depends on its file name.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The input is malformed or inconsistent.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported container or metadata profile.</exception>
    public static ArchiveReader Open(Stream stream, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        try { return Open(stream, options, cancellationToken, options?.SourceName); } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Indexes a stream with a source name that overrides <see cref="ArchiveReaderOptions.SourceName"/>.</summary>
    internal static ArchiveReader Open(Stream stream, ArchiveReaderOptions? options, CancellationToken cancellationToken,
        string? sourceName) {
        try {
            return Open(stream, options, cancellationToken, sourceName == null ? null : Path.GetFileName(sourceName), formatHint: null);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Snapshots one complete RAR5 set from explicitly ordered paths. All source handles are closed
    /// before returning. The resulting session owns its snapshots and supports planning and verified reads.</summary>
    internal static ArchiveReader OpenRar5Volumes(IReadOnlyList<string> volumePaths, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        ArchiveReaderOptions requested = options ?? new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(requested);
        return new ArchiveReader(Rar5VolumeSnapshots.Create(volumePaths, limits, cancellationToken), limits, cancellationToken);
    }

    /// <summary>Snapshots one complete RAR5 set from explicitly ordered streams within one aggregate input limit.
    /// Seekable streams are read from their beginning and their original positions are restored. Nonseekable streams
    /// are consumed from their current positions. All caller streams remain open.</summary>
    internal static ArchiveReader OpenRar5Volumes(IReadOnlyList<Stream> volumes, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumes);
        ArchiveReaderOptions requested = options ?? new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(requested);
        var snapshots = Rar5VolumeSnapshots.Create(volumes, limits, cancellationToken, restoreSeekablePositions: true);
        return new ArchiveReader(snapshots, limits, cancellationToken);
    }

    /// <summary>Snapshots consecutive numeric .7z volumes starting with the .7z.001 path. The first missing suffix ends discovery.</summary>
    internal static ArchiveReader OpenSevenZipVolumes(string firstVolumePath, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        using Stream source = ArchiveVolumeStream.Open(firstVolumePath, cancellationToken);
        return Open(source, options, cancellationToken, null, ArchiveFormatKind.SevenZip);
    }

    /// <summary>Snapshots the supplied 7z volumes in order from their current positions. All part streams remain open.</summary>
    internal static ArchiveReader OpenSevenZipVolumes(IReadOnlyList<Stream> orderedVolumes, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        using Stream source = ArchiveVolumeStream.Open(orderedVolumes, cancellationToken);
        return Open(source, options, cancellationToken, null, ArchiveFormatKind.SevenZip);
    }

    /// <summary>Identifies an archive container or compressed stream from its signature without decoding members.
    /// The stream is read from its beginning and its position is restored. A compressed stream reports its wrapper, for
    /// example <see cref="ArchiveFormat.GZip"/>; opening it tells a compressed TAR archive apart from a single file.</summary>
    /// <returns>The detected format, or null when the bytes match no supported format.</returns>
    public static ArchiveFormat? Detect(Stream source, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead || !source.CanSeek) throw new ArgumentException("Detection requires a readable, seekable stream.", nameof(source));
        try { return ArchiveFormat.From(ArchiveExtractor.Detect(source, cancellationToken)); }
        catch (NotSupportedException) { return null; }
    }

    private static ArchiveReader Open(Stream stream, ArchiveReaderOptions? options, CancellationToken cancellationToken,
        string? sourceName, ArchiveFormatKind? formatHint, bool inputAdmitted = false, ArchiveLimits? admitted = null) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Inspection requires a readable stream.", nameof(stream));
        var requested = options ?? new ArchiveReaderOptions();
        var limits = admitted ?? CreateLimits(requested);
        int directoryRecords = requested.MaxDirectoryRecords;
        cancellationToken.ThrowIfCancellationRequested();
        formatHint ??= StreamCodecs.FormatFromSourceName(sourceName);
        if (!stream.CanSeek) return SnapshotNonseekable(stream, limits, directoryRecords, cancellationToken, formatHint, sourceName);
        long originalPosition = stream.Position;
        ArchiveReader? inspection = null;
        try {
            long length = stream.Length;
            ArchiveLimits.Check(length, limits.Input, nameof(requested.MaxInputBytes));
            // Input staged under the shared budget was charged as it was read.
            limits.Operation.AdmitInput(inputAdmitted || admitted != null ? 0 : length);
            stream.Position = 0;
            ArchiveFormatKind format = formatHint
                ?? ArchiveExtractor.Detect(stream, cancellationToken, null, limits.SevenZipPrefix, limits.ZipPrefix);
            stream.Position = 0;
            if (ArchiveReader.UsesStreamInventory(format)) {
                Stream snapshot = length > MaximumInMemorySnapshotBytes ? ArchiveTemporaryFile.Create()
                    : new MemoryStream(ReadInput(stream, (int)length, cancellationToken), 0, (int)length, writable: false, publiclyVisible: true);
                try {
                    if (length > MaximumInMemorySnapshotBytes) CopySnapshot(stream, snapshot, length, cancellationToken);
                    snapshot.Position = 0;
                    inspection = new ArchiveReader(snapshot, limits, directoryRecords, cancellationToken, format, sourceName);
                    return inspection;
                } catch { snapshot.Dispose(); throw; }
            }
            ArchiveLimits.Check(length, Math.Min(limits.Input, int.MaxValue), nameof(requested.MaxInputBytes));
            byte[] data = ReadInput(stream, (int)length, cancellationToken);
            inspection = new ArchiveReader(data, limits, directoryRecords, cancellationToken, format);
            return inspection;
        } finally {
            try { stream.Position = originalPosition; }
            catch { inspection?.Dispose(); throw; }
        }
    }

    /// <summary>Opens a seekable input, as a known format, under limits whose operation budget already admitted it, so
    /// reads are measured against that input.</summary>
    internal static ArchiveReader OpenAdmitted(Stream source, ArchiveReaderOptions options, ArchiveLimits limits, ArchiveFormatKind format,
        CancellationToken token) => Open(source, options, token, null, format, admitted: limits);

    /// <summary>Indexes an existing immutable ZIP snapshot without copying it. By default inspection takes ownership;
    /// the caller disposes it on admission failure. With leaveOpen, the caller must retain the snapshot unchanged
    /// throughout inspection; a non-owning view preserves its position and lifetime, including on failure.</summary>
    internal static ArchiveReader OpenZipSnapshot(Stream snapshot, ArchiveReaderOptions options, CancellationToken token,
        bool leaveOpen = false) {
        var limits = CreateLimits(options);
        ArchiveLimits.Check(snapshot.Length, limits.Input, nameof(options.MaxInputBytes));
        limits.Operation.AdmitInput(snapshot.Length);
        Stream input = leaveOpen ? new SeekableReadWindowStream(snapshot, 0, snapshot.Length, preserveSourcePosition: true) : snapshot;
        return new ArchiveReader(input, limits, options.MaxDirectoryRecords, token);
    }

    /// <summary>Indexes a stream-backed container without making a second copy of its immutable snapshot.</summary>
    internal static ArchiveReader OpenArchiveSnapshot(Stream snapshot, ArchiveFormatKind format, ArchiveReaderOptions options,
        CancellationToken token, string? sourceName) {
        var limits = CreateLimits(options);
        ArchiveLimits.Check(snapshot.Length, limits.Input, nameof(options.MaxInputBytes));
        limits.Operation.AdmitInput(snapshot.Length);
        Stream input = new SeekableReadWindowStream(snapshot, 0, snapshot.Length, preserveSourcePosition: true);
        return new ArchiveReader(input, limits, options.MaxDirectoryRecords, token, format, sourceName, boundDeclaredTarMembers: false);
    }

    internal static ArchiveLimits CreateLimits(ArchiveReaderOptions requested) {
        var limits = new ArchiveLimits(new ArchiveExtractionOptions {
            OperationBudget = requested.OperationBudget, ZipLegacyCodePage = requested.ZipLegacyCodePage, TarLegacyCodePage = requested.TarLegacyCodePage, Password = requested.Password,
            MaxCompressionRatio = requested.MaxCompressionRatio,
            MaxSevenZipPrefixBytes = requested.MaxSevenZipPrefixBytes, MaxZipPrefixBytes = requested.MaxZipPrefixBytes,
            MaxInputBytes = requested.MaxInputBytes, MaxEntryCount = requested.MaxEntryCount, MaxWindowBytes = requested.MaxWindowBytes,
            MaxRar5DictionaryBytes = requested.MaxRar5DictionaryBytes,
            MaxCabinetCount = requested.MaxCabinetCount, MaxEntryBytes = requested.MaxEntryBytes,
            MaxExpandedBytes = requested.MaxExpandedBytes, MaxDecompressionWorkBytes = requested.MaxDecompressionWorkBytes,
            MaxMetadataBytes = requested.MaxMetadataBytes, MaxTableRows = requested.MaxTableRows,
            MaxStringPoolEntries = requested.MaxStringPoolEntries, MaxPathDepth = requested.MaxPathDepth,
            MaxPathLength = requested.MaxPathLength, MaxTemporaryBytes = requested.MaxTemporaryBytes,
            DeferZipExpansionLimitsUntilRead = requested.DeferZipExpansionLimitsUntilRead,
            DeferSevenZipEntrySizeLimitUntilRead = requested.DeferSevenZipEntrySizeLimitUntilRead,
            DeferTarEntrySizeLimitUntilRead = requested.DeferTarEntrySizeLimitUntilRead,
            DeferRar5EntrySizeLimitUntilRead = requested.DeferRar5EntrySizeLimitUntilRead,
            DeferRarLegacyEntrySizeLimitUntilRead = requested.DeferRarLegacyEntrySizeLimitUntilRead,
            OpenPkgAsPackage = requested.OpenPkgAsPackage, OpenDebAsPackage = requested.OpenDebAsPackage
        });
        if (requested.MaxDirectoryRecords < 1) throw new ArgumentOutOfRangeException(nameof(requested.MaxDirectoryRecords));
        return limits;
    }

    private static ArchiveReader SnapshotNonseekable(Stream source, ArchiveLimits limits, int directoryRecords,
        CancellationToken token, ArchiveFormatKind? formatHint, string? sourceName) {
        long maximum = limits.Input;
        Stream? snapshot = new MemoryStream();
        try {
            var buffer = new byte[65536];
            // Admit even an empty container so nested depth remains authoritative.
            limits.Operation.AdmitInput(0);
            while (true) {
                token.ThrowIfCancellationRequested();
                long remaining = maximum - snapshot.Length;
                long readBudget = Math.Min(remaining, limits.Operation.RemainingInputBytes);
                int count = readBudget >= buffer.Length ? buffer.Length : (int)readBudget + 1;
                int read = source.Read(buffer, 0, count);
                token.ThrowIfCancellationRequested();
                if (read == 0) break;
                if (read > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), maximum);
                limits.Operation.AdmitInput(read);
                if (snapshot is MemoryStream && snapshot.Length + read > MaximumInMemorySnapshotBytes) {
                    Stream file = ArchiveTemporaryFile.Create();
                    try {
                        snapshot.Position = 0;
                        CopySnapshot(snapshot, file, snapshot.Length, token);
                    } catch { file.Dispose(); throw; }
                    snapshot.Dispose(); snapshot = file;
                }
                snapshot.Write(buffer, 0, read);
            }
            token.ThrowIfCancellationRequested();
            snapshot.Position = 0;
            ArchiveFormatKind format = formatHint ?? ArchiveExtractor.Detect(snapshot, token, null, limits.SevenZipPrefix, limits.ZipPrefix);
            if (ArchiveReader.UsesStreamInventory(format)) {
                int volumeCount = source is ArchiveVolumeStream volumes ? volumes.VolumeCount : 1;
                var inspection = new ArchiveReader(snapshot, limits, directoryRecords, token, format, sourceName, volumeCount: volumeCount);
                snapshot = null;
                return inspection;
            }
            ArchiveLimits.Check(snapshot.Length, Math.Min(limits.Input, int.MaxValue), nameof(ArchiveReaderOptions.MaxInputBytes));
            snapshot.Position = 0;
            using var bytes = new MemoryStream((int)snapshot.Length);
            CopySnapshot(snapshot, bytes, snapshot.Length, token);
            return new ArchiveReader(bytes.GetBuffer(), limits, directoryRecords, token, format);
        } finally { snapshot?.Dispose(); }
    }

    private static byte[] ReadInput(Stream stream, int length, CancellationToken token) {
        byte[] data = ArchiveBuffers.Allocate(length);
        for (int offset = 0; offset < length;) {
            token.ThrowIfCancellationRequested();
            int read = stream.Read(data, offset, Math.Min(65536, length - offset));
            if (read <= 0) throw ArchiveCorruption.Create("Package ended before its declared stream length.");
            offset += read;
        }
        token.ThrowIfCancellationRequested();
        return data;
    }

    private static void CopySnapshot(Stream source, Stream destination, long length, CancellationToken token) {
        // Chunks above the buffer of a temporary file go to it directly.
        var buffer = ArchiveBuffers.Allocate((int)Math.Min(1024 * 1024, Math.Max(1, length)));
        long remaining = length;
        while (remaining > 0) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            if (read == 0) throw ArchiveCorruption.Create("Package ended before its declared stream length.");
            destination.Write(buffer, 0, read); remaining -= read;
        }
        token.ThrowIfCancellationRequested();
    }
}
