using OfficeIMO.Core.Internal;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

/// <summary>Creates bounded archive inventories and verifies complete member reads without extracting files or executing installer actions.</summary>
public static partial class ArchiveInspector {
    private const long MaximumInMemorySnapshotBytes = 64L * 1024 * 1024;
    /// <summary>Snapshots one complete CAB set in explicit volume order and lists its logical members.
    /// Streams are consumed from their current positions and left open. The combined input and cabinet-count limits apply.
    /// Embedded cabinet links are metadata and never select additional sources.</summary>
    internal static ArchiveInspection OpenCabinetVolumes(IReadOnlyList<Stream> orderedVolumes, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(orderedVolumes);
        var requested = options ?? new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(requested);
        byte[][] parts = CabinetVolumeSources.Snapshot(orderedVolumes, limits, cancellationToken, out long length);
        return new ArchiveInspection(parts, length, limits, requested.MaxDirectoryRecords, cancellationToken);
    }

    /// <summary>Snapshots a complete legacy RAR set in explicit volume order and lists its authored members.
    /// Each stream is consumed from its current position through EOF and left open. The combined snapshot
    /// spills to private temporary storage above 8 MiB.</summary>
    internal static ArchiveInspection OpenRarLegacyVolumes(IReadOnlyList<Stream> volumes, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        var requested = options ?? new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(requested);
        RarLegacyVolumeSources snapshots = RarLegacyVolumeSources.Snapshot(volumes, limits, cancellationToken);
        return new ArchiveInspection(snapshots, limits, requested.MaxDirectoryRecords, cancellationToken);
    }

    /// <summary>Snapshots one package and indexes its authored members. A .lzma path selects LZMA-alone.
    /// A .br or .tar.br path selects Brotli. ZIP input above 64 MiB uses private temporary storage.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="ArchiveCorruptionException">The input is malformed or inconsistent.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported container or metadata profile.</exception>
    public static ArchiveInspection Open(string packagePath, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(packagePath);
            using var source = new FileStream(packagePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            return Open(source, options, cancellationToken, Path.GetFileName(packagePath));
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Snapshots a readable seekable stream from its beginning, restores its original position on success or failure,
    /// and leaves it open. Nonseekable streams are consumed from their current position through EOF under the input limit.
    /// Later reads use the immutable snapshot and their own cancellation tokens.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="ArchiveCorruptionException">The input is malformed or inconsistent.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported container or metadata profile.</exception>
    public static ArchiveInspection Open(Stream source, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        try { return Open(source, options, cancellationToken, null); } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Indexes a stream with a source name. A .br or .tar.br name selects Brotli and a .lzma name selects LZMA-alone.
    /// Seekable streams are read from their beginning and their original positions are restored. The source stays open.</summary>
    public static ArchiveInspection Open(Stream source, ArchiveInspectionOptions? options, CancellationToken cancellationToken,
        string? sourceName) {
        try {
            return Open(source, options, cancellationToken, sourceName == null ? null : Path.GetFileName(sourceName), formatHint: null);
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Snapshots one complete RAR5 set from explicitly ordered paths. All source handles are closed
    /// before returning. The resulting session owns its snapshots and supports planning and verified reads.</summary>
    internal static ArchiveInspection OpenRar5Volumes(IReadOnlyList<string> volumePaths, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        ArchiveInspectionOptions requested = options ?? new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(requested);
        return new ArchiveInspection(Rar5VolumeSnapshots.Create(volumePaths, limits, cancellationToken), limits, cancellationToken);
    }

    /// <summary>Snapshots one complete RAR5 set from explicitly ordered streams within one aggregate input limit.
    /// Seekable streams are read from their beginning and their original positions are restored. Nonseekable streams
    /// are consumed from their current positions. All caller streams remain open.</summary>
    internal static ArchiveInspection OpenRar5Volumes(IReadOnlyList<Stream> volumes, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumes);
        ArchiveInspectionOptions requested = options ?? new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(requested);
        var snapshots = Rar5VolumeSnapshots.Create(volumes, limits, cancellationToken, restoreSeekablePositions: true);
        return new ArchiveInspection(snapshots, limits, cancellationToken);
    }

    /// <summary>Snapshots consecutive numeric .7z volumes starting with the .7z.001 path. The first missing suffix ends discovery.</summary>
    internal static ArchiveInspection OpenSevenZipVolumes(string firstVolumePath, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        using Stream source = SevenZipVolumeStream.Open(firstVolumePath, cancellationToken);
        return Open(source, options, cancellationToken, null, ArchiveFormatKind.SevenZip);
    }

    /// <summary>Snapshots the supplied 7z volumes in order from their current positions. All part streams remain open.</summary>
    internal static ArchiveInspection OpenSevenZipVolumes(IReadOnlyList<Stream> orderedVolumes, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        using Stream source = SevenZipVolumeStream.Open(orderedVolumes, cancellationToken);
        return Open(source, options, cancellationToken, null, ArchiveFormatKind.SevenZip);
    }

    /// <summary>Identifies an archive container or compressed stream from its leading bytes without decoding members.
    /// The stream is read from its beginning and its position is restored. A compressed stream reports its wrapper, for
    /// example <see cref="ArchiveFormat.GZip"/>; opening it tells a compressed TAR archive apart from a single file.</summary>
    /// <returns>The detected format, or null when the bytes match no supported format.</returns>
    public static ArchiveFormat? Detect(Stream source, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead || !source.CanSeek) throw new ArgumentException("Detection requires a readable, seekable stream.", nameof(source));
        try { return ArchiveFormat.From(ArchiveExtractor.Detect(source, cancellationToken)); }
        catch (NotSupportedException) { return null; }
    }

    private static ArchiveInspection Open(Stream source, ArchiveInspectionOptions? options, CancellationToken cancellationToken,
        string? sourceName, ArchiveFormatKind? formatHint) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead) throw new ArgumentException("Inspection requires a readable stream.", nameof(source));
        var requested = options ?? new ArchiveInspectionOptions();
        var limits = CreateLimits(requested);
        int directoryRecords = requested.MaxDirectoryRecords;
        cancellationToken.ThrowIfCancellationRequested();
        formatHint ??= StreamCodecs.FormatFromSourceName(sourceName);
        if (!source.CanSeek) return SnapshotNonseekable(source, limits, directoryRecords, cancellationToken, formatHint, sourceName);
        long originalPosition = source.Position;
        ArchiveInspection? inspection = null;
        try {
            long length = source.Length;
            ArchiveLimits.Check(length, limits.Input, nameof(requested.MaxInputBytes));
            limits.Operation.AdmitInput(length);
            source.Position = 0;
            ArchiveFormatKind format = formatHint
                ?? ArchiveExtractor.Detect(source, cancellationToken, null, limits.SevenZipPrefix, limits.ZipPrefix);
            source.Position = 0;
            if (ArchiveInspection.UsesStreamInventory(format)) {
                Stream snapshot = length > MaximumInMemorySnapshotBytes
                    ? ArchiveTemporaryFile.Create() : new MemoryStream((int)length);
                try {
                    CopySnapshot(source, snapshot, length, cancellationToken);
                    snapshot.Position = 0;
                    inspection = new ArchiveInspection(snapshot, limits, directoryRecords, cancellationToken, format, sourceName);
                    return inspection;
                } catch { snapshot.Dispose(); throw; }
            }
            ArchiveLimits.Check(length, Math.Min(limits.Input, int.MaxValue), nameof(requested.MaxInputBytes));
            var data = new byte[(int)length];
            int offset = 0;
            while (offset < data.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = source.Read(data, offset, Math.Min(65536, data.Length - offset));
                if (read <= 0) throw new ArchiveCorruptionException("Package ended before its declared stream length.");
                offset += read;
            }
            cancellationToken.ThrowIfCancellationRequested();
            inspection = new ArchiveInspection(data, limits, directoryRecords, cancellationToken, format);
            return inspection;
        } finally {
            try { source.Position = originalPosition; }
            catch { inspection?.Dispose(); throw; }
        }
    }

    /// <summary>Indexes an existing immutable ZIP snapshot without copying it. By default inspection takes ownership;
    /// the caller disposes it on admission failure. With leaveOpen, the caller must retain the snapshot unchanged
    /// throughout inspection; a non-owning view preserves its position and lifetime, including on failure.</summary>
    internal static ArchiveInspection OpenZipSnapshot(Stream snapshot, ArchiveInspectionOptions options, CancellationToken token,
        bool leaveOpen = false) {
        var limits = CreateLimits(options);
        ArchiveLimits.Check(snapshot.Length, limits.Input, nameof(options.MaxInputBytes));
        limits.Operation.AdmitInput(snapshot.Length);
        Stream input = leaveOpen ? new SeekableReadWindowStream(snapshot, 0, snapshot.Length, preserveSourcePosition: true) : snapshot;
        return new ArchiveInspection(input, limits, options.MaxDirectoryRecords, token);
    }

    /// <summary>Indexes a stream-backed container without making a second copy of its immutable snapshot.</summary>
    internal static ArchiveInspection OpenArchiveSnapshot(Stream snapshot, ArchiveFormatKind format, ArchiveInspectionOptions options,
        CancellationToken token, string? sourceName) {
        var limits = CreateLimits(options);
        ArchiveLimits.Check(snapshot.Length, limits.Input, nameof(options.MaxInputBytes));
        limits.Operation.AdmitInput(snapshot.Length);
        Stream input = new SeekableReadWindowStream(snapshot, 0, snapshot.Length, preserveSourcePosition: true);
        return new ArchiveInspection(input, limits, options.MaxDirectoryRecords, token, format, sourceName, boundDeclaredTarMembers: false);
    }

    internal static ArchiveLimits CreateLimits(ArchiveInspectionOptions requested) {
        var limits = new ArchiveLimits(new ArchiveExtractionOptions {
            OperationBudget = requested.OperationBudget, ZipLegacyCodePage = requested.ZipLegacyCodePage, Password = requested.Password,
            MaxCompressionRatio = requested.MaxCompressionRatio,
            MaxSevenZipPrefixBytes = requested.MaxSevenZipPrefixBytes, MaxZipPrefixBytes = requested.MaxZipPrefixBytes,
            MaxInputBytes = requested.MaxInputBytes, MaxEntryCount = requested.MaxEntryCount, MaxWindowBytes = requested.MaxWindowBytes,
            MaxCabinetCount = requested.MaxCabinetCount, MaxEntryBytes = requested.MaxEntryBytes,
            MaxExpandedBytes = requested.MaxExpandedBytes, MaxDecompressionWorkBytes = requested.MaxDecompressionWorkBytes,
            MaxMetadataBytes = requested.MaxMetadataBytes, MaxTableRows = requested.MaxTableRows,
            MaxStringPoolEntries = requested.MaxStringPoolEntries, MaxPathDepth = requested.MaxPathDepth,
            MaxPathLength = requested.MaxPathLength
        });
        if (requested.MaxDirectoryRecords < 1) throw new ArgumentOutOfRangeException(nameof(requested.MaxDirectoryRecords));
        ArgumentOutOfRangeException.ThrowIfNegative(requested.MaxTemporaryBytes, nameof(requested.MaxTemporaryBytes));
        limits.TemporaryBytes = requested.MaxTemporaryBytes;
        limits.DeferZipExpansionLimitsUntilRead = requested.DeferZipExpansionLimitsUntilRead;
        limits.DeferSevenZipEntrySizeLimitUntilRead = requested.DeferSevenZipEntrySizeLimitUntilRead;
        limits.DeferTarEntrySizeLimitUntilRead = requested.DeferTarEntrySizeLimitUntilRead;
        limits.DeferRar5EntrySizeLimitUntilRead = requested.DeferRar5EntrySizeLimitUntilRead;
        limits.DeferRarLegacyEntrySizeLimitUntilRead = requested.DeferRarLegacyEntrySizeLimitUntilRead;
        return limits;
    }

    private static ArchiveInspection SnapshotNonseekable(Stream source, ArchiveLimits limits, int directoryRecords,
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
                if (read > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveInspectionOptions.MaxInputBytes), maximum);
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
            if (ArchiveInspection.UsesStreamInventory(format)) {
                int volumeCount = source is SevenZipVolumeStream volumes ? volumes.VolumeCount : 1;
                var inspection = new ArchiveInspection(snapshot, limits, directoryRecords, token, format, sourceName, volumeCount: volumeCount);
                snapshot = null;
                return inspection;
            }
            ArchiveLimits.Check(snapshot.Length, Math.Min(limits.Input, int.MaxValue), nameof(ArchiveInspectionOptions.MaxInputBytes));
            snapshot.Position = 0;
            using var bytes = new MemoryStream((int)snapshot.Length);
            CopySnapshot(snapshot, bytes, snapshot.Length, token);
            return new ArchiveInspection(bytes.GetBuffer(), limits, directoryRecords, token, format);
        } finally { snapshot?.Dispose(); }
    }

    private static void CopySnapshot(Stream source, Stream destination, long length, CancellationToken token) {
        var buffer = new byte[65536];
        long remaining = length;
        while (remaining > 0) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            if (read == 0) throw new ArchiveCorruptionException("Package ended before its declared stream length.");
            destination.Write(buffer, 0, read); remaining -= read;
        }
        token.ThrowIfCancellationRequested();
    }
}
