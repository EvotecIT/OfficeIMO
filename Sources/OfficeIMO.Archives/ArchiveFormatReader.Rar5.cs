using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

internal static partial class ArchiveFormatReader {
    /// <summary>Reads ZIP, 7z or stored legacy RAR by its leading magic, with RAR5 (including SFX) as the fallback.</summary>
    internal static (ArchiveFormatKind Format, IReadOnlyList<ArchiveMemberData> Entries) ReadZipSevenZipOrRar(
        Stream source, ArchiveMemberReadOptions options, CancellationToken token) {
        ArchiveLimits limits = options.Limits();
        using Stream snapshot = Snapshot(source, limits, token);
        return ArchiveExtractor.DetectLeadingMagic(snapshot, token) switch {
            ArchiveFormatKind.Zip => (ArchiveFormatKind.Zip, Read(snapshot, limits, token, inputAdmitted: true)),
            ArchiveFormatKind.SevenZip => (ArchiveFormatKind.SevenZip, ReadSevenZip(snapshot, limits, token)),
            ArchiveFormatKind.RarLegacy => (ArchiveFormatKind.RarLegacy, ReadLegacy()),
            _ => (ArchiveFormatKind.Rar5, ReadRar5(Rar5Archive.Open(snapshot, limits, token), token))
        };

        IReadOnlyList<ArchiveMemberData> ReadLegacy() {
            using var archive = RarLegacyArchive.Open(new[] { snapshot }, limits, token);
            return ReadRarLegacy(archive, limits, token);
        }
    }

    /// <summary>Lists the authoritative file headers of a RAR5 archive in file order. The source remains open.</summary>
    public static IReadOnlyList<Rar5ArchiveEntry> ListRar5(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) => InspectRar5(source, options, cancellationToken).Entries;

    /// <summary>Reads the authoritative file table and verifies the archive comment when stored. The source remains open.</summary>
    public static Rar5ArchiveInfo InspectRar5(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        return Rar5Archive.Open(snapshot, limits, cancellationToken).Describe(1);
    }

    /// <summary>Reads the file table and optional comment of a complete RAR5 set supplied in volume order.
    /// Each stream is read from its current position to EOF and left open.</summary>
    public static Rar5ArchiveInfo InspectRar5Volumes(IReadOnlyList<Stream> volumes, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        WithRar5Volumes(volumes, options, cancellationToken, archive => archive.Describe(volumes.Count));

    /// <summary>Returns selected supported RAR5 files in primary header order after verifying their checksums.
    /// The caller must keep source bytes unchanged for the duration of the read.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadRar5(byte[] data, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        ArchiveLimits.Check(data.LongLength, limits.Input, nameof(ArchiveMemberReadOptions.MaxInputBytes));
        limits.Operation.AdmitInput(data.LongLength);
        using var source = new MemoryStream(data, writable: false);
        return ReadRar5(Rar5Archive.Open(source, limits, cancellationToken), cancellationToken);
    }

    /// <summary>Reads and verifies selected supported RAR5 entries from the stream's current position to EOF, leaving it open.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadRar5(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        return ReadRar5(Rar5Archive.Open(snapshot, limits, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the verified files of a complete RAR5 set supplied in volume order.
    /// Each stream is read from its current position to EOF and left open.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadRar5Volumes(IReadOnlyList<Stream> volumes, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        WithRar5Volumes(volumes, options, cancellationToken, archive => ReadRar5(archive, cancellationToken));

    private static IReadOnlyList<ArchiveMemberData> ReadRar5(Rar5Archive archive, CancellationToken token) {
        var members = new List<ArchiveMemberData>();
        archive.Read((path, data) => members.Add(new ArchiveMemberData(path, data)), token);
        return members.AsReadOnly();
    }

    private static T WithRar5Volumes<T>(IReadOnlyList<Stream> volumes, ArchiveMemberReadOptions? options, CancellationToken token,
        Func<Rar5Archive, T> consume) {
        ArgumentNullException.ThrowIfNull(volumes);
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Rar5VolumeSnapshots snapshots = Rar5VolumeSnapshots.Create(volumes, limits, token, restoreSeekablePositions: false);
        return consume(Rar5Archive.Open(snapshots.Volumes, limits, token));
    }
}
