using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

internal static partial class ArchiveFormatReader {
    /// <summary>Lists the file table of the supplied 7z parts in order from their current positions, leaving every part open.</summary>
    public static IReadOnlyList<SevenZipArchiveEntry> ListSevenZipVolumes(IReadOnlyList<Stream> orderedVolumes,
        ArchiveMemberReadOptions? options = null, CancellationToken cancellationToken = default) {
        using Stream source = SevenZipVolumeStream.Open(orderedVolumes, cancellationToken);
        return ListSevenZip(source, options, cancellationToken);
    }

    /// <summary>Reads selected regular files from the supplied 7z parts in order from their current positions and leaves every part open.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadSevenZipVolumes(IReadOnlyList<Stream> orderedVolumes,
        ArchiveMemberReadOptions? options = null, CancellationToken cancellationToken = default) {
        using Stream source = SevenZipVolumeStream.Open(orderedVolumes, cancellationToken);
        return ReadSevenZip(source, options, cancellationToken);
    }

    /// <summary>Lists the validated file table of a 7z archive. Encoded metadata may be decompressed,
    /// but file payloads are not decoded. The source is read from its current position and left open.</summary>
    /// <exception cref="NotSupportedException">The archive uses an unsupported structure, codec or encryption profile.</exception>
    /// <exception cref="ArchivePasswordException">The encrypted file table requires a password or could not be verified.</exception>
    public static IReadOnlyList<SevenZipArchiveEntry> ListSevenZip(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        using SevenZipArchive archive = SevenZipArchive.Open(snapshot, limits, cancellationToken);
        return archive.List();
    }

    /// <summary>Reads selected regular files from 7z bytes, verifying the complete containing solid folders
    /// before returning. The caller must leave the input bytes unchanged for the duration of the call.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadSevenZip(byte[] data, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits.Check(data.LongLength, limits.Input, nameof(ArchiveMemberReadOptions.MaxInputBytes));
        limits.Operation.AdmitInput(data.LongLength);
        using var source = new MemoryStream(data, writable: false);
        return ReadSevenZip(source, limits, cancellationToken);
    }

    /// <summary>Reads selected regular files of a 7z archive from the stream's current position, leaving it open.
    /// Entire selected solid folders are verified, even when only one member is requested.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadSevenZip(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArchiveLimits limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        return ReadSevenZip(snapshot, limits, cancellationToken);
    }

    private static IReadOnlyList<ArchiveMemberData> ReadSevenZip(Stream source, ArchiveLimits limits, CancellationToken token) {
        using SevenZipArchive archive = SevenZipArchive.Open(source, limits, token);
        var entries = new List<ArchiveMemberData>();
        archive.Read((path, buffer, offset, length) => {
            var owned = new byte[length];
            Buffer.BlockCopy(buffer, offset, owned, 0, length);
            entries.Add(new ArchiveMemberData(path, owned));
        }, token);
        return Array.AsReadOnly(entries.OrderBy(entry => entry.RelativePath, StringComparer.Ordinal).ToArray());
    }
}
