using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Extracts ZIP parts in the given stream order. Each part is consumed from its current position and left open.</summary>
    internal static ArchiveExtractionResult ExtractZipVolumes(IReadOnlyList<Stream> orderedVolumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        ExtractZipVolumes(destinationDirectory, options, cancellationToken,
            limits => ZipVolumeSnapshots.Create(orderedVolumes, limits, cancellationToken));

    /// <summary>Extracts ZIP volumes from the given paths in order into a fresh destination.</summary>
    internal static ArchiveExtractionResult ExtractZipVolumes(IReadOnlyList<string> orderedPaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        ExtractZipVolumes(destinationDirectory, options, cancellationToken,
            limits => ZipVolumeSnapshots.Create(orderedPaths, limits, cancellationToken));

    private static ArchiveExtractionResult ExtractZipVolumes(string destinationDirectory, ArchiveExtractionOptions? options,
        CancellationToken cancellationToken, Func<ArchiveLimits, (Stream Source, IReadOnlyList<long> Starts)> snapshot) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        cancellationToken.ThrowIfCancellationRequested();
        RequireAllowedFormat(limits, ArchiveFormatKind.Zip);
        var output = ResolveDestination(destinationDirectory, limits);
        var (source, starts) = snapshot(limits);
        using (source)
            return Extract(source, output, limits, null, cancellationToken, inputAdmitted: true,
                formatHint: ArchiveFormatKind.Zip, zipVolumeStarts: starts);
    }

    private static void ExtractZip(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token, IReadOnlyList<long>? volumeStarts) {
        long written = total;
        var directories = new List<(string Path, DateTimeOffset? LastWriteTime)>();
        ZipArchiveContent.Read(source, limits, (path, payload, record) => {
            if (ZipArchiveContent.IsSymbolicLink(record)) {
                limits.LinkPlan.Add(limits.Links, path, ArchiveEntryKind.SymbolicLink,
                    ReadLinkTarget(payload, record.UncompressedSize, limits, token), "ZIP");
                return;
            }
            WriteStream(staging, path, payload, record.UncompressedSize, limits, files, ref written, token,
                ReadTime(record, limits.Overwrite == ArchiveExtractionConflict.OverwriteIfNewer), ZipArchiveContent.UnixMode(record));
        }, token, (path, record) => directories.Add((path, ReadTime(record, compared: false).Value)), volumeStarts);
        PublishDirectories(staging, directories, token);
        total = written;

        // Only a comparison with an existing file needs the local header, and only when the directory has no UTC time.
        ArchiveMemberTime ReadTime(OfficeArchiveSafety.ZipCentralDirectoryRecord record, bool compared) =>
            ArchiveTimestamp.ReadZip(record.DosDate, record.DosTime, record.CentralExtra,
                localExtra: compared && ArchiveTimestamp.ReadZipUtc(record.DosDate, record.CentralExtra) == null
                    ? OfficeArchiveSafety.ReadZipLocalExtra(source, record) : null);
    }
}
