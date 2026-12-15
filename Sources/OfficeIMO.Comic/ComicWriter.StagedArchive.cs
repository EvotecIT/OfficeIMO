using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Comic;

public static partial class ComicWriter {
    /// <summary>Writes an explicitly ordered RAR5 comic set to verified CBZ without retaining all its page bytes in memory.
    /// Source and destination streams stay open. The destination is replaced only after the staged result verifies.</summary>
    public static OfficeConversionReport ExportRar5VolumesAsCbz(IReadOnlyList<Stream> volumes, Stream destination,
        ComicCbzExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable CBZ destination is required.", nameof(destination));
        ComicCbzExportOptions effective = ComicCbzExportOptions.Snapshot(options);
        string sourceName = effective.SourceName ?? "comic.cbr";
        long maxInputBytes = effective.MaxInputBytes, maxOutputBytes = effective.MaxOutputBytes;
        OfficeLossPolicy lossPolicy = effective.LossPolicy;
        var inspectionOptions = ComicReader.ComicInspectionOptions(maxInputBytes, ExpandedLimit(maxInputBytes, maxOutputBytes), effective.Password);
        using var inspection = ArchiveReader.OpenRar5Volumes(volumes, inspectionOptions, cancellationToken);
        using var staged = new OfficeBoundedTemporaryStream(maxOutputBytes);
        OfficeConversionReport report = WriteSelectedArchive(inspection, sourceName, "CBR", staged, inspectionOptions.MaxTemporaryBytes,
            lossPolicy, cancellationToken);
        PublishStagedComic(staged, destination, maxOutputBytes, cancellationToken);
        return report;
    }

    private static OfficeConversionReport ExportStagedComic(Stream source, string sourceName, Stream destination,
        long maximumInputBytes, long maximumOutputBytes, OfficeLossPolicy lossPolicy, string? sourcePassword, CancellationToken token) {
        using var staged = new OfficeBoundedTemporaryStream(maximumOutputBytes);
        OfficeConversionReport report = WriteComicToStage(source, sourceName, staged, maximumInputBytes, maximumOutputBytes,
            lossPolicy, token, sourceIsPrivateSnapshot: false, sourcePassword: sourcePassword);
        PublishStagedComic(staged, destination, maximumOutputBytes, token);
        return report;
    }

    /// <summary>Writes a supported comic to private staging, leaving verification and publication to the caller.</summary>
    internal static OfficeConversionReport WriteComicToStage(Stream source, string sourceName, Stream staged,
        long maximumInputBytes, long maximumOutputBytes, OfficeLossPolicy lossPolicy, CancellationToken token, bool sourceIsPrivateSnapshot,
        string? sourcePassword = null) {
        if (ComicReader.IsCbt(sourceName))
            return WriteCbtToStage(source, sourceName, staged, maximumInputBytes, maximumOutputBytes, lossPolicy, token, sourceIsPrivateSnapshot);
        ArgumentNullException.ThrowIfNull(source);
        var options = ComicReader.ComicInspectionOptions(maximumInputBytes, ExpandedLimit(maximumInputBytes, maximumOutputBytes), sourcePassword);
        using Stream? snapshot = sourceIsPrivateSnapshot ? null : ArchiveFormatReader.Snapshot(source, ArchiveReader.CreateLimits(options), token);
        Stream input = snapshot ?? source;
        input.Position = 0;
        ArchiveFormatKind? leading = ArchiveExtractor.DetectLeadingMagic(input, token);
        input.Position = 0;
        if (ComicReader.IsCbr(sourceName) && leading == ArchiveFormatKind.Zip)
            return ExportBufferedCbz(input, sourceName, staged, maximumInputBytes, maximumOutputBytes, lossPolicy, token, sourcePassword);
        ArchiveFormatKind format = ComicReader.IsSevenZip(sourceName) ? ArchiveFormatKind.SevenZip : leading switch {
            ArchiveFormatKind.SevenZip => ArchiveFormatKind.SevenZip,
            ArchiveFormatKind.RarLegacy => ArchiveFormatKind.RarLegacy,
            _ => ArchiveFormatKind.Rar5
        };
        using ArchiveReader inspection = ArchiveReader.OpenArchiveSnapshot(input, format, options, token, sourceName);
        return WriteSelectedArchive(inspection, sourceName, format == ArchiveFormatKind.SevenZip ? "CB7" : "CBR", staged,
            options.MaxTemporaryBytes, lossPolicy, token);
    }

    private static OfficeConversionReport WriteSelectedArchive(ArchiveReader inspection, string sourceName, string format,
        Stream staged, long maximumSelection, OfficeLossPolicy lossPolicy, CancellationToken token) {
        var diagnostics = new List<OfficeDiagnostic>();
        var (pages, metadata) = ComicReader.SelectComicMembers(inspection, format, diagnostics, token, reportHiddenMembers: true);
        int[] ordinals = pages.Concat(metadata).Select(item => item.Entry.Ordinal).ToArray();
        using ArchiveReadBatch batch = inspection.ReadMembers(ordinals, maximumSelection, ArchiveMemberStorage.TemporaryFile, cancellationToken: token);
        var entries = new List<ArchiveWriteEntry>(ordinals.Length);
        for (int index = 0; index < pages.Length; index++) {
            ArchiveReadMember member = batch.Members[index];
            string path = pages[index].Path;
            entries.Add(ArchiveWriteEntry.File(path, () => {
                byte[] bytes = ComicReader.ReadComicMember(member, path, token).Data;
                ValidatePage(bytes, path, token);
                return new MemoryStream(bytes, writable: false);
            }));
        }
        for (int index = 0; index < metadata.Length; index++) {
            var entry = ComicReader.ReadComicMember(batch.Members[pages.Length + index], metadata[index].Path, token);
            if (ComicReader.ReadMetadata(entry, format, diagnostics, token) != null)
                entries.Add(ArchiveWriteEntry.File("ComicInfo.xml", entry.Data));
        }
        var report = new OfficeConversionReport(sourceName, Path.ChangeExtension(sourceName, ".cbz"),
            itemsWritten: pages.Length, diagnostics: diagnostics);
        if (lossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        WriteStoredZip(staged, entries, token);
        return report;
    }

    /// <summary>Writes already-encoded pages as a stored ZIP.</summary>
    private static void WriteStoredZip(Stream destination, IEnumerable<ArchiveWriteEntry> entries, CancellationToken token) {
        using ArchiveWriter writer = ArchiveWriter.Create(destination, ArchiveFormat.Zip, new ZipArchiveWriterOptions {
            Compression = ArchiveCompression.Stored, MaxPathDepth = ComicReader.ComicPathDepth
        }, leaveOpen: true);
        foreach (ArchiveWriteEntry entry in entries) writer.Add(entry, token);
        writer.Finish();
    }

    private static long ExpandedLimit(long maximumInputBytes, long maximumOutputBytes) =>
        Math.Max(ComicReader.StandardComicExpandedBytes, Math.Max(maximumInputBytes, maximumOutputBytes));

    private static void PublishStagedComic(Stream staged, Stream destination, long maximumOutputBytes, CancellationToken token) {
        VerifyStagedCbz(staged, maximumOutputBytes, allowLargeComic: true, token);
        token.ThrowIfCancellationRequested();
        staged.Position = 0;
        OfficeStreamWriter.WriteAll(destination, staged, token);
    }
}
