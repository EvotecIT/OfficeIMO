using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Comic;

public static partial class ComicWriter {
    private const long StandardComicExpandedBytes = 120L * 1024 * 1024;
    private const int ComicEntryCount = 2_000;
    private const int ComicPathDepth = 16;
    private const string CbtFormat = "CBT";

    private static OfficeConversionReport ExportCbt(Stream source, string sourceName, Stream destination,
        long maximumInputBytes, long maximumOutputBytes, bool failOnLoss, CancellationToken token) {
        using var staged = new OfficeBoundedTemporaryStream(maximumOutputBytes);
        var report = WriteCbtToStage(source, sourceName, staged, maximumInputBytes, maximumOutputBytes,
            failOnLoss, token, sourceIsPrivateSnapshot: false);
        VerifyStagedCbz(staged, maximumOutputBytes, allowLargeCbt: true, token);
        token.ThrowIfCancellationRequested();
        // The destination may be nonseekable. Once publication begins, finish the verified copy without cancellation.
        staged.Position = 0;
        OfficeStreamWriter.WriteAll(destination, staged);
        return report;
    }

    /// <summary>Writes to a private, bounded destination. The owner must verify the archive before publication.
    /// A private source snapshot may be reused unchanged for the duration of the write.</summary>
    internal static OfficeConversionReport WriteCbtToStage(Stream source, string sourceName, Stream staged,
        long maximumInputBytes, long maximumOutputBytes, bool failOnLoss, CancellationToken token, bool sourceIsPrivateSnapshot) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumInputBytes, 1);
        var omitted = new List<string>();
        var limits = new ArchiveReadOptions {
            MaxInputBytes = maximumInputBytes, MaxExpandedBytes = Math.Max(StandardComicExpandedBytes, Math.Max(maximumInputBytes, maximumOutputBytes)),
            MaxEntryCount = ComicEntryCount, MaxPathDepth = ComicPathDepth,
            IncludeFile = path => ComicReader.SelectArchiveMember(path, omitted, reportHiddenMembers: true)
        }.Limits();

        var diagnostics = new List<OfficeDiagnostic>();
        token.ThrowIfCancellationRequested();
        using Stream? snapshot = sourceIsPrivateSnapshot ? null : ArchiveReader.Snapshot(source, limits, token);
        if (snapshot == null) {
            ArchiveLimits.Check(source.Length, limits.Input, nameof(ArchiveReadOptions.MaxInputBytes));
            limits.Operation.AdmitInput(source.Length);
        }
        using TarSource tar = TarSource.Open(snapshot ?? source, limits, token);
        var selected = tar.SelectFiles(limits, token, rejectLinks: true);
        ComicReader.ReportOmittedMembers(CbtFormat, omitted, diagnostics);
        var pages = selected.Where(item => !ComicReader.IsComicInfo(item.Path))
            .OrderBy(item => item.Path, ComicPageOrder.Instance).ToArray();
        ComicReader.ValidatePageCount(CbtFormat, pages.Length);
        var entries = new List<ArchiveWriteEntry>(pages.Length + 1);
        foreach (var (entry, path) in pages) {
            entries.Add(ArchiveWriteEntry.File(path, () => {
                byte[] bytes = ReadCbtMember(tar, entry, token);
                ValidatePage(bytes, path, token);
                return new MemoryStream(bytes, writable: false);
            }));
        }
        foreach (var (entry, path) in selected.Where(item => ComicReader.IsComicInfo(item.Path))) {
            var metadata = new ArchiveEntryData(path, ReadCbtMember(tar, entry, token));
            if (ComicReader.ReadMetadata(metadata, CbtFormat, diagnostics, token) != null)
                entries.Add(ArchiveWriteEntry.File("ComicInfo.xml", metadata.Data));
        }

        var report = new OfficeConversionReport(sourceName, Path.ChangeExtension(sourceName, ".cbz"),
            itemsWritten: pages.Length, diagnostics: diagnostics);
        if (failOnLoss) report.ThrowIfLoss();
        ZipArchiveWriter.Create(staged, entries, new ZipArchiveWriterOptions {
            Compression = ZipCompressionMethod.Stored, MaxPathDepth = ComicPathDepth
        }, token);
        return report;
    }

    private static byte[] ReadCbtMember(TarSource tar, TarArchiveEntry entry, CancellationToken token) {
        var bytes = new byte[checked((int)entry.Length)];
        using Stream payload = entry.OpenPayload(tar.Stream, token);
        TarArchiveContent.ReadExactly(payload, bytes, token);
        return bytes;
    }

    internal static void VerifyStagedCbz(Stream output, long maximumOutputBytes, bool allowLargeCbt, CancellationToken token) {
        var options = new ArchiveInspectionOptions {
            MaxInputBytes = allowLargeCbt ? maximumOutputBytes : Math.Min(ComicReader.MaximumInputBytes, maximumOutputBytes),
            MaxEntryCount = ComicEntryCount, MaxEntryBytes = ArchiveReadOptions.DefaultMaxEntryBytes,
            MaxExpandedBytes = allowLargeCbt ? Math.Max(StandardComicExpandedBytes, maximumOutputBytes) : StandardComicExpandedBytes,
            MaxPathDepth = ComicPathDepth
        };
        // The ZIP verifier charges the stored size plus two passes over the plaintext. There is no compression in our CBZ.
        if (allowLargeCbt) {
            long work = output.Length > long.MaxValue / 3 ? long.MaxValue : 3 * output.Length;
            options.MaxDecompressionWorkBytes = Math.Max(options.MaxDecompressionWorkBytes, work);
        }
        using var inspection = ArchiveInspector.OpenZipSnapshot(output, options, token, leaveOpen: true);
        if (inspection.Entries.Count == 0 ||
            inspection.Verify(cancellationToken: token).Members.Any(member => member.Status != ArchiveVerificationStatus.Verified))
            throw new InvalidDataException("The staged CBZ failed ZIP integrity verification.");
        output.Position = output.Length;
    }
}
