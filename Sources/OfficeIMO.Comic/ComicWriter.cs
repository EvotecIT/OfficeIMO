using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic;

/// <summary>Exports comic archives as deterministic CBZ files.</summary>
public static partial class ComicWriter {
    /// <summary>Reads supported comic pages from CBZ, CBT, CB7 or CBR and writes a CBZ with the same page paths,
    /// original image bytes and valid root ComicInfo metadata. The report identifies excluded files, including dot-prefixed
    /// names and files under __MACOSX. Both streams remain open. A seekable destination is replaced and rewound on success.
    /// CBT, CB7 and RAR-backed CBR export stage on disk and support explicitly raised limits. CBZ and ZIP-backed CBR retain the 128 MiB staging cap.</summary>
    /// <exception cref="InvalidDataException">The input has an invalid page.</exception>
    /// <exception cref="OfficeLimitExceededException">The staged output exceeds the byte limit.</exception>
    /// <exception cref="OfficeInvalidFileException">The source archive is damaged or contains a member that cannot be a page, such as a link.</exception>
    /// <exception cref="OfficeConversionException">A reported omission is disallowed by <paramref name="lossPolicy"/>.</exception>
    public static OfficeConversionReport ExportCbz(Stream source, string sourceName, Stream destination,
        long maximumInputBytes = ComicReader.MaximumInputBytes, long maximumOutputBytes = ComicReader.MaximumInputBytes,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, CancellationToken cancellationToken = default) =>
        ExportCbz(source, sourceName, destination, maximumInputBytes, maximumOutputBytes, lossPolicy,
            sourcePassword: null, cancellationToken);

    /// <summary>Exports a verified CBZ from comic input, using the supplied source password for supported encryption.</summary>
    public static OfficeConversionReport ExportCbz(Stream source, string sourceName, Stream destination,
        long maximumInputBytes, long maximumOutputBytes, OfficeLossPolicy lossPolicy, string? sourcePassword, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable CBZ destination is required.", nameof(destination));
        if (maximumOutputBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maximumOutputBytes));
        if (ComicReader.IsCbt(sourceName))
            return ExportCbt(source, sourceName, destination, maximumInputBytes, maximumOutputBytes, lossPolicy, cancellationToken);
        if (ComicReader.IsCbr(sourceName) || ComicReader.IsSevenZip(sourceName))
            return ExportStagedComic(source, sourceName, destination, maximumInputBytes, maximumOutputBytes, lossPolicy, sourcePassword, cancellationToken);
        return ExportBufferedCbz(source, sourceName, destination, maximumInputBytes, maximumOutputBytes, lossPolicy, cancellationToken, sourcePassword);
    }

    private static OfficeConversionReport ExportBufferedCbz(Stream source, string sourceName, Stream destination, long maximumInputBytes,
        long maximumOutputBytes, OfficeLossPolicy lossPolicy, CancellationToken cancellationToken, string? sourcePassword = null) {
        var diagnostics = new List<OfficeDiagnostic>();
        var (format, pages, comicInfo) = ComicReader.ReadArchive(source, sourceName, maximumInputBytes, diagnostics, cancellationToken,
            reportHiddenMembers: true, sourcePassword: sourcePassword);
        var entries = new List<ArchiveWriteEntry>(pages.Length + 1);
        foreach (ArchiveMemberData page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            ValidatePage(page.Data, page.RelativePath, cancellationToken);
            entries.Add(ArchiveWriteEntry.File(page.RelativePath, page.Data));
        }
        if (comicInfo != null && ComicReader.ReadMetadata(comicInfo, format, diagnostics, cancellationToken) != null)
            entries.Add(ArchiveWriteEntry.File("ComicInfo.xml", comicInfo.Data));

        var report = new OfficeConversionReport(sourceName, Path.ChangeExtension(sourceName, ".cbz"),
            itemsWritten: pages.Length, diagnostics: diagnostics);
        if (lossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();

        // Store already-encoded raster pages. Stage the complete ZIP before replacing a caller's output.
        using var staged = new OfficeBoundedMemoryStream(Math.Min(ComicReader.MaximumInputBytes, maximumOutputBytes));
        WriteStoredZip(staged, entries, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeStreamWriter.WriteAllBytes(destination, new ArraySegment<byte>(staged.GetBuffer(), 0, (int)staged.Length), cancellationToken);
        return report;
    }

    private static void ValidatePage(byte[] bytes, string path, CancellationToken token) {
        if (!EpubImportedPublication.TryReadRaster(bytes, path, token, out _))
            throw new InvalidDataException($"Comic page '{path}' is not a supported raster image within the dimension limit.");
    }
}
