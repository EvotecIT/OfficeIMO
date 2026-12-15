using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic;

/// <summary>Exports comic archives as deterministic CBZ files.</summary>
internal static partial class ComicWriter {
    /// <summary>Reads supported comic pages from CBZ, CBT, CB7 or CBR and writes a CBZ with the same page paths,
    /// original image bytes and valid root ComicInfo metadata. Both streams remain open. CBT, CB7 and RAR-backed CBR
    /// export stage on disk and support explicitly raised limits; CBZ and ZIP-backed CBR retain the 128 MiB staging cap.</summary>
    internal static OfficeConversionReport ExportCbz(Stream source, Stream destination, string sourceName, long maxInputBytes,
        string? sourcePassword, ComicCbzExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        if (maxInputBytes < 1L) throw new ArgumentOutOfRangeException(nameof(maxInputBytes), "The input byte limit must be positive.");
        if (!destination.CanWrite) throw new ArgumentException("A writable CBZ destination is required.", nameof(destination));
        ComicCbzExportOptions effective = ComicCbzExportOptions.Snapshot(options);
        long maxOutputBytes = effective.MaxOutputBytes;
        OfficeLossPolicy lossPolicy = effective.LossPolicy;
        if (ComicReader.IsCbt(sourceName))
            return ExportCbt(source, sourceName, destination, maxInputBytes, maxOutputBytes, lossPolicy, cancellationToken);
        if (ComicReader.IsCbr(sourceName) || ComicReader.IsSevenZip(sourceName))
            return ExportStagedComic(source, sourceName, destination, maxInputBytes, maxOutputBytes, lossPolicy, sourcePassword, cancellationToken);
        return ExportBufferedCbz(source, sourceName, destination, maxInputBytes, maxOutputBytes, lossPolicy, cancellationToken, sourcePassword);
    }

    /// <summary>Writes the pages and metadata of a loaded comic as a stored CBZ.</summary>
    internal static byte[] WriteCbz(ComicReader.Book book, ComicCbzExportOptions effective, out OfficeConversionReport report,
        CancellationToken cancellationToken) {
        var diagnostics = new List<OfficeDiagnostic>(book.Diagnostics);
        var entries = new List<ArchiveWriteEntry>(book.Pages.Length + 1);
        foreach (ArchiveMemberData page in book.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            ValidatePage(page.Data, page.RelativePath, cancellationToken);
            entries.Add(ArchiveWriteEntry.File(page.RelativePath, page.Data));
        }
        if (book.ComicInfo != null && ComicReader.ReadMetadata(book.ComicInfo, book.Format, new List<OfficeDiagnostic>(), cancellationToken) != null)
            entries.Add(ArchiveWriteEntry.File("ComicInfo.xml", book.ComicInfo.Data));
        report = new OfficeConversionReport(book.SourceName, Path.ChangeExtension(book.SourceName, ".cbz"),
            itemsWritten: book.Pages.Length, diagnostics: diagnostics);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        using var staged = new OfficeBoundedMemoryStream(Math.Min(ComicDocument.MaxInputBytes, effective.MaxOutputBytes));
        WriteStoredZip(staged, entries, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return staged.ToArray();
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
        using var staged = new OfficeBoundedMemoryStream(Math.Min(ComicDocument.MaxInputBytes, maximumOutputBytes));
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
