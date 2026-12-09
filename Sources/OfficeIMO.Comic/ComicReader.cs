using OfficeIMO.Drawing;
using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Archives;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic;

/// <summary>Reads CBZ, CBT, CB7 and CBR comic archives as ordered raster pages with optional ComicInfo metadata.</summary>
public static partial class ComicReader {
    /// <summary>Maximum compressed comic archive input size.</summary>
    public const long MaximumInputBytes = 128L * 1024 * 1024;
    private const string Component = "OfficeIMO.Comic";
    private const string SourcePasswordFailure = "OfficeIMO.Comic.SourcePasswordFailure";

    /// <summary>Projects a CBZ, CBT, CB7 or CBR stream into a writable fixed-layout EPUB publication with fidelity evidence.</summary>
    /// <param name="source">The readable comic archive stream.</param>
    /// <param name="sourceName">The original filename. A .cbr name accepts ZIP, 7z, supported RAR5, or single-volume stored legacy RAR content.</param>
    /// <param name="maximumInputBytes">The caller's compressed input limit, capped by <see cref="MaximumInputBytes"/>.</param>
    /// <param name="cancellationToken">Cancels archive reading and publication projection.</param>
    public static OfficeConversionResult<EpubPublication> Import(Stream source, string sourceName = "comic.cbz",
        long maximumInputBytes = MaximumInputBytes, CancellationToken cancellationToken = default) =>
        Import(source, sourceName, maximumInputBytes, sourcePassword: null, cancellationToken);

    /// <summary>Projects a comic archive into a writable fixed-layout EPUB, using the supplied password for supported encryption.</summary>
    public static OfficeConversionResult<EpubPublication> Import(Stream source, string sourceName,
        long maximumInputBytes, string? sourcePassword, CancellationToken cancellationToken) {
        var diagnostics = new List<OfficeDiagnostic>();
        try {
            var (format, pages, comicInfo) = ReadArchive(source, sourceName, maximumInputBytes, diagnostics, cancellationToken,
                sourcePassword: sourcePassword);
            return CreatePublication(sourceName, format, pages, comicInfo, diagnostics, cancellationToken);
        } catch (ArchivePasswordException error) {
            // Reader can retry this source using the common OpenPassword option.
            error.Data[SourcePasswordFailure] = true;
            throw;
        }
    }

    internal static bool IsSourcePasswordFailure(ArchivePasswordException error) =>
        error.Data.Contains(SourcePasswordFailure);

    /// <summary>Projects a complete explicitly ordered RAR5 comic set into a fixed-layout EPUB publication.
    /// The caller's streams stay open and seekable volume positions are restored.</summary>
    public static OfficeConversionResult<EpubPublication> ImportRar5Volumes(IReadOnlyList<Stream> volumes,
        string sourceName = "comic.cbr", long maximumInputBytes = MaximumInputBytes, CancellationToken cancellationToken = default) {
        using var inspection = ArchiveReader.OpenRar5Volumes(volumes,
            ComicInspectionOptions(Math.Min(maximumInputBytes, MaximumInputBytes), StandardComicExpandedBytes), cancellationToken);
        return ImportSelectedVolumes(inspection, sourceName, cancellationToken);
    }

    private static OfficeConversionResult<EpubPublication> ImportSelectedVolumes(ArchiveReader inspection, string sourceName,
        CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        var diagnostics = new List<OfficeDiagnostic>();
        var (pages, metadata) = SelectComicMembers(inspection, "CBR", diagnostics, token);
        var requested = pages.Concat(metadata).ToArray();
        using ArchiveReadBatch batch = inspection.ReadMembers(requested.Select(item => item.Entry.Ordinal).ToArray(), StandardComicExpandedBytes, ArchiveMemberStorage.TemporaryFile, cancellationToken: token);
        var pageData = new ArchiveMemberData[pages.Length];
        for (int index = 0; index < pageData.Length; index++) pageData[index] = ReadComicMember(batch.Members[index],
            pages[index].Path, token);
        ArchiveMemberData? comicInfo = metadata.Length == 0 ? null
            : ReadComicMember(batch.Members[pages.Length], metadata[0].Path, token);
        return CreatePublication(sourceName, "CBR", pageData, comicInfo, diagnostics, token);
    }

    private static OfficeConversionResult<EpubPublication> CreatePublication(string sourceName, string format,
        ArchiveMemberData[] pages, ArchiveMemberData? comicInfo, List<OfficeDiagnostic> diagnostics, CancellationToken cancellationToken) {
        XElement? metadata = ReadMetadata(comicInfo, format, diagnostics, cancellationToken);

        string title = Text(metadata, "Title") ?? Path.GetFileNameWithoutExtension(sourceName);
        string language = Text(metadata, "LanguageISO") ?? "und";
        EpubPublication book;
        try { book = EpubPublication.Create(title, language); }
        catch (ArgumentException) when (language != "und") {
            diagnostics.Add(Loss(format + "_LANGUAGE", "The invalid ComicInfo language was replaced with an undetermined language.", language));
            book = EpubPublication.Create(title, "und");
        }
        ApplyMetadata(book, metadata, format, diagnostics);
        book.RenditionLayout(EpubRenditionLayout.PrePaginated);
        var annotations = ReadPages(metadata, pages.Length, format, diagnostics);
        string? firstImage = null;
        string? coverImage = null;
        for (int i = 0; i < pages.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            ArchiveMemberData entry = pages[i];
            if (!EpubImportedPublication.TryReadRaster(entry.Data, entry.RelativePath, cancellationToken, out OfficeImageInfo image)) {
                diagnostics.Add(Loss(format + "_PAGE_UNAVAILABLE", "A page did not contain a supported raster image within the dimension limit.", entry.RelativePath));
                continue;
            }
            var annotation = annotations.TryGetValue(i, out var selected) ? selected : default;
            string number = (i + 1).ToString(CultureInfo.InvariantCulture);
            string label = annotation.Bookmark ?? "Page " + number;
            string imageId = "image-" + number;
            string imageName = imageId + OfficeImageInfo.GetDefaultExtension(image.Format);
            book.AddResource(imageId, "EPUB/" + imageName, image.MimeType, entry.Data);
            string pageId = "page-" + number;
            var markup = new XElement("div",
                new XElement("img", new XAttribute("src", imageName), new XAttribute("alt", label),
                    new XAttribute("width", image.Width), new XAttribute("height", image.Height)));
            book.AddChapter(pageId, "EPUB/" + pageId + ".xhtml", label, markup.ToString(SaveOptions.DisableFormatting));
            book.SetFixedLayoutPage(pageId, new EpubFixedLayoutPage(image.Width, image.Height), cancellationToken);
            firstImage ??= imageId;
            if (annotation.Cover) coverImage ??= imageId;
        }
        if (firstImage == null) throw new InvalidDataException($"The {format} archive contains no readable comic pages.");
        book.CoverImage(coverImage ?? firstImage);
        return new OfficeConversionResult<EpubPublication>(book, new OfficeConversionReport(sourceName, "EPUB", diagnostics: diagnostics));
    }

    internal static bool Probe(Stream source, string? name, long maximumInputBytes, CancellationToken token) =>
        Probe(source, name, maximumInputBytes, sourcePassword: null, token);

    internal static bool Probe(Stream source, string? name, long maximumInputBytes, string? sourcePassword, CancellationToken token) {
        if (IsCbt(name)) return ProbeTar(source, maximumInputBytes, token);
        if (IsSevenZip(name))
            return ProbeContainer(source, maximumInputBytes, ArchiveFormatKind.SevenZip, sourcePassword, token);
        ArchiveFormatKind expected = ArchiveFormatKind.Zip;
        if (IsCbr(name)) {
            ArchiveFormatKind? container = source.CanSeek ? ArchiveExtractor.DetectLeadingMagic(source, token) : null;
            if (container == ArchiveFormatKind.SevenZip)
                return ProbeContainer(source, maximumInputBytes, ArchiveFormatKind.SevenZip, sourcePassword, token);
            if (container == ArchiveFormatKind.RarLegacy) expected = ArchiveFormatKind.RarLegacy;
            else if (container != ArchiveFormatKind.Zip)
                return ProbeContainer(source, maximumInputBytes, ArchiveFormatKind.Rar5, sourcePassword: null, token);
        }
        try {
            using var archive = ArchiveReader.Open(source, new ArchiveReaderOptions {
                MaxInputBytes = maximumInputBytes, MaxEntryCount = 2_000, MaxEntryBytes = 16L * 1024 * 1024
            }, token);
            return archive.Kind == expected && archive.Entries.Any(entry =>
                !entry.IsDirectory && OfficeImageReader.IsKnownImageExtension(entry.RawName) &&
                (entry.CanRead || expected == ArchiveFormatKind.Zip && entry.Diagnostic?.Code == ZipArchiveContent.PasswordRequired));
        } catch (Exception error) when (error is InvalidDataException or NotSupportedException or IOException) {
            return false;
        }
    }

    private static bool ProbeContainer(Stream source, long maximumInputBytes, ArchiveFormatKind format, string? sourcePassword,
        CancellationToken token) {
        long? position = source.CanSeek ? source.Position : null;
        try {
            var options = new ArchiveMemberReadOptions {
                MaxInputBytes = maximumInputBytes, MaxEntryCount = 2_000, MaxEntryBytes = 16L * 1024 * 1024,
                MaxExpandedBytes = 120L * 1024 * 1024, MaxPathDepth = 16, Password = sourcePassword
            };
            if (format == ArchiveFormatKind.Rar5) {
                // Recognize a comic by its primary file table. Import diagnoses unsupported selected entries.
                return ArchiveFormatReader.ListRar5(source, options, token).Any(entry => entry.Kind == ArchiveEntryKind.File &&
                    OfficeImageReader.IsKnownImageExtension(entry.RelativePath));
            }
            return ArchiveFormatReader.ListSevenZip(source, options, token).Any(entry => entry.Kind == ArchiveEntryKind.File &&
                entry.Compression != ArchiveCompression.Unknown && OfficeImageReader.IsKnownImageExtension(entry.RelativePath));
        } catch (ArchivePasswordException) {
            // An explicit comic extension selected this container. Let import report the protected table's password failure.
            return true;
        } catch (Exception error) when (error is not Rar5EncryptionNotSupportedException &&
            (error is InvalidDataException or NotSupportedException or IOException)) {
            return false;
        } finally {
            if (position.HasValue) source.Position = position.Value;
        }
    }

    internal static bool IsSevenZip(string? sourceName) =>
        sourceName?.EndsWith(".cb7", StringComparison.OrdinalIgnoreCase) == true;

    internal static bool IsCbr(string? name) => name?.EndsWith(".cbr", StringComparison.OrdinalIgnoreCase) == true;

    private static OfficeDiagnostic Loss(string code, string message, string? path = null) =>
        new(code, OfficeDiagnosticSeverity.Warning, message, path, Component, OfficeConversionLossKind.Omission);

    internal static bool IsComicInfo(string path) => path.Equals("ComicInfo.xml", StringComparison.OrdinalIgnoreCase);

    private static string? Text(XElement? metadata, string key) {
        string? value = metadata?.Element(key)?.Value.Trim();
        return string.IsNullOrEmpty(value) ? null : value;
    }
}
