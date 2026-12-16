using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Archives;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic;

internal static partial class ComicReader {
    internal const long MaxInputBytes = ComicDocument.MaxInputBytes;
    private const string Component = "OfficeIMO.Comic";
    private const string PasswordOwner = "comic";

    /// <summary>Reads and projects a comic in one step, for reader adapters.</summary>
    internal static OfficeConversionResult<EpubPublication> Import(Stream source, string sourceName = "comic.cbz",
        long maxInputBytes = MaxInputBytes, CancellationToken cancellationToken = default) =>
        Import(source, sourceName, maxInputBytes, sourcePassword: null, cancellationToken);

    /// <inheritdoc cref="Import(Stream, string, long, CancellationToken)"/>
    internal static OfficeConversionResult<EpubPublication> Import(Stream source, string sourceName,
        long maxInputBytes, string? sourcePassword, CancellationToken cancellationToken) =>
        Project(Read(source, sourceName, maxInputBytes, sourcePassword, cancellationToken), cancellationToken);

    /// <summary>Reads the ordered pages and ComicInfo of a CBZ, CBT, CB7 or CBR archive. A .cbr name accepts ZIP, 7z,
    /// supported RAR5, or single-volume stored legacy RAR content.</summary>
    internal static Book Read(Stream source, string sourceName, long maxInputBytes, string? sourcePassword,
        CancellationToken cancellationToken) => OfficeInvalidFile.Read(OfficeLimitOwners.Comic, () => {
        var diagnostics = new List<OfficeDiagnostic>();
        try {
            var (format, pages, comicInfo) = ReadArchive(source, sourceName, maxInputBytes, diagnostics, cancellationToken,
                sourcePassword: sourcePassword);
            return new Book(sourceName, format, pages, comicInfo, diagnostics);
        } catch (OfficePasswordException error) {
            // The password belongs to the comic itself, not to a member of an archive the caller opened.
            throw new OfficePasswordException(PasswordOwner, error.Reason, error.Message, error, error.Item);
        }
    });

    /// <summary>Reads a complete explicitly ordered RAR5 comic set.
    /// The caller's streams stay open and seekable volume positions are restored.</summary>
    internal static Book ReadRar5Volumes(IReadOnlyList<Stream> volumes, string sourceName, long maxInputBytes,
        CancellationToken cancellationToken) => OfficeInvalidFile.Read(OfficeLimitOwners.Comic, () => {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        using var inspection = ArchiveReader.OpenRar5Volumes(volumes,
            ComicInspectionOptions(Math.Min(maxInputBytes, MaxInputBytes), StandardComicExpandedBytes), cancellationToken);
        var diagnostics = new List<OfficeDiagnostic>();
        var (pages, metadata) = SelectComicMembers(inspection, "CBR", diagnostics, cancellationToken);
        var requested = pages.Concat(metadata).ToArray();
        using ArchiveReadBatch batch = inspection.ReadMembers(requested.Select(item => item.Entry.Ordinal).ToArray(), StandardComicExpandedBytes, ArchiveMemberStorage.TemporaryFile, cancellationToken: cancellationToken);
        var pageData = new ArchiveMemberData[pages.Length];
        for (int index = 0; index < pageData.Length; index++) pageData[index] = ReadComicMember(batch.Members[index],
            pages[index].Path, cancellationToken);
        ArchiveMemberData? comicInfo = metadata.Length == 0 ? null
            : ReadComicMember(batch.Members[pages.Length], metadata[0].Path, cancellationToken);
        return new Book(sourceName, "CBR", pageData, comicInfo, diagnostics);
    });

    /// <summary>Projects read pages into a writable fixed-layout EPUB publication with fidelity evidence.</summary>
    internal static OfficeConversionResult<EpubPublication> Project(Book book, CancellationToken cancellationToken) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.Comic, () => CreatePublication(book.SourceName, book.Format, book.Pages,
            book.ComicInfo, new List<OfficeDiagnostic>(book.Diagnostics), cancellationToken));

    /// <summary>The pages, metadata and read diagnostics of one comic.</summary>
    internal sealed class Book(string sourceName, string format, ArchiveMemberData[] pages, ArchiveMemberData? comicInfo,
        IReadOnlyList<OfficeDiagnostic> diagnostics) {
        internal string SourceName { get; } = sourceName;
        internal string Format { get; } = format;
        internal ArchiveMemberData[] Pages { get; } = pages;
        internal ArchiveMemberData? ComicInfo { get; } = comicInfo;
        internal IReadOnlyList<OfficeDiagnostic> Diagnostics { get; } = diagnostics;
    }

    private static OfficeConversionResult<EpubPublication> CreatePublication(string sourceName, string format,
        ArchiveMemberData[] pages, ArchiveMemberData? comicInfo, List<OfficeDiagnostic> diagnostics, CancellationToken cancellationToken) {
        XElement? metadata = ReadMetadata(comicInfo, format, diagnostics, cancellationToken);

        string title = Text(metadata, "Title") ?? Path.GetFileNameWithoutExtension(sourceName);
        string language = Text(metadata, "LanguageISO") ?? "und";
        EpubPublication book;
        try { book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = title, Language = language }); }
        catch (ArgumentException) when (language != "und") {
            diagnostics.Add(Loss(format + "_LANGUAGE", "The invalid ComicInfo language was replaced with an undetermined language.", language));
            book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = title, Language = "und" });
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
            book.AddResource(imageId, "EPUB/" + imageName, image.ContentType, entry.Data);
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
                !entry.IsDirectory && IsPageCandidate(entry.RawName) &&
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
                    IsPageCandidate(entry.RelativePath));
            }
            return ArchiveFormatReader.ListSevenZip(source, options, token).Any(entry => entry.Kind == ArchiveEntryKind.File &&
                entry.Compression != ArchiveCompression.Unknown && IsPageCandidate(entry.RelativePath));
        } catch (OfficePasswordException) {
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
