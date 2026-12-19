using OfficeIMO.Archives;
using OfficeIMO.Drawing;

namespace OfficeIMO.Comic;

internal static partial class ComicReader {
    internal static (string Format, ArchiveMemberData[] Pages, ArchiveMemberData? ComicInfo) ReadArchive(Stream source,
        string sourceName, long maximumInputBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token,
        bool reportHiddenMembers = false, string? sourcePassword = null) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        if (maximumInputBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maximumInputBytes));

        var omitted = new List<string>();
        ArchiveMemberReadOptions options = ArchiveOptions(maximumInputBytes, sourcePassword);
        options.IncludeFile = path => SelectArchiveMember(path, omitted, reportHiddenMembers);
        ArchiveFormatKind container;
        IReadOnlyList<ArchiveMemberData> entries;
        try {
            (container, entries) = IsCbt(sourceName)
                ? (ArchiveFormatKind.Tar, ArchiveFormatReader.ReadTar(source, options, rejectLinks: true, token))
                : IsCbr(sourceName) ? ArchiveFormatReader.ReadZipSevenZipOrRar(source, options, token)
                : IsSevenZip(sourceName) ? (ArchiveFormatKind.SevenZip, ArchiveFormatReader.ReadSevenZip(source, options, token))
                : (ArchiveFormatKind.Zip, ArchiveFormatReader.ReadZip(source, options, token));
        } catch (NotSupportedException error) when (!IsComicContainer(source, sourceName, token)) {
            // The archive reader reports a container it was not asked for as unsupported; for a comic it is a damaged or misnamed file.
            throw new OfficeInvalidFileException(OfficeLimitOwners.Comic, error.Message, error);
        }
        string format = container switch {
            ArchiveFormatKind.Tar => "CBT",
            ArchiveFormatKind.SevenZip => "CB7",
            ArchiveFormatKind.Rar5 or ArchiveFormatKind.RarLegacy => "CBR",
            _ => "CBZ"
        };
        ReportOmittedMembers(format, omitted, diagnostics);

        ArchiveMemberData[] pages = entries.Where(entry => !IsComicInfo(entry.RelativePath))
            .OrderBy(entry => entry.RelativePath, ComicPageOrder.Instance).ToArray();
        ValidatePageCount(format, pages.Length);
        return (format, pages, entries.FirstOrDefault(entry => IsComicInfo(entry.RelativePath)));
    }

    private static bool IsComicContainer(Stream source, string sourceName, CancellationToken token) {
        ArchiveFormatKind kind;
        try {
            kind = ArchiveExtractor.Detect(source, token);
        } catch (NotSupportedException) {
            return false;
        }
        bool rar = kind is ArchiveFormatKind.Rar5 or ArchiveFormatKind.RarLegacy;
        return IsCbt(sourceName) ? !rar && kind is not (ArchiveFormatKind.Zip or ArchiveFormatKind.SevenZip)
            : IsCbr(sourceName) ? rar || kind is ArchiveFormatKind.Zip or ArchiveFormatKind.SevenZip
            : kind == (IsSevenZip(sourceName) ? ArchiveFormatKind.SevenZip : ArchiveFormatKind.Zip);
    }

    private static ArchiveMemberReadOptions ArchiveOptions(long maximumInputBytes, string? sourcePassword = null) => new() {
        MaxInputBytes = Math.Min(MaxInputBytes, maximumInputBytes), MaxEntryCount = 2_000,
        MaxEntryBytes = 16L * 1024 * 1024, MaxExpandedBytes = 120L * 1024 * 1024, MaxPathDepth = 16,
        Password = sourcePassword
    };

    internal static bool IsCbt(string? name) => name?.EndsWith(".cbt", StringComparison.OrdinalIgnoreCase) == true;

    private static bool IsHiddenMember(string path) {
        foreach (string segment in path.Split('/', '\\')) {
            if (segment == "." || segment == "..") continue;
            if (segment.StartsWith(".", StringComparison.Ordinal) ||
                segment.Equals("__MACOSX", StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    private static bool IsPageCandidate(string path) =>
        OfficeImageReader.IsKnownImageExtension(path) && !IsHiddenMember(path);

    internal static bool SelectArchiveMember(string path, List<string> omitted, bool reportHiddenMembers) {
        bool hidden = IsHiddenMember(path);
        if (!hidden && (IsComicInfo(path) || OfficeImageReader.IsKnownImageExtension(path))) return true;
        if (!hidden || reportHiddenMembers) omitted.Add(path);
        return false;
    }

    internal static void ReportOmittedMembers(string format, List<string> omitted, List<OfficeDiagnostic> diagnostics) {
        foreach (string path in omitted)
            diagnostics.Add(Loss(format + "_MEMBER_OMITTED", "The archive member falls outside the supported comic content profile.", path));
    }

    internal static void ValidatePageCount(string format, int count) {
        if (count is 0 or > 1_000)
            throw new InvalidDataException($"A {format} archive must contain between 1 and 1,000 page images.");
    }

    private static bool ProbeTar(Stream source, long maximumInputBytes, CancellationToken token) {
        long? position = source.CanSeek ? source.Position : null;
        try {
            return ArchiveFormatReader.ListTar(source, ArchiveOptions(maximumInputBytes), token).Any(entry =>
                entry.Kind == ArchiveEntryKind.File && IsPageCandidate(entry.Name));
        } catch (Exception error) when (error is InvalidDataException or NotSupportedException or IOException) {
            return false;
        } finally {
            if (position.HasValue) source.Position = position.Value;
        }
    }
}
