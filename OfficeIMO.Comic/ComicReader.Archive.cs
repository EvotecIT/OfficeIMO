using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Comic;

public static partial class ComicReader {
    internal static (string Format, ArchiveEntryData[] Pages, ArchiveEntryData? ComicInfo) ReadArchive(Stream source,
        string sourceName, long maximumInputBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token,
        bool reportHiddenMembers = false) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        if (maximumInputBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maximumInputBytes));

        var omitted = new List<string>();
        ArchiveReadOptions options = ArchiveOptions(maximumInputBytes);
        options.IncludeFile = path => SelectArchiveMember(path, omitted, reportHiddenMembers);
        (ArchiveFormat container, IReadOnlyList<ArchiveEntryData> entries) = IsCbt(sourceName)
            ? (ArchiveFormat.Tar, ArchiveReader.ReadTar(source, options, rejectLinks: true, token))
            : IsCbr(sourceName) ? ReadCbr(source, options, token)
            : IsSevenZip(sourceName) ? (ArchiveFormat.SevenZip, ArchiveReader.ReadSevenZip(source, options, token))
            : (ArchiveFormat.Zip, ArchiveReader.ReadZip(source, options, token));
        string format = container switch {
            ArchiveFormat.Tar => "CBT",
            ArchiveFormat.SevenZip => "CB7",
            ArchiveFormat.Rar5 or ArchiveFormat.RarLegacy => "CBR",
            _ => "CBZ"
        };
        ReportOmittedMembers(format, omitted, diagnostics);

        ArchiveEntryData[] pages = entries.Where(entry => !IsComicInfo(entry.RelativePath))
            .OrderBy(entry => entry.RelativePath, ComicPageOrder.Instance).ToArray();
        ValidatePageCount(format, pages.Length);
        return (format, pages, entries.FirstOrDefault(entry => IsComicInfo(entry.RelativePath)));
    }

    private static (ArchiveFormat Format, IReadOnlyList<ArchiveEntryData> Entries) ReadCbr(
        Stream source, ArchiveReadOptions options, CancellationToken token) {
        try {
            return ArchiveReader.ReadZipSevenZipOrRar(source, options, token);
        } catch (ArchivePasswordException error) {
            // Comic import does not have a credential option. Preserve the Reader's encryption diagnostic.
            OfficeUnsupportedEncryption.Mark(error);
            throw;
        }
    }

    private static ArchiveReadOptions ArchiveOptions(long maximumInputBytes) => new() {
        MaxInputBytes = Math.Min(MaximumInputBytes, maximumInputBytes), MaxEntryCount = 2_000,
        MaxEntryBytes = 16L * 1024 * 1024, MaxExpandedBytes = 120L * 1024 * 1024, MaxPathDepth = 16
    };

    internal static bool IsCbt(string? name) => name?.EndsWith(".cbt", StringComparison.OrdinalIgnoreCase) == true;

    internal static bool SelectArchiveMember(string path, List<string> omitted, bool reportHiddenMembers) {
        bool hidden = path.StartsWith("__MACOSX/", StringComparison.OrdinalIgnoreCase) ||
            Path.GetFileName(path).StartsWith(".", StringComparison.Ordinal);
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
            return ArchiveReader.ListTar(source, ArchiveOptions(maximumInputBytes), token).Any(entry =>
                entry.Kind == ArchiveEntryKind.File && OfficeImageReader.IsKnownImageExtension(entry.Name));
        } catch (Exception error) when (error is InvalidDataException or NotSupportedException or IOException) {
            return false;
        } finally {
            if (position.HasValue) source.Position = position.Value;
        }
    }
}
