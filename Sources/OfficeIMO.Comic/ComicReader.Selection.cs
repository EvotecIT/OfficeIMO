using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Comic;

internal static partial class ComicReader {
    internal const long StandardComicExpandedBytes = 120L * 1024 * 1024;
    internal const int ComicEntryCount = 2_000;
    internal const int ComicPathDepth = 16;

    internal static ArchiveReaderOptions ComicInspectionOptions(long maximumInput, long maximumExpanded, string? sourcePassword = null) {
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumInput, 1);
        return new ArchiveReaderOptions {
            MaxInputBytes = maximumInput, MaxExpandedBytes = maximumExpanded, MaxTemporaryBytes = maximumExpanded,
            MaxEntryCount = ComicEntryCount, MaxEntryBytes = ArchiveDecompressionOptions.DefaultMaxEntryBytes, MaxPathDepth = ComicPathDepth,
            Password = sourcePassword
        };
    }

    internal static ((ArchiveEntry Entry, string Path)[] Pages, (ArchiveEntry Entry, string Path)[] Metadata)
        SelectComicMembers(ArchiveReader inspection, string format, List<OfficeDiagnostic> diagnostics, CancellationToken token,
            bool reportHiddenMembers = false) {
        IReadOnlyList<string?> paths = inspection.GetPortablePaths(cancellationToken: token);
        var omitted = new List<string>();
        var pages = new List<(ArchiveEntry Entry, string Path)>();
        var metadata = new List<(ArchiveEntry Entry, string Path)>();
        foreach (ArchiveEntry entry in inspection.Entries) {
            token.ThrowIfCancellationRequested();
            if (entry.IsDirectory) continue;
            string path = paths[entry.Ordinal]!;
            if (!SelectArchiveMember(path, omitted, reportHiddenMembers)) continue;
            if (entry.Kind != ArchiveEntryKind.File)
                throw new NotSupportedException("A selected comic member is a link or special file: " + path);
            (IsComicInfo(path) ? metadata : pages).Add((entry, path));
        }
        ReportOmittedMembers(format, omitted, diagnostics);
        ValidatePageCount(format, pages.Count);
        return (pages.OrderBy(item => item.Path, ComicPageOrder.Instance).ToArray(), metadata.ToArray());
    }

    internal static ArchiveMemberData ReadComicMember(ArchiveReadMember member, string path, CancellationToken token) =>
        new(path, OfficeArchiveSafety.ReadEntryBytes(member.Content, member.Entry.Length, ArchiveDecompressionOptions.DefaultMaxEntryBytes, token));
}
