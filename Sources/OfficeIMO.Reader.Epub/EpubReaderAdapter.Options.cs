using OfficeIMO.Epub;

namespace OfficeIMO.Reader.Epub;

internal static partial class EpubReaderAdapter {
    /// <summary>
    /// Creates Reader-owned EPUB options without mutating caller-owned configuration.
    /// Reader always needs chapter XHTML internally to preserve document structure.
    /// </summary>
    private static EpubLoadOptions CreateStructuredOptions(EpubLoadOptions? options, bool strict) {
        EpubLoadOptions source = options?.Copy() ?? new EpubLoadOptions();
        source.StrictDefaults = strict;
        return CloneOptions(
            source,
            includeRawHtml: true,
            includeResourceData: source.IncludeResourceData);
    }

    /// <summary>
    /// Creates options for the rich result, which includes bounded manifest payloads by default.
    /// </summary>
    private static EpubLoadOptions CreateRichOptions(EpubLoadOptions? options, bool strict) {
        EpubLoadOptions source = options?.Copy() ?? new EpubLoadOptions();
        source.StrictDefaults = strict;
        return CloneOptions(
            source,
            includeRawHtml: true,
            includeResourceData: options == null || source.IncludeResourceData);
    }

    private static EpubLoadOptions CloneOptions(
        EpubLoadOptions source,
        bool includeRawHtml,
        bool includeResourceData) {
        return new EpubLoadOptions {
            MaxInputBytes = source.MaxInputBytes,
            MaxArchiveEntries = source.MaxArchiveEntries,
            MaxTotalUncompressedBytes = source.MaxTotalUncompressedBytes,
            MaxPackageMetadataBytes = source.MaxPackageMetadataBytes,
            MaxMetadataItems = source.MaxMetadataItems,
            MaxNavigationItems = source.MaxNavigationItems,
            MaxNavigationDepth = source.MaxNavigationDepth,
            MaxChapters = source.MaxChapters,
            MaxChapterBytes = source.MaxChapterBytes,
            MaxTotalTextCharacters = source.MaxTotalTextCharacters,
            MaxTotalRawHtmlBytes = source.MaxTotalRawHtmlBytes,
            IncludeRawHtml = includeRawHtml,
            IncludeResourceData = includeResourceData,
            MaxResources = source.MaxResources,
            MaxResourceBytes = source.MaxResourceBytes,
            MaxTotalResourceBytes = source.MaxTotalResourceBytes,
            DeterministicOrder = source.DeterministicOrder,
            PreferSpineOrder = source.PreferSpineOrder,
            IncludeNonLinearSpineItems = source.IncludeNonLinearSpineItems,
            FallbackToHtmlScan = source.FallbackToHtmlScan
        };
    }
}
