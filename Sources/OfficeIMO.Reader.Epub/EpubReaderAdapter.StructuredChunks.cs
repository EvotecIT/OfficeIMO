using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Html;

namespace OfficeIMO.Reader.Epub;

internal static partial class EpubReaderAdapter {
    private const string HtmlNoMarkdownWarning = "HTML content produced no markdown text.";

    /// <summary>
    /// Projects chapter XHTML through the shared HTML adapter while retaining EPUB source identity.
    /// </summary>
    private static IReadOnlyList<ReaderChunk> ReadStructuredChapter(
        EpubChapter chapter,
        ReaderSource source,
        ReaderOptions options,
        int firstBlockIndex,
        ReaderInputKind kind,
        CancellationToken cancellationToken) {
        string virtualPath = BuildVirtualPath(source.Path, chapter.Path);
        string fileName = Path.GetFileName(source.Path);
        var chunks = new List<ReaderChunk>();
        var nonContentWarnings = new List<string>();
        ReaderHtmlOptions htmlOptions = ReaderHtmlOptions.CreateOfficeIMOProfile();
        ConfigureEpubMarkdownReferencePolicies(htmlOptions, source.Path, chapter, kind, options.StrictFormatLimits);
        foreach (ReaderChunk htmlChunk in HtmlReaderAdapter.ReadContent(
                     chapter.Html!,
                     virtualPath,
                     options,
                     htmlOptions,
                     cancellationToken: cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsHtmlNoMarkdownWarningChunk(htmlChunk)) {
                if (htmlChunk.Warnings == null || htmlChunk.Warnings.Count == 0) {
                    nonContentWarnings.Add(HtmlNoMarkdownWarning);
                } else {
                    nonContentWarnings.AddRange(htmlChunk.Warnings);
                }
                continue;
            }
            int chunkPart = chunks.Count;
            string markdown = htmlChunk.Markdown ?? htmlChunk.Text;
            if (chunkPart == 0) {
                markdown = BuildMarkdown(ChapterTitle(chapter), markdown);
            }

            var chunk = new ReaderChunk {
                Id = BuildId(fileName, chapter.Order, chunkPart),
                Kind = kind,
                Location = MapStructuredChapterLocation(
                    htmlChunk.Location,
                    virtualPath,
                    firstBlockIndex + chunkPart,
                    chapter.Order > 0 ? chapter.Order - 1 : null,
                    ChapterTitle(chapter)),
                Text = htmlChunk.Text,
                Markdown = markdown,
                ContinuesPreviousChunk = htmlChunk.ContinuesPreviousChunk && chunkPart > 0,
                Tables = htmlChunk.Tables,
                Visuals = htmlChunk.Visuals,
                FormFields = htmlChunk.FormFields,
                Actions = htmlChunk.Actions,
                Diagnostics = htmlChunk.Diagnostics,
                Warnings = htmlChunk.Warnings
            };
            source.Enrich(chunk, options.ComputeHashes);
            ApplyVirtualSourceMetadata(chunk, virtualPath, options.ComputeHashes);
            chunks.Add(chunk);
        }
        if (chunks.Count == 0 && nonContentWarnings.Count > 0) {
            chunks.Add(BuildEmptyChapterChunk(
                chapter,
                source,
                options,
                firstBlockIndex,
                kind,
                nonContentWarnings));
        }
        return chunks;
    }

    private static void ConfigureEpubMarkdownReferencePolicies(
        ReaderHtmlOptions htmlOptions,
        string sourcePath,
        EpubChapter chapter,
        ReaderInputKind kind,
        bool strict) {
        HtmlMarkdownExportOptions? markdownOptions = htmlOptions.HtmlToMarkdownOptions;
        if (markdownOptions == null) return;

        Func<string, string?> transform = value => ResolveEpubMarkdownReference(sourcePath, chapter, value);
        markdownOptions.UrlPolicy.ResolvedUrlTransform = transform;
        HtmlUrlPolicy resourcePolicy = (markdownOptions.ResourceUrlPolicy ?? markdownOptions.UrlPolicy).Clone();
        resourcePolicy.ResolvedUrlTransform = transform;
        markdownOptions.ResourceUrlPolicy = resourcePolicy;

        HtmlLoadOptions conversionOptions = CreateChapterConversionOptions(kind, strict);
        AllowEpubVirtualFileLocations(conversionOptions.UrlPolicy);
        AllowEpubVirtualFileLocations(conversionOptions.ResourceUrlPolicy);
        htmlOptions.LoadOptions = conversionOptions;
    }

    private static HtmlLoadOptions CreateChapterConversionOptions(ReaderInputKind kind, bool strict) {
        HtmlLoadOptions options = strict ? HtmlLoadOptions.UntrustedDefaults : new HtmlLoadOptions();
        if (kind != ReaderInputKind.Epub) options.Limits.MaxHtmlNodes = Math.Max(options.Limits.MaxHtmlNodes ?? 0, EpubImportedPublication.MaximumHtmlNodes);
        return options;
    }

    private static void AllowEpubVirtualFileLocations(HtmlUrlPolicy policy) {
        policy.DisallowFileUrls = false;
        if (policy.RestrictUrlSchemes) policy.AllowedUrlSchemes.Add(Uri.UriSchemeFile);
    }

    private static bool IsHtmlNoMarkdownWarningChunk(ReaderChunk chunk) {
        return string.Equals(chunk.Id, "html-warning-0000", StringComparison.Ordinal) &&
               chunk.Warnings?.Any(warning => string.Equals(warning, HtmlNoMarkdownWarning, StringComparison.Ordinal)) == true;
    }

    private static ReaderChunk BuildEmptyChapterChunk(
        EpubChapter chapter,
        ReaderSource source,
        ReaderOptions options,
        int blockIndex,
        ReaderInputKind kind,
        IEnumerable<string>? warnings) {
        string virtualPath = BuildVirtualPath(source.Path, chapter.Path);
        string? displayHeading = string.IsNullOrWhiteSpace(ChapterTitle(chapter)) ? null : ChapterTitle(chapter)!.Trim();
        var location = new ReaderLocation {
            Path = virtualPath,
            BlockIndex = blockIndex,
            SourceBlockIndex = chapter.Order > 0 ? chapter.Order - 1 : null,
            HeadingPath = displayHeading,
            SourceBlockKind = "chapter"
        };
        ReaderHeadingPath.SetHierarchyPath(location, ReaderHeadingPath.Combine(new[] { displayHeading }));
        var chunk = new ReaderChunk {
            Id = BuildId(Path.GetFileName(source.Path), chapter.Order, 0),
            Kind = kind,
            Location = location,
            Text = string.Empty,
            Markdown = BuildMarkdown(ChapterTitle(chapter), string.Empty),
            Warnings = warnings?.Distinct(StringComparer.Ordinal).ToArray()
        };
        source.Enrich(chunk, options.ComputeHashes);
        ApplyVirtualSourceMetadata(chunk, virtualPath, options.ComputeHashes);
        return chunk;
    }

    // Every chunk of the chapter repeats its title, so a title longer than any real heading is shortened.
    private static string? ChapterTitle(EpubChapter chapter) =>
        chapter.Title is { Length: > 1024 } title ? title.Substring(0, char.IsHighSurrogate(title[1023]) ? 1023 : 1024) : chapter.Title;

    private static ReaderLocation MapStructuredChapterLocation(
        ReaderLocation source,
        string virtualPath,
        int blockIndex,
        int? sourceBlockIndex,
        string? chapterTitle) {
        string? displayHeading = string.IsNullOrWhiteSpace(chapterTitle)
            ? source.HeadingPath
            : chapterTitle!.Trim();
        var location = new ReaderLocation {
            Path = virtualPath,
            BlockIndex = blockIndex,
            SourceBlockIndex = sourceBlockIndex,
            StartLine = source.StartLine,
            EndLine = source.EndLine,
            NormalizedStartLine = source.NormalizedStartLine,
            NormalizedEndLine = source.NormalizedEndLine,
            HeadingPath = displayHeading,
            HeadingSlug = source.HeadingSlug,
            SourceBlockKind = source.SourceBlockKind,
            BlockAnchor = source.BlockAnchor,
            TableIndex = source.TableIndex
        };
        var hierarchy = new List<string?> { displayHeading };
        if (!string.IsNullOrWhiteSpace(source.HierarchyHeadingPath)) {
            hierarchy.AddRange(ReaderHeadingPath.Split(source.HierarchyHeadingPath));
        } else if (!string.Equals(source.HeadingPath, displayHeading, StringComparison.Ordinal)) {
            hierarchy.Add(source.HeadingPath);
        }
        ReaderHeadingPath.SetHierarchyPath(location, ReaderHeadingPath.Combine(hierarchy));
        return location;
    }
}
