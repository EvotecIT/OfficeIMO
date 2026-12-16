using OfficeIMO.Markdown;

namespace OfficeIMO.MarkdownRenderer;

/// <summary>
/// Convenience factory methods and composition helpers for common markdown host scenarios.
/// These are intentionally opinionated, but still fully configurable via <see cref="MarkdownRendererOptions"/>.
/// </summary>
public static class MarkdownRendererPresets {
    private static MarkdownLoadOptions CreateStrictReaderOptions(MarkdownLoadOptions.MarkdownDialectProfile readerProfile) {
        var reader = MarkdownLoadOptions.CreateProfile(readerProfile);
        ApplyStrictReaderSecurityDefaults(reader);
        return reader;
    }

    private static void ApplyStrictReaderSecurityDefaults(MarkdownLoadOptions reader) {
        reader.HtmlBlocks = false;
        // Keep block HTML disabled, but allow the reader's safe inline-tag subset
        // so built-in formatting like <u>...</u> and <br> can survive strict rendering.
        reader.InlineHtml = true;
        reader.DisallowFileUrls = true;
        reader.AllowDataUrls = false;
        reader.AllowProtocolRelativeUrls = false;
        reader.RestrictUrlSchemes = true;
        reader.AllowedUrlSchemes = new[] { "http", "https", "mailto" };
    }

    private static void ApplyStrictRenderingDefaults(
        MarkdownRendererOptions options,
        string? baseHref,
        MarkdownLoadOptions.MarkdownDialectProfile readerProfile) {
        options.BaseHref = baseHref;
        options.ReaderOptions = CreateStrictReaderOptions(readerProfile);

        options.NormalizeSoftWrappedStrongSpans = true;
        options.NormalizeInlineCodeSpanLineBreaks = true;
        options.NormalizeEscapedInlineCodeSpans = true;
        options.NormalizeTightStrongBoundaries = true;
        options.NormalizeTightArrowStrongBoundaries = true;
        options.NormalizeBrokenStrongArrowLabels = true;
        options.NormalizeSignalFlowLabelSpacing = true;
        options.NormalizeTightColonSpacing = true;
        options.NormalizeHeadingListBoundaries = true;
        options.NormalizeCompactStrongLabelListBoundaries = true;
        options.NormalizeCompactHeadingBoundaries = true;
        options.NormalizeColonListBoundaries = true;
        options.NormalizeCompactFenceBodyBoundaries = true;
        options.NormalizeLooseStrongDelimiters = true;
        options.NormalizeOrderedListMarkerSpacing = true;
        options.NormalizeOrderedListParenMarkers = true;
        options.NormalizeOrderedListCaretArtifacts = true;
        options.NormalizeTightParentheticalSpacing = true;
        options.NormalizeNestedStrongDelimiters = true;

        options.HtmlOptions.RawHtmlHandling = MarkdownRawHtmlHandling.Strip;
        options.HtmlOptions.ExternalLinksTargetBlank = true;
        options.HtmlOptions.ExternalLinksRel = "noopener noreferrer nofollow ugc";
        options.HtmlOptions.ExternalLinksReferrerPolicy = "no-referrer";

        options.HtmlOptions.RestrictHttpLinksToBaseOrigin = true;
        options.HtmlOptions.RestrictHttpImagesToBaseOrigin = true;
        options.HtmlOptions.BlockExternalHttpImages = true;

        options.HtmlOptions.ImagesLoadingLazy = true;
        options.HtmlOptions.ImagesDecodingAsync = true;
        options.HtmlOptions.ImagesReferrerPolicy = "no-referrer";

        options.MaxMarkdownChars = 500_000;
        options.MaxBodyHtmlBytes = 5_000_000;
        options.MarkdownOverflowHandling = OverflowHandling.Truncate;
        options.BodyHtmlOverflowHandling = OverflowHandling.RenderError;
    }

    private static void ApplyMinimalRenderingDefaults(MarkdownRendererOptions options) {
        options.EnableCodeCopyButtons = false;
        options.EnableTableCopyButtons = false;

        options.Mermaid.Enabled = false;
        options.Chart.Enabled = false;
        options.Network.Enabled = false;
        options.Math.Enabled = false;
        options.HtmlOptions.Prism.Enabled = false;
    }

    private static void ApplyIntelligenceXTranscriptNormalizationDefaults(MarkdownRendererOptions options) {
        options.NormalizeZeroWidthSpacingArtifacts = true;
        options.NormalizeEmojiWordJoins = true;
        options.NormalizeCompactNumberedChoiceBoundaries = true;
        options.NormalizeSentenceCollapsedBullets = true;
        options.NormalizeWrappedSignalFlowStrongRuns = true;
        options.NormalizeSignalFlowLabelSpacing = true;
        options.NormalizeCollapsedMetricChains = true;
        options.NormalizeHostLabelBulletArtifacts = true;
        options.NormalizeCollapsedOrderedListBoundaries = true;
        options.NormalizeOrderedListStrongDetailClosures = true;
        options.NormalizeStandaloneHashHeadingSeparators = true;
        options.NormalizeBrokenTwoLineStrongLeadIns = true;
        options.NormalizeDanglingTrailingStrongListClosers = true;
        options.NormalizeMetricValueStrongRuns = true;
    }

    private static void ApplyIntelligenceXTranscriptReaderContract(
        MarkdownRendererOptions options,
        MarkdownLoadOptions.MarkdownDialectProfile readerProfile) {
        var transcriptReader = MarkdownTranscriptPreparation.CreateIntelligenceXTranscriptReaderOptions(
            readerProfile,
            preservesGroupedDefinitionLikeParagraphs: false,
            visualFenceLanguageMode: MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);

        ApplyStrictReaderSecurityDefaults(transcriptReader);
        options.ReaderOptions = transcriptReader;
    }

    /// <summary>
    /// Applies portable HTML output fallbacks so OfficeIMO-only block chrome degrades to simpler generic HTML.
    /// </summary>
    public static void ApplyPortableHtmlOutputProfile(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        MarkdownBlockRenderBuiltInExtensions.AddPortableHtmlFallbacks(options.HtmlOptions);
    }

    /// <summary>
    /// Applies chat-oriented presentation defaults on top of an existing renderer preset.
    /// This only affects host presentation/chrome and copy-button UX; it does not change the security profile.
    /// </summary>
    public static void ApplyChatPresentation(MarkdownRendererOptions options, bool enableCopyButtons = true) {
        ArgumentNullException.ThrowIfNull(options);

        options.HtmlOptions.Style = OfficeHtmlStyle.ChatAuto;
        options.HtmlOptions.CssScopeSelector = "#omdRoot article.markdown-body";
        options.EnableCodeCopyButtons = enableCopyButtons;
        options.EnableTableCopyButtons = enableCopyButtons;
    }

    /// <summary>
    /// Strict preset for untrusted Markdown.
    /// - Disables block HTML parsing
    /// - Keeps the reader's safe inline tag subset for simple formatting tags
    /// - Strips any other raw HTML blocks and inline tags
    /// - Restricts URL schemes and blocks file/data/protocol-relative URLs
    /// - Blocks external HTTP(S) images unless same-origin with BaseHref/BaseUri
    /// </summary>
    /// <param name="readerProfile">Markdown dialect to read. <see cref="MarkdownLoadOptions.MarkdownDialectProfile.Portable"/>
    /// also renders OfficeIMO-only block chrome as plain HTML.</param>
    /// <param name="baseHref">Base address for relative links and images, or null.</param>
    public static MarkdownRendererOptions CreateStrict(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = new MarkdownRendererOptions();
        ApplyStrictRenderingDefaults(options, baseHref, readerProfile);
        if (readerProfile == MarkdownLoadOptions.MarkdownDialectProfile.Portable) {
            ApplyPortableHtmlOutputProfile(options);
        }
        return options;
    }

    /// <summary>
    /// Strict preset with the optional client-side renderers (Mermaid, charts, math, Prism and copy buttons) turned off,
    /// so the host page runs as little script as possible.
    /// </summary>
    /// <param name="readerProfile">Markdown dialect to read.</param>
    /// <param name="baseHref">Base address for relative links and images, or null.</param>
    public static MarkdownRendererOptions CreateStrictMinimal(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = CreateStrict(readerProfile, baseHref);
        ApplyMinimalRenderingDefaults(options);
        return options;
    }

    /// <summary>
    /// Relaxed preset for trusted or controlled Markdown.
    /// - Allows HTML parsing but sanitizes raw HTML blocks
    /// - Allows external HTTP(S) images unless further restricted by the host
    /// </summary>
    /// <param name="readerProfile">Markdown dialect to read.</param>
    /// <param name="baseHref">Base address for relative links and images, or null.</param>
    public static MarkdownRendererOptions CreateRelaxed(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = CreateStrict(readerProfile, baseHref);

        options.ReaderOptions.HtmlBlocks = true;
        options.ReaderOptions.InlineHtml = true;

        options.HtmlOptions.RawHtmlHandling = MarkdownRawHtmlHandling.Sanitize;
        options.HtmlOptions.BlockExternalHttpImages = false;
        options.HtmlOptions.RestrictHttpLinksToBaseOrigin = false;
        options.HtmlOptions.RestrictHttpImagesToBaseOrigin = false;

        return options;
    }

    // The IntelligenceX transcript presets. OfficeIMO.MarkdownRenderer.IntelligenceX exposes them as CreateTranscript.
    internal static MarkdownRendererOptions CreateIntelligenceXTranscript(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = CreateStrict(readerProfile, baseHref);
        ApplyIntelligenceXTranscriptNormalizationDefaults(options);
        ApplyIntelligenceXTranscriptReaderContract(options, readerProfile);
        ApplyChatPresentation(options, enableCopyButtons: true);
        options.ApplyFeaturePack(MarkdownRendererFeaturePacks.IntelligenceXTranscriptCompatibility);
        return options;
    }

    internal static MarkdownRendererOptions CreateIntelligenceXTranscriptMinimal(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = CreateStrictMinimal(readerProfile, baseHref);
        ApplyIntelligenceXTranscriptNormalizationDefaults(options);
        ApplyIntelligenceXTranscriptReaderContract(options, readerProfile);
        ApplyChatPresentation(options, enableCopyButtons: false);
        options.ApplyFeaturePack(MarkdownRendererFeaturePacks.IntelligenceXTranscriptCompatibility);
        return options;
    }

    internal static MarkdownRendererOptions CreateIntelligenceXTranscriptDesktopShell(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = CreateIntelligenceXTranscriptMinimal(readerProfile, baseHref);
        options.Mermaid.Enabled = true;
        options.Chart.Enabled = true;
        options.Network.Enabled = true;
        return options;
    }

    internal static MarkdownRendererOptions CreateIntelligenceXTranscriptRelaxed(MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO, string? baseHref = null) {
        var options = CreateRelaxed(readerProfile, baseHref);
        ApplyIntelligenceXTranscriptReaderContract(options, readerProfile);
        options.ReaderOptions.HtmlBlocks = true;
        options.ReaderOptions.InlineHtml = true;
        ApplyChatPresentation(options, enableCopyButtons: true);
        options.ApplyFeaturePack(MarkdownRendererFeaturePacks.IntelligenceXTranscriptCompatibility);
        return options;
    }
}
