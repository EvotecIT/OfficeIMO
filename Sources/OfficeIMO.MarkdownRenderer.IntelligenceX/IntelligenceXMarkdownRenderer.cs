using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.MarkdownRenderer.IntelligenceX;

/// <summary>
/// First-party IntelligenceX plugin entrypoint layered on top of <see cref="OfficeIMO.MarkdownRenderer"/>.
/// </summary>
public static class IntelligenceXMarkdownRenderer {
    private const string ChartForgeXSemanticKind = "chartforgex";
    private static readonly MarkdownFencedBlockExtension ChartForgeXVisualFenceExtension = new(
        "ChartForgeX visual AST",
        new[] { ChartForgeXSemanticKind },
        context => new SemanticFencedBlock(
            ChartForgeXSemanticKind,
            context.InfoString,
            context.Content,
            context.Caption));

    /// <summary>
    /// IntelligenceX visual plugin that adds IX aliases and projects canonical <c>chartforgex ...</c>
    /// fences into the shared native visual AST.
    /// </summary>
    public static MarkdownRendererPlugin VisualsPlugin { get; } = new MarkdownRendererPlugin(
        "IntelligenceX ChartForgeX Visuals",
        new[] { MarkdownRendererPlugins.IntelligenceXVisuals },
        fenceOptionSchemas: new[] { IntelligenceXVisualFenceSchemas.Visuals },
        applyReader: options => options.FencedBlockExtensions.Add(ChartForgeXVisualFenceExtension));

    /// <summary>
    /// IntelligenceX transcript plugin that carries the IX visual aliases, fence-option schema,
    /// and transcript reader/AST contract without the legacy transcript cleanup preprocessors.
    /// </summary>
    public static MarkdownRendererPlugin TranscriptPlugin { get; } = new MarkdownRendererPlugin(
        "IntelligenceX Transcript",
        new[] { VisualsPlugin },
        apply: options => MarkdownTranscriptPreparation.ApplyIntelligenceXTranscriptReaderContract(
            options.ReaderOptions,
            preservesGroupedDefinitionLikeParagraphs: false,
            visualFenceLanguageMode: MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence));

    /// <summary>
    /// IntelligenceX transcript compatibility feature pack composed from IX visual aliases and
    /// legacy transcript migration helpers.
    /// </summary>
    public static MarkdownRendererFeaturePack TranscriptCompatibilityPack { get; } = new MarkdownRendererFeaturePack(
        "officeimo.intelligencex.transcript-compatibility",
        "IntelligenceX Transcript Compatibility",
        new[] { TranscriptPlugin },
        options => MarkdownRendererIntelligenceXLegacyMigration.Apply(options));

    /// <summary>
    /// IntelligenceX visual fence option schema layered on top of the shared renderer contract.
    /// </summary>
    public static MarkdownFenceOptionSchema VisualFenceSchema => IntelligenceXVisualFenceSchemas.Visuals;

    /// <summary>
    /// Applies the IntelligenceX visual alias plugin.
    /// </summary>
    public static void ApplyVisuals(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        options.ApplyPlugin(VisualsPlugin);
    }

    /// <summary>
    /// Applies the IntelligenceX transcript reader/AST contract together with IX visual aliases and schema support.
    /// </summary>
    public static void ApplyTranscriptContract(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        options.ApplyPlugin(TranscriptPlugin);
    }

    /// <summary>
    /// Applies the IntelligenceX visual aliases and transcript legacy migration helpers.
    /// </summary>
    public static void ApplyTranscriptCompatibility(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        options.ApplyFeaturePack(TranscriptCompatibilityPack);
    }

    /// <summary>
    /// Returns <see langword="true"/> when the IntelligenceX transcript plugin is already applied.
    /// </summary>
    public static bool HasTranscriptContract(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        return options.HasPlugin(TranscriptPlugin);
    }

    /// <summary>
    /// Returns <see langword="true"/> when the IntelligenceX transcript compatibility pack is already applied.
    /// </summary>
    public static bool HasTranscriptCompatibility(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        return options.HasFeaturePack(TranscriptCompatibilityPack);
    }

    /// <summary>
    /// Applies the IntelligenceX visual fence option schema.
    /// </summary>
    public static void ApplyVisualFenceSchema(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        options.ApplyFenceOptionSchema(VisualFenceSchema);
    }

    /// <summary>
    /// Returns <see langword="true"/> when the IntelligenceX visual fence option schema is already registered.
    /// </summary>
    public static bool HasVisualFenceSchema(MarkdownRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        return options.HasFenceOptionSchema(VisualFenceSchema);
    }

    /// <summary>
    /// Parses typed IntelligenceX visual fence metadata from a raw fenced-code info string.
    /// </summary>
    public static IntelligenceXVisualFenceOptions ParseVisualFenceOptions(string? infoString) =>
        IntelligenceXVisualFenceOptions.Parse(infoString);

    /// <summary>
    /// Parses typed IntelligenceX visual fence metadata from a shared fenced-code info descriptor.
    /// </summary>
    public static IntelligenceXVisualFenceOptions ParseVisualFenceOptions(MarkdownCodeFenceInfo? fenceInfo) =>
        IntelligenceXVisualFenceOptions.Parse(fenceInfo);

    /// <summary>Creates renderer options for an IntelligenceX transcript.</summary>
    /// <param name="variant">Which transcript preset to create.</param>
    /// <param name="readerProfile">Markdown dialect to read.</param>
    /// <param name="baseHref">Base address for relative links and images, or null.</param>
    public static MarkdownRendererOptions CreateTranscript(
        IntelligenceXTranscriptVariant variant = IntelligenceXTranscriptVariant.Strict,
        MarkdownLoadOptions.MarkdownDialectProfile readerProfile = MarkdownLoadOptions.MarkdownDialectProfile.OfficeIMO,
        string? baseHref = null) {
        MarkdownRendererOptions options = variant switch {
            IntelligenceXTranscriptVariant.Strict => MarkdownRendererPresets.CreateIntelligenceXTranscript(readerProfile, baseHref),
            IntelligenceXTranscriptVariant.Minimal => MarkdownRendererPresets.CreateIntelligenceXTranscriptMinimal(readerProfile, baseHref),
            IntelligenceXTranscriptVariant.DesktopShell => MarkdownRendererPresets.CreateIntelligenceXTranscriptDesktopShell(readerProfile, baseHref),
            IntelligenceXTranscriptVariant.Relaxed => MarkdownRendererPresets.CreateIntelligenceXTranscriptRelaxed(readerProfile, baseHref),
            _ => throw new ArgumentOutOfRangeException(nameof(variant), variant, "Unknown IntelligenceX transcript variant.")
        };
        ApplyVisuals(options);
        return options;
    }

    /// <summary>
    /// Parses transcript Markdown into the shared AST-backed native document projection.
    /// </summary>
    /// <param name="markdown">Transcript Markdown.</param>
    /// <param name="variant">Which transcript preset to parse with.</param>
    /// <param name="baseHref">Base address for relative links and images, or null.</param>
    public static MarkdownNativeDocument ParseTranscriptNative(string markdown,
        IntelligenceXTranscriptVariant variant = IntelligenceXTranscriptVariant.Strict, string? baseHref = null) =>
        MarkdownRenderer.ParseNativeDocument(markdown, CreateTranscript(variant, baseHref: baseHref));
}

/// <summary>IntelligenceX transcript presets.</summary>
public enum IntelligenceXTranscriptVariant {
    /// <summary>Strict transcript rendering with copy buttons and the chat presentation.</summary>
    Strict,
    /// <summary>Strict transcript rendering with the optional client-side renderers turned off.</summary>
    Minimal,
    /// <summary>The minimal preset with Mermaid, charts and networks turned on for the desktop host.</summary>
    DesktopShell,
    /// <summary>Transcript rendering for trusted content that allows sanitized HTML and external images.</summary>
    Relaxed
}
