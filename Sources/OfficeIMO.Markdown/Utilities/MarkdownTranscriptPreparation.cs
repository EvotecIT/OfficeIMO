namespace OfficeIMO.Markdown;

/// <summary>
/// Reader options for IntelligenceX transcripts.
/// </summary>
internal static class MarkdownTranscriptPreparation {
    /// <summary>
    /// Applies the explicit IX transcript reader contract to an existing reader configuration in place.
    /// This preserves the caller's security/profile toggles while layering in transcript normalization
    /// and optional AST transforms.
    /// </summary>
    public static void ApplyIntelligenceXTranscriptReaderContract(
        MarkdownLoadOptions options,
        bool preservesGroupedDefinitionLikeParagraphs = true,
        MarkdownVisualFenceLanguageMode? visualFenceLanguageMode = null) {
        ArgumentNullException.ThrowIfNull(options);

        options.InputNormalization = MarkdownInputNormalizationPresets.CreateIntelligenceXTranscript();
        options.PreferNarrativeSingleLineDefinitions = true;
        AddDocumentTransformIfMissing<MarkdownIntelligenceXCachedToolEvidenceMarkerTransform>(options);
        AddDocumentTransformIfMissing<MarkdownIntelligenceXLegacyToolHeadingTransform>(options);

        if (!preservesGroupedDefinitionLikeParagraphs && options.DefinitionLists) {
            AddDocumentTransformIfMissing<MarkdownSimpleDefinitionListParagraphTransform>(options);
        }

        if (visualFenceLanguageMode.HasValue) {
            bool hasVisualUpgradeTransform = false;
            for (var i = 0; i < options.DocumentTransforms.Count; i++) {
                if (options.DocumentTransforms[i] is MarkdownJsonVisualCodeBlockTransform existing
                    && existing.LanguageMode == visualFenceLanguageMode.Value) {
                    hasVisualUpgradeTransform = true;
                    break;
                }
            }

            if (!hasVisualUpgradeTransform) {
                options.DocumentTransforms.Add(new MarkdownJsonVisualCodeBlockTransform(visualFenceLanguageMode.Value));
            }
        }
    }

    /// <summary>
    /// Creates reader options for the explicit IX transcript ingestion contract.
    /// </summary>
    /// <param name="readerProfile">Reader profile to compose on top of.</param>
    /// <param name="preservesGroupedDefinitionLikeParagraphs">
    /// Whether grouped simple <c>Label: value</c> lines should remain parsed as definition lists.
    /// When <c>false</c>, a document transform expands simple grouped entries back into paragraphs.
    /// </param>
    /// <param name="visualFenceLanguageMode">
    /// Optional legacy JSON visual-fence upgrade mode to compose into the transcript reader contract.
    /// When supplied, plain JSON code blocks can be upgraded into semantic visual fenced blocks during document transforms.
    /// </param>
    /// <returns>Configured reader options for transcript parsing.</returns>
    public static MarkdownLoadOptions CreateIntelligenceXTranscriptReaderOptions(
        MarkdownProfile readerProfile = MarkdownProfile.OfficeIMO,
        bool preservesGroupedDefinitionLikeParagraphs = true,
        MarkdownVisualFenceLanguageMode? visualFenceLanguageMode = null) {
        var options = MarkdownLoadOptions.CreateProfile(readerProfile);
        ApplyIntelligenceXTranscriptReaderContract(
            options,
            preservesGroupedDefinitionLikeParagraphs,
            visualFenceLanguageMode);
        return options;
    }

    private static void AddDocumentTransformIfMissing<TTransform>(MarkdownLoadOptions options)
        where TTransform : IMarkdownDocumentTransform, new() {
        for (var i = 0; i < options.DocumentTransforms.Count; i++) {
            if (options.DocumentTransforms[i] is TTransform) {
                return;
            }
        }

        options.DocumentTransforms.Add(new TTransform());
    }
}
