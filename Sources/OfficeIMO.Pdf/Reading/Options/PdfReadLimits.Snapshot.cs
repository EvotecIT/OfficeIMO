namespace OfficeIMO.Pdf;

[PowerForge.Fluent.Fluent]
public sealed partial class PdfReadLimits {
    /// <summary>Copies every parser and content resource budget without checking it; loading checks the limits.</summary>
    public PdfReadLimits Clone() => (PdfReadLimits)MemberwiseClone();

    /// <summary>One script is bounded by its own limit and by the limit for one decoded stream, whichever is smaller.</summary>
    internal int EffectiveJavaScriptBytes => Math.Min(MaxJavaScriptBytes, MaxDecodedStreamBytes);

    /// <summary>The option behind <see cref="EffectiveJavaScriptBytes"/>.</summary>
    internal string EffectiveJavaScriptBytesName =>
        MaxJavaScriptBytes <= MaxDecodedStreamBytes ? nameof(MaxJavaScriptBytes) : nameof(MaxDecodedStreamBytes);

    internal PdfReadLimits CloneWithMaximumInputBytes(long? maximumInputBytes) {
        var snapshot = new PdfReadLimits {
            MaxInputBytes = maximumInputBytes ?? MaxInputBytes,
            _maxIndirectObjects = _maxIndirectObjects,
            _defaultMaxIndirectObjects = _defaultMaxIndirectObjects,
            MaxRawStreamBytes = MaxRawStreamBytes,
            MaxDecodedStreamBytes = MaxDecodedStreamBytes,
            MaxTotalDecodedStreamBytes = MaxTotalDecodedStreamBytes,
            MaxPageContentBytes = MaxPageContentBytes,
            MaxRetainedContentBytes = MaxRetainedContentBytes,
            MaxActualTextCharacters = MaxActualTextCharacters,
            MaxDecodedTextCharacters = MaxDecodedTextCharacters,
            MaxTextSearchMatches = MaxTextSearchMatches,
            MaxTextSearchFlowComparisons = MaxTextSearchFlowComparisons,
            MaxTextSearchTableDetectionWork = MaxTextSearchTableDetectionWork,
            MaxObjectCharacters = MaxObjectCharacters,
            MaxTokensPerObject = MaxTokensPerObject,
            MaxObjectNestingDepth = MaxObjectNestingDepth,
            MaxObjectParsingTime = MaxObjectParsingTime,
            MaxRevisions = MaxRevisions,
            MaxPageTreeNodes = MaxPageTreeNodes,
            MaxPageTreeDepth = MaxPageTreeDepth,
            MaxPages = MaxPages,
            MaxFormFields = MaxFormFields,
            MaxFormFieldDepth = MaxFormFieldDepth,
            MaxNameTreeNodes = MaxNameTreeNodes,
            MaxNameTreeDepth = MaxNameTreeDepth,
            MaxJavaScriptBytes = MaxJavaScriptBytes,
            MaxJavaScripts = MaxJavaScripts,
            MaxWidgetActions = MaxWidgetActions,
            MaxTotalJavaScriptBytes = MaxTotalJavaScriptBytes,
            MaxAttachments = MaxAttachments,
            MaxTotalAttachmentBytes = MaxTotalAttachmentBytes,
            MaxFormFieldAppearanceStates = MaxFormFieldAppearanceStates,
            MaxAnnotationsPerPage = MaxAnnotationsPerPage,
            MaxColorSpaceResourcesPerPage = MaxColorSpaceResourcesPerPage,
            MaxContentOperations = MaxContentOperations,
            MaxFunctionShadingPixels = MaxFunctionShadingPixels,
            MaxFunctionShadingEvaluationWork = MaxFunctionShadingEvaluationWork,
            MaxContentOperands = MaxContentOperands,
            MaxContentNestingDepth = MaxContentNestingDepth,
            MaxGraphicsStateDepth = MaxGraphicsStateDepth,
            MaxType3GlyphInvocationsPerPage = MaxType3GlyphInvocationsPerPage,
            MaxImageReferenceSteps = MaxImageReferenceSteps,
            MaxPositionedTextCharactersPerPage = MaxPositionedTextCharactersPerPage,
            MaxPositionedTextWorkCharactersPerPage = MaxPositionedTextWorkCharactersPerPage,
            MaxPositionedTextProjectionCharactersPerPage = MaxPositionedTextProjectionCharactersPerPage,
            MaxClippedTextFontCopyWorkPerPage = MaxClippedTextFontCopyWorkPerPage,
            MaxClippingIntersectionWorkPerPage = MaxClippingIntersectionWorkPerPage,
            MaxPrintProductionContexts = MaxPrintProductionContexts,
            MaxPrintProductionOperations = MaxPrintProductionOperations,
        };
        snapshot.Validate();
        return snapshot;
    }
}
