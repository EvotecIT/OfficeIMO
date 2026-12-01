namespace OfficeIMO.Pdf;

internal sealed class PdfGeneratedDocumentComplianceEvidence {
    public PdfGeneratedDocumentComplianceEvidence(
        System.Collections.Generic.IReadOnlyList<PdfStandardFont> standardFonts,
        System.Collections.Generic.IReadOnlyList<PdfGeneratedFontComplianceEvidence> fontUsages,
        System.Collections.Generic.IReadOnlyList<PdfGeneratedImageAccessibilityEvidence> images,
        System.Collections.Generic.IReadOnlyList<PdfGeneratedDrawingAccessibilityEvidence> drawings,
        System.Collections.Generic.IReadOnlyList<PdfGeneratedFormAccessibilityEvidence> forms,
        int pageCount,
        int pagesWithPrintProductionBoxes,
        int annotationCount,
        int externalReferenceCount,
        int optionalContentLayerCount) {
        StandardFonts = standardFonts;
        FontUsages = fontUsages;
        Images = images;
        Drawings = drawings;
        Forms = forms;
        PageCount = pageCount;
        PagesWithPrintProductionBoxes = pagesWithPrintProductionBoxes;
        AnnotationCount = annotationCount;
        ExternalReferenceCount = externalReferenceCount;
        OptionalContentLayerCount = optionalContentLayerCount;
    }

    public int FormulasMissingAlternativeText { get; set; }

    public System.Collections.Generic.IReadOnlyList<PdfStandardFont> StandardFonts { get; }

    public System.Collections.Generic.IReadOnlyList<PdfGeneratedFontComplianceEvidence> FontUsages { get; }

    public System.Collections.Generic.IReadOnlyList<PdfGeneratedImageAccessibilityEvidence> Images { get; }

    public System.Collections.Generic.IReadOnlyList<PdfGeneratedDrawingAccessibilityEvidence> Drawings { get; }

    public System.Collections.Generic.IReadOnlyList<PdfGeneratedFormAccessibilityEvidence> Forms { get; }

    public PdfFileVersion? EffectiveFileVersion { get; init; }

    public System.Collections.Generic.IReadOnlyList<PdfEmbeddedFile> StructureAssociatedFiles { get; init; } = System.Array.Empty<PdfEmbeddedFile>();

    /// <summary>Embedded fonts with painted glyphs that would have no ToUnicode entry, and those glyph ids.</summary>
    public System.Collections.Generic.IReadOnlyList<(string FontName, System.Collections.Generic.IReadOnlyList<int> GlyphIds)> UnmappedGlyphs { get; init; } =
        System.Array.Empty<(string FontName, System.Collections.Generic.IReadOnlyList<int> GlyphIds)>();

    public int PageCount { get; }

    public int PagesWithPrintProductionBoxes { get; }

    public int AnnotationCount { get; }

    public int ExternalReferenceCount { get; }

    public int OptionalContentLayerCount { get; }
}

internal sealed class PdfGeneratedFontComplianceEvidence {
    public PdfGeneratedFontComplianceEvidence(PdfStandardFont font, PdfCreateOptions options) {
        Guard.StandardFont(font, nameof(font), "Generated standard-font usage contains an unsupported PDF font.");
        Guard.NotNull(options, nameof(options));
        StandardFont = font;
        Options = options;
    }

    public PdfGeneratedFontComplianceEvidence(PdfNamedFontFace font, PdfCreateOptions options) {
        Guard.NotNull(options, nameof(options));
        NamedFont = font;
        Options = options;
    }

    public PdfStandardFont? StandardFont { get; }

    public PdfNamedFontFace? NamedFont { get; }

    public string DisplayName => NamedFont?.FaceKey ?? StandardFont?.ToBaseFontName() ?? "unknown";

    public PdfCreateOptions Options { get; }
}
