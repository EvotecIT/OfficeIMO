namespace OfficeIMO.Pdf;

/// <summary>Bounds and inclusion policy for page interaction-map creation.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfPageInteractionOptions {
    /// <summary>Maximum number of text-element regions emitted for one page.</summary>
    public int MaxTextRegions { get; set; } = 100000;

    /// <summary>Maximum number of image-placement regions emitted for one page.</summary>
    public int MaxImageRegions { get; set; } = 10000;

    /// <summary>Include invisible extracted text spans. Disabled by default.</summary>
    public bool IncludeInvisibleText { get; set; }

    /// <summary>
    /// Include text drawn with rendering mode 3, the invisible text an OCR layer places over a scanned image, so it can
    /// be selected and copied like the text it covers. Other invisible text stays out unless
    /// <see cref="IncludeInvisibleText"/> is set. Disabled by default.
    /// </summary>
    public bool IncludeTextRenderingMode3 { get; set; }

    /// <summary>Emits text regions alone, which a document that allows only screen readers still permits.</summary>
    internal bool TextOnly { get; set; }

    /// <summary>Skips text without a readable mapping and stops at the region limit, where the default is to throw.</summary>
    internal bool ReadableTextOnly { get; set; }
}
