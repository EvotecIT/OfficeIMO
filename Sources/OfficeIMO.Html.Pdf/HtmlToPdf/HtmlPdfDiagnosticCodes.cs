namespace OfficeIMO.Html.Pdf;

/// <summary>Stable diagnostics emitted by the direct rendered HTML-to-PDF adapter.</summary>
public static class HtmlPdfDiagnosticCodes {
    /// <summary>A static image discarded source animation or additional frames/pages.</summary>
    public const string ImageStaticFrameSelected = "HtmlPdfImageStaticFrameSelected";

    /// <summary>A shaped font program was painted as vector outlines while retaining logical text for extraction and accessibility.</summary>
    public const string FontProgramOutlined = "HtmlPdfFontProgramOutlined";

    /// <summary>Outlined text exceeded its path budget and remaining text used the PDF text path with possible font approximation.</summary>
    public const string FontOutlineBudgetApproximated = "HtmlPdfFontOutlineBudgetApproximated";

    /// <summary>A private-use glyph could not be painted with the available PDF fonts or outline path.</summary>
    public const string UnavailablePrivateUseGlyphOmitted = "HtmlPdfUnavailablePrivateUseGlyphOmitted";

    /// <summary>A color font glyph combined its layers in a way that could not be painted exactly, such as additive compositing.</summary>
    public const string ColorGlyphApproximated = "HtmlPdfColorGlyphApproximated";

    /// <summary>An image payload could not be embedded and was omitted from the PDF.</summary>
    public const string ImagePayloadOmitted = "HtmlPdfImagePayloadOmitted";

    /// <summary>Compatibility diagnostic retained for callers that inspect older results; named PDF font resources no longer impose a fixed family limit.</summary>
    public const string RenderedFontFamilyLimitExceeded = "HtmlPdfRenderedFontFamilyLimitExceeded";
}
