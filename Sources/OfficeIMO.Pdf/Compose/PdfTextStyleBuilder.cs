namespace OfficeIMO.Pdf;

/// <summary>Builder for default text styling applied to page content.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfTextStyleBuilder {
    private readonly PdfCreateOptions _opts;
    internal PdfTextStyleBuilder(PdfCreateOptions opts) { _opts = opts; }
    /// <summary>Sets the default font size (points).</summary>
    public PdfTextStyleBuilder FontSize(global::OfficeIMO.OfficeLength size) { Guard.Positive(size.ToPoints(), nameof(size)); _opts.DefaultFontSize = size; return this; }
    /// <summary>Sets the default text color.</summary>
    public PdfTextStyleBuilder Color(global::OfficeIMO.OfficeColor color) { _opts.DefaultTextColor = color; return this; }
    /// <summary>Sets the default standard font family.</summary>
    public PdfTextStyleBuilder Font(PdfStandardFont font) {
        Guard.StandardFont(font, nameof(font), "PDF default font must be one of the supported standard PDF fonts.");
        _opts.DefaultFont = font;
        return this;
    }

    /// <summary>Uses a caller-supplied TrueType font family for the default generated text style.</summary>
    public PdfTextStyleBuilder FontFamily(PdfEmbeddedFontFamily fontFamily) {
        _opts.UseDefaultTextFontFamily(fontFamily);
        return this;
    }

    /// <summary>Uses caller-supplied TrueType font files for the default generated text style.</summary>
    public PdfTextStyleBuilder FontFamily(
        string familyName,
        byte[] regular,
        byte[]? bold = null,
        byte[]? italic = null,
        byte[]? boldItalic = null) {
        _opts.UseDefaultTextFontFamily(new PdfEmbeddedFontFamily(familyName, regular, bold, italic, boldItalic));
        return this;
    }

    /// <summary>Uses caller-supplied TrueType font files for the default generated text style.</summary>
    public PdfTextStyleBuilder FontFamily(
        string familyName,
        string regularPath,
        string? boldPath = null,
        string? italicPath = null,
        string? boldItalicPath = null) {
        _opts.UseDefaultTextFontFamily(PdfEmbeddedFontFamily.FromFiles(familyName, regularPath, boldPath, italicPath, boldItalicPath));
        return this;
    }
}

