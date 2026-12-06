namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable text style for document or page default typography.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfTextStyle {
    private PdfStandardFont _font = PdfStandardFont.Helvetica;
    private global::OfficeIMO.OfficeLength _fontSize = global::OfficeIMO.OfficeLength.Points(11);

    /// <summary>Default standard font family.</summary>
    public PdfStandardFont Font {
        get => _font;
        set {
            Guard.StandardFont(value, nameof(Font), "PDF text style font must be one of the supported standard PDF fonts.");
            _font = value;
        }
    }

    /// <summary>Default font size in points.</summary>
    public global::OfficeIMO.OfficeLength FontSize {
        get => _fontSize;
        set {
            Guard.Positive(value.ToPoints(), nameof(FontSize));
            _fontSize = value;
        }
    }

    /// <summary>Default text color. When null, the writer default is used.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; set; }

    /// <summary>Creates a deep copy of this text style.</summary>
    public PdfTextStyle Clone() {
        return new PdfTextStyle {
            Font = Font,
            FontSize = FontSize,
            Color = Color
        };
    }

    internal void ApplyTo(PdfCreateOptions options) {
        Guard.NotNull(options, nameof(options));
        options.DefaultFont = Font;
        options.DefaultFontSize = FontSize;
        options.DefaultTextColor = Color;
    }
}
