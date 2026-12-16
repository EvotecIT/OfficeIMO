using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

/// <summary>
/// Markdown-aware figure styling for images and generated visuals in PDF export.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownPdfFigureStyle {
    private PdfCore.PdfPanelStyle? _panelStyle;
    private PdfCore.PdfImageStyle? _imageStyle;
    private PdfCore.PdfDrawingStyle? _drawingStyle;
    private global::OfficeIMO.OfficeColor? _captionColor;
    private global::OfficeIMO.OfficeColor? _placeholderColor;
    private global::OfficeIMO.OfficeLength? _captionFontSize;
    private global::OfficeIMO.OfficeAlignment _captionAlign = global::OfficeIMO.OfficeAlignment.Center;

    /// <summary>Optional panel chrome used for unresolved visual placeholders. Media figures render directly in document flow.</summary>
    public PdfCore.PdfPanelStyle? PdfPanelStyle {
        get => _panelStyle?.Clone();
        set => _panelStyle = value?.Clone();
    }

    /// <summary>Image placement defaults used for Markdown image blocks and image-only paragraphs.</summary>
    public PdfCore.PdfImageStyle? ImageStyle {
        get => _imageStyle?.Clone();
        set => _imageStyle = value?.Clone();
    }

    /// <summary>Drawing placement defaults used for generated visual blocks such as Chart.js-compatible chart fences.</summary>
    public PdfCore.PdfDrawingStyle? DrawingStyle {
        get => _drawingStyle?.Clone();
        set => _drawingStyle = value?.Clone();
    }

    /// <summary>Caption text color.</summary>
    public global::OfficeIMO.OfficeColor? CaptionColor {
        get => _captionColor;
        set => _captionColor = value;
    }

    /// <summary>Caption font size.</summary>
    public global::OfficeIMO.OfficeLength? CaptionFontSize {
        get => _captionFontSize;
        set => _captionFontSize = ValidateOptionalPositive(value, nameof(CaptionFontSize));
    }

    /// <summary>Caption paragraph alignment.</summary>
    public global::OfficeIMO.OfficeAlignment CaptionAlignment {
        get => _captionAlign;
        set {
            if (value != global::OfficeIMO.OfficeAlignment.Left && value != global::OfficeIMO.OfficeAlignment.Center && value != global::OfficeIMO.OfficeAlignment.Right) {
                throw new ArgumentOutOfRangeException(nameof(value), "Markdown PDF figure captions support Left, Center, or Right alignment.");
            }

            _captionAlign = value;
        }
    }

    /// <summary>Text color used by unresolved image and visual placeholders.</summary>
    public global::OfficeIMO.OfficeColor? PlaceholderColor {
        get => _placeholderColor;
        set => _placeholderColor = value;
    }

    /// <summary>Creates a copy of this figure style.</summary>
    public MarkdownPdfFigureStyle Clone() => new MarkdownPdfFigureStyle {
        PdfPanelStyle = _panelStyle,
        ImageStyle = _imageStyle,
        DrawingStyle = _drawingStyle,
        CaptionColor = _captionColor,
        CaptionFontSize = _captionFontSize,
        CaptionAlignment = _captionAlign,
        PlaceholderColor = _placeholderColor
    };

    internal PdfCore.PdfPanelStyle? PanelStyleSnapshot => _panelStyle?.Clone();
    internal PdfCore.PdfImageStyle ImageStyleSnapshot => (_imageStyle ?? CreateDefaultImageStyle()).Clone();
    internal PdfCore.PdfDrawingStyle DrawingStyleSnapshot => (_drawingStyle ?? CreateDefaultDrawingStyle()).Clone();
    internal global::OfficeIMO.OfficeColor CaptionColorSnapshot => _captionColor ?? global::OfficeIMO.OfficeColor.FromRgb(71, 85, 105);
    internal global::OfficeIMO.OfficeLength CaptionFontSizeSnapshot => _captionFontSize ?? global::OfficeIMO.OfficeLength.Points(9D);
    internal global::OfficeIMO.OfficeAlignment CaptionAlignSnapshot => _captionAlign;
    internal global::OfficeIMO.OfficeColor PlaceholderColorSnapshot => _placeholderColor ?? global::OfficeIMO.OfficeColor.FromRgb(100, 116, 139);

    internal static MarkdownPdfFigureStyle Plain() => new MarkdownPdfFigureStyle {
        ImageStyle = CreateDefaultImageStyle(),
        DrawingStyle = CreateDefaultDrawingStyle(),
        CaptionColor = global::OfficeIMO.OfficeColor.FromRgb(71, 85, 105),
        PlaceholderColor = global::OfficeIMO.OfficeColor.FromRgb(100, 116, 139),
        CaptionFontSize = global::OfficeIMO.OfficeLength.Points(9D),
        CaptionAlignment = global::OfficeIMO.OfficeAlignment.Center
    };

    internal static MarkdownPdfFigureStyle Framed(
        global::OfficeIMO.OfficeColor background,
        global::OfficeIMO.OfficeColor border,
        global::OfficeIMO.OfficeColor caption,
        global::OfficeIMO.OfficeColor placeholder,
        double borderWidth = 0.5D) => new MarkdownPdfFigureStyle {
            PdfPanelStyle = new PdfCore.PdfPanelStyle {
                Background = background,
                BorderColor = border,
                BorderWidth = global::OfficeIMO.OfficeLength.Points(borderWidth),
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8)),
                SpacingBefore = global::OfficeIMO.OfficeLength.Points(5),
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(10),
                KeepTogether = true
            },
            ImageStyle = CreateDefaultImageStyle(),
            DrawingStyle = CreateDefaultDrawingStyle(),
            CaptionColor = caption,
            PlaceholderColor = placeholder,
            CaptionFontSize = global::OfficeIMO.OfficeLength.Points(9D),
            CaptionAlignment = global::OfficeIMO.OfficeAlignment.Center
        };

    private static PdfCore.PdfImageStyle CreateDefaultImageStyle() => new PdfCore.PdfImageStyle {
        Alignment = global::OfficeIMO.OfficeAlignment.Center,
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(2),
        SpacingAfter = global::OfficeIMO.OfficeLength.Points(4),
        ScaleDownToFit = true,
        KeepWithNext = true
    };

    private static PdfCore.PdfDrawingStyle CreateDefaultDrawingStyle() => new PdfCore.PdfDrawingStyle {
        Alignment = global::OfficeIMO.OfficeAlignment.Center,
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(2),
        SpacingAfter = global::OfficeIMO.OfficeLength.Points(4),
        KeepWithNext = true
    };

    private static global::OfficeIMO.OfficeLength? ValidateOptionalPositive(global::OfficeIMO.OfficeLength? value, string propertyName) {
        if (value.HasValue && value.Value <= global::OfficeIMO.OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(propertyName, "Markdown PDF figure style sizes must be positive finite values.");
        }

        return value;
    }
}
