using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Configures a visual and semantic envelope around a sequence of PDF flow content.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfElementBuilder {
    private readonly PdfDocument _document;
    private PdfPanelStyle _style = CreatePlainStyle();
    private System.Action<PdfContentBuilder>? _content;
    private PdfSemanticRole? _semanticRole;
    private string? _altText;
    private bool _hasLayoutDecoration;
    private double _rotation;
    private double _scale = 1D;
    private double? _minimumFitScale;
    private OfficeTextDirection? _contentDirection;

    internal PdfElementBuilder(PdfDocument document) {
        _document = document;
    }

    internal static PdfPanelStyle CreatePlainStyle() => new PdfPanelStyle {
        BorderWidth = global::OfficeIMO.OfficeLength.Points(0D),
        Padding = default,
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D),
        SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
    };

    /// <summary>Applies a reusable visual style. The style is copied when assigned.</summary>
    public PdfElementBuilder Style(PdfPanelStyle style) {
        Guard.NotNull(style, nameof(style));
        _style = style.Clone();
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Sets the content rendered inside this element.</summary>
    public PdfElementBuilder Content(System.Action<PdfContentBuilder> build) {
        Guard.NotNull(build, nameof(build));
        if (_content != null) {
            throw new System.InvalidOperationException("PDF element content can be configured only once.");
        }

        _content = build;
        return this;
    }

    /// <summary>Sets the element background fill.</summary>
    public PdfElementBuilder Background(global::OfficeIMO.OfficeColor color) {
        _style.Background = color;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Sets a uniform border around the element.</summary>
    public PdfElementBuilder Border(global::OfficeIMO.OfficeColor color, global::OfficeIMO.OfficeLength? width = null) {
        _style.BorderColor = color;
        _style.BorderWidth = (width ?? global::OfficeIMO.OfficeLength.Points(1D));
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Sets the padding between the element border and its content, per side. Use <see cref="global::OfficeIMO.OfficeInsets.Uniform(global::OfficeIMO.OfficeLength)"/> for equal padding.</summary>
    public PdfElementBuilder Padding(global::OfficeIMO.OfficeInsets padding) {
        _style.Padding = padding;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Constrains the element to a maximum width, in points.</summary>
    public PdfElementBuilder MaxWidth(global::OfficeIMO.OfficeLength value) {
        _style.MaxWidth = value;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Aligns a constrained element within the available content width.</summary>
    public PdfElementBuilder Alignment(OfficeAlignment alignment) {
        _style.Alignment = alignment;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Sets the outer vertical spacing before and after the element, in points.</summary>
    public PdfElementBuilder Spacing(global::OfficeIMO.OfficeLength before = default, global::OfficeIMO.OfficeLength after = default) {
        _style.SpacingBefore = before;
        _style.SpacingAfter = after;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Controls whether the entire decorated element must remain on one page.</summary>
    public PdfElementBuilder KeepTogether(bool value = true) {
        _style.KeepTogether = value;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>Controls whether this element should stay with the next flow block.</summary>
    public PdfElementBuilder KeepWithNext(bool value = true) {
        _style.KeepWithNext = value;
        _hasLayoutDecoration = true;
        return this;
    }

    /// <summary>
    /// Rotates the element clockwise by any angle. The rotated element takes the space of its bounding box and is never split between pages.
    /// Text takes its own width up to the available space; set <see cref="MaxWidth"/> to choose where it wraps.
    /// </summary>
    public PdfElementBuilder Rotate(double degrees) {
        if (double.IsNaN(degrees) || double.IsInfinity(degrees))
            throw new System.ArgumentOutOfRangeException(nameof(degrees), "The rotation must be a finite angle.");
        _rotation = degrees % 360D;
        if (_rotation < 0D) _rotation += 360D;
        return this;
    }

    /// <summary>
    /// Scales the element, including its text, images, borders and links. The content is laid out in the space that fills the available width after scaling,
    /// and the scaled element is never split between pages.
    /// </summary>
    public PdfElementBuilder Scale(double factor) {
        Guard.Positive(factor, nameof(factor));
        _scale = factor;
        return this;
    }

    /// <summary>
    /// Shrinks the element until it fits the space left on the page or in the column. When it would have to become smaller than
    /// <paramref name="minimumScale"/>, it moves to the next page; content that is still too large there is reported as an error.
    /// </summary>
    public PdfElementBuilder ShrinkToFit(double minimumScale = 0.5D) {
        if (!(minimumScale > 0D && minimumScale <= 1D))
            throw new System.ArgumentOutOfRangeException(nameof(minimumScale), "The minimum scale must be greater than 0 and at most 1.");
        _minimumFitScale = minimumScale;
        return this;
    }

    /// <summary>
    /// Sets the direction the content inside this element is laid out in, instead of <see cref="PdfCreateOptions.ContentDirection"/>.
    /// The element itself keeps its place in the surrounding content.
    /// </summary>
    public PdfElementBuilder ContentDirection(OfficeTextDirection direction) {
        _contentDirection = PdfCreateOptions.ValidateContentDirection(direction, nameof(direction));
        return this;
    }

    /// <summary>Assigns an explicit tagged-PDF semantic role to the element.</summary>
    public PdfElementBuilder Semantic(PdfSemanticRole role, string? altText = null) {
        _semanticRole = role;
        _altText = altText;
        return this;
    }

    internal void Commit() {
        if (_content == null) {
            throw new System.InvalidOperationException("PDF element content must be configured with Content(...).");
        }

        _document.AddElement(_content, _hasLayoutDecoration ? _style : null, _semanticRole, _altText,
            _rotation, _scale, _minimumFitScale, _contentDirection);
    }
}
