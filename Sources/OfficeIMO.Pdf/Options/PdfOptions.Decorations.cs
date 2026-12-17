namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private OfficeColor? _backgroundColor;
    private bool _hasExplicitBackgroundColor;
    /// <summary>Page background for new composition. An explicit null keeps the page transparent.</summary>
    public global::OfficeIMO.OfficeColor? BackgroundColor {
        get => _hasExplicitBackgroundColor ? _backgroundColor : _useOfficeThemeDefaults
            ? PdfTheme.Resolve(EffectiveTheme.Palette.Background, EffectiveTheme) : (OfficeColor?)null;
        set { _backgroundColor = value; _hasExplicitBackgroundColor = true; }
    }
    /// <summary>
    /// Optional text or image watermark drawn centered behind the content of every page.
    /// First-page and even-page watermarks replace it on those pages when page variants are enabled.
    /// </summary>
    public PdfWatermarkOptions? Watermark {
        get => _watermark?.Clone();
        set {
            SetWatermark(value, nameof(Watermark), out _watermark, out _textWatermark, out _imageWatermark);
        }
    }
    /// <summary>Optional first-page watermark drawn behind page content when first-page variants are enabled.</summary>
    public PdfWatermarkOptions? FirstPageWatermark {
        get => _firstPageWatermark?.Clone();
        set {
            SetWatermark(value, nameof(FirstPageWatermark), out _firstPageWatermark, out _firstPageTextWatermark, out _firstPageImageWatermark);
            // A variant replaces the inherited watermark whichever kind each one is.
            _suppressFirstPageTextWatermark = _firstPageWatermark is not null && _firstPageTextWatermark is null;
            _suppressFirstPageImageWatermark = _firstPageWatermark is not null && _firstPageImageWatermark is null;
        }
    }
    /// <summary>Optional even-page watermark drawn behind page content when odd/even variants are enabled.</summary>
    public PdfWatermarkOptions? EvenPageWatermark {
        get => _evenPageWatermark?.Clone();
        set {
            SetWatermark(value, nameof(EvenPageWatermark), out _evenPageWatermark, out _evenPageTextWatermark, out _evenPageImageWatermark);
            _suppressEvenPageTextWatermark = _evenPageWatermark is not null && _evenPageTextWatermark is null;
            _suppressEvenPageImageWatermark = _evenPageWatermark is not null && _evenPageImageWatermark is null;
        }
    }
    private static void SetWatermark(PdfWatermarkOptions? value, string name, out PdfWatermarkOptions? options,
        out PdfTextWatermark? text, out PdfImageWatermark? image) {
        PdfWatermarkOptions? snapshot = value?.Clone();
        snapshot?.ValidateForComposition(name);
        // Prepare both forms before the caller's fields change, so a rejected image keeps the previous watermark.
        PdfTextWatermark? preparedText = snapshot?.ToTextWatermark();
        PdfImageWatermark? preparedImage = snapshot?.ToImageWatermark();
        options = snapshot;
        text = preparedText;
        image = preparedImage;
    }
    internal PdfTextWatermark? TextWatermarkSnapshot => _textWatermark?.Clone();
    internal PdfTextWatermark? FirstPageTextWatermarkSnapshot => _firstPageTextWatermark?.Clone();
    internal PdfTextWatermark? EvenPageTextWatermarkSnapshot => _evenPageTextWatermark?.Clone();
    internal PdfTextWatermark? GetTextWatermarkForPage(int pageNumber, int? visiblePageNumber = null) {
        if (pageNumber == 1 && (_firstPageTextWatermark != null || _suppressFirstPageTextWatermark)) {
            return _suppressFirstPageTextWatermark
                ? null
                : _firstPageTextWatermark?.Clone();
        }

        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            if (_suppressFirstPageTextWatermark) {
                return null;
            }

            return (_firstPageTextWatermark ?? _textWatermark)?.Clone();
        }

        int parityPageNumber = UsePageNumberParityForHeaderFooter ? visiblePageNumber ?? pageNumber : pageNumber;
        if (parityPageNumber > 0 && parityPageNumber % 2 == 0 && (_evenPageTextWatermark != null || _suppressEvenPageTextWatermark)) {
            return _suppressEvenPageTextWatermark
                ? null
                : _evenPageTextWatermark?.Clone();
        }

        if (DifferentOddAndEvenPagesHeaderFooter && parityPageNumber > 0 && parityPageNumber % 2 == 0) {
            if (_suppressEvenPageTextWatermark) {
                return null;
            }

            return (_evenPageTextWatermark ?? _textWatermark)?.Clone();
        }

        return _textWatermark?.Clone();
    }
    internal PdfImageWatermark? ImageWatermarkSnapshot => _imageWatermark?.Clone();
    internal PdfImageWatermark? GetImageWatermarkForPage(int pageNumber, int? visiblePageNumber = null) {
        if (pageNumber == 1 && (_firstPageImageWatermark != null || _suppressFirstPageImageWatermark)) {
            return _suppressFirstPageImageWatermark
                ? null
                : _firstPageImageWatermark?.Clone();
        }

        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            if (_suppressFirstPageImageWatermark) {
                return null;
            }

            return (_firstPageImageWatermark ?? _imageWatermark)?.Clone();
        }

        int parityPageNumber = UsePageNumberParityForHeaderFooter ? visiblePageNumber ?? pageNumber : pageNumber;
        if (parityPageNumber > 0 && parityPageNumber % 2 == 0 && (_evenPageImageWatermark != null || _suppressEvenPageImageWatermark)) {
            return _suppressEvenPageImageWatermark
                ? null
                : _evenPageImageWatermark?.Clone();
        }

        if (DifferentOddAndEvenPagesHeaderFooter && parityPageNumber > 0 && parityPageNumber % 2 == 0) {
            if (_suppressEvenPageImageWatermark) {
                return null;
            }

            return (_evenPageImageWatermark ?? _imageWatermark)?.Clone();
        }

        return _imageWatermark?.Clone();
    }
    internal void SuppressFirstPageWatermark() {
        _firstPageWatermark = null;
        _firstPageTextWatermark = null;
        _firstPageImageWatermark = null;
        _suppressFirstPageTextWatermark = true;
        _suppressFirstPageImageWatermark = true;
    }

    internal void SuppressEvenPageWatermark() {
        _evenPageWatermark = null;
        _evenPageTextWatermark = null;
        _evenPageImageWatermark = null;
        _suppressEvenPageTextWatermark = true;
        _suppressEvenPageImageWatermark = true;
    }
    /// <summary>Optional reusable page border rendered as a page decoration.</summary>
    public PdfPageBorder? PageBorder {
        get => _pageBorder?.Clone();
        set => _pageBorder = value?.Clone();
    }
    internal PdfPageBorder? PageBorderSnapshot => _pageBorder?.Clone();
    /// <summary>Optional reusable page background image rendered behind all page content.</summary>
    [PowerForge.Fluent.NoFluent]
    public PdfPageBackgroundImage? PageBackgroundImage {
        get => _pageBackgroundImage?.Clone();
        set => _pageBackgroundImage = value?.Clone();
    }

    [PowerForge.Fluent.FluentMutator]
    internal void SetPageBackgroundImage(PdfPageBackgroundImage? value) => PageBackgroundImage = value;

    internal PdfPageBackgroundImage? PageBackgroundImageSnapshot => _pageBackgroundImage?.Clone();
    /// <summary>Optional reusable page background shapes rendered behind all page content.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfPageBackgroundShape>? PageBackgroundShapes {
        get => ClonePageBackgroundShapes(_pageBackgroundShapes);
        set => _pageBackgroundShapes = ClonePageBackgroundShapes(value);
    }
    internal System.Collections.Generic.IReadOnlyList<PdfPageBackgroundShape> PageBackgroundShapeSnapshots =>
        (System.Collections.Generic.IReadOnlyList<PdfPageBackgroundShape>?)ClonePageBackgroundShapes(_pageBackgroundShapes) ?? System.Array.Empty<PdfPageBackgroundShape>();
    internal void AddPageBackgroundShape(PdfPageBackgroundShape shape) {
        Guard.NotNull(shape, nameof(shape));
        (_pageBackgroundShapes ??= new System.Collections.Generic.List<PdfPageBackgroundShape>()).Add(shape.Clone());
    }

    internal void ClearPageBackgroundShapes() {
        _pageBackgroundShapes = null;
    }

}
