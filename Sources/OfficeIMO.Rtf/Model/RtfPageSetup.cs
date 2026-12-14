namespace OfficeIMO.Rtf;

/// <summary>
/// Page size and margin settings for an RTF document.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfPageSetup {
    /// <summary>Paper width.</summary>
    public OfficeLength? PaperWidth { get; set; }

    /// <summary>Paper height.</summary>
    public OfficeLength? PaperHeight { get; set; }

    /// <summary>Printer paper size code represented by <c>\psz</c>.</summary>
    public int? PrinterPaperSize { get; set; }

    /// <summary>Printer bin source for the first page represented by <c>\binfsxn</c>.</summary>
    public int? FirstPagePaperSource { get; set; }

    /// <summary>Printer bin source for subsequent pages represented by <c>\binsxn</c>.</summary>
    public int? OtherPagesPaperSource { get; set; }

    /// <summary>Left margin.</summary>
    public OfficeLength? MarginLeft { get; set; }

    /// <summary>Right margin.</summary>
    public OfficeLength? MarginRight { get; set; }

    /// <summary>Top margin.</summary>
    public OfficeLength? MarginTop { get; set; }

    /// <summary>Bottom margin.</summary>
    public OfficeLength? MarginBottom { get; set; }

    /// <summary>Gutter width.</summary>
    public OfficeLength? GutterWidth { get; set; }

    /// <summary>Header distance from the top edge of the page.</summary>
    public OfficeLength? HeaderDistance { get; set; }

    /// <summary>Footer distance from the bottom edge of the page.</summary>
    public OfficeLength? FooterDistance { get; set; }

    /// <summary>Beginning page number.</summary>
    public int? PageNumberStart { get; set; }

    /// <summary>Whether page numbering restarts in this page setup. <c>false</c> represents continuous numbering.</summary>
    public bool? PageNumberRestart { get; set; }

    /// <summary>Horizontal page-number position from the right margin.</summary>
    public OfficeLength? PageNumberPositionX { get; set; }

    /// <summary>Vertical page-number position from the top margin.</summary>
    public OfficeLength? PageNumberPositionY { get; set; }

    /// <summary>Page-number display format.</summary>
    public RtfPageNumberFormat? PageNumberFormat { get; set; }

    /// <summary>Page border settings.</summary>
    public RtfPageBorders PageBorders { get; private set; } = new RtfPageBorders();

    /// <summary>Whether the document declares landscape orientation.</summary>
    public bool Landscape { get => DirectLandscape ?? false; set => DirectLandscape = value; }

    /// <summary>Authored orientation. Null inherits the document's orientation; false explicitly selects portrait.</summary>
    public bool? DirectLandscape { get; set; }

    /// <summary>Whether first-page header/footer variants are enabled, represented by <c>\titlepg</c>.</summary>
    public bool DifferentFirstPageHeaderFooter { get => DirectDifferentFirstPageHeaderFooter ?? false; set => DirectDifferentFirstPageHeaderFooter = value; }

    /// <summary>Authored first-page header/footer setting. Null inherits the document setting.</summary>
    public bool? DirectDifferentFirstPageHeaderFooter { get; set; }

    /// <summary>Whether the gutter should be positioned on the right side.</summary>
    public bool RtlGutter { get => DirectRtlGutter ?? false; set => DirectRtlGutter = value; }

    /// <summary>Authored gutter direction. Null inherits the document setting.</summary>
    public bool? DirectRtlGutter { get; set; }

    /// <summary>Sets paper size.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetPaperSize(OfficeLength width, OfficeLength height) {
        if (width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width), "Paper width must be greater than zero.");
        if (height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height), "Paper height must be greater than zero.");
        PaperWidth = width;
        PaperHeight = height;
        return this;
    }

    /// <summary>Sets printer-specific paper metadata.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetPrinterPaper(int? paperSize = null, int? firstPageSource = null, int? otherPagesSource = null) {
        ValidateNonNegative(paperSize, nameof(paperSize));
        ValidateNonNegative(firstPageSource, nameof(firstPageSource));
        ValidateNonNegative(otherPagesSource, nameof(otherPagesSource));
        PrinterPaperSize = paperSize;
        FirstPagePaperSource = firstPageSource;
        OtherPagesPaperSource = otherPagesSource;
        return this;
    }

    /// <summary>Sets gutter width.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetGutter(OfficeLength? gutterWidth = null, bool rtlGutter = false) {
        ValidateNonNegative(gutterWidth, nameof(gutterWidth));
        GutterWidth = gutterWidth;
        RtlGutter = rtlGutter;
        return this;
    }

    /// <summary>Sets header and footer distances from the page edges.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetHeaderFooterDistance(OfficeLength? headerDistance = null, OfficeLength? footerDistance = null) {
        ValidateNonNegative(headerDistance, nameof(headerDistance));
        ValidateNonNegative(footerDistance, nameof(footerDistance));
        HeaderDistance = headerDistance;
        FooterDistance = footerDistance;
        return this;
    }

    /// <summary>Sets page numbering controls.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetPageNumbering(
        int? start = null,
        bool? restart = null,
        RtfPageNumberFormat? format = null,
        OfficeLength? positionX = null,
        OfficeLength? positionY = null) {
        ValidatePositive(start, nameof(start));
        ValidateNonNegative(positionX, nameof(positionX));
        ValidateNonNegative(positionY, nameof(positionY));
        PageNumberStart = start;
        PageNumberRestart = restart;
        PageNumberFormat = format;
        PageNumberPositionX = positionX;
        PageNumberPositionY = positionY;
        return this;
    }

    /// <summary>Sets document margins.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetMargins(OfficeLength? left = null, OfficeLength? right = null, OfficeLength? top = null, OfficeLength? bottom = null) {
        ValidateNonNegative(left, nameof(left));
        ValidateNonNegative(right, nameof(right));
        ValidateNonNegative(top, nameof(top));
        ValidateNonNegative(bottom, nameof(bottom));
        MarginLeft = left;
        MarginRight = right;
        MarginTop = top;
        MarginBottom = bottom;
        return this;
    }

    /// <summary>Sets whether landscape orientation should be emitted.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetLandscape(bool landscape = true) {
        Landscape = landscape;
        return this;
    }

    /// <summary>Sets whether first-page header/footer variants should be enabled.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfPageSetup SetDifferentFirstPageHeaderFooter(bool enabled = true) {
        DifferentFirstPageHeaderFooter = enabled;
        return this;
    }

    internal bool HasAnyValue =>
        PaperWidthTwips.HasValue ||
        PaperHeightTwips.HasValue ||
        PrinterPaperSize.HasValue ||
        FirstPagePaperSource.HasValue ||
        OtherPagesPaperSource.HasValue ||
        MarginLeftTwips.HasValue ||
        MarginRightTwips.HasValue ||
        MarginTopTwips.HasValue ||
        MarginBottomTwips.HasValue ||
        GutterWidthTwips.HasValue ||
        HeaderDistanceTwips.HasValue ||
        FooterDistanceTwips.HasValue ||
        PageNumberStart.HasValue ||
        PageNumberRestart.HasValue ||
        PageNumberPositionXTwips.HasValue ||
        PageNumberPositionYTwips.HasValue ||
        PageNumberFormat.HasValue ||
        PageBorders.HasAnyValue ||
        DirectLandscape.HasValue ||
        DirectDifferentFirstPageHeaderFooter.HasValue ||
        DirectRtlGutter.HasValue;

    internal void Clear() {
        PaperWidthTwips = null;
        PaperHeightTwips = null;
        PrinterPaperSize = null;
        FirstPagePaperSource = null;
        OtherPagesPaperSource = null;
        MarginLeftTwips = null;
        MarginRightTwips = null;
        MarginTopTwips = null;
        MarginBottomTwips = null;
        GutterWidthTwips = null;
        HeaderDistanceTwips = null;
        FooterDistanceTwips = null;
        PageNumberStart = null;
        PageNumberRestart = null;
        PageNumberPositionXTwips = null;
        PageNumberPositionYTwips = null;
        PageNumberFormat = null;
        PageBorders.Clear();
        DirectLandscape = null;
        DirectDifferentFirstPageHeaderFooter = null;
        DirectRtlGutter = null;
    }

    private static void ValidateNonNegative(OfficeLength? value, string parameterName) {
        if (value.HasValue && (value.Value < OfficeLength.Zero || value.Value.ToTwips() > int.MaxValue)) {
            throw new ArgumentOutOfRangeException(parameterName, "Page setup value must be non-negative and fit RTF's range.");
        }
    }

    private static void ValidateNonNegative(int? value, string parameterName) {
        if (value.HasValue && value.Value < 0) {
            throw new ArgumentOutOfRangeException(parameterName, "Margin cannot be negative.");
        }
    }

    private static void ValidatePositive(int? value, string parameterName) {
        if (value.HasValue && value.Value <= 0) {
            throw new ArgumentOutOfRangeException(parameterName, "Page number start must be greater than zero.");
        }
    }
}
