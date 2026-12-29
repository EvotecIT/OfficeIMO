namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    /// <summary>
    /// The page margins before headers and footers took their room from the body frame. Objects
    /// anchored to the margin are placed against these, as Word places them.
    /// </summary>
    internal OfficeInsets? PageMarginsBeforeRunningContent { get; private set; }

    // Geometry-only views live inside one serialization. Borrow its immutable assets and
    // generation font programs so story glyph usage reaches the page's font subset/CMap.
    // Public Clone remains an independent deep snapshot.
    internal PdfCreateOptions CreateRunningContentFrame(double top, double bottom) {
        _embeddedFontPrograms ??= new Dictionary<PdfStandardFont, PdfTrueTypeFontProgram>();
        _embeddedOpenTypeCffFontPrograms ??= new Dictionary<PdfStandardFont, PdfOpenTypeCffFontProgram>();
        _namedFontPrograms ??= new Dictionary<PdfNamedFontFace, PdfTrueTypeFontProgram>();
        _namedOpenTypeCffFontPrograms ??= new Dictionary<PdfNamedFontFace, PdfOpenTypeCffFontProgram>();
        _namedFontProgramFailures ??= new HashSet<PdfNamedFontFace>();
        _embeddedFontProgramFailures ??= new HashSet<PdfStandardFont>();
        var frame = (PdfCreateOptions)MemberwiseClone();
        frame.PageMarginsBeforeRunningContent ??= Margins;
        frame.MarginTop = global::OfficeIMO.OfficeLength.Points(top);
        frame.MarginBottom = global::OfficeIMO.OfficeLength.Points(bottom);
        // A story frame keeps the page's header and footer distances where its own
        // margins leave room for them, and limits them to those margins otherwise.
        if (frame.HeaderOffsetY.ToPoints() > top) frame.HeaderOffsetY = global::OfficeIMO.OfficeLength.Points(Math.Max(0D, top));
        if (frame.FooterOffsetY.ToPoints() > bottom) frame.FooterOffsetY = global::OfficeIMO.OfficeLength.Points(Math.Max(0D, bottom));
        return frame;
    }

    internal bool HasAnyRunningContent => HeaderContent != null || FirstPageHeaderContent != null || EvenPageHeaderContent != null ||
        FooterContent != null || FirstPageFooterContent != null || EvenPageFooterContent != null;
    internal PdfRunningContent? HeaderContent { get; private set; }
    internal PdfRunningContent? FirstPageHeaderContent { get; private set; }
    internal PdfRunningContent? EvenPageHeaderContent { get; private set; }
    internal PdfRunningContent? FooterContent { get; private set; }
    internal PdfRunningContent? FirstPageFooterContent { get; private set; }
    internal PdfRunningContent? EvenPageFooterContent { get; private set; }

    internal void ClearStructuredRunningContent() {
        HeaderContent = null;
        FirstPageHeaderContent = null;
        EvenPageHeaderContent = null;
        FooterContent = null;
        FirstPageFooterContent = null;
        EvenPageFooterContent = null;
    }

    internal PdfRunningContent? GetRunningContentForPage(int variantPageNumber, bool isHeader) {
        if (variantPageNumber == 1 && DifferentFirstPageHeaderFooter)
            return isHeader ? FirstPageHeaderContent : FirstPageFooterContent;
        if (IsEvenPageVariant(variantPageNumber))
            return isHeader ? EvenPageHeaderContent : EvenPageFooterContent;
        return isHeader ? HeaderContent : FooterContent;
    }

    internal void SetRunningContent(PdfRunningContent? content, bool isHeader, PdfRunningContentVariant variant) {
        if (variant == PdfRunningContentVariant.FirstPage) {
            if (content != null) DifferentFirstPageHeaderFooter = true;
            if (isHeader) FirstPageHeaderContent = content;
            else FirstPageFooterContent = content;
        } else if (variant == PdfRunningContentVariant.EvenPages) {
            if (content != null) DifferentOddAndEvenPagesHeaderFooter = true;
            if (isHeader) EvenPageHeaderContent = content;
            else EvenPageFooterContent = content;
        } else {
            if (isHeader) HeaderContent = content;
            else FooterContent = content;
        }
    }

    internal void AllowRunningContentTextFallback(bool isHeader) {
        if (isHeader) {
            HeaderContent = HeaderContent?.WithTextFallback();
            FirstPageHeaderContent = FirstPageHeaderContent?.WithTextFallback();
            EvenPageHeaderContent = EvenPageHeaderContent?.WithTextFallback();
        } else {
            FooterContent = FooterContent?.WithTextFallback();
            FirstPageFooterContent = FirstPageFooterContent?.WithTextFallback();
            EvenPageFooterContent = EvenPageFooterContent?.WithTextFallback();
        }
    }

    /// <summary>Keeps the body at its margin on every page, whatever the height of the header or footer.</summary>
    internal void OverlapBodyWithRunningContent(bool isHeader) {
        if (isHeader) {
            HeaderContent = HeaderContent?.WithBodyOverlap();
            FirstPageHeaderContent = FirstPageHeaderContent?.WithBodyOverlap();
            EvenPageHeaderContent = EvenPageHeaderContent?.WithBodyOverlap();
        } else {
            FooterContent = FooterContent?.WithBodyOverlap();
            FirstPageFooterContent = FirstPageFooterContent?.WithBodyOverlap();
            EvenPageFooterContent = EvenPageFooterContent?.WithBodyOverlap();
        }
    }

    internal void ReserveEmptyRunningContentDistance(bool isHeader, PdfRunningContentVariant variant) {
        PdfRunningContent? content = variant == PdfRunningContentVariant.FirstPage
            ? isHeader ? FirstPageHeaderContent : FirstPageFooterContent
            : variant == PdfRunningContentVariant.EvenPages
                ? isHeader ? EvenPageHeaderContent : EvenPageFooterContent
                : isHeader ? HeaderContent : FooterContent;
        SetRunningContent(content?.WithReservedEmptyDistance(), isHeader, variant);
    }

    internal void ClearRunningContentForPage(int variantPageNumber, bool isHeader) {
        PdfRunningContentVariant variant = variantPageNumber == 1 && DifferentFirstPageHeaderFooter
            ? PdfRunningContentVariant.FirstPage
            : IsEvenPageVariant(variantPageNumber) ? PdfRunningContentVariant.EvenPages : PdfRunningContentVariant.Default;
        SetRunningContent(null, isHeader, variant);
    }

    internal void RetainRunningContentTextProjection(bool isHeader, PdfRunningContentVariant variant) {
        PdfRunningContent? content = variant == PdfRunningContentVariant.FirstPage
            ? isHeader ? FirstPageHeaderContent : FirstPageFooterContent
            : variant == PdfRunningContentVariant.EvenPages
                ? isHeader ? EvenPageHeaderContent : EvenPageFooterContent
                : isHeader ? HeaderContent : FooterContent;
        SetRunningContent(content?.WithTextProjection(), isHeader, variant);
    }
}
