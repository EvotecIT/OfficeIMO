namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    /// <summary>Uses visible page-number parity for odd/even headers, footers and watermarks. First-page variants still refer to the first physical page of each section. The default uses section-relative page parity.</summary>
    internal bool UsePageNumberParityForHeaderFooter { get; set; }

    internal int GetHeaderFooterVariantPageNumber(int sectionPageNumber, int visiblePageNumber) {
        if (!UsePageNumberParityForHeaderFooter || (sectionPageNumber == 1 && DifferentFirstPageHeaderFooter)) {
            return sectionPageNumber;
        }
        return visiblePageNumber % 2 == 0 ? 2 : 3;
    }

    /// <summary>When true, renders header text using <see cref="HeaderFormat"/>.</summary>
    internal bool ShowHeader { get; set; }
    /// <summary>Header text format, supports {page} and {pages}. Default: empty.</summary>
    internal string HeaderFormat { get; set; } = string.Empty;
    /// <summary>When true, page 1 uses first-page header/footer content instead of the running header/footer.</summary>
    internal bool DifferentFirstPageHeaderFooter { get; set; }
    /// <summary>Header text format used on page 1 when <see cref="DifferentFirstPageHeaderFooter"/> is true. Supports {page} and {pages}.</summary>
    internal string FirstPageHeaderFormat { get; set; } = string.Empty;
    /// <summary>When true, even-numbered pages use even-page header/footer content instead of the running odd-page content.</summary>
    internal bool DifferentOddAndEvenPagesHeaderFooter { get; set; }
    /// <summary>Header text format used on even-numbered pages when <see cref="DifferentOddAndEvenPagesHeaderFooter"/> is true. Supports {page} and {pages}.</summary>
    internal string EvenPageHeaderFormat { get; set; } = string.Empty;
    /// <summary>Header font.</summary>
    internal PdfStandardFont HeaderFont {
        get => _headerFont;
        set {
            Guard.StandardFont(value, nameof(HeaderFont), "PDF header font must be one of the supported standard PDF fonts.");
            _headerFont = value;
            _hasExplicitHeaderFont = true;
            MarkFontConfigurationAssigned();
        }
    }
    /// <summary>Gets whether the header font slot was explicitly supplied by the caller or a theme.</summary>
    internal bool HasExplicitHeaderFont => _hasExplicitHeaderFont;
    /// <summary>Optional registered named font family used for header text. When null, <see cref="HeaderFont"/> is used.</summary>
    internal string? HeaderFontFamily {
        get => _headerFontFamily;
        set {
            if (value != null) {
                Guard.NotNullOrWhiteSpace(value, nameof(HeaderFontFamily));
            }

            _headerFontFamily = value?.Trim();
            MarkFontConfigurationAssigned();
        }
    }
    /// <summary>Header font size.</summary>
    internal OfficeLength HeaderFontSize {
        get => _headerFontSize;
        set {
            _headerFontSize = value;
            MarkFontConfigurationAssigned();
        }
    }
    /// <summary>Header text color. When null, the current PDF fill color is preserved.</summary>
    internal global::OfficeIMO.OfficeColor? HeaderTextColor { get; set; }
    /// <summary>Header alignment.</summary>
    internal OfficeAlignment HeaderAlign {
        get => _headerAlign;
        set {
            value = Guard.LeftCenterRightAlign(value, nameof(HeaderAlign), "PDF header");
            _headerAlign = value;
        }
    }
    /// <summary>Header baseline Y offset above the top margin. Default 18 points.</summary>
    internal OfficeLength HeaderOffsetY { get; set; } = OfficeLength.Points(18);

    /// <summary>When true, renders page numbers in the footer using <see cref="FooterFormat"/>.</summary>
    internal bool ShowPageNumbers { get; set; } // default false
    /// <summary>Footer text format, supports {page} and {pages}. Default: "Page {page} of {pages}".</summary>
    internal string FooterFormat { get; set; } = "Page {page} of {pages}";
    /// <summary>Footer text format used on page 1 when <see cref="DifferentFirstPageHeaderFooter"/> is true. Supports {page} and {pages}.</summary>
    internal string FirstPageFooterFormat { get; set; } = string.Empty;
    /// <summary>Footer text format used on even-numbered pages when <see cref="DifferentOddAndEvenPagesHeaderFooter"/> is true. Supports {page} and {pages}.</summary>
    internal string EvenPageFooterFormat { get; set; } = string.Empty;
    /// <summary>Footer font.</summary>
    internal PdfStandardFont FooterFont {
        get => _footerFont;
        set {
            Guard.StandardFont(value, nameof(FooterFont), "PDF footer font must be one of the supported standard PDF fonts.");
            _footerFont = value;
            _hasExplicitFooterFont = true;
            MarkFontConfigurationAssigned();
        }
    }
    /// <summary>Gets whether the footer font slot was explicitly supplied by the caller or a theme.</summary>
    internal bool HasExplicitFooterFont => _hasExplicitFooterFont;
    /// <summary>Optional registered named font family used for footer text. When null, <see cref="FooterFont"/> is used.</summary>
    internal string? FooterFontFamily {
        get => _footerFontFamily;
        set {
            if (value != null) {
                Guard.NotNullOrWhiteSpace(value, nameof(FooterFontFamily));
            }

            _footerFontFamily = value?.Trim();
            MarkFontConfigurationAssigned();
        }
    }
    /// <summary>Footer font size.</summary>
    internal OfficeLength FooterFontSize {
        get => !_hasExplicitFooterFontSize && _useOfficeThemeDefaults ? EffectiveTheme.Footer.FontSize : _footerFontSize;
        set {
            _footerFontSize = value;
            _hasExplicitFooterFontSize = true;
            MarkFontConfigurationAssigned();
        }
    }
    /// <summary>Footer text color. When null, the current PDF fill color is preserved.</summary>
    internal global::OfficeIMO.OfficeColor? FooterTextColor { get; set; }
    /// <summary>Footer alignment.</summary>
    internal OfficeAlignment FooterAlign {
        get => _footerAlign;
        set {
            value = Guard.LeftCenterRightAlign(value, nameof(FooterAlign), "PDF footer");
            _footerAlign = value;
        }
    }
    /// <summary>Footer baseline Y position from bottom margin. Default 18 points.</summary>
    internal OfficeLength FooterOffsetY { get; set; } = OfficeLength.Points(18);

    /// <summary>First visible page number for this document or section flow. Default 1.</summary>
    public int PageNumberStart {
        get => _pageNumberStart;
        set {
            if (value < 1) {
                throw new System.ArgumentOutOfRangeException(nameof(PageNumberStart), "PDF page number start must be a positive value.");
            }

            _pageNumberStart = value;
            _hasExplicitPageNumberStart = true;
        }
    }
    internal bool HasExplicitPageNumberStart => _hasExplicitPageNumberStart;

    /// <summary>Starts at a number that a source document declares, which can be zero for an uncounted title page.</summary>
    internal void SetDocumentPageNumberStart(int start) {
        if (start < 0) throw new System.ArgumentOutOfRangeException(nameof(start), "A document's page number start must not be negative.");
        _pageNumberStart = start;
        _hasExplicitPageNumberStart = true;
    }

    /// <summary>Visible numbering style for generated page tokens. Default Arabic.</summary>
    public PdfPageNumberStyle PageNumberStyle {
        get => _pageNumberStyle;
        set {
            Guard.PageNumberStyle(value, nameof(PageNumberStyle));
            _pageNumberStyle = value;
        }
    }

    /// <summary>Advanced footer template segments. When set, overrides FooterFormat.</summary>
    internal System.Collections.Generic.List<PdfFooterSegment>? FooterSegments {
        get => _footerSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_footerSegments);
        set => _footerSegments = value is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(value);
    }

    /// <summary>Advanced page-1 footer template segments used when <see cref="DifferentFirstPageHeaderFooter"/> is true.</summary>
    internal System.Collections.Generic.List<PdfFooterSegment>? FirstPageFooterSegments {
        get => _firstPageFooterSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_firstPageFooterSegments);
        set => _firstPageFooterSegments = value is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(value);
    }

    /// <summary>Advanced even-page footer template segments used when <see cref="DifferentOddAndEvenPagesHeaderFooter"/> is true.</summary>
    internal System.Collections.Generic.List<PdfFooterSegment>? EvenPageFooterSegments {
        get => _evenPageFooterSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_evenPageFooterSegments);
        set => _evenPageFooterSegments = value is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(value);
    }
    internal bool HasHeaderContent => (ShowHeader && HeaderFormat != null && HeaderFormat.Length > 0) ||
        (_headerSegments != null && _headerSegments.Count > 0) ||
        HasHeaderZoneContent ||
        HasHeaderImageContent;
    internal bool HasFooterContent => ShowPageNumbers ||
        (_footerSegments != null && _footerSegments.Count > 0) ||
        HasFooterZoneContent ||
        HasFooterImageContent;
    internal bool HasHeaderZoneContent =>
        !string.IsNullOrEmpty(_headerLeftFormat) ||
        !string.IsNullOrEmpty(_headerCenterFormat) ||
        !string.IsNullOrEmpty(_headerRightFormat) ||
        (_headerZoneSegments?.HasContent ?? false);
    internal bool HasFirstPageHeaderZoneContent =>
        !string.IsNullOrEmpty(_firstPageHeaderLeftFormat) ||
        !string.IsNullOrEmpty(_firstPageHeaderCenterFormat) ||
        !string.IsNullOrEmpty(_firstPageHeaderRightFormat) ||
        (_firstPageHeaderZoneSegments?.HasContent ?? false);
    internal bool HasEvenPageHeaderZoneContent =>
        !string.IsNullOrEmpty(_evenPageHeaderLeftFormat) ||
        !string.IsNullOrEmpty(_evenPageHeaderCenterFormat) ||
        !string.IsNullOrEmpty(_evenPageHeaderRightFormat) ||
        (_evenPageHeaderZoneSegments?.HasContent ?? false);
    internal bool HasFooterZoneContent =>
        !string.IsNullOrEmpty(_footerLeftFormat) ||
        !string.IsNullOrEmpty(_footerCenterFormat) ||
        !string.IsNullOrEmpty(_footerRightFormat) ||
        (_footerZoneSegments?.HasContent ?? false);
    internal bool HasFirstPageFooterZoneContent =>
        !string.IsNullOrEmpty(_firstPageFooterLeftFormat) ||
        !string.IsNullOrEmpty(_firstPageFooterCenterFormat) ||
        !string.IsNullOrEmpty(_firstPageFooterRightFormat) ||
        (_firstPageFooterZoneSegments?.HasContent ?? false);
    internal bool HasEvenPageFooterZoneContent =>
        !string.IsNullOrEmpty(_evenPageFooterLeftFormat) ||
        !string.IsNullOrEmpty(_evenPageFooterCenterFormat) ||
        !string.IsNullOrEmpty(_evenPageFooterRightFormat) ||
        (_evenPageFooterZoneSegments?.HasContent ?? false);
    internal bool HasHeaderImageContent => _headerImages != null && _headerImages.Count > 0;
    internal bool HasFirstPageHeaderImageContent => _firstPageHeaderImages != null && _firstPageHeaderImages.Count > 0;
    internal bool HasEvenPageHeaderImageContent => _evenPageHeaderImages != null && _evenPageHeaderImages.Count > 0;
    internal bool HasFooterImageContent => _footerImages != null && _footerImages.Count > 0;
    internal bool HasFirstPageFooterImageContent => _firstPageFooterImages != null && _firstPageFooterImages.Count > 0;
    internal bool HasEvenPageFooterImageContent => _evenPageFooterImages != null && _evenPageFooterImages.Count > 0;
    internal bool HasHeaderContentForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: true) != null) return false;
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return (_showFirstPageHeader && FirstPageHeaderFormat != null && FirstPageHeaderFormat.Length > 0) ||
                (_firstPageHeaderSegments != null && _firstPageHeaderSegments.Count > 0) ||
                HasFirstPageHeaderZoneContent ||
                HasFirstPageHeaderImageContent;
        }

        if (IsEvenPageVariant(pageNumber)) {
            return (_showEvenPageHeader && EvenPageHeaderFormat != null && EvenPageHeaderFormat.Length > 0) ||
                (_evenPageHeaderSegments != null && _evenPageHeaderSegments.Count > 0) ||
                HasEvenPageHeaderZoneContent ||
                HasEvenPageHeaderImageContent;
        }

        return HasHeaderContent;
    }

    internal bool HasHeaderTextContentForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: true) is { RetainTextProjection: false }) return false;
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return (_showFirstPageHeader && FirstPageHeaderFormat != null && FirstPageHeaderFormat.Length > 0) ||
                (_firstPageHeaderSegments != null && _firstPageHeaderSegments.Count > 0) ||
                HasFirstPageHeaderZoneContent;
        }

        if (IsEvenPageVariant(pageNumber)) {
            return (_showEvenPageHeader && EvenPageHeaderFormat != null && EvenPageHeaderFormat.Length > 0) ||
                (_evenPageHeaderSegments != null && _evenPageHeaderSegments.Count > 0) ||
                HasEvenPageHeaderZoneContent;
        }

        return (ShowHeader && HeaderFormat != null && HeaderFormat.Length > 0) ||
            (_headerSegments != null && _headerSegments.Count > 0) ||
            HasHeaderZoneContent;
    }

    internal bool HasFooterContentForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: false) != null) return false;
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return (_showFirstPageFooter && FirstPageFooterFormat != null && FirstPageFooterFormat.Length > 0) ||
                (_firstPageFooterSegments != null && _firstPageFooterSegments.Count > 0) ||
                HasFirstPageFooterZoneContent ||
                HasFirstPageFooterImageContent;
        }

        if (IsEvenPageVariant(pageNumber)) {
            return (_showEvenPageFooter && EvenPageFooterFormat != null && EvenPageFooterFormat.Length > 0) ||
                (_evenPageFooterSegments != null && _evenPageFooterSegments.Count > 0) ||
                HasEvenPageFooterZoneContent ||
                HasEvenPageFooterImageContent;
        }

        return HasFooterContent;
    }

    internal bool HasFooterTextContentForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: false) is { RetainTextProjection: false }) return false;
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return (_showFirstPageFooter && FirstPageFooterFormat != null && FirstPageFooterFormat.Length > 0) ||
                (_firstPageFooterSegments != null && _firstPageFooterSegments.Count > 0) ||
                HasFirstPageFooterZoneContent;
        }

        if (IsEvenPageVariant(pageNumber)) {
            return (_showEvenPageFooter && EvenPageFooterFormat != null && EvenPageFooterFormat.Length > 0) ||
                (_evenPageFooterSegments != null && _evenPageFooterSegments.Count > 0) ||
                HasEvenPageFooterZoneContent;
        }

        return ShowPageNumbers ||
            (_footerSegments != null && _footerSegments.Count > 0) ||
            HasFooterZoneContent;
    }

    internal string GetHeaderFormatForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return FirstPageHeaderFormat;
        }

        return IsEvenPageVariant(pageNumber) ? EvenPageHeaderFormat : HeaderFormat;
    }

    internal System.Collections.Generic.IReadOnlyList<PdfFooterSegment>? GetHeaderSegmentsForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return _firstPageHeaderSegments;
        }

        return IsEvenPageVariant(pageNumber) ? _evenPageHeaderSegments : _headerSegments;
    }

    internal (string? Left, string? Center, string? Right) GetHeaderZonesForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return (_firstPageHeaderLeftFormat, _firstPageHeaderCenterFormat, _firstPageHeaderRightFormat);
        }

        if (IsEvenPageVariant(pageNumber)) {
            return (_evenPageHeaderLeftFormat, _evenPageHeaderCenterFormat, _evenPageHeaderRightFormat);
        }

        return (_headerLeftFormat, _headerCenterFormat, _headerRightFormat);
    }

    internal PdfPageTextZoneSegments? GetHeaderZoneSegmentsForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) return _firstPageHeaderZoneSegments;
        return IsEvenPageVariant(pageNumber) ? _evenPageHeaderZoneSegments : _headerZoneSegments;
    }

    internal System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> GetHeaderImagesForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: true) != null) return System.Array.Empty<PdfHeaderFooterImage>();
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return _firstPageHeaderImages != null ? _firstPageHeaderImages : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage>)System.Array.Empty<PdfHeaderFooterImage>();
        }

        if (IsEvenPageVariant(pageNumber)) {
            return _evenPageHeaderImages != null ? _evenPageHeaderImages : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage>)System.Array.Empty<PdfHeaderFooterImage>();
        }

        return _headerImages != null ? _headerImages : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage>)System.Array.Empty<PdfHeaderFooterImage>();
    }

    internal System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> GetHeaderShapesForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: true) != null) return System.Array.Empty<PdfHeaderFooterShape>();
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return _firstPageHeaderShapes != null ? _firstPageHeaderShapes : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape>)System.Array.Empty<PdfHeaderFooterShape>();
        }

        if (IsEvenPageVariant(pageNumber)) {
            return _evenPageHeaderShapes != null ? _evenPageHeaderShapes : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape>)System.Array.Empty<PdfHeaderFooterShape>();
        }

        return _headerShapes != null ? _headerShapes : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape>)System.Array.Empty<PdfHeaderFooterShape>();
    }

    internal string GetFooterFormatForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return FirstPageFooterFormat;
        }

        return IsEvenPageVariant(pageNumber) ? EvenPageFooterFormat : FooterFormat;
    }

    internal System.Collections.Generic.IReadOnlyList<PdfFooterSegment>? GetFooterSegmentsForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return _firstPageFooterSegments;
        }

        return IsEvenPageVariant(pageNumber) ? _evenPageFooterSegments : _footerSegments;
    }

    internal (string? Left, string? Center, string? Right) GetFooterZonesForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return (_firstPageFooterLeftFormat, _firstPageFooterCenterFormat, _firstPageFooterRightFormat);
        }

        if (IsEvenPageVariant(pageNumber)) {
            return (_evenPageFooterLeftFormat, _evenPageFooterCenterFormat, _evenPageFooterRightFormat);
        }

        return (_footerLeftFormat, _footerCenterFormat, _footerRightFormat);
    }

    internal PdfPageTextZoneSegments? GetFooterZoneSegmentsForPage(int pageNumber) {
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) return _firstPageFooterZoneSegments;
        return IsEvenPageVariant(pageNumber) ? _evenPageFooterZoneSegments : _footerZoneSegments;
    }

    internal System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> GetFooterImagesForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: false) != null) return System.Array.Empty<PdfHeaderFooterImage>();
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return _firstPageFooterImages != null ? _firstPageFooterImages : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage>)System.Array.Empty<PdfHeaderFooterImage>();
        }

        if (IsEvenPageVariant(pageNumber)) {
            return _evenPageFooterImages != null ? _evenPageFooterImages : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage>)System.Array.Empty<PdfHeaderFooterImage>();
        }

        return _footerImages != null ? _footerImages : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage>)System.Array.Empty<PdfHeaderFooterImage>();
    }

    internal System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> GetFooterShapesForPage(int pageNumber) {
        if (GetRunningContentForPage(pageNumber, isHeader: false) != null) return System.Array.Empty<PdfHeaderFooterShape>();
        if (pageNumber == 1 && DifferentFirstPageHeaderFooter) {
            return _firstPageFooterShapes != null ? _firstPageFooterShapes : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape>)System.Array.Empty<PdfHeaderFooterShape>();
        }

        if (IsEvenPageVariant(pageNumber)) {
            return _evenPageFooterShapes != null ? _evenPageFooterShapes : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape>)System.Array.Empty<PdfHeaderFooterShape>();
        }

        return _footerShapes != null ? _footerShapes : (System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape>)System.Array.Empty<PdfHeaderFooterShape>();
    }

    private bool IsEvenPageVariant(int pageNumber) =>
        DifferentOddAndEvenPagesHeaderFooter && pageNumber > 0 && pageNumber % 2 == 0;

    internal void ClearPageNumberStartOverride() {
        _hasExplicitPageNumberStart = false;
    }

    internal System.Collections.Generic.List<PdfFooterSegment> ResetHeaderSegmentsForCompose() {
        HeaderContent = null;
        _headerSegments = new System.Collections.Generic.List<PdfFooterSegment>();
        ShowHeader = true;
        return _headerSegments;
    }

    internal void ClearHeaderSegmentsForCompose() {
        HeaderContent = null;
        _headerSegments = null;
    }

    internal void SetHeaderZonesForCompose(string? left, string? center, string? right) {
        ValidateZones(left, center, right, nameof(left));
        ClearHeaderSegmentsForCompose();
        HeaderFormat = string.Empty;
        ShowHeader = true;
        _headerLeftFormat = left;
        _headerCenterFormat = center;
        _headerRightFormat = right;
        _headerZoneSegments = null;
    }

    internal void SetHeaderZoneSegmentsForCompose(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        _headerZoneSegments = CreateZoneSegments(left, center, right);
        ClearHeaderSegmentsForCompose();
        HeaderFormat = string.Empty;
        ShowHeader = true;
        _headerLeftFormat = _headerCenterFormat = _headerRightFormat = null;
    }

    internal void ClearHeaderZonesForCompose() {
        _headerLeftFormat = null;
        _headerCenterFormat = null;
        _headerRightFormat = null;
        _headerZoneSegments = null;
    }

    internal void AddHeaderImageForCompose(PdfHeaderFooterImage image) {
        Guard.NotNull(image, nameof(image));
        ShowHeader = true;
        (_headerImages ??= new System.Collections.Generic.List<PdfHeaderFooterImage>()).Add(image.Clone());
    }

    internal void SetFirstPageHeaderZonesForCompose(string? left, string? center, string? right) {
        ValidateZones(left, center, right, nameof(left));
        ClearFirstPageHeaderSegmentsForCompose();
        DifferentFirstPageHeaderFooter = true;
        FirstPageHeaderFormat = string.Empty;
        _firstPageHeaderLeftFormat = left;
        _firstPageHeaderCenterFormat = center;
        _firstPageHeaderRightFormat = right;
        _firstPageHeaderZoneSegments = null;
    }

    internal void SetFirstPageHeaderZoneSegmentsForCompose(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        _firstPageHeaderZoneSegments = CreateZoneSegments(left, center, right);
        ClearFirstPageHeaderSegmentsForCompose();
        DifferentFirstPageHeaderFooter = true;
        FirstPageHeaderFormat = string.Empty;
        _firstPageHeaderLeftFormat = _firstPageHeaderCenterFormat = _firstPageHeaderRightFormat = null;
    }

    internal void ClearFirstPageHeaderZonesForCompose() {
        _firstPageHeaderLeftFormat = null;
        _firstPageHeaderCenterFormat = null;
        _firstPageHeaderRightFormat = null;
        _firstPageHeaderZoneSegments = null;
    }

    internal void AddFirstPageHeaderImageForCompose(PdfHeaderFooterImage image) {
        Guard.NotNull(image, nameof(image));
        DifferentFirstPageHeaderFooter = true;
        (_firstPageHeaderImages ??= new System.Collections.Generic.List<PdfHeaderFooterImage>()).Add(image.Clone());
    }

    internal void SetEvenPageHeaderZonesForCompose(string? left, string? center, string? right) {
        ValidateZones(left, center, right, nameof(left));
        ClearEvenPageHeaderSegmentsForCompose();
        DifferentOddAndEvenPagesHeaderFooter = true;
        EvenPageHeaderFormat = string.Empty;
        _evenPageHeaderLeftFormat = left;
        _evenPageHeaderCenterFormat = center;
        _evenPageHeaderRightFormat = right;
        _evenPageHeaderZoneSegments = null;
    }

    internal void SetEvenPageHeaderZoneSegmentsForCompose(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        _evenPageHeaderZoneSegments = CreateZoneSegments(left, center, right);
        ClearEvenPageHeaderSegmentsForCompose();
        DifferentOddAndEvenPagesHeaderFooter = true;
        EvenPageHeaderFormat = string.Empty;
        _evenPageHeaderLeftFormat = _evenPageHeaderCenterFormat = _evenPageHeaderRightFormat = null;
    }

    internal void ClearEvenPageHeaderZonesForCompose() {
        _evenPageHeaderLeftFormat = null;
        _evenPageHeaderCenterFormat = null;
        _evenPageHeaderRightFormat = null;
        _evenPageHeaderZoneSegments = null;
    }

    internal void AddEvenPageHeaderImageForCompose(PdfHeaderFooterImage image) {
        Guard.NotNull(image, nameof(image));
        DifferentOddAndEvenPagesHeaderFooter = true;
        (_evenPageHeaderImages ??= new System.Collections.Generic.List<PdfHeaderFooterImage>()).Add(image.Clone());
    }

    internal void AddHeaderShapeForCompose(PdfHeaderFooterShape shape) {
        Guard.NotNull(shape, nameof(shape));
        ShowHeader = true;
        (_headerShapes ??= new System.Collections.Generic.List<PdfHeaderFooterShape>()).Add(shape.Clone());
    }

    internal void AddFirstPageHeaderShapeForCompose(PdfHeaderFooterShape shape) {
        Guard.NotNull(shape, nameof(shape));
        ShowHeader = true;
        DifferentFirstPageHeaderFooter = true;
        (_firstPageHeaderShapes ??= new System.Collections.Generic.List<PdfHeaderFooterShape>()).Add(shape.Clone());
    }

    internal void AddEvenPageHeaderShapeForCompose(PdfHeaderFooterShape shape) {
        Guard.NotNull(shape, nameof(shape));
        ShowHeader = true;
        DifferentOddAndEvenPagesHeaderFooter = true;
        (_evenPageHeaderShapes ??= new System.Collections.Generic.List<PdfHeaderFooterShape>()).Add(shape.Clone());
    }

    internal System.Collections.Generic.List<PdfFooterSegment> ResetFirstPageHeaderSegmentsForCompose() {
        FirstPageHeaderContent = null;
        _firstPageHeaderSegments = new System.Collections.Generic.List<PdfFooterSegment>();
        DifferentFirstPageHeaderFooter = true;
        return _firstPageHeaderSegments;
    }

    internal void ClearFirstPageHeaderSegmentsForCompose() {
        FirstPageHeaderContent = null;
        _firstPageHeaderSegments = null;
    }

    internal System.Collections.Generic.List<PdfFooterSegment> ResetEvenPageHeaderSegmentsForCompose() {
        EvenPageHeaderContent = null;
        _evenPageHeaderSegments = new System.Collections.Generic.List<PdfFooterSegment>();
        DifferentOddAndEvenPagesHeaderFooter = true;
        return _evenPageHeaderSegments;
    }

    internal void ClearEvenPageHeaderSegmentsForCompose() {
        EvenPageHeaderContent = null;
        _evenPageHeaderSegments = null;
    }

    internal System.Collections.Generic.List<PdfFooterSegment> ResetFooterSegmentsForCompose() {
        FooterContent = null;
        _footerSegments = new System.Collections.Generic.List<PdfFooterSegment>();
        return _footerSegments;
    }

    internal void ClearFooterSegmentsForCompose() {
        FooterContent = null;
        _footerSegments = null;
    }

    internal void SetFooterZonesForCompose(string? left, string? center, string? right) {
        ValidateZones(left, center, right, nameof(left));
        ClearFooterSegmentsForCompose();
        FooterFormat = string.Empty;
        ShowPageNumbers = true;
        _footerLeftFormat = left;
        _footerCenterFormat = center;
        _footerRightFormat = right;
        _footerZoneSegments = null;
    }

    internal void SetFooterZoneSegmentsForCompose(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        _footerZoneSegments = CreateZoneSegments(left, center, right);
        ClearFooterSegmentsForCompose();
        FooterFormat = string.Empty;
        ShowPageNumbers = true;
        _footerLeftFormat = _footerCenterFormat = _footerRightFormat = null;
    }

    internal void ClearFooterZonesForCompose() {
        _footerLeftFormat = null;
        _footerCenterFormat = null;
        _footerRightFormat = null;
        _footerZoneSegments = null;
    }

    internal void AddFooterImageForCompose(PdfHeaderFooterImage image) {
        Guard.NotNull(image, nameof(image));
        (_footerImages ??= new System.Collections.Generic.List<PdfHeaderFooterImage>()).Add(image.Clone());
    }

    internal void SetFirstPageFooterZonesForCompose(string? left, string? center, string? right) {
        ValidateZones(left, center, right, nameof(left));
        ClearFirstPageFooterSegmentsForCompose();
        DifferentFirstPageHeaderFooter = true;
        FirstPageFooterFormat = string.Empty;
        _firstPageFooterLeftFormat = left;
        _firstPageFooterCenterFormat = center;
        _firstPageFooterRightFormat = right;
        _firstPageFooterZoneSegments = null;
    }

    internal void SetFirstPageFooterZoneSegmentsForCompose(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        _firstPageFooterZoneSegments = CreateZoneSegments(left, center, right);
        ClearFirstPageFooterSegmentsForCompose();
        DifferentFirstPageHeaderFooter = true;
        FirstPageFooterFormat = string.Empty;
        _firstPageFooterLeftFormat = _firstPageFooterCenterFormat = _firstPageFooterRightFormat = null;
    }

    internal void ClearFirstPageFooterZonesForCompose() {
        _firstPageFooterLeftFormat = null;
        _firstPageFooterCenterFormat = null;
        _firstPageFooterRightFormat = null;
        _firstPageFooterZoneSegments = null;
    }

    internal void AddFirstPageFooterImageForCompose(PdfHeaderFooterImage image) {
        Guard.NotNull(image, nameof(image));
        DifferentFirstPageHeaderFooter = true;
        (_firstPageFooterImages ??= new System.Collections.Generic.List<PdfHeaderFooterImage>()).Add(image.Clone());
    }

    internal void SetEvenPageFooterZonesForCompose(string? left, string? center, string? right) {
        ValidateZones(left, center, right, nameof(left));
        ClearEvenPageFooterSegmentsForCompose();
        DifferentOddAndEvenPagesHeaderFooter = true;
        EvenPageFooterFormat = string.Empty;
        _evenPageFooterLeftFormat = left;
        _evenPageFooterCenterFormat = center;
        _evenPageFooterRightFormat = right;
        _evenPageFooterZoneSegments = null;
    }

    internal void SetEvenPageFooterZoneSegmentsForCompose(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        _evenPageFooterZoneSegments = CreateZoneSegments(left, center, right);
        ClearEvenPageFooterSegmentsForCompose();
        DifferentOddAndEvenPagesHeaderFooter = true;
        EvenPageFooterFormat = string.Empty;
        _evenPageFooterLeftFormat = _evenPageFooterCenterFormat = _evenPageFooterRightFormat = null;
    }

    internal void ClearEvenPageFooterZonesForCompose() {
        _evenPageFooterLeftFormat = null;
        _evenPageFooterCenterFormat = null;
        _evenPageFooterRightFormat = null;
        _evenPageFooterZoneSegments = null;
    }

    internal void AddEvenPageFooterImageForCompose(PdfHeaderFooterImage image) {
        Guard.NotNull(image, nameof(image));
        DifferentOddAndEvenPagesHeaderFooter = true;
        (_evenPageFooterImages ??= new System.Collections.Generic.List<PdfHeaderFooterImage>()).Add(image.Clone());
    }

    internal void AddFooterShapeForCompose(PdfHeaderFooterShape shape) {
        Guard.NotNull(shape, nameof(shape));
        (_footerShapes ??= new System.Collections.Generic.List<PdfHeaderFooterShape>()).Add(shape.Clone());
    }

    internal void AddFirstPageFooterShapeForCompose(PdfHeaderFooterShape shape) {
        Guard.NotNull(shape, nameof(shape));
        DifferentFirstPageHeaderFooter = true;
        (_firstPageFooterShapes ??= new System.Collections.Generic.List<PdfHeaderFooterShape>()).Add(shape.Clone());
    }

    internal void AddEvenPageFooterShapeForCompose(PdfHeaderFooterShape shape) {
        Guard.NotNull(shape, nameof(shape));
        DifferentOddAndEvenPagesHeaderFooter = true;
        (_evenPageFooterShapes ??= new System.Collections.Generic.List<PdfHeaderFooterShape>()).Add(shape.Clone());
    }

    internal System.Collections.Generic.List<PdfFooterSegment> ResetFirstPageFooterSegmentsForCompose() {
        FirstPageFooterContent = null;
        _firstPageFooterSegments = new System.Collections.Generic.List<PdfFooterSegment>();
        DifferentFirstPageHeaderFooter = true;
        return _firstPageFooterSegments;
    }

    internal void ClearFirstPageFooterSegmentsForCompose() {
        FirstPageFooterContent = null;
        _firstPageFooterSegments = null;
    }

    internal System.Collections.Generic.List<PdfFooterSegment> ResetEvenPageFooterSegmentsForCompose() {
        EvenPageFooterContent = null;
        _evenPageFooterSegments = new System.Collections.Generic.List<PdfFooterSegment>();
        DifferentOddAndEvenPagesHeaderFooter = true;
        return _evenPageFooterSegments;
    }

    internal void ClearEvenPageFooterSegmentsForCompose() {
        EvenPageFooterContent = null;
        _evenPageFooterSegments = null;
    }

    private static PdfPageTextZoneSegments CreateZoneSegments(System.Collections.Generic.List<PdfFooterSegment>? left, System.Collections.Generic.List<PdfFooterSegment>? center, System.Collections.Generic.List<PdfFooterSegment>? right) {
        var zones = new PdfPageTextZoneSegments(left, center, right);
        if (!zones.HasContent) throw new System.ArgumentException("At least one PDF header/footer zone must contain text.", nameof(left));
        return zones;
    }

}
