namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    /// <summary>Creates a deep copy of the options.</summary>
    public PdfCreateOptions Clone() {
        ValidateEmbeddedFileLimits();
        var clone = new PdfCreateOptions {
            PageWidth = PageWidth,
            _contentDirection = _contentDirection,
            PageHeight = PageHeight,
            _backgroundColor = _backgroundColor,
            _hasExplicitBackgroundColor = _hasExplicitBackgroundColor,
            _watermark = _watermark?.Clone(),
            _firstPageWatermark = _firstPageWatermark?.Clone(),
            _evenPageWatermark = _evenPageWatermark?.Clone(),
            _textWatermark = _textWatermark?.Clone(),
            _firstPageTextWatermark = _firstPageTextWatermark?.Clone(),
            _evenPageTextWatermark = _evenPageTextWatermark?.Clone(),
            _suppressFirstPageTextWatermark = _suppressFirstPageTextWatermark,
            _suppressEvenPageTextWatermark = _suppressEvenPageTextWatermark,
            _imageWatermark = _imageWatermark?.Clone(),
            _firstPageImageWatermark = _firstPageImageWatermark?.Clone(),
            _evenPageImageWatermark = _evenPageImageWatermark?.Clone(),
            _suppressFirstPageImageWatermark = _suppressFirstPageImageWatermark,
            _suppressEvenPageImageWatermark = _suppressEvenPageImageWatermark,
            PageBorder = _pageBorder?.Clone(),
            PageBackgroundImage = _pageBackgroundImage?.Clone(),
            PageBackgroundShapes = ClonePageBackgroundShapes(_pageBackgroundShapes),
            PageOverlay = PageOverlay,
            PageOverlayScale = PageOverlayScale,
            _marginLeft = _marginLeft,
            _marginRight = _marginRight,
            MirrorMargins = MirrorMargins,
            _marginTop = _marginTop,
            _marginBottom = _marginBottom,
            _defaultFont = _defaultFont,
            _defaultFontSize = _defaultFontSize,
            UseFontUnitTextLayout = UseFontUnitTextLayout,
            BreaksBetweenIdeographs = BreaksBetweenIdeographs,
            TextPlacement = TextPlacement,
            SubstituteUncoveredText = SubstituteUncoveredText,
            ReportsMissingFontFeatures = ReportsMissingFontFeatures,
            _textWhitespaceMode = _textWhitespaceMode,
            _hasExplicitTextWhitespaceConfiguration = _hasExplicitTextWhitespaceConfiguration,
            ObjectSerializationMode = ObjectSerializationMode,
            ObjectBufferMemoryLimitBytes = ObjectBufferMemoryLimitBytes,
            PageContentMemoryLimitBytes = PageContentMemoryLimitBytes,
            MaxGeneratedPages = MaxGeneratedPages,
            MaxGeneratedOutputBytes = MaxGeneratedOutputBytes,
            MaxEmbeddedFileBytes = MaxEmbeddedFileBytes,
            MaxTotalEmbeddedFileBytes = MaxTotalEmbeddedFileBytes,
            _totalEmbeddedFileBytes = _totalEmbeddedFileBytes,
            IncludeStandardFontToUnicodeMaps = IncludeStandardFontToUnicodeMaps,
            CompressEmbeddedFonts = CompressEmbeddedFonts,
            IncludeXmpMetadata = IncludeXmpMetadata,
            IncludePageLabels = IncludePageLabels,
            IncludeLayoutPageNumberLabels = IncludeLayoutPageNumberLabels,
            KeepLastUnstableAnchoredPictureLayout = KeepLastUnstableAnchoredPictureLayout,
            LineSpaceMayRunIntoFootnotes = LineSpaceMayRunIntoFootnotes,
            UsesWord2010PictureLayout = UsesWord2010PictureLayout,
            MaximumRunningContentShare = MaximumRunningContentShare,
            CutsRunningContentForBody = CutsRunningContentForBody,
            DefersOversizedFootnotes = DefersOversizedFootnotes,
            KeepsLinesOfDeferredFootnotes = KeepsLinesOfDeferredFootnotes,
            WordJustificationOverflowEms = WordJustificationOverflowEms,
            RulesEndingSpaces = RulesEndingSpaces,
            PageNumberTexts = PageNumberTexts,
            PageMarkNavigation = PageMarkNavigation,
            LayoutPageNumberStyle = LayoutPageNumberStyle,
            LayoutPageNumberStyleUnsupported = LayoutPageNumberStyleUnsupported,
            PageNumberInDashes = PageNumberInDashes,
            WrapsRunningTextAtMargins = WrapsRunningTextAtMargins,
            PageLabelPrefix = PageLabelPrefix,
            _pageLabelRanges = ClonePageLabelRanges(_pageLabelRanges),
            FlattenVisualAnnotations = FlattenVisualAnnotations,
            _fileVersion = _fileVersion,
            _packObjectStreams = _packObjectStreams,
            ComplianceProfile = ComplianceProfile,
            PdfAIdentification = _pdfAIdentification?.Clone(),
            PdfUaIdentification = _pdfUaIdentification?.Clone(),
            PdfXIdentification = _pdfXIdentification?.Clone(),
            PdfXProductionMetadata = _pdfXProductionMetadata?.Clone(),
            ElectronicInvoiceMetadata = _electronicInvoiceMetadata?.Clone(),
            OutputIntent = _outputIntent?.Clone(),
            TrappingStatus = _trappingStatus,
            ConvertVectorColorsToPdfXPrintCondition = _convertVectorColorsToPdfXPrintCondition,
            ConvertRasterImagesToPdfXPrintCondition = _convertRasterImagesToPdfXPrintCondition,
            FlattenRasterTransparencyForPdfX = _flattenRasterTransparencyForPdfX,
            PdfXTransparencyBackground = _pdfXTransparencyBackground,
            PdfXRenderingIntent = _pdfXRenderingIntent,
            BlackPreservationMode = _blackPreservationMode,
            PrintProductionPageBoxes = _printProductionPageBoxes,
            TaggedStructureMode = TaggedStructureMode,
            Language = Language,
            CatalogPageMode = CatalogPageMode,
            CatalogPageLayout = CatalogPageLayout,
            OpenAction = _openAction?.Clone(),
            ViewerPreferences = _viewerPreferences?.Clone(),
            CatalogUriBase = CatalogUriBase,
            Encryption = _encryption?.Clone(),
            AcroFormDefaultTextAlignment = AcroFormDefaultTextAlignment,
            _embeddedFontFallbacks = _embeddedFontFallbacks?.Clone(),
            _renderingProfileFamilyFallbacks =
                CloneRenderingProfileFamilyFallbacks(_renderingProfileFamilyFallbacks),
            _renderingProfileDeclaredFallbackCandidates =
                _renderingProfileDeclaredFallbackCandidates?.ToArray(),
            _drawingProfileFonts = _drawingProfileFonts?.Clone(),
            _renderingProfileOwnedNamedFamilyNames =
                _renderingProfileOwnedNamedFamilyNames == null
                    ? null
                    : new HashSet<string>(
                        _renderingProfileOwnedNamedFamilyNames,
                        StringComparer.OrdinalIgnoreCase),
            TextLineBreakCallback = _textLineBreakCallback,
            TextHyphenationCallback = _textHyphenationCallback,
            TextShapingMode = TextShapingMode,
            SplitWordsAtLineEnd = SplitWordsAtLineEnd,
            DefaultTextFeatureSettings = DefaultTextFeatureSettings,
            TextShapingProvider = TextShapingProvider,
            TextShapingLanguageOverride = TextShapingLanguageOverride,
            UseHorizontalHeaderLineMetrics = UseHorizontalHeaderLineMetrics,
            _diagnosticsReport = _diagnosticsReport,
            _diagnosticsConverter = _diagnosticsConverter,
            TableCellDiagnosticSummary = TableCellDiagnosticSummary,
            _embeddedFonts = CloneEmbeddedFonts(_embeddedFonts),
            _embedDefaultFonts = _embedDefaultFonts,
            _defaultFontsUseStandardMetrics = _defaultFontsUseStandardMetrics,
            _defaultFontEmbeddingAttempts = _defaultFontEmbeddingAttempts == null ? null : new HashSet<PdfStandardFont>(_defaultFontEmbeddingAttempts),
            _defaultEmbeddedFontFamilies = _defaultEmbeddedFontFamilies == null ? null : new HashSet<PdfStandardFont>(_defaultEmbeddedFontFamilies),
            _pendingDefaultFontFamilies = ClonePendingDefaultFontFamilies(),
            _fallbackOwnedFontFamilies = _fallbackOwnedFontFamilies == null
                ? null : new HashSet<PdfStandardFont>(_fallbackOwnedFontFamilies),
            _automaticFallbackOwnedNamedFamilyKeys = _automaticFallbackOwnedNamedFamilyKeys == null
                ? null : new HashSet<string>(_automaticFallbackOwnedNamedFamilyKeys, StringComparer.Ordinal),
            _usedEmbeddedFallbackFontSlots = CloneUsedEmbeddedFallbackFontSlots(),
            _namedFontFamilies = CloneNamedFontFamilies(_namedFontFamilies),
            _namedFallbackPlanBindings = _namedFallbackPlanBindings == null
                ? null : new Dictionary<object, PdfEmbeddedFontFallbackCandidate>(_namedFallbackPlanBindings),
            _fontFamilySubstitutions = CloneFontFamilySubstitutions(_fontFamilySubstitutions),
            _embeddedFiles = CloneEmbeddedFiles(_embeddedFiles),
            Portfolio = _portfolio?.Clone(),
            ShowHeader = ShowHeader,
            PageStartParity = PageStartParity,
            UseContinuingPageNumberForStartParity = UseContinuingPageNumberForStartParity,
            ContinuesCurrentPage = ContinuesCurrentPage,
            VerticalContentAlignment = VerticalContentAlignment,
            LineNumbering = LineNumbering,
            HeaderFormat = HeaderFormat,
            HeaderContent = HeaderContent,
            FirstPageHeaderContent = FirstPageHeaderContent,
            EvenPageHeaderContent = EvenPageHeaderContent,
            FooterContent = FooterContent,
            FirstPageFooterContent = FirstPageFooterContent,
            EvenPageFooterContent = EvenPageFooterContent,
            DifferentFirstPageHeaderFooter = DifferentFirstPageHeaderFooter,
            FirstPageHeaderFormat = FirstPageHeaderFormat,
            DifferentOddAndEvenPagesHeaderFooter = DifferentOddAndEvenPagesHeaderFooter,
            UsePageNumberParityForHeaderFooter = UsePageNumberParityForHeaderFooter,
            EvenPageHeaderFormat = EvenPageHeaderFormat,
            HeaderFont = HeaderFont,
            HeaderFontFamily = HeaderFontFamily,
            HeaderFontSize = HeaderFontSize,
            HeaderTextColor = HeaderTextColor,
            HeaderAlign = HeaderAlign,
            HeaderOffsetY = HeaderOffsetY,
            ShowPageNumbers = ShowPageNumbers,
            FooterFormat = FooterFormat,
            FirstPageFooterFormat = FirstPageFooterFormat,
            EvenPageFooterFormat = EvenPageFooterFormat,
            FooterFont = FooterFont,
            FooterFontFamily = FooterFontFamily,
            _footerFontSize = _footerFontSize,
            FooterTextColor = FooterTextColor,
            FooterAlign = FooterAlign,
            FooterOffsetY = FooterOffsetY,
            PageNumberStyle = PageNumberStyle,
            _defaultTextColor = _defaultTextColor,
            DefaultParagraphStyle = _defaultParagraphStyle?.Clone(),
            DefaultHeadingStyles = _defaultHeadingStyles?.Clone(),
            DefaultListStyle = _defaultListStyle?.Clone(),
            DefaultPanelStyle = _defaultPanelStyle?.Clone(),
            DefaultHorizontalRuleStyle = _defaultHorizontalRuleStyle?.Clone(),
            DefaultImageStyle = _defaultImageStyle?.Clone(),
            ImageOptimization = _imageOptimization?.Clone(),
            DefaultDrawingStyle = _defaultDrawingStyle?.Clone(),
            DefaultRowStyle = _defaultRowStyle?.Clone(),
            CreateOutlineFromHeadings = CreateOutlineFromHeadings,
            OutlineExpansionLevel = OutlineExpansionLevel,
            Debug = Debug is null ? null : new PdfDebugOptions {
                ShowContentArea = Debug.ShowContentArea,
                ShowFlowObjectBoxes = Debug.ShowFlowObjectBoxes,
                ShowCanvasItemBoxes = Debug.ShowCanvasItemBoxes,
                ShowTableBaselines = Debug.ShowTableBaselines,
                ShowTableRowBoxes = Debug.ShowTableRowBoxes,
                ShowTableColumnGuides = Debug.ShowTableColumnGuides
            },
            _headerSegments = _headerSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_headerSegments),
            _firstPageHeaderSegments = _firstPageHeaderSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_firstPageHeaderSegments),
            _evenPageHeaderSegments = _evenPageHeaderSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_evenPageHeaderSegments),
            FooterSegments = _footerSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_footerSegments),
            FirstPageFooterSegments = _firstPageFooterSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_firstPageFooterSegments),
            EvenPageFooterSegments = _evenPageFooterSegments is null ? null : new System.Collections.Generic.List<PdfFooterSegment>(_evenPageFooterSegments),
            _headerLeftFormat = _headerLeftFormat,
            _headerCenterFormat = _headerCenterFormat,
            _headerRightFormat = _headerRightFormat,
            _firstPageHeaderLeftFormat = _firstPageHeaderLeftFormat,
            _firstPageHeaderCenterFormat = _firstPageHeaderCenterFormat,
            _firstPageHeaderRightFormat = _firstPageHeaderRightFormat,
            _evenPageHeaderLeftFormat = _evenPageHeaderLeftFormat,
            _evenPageHeaderCenterFormat = _evenPageHeaderCenterFormat,
            _evenPageHeaderRightFormat = _evenPageHeaderRightFormat,
            _footerLeftFormat = _footerLeftFormat,
            _footerCenterFormat = _footerCenterFormat,
            _footerRightFormat = _footerRightFormat,
            _firstPageFooterLeftFormat = _firstPageFooterLeftFormat,
            _firstPageFooterCenterFormat = _firstPageFooterCenterFormat,
            _firstPageFooterRightFormat = _firstPageFooterRightFormat,
            _evenPageFooterLeftFormat = _evenPageFooterLeftFormat,
            _evenPageFooterCenterFormat = _evenPageFooterCenterFormat,
            _evenPageFooterRightFormat = _evenPageFooterRightFormat,
            _headerZoneSegments = _headerZoneSegments?.Clone(),
            _firstPageHeaderZoneSegments = _firstPageHeaderZoneSegments?.Clone(),
            _evenPageHeaderZoneSegments = _evenPageHeaderZoneSegments?.Clone(),
            _footerZoneSegments = _footerZoneSegments?.Clone(),
            _firstPageFooterZoneSegments = _firstPageFooterZoneSegments?.Clone(),
            _evenPageFooterZoneSegments = _evenPageFooterZoneSegments?.Clone(),
            _headerImages = CloneHeaderFooterImages(_headerImages),
            _firstPageHeaderImages = CloneHeaderFooterImages(_firstPageHeaderImages),
            _evenPageHeaderImages = CloneHeaderFooterImages(_evenPageHeaderImages),
            _footerImages = CloneHeaderFooterImages(_footerImages),
            _firstPageFooterImages = CloneHeaderFooterImages(_firstPageFooterImages),
            _evenPageFooterImages = CloneHeaderFooterImages(_evenPageFooterImages),
            _headerShapes = CloneHeaderFooterShapes(_headerShapes),
            _firstPageHeaderShapes = CloneHeaderFooterShapes(_firstPageHeaderShapes),
            _evenPageHeaderShapes = CloneHeaderFooterShapes(_evenPageHeaderShapes),
            _footerShapes = CloneHeaderFooterShapes(_footerShapes),
            _firstPageFooterShapes = CloneHeaderFooterShapes(_firstPageFooterShapes),
            _evenPageFooterShapes = CloneHeaderFooterShapes(_evenPageFooterShapes)
        };
        clone._theme = _theme;
        clone._useOfficeThemeDefaults = _useOfficeThemeDefaults;
        clone._properties = _properties.Clone();
        clone._resourcePolicy = _resourcePolicy.Clone();
        clone.ResourcePolicyAssigned = ResourcePolicyAssigned;
        clone.FontFamily = FontFamily;
        clone._textFallbacks = _textFallbacks;
        clone._hasExplicitDefaultFontSize = _hasExplicitDefaultFontSize;
        clone._hasExplicitFooterFontSize = _hasExplicitFooterFontSize;
        clone._useAutomaticPdfXProductionMetadata = _useAutomaticPdfXProductionMetadata;
        clone._defaultTableStyle = _defaultTableStyle?.Clone();
        clone._hasExplicitDefaultTableStyle = _hasExplicitDefaultTableStyle;
        clone._hasExplicitDefaultFont = _hasExplicitDefaultFont;
        clone._hasExplicitHeaderFont = _hasExplicitHeaderFont;
        clone._hasExplicitFooterFont = _hasExplicitFooterFont;
        clone._compressContentStreams = _compressContentStreams;
        clone._compressContentStreamsExplicitlyConfigured =
            _compressContentStreamsExplicitlyConfigured;
        clone._fontConfigurationAssignmentVersion =
            _fontConfigurationAssignmentVersion;
        clone._defaultFontSizeAssignmentVersion =
            _defaultFontSizeAssignmentVersion;
        clone._pageSizeConfigurationVersion = _pageSizeConfigurationVersion;
        clone._pageNumberStart = _pageNumberStart;
        clone._showFirstPageHeader = _showFirstPageHeader;
        clone._showEvenPageHeader = _showEvenPageHeader;
        clone._showFirstPageFooter = _showFirstPageFooter;
        clone._showEvenPageFooter = _showEvenPageFooter;
        clone._hasExplicitPageNumberStart = _hasExplicitPageNumberStart;
        clone._reapplyAfterFontFamily = _reapplyAfterFontFamily;
        if (_presetRunFonts != null) clone._presetRunFonts = new HashSet<string>(_presetRunFonts, StringComparer.OrdinalIgnoreCase);
        if (_defaultFallbackCharacters != null) clone._defaultFallbackCharacters = new HashSet<string>(_defaultFallbackCharacters, StringComparer.Ordinal);
        if (_pendingScriptRuns != null) {
            clone._pendingScriptRuns = _pendingScriptRuns.ToDictionary(pair => pair.Key,
                pair => new HashSet<string>(pair.Value, StringComparer.Ordinal), StringComparer.Ordinal);
            clone._pendingScriptBase = _pendingScriptBase;
        }
        if (_presetFontFamilies != null) clone._presetFontFamilies = new HashSet<PdfStandardFont>(_presetFontFamilies);
        if (_automaticHyphenation) clone.UseAutomaticHyphenation(_automaticHyphenationLanguage);
        return clone;
    }

    private static System.Collections.Generic.List<PdfPageLabelRange>? ClonePageLabelRanges(System.Collections.Generic.IEnumerable<PdfPageLabelRange>? ranges) {
        if (ranges == null) {
            return null;
        }

        var clone = new System.Collections.Generic.List<PdfPageLabelRange>();
        foreach (PdfPageLabelRange range in ranges) {
            clone.Add(new PdfPageLabelRange(range.StartPageNumber, range.Style, range.StartNumber, range.Prefix));
        }

        return clone;
    }

    private static PdfFontMembershipMap<PdfStandardFont, PdfEmbeddedFont>? CloneEmbeddedFonts(PdfFontMembershipMap<PdfStandardFont, PdfEmbeddedFont>? fonts) {
        if (fonts == null) {
            return null;
        }

        var clone = new PdfFontMembershipMap<PdfStandardFont, PdfEmbeddedFont>();
        foreach (var font in fonts) {
            clone[font.Key] = font.Value.Clone();
        }

        return clone;
    }

    private static PdfFontMembershipMap<string, PdfEmbeddedFontFamily>? CloneNamedFontFamilies(PdfFontMembershipMap<string, PdfEmbeddedFontFamily>? fonts) {
        if (fonts == null) {
            return null;
        }

        var clone = new PdfFontMembershipMap<string, PdfEmbeddedFontFamily>(System.StringComparer.Ordinal);
        foreach (var font in fonts) {
            clone[font.Key] = font.Value.Clone();
        }

        return clone;
    }

    private static System.Collections.Generic.List<PdfEmbeddedFile>? CloneEmbeddedFiles(System.Collections.Generic.IEnumerable<PdfEmbeddedFile>? files) {
        if (files == null) {
            return null;
        }

        var clone = new System.Collections.Generic.List<PdfEmbeddedFile>();
        foreach (PdfEmbeddedFile file in files) {
            Guard.NotNull(file, nameof(EmbeddedFiles));
            clone.Add(file.Clone());
        }

        return clone;
    }

    private static System.Collections.Generic.List<PdfHeaderFooterImage>? CloneHeaderFooterImages(System.Collections.Generic.List<PdfHeaderFooterImage>? images) {
        if (images == null) {
            return null;
        }

        var clone = new System.Collections.Generic.List<PdfHeaderFooterImage>(images.Count);
        foreach (PdfHeaderFooterImage image in images) {
            clone.Add(image.Clone());
        }

        return clone;
    }

    private static System.Collections.Generic.List<PdfHeaderFooterShape>? CloneHeaderFooterShapes(System.Collections.Generic.List<PdfHeaderFooterShape>? shapes) {
        if (shapes == null) {
            return null;
        }

        var clone = new System.Collections.Generic.List<PdfHeaderFooterShape>(shapes.Count);
        foreach (PdfHeaderFooterShape shape in shapes) {
            clone.Add(shape.Clone());
        }

        return clone;
    }

    private static System.Collections.Generic.List<PdfPageBackgroundShape>? ClonePageBackgroundShapes(System.Collections.Generic.IEnumerable<PdfPageBackgroundShape>? shapes) {
        if (shapes == null) {
            return null;
        }

        var clone = new System.Collections.Generic.List<PdfPageBackgroundShape>();
        foreach (PdfPageBackgroundShape shape in shapes) {
            Guard.NotNull(shape, nameof(PageBackgroundShapes));
            clone.Add(shape.Clone());
        }

        return clone;
    }

}
