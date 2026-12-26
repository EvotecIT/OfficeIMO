using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Updates the generated document settings owned by this document.</summary>
    internal void ConfigureSettings(System.Action<PdfCreateOptions> configure) {
        Guard.NotNull(configure, nameof(configure));
        EnsureGeneratedDocument();
        configure(_options);
    }

    internal void ConfigureTypography(
        OfficeIMO.Drawing.OfficeRenderingProfile profile,
        OfficeIMO.Drawing.OfficeRenderingProfileApplyMode mode) {
        Guard.NotNull(profile, nameof(profile));
        ConfigureSettings(options => options.UseRenderingProfile(profile, mode));
        foreach (PageBlock page in _blocks.OfType<PageBlock>()) {
            page.Options.UseRenderingProfile(profile, mode);
        }
    }

    /// <summary>Appends a heading at an authored level from 1 through 9 and adds it to the outline.</summary>
    /// <remarks>Levels 7 through 9 retain their outline depth and use custom tagged roles mapped to H6.</remarks>
    public PdfHeading AddHeading(string text, int level = 1, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, string? linkUri = null, PdfHeadingStyle? style = null, string? linkContents = null, string? linkDestinationName = null) {
        AddBlock(new HeadingBlock(level, text, Directed(alignment), color, linkUri, style, linkContents, linkDestinationName));
        return new PdfHeading(text, level);
    }

    internal PdfDocument Heading(int level, string text, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, string? linkUri = null, PdfHeadingStyle? style = null, string? linkContents = null, string? linkDestinationName = null) {
        AddHeading(text, level, alignment, color, linkUri, style, linkContents, linkDestinationName);
        return this;
    }

    // Adapters retain their run formatting without putting note markers in the outline title.
    internal PdfDocument Heading(int level, string title, System.Action<PdfParagraph> build, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? color, PdfHeadingStyle? style) {
        Guard.NotNull(build, nameof(build));
        var paragraph = new PdfParagraph(alignment, color, this);
        build(paragraph);
        AddBlock(new HeadingBlock(level, title, Directed(alignment), color, style: style, runs: paragraph.Runs));
        return this;
    }

    /// <summary>Adds a document title above the heading hierarchy, sized from the theme title scale.</summary>
    internal PdfDocument Title(string text, OfficeAlignment alignment = OfficeAlignment.Start, OfficeColor? color = null, PdfHeadingStyle? style = null) {
        OfficeTheme theme = _options.EffectiveTheme;
        PdfHeadingStyle resolved = style ?? new PdfHeadingStyle {
            FontSize = theme.TypeScale.Title,
            LineHeight = 1.1D,
            SpacingBefore = OfficeLength.Zero,
            SpacingAfter = theme.Spacing.ParagraphAfter,
            Color = theme.Palette.Text,
            KeepWithNext = true
        };
        if (style == null) PdfTheme.ApplyThemeHeadingFont(theme, resolved);
        AddBlock(new HeadingBlock(1, text, Directed(alignment), color, style: resolved) { IsTitle = true });
        return this;
    }

    /// <summary>Adds a subtitle paragraph in the theme accent colour at the third heading size.</summary>
    internal PdfDocument Subtitle(string text, OfficeAlignment alignment = OfficeAlignment.Start, OfficeColor? color = null) {
        Guard.NotNullOrWhiteSpace(text, nameof(text));
        OfficeTheme theme = _options.EffectiveTheme;
        OfficeColor resolved = color ?? theme.Palette.Accent1;
        double size = theme.TypeScale.Heading3.ToPoints();
        return Paragraph(p => p.AddText(text).SetColor(resolved).SetFontSize(OfficeLength.Points(size)), alignment, resolved, new PdfParagraphStyle {
            SpacingAfter = theme.Spacing.ParagraphAfter * 1.5D,
            KeepWithNext = true
        });
    }

    /// <summary>Adds a level-1 heading.</summary>
    internal PdfDocument H1(string text, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, string? linkUri = null, PdfHeadingStyle? style = null, string? linkContents = null, string? linkDestinationName = null) {
        return Heading(1, text, alignment, color, linkUri, style, linkContents, linkDestinationName);
    }
    /// <summary>Adds a level-2 heading.</summary>
    internal PdfDocument H2(string text, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, string? linkUri = null, PdfHeadingStyle? style = null, string? linkContents = null, string? linkDestinationName = null) {
        return Heading(2, text, alignment, color, linkUri, style, linkContents, linkDestinationName);
    }
    /// <summary>Adds a level-3 heading.</summary>
    internal PdfDocument H3(string text, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, string? linkUri = null, PdfHeadingStyle? style = null, string? linkContents = null, string? linkDestinationName = null) {
        return Heading(3, text, alignment, color, linkUri, style, linkContents, linkDestinationName);
    }

    /// <summary>Inserts a page break.</summary>
    internal PdfDocument PageBreak(bool preserveEmptyPage = false, PdfPageBreakMark mark = default) { AddBlock(new PageBreakBlock(preserveEmptyPage, mark)); return this; }

    /// <summary>Adds invisible vertical space to the current document flow.</summary>
    /// <param name="height">The space in points.</param>
    /// <param name="clipsAtFrameEnd">Ends the space at the bottom of the page or column, like Word's space after a paragraph.</param>
    /// <param name="leadsLine">Counts the space as part of the line below it.</param>
    internal PdfDocument Spacer(double height, bool clipsAtFrameEnd = false, bool leadsLine = false) {
        AddBlock(new SpacerBlock(height, clipsAtFrameEnd) { LeadsLine = leadsLine });
        return this;
    }

    /// <summary>Adds the space before a paragraph, in points. It is dropped at the start of a page and never continues on the next one.</summary>
    internal PdfDocument SpaceBeforeParagraph(double height) {
        AddBlock(new SpacerBlock(height, clipsAtFrameEnd: true) { PrecedesParagraph = true, LeadsLine = true });
        return this;
    }

    /// <summary>Adds the line of an empty paragraph, in points. A line that does not fit starts the next page.</summary>
    internal PdfDocument EmptyLine(double height, bool suppressLineNumber = false, double? fitHeight = null, (string Name, double SpacingAfter)? layoutAnchor = null) {
        AddBlock(new SpacerBlock(height) { IsEmptyLine = true, SuppressLineNumber = suppressLineNumber, FitHeight = Math.Min(height, fitHeight ?? height), LayoutAnchor = layoutAnchor });
        return this;
    }

    /// <summary>Configures a page-scoped flow with its own page setup and default styles.</summary>
    internal PdfDocument Page(System.Action<PdfPageBuilder> configure) {
        AddComposedPage(configure);
        return this;
    }

    /// <summary>Sets the document-wide default page size used by top-level flow and composed pages.</summary>
    internal PdfDocument Size(OfficePageSize size) {
        OptionsToChange.PageSize = size;
        return this;
    }

    /// <summary>Sets the document-wide default page size in points.</summary>
    internal PdfDocument Size(double width, double height) {
        OptionsToChange.PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(width),OfficeIMO.OfficeLength.Points(height));
        return this;
    }

    /// <summary>Sets the document-wide default page orientation while preserving the current page size dimensions.</summary>
    internal PdfDocument Orientation(OfficePageOrientation orientation) {
        OptionsToChange.PageSize = _options.PageSize.WithOrientation(orientation);
        return this;
    }

    /// <summary>Sets or clears the document-wide default page background color.</summary>
    internal PdfDocument Background(global::OfficeIMO.OfficeColor? color) {
        OptionsToChange.BackgroundColor = color;
        return this;
    }

    /// <summary>Sets or clears the document-wide default text or image watermark drawn behind page content.</summary>
    internal PdfDocument Watermark(PdfWatermarkOptions? watermark) {
        OptionsToChange.Watermark = watermark;
        return this;
    }

    /// <summary>Sets or clears the document-wide default page border.</summary>
    internal PdfDocument PageBorder(PdfPageBorder? border) {
        OptionsToChange.PageBorder = border;
        return this;
    }

    /// <summary>Sets a document-wide default page border.</summary>
    internal PdfDocument PageBorder(global::OfficeIMO.OfficeColor? color = null, double? width = null, double? inset = null, double? opacity = null, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        var border = new PdfPageBorder {
            DashStyle = dashStyle
        };
        if (color.HasValue) border.Color = color.Value;
        if (width.HasValue) border.Width = global::OfficeIMO.OfficeLength.Points(width.Value);
        if (inset.HasValue) border.Inset = global::OfficeIMO.OfficeLength.Points(inset.Value);
        if (opacity.HasValue) border.Opacity = opacity.Value;
        OptionsToChange.PageBorder = border;
        return this;
    }

    /// <summary>Sets or clears the document-wide default page background image.</summary>
    internal PdfDocument BackgroundImage(PdfPageBackgroundImage? image) {
        OptionsToChange.PageBackgroundImage = image;
        return this;
    }

    /// <summary>Sets a document-wide default page background image.</summary>
    internal PdfDocument BackgroundImage(byte[] imageBytes, OfficeImageFit fit = OfficeImageFit.Cover, double? opacity = null) {
        var image = new PdfPageBackgroundImage(imageBytes) {
            Fit = fit
        };
        if (opacity.HasValue) image.Opacity = opacity.Value;
        OptionsToChange.PageBackgroundImage = image;
        return this;
    }

    /// <summary>Adds a document-wide default page background shape rendered behind page content.</summary>
    internal PdfDocument BackgroundShape(PdfPageBackgroundShape shape) {
        _options.AddPageBackgroundShape(shape);
        return this;
    }

    /// <summary>Replaces or clears document-wide default page background shapes.</summary>
    internal PdfDocument BackgroundShapes(System.Collections.Generic.IEnumerable<PdfPageBackgroundShape>? shapes) {
        OptionsToChange.PageBackgroundShapes = shapes?.ToList();
        return this;
    }

    /// <summary>Clears document-wide default page background shapes.</summary>
    internal PdfDocument ClearBackgroundShapes() {
        _options.ClearPageBackgroundShapes();
        return this;
    }

    /// <summary>Adds a document-wide default rectangle page background shape.</summary>
    internal PdfDocument BackgroundRectangle(double x, double y, double width, double height, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.Rectangle(global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), fill, stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Adds a document-wide default rounded rectangle page background shape.</summary>
    internal PdfDocument BackgroundRoundedRectangle(double x, double y, double width, double height, double cornerRadius, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.RoundedRectangle(global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), global::OfficeIMO.OfficeLength.Points(cornerRadius), fill, stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Adds a document-wide default ellipse page background shape.</summary>
    internal PdfDocument BackgroundEllipse(double x, double y, double width, double height, global::OfficeIMO.OfficeColor? fill = null, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.Ellipse(global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), fill, stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Adds a document-wide default top page background band using the current page size.</summary>
    internal PdfDocument BackgroundTopBand(double height, global::OfficeIMO.OfficeColor? fill = null, double insetX = 0D, double offsetY = 0D, double cornerRadius = 0D, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.TopBand(_options.PageWidth, _options.PageHeight, global::OfficeIMO.OfficeLength.Points(height), fill, global::OfficeIMO.OfficeLength.Points(insetX), global::OfficeIMO.OfficeLength.Points(offsetY), global::OfficeIMO.OfficeLength.Points(cornerRadius), stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Adds a document-wide default bottom page background band using the current page size.</summary>
    internal PdfDocument BackgroundBottomBand(double height, global::OfficeIMO.OfficeColor? fill = null, double insetX = 0D, double offsetY = 0D, double cornerRadius = 0D, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.BottomBand(_options.PageWidth, _options.PageHeight, global::OfficeIMO.OfficeLength.Points(height), fill, global::OfficeIMO.OfficeLength.Points(insetX), global::OfficeIMO.OfficeLength.Points(offsetY), global::OfficeIMO.OfficeLength.Points(cornerRadius), stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Adds a document-wide default left page background band using the current page size.</summary>
    internal PdfDocument BackgroundLeftBand(double width, global::OfficeIMO.OfficeColor? fill = null, double insetY = 0D, double offsetX = 0D, double cornerRadius = 0D, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.LeftBand(_options.PageWidth, _options.PageHeight, global::OfficeIMO.OfficeLength.Points(width), fill, global::OfficeIMO.OfficeLength.Points(insetY), global::OfficeIMO.OfficeLength.Points(offsetX), global::OfficeIMO.OfficeLength.Points(cornerRadius), stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Adds a document-wide default right page background band using the current page size.</summary>
    internal PdfDocument BackgroundRightBand(double width, global::OfficeIMO.OfficeColor? fill = null, double insetY = 0D, double offsetX = 0D, double cornerRadius = 0D, global::OfficeIMO.OfficeColor? stroke = null, double strokeWidth = 0D, double? fillOpacity = null, double? strokeOpacity = null, OfficeLinearGradient? fillGradient = null) =>
        BackgroundShape(PdfPageBackgroundShape.RightBand(_options.PageWidth, _options.PageHeight, global::OfficeIMO.OfficeLength.Points(width), fill, global::OfficeIMO.OfficeLength.Points(insetY), global::OfficeIMO.OfficeLength.Points(offsetX), global::OfficeIMO.OfficeLength.Points(cornerRadius), stroke, global::OfficeIMO.OfficeLength.Points(strokeWidth), fillOpacity, strokeOpacity, fillGradient));

    /// <summary>Sets the document-wide default page orientation to portrait.</summary>
    internal PdfDocument Portrait() => Orientation(OfficePageOrientation.Portrait);

    /// <summary>Sets the document-wide default page orientation to landscape.</summary>
    internal PdfDocument Landscape() => Orientation(OfficePageOrientation.Landscape);

    /// <summary>Sets uniform document-wide default page margins in points.</summary>
    internal PdfDocument Margin(double all) {
        OptionsToChange.Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(all));
        return this;
    }

    /// <summary>Sets document-wide default page margins from a reusable margin value.</summary>
    internal PdfDocument Margin(OfficeInsets margins) {
        OptionsToChange.Margins = margins;
        return this;
    }

    /// <summary>Sets document-wide default page margins in points.</summary>
    internal PdfDocument Margin(double left, double top, double right, double bottom) {
        OptionsToChange.Margins = new OfficeInsets(OfficeIMO.OfficeLength.Points(left),OfficeIMO.OfficeLength.Points(top),OfficeIMO.OfficeLength.Points(right),OfficeIMO.OfficeLength.Points(bottom));
        return this;
    }

    /// <summary>Sets the first visible page number for the document-wide flow.</summary>
    internal PdfDocument PageNumberStart(int start) {
        OptionsToChange.PageNumberStart = start;
        return this;
    }

    /// <summary>Sets the document-wide visible page-number style for header/footer tokens.</summary>
    internal PdfDocument PageNumberStyle(PdfPageNumberStyle style) {
        OptionsToChange.PageNumberStyle = style;
        return this;
    }

    /// <summary>Defines the document-wide default header layout and content.</summary>
    internal PdfDocument Header(System.Action<PdfHeaderBuilder> build) {
        Guard.NotNull(build, nameof(build));
        var header = new PdfHeaderBuilder(this, _options);
        build(header);
        return this;
    }

    /// <summary>Defines the document-wide default footer layout and content.</summary>
    internal PdfDocument Footer(System.Action<PdfFooterBuilder> build) {
        Guard.NotNull(build, nameof(build));
        var footer = new PdfFooterBuilder(this, _options);
        build(footer);
        return this;
    }

    /// <summary>Applies reusable document-wide default styles.</summary>
    internal PdfDocument Theme(PdfTheme theme) {
        Guard.NotNull(theme, nameof(theme));
        theme.Clone().ApplyTo(_options);
        return this;
    }

    /// <summary>Requests a generated-PDF compliance profile for this document.</summary>
    internal PdfDocument Compliance(PdfComplianceProfile profile) {
        _options.RequireCompliance(profile);
        return this;
    }

    /// <summary>Sets the generated PDF file header version.</summary>
    internal PdfDocument FileVersion(PdfFileVersion version) {
        _options.SetFileVersion(version);
        return this;
    }

    /// <summary>Sets or clears Standard password security for generated PDF output.</summary>
    internal PdfDocument Encryption(PdfStandardEncryptionOptions? encryption) {
        EnsureGeneratedDocument();
        _options.SetEncryption(encryption);
        return this;
    }

    /// <summary>Sets Standard password security for generated PDF output.</summary>
    internal PdfDocument Encryption(string userPassword, string? ownerPassword = null, int permissions = PdfStandardEncryptionOptions.AllowAllPermissions) {
        EnsureGeneratedDocument();
        _options.SetEncryption(userPassword, ownerPassword, permissions);
        return this;
    }

    /// <summary>Sets PDF/A XMP identification metadata. This does not by itself certify PDF/A conformance.</summary>
    internal PdfDocument PdfAIdentification(PdfAIdentification? identification) {
        _options.SetPdfAIdentification(identification);
        return this;
    }

    /// <summary>Sets PDF/A XMP identification metadata. This does not by itself certify PDF/A conformance.</summary>
    internal PdfDocument PdfAIdentification(int part, string conformance) {
        _options.SetPdfAIdentification(part, conformance);
        return this;
    }

    /// <summary>Sets PDF/UA XMP identification metadata. This does not by itself certify PDF/UA conformance.</summary>
    internal PdfDocument PdfUaIdentification(PdfUaIdentification? identification) {
        _options.SetPdfUaIdentification(identification);
        return this;
    }

    /// <summary>Sets PDF/UA XMP identification metadata. This does not by itself certify PDF/UA conformance.</summary>
    internal PdfDocument PdfUaIdentification(int part = 1) {
        _options.SetPdfUaIdentification(part);
        return this;
    }

    /// <summary>Sets Factur-X/ZUGFeRD XMP extension metadata. This does not by itself certify e-invoice conformance.</summary>
    internal PdfDocument ElectronicInvoiceMetadata(PdfElectronicInvoiceMetadata? metadata) {
        _options.SetElectronicInvoiceMetadata(metadata);
        return this;
    }

    /// <summary>Sets Factur-X/ZUGFeRD XMP extension metadata. This does not by itself certify e-invoice conformance.</summary>
    internal PdfDocument ElectronicInvoiceMetadata(string conformanceLevel, string version = "1.0") {
        _options.SetElectronicInvoiceMetadata(conformanceLevel, version);
        return this;
    }

    /// <summary>Sets or clears the generated catalog output intent.</summary>
    internal PdfDocument OutputIntent(PdfOutputIntent? outputIntent) {
        _options.SetOutputIntent(outputIntent);
        return this;
    }

    /// <summary>Sets a generated catalog output intent from ICC profile bytes using the default sRGB output condition identifier.</summary>
    internal PdfDocument OutputIntent(byte[] iccProfile) {
        _options.SetOutputIntent(iccProfile);
        return this;
    }

    /// <summary>Sets a generated catalog output intent from ICC profile bytes.</summary>
    internal PdfDocument OutputIntent(byte[] iccProfile, string outputConditionIdentifier) {
        _options.SetOutputIntent(iccProfile, outputConditionIdentifier);
        return this;
    }

    /// <summary>Sets a generated catalog output intent from ICC profile bytes using the default sRGB output condition identifier.</summary>
    internal PdfDocument OutputIntent(byte[] iccProfile, PdfOutputIntentPolicy policy) {
        _options.SetOutputIntent(iccProfile, policy);
        return this;
    }

    /// <summary>Sets a generated catalog output intent from ICC profile bytes.</summary>
    internal PdfDocument OutputIntent(byte[] iccProfile, string outputConditionIdentifier, PdfOutputIntentPolicy policy) {
        _options.SetOutputIntent(iccProfile, outputConditionIdentifier, policy);
        return this;
    }

    /// <summary>Sets the generated catalog output intent to OfficeIMO's built-in sRGB IEC61966-2.1 ICC profile.</summary>
    internal PdfDocument SrgbOutputIntent() {
        _options.SetSrgbOutputIntent();
        return this;
    }

    /// <summary>Sets the generated tagged-PDF groundwork mode.</summary>
    internal PdfDocument TaggedStructure(PdfTaggedStructureMode mode) {
        _options.SetTaggedStructureMode(mode);
        return this;
    }

    /// <summary>Emits catalog-level tagged-PDF markers without claiming full tagged-content generation.</summary>
    internal PdfDocument TaggedPdfCatalogMarkers() {
        _options.EnableTaggedPdfCatalogMarkers();
        return this;
    }

    /// <summary>Sets or clears the generated catalog document language, for example "en-US".</summary>
    internal PdfDocument Language(string? language) {
        _options.SetLanguage(language);
        return this;
    }

    /// <summary>Sets or clears the generated text hyphenation callback used for long unspaced tokens.</summary>
    internal PdfDocument TextHyphenation(OfficeIMO.Drawing.OfficeTextHyphenationCallback? callback) {
        _options.SetTextHyphenation(callback);
        return this;
    }

    /// <summary>Uses or clears an immutable first-party word hyphenation dictionary.</summary>
    internal PdfDocument TextHyphenationDictionary(OfficeIMO.Drawing.OfficeTextHyphenationLexicon? dictionary) {
        _options.UseTextHyphenationDictionary(dictionary);
        return this;
    }

    /// <summary>Sets or clears the generated text line-break callback used for long unspaced tokens.</summary>
    internal PdfDocument TextLineBreaks(Func<string, IReadOnlyList<int>>? callback) {
        _options.SetTextLineBreaks(callback);
        return this;
    }

    /// <summary>Sets or clears the generated catalog page mode.</summary>
    internal PdfDocument CatalogPageMode(PdfCatalogPageMode? pageMode) {
        _options.SetCatalogPageMode(pageMode);
        return this;
    }

    /// <summary>Sets or clears the generated catalog page layout.</summary>
    internal PdfDocument CatalogPageLayout(PdfCatalogPageLayout? pageLayout) {
        _options.SetCatalogPageLayout(pageLayout);
        return this;
    }

    /// <summary>Sets generated catalog page mode and page layout viewer hints.</summary>
    internal PdfDocument CatalogView(PdfCatalogPageMode? pageMode = null, PdfCatalogPageLayout? pageLayout = null) {
        _options.SetCatalogView(pageMode, pageLayout);
        return this;
    }

    /// <summary>Sets the generated catalog open action to a page destination.</summary>
    internal PdfDocument OpenAction(
        int pageNumber = 1,
        double? destinationTop = null,
        PdfOpenActionDestinationMode destinationMode = PdfOpenActionDestinationMode.Xyz,
        double? destinationLeft = null,
        double? destinationBottom = null,
        double? destinationRight = null) {
        _options.SetOpenAction(pageNumber, destinationTop, destinationMode, destinationLeft, destinationBottom, destinationRight);
        return this;
    }

    /// <summary>Enables generated catalog page labels that match the configured page-number style and start number.</summary>
    internal PdfDocument PageLabels(string? prefix = null) {
        _options.SetPageLabels(true, prefix);
        return this;
    }

    /// <summary>Enables or disables generated catalog page labels.</summary>
    internal PdfDocument PageLabels(bool include, string? prefix = null) {
        _options.SetPageLabels(include, prefix);
        return this;
    }

    /// <summary>Adds a generated catalog page-label rule beginning at the specified one-based document page.</summary>
    internal PdfDocument PageLabelRange(int startPageNumber, PdfPageNumberStyle style, int startNumber = 1, string? prefix = null) {
        _options.AddPageLabelRange(startPageNumber, style, startNumber, prefix);
        return this;
    }

    /// <summary>Sets or clears generated catalog viewer preferences.</summary>
    internal PdfDocument ViewerPreferences(PdfViewerPreferencesOptions? preferences) {
        _options.SetViewerPreferences(preferences);
        return this;
    }

    /// <summary>Configures generated catalog viewer preferences.</summary>
    internal PdfDocument ViewerPreferences(System.Action<PdfViewerPreferencesOptions> configure) {
        _options.ConfigureViewerPreferences(configure);
        return this;
    }

    /// <summary>Sets or clears the generated catalog URI base used by viewers to resolve relative URI actions.</summary>
    internal PdfDocument CatalogUriBase(string? uriBase) {
        _options.SetCatalogUriBase(uriBase);
        return this;
    }

    /// <summary>Sets or clears the generated AcroForm default text alignment emitted through /Q.</summary>
    internal PdfDocument AcroFormDefaultTextAlignment(PdfFormFieldTextAlignment? alignment) {
        _options.SetAcroFormDefaultTextAlignment(alignment);
        return this;
    }

    /// <summary>Configures common PDF/UA-1 groundwork without enabling formal compliance profile generation.</summary>
    internal PdfDocument ConfigurePdfUaGroundwork(string language = "en-US") {
        _options.ConfigurePdfUaGroundwork(language);
        return this;
    }

    /// <summary>Configures common PDF/UA-1 or PDF/UA-2 groundwork without enabling formal compliance profile generation.</summary>
    internal PdfDocument ConfigurePdfUaGroundwork(PdfComplianceProfile profile, string language = "en-US") {
        _options.ConfigurePdfUaGroundwork(profile, language);
        return this;
    }

    /// <summary>Configures common PDF/A-2, PDF/A-3, or PDF/A-4 groundwork without enabling formal compliance profile generation.</summary>
    internal PdfDocument ConfigurePdfAGroundwork(PdfComplianceProfile profile, string language = "en-US") {
        _options.ConfigurePdfAGroundwork(profile, language);
        return this;
    }

    /// <summary>Adds an embedded file associated with the generated PDF catalog.</summary>
    internal PdfDocument AttachFile(PdfEmbeddedFile file) {
        _options.AddEmbeddedFile(file);
        return this;
    }

    /// <summary>Adds an embedded file associated with the generated PDF catalog.</summary>
    internal PdfDocument AttachFile(
        string fileName,
        byte[] data,
        string? mimeType = null,
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Unspecified,
        string? description = null) {
        _options.AddEmbeddedFile(new PdfEmbeddedFile(fileName, data, mimeType, relationship, description));
        return this;
    }

    /// <summary>Adds the canonical Factur-X/ZUGFeRD CrossIndustryInvoice XML payload and matching XMP extension metadata.</summary>
    internal PdfDocument AttachFacturXInvoiceXml(
        byte[] ciiXml,
        string? conformanceLevel = null,
        string version = "1.0",
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Data,
        string? description = "Factur-X/ZUGFeRD invoice XML") {
        _options.AddFacturXInvoiceXml(ciiXml, conformanceLevel, version, relationship, description);
        return this;
    }

    /// <summary>Adds the canonical Factur-X/ZUGFeRD CrossIndustryInvoice XML file and matching XMP extension metadata.</summary>
    internal PdfDocument AttachFacturXInvoiceXmlFile(
        string ciiXmlPath,
        string? conformanceLevel = null,
        string version = "1.0",
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Data,
        string? description = "Factur-X/ZUGFeRD invoice XML") {
        _options.AddFacturXInvoiceXmlFile(ciiXmlPath, conformanceLevel, version, relationship, description);
        return this;
    }

    /// <summary>Configures common PDF/A-3 Factur-X/ZUGFeRD groundwork without enabling formal compliance profile generation.</summary>
    internal PdfDocument ConfigureFacturXGroundwork(
        byte[] ciiXml,
        string? conformanceLevel = null,
        string version = "1.0",
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Data,
        string? description = "Factur-X/ZUGFeRD invoice XML") {
        _options.ConfigureFacturXGroundwork(ciiXml, conformanceLevel, version, relationship, description);
        return this;
    }

    /// <summary>Configures common PDF/A-3 Factur-X/ZUGFeRD groundwork from a CrossIndustryInvoice XML file.</summary>
    internal PdfDocument ConfigureFacturXGroundworkFile(
        string ciiXmlPath,
        string? conformanceLevel = null,
        string version = "1.0",
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Data,
        string? description = "Factur-X/ZUGFeRD invoice XML") {
        _options.ConfigureFacturXGroundworkFile(ciiXmlPath, conformanceLevel, version, relationship, description);
        return this;
    }

    /// <summary>Configures common PDF/A-3 e-invoice groundwork for Factur-X or ZUGFeRD without enabling formal compliance profile generation.</summary>
    internal PdfDocument ConfigureElectronicInvoiceGroundwork(
        PdfComplianceProfile profile,
        byte[] ciiXml,
        string? conformanceLevel = null,
        string version = "1.0",
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Data,
        string? description = "Factur-X/ZUGFeRD invoice XML") {
        _options.ConfigureElectronicInvoiceGroundwork(profile, ciiXml, conformanceLevel, version, relationship, description);
        return this;
    }

    /// <summary>Configures common PDF/A-3 e-invoice groundwork for Factur-X or ZUGFeRD from a CrossIndustryInvoice XML file.</summary>
    internal PdfDocument ConfigureElectronicInvoiceGroundworkFile(
        PdfComplianceProfile profile,
        string ciiXmlPath,
        string? conformanceLevel = null,
        string version = "1.0",
        PdfAssociatedFileRelationship relationship = PdfAssociatedFileRelationship.Data,
        string? description = "Factur-X/ZUGFeRD invoice XML") {
        _options.ConfigureElectronicInvoiceGroundworkFile(profile, ciiXmlPath, conformanceLevel, version, relationship, description);
        return this;
    }

    /// <summary>Sets document-wide default text styling used by following page-flow content.</summary>
    internal PdfDocument DefaultTextStyle(System.Action<PdfTextStyleBuilder> style) {
        Guard.NotNull(style, nameof(style));
        var compose = new PdfTextStyleBuilder(_options);
        style(compose);
        return this;
    }

    /// <summary>Sets document-wide default text styling from a reusable text style object.</summary>
    internal PdfDocument DefaultTextStyle(PdfTextStyle style) {
        Guard.NotNull(style, nameof(style));
        style.Clone().ApplyTo(_options);
        return this;
    }

    /// <summary>Embeds a TrueType font file for a generated standard-font slot in this document.</summary>
    internal PdfDocument EmbedStandardFont(PdfStandardFont font, byte[] data, string? fontName = null) {
        _options.EmbedStandardFont(font, data, fontName);
        return this;
    }

    /// <summary>Embeds a TrueType font file from disk for a generated standard-font slot in this document.</summary>
    internal PdfDocument EmbedStandardFont(PdfStandardFont font, string path, string? fontName = null) {
        _options.EmbedStandardFont(font, path, fontName);
        return this;
    }

    /// <summary>Uses a caller-supplied TrueType font family as the generated document's default font family.</summary>
    internal PdfDocument UseFontFamily(
        string familyName,
        byte[] regular,
        byte[]? bold = null,
        byte[]? italic = null,
        byte[]? boldItalic = null) {
        _options.UseFontFamily(familyName, regular, bold, italic, boldItalic);
        return this;
    }

    /// <summary>Uses a reusable caller-supplied TrueType font family as the generated document's default font family.</summary>
    internal PdfDocument UseFontFamily(PdfEmbeddedFontFamily fontFamily) {
        _options.UseFontFamily(fontFamily);
        return this;
    }

    /// <summary>Registers a planned embedded-font fallback set for generated rich text runs.</summary>
    internal PdfDocument RegisterEmbeddedFontFallbacks(PdfEmbeddedFontFallbackSet fallbackSet) {
        _options.RegisterEmbeddedFontFallbacks(fallbackSet);
        return this;
    }

    /// <summary>Applies OfficeIMO's built-in generated-text fallback groups.</summary>
    internal PdfDocument UseTextFallbacks(PdfTextFallbackFeatures features = PdfTextFallbackFeatures.Default) {
        _options.UseTextFallbacks(features);
        return this;
    }

    /// <summary>
    /// Prepares a document composed from converted text: the fallback fonts its settings allow are added when the chosen
    /// font does not cover the text, and a character no font covers becomes a visible, reported mark.
    /// </summary>
    internal PdfDocument CoverConvertedText(System.Threading.CancellationToken cancellationToken) {
        if (_options.TextFallbacks == PdfTextFallbackFeatures.None) return this;
        _options.SubstituteUncoveredText = true;
        if (_options.ResourcePolicy.AllowSystemFontEmbedding && AnalyzeTextEncoding(cancellationToken).Count > 0)
            _options.UseTextFallbacks(_options.TextFallbacks);
        return this;
    }

    /// <summary>Configures dependency-free generated-text shaping and an optional host-provided shaping seam.</summary>
    internal PdfDocument UseTextShaping(PdfTextShapingMode mode, IOfficeTextShapingProvider? provider = null) {
        _options.SetTextShapingMode(mode);
        _options.SetTextShapingProvider(provider);
        return this;
    }

    /// <summary>Registers generated-text fallback fonts from installed system font families without requiring callers to choose PDF font slots.</summary>
    internal PdfDocument UseEmbeddedFontFallbacksFromSystem(string? familyNames, int maxFallbackFonts = 2) {
        _options.UseEmbeddedFontFallbacksFromSystem(familyNames, maxFallbackFonts);
        return this;
    }

    /// <summary>Uses caller-supplied TrueType font files as the generated document's default font family.</summary>
    internal PdfDocument UseFontFamily(
        string familyName,
        string regularPath,
        string? boldPath = null,
        string? italicPath = null,
        string? boldItalicPath = null) {
        _options.UseFontFamily(familyName, regularPath, boldPath, italicPath, boldItalicPath);
        return this;
    }

    /// <summary>Sets the document-wide default paragraph style used by paragraphs that do not provide an explicit style.</summary>
    internal PdfDocument DefaultParagraphStyle(PdfParagraphStyle style) {
        Guard.NotNull(style, nameof(style));
        OptionsToChange.DefaultParagraphStyle = style;
        return this;
    }

    /// <summary>Sets the document-wide default table style used by tables that do not provide an explicit style.</summary>
    internal PdfDocument DefaultTableStyle(PdfTableStyle style) {
        Guard.NotNull(style, nameof(style));
        OptionsToChange.DefaultTableStyle = style;
        return this;
    }

    /// <summary>Sets the document-wide default table style from a supported Word table style name.</summary>
    internal PdfDocument DefaultTableStyle(string wordTableStyleName) {
        OptionsToChange.DefaultTableStyle = PdfTableStyles.FromWordTableStyle(wordTableStyleName);
        return this;
    }

    /// <summary>Sets the document-wide default style for a built-in heading level.</summary>
    internal PdfDocument DefaultHeadingStyle(int level, PdfHeadingStyle style) {
        Guard.NotNull(style, nameof(style));
        _options.SetDefaultHeadingStyle(level, style);
        return this;
    }
}
