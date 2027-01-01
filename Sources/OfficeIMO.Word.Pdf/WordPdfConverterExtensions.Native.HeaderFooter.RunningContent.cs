using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static bool RequiresNativeRunningStory(WordHeaderFooter? story) => story != null &&
        (story.Node().Elements().Any(element => element.IsW("tbl") || element.ModelDescendants("tbl").Any()) ||
        EnumerateNativeRunningFootnoteReferences(story).Any() ||
        NativeRunningStoryUsesSectionPageCount(story) ||
        story.Node().Elements().Any(element => element.DescendantsSkippingExtLst(WordXml.A, "graphicData")
            .Any(data => data.Attr("uri") == "http://schemas.openxmlformats.org/drawingml/2006/diagram")));

    /// <summary>The story's paragraphs: each top-level paragraph, then the paragraphs inside it or inside other top-level content.</summary>
    private static IEnumerable<OfficeXmlNode> EnumerateNativeRunningStoryParagraphs(WordHeaderFooter story) {
        foreach (OfficeXmlNode element in story.Node().Elements()) {
            if (element.IsW("p")) yield return element;
            foreach (OfficeXmlNode paragraph in element.ModelDescendants("p")) yield return paragraph;
        }
    }

    private static bool NativeRunningStoryUsesSectionPageCount(WordHeaderFooter? story) => story != null &&
        EnumerateNativeRunningStoryParagraphs(story)
            .Any(paragraph => GetNativeHeaderFooterVisibleTextRuns(story.Document.ParagraphView(paragraph))
                .Any(item => item.IsField && item.Text == "{sectionpages}"));

    private static IEnumerable<WordHeaderFooter> EnumerateNativeActiveRunningStories(WordSection section) =>
        new WordHeaderFooter?[] { section.ResolveDefaultHeader(), section.ResolveDefaultFooter(),
            section.PageSetup.DifferentFirstPage ? section.ResolveFirstHeader() : null,
            section.PageSetup.DifferentFirstPage ? section.ResolveFirstFooter() : null,
            section.DocumentOddEvenSettingEnabled ? section.ResolveEvenHeader() : null,
            section.DocumentOddEvenSettingEnabled ? section.ResolveEvenFooter() : null }
        .Where(story => story != null).Cast<WordHeaderFooter>();

    private static bool UsesNativeSectionPageCounts(WordSection section) =>
        EnumerateNativeActiveRunningStories(section).Any(NativeRunningStoryUsesSectionPageCount);

    private static bool UsesNativeRunningHeader(WordSection section, WordPdfExportOptions? options) => UsesNativeRunningStories(section, options, false,
        section.ResolveDefaultHeader(), section.PageSetup.DifferentFirstPage ? section.ResolveFirstHeader() : null,
        section.DocumentOddEvenSettingEnabled ? section.ResolveEvenHeader() : null);

    private static bool UsesNativeRunningFooter(WordSection section, WordPdfExportOptions? options) => UsesNativeRunningStories(section, options, true,
        section.ResolveDefaultFooter(), section.PageSetup.DifferentFirstPage ? section.ResolveFirstFooter() : null,
        section.DocumentOddEvenSettingEnabled ? section.ResolveEvenFooter() : null);

    private static bool UsesNativeRunningStories(WordSection section, WordPdfExportOptions? options, bool isFooter, params WordHeaderFooter?[] variants) {
        // Required table/field stories retain rich flow for every active sibling.
        // The paragraph renderer qualifies non-intersecting fixed page anchors;
        // other mixed/nested boxes retain bounded flow with approximation reports.
        if (variants.Any(RequiresNativeRunningStory)) return true;
        bool hasNumberedParagraph = false;
        bool hasParagraph = false;
        bool ordinaryStoriesSupported = !HasNativeRunningStoryOverrides(options?.PdfOptions, isFooter);
        global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options, (0D, 0D));
        double width = GetNativePageSize(section, options).Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints();
        foreach (WordHeaderFooter? story in variants) {
            if (story == null) continue;
            hasParagraph |= !story.Node().HasChildren();
            ordinaryStoriesSupported &= story.Node().Elements().All(element => element.IsW("p") ||
                WordDocument.IsParagraphNeighborMarker(element) ||
                element.IsW("sdt") && IsNativeParagraphOnlyRunningBlock(element));
            // Without a required table/field story, retain the established simple
            // projection unless every text box can keep its own anchored frame.
            // It preserves its distinct presentation override contract.
            if (story.Node().Elements().Any(element => element.HasDescendant(WordXml.W, "txbxContent")) &&
                !CanPlaceNativeRunningStoryTextBoxes(story, section, options)) return false;
            foreach (OfficeXmlNode source in EnumerateNativeRunningStoryParagraphs(story)) {
                // Text-box paragraphs flow inside their own frames.
                if (source.Ancestor(WordXml.W, "txbxContent").Exists) continue;
                WordParagraph paragraph = story.Document.ParagraphView(source);
                hasParagraph = true;
                // Inline pictures retain their measured line height; supported
                // qualified anchors retain paragraph/page placement without
                // reserving their paint frame as flowing header/footer content.
                // Anchored shape groups keep their own placement in the story's drawing layers.
                bool placedGroups = CanPlaceNativeRunningShapeGroups(GetNativePageSize(section, options), paragraph, section, options);
                ordinaryStoriesSupported &= source.Descendants(WordXml.W, "drawing")
                    .All(drawing => IsNativePlacedRunningTextBoxDrawing(drawing) || IsNativeRunningPictureDrawing(drawing, section, options, margins) ||
                        IsNativeRunningInlineShapeDrawing(drawing) ||
                        IsNativeRunningFloatingShapeDrawing(drawing) && CanPlaceNativeRunningFloatingShape(drawing, paragraph, section, options) ||
                        placedGroups && IsNativeShapeGroupDrawing(drawing)) &&
                    source.Descendants(WordXml.W, "pict").All(picture => IsNativePlacedRunningTextBoxFallback(picture) ||
                        IsNativeRunningVmlPicture(picture) || IsNativeRunningFloatingVmlPicture(picture, section, options, margins) || IsNativeHeaderWatermarkPicture(picture) || IsNativeRunningFloatingShapeFallback(picture) || IsNativeRunningInlineShapeFallback(picture) ||
                        placedGroups && IsNativeShapeGroupFallback(picture)) &&
                    source.Descendants(WordXml.W, "object").All(embedded => IsNativeRunningVmlPicture(embedded) ||
                        IsNativeRunningFloatingVmlPicture(embedded, section, options, margins)) &&
                    source.Descendants(WordXml.Mc, "AlternateContent").All(alternate => IsNativePlacedRunningTextBoxAlternate(alternate) ||
                        IsNativeRunningInlineShapeAlternate(alternate) ||
                        IsNativeRunningFloatingShapeAlternate(alternate) && alternate.Elements(WordXml.Mc, "Choice")
                            .SelectMany(choice => choice.Descendants(WordXml.W, "drawing"))
                            .All(drawing => CanPlaceNativeRunningFloatingShape(drawing, paragraph, section, options)) ||
                        placedGroups && IsNativeShapeGroupAlternate(alternate)) && !HasNativePageBreakBefore(paragraph);
                WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
                hasNumberedParagraph |= info?.MarkerVisible == true;
                var style = CreateNativeParagraphStyle(paragraph);
                if (info.HasValue) ApplyNativeInlineListIndent(paragraph, style);
                // Keep the established bounded simple-story export for indents
                // that cannot leave both paragraph-flow text frames positive.
                // Admission switches every paragraph in every active variant.
                // A paragraph without text only holds its line and anchors, which need no text frame.
                if (!LeavesNativeTextFrame(style, width) &&
                    (info?.MarkerVisible == true || GetNativeRuns(paragraph).Any(run => IsNativeRenderableTextRun(run, paragraph)))) return false;
            }
        }
        return hasNumberedParagraph || (hasParagraph && ordinaryStoriesSupported);
    }

    private static bool LeavesNativeTextFrame(PdfCore.PdfParagraphStyle style, double width) {
        double textWidth = width - style.IndentStart.ToPoints() - style.IndentEnd.ToPoints();
        double firstLineWidth = textWidth - style.FirstLineIndent.ToPoints();
        return textWidth > 0D && firstLineWidth > 0D && !double.IsInfinity(textWidth) && !double.IsInfinity(firstLineWidth);
    }

    /// <summary>Drops the indents of an empty header or footer paragraph when they would leave its line no width.</summary>
    private static void ClearNativeUnusableRunningIndents(PdfCore.PdfParagraphStyle style, WordSection? section, WordPdfExportOptions? options) {
        if (section == null || LeavesNativeTextFrame(style, GetNativeFootnoteSectionWidth(section, options))) return;
        style.IndentStart = style.IndentEnd = style.FirstLineIndent = OfficeLength.Zero;
    }

    /// <summary>Every text box of the story is anchored with a frame the placed route reproduces.</summary>
    private static bool CanPlaceNativeRunningStoryTextBoxes(WordHeaderFooter story, WordSection section, WordPdfExportOptions? options) {
        global::OfficeIMO.OfficePageSize pageSize = GetNativePageSize(section, options);
        foreach (OfficeXmlNode source in EnumerateNativeRunningStoryParagraphs(story)) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            bool insideBox = source.Ancestor(WordXml.W, "txbxContent").Exists;
            if (!source.HasDescendant(WordXml.W, "txbxContent")) continue;
            // Nested boxes and boxes anchored in table cells keep the bounded flow.
            if (insideBox || source.Ancestor(WordXml.W, "tc").Exists) return false;
            WordParagraph paragraph = story.Document.ParagraphView(source);
            // Text boxes inside a shape group are drawn with the group, so a placeable group covers them.
            if (DrawsNativeRunningGroupTextBoxes(pageSize, paragraph, section, options)) continue;
            if (!TryCollectNativePlacedRunningTextBoxes(pageSize, paragraph, GetNativeRuns(paragraph), section, options, out _, out _))
                return false;
        }
        return true;
    }

    /// <summary>
    /// Every DrawingML shape group of a header or footer paragraph stands in its line or keeps its fixed placement.
    /// Groups that would flow or cannot be drawn keep the story on its established simple projection.
    /// So do groups with a field in text that is not laid out: a stored copy of it would not count the pages.
    /// </summary>
    private static bool CanPlaceNativeRunningShapeGroups(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph, WordSection section, WordPdfExportOptions? options) {
        if (!paragraph.Node().Descendants(WordXml.W, "drawing").Any(IsNativeShapeGroupDrawing)) return false;
        List<WordParagraph> runs = GetNativeRuns(paragraph);
        // Hidden groups are neither painted nor counted, so they never block placement. A VML group
        // keeps the simple route, which reports it as not drawn before the conversion report is taken.
        List<NativeShapeGroupSource> sources = EnumerateNativeVisibleShapeGroups(paragraph, runs).ToList();
        if (sources.Any(source => source.Legacy.Exists)) return false;
        int groups = sources.Count;
        var style = new PdfCore.PdfParagraphStyle();
        int imageCount = 0;
        bool flowed = false;
        var laidOut = new HashSet<OfficeXmlNode>();
        IReadOnlyList<PdfCore.IPdfBlock> RecordText(IReadOnlyList<WordParagraph> paragraphs, double width) {
            if (paragraphs.Count > 0) laidOut.Add(paragraphs[0].Node().Ancestor(WordXml.W, "txbxContent"));
            return SkipNativeGroupText(paragraphs, width);
        }
        // A read-only projection: keep its warnings out of the real operation.
        WordPdfExportOptions projection = (options ?? new WordPdfExportOptions()).CloneForProjection();
        Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> inline = CreateNativeInlineObjects(paragraph, runs, projection, ref imageCount, textWidth: null,
            supported: paragraph._document.EquationOccurrences(paragraph.Node()).Count == 0, () => null, fontMap: null, layOutText: RecordText);
        ProjectNativeParagraphShapeGroups(pageSize, paragraph, runs, projection, style,
            _ => flowed = true, ref imageCount, runningStory: true, anchorSection: section, inlineObjects: inline, layOutText: RecordText);
        if (projection.Warnings.Any(warning => warning.Code == "native-shape-group-vml-fallback")) laidOut.Clear();
        if (sources.SelectMany(source => source.Group.Descendants(WordXml.W, "txbxContent")).Any(content => HasNativeGroupTextField(content) && !laidOut.Contains(content))) return false;
        return !flowed && (style.AnchoredCanvas?.Items.Count ?? 0) + sources.Count(source => inline.ContainsKey(source.Drawing)) == groups;
    }

    /// <summary>The simple header and footer projection has no shape group route, so it reports each story's groups as omitted.</summary>
    private static void RecordNativeRunningShapeGroupDiagnostics(WordSection section, WordPdfExportOptions? options,
        bool mapsHeader, bool mapsFooter) {
        if (options == null) return;
        if (!mapsHeader) {
            Record(section.ResolveDefaultHeader(), "default header");
            if (section.PageSetup.DifferentFirstPage) Record(section.ResolveFirstHeader(), "first header");
            if (section.DocumentOddEvenSettingEnabled) Record(section.ResolveEvenHeader(), "even header");
        }
        if (!mapsFooter) {
            Record(section.ResolveDefaultFooter(), "default footer");
            if (section.PageSetup.DifferentFirstPage) Record(section.ResolveFirstFooter(), "first footer");
            if (section.DocumentOddEvenSettingEnabled) Record(section.ResolveEvenFooter(), "even footer");
        }

        void Record(WordHeaderFooter? story, string source) {
            OfficeXmlNode root = story?.Node() ?? default;
            if (root.IsNone) return;
            int groups = 0;
            foreach (OfficeXmlNode element in root.ModelDescendants("p")) {
                WordParagraph paragraph = story!.Document.ParagraphView(element);
                // The groups the rich route would paint; the selected branch holds one copy of each.
                groups += EnumerateNativeVisibleShapeGroups(paragraph, GetNativeRuns(paragraph)).Count();
            }
            if (groups == 0) return;
            AddNativeExportWarning(options, "native-header-footer-shape-group-unsupported", source,
                groups == 1 ? "A shape group in this header or footer is not drawn. Groups placed relative to the page or paragraph are drawn; margin-relative and VML-only groups are not yet."
                    : $"{groups} shape groups in this header or footer are not drawn. Groups placed relative to the page or paragraph are drawn; margin-relative and VML-only groups are not yet.");
        }
    }

    /// <summary>
    /// Every text box of a header or footer paragraph sits in a shape group that keeps its fixed placement, so the
    /// group draws the boxes with their frames, fills and pictures.
    /// </summary>
    private static bool DrawsNativeRunningGroupTextBoxes(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph, WordSection? section,
        WordPdfExportOptions? options) {
        if (section == null) return false;
        List<OfficeXmlNode> contents = paragraph.Node().Descendants(WordXml.W, "txbxContent").ToList();
        return contents.Count > 0 &&
            contents.All(content => IsNativeShapeGroupMember(content)) &&
            CanPlaceNativeRunningShapeGroups(pageSize, paragraph, section, options);
    }

    private static bool HasNativeGroupTextField(OfficeXmlNode content) =>
        content.HasDescendant(WordXml.W, "fldSimple") || content.HasDescendant(WordXml.W, "instrText");

    private static bool IsNativeShapeGroupMember(OfficeXmlNode node) =>
        node.Ancestors().Any(ancestor => IsNativeShapeGroupElement(ancestor) || ancestor.Is(WordXml.V, "group"));

    private static bool IsNativeShapeGroupDrawing(OfficeXmlNode drawing) =>
        drawing.DescendantsSkippingExtLst(WordXml.A, "graphicData").Any(data => data.Elements().Any(IsNativeShapeGroupElement));


    // Word stores a VML copy of a DrawingML group as the compatibility fallback.
    private static bool IsNativeShapeGroupFallback(OfficeXmlNode picture) =>
        picture.Ancestor(WordXml.Mc, "Fallback").Parent is { Exists: true } alternate &&
        alternate.Is(WordXml.Mc, "AlternateContent") && IsNativeShapeGroupAlternate(alternate);

    private static bool IsNativeShapeGroupAlternate(OfficeXmlNode alternate) =>
        alternate.Elements(WordXml.Mc, "Choice").Any() &&
        alternate.Elements(WordXml.Mc, "Choice").All(choice => choice.HasDescendant(WordXml.W, "drawing") &&
            choice.Descendants(WordXml.W, "drawing").All(IsNativeShapeGroupDrawing));

    // A single floating shape, such as a rule under the header, keeps its anchored placement in the story's drawing
    // layer, as it does in the body. The story's text keeps out of the room of a shape that it wraps.
    private static bool IsNativeRunningFloatingShapeDrawing(OfficeXmlNode drawing) =>
        drawing.Child(WordXml.Wp, "anchor").Exists && !drawing.HasDescendant(WordXml.W, "txbxContent") &&
        drawing.DescendantsSkippingExtLst(WordXml.A, "graphicData").Any(data => data.Elements()
            .Any(child => child.NamespaceUri == NativeWordShapeNamespace && child.LocalName == "wsp"));

    /// <summary>A shape or group without text that stands in the header or footer's text like a character.</summary>
    private static bool IsNativeRunningInlineShapeDrawing(OfficeXmlNode drawing) =>
        drawing.Child(WordXml.Wp, "inline").Exists && !drawing.HasDescendant(WordXml.W, "txbxContent") &&
        (IsNativeShapeGroupDrawing(drawing) || drawing.DescendantsSkippingExtLst(WordXml.A, "graphicData").Any(data => data.Elements()
            .Any(child => child.NamespaceUri == NativeWordShapeNamespace && child.LocalName == "wsp")));

    private static bool IsNativeRunningInlineShapeFallback(OfficeXmlNode picture) =>
        picture.Ancestor(WordXml.Mc, "Fallback").Parent is { Exists: true } alternate &&
        alternate.Is(WordXml.Mc, "AlternateContent") && IsNativeRunningInlineShapeAlternate(alternate);

    private static bool IsNativeRunningInlineShapeAlternate(OfficeXmlNode alternate) =>
        alternate.Elements(WordXml.Mc, "Choice").Any() &&
        alternate.Elements(WordXml.Mc, "Choice").All(choice => choice.HasDescendant(WordXml.W, "drawing") &&
            choice.Descendants(WordXml.W, "drawing").All(IsNativeRunningInlineShapeDrawing));

    // Only a shape whose anchor resolves to a page position floats; any other keeps the established projection.
    private static bool CanPlaceNativeRunningFloatingShape(OfficeXmlNode drawing, WordParagraph paragraph, WordSection section,
        WordPdfExportOptions? options) =>
        WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout) &&
        TryReadNativeShapeExclusion(drawing, layout, (layout.WidthPoints, layout.HeightPoints), out _) &&
        TryResolveNativeAnchoredImageGeometry(paragraph._document, drawing, layout, section, GetNativePageSize(section, options),
            // The section margins alone: header expansion asks this admission again.
            GetNativeMargins(section, options, (0D, 0D)),
            layout.WidthPoints, layout.HeightPoints, out _);

    private static bool IsNativeRunningFloatingShapeFallback(OfficeXmlNode picture) =>
        picture.Ancestor(WordXml.Mc, "Fallback").Parent is { Exists: true } alternate &&
        alternate.Is(WordXml.Mc, "AlternateContent") && IsNativeRunningFloatingShapeAlternate(alternate);

    private static bool IsNativeRunningFloatingShapeAlternate(OfficeXmlNode alternate) =>
        alternate.Elements(WordXml.Mc, "Choice").Any() &&
        alternate.Elements(WordXml.Mc, "Choice").All(choice => choice.HasDescendant(WordXml.W, "drawing") &&
            choice.Descendants(WordXml.W, "drawing").All(IsNativeRunningFloatingShapeDrawing));

    private static bool IsNativePlacedRunningTextBoxDrawing(OfficeXmlNode drawing) =>
        drawing.HasDescendant(WordXml.W, "txbxContent") || drawing.Ancestor(WordXml.W, "txbxContent").Exists;

    // Word stores a VML copy of each text box as the compatibility fallback.
    private static bool IsNativePlacedRunningTextBoxFallback(OfficeXmlNode picture) =>
        picture.Ancestor(WordXml.Mc, "Fallback").Exists && picture.HasDescendant(WordXml.W, "txbxContent") ||
        picture.Ancestor(WordXml.W, "txbxContent").Exists;

    private static bool IsNativePlacedRunningTextBoxAlternate(OfficeXmlNode alternate) =>
        alternate.HasDescendant(WordXml.W, "txbxContent") &&
        alternate.Elements(WordXml.Mc, "Choice").All(choice => choice.Descendants(WordXml.W, "drawing").All(IsNativePlacedRunningTextBoxDrawing));

    /// <summary>Marks a position between paragraphs, such as a bookmark or tracked range end, and draws nothing.</summary>
    // Word's page-number galleries wrap the footer paragraph in a block content
    // control. Its paragraphs flow like direct story paragraphs.
    private static bool IsNativeParagraphOnlyRunningBlock(OfficeXmlNode block) =>
        block.WChild("sdtContent") is { Exists: true } content && content.HasChildren() &&
        content.Elements().All(child => child.IsW("p") || WordDocument.IsParagraphNeighborMarker(child) ||
            child.IsW("sdt") && IsNativeParagraphOnlyRunningBlock(child));

    private static bool IsNativeRunningFloatingVmlPicture(OfficeXmlNode picture, WordSection section,
        WordPdfExportOptions? options, global::OfficeIMO.OfficeInsets margins) {
        OfficeXmlNode[] shapes = picture.Elements(WordXml.V, "shape").ToArray();
        return shapes.Length == 1 && IsNativeFloatingVmlPicture(shapes[0]) &&
            picture.Elements().All(child => child.Is(WordXml.V, "shapetype") || child == shapes[0] ||
                picture.IsW("object") && child.LocalName == "OLEObject") &&
            TryReadNativeFloatingPictureLayout(shapes[0], out WordDrawingLayoutInfo layout) &&
            TryResolveNativeAnchoredImageSource(section._document, shapes[0], section, GetNativePageSize(section, options), margins,
                layout.WidthPoints, layout.HeightPoints, out _, out _, out _, out _);
    }

    private static bool IsNativeRunningPictureDrawing(OfficeXmlNode drawing, WordSection section,
        WordPdfExportOptions? options, global::OfficeIMO.OfficeInsets margins) {
        OfficeXmlNode inline = drawing.Child(WordXml.Wp, "inline");
        OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
        OfficeXmlNode graphicData = inline.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData");
        if (graphicData.IsNone) graphicData = anchor.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData");
        if (graphicData.Attr("uri") != "http://schemas.openxmlformats.org/drawingml/2006/picture" ||
            graphicData.Elements(WordXml.Pic, "pic").Count() != 1 ||
            drawing.Ancestors().Any(ancestor => ancestor.ContentControlLevel() == WordContentControlLevel.Run &&
                IsNativePictureControl(ancestor))) return false;
        if (inline.Exists) return anchor.IsNone;
        if (!WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout)) return false;
        if (layout.WrapKind == WordDrawingWrapKind.None)
            return TryResolveNativeAnchoredImagePlacement(section._document, drawing, layout, section, GetNativePageSize(section, options), margins,
                layout.WidthPoints, layout.HeightPoints, out _);
        return TryResolveNativeAnchoredImageSource(section._document, drawing, section, GetNativePageSize(section, options), margins,
            layout.WidthPoints, layout.HeightPoints, out _, out _, out _, out _);
    }

    /// <summary>
    /// Keeps caller-configured simple-story positioning and typography on the
    /// path that implements those overrides. Registered body font resources do
    /// not prevent source paragraphs from using running flow.
    /// </summary>
    private static bool HasNativeRunningStoryOverrides(PdfCore.PdfCreateOptions? options, bool isFooter) => options != null &&
        (isFooter
            ? options.PageSetup.Footer.Offset.ToPoints() != PdfDefaultRunningOffset || options.PageSetup.Footer.HasExplicitStandardFont || options.PageSetup.Footer.FontFamily != null ||
                options.PageSetup.Footer.FontSize.ToPoints() != 9D || options.PageSetup.Footer.Color.HasValue || options.PageSetup.Footer.Alignment != global::OfficeIMO.OfficeAlignment.Center
            : options.PageSetup.Header.Offset.ToPoints() != PdfDefaultRunningOffset || options.PageSetup.Header.HasExplicitStandardFont || options.PageSetup.Header.FontFamily != null ||
                options.PageSetup.Header.FontSize.ToPoints() != 9D || options.PageSetup.Header.Color.HasValue || options.PageSetup.Header.Alignment != global::OfficeIMO.OfficeAlignment.Center);

    private static void ConfigureNativeRunningHeaderFooter(PdfCore.PdfPageBuilder page, WordSection section,
        WordPdfExportOptions? options, NativeFontMap fontMap,
        IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeDocumentDefaults defaults) {
        if (UsesNativeRunningHeader(section, options)) {
            double distance = checked((uint)(section.PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips())) / 20D;
            page.Header(header => {
                if (section.ResolveDefaultHeader() != null)
                    header.Content(CreateNativeRunningStory(section.ResolveDefaultHeader(), section, options, fontMap, listMarkers, defaults, false), global::OfficeIMO.OfficeLength.Points(distance));
                if (section.PageSetup.DifferentFirstPage && section.ResolveFirstHeader() != null)
                    header.FirstPageContent(CreateNativeRunningStory(section.ResolveFirstHeader(), section, options, fontMap, listMarkers, defaults, false), global::OfficeIMO.OfficeLength.Points(distance));
                if (section.DocumentOddEvenSettingEnabled && section.ResolveEvenHeader() != null)
                    header.EvenPagesContent(CreateNativeRunningStory(section.ResolveEvenHeader(), section, options, fontMap, listMarkers, defaults, false), global::OfficeIMO.OfficeLength.Points(distance));
            });
            ReserveNativeEmptyRunningContentDistances(page.Options, isHeader: true, section.ResolveDefaultHeader(),
                section.PageSetup.DifferentFirstPage ? section.ResolveFirstHeader() : null,
                section.DocumentOddEvenSettingEnabled ? section.ResolveEvenHeader() : null);
            if (!new[] { section.ResolveDefaultHeader(), section.PageSetup.DifferentFirstPage ? section.ResolveFirstHeader() : null,
                    section.DocumentOddEvenSettingEnabled ? section.ResolveEvenHeader() : null }.Any(RequiresNativeRunningStory))
                page.Options.AllowRunningContentTextFallback(isHeader: true);
        } else ConfigureNativeImplicitRunningStories(page, section, options, fontMap, listMarkers, defaults, isFooter: false);
        if (UsesNativeRunningFooter(section, options)) {
            double distance = checked((uint)(section.PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())) / 20D;
            page.Footer(footer => {
                if (section.ResolveDefaultFooter() != null)
                    footer.Content(CreateNativeRunningStory(section.ResolveDefaultFooter(), section, options, fontMap, listMarkers, defaults, true), global::OfficeIMO.OfficeLength.Points(distance));
                if (section.PageSetup.DifferentFirstPage && section.ResolveFirstFooter() != null)
                    footer.FirstPageContent(CreateNativeRunningStory(section.ResolveFirstFooter(), section, options, fontMap, listMarkers, defaults, true), global::OfficeIMO.OfficeLength.Points(distance));
                if (section.DocumentOddEvenSettingEnabled && section.ResolveEvenFooter() != null)
                    footer.EvenPagesContent(CreateNativeRunningStory(section.ResolveEvenFooter(), section, options, fontMap, listMarkers, defaults, true), global::OfficeIMO.OfficeLength.Points(distance));
            });
            ReserveNativeEmptyRunningContentDistances(page.Options, isHeader: false, section.ResolveDefaultFooter(),
                section.PageSetup.DifferentFirstPage ? section.ResolveFirstFooter() : null,
                section.DocumentOddEvenSettingEnabled ? section.ResolveEvenFooter() : null);
            RetainNativeTextFreeFooterProjection(page.Options, section.ResolveDefaultFooter(), listMarkers, fontMap,
                PdfCore.PdfRunningContentVariant.Default);
            if (section.PageSetup.DifferentFirstPage)
                RetainNativeTextFreeFooterProjection(page.Options, section.ResolveFirstFooter(), listMarkers, fontMap,
                    PdfCore.PdfRunningContentVariant.FirstPage);
            if (section.DocumentOddEvenSettingEnabled)
                RetainNativeTextFreeFooterProjection(page.Options, section.ResolveEvenFooter(), listMarkers, fontMap,
                    PdfCore.PdfRunningContentVariant.EvenPages);
            if (!new[] { section.ResolveDefaultFooter(), section.PageSetup.DifferentFirstPage ? section.ResolveFirstFooter() : null,
                    section.DocumentOddEvenSettingEnabled ? section.ResolveEvenFooter() : null }.Any(RequiresNativeRunningStory))
                page.Options.AllowRunningContentTextFallback(isHeader: false);
        } else ConfigureNativeImplicitRunningStories(page, section, options, fontMap, listMarkers, defaults, isFooter: true);
        if (options?.EffectiveMargins != null) return;
        // A negative margin fixes the body edge, so the running story never pushes it.
        if (section.PageSetup.Margins.Top.GetValueOrDefault().ToPoints() < 0D) page.Options.OverlapBodyWithRunningContent(isHeader: true);
        if (section.PageSetup.Margins.Bottom.GetValueOrDefault().ToPoints() < 0D) page.Options.OverlapBodyWithRunningContent(isHeader: false);
    }

    private static Func<PdfCore.PdfRunningContentContext, Action<PdfCore.PdfContentBuilder>> CreateNativeRunningStory(
        WordHeaderFooter? story, WordSection section, WordPdfExportOptions? options, NativeFontMap fontMap,
        IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeDocumentDefaults defaults, bool isFooter,
        bool includeGeneratedPageNumber = true, bool geometryOnly = false) {
        defaults = defaults with { RunningStoryHasDisallowedTextBoxPeers = HasNativeRunningStoryPeerConstraint(story, defaults) };
        // A control around the paragraphs of a page-number gallery doesn't take part in the layout, so a frame in it is placed like any other.
        IReadOnlyList<WordElement> elements = story == null ? Array.Empty<WordElement>()
            : CollapseNativeParagraphElements(ExpandNativeHeaderFooterStructuredBlocks(story));
        if (story != null && !isFooter && AddsNativePageBackgroundParagraph(section._document, options))
            elements = elements.Append(WordConverterNodes.ParagraphView(section._document, CreateNativeDetachedBodyElement(section._document, "p"))).ToArray();
        RecordNativeRunningStoryJoinDiagnostics(elements, listMarkers, defaults, fontMap, options);
        // Running callbacks are evaluated while the PDF is written, after the
        // operation report is captured. Discover approximation diagnostics now.
        if (story != null) {
            var tableRunStyles = new Dictionary<OfficeXmlNode, NativeTableRunStyleDefaults>();
            if (defaults.Hyphenation != null)
                foreach (WordTable table in EnumerateNativeStructuredContentElements(elements, 0).OfType<WordTable>())
                    foreach ((WordParagraph paragraph, NativeTableRunStyleDefaults runStyle) in
                        EnumerateNativeTableParagraphs(table, defaults, options?.PdfOptions?.HasExplicitDefaultTableStyle == true))
                        tableRunStyles[paragraph.ParagraphNode] = runStyle;
            foreach (OfficeXmlNode source in EnumerateNativeRunningStoryParagraphs(story)) {
                WordParagraph paragraph = story.Document.ParagraphView(source);
                List<WordParagraph> runs = GetNativeRuns(paragraph);
                // Resolving a run records a language that has no hyphenation patterns.
                if (defaults.Hyphenation != null) {
                    tableRunStyles.TryGetValue(source, out NativeTableRunStyleDefaults tableRunStyle);
                    foreach (WordParagraph run in runs.Where(run => !IsNativeHiddenTextRun(run, paragraph)))
                        ResolveNativeTextRunStyle(run, paragraph, tableRunStyle, defaults, fontMap);
                }
                // The boxes of table cells are reported with the cells.
                if (source.Ancestors().Any(owner => owner.IsW("txbxContent") || owner.IsW("tc"))) continue;
                // Box frames are qualified from geometry and paint, not from the
                // paragraph's text, so field results cannot change the decision.
                if (!TryCollectNativePlacedRunningTextBoxes(GetNativePageSize(section, options), paragraph, runs, section, options, out _, out _,
                        defaults with { RunningContentSection = section }))
                    RecordNativeMixedTextBoxDiagnostic(paragraph, runs, options, "header/footer paragraph");
            }
        }
        if (story != null && !geometryOnly) RecordNativeDeferredEquations(story.Document, EnumerateNativeRunningStoryParagraphs(story), section, options, defaults, fontMap);
        // A text-free source footer owns blank geometry; its generated number
        // keeps the established text projection and physical margin. Missing
        // variants have no native story and must not acquire an exclusion.
        bool addPageNumber = includeGeneratedPageNumber && isFooter && options?.IncludePageNumbers == true &&
            GetNativeHeaderFooterText(story, listMarkers, fontMap) is { HasPageTokens: false };
        WordHeaderFooterResolutionSnapshot? resolutionSnapshot = WordHeaderFooterResolutionSnapshot.Current(section._document);
        WordDocument sourceDocument = section._document;
        WordDocument originalDocument = options?.ConversionSource ?? sourceDocument;
        WordPdfMarkupView trackedChangeView = CurrentNativeTrackedChangeView;
        NativeReviewMarkup? reviewMarkup = CurrentNativeReviewMarkup;
        NativeStyleReferences? styleReferences = CurrentNativeStyleReferences;
        NativeContentControlNames? controlNames = NativeContentControlNameState.Value;
        int tableDepth = story == null ? 0 : DeepestNativeTable(story.Node());
        WordSection storySection = tableDepth == 0 ? section : GetNativeRunningStorySection(story!, section);
        return context => content => RunWithNativeTableStack(tableDepth, () => {
            // Running stories materialize while the PDF is written. Their source
            // document must still be open; report that contract plainly.
            if (sourceDocument.IsDisposed || originalDocument.IsDisposed)
                throw new ObjectDisposedException(nameof(WordDocument),
                    "The source Word document was disposed before its PDF was written. Save or write the PDF before disposing the document.");
            using IDisposable? resolutionScope = resolutionSnapshot?.Use();
            using IDisposable trackedChangeScope = UseNativeTrackedChangeView(trackedChangeView);
            using IDisposable reviewMarkupScope = UseNativeReviewMarkup(reviewMarkup);
            using IDisposable styleReferenceScope = UseNativeStyleReferences(styleReferences);
            using IDisposable runningContentScope = new NativeRunningContentRestore(context);
            using IDisposable controlNameScope = UseNativeContentControlNames(controlNames);
            options?.CancellationToken.ThrowIfCancellationRequested();
            // Header and footer stories lay out on one page, so positioned frames can float there.
            var flow = new NativeSpacingCollapseFlow(new NativePdfColumnFlow(content,
                new global::OfficeIMO.OfficePageSize(context.PageWidth, context.PageHeight)) { SupportsPositionedTables = true }, defaults, preserveInitialSpacingBefore: true);
            NativeDocumentDefaults runningDefaults = defaults with { RunningContentContext = context, RunningContentSection = section };
            if (geometryOnly) {
                for (int index = 0; index < elements.Count; index++) {
                    if (elements[index] is not WordParagraph paragraph) continue;
                    PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, runningDefaults, fontMap);
                    if (ShouldSuppressNativeContextualSpacingBefore(paragraph)) style.SpacingBefore = OfficeLength.Zero;
                    if (index + 1 < elements.Count && ShouldSuppressNativeContextualSpacingAfter(paragraph, elements[index + 1] as WordParagraph))
                        style.SpacingAfter = OfficeLength.Zero;
                    RenderNativeEmptyParagraph(flow, paragraph, style, runningDefaults, fontMap);
                }
                return true;
            }
            if (story != null && !story.Node().HasChildren())
                RenderNativeImplicitRunningParagraph(flow, story, runningDefaults, fontMap);
            NativeNoteNumbering notes = defaults.NoteNumbering?.CreateRunningReferenceSnapshot(section)
                ?? new NativeNoteNumbering(section._document, options);
            notes.BeginSection(section);
            var destinations = new Dictionary<OfficeXmlNode, string>();
            int rejectedJoinUntil = -1;
            for (int index = 0; index < elements.Count; index++) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (TryRenderNativeParagraphFrame(flow, elements, ref index,
                    paragraph => listMarkers.TryGetValue(paragraph, out var frameMarker) ? frameMarker : null,
                    notes, options, context.ContentWidth.ToPoints(), runningDefaults, fontMap)) continue;
                if (TryRenderNativeJoinedParagraphs(flow, elements, ref index, ref rejectedJoinUntil,
                    paragraph => listMarkers.TryGetValue(paragraph, out var joinedMarker) ? joinedMarker : null,
                    notes, options, runningDefaults, fontMap)) continue;
                RenderNativeElement(flow, elements[index], section,
                    paragraph => listMarkers.TryGetValue(paragraph, out var marker) ? marker : null,
                    Array.Empty<int>(), notes, options, NativeTableOfContentsEntry.None, destinations,
                    elements[index] is WordTable && storySection != section
                        ? GetNativeSectionTextWidth(storySection, GetNativePageSize(storySection, options), options)
                        : context.ContentWidth.ToPoints(), runningDefaults, fontMap,
                    index + 1 < elements.Count ? elements[index + 1] : null);
            }
            if (addPageNumber)
                content.Paragraph(paragraph => paragraph.AddText(FormatNativeRunningPageTokens(
                    GetNativePageNumberFormat(options), context, null)), global::OfficeIMO.OfficeAlignment.Right);
            return true;
        });
    }

    /// <summary>
    /// The section that a header or footer comes from. Word sizes the tables of a story for that section, and sections that
    /// take the story over show them with the same columns, also where their own text has another width.
    /// </summary>
    private static WordSection GetNativeRunningStorySection(WordHeaderFooter story, WordSection section) {
        IReadOnlyList<WordSection> sections = section._document.Sections;
        for (int index = sections.ToList().IndexOf(section); index >= 0; index--) {
            WordPageSetup setup = sections[index].PageSetup;
            foreach (OfficeHeaderFooterKind kind in new[] { OfficeHeaderFooterKind.Default, OfficeHeaderFooterKind.First, OfficeHeaderFooterKind.Even })
                if (setup.GetHeader(kind)?.Node() == story.Node() || setup.GetFooter(kind)?.Node() == story.Node()) return sections[index];
        }
        return section;
    }

    /// <summary>Word for Mac anchors a page background in a paragraph of its own, in the default style, at the end of every header.</summary>
    private static bool AddsNativePageBackgroundParagraph(WordDocument document, WordPdfExportOptions? options) =>
        !UsesNativeWindowsEdition(options) && document.BodyNode().Parent.WChild("background").Exists;

    private static void RecordNativeRunningStoryJoinDiagnostics(IReadOnlyList<WordElement> elements,
        IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeDocumentDefaults defaults,
        NativeFontMap fontMap, WordPdfExportOptions? options) {
        if (options == null) return;
        for (int index = 0; index < elements.Count; index++) {
            if (elements[index] is WordTable table) {
                RecordNativeRunningTableJoinDiagnostics(table, listMarkers, defaults, fontMap, options);
                continue;
            }
            if (!TryGetNativeParagraphJoinChain(elements, index, out var paragraphs, out int lastIndex)) continue;
            if (!CanJoinNativeParagraphChain(paragraphs,
                paragraph => listMarkers.TryGetValue(paragraph, out var marker) ? marker : null, defaults, fontMap))
                AddNativeExportWarning(options, "native-hidden-paragraph-join-unsupported", "header/footer",
                    "Hidden paragraph marks beside lists, headings, decorated paragraphs, flow breaks or objects retain separate PDF paragraph boundaries.");
            index = lastIndex;
        }
    }

    private static void RecordNativeRunningTableJoinDiagnostics(WordTable table,
        IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeDocumentDefaults defaults,
        NativeFontMap fontMap, WordPdfExportOptions options, int depth = 0) {
        EnsureNativeTableDepth(depth);
        TableLayout layout = TableLayoutCache.GetLayout(table);
        NativeTableStyleDefaults tableStyle = GetNativeTableStyleDefaults(table, defaults,
            options.PdfOptions?.HasExplicitDefaultTableStyle == true);
        int columnCount = GetNativeTableColumnCount(layout);
        int headerRows = GetNativeTableVisualHeaderRowCount(table, layout.Rows.Count,
            GetNativeTableRepeatedHeaderRowCount(table, layout.Rows.Count));
        int footerStart = table.ConditionalFormattingLastRow == true && layout.Rows.Count > headerRows
            ? layout.Rows.Count - 1 : layout.Rows.Count;
        for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            int column = GetNativeTableRowStartColumn(layout, rowIndex);
            foreach (WordTableCell cell in layout.Rows[rowIndex]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                int span = GetNativeCellColumnSpan(cell);
                if (!IsNativeVerticalMergeContinuation(cell)) {
                    NativeTableStyleDefaults cellStyle = GetNativeTableCellStyleDefaults(table, tableStyle,
                        rowIndex, column, span, columnCount, headerRows, footerStart);
                    List<WordElement> elements = EnumerateNativeTableCellElements(cell).ToList();
                    int rejectedCellJoinUntil = -1;
                    for (int index = 0; index < elements.Count; index++) {
                        if (elements[index] is WordTable nested) {
                            RecordNativeRunningTableJoinDiagnostics(nested, listMarkers, defaults, fontMap, options, depth + 1);
                        } else if (elements[index] is WordParagraph) {
                            // Use the renderer's eligibility, including effective
                            // conditional styles and caller-configured typography.
                            index = GetNativeJoinedCellParagraphEnd(elements, index, ref rejectedCellJoinUntil,
                                paragraph => listMarkers.TryGetValue(paragraph, out var marker) ? marker : null,
                                defaults, cellStyle, fontMap, options);
                        }
                    }
                }
                column += span;
            }
        }
    }

    /// <summary>The page whose header or footer is being drawn.</summary>
    private static readonly AsyncLocal<PdfCore.PdfRunningContentContext?> NativeRunningContentScope = new();

    private sealed class NativeRunningContentRestore : IDisposable {
        private readonly PdfCore.PdfRunningContentContext? _previous = NativeRunningContentScope.Value;

        internal NativeRunningContentRestore(PdfCore.PdfRunningContentContext context) => NativeRunningContentScope.Value = context;

        public void Dispose() => NativeRunningContentScope.Value = _previous;
    }

    private static List<WordParagraph> GetNativeRunningContentRuns(WordParagraph paragraph, PdfCore.PdfRunningContentContext? context) {
        if (context == null || paragraph.Node().IsNone) return GetNativeRuns(paragraph);
        List<WordParagraph> content = CollectNativeRunningContentRuns(paragraph, context);
        // The page draws the watermark behind everything; its paragraph keeps only its own content.
        for (int index = content.Count - 1; index >= 0; index--) {
            WordParagraph run = content[index];
            List<OfficeXmlNode> children = run.EffectiveRunContentNodes().Where(child => !child.IsW("rPr")).ToList();
            if (children.RemoveAll(IsNativeHeaderWatermarkPicture) == 0) continue;
            if (children.Count == 0) content.RemoveAt(index);
            else content[index] = CreateNativeRunContentView(run, children);
        }
        return content;
    }

    private static List<WordParagraph> CollectNativeRunningContentRuns(WordParagraph paragraph, PdfCore.PdfRunningContentContext context) {
        var serialized = new List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>();
        if (!TryBuildNativeHeaderFooterParagraphText(paragraph, out _, out _, serialized, context)) return GetNativeRuns(paragraph, includeInlineContentControls: true);
        var runs = new List<WordParagraph>(serialized.Count);
        foreach (var item in serialized) {
            OfficeXmlNode sourceParagraph = item.Run.Ancestor(WordXml.W, "p");
            OfficeXmlNode markupRun = ApplyNativeTrackedChangeMarkup(item.Run, item.Run, item.IsField);
            WordParagraph source = paragraph._document.RunView(sourceParagraph.Exists ? sourceParagraph : paragraph.Node(), markupRun, item.Run.Ancestor(WordXml.W, "hyperlink"));
            if (item.IsField) {
                OfficeXmlNode textNode = WordConverterNodes.CreateDetachedPreservedText(item.Text, source.Node());
                runs.Add(CreateNativeRunContentView(source, new[] { textNode }));
            } else if (item.SourceChild.Exists) {
                runs.AddRange(ProjectNativeSymbolRun(CreateNativeRunContentView(source, new[] { GetNativeMarkupChild(item.Run, markupRun, item.SourceChild) })));
            }
        }
        return runs;
    }

    /// <summary>
    /// The copy of a run's child in the markup of that run. A picture is recognized by its element, so every reading of the
    /// paragraph has to find the same one.
    /// </summary>
    private static OfficeXmlNode GetNativeMarkupChild(OfficeXmlNode run, OfficeXmlNode markupRun, OfficeXmlNode child) {
        if (run == markupRun || child.Parent != run) return child;
        int index = run.Elements().Where(element => !element.IsW("rPr")).TakeWhile(element => element != child).Count();
        OfficeXmlNode copy = markupRun.Elements().Where(element => !element.IsW("rPr")).ElementAtOrDefault(index);
        return copy.Exists ? copy : child;
    }

    private static string FormatNativeRunningPageTokens(string text, PdfCore.PdfRunningContentContext context, PdfCore.PdfPageNumberStyle? style) =>
        text.Replace("{page}", context.FormatCurrentPageNumber(style))
            .Replace("{pages}", context.FormatPageNumber(context.TotalPages, style))
            .Replace("{sectionpages}", context.FormatPageNumber(context.SectionPages, style))
            .Replace("{documentpages}", context.FormatPageNumber(context.DocumentPages, style));
}
