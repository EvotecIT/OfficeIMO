using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static void RenderNativeElement(INativePdfFlow pdf, WordElement element, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, IReadOnlyList<int> footnoteNumbers, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap = null, WordElement? nextElement = null) {
            nativeFontMap ??= new NativeFontMap();
            switch (element) {
                case WordParagraph paragraph:
                    RenderNativeParagraph(pdf, paragraph, getMarker(paragraph), getMarker, footnoteNumbers, footnoteNumbersById, options, headingDestinations,
                        contentWidth.HasValue && nativeFontMap.MathFonts != null && paragraph.Node().HasDescendant(WordXml.M, "oMath") ? nativeDefaults with { EquationWidth = contentWidth } : nativeDefaults,
                        nativeFontMap, nextElement as WordParagraph);
                    if (ShouldSuppressNativeContextualSpacingAfter(paragraph, nextElement as WordParagraph) &&
                        pdf is NativeSpacingCollapseFlow collapseFlow)
                        collapseFlow.RetainSuppressedSpacingAfter((CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap).SpacingAfter?.ToPoints()));
                    break;
                case WordTableOfContents tableOfContent when ShowsNativeStoredEntries(tableOfContent):
                    // Entries with page references are drawn as stored, with the pages of their bookmarks. Field pagination lays out
                    // this same content, so its page numbers match the exported pages.
                    RenderNativeStructuredBlockContent(pdf, tableOfContent.Document, tableOfContent.SdtBlockNode(), activeSection, getMarker,
                        footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth,
                        skipCanvasOnlyVmlParagraphs: false, nativeDefaults, nativeFontMap!);
                    break;
                case WordTableOfContents tableOfContent:
                    WordParagraph? title = tableOfContent.TitleParagraph;
                    if (title != null) {
                        RenderNativeParagraph(pdf, title, null, getMarker, Array.Empty<int>(), footnoteNumbersById,
                            options, headingDestinations, nativeDefaults, nativeFontMap, null);
                    }
                    // An untitled table stays untitled: Word adds no heading above the entries.
                    RenderNativeTableOfContents(pdf, tableOfContent,
                        tableOfContentsEntries.TryGetValue(tableOfContent.SdtBlockNode(), out IReadOnlyList<NativeTableOfContentsEntry>? listed) ? listed : Array.Empty<NativeTableOfContentsEntry>(), contentWidth, nativeDefaults, nativeFontMap);
                    break;
                case WordTable table:
                    RenderNativeTable(pdf, table, getMarker, footnoteNumbersById, options, contentWidth, nativeDefaults, nativeFontMap);
                    break;
                case WordImage image:
                    RenderNativeImage(pdf, image, options: options, source: "body image");
                    break;
                case WordHyperlink link:
                    RenderNativeHyperlink(pdf, link, nativeDefaults.BookmarkTargets);
                    break;
                case WordBreak wordBreak:
                    RenderNativeBreak(pdf, wordBreak, options);
                    break;
                case WordShape shape:
                    int shapePictures = 0;
                    RenderNativeShape(pdf, shape, options, ref shapePictures);
                    break;
                case WordCoverPage coverPage:
                    RenderNativeCoverPage(pdf, coverPage, activeSection, getMarker, footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth, nativeDefaults, nativeFontMap);
                    break;
                case WordStructuredDocumentTag structuredDocumentTag:
                    RenderNativeStructuredDocumentTag(pdf, structuredDocumentTag, activeSection, getMarker, footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth, nativeDefaults, nativeFontMap);
                    break;
                case WordWatermark:
                    break;
                case WordEmbeddedDocument:
                    if (options != null) {
                        AddNativeExportWarning(
                            options,
                            "native-body-embedded-document-unsupported",
                            "body",
                            "Embedded documents in Word body content are not mapped by the OfficeIMO PDF engine yet.");
                    }

                    break;
                default:
                    if (options != null) {
                        AddNativeExportWarning(
                            options,
                            "native-body-element-unsupported",
                            "body",
                            "Word body element '" + element.GetType().Name + "' is not mapped by the OfficeIMO PDF engine yet.");
                    }

                    break;
            }
        }

        private static void RenderNativeBreak(INativePdfFlow pdf, WordBreak wordBreak, WordPdfExportOptions? options) {
            if (wordBreak.BreakType == WordBreakType.Page) {
                // A paragraph that ends a section before one starting on a new page lets the section break
                // start that page, so its page break adds none of its own.
                OfficeXmlNode paragraph = wordBreak.Paragraph.Node();
                if (paragraph.WChild("pPr").WChild("sectPr").Exists && NextNativeSectionStartsOnNewPage(wordBreak.Paragraph._document, paragraph, options)) return;
                pdf.PageBreak(preserveEmptyPage: true);
            } else if (wordBreak.BreakType == WordBreakType.Column) {
                pdf.ColumnBreak();
            }
        }

        private static void RenderNativeParagraph(INativePdfFlow pdf, WordParagraph paragraph, (int Level, string Marker)? marker, Func<WordParagraph, (int Level, string Marker)?> getMarker, IReadOnlyList<int> footnoteNumbers, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap, WordParagraph? nextParagraph) {
            RenderNativeParagraphContent(pdf, paragraph, marker, getMarker, footnoteNumbers, footnoteNumbersById, options,
                headingDestinations, nativeDefaults, nativeFontMap, nextParagraph, out NativeTrailingCharts trailingCharts);
            // An inline chart that follows text in the same paragraph wraps below that text, as in Word.
            RenderNativeRunCharts(pdf, trailingCharts.Drawings, trailingCharts.Align, 2D, trailingCharts.SpacingAfter, null,
                trailingCharts.KeepWithNext);
        }

        private readonly struct NativeTrailingCharts {
            internal NativeTrailingCharts(IReadOnlyList<OfficeDrawing> drawings, global::OfficeIMO.OfficeAlignment align,
                double spacingAfter, bool keepWithNext) {
                Drawings = drawings;
                Align = align;
                SpacingAfter = spacingAfter;
                KeepWithNext = keepWithNext;
            }

            internal IReadOnlyList<OfficeDrawing> Drawings { get; }
            internal global::OfficeIMO.OfficeAlignment Align { get; }
            internal double SpacingAfter { get; }
            internal bool KeepWithNext { get; }
        }

        private static void RenderNativeParagraphContent(INativePdfFlow pdf, WordParagraph paragraph, (int Level, string Marker)? marker, Func<WordParagraph, (int Level, string Marker)?> getMarker, IReadOnlyList<int> footnoteNumbers, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap, WordParagraph? nextParagraph, out NativeTrailingCharts trailingCharts) {
            trailingCharts = new NativeTrailingCharts(Array.Empty<OfficeDrawing>(), default, 0D, false);
            if (paragraph == null) {
                return;
            }

            // A formatted section terminator is editable metadata, not a separate blank body line.
            if (IsSectionMarkOnly(paragraph.Node())) {
                if (nativeDefaults.RunningContentContext == null) RenderNativeParagraphBookmarks(pdf, paragraph);
                RecordNativeParagraphBarTabDiagnostics(paragraph, options, "section terminator", omitted: true);
                return;
            }

            // Headers and footers have no pages or columns to break; their content flows on.
            if (nativeDefaults.RunningContentContext == null && TryRenderNativeParagraphFlowBreaks(pdf, paragraph, marker, getMarker, footnoteNumbersById,
                options, headingDestinations, nativeDefaults, nativeFontMap, nextParagraph)) return;

            if (HasNativePageBreakBefore(paragraph)) {
                RenderNativePageBreakBefore(pdf, paragraph, nativeDefaults);
            }

            List<WordParagraph> runs = nativeDefaults.RunningContentContext == null
                ? GetNativeRuns(paragraph, includeInlineContentControls: true)
                : GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext);
            WordParagraph? currentChartRun = runs.FirstOrDefault(run =>
                run.RunNode() == paragraph.RunNode() && !IsNativeHiddenTextRun(run, paragraph) && GetNativeChart(run) != null);
            RecordNativeBodyParagraphDiagnostics(paragraph, options, "body paragraph", mapsCheckBoxes: true, mapsFormFields: true, mapsPictureControls: true, mapsRepeatingSections: true, mapsSmartArt: true);
            IReadOnlyList<OfficeXmlNode> checkboxControls = nativeDefaults.RunningContentContext == null
                ? GetNativeCheckBoxControls(paragraph)
                    .Where(control => !CanProjectNativeInlineContentControl(control)).ToArray()
                : Array.Empty<OfficeXmlNode>();
            IReadOnlyList<OfficeXmlNode> formFieldControls = nativeDefaults.RunningContentContext == null
                ? GetNativeFormFieldControls(paragraph)
                    .Where(control => !CanProjectNativeInlineContentControl(control)).ToArray()
                : Array.Empty<OfficeXmlNode>();
            IReadOnlyList<OfficeXmlNode> repeatingSectionControls = GetNativeRepeatingSectionControls(paragraph)
                .ToArray();

            if (nativeDefaults.RunningContentContext == null) RenderNativeParagraphBookmarks(pdf, paragraph);

            List<WordTextBox> textBoxes = GetNativeVisibleTextBoxes(paragraph, runs);
            if (textBoxes.Count > 0 && nativeDefaults.RunningContentContext != null &&
                DrawsNativeRunningGroupTextBoxes(pdf.PageSize, paragraph, nativeDefaults.RunningContentSection, options)) textBoxes.Clear();
            PdfCore.PdfCanvasBlock? textBoxCanvas = null;
            var inlineBoxes = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
            int groupedImageCount = 0;
            List<OfficeDrawing> smartArtDrawings = PrepareNativeRunSmartArt(paragraph, runs, options,
                nativeDefaults.RunningContentContext == null ? "body paragraph SmartArt" : "header/footer SmartArt", ref groupedImageCount,
                isHeaderFooter: nativeDefaults.RunningContentContext != null,
                reportDiagnostics: nativeDefaults.RunningContentContext == null, fontMap: nativeFontMap);
            if (textBoxes.Count > 0) {
                RenderNativeSmartArt(pdf, smartArtDrawings, ResolveNativeParagraphAlign(paragraph, allowJustify: false));
                smartArtDrawings.Clear();
                if (TryRenderNativePlacedRunningTextBoxParagraph(pdf, paragraph, runs, marker, getMarker,
                        footnoteNumbersById, options, nativeDefaults, nativeFontMap, nextParagraph)) return;
                inlineBoxes = CreateNativeInlineBodyTextBoxes(pdf, paragraph, runs, getMarker, footnoteNumbersById, options,
                    nativeDefaults, nativeFontMap, ref groupedImageCount);
                if (!TryPrepareNativeBodyTextBoxCanvas(pdf, paragraph, runs, getMarker, footnoteNumbersById, options,
                        nativeDefaults, nativeFontMap, inlineBoxes, ref groupedImageCount, out textBoxCanvas, out List<WordParagraph> ownRuns)) {
                    RenderNativeMixedTextBoxes(pdf, paragraph, runs, marker, getMarker,
                        footnoteNumbersById, options, nativeDefaults, nativeFontMap, 0, nextParagraph);
                    return;
                }
                runs = ownRuns;
            }
            // The words in a box that stands in a line belong to the box, not to the paragraph.
            List<WordParagraph> lineRuns = runs;
            if (inlineBoxes.Count > 0) runs = runs.Where(run => !TryGetNativeInlineTextBox(inlineBoxes, run, out _, out _)).ToList();

            global::OfficeIMO.OfficeAlignment objectAlign = ResolveNativeParagraphAlign(paragraph, allowJustify: false);
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
            if (textBoxCanvas != null) style.AnchoredCanvas = textBoxCanvas;
            if (marker is { Marker.Length: 0 }) ApplyNativeMarkerlessListIndent(paragraph, style);
            bool inlineListMarker = marker is { Marker.Length: > 0 };
            if (inlineListMarker) {
                ApplyNativeInlineListIndent(paragraph, style);
                ApplyNativeInlineListMarkerAlignment(paragraph, marker!.Value.Marker, style, nativeDefaults, nativeFontMap);
            }
            bool hasEquationContent = paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0;
            // A paragraph with nothing but hidden equations is an empty one.
            bool onlyHiddenEquations = hasEquationContent && paragraph.Node().Descendants(WordXml.M, "oMath").All(equation => IsNativeHiddenEquation(paragraph._document, equation)) &&
                runs.All(run => IsNativeHiddenTextRun(run, paragraph) || run.EffectiveRunContentNodes().All(node => node.IsW("rPr")));
            if (onlyHiddenEquations) hasEquationContent = false;
            string content = onlyHiddenEquations ? string.Empty : hasEquationContent
                ? AppendNativeTextWithEquation(paragraph.Text, paragraph)
                : paragraph.IsHyperlink && paragraph.Hyperlink != null ? paragraph.Hyperlink.Text : paragraph.Text;
            if (nativeDefaults.RunningContentContext != null && !hasEquationContent)
                content = AppendNativeHeaderFooterFormControlText(string.Concat(runs.Select(run => run.Text)), paragraph, inlineFields: true) ?? string.Empty;
            if (inlineBoxes.Count > 0) content = string.Concat(runs.Select(run => run.Text));
            bool hasRenderableRuns = inlineBoxes.Count > 0 || runs.Any(run => IsNativeRenderableTextRun(run, paragraph) ||
                !IsNativeHiddenTextRun(run, paragraph) && HasNativeNoteContent(run, footnoteNumbersById, nativeDefaults));
            bool shouldRenderDirectContent = ShouldRenderNativeDirectText(paragraph, runs, content);
            string renderContent = hasRenderableRuns || shouldRenderDirectContent ? content : string.Empty;
            if (nativeDefaults.RunningContentContext != null && !hasRenderableRuns)
                ClearNativeUnusableRunningIndents(style, nativeDefaults.RunningContentSection, options);
            List<int> paragraphFootnoteNumbers = GetNativeParagraphFootnoteNumbers(paragraph, runs, footnoteNumbers, footnoteNumbersById);
            bool needsAnchorLine = style.AnchoredCanvas != null && !hasRenderableRuns &&
                string.IsNullOrEmpty(renderContent) && marker == null && paragraphFootnoteNumbers.Count == 0;
            if (ShouldSuppressNativeContextualSpacingAfter(paragraph, nextParagraph)) {
                style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            }
            if (ShouldSuppressNativeContextualSpacingBefore(paragraph)) style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            bool runningStory = nativeDefaults.RunningContentContext != null;
            // Inline charts and shapes in a paragraph with text flow with that text in source order.
            NativeGroupTextLayout? groupTextLayout = CreateNativeGroupTextLayout(pdf, nativeDefaults.RunningContentSection ?? paragraph.GetBodySection(),
                getMarker, footnoteNumbersById, options, nativeDefaults, nativeFontMap);
            Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> inlineObjects = CreateNativeInlineObjects(paragraph, runs, options, ref groupedImageCount,
                GetNativeSectionTextWidth(paragraph.GetBodySection() ?? nativeDefaults.RunningContentSection, pdf.PageSize, options),
                supported: !hasEquationContent &&
                (inlineBoxes.Count > 0 || runs.Any(run => IsNativeRenderableTextRun(run, paragraph) && !string.IsNullOrEmpty(run.Text) || EnumerateNativeInlineGroups(run).Any() ||
                        HasNativeDecoratedInlineObject(run, paragraph, nativeDefaults, nativeFontMap)) ||
                    !runs.Any(run => run.NativeShapes().Any(shape => CreateNativeHorizontalLineStyle(shape) != null)) && HasNativeExactLines(paragraph, nativeDefaults)),
                () => MeasureNativePictureLines(paragraph, runs, nativeDefaults, nativeFontMap, labelled: marker is { Marker.Length: > 0 }), nativeFontMap,
                layOutText: groupTextLayout);
            if (GetNativeChart(currentChartRun) is { } currentChart && inlineObjects.ContainsKey(currentChart.DrawingNode())) currentChartRun = null;
            // Every floating or unprojected shape of the paragraph is drawn, not only one in its first run.
            List<WordShape> blockShapes = runs.Where(run => !IsNativeHiddenTextRun(run, paragraph)).SelectMany(run => run.NativeShapes())
                .Where(shape => !inlineObjects.ContainsKey(GetNativeInlineShapeKey(shape))).ToList();
            bool objectOnly = !hasRenderableRuns && inlineObjects.Count == 0 && string.IsNullOrEmpty(renderContent) &&
                marker == null && paragraphFootnoteNumbers.Count == 0 && checkboxControls.Count == 0 &&
                formFieldControls.Count == 0 && repeatingSectionControls.Count == 0;
            NativeObjectParagraphSpacing? objectSpacing = objectOnly
                ? new NativeObjectParagraphSpacing(pdf, style, MeasureNativeEmptyParagraphLineHeight(paragraph, nativeDefaults, nativeFontMap),
                    (UsesModernNativeWordLayout(paragraph._document) ? runs.Where(run => !IsNativeHiddenTextRun(run, paragraph)) : new[] { paragraph.ParagraphMarkRunView() })
                        .Select(run => MeasureNativeInlineObjectLine(run, paragraph, nativeDefaults, nativeFontMap).LeadingBelow).DefaultIfEmpty().Max())
                : null;
            bool currentChartFollowsText = currentChartRun != null && IsNativeRunAfterVisibleText(runs, currentChartRun, paragraph);
            OfficeDrawing? directChartDrawing = PrepareNativeChart(GetNativeChart(currentChartRun), options, "body paragraph chart");
            List<OfficeDrawing> runChartDrawings = PrepareNativeRunCharts(runs, options, currentChartRun, paragraph,
                inlineObjects, out List<OfficeDrawing> followingChartDrawings);
            if (directChartDrawing != null && currentChartFollowsText) {
                followingChartDrawings.Insert(0, directChartDrawing);
                directChartDrawing = null;
            }
            if (followingChartDrawings.Count > 0) {
                // The charts take the paragraph's spacing after, since they end the paragraph.
                // They also end the keep-with-next chain that leads to the following paragraph.
                trailingCharts = new NativeTrailingCharts(followingChartDrawings, objectAlign, style.SpacingAfter?.ToPoints() ?? 0D,
                    style.KeepWithNext);
                style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            }
            bool renderedChart = directChartDrawing != null || runChartDrawings.Count > 0 || followingChartDrawings.Count > 0;
            if (directChartDrawing != null) {
                RenderNativeFlowObject(pdf, objectSpacing, flow => flow.Drawing(directChartDrawing, objectAlign,
                    spacingBefore: objectOnly ? 0D : 2D,
                    spacingAfter: 0D,
                    style: NativeChartDrawingStyle()));
            }

            bool renderedFlowObject = RenderNativeParagraphShapeGroups(pdf, paragraph, runs, objectAlign, options, style, ref groupedImageCount, objectSpacing,
                runningStory, nativeDefaults.RunningContentSection, inlineObjects,
                groupTextLayout);
            renderedFlowObject |= RenderNativeSmartArt(pdf, smartArtDrawings, objectAlign, objectSpacing);
            foreach (WordShape blockShape in blockShapes) {
                if (TryAddNativeAnchoredShape(pdf, blockShape, style, paragraph.GetBodySection() ?? nativeDefaults.RunningContentSection, options, ref groupedImageCount))
                    continue;
                bool renderedShape = RenderNativeShape(pdf, blockShape, options, ref groupedImageCount, spacingAfter: objectOnly ? 0D : 6D, paragraphSpacing: objectSpacing);
                renderedFlowObject |= renderedShape;
                if (!renderedShape && blockShape.Hidden != true && options != null)
                    AddNativeExportWarning(options, "native-mixed-drawable-unsupported", "body paragraph shape",
                        "A Word shape whose geometry the OfficeIMO PDF engine cannot build was left out.");
            }

            var inlineImages = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
            bool textOutsideRuns = marker != null || paragraphFootnoteNumbers.Count > 0 || checkboxControls.Count > 0 ||
                formFieldControls.Count > 0 || repeatingSectionControls.Count > 0;
            foreach (KeyValuePair<OfficeXmlNode, PdfCore.PdfTextRun> inlineImage in CreateNativeFlowInlineImages(paragraph, runs, !hasEquationContent, options,
                MeasureNativePictureLines(paragraph, runs, nativeDefaults, nativeFontMap, labelled: textOutsideRuns), groupedImageCount))
                inlineImages[inlineImage.Key] = inlineImage.Value;
            foreach (KeyValuePair<OfficeXmlNode, PdfCore.PdfTextRun> inlineObject in inlineObjects.Concat(inlineBoxes)) inlineImages[inlineObject.Key] = inlineObject.Value;
            renderedFlowObject |= RenderNativeParagraphImages(pdf, paragraph, runs, objectAlign, options, style, groupedImageCount, objectSpacing, inlineImages,
                nativeDefaults.RunningContentSection, runningStory);
            if (nativeDefaults.RunningContentContext == null) SetNativeWrappedAnchorCharacters(paragraph._document, style.AnchoredCanvas);
            needsAnchorLine = style.AnchoredCanvas != null && inlineImages.Count == 0 &&
                !runs.Any(run => IsNativeRenderableTextRun(run, paragraph) && (!string.IsNullOrWhiteSpace(run.Text) || run.Text.IndexOfAny(new[] { '\n', '\t' }) >= 0)) &&
                string.IsNullOrWhiteSpace(renderContent) && marker == null && paragraphFootnoteNumbers.Count == 0;
            RenderNativeRunCharts(pdf, runChartDrawings, objectAlign,
                objectOnly ? 0D : 2D, 0D, objectSpacing);
            if (objectSpacing?.Complete() == true) needsAnchorLine = false;

            if (!needsAnchorLine && marker == null && inlineBoxes.Count == 0 &&
                paragraphFootnoteNumbers.Count == 0 &&
                IsNativeHorizontalRuleParagraph(paragraph, runs, renderContent) &&
                !HasNativeMatchingRuleAfter(paragraph, GetNativeEffectiveParagraphBorders(paragraph)) &&
                CreateNativeHorizontalRuleStyle(paragraph, style, nativeDefaults, nativeFontMap) is { } horizontalRuleStyle) {
                RecordNativeParagraphBarTabDiagnostics(paragraph, options, "horizontal-rule paragraph", omitted: true);
                // Only the paragraph spacing collapses at a page or column start: it is the rule's own spacing
                // before, while the mark's line and the border space stay above the rule as its leading offset.
                double ruleSpacingBefore = pdf is NativeSpacingCollapseFlow collapse
                    ? collapse.ResolveSpacingBefore(style.SpacingBefore.GetValueOrDefault().ToPoints())
                    : style.SpacingBefore.GetValueOrDefault().ToPoints();
                horizontalRuleStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(Math.Max(0D, ruleSpacingBefore));
                RenderNativeBorderRule(pdf, horizontalRuleStyle, GetNativeEffectiveParagraphBorders(paragraph).Bottom);
                return;
            }

            // A list paragraph hidden with its mark shows no number either, so it takes no line.
            if (!needsAnchorLine && inlineImages.Count == 0 && !hasRenderableRuns && string.IsNullOrEmpty(renderContent) &&
                (marker == null || !ShouldRenderNativeEmptyParagraphLineBox(paragraph)) &&
                paragraphFootnoteNumbers.Count == 0 && checkboxControls.Count == 0 && formFieldControls.Count == 0 && repeatingSectionControls.Count == 0) {
                // A flow object already occupies this paragraph's line. A real empty
                // paragraph following it still contributes its own visible mark.
                if (renderedFlowObject || renderedChart) {
                    RecordNativeParagraphBarTabDiagnostics(paragraph, options, "object-only paragraph", omitted: true);
                    return;
                }
                RecordNativeParagraphBarTabDiagnostics(paragraph, options, "empty paragraph");
                RenderNativeEmptyParagraph(
                    pdf,
                    paragraph,
                    style,
                    nativeDefaults,
                    nativeFontMap);
                return;
            }

            RecordNativeParagraphBarTabDiagnostics(paragraph, options, "body paragraph");
            global::OfficeIMO.OfficeAlignment align = ResolveNativeDisplayMathAlign(paragraph) ?? ResolveNativeParagraphAlign(paragraph);
            global::OfficeIMO.OfficeColor? defaultColor = ResolveNativeParagraphDefaultColor(paragraph);
            int headingLevel = nativeDefaults.NoteContentSection != null ? 0 : GetHeadingLevel(paragraph);
            string headingText = !needsAnchorLine && headingLevel > 0 && marker == null
                ? GetNativeHeadingText(renderContent, runs, paragraph, nativeFontMap, hasEquationContent)
                : string.Empty;
            // A heading style without visible heading text still needs ordinary
            // paragraph flow for its pictures and other inline content.
            bool renderHeading = !string.IsNullOrWhiteSpace(headingText);
            runs = lineRuns;
            if (RenderNativeDocumentStartSpacing(pdf, paragraph, style.SpacingBefore.GetValueOrDefault().ToPoints())) {
                KeepNativeAnchorsAboveLeadingSpace(style, style.SpacingBefore.GetValueOrDefault().ToPoints());
                style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            } else {
                KeepNativeAnchorsAbovePreservedSpacing(pdf, style);
            }
            global::OfficeIMO.OfficeColor? headingColor = GetNativeHeadingColor(headingLevel, defaultColor);
            PdfCore.PdfParagraphStyle paragraphStyle = RenderNativeParagraphTopBorder(pdf, paragraph, style);
            PdfCore.PdfHorizontalRuleStyle? bottomBorderRuleStyle = CreateNativeBottomBorderRuleStyle(paragraph, paragraphStyle);
            if (bottomBorderRuleStyle != null) {
                if (ReferenceEquals(paragraphStyle, style)) paragraphStyle = style.Clone();
                paragraphStyle.SpacingAfter = OfficeLength.Zero;
            }
            PdfCore.PdfPanelStyle? panelStyle = renderHeading ? null : CreateNativeParagraphPanelStyle(paragraph, paragraphStyle);
            // A heading has no panel to hold the space of a bottom border that draws no line.
            double undrawnBorderSpace = renderHeading && marker == null && GetNativeEffectiveParagraphBorders(paragraph) is var headingBorders &&
                !HasNativeParagraphBorder(headingBorders) ? GetNativeUndrawnBorderSpace(paragraph, headingBorders.Bottom, next: true) : 0D;
            double? spacingBelowBorder = null;
            if (undrawnBorderSpace > 0D) {
                // The border space belongs to the paragraph, so the spacing after collapses below it.
                spacingBelowBorder = paragraphStyle.SpacingAfter?.ToPoints() ?? nativeDefaults.ParagraphSpacingAfter;
                if (ReferenceEquals(paragraphStyle, style)) paragraphStyle = style.Clone();
                paragraphStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(undrawnBorderSpace);
            }

            // Numbered headings retain paragraph flow but still own generated TOC destinations.
            if (paragraph.Node() is { Exists: true } headingSource && !GetNativeParagraphBookmarkNames(paragraph).Any() &&
                headingDestinations.TryGetValue(headingSource, out string? generatedDestinationName)) {
                pdf.Bookmark(generatedDestinationName);
            }
            if (renderHeading) {
                RenderNativeHeading(pdf, headingLevel, headingText,
                    builder => AddNativeParagraphContent(builder, paragraph, null, runs, hasRenderableRuns || inlineImages.Count > 0,
                        renderContent, paragraphFootnoteNumbers, footnoteNumbersById, options, nativeDefaults, nativeFontMap, inlineImages: inlineImages),
                    paragraphStyle.UseWordJustificationSpacing ? align : objectAlign,
                    headingColor, paragraph, paragraphStyle, nativeDefaults, nativeFontMap);
                if (bottomBorderRuleStyle != null) RenderNativeParagraphBottomBorder(pdf, bottomBorderRuleStyle, paragraph);
                if (spacingBelowBorder is { } headingSpacing) pdf.ParagraphSpacingAfter(headingSpacing);

                RenderNativeFormFields(pdf, formFieldControls, objectAlign);
                RenderNativeCheckBoxes(pdf, checkboxControls, objectAlign);
                RenderNativeRepeatingSections(pdf, repeatingSectionControls, align, defaultColor);
                return;
            }

            if (panelStyle != null) {
                double? markerColumnWidth = inlineListMarker
                    ? ResolveNativeInlineListMarkerColumnWidth(paragraph, marker!.Value.Marker, paragraphStyle, nativeDefaults, nativeFontMap)
                    : null;
                paragraphStyle = paragraphStyle.Clone();
                paragraphStyle.IndentStart -= panelStyle.LeftInset;
                paragraphStyle.IndentEnd -= panelStyle.RightInset;
                pdf.PanelParagraph(builder => {
                    // Automatic text resolves against this painted fill only while its content is built here.
                    using NativePaintedPanelScope paintedPanel = EnterNativePaintedPanel(paragraph, panelStyle.Background);
                    AddNativeParagraphContent(builder, paragraph, marker, runs, hasRenderableRuns || inlineImages.Count > 0, renderContent, paragraphFootnoteNumbers, footnoteNumbersById, options, nativeDefaults, nativeFontMap, needsAnchorLine,
                        inlineMarkerColumnWidth: markerColumnWidth, inlineImages: inlineImages);
                }, panelStyle, align, defaultColor, paragraphStyle);
                RenderNativeFormFields(pdf, formFieldControls, objectAlign);
                RenderNativeCheckBoxes(pdf, checkboxControls, objectAlign);
                RenderNativeRepeatingSections(pdf, repeatingSectionControls, align, defaultColor);
                return;
            }

            if (needsAnchorLine || inlineImages.Count > 0 || hasRenderableRuns || !string.IsNullOrEmpty(renderContent) || marker != null || paragraphFootnoteNumbers.Count > 0) {
                pdf.Paragraph(builder => {
                    AddNativeParagraphContent(builder, paragraph, marker, runs, hasRenderableRuns || inlineImages.Count > 0, renderContent, paragraphFootnoteNumbers, footnoteNumbersById, options, nativeDefaults, nativeFontMap, needsAnchorLine,
                        inlineMarkerColumnWidth: inlineListMarker ? ResolveNativeInlineListMarkerColumnWidth(paragraph, marker!.Value.Marker, paragraphStyle, nativeDefaults, nativeFontMap) : null, inlineImages: inlineImages);
                }, align, defaultColor, paragraphStyle);
            }

            if (bottomBorderRuleStyle != null) RenderNativeParagraphBottomBorder(pdf, bottomBorderRuleStyle, paragraph);

            RenderNativeFormFields(pdf, formFieldControls, objectAlign);
            RenderNativeCheckBoxes(pdf, checkboxControls, objectAlign);
            RenderNativeRepeatingSections(pdf, repeatingSectionControls, align, defaultColor);
        }

        private static void RenderNativeEmptyParagraph(
            INativePdfFlow pdf,
            WordParagraph paragraph,
            PdfCore.PdfParagraphStyle style,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap,
            bool drawsPanel = true,
            bool hangsBelowPage = false) {
            if (!ShouldRenderNativeEmptyParagraphLineBox(paragraph)) {
                // A hidden mark contributes neither a line nor its paragraph spacing.
                return;
            }

            if (TryRenderNativeBarEmptyParagraph(pdf, paragraph, style, nativeDefaults, nativeFontMap)) return;

            // A boxed or shaded empty paragraph paints its panel around the mark's line, and joins the border
            // group of matching paragraphs around it instead of breaking the group's box. A top border between indents is a panel's too.
            if (drawsPanel && (DrawsNativeEmptyParagraphPanel(paragraph) ||
                    HasNativePanelOwnedRule(paragraph, style) && HasNativeOnlyTopParagraphBorder(GetNativeEffectiveParagraphBorders(paragraph))) &&
                CreateNativeParagraphPanelStyle(paragraph, style) is { } panelStyle) {
                PdfCore.PdfParagraphStyle panelParagraphStyle = style.Clone();
                panelParagraphStyle.IndentStart -= panelStyle.LeftInset;
                panelParagraphStyle.IndentEnd -= panelStyle.RightInset;
                PdfCore.PdfTextRun mark = CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap);
                pdf.PanelParagraph(builder => builder.AddRuns(new[] { mark }), panelStyle, ResolveNativeParagraphAlign(paragraph), null, panelParagraphStyle);
                return;
            }

            style = RenderNativeParagraphTopBorder(pdf, paragraph, style);

            // Only a paragraph block can stay on the page of the paragraph after it, or hold a comment's balloon.
            if (style.KeepWithNext || CurrentNativeReviewMarkup?.HangsBalloonFromMark(paragraph.ParagraphNode) == true) {
                PdfCore.PdfTextRun mark = CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap);
                pdf.Paragraph(builder => builder.AddRuns(new[] { mark }), ResolveNativeParagraphAlign(paragraph), null, style);
                return;
            }

            double height = MeasureNativeEmptyParagraphLineHeight(
                paragraph,
                nativeDefaults,
                nativeFontMap);
            if (height > 0D) {
                NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
                // Only the extra distance of multiple spacing may pass the page's end; an exact or minimum line fits whole.
                double fitHeight = hangsBelowPage ? 0D : height;
                if (!hangsBelowPage && ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, nativeDefaults).Rule is null or "auto") {
                    (double fontSize, double naturalLineHeight) = ResolveNativeEmptyLineTypography(paragraph, nativeDefaults, styleDefaults, nativeFontMap);
                    fitHeight = fontSize * naturalLineHeight;
                }
                pdf.ParagraphSpacingBefore(style.SpacingBefore.GetValueOrDefault().ToPoints());
                double spacingAfter = (style.SpacingAfter?.ToPoints()) ?? nativeDefaults.ParagraphSpacingAfter;
                pdf.EmptyLine(height, fitHeight, style.SuppressLineNumbers,
                    GetNativeMarkAnchor(paragraph.ParagraphNode) is { } anchor ? (anchor, spacingAfter) : null);
                pdf.ParagraphSpacingAfter(spacingAfter);
            }
        }

        private static double MeasureNativeEmptyParagraphLineHeight(
            WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
            (double fontSize, double naturalLineHeight) = ResolveNativeEmptyLineTypography(paragraph, nativeDefaults, styleDefaults, nativeFontMap);
            double lineHeight = ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, nativeDefaults)
                .Resolve(fontSize, naturalLineHeight) ?? nativeDefaults.ParagraphLineHeight;
            double height = fontSize * lineHeight;
            return double.IsNaN(height) || double.IsInfinity(height) ? 0D : Math.Max(0D, height);
        }

        /// <summary>
        /// The font size and natural line height of a paragraph without text. A run that only anchors a floating object
        /// has no width, but its font still takes part in the line, so the taller of it and the paragraph mark counts.
        /// </summary>
        private static (double FontSize, double LineHeight) ResolveNativeEmptyLineTypography(WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults, NativeParagraphStyleDefaults styleDefaults, NativeFontMap nativeFontMap) {
            (double FontSize, double LineHeight) line = (ResolveNativeParagraphLayoutFontSize(paragraph, nativeDefaults, styleDefaults),
                ResolveNativeParagraphSingleLineHeight(paragraph, nativeDefaults, styleDefaults, nativeFontMap: nativeFontMap));
            foreach (WordParagraph run in GetNativeRuns(paragraph)) {
                if (IsNativeHiddenTextRun(run, paragraph) ||
                    !run.EffectiveRunContentNodes().Any(node => node.IsW("drawing") || node.IsW("pict"))) continue;
                double fontSize = ResolveNativeTextRunStyle(run, paragraph, NativeTableRunStyleDefaults.Empty, nativeDefaults).FontSize ?? nativeDefaults.FontSize;
                double lineHeight = ResolveNativeRunSingleLineHeight(run, nativeDefaults, styleDefaults, NativeTableRunStyleDefaults.Empty, nativeFontMap);
                if (fontSize * lineHeight > line.FontSize * line.LineHeight) line = (fontSize, lineHeight);
            }
            return line;
        }

        private static double MeasureNativeEmptyParagraphHeight(WordParagraph paragraph, PdfCore.PdfParagraphStyle style,
            NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) =>
            style.SpacingBefore.GetValueOrDefault().ToPoints() + MeasureNativeEmptyParagraphLineHeight(paragraph, nativeDefaults, nativeFontMap) +
            ((style.SpacingAfter?.ToPoints()) ?? nativeDefaults.ParagraphSpacingAfter);

        private static void RenderNativeFormFields(INativePdfFlow pdf, IReadOnlyList<OfficeXmlNode> formFieldControls, global::OfficeIMO.OfficeAlignment align) {
            for (int index = 0; index < formFieldControls.Count; index++) {
                OfficeXmlNode formFieldNode = formFieldControls[index];
                OfficeXmlNode formField = formFieldNode;
                double spacingBefore = index == 0 ? 0D : 2D;
                if (IsNativeDatePickerControl(formField)) {
                    pdf.TextField(
                        GetNativeContentControlFieldName(formField, index, "WordDatePicker"),
                        width: 150D,
                        height: 20D,
                        value: GetNativeDatePickerValue(formField),
                        align: align,
                        fontSize: 10D,
                        spacingBefore: spacingBefore,
                        spacingAfter: 4D,
                        style: CreateNativeControlFieldStyle(formField));
                    continue;
                }

                IReadOnlyList<string> options = GetNativeChoiceFieldOptions(formField);
                string? value = GetNativeChoiceFieldValue(formField, options);
                if (options.Count == 0 || string.IsNullOrWhiteSpace(value)) {
                    continue;
                }

                string fallbackPrefix = formFieldNode.WChild("sdtPr").WChild("comboBox").Exists
                    ? "WordComboBox"
                    : "WordDropDownList";
                pdf.ChoiceField(
                    GetNativeContentControlFieldName(formField, index, fallbackPrefix),
                    options,
                    value,
                    width: 150D,
                    height: 20D,
                    align: align,
                    fontSize: 10D,
                    spacingBefore: spacingBefore,
                    spacingAfter: 4D,
                    isComboBox: true,
                    style: CreateNativeControlFieldStyle(formField));
            }
        }

        private static void RenderNativeCheckBoxes(INativePdfFlow pdf, IReadOnlyList<OfficeXmlNode> checkboxControls, global::OfficeIMO.OfficeAlignment align) {
            for (int index = 0; index < checkboxControls.Count; index++) {
                OfficeXmlNode checkbox = checkboxControls[index];
                pdf.CheckBox(
                    GetNativeCheckBoxFieldName(checkbox, index),
                    IsNativeCheckBoxChecked(checkbox),
                    size: 12D,
                    align: align,
                    spacingBefore: index == 0 ? 0D : 2D,
                    spacingAfter: 4D,
                    style: CreateNativeControlFieldStyle(checkbox));
            }
        }

        /// <summary>
        /// Word lays out a paragraph that holds only display math (m:oMathPara) by the
        /// equation's own justification, centred unless m:oMathParaPr says otherwise.
        /// </summary>
        private static global::OfficeIMO.OfficeAlignment? ResolveNativeDisplayMathAlign(WordParagraph paragraph) {
            OfficeXmlNode source = paragraph.Node();
            OfficeXmlNode mathParagraph = source.IsNone ? default : source.Child(WordXml.M, "oMathPara");
            if (source.IsNone || paragraph.IsListItem) return null;
            if (mathParagraph.IsNone) return WordEquation.StandsAlone(source.Child(WordXml.M, "oMath")) ? global::OfficeIMO.OfficeAlignment.Center : null;
            bool hasOtherText = source.WElements("r").Any(run => run.WElements("t").Any(text => !string.IsNullOrWhiteSpace(text.InnerText)));
            if (hasOtherText || WordEquation.SharesLine(mathParagraph)) return null;
            string? justification = mathParagraph.Child(WordXml.M, "oMathParaPr").Child(WordXml.M, "jc").Attribute(WordXml.M, "val");
            return justification switch {
                "left" => global::OfficeIMO.OfficeAlignment.Left,
                "right" => global::OfficeIMO.OfficeAlignment.Right,
                _ => global::OfficeIMO.OfficeAlignment.Center
            };
        }

        private static void RenderNativeRepeatingSections(INativePdfFlow pdf, IReadOnlyList<OfficeXmlNode> repeatingSectionControls, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color) {
            foreach (OfficeXmlNode repeatingSection in repeatingSectionControls) {
                foreach (string itemText in GetNativeRepeatingSectionItems(repeatingSection)) {
                    if (string.IsNullOrWhiteSpace(itemText)) {
                        continue;
                    }

                    pdf.Paragraph(builder => builder.AddText(NormalizeNativeDirectText(itemText)), align, color);
                }
            }
        }

        private static IReadOnlyList<string> GetNativeRepeatingSectionItems(OfficeXmlNode repeatingSection) {
            var items = WordConverterNodes.ReadRepeatingSectionItemTexts(repeatingSection)
                .Where(text => !string.IsNullOrWhiteSpace(text))
                .ToList();

            if (items.Count == 0) {
                string text = GetNativeSdtText(repeatingSection) ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(text)) {
                    items.Add(text);
                }
            }

            return items;
        }

        private readonly record struct NativeTableCellEmbeddedContent(
            IReadOnlyList<PdfCore.PdfTableCellCheckBox> CheckBoxes,
            IReadOnlyList<PdfCore.PdfTableCellFormField> FormFields,
            IReadOnlyList<PdfCore.PdfTableCellImage> Images,
            IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun> InlineImages);

        private static NativeTableCellEmbeddedContent CreateNativeTableCellEmbeddedContent(WordTableCell cell, WordPdfExportOptions? options,
            Func<WordParagraph, IReadOnlyDictionary<OfficeXmlNode, NativeInlineObjectLine>?>? measurePictureLines = null, bool interactiveControls = true,
            Dictionary<OfficeXmlNode, NativeCellDrawings>? drawings = null, bool includeNestedTables = true, NativeFontMap? nativeFontMap = null,
            Func<WordParagraph, NativeGroupTextLayout?>? layOutGroupText = null) {
            List<PdfCore.PdfTableCellCheckBox>? checkBoxes = null;
            List<PdfCore.PdfTableCellFormField>? formFields = null;
            List<PdfCore.PdfTableCellImage>? images = null;
            var inlineImages = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
            int imageLimit = options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph;
            foreach (WordParagraph paragraph in EnumerateNativeTableCellParagraphs(cell, includeNestedTables: includeNestedTables)) {
                OfficeXmlNode paragraphElement = paragraph.Node();
                // The pictures of floating groups count against the same limit; the loops below do not list them.
                int imageCount = drawings != null && drawings.TryGetValue(paragraphElement, out NativeCellDrawings? placed) ? placed.GroupImages : 0;
                bool supportsInlineImages = paragraphElement.Exists &&
                    paragraph._document.EquationOccurrences(paragraphElement).Count == 0;
                IReadOnlyDictionary<OfficeXmlNode, NativeInlineObjectLine>? lines = supportsInlineImages ? measurePictureLines?.Invoke(paragraph) : null;
                void AddImage(WordImage image) {
                    options?.CancellationToken.ThrowIfCancellationRequested();
                    if (++imageCount > imageLimit)
                        throw ImageLimit(options);
                    OfficeXmlNode drawing = image.DrawingNode();
                    if (drawings != null && drawings.TryGetValue(paragraphElement, out NativeCellDrawings? floating) &&
                        // The text of a floating group is drawn with its pictures.
                        (floating.Drawings.Contains(drawing) || image.OccurrenceNode().Ancestors().Any(floating.Drawings.Contains))) return;
                    // VML pictures have no drawing node, so ancestry is read from the picture's own occurrence.
                    OfficeXmlNode occurrence = image.OccurrenceNode();
                    // An inline VML picture flows with the cell text, as an inline DrawingML picture does.
                    if (supportsInlineImages && paragraphElement.Exists && occurrence.Exists &&
                        (GetNativeInlinePictureFrame(drawing).Exists || IsNativeInlineVmlPicture(image.VmlShapeNode())) &&
                        !GetNativeAncestorSdtRuns(occurrence).Any(control => IsNativePictureControl(control)) &&
                        occurrence.Ancestor(WordXml.W, "txbxContent") == paragraphElement.Ancestor(WordXml.W, "txbxContent")) {
                        NativeInlineObjectLine line = default;
                        lines?.TryGetValue(occurrence, out line);
                        // Word lets an inline picture wider than its cell overrun the cell.
                        if (TryCreateNativeCellInlineImage(image, out PdfCore.PdfTextRun? inline, options,
                                linkUri: GetNativeImageLink(image), allowFrameOverflow: true, line: line))
                            inlineImages[image.OccurrenceNode()] = inline!;
                        return;
                    }
                    images ??= new List<PdfCore.PdfTableCellImage>();
                    AddNativeTableCellImage(images, image, options, ResolveNativeTableCellImageAnchor(cell, drawing, image.Rotation ?? 0D));
                }
                foreach (WordImage image in EnumerateNativeParagraphImages(paragraph, options?.CancellationToken ?? default))
                    AddImage(image);
                // Inline charts and shapes in a cell flow with its text, as pictures do.
                if (supportsInlineImages)
                    foreach (KeyValuePair<OfficeXmlNode, PdfCore.PdfTextRun> inlineObject in CreateNativeInlineObjects(paragraph,
                        GetNativeRuns(paragraph, includeInlineContentControls: true), options, ref imageCount, textWidth: null, supported: true, () => lines, nativeFontMap, inCell: true,
                        layOutText: paragraphElement.HasDescendant(WordXml.W, "txbxContent") ? layOutGroupText?.Invoke(paragraph) : null))
                        inlineImages[inlineObject.Key] = inlineObject.Value;
                ReportNativeUndrawnCellGroups(paragraph, drawings, inlineImages, options);

                if (paragraphElement.IsNone) {
                    continue;
                }

                if (!interactiveControls) continue;
                foreach (OfficeXmlNode control in paragraphElement.ModelDescendants("sdt").Where(WordXml.IsRunContentControl)) {
                    if (CanProjectNativeInlineContentControl(control)) continue;
                    OfficeXmlNode sdtRun = control;
                    if (IsNativeCheckBoxControl(sdtRun)) {
                        checkBoxes ??= new List<PdfCore.PdfTableCellCheckBox>();
                        checkBoxes.Add(new PdfCore.PdfTableCellCheckBox(
                            GetNativeCheckBoxFieldName(sdtRun, checkBoxes.Count, "WordTableCheckBox"),
                            IsNativeCheckBoxChecked(sdtRun),
                            size: global::OfficeIMO.OfficeLength.Points(12D), style: CreateNativeControlFieldStyle(sdtRun)));
                        continue;
                    }

                    if (IsNativeSupportedFormFieldContentControl(sdtRun)) {
                        formFields ??= new List<PdfCore.PdfTableCellFormField>();
                        AddNativeTableCellFormField(formFields, control);
                        continue;
                    }

                }
            }

            return new NativeTableCellEmbeddedContent(
                checkBoxes ?? (IReadOnlyList<PdfCore.PdfTableCellCheckBox>)Array.Empty<PdfCore.PdfTableCellCheckBox>(),
                formFields ?? (IReadOnlyList<PdfCore.PdfTableCellFormField>)Array.Empty<PdfCore.PdfTableCellFormField>(),
                images ?? (IReadOnlyList<PdfCore.PdfTableCellImage>)Array.Empty<PdfCore.PdfTableCellImage>(), inlineImages);
        }

        private static bool IsInsideNativeRemovedRevision(OfficeXmlNode element) =>
            element.Ancestors().Any(ancestor => ancestor.IsW("del") || ancestor.IsW("moveFrom"));

        private static IEnumerable<WordImage> EnumerateNativeParagraphImages(WordParagraph paragraph, CancellationToken cancellationToken, int textBoxDepth = 0) {
            OfficeXmlNode paragraphNode = paragraph.Node();
            if (paragraphNode.IsNone) {
                foreach (WordImage image in paragraph.EnumerateImages()) yield return image;
                yield break;
            }
            foreach (WordParagraph imageRun in GetNativeRuns(paragraph)) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode run = imageRun.RunNode();
                if (run.IsNone) continue;
                if (IsInsideNativeRemovedRevision(run)) continue;
                if (IsNativeHiddenTextRun(imageRun, paragraph)) continue;
                if (GetNativeAncestorSdtRuns(run).Any(control => IsNativePictureControl(control))) continue;
                OfficeXmlNode currentTextBox = paragraphNode.Ancestor(WordXml.W, "txbxContent");
                foreach (WordImage image in imageRun.EnumerateImages()) {
                    OfficeXmlNode imageElement = image.OccurrenceNode();
                    if (imageElement.Ancestor(WordXml.W, "txbxContent") == currentTextBox)
                        yield return image;
                }
                if (textBoxDepth >= 8) continue;
                IEnumerable<OfficeXmlNode> visibleChildren = imageRun.VisibleRunSourceChildNodes() ?? (IEnumerable<OfficeXmlNode>)run.Elements();
                foreach (OfficeXmlNode content in visibleChildren.SelectMany(child => child.DescendantElements(WordXml.W, "txbxContent"))
                    .Where(content => content.Ancestor(WordXml.W, "txbxContent") == currentTextBox)) {
                    foreach (OfficeXmlNode inner in content.ModelDescendants("p")
                        .Where(inner => inner.Ancestor(WordXml.W, "txbxContent") == content)) {
                        WordParagraph innerParagraph = paragraph._document.ParagraphView(inner);
                        foreach (WordImage image in EnumerateNativeParagraphImages(innerParagraph, cancellationToken, textBoxDepth + 1))
                            yield return image;
                    }
                }
            }
            foreach (OfficeXmlNode control in GetNativePictureControls(paragraph)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (IsInsideNativeRemovedRevision(control)) continue;
                WordParagraph pictureParagraph = paragraph._document.SdtRunView(paragraphNode, control);
                WordImage? image = pictureParagraph.PictureControl?.Image;
                if (image != null && !IsNativeHiddenImageContent(image, paragraph)) yield return image;
            }
        }

        private static void AddNativeTableCellFormField(List<PdfCore.PdfTableCellFormField> formFields, OfficeXmlNode formFieldNode) {
            OfficeXmlNode formField = formFieldNode;
            if (IsNativeDatePickerControl(formField)) {
                formFields.Add(PdfCore.PdfTableCellFormField.TextField(
                    GetNativeContentControlFieldName(formField, formFields.Count, "WordTableDatePicker"),
                    GetNativeDatePickerValue(formField),
                    width: global::OfficeIMO.OfficeLength.Points(150D),
                    height: global::OfficeIMO.OfficeLength.Points(20D),
                    fontSize: global::OfficeIMO.OfficeLength.Points(10D), style: CreateNativeControlFieldStyle(formField)));
                return;
            }

            IReadOnlyList<string> options = GetNativeChoiceFieldOptions(formField);
            string? value = GetNativeChoiceFieldValue(formField, options);
            if (options.Count == 0 || string.IsNullOrWhiteSpace(value)) {
                return;
            }

            string fallbackPrefix = formFieldNode.WChild("sdtPr").WChild("comboBox").Exists
                ? "WordTableComboBox"
                : "WordTableDropDownList";
            formFields.Add(PdfCore.PdfTableCellFormField.ChoiceField(
                GetNativeContentControlFieldName(formField, formFields.Count, fallbackPrefix),
                options,
                value,
                width: global::OfficeIMO.OfficeLength.Points(150D),
                height: global::OfficeIMO.OfficeLength.Points(20D),
                fontSize: global::OfficeIMO.OfficeLength.Points(10D),
                isComboBox: true, style: CreateNativeControlFieldStyle(formField)));
        }

        private static IEnumerable<WordParagraph> EnumerateNativeTableCellParagraphs(WordTableCell cell, int tableNestingDepth = 0, bool includeNestedTables = true) {
            if (IsNativeHorizontalMergeContinuation(cell) || IsNativeVerticalMergeContinuation(cell)) {
                yield break;
            }

            foreach (WordElement element in EnumerateNativeTableCellElements(cell)) {
                if (element is WordParagraph paragraph) {
                    yield return paragraph;
                    continue;
                }

                if (!includeNestedTables || element is not WordTable nestedTable) {
                    continue;
                }

                int nestedDepth = tableNestingDepth + 1;
                EnsureNativeTableDepth(nestedDepth);
                foreach (WordTableRow nestedRow in nestedTable.Rows) {
                    foreach (WordTableCell nestedCell in nestedRow.Cells) {
                        foreach (WordParagraph nestedParagraph in EnumerateNativeTableCellParagraphs(nestedCell, nestedDepth)) {
                            yield return nestedParagraph;
                        }
                    }
                }
            }
        }

        /// <summary>
        /// The place of a picture without wrapping that Word lays out inside its cell, measured from the first
        /// paragraph's corner. Other anchors keep the picture in the cell's flow.
        /// </summary>
        private static PdfCore.PdfTableCellImageAnchor? ResolveNativeTableCellImageAnchor(WordTableCell cell, OfficeXmlNode drawing, double rotation) {
            // A picture inside a text box is anchored to a paragraph of that box, not of the cell.
            OfficeXmlNode paragraph = GetNativeDrawingOwner(drawing, "p");
            OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
            if (anchor.IsNone || anchor.Attr("layoutInCell") is "0" or "false" || GetNativeCellTextRotation(cell) != 0 ||
                paragraph.IsNone || paragraph != cell.Node().Elements().FirstOrDefault(element => element.IsW("p") || element.IsW("tbl") || element.IsW("sdt")) ||
                !WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout) ||
                layout.WrapKind != WordDrawingWrapKind.None || layout.HorizontalRelativeFrom != "column" || layout.VerticalRelativeFrom != "paragraph" ||
                layout.HorizontalOffsetPoints is not { } x || layout.VerticalOffsetPoints is not { } y ||
                layout.HorizontalAlignment != null || layout.VerticalAlignment != null) return null;
            // Word aligns the picture's frame with its bottom effect extent. Turned nearer to upright than to
            // level, the frame stands on its side around the same center.
            double turn = (rotation % 180D + 180D) % 180D;
            double halfHeight = (turn is >= 45D and < 135D ? layout.WidthPoints : layout.HeightPoints) / 2D;
            double effect = Math.Max(0L, anchor.Child(WordXml.Wp, "effectExtent").Int64Attr("b") ?? 0L) / 12700D;
            double bottom = y + layout.HeightPoints / 2D + halfHeight + effect;
            return new PdfCore.PdfTableCellImageAnchor(x, y, bottom, layout.BehindDocument, layout.RelativeHeight);
        }

        private static void AddNativeTableCellImage(List<PdfCore.PdfTableCellImage> images, WordImage image, WordPdfExportOptions? options,
            PdfCore.PdfTableCellImageAnchor? anchor = null) {
            if (!TryPrepareNativeBodyImage(image, options, "table cell image", out byte[] preparedBytes)) return;

            if (image.DrawingNode().Exists && HasNativeImageTextWrap(image.DrawingNode()))
                RecordNativeImageWrapApproximation(options, image.DrawingNode(), "table cell image",
                    "The picture was preserved in table-cell flow; its wrapping and anchor are outside the rectangular source profile.");
            double width = image.Width?.ToPoints() ?? 144D;
            double height = image.Height?.ToPoints() ?? 144D;
            string? linkUri = GetNativeImageLink(image);
            string? linkContents = linkUri != null && !string.IsNullOrWhiteSpace(image.AltText) ? image.AltText : null;
            images.Add(new PdfCore.PdfTableCellImage(preparedBytes, global::OfficeIMO.OfficeLength.Points(width),
                global::OfficeIMO.OfficeLength.Points(height), anchor == null ? CreateNativeImageStyle() : CreateNativeImageStyle(image, options, "table cell image"),
                linkUri, linkContents) { Anchor = anchor });
        }

        private static void AddNativeParagraphContent(
            PdfCore.PdfParagraph builder,
            WordParagraph paragraph,
            (int Level, string Marker)? marker,
            IReadOnlyList<WordParagraph> runs,
            bool hasRenderableRuns,
            string content,
            IReadOnlyList<int> paragraphFootnoteNumbers,
            NativeNoteNumbering footnoteNumbersById,
            WordPdfExportOptions? options,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap,
            bool needsAnchorLine = false,
            double? inlineMarkerColumnWidth = null,
            bool projectedContentOnly = false,
            IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages = null) {
            // The paragraph's own setting gives its direction, never its text. Left-to-right text alone needs none.
            bool rightToLeft = IsNativeBiDiParagraph(paragraph);
            if (rightToLeft || OfficeUnicodeBidi.ContainsRightToLeft(content) || runs.Any(run => OfficeUnicodeBidi.ContainsRightToLeft(run.Text)))
                builder.BaseDirection = rightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
            if (needsAnchorLine) {
                // An image-only paragraph still participates in pagination and decoration. Its line is the mark's, as
                // for an empty paragraph: a run that holds only a floating object does not size it.
                builder.AddRuns(new[] { CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap) });
                return;
            }
            if (marker != null && !string.IsNullOrEmpty(marker.Value.Marker)) {
                WordDocumentTraversal.ListInfo? markerInfo = WordDocumentTraversal.GetListInfo(paragraph);
                double leadingMarkerOffset = 0D;
                double trailingMarkerOffset = 0D;
                PdfCore.PdfTextRun? markerRun = null;
                bool useAlignedMarkerColumn = false;
                if (markerInfo.HasValue) {
                    NativeResolvedTextStyle textStyle = ResolveNativeListMarkerTextStyle(paragraph, default, nativeDefaults, nativeFontMap);
                    PdfCore.PdfTextRun measuredMarker = CreateNativeListMarkerTextRun(marker.Value.Marker,
                        paragraph, textStyle, nativeFontMap, includeSuffix: false);
                    if (inlineMarkerColumnWidth.HasValue && MeasureNativeListMarker(measuredMarker, paragraph, textStyle, nativeFontMap) is { } measuredWidth) {
                        trailingMarkerOffset = markerInfo.Value.LevelSuffix switch {
                            WordListLevelSuffix.Nothing => 0D,
                            WordListLevelSuffix.Space => ResolveNativeListSpaceSuffixWidth(paragraph, nativeDefaults, nativeFontMap),
                            _ => Math.Max(0D, inlineMarkerColumnWidth.Value - measuredWidth)
                        };
                        useAlignedMarkerColumn = true;
                    } else if (inlineMarkerColumnWidth.HasValue &&
                        (markerInfo.Value.Alignment == OfficeHorizontalAlignment.Right ||
                         markerInfo.Value.Alignment == OfficeHorizontalAlignment.Center)) {
                        double markerFontSize = markerInfo.Value.MarkerFontSize ?? textStyle.FontSize ?? nativeDefaults.FontSize;
                        NativeTextSpacing markerSpacing = ResolveNativeListMarkerTextSpacing(markerInfo.Value, textStyle.ListMarkerTextSpacing);
                        double markerWidth = EstimateNativeListMarkerWidth(marker.Value.Marker, markerFontSize, markerSpacing);
                        double markerColumnWidth = Math.Max(markerWidth, Math.Max(0D, inlineMarkerColumnWidth.Value));
                        leadingMarkerOffset = markerInfo.Value.Alignment == OfficeHorizontalAlignment.Right
                            ? Math.Max(0D, markerColumnWidth - markerWidth)
                            : Math.Max(0D, (markerColumnWidth - markerWidth) / 2D);
                        double suffixWidth = markerInfo.Value.LevelSuffix == WordListLevelSuffix.Space
                            ? ResolveNativeListSpaceSuffixWidth(paragraph, nativeDefaults, nativeFontMap)
                            : 0D;
                        trailingMarkerOffset = Math.Max(0D, markerColumnWidth - leadingMarkerOffset - markerWidth) + suffixWidth;
                        useAlignedMarkerColumn = true;
                        AddNativeInlineListMarkerSpacer(builder, leadingMarkerOffset);
                    }
                    markerRun = measuredMarker;
                    PdfCore.PdfTextRun? markerStrut = CreateNativeListMarkerFontStrut(marker.Value.Marker, paragraph, measuredMarker, nativeFontMap);
                    builder.AddRuns(CreateNativeListMarkerRuns(measuredMarker, paragraph, textStyle, nativeFontMap));
                    if (markerStrut != null) builder.AddRuns(new[] { markerStrut });
                } else builder.AddText(marker.Value.Marker);
                if (useAlignedMarkerColumn) {
                    if (markerInfo?.LevelSuffix == WordListLevelSuffix.Space) {
                        // Keep the real numbering space in extracted text as
                        // well as using its measured Arial advance for layout.
                        builder.AddRuns(new[] { CreateNativeListSpaceSuffixTextRun(paragraph, nativeDefaults,
                            nativeFontMap, out _, out _) });
                    } else if (trailingMarkerOffset > 0.01D) {
                        builder.AddRuns(new[] { CreateNativeListMarkerGap(new PdfCore.PdfInlineBox(global::OfficeIMO.OfficeLength.Points(trailingMarkerOffset),
                            global::OfficeIMO.OfficeLength.Points(0.01D), borderWidth: global::OfficeIMO.OfficeLength.Points(0D)), paragraph, markerRun!) });
                    }
                } else {
                    builder.AddText(ResolveNativeInlineListMarkerSuffix(markerInfo?.LevelSuffix));
                }
            }

            if (rightToLeft)
                foreach (PdfCore.PdfTextRun label in builder.Runs) label.Embedding = new PdfCore.PdfTextEmbedding(true, true);
            foreach (PdfCore.PdfTextRun label in builder.Runs) label.IsLabel = true;
            int bodyRunStart = builder.Runs.Count;
            var emittedNoteTokens = new HashSet<int>();
            IReadOnlyList<WordTabStop> tabStops = GetNativeParagraphEffectiveTabStops(paragraph)
                .Where(tabStop => IsNativeRenderableTextTabStop(tabStop.Alignment)).ToArray();
            int tabIndex = 0;
            bool hasEquationContent = !projectedContentOnly && paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0;
            var inlineControls = new NativeInlineContentControlProjection(tableCell: false);
            if ((hasRenderableRuns || runs.Any(run => HasNativeNoteContent(run, footnoteNumbersById, nativeDefaults))) && !hasEquationContent) {
                foreach (WordParagraph run in runs) {
                    if (IsNativeHiddenTextRun(run, paragraph)) continue;
                    if (inlineControls.TryCreateRuns(run, NativeTableStyleDefaults.Empty, nativeDefaults,
                        nativeFontMap, tabStops, ref tabIndex, out IReadOnlyList<PdfCore.PdfTextRun> controlRuns)) {
                        builder.AddRuns(controlRuns);
                        continue;
                    }
                    List<PdfCore.PdfTextRun>? objectsAfterText = null;
                    if (TryGetNativeInlineObject(inlineImages, run, out List<(OfficeXmlNode Node, PdfCore.PdfTextRun Object)> found)) {
                        List<PdfCore.PdfTextRun> inlineObjects = StyleNativeInlinePictures(found, run, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap, drawnObjects: true);
                        if (!string.IsNullOrEmpty(run.Text) && IsNativeRunTextBeforeDrawing(run) && !TryGetNativeInlineTextBox(inlineImages, run, out _, out _)) objectsAfterText = inlineObjects;
                        else builder.AddRuns(inlineObjects);
                        // The words in a text box are drawn with the box.
                        if (string.IsNullOrEmpty(run.Text) || TryGetNativeInlineTextBox(inlineImages, run, out _, out _)) continue;
                    }
                    if (run.IsImage && run.Image != null) {
                        if (inlineImages != null) {
                            foreach (WordImage image in run.EnumerateImages())
                                if (inlineImages.TryGetValue(image.OccurrenceNode(), out PdfCore.PdfTextRun? inline))
                                    builder.AddRuns(StyleNativeInlinePictures(new[] { (image.OccurrenceNode(), inline) }, run, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap));
                        }
                        continue;
                    }

                    if (IsNativeHiddenTextRun(run, paragraph)) {
                        continue;
                    }

                    if (IsNativeTextWrappingBreak(run) && string.IsNullOrEmpty(run.Text)) {
                        AddNativeRun(builder, "\n", run, paragraph, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap);
                        continue;
                    }

                    if (!TryAddNativeNoteRun(builder, run, paragraph, footnoteNumbersById,
                        tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap, emittedNoteTokens))
                        AddNativeRun(builder, run, paragraph, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap);
                    if (objectsAfterText != null) builder.AddRuns(objectsAfterText);
                }

                string? supplementalText = GetNativeSupplementalTextAfterRuns(content, runs);
                if (!string.IsNullOrEmpty(supplementalText)) {
                    AddNativeText(builder, supplementalText!, paragraph, tabStops, ref tabIndex, nativeDefaults, nativeFontMap);
                }
            } else if (hasEquationContent) {
                AddNativeEquationContent(builder, paragraph, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap,
                    footnoteNumbersById, emittedNoteTokens);
            } else if (!projectedContentOnly && paragraph.IsHyperlink && paragraph.Hyperlink != null && !IsNativeHiddenTextRun(paragraph) && !string.IsNullOrEmpty(paragraph.Hyperlink.Text)) {
                NativeResolvedTextStyle style = ResolveNativeTextRunStyle(paragraph, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
                AddNativeCasedText(builder, paragraph.Hyperlink.Text, style, tabStops, ref tabIndex, paragraph.Hyperlink, nativeDefaults.BookmarkTargets);
                ResetNativeTextStyle(builder);
            } else {
                AddNativeText(builder, content, paragraph, tabStops, ref tabIndex, nativeDefaults, nativeFontMap);
            }

            builder.ReplaceRunsFrom(bodyRunStart, added => StateNativeTextDirections(paragraph, ApplyNativeEastAsianSpacing(paragraph,
                AddNativePictureLineMarks(added, paragraph, runs, inlineImages, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap), nativeDefaults, nativeFontMap)));
            builder.AddRuns(CreateNativeNoteReferenceRuns(paragraph, paragraphFootnoteNumbers, footnoteNumbersById,
                nativeDefaults, nativeFontMap, emittedNoteTokens: emittedNoteTokens));
            // Inspect emitted content rather than a wrapper's first-run text.
            // Marker spacers are outside this range; images and references are not.
            // The wrapper discards trailing spaces when no text follows them.
            // A visible paragraph mark still advances a whitespace-only line.
            bool preserveEmptyLine = marker != null ||
                (builder.Runs.Count > bodyRunStart && ShouldRenderNativeEmptyParagraphLineBox(paragraph));
            bool needsParagraphMark = NeedsNativeParagraphMarkStrut(builder.Runs.Skip(bodyRunStart), preserveEmptyLine);
            bool pictureNeedsMinimumMark = inlineImages?.Count > 0 && EndsWithNativePicture(builder.Runs.Skip(bodyRunStart)) &&
                !PictureLineLeavesOutNativeMark(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults);
            if (needsParagraphMark || pictureNeedsMinimumMark) {
                PdfCore.PdfTextRun mark = needsParagraphMark
                    ? CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap)
                    : CreateNativePictureLineStrut(paragraph, runs, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap);
                // A nonprinting mark supplies the minimum text ascent without
                // adding descent to an image-dominated line. Real text and
                // explicit trailing line breaks retain their ordinary metrics.
                if (!needsParagraphMark && pictureNeedsMinimumMark) mark.ContributesLineBoxDescent = false;
                builder.AddRuns(new[] { mark });
            }
        }

        private static void AddNativeInlineListMarkerSpacer(PdfCore.PdfParagraph builder, double width) {
            if (width > 0.01D) {
                builder.AddInlineBox(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(0.01D), borderWidth: global::OfficeIMO.OfficeLength.Points(0D));
            }
        }

        private static bool RenderNativeParagraphImages(INativePdfFlow pdf, WordParagraph paragraph, IReadOnlyList<WordParagraph> runs, global::OfficeIMO.OfficeAlignment align, WordPdfExportOptions? options, PdfCore.PdfParagraphStyle anchorStyle, int groupedImageCount, NativeObjectParagraphSpacing? paragraphSpacing, IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages = null, WordSection? anchorSection = null,
            bool runningStory = false) {
            int imageLimit = options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph;
            OfficeXmlNode paragraphNode = paragraph.Node();
            var positions = paragraphNode.DescendantElements().Select((element, index) => (element, index))
                .ToDictionary(pair => pair.element, pair => pair.index);
            var images = new List<(WordImage Image, int Position)>();
            void Add(WordImage? image, OfficeXmlNode container) {
                if (image == null) return;
                // Group rendering owns its child images and their local coordinates.
                if (image.VmlShapeNode().Ancestors().Any(ancestor => ancestor.Is(WordXml.V, "group"))) return;
                if (groupedImageCount + images.Count >= imageLimit)
                    throw ImageLimit(options);
                // Both image carriers retain their actual source occurrence order.
                int position = positions.TryGetValue(image.OccurrenceNode(), out int drawingPosition) ? drawingPosition
                    : container.Exists && positions.TryGetValue(container, out int containerPosition) ? containerPosition : int.MaxValue;
                images.Add((image, position));
            }
            foreach (OfficeXmlNode control in GetNativePictureControls(paragraph)) {
                WordParagraph pictureParagraph = paragraph._document.SdtRunView(paragraphNode, control);
                WordImage? image = pictureParagraph.PictureControl?.Image;
                if (image != null && !IsNativeHiddenImageContent(image, paragraph)) Add(image, control);
            }
            foreach (WordParagraph run in runs) {
                if (IsNativeHiddenTextRun(run, paragraph)) continue;
                foreach (WordImage image in run.EnumerateImages()) Add(image, run.RunNode());
            }
            var anchoredCanvas = new PdfCore.PdfPageCanvas();
            bool renderedFlowObject = false;
            if (anchorStyle.AnchoredCanvas != null) anchoredCanvas.AddItems(anchorStyle.AnchoredCanvas.Items);
            foreach (var image in images.OrderBy(item => item.Position)) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (inlineImages?.ContainsKey(image.Image.OccurrenceNode()) == true) continue;
                renderedFlowObject |= RenderNativeImage(pdf, image.Image, align, options, "body paragraph image", anchorStyle, anchoredCanvas, paragraphSpacing, paragraph, anchorSection,
                    runningStory);
            }
            if (anchoredCanvas.Items.Count > 0)
                anchorStyle.AnchoredCanvas = new PdfCore.PdfCanvasBlock(anchoredCanvas.Items);
            return renderedFlowObject;
        }

        private static List<OfficeDrawing> PrepareNativeRunCharts(IReadOnlyList<WordParagraph> runs, WordPdfExportOptions? options,
            WordParagraph? currentChartRun, WordParagraph paragraph, IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun> inlineObjects,
            out List<OfficeDrawing> followingText) {
            var drawings = new List<OfficeDrawing>();
            followingText = new List<OfficeDrawing>();
            bool afterText = false;
            foreach (WordParagraph run in runs) {
                if (!afterText && (IsNativeVisibleTextRun(run, paragraph) || HasNativeOwnTextBeforeDrawing(run, paragraph))) afterText = true;
                // Only the selected view has already been dispatched. Other views
                // can share its source run while owning different drawings.
                if (ReferenceEquals(run, currentChartRun) || IsNativeHiddenTextRun(run, paragraph)) {
                    continue;
                }

                if (GetNativeChart(run) is { } chart && inlineObjects.ContainsKey(chart.DrawingNode())) continue;
                OfficeDrawing? drawing = PrepareNativeChart(GetNativeChart(run), options, "body paragraph chart run");
                if (drawing != null) {
                    (afterText ? followingText : drawings).Add(drawing);
                }
            }
            return drawings;
        }

        private static bool IsNativeRunAfterVisibleText(IReadOnlyList<WordParagraph> runs, WordParagraph target, WordParagraph paragraph) {
            foreach (WordParagraph run in runs) {
                if (ReferenceEquals(run, target)) return HasNativeOwnTextBeforeDrawing(run, paragraph);
                if (IsNativeVisibleTextRun(run, paragraph)) return true;
            }
            return false;
        }

        /// <summary>Whether a chart run's own visible text comes before its drawing, so the chart follows that text.</summary>
        private static bool HasNativeOwnTextBeforeDrawing(WordParagraph run, WordParagraph paragraph) =>
            GetNativeChart(run) != null && IsNativeRenderableTextRun(run, paragraph) && !string.IsNullOrWhiteSpace(run.Text) &&
            IsNativeRunTextBeforeDrawing(run);

        private static bool IsNativeVisibleTextRun(WordParagraph run, WordParagraph paragraph) =>
            GetNativeChart(run) == null && IsNativeRenderableTextRun(run, paragraph) && !string.IsNullOrWhiteSpace(run.Text);

        private static void RenderNativeRunCharts(INativePdfFlow pdf, IReadOnlyList<OfficeDrawing> drawings, global::OfficeIMO.OfficeAlignment align, double spacingBefore, double spacingAfter, NativeObjectParagraphSpacing? paragraphSpacing,
            bool lastKeepsWithNext = false) {
            for (int index = 0; index < drawings.Count; index++) {
                OfficeDrawing drawing = drawings[index];
                double before = index == 0 ? spacingBefore : 2D;
                bool last = index == drawings.Count - 1;
                double after = last ? spacingAfter : 0D;
                PdfCore.PdfDrawingStyle drawingStyle = NativeChartDrawingStyle();
                // A chart that ends its paragraph carries the paragraph's keep-with-next rule.
                drawingStyle.KeepWithNext = last && lastKeepsWithNext;
                RenderNativeFlowObject(pdf, paragraphSpacing,
                    flow => flow.Drawing(drawing, align, spacingBefore: before, spacingAfter: after, style: drawingStyle));
            }
        }

        private static string? GetNativeSupplementalTextAfterRuns(string content, IReadOnlyList<WordParagraph> runs) {
            if (string.IsNullOrEmpty(content)) {
                return null;
            }

            var renderedText = new StringBuilder();
            foreach (WordParagraph run in runs) {
                if (run.IsImage || string.IsNullOrEmpty(run.Text)) {
                    continue;
                }

                renderedText.Append(run.Text);
            }

            if (renderedText.Length == 0) {
                return content;
            }

            string emittedText = renderedText.ToString();
            if (content.Length <= emittedText.Length ||
                !content.StartsWith(emittedText, StringComparison.Ordinal)) {
                return null;
            }

            return content.Substring(emittedText.Length);
        }

        private static bool IsNativeTextWrappingBreak(WordParagraph run) =>
            run.IsBreak && run.Break?.BreakType != WordBreakType.Page;

        private static WordTextBox? GetNativeParagraphTextBox(WordParagraph paragraph, out string? fallbackText) {
            WordTextBox? textBox = FindNativeParagraphTextBox(paragraph);
            fallbackText = GetNativeTextBoxPlainText(paragraph, textBox);
            return textBox;
        }

        private static WordTextBox? FindNativeParagraphTextBox(WordParagraph paragraph) {
            return GetNativeVisibleTextBoxes(paragraph, GetNativeRuns(paragraph)).FirstOrDefault();
        }

        private static string? GetNativeParagraphTextBoxPlainText(WordParagraph paragraph) {
            return GetNativeTextBoxPlainText(paragraph, FindNativeParagraphTextBox(paragraph));
        }

        private static string? GetNativeTextBoxPlainText(WordParagraph paragraph, WordTextBox? textBox) {
            if (textBox == null || textBox.ContentNode().IsNone) {
                return null;
            }

            string textBoxText = ResolveNativeBuiltInPropertyPlaceholders(
                paragraph._document,
                string.Join("\n", GetNativeTextBoxParagraphs(textBox)
                    .Select(inner => inner.Text.TrimEnd('\r', '\n'))));
            return string.IsNullOrWhiteSpace(textBoxText) ? null : textBoxText;
        }

        private static void RenderNativeTextBox(INativePdfFlow pdf, WordTextBox textBox, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap, string? fallbackText, int depth, WordParagraph host, PdfCore.PdfParagraphStyle hostStyle, double leading) {
            if (depth > MaximumNativeHeaderFooterTextBoxNestingDepth)
                throw new InvalidDataException($"Text-box nesting exceeds the supported limit of {MaximumNativeHeaderFooterTextBoxNestingDepth} levels.");
            IReadOnlyList<WordParagraph> paragraphs = GetNativeTextBoxParagraphs(textBox);
            if (paragraphs.Count == 0 && !string.IsNullOrWhiteSpace(fallbackText)) {
                PdfCore.PdfPanelStyle fallbackStyle = CreateNativeTextBoxPanelStyle(textBox, host, hostStyle, leading);
                pdf.PanelParagraph(builder => builder.AddText(NormalizeNativeDirectText(fallbackText)), fallbackStyle, global::OfficeIMO.OfficeAlignment.Left);
                return;
            }

            if (paragraphs.Count == 0) {
                return;
            }

            PdfCore.PdfPanelStyle style = CreateNativeTextBoxPanelStyle(textBox, host, hostStyle, leading);
            pdf.Panel(contentBuilder => {
                for (int index = 0; index < paragraphs.Count; index++) {
                    WordParagraph paragraph = paragraphs[index];
                    List<WordParagraph> runs = GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext);
                    if (GetNativeVisibleTextBoxes(paragraph, runs).Count > 0) {
                        RenderNativeMixedTextBoxes(new NativePdfColumnFlow(contentBuilder, pdf.PageSize),
                            paragraph, runs, getMarker(paragraph), getMarker, footnoteNumbersById,
                            options, nativeDefaults, nativeFontMap, depth);
                        continue;
                    }
                    bool hasEquationContent = paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0;
                    string content = hasEquationContent
                        ? AppendNativeTextWithEquation(paragraph.Text, paragraph)
                        : paragraph.IsHyperlink && paragraph.Hyperlink != null ? paragraph.Hyperlink.Text : paragraph.Text;
                    if (nativeDefaults.RunningContentContext != null && !hasEquationContent)
                        content = string.Concat(runs.Select(run => run.Text));
                    bool hasRenderableRuns = runs.Any(run => IsNativeRenderableTextRun(run, paragraph));
                    string renderContent = hasRenderableRuns || ShouldRenderNativeDirectText(paragraph, runs, content) ? content : string.Empty;
                    List<int> paragraphFootnoteNumbers = GetNativeParagraphFootnoteNumbers(paragraph, runs, Array.Empty<int>(), footnoteNumbersById);
                    PdfCore.PdfParagraphStyle paragraphStyle = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
                    RecordNativeParagraphBarTabDiagnostics(paragraph, options, "text-box paragraph");
                    if (getMarker(paragraph) is { } paragraphMarker) {
                        ApplyNativeInlineListIndent(paragraph, paragraphStyle);
                        ApplyNativeInlineListMarkerAlignment(paragraph, paragraphMarker.Marker, paragraphStyle, nativeDefaults, nativeFontMap);
                    }
                    paragraphStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
                    paragraphStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
                    contentBuilder.Paragraph(builder => AddNativeParagraphContent(builder, paragraph, getMarker(paragraph),
                        runs, hasRenderableRuns, renderContent, paragraphFootnoteNumbers, footnoteNumbersById, options, nativeDefaults, nativeFontMap,
                        inlineMarkerColumnWidth: ResolveNativeInlineListMarkerColumnWidth(paragraph, getMarker(paragraph)?.Marker ?? string.Empty, paragraphStyle, nativeDefaults, nativeFontMap)),
                        ResolveNativeParagraphAlign(paragraph), style: paragraphStyle);
                }
            }, style);
        }

        /// <summary>The paragraphs of a text box's own content, without those of boxes inside it.</summary>
        private static List<WordParagraph> GetNativeTextBoxParagraphs(WordDocument document, OfficeXmlNode content) =>
            content.ModelDescendants("p")
                .Where(paragraph => paragraph.Ancestor(WordXml.W, "txbxContent") == content)
                .Select(paragraph => {
                    OfficeXmlNode firstRun = paragraph.ModelDescendants("r")
                        .FirstOrDefault(run => run.Ancestor(WordXml.W, "p") == paragraph);
                    return firstRun.IsNone ? document.ParagraphView(paragraph) : document.RunView(paragraph, firstRun);
                })
                .ToList();

        private static IReadOnlyList<WordParagraph> GetNativeTextBoxParagraphs(WordTextBox textBox) {
            OfficeXmlNode content = textBox.ContentNode();
            IReadOnlyList<WordParagraph> directParagraphs = content.IsNone
                ? Array.Empty<WordParagraph>()
                : GetNativeTextBoxParagraphs(textBox.Document, content);
            if (HasNativeRenderableTextBoxText(directParagraphs) || directParagraphs.Any(paragraph => paragraph.IsListItem)) {
                return directParagraphs;
            }

            IReadOnlyList<WordParagraph> elementParagraphs = CollapseNativeParagraphElements(textBox.Elements)
                .OfType<WordParagraph>()
                .ToList();
            return elementParagraphs.GroupBy(paragraph => paragraph.Node()).Select(group => group.First()).ToList();
        }

        private static bool HasNativeRenderableTextBoxText(IEnumerable<WordParagraph> paragraphs) {
            foreach (WordParagraph paragraph in paragraphs) {
                List<WordParagraph> runs = GetNativeRuns(paragraph);
                if (runs.Count == 0 && !IsNativeHiddenTextRun(paragraph) &&
                    WordConverterNodes.FieldVisibilityForParagraph(paragraph.Node()).IsVisible &&
                    !paragraph.Node().HasDescendant(WordXml.W, "fldChar") &&
                    !string.IsNullOrWhiteSpace(paragraph.Text)) {
                    return true;
                }

                if (runs.Any(run => IsNativeRenderableTextRun(run, paragraph) && !string.IsNullOrWhiteSpace(run.Text))) {
                    return true;
                }
            }

            return false;
        }

        private static global::OfficeIMO.OfficeAlignment MapNativeTextBoxBoxAlign(WordHorizontalPlacement alignment) {
            switch (alignment) {
                case WordHorizontalPlacement.Center:
                    return global::OfficeIMO.OfficeAlignment.Center;
                case WordHorizontalPlacement.Right:
                case WordHorizontalPlacement.Outside:
                    return global::OfficeIMO.OfficeAlignment.Right;
                default:
                    return global::OfficeIMO.OfficeAlignment.Left;
            }
        }

        private static void RenderNativeHeading(INativePdfFlow pdf, int level, string text, Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            PdfCore.PdfHeadingStyle style = CreateNativeWordHeadingStyle(level, paragraph, paragraphStyle, nativeDefaults, nativeFontMap);
            string normalizedText = NormalizeNativeDirectText(text);
            if (string.IsNullOrWhiteSpace(normalizedText)) {
                return;
            }

            // The heading frame starts at the left indent; a positive first-line indent
            // offsets only the opening line, as in the body paragraph route.
            double firstLineIndent = paragraphStyle.FirstLineIndent.ToPoints();
            Action<PdfCore.PdfParagraph> content = firstLineIndent > 0.001D
                ? builder => {
                    builder.AddRuns(new[] {
                        PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineBox(global::OfficeIMO.OfficeLength.Points(firstLineIndent),
                            global::OfficeIMO.OfficeLength.Points(0.01D), borderWidth: global::OfficeIMO.OfficeLength.Points(0D)) { IsTextSpacer = true })
                    });
                    build(builder);
                }
                : build;
            global::OfficeIMO.OfficeColor? fill = ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph));
            NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
            // A single rule above or below stays with the caller; any other border frames the heading as it does a paragraph.
            PdfCore.PdfPanelStyle? frame = HasNativeOnlyTopParagraphBorder(borders) || HasNativeOnlyBottomParagraphBorder(borders) ||
                !HasNativeParagraphBorder(borders) ? null : CreateNativeParagraphPanelStyle(paragraph, paragraphStyle);
            if (fill == null && frame == null) {
                pdf.Heading(level, normalizedText, content, align, color, style);
                return;
            }

            // The shading fills the heading's text frame between its indents and excludes the spacing
            // around it, so the panel owns that spacing and the keep. Border rules stay with the caller.
            PdfCore.PdfPanelStyle panelStyle = frame ?? new PdfCore.PdfPanelStyle {
                OpenSideOutset = NativeParagraphBorderHorizontalGapPoints,
                Background = fill,
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0D),
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D)),
                PaddingTopOverride = 0D,
                PaddingBottomOverride = 0D,
                LeftInset = global::OfficeIMO.OfficeLength.Points(style.LeftIndent),
                RightInset = global::OfficeIMO.OfficeLength.Points(style.RightIndent),
                RepeatFragmentDecoration = true,
                SpacingBefore = style.SpacingBefore ?? global::OfficeIMO.OfficeLength.Zero,
                ApplySpacingBeforeAtTop = style.ApplySpacingBeforeAtTop,
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(style.GetSpacingAfter(style.GetLeading(style.GetFontSize(level)))),
                ClipSpacingAfterAtFrameEnd = true,
                JoinsPrevious = HasNativeMatchingBorderNeighbor(paragraph, borders, next: false),
                KeepWithNext = style.KeepWithNext
            };
            style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            style.LeftIndent -= panelStyle.LeftInset.ToPoints();
            style.RightIndent -= panelStyle.RightInset.ToPoints();
            // Automatic text resolves against the painted fill while the heading content is built here.
            global::OfficeIMO.OfficeColor? headingColor = color;
            if (ResolveNativeParagraphDefaultColor(paragraph) == null) {
                using NativePaintedPanelScope scope = EnterNativePaintedPanel(paragraph, fill);
                headingColor = ResolveNativeAutomaticTextColor(paragraph) ?? color;
            }
            pdf.Panel(panel => panel.Heading(level, normalizedText, builder => {
                using NativePaintedPanelScope paintedPanel = EnterNativePaintedPanel(paragraph, fill);
                content(builder);
            }, align, headingColor, style), panelStyle);
        }

        private static string GetNativeHeadingText(string content, IReadOnlyList<WordParagraph> runs, WordParagraph paragraph, NativeFontMap nativeFontMap, bool hasEquationContent) {
            // Equation content is assembled from the Open XML child order, including field
            // results. Ordinary text runs alone omit the math node in a mixed heading.
            if (hasEquationContent) {
                return ApplyNativeTextTransform(NormalizeNativeDirectText(content), paragraph, nativeFontMap: nativeFontMap);
            }

            var builder = new StringBuilder();
            foreach (WordParagraph run in runs) {
                if (run.IsImage) {
                    continue;
                }

                if (IsNativeHiddenTextRun(run, paragraph)) {
                    continue;
                }

                if (IsNativeTextWrappingBreak(run)) {
                    builder.Append(' ');
                    if (string.IsNullOrEmpty(run.Text)) {
                        continue;
                    }
                }

                if (!string.IsNullOrEmpty(run.Text)) {
                    builder.Append(ApplyNativeTextTransform(run.Text, run, paragraph, nativeFontMap: nativeFontMap));
                }
            }

            string runText = NormalizeNativeDirectText(builder.ToString());
            if (!string.IsNullOrWhiteSpace(runText)) {
                return runText;
            }

            return ApplyNativeTextTransform(NormalizeNativeDirectText(content), paragraph, nativeFontMap: nativeFontMap);
        }

        private static bool IsNativeRenderableTextRun(WordParagraph run, WordParagraph? fallback = null) =>
            !run.IsImage &&
            !string.IsNullOrEmpty(run.Text) &&
            !IsNativeHiddenTextRun(run, fallback);

        private static bool ShouldRenderNativeDirectText(WordParagraph paragraph, IReadOnlyList<WordParagraph> runs, string content) =>
            // An equation is not one of the runs, so runs without text beside it don't leave the paragraph empty.
            (runs.Count == 0 || runs.All(run => string.IsNullOrEmpty(run.Text)) && paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0) &&
            !string.IsNullOrEmpty(content) &&
            !(paragraph.SdtRunNode() is { Exists: true } control && IsNativeRepeatingSectionControl(control)) &&
            WordConverterNodes.FieldVisibilityForParagraph(paragraph.Node()).IsVisible &&
            !paragraph.Node().HasDescendant(WordXml.W, "fldChar") &&
            // Hidden equations are not in the content, and one shown again in a hidden paragraph is.
            (paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0 || !IsNativeHiddenTextRun(paragraph));

        private static string NormalizeNativeDirectText(string? text) {
            if (string.IsNullOrEmpty(text)) {
                return string.Empty;
            }

            return text!
                .Replace("\r\n", " ")
                .Replace('\r', ' ')
                .Replace('\n', ' ')
                .Replace('\t', ' ');
        }

        private static PdfCore.PdfHeadingStyle CreateNativeWordHeadingStyle(int level, WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
            // Word resolves heading metrics like any other paragraph: document defaults,
            // then the style chain, then direct formatting. The paragraph style already
            // carries that result, so a value missing from the heading style inherits it.
            var style = new PdfCore.PdfHeadingStyle {
                OutlinedByPageMark = true,
                AnchoredCanvas = paragraphStyle.AnchoredCanvas,
                SuppressLineNumbers = paragraphStyle.SuppressLineNumbers,
                UseWordJustificationSpacing = paragraphStyle.UseWordJustificationSpacing,
                JustificationMode = paragraphStyle.JustificationMode,
                JustifyExplicitLineBreaks = paragraphStyle.JustifyExplicitLineBreaks,
                JustifyLastLine = paragraphStyle.JustifyLastLine,
                AlignJustifiedRemainderRight = paragraphStyle.AlignJustifiedRemainderRight,
                CompressJustifiedWordSpaces = paragraphStyle.CompressJustifiedWordSpaces,
                // Like body text, the line box follows the sizes of the visible runs, not the style's size.
                FontSize = paragraphStyle.FontSize,
                LineHeight = paragraphStyle.LineHeight ?? nativeDefaults.ParagraphLineHeight,
                LayoutLineSpacing = paragraphStyle.LayoutLineSpacing,
                SpacingBefore = paragraphStyle.SpacingBefore,
                SpacingAfter = paragraphStyle.SpacingAfter ?? global::OfficeIMO.OfficeLength.Points(0D),
                Bold = false,
                // Page and column tops drop the space before as they do for body text.
                ApplySpacingBeforeAtTop = false
            };
            // A heading's paragraph indent narrows its text frame, so it lines up with indented body text.
            style.LeftIndent = paragraphStyle.IndentStart.ToPoints() + Math.Min(paragraphStyle.FirstLineIndent.ToPoints(), 0D);
            style.RightIndent = paragraphStyle.IndentEnd.ToPoints();
            style.DefaultTabStopWidth = paragraphStyle.DefaultTabStopWidth?.ToPoints();
            foreach (PdfCore.PdfTabStop stop in ResolveNativeParagraphTabStops(paragraph, style.LeftIndent, 0D, style.RightIndent))
                style.AddTabStop(stop);
            // The frame starts at a hanging opening line, so the implicit stop sits where the other lines start.
            double hanging = paragraphStyle.IndentStart.ToPoints() - style.LeftIndent;
            if (hanging > 0.001D) {
                style.AddTabStop(new PdfCore.PdfTabStop(global::OfficeIMO.OfficeLength.Points(hanging)));
                if (!paragraphStyle.IndentsFromRight) style.HangingIndent = hanging;
            }
            style.KeepWithNext = paragraphStyle.KeepWithNext;
            if (!paragraphStyle.KeepTogether) style.LinePagination = paragraphStyle;
            foreach (string family in ResolveNativeParagraphStyleFontFamilies(paragraph._document, paragraph.StyleId)) {
                if (nativeFontMap.TryGetNamedFontFamily(family, out string? registeredHeadingFamily)) {
                    style.FontFamily = registeredHeadingFamily;
                    break;
                }
                if (nativeFontMap.TryGetFontSlot(family, out PdfCore.PdfStandardFont headingFont)) {
                    style.Font = headingFont;
                    break;
                }
            }

            return style;
        }

        private static void AddNativeRun(
            PdfCore.PdfParagraph builder,
            WordParagraph run,
            WordParagraph paragraphStyleFallback,
            IReadOnlyList<WordTabStop> tabStops,
            ref int tabIndex,
            WordPdfExportOptions? options,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap) {
            if (HasNativePositionalTabs(run)) {
                if (IsNativeHiddenTextRun(run, paragraphStyleFallback)) return;
                foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                    if (child.IsW("ptab")) {
                        builder.AddRuns(new[] { CreateNativePositionalTab(child, run, paragraphStyleFallback, nativeDefaults, nativeFontMap) });
                    } else {
                        WordParagraph view = CreateNativeRunContentView(run, new[] { child });
                        AddNativeRun(builder, view.GetTextWithNonTextBreakReplacement('\n'), view, paragraphStyleFallback, tabStops, ref tabIndex,
                            options, nativeDefaults, nativeFontMap);
                    }
                }
                return;
            }
            AddNativeRun(builder, run.GetTextWithNonTextBreakReplacement('\n'), run, paragraphStyleFallback, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap);
        }

        private static void AddNativeRun(
            PdfCore.PdfParagraph builder,
            string text,
            WordParagraph run,
            WordParagraph paragraphStyleFallback,
            IReadOnlyList<WordTabStop> tabStops,
            ref int tabIndex,
            WordPdfExportOptions? options,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap) {
            if (string.IsNullOrEmpty(text) || IsNativeHiddenTextRun(run, paragraphStyleFallback)) {
                return;
            }

            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(run, paragraphStyleFallback, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
            style = style with { FontSize = style.FontSize ?? nativeFontMap.DefaultFontSize ?? nativeDefaults.FontSize };
            MapNativeSymbolFontText(ref text, ref style, run, nativeFontMap);
            int firstRun = builder.Runs.Count;
            if (CreateNativeLegacyCheckBoxRun(text, run, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap, style) is { } checkBox)
                builder.AddRuns(new[] { checkBox });
            else AddNativeCasedText(builder, text, style, tabStops, ref tabIndex, run.IsHyperlink ? run.Hyperlink : null, nativeDefaults.BookmarkTargets);
            MarkNativeClearingBreaks(builder.Runs, firstRun, run);
            if (ResolveNativeRunOnOffValue(run, GetNativeRunProperties(run), "snapToGrid") != false)
                builder.ReplaceRunsFrom(firstRun, added => ApplyNativeCharacterGrid(paragraphStyleFallback, added, nativeDefaults));
            if (CurrentNativeReviewMarkup != null || CurrentNativeStyleReferences != null) builder.ReplaceRunsFrom(firstRun, added =>
                KeepNativeBalloonAnchorAtItsWord(added.Select(item => ApplyNativeReviewMarkup(item, run, style)).ToList()));

            ResetNativeTextStyle(builder);
        }

        /// <summary>Gives the line breaks laid out for a run the side their <c>w:clear</c> frees of floating objects.</summary>
        private static void MarkNativeClearingBreaks(IReadOnlyList<PdfCore.PdfTextRun> runs, int first, WordParagraph run) {
            List<PdfCore.PdfFloatClearance>? sides = null;
            foreach (OfficeXmlNode child in run.ProjectedRunChildNodes()) {
                // Every kind of line break is laid out, so each one takes its place in the count.
                int lines = child.IsW("br") || child.IsW("cr") ? 1 : child.IsW("t") ? child.InnerText.Count(character => character == '\n') : 0;
                for (int line = 0; line < lines; line++) (sides ??= new List<PdfCore.PdfFloatClearance>()).Add(child.WAttr("clear") switch {
                    "all" => PdfCore.PdfFloatClearance.All,
                    "left" => PdfCore.PdfFloatClearance.Left,
                    "right" => PdfCore.PdfFloatClearance.Right,
                    _ => PdfCore.PdfFloatClearance.None
                });
            }
            if (sides == null || sides.All(side => side == PdfCore.PdfFloatClearance.None)) return;
            int index = 0;
            for (int position = first; position < runs.Count && index < sides.Count; position++)
                if (runs[position].Text == "\n") runs[position].FloatClearance = sides[index++];
        }

        private static void AddNativeEquationContent(
            PdfCore.PdfParagraph builder,
            WordParagraph paragraph,
            IReadOnlyList<WordTabStop> tabStops,
            ref int tabIndex,
            WordPdfExportOptions? options,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap,
            NativeNoteNumbering notes,
            ISet<int> emittedNoteTokens) {
            var controls = new NativeEquationControlRuns(paragraph, nativeDefaults);
            var inlineControls = new NativeInlineContentControlProjection(tableCell: false);
            foreach (WordEquationContentSegment segment in GetNativeVisibleEquationContentSegments(paragraph)) {
                WordParagraph sourceRun = CreateNativeEquationSegmentRun(segment, paragraph);
                if (controls.Find(segment, sourceRun) is { } segmentRuns) {
                    foreach (WordParagraph run in segmentRuns) {
                        if (inlineControls.TryCreateRuns(run, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap, tabStops, ref tabIndex,
                            out IReadOnlyList<PdfCore.PdfTextRun> controlRuns)) builder.AddRuns(controlRuns);
                        else AddNativeRun(builder, run, paragraph, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap);
                    }
                    continue;
                }
                if (segment.ArtifactNode().Exists && TryCreateNativeNoteMarker(segment.ArtifactNode(),
                    sourceRun, paragraph, notes, nativeDefaults, nativeFontMap, NativeTableRunStyleDefaults.Empty, false,
                    out PdfCore.PdfTextRun? marker, out int? token)) {
                    builder.AddRuns(new[] { marker! });
                    if (token.HasValue) emittedNoteTokens.Add(token.Value);
                    continue;
                }
                if (TryCreateNativeEquationRuns(segment, sourceRun, paragraph, NativeTableRunStyleDefaults.Empty, nativeDefaults, nativeFontMap,
                    out List<PdfCore.PdfTextRun?> equationRuns)) {
                    foreach (PdfCore.PdfTextRun? equationRun in equationRuns) {
                        if (equationRun != null) builder.AddRuns(new[] { equationRun });
                        else AddNativeRun(builder, "\n", sourceRun, paragraph, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap);
                    }
                    continue;
                }
                string visibleText = GetNativeEquationSegmentText(segment);
                if (string.IsNullOrEmpty(visibleText)) continue;
                AddNativeRun(builder, visibleText, sourceRun, paragraph, tabStops, ref tabIndex, options, nativeDefaults, nativeFontMap);
            }
        }

        private static string GetNativeEquationSegmentText(WordEquationContentSegment segment) {
            if (segment.Equation != null) return segment.Equation.Text;
            if (segment.Text != null) return segment.Text;
            if (segment.ArtifactElement.IsW("sym")) return TryMapNativeSymbol(segment.ArtifactElement, out string symbol) ? symbol : string.Empty;
            return segment.IsRunArtifact &&
                (segment.ArtifactNode().IsW("br") || segment.ArtifactNode().IsW("cr"))
                    ? "\n"
                    : string.Empty;
        }

        // Word draws no underline for a w:u without w:val (often written just to carry w:color).
        private static OfficeTextDecorationStyle? MapNativeUnderlineStyle(OfficeXmlNode underline) =>
            underline.IsNone ? null : MapNativeUnderlineStyle(underline.WVal());

        private static OfficeTextDecorationStyle? MapNativeUnderlineStyle(string? value) {
            switch (value) {
                case null: return null;
                case "none": return OfficeTextDecorationStyle.None;
                case "words": return OfficeTextDecorationStyle.Words;
                case "double":
                case "wavyDouble": return OfficeTextDecorationStyle.Double;
                case "dotted":
                case "dottedHeavy": return OfficeTextDecorationStyle.Dotted;
                case "wave":
                case "wavyHeavy": return OfficeTextDecorationStyle.Wavy;
                case "dash":
                case "dashedHeavy":
                case "dashLong":
                case "dashLongHeavy":
                case "dotDash":
                case "dashDotHeavy":
                case "dotDotDash":
                case "dashDotDotHeavy": return OfficeTextDecorationStyle.Dashed;
                default: return OfficeTextDecorationStyle.Single;
            }
        }

        private static OfficeTextDecorationStyle? MapNativeStrikeStyle(OfficeXmlNode runProperties) {
            bool? strike = runProperties.WChild("strike").OnOff();
            bool? doubleStrike = runProperties.WChild("dstrike").OnOff();
            if (!strike.HasValue && !doubleStrike.HasValue) return null;
            if (doubleStrike == true) return OfficeTextDecorationStyle.Double;
            if (strike == true) return OfficeTextDecorationStyle.Single;
            return OfficeTextDecorationStyle.None;
        }

        private static global::OfficeIMO.OfficeTextBaseline MapNativeTextBaseline(string? baseline) =>
            baseline == "superscript"
                ? global::OfficeIMO.OfficeTextBaseline.Superscript
                : baseline == "subscript"
                    ? global::OfficeIMO.OfficeTextBaseline.Subscript
                    : global::OfficeIMO.OfficeTextBaseline.Normal;

        // A run inside a hyperlink keeps its own formatting, including the markup view's revision formatting;
        // the hyperlink's first run only stands in when the view has no run of its own.
        private static OfficeXmlNode GetNativeRunProperties(WordParagraph paragraph) =>
            paragraph.IsHyperlink && paragraph.RunPropertiesNode().IsNone
                ? paragraph.Hyperlink?.RunPropertiesNode() ?? default
                : paragraph.RunPropertiesNode();

        // The colour of the paragraph mark is the mark's own: runs without a colour take the style's.
        private static global::OfficeIMO.OfficeColor? ResolveNativeParagraphDefaultColor(WordParagraph paragraph) =>
            ParseNativeColor(GetNativeParagraphStyleDefaults(paragraph).ColorHex);

        private static PdfCore.PdfStandardFont? ResolveNativeTextRunFont(WordParagraph paragraph, NativeCharacterStyleDefaults characterStyleDefaults, NativeParagraphStyleDefaults styleDefaults, NativeTableRunStyleDefaults tableRunStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            foreach (string family in EnumerateNativeParagraphOwnFontFamilies(paragraph)
                .Concat(EnumerateNativeStyleFontFamilies(characterStyleDefaults, styleDefaults, tableRunStyleDefaults,
                    nativeDefaults, nativeFontMap?.UsePdfDefaultForDocumentDefaultFont != true))) {
                if (TryResolveNativeMappedFont(family, nativeFontMap, out PdfCore.PdfStandardFont font)) return font;
            }

            return null;
        }

        private static bool TryResolveNativeMappedFont(string? familyName, NativeFontMap? nativeFontMap, out PdfCore.PdfStandardFont font) =>
            (nativeFontMap != null && nativeFontMap.TryGetFontSlot(familyName, out font)) ||
            PdfCore.PdfStandardFontMapper.TryMapFontFamily(
                familyName == null ? null : OfficeFontFamilyParser.Quote(familyName), out font);

        private static string? ResolveNativeTextRunFontFamily(
            WordParagraph paragraph,
            NativeCharacterStyleDefaults characterStyleDefaults,
            NativeParagraphStyleDefaults styleDefaults,
            NativeTableRunStyleDefaults tableRunStyleDefaults,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap? nativeFontMap) {
            if (nativeFontMap == null) {
                return null;
            }

            foreach (string? familyName in EnumerateNativeParagraphOwnFontFamilies(paragraph)
                .Concat(EnumerateNativeStyleFontFamilies(characterStyleDefaults, styleDefaults, tableRunStyleDefaults,
                    nativeDefaults, !nativeFontMap.UsePdfDefaultForDocumentDefaultFont))) {
                if (string.IsNullOrWhiteSpace(familyName)) {
                    continue;
                }

                if (nativeFontMap.TryGetNamedFontFamily(familyName, out string? registeredFamilyName)) {
                    return registeredFamilyName;
                }

                // A standard-family match at a higher-precedence source must stop
                // lower-precedence named defaults from overriding the run.
                if (TryResolveNativeMappedFont(familyName, nativeFontMap, out _)) {
                    return null;
                }
            }

            return null;
        }

        private static void AddNativeRunText(PdfCore.PdfParagraph builder, string text, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex) {
            int currentTabIndex = tabIndex;
            AddNativeTextSegments(
                text,
                value => builder.AddText(value),
                () => builder.AddLineBreak(),
                () => {
                    AddNativeTab(builder, tabStops, currentTabIndex);
                    currentTabIndex++;
                },
                () => currentTabIndex = 0);
            tabIndex = currentTabIndex;
        }

        private static void AddNativeTextSegments(string text, Action<string> addText, Action addLineBreak, Action addTab, Action resetTabs) {
            if (string.IsNullOrEmpty(text)) {
                return;
            }

            var buffer = new StringBuilder();
            for (int index = 0; index < text.Length; index++) {
                char ch = text[index];
                if (ch == '\r') {
                    if (index + 1 < text.Length && text[index + 1] == '\n') {
                        continue;
                    }

                    Flush();
                    addLineBreak();
                    resetTabs();
                    continue;
                }

                if (ch == '\n') {
                    Flush();
                    addLineBreak();
                    resetTabs();
                    continue;
                }

                if (ch == '\t') {
                    Flush();
                    addTab();
                    continue;
                }

                // Word prints a literal line separator as a blank character and stays on the line.
                buffer.Append(ch == '\u2028' ? ' ' : ch);
            }

            Flush();

            void Flush() {
                if (buffer.Length == 0) {
                    return;
                }

                addText(buffer.ToString());
                buffer.Length = 0;
            }
        }

        private static void AddNativeTab(PdfCore.PdfParagraph builder, IReadOnlyList<WordTabStop> tabStops, int tabIndex) {
            if (tabIndex < tabStops.Count) {
                WordTabStop tabStop = tabStops[tabIndex];
                builder.AddTab(MapNativeTabLeader(tabStop.Leader), MapNativeTabAlignment(tabStop.Alignment));
                return;
            }

            builder.AddTab();
        }

        /// <summary>Where a link leads: its address, or the bookmark it names and the destination that bookmark has in the PDF.</summary>
        private static (string? Uri, string? Bookmark, string? DestinationName) ResolveNativeHyperlinkTarget(WordHyperlink hyperlink, NativeBookmarkTargets? bookmarks) {
            Uri? uri = hyperlink.Uri;
            string? linkUri = uri != null && uri.IsAbsoluteUri ? uri.AbsoluteUri : null;
            string? bookmark = linkUri != null || string.IsNullOrWhiteSpace(hyperlink.Anchor) ? null : hyperlink.Anchor;
            return (linkUri, bookmark, bookmarks == null ? bookmark : bookmarks.Resolve(bookmark));
        }

        private static void AddNativeHyperlinkRun(PdfCore.PdfParagraph builder, string text, WordHyperlink hyperlink, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex, NativeResolvedTextStyle? style = null, NativeBookmarkTargets? bookmarks = null) {
            (string? linkUri, string? sourceBookmark, string? bookmarkName) = ResolveNativeHyperlinkTarget(hyperlink, bookmarks);
            bool retainLinkAppearance = sourceBookmark != null && bookmarkName == null;
            if (linkUri == null && bookmarkName == null && !retainLinkAppearance) {
                AddNativeRunText(builder, text, tabStops, ref tabIndex);
                return;
            }

            string? contents = retainLinkAppearance ? null : GetNativeHyperlinkContents(hyperlink);
            int currentTabIndex = tabIndex;
            AddNativeTextSegments(
                text,
                value => {
                    // Word splits links into runs and often gives a space its own run. PDF link
                    // annotations need visible text, so a whitespace-only piece keeps the link's
                    // formatting but carries no target.
                    if (string.IsNullOrWhiteSpace(value)) {
                        builder.AddRuns(new[] {
                            style.HasValue
                                ? CreateNativeHyperlinkTextRun(value, null, null, null, style.Value)
                                : new PdfCore.PdfTextRun(value, underline: true)
                        });
                    } else if (style.HasValue) {
                        builder.AddRuns(new[] { CreateNativeHyperlinkTextRun(value, linkUri, bookmarkName, contents, style.Value) });
                    } else if (linkUri != null) {
                        builder.AddHyperlink(value, linkUri, contents: contents);
                    } else if (bookmarkName != null) {
                        builder.AddBookmarkLink(value, bookmarkName, contents: contents);
                    } else {
                        builder.AddRuns(new[] { new PdfCore.PdfTextRun(value, underline: true) });
                    }
                },
                () => builder.AddLineBreak(),
                () => {
                    AddNativeTab(builder, tabStops, currentTabIndex);
                    currentTabIndex++;
                },
                () => currentTabIndex = 0);
            tabIndex = currentTabIndex;
        }

        // Word gives links no look of their own: the blue and the underline come from the Hyperlink character style.
        private static PdfCore.PdfTextRun CreateNativeHyperlinkTextRun(
            string text,
            string? linkUri,
            string? bookmarkName,
            string? contents,
            NativeResolvedTextStyle style) =>
            style.ApplyTo(new PdfCore.PdfTextRun(
                text,
                bold: style.Bold,
                underline: style.Underline,
                color: style.Color,
                italic: style.Italic,
                strikethrough: style.Strike,
                fontSize: ((double?)(style.FontSize) is double physicalLength5 ? global::OfficeIMO.OfficeLength.Points(physicalLength5) : (global::OfficeIMO.OfficeLength?)null),
                standardFont: style.Font,
                linkUri: linkUri,
                linkContents: contents,
                baseline: style.Baseline,
                linkDestinationName: bookmarkName,
                backgroundColor: style.BackgroundColor,
                fontFamily: style.FontFamily,
                underlineStyle: style.Underline
                    ? style.UnderlineStyle == OfficeTextDecorationStyle.None
                        ? OfficeTextDecorationStyle.Single
                        : style.UnderlineStyle
                    : OfficeTextDecorationStyle.None,
                strikethroughStyle: style.StrikeStyle));

        private static string? GetNativeHyperlinkContents(WordHyperlink hyperlink) =>
            string.IsNullOrWhiteSpace(hyperlink.Tooltip) ? null : hyperlink.Tooltip;

        private static void AddNativeHyperlinkRun(PdfCore.PdfParagraph builder, WordHyperlink hyperlink, NativeBookmarkTargets? bookmarks = null) {
            int tabIndex = 0;
            AddNativeHyperlinkRun(builder, hyperlink.Text, hyperlink, Array.Empty<WordTabStop>(), ref tabIndex, bookmarks: bookmarks);
        }

        private static void RenderNativeHyperlink(INativePdfFlow pdf, WordHyperlink link, NativeBookmarkTargets? bookmarks) {
            if (link == null || string.IsNullOrEmpty(link.Text)) {
                return;
            }

            pdf.Paragraph(builder => AddNativeHyperlinkRun(builder, link, bookmarks));
        }



    }
}
