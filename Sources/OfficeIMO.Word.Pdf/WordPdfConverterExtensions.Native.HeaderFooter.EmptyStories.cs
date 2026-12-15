using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static WordParagraph CreateNativeImplicitRunningParagraph(WordHeaderFooter story) =>
        story.Document.ParagraphView(WordConverterNodes.CreateDetachedParagraph(story.Node()));

    private static void ConfigureNativeImplicitRunningStories(PdfCore.PdfPageBuilder page, WordSection section,
        WordPdfExportOptions? options, NativeFontMap fontMap,
        IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers,
        NativeDocumentDefaults defaults, bool isFooter) {
        WordHeaderFooter? defaultStory = isFooter ? section.ResolveDefaultFooter() : section.ResolveDefaultHeader();
        WordHeaderFooter? firstStory = section.PageSetup.DifferentFirstPage
            ? isFooter ? section.ResolveFirstFooter() : section.ResolveFirstHeader() : null;
        WordHeaderFooter? evenStory = section.DocumentOddEvenSettingEnabled
            ? isFooter ? section.ResolveEvenFooter() : section.ResolveEvenHeader() : null;
        WordHeaderFooter?[] stories = { defaultStory, firstStory, evenStory };
        double distance = (isFooter ? checked((uint)(section.PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())) : checked((uint)(section.PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips()))) / 20D;
        for (int index = 0; index < stories.Length; index++) {
            WordHeaderFooter? story = stories[index];
            if (story == null) continue;
            bool geometryOnly = !isFooter && !HasNativeRunningStoryOverrides(options?.PdfOptions, isFooter: false) &&
                HasOnlyNativeFloatingGroupHeaderContent(story);
            if (story.Node().HasChildren() && !geometryOnly) continue;
            // An implicit source paragraph still owns its blank line geometry
            // when visible story text uses the caller-configured projection.
            // Configure only this variant; its siblings retain their overrides.
            var content = CreateNativeRunningStory(story, section, options, fontMap, listMarkers, defaults, isFooter,
                includeGeneratedPageNumber: false, geometryOnly: geometryOnly);
            if (isFooter) page.Footer(footer => {
                if (index == 1) footer.FirstPageContent(content, global::OfficeIMO.OfficeLength.Points(distance));
                else if (index == 2) footer.EvenPagesContent(content, global::OfficeIMO.OfficeLength.Points(distance));
                else footer.Content(content, global::OfficeIMO.OfficeLength.Points(distance));
            });
            else page.Header(header => {
                if (index == 1) header.FirstPageContent(content, global::OfficeIMO.OfficeLength.Points(distance));
                else if (index == 2) header.EvenPagesContent(content, global::OfficeIMO.OfficeLength.Points(distance));
                else header.Content(content, global::OfficeIMO.OfficeLength.Points(distance));
            });
            if (isFooter) RetainNativeTextFreeFooterProjection(page.Options, story, listMarkers, fontMap,
                index == 1 ? PdfCore.PdfRunningContentVariant.FirstPage
                    : index == 2 ? PdfCore.PdfRunningContentVariant.EvenPages : PdfCore.PdfRunningContentVariant.Default);
        }
        ReserveNativeEmptyRunningContentDistances(page.Options, !isFooter, defaultStory, firstStory, evenStory);
        page.Options.AllowRunningContentTextFallback(!isFooter);
    }

    // A flat fallback can omit an unsupported floating group. Its outer
    // paragraphs still occupy header flow, independently of the group's paint.
    private static bool HasOnlyNativeFloatingGroupHeaderContent(WordHeaderFooter story) {
        bool hasGroup = false;
        foreach (OfficeXmlNode node in story.Node().Elements()) {
            if (!node.IsW("p") || node.Elements().Any(child => !child.IsW("pPr") && !child.IsW("r"))) return false;
            WordParagraph paragraph = story.Document.ParagraphView(node);
            foreach (WordParagraph run in GetNativeRuns(paragraph)) {
                foreach (OfficeXmlNode content in run.EffectiveRunContentNodes()) {
                    if (content.IsW("rPr") || content.IsW("t") && string.IsNullOrWhiteSpace(content.InnerText)) continue;
                    if (!content.IsW("drawing") || !IsNativeShapeGroupDrawing(content) ||
                        !content.Child(WordXml.Wp, "anchor").Child(WordXml.Wp, "wrapNone").Exists ||
                        // Text inside the group's text boxes comes from the flat projection, which this route suppresses.
                        content.Descendants(WordXml.W, "t").Any(text => !string.IsNullOrWhiteSpace(text.InnerText))) return false;
                    if (!IsNativeHiddenTextRun(run, paragraph)) hasGroup = true;
                }
            }
        }
        return hasGroup;
    }

    private static void RetainNativeTextFreeFooterProjection(PdfCore.PdfCreateOptions options, WordHeaderFooter? story,
        IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeFontMap fontMap,
        PdfCore.PdfRunningContentVariant variant) {
        // Keep generated default numbers at their physical margin. The native
        // definition still owns table/object drawing and its body exclusion;
        // retaining text does not enable a second flat image/shape projection.
        if (story != null && GetNativeHeaderFooterText(story, listMarkers, fontMap) == null)
            options.RetainRunningContentTextProjection(isHeader: false, variant);
    }

    private static void RenderNativeImplicitRunningParagraph(INativePdfFlow flow, WordHeaderFooter story,
        NativeDocumentDefaults defaults, NativeFontMap fontMap) {
        // Word repairs an empty referenced part with a default-paragraph line.
        // It inherits typography and spacing before, but omits spacing after.
        // Keep the synthetic mark detached so conversion leaves the part unchanged.
        WordParagraph paragraph = CreateNativeImplicitRunningParagraph(story);
        if (ShouldRenderNativeEmptyParagraphLineBox(paragraph)) {
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, defaults, fontMap);
            style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            if (!TryRenderNativeBarEmptyParagraph(flow, paragraph, style, defaults, fontMap))
                flow.Spacer(style.SpacingBefore.GetValueOrDefault().ToPoints() + MeasureNativeEmptyParagraphLineHeight(paragraph, defaults, fontMap));
        }
    }

    private static void ReserveNativeEmptyRunningContentDistances(PdfCore.PdfCreateOptions options, bool isHeader,
        WordHeaderFooter? defaultStory, WordHeaderFooter? firstStory, WordHeaderFooter? evenStory) {
        if (defaultStory != null)
            options.ReserveEmptyRunningContentDistance(isHeader, PdfCore.PdfRunningContentVariant.Default);
        if (firstStory != null)
            options.ReserveEmptyRunningContentDistance(isHeader, PdfCore.PdfRunningContentVariant.FirstPage);
        if (evenStory != null)
            options.ReserveEmptyRunningContentDistance(isHeader, PdfCore.PdfRunningContentVariant.EvenPages);
    }
}
