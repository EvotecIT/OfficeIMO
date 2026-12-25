using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    private static void RenderContinuousSectionBlocks(RtfDocument document, RtfSection section, int sectionIndex,
        PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state, PdfCore.PdfCreateOptions defaults,
        bool canContinueRunningStories, ref RtfSection currentPageSection, ref PdfCore.PdfCreateOptions currentPageOptions) {
        if (canContinueRunningStories && TryPrepareContinuousRunningStoryOptions(document, section,
            currentPageSection, currentPageOptions, defaults, options, out PdfCore.PdfCreateOptions? nextPageOptions)) {
            var page = new PdfCore.PdfPageBuilder(pdf, nextPageOptions!);
            ApplySectionHeaderFooters(document, section, page, pdf, options, state);
            // A source section can begin partway through a physical page. The
            // shared page owner retains that page's paint/frame and selects
            // this detached presentation only when a real later page starts.
            pdf.BeginRunningContentSection(sectionIndex, nextPageOptions!);
            currentPageOptions = nextPageOptions!;
            currentPageSection = section;
        } else {
            ReportContinuousSectionSettings(document, section, currentPageSection, currentPageOptions, defaults, options);
        }
        RenderSectionBlocks(document, section, pdf, options, state, currentPageOptions, sectionIndex);
    }

    // Keep this admission separate from the established continuous-column
    // route. Notes can cross earlier boundaries, so inspect body ownership
    // once for the document rather than only the adjacent section pair.
    private static bool SupportsContinuousRunningStoryDocument(RtfDocument document) =>
        document.Settings.DifferentOddAndEvenPages != true && document.Settings.MirrorMargins != true &&
        document.Settings.Direction != RtfTextDirection.RightToLeft &&
        document.Sections.All(section =>
            (section.ColumnCount ?? Math.Max(1, section.Columns.Count)) == 1 &&
            section.Columns.Count == 0 && !section.ColumnSeparator &&
            section.Direction != RtfTextDirection.RightToLeft &&
            section.VerticalAlignment is null or OfficeSectionVerticalAlignment.Top &&
            // A stored distance/start/restart does not enable line numbers.
            // Word commonly writes linex0 even while numbering is inactive.
            section.LineNumbering.CountBy is null or 0 &&
            !document.GetPageSetup(section).DifferentFirstPageHeaderFooter) &&
        document.Blocks.All(block => block is RtfParagraph paragraph &&
            !document.GetParagraphFormatting(paragraph).Frame.HasAnyValue &&
            paragraph.Inlines.All(inline => inline is RtfRun { Note: null } ||
                inline is RtfBreak { Kind: not RtfBreakKind.Column }));

    private static bool TryPrepareContinuousRunningStoryOptions(RtfDocument document, RtfSection section,
        RtfSection previousSection, PdfCore.PdfCreateOptions previousOptions, PdfCore.PdfCreateOptions defaults,
        RtfPdfExportOptions options, out PdfCore.PdfCreateOptions? nextPageOptions) {
        nextPageOptions = null;
        if (!options.Includes(RtfPdfContent.HeaderFooters) ||
            HasRunningStoryPresentationOverrides(options.PdfOptions, isFooter: false) ||
            HasRunningStoryPresentationOverrides(options.PdfOptions, isFooter: true) ||
            options.PdfOptions?.PageSetup.DifferentFirstPage == true ||
            options.PdfOptions?.PageSetup.DifferentOddAndEvenPages == true ||
            section.PageSetup.PageNumberRestart == true ||
            (section.PageSetup.PageNumberStart.HasValue && section.PageSetup.PageNumberRestart != false)) return false;

        RtfPageSetup previousSetup = document.GetPageSetup(previousSection);
        RtfPageSetup requestedSetup = document.GetPageSetup(section);
        if (GetRunningStoryDistance(previousSetup.HeaderDistanceTwips) != GetRunningStoryDistance(requestedSetup.HeaderDistanceTwips) ||
            GetRunningStoryDistance(previousSetup.FooterDistanceTwips) != GetRunningStoryDistance(requestedSetup.FooterDistanceTwips)) return false;

        IReadOnlyList<RtfHeaderFooter> previousStories = options.GetEffectiveHeaderFooters(document, previousSection);
        IReadOnlyList<RtfHeaderFooter> requestedStories = options.GetEffectiveHeaderFooters(document, section);
        RtfHeaderFooter? previousHeader = GetDefaultHeaderFooter(previousStories, isFooter: false);
        RtfHeaderFooter? requestedHeader = GetDefaultHeaderFooter(requestedStories, isFooter: false);
        RtfHeaderFooter? previousFooter = GetDefaultHeaderFooter(previousStories, isFooter: true);
        if (previousHeader == null || requestedHeader == null || ReferenceEquals(previousHeader, requestedHeader) ||
            !ReferenceEquals(previousFooter, GetDefaultHeaderFooter(requestedStories, isFooter: true)) ||
            !IsPlainContinuousRunningStory(document, previousHeader) ||
            !IsPlainContinuousRunningStory(document, requestedHeader) ||
            !IsPlainContinuousRunningStory(document, previousFooter)) return false;

        // Reuse normal section setup on detached options. This neither adds
        // a PageBlock nor switches the current physical options or cursor.
        PdfCore.PdfCreateOptions requested = defaults.Clone();
        ApplyPageSetup(document, section, requested, defaults);
        if (requested.PageSetup.Size.Width != previousOptions.PageSetup.Size.Width || requested.PageSetup.Size.Height != previousOptions.PageSetup.Size.Height ||
            requested.PageSetup.Margins.Left != previousOptions.PageSetup.Margins.Left || requested.PageSetup.Margins.Right != previousOptions.PageSetup.Margins.Right ||
            requested.PageSetup.Margins.Top != previousOptions.PageSetup.Margins.Top || requested.PageSetup.Margins.Bottom != previousOptions.PageSetup.Margins.Bottom ||
            requested.PageNumberStyle != previousOptions.PageNumberStyle ||
            requested.PageBorder != null || previousOptions.PageBorder != null) return false;

        // Both font collection and actual capture use this source admission.
        // Only the rendering caller captures rich blocks and diagnostics.
        nextPageOptions = requested;
        return true;
    }

    private static bool IsPlainContinuousRunningStory(RtfDocument document, RtfHeaderFooter? story) =>
        story == null || story.Paragraphs.All(paragraph =>
            !document.GetParagraphFormatting(paragraph).Frame.HasAnyValue &&
            !RtfPdfMapping.HasPageBreakBefore(document, paragraph) &&
            paragraph.Inlines.All(inline => inline is RtfRun { Note: null } ||
                inline is RtfBreak { Kind: RtfBreakKind.Line or RtfBreakKind.SoftLine }));
}
