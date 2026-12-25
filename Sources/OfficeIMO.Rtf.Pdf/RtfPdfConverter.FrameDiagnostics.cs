namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    /// <summary>Records lost effective frame layout only for paragraphs projected by this operation.</summary>
    private static void RecordParagraphFrameDiagnostic(RtfDocument document, RtfParagraph paragraph,
        RtfPdfExportOptions options, string source) {
        if (!options.DiagnosedFrameParagraphs.Add(paragraph) ||
            !document.GetParagraphFormatting(paragraph).Frame.IsPlaced) return;
        AddConversionWarning(options, "ParagraphFrameFlattened", source,
            "RTF paragraph frames in table cells, notes and columns, or with a page or column break inside, are placed in ordinary flow.",
            RtfConversionAction.Flattened);
    }

    /// <summary>Uses the same effective story selection as running-text projection.</summary>
    private static void RecordHeaderFooterFrameDiagnostics(RtfDocument document, RtfPageSetup setup,
        IReadOnlyList<RtfHeaderFooter> declarations, RtfPdfExportOptions options) {
        if (!options.Includes(RtfPdfContent.HeaderFooters)) return;
        Record(GetDefaultHeaderFooter(declarations, isFooter: false), isFooter: false);
        Record(GetDefaultHeaderFooter(declarations, isFooter: true), isFooter: true);
        if (setup.DifferentFirstPageHeaderFooter) {
            Record(GetHeaderFooter(declarations, RtfHeaderFooterKind.FirstHeader), isFooter: false);
            Record(GetHeaderFooter(declarations, RtfHeaderFooterKind.FirstFooter), isFooter: true);
        }
        if (document.Settings.DifferentOddAndEvenPages == true) {
            Record(GetHeaderFooter(declarations, RtfHeaderFooterKind.LeftHeader), isFooter: false);
            Record(GetHeaderFooter(declarations, RtfHeaderFooterKind.LeftFooter), isFooter: true);
        }
        void Record(RtfHeaderFooter? story, bool isFooter) {
            if (story == null) return;
            bool plain = HasRunningStoryPresentationOverrides(options.PdfOptions, isFooter);
            foreach (RtfParagraph paragraph in story.Paragraphs)
            {
                if (plain) RecordParagraphFrameDiagnostic(document, paragraph, options, "HeaderFooter/Paragraph/Frame");
                RecordParagraphBarTabDiagnostic(document, paragraph, options,
                    omittedSource: plain ? "HeaderFooter/Paragraph/Tabs" : null);
            }
        }
    }
}
