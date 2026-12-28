using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Projects effective Word tabs into the resolved paragraph text frame for
    /// body, note, running-story and table-cell paragraphs without changing source XML.
    /// </summary>
    private static IReadOnlyList<PdfCore.PdfTabStop> ResolveNativeParagraphTabStops(
        WordParagraph paragraph, double leftIndent, double firstLineIndent, double rightIndent = 0D) {
        var result = new List<PdfCore.PdfTabStop>();
        bool modern = UsesModernNativeWordLayout(paragraph._document);
        double marginRoom = 0D;
        foreach (WordTabStop tabStop in GetNativeParagraphEffectiveTabStops(paragraph)
            .Where(tabStop => tabStop.Alignment != WordTabAlignment.Clear)
            .OrderBy(tabStop => tabStop.Position)) {
            // Source stops are relative to the containing text margin, while
            // PDF stops use the continuation-line text frame. A hanging first
            // line can reach stops at or before that frame's origin.
            double framePosition = tabStop.Position.ToPoints() - leftIndent;
            // Before Word 2013 a stop in the page margin is reached like any other.
            if (result.Count == 0 && !modern) marginRoom = GetNativeTabRoomInMargin(paragraph);
            result.Add(new PdfCore.PdfTabStop(
                global::OfficeIMO.OfficeLength.Points(framePosition),
                MapNativeTabAlignment(tabStop.Alignment),
                MapNativeTabLeader(tabStop.Leader)) {
                    DecimalSeparator = GetNativeDecimalTabSeparator(paragraph),
                    // Text wraps at the right indent, but a right tab still reaches its stop up to the margin.
                    LineEndAllowance = Math.Max(0D, rightIndent) + marginRoom,
                    KeepsTabsOnFullLine = !modern,
                    // Native Word emits this explicit pen width independently of
                    // the paragraph font. The shared engine owns line geometry.
                    BarWidth = global::OfficeIMO.OfficeLength.Points(0.14D)
                });
        }

        // A typed tab always stops at a hanging indent; the compatibility option about indents as tab stops
        // only covers the tab after a number.
        if (firstLineIndent < 0D &&
            !result.Any(tabStop => tabStop.Alignment != PdfCore.PdfTabAlignment.Bar && tabStop.Position.ToPoints() == 0D)) {
            result.Add(new PdfCore.PdfTabStop(global::OfficeIMO.OfficeLength.Points(0D)));
        }

        // Default stops stay at multiples of their interval from the text margin whatever the paragraph's own indents.
        if (leftIndent != 0D || firstLineIndent != 0D)
            result.Add(new PdfCore.PdfTabStop(global::OfficeIMO.OfficeLength.Points(-leftIndent)) { IsDefaultStopOrigin = true });
        return result;
    }

    // Text reaches into the page margin only from a page's single column, and no further than the narrowest margin.
    private static double GetNativeTabRoomInMargin(WordParagraph paragraph) =>
        paragraph.Node().Ancestors().Any(node => node.IsW("tc") || node.IsW("txbxContent")) ? 0D
            : GetNativeStyleLookupCache(paragraph._document)?.TabRoomInMargin ?? 0D;

    /// <summary>The narrowest right margin of the sections as they are exported. On facing pages Word lets text reach past the page there.</summary>
    private static double MeasureNativeTabRoomInMargin(WordDocument document, WordPdfExportOptions? options) =>
        document.Sections.Select(section => HasNativeTextColumns(section) ? 0D : GetNativeMargins(section, options, (0D, 0D)).Right.ToPoints())
            .DefaultIfEmpty(0D).Min();

    private static void RefreshNativeParagraphTabStops(WordParagraph paragraph, PdfCore.PdfParagraphStyle style) {
        style.ClearTabStops();
        foreach (PdfCore.PdfTabStop stop in ResolveNativeParagraphTabStops(paragraph, style.IndentStart.ToPoints(), style.FirstLineIndent.ToPoints(), style.IndentEnd.ToPoints()))
            style.AddTabStop(stop);
    }

    private static bool HasNativeParagraphBarTabs(WordParagraph paragraph) =>
        GetNativeParagraphEffectiveTabStops(paragraph).Any(stop =>
            stop.Alignment == WordTabAlignment.Bar);
}
