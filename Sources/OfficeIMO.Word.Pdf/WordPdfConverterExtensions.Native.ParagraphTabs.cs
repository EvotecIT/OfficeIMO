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
        foreach (WordTabStop tabStop in GetNativeParagraphEffectiveTabStops(paragraph)
            .Where(tabStop => tabStop.Alignment != WordTabAlignment.Clear)
            .OrderBy(tabStop => tabStop.Position)) {
            // Source stops are relative to the containing text margin, while
            // PDF stops use the continuation-line text frame. A hanging first
            // line can reach stops at or before that frame's origin.
            double framePosition = tabStop.Position.ToPoints() - leftIndent;
            result.Add(new PdfCore.PdfTabStop(
                global::OfficeIMO.OfficeLength.Points(framePosition),
                MapNativeTabAlignment(tabStop.Alignment),
                MapNativeTabLeader(tabStop.Leader)) {
                    DecimalSeparator = GetNativeDecimalTabSeparator(paragraph),
                    // Text wraps at the right indent, but a right tab still reaches its stop up to the margin.
                    LineEndAllowance = Math.Max(0D, rightIndent),
                    KeepsTabsOnFullLine = !UsesModernNativeWordLayout(paragraph._document),
                    // Native Word emits this explicit pen width independently of
                    // the paragraph font. The shared engine owns line geometry.
                    BarWidth = global::OfficeIMO.OfficeLength.Points(0.14D)
                });
        }

        // The existing compatibility policy also governs Word's implicit
        // hanging-indent stop outside numbered paragraphs.
        if (firstLineIndent < 0D && !IgnoresNativeNumberingIndentStop(paragraph) &&
            !result.Any(tabStop => tabStop.Alignment != PdfCore.PdfTabAlignment.Bar && tabStop.Position.ToPoints() == 0D)) {
            result.Add(new PdfCore.PdfTabStop(global::OfficeIMO.OfficeLength.Points(0D)));
        }

        // Default stops stay at multiples of their interval from the text margin whatever the paragraph's own indents.
        if (leftIndent != 0D || firstLineIndent != 0D)
            result.Add(new PdfCore.PdfTabStop(global::OfficeIMO.OfficeLength.Points(-leftIndent)) { IsDefaultStopOrigin = true });
        return result;
    }

    private static void RefreshNativeParagraphTabStops(WordParagraph paragraph, PdfCore.PdfParagraphStyle style) {
        style.ClearTabStops();
        foreach (PdfCore.PdfTabStop stop in ResolveNativeParagraphTabStops(paragraph, style.IndentStart.ToPoints(), style.FirstLineIndent.ToPoints(), style.IndentEnd.ToPoints()))
            style.AddTabStop(stop);
    }

    private static bool HasNativeParagraphBarTabs(WordParagraph paragraph) =>
        GetNativeParagraphEffectiveTabStops(paragraph).Any(stop =>
            stop.Alignment == WordTabAlignment.Bar);
}
