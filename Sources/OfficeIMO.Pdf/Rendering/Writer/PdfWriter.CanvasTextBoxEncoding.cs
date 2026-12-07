namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static readonly char[] CanvasParagraphBreaks = ['\r', '\n'];

    // OfficeIMO.Reporting supplies one uniformly styled run with natural line spacing.
    // A hard break makes earlier lines independent of the text in the next paragraph.
    internal static PdfTextRun OmitUnencodableCanvasOverflow(PdfTextRun run, double width, double height,
        PdfCanvasTextBoxStyle style, PdfCreateOptions options, CancellationToken cancellationToken) {
        string text = run.Text;
        if (!style.TruncateWrappedLines || style.LineSpacing is not null || text.IndexOfAny(CanvasParagraphBreaks) < 0)
            return run;

        cancellationToken.ThrowIfCancellationRequested();
        var font = ChooseNormal(style.Font ?? options.DefaultFont);
        if (CanEncode(run)) return run;

        for (int start = 0; start < text.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int end = text.IndexOfAny(CanvasParagraphBreaks, start);
            int paragraphEnd = end < 0 ? text.Length : end;
            if (paragraphEnd != start && !CanEncode(run.WithText(text.Substring(start, paragraphEnd - start)))) {
                if (start == 0) return run;
                var prefix = run.WithText(text.Substring(0, start));
                // Recheck the whole prefix in case font fallback for multiple paragraphs
                // selects differently than fallback for each paragraph independently.
                if (!CanEncode(prefix)) return run;
                // Stand an encodable glyph in for the paragraph's first line and let the box's own truncation decide
                // whether that line would be shown.
                var probe = new[] { run.WithText(prefix.Text + "X") };
                double available = height - style.EffectivePaddingTop - style.EffectivePaddingBottom;
                int allLines = PrepareCanvasTextBoxText(probe, width, style, options,
                    cancellationToken: cancellationToken).Lines.Count;
                int shownLines = PrepareCanvasTextBoxText(probe, width, style, options, available,
                    cancellationToken).Lines.Count;
                return shownLines < allLines ? prefix : run;
            }
            if (end < 0) break;
            start = end + 1;
            if (text[end] == '\r' && start < text.Length && text[start] == '\n') start++;
        }
        return run;

        bool CanEncode(PdfTextRun candidate) =>
            CanWriteRunWithSelectedFont(candidate, font, options, allowLayoutControls: true)
            || (ResolveRunFallbackExpansion(candidate, font, options) is { } expanded
                && expanded.All(part => CanWriteRunWithSelectedFont(part, font, options, allowLayoutControls: true)));
    }
}
