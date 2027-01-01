namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Wraps a heading and retains its complete source policy before physical line slicing.</summary>
    private static (List<List<RichSeg>> Lines, List<double> LineHeights) WrapRichHeadingRuns(
        IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont,
        double lineHeight, double? firstLineWidthPts, double tabStopWidth, PdfCreateOptions? options,
        PdfHeadingStyle? style, OfficeAlignment alignment, double hangingIndent = 0D,
        RichRowLayout? rowLayout = null,
        System.Threading.CancellationToken cancellationToken = default) {
        var wrapped = WrapRichRunsCoreWithFirstLineOrigin(runs, maxWidthPts, fontSize, baseFont, lineHeight,
            firstLineWidthPts, hangingIndent > 0D ? -hangingIndent : null, style?.DefaultTabStopWidth ?? tabStopWidth, options,
            GetHeadingTabStops(style, hangingIndent), lineSpacing: style?.LayoutLineSpacing,
            wordJustificationMode: style == null ? null : PdfParagraphStyle.WordCompressionMode(
                style.UseWordJustificationSpacing && style.CompressJustifiedWordSpaces, style.JustificationMode, alignment),
            rowLayout: rowLayout, cancellationToken: cancellationToken);
        for (int lineIndex = 0; lineIndex < wrapped.Lines.Count; lineIndex++) {
            List<RichSeg> line = wrapped.Lines[lineIndex];
            var policy = new RichLineJustificationPolicy(style?.JustificationMode ?? PdfJustificationMode.Words,
                style?.JustifyExplicitLineBreaks == true, style?.JustifyLastLine == true,
                lineIndex == wrapped.Lines.Count - 1, line.Any(segment => segment.EndsWithHardBreak),
                style?.UseWordJustificationSpacing == true, style?.AlignJustifiedRemainderRight == true);
            for (int segment = 0; segment < line.Count; segment++)
                line[segment] = line[segment].WithJustificationPolicy(policy);
        }
        return wrapped;
    }

    /// <summary>The heading's stops from the start of its text, which a hanging indent moves away from the first line.</summary>
    private static PdfTabStop[]? GetHeadingTabStops(PdfHeadingStyle? style, double hangingIndent) =>
        hangingIndent <= 0D ? style?.TabStops.ToArray() : style?.TabStops.Select(tabStop => {
            PdfTabStop stop = tabStop.Clone();
            if (!stop.IsFrameRightRelative) stop.Position = OfficeLength.Points(stop.Position.ToPoints() - hangingIndent);
            return stop;
        }).ToArray();
}
