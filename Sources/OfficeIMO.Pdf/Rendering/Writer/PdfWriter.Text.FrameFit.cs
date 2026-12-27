namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Imported multiple spacing adds distance to the next line. A page or
    // column needs the last line's font box, including the paragraph mark and
    // inline objects, without reserving that trailing distance below it.
    private static double ResolveImportedLineFrameFitHeight(RichLine line,
        PdfStandardFont baseFont, double fontSize, PdfCreateOptions? options, PdfLineSpacing spacing) {
        double descent = 0D;
        bool hasDescent = false, hasTallInline = false;
        var raised = new RaisedTextExtent();
        foreach (RichSeg segment in line) {
            if (segment.Text.Length == 0 && (segment.LeadingSpace || segment.LeadingIsTab) && segment.InlineElement == null &&
                !HasPaintedRichTabLeader(segment, options)) continue;
            if (segment.InlineElement is PdfInlineFormWidget { SourceRun: not null } widget) {
                if (segment.ContributesLineBoxDescent) {
                    GetInlineFormWidgetLineMetrics(widget, baseFont, fontSize, options, spacing,
                        out _, out double runDescent);
                    descent = Math.Max(descent, runDescent);
                    raised.Add(0D, runDescent, segment.BaselineShift - segment.ScriptLineBox.Rise, spacing);
                    hasDescent = true;
                }
            } else if (segment.InlineElement is { } inline && !UsesInlineRunTextMetrics(inline)) {
                descent = Math.Max(descent, -inline.BaselineOffset.ToPoints());
                if (inline is PdfInlineImage && segment.Underline) {
                    GetRichRunLineMetrics(segment.Font, segment.NamedFont, segment.FontSize, OfficeTextBaseline.Normal,
                        options, spacing, out _, out double pictureDescent);
                    descent = Math.Max(descent, pictureDescent);
                }
                hasDescent = true;
                // A gap, such as the one after a list number, leaves raised and lowered text its room.
                hasTallInline |= ResolveInlineLineAscent(inline, spacing) > InlineSpacerHeight;
            } else if (segment.ContributesLineBoxDescent) {
                GetRichRunLineMetrics(segment.Font, segment.NamedFont,
                    ResolveScriptLineBoxSize(segment.FontSize, segment.ScriptLineBox, spacing), segment.Baseline,
                    options, spacing, out _, out double runDescent, segment.ScriptLineBox);
                descent = Math.Max(descent, runDescent);
                raised.Add(0D, runDescent, segment.BaselineShift - segment.ScriptLineBox.Rise, spacing);
                hasDescent = true;
            }
        }
        if (!hasDescent)
            GetRichRunLineMetrics(baseFont, null, fontSize, OfficeTextBaseline.Normal, options, spacing, out _, out descent);
        return Math.Max(0D, line.BaselineOffset + descent + (hasTallInline ? 0D : raised.ExtraDescent(descent)));
    }

    private static double GetRichLineFrameFitHeight(IReadOnlyList<RichSeg> line, double advance, double? topGap = null) =>
        line is RichLine { FrameFitHeight: double required }
            ? Math.Min(advance, Math.Max(0D, topGap ?? ((RichLine)line).FragmentTopGap) + required) : advance;

    private static double MeasureRichLinesFrameFitHeight(IReadOnlyList<List<RichSeg>> lines,
        IReadOnlyList<double> heights, double fallbackLeading, IReadOnlyList<double>? topGaps = null) {
        double height = MeasureRichLinesHeight(heights, lines.Count, fallbackLeading);
        if (lines.Count == 0) return height;
        int last = lines.Count - 1;
        double advance = GetRichLineHeight(heights, last, fallbackLeading);
        return height - advance + GetRichLineFrameFitHeight(lines[last], advance, topGaps?[last]);
    }
}
