namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Imported multiple spacing adds distance to the next line. A page or
    // column needs the last line's font box, including the paragraph mark and
    // inline objects, without reserving that trailing distance below it.
    private static double ResolveImportedLineFrameFitHeight(RichLine line,
        PdfStandardFont baseFont, double fontSize, PdfCreateOptions? options, PdfLineSpacing spacing) {
        double descent = 0D;
        double textAscent = 0D, textDescent = 0D, inlineAscent = 0D, inlineDescent = 0D;
        bool hasDescent = false;
        var raised = new RaisedTextExtent();
        foreach (RichSeg segment in line) {
            if (TakesNoLineHeight(segment, spacing)) continue;
            if (segment.Text.Length == 0 && (segment.LeadingSpace || segment.LeadingIsTab) && segment.InlineElement == null &&
                !HasPaintedRichTabLeader(segment, options)) continue;
            if (segment.InlineElement is PdfInlineFormWidget { SourceRun: not null } widget) {
                if (segment.ContributesLineBoxDescent) {
                    GetInlineFormWidgetLineMetrics(widget, baseFont, fontSize, options, spacing,
                        out double runAscent, out double runDescent);
                    descent = Math.Max(descent, runDescent);
                    textAscent = Math.Max(textAscent, runAscent);
                    textDescent = Math.Max(textDescent, runDescent);
                    raised.Add(0D, runDescent, segment.BaselineShift - segment.ScriptLineBox.Rise, spacing);
                    hasDescent = true;
                }
            } else if (segment.InlineElement is { } inline && !UsesInlineRunTextMetrics(inline)) {
                inlineAscent = Math.Max(inlineAscent, inline.LineAscent);
                inlineDescent = Math.Max(inlineDescent, -inline.BaselineOffset.ToPoints());
                if (inline is PdfInlineImage && segment.Underline) {
                    GetRichRunLineMetrics(segment.Font, segment.NamedFont, segment.FontSize, OfficeTextBaseline.Normal,
                        options, spacing, out _, out double pictureDescent);
                    inlineDescent = Math.Max(inlineDescent, pictureDescent);
                }
                descent = Math.Max(descent, inlineDescent);
                hasDescent = true;
            } else if (segment.ContributesLineBoxDescent) {
                GetRichRunLineMetrics(segment.Font, segment.NamedFont,
                    ResolveScriptLineBoxSize(segment.FontSize, segment.ScriptLineBox, spacing), segment.Baseline,
                    options, spacing, out double runAscent, out double runDescent, segment.ScriptLineBox);
                descent = Math.Max(descent, runDescent);
                textAscent = Math.Max(textAscent, runAscent);
                textDescent = Math.Max(textDescent, runDescent);
                raised.Add(0D, runDescent, segment.BaselineShift - segment.ScriptLineBox.Rise, spacing);
                hasDescent = true;
            }
        }
        if (!hasDescent)
            GetRichRunLineMetrics(baseFont, null, fontSize, OfficeTextBaseline.Normal, options, spacing, out _, out descent);
        raised.AddInline(0D, inlineDescent);
        return Math.Max(0D, line.BaselineOffset + descent + (inlineAscent <= textAscent && inlineDescent <= textDescent ? raised.ExtraDescent(descent) : 0D));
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
