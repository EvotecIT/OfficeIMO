using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Layout retains U+200B and the optional hyphen as break opportunities. Font operations see only
    // painted text; linguistic join controls remain part of that text. A line that ends at an optional
    // hyphen paints a hyphen of its own, whatever glyph the font has for U+00AD.
    internal static string WithoutOptionalBreaks(string text) =>
        text.Replace("\u200B", string.Empty).Replace("\u00AD", string.Empty);

    internal static bool IsOptionalBreak(char value) => value is '\u200B' or PdfTextLineBreakRules.OptionalHyphen;

    // Word does not kern the letters beside an optional hyphen with each other, also where nothing shows it.
    private static IReadOnlyList<PdfTextRun> SplitKernedRunsAtOptionalHyphens(IReadOnlyList<PdfTextRun> source, PdfCreateOptions? options) {
        if (options?.UseFontUnitTextLayout != true) return source;
        List<PdfTextRun>? result = null;
        for (int index = 0; index < source.Count; index++) {
            PdfTextRun run = source[index];
            if (run.InlineElement != null || run.SourceText != null || run.FootnoteReference != null || run.HorizontalOffset != 0D ||
                run.Text.IndexOf(PdfTextLineBreakRules.OptionalHyphen) is not (>= 0 and int hyphen) || hyphen == run.Text.Length - 1 ||
                !run.FeatureSettings.TryGetValue("kern", out int kern) || kern <= 0) {
                result?.Add(run);
                continue;
            }
            result ??= new List<PdfTextRun>(source.Take(index));
            for (int start = 0; start < run.Text.Length;) {
                hyphen = run.Text.IndexOf(PdfTextLineBreakRules.OptionalHyphen, start);
                int end = hyphen < 0 ? run.Text.Length : hyphen + 1;
                result.Add(run.WithText(run.Text.Substring(start, end - start))
                    .WithLayoutAnchor(PdfTextRun.KeepLayoutAnchorEdges(run.LayoutAnchor, start == 0, end == run.Text.Length)));
                start = end;
            }
        }
        return result ?? source;
    }

    // A single unspaced identifier may wrap at authored zero-width opportunities.
    // Its selection/search text must remain the identifier, without those layout controls.
    // Use only the rendered slice, so a continued paragraph never repeats its whole source.
    private static bool TryBeginOptionalBreakText(StringBuilder sb, RichParagraphBlock block,
        List<List<RichSeg>> lines, bool suppressed, PdfCreateOptions options, double x, double y, double width, double height) {
        if (suppressed) return false;
        int runIndex = 0;
        while (runIndex < block.Runs.Count && block.Runs[runIndex].Text.IndexOf('\u200B') < 0)
            runIndex++;
        if (runIndex == block.Runs.Count) return false;
        string source = string.Concat(block.Runs.Select(run => run.Text));
        if (source.IndexOf('\u200B') < 0 || source.Any(char.IsWhiteSpace) || block.Runs.Any(run => run.InlineElement != null)) return false;
        string logicalText = string.Concat(lines.SelectMany(line => line).Select(segment => segment.SourceText ?? segment.AuthoredText)).Replace("\u200B", string.Empty);
        if (logicalText.Length == 0) return false;
        sb.Append("/Span << /ActualText ").Append(PdfSyntaxEscaper.TextString(logicalText)).Append(" >> BDC\n");
        PdfStandardFont font = ChooseNormal(options.DefaultFont);
        string fontResource = GetFontResourceName(font, null, font);
        WriteLogicalTextAnchor(sb, options, font, fontResource, x, y, logicalText, width, height).RestoreState();
        return true;
    }
    private static void EndOptionalBreakText(StringBuilder sb, RichParagraphBlock block, List<List<RichSeg>> lines,
        PdfCreateOptions options, double x, double y, double width, double height) {
        string logicalText = string.Concat(lines.SelectMany(line => line).Select(segment => segment.SourceText ?? segment.AuthoredText)).Replace("\u200B", string.Empty);
        PdfStandardFont font = ChooseNormal(options.DefaultFont);
        string fontResource = GetFontResourceName(font, null, font);
        ContentStreamBuilder anchor = WriteLogicalTextAnchor(sb, options, font, fontResource, x, y, logicalText, width, height);
        sb.Append("EMC\n");
        anchor.RestoreState();
    }

}
