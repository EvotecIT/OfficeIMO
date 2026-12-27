namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // An authored break can carry the only font metrics on an otherwise empty
    // line. Retain its style when a wrapped paragraph is split into columns.
    private static RichSeg CreateRichLineBreakSegment(PdfTextRun run, PdfStandardFont font, double fontSize, PdfNamedFontFace? namedFont,
        OfficeTextBaseline? baseline = null, bool contributesLineBoxDescent = true) =>
        new(string.Empty, run.Bold, run.Italic, run.Underline, run.Strikethrough, run.Color, run.BackgroundColor,
            null, null, null, font, fontSize, baseline ?? run.Baseline, 0D, endsWithHardBreak: true,
            namedFont: namedFont, contributesLineBoxDescent: contributesLineBoxDescent, underlineStyle: run.UnderlineStyle, strikethroughStyle: run.StrikethroughStyle,
            decorationColor: run.DecorationColor, featureSettings: run.FeatureSettings, textDirection: run.TextDirection,
            preservesPaintedGlyphs: run.PreservesPaintedGlyphs, formField: run.FormField, layoutAnchor: run.LayoutAnchor, sourceText: run.SourceText);
}
