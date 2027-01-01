using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static PdfCore.PdfTextRun? CreateNativeFootnoteSeparatorRule(OfficeXmlNode mark,
        WordParagraph run, NativeDocumentDefaults defaults, NativeFontMap? fonts,
        NativeTableRunStyleDefaults table, NativeNoteNumbering? notes) {
        // A separator keeps its source run's font metrics and strike band,
        // including the selected face and baseline shift. The Word paragraph
        // style also treats this special character as metric-bearing content.
        PdfCore.PdfTextRun metricStyle = CreateNativeCellTextRun(" ", run,
            NativeTableStyleDefaults.Empty with { RunStyle = table }, defaults, fonts);
        PdfCore.PdfWriter.TextDecorationMeasurement? band = fonts?.MeasureStrikethrough(metricStyle,
            NativeLayoutDevicePointsPerPixel);
        if (band == null) return null;
        // Native's short special character has a two-inch advance (1200 pixels
        // at its 600-dpi layout device). Both marks clamp at the real remaining
        // line frame; the continuation mark has no short-rule maximum.
        double? maximum = mark.IsW("separator") ? Math.Min(2D * 72D, defaults.NoteSeparatorWidth ?? double.MaxValue) : null;
        global::OfficeIMO.OfficeColor color = metricStyle.Color ?? global::OfficeIMO.OfficeColor.Black;
        // A double strike has a line on each side of the rule's own place, which stays free.
        bool doubled = metricStyle.StrikethroughStyle == OfficeTextDecorationStyle.Double;
        // Raised or lowered text moves the line of the paragraph, and the rule stays where that line has it.
        double bottom = band.Position - band.Thickness - metricStyle.BaselineShift;
        var rule = new PdfCore.PdfInlineRule(global::OfficeIMO.OfficeLength.Points(band.Thickness), color,
            maximumWidth: maximum.HasValue ? global::OfficeIMO.OfficeLength.Points(maximum.Value) : (global::OfficeIMO.OfficeLength?)null,
            baselineOffset: global::OfficeIMO.OfficeLength.Points(doubled ? bottom + band.Thickness : bottom));
        if (doubled) rule = rule.WithAdditionalBand(band.Thickness, color, bottom - band.Thickness);
        bool drawsUnderline = false;
        if (metricStyle.Underline) {
            string? authored = ResolveNativeUnderlineValue(run, mark.Parent.WChild("rPr"));
            var bands = authored is null or "single" or "double" or "thick" or "dotted" or "dash" or "wave"
                ? fonts?.MeasureUnderlineBands(metricStyle, NativeLayoutDevicePointsPerPixel, authored == "thick") : null;
            drawsUnderline = bands != null;
            if (bands == null) notes?.ReportSeparatorDecorationOmission("The separator's underline pattern or font underline metrics are outside the qualified rule profile.");
            else foreach (var (underline, style) in bands)
                rule = rule.WithAdditionalBand(underline.Thickness, metricStyle.DecorationColor ?? color, underline.Position - underline.Thickness - metricStyle.BaselineShift, style);
        }
        if (mark.Parent.WChild("rPr").WChild("bdr").WVal() is { } border && border is not ("none" or "nil"))
            notes?.ReportSeparatorDecorationOmission("A border around the separator's run is not painted.");
        // The rule holds these lines itself, and the run does not draw them again.
        PdfCore.PdfTextRun separator = PdfCore.PdfTextRun.Inline(rule, metricStyle).SetStrikethroughStyle(OfficeTextDecorationStyle.None);
        return drawsUnderline ? separator.SetUnderlineStyle(OfficeTextDecorationStyle.None) : separator;
    }

    /// <summary>The underline pattern of a run as it is written, from the run, its character style, its paragraph style or the document defaults.</summary>
    private static string? ResolveNativeUnderlineValue(WordParagraph run, OfficeXmlNode properties) {
        WordDocument document = run._document;
        if (properties.WChild("u").WVal() is { } direct) return direct;
        string? value = WordStyleCatalog.For(document).DocumentDefaultsNode().WChild("rPrDefault").WChild("rPr").WChild("u").WVal();
        foreach (OfficeXmlNode style in GetNativeParagraphStyleChain(document, WordRunFormatting.GetParagraphStyleId(run)))
            value = style.WChild("rPr").WChild("u").WVal() ?? value;
        foreach (OfficeXmlNode style in GetNativeCharacterStyleChain(document, properties.WChild("rStyle").WVal()))
            value = style.WChild("rPr").WChild("u").WVal() ?? value;
        return value;
    }
}
