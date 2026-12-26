using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static int ApplyOdtHyperlinkFormatting(OdtHyperlink source, OdtParagraph paragraph,
        WordParagraph target, ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        target.Bold = source.Bold ?? paragraph.Bold ?? false;
        target.Italic = source.Italic ?? paragraph.Italic ?? false;
        target.UnderlineToken = (source.Underline ?? paragraph.Underline) == true
            ? WordUnderlineStyle.Single
            : (WordUnderlineStyle?)null;
        target.Strikethrough = (source.Strikethrough ?? paragraph.Strikethrough) == true;
        ApplyOdfRunSemantics(
            source.Underline ?? paragraph.Underline,
            source.NativeUnderlineStyle ?? paragraph.NativeUnderlineStyle,
            source.NativeUnderlineType ?? paragraph.NativeUnderlineType,
            source.Strikethrough ?? paragraph.Strikethrough,
            source.NativeLineThroughStyle ?? paragraph.NativeLineThroughStyle,
            source.NativeLineThroughType ?? paragraph.NativeLineThroughType,
            source.Baseline ?? paragraph.Baseline,
            source.TextCase ?? paragraph.TextCase,
            source.SmallCaps ?? paragraph.SmallCaps,
            target);
        OdfLength? fontSize = source.FontSizeValue ?? paragraph.FontSizeValue;
        int unsupported = ApplyOdtFontSize(fontSize, target);
        string? selectedFontFamily = SelectOdfFontFamily(source.FontFamily ?? paragraph.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (selectedFontFamily != null) target.FontFamily = selectedFontFamily;
        OdfColor? color = source.Color ?? paragraph.Color;
        if (color.HasValue) target.RunColorValue = color.Value.ToString();
        ApplyOdfTextBackground(source.HasTextBackgroundOverride
            ? source.BackgroundColor : paragraph.TextBackgroundColor, target);
        return unsupported;
    }

    private static int ApplyOdtParagraphTextFormatting(OdtParagraph source, WordParagraph target,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        target.Bold = source.Bold == true;
        target.Italic = source.Italic == true;
        target.UnderlineToken = source.Underline == true ? WordUnderlineStyle.Single : null;
        target.Strikethrough = source.Strikethrough == true;
        ApplyOdfRunSemantics(
            source.Underline,
            source.NativeUnderlineStyle,
            source.NativeUnderlineType,
            source.Strikethrough,
            source.NativeLineThroughStyle,
            source.NativeLineThroughType,
            source.Baseline,
            source.TextCase,
            source.SmallCaps,
            target);
        int unsupported = ApplyOdtFontSize(source.FontSizeValue, target);
        string? fontFamily = SelectOdfFontFamily(source.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (fontFamily != null) target.FontFamily = fontFamily;
        if (source.Color.HasValue) target.RunColorValue = source.Color.Value.ToString();
        ApplyOdfTextBackground(source.TextBackgroundColor, target);
        return unsupported;
    }

    private static int ApplyOdtSpanFormatting(OdtSpan source, OdtParagraph paragraph,
        WordParagraph target, ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        target.Bold = source.Bold ?? paragraph.Bold ?? false;
        target.Italic = source.Italic ?? paragraph.Italic ?? false;
        target.UnderlineToken = (source.Underline ?? paragraph.Underline) == true
            ? WordUnderlineStyle.Single
            : (WordUnderlineStyle?)null;
        target.Strikethrough = (source.Strikethrough ?? paragraph.Strikethrough) == true;
        ApplyOdfRunSemantics(
            source.Underline ?? paragraph.Underline,
            source.NativeUnderlineStyle ?? paragraph.NativeUnderlineStyle,
            source.NativeUnderlineType ?? paragraph.NativeUnderlineType,
            source.Strikethrough ?? paragraph.Strikethrough,
            source.NativeLineThroughStyle ?? paragraph.NativeLineThroughStyle,
            source.NativeLineThroughType ?? paragraph.NativeLineThroughType,
            source.Baseline ?? paragraph.Baseline,
            source.TextCase ?? paragraph.TextCase,
            source.SmallCaps ?? paragraph.SmallCaps,
            target);
        OdfLength? fontSize = source.FontSizeValue ?? paragraph.FontSizeValue;
        int unsupported = ApplyOdtFontSize(fontSize, target);
        string? selectedFontFamily = SelectOdfFontFamily(source.FontFamily ?? paragraph.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (selectedFontFamily != null) target.FontFamily = selectedFontFamily;
        OdfColor? color = source.Color ?? paragraph.Color;
        if (color.HasValue) target.RunColorValue = color.Value.ToString();
        ApplyOdfTextBackground(source.HasTextBackgroundOverride
            ? source.BackgroundColor : paragraph.TextBackgroundColor, target);
        return unsupported;
    }

    private static int ApplyOdtFontSize(OdfLength? fontSize, WordParagraph target) {
        if (!fontSize.HasValue) return 0;
        if (!fontSize.Value.TryToPoints(out double points)) return 1;
        double halfPoints = points * 2D;
        double roundedHalfPoints = Math.Round(halfPoints, MidpointRounding.AwayFromZero);
        if (Math.Abs(halfPoints - roundedHalfPoints) > 0.000000001D) return 1;
        target.FontSize = global::OfficeIMO.OfficeLength.Points(roundedHalfPoints / 2D);
        return 0;
    }

    private static string? SelectOdfFontFamily(string? value,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (!OdfFontFamilySyntax.TryParse(value, out OdfFontFamilySyntax? syntax)) {
            unsupportedFontFamilies++;
            return null;
        }
        if (syntax!.HasFallbacks) approximatedFontFamilyLists++;
        return syntax.PrimaryFamily;
    }

    private static void ApplyOdfTextBackground(OdfColor? source, WordParagraph target) {
        if (!source.HasValue) return;
        if (TryMapOdfHighlight(source.Value, out WordHighlightColor highlight)) target.Highlight = highlight;
        else target.RunShadingFillValue = source.Value.ToString();
    }

    private static void ApplyOdfRunSemantics(
        bool? underline,
        OdfTextDecorationStyle? underlineStyle,
        OdfTextDecorationType? underlineType,
        bool? strike,
        OdfTextDecorationStyle? strikeStyle,
        OdfTextDecorationType? strikeType,
        OfficeTextBaseline? position,
        OfficeTextCase? transform,
        bool? smallCaps,
        WordParagraph target) {
        target.UnderlineToken = MapOdfUnderline(underline, underlineStyle, underlineType);
        bool hasStrike = strike == true && strikeStyle != OdfTextDecorationStyle.None && strikeType != OdfTextDecorationType.None;
        target.StrikethroughStyle = !hasStrike ? OfficeTextDecorationStyle.None
            : strikeType == OdfTextDecorationType.Double ? OfficeTextDecorationStyle.Double : OfficeTextDecorationStyle.Single;
        target.VerticalTextAlignment = position switch {
            OfficeTextBaseline.Superscript => WordVerticalTextPosition.Superscript,
            OfficeTextBaseline.Subscript => WordVerticalTextPosition.Subscript,
            OfficeTextBaseline.Normal => WordVerticalTextPosition.Baseline,
            _ => null
        };
        target.CapsStyle = transform == OfficeTextCase.Uppercase
            ? WordCapsStyle.Caps
            : smallCaps == true
                ? WordCapsStyle.SmallCaps
                : WordCapsStyle.None;
        // The Word style of the paragraph may show what the text turns off.
        if (strike == false || strikeStyle == OdfTextDecorationStyle.None || strikeType == OdfTextDecorationType.None) {
            TurnOff("strike");
            TurnOff("dstrike");
        }
        if (transform is { } letters && letters != OfficeTextCase.Uppercase) TurnOff("caps");
        if (smallCaps == false) TurnOff("smallCaps");

        void TurnOff(string name) => WordXmlEdits.ReplaceChild(target.RunNode().GetOrPrependChild(WordXml.W, "rPr"), name, WRPrView.Order, "false");
    }

    private static WordUnderlineStyle? MapOdfUnderline(bool? enabled, OdfTextDecorationStyle? style, OdfTextDecorationType? type) {
        if (enabled == false || style == OdfTextDecorationStyle.None || type == OdfTextDecorationType.None) return WordUnderlineStyle.None;
        if (enabled == null) return null;
        if (type == OdfTextDecorationType.Double) {
            return style == OdfTextDecorationStyle.Wave ? WordUnderlineStyle.WavyDouble : WordUnderlineStyle.Double;
        }

        return style switch {
            OdfTextDecorationStyle.Dotted => WordUnderlineStyle.Dotted,
            OdfTextDecorationStyle.Dash => WordUnderlineStyle.Dash,
            OdfTextDecorationStyle.LongDash => WordUnderlineStyle.DashLong,
            OdfTextDecorationStyle.DotDash => WordUnderlineStyle.DotDash,
            OdfTextDecorationStyle.DotDotDash => WordUnderlineStyle.DotDotDash,
            OdfTextDecorationStyle.Wave => WordUnderlineStyle.Wave,
            _ => WordUnderlineStyle.Single
        };
    }
}
