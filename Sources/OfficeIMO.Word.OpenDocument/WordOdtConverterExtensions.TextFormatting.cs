using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static int ApplyOdtHyperlinkFormatting(OdtHyperlink source, OdtParagraph paragraph,
        WordParagraph target, ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies, bool plain = false) {
        ApplyWeight(source.Bold, source.Italic, paragraph, target);
        bool? underlined = source.Underline ?? (plain && paragraph.Underline != true ? null : paragraph.Underline);
        target.UnderlineToken = underlined == true
            ? WordUnderlineStyle.Single
            : (WordUnderlineStyle?)null;
        target.Strikethrough = (source.Strikethrough ?? paragraph.Strikethrough) == true;
        ApplyOdfRunSemantics(
            underlined,
            source.NativeUnderlineStyle ?? (plain && underlined == null ? null : paragraph.NativeUnderlineStyle),
            source.NativeUnderlineType ?? (plain && underlined == null ? null : paragraph.NativeUnderlineType),
            source.Strikethrough ?? paragraph.Strikethrough,
            source.NativeLineThroughStyle ?? paragraph.NativeLineThroughStyle,
            source.NativeLineThroughType ?? paragraph.NativeLineThroughType,
            source.Baseline ?? paragraph.Baseline,
            source.TextCase ?? paragraph.TextCase,
            source.SmallCaps ?? paragraph.SmallCaps,
            target);
        OdfLength? fontSize = source.FontSizeValue ?? paragraph.FontSizeValue;
        if (fontSize is { } share && !share.TryToPoints(out _)) fontSize = paragraph.ResolveRelativeFontSize(source.Element) ?? fontSize;
        int unsupported = ApplyOdtFontSize(fontSize, target);
        string? selectedFontFamily = SelectOdfFontFamily(source.FontFamily ?? paragraph.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (selectedFontFamily != null) target.FontFamily = selectedFontFamily;
        // A link without a style of its own keeps the look of links instead of that of the paragraph.
        if (plain && underlined == null) target.UnderlineToken = WordUnderlineStyle.Single;
        OdfColor? color = source.Color ?? (plain ? null : paragraph.Color);
        if (color.HasValue) target.RunColorValue = color.Value.ToString();
        else if (plain) target.RunColorValue = (paragraph.Document.Styles.FindInPart(OdfStyleFamily.Text, "Internet_20_link", "styles.xml") is { } link
            ? paragraph.Document.Styles.Resolve(link).Select(static style => style.Color).FirstOrDefault(static value => value.HasValue) : null)?.ToString() ?? "#000080";
        ApplyOdfTextBackground(source.HasTextBackgroundOverride
            ? source.BackgroundColor : paragraph.TextBackgroundColor, target);
        return unsupported;
    }

    /// <summary>
    /// The height of a line without text follows the font of the paragraph mark in Word, and so does the number of a list item.
    /// </summary>
    private static void SizeParagraphWithoutText(OdtParagraph source, WordParagraph target, OdtImportContext context) {
        OfficeXmlNode paragraph = target.Node();
        bool listItem = target.IsListItem;
        if (!listItem && paragraph.Elements(WordXml.W, "r").Any(run => run.WChild("t").Exists)) return;
        int approximated = 0, unsupported = 0;
        string? font = SelectOdfFontFamily(source.FontFamily, ref approximated, ref unsupported);
        double size = source.FontSizeValue is { } value && value.TryToPoints(out double points) && points is >= 0.5D and <= 1638D ? points : 0D;
        // The defaults of the file are the defaults of the Word document already, unless the named style says something else.
        OdfStyle? defaults = source.Document.Styles.FindDefault(OdfStyleFamily.Paragraph);
        List<OdfStyle> named = context.Styles.NamedStyleOf(source) is { } style ? source.Document.Styles.Resolve(style).ToList() : new List<OdfStyle>();
        string? namedFont = named.Select(static item => item.FontFamily).FirstOrDefault(static family => family != null);
        OdfLength? namedSize = named.Select(static item => item.FontSizeValue).FirstOrDefault(static length => length != null);
        if (font != null && font == SelectOdfFontFamily(defaults?.FontFamily, ref approximated, ref unsupported) &&
            (namedFont == null || font == SelectOdfFontFamily(namedFont, ref approximated, ref unsupported))) font = null;
        if (size > 0D && defaults?.FontSize is { } usual && Math.Abs(usual.ToPoints() - size) < 0.01D &&
            (namedSize == null || namedSize.Value.TryToPoints(out double namedPoints) && Math.Abs(namedPoints - size) < 0.01D)) size = 0D;
        if (font == null && size == 0D && !(listItem && (source.Bold == true || source.Italic == true || source.Color.HasValue))) return;
        OfficeXmlNode mark = paragraph.GetOrPrependChild(WordXml.W, "pPr").GetOrAddChild(WordXml.W, "rPr", WPPrView.Order);
        if (font != null) {
            OfficeXmlNode fonts = WordXmlEdits.ReplaceChild(mark, "rFonts", WRPrView.Order);
            foreach (string script in new[] { "ascii", "hAnsi", "eastAsia", "cs" }) fonts.SetAttribute(WordXml.W, script, font);
        }
        if (listItem) {
            if (source.Bold == true) WordXmlEdits.ReplaceChild(mark, "b", WRPrView.Order);
            if (source.Italic == true) WordXmlEdits.ReplaceChild(mark, "i", WRPrView.Order);
            if (source.Color is { } color) WordXmlEdits.ReplaceChild(mark, "color", WRPrView.Order, OfficeColor.FromRgb(color.R, color.G, color.B).ToRgbHex());
        }
        if (size > 0D) WordXmlEdits.ReplaceChild(mark, "sz", WRPrView.Order).SetAttribute(WordXml.W, "val",
            ((int)Math.Round(size * 2D, MidpointRounding.AwayFromZero)).ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    /// <summary>Applies weight and slant. Text that states none takes that of its heading when the heading has no style.</summary>
    private static void ApplyWeight(bool? bold, bool? italic, OdtParagraph paragraph, WordParagraph target) {
        bool fromHeading = paragraph.IsHeading && (paragraph.StyleName is not { } name || paragraph.Document.Styles.Find(OdfStyleFamily.Paragraph, name) == null);
        if (bold != null || paragraph.Bold == true || !fromHeading) target.Bold = bold ?? paragraph.Bold ?? false;
        if (italic != null || paragraph.Italic == true || !fromHeading) target.Italic = italic ?? paragraph.Italic ?? false;
    }

    private static int ApplyOdtParagraphTextFormatting(OdtParagraph source, WordParagraph target,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        ApplyWeight(null, null, source, target);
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
        ApplyWeight(source.Bold, source.Italic, paragraph, target);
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
        if (fontSize is { } share && !share.TryToPoints(out _)) fontSize = paragraph.ResolveRelativeFontSize(source.Element) ?? fontSize;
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
        // Word counts sizes in half points, so others take the nearest one and are reported.
        if (roundedHalfPoints is < 1D or > 3276D) return 1;
        target.FontSize = global::OfficeIMO.OfficeLength.Points(roundedHalfPoints / 2D);
        return Math.Abs(halfPoints - roundedHalfPoints) > 0.000000001D ? 1 : 0;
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

        void TurnOff(string name) => WordXmlEdits.ReplaceChild(target.EditRunProperties(), name, WRPrView.Order, "false");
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
