using OfficeIMO.Rtf;
using OfficeIMO.Word;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    private static void ApplyWordRunFormatting(WordParagraph wordRun, RtfRun run, RtfDocument rtfDocument) {
        if (!string.IsNullOrWhiteSpace(wordRun.CharacterStyleId)) {
            run.StyleId = FindRtfStyleId(rtfDocument, wordRun.CharacterStyleId!, RtfStyleKind.Character);
        }

        OfficeXmlNode scopedProperties = wordRun.ScopedRunPropertiesNode();
        run.DirectBold = ReadToggle(scopedProperties.ModelChild("b"));
        run.DirectItalic = ReadToggle(scopedProperties.ModelChild("i"));
        run.DirectUnderlineStyle = scopedProperties.ModelChild("u").Exists
            ? ToRtfUnderlineStyle(wordRun.UnderlineToken) : null;
        if (TryGetUnderlineColor(wordRun, out byte underlineRed, out byte underlineGreen, out byte underlineBlue)) {
            run.UnderlineColorIndex = GetOrAddColor(rtfDocument, underlineRed, underlineGreen, underlineBlue);
        }

        run.StrikethroughStyle = wordRun.StrikethroughStyle;
        run.DirectHidden = ReadToggle(scopedProperties.ModelChild("vanish"));
        run.Outline = wordRun.Outline;
        run.Shadow = wordRun.Shadow;
        run.Emboss = wordRun.Emboss;
        run.Imprint = IsImprintWordRun(wordRun);
        run.CapsStyle = ToRtfCapsStyle(wordRun.CapsStyle);
        run.FontSize = wordRun.FontSize;
        if (wordRun.FontFamily is string fontFamily && !string.IsNullOrWhiteSpace(fontFamily)) {
            run.FontId = rtfDocument.AddFont(fontFamily);
        }

        if (!string.IsNullOrWhiteSpace(wordRun.RunColorValue) &&
            TryParseHexColor(wordRun.RunColorValue, out byte foregroundRed, out byte foregroundGreen, out byte foregroundBlue)) {
            run.ForegroundColorIndex = GetOrAddColor(rtfDocument, foregroundRed, foregroundGreen, foregroundBlue);
        }
        if (string.Equals(wordRun.RunColorValue, "auto", StringComparison.OrdinalIgnoreCase)) run.ForegroundColorIndex = 0;

        if (wordRun.Highlight.HasValue &&
            TryGetRtfHighlightColor(wordRun.Highlight.Value, out byte highlightRed, out byte highlightGreen, out byte highlightBlue)) {
            run.HighlightColorIndex = GetOrAddColor(rtfDocument, highlightRed, highlightGreen, highlightBlue);
        }

        run.CharacterSpacingTwips = wordRun.CharacterSpacing == OfficeLength.Zero ? null : checked((int?)wordRun.CharacterSpacing?.ToTwips());
        run.CharacterScalePercent = GetCharacterScale(wordRun);
        run.KerningHalfPoints = GetKerningHalfPoints(wordRun);
        run.CharacterOffsetHalfPoints = GetCharacterOffsetHalfPoints(wordRun);
        run.LanguageId = ToRtfLanguageId(DirectRunProperties(wordRun).ModelChild("lang").WVal());
        run.Direction = IsRightToLeftWordRun(wordRun) ? RtfTextDirection.RightToLeft : null;

        run.VerticalPosition = wordRun.VerticalTextAlignment == WordVerticalTextPosition.Superscript
            ? RtfVerticalPosition.Superscript
            : wordRun.VerticalTextAlignment == WordVerticalTextPosition.Subscript
                ? RtfVerticalPosition.Subscript
                : RtfVerticalPosition.Baseline;
        CopyInheritedRunFormatting(wordRun, run, rtfDocument);
    }

    private static void ApplyRtfRunFormatting(RtfRun run, WordParagraph wordRun, RtfDocument? rtfDocument) {
        if (run.StyleId.HasValue && rtfDocument != null && HasRtfStyle(rtfDocument, run.StyleId.Value, RtfStyleKind.Character)) {
            wordRun.CharacterStyleId = GetWordStyleId(run.StyleId.Value, RtfStyleKind.Character);
        }

        wordRun.ApplyDirectEmphasis(run.DirectBold, run.DirectItalic,
            run.DirectUnderlineStyle.HasValue ? ToWordUnderlineStyle(run.UnderlineStyle) : null);
        if (run.UnderlineStyle != OfficeTextDecorationStyle.None) {
            wordRun.UnderlineToken = ToWordUnderlineStyle(run.UnderlineStyle);
            if (run.UnderlineColorIndex.HasValue && rtfDocument != null) {
                string? underlineColor = GetColorHex(rtfDocument, run.UnderlineColorIndex.Value);
                if (underlineColor != null) {
                    SetUnderlineColor(wordRun, underlineColor);
                }
            }
        }

        wordRun.StrikethroughStyle = run.StrikethroughStyle;
        wordRun.CapsStyle = ToWordCapsStyle(run.CapsStyle);
        wordRun.Outline = run.Outline;
        wordRun.Shadow = run.Shadow;
        wordRun.Emboss = run.Emboss;
        if (run.DirectHidden.HasValue) {
            SetHiddenWordRun(wordRun, run.Hidden);
        }

        if (run.Imprint) {
            SetImprintWordRun(wordRun);
        }

        if (run.Direction.HasValue) {
            SetRunDirection(wordRun, run.Direction.Value);
        }

        if (run.FontId.HasValue &&
            TryGetFontName(rtfDocument, run.FontId.Value, out string? fontName)) {
            wordRun.FontFamily = fontName;
        }

        if (rtfDocument != null && run.ForegroundColorIndex.HasValue) {
            string? colorHex = GetColorHex(rtfDocument, run.ForegroundColorIndex.Value);
            if (colorHex != null) {
                wordRun.RunColorValue = colorHex;
            } else if (run.ForegroundColorIndex == 0) {
                wordRun.RunColorValue = "auto";
            }
        }

        if (run.HighlightColorIndex.HasValue &&
            TryGetWordHighlightColor(rtfDocument, run.HighlightColorIndex.Value, out WordHighlightColor highlight)) {
            wordRun.Highlight(highlight);
        }
        if (rtfDocument != null) ApplyRunPaint(run, wordRun, rtfDocument);

        wordRun.CharacterSpacing = run.CharacterSpacingTwips is int nativeSpacing ? OfficeLength.Emus((long)nativeSpacing * 635) : null;
        if (run.CharacterScalePercent.HasValue) {
            SetCharacterScale(wordRun, run.CharacterScalePercent.Value);
        }

        if (run.KerningHalfPoints.HasValue) {
            SetKerning(wordRun, run.KerningHalfPoints.Value);
        }

        if (run.CharacterOffsetHalfPoints.HasValue) {
            SetCharacterOffset(wordRun, run.CharacterOffsetHalfPoints.Value);
        }

        if (run.LanguageId.HasValue) {
            SetRunLanguage(wordRun, run.LanguageId.Value);
        }

        if (run.VerticalPosition == RtfVerticalPosition.Superscript) {
            wordRun.SetVerticalTextAlignment(WordVerticalTextPosition.Superscript);
        } else if (run.VerticalPosition == RtfVerticalPosition.Subscript) {
            wordRun.SetVerticalTextAlignment(WordVerticalTextPosition.Subscript);
        }

        if (run.FontSize is OfficeLength rtfFontSize) {
            wordRun.FontSize = rtfFontSize;
        }
    }

    private static RtfCapsStyle ToRtfCapsStyle(WordCapsStyle capsStyle) {
        switch (capsStyle) {
            case WordCapsStyle.Caps:
                return RtfCapsStyle.Caps;
            case WordCapsStyle.SmallCaps:
                return RtfCapsStyle.SmallCaps;
            default:
                return RtfCapsStyle.None;
        }
    }

    private static WordCapsStyle ToWordCapsStyle(RtfCapsStyle capsStyle) {
        switch (capsStyle) {
            case RtfCapsStyle.Caps:
                return WordCapsStyle.Caps;
            case RtfCapsStyle.SmallCaps:
                return WordCapsStyle.SmallCaps;
            default:
                return WordCapsStyle.None;
        }
    }

    private static OfficeTextDecorationStyle ToRtfUnderlineStyle(WordUnderlineStyle? underline) {
        if (!underline.HasValue) {
            return OfficeTextDecorationStyle.None;
        }

        switch (underline.Value) {
            case WordUnderlineStyle.Single: return OfficeTextDecorationStyle.Single;
            case WordUnderlineStyle.Words: return OfficeTextDecorationStyle.Words;
            case WordUnderlineStyle.Double: return OfficeTextDecorationStyle.Double;
            case WordUnderlineStyle.Thick: return OfficeTextDecorationStyle.Thick;
            case WordUnderlineStyle.Dotted: return OfficeTextDecorationStyle.Dotted;
            case WordUnderlineStyle.DottedHeavy: return OfficeTextDecorationStyle.DottedHeavy;
            case WordUnderlineStyle.Dash: return OfficeTextDecorationStyle.Dashed;
            case WordUnderlineStyle.DashedHeavy: return OfficeTextDecorationStyle.DashedHeavy;
            case WordUnderlineStyle.DashLong: return OfficeTextDecorationStyle.DashedLong;
            case WordUnderlineStyle.DashLongHeavy: return OfficeTextDecorationStyle.DashedLongHeavy;
            case WordUnderlineStyle.DotDash: return OfficeTextDecorationStyle.DotDash;
            case WordUnderlineStyle.DashDotHeavy: return OfficeTextDecorationStyle.DotDashHeavy;
            case WordUnderlineStyle.DotDotDash: return OfficeTextDecorationStyle.DotDotDash;
            case WordUnderlineStyle.DashDotDotHeavy: return OfficeTextDecorationStyle.DotDotDashHeavy;
            case WordUnderlineStyle.Wave: return OfficeTextDecorationStyle.Wavy;
            case WordUnderlineStyle.WavyHeavy: return OfficeTextDecorationStyle.WavyHeavy;
            case WordUnderlineStyle.WavyDouble: return OfficeTextDecorationStyle.WavyDouble;
            default: return OfficeTextDecorationStyle.None;
        }
    }

    private static WordUnderlineStyle ToWordUnderlineStyle(OfficeTextDecorationStyle style) {
        switch (style) {
            case OfficeTextDecorationStyle.None:
                return WordUnderlineStyle.None;
            case OfficeTextDecorationStyle.Words:
                return WordUnderlineStyle.Words;
            case OfficeTextDecorationStyle.Double:
                return WordUnderlineStyle.Double;
            case OfficeTextDecorationStyle.Dotted:
                return WordUnderlineStyle.Dotted;
            case OfficeTextDecorationStyle.Dashed:
                return WordUnderlineStyle.Dash;
            case OfficeTextDecorationStyle.DotDash:
                return WordUnderlineStyle.DotDash;
            case OfficeTextDecorationStyle.DotDotDash:
                return WordUnderlineStyle.DotDotDash;
            case OfficeTextDecorationStyle.Thick:
                return WordUnderlineStyle.Thick;
            case OfficeTextDecorationStyle.DottedHeavy:
                return WordUnderlineStyle.DottedHeavy;
            case OfficeTextDecorationStyle.DashedHeavy:
                return WordUnderlineStyle.DashedHeavy;
            case OfficeTextDecorationStyle.DotDashHeavy:
                return WordUnderlineStyle.DashDotHeavy;
            case OfficeTextDecorationStyle.DotDotDashHeavy:
                return WordUnderlineStyle.DashDotDotHeavy;
            case OfficeTextDecorationStyle.Wavy:
                return WordUnderlineStyle.Wave;
            case OfficeTextDecorationStyle.WavyHeavy:
                return WordUnderlineStyle.WavyHeavy;
            case OfficeTextDecorationStyle.WavyDouble:
                return WordUnderlineStyle.WavyDouble;
            case OfficeTextDecorationStyle.DashedLong:
                return WordUnderlineStyle.DashLong;
            case OfficeTextDecorationStyle.DashedLongHeavy:
                return WordUnderlineStyle.DashLongHeavy;
            default:
                return WordUnderlineStyle.Single;
        }
    }

    // The w:u w:val token of each underline style, paired by position with UnderlineStyles.
    private static readonly string[] UnderlineTokens = {
        "single", "words", "double", "thick", "dotted", "dottedHeavy", "dash", "dashedHeavy", "dashLong",
        "dashLongHeavy", "dotDash", "dashDotHeavy", "dotDotDash", "dashDotDotHeavy", "wave", "wavyHeavy", "wavyDouble", "none"
    };

    private static readonly WordUnderlineStyle[] UnderlineStyles = {
        WordUnderlineStyle.Single, WordUnderlineStyle.Words, WordUnderlineStyle.Double, WordUnderlineStyle.Thick,
        WordUnderlineStyle.Dotted, WordUnderlineStyle.DottedHeavy, WordUnderlineStyle.Dash, WordUnderlineStyle.DashedHeavy,
        WordUnderlineStyle.DashLong, WordUnderlineStyle.DashLongHeavy, WordUnderlineStyle.DotDash, WordUnderlineStyle.DashDotHeavy,
        WordUnderlineStyle.DotDotDash, WordUnderlineStyle.DashDotDotHeavy, WordUnderlineStyle.Wave, WordUnderlineStyle.WavyHeavy,
        WordUnderlineStyle.WavyDouble, WordUnderlineStyle.None
    };

    private static string ToUnderlineToken(WordUnderlineStyle style) => UnderlineTokens[Array.IndexOf(UnderlineStyles, style)];

    private static WordUnderlineStyle? ParseUnderlineToken(string? token) {
        int index = token == null ? -1 : Array.IndexOf(UnderlineTokens, token);
        return index < 0 ? null : UnderlineStyles[index];
    }

    private static bool IsImprintWordRun(WordParagraph wordRun) {
        return DirectRunProperties(wordRun).ModelChild("imprint").Exists;
    }

    private static bool IsRightToLeftWordRun(WordParagraph wordRun) {
        return DirectRunProperties(wordRun).ModelChild("rtl").Exists;
    }

    private static void SetRunDirection(WordParagraph wordRun, RtfTextDirection direction) {
        if (wordRun.RunNode().IsNone) {
            return;
        }

        OfficeXmlNode properties = GetOrAddRunProperties(wordRun);
        if (direction == RtfTextDirection.RightToLeft) {
            WordXmlEdits.ReplaceChild(properties, "rtl", WRPrView.Order);
        } else {
            WordXmlEdits.RemoveChild(properties, "rtl");
        }
    }

    private static void SetImprintWordRun(WordParagraph wordRun) {
        if (wordRun.RunNode().IsNone) {
            return;
        }

        WordXmlEdits.ReplaceChild(GetOrAddRunProperties(wordRun), "imprint", WRPrView.Order);
    }

    private static bool TryGetUnderlineColor(WordParagraph wordRun, out byte red, out byte green, out byte blue) {
        red = 0;
        green = 0;
        blue = 0;
        string? color = DirectRunProperties(wordRun).ModelChild("u").WAttr("color");
        if (string.IsNullOrWhiteSpace(color) ||
            string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        return TryParseHexColor(color!, out red, out green, out blue);
    }

    private static void SetUnderlineColor(WordParagraph wordRun, string colorHex) {
        if (wordRun.RunNode().IsNone) {
            return;
        }

        GetOrAddRunProperties(wordRun).GetOrAddChild(WordXml.W, "u", WRPrView.Order).SetAttribute(WordXml.W, "color", colorHex);
    }

    private static int? GetCharacterScale(WordParagraph wordRun) {
        long? value = WordXml.ParseInt64(DirectRunProperties(wordRun).ModelChild("w").WVal());
        if (!value.HasValue || value.Value == 100 || value.Value > int.MaxValue || value.Value < int.MinValue) {
            return null;
        }

        return (int)value.Value;
    }

    private static int? GetKerningHalfPoints(WordParagraph wordRun) {
        uint? value = WordXml.ParseUInt32(DirectRunProperties(wordRun).ModelChild("kern").WVal());
        if (!value.HasValue || value.Value == 0 || value.Value > int.MaxValue) {
            return null;
        }

        return (int)value.Value;
    }

    private static int? GetCharacterOffsetHalfPoints(WordParagraph wordRun) {
        string? value = DirectRunProperties(wordRun).ModelChild("position").WVal();
        if (!int.TryParse(value, out int offset) || offset == 0) {
            return null;
        }

        return offset;
    }

    private static void SetCharacterScale(WordParagraph wordRun, int percent) {
        if (wordRun.RunNode().IsNone) {
            return;
        }

        WordXmlEdits.ReplaceChild(GetOrAddRunProperties(wordRun), "w", WRPrView.Order, FormatInt(percent)!);
    }

    private static void SetKerning(WordParagraph wordRun, int halfPoints) {
        if (wordRun.RunNode().IsNone || halfPoints < 0) {
            return;
        }

        WordXmlEdits.ReplaceChild(GetOrAddRunProperties(wordRun), "kern", WRPrView.Order, FormatInt(halfPoints)!);
    }

    private static void SetCharacterOffset(WordParagraph wordRun, int halfPoints) {
        if (wordRun.RunNode().IsNone) {
            return;
        }

        WordXmlEdits.ReplaceChild(GetOrAddRunProperties(wordRun), "position", WRPrView.Order, FormatInt(halfPoints)!);
    }

    private static bool TryGetFontName(RtfDocument? document, int fontId, out string? fontName) {
        fontName = null;
        if (document == null) {
            return false;
        }

        RtfFont? font = document.Fonts.FirstOrDefault(item => item.Id == fontId);
        if (font == null) {
            return false;
        }

        fontName = font.Name;
        return true;
    }
}
