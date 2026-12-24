using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    internal const int MaximumTextLayoutLines = 100_000;
    private const double DefaultParagraphTabStopWidth = 36D;
    private static readonly char[] TokenSplitChars = new[] { ' ', '\n', '\t' };
    private static readonly char[] HardLineSplitChars = new[] { '\n' };
    private static readonly char[] SoftLineSplitChars = new[] { ' ', '\t' };
    private static readonly char[] DecimalTabAnchorChars = new[] { '.', ',' };
    private static readonly char[] LongTokenDelimiterBreakChars = new[] { '-', '.', '_', '/', '\\', ':', '|' };
    // wordStart is the part of the word that earlier lines already hold, so the rest breaks where the whole word does.
    private static int[] GetValidHyphenationBreakpoints(string token, PdfCreateOptions? options, PdfTextHyphenation? hyphenation = null, string wordStart = "") {
        if (wordStart.Length > 0) {
            return GetValidHyphenationBreakpoints(wordStart + token, options, hyphenation)
                .Where(point => point > wordStart.Length).Select(point => point - wordStart.Length).ToArray();
        }
        OfficeIMO.Drawing.OfficeTextHyphenationCallback? callback = options?.TextHyphenationCallbackSnapshot;
        if (callback == null && hyphenation == null || string.IsNullOrEmpty(token)) {
            return Array.Empty<int>();
        }

        System.Collections.Generic.IReadOnlyList<int>? points = callback != null ? callback(token) : hyphenation!.GetBreakpoints(token);
        if (points == null || points.Count == 0) {
            return Array.Empty<int>();
        }

        int[]? boundaries = GetEmergencyWrapBoundaries(token)?.ToArray();
        return points
            .Where(point => IsValidTokenBreakIndex(token, point, boundaries))
            .Distinct()
            .OrderBy(point => point)
            .ToArray();
    }

    private static bool IsValidTokenBreakIndex(string token, int index, int[]? boundaries) =>
        index > 0 &&
        index < token.Length &&
        (boundaries == null || Array.BinarySearch(boundaries, index) >= 0);

    private static int[] GetValidLongTokenDelimiterBreakpoints(string token, int[]? boundaries) {
        if (string.IsNullOrEmpty(token)) {
            return Array.Empty<int>();
        }

        return token
            .Select((ch, index) => IsLongTokenDelimiterBreakChar(ch) ? index + 1 : -1)
            .Where(point => IsValidTokenBreakIndex(token, point, boundaries))
            .Distinct()
            .OrderBy(point => point)
            .ToArray();
    }

    private static bool IsLongTokenDelimiterBreakChar(char value) =>
        Array.IndexOf(LongTokenDelimiterBreakChars, value) >= 0;

    private static PdfTextRun CreateStyledTextRun(string text, PdfTextRun styleTemplate, PdfStandardFont? font, string? fallbackFontFamily = null) {
        bool keepLink = !string.IsNullOrWhiteSpace(text) &&
            (styleTemplate.LinkUri != null || styleTemplate.LinkDestinationName != null);

        return new PdfTextRun(
            text,
            styleTemplate.Bold,
            styleTemplate.Underline,
            styleTemplate.Color,
            styleTemplate.Italic,
            styleTemplate.Strikethrough,
            styleTemplate.FontSize,
            font,
            keepLink ? styleTemplate.LinkUri : null,
            keepLink ? styleTemplate.LinkContents : null,
            styleTemplate.Baseline,
            keepLink ? styleTemplate.LinkDestinationName : null,
            backgroundColor: styleTemplate.BackgroundColor,
            fontFamily: styleTemplate.FontFamily ?? fallbackFontFamily,
            underlineStyle: styleTemplate.UnderlineStyle,
            strikethroughStyle: styleTemplate.StrikethroughStyle,
            decorationColor: styleTemplate.DecorationColor)
            .WithSpacingFrom(styleTemplate).WithFeatureSettings(styleTemplate.FeatureSettings)
            .WithHorizontalOffset(styleTemplate.HorizontalOffset)
            .WithTextDirection(styleTemplate.TextDirection);
    }

    private static bool CanWriteRunWithSelectedFont(PdfTextRun run, PdfStandardFont baseFont, PdfCreateOptions? options,
        bool allowLayoutControls = false) {
        string text = WithoutOptionalBreaks(run.Text ?? string.Empty);
        if (text.Length == 0 || IsLayoutControlRun(run)) {
            return true;
        }

        if (options != null &&
            options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace namedFace)) {
            if (options.TryGetNamedFontProgram(namedFace, out PdfTrueTypeFontProgram? namedFontProgram) &&
                namedFontProgram != null) {
                return CanWriteWithEmbeddedFont(text, namedFontProgram, options.TextShapingModeFor(text),
                    CreateSelectedManagedCoverageOptions(options, namedFontProgram.FontName, run,
                        options.ShouldPreferSelectedCallerFamily(run.FontFamily)));
            }

            if (options.TryGetNamedOpenTypeCffFontProgram(namedFace, out PdfOpenTypeCffFontProgram? namedCffFontProgram) &&
                namedCffFontProgram != null) {
                return CanWriteWithEmbeddedFont(text, namedCffFontProgram, options.TextShapingModeFor(text),
                    CreateSelectedManagedCoverageOptions(options, namedCffFontProgram.FontName, run,
                        options.ShouldPreferSelectedCallerFamily(run.FontFamily)));
            }
        }

        PdfStandardFont fontForRun = ResolveFontForRun(run, baseFont);
        return CanWriteTextWithSelectedFont(text, fontForRun, options, run, allowLayoutControls);
    }

    private static bool CanWriteTextWithSelectedFont(string text, PdfStandardFont fontForRun, PdfCreateOptions? options, PdfTextRun run,
        bool allowLayoutControls = false) {
        if (options != null &&
            options.TryGetEmbeddedStandardFontProgram(fontForRun, out PdfTrueTypeFontProgram? fontProgram) &&
            fontProgram != null) {
            return CanWriteWithEmbeddedFont(text, fontProgram, options.TextShapingModeFor(text),
                CreateSelectedManagedCoverageOptions(options, fontProgram.FontName, run,
                    options.HasCallerOwnedEmbeddedFontFamily(fontForRun)));
        }

        if (options != null &&
            options.TryGetEmbeddedStandardOpenTypeCffFontProgram(fontForRun, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
            cffFontProgram != null) {
            return CanWriteWithEmbeddedFont(text, cffFontProgram, options.TextShapingModeFor(text),
                CreateSelectedManagedCoverageOptions(options, cffFontProgram.FontName, run,
                    options.HasCallerOwnedEmbeddedFontFamily(fontForRun)));
        }

        return allowLayoutControls ? PdfWinAnsiEncoding.CanEncodeLayoutText(text) : PdfWinAnsiEncoding.CanEncode(text, out _);
    }

    private static PdfStandardFont ResolveFontForRun(PdfTextRun run, PdfStandardFont baseFont) {
        PdfStandardFont runBaseFont = run.StandardFont.HasValue ? ChooseNormal(run.StandardFont.Value) : baseFont;
        return (run.Bold && run.Italic)
            ? ChooseBoldItalic(runBaseFont)
            : run.Bold
                ? ChooseBold(runBaseFont)
                : run.Italic
                    ? ChooseItalic(runBaseFont)
                    : runBaseFont;
    }

    private static bool CanWriteWithEmbeddedFont(string text, PdfTrueTypeFontProgram fontProgram,
        PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, PdfTextShapingOptions? managedCoverage = null) {
        text = WithoutOptionalBreaks(text);
        if (TryGetSelectedManagedCoverage(text, fontProgram, managedCoverage, out bool covered)) return covered;
        int index = 0;
        while (index < text.Length) {
            int scalarStart = index;
            if (shapingMode == PdfTextShapingMode.LatinLigatures &&
                OfficeTextLigatures.TryGetLatinPresentationForm(text, scalarStart, out int ligatureScalar, out int ligatureLength) &&
                fontProgram.TryGetLigatureGlyphId(ligatureScalar, out int ligatureGlyphId) &&
                ligatureGlyphId > 0) {
                index += ligatureLength;
                continue;
            }

            int scalar = ReadScalar(text, ref index);
            if (scalar == '\n' || scalar == '\r' || scalar == '\t') {
                continue;
            }

            if (scalar < ' ' || scalar == '\u007F') {
                return false;
            }

            if (!fontProgram.TryGetGlyphId(scalar, out int glyphId) || glyphId <= 0) {
                return false;
            }
        }

        return true;
    }

    private static bool TryGetCoveredTextLength(string text, int index, PdfTrueTypeFontProgram fontProgram, PdfTextShapingMode shapingMode, out int length) {
        if (shapingMode == PdfTextShapingMode.LatinLigatures &&
            OfficeTextLigatures.TryGetLatinPresentationForm(text, index, out int ligatureScalar, out length) &&
            fontProgram.TryGetLigatureGlyphId(ligatureScalar, out int ligatureGlyphId) &&
            ligatureGlyphId > 0) {
            return true;
        }

        int endIndex = index;
        int scalar = ReadScalar(text, ref endIndex);
        length = endIndex - index;
        return fontProgram.TryGetGlyphId(scalar, out int glyphId) && glyphId > 0;
    }

    private static bool CanWriteWithEmbeddedFont(string text, PdfOpenTypeCffFontProgram fontProgram,
        PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, PdfTextShapingOptions? managedCoverage = null) {
        text = WithoutOptionalBreaks(text);
        if (TryGetSelectedManagedCoverage(text, fontProgram, managedCoverage, out bool covered)) return covered;
        int index = 0;
        while (index < text.Length) {
            int scalarStart = index;
            if (shapingMode == PdfTextShapingMode.LatinLigatures &&
                OfficeTextLigatures.TryGetLatinPresentationForm(text, scalarStart, out int ligatureScalar, out int ligatureLength) &&
                fontProgram.TryGetLigatureGlyphId(ligatureScalar, out int ligatureGlyphId) &&
                ligatureGlyphId > 0) {
                index += ligatureLength;
                continue;
            }

            int scalar = ReadScalar(text, ref index);
            if (scalar == '\n' || scalar == '\r' || scalar == '\t') {
                continue;
            }

            if (scalar < ' ' || scalar == '\u007F') {
                return false;
            }

            if (!fontProgram.TryGetGlyphId(scalar, out int glyphId) || glyphId <= 0) {
                return false;
            }
        }

        return true;
    }

    private static bool TryGetCoveredTextLength(string text, int index, PdfOpenTypeCffFontProgram fontProgram, PdfTextShapingMode shapingMode, out int length) {
        if (shapingMode == PdfTextShapingMode.LatinLigatures &&
            OfficeTextLigatures.TryGetLatinPresentationForm(text, index, out int ligatureScalar, out length) &&
            fontProgram.TryGetLigatureGlyphId(ligatureScalar, out int ligatureGlyphId) &&
            ligatureGlyphId > 0) {
            return true;
        }

        int endIndex = index;
        int scalar = ReadScalar(text, ref endIndex);
        length = endIndex - index;
        return fontProgram.TryGetGlyphId(scalar, out int glyphId) && glyphId > 0;
    }

    private static bool IsLayoutControlRun(PdfTextRun run) =>
        string.Equals(run.Text, "\n", StringComparison.Ordinal) ||
        string.Equals(run.Text, "\t", StringComparison.Ordinal);

    // Start and End follow the authored paragraph direction or the P2–P3 automatic direction.
    // Every line in the paragraph aligns to the same edge.
    private static OfficeAlignment ResolveParagraphAlignment(RichParagraphBlock block) {
        if (block.LogicalAlign is not OfficeAlignment logical) return block.Alignment;
        bool rightToLeft = block.ResolveRightToLeft(ResolveRightToLeftParagraph);
        return logical switch {
            OfficeAlignment.Start => rightToLeft ? OfficeAlignment.Right : OfficeAlignment.Left,
            OfficeAlignment.End => rightToLeft ? OfficeAlignment.Left : OfficeAlignment.Right,
            _ => block.Alignment
        };
    }

    private static OfficeAlignment ResolveRichLineAlignment(OfficeAlignment fallback, System.Collections.Generic.IReadOnlyList<OfficeAlignment?>? lineAlignments, int lineIndex) =>
        lineAlignments != null && lineIndex >= 0 && lineIndex < lineAlignments.Count && lineAlignments[lineIndex].HasValue
            ? lineAlignments[lineIndex]!.Value
            : fallback;

    private static double ResolveRichLineWidth(double fallback, double? firstLineWidthOverride, System.Collections.Generic.IReadOnlyList<double>? lineWidths, int lineIndex) =>
        lineWidths != null && lineIndex >= 0 && lineIndex < lineWidths.Count
            ? lineWidths[lineIndex]
            : lineIndex == 0 ? firstLineWidthOverride ?? fallback : fallback;

    private static double ResolveRichLineXOrigin(double fallback, double? firstLineXOverride, System.Collections.Generic.IReadOnlyList<double>? lineXOffsets, int lineIndex) =>
        lineXOffsets != null && lineIndex >= 0 && lineIndex < lineXOffsets.Count
            ? fallback + lineXOffsets[lineIndex]
            : lineIndex == 0 ? firstLineXOverride ?? fallback : fallback;

    private static double GetRichSegmentWidth(RichSeg segment) =>
        segment.MeasuredWidth + segment.KerningAdvance;
}
