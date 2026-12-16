using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public class DrawingTextTypographyTests {
    [Fact]
    public void WrapLinesRejectsQuadraticMeasurementWork() {
        string title = "a" + string.Concat(System.Linq.Enumerable.Repeat("\u200B\u0085", 10_000));
        long measuredCharacters = 0;

        Assert.Throws<InvalidDataException>(() => OfficeTextLayoutEngine.WrapLines(
            title,
            12D,
            100D,
            (value, _) => {
                measuredCharacters += value?.Length ?? 0;
                return 0D;
            }));

        Assert.InRange(measuredCharacters, 1, 20_000_000);
    }

    [Fact]
    public void StackedRichTextFitUsesRenderedScriptSize() {
        var run = new OfficeRichTextRun(
            "W",
            OfficeLength.Points(20D),
            OfficeColor.Black,
            baseline: OfficeTextBaseline.Superscript);

        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutStackedRichTextBlock(
            new[] { run },
            maxWidth: 13D,
            maxHeight: 13D,
            lineHeightFactor: 1D,
            static (_, size, _) => size,
            shrinkToFit: true,
            minimumFontSize: 1D);

        OfficeRichTextSegment segment = Assert.Single(Assert.Single(layout.Lines).Segments);
        Assert.False(layout.Clipped);
        Assert.Equal(13D, layout.Height);
        Assert.Equal(20D, segment.FontSize);
        Assert.Equal(13D, segment.Width);
    }

    [Fact]
    public void TextElements_ResolveBaseDirectionFromFirstStrongCharacter() {
        Assert.Equal(OfficeTextDirection.RightToLeft, OfficeTextElements.ResolveBaseDirection("123 سلام"));
        Assert.Equal(OfficeTextDirection.LeftToRight, OfficeTextElements.ResolveBaseDirection("123 Office"));
        Assert.Equal(OfficeTextDirection.Auto, OfficeTextElements.ResolveBaseDirection("123 -"));
        Assert.Equal(OfficeTextDirection.LeftToRight, OfficeTextElements.ResolveBaseDirection("\u0661\u0662 Office"));
        Assert.Equal(OfficeTextDirection.RightToLeft, OfficeTextElements.ResolveBaseDirection("\u200F123"));
        Assert.Equal(OfficeTextDirection.RightToLeft, OfficeTextElements.ResolveBaseDirection("\u0800"));
        Assert.Equal(OfficeTextDirection.RightToLeft, OfficeTextElements.ResolveBaseDirection("\u0870"));
        Assert.Equal(OfficeTextDirection.RightToLeft, OfficeTextElements.ResolveBaseDirection("\U00010900"));
    }

    [Fact]
    public void LineBreaks_KeepCjkPunctuationAndGraphemeClustersTogether() {
        const string cjk = "日本東京、大阪京都";
        IReadOnlyList<int> cjkBreaks = OfficeTextLineBreaks.GetBreakPositions(cjk);

        int punctuationIndex = cjk.IndexOf('、');
        Assert.DoesNotContain(punctuationIndex, cjkBreaks);
        Assert.Contains(punctuationIndex + 1, cjkBreaks);

        const string combining = "漢e\u0301字";
        int combiningMarkIndex = combining.IndexOf('\u0301');
        Assert.False(OfficeTextLineBreaks.IsValidBreakPosition(combining, combiningMarkIndex));
        Assert.DoesNotContain(combiningMarkIndex, OfficeTextLineBreaks.GetBreakPositions(combining));

        const string supplementary = "漢\U00020000字";
        Assert.False(OfficeTextLineBreaks.IsValidBreakPosition(supplementary, 2));
        Assert.DoesNotContain(2, OfficeTextLineBreaks.GetBreakPositions(supplementary));
        Assert.DoesNotContain(1, OfficeTextLineBreaks.GetBreakPositions("時々"));
        Assert.DoesNotContain(1, OfficeTextLineBreaks.GetBreakPositions("時ゃ"));
        Assert.DoesNotContain(1, OfficeTextLineBreaks.GetBreakPositions("時ー"));
    }

    [Fact]
    public void LineBreaks_ExposeUsefulNonCjkTokenBoundaries() {
        Assert.Equal(new[] { 6, 11 }, OfficeTextLineBreaks.GetBreakPositions("alpha-beta/gamma"));
        Assert.Equal(new[] { 6, 11 }, OfficeTextLineBreaks.GetBreakPositions("alpha-beta/gamma", allowCjkBreaks: false));
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions("日本語", allowCjkBreaks: false));
        Assert.True(OfficeTextLineBreaks.IsValidBreakPosition("alpha-beta", 6));
        Assert.False(OfficeTextLineBreaks.IsValidBreakPosition("alpha-beta", 0));
    }

    [Theory]
    [InlineData('\u1680')]
    [InlineData('\u2000')]
    [InlineData('\u2003')]
    [InlineData('\u2006')]
    [InlineData('\u2008')]
    [InlineData('\u200a')]
    [InlineData('\u205f')]
    [InlineData('\u3000')]
    public void LineBreaks_AllowWrappingAfterUnicodeBreakSpaces(char separator) {
        string text = "alpha" + separator + "beta";

        Assert.Equal(new[] { 6 }, OfficeTextLineBreaks.GetBreakPositions(text));
        Assert.Equal(new[] { 6 }, OfficeTextLineBreaks.GetBreakPositions(text, allowCjkBreaks: false));
        Assert.DoesNotContain(1, OfficeTextLineBreaks.GetBreakPositions("漢" + separator + "字"));
    }

    [Theory]
    [InlineData('\u00a0')]
    [InlineData('\u2007')]
    [InlineData('\u202f')]
    public void LineBreaks_KeepUnicodeNoBreakSpacesJoinedIncludingBesideCjk(char separator) {
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions("alpha" + separator + "beta"));
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions("漢" + separator + "字"));
    }

    [Theory]
    [InlineData('\u002d', true)]
    [InlineData('\u002f', false)]
    [InlineData('\u058a', true)]
    [InlineData('\u05be', true)]
    [InlineData('\u1400', true)]
    [InlineData('\u200b', true)]
    [InlineData('\u2010', true)]
    [InlineData('\u2012', true)]
    [InlineData('\u2013', true)]
    [InlineData('\u2027', true)]
    [InlineData('\u2003', true)]
    public void LineBreaks_RespectUnicodeNoBreakSpaceExceptions(char breakAfter, bool allowsBeforeNoBreakSpace) {
        foreach (bool allowCjkBreaks in new[] { true, false }) {
            Assert.Contains(6, OfficeTextLineBreaks.GetBreakPositions("alpha" + breakAfter + "beta", allowCjkBreaks));
            foreach (char noBreakSpace in new[] { '\u00a0', '\u2007', '\u202f' }) {
                string text = "alpha" + breakAfter + noBreakSpace + "beta";
                IReadOnlyList<int> breaks = OfficeTextLineBreaks.GetBreakPositions(text, allowCjkBreaks);
                if (allowsBeforeNoBreakSpace) Assert.Contains(6, breaks);
                else Assert.DoesNotContain(6, breaks);
            }
        }
    }

    [Fact]
    public void LineBreaks_FollowUax14ForBreakBeforeAndNonStarterHyphens() {
        // U+1806 MONGOLIAN TODO SOFT HYPHEN is class BB: the opportunity is before it, never after.
        Assert.Equal(new[] { 5 }, OfficeTextLineBreaks.GetBreakPositions("alpha\u1806beta"));
        Assert.Equal(new[] { 5 }, OfficeTextLineBreaks.GetBreakPositions("alpha\u1806beta", allowCjkBreaks: false));
        // U+30A0 KATAKANA-HIRAGANA DOUBLE HYPHEN is class NS: a CJK-style opportunity after it.
        Assert.Equal(new[] { 6 }, OfficeTextLineBreaks.GetBreakPositions("alpha\u30a0beta"));
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions("alpha\u30a0beta", allowCjkBreaks: false));
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions("alpha\u30a0\u00a0beta"));
    }

    [Fact]
    public void LineBreaks_PreserveZeroWidthBreakBeforeUnicodeBreakSpace() {
        const string text = "alpha\u200b\u2003beta";

        Assert.Equal(new[] { 6, 7 }, OfficeTextLineBreaks.GetBreakPositions(text));
        Assert.Equal(new[] { 6, 7 }, OfficeTextLineBreaks.GetBreakPositions(text, allowCjkBreaks: false));
    }

    [Fact]
    public void TextLayout_UsesSharedCjkBreakRulesInsteadOfStartingWithClosingPunctuation() {
        const string text = "日本東京、大阪京都";

        IReadOnlyList<OfficeTextLine> lines = OfficeTextLayoutEngine.WrapLines(
            text,
            fontSize: 1,
            maxWidth: 4,
            (value, _) => value?.Length ?? 0);

        Assert.True(lines.Count > 1);
        Assert.Equal(text, string.Concat(lines.Select(line => line.Text)));
        Assert.DoesNotContain(lines.Skip(1), line => line.Text.StartsWith("、", StringComparison.Ordinal));
    }

    [Fact]
    public void TextLayout_BoundsAdversarialWrappingAndUsesLogarithmicStartTrimming() {
        string oversized = new string('A', 200_000);
        int trimMeasurements = 0;
        OfficeTextLine trimmed = OfficeTextLayoutEngine.TrimLineStartToWidth(
            oversized,
            fontSize: 1,
            maxWidth: 10,
            (value, _) => {
                trimMeasurements++;
                return value?.Length ?? 0;
            },
            out bool clipped);

        Assert.True(clipped);
        Assert.Equal("...AAAAAAA", trimmed.Text);
        Assert.InRange(trimMeasurements, 1, 32);

        IReadOnlyList<OfficeTextLine> wrapped = OfficeTextLayoutEngine.WrapLines(
            oversized,
            fontSize: 1,
            maxWidth: 1,
            (value, _) => value?.Length ?? 0);
        Assert.Equal(4_096, wrapped.Count);
        Assert.All(wrapped, line => Assert.InRange(line.Text.Length, 1, 1));

        int maximumMeasuredCharacters = 0;
        OfficeTextBlockLayout singleLine = OfficeTextLayoutEngine.LayoutTextBlock(
            new string('\t', 200_000),
            fontSize: 1,
            maxWidth: 200_000,
            maxHeight: 10,
            lineHeightFactor: 1,
            minimumFontSize: 1,
            (value, _) => {
                maximumMeasuredCharacters = Math.Max(maximumMeasuredCharacters, value?.Length ?? 0);
                return value?.Length ?? 0;
            },
            wrap: false,
            forceSingleLine: true,
            shrinkToFit: false,
            overflowBehavior: OfficeTextOverflowBehavior.Ellipsis);
        Assert.Single(singleLine.Lines);
        Assert.True(singleLine.Clipped);
        Assert.InRange(maximumMeasuredCharacters, 1, 100_003);

        OfficeTextBlockLayout stacked = OfficeTextLayoutEngine.LayoutStackedTextBlock(
            oversized,
            fontSize: 1,
            maxWidth: 1,
            maxHeight: 1_000_000,
            lineHeightFactor: 1,
            minimumFontSize: 1,
            (value, _) => value?.Length ?? 0,
            shrinkToFit: false);
        Assert.Equal(4_096, stacked.Lines.Count);
    }

    [Fact]
    public void TextLayout_PreservesClippingStateForBoundedRichTextInput() {
        var runs = new[] { new OfficeRichTextRun(new string('A', 100_001), OfficeLength.Points(1D), OfficeColor.Black) };

        OfficeRichTextBlockLayout horizontal = OfficeTextLayoutEngine.LayoutRichTextBlock(
            runs,
            maxWidth: 200_000,
            maxHeight: 2,
            lineHeightFactor: 1,
            static (value, size, _) => (value?.Length ?? 0) * size,
            wrap: false,
            shrinkToFit: false,
            minimumFontSize: 1,
            overflowBehavior: OfficeTextOverflowBehavior.Clip);
        OfficeRichTextBlockLayout stacked = OfficeTextLayoutEngine.LayoutStackedRichTextBlock(
            runs,
            maxWidth: 2,
            maxHeight: 5_000,
            lineHeightFactor: 1,
            static (value, size, _) => (value?.Length ?? 0) * size,
            shrinkToFit: false);

        Assert.True(horizontal.Clipped);
        Assert.True(stacked.Clipped);
        Assert.Single(horizontal.Lines);
        Assert.NotEmpty(horizontal.Lines[0].Segments);
        Assert.StartsWith("A", horizontal.Lines[0].Segments[0].Text, StringComparison.Ordinal);
        Assert.Equal(4_096, stacked.Lines.Count);
    }

    [Fact]
    public void TextLayout_MarksStackedTextElementLimitAsClipped() {
        string text = new string('A', 4_097);

        OfficeTextBlockLayout plain = OfficeTextLayoutEngine.LayoutStackedTextBlock(
            text,
            fontSize: 1,
            maxWidth: 2,
            maxHeight: 5_000,
            lineHeightFactor: 1,
            minimumFontSize: 1,
            static (value, size) => (value?.Length ?? 0) * size,
            shrinkToFit: false);
        OfficeRichTextBlockLayout rich = OfficeTextLayoutEngine.LayoutStackedRichTextBlock(
            new[] { new OfficeRichTextRun(text, OfficeLength.Points(1D), OfficeColor.Black) },
            maxWidth: 2,
            maxHeight: 5_000,
            lineHeightFactor: 1,
            static (value, size, _) => (value?.Length ?? 0) * size,
            shrinkToFit: false);

        Assert.True(plain.Clipped);
        Assert.True(rich.Clipped);
        Assert.Equal(4_096, plain.Lines.Count);
        Assert.Equal(4_096, rich.Lines.Count);
    }

    [Fact]
    public void TextLayout_MarksPlainLineLimitAsClipped() {
        string text = string.Join("\n", Enumerable.Repeat("A", 4_097));

        OfficeTextBlockLayout layout = OfficeTextLayoutEngine.LayoutTextBlock(
            text,
            fontSize: 1,
            maxWidth: 2,
            maxHeight: 5_000,
            lineHeightFactor: 1,
            minimumFontSize: 1,
            static (value, size) => (value?.Length ?? 0) * size,
            wrap: true,
            forceSingleLine: false,
            shrinkToFit: false,
            overflowBehavior: OfficeTextOverflowBehavior.Clip);

        Assert.True(layout.Clipped);
        Assert.Equal(4_096, layout.Lines.Count);
    }

    [Fact]
    public void TextLayout_FallsBackWhenTextMeasurementIsNonMonotonic() {
        static double Measure(string? value, double _) => value switch {
            "ABC" => 10D,
            "AB..." => 10D,
            "ABC..." => 4D,
            _ => value?.Length ?? 0D
        };

        OfficeTextLine line = OfficeTextLayoutEngine.TrimLineToWidth("ABC", 1D, 4D, Measure, out bool clipped);

        Assert.True(clipped);
        Assert.Equal("ABC...", line.Text);
        Assert.Equal(4D, line.Width);
    }

    [Fact]
    public void TextLayout_ScansTheWholeNonMonotonicCandidateRange() {
        const string text = "ABCDEFGHIJKLMNOPQRSTU";
        static double Measure(string? value, double _) => value switch {
            null => 0D,
            "..." => 3D,
            text => 10D,
            "A..." => 4D,
            "...U" => 4D,
            text + "..." => 4D,
            "..." + text => 4D,
            _ => 10D
        };

        OfficeTextLine endTrimmed = OfficeTextLayoutEngine.TrimLineToWidth(text, 1D, 4D, Measure, out bool endClipped);
        OfficeTextLine startTrimmed = OfficeTextLayoutEngine.TrimLineStartToWidth(text, 1D, 4D, Measure, out bool startClipped);

        Assert.True(endClipped);
        Assert.True(startClipped);
        Assert.Equal(text + "...", endTrimmed.Text);
        Assert.Equal("..." + text, startTrimmed.Text);
        Assert.Equal(4D, endTrimmed.Width);
        Assert.Equal(4D, startTrimmed.Width);
    }

    [Fact]
    public void FitWrappedText_ClipsToVisibleHeightAfterShrinkToFit() {
        OfficeTextBlockLayout layout = OfficeTextLayoutEngine.FitWrappedText(
            string.Join("\n", Enumerable.Repeat("line", 100)),
            fontSize: 10,
            maxWidth: 100,
            maxHeight: 24,
            lineHeightFactor: 1.2,
            minimumFontSize: 5,
            (value, size) => (value?.Length ?? 0) * size);

        Assert.True(layout.Clipped);
        Assert.InRange(layout.Lines.Count, 1, 4);
        Assert.True(layout.Height <= 24D);
    }

    [Fact]
    public void TextLigatures_PreferLongestStandardLatinMatch() {
        Assert.True(OfficeTextLigatures.TryGetLatinPresentationForm("office", 1, out int scalar, out int length));
        Assert.Equal(0xFB03, scalar);
        Assert.Equal(3, length);
        Assert.False(OfficeTextLigatures.TryGetLatinPresentationForm("office", 5, out scalar, out length));
        Assert.Equal(0, scalar);
        Assert.Equal(0, length);
    }

    [Fact]
    public void TextShapingContracts_AreImmutableAndValidateMappings() {
        byte[] fontData = { 1, 2, 3 };
        var request = new OfficeTextShapingRequest(
            "AB",
            "Example",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en-US");
        fontData[0] = 9;
        byte[] firstSnapshot = request.FontData;
        firstSnapshot[1] = 9;

        Assert.Equal(new byte[] { 1, 2, 3 }, request.FontData);
        Assert.Equal(2048, request.UnitsPerEm);
        Assert.Equal("en-US", request.Language);

        var result = new OfficeTextShapingResult(new[] {
            new OfficeShapedGlyph(12, "A", 0, 1024),
            new OfficeShapedGlyph(13, "B", 1, 1024, 10, -5)
        });
        Assert.Equal(2, result.Glyphs.Count);
        Assert.IsNotType<OfficeShapedGlyph[]>(result.Glyphs);
        Assert.Equal(10, result.Glyphs[1].OffsetX);
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeShapedGlyph(0, "A", 0));
        Assert.Throws<ArgumentException>(() => new OfficeShapedGlyph(1, string.Empty, 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeTextShapingRequest("A", "Example", new byte[] { 1 }, false, 0));
    }
}
