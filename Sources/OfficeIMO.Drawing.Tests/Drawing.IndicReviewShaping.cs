using System.Buffers.Binary;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingIndicReviewShapingTests {
    private static readonly string Assets = Path.Combine(AppContext.BaseDirectory, "TestAssets", "Indic");
    private static readonly byte[] IndicFont = File.ReadAllBytes(Path.Combine(Assets, "IndicReview.ttf"));
    private static readonly byte[] LatinFont = File.ReadAllBytes(Path.Combine(Assets, "LatinSharedMark.ttf"));

    [Theory]
    // akhn changes the following KA before rphf can recognize it as lookahead.
    [InlineData("र्क", new[] { 23, 16 }, new[] { 0, 0 })]
    // The first akhn action changes the virama from base to mark. The second skips it.
    [InlineData("क्ष", new[] { 2, 18, 19 }, new[] { 0, 0, 2 })]
    // Only the word-initial matras select init.
    [InlineData("किकि कि", new[] { 21, 2, 12, 2, 1, 21, 2 }, new[] { 0, 0, 2, 2, 4, 5, 5 })]
    public void ShapesIndicSubstitutionsWithTheFontContext(string source, int[] glyphs, int[] clusters) =>
        AssertShaping(source, IndicFont, glyphs, clusters);

    [Fact]
    public void LeavesCcmpOnlyRaViramaBeforeTheBase() {
        byte[] font = (byte[])IndicFont.Clone();
        int gsub = FindFontTable(font, "GSUB"u8);
        int featureList = gsub + U16(font, gsub + 6);
        int record = Enumerable.Range(0, U16(font, featureList)).Select(index => featureList + 2 + index * 6)
            .Single(offset => font.AsSpan(offset, 4).SequenceEqual("ccmp"u8));
        int feature = featureList + U16(font, record + 4);
        // Select the same direct ligature used by the fixture's chained ccmp
        // rule. It now forms even when the probe sees only RA and virama.
        Assert.Equal((ushort)2, U16(font, feature + 4));
        BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(feature + 4, 2), 0);

        AssertShaping("र्ङ", font, new[] { 17, 3 }, new[] { 0, 2 });
    }

    [Theory]
    // The font attaches nukta but leaves grave unattached after canonical reordering.
    [InlineData("क\u0300\u093C", new[] { 2, 9, 22 }, 0, 0)]
    [InlineData("क\u034F\u0301", new[] { 2, 1, 10 }, -470, 300)]
    [InlineData("क\u20F0", new[] { 2, 14 }, -470, 300)]
    public void RetainsLogicalSourceAndPositionsMarks(string source, int[] glyphs, int x, int y) {
        var result = AssertShaping(source, IndicFont, glyphs, new int[glyphs.Length]);
        Assert.Equal((x, y), (result.Glyphs.Last().OffsetX, result.Glyphs.Last().OffsetY));
    }

    [Theory]
    [InlineData("ब़्त", new[] { 20, 9, 24 }, -500, 200)]
    [InlineData("क्ब़्त", new[] { 25, 18, 9, 24 }, -270, 430)]
    [InlineData("ङ्ब़्त", new[] { 26, 9, 24 }, -270, 430)]
    public void AttachesSkippedNuktaToItsComponentThroughLigatures(string source, int[] glyphs, int x, int y) {
        var result = AssertShaping(source, IndicFont, glyphs, new int[glyphs.Length]);
        var nukta = Assert.Single(result.Glyphs, glyph => glyph.GlyphId == 9);
        Assert.Equal((x, y), (nukta.OffsetX, nukta.OffsetY));
    }

    [Fact]
    public void SharedVedicSignPreservesItsFontAdvanceInDevanagari() {
        string path = Path.Combine(AppContext.BaseDirectory, "TestAssets", "NotoSansDevanagari-Regular.ttf");
        var result = AssertShaping("क\u1CE1क", File.ReadAllBytes(path), new[] { 25, 841, 25 },
            new[] { 0, 0, 2 }, unitsPerEm: 2048);
        Assert.Equal(811, result.Glyphs[1].AdvanceWidth);
    }

    [Fact]
    public void PositionsSharedMarkWithItsLatinBaseWithoutDev2() {
        const string text = "A\u20F0";
        Assert.False(OfficeTextElements.ContainsShapingRequiredScript(text));
        var result = AssertShaping(text, LatinFont, new[] { 1, 2 }, new[] { 0, 0 });
        Assert.Equal((-470, 300), (result.Glyphs[1].OffsetX, result.Glyphs[1].OffsetY));
    }

    [Fact]
    public void AppliesLegacyDevanagariPositioningWhenOnlyGsubUsesDev2() {
        byte[] font = (byte[])IndicFont.Clone();
        int gpos = FindFontTable(font, "GPOS"u8);
        int scriptList = gpos + U16(font, gpos + 4);
        Assert.True(font.AsSpan(scriptList + 2, 4).SequenceEqual("dev2"u8));
        "deva"u8.CopyTo(font.AsSpan(scriptList + 2, 4));

        var result = AssertShaping("कु", font, new[] { 2, 13 }, new[] { 0, 0 });
        Assert.Equal((-470, 300), (result.Glyphs[1].OffsetX, result.Glyphs[1].OffsetY));
    }

    private static int FindFontTable(byte[] font, ReadOnlySpan<byte> tag) {
        for (int index = 0; index < U16(font, 4); index++) {
            int record = 12 + index * 16;
            if (font.AsSpan(record, 4).SequenceEqual(tag))
                return checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(record + 8, 4)));
        }
        throw new InvalidDataException("The font fixture is missing a required OpenType table.");
    }

    private static ushort U16(byte[] font, int offset) =>
        BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(offset, 2));

    private static OfficeTextShapingResult AssertShaping(string source, byte[] font, int[] glyphs, int[] clusters,
        int unitsPerEm = 1000) {
        var result = Assert.IsType<OfficeTextShapingResult>(OfficeManagedTextShapingProvider.Instance.ShapeText(
            new OfficeTextShapingRequest(source, "Indic review fixture", font, false, unitsPerEm, OfficeTextDirection.LeftToRight, null)));
        Assert.Equal(glyphs, result.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal(clusters, Enumerable.Range(0, result.Glyphs.Count).Select(result.GetLogicalClusterStart));
        Assert.Equal(source, string.Concat(result.Glyphs.OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
        return result;
    }
}
