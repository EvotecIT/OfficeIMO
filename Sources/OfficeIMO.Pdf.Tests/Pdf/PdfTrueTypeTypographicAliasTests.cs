using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>
/// Fonts often lack the non-breaking hyphen and the narrow and figure spaces. Text that uses them
/// draws with the glyph of the character they stand in for instead of failing font coverage.
/// </summary>
public sealed class PdfTrueTypeTypographicAliasTests {
    [Theory]
    [InlineData(0x2011, 0x002D)]
    [InlineData(0x2010, 0x002D)]
    [InlineData(0x00A0, 0x0020)]
    [InlineData(0x202F, 0x0020)]
    [InlineData(0x2007, 0x0020)]
    public void MissingTypographicCharacterUsesItsStandInGlyph(int missing, int standIn) {
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(new[] { (int)'a', 0x002D, 0x0020 }));

        Assert.True(font.TryGetGlyphId(standIn, out int expected));
        Assert.True(font.TryGetGlyphId(missing, out int glyph));
        Assert.Equal(expected, glyph);
    }

    [Fact]
    public void NonBreakingHyphenPrefersTheFontsHyphenOverHyphenMinus() {
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(new[] { (int)'a', 0x002D, 0x2010 }));

        Assert.True(font.TryGetGlyphId(0x2010, out int hyphen));
        Assert.True(font.TryGetGlyphId(0x2011, out int glyph));
        Assert.Equal(hyphen, glyph);
    }

    [Fact]
    public void FontsOwnGlyphIsKeptForATypographicCharacter() {
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(new[] { (int)'a', 0x002D, 0x2011 }));

        Assert.True(font.TryGetGlyphId(0x002D, out int hyphenMinus));
        Assert.True(font.TryGetGlyphId(0x2011, out int glyph));
        Assert.NotEqual(hyphenMinus, glyph);
    }

    [Fact]
    public void CharacterWithoutStandInStaysMissing() {
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(new[] { (int)'a', 0x0020 }));

        Assert.False(font.TryGetGlyphId(0x2011, out _));
    }
}
