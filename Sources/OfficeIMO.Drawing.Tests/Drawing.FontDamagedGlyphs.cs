using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void TrueTypeGlyphWithContourEndsOutOfOrderHasNoOutline() {
        // Glyph 1: two contours whose end points (5, then 2) go backwards, then three on-curve points at the origin.
        var glyph = new byte[20];
        WriteUInt16(glyph, 0, 2);
        WriteUInt16(glyph, 10, 5);
        WriteUInt16(glyph, 12, 2);
        glyph[16] = glyph[17] = glyph[18] = 0x31;
        var loca = new byte[6];
        WriteUInt16(loca, 4, glyph.Length / 2);
        byte[] data = CreateMinimalTrueTypeFont(CreateFormat4Cmap(1, useRangeOffset: false), glyph, loca);

        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(data));

        Assert.Empty(font.GetTextContours("A", 0, 0, 12));
    }
}
