using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void CompositeGlyphTurnsItsPartTheWayTheFontSays() {
        // Glyph 0 is the triangle (0,0) (40,0) (40,10). Glyph 1 turns it a quarter counter-clockwise: x becomes y, y becomes -x.
        var glyphs = new byte[44];
        WriteUInt16(glyphs, 0, 1);
        WriteUInt16(glyphs, 10, 2);
        new byte[] { 0x31, 0x33, 0x35, 40, 10 }.CopyTo(glyphs, 14);
        WriteUInt16(glyphs, 20, 0xFFFF);
        WriteUInt16(glyphs, 30, 0x0082); // Offsets, and a two-by-two matrix.
        WriteUInt16(glyphs, 38, 0x4000);
        WriteUInt16(glyphs, 40, 0xC000);
        var loca = new byte[6];
        WriteUInt16(loca, 2, 10);
        WriteUInt16(loca, 4, 22);
        byte[] data = CreateMinimalTrueTypeFont(CreateFormat4Cmap(1, useRangeOffset: false), glyphs, loca);
        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(data));

        IReadOnlyList<OfficePoint> outline = Assert.Single(font.GetTextContours("A", 0, 0, 1000));

        // On a page, up is toward smaller y.
        double baseline = outline.Max(point => point.Y);
        Assert.Contains(outline, point => Math.Abs(point.X) < 0.01 && Math.Abs(point.Y - baseline) < 0.01);
        Assert.Contains(outline, point => Math.Abs(point.X) < 0.01 && Math.Abs(point.Y - baseline + 40) < 0.01);
        Assert.Contains(outline, point => Math.Abs(point.X + 10) < 0.01 && Math.Abs(point.Y - baseline + 40) < 0.01);
    }
}
