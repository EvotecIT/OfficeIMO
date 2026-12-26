using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void CompositeOutlineWithEmptyLeavesConsumesVisitBudget() {
        const int levels = 9;
        const int componentsPerLevel = 32;
        const int glyphLength = 10 + componentsPerLevel * 6;
        var glyf = new byte[levels * glyphLength];
        var loca = new byte[(levels + 2) * 2];

        for (int glyph = 1; glyph <= levels; glyph++) {
            int offset = (glyph - 1) * glyphLength;
            WriteUInt16(loca, glyph * 2, offset / 2);
            WriteUInt16(glyf, offset, -1);
            for (int component = 0; component < componentsPerLevel; component++) {
                int record = offset + 10 + component * 6;
                WriteUInt16(glyf, record, component == componentsPerLevel - 1 ? 0x02 : 0x22);
                WriteUInt16(glyf, record + 2, glyph - 1);
            }
        }
        WriteUInt16(loca, (levels + 1) * 2, glyf.Length / 2);
        byte[] data = CreateMinimalTrueTypeFont(CreateFormat4Cmap(levels, useRangeOffset: false),
            glyf, loca, glyphCount: (ushort)(levels + 1));
        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(data));
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(10));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            font.GetTextContoursBounded("A", 0, 0, 12, 65536, cancellation.Token));

        Assert.Equal(OfficeFontOutlineLimit.Name, exception.LimitName);
    }

    [Fact]
    public void RepeatedDamagedComponentListConsumesVisitBudget() {
        // Glyph 1 names glyph 2 many times. The list of glyph 2 ends in the middle of a component, so it never draws.
        const int references = 8000;
        const int listed = 8000;
        const int outerLength = 10 + references * 6;
        var glyf = new byte[outerLength + 10 + listed * 6 + 2];
        var loca = new byte[4 * 2];
        WriteUInt16(loca, 4, outerLength / 2);
        WriteUInt16(loca, 6, glyf.Length / 2);
        WriteUInt16(glyf, 0, -1);
        WriteUInt16(glyf, outerLength, -1);
        for (int index = 0; index < references; index++) {
            WriteUInt16(glyf, 10 + index * 6, index == references - 1 ? 0x02 : 0x22);
            WriteUInt16(glyf, 12 + index * 6, 2);
        }
        for (int index = 0; index < listed; index++) WriteUInt16(glyf, outerLength + 10 + index * 6, 0x22);
        // Scale and two-by-two transform together: a conflicting component that ends the list as damaged.
        WriteUInt16(glyf, glyf.Length - 2, 0x88);
        byte[] data = CreateMinimalTrueTypeFont(CreateFormat4Cmap(1, useRangeOffset: false), glyf, loca, glyphCount: 3);
        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(data));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            font.GetTextContoursBounded("A", 0, 0, 12, 65536, CancellationToken.None));

        Assert.Equal(OfficeFontOutlineLimit.Name, exception.LimitName);
    }
}
