using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void SymbolCharacterMapFindsGlyphsByCodeAndByPrivateUseCharacter() {
        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(CreateMinimalTrueTypeFont(CreateSymbolCmap())));

        Assert.True(font.HasGlyphs("A"));
        Assert.True(font.HasGlyphs("\uF041"));
        Assert.False(font.HasGlyphs("B"));
        Assert.False(font.HasGlyphs("\u0141"));
    }

    [Fact]
    public void SymbolCharacterMapKeepsTheNonBreakingSpaceASpace() {
        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(CreateMinimalTrueTypeFont(CreateSymbolCmap(0xF0A0))));

        Assert.True(font.HasGlyphs("\uF0A0"));
        Assert.False(font.HasGlyphs("\u00A0"));
    }

    private static byte[] CreateSymbolCmap(int character = 0xF041) {
        byte[] cmap = CreateFormat4Cmap(1, useRangeOffset: false);
        WriteUInt16(cmap, 6, 0);
        WriteUInt16(cmap, 26, (ushort)character);
        WriteUInt16(cmap, 32, (ushort)character);
        WriteUInt16(cmap, 36, unchecked((ushort)(1 - character)));
        return cmap;
    }
}
