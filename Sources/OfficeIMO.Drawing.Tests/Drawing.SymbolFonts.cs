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

    private static byte[] CreateSymbolCmap() {
        byte[] cmap = CreateFormat4Cmap(1, useRangeOffset: false);
        WriteUInt16(cmap, 6, 0);
        WriteUInt16(cmap, 26, 0xF041);
        WriteUInt16(cmap, 32, 0xF041);
        WriteUInt16(cmap, 36, unchecked((ushort)(1 - 0xF041)));
        return cmap;
    }
}
