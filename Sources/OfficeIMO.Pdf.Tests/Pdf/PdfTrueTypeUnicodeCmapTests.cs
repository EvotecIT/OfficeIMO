using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTrueTypeUnicodeCmapTests {
    [Fact]
    public void APlainGlyphNameComesBeforeALargeSignOfTheSameCharacter() {
        // A post table of version 2: glyph 1 has a name of its own, and glyph 2 is the parenthesis of the standard order.
        byte[] post = new byte[34].Concat(new byte[] { 0, 0, 1, 2, 0, 11, 12 }).Concat(System.Text.Encoding.ASCII.GetBytes("parenleftbig")).ToArray();
        post[1] = 2;
        post[33] = 3;
        var tables = new System.Collections.Generic.List<(string Tag, int Offset, int Length)> { ("post", 0, post.Length) };

        Assert.Equal(2, PdfTrueTypeUnicodeCmap.ReadPostGlyphs(post, tables, 3)['(']);
        Assert.Equal(1, PdfTrueTypeUnicodeCmap.ReadPostGlyphs(post, tables, 2)['(']);
    }

    [Fact]
    public void LongBaseFontKeepsEmbeddedFaceDigestWithinParserLimit() {
        byte[] source = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 'B');
        var font = new PdfFontResource("F1", new string('F', 300), "WinAnsiEncoding", false,
            embeddedTrueTypeFont: source);

        string family = Assert.IsType<string>(font.DrawingFontFamily);
        Assert.Equal(256, family.Length);
        string[] parts = family.Split('-');
        Assert.Equal(24, parts[parts.Length - 1].Length);
        Assert.Single(OfficeIMO.Drawing.OfficeFontFamilyParser.Parse(family));
    }

    [Fact]
    public void LargeSparseMapKeepsEveryGlyphInOneFormat12Subtable() {
        var mappings = new SortedList<int, int>();
        for (int index = 0; index < 9000; index++) mappings.Add(0x1000 + index * 2, index % 2 + 1);

        byte[] cmap = OfficeOpenTypeCmap.BuildUnicodeCmap(mappings);

        Assert.Equal(1, ReadUInt16(cmap, 2));
        Assert.Equal(3, ReadUInt16(cmap, 4));
        Assert.Equal(10, ReadUInt16(cmap, 6));
        int subtable = checked((int)ReadUInt32(cmap, 8));
        Assert.Equal(12, ReadUInt16(cmap, subtable));
        Assert.Equal(9000U, ReadUInt32(cmap, subtable + 12));
        int lastGroup = subtable + 16 + 8999 * 12;
        Assert.Equal((uint)(0x1000 + 8999 * 2), ReadUInt32(cmap, lastGroup));
        Assert.Equal(2U, ReadUInt32(cmap, lastGroup + 8));

        byte[] source = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 'B');
        var drawing = new PdfDrawingFontProgram(source, new SortedList<int, int> { ['A'] = 1 },
            _ => 1, _ => false);
        byte[] rebuilt = Assert.IsType<byte[]>(PdfTrueTypeUnicodeCmap.TryAddMappings(drawing, mappings));
        Assert.True(OfficeIMO.Drawing.OfficeTrueTypeFont.LoadOrNull(rebuilt)?.HasGlyphs(
            char.ConvertFromUtf32(0x1000 + 8999 * 2)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnicodeOnlySimpleFontUsesEncodingDifferenceForItsPaintedGlyph(bool format4) {
        byte[] source = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 'B');
        if (format4) {
            var original = new PdfDrawingFontProgram(source, new SortedList<int, int> { ['A'] = 1 },
                _ => 1, _ => false);
            source = Assert.IsType<byte[]>(PdfTrueTypeUnicodeCmap.TryAddMappings(original,
                new Dictionary<int, int> { ['B'] = 2 }));
        }
        Assert.True(ToUnicodeCMap.TryParse(Encoding.ASCII.GetBytes(
            "begincmap\n1 beginbfchar\n<41> <0051>\nendbfchar\nendcmap"), out ToUnicodeCMap? cmap));
        var font = new PdfFontResource("F1", "Subset", "WinAnsiEncoding", true, cmap,
            new Dictionary<int, string> { [65] = "B" }, fontSubtype: "TrueType",
            embeddedProgramSubtype: "TrueType", fontDescriptorFlags: 32);

        PdfDrawingFontProgram drawing = Assert.IsType<PdfDrawingFontProgram>(
            PdfTrueTypeUnicodeCmap.TryCreate(font, source, null));

        Assert.Equal(2, drawing.GlyphForCode(65));
        Assert.Equal(2, drawing.UnicodeGlyphs['Q']);
        Assert.Equal(2, drawing.UnicodeGlyphs['B']);
        Assert.True(OfficeIMO.Drawing.OfficeTrueTypeFont.LoadOrNull(drawing.Program)?.HasGlyphs("Q"));
    }

    [Theory]
    [InlineData("fi", 1)]
    [InlineData("fl", 2)]
    public void LigatureDifferenceLooksUpPaintedGlyphWithoutChangingLogicalCluster(string name, int glyph) {
        byte[] source = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('\uFB01', '\uFB02');
        var font = new PdfFontResource("F1", "LigatureSubset", "WinAnsiEncoding", false,
            differences: new Dictionary<int, string> { [65] = name }, fontSubtype: "TrueType",
            embeddedProgramSubtype: "TrueType", fontDescriptorFlags: 32);

        PdfDrawingFontProgram drawing = Assert.IsType<PdfDrawingFontProgram>(
            PdfTrueTypeUnicodeCmap.TryCreate(font, source, null));

        Assert.Equal(glyph, drawing.GlyphForCode(65));
        Assert.Equal(name, ResourceResolver.CreateSimpleEncodingDecoder(font)(65));
    }

    [Fact]
    public void GlyfOpenTypeContainerUsesSimpleFontCodeMapping() {
        byte[] source = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 'B');
        var font = new PdfFontResource("F1", "Subset", "WinAnsiEncoding", false,
            differences: new Dictionary<int, string> { [65] = "B" }, fontSubtype: "TrueType",
            embeddedProgramSubtype: "OpenType", fontDescriptorFlags: 32);

        PdfDrawingFontProgram drawing = Assert.IsType<PdfDrawingFontProgram>(
            PdfTrueTypeUnicodeCmap.TryCreate(font, source, null));

        Assert.Equal(2, drawing.GlyphForCode(65));
    }

    [Fact]
    public void LargeBmpMapUsesFullUnicodeSubtableWithoutTruncatingLength() {
        var mappings = new SortedList<int, int>();
        for (int scalar = 0x20; scalar < 0x20 + 9000; scalar++) mappings.Add(scalar, scalar - 0x1f);

        byte[] cmap = OfficeOpenTypeCmap.BuildUnicodeCmap(mappings);

        Assert.Equal(1, ReadUInt16(cmap, 2));
        Assert.Equal(3, ReadUInt16(cmap, 4));
        Assert.Equal(10, ReadUInt16(cmap, 6));
        int subtable = checked((int)ReadUInt32(cmap, 8));
        Assert.Equal(12, ReadUInt16(cmap, subtable));
        Assert.Equal((uint)(cmap.Length - subtable), ReadUInt32(cmap, subtable + 4));
        // Consecutive code points with consecutive glyph IDs form one format-12 group.
        Assert.Equal(1U, ReadUInt32(cmap, subtable + 12));
        Assert.Equal(0x20U, ReadUInt32(cmap, subtable + 16));
        Assert.Equal((uint)(0x20 + mappings.Count - 1), ReadUInt32(cmap, subtable + 20));
        Assert.Equal(1U, ReadUInt32(cmap, subtable + 24));
    }

    private static ushort ReadUInt16(byte[] data, int offset) => (ushort)((data[offset] << 8) | data[offset + 1]);
    private static uint ReadUInt32(byte[] data, int offset) =>
        ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16) | ((uint)data[offset + 2] << 8) | data[offset + 3];
}
