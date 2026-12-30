using System.Text.Json;
using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

// A browser shapes SVG text again, so an embedded subset must still hold every glyph that shaping can reach.
public sealed class DrawingOpenTypeSubsetTests {
    // The references are HarfBuzz shapings of the whole font.
    [Theory]
    [InlineData("Unicode/DevanagariShaping.Sans.json", "NotoSansDevanagari-Regular.ttf")]
    [InlineData("Unicode/DevanagariShaping.Serif.json", "NotoSerifDevanagari-Regular.ttf")]
    [InlineData("Indic/BengaliShaping.json", "Indic/NotoSansBengali-Regular.ttf")]
    [InlineData("Indic/GujaratiShaping.json", "Indic/NotoSansGujarati-Regular.ttf")]
    [InlineData("Indic/GurmukhiShaping.json", "Indic/NotoSansGurmukhi-Regular.ttf")]
    [InlineData("Indic/KannadaShaping.json", "Indic/NotoSansKannada-Regular.ttf")]
    [InlineData("Indic/MalayalamShaping.json", "Indic/NotoSansMalayalam-Regular.ttf")]
    [InlineData("Indic/OriyaShaping.json", "Indic/NotoSansOriya-Regular.ttf")]
    [InlineData("Indic/SinhalaShaping.json", "Indic/NotoSansSinhala-Regular.ttf")]
    [InlineData("Indic/TamilShaping.json", "Indic/NotoSansTamil-Regular.ttf")]
    [InlineData("Indic/TeluguShaping.json", "Indic/NotoSansTelugu-Regular.ttf")]
    [InlineData("KhmerMyanmar/KhmerShaping.json", "KhmerMyanmar/NotoSansKhmer-Regular.ttf")]
    [InlineData("KhmerMyanmar/MyanmarShaping.json", "KhmerMyanmar/NotoSansMyanmar-Regular.ttf")]
    [InlineData("ThaiLao/LaoShaping.json", "ThaiLao/NotoSansLao-Regular.ttf")]
    [InlineData("ThaiLao/ThaiShaping.json", "ThaiLao/NotoSansThai-Regular.ttf")]
    public void SubsetKeepsEveryGlyphOfTheReferenceShaping(string reference, string fontFile) {
        byte[] font = Asset(fontFile);
        var whole = new Outlines(font);
        using JsonDocument json = JsonDocument.Parse(Asset(reference));
        foreach (JsonElement sample in json.RootElement.GetProperty("cases").EnumerateArray()) {
            string text = sample.GetProperty("text").GetString()!;
            byte[] reduced = Subset(font, text);
            Assert.True(reduced.Length < font.Length, text);
            var subset = new Outlines(reduced);
            foreach (JsonElement item in sample.GetProperty("glyphs").EnumerateArray()) {
                int glyph = item.GetProperty("g").GetInt32();
                foreach (int part in whole.WithComponents(glyph)) {
                    // The subset pads each outline to four bytes.
                    Assert.True(subset.Read(part).AsSpan().StartsWith(whole.Read(part)), $"{text}: glyph {part}");
                }
                Assert.Equal(whole.Reader.AdvanceWidth(glyph), subset.Reader.AdvanceWidth(glyph));
            }
        }
    }

    [Theory]
    [InlineData("SourceSansPro-Regular.otf", "Affine office ffi Wąż 1/2 AVATAR")]
    [InlineData("Carlito-Regular.ttf", "Affine office ffi Wąż e\u0301 AVATAR")]
    [InlineData("NotoSansArabic-Regular.ttf", "السلام عليكم لا إله ١٢٣")]
    [InlineData("RobotoFlex.ttf", "The quick brown fox é 0123")]
    [InlineData("bitmap emoji", "\U0001F601\U0001F603")]
    [InlineData("emoji sequence", "\U0001F468\u200D\U0001F469\u200D\U0001F467")]
    [InlineData("color palette", "\U0001F600")]
    [InlineData("color paint", "\U0001F600")]
    public void SubsetDrawsTheSamePixels(string name, string text) {
        byte[] font = name switch {
            "bitmap emoji" => ManagedTextShapingTestAssets.CreateManyGlyphSbixFont(20),
            "emoji sequence" => ManagedTextShapingTestAssets.CreateEmojiSequenceFont(redFirstLigature: true),
            "color palette" => WithSignature(ManagedTextShapingTestAssets.CreateColorFontWithPaletteSize(0x1F600, 40)),
            "color paint" => WithSignature(ManagedTextShapingTestAssets.CreateColrV1CompositeFont(0x1F600, 3)),
            _ => Asset(name)
        };
        byte[] subset = Subset(font, text);

        Assert.True(subset.Length < font.Length);
        byte[] expected = Render(font);
        Assert.Contains(expected, channel => channel != 0);
        Assert.Equal(expected, Render(subset));

        byte[] Render(byte[] data) {
            var drawing = new OfficeDrawing(500, 60);
            drawing.Fonts.Add("Sample", data);
            drawing.AddText(text, 4, 4, 490, 50, new OfficeFontInfo("Sample", 24));
            return OfficeDrawingRasterRenderer.Render(drawing).GetPixels();
        }
    }

    // fsType bit 8 forbids subsetting but still allows embedding.
    [Fact]
    public void FontWhoseLicenceForbidsSubsettingStaysWhole() {
        byte[] font = DrawingFontEmbeddingPermissionsTests.WithFsType(Asset("Carlito-Regular.ttf"), 0x0100);
        var drawing = new OfficeDrawing(200, 40);
        drawing.Fonts.Add("Whole", font);
        drawing.AddText("Office", 2, 2, 190, 30, new OfficeFontInfo("Whole", 12));

        Assert.Same(font, Subset(font, "Office"));
        Assert.Contains(Convert.ToBase64String(font), OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Fact]
    public void DamagedFontStaysWhole() {
        byte[] font = Asset("Carlito-Regular.ttf");
        int loca = Enumerable.Range(0, font[5]).Select(index => 12 + index * 16)
            .First(entry => System.Text.Encoding.ASCII.GetString(font, entry, 4) == "loca");
        font[loca] = (byte)'?';

        Assert.Same(font, Subset(font, "Office"));
    }

    // Viewers also draw or measure characters that the text does not have.
    [Theory]
    [InlineData("abc", "-\u2026x0H")]
    [InlineData("\u00E9", "e")]
    [InlineData("e\u0301", "\u00E9")]
    [InlineData("A\u0328\u0323\u0302", "\u1EA0\u1EAC")]
    public void SubsetKeepsCharactersThatViewersChoose(string text, string chosen) {
        OfficeOpenTypeReader subset = OfficeOpenTypeReader.TryCreate(Subset(Asset("Carlito-Regular.ttf"), text))!;

        Assert.True(subset.HasGlyphs(chosen));
        Assert.False(subset.HasGlyphs("q"));
    }

    // A language system can require a feature that is optional by its tag, here in the second script only.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SubsetKeepsTheGlyphsOfARequiredFeature(bool required) {
        byte[] font = ManagedTextShapingTestAssets.CreateEmojiSequenceFont();
        int gsub = TableOffset(font, "GSUB");
        int latin = gsub + 10 + 14 + 12;
        int feature = latin + 12 + 2;
        Assert.Equal("ccmp", System.Text.Encoding.ASCII.GetString(font, feature, 4));
        Assert.Equal((byte)0xFF, font[latin + 6]);
        System.Text.Encoding.ASCII.GetBytes("smcp").CopyTo(font, feature);
        if (required) font[latin + 6] = font[latin + 7] = 0;
        (string text, int ligature) = ManagedTextShapingTestAssets.EmojiSequenceLigatures[0];

        var subset = new Outlines(Subset(font, text));

        Assert.NotEmpty(new Outlines(font).Read(ligature));
        Assert.Equal(required, subset.Read(ligature).Length > 0);
    }

    // Image format 8 places the bitmaps of other glyphs.
    [Fact]
    public void FontWithCompositeBitmapsStaysWhole() {
        byte[] font = WithSignature(ManagedTextShapingTestAssets.CreateBitmapColorFont(0x1F600, sbix: false));
        Assert.True(Subset(font, "\U0001F600").Length < font.Length);
        int imageFormat = TableOffset(font, "CBLC") + 66;
        Assert.Equal(17, font[imageFormat + 1]);
        font[imageFormat + 1] = 8;

        Assert.Same(font, Subset(font, "\U0001F600"));
    }

    private static int TableOffset(byte[] font, string tag) {
        Assert.True(OfficeOpenTypeReader.TryCreate(font)!.TryGetTable(tag, out int offset, out _));
        return offset;
    }

    private static byte[] Asset(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", name.Replace('/', Path.DirectorySeparatorChar)));

    private static byte[] Subset(byte[] font, string text) {
        var characters = new OfficeFontSubsetText();
        characters.Add(text);
        return OfficeOpenTypeSubsetter.Subset(font, characters);
    }

    // These small fonts use all their glyphs, so a signature gives the subset something to leave out.
    private static byte[] WithSignature(byte[] font) {
        OfficeOpenTypeReader reader = OfficeOpenTypeReader.TryCreate(font)!;
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal) { ["DSIG"] = new byte[1000] };
        foreach (string tag in reader.TableTags) {
            Assert.True(reader.TryGetTable(tag, out int offset, out int length));
            tables[tag] = reader.Slice(offset, length);
        }
        return OfficeTrueTypeFont.WriteFontFile(tables, 0x00010000);
    }

    private sealed class Outlines {
        private readonly uint[] _offsets;
        private readonly int _glyf;

        internal Outlines(byte[] font) {
            Reader = OfficeOpenTypeReader.TryCreate(font)!;
            Assert.True(Reader.TryGetTable("glyf", out _glyf, out _) & Reader.TryGetTable("loca", out int loca, out _) & Reader.TryGetTable("head", out int head, out _));
            _offsets = OfficeTrueTypeGlyphSubset.ReadLoca(font, loca, Reader.GlyphCount, Reader.ReadInt16(head + 50) != 0);
        }

        internal OfficeOpenTypeReader Reader { get; }

        internal byte[] Read(int glyph) => Reader.Slice(_glyf + (int)_offsets[glyph], (int)(_offsets[glyph + 1] - _offsets[glyph]));

        internal IEnumerable<int> WithComponents(int glyph) {
            var glyphs = new HashSet<int> { glyph };
            OfficeTrueTypeGlyphSubset.AddCompositeComponents(Reader.Data, _glyf, _offsets, glyphs);
            return glyphs;
        }
    }
}
