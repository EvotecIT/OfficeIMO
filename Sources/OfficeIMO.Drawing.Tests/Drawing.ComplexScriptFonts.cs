using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed class DrawingComplexScriptFontTests {
    [Theory]
    [InlineData("1\u20E3")]
    [InlineData("1\uFE0F\u20E3")]
    public void AnUnanchoredKeycapSurroundsItsDigitAndPushesNeighborsAside(string keycap) {
        // The font has no anchors and doesn't list the emoji variation sequence.
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true, '1', 0x20E3);
        // Every glyph advances 100 units, less than the 400 units its outline is wide.
        data[FindTable(data, "hmtx")] = 0;
        data[FindTable(data, "hmtx") + 1] = 100;
        var fonts = new OfficeFontFaceCollection().Add("Keys", data);
        Assert.Equal(keycap, Assert.Single(fonts.PlanFallbackRuns(keycap, "Keys", OfficeFontStyle.Regular)).Text);
        Assert.True(fonts.TryResolveFaceForText(keycap, "Keys", OfficeFontStyle.Regular, out _));

        OfficeTextShapingResult? result = OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
            keycap, "Keys", data, false, 1000, OfficeTextDirection.LeftToRight));

        Assert.NotNull(result);
        Assert.NotNull(OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
            "\u20E3", "Keys", data, false, 1000, OfficeTextDirection.LeftToRight, featureSettings: OfficeTextFeatureSettings.Default.With("mark", 0))));
        var program = OfficeTrueTypeFont.LoadOrNull(data)!;
        // Both glyphs of this font have the same box, so the centered outlines coincide.
        List<List<OfficePoint>> outlines = new OfficePreparedTextShaping(program, keycap, result)
            .GetContours(0D, 0D, 1000D, 1000, CancellationToken.None);
        Assert.Equal(2, outlines.Count);
        Assert.Equal(outlines[0].Min(point => point.X), outlines[1].Min(point => point.X), 6);
        Assert.Equal(outlines[0].Max(point => point.X), outlines[1].Max(point => point.X), 6);
        Assert.True(outlines[0].Min(point => point.X) >= 0D);
        Assert.True(((IOfficeFontProgram)program).MeasureShapedText(keycap, result, 1000D) >= outlines[0].Max(point => point.X));
    }

    [Fact]
    public void AFaceNamedBoldIsBoldWhenItsWeightSaysRegular() {
        byte[] data = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "KhmerMyanmar", "NotoSansKhmer-Regular.ttf"));
        Assert.Equal(400, OfficeTrueTypeFont.LoadOrNull(data)!.FaceDescriptor.Weight);
        RenameSubfamily(data, "Bold");
        Assert.Equal(700, OfficeTrueTypeFont.LoadOrNull(data)!.FaceDescriptor.Weight);
    }

    [Fact]
    public void SynthesizedBoldAndItalicKeepTheShapedGlyphs() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithAdvance(500, 'A');
        var program = OfficeTrueTypeFont.LoadOrNull(data)!;
        OfficePreparedTextShaping Prepare() => new(program, "AA", new OfficeTextShapingResult(new[] {
            new OfficeShapedGlyph(1, "A", 0), new OfficeShapedGlyph(1, "A", 1) }));
        List<List<OfficePoint>> plain = Prepare().GetStyledContours(0D, 24D, 1000, CancellationToken.None);
        OfficePreparedTextShaping styled = Prepare().WithSynthesizedStyle(OfficeFontStyle.Bold | OfficeFontStyle.Italic, OfficeFontStyle.Regular);
        Assert.True(styled.TrySlice(1, 1, out OfficePreparedTextShaping? slice));

        Assert.Equal(plain.Count * 2, styled.GetStyledContours(0D, 24D, 1000, CancellationToken.None).Count);
        Assert.Equal(OfficeFontStyle.Bold | OfficeFontStyle.Italic, slice!.SynthesizedStyle);
        Assert.Equal(OfficeFontStyle.Italic, Prepare().WithSynthesizedStyle(OfficeFontStyle.Bold | OfficeFontStyle.Italic, OfficeFontStyle.Bold).SynthesizedStyle);
    }

    private static int FindTable(byte[] data, string tag) {
        int directory = Enumerable.Range(0, (data[4] << 8) | data[5]).Select(index => 12 + index * 16)
            .Single(offset => System.Text.Encoding.ASCII.GetString(data, offset, 4) == tag);
        return (data[directory + 8] << 24) | (data[directory + 9] << 16) | (data[directory + 10] << 8) | data[directory + 11];
    }

    private static void RenameSubfamily(byte[] data, string value) {
        int Read(int offset) => (data[offset] << 8) | data[offset + 1];
        int table = FindTable(data, "name"), storage = table + Read(table + 4);
        for (int index = 0; index < Read(table + 2); index++) {
            int record = table + 6 + index * 12;
            if (Read(record + 6) != 2) continue;
            System.Text.Encoding encoding = Read(record) == 1 ? System.Text.Encoding.ASCII : System.Text.Encoding.BigEndianUnicode;
            byte[] name = encoding.GetBytes(value);
            Buffer.BlockCopy(name, 0, data, storage + Read(record + 10), name.Length);
            data[record + 8] = 0;
            data[record + 9] = (byte)name.Length;
        }
    }
}
