using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingThaiLaoShapingTests {
    private static readonly string Assets = Path.Combine(AppContext.BaseDirectory, "TestAssets", "ThaiLao");
    private static readonly ConcurrentDictionary<string, (byte[] Data, int Units)> Fonts = new();

    public static IEnumerable<object[]> Corpus() {
        foreach ((string script, string language) in new[] { ("Thai", "th"), ("Lao", "lo") }) {
            using JsonDocument corpus = JsonDocument.Parse(File.ReadAllBytes(Path.Combine(Assets, script + "Shaping.json")));
            JsonElement root = corpus.RootElement;
            string font = root.GetProperty("font").GetString()!;
            using SHA256 sha = SHA256.Create();
            Assert.Equal(root.GetProperty("fontSha256").GetString(),
                BitConverter.ToString(sha.ComputeHash(GetFont(font).Data)).Replace("-", string.Empty).ToLowerInvariant());
            foreach (JsonElement row in root.GetProperty("cases").EnumerateArray())
                yield return new object[] { font, language, row.GetProperty("text").GetString()!, row.GetProperty("glyphs").GetRawText() };
        }
    }

    [Fact]
    public void ManagedShapingRejectsAnInvalidGlyphFromASelectedContextualReplacement() {
        const string font = "NotoSansThai-Regular.ttf";
        const string source = "น้ำ";
        (byte[] data, int units) = GetFont(font);
        byte[] malformed = (byte[])data.Clone();
        const int ccmpContextReplacement = 3516;
        Assert.Equal(49, BinaryPrimitives.ReadUInt16BigEndian(malformed.AsSpan(ccmpContextReplacement, 2)));
        BinaryPrimitives.WriteUInt16BigEndian(malformed.AsSpan(ccmpContextReplacement, 2), 140);
        Assert.NotNull(Shape(source, font, "th", data, units));
        Assert.Null(Shape(source, font, "th", malformed, units));
    }

    [Theory]
    [MemberData(nameof(Corpus))]
    public void ShapesPinnedFontWithReferenceGlyphsClustersAndPositions(string font, string language, string source, string reference) {
        (byte[] data, int units) = GetFont(font);
        OfficeTextShapingResult? result = Shape(source, font, language, data, units);
        Assert.NotNull(result);
        IndicShapingFixture.AssertMatches(reference, result!);
        Assert.Equal(source, string.Concat(result!.Glyphs.Where(glyph => glyph.UnicodeText.Length > 0)
            .OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
        Assert.All(result.Glyphs, glyph => Assert.Equal(glyph.UnicodeText, source.Substring(glyph.TextIndex, glyph.UnicodeText.Length)));
    }

    [Theory]
    [InlineData("Thai", "th", "น้ำ")]
    [InlineData("Lao", "lo", "ນ້ຳ")]
    public void ManagedShapingRejectsMalformedSelectedLookups(string script, string language, string source) {
        string font = "NotoSans" + script + "-Regular.ttf";
        (byte[] data, int units) = GetFont(font);
        byte[] malformed = (byte[])data.Clone();
        int tableCount = BinaryPrimitives.ReadUInt16BigEndian(malformed.AsSpan(4, 2));
        int directory = Enumerable.Range(0, tableCount).Select(index => 12 + index * 16)
            .Single(offset => malformed.AsSpan(offset, 4).SequenceEqual("GPOS"u8));
        int gposOffset = checked((int)BinaryPrimitives.ReadUInt32BigEndian(malformed.AsSpan(directory + 8, 4)));
        BinaryPrimitives.WriteUInt16BigEndian(malformed.AsSpan(gposOffset + 8, 2), ushort.MaxValue);
        Assert.NotNull(Shape(source, font, language, data, units));
        Assert.Null(Shape(source, font, language, malformed, units));
    }

    [Theory]
    [InlineData("Thai", "th", "ก้")]
    [InlineData("Lao", "lo", "ກ້")]
    public void ManagedShapingRejectsOversizedMarkClusters(string script, string language, string cluster) {
        string font = "NotoSans" + script + "-Regular.ttf";
        (byte[] data, int units) = GetFont(font);
        Assert.NotNull(Shape(cluster, font, language, data, units));
        Assert.Null(Shape(cluster + new string(cluster[1], 256), font, language, data, units));
    }

    private static (byte[] Data, int Units) GetFont(string name) =>
        Fonts.GetOrAdd(name, static font => {
            byte[] data = File.ReadAllBytes(Path.Combine(Assets, font));
            int units = new OfficeFontFaceCollection().Add(font, data).Faces.Single().Program.UnitsPerEm;
            return (data, units);
        });

    private static OfficeTextShapingResult? Shape(string text, string name, string language, byte[] font, int unitsPerEm) =>
        OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
            text, name, font, false, unitsPerEm, OfficeTextDirection.LeftToRight, language));
}
