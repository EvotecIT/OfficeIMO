using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingKhmerMyanmarShapingTests {
    private static readonly string Assets = Path.Combine(AppContext.BaseDirectory, "TestAssets", "KhmerMyanmar");
    private static readonly ConcurrentDictionary<string, (byte[] Data, int Units)> Fonts = new();

    public static IEnumerable<object[]> Corpus() {
        foreach ((string script, string language) in new[] { ("Khmer", "km"), ("Myanmar", "my") }) {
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

    [Theory]
    [InlineData("Khmer", "km", "\u1780\u200C\u17D2\u179A")]
    [InlineData("Myanmar", "my", "\u1000\u103A\u200C\u1037")]
    public void DeclinesNonJoinerSequencesInsteadOfReorderingAcrossTheBoundary(string script, string language, string source) {
        string font = "NotoSans" + script + "-Regular.ttf";
        (byte[] data, int units) = GetFont(font);
        Assert.Null(Shape(source, font, language, data, units));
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
    [InlineData("Khmer", "km", "ស្រឡាញ់")]
    [InlineData("Myanmar", "my", "မင်္ဂလာပါ")]
    public void RejectsMalformedSelectedSubstitutionLookups(string script, string language, string source) {
        string font = "NotoSans" + script + "-Regular.ttf";
        (byte[] data, int units) = GetFont(font);
        byte[] malformed = (byte[])data.Clone();
        int tableCount = BinaryPrimitives.ReadUInt16BigEndian(malformed.AsSpan(4, 2));
        int directory = Enumerable.Range(0, tableCount).Select(index => 12 + index * 16)
            .Single(offset => malformed.AsSpan(offset, 4).SequenceEqual("GSUB"u8));
        int gsubOffset = checked((int)BinaryPrimitives.ReadUInt32BigEndian(malformed.AsSpan(directory + 8, 4)));
        BinaryPrimitives.WriteUInt16BigEndian(malformed.AsSpan(gsubOffset + 8, 2), ushort.MaxValue);
        Assert.NotNull(Shape(source, font, language, data, units));
        Assert.Null(Shape(source, font, language, malformed, units));
    }

    [Theory]
    [InlineData("Khmer", "km", "កា")]
    [InlineData("Myanmar", "my", "ကု")]
    public void RejectsOversizedSyllablesWithoutReturningPartialGlyphs(string script, string language, string cluster) {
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
