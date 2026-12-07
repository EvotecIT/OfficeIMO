using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingIndicShapingTests {
    private static readonly string Assets = Path.Combine(AppContext.BaseDirectory, "TestAssets", "Indic");
    private static readonly ConcurrentDictionary<string, (byte[] Data, int UnitsPerEm)> Fonts = new();

    public static IEnumerable<object[]> Corpus() {
        foreach (string file in Directory.EnumerateFiles(Assets, "*Shaping.json").OrderBy(name => name, StringComparer.Ordinal)) {
            using JsonDocument corpus = JsonDocument.Parse(File.ReadAllBytes(file));
            JsonElement root = corpus.RootElement;
            string font = Path.GetFileName(root.GetProperty("font").GetString()!)!;
            string language = root.GetProperty("language").GetString()!;
            using SHA256 sha = SHA256.Create();
            Assert.Equal(root.GetProperty("fontSha256").GetString(),
                BitConverter.ToString(sha.ComputeHash(GetFont(font).Data)).Replace("-", string.Empty).ToLowerInvariant());
            foreach (JsonElement row in root.GetProperty("cases").EnumerateArray()) {
                yield return new object[] { font, language, row.GetProperty("category").GetString()!,
                    row.GetProperty("text").GetString()!, row.GetProperty("glyphs").GetRawText() };
            }
        }
    }

    [Theory]
    [MemberData(nameof(Corpus))]
    public void ShapesPinnedFontWithReferenceGlyphsClustersAndPositions(string font, string language, string category,
        string source, string reference) {
        (byte[] data, int units) = GetFont(font);
        OfficeTextShapingResult? result = Shape(source, font, language, data, units);
        Assert.True(result != null, $"Managed shaping declined {category} for {font}: {source}");
        IndicShapingFixture.AssertMatches(reference, result!);
        Assert.Equal(source, string.Concat(result!.Glyphs.Where(glyph => glyph.UnicodeText.Length > 0)
            .OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
        Assert.All(result.Glyphs, glyph => Assert.Equal(glyph.UnicodeText, source.Substring(glyph.TextIndex, glyph.UnicodeText.Length)));
    }

    [Fact]
    public void RejectsAMalformedSelectedIndicPositioningTable() {
        const string font = "NotoSansBengali-Regular.ttf";
        const string source = "শ্রদ্ধা";
        (byte[] data, int units) = GetFont(font);
        byte[] malformed = (byte[])data.Clone();
        int tableCount = BinaryPrimitives.ReadUInt16BigEndian(malformed.AsSpan(4, 2));
        int directory = Enumerable.Range(0, tableCount).Select(index => 12 + index * 16)
            .Single(offset => malformed.AsSpan(offset, 4).SequenceEqual("GPOS"u8));
        int gposOffset = checked((int)BinaryPrimitives.ReadUInt32BigEndian(malformed.AsSpan(directory + 8, 4)));
        BinaryPrimitives.WriteUInt16BigEndian(malformed.AsSpan(gposOffset + 8, 2), ushort.MaxValue);

        Assert.NotNull(Shape(source, font, "bn", data, units));
        Assert.Null(Shape(source, font, "bn", malformed, units));
    }

    [Fact]
    public void RejectsAnOversizedIndicConjunctWithoutReturningPartialGlyphs() {
        const string font = "NotoSansBengali-Regular.ttf";
        (byte[] data, int units) = GetFont(font);
        string oversized = string.Concat(Enumerable.Repeat("ক্", 100)) + "ষ";

        Assert.NotNull(Shape("ক্ষ", font, "bn", data, units));
        Assert.Null(Shape(oversized, font, "bn", data, units));
    }

    private static (byte[] Data, int UnitsPerEm) GetFont(string name) =>
        Fonts.GetOrAdd(name, static font => {
            byte[] data = File.ReadAllBytes(Path.Combine(Assets, font));
            int units = new OfficeFontFaceCollection().Add(font, data).Faces.Single().Program.UnitsPerEm;
            return (data, units);
        });

    private static OfficeTextShapingResult? Shape(string text, string name, string language, byte[] font, int unitsPerEm) =>
        OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
            text, name, font, false, unitsPerEm, OfficeTextDirection.LeftToRight, language));
}

internal static class IndicShapingFixture {
    internal static void AssertMatches(string reference, OfficeTextShapingResult result) {
        using JsonDocument corpus = JsonDocument.Parse(reference);
        var expected = corpus.RootElement.EnumerateArray().Select(glyph => (
            glyph.GetProperty("g").GetInt32(), glyph.GetProperty("cl").GetInt32(),
            glyph.GetProperty("ax").GetInt32(), glyph.GetProperty("ay").GetInt32(),
            glyph.GetProperty("dx").GetInt32(), glyph.GetProperty("dy").GetInt32())).ToArray();
        Assert.Equal(expected, result.Glyphs.Select((glyph, index) => (
            glyph.GlyphId, result.GetLogicalClusterStart(index), glyph.AdvanceWidth.GetValueOrDefault(),
            glyph.AdvanceHeight.GetValueOrDefault(), glyph.OffsetX, glyph.OffsetY)).ToArray());
    }
}
