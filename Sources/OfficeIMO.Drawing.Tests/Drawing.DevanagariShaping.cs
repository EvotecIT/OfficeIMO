using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingDevanagariShapingTests {
    private static readonly string Assets = Path.Combine(AppContext.BaseDirectory, "TestAssets");
    private const string Sans = "NotoSansDevanagari-Regular.ttf";
    private const string Serif = "NotoSerifDevanagari-Regular.ttf";
    private static readonly byte[] SansFont = File.ReadAllBytes(Path.Combine(Assets, Sans));
    private static readonly byte[] SerifFont = File.ReadAllBytes(Path.Combine(Assets, Serif));
    private const int SansUnitsPerEm = 2048;

    public static IEnumerable<object[]> Corpus() {
        foreach (string corpusName in new[] { "DevanagariShaping.json", "DevanagariShaping.Sans.json", "DevanagariShaping.Serif.json" }) {
            using JsonDocument corpus = JsonDocument.Parse(File.ReadAllBytes(Path.Combine(Assets, "Unicode", corpusName)));
            JsonElement root = corpus.RootElement;
            string font = Path.GetFileName(root.GetProperty("font").GetString()!)!;
            int unitsPerEm = root.TryGetProperty("unitsPerEm", out JsonElement units) ? units.GetInt32() : SansUnitsPerEm;
            using SHA256 sha = SHA256.Create();
            Assert.Equal(root.GetProperty("fontSha256").GetString(),
                BitConverter.ToString(sha.ComputeHash(GetFont(font))).Replace("-", string.Empty).ToLowerInvariant());
            foreach (JsonElement row in root.GetProperty("cases").EnumerateArray()) {
                yield return new object[] { font, unitsPerEm, row.GetProperty("category").GetString()!,
                    row.GetProperty("text").GetString()!, row.GetProperty("glyphs").GetRawText() };
            }
        }
    }

    [Theory]
    [MemberData(nameof(Corpus))]
    public void ShapesPinnedFontWithReferenceGlyphsClustersAndPositions(string font, int unitsPerEm, string category, string source, string reference) {
        using JsonDocument corpus = JsonDocument.Parse(reference);
        var expected = corpus.RootElement.EnumerateArray().Select(glyph => (
            glyph.GetProperty("g").GetInt32(), glyph.GetProperty("cl").GetInt32(),
            glyph.GetProperty("ax").GetInt32(), glyph.GetProperty("ay").GetInt32(),
            glyph.GetProperty("dx").GetInt32(), glyph.GetProperty("dy").GetInt32())).ToArray();

        OfficeTextShapingResult? result = Shape(source, GetFont(font), unitsPerEm);

        Assert.True(result != null, $"Managed shaping declined {category}: {source}");
        Assert.Equal(expected, result!.Glyphs.Select((glyph, index) => (
            glyph.GlyphId, result.GetLogicalClusterStart(index), glyph.AdvanceWidth.GetValueOrDefault(),
            glyph.AdvanceHeight.GetValueOrDefault(), glyph.OffsetX, glyph.OffsetY)).ToArray());
        Assert.Equal(source, string.Concat(result.Glyphs.Where(glyph => glyph.UnicodeText.Length > 0)
            .OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
        Assert.All(result.Glyphs, glyph => Assert.Equal(glyph.UnicodeText, source.Substring(glyph.TextIndex, glyph.UnicodeText.Length)));
    }

    [Fact]
    public void RejectsDevanagariWhenSelectedSubstitutionTableIsMalformed() {
        byte[] malformed = (byte[])SansFont.Clone();
        int tableCount = BinaryPrimitives.ReadUInt16BigEndian(malformed.AsSpan(4, 2));
        int directory = Enumerable.Range(0, tableCount).Select(index => 12 + index * 16)
            .Single(offset => malformed.AsSpan(offset, 4).SequenceEqual("GSUB"u8));
        int gsubOffset = checked((int)BinaryPrimitives.ReadUInt32BigEndian(malformed.AsSpan(directory + 8, 4)));
        BinaryPrimitives.WriteUInt16BigEndian(malformed.AsSpan(gsubOffset + 4, 2), ushort.MaxValue);

        Assert.NotNull(Shape("र्क्षि", SansFont));
        Assert.Null(Shape("र्क्षि", malformed));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeclinesAnUnsupportedSelectedDevanagariPositioningFeature(bool required) {
        const string text = "कु";
        byte[] malformed = (byte[])SansFont.Clone();
        int count = U16(malformed, 4);
        int directory = Enumerable.Range(0, count).Select(index => 12 + index * 16)
            .Single(offset => malformed.AsSpan(offset, 4).SequenceEqual("GPOS"u8));
        int gpos = checked((int)BinaryPrimitives.ReadUInt32BigEndian(malformed.AsSpan(directory + 8, 4)));
        int scriptList = gpos + U16(malformed, gpos + 4);
        int featureList = gpos + U16(malformed, gpos + 6);
        int scriptRecord = Enumerable.Range(0, U16(malformed, scriptList)).Select(index => scriptList + 2 + index * 6)
            .Single(offset => malformed.AsSpan(offset, 4).SequenceEqual("dev2"u8));
        int script = scriptList + U16(malformed, scriptRecord + 4);
        int language = script + U16(malformed, script);
        ushort featureIndex = U16(malformed, language + 6);
        "zzzz"u8.CopyTo(malformed.AsSpan(featureList + 2 + featureIndex * 6, 4));
        if (required) BinaryPrimitives.WriteUInt16BigEndian(malformed.AsSpan(language + 2, 2), featureIndex);
        OfficeTextFeatureSettings settings = required ? OfficeTextFeatureSettings.Default : OfficeTextFeatureSettings.Default.With("zzzz", 1);

        Assert.NotNull(Shape(text, SansFont));
        Assert.Null(OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
            text, Sans, malformed, false, SansUnitsPerEm, OfficeTextDirection.LeftToRight, null, settings)));
    }

    private static ushort U16(byte[] data, int offset) =>
        BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset, 2));

    [Fact]
    public void RejectsPathologicalConjunctWithoutPublishingPartialShaping() {
        string oversized = string.Concat(Enumerable.Repeat("क्", 100)) + "ष";

        Assert.NotNull(Shape("क्ष", SansFont));
        Assert.Null(Shape(oversized, SansFont));
    }

    private static byte[] GetFont(string name) => name switch {
        Sans => SansFont,
        Serif => SerifFont,
        _ => throw new InvalidDataException("Unknown Devanagari shaping fixture.")
    };

    private static OfficeTextShapingResult? Shape(string text, byte[] font, int unitsPerEm = SansUnitsPerEm) =>
        OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
            text, "Noto Sans Devanagari", font, false, unitsPerEm, OfficeTextDirection.LeftToRight, "hi"));
}
