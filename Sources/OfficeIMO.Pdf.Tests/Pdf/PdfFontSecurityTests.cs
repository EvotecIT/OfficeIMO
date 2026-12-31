using System.IO.Compression;
using System.Reflection;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfFontSecurityTests {
    [Fact]
    public void NamedFontRegistrationRejectsUnboundedDistinctFamilies() {
        var options = new PdfCreateOptions();
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                "SecurityFont" + index.ToString(), new byte[] { 1 }));
        }

        Assert.Throws<InvalidOperationException>(() =>
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("OverflowFont", new byte[] { 1 })));
        Assert.False(options.TryRegisterNamedFontFamily(
            new PdfEmbeddedFontFamily("OverflowFont", new byte[] { 1 })));
        Assert.True(options.TryRegisterNamedFontFamily(
            new PdfEmbeddedFontFamily("SecurityFont0", new byte[] { 2 })));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("SecurityFont0", new byte[] { 2 }));
        Assert.Equal(PdfCreateOptions.MaximumNamedFontFamilies, options.NamedFontFamilies.Count);
    }

    [Theory]
    [InlineData("BEGINBFCHAR <01> <0041> EndBfChar", "01=A")]
    [InlineData("1 beginbfrange <01> <02> [<0041> <0042>] <03> <04> <0061> endbfrange", "01=A,02=B,03=a,04=b")]
    [InlineData("beginbfchar <0 1> <00\n41> <0\u00002> <0042> endbfchar", "01=A,02=B")]
    [InlineData("beginbfrange <05> <06> [<0041> endbfrange beginbfchar <07> <0043> endbfchar", "07=C")]
    [InlineData("beginbfchar <01> <0041>", "")]
    [InlineData("beginbfchar <01> <0041> endbfchar <02> <0042> endbfchar", "01=A")]
    public void ToUnicodeCMap_ReadsSectionAndEntrySyntax(string cmapText, string expected) {
        Assert.True(ToUnicodeCMap.TryParse(Encoding.GetEncoding("ISO-8859-1").GetBytes(cmapText), out ToUnicodeCMap? cmap));

        Assert.Equal(expected, string.Join(",", cmap!.Mappings.Select(mapping => mapping.Key + "=" + mapping.Value)));
    }

    [Fact]
    public void ToUnicodeCMap_SkipsOversizedSequentialRanges() {
        byte[] cmapBytes = Encoding.ASCII.GetBytes("""
beginbfchar
<0001> <0041>
endbfchar
beginbfrange
<00100000> <FFFFFFFF> <0042>
endbfrange
""");

        Assert.True(ToUnicodeCMap.TryParse(cmapBytes, out ToUnicodeCMap? cmap));
        Assert.NotNull(cmap);

        Assert.Equal("A", cmap!.MapBytes(new byte[] { 0x00, 0x01 }));
        Assert.NotEqual("B", cmap.MapBytes(new byte[] { 0x00, 0x10, 0x00, 0x00 }));
        Assert.Equal(1, cmap.MappingCount);
        Assert.True(cmap.IsIncomplete);
    }

    [Fact]
    public void ToUnicodeCMap_LimitsTheWorkOfRepeatedLargeRanges() {
        string range = "<0000> <FFFF> <0000>\n";
        Assert.True(ToUnicodeCMap.TryParse(Encoding.ASCII.GetBytes("beginbfrange\n" + string.Concat(Enumerable.Repeat(range, 1000)) + "endbfrange"), out ToUnicodeCMap? cmap));

        Assert.True(cmap!.IsIncomplete);
        Assert.Equal(65536, cmap.MappingCount);
        Assert.True(cmap.TryEncodeText("ab", out string encoded));
        Assert.Equal("00610062", encoded);
    }

    [Fact]
    public void ToUnicodeCMap_CapsDuplicateSourceEntriesByProcessedCount() {
        var builder = new StringBuilder();
        builder.AppendLine("beginbfchar");
        for (int index = 0; index < 70000; index++) {
            builder.AppendLine("<01> <0041>");
        }

        builder.AppendLine("endbfchar");

        Assert.True(ToUnicodeCMap.TryParse(Encoding.ASCII.GetBytes(builder.ToString()), out ToUnicodeCMap? cmap));
        Assert.NotNull(cmap);

        FieldInfo field = typeof(ToUnicodeCMap).GetField("_processedMappings", BindingFlags.NonPublic | BindingFlags.Instance)!;
        Assert.Equal(65536, (int)field.GetValue(cmap!)!);
        Assert.Equal("A", cmap!.MapBytes(new byte[] { 0x01 }));
    }

    [Fact]
    public void ToUnicodeCMap_CountsRejectedEntriesTowardMappingBudget() {
        var cmap = new ToUnicodeCMap();
        MethodInfo addMap = typeof(ToUnicodeCMap).GetMethod("AddMap", BindingFlags.NonPublic | BindingFlags.Instance)!;
        FieldInfo processedMappings = typeof(ToUnicodeCMap).GetField("_processedMappings", BindingFlags.NonPublic | BindingFlags.Instance)!;

        addMap.Invoke(cmap, new object[] { "0102030405", "0041" });
        Assert.Equal(1, (int)processedMappings.GetValue(cmap)!);

        addMap.Invoke(cmap, new object[] { "01", "0042" });
        Assert.Equal(2, (int)processedMappings.GetValue(cmap)!);
        Assert.Equal("B", cmap.MapBytes(new byte[] { 0x01 }));
    }

    [Fact]
    public void ToUnicodeCMap_ExcludesOversizedReverseMappings() {
        string repeatedDestination = string.Concat(Enumerable.Repeat("0041", 65));
        byte[] cmapBytes = Encoding.ASCII.GetBytes($"""
beginbfchar
<01> <{repeatedDestination}>
<02> <0041>
endbfchar
""");

        Assert.True(ToUnicodeCMap.TryParse(cmapBytes, out ToUnicodeCMap? cmap));
        Assert.NotNull(cmap);

        Assert.True(cmap!.TryEncodeText(new string('A', 65), out string encoded));
        Assert.Equal(string.Concat(Enumerable.Repeat("02", 65)), encoded);
    }

    [Fact]
    public void ToUnicodeCMap_CapsCumulativeReverseIndexNodes() {
        var cmap = new ToUnicodeCMap();
        MethodInfo addMap = typeof(ToUnicodeCMap).GetMethod("AddMap", BindingFlags.NonPublic | BindingFlags.Instance)!;
        FieldInfo nodeCount = typeof(ToUnicodeCMap).GetField("_reverseMapNodeCount", BindingFlags.NonPublic | BindingFlags.Instance)!;
        FieldInfo budgetExhausted = typeof(ToUnicodeCMap).GetField("_reverseMapBudgetExhausted", BindingFlags.NonPublic | BindingFlags.Instance)!;

        for (int index = 1; index <= 2048; index++) {
            string destination = string.Concat(Enumerable.Repeat(index.ToString("X4"), 64));
            addMap.Invoke(cmap, new object[] { index.ToString("X4"), destination });
        }

        // The reverse index is built by the first lookup.
        Assert.True(cmap.TryEncodeText(string.Concat(Enumerable.Repeat("\u0001", 64)), out string firstCode));
        Assert.Equal("0001", firstCode);
        Assert.True((bool)budgetExhausted.GetValue(cmap)!);
        Assert.InRange((int)nodeCount.GetValue(cmap)!, 1, 65536);
    }

    [Fact]
    public void ResourceResolver_BoundsOversizedWidthRangesWithoutTruncatingValidCids() {
        var page = new PdfDictionary();
        var resources = new PdfDictionary();
        var fontDictionary = new PdfDictionary();
        var type0Font = new PdfDictionary();
        var descendant = new PdfDictionary();
        var descendantFonts = new PdfArray();
        var widths = new PdfArray();

        widths.Items.Add(new PdfNumber(0));
        widths.Items.Add(new PdfNumber(100000));
        widths.Items.Add(new PdfNumber(250));
        descendant.Items["DW"] = new PdfNumber(1000);
        descendant.Items["W"] = widths;
        descendantFonts.Items.Add(descendant);
        type0Font.Items["Subtype"] = new PdfName("Type0");
        type0Font.Items["DescendantFonts"] = descendantFonts;
        fontDictionary.Items["F1"] = type0Font;
        resources.Items["Font"] = fontDictionary;
        page.Items["Resources"] = resources;

        Dictionary<string, Func<byte[], double>> providers = ResourceResolver.GetFontWidthProviders(page, new Dictionary<int, PdfIndirectObject>());

        Func<byte[], double> provider = Assert.Contains("F1", providers);
        Assert.Equal(250, provider(new byte[] { 0x00, 0x01 }));
        Assert.Equal(250, provider(new byte[] { 0x13, 0x87 }));
        Assert.Equal(250, provider(new byte[] { 0xFF, 0xFF }));
    }

    [Fact]
    public void ResourceResolverRejectsCompressedCidToGlyphMapBeyondItsOwnDecodedLimit() {
        var font = new PdfDictionary();
        var descendant = new PdfDictionary();
        var descendants = new PdfArray();
        descendants.Items.Add(descendant);
        font.Items["Subtype"] = new PdfName("Type0");
        font.Items["DescendantFonts"] = descendants;
        descendant.Items["Subtype"] = new PdfName("CIDFontType2");

        byte[] decoded = new byte[65536 * 2 + 2];
        decoded[1] = 1;
        using var compressed = new MemoryStream();
        using (var deflate = new DeflateStream(compressed, CompressionLevel.Optimal, leaveOpen: true))
            deflate.Write(decoded, 0, decoded.Length);
        var streamDictionary = new PdfDictionary();
        streamDictionary.Items["Filter"] = new PdfName("FlateDecode");
        descendant.Items["CIDToGIDMap"] = new PdfStream(streamDictionary, compressed.ToArray());

        Assert.Null(ResourceResolver.TryReadCidToGlyphMap(font, new Dictionary<int, PdfIndirectObject>()));

        descendant.Items["CIDToGIDMap"] = new PdfStream(new PdfDictionary(), new byte[] { 0, 1 });
        Assert.Equal(new byte[] { 0, 1 }, ResourceResolver.TryReadCidToGlyphMap(font, new Dictionary<int, PdfIndirectObject>()));
    }

    [Fact]
    public void OpenTypeInspectorRejectsOversizedFormat12CmapExpansion() {
        byte[] fontData = CreateMinimalTrueTypeFont(CreateLargeRangeFormat12Cmap());

        Assert.False(PdfOpenTypeFontInspector.TryInspect(fontData, out PdfOpenTypeFontInfo? info, out string? error, "OfficeIMO Security Font"));
        Assert.Null(info);
        Assert.Contains("cmap mapping count exceeds supported limits", error, StringComparison.Ordinal);
    }

    [Fact]
    public void TrueTypeFontProgramRejectsOversizedFormat12CmapExpansion() {
        byte[] fontData = CreateMinimalTrueTypeFont(CreateLargeRangeFormat12Cmap());

        NotSupportedException exception = Assert.Throws<NotSupportedException>(
            () => PdfTrueTypeFontProgram.Parse(fontData, "OfficeIMO Security Font"));

        Assert.Contains("cmap mapping count exceeds supported limits", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void OpenTypeInspectorRejectsCumulativeOverlappingFormat12CmapExpansion() {
        byte[] fontData = CreateMinimalTrueTypeFont(CreateOverlappingFormat12Cmap());

        Assert.False(PdfOpenTypeFontInspector.TryInspect(fontData, out PdfOpenTypeFontInfo? info, out string? error, "OfficeIMO Security Font"));
        Assert.Null(info);
        Assert.Contains("cmap mapping count exceeds supported limits", error, StringComparison.Ordinal);
    }

    [Fact]
    public void OpenTypeInspectorRejectsCumulativeOverlappingFormat4CmapExpansion() {
        byte[] fontData = CreateMinimalTrueTypeFont(CreateOverlappingFormat4Cmap());

        Assert.False(PdfOpenTypeFontInspector.TryInspect(fontData, out PdfOpenTypeFontInfo? info, out string? error, "OfficeIMO Security Font"));
        Assert.Null(info);
        Assert.Contains("cmap mapping count exceeds supported limits", error, StringComparison.Ordinal);
    }

    [Fact]
    public void DrawingCmapRejectsOverlappingTableCopyAmplification() {
        byte[] font = new byte[120];
        WriteUInt32(font, 0, 0x00010000);
        WriteUInt16(font, 4, 2);
        WriteUInt32(font, 12 + 8, 44);
        WriteUInt32(font, 12 + 12, 76);
        WriteUInt32(font, 28 + 8, 44);
        WriteUInt32(font, 28 + 12, 76);
        MethodInfo reader = typeof(PdfTrueTypeUnicodeCmap).GetMethod("TryReadTables",
            BindingFlags.NonPublic | BindingFlags.Static)!;

        object?[] arguments = { font, null };
        Assert.False((bool)reader.Invoke(null, arguments)!);
    }

    private static byte[] CreateLargeRangeFormat12Cmap() {
        var data = new byte[40];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, 12);
        WriteUInt16(data, 12, 12);
        WriteUInt32(data, 16, 28);
        WriteUInt32(data, 24, 1);
        WriteUInt32(data, 28, 0);
        WriteUInt32(data, 32, 0x10FFFF);
        WriteUInt32(data, 36, 1);
        return data;
    }

    private static byte[] CreateOverlappingFormat12Cmap() {
        const int groupCount = 3;
        var data = new byte[12 + 16 + groupCount * 12];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, 12);
        WriteUInt16(data, 12, 12);
        WriteUInt32(data, 16, (uint)(16 + groupCount * 12));
        WriteUInt32(data, 24, groupCount);
        for (int group = 0; group < groupCount; group++) {
            int offset = 28 + group * 12;
            WriteUInt32(data, offset, 0);
            WriteUInt32(data, offset + 4, 0xFFFF);
            WriteUInt32(data, offset + 8, 1);
        }

        return data;
    }

    private static byte[] CreateOverlappingFormat4Cmap() {
        const int segmentCount = 4;
        const int subtableLength = 16 + segmentCount * 8;
        var data = new byte[12 + subtableLength];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 1);
        WriteUInt32(data, 8, 12);
        WriteUInt16(data, 12, 4);
        WriteUInt16(data, 14, subtableLength);
        WriteUInt16(data, 18, segmentCount * 2);

        int endCodeOffset = 26;
        int startCodeOffset = endCodeOffset + segmentCount * 2 + 2;
        int idDeltaOffset = startCodeOffset + segmentCount * 2;
        int idRangeOffsetOffset = idDeltaOffset + segmentCount * 2;
        for (int segment = 0; segment < segmentCount - 1; segment++) {
            WriteUInt16(data, endCodeOffset + segment * 2, 0xFFFE);
            WriteUInt16(data, startCodeOffset + segment * 2, 0);
            WriteUInt16(data, idDeltaOffset + segment * 2, 1);
            WriteUInt16(data, idRangeOffsetOffset + segment * 2, 0);
        }

        WriteUInt16(data, endCodeOffset + (segmentCount - 1) * 2, 0xFFFF);
        WriteUInt16(data, startCodeOffset + (segmentCount - 1) * 2, 0xFFFF);
        WriteUInt16(data, idDeltaOffset + (segmentCount - 1) * 2, 1);
        WriteUInt16(data, idRangeOffsetOffset + (segmentCount - 1) * 2, 0);
        return data;
    }

    private static byte[] CreateMinimalTrueTypeFont(byte[] cmap) {
        var tables = new List<(string Tag, byte[] Data)> {
            ("cmap", cmap),
            ("glyf", new byte[4]),
            ("head", CreateHeadTable()),
            ("hhea", CreateHheaTable()),
            ("hmtx", CreateHmtxTable()),
            ("maxp", new byte[] { 0x00, 0x01, 0x00, 0x00, 0x00, 0x02 }),
            ("name", new byte[] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x06 })
        };

        int tableDirectoryLength = 12 + tables.Count * 16;
        var offsets = new int[tables.Count];
        int offset = tableDirectoryLength;
        for (int index = 0; index < tables.Count; index++) {
            offsets[index] = offset;
            offset += Align4(tables[index].Data.Length);
        }

        var font = new byte[offset];
        WriteUInt32(font, 0, 0x00010000);
        WriteUInt16(font, 4, (ushort)tables.Count);
        for (int index = 0; index < tables.Count; index++) {
            int record = 12 + index * 16;
            WriteTag(font, record, tables[index].Tag);
            WriteUInt32(font, record + 8, (uint)offsets[index]);
            WriteUInt32(font, record + 12, (uint)tables[index].Data.Length);
            Array.Copy(tables[index].Data, 0, font, offsets[index], tables[index].Data.Length);
        }

        return font;
    }

    private static byte[] CreateHeadTable() {
        var table = new byte[54];
        WriteUInt16(table, 18, 1000);
        return table;
    }

    private static byte[] CreateHheaTable() {
        var table = new byte[36];
        WriteUInt16(table, 4, 800);
        WriteUInt16(table, 6, unchecked((ushort)-200));
        WriteUInt16(table, 34, 2);
        return table;
    }

    private static byte[] CreateHmtxTable() {
        var table = new byte[8];
        WriteUInt16(table, 0, 500);
        WriteUInt16(table, 4, 500);
        return table;
    }

    private static int Align4(int value) => (value + 3) & ~3;

    private static void WriteTag(byte[] data, int offset, string tag) {
        for (int index = 0; index < 4; index++) {
            data[offset + index] = (byte)tag[index];
        }
    }

    private static void WriteUInt16(byte[] data, int offset, int value) {
        data[offset] = (byte)((value >> 8) & 0xFF);
        data[offset + 1] = (byte)(value & 0xFF);
    }

    private static void WriteUInt32(byte[] data, int offset, uint value) {
        data[offset] = (byte)((value >> 24) & 0xFF);
        data[offset + 1] = (byte)((value >> 16) & 0xFF);
        data[offset + 2] = (byte)((value >> 8) & 0xFF);
        data[offset + 3] = (byte)(value & 0xFF);
    }
}
