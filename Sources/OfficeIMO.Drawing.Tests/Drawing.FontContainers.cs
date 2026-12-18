using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed class DrawingFontContainerTests {
    [Fact]
    public void RasterCanvas_DrawsBoldSystemFamilyWithItsInstalledBoldFace() {
        string windowsFonts = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        (string Family, string Path)[] candidates = {
            ("Arial", Path.Combine(windowsFonts, "arialbd.ttf")),
            ("Helvetica", Path.Combine(windowsFonts, "arialbd.ttf")),
            ("Liberation Sans", "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"),
            ("Liberation Sans", "/usr/share/fonts/liberation/LiberationSans-Bold.ttf"),
            ("DejaVu Sans", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")
        };
        foreach ((string family, string boldPath) in candidates) {
            if (!File.Exists(boldPath)) continue;
            var installed = new OfficeFontFaceCollection();
            Assert.True(installed.TryAdd("Installed Bold", File.ReadAllBytes(boldPath), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold)));

            byte[] bySystemFamily = DrawBoldText(family, null);
            byte[] byInstalledFace = DrawBoldText("Installed Bold", installed);

            // A regular face with simulated emboldening paints different, wider stems.
            Assert.Equal(byInstalledFace, bySystemFamily);
        }

        static byte[] DrawBoldText(string family, OfficeFontFaceCollection? fonts) {
            var image = new OfficeRasterImage(220, 40);
            new OfficeRasterCanvas(image, fonts: fonts).DrawText("Integration checklist", 4D, 4D, 212D, 32D,
                OfficeColor.Black, 20D, OfficeAlignment.Left, OfficeFontStyle.Bold, family);
            return image.GetPixels();
        }
    }

    [Fact]
    public void OfficeTrueTypeFont_RejectsNegativeCollectionIndexesAcrossPublicLoadOverloads() {
        byte[] source = ManagedTextShapingTestAssets.CreateFont('A');
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".ttf");
        File.WriteAllBytes(path, source);

        try {
            Assert.Null(OfficeTrueTypeFont.LoadOrNull(source, -1));
            Assert.Null(OfficeTrueTypeFont.LoadOrNull(source, -1, null));
            Assert.Null(OfficeTrueTypeFont.LoadOrNull(path, -1));
            Assert.Null(OfficeTrueTypeFont.LoadOrNull(path, -1, null));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OfficeTrueTypeFont_IgnoresEmptyOptionalTableRecordedAtEndOfFile() {
        // PDF subsetters can leave an empty optional table whose offset equals the file length.
        byte[] source = ManagedTextShapingTestAssets.CreateFont('A');
        int record = FindTableRecord(source, "name");
        WriteUInt32(source, record + 8, checked((uint)source.Length));
        WriteUInt32(source, record + 12, 0);

        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(source));
        Assert.True(((IOfficeFontProgram)font).HasGlyphs("A"));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void OfficeTrueTypeFont_LoadsOutlineFreeSubsetWithCompleteEmptyLocations(
        bool longLocations, bool emptyTableAtEnd) {
        byte[] source = CreateOutlineFreeTrueTypeFont(longLocations, emptyTableAtEnd);

        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(source));

        Assert.True(((IOfficeFontProgram)font).HasGlyphs(" "));
        Assert.True(font.Measure(" ", 12D) > 0D);
        Assert.Empty(font.GetTextContours(" ", 0D, 0D, 12D));
    }

    [Theory]
    [InlineData("nonzero-location")]
    [InlineData("truncated-locations")]
    [InlineData("invalid-location-format")]
    public void OfficeTrueTypeFont_RejectsInvalidLocationsForOutlineFreeSubset(string mutation) {
        byte[] source = CreateOutlineFreeTrueTypeFont(longLocations: false, emptyTableAtEnd: false);
        int locaRecord = FindTableRecord(source, "loca");
        if (mutation == "nonzero-location") source[FindTableOffset(source, "loca") + 1] = 1;
        else if (mutation == "truncated-locations")
            WriteUInt32(source, locaRecord + 12, ReadUInt32(source, locaRecord + 12) - 1);
        else source[FindTableOffset(source, "head") + 51] = 2;

        Assert.Null(OfficeTrueTypeFont.LoadOrNull(source));
    }

    private static byte[] CreateOutlineFreeTrueTypeFont(bool longLocations, bool emptyTableAtEnd) {
        byte[] source = ManagedTextShapingTestAssets.CreateFont(' ');
        int glyphCount = (source[FindTableOffset(source, "maxp") + 4] << 8)
            | source[FindTableOffset(source, "maxp") + 5];
        int locaOffset = source.Length;
        int locaLength = (glyphCount + 1) * (longLocations ? 4 : 2);
        Array.Resize(ref source, (locaOffset + locaLength + 3) & ~3);
        int locaRecord = FindTableRecord(source, "loca");
        WriteUInt32(source, locaRecord + 8, (uint)locaOffset);
        WriteUInt32(source, locaRecord + 12, (uint)locaLength);
        source[FindTableOffset(source, "head") + 51] = longLocations ? (byte)1 : (byte)0;
        int glyfRecord = FindTableRecord(source, "glyf");
        if (emptyTableAtEnd) WriteUInt32(source, glyfRecord + 8, (uint)source.Length);
        WriteUInt32(source, glyfRecord + 12, 0);
        return source;
    }

    [Fact]
    public void OfficeFontContainerDecoder_RoundTripsCompressedWoffIntoReusableOpenType() {
        byte[] source = ManagedTextShapingTestAssets.CreateFont('A', 0x1F600);
        int headOffset = FindTableOffset(source, "head");
        WriteUInt32(source, headOffset + 8, 0xBADB455D);
        byte[] woff = ManagedTextShapingTestAssets.CreateWoff(source);

        bool decoded = OfficeFontContainerDecoder.TryDecodeToOpenType(
            woff,
            out byte[] openType,
            out OfficeFontContainerFormat format,
            out string? error);

        Assert.True(decoded, error);
        Assert.Equal(OfficeFontContainerFormat.Woff, format);
        Assert.NotSame(source, openType);
        OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(openType));
        Assert.True(font.HasGlyphs("A" + char.ConvertFromUtf32(0x1F600)));
        Assert.Equal(0xB1B0AFBA, CalculateChecksum(openType));
        Assert.NotEqual(0U, ReadUInt32(openType, FindTableOffset(openType, "head") + 8));
        var fonts = new OfficeFontFaceCollection().Add("WOFF Demo", woff);
        Assert.Single(fonts.Faces);
        Assert.Equal(OfficeFontContainerFormat.OpenType, OfficeFontContainerDecoder.Detect(fonts.Faces[0].Bytes));
    }

    [Fact]
    public void OfficeFontContainerDecoder_RejectsMalformedOrOversizedContainersWithoutPartialOutput() {
        byte[] source = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] woff = ManagedTextShapingTestAssets.CreateWoff(source);
        int firstTableOffset = (woff[48] << 24) | (woff[49] << 16) | (woff[50] << 8) | woff[51];
        woff[firstTableOffset] ^= 0x7F;

        Assert.False(OfficeFontContainerDecoder.TryDecodeToOpenType(
            woff,
            out byte[] decoded,
            out OfficeFontContainerFormat format,
            out string? error));
        Assert.Equal(OfficeFontContainerFormat.Woff, format);
        Assert.Empty(decoded);
        Assert.False(string.IsNullOrWhiteSpace(error));

        byte[] valid = ManagedTextShapingTestAssets.CreateWoff(source);
        Assert.False(OfficeFontContainerDecoder.TryDecodeToOpenType(
            valid,
            source.Length - 1,
            out decoded,
            out format,
            out error));
        Assert.Empty(decoded);
        Assert.Contains("limit", error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void OfficeFontContainerDecoder_DetectsWoff2AndReportsItsCurrentBoundary() {
        byte[] woff2 = { 0x77, 0x4F, 0x46, 0x32, 0, 0, 0, 0 };

        Assert.Equal(OfficeFontContainerFormat.Woff2, OfficeFontContainerDecoder.Detect(woff2));
        Assert.False(OfficeFontContainerDecoder.TryDecodeToOpenType(
            woff2,
            out byte[] decoded,
            out OfficeFontContainerFormat format,
            out string? error));
        Assert.Equal(OfficeFontContainerFormat.Woff2, format);
        Assert.Empty(decoded);
        Assert.Contains("WOFF 2", error, StringComparison.Ordinal);
    }

    [Fact]
    public void OfficeFontFaceCollection_UsesOptionalProviderForBoundedWoff2Programs() {
        byte[] woff2 = { 0x77, 0x4F, 0x46, 0x32, 1, 2, 3, 4 };
        var provider = new TestFontProgramProvider(decodedByteCount: 32);
        var fonts = new OfficeFontFaceCollection {
            FontProgramProvider = provider
        };

        Assert.True(fonts.TryAdd("Provider Demo", woff2));

        OfficeFontFace face = Assert.Single(fonts.Faces);
        Assert.Equal(OfficeFontContainerFormat.Woff2, face.ContainerFormat);
        Assert.False(face.CanEmbedAsStaticPdfFont);
        Assert.Equal("A", Assert.Single(fonts.PlanFallbackRuns("A", "Provider Demo")).Text);
        Assert.True(fonts.TryMeasureText(
            "A",
            12D,
            "Provider Demo",
            OfficeFontStyle.Regular,
            out double width));
        Assert.Equal(42D, width);
        Assert.Same(provider, fonts.Clone().FontProgramProvider);
        Assert.Equal(OfficeFontContainerFormat.Woff2, provider.LastRequest!.ContainerFormat);
        Assert.Equal("Provider Demo", provider.LastRequest.FamilyName);
    }

    [Fact]
    public void OfficeFontFaceCollection_RejectsProviderProgramsThatExceedTheDecodedLimit() {
        byte[] woff2 = { 0x77, 0x4F, 0x46, 0x32, 1, 2, 3, 4 };
        var fonts = new OfficeFontFaceCollection {
            FontProgramProvider = new TestFontProgramProvider(decodedByteCount: 65)
        };

        Assert.False(fonts.TryAddBounded(
            "Provider Demo",
            woff2,
            OfficeFontStyle.Regular,
            OfficeFontUnicodeRangeSet.All,
            maximumDecodedBytes: 64,
            out int decodedBytes,
            out string? error));

        Assert.Equal(0, decodedBytes);
        Assert.Contains("limit", error, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(fonts.Faces);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OfficeFontFaceCollection_CountsProviderAndFaceBuffersIndependently(bool includeStaticSnapshot) {
        byte[] woff2 = { 0x77, 0x4F, 0x46, 0x32, 1, 2, 3, 4 };
        var fonts = new OfficeFontFaceCollection {
            FontProgramProvider = new TestFontProgramProvider(
                decodedByteCount: 57,
                staticOpenTypeData: includeStaticSnapshot ? woff2 : null)
        };

        Assert.False(fonts.TryAddBounded(
            "Provider Demo",
            woff2,
            OfficeFontStyle.Regular,
            OfficeFontUnicodeRangeSet.All,
            maximumDecodedBytes: 64,
            out int rejectedBytes,
            out string? rejectedError));
        Assert.Equal(0, rejectedBytes);
        Assert.Contains("limit", rejectedError, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(fonts.Faces);

        Assert.True(fonts.TryAddBounded(
            "Provider Demo",
            woff2,
            OfficeFontStyle.Regular,
            OfficeFontUnicodeRangeSet.All,
            maximumDecodedBytes: 65,
            out int acceptedBytes,
            out string? acceptedError), acceptedError);
        Assert.Equal(65, acceptedBytes);
        Assert.Single(fonts.Faces);
    }

    [Fact]
    public void OfficeFontFaceCollection_RejectsProviderAndFaceBufferTotalsBeyondInt32() {
        byte[] woff2 = { 0x77, 0x4F, 0x46, 0x32, 1, 2, 3, 4 };
        var fonts = new OfficeFontFaceCollection {
            FontProgramProvider = new TestFontProgramProvider(int.MaxValue)
        };

        Assert.False(fonts.TryAddBounded(
            "Provider Demo",
            woff2,
            OfficeFontStyle.Regular,
            OfficeFontUnicodeRangeSet.All,
            maximumDecodedBytes: int.MaxValue,
            out int decodedBytes,
            out string? error));

        Assert.Equal(0, decodedBytes);
        Assert.Contains("limit", error, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(fonts.Faces);
    }

    [Fact]
    public void TrueTypeShapingDataReturnsIndependentSnapshots() {
        byte[] source = ManagedTextShapingTestAssets.CreateFont('A');
        OfficeFontFace face = Assert.Single(new OfficeFontFaceCollection().Add("Snapshot Demo", source).Faces);

        byte[] first = face.Program.GetFontDataForShaping();
        byte original = first[0];
        first[0] ^= 0xFF;
        byte[] second = face.Program.GetFontDataForShaping();

        Assert.NotSame(first, second);
        Assert.Equal(original, second[0]);
    }

    [Fact]
    public void OfficeFontFaceCollection_CountsBuiltInTrueTypeAndFaceBuffersIndependently() {
        byte[] source = ManagedTextShapingTestAssets.CreateFont('A');
        var fonts = new OfficeFontFaceCollection();

        Assert.False(fonts.TryAddBounded(
            "Bounded TrueType",
            source,
            OfficeFontStyle.Regular,
            OfficeFontUnicodeRangeSet.All,
            maximumDecodedBytes: source.Length * 2 - 1,
            out int rejectedBytes,
            out string? rejectedError));
        Assert.Equal(0, rejectedBytes);
        Assert.Contains("limit", rejectedError, StringComparison.OrdinalIgnoreCase);

        Assert.True(fonts.TryAddBounded(
            "Bounded TrueType",
            source,
            OfficeFontStyle.Regular,
            OfficeFontUnicodeRangeSet.All,
            maximumDecodedBytes: source.Length * 2,
            out int acceptedBytes,
            out string? acceptedError), acceptedError);
        Assert.Equal(source.Length * 2, acceptedBytes);
        Assert.Single(fonts.Faces);
    }

    private sealed class TestFontProgramProvider : IOfficeFontProgramProvider {
        private readonly int _decodedByteCount;
        private readonly byte[]? _staticOpenTypeData;

        internal TestFontProgramProvider(int decodedByteCount, byte[]? staticOpenTypeData = null) {
            _decodedByteCount = decodedByteCount;
            _staticOpenTypeData = staticOpenTypeData;
        }

        internal OfficeFontProgramLoadRequest? LastRequest { get; private set; }

        public bool TryLoad(OfficeFontProgramLoadRequest request,
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeFontProgramLoadResult? result) {
            LastRequest = request;
            result = new OfficeFontProgramLoadResult(new TestFontProgram(), _decodedByteCount, _staticOpenTypeData);
            return true;
        }
    }

    private sealed class TestFontProgram : IOfficeFontProgram {
        public string Fingerprint => "test-font-program-v1";
        public string? DisplayName => "Test font program";
        public int? CollectionIndex => null;
        public int UnitsPerEm => 1000;
        public bool IsOpenTypeCff => false;
        public bool ProvidesComplexTextLayout => true;
        public double LineSpacingRatio => 1D;
        public byte[] GetFontDataForShaping() => new byte[] { 1 };
        public bool HasGlyphs(string text) => !string.IsNullOrEmpty(text);
        public double Measure(string text, double fontSize) => text.Length * 42D;
        public IReadOnlyList<double> MeasureTextElements(IReadOnlyList<string> elements, double fontSize) =>
            elements.Select(element => element.Length * 42D).ToArray();
        public double LineHeight(double fontSize) => fontSize;
        public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContours(string text, double x, double y, double fontSize) =>
            new List<List<OfficePoint>>();
        public bool TryGetGlyphMetrics(int scalar, out int glyphId, out int advanceWidth) {
            glyphId = scalar;
            advanceWidth = 42;
            return true;
        }
        public double MeasureShapedText(string text, OfficeTextShapingResult result, double fontSize) =>
            Measure(text, fontSize);
        public IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContours(
            string text,
            OfficeTextShapingResult result,
            double x,
            double y,
            double fontSize) => GetTextContours(text, x, y, fontSize);
    }

    private static int FindTableOffset(byte[] font, string tag) =>
        checked((int)ReadUInt32(font, FindTableRecord(font, tag) + 8));

    private static int FindTableRecord(byte[] font, string tag) {
        int tableCount = (font[4] << 8) | font[5];
        for (int index = 0; index < tableCount; index++) {
            int record = 12 + index * 16;
            if (font[record] == tag[0] && font[record + 1] == tag[1]
                && font[record + 2] == tag[2] && font[record + 3] == tag[3]) {
                return record;
            }
        }
        throw new InvalidOperationException("The test font has no " + tag + " table.");
    }

    private static uint CalculateChecksum(byte[] data) {
        uint checksum = 0;
        for (int offset = 0; offset < data.Length; offset += 4) {
            uint value = (uint)data[offset] << 24;
            if (offset + 1 < data.Length) value |= (uint)data[offset + 1] << 16;
            if (offset + 2 < data.Length) value |= (uint)data[offset + 2] << 8;
            if (offset + 3 < data.Length) value |= data[offset + 3];
            checksum = unchecked(checksum + value);
        }
        return checksum;
    }

    private static uint ReadUInt32(byte[] data, int offset) =>
        ((uint)data[offset] << 24)
        | ((uint)data[offset + 1] << 16)
        | ((uint)data[offset + 2] << 8)
        | data[offset + 3];

    private static void WriteUInt32(byte[] data, int offset, uint value) {
        data[offset] = (byte)(value >> 24);
        data[offset + 1] = (byte)(value >> 16);
        data[offset + 2] = (byte)(value >> 8);
        data[offset + 3] = (byte)value;
    }
}
