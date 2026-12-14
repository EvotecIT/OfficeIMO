using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OpenMcdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(".doc")]
    [InlineData(".docx")]
    public void LegacyDoc_SectionColumnDefinitions_OmittedIndividualGapRetainsItsEffectiveZero(string extension) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + extension);
        try {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Unequal columns with inherited gap");
            document.Sections[0].ColumnsSpace = global::OfficeIMO.OfficeLength.Points(36);
            document.Sections[0].ColumnDefinitions = new[] {
                new WordSectionColumn(OfficeLength.Points(150)),
                new WordSectionColumn(OfficeLength.Points(200), OfficeLength.Zero)
            };
            document.Save(path);
            Assert.Null(document.Sections[0].ColumnDefinitions[0].SpaceAfter);
            using WordDocument reloaded = WordDocument.Load(path);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), reloaded.Sections[0].ColumnsSpace);
            Assert.Equal(new long[] { 3000, 4000 }, reloaded.Sections[0].ColumnDefinitions.Select(column => column.Width.ToTwips()));
            Assert.Equal(0L, reloaded.Sections[0].ColumnDefinitions[0].SpaceAfter?.ToTwips() ?? 0);
            Assert.Equal(0L, reloaded.Sections[0].ColumnDefinitions[1].SpaceAfter?.ToTwips());
            if (extension == ".docx") Assert.Null(reloaded.Sections[0].ColumnDefinitions[0].SpaceAfter);
        } finally { DeleteIfExists(path); }
    }

    [Theory]
    [InlineData(".doc")]
    [InlineData(".docx")]
    public void SectionColumnDefinitions_SaveAndReloadPreservesWidthsAndIndividualGaps(string extension) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + extension);
        try {
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Unequal section columns");
                WordSection section = document.Sections[0];
                section.ColumnCount = 2;
                section.ColumnsSpace = global::OfficeIMO.OfficeLength.Points(36);
                var firstColumn = new WordSectionColumn(OfficeLength.Points(150.03), OfficeLength.Points(18.03));
                Assert.Equal(OfficeLength.Points(150.03), firstColumn.Width);
                Assert.Equal(OfficeLength.Points(18.03), firstColumn.SpaceAfter);
                section.ColumnDefinitions = new[] {
                    firstColumn, new WordSectionColumn(OfficeLength.Points(200), OfficeLength.Zero)
                };
                Assert.Equal(OfficeLength.Points(150.05), section.ColumnDefinitions[0].Width);
                Assert.Equal(OfficeLength.Points(18.05), section.ColumnDefinitions[0].SpaceAfter);
                document.Save(path);
            }
            using WordDocument reloaded = WordDocument.Load(path);
            Columns actual = WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<Columns>()!;
            Assert.Equal(2, reloaded.Sections[0].ColumnCount);
            Assert.False(actual.EqualWidth?.Value ?? true);
            Assert.Equal(new[] { "3001", "4000" }, actual.Elements<Column>().Select(column => column.Width?.Value));
            Assert.Equal(new[] { "361", "0" }, actual.Elements<Column>().Select(column => column.Space?.Value));
            Assert.Equal(new long[] { 3001, 4000 }, reloaded.Sections[0].ColumnDefinitions.Select(column => column.Width.ToTwips()));
            Assert.Equal(new long?[] { 361, 0 }, reloaded.Sections[0].ColumnDefinitions.Select(column => column.SpaceAfter?.ToTwips()));
            Assert.Contains("Unequal section columns", reloaded.Paragraphs[0].Text);
        } finally {
            DeleteIfExists(path);
        }
    }

    [Fact]
    public void SectionColumnDefinitions_ConstructorEnforcesNativeIntTwipRangesBeforeStorage() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new WordSectionColumn(OfficeLength.Zero));
        Assert.Throws<ArgumentOutOfRangeException>(() => new WordSectionColumn(OfficeLength.Points(-1)));
        Assert.Throws<ArgumentOutOfRangeException>(() => new WordSectionColumn(OfficeLength.Emus(1)));
        Assert.Throws<ArgumentOutOfRangeException>(() => new WordSectionColumn(OfficeLength.Points(150), OfficeLength.Emus(-1)));
        OfficeLength tooLarge = OfficeLength.Emus(((long)int.MaxValue + 1) * 635);
        Assert.Throws<OverflowException>(() => new WordSectionColumn(tooLarge));
        Assert.Throws<OverflowException>(() => new WordSectionColumn(OfficeLength.Points(150), tooLarge));

        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        section.ColumnDefinitions = new[] {
            new WordSectionColumn(OfficeLength.Points(0.05), OfficeLength.Emus(1)),
            new WordSectionColumn(OfficeLength.Emus((long)int.MaxValue * 635), OfficeLength.Emus((long)int.MaxValue * 635))
        };
        Columns stored = WordPartXml.SectionProperties(section).GetFirstChild<Columns>()!;
        Assert.Equal(new[] { "1", "2147483647" }, stored.Elements<Column>().Select(column => column.Width?.Value));
        Assert.Equal(new[] { "0", "2147483647" }, stored.Elements<Column>().Select(column => column.Space?.Value));
        Assert.Equal(OfficeLength.Zero, section.ColumnDefinitions[0].SpaceAfter);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SectionColumnDefinitions_LoadHonorsIndexedOperandsAndFinalEqualWidthFlag(bool equalWidthOverride) {
        using WordDocument document = WordDocument.Load(new MemoryStream(
            LegacyDocTestBuilder.CreateIndexedSectionColumnDoc(equalWidthOverride)));
        Columns columns = WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<Columns>()!;
        if (equalWidthOverride) {
            Assert.Empty(columns.Elements<Column>());
        } else {
            Assert.False(columns.EqualWidth?.Value ?? true);
            Assert.Equal(new[] { "3000", "4000" }, columns.Elements<Column>().Select(column => column.Width?.Value));
            Assert.Equal(new[] { "360", "0" }, columns.Elements<Column>().Select(column => column.Space?.Value));
        }
        Assert.Equal(2, document.Sections[0].ColumnCount);
    }

    [Fact]
    public void SectionColumnDefinitions_NativeSaveRejectsColumnCountBeyondBinaryFormatRange() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
        try {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Invalid native column count");
            document.Sections[0].ColumnCount = 45;
            Assert.Throws<OfficeConversionException>(() => document.Save(path));
            Assert.False(File.Exists(path));
        } finally {
            DeleteIfExists(path);
        }
    }

    [Fact]
    public void SectionColumnDefinitions_SnapshotAndCountChangesRemainCoherent() {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        var definitions = new[] {
            new WordSectionColumn(OfficeLength.Points(150), OfficeLength.Points(18)),
            new WordSectionColumn(OfficeLength.Points(200))
        };
        section.ColumnDefinitions = definitions;
        definitions[0] = new WordSectionColumn(OfficeLength.Points(250));
        Assert.Equal(3000L, section.ColumnDefinitions[0].Width.ToTwips());
        section.ColumnCount = null;
        Assert.Equal(2, section.ColumnCount);
        Assert.Throws<InvalidOperationException>(() => section.ColumnCount = 3);
        Assert.Equal(2, section.ColumnDefinitions.Count);
        Assert.Equal(2, section.ColumnCount);
        section.ColumnDefinitions = Array.Empty<WordSectionColumn>();
        Assert.Empty(section.ColumnDefinitions);
        Assert.Equal(2, section.ColumnCount);
        section.ColumnCount = 3;
        Assert.Equal(3, section.ColumnCount);
    }

    [Theory]
    [InlineData(717, 0)]
    [InlineData(32768, 0)]
    [InlineData(3000, 32768)]
    public void SectionColumnDefinitions_NativeSaveRejectsUnrepresentableDimensionsBeforeCreatingOutput(int width, int gap) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
        try {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Unrepresentable native columns");
            document.Sections[0].ColumnDefinitions = new[] {
                new WordSectionColumn(OfficeLength.Points(width / 20D), OfficeLength.Points(gap / 20D)),
                new WordSectionColumn(OfficeLength.Points(200))
            };
            Assert.Throws<OfficeConversionException>(() => document.Save(path));
            Assert.False(File.Exists(path));
        } finally {
            DeleteIfExists(path);
        }
    }

    [Theory]
    [InlineData("missing-width")]
    [InlineData("invalid-index")]
    [InlineData("truncated")]
    public void SectionColumnDefinitions_IncompleteIndexedNativeLayoutReportsAnImportWarning(string fault) {
        using var result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(
            LegacyDocTestBuilder.CreateIndexedSectionColumnDoc(false, fault)));
        Assert.True(result.HasDocument);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "doc-sepx-invalid");
        Assert.Empty(result.Document!.Sections[0].ColumnDefinitions);
        Assert.Contains("Indexed section columns", result.Document.Paragraphs[0].Text);
    }

    [Fact]
    public void SectionColumnDefinitions_LoadIgnoresCachedColumnsBeyondTheActiveCount() {
        using var result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(
            LegacyDocTestBuilder.CreateIndexedSectionColumnDoc(false, "unused-cache")));
        Assert.True(result.HasDocument);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "doc-sepx-invalid");
        Assert.Equal(new long[] { 3000, 4000 }, result.Document!.Sections[0].ColumnDefinitions.Select(column => column.Width.ToTwips()));
        Assert.Equal(new long?[] { 360, 0 }, result.Document.Sections[0].ColumnDefinitions.Select(column => column.SpaceAfter?.ToTwips()));
        Assert.Equal(2, result.Document.Sections[0].ColumnCount);
    }

    [Theory]
    [InlineData(".docx", null, null)]
    [InlineData(".docx", 0D, "0")]
    [InlineData(".docx", 36.03D, "721")]
    [InlineData(".doc", null, "720")]
    [InlineData(".doc", 0D, "0")]
    [InlineData(".doc", 36.03D, "721")]
    [InlineData(".doc", 3276.75D, "65535")]
    public void ColumnsSpace_SaveAndReloadPreservesOmissionZeroAndRoundedGap(string extension, double? points, string? expectedTwips) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + extension);
        try {
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Equal columns");
                WordSection section = document.Sections[0];
                section.ColumnCount = 2;
                section.ColumnsSpace = OfficeLength.Points(18);
                section.ColumnsSpace = points.HasValue ? OfficeLength.Points(points.Value) : (OfficeLength?)null;
                Assert.Equal(points.HasValue ? expectedTwips : null,
                    WordPartXml.SectionProperties(section).GetFirstChild<Columns>()!.Space?.Value);
                document.Save(path);
            }
            using WordDocument reloaded = WordDocument.Load(path);
            Assert.Equal(expectedTwips, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<Columns>()!.Space?.Value);
            Assert.Equal(expectedTwips == null ? (OfficeLength?)null
                : OfficeLength.Points(int.Parse(expectedTwips, System.Globalization.CultureInfo.InvariantCulture) / 20D),
                reloaded.Sections[0].ColumnsSpace);
            Assert.Equal(2, reloaded.Sections[0].ColumnCount);
            Assert.Equal("Equal columns", Assert.Single(reloaded.Paragraphs).Text);
        } finally { DeleteIfExists(path); }
    }

    [Fact]
    public void ColumnsSpace_CheckedStorageRetainsSignedRangeAndDoesNotMutateOnOverflow() {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        OfficeLength tooLarge = OfficeLength.Emus(((long)int.MaxValue + 1) * 635);
        string before = WordPartXml.SectionProperties(section).OuterXml;
        Assert.Throws<OverflowException>(() => section.ColumnsSpace = tooLarge);
        Assert.Equal(before, WordPartXml.SectionProperties(section).OuterXml);
        foreach (int twips in new[] { int.MinValue, -1, 0, int.MaxValue }) {
            section.ColumnsSpace = OfficeLength.Emus((long)twips * 635);
            Assert.Equal((long)twips, section.ColumnsSpace?.ToTwips());
        }
        before = WordPartXml.SectionProperties(section).OuterXml;
        Assert.Throws<OverflowException>(() => section.ColumnsSpace = OfficeLength.Emus(((long)int.MinValue - 1) * 635));
        Assert.Equal(before, WordPartXml.SectionProperties(section).OuterXml);
        section.ColumnsSpace = null;
        Assert.Null(section.ColumnsSpace);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(65536)]
    public void ColumnsSpace_NativeSaveRetainsUnsignedTwipLimit(int twips) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
        try {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Invalid native equal-column gap");
            document.Sections[0].ColumnCount = 2;
            document.Sections[0].ColumnsSpace = OfficeLength.Points(twips / 20D);
            Assert.Throws<OfficeConversionException>(() => document.Save(path));
            Assert.False(File.Exists(path));
        } finally { DeleteIfExists(path); }
    }

    private static partial class LegacyDocTestBuilder {
        internal static byte[] CreateIndexedSectionColumnDoc(bool equalWidthOverride, string? fault = null) {
            const string text = "Indexed section columns\r";
            const int sepxOffset = 0x300;
            byte[] tableStream = CreateTableStream(text.Length);
            int fcPlcfSed = tableStream.Length;
            byte[] plc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
            Array.Resize(ref tableStream, tableStream.Length + plc.Length);
            Buffer.BlockCopy(plc, 0, tableStream, fcPlcfSed, plc.Length);
            byte[] wordStream = CreateWordDocumentStream(text, fcPlcfSed: fcPlcfSed, lcbPlcfSed: plc.Length);
            var grpprl = new List<byte>(CreateSectionSepx(columnCount: 2, columnSpacing: 720).Skip(2));
            grpprl.AddRange(new byte[] { 0x05, 0x30, 0 });
            void Indexed(ushort sprm, byte index, ushort value) =>
                grpprl.AddRange(new[] { (byte)sprm, (byte)(sprm >> 8), index, (byte)value, (byte)(value >> 8) });
            Indexed(0xF203, 0, 2500);
            if (fault != "missing-width") Indexed(0xF203, 1, 4000);
            Indexed(0xF204, 0, 360);
            Indexed(0xF203, 0, 3000);
            if (equalWidthOverride) grpprl.AddRange(new byte[] { 0x05, 0x30, 1 });
            if (fault == "invalid-index") Indexed(0xF203, 44, 2000);
            if (fault == "truncated") grpprl.AddRange(new byte[] { 0x03, 0xF2, 0, 0xB8 });
            if (fault == "unused-cache") {
                Indexed(0xF203, 2, 4000);
                Indexed(0xF204, 2, 720);
            }
            byte[] sepx = new byte[grpprl.Count + 2];
            sepx[0] = (byte)grpprl.Count;
            sepx[1] = (byte)(grpprl.Count >> 8);
            grpprl.CopyTo(sepx, 2);
            WriteBytesAt(ref wordStream, sepxOffset, sepx);
            using var package = new MemoryStream();
            using (RootStorage root = RootStorage.Create(package, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen)) {
                WriteStream(root, "WordDocument", wordStream);
                WriteStream(root, "1Table", tableStream);
            }
            return package.ToArray();
        }
    }
}
