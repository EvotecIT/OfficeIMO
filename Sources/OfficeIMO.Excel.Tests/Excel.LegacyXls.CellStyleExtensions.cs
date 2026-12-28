using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Write;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyCellStyleExtensionTests {
    private const ushort FormatRecord = 0x00e0;

    public static IEnumerable<object[]> ExcelWorkbooks() => new[] {
        "ExcelPreservationCorpus/excel-populated-macro.xls",
        "LegacyXlsCorpus/excel-com-generated/analytics.xls",
        "LegacyXlsCorpus/excel-com-generated/features.xls",
        "LegacyXlsCorpus/excel-com-generated/objects.xls",
        "SpreadsheetDateSerialCorpus/serials-1900.xls"
    }.Select(name => new object[] { name });

    [Theory]
    [MemberData(nameof(ExcelWorkbooks))]
    public void The_checksum_of_the_cell_formats_is_the_one_Excel_writes(string fixture) {
        IReadOnlyList<BiffRecord> records = ReadRecords(ReadFixture(fixture));
        Assert.Equal(Assert.Single(records, record => record.Type == LegacyXlsStyleExtensions.ChecksumRecord).Payload,
            LegacyXlsStyleExtensions.BuildChecksum(records.Where(record => record.Type == FormatRecord).Select(record => record.Payload)));
    }

    [Theory]
    [MemberData(nameof(ExcelWorkbooks))]
    public void A_new_cell_format_renews_the_checksum_so_Excel_keeps_the_extended_colors_of_the_others(string fixture) {
        byte[] original = ReadFixture(fixture);
        using var document = ExcelDocument.Load(new MemoryStream(original));
        document.Sheets[0].Cell(1, 1).SetFillColor(OfficeColor.FromRgb(255, 0, 0)).SetItalic();
        IReadOnlyList<BiffRecord> before = ReadRecords(original);
        IReadOnlyList<BiffRecord> after = ReadRecords(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

        byte[][] formats = Payloads(after, FormatRecord);
        Assert.True(formats.Length > Payloads(before, FormatRecord).Length);
        Assert.Equal(LegacyXlsStyleExtensions.BuildChecksum(formats), Assert.Single(Payloads(after, LegacyXlsStyleExtensions.ChecksumRecord)));
        byte[][] extensions = Payloads(before, LegacyXlsStyleExtensions.ExtensionRecord);
        Assert.Equal(extensions, Payloads(after, LegacyXlsStyleExtensions.ExtensionRecord).Take(extensions.Length));
    }

    [Fact]
    public void A_color_the_palette_has_no_room_for_is_kept_in_the_extension_of_its_cell_format() {
        // The charts of the workbook can use any palette color, so every slot is taken.
        byte[] original = ReadFixture("ExcelPreservationCorpus/excel-populated-macro.xls");
        using var document = ExcelDocument.Load(new MemoryStream(original));
        OfficeColor text = OfficeColor.FromRgb(0x63, 0x76, 0xef), fill = OfficeColor.FromRgb(0xf1, 0xe2, 0xd3);
        document.Sheets[0].Cell(1, 1).SetColor(text).SetFillColor(fill);
        document.Sheets[0].Cell(2, 1).SetColor(text).SetFillColor(fill);
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        ExcelCellStyleInfo style = reloaded.Sheets[0].Cell(1, 1).GetStyle();
        Assert.Equal("FF6376EF", style.FontColorArgb);
        Assert.Equal("FFF1E2D3", style.FillColorArgb);
        IReadOnlyList<BiffRecord> before = ReadRecords(original), after = ReadRecords(saved);
        // The workbook has the default palette, which the copy states.
        Assert.Empty(Payloads(before, 0x0092));
        byte[] palette = Assert.Single(Payloads(after, 0x0092));
        Assert.Equal(BiffColorPalette.DefaultPaletteColors,
            Enumerable.Range(0, 56).Select(slot => $"FF{palette[2 + slot * 4]:X2}{palette[3 + slot * 4]:X2}{palette[4 + slot * 4]:X2}"));

        byte[][] formats = Payloads(after, FormatRecord);
        byte[][] added = Payloads(after, LegacyXlsStyleExtensions.ExtensionRecord).Skip(Payloads(before, LegacyXlsStyleExtensions.ExtensionRecord).Length).ToArray();
        Assert.NotEmpty(added);
        Assert.All(added, extension => {
            ushort index = BiffRecordReader.ReadUInt16(extension, 14);
            Assert.InRange(index, Payloads(before, FormatRecord).Length, formats.Length - 1);
            Assert.NotEqual(0, formats[index][LegacyXlsStyleExtensions.ExtendedFormatFlagOffset] & LegacyXlsStyleExtensions.ExtendedFormatFlag);
        });
        Assert.Equal(LegacyXlsStyleExtensions.BuildChecksum(formats), Assert.Single(Payloads(after, LegacyXlsStyleExtensions.ChecksumRecord)));
    }

    private static byte[] ReadFixture(string name) =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", name.Replace('/', Path.DirectorySeparatorChar)));

    private static byte[][] Payloads(IReadOnlyList<BiffRecord> records, ushort type) =>
        records.Where(record => record.Type == type).Select(record => record.Payload).ToArray();

    private static IReadOnlyList<BiffRecord> ReadRecords(byte[] workbook) {
        Assert.True(OfficeCompoundFileReader.TryRead(workbook, out OfficeCompoundFile? compound, out string? error), error);
        return BiffRecordReader.ReadRecords(compound!.Streams["Workbook"], new());
    }
}
