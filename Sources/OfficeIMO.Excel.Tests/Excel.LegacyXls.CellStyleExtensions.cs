using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.OpenXml.Internal;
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

    [Fact]
    public void Text_without_its_own_font_keeps_the_font_of_a_cell_whose_color_the_palette_has_no_room_for() {
        using var document = ExcelDocument.Load(new MemoryStream(ReadFixture("ExcelPreservationCorpus/excel-populated-macro.xls")));
        ExcelCell cell = document.Sheets[0].Cell(1, 1);
        cell.RichText(new ExcelRichTextRun("bold ") { Bold = true }, new ExcelRichTextRun("plain"));
        cell.SetFontFamily("Courier New").SetColor(OfficeColor.FromRgb(0x63, 0x76, 0xef));

        using var reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        Assert.Equal("Courier New", reloaded.Sheets[0].Cell(1, 1).GetRichText()[1].FontFamily);
    }

    [Fact]
    public void A_font_that_cannot_be_written_leaves_no_color_for_the_cell_format() {
        byte[] original = ReadFixture("ExcelPreservationCorpus/excel-populated-macro.xls");
        using LegacyXlsLoadResult source = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(original));
        LegacyXlsFontTable fonts = LegacyXlsFontTable.CreatePreserving(source.Document, source.Workbook, ReadRecords(original));
        OfficeXmlNode Font(string underline) {
            byte[] markup = Encoding.UTF8.GetBytes("<font xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><u val=\"" + underline
                + "\"/><color rgb=\"FF6376EF\"/></font>");
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            return new OfficeXmlNode(tree, tree.Root);
        }

        Assert.False(fonts.TryGetCellFormatFontIndex(Font("dotted"), out _, out _));
        Assert.Null(fonts.ExtendedColors!.TakeProperties());
        Assert.True(fonts.TryGetCellFormatFontIndex(Font("single"), out _, out _));
        Assert.NotNull(fonts.ExtendedColors.TakeProperties());
    }

    [Fact]
    public void The_first_extended_color_of_a_workbook_starts_a_block_of_sixteen_records() {
        using var created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Colors");
        for (int row = 1; row <= 56; row++) sheet.Cell(row, 1).SetFillColor(OfficeColor.FromRgb((byte)(row * 4), 17, 99));
        byte[] original = created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        Assert.Empty(Payloads(ReadRecords(original), LegacyXlsStyleExtensions.ChecksumRecord));

        using var document = ExcelDocument.Load(new MemoryStream(original));
        document.Sheets[0].Cell(1, 1).SetFillColor(OfficeColor.FromRgb(0xf1, 0xe2, 0xd3));
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

        IReadOnlyList<BiffRecord> records = ReadRecords(saved);
        ushort[] block = records.SkipWhile(record => record.Type != LegacyXlsStyleExtensions.ChecksumRecord).Skip(1)
            .TakeWhile(record => record.Type == LegacyXlsStyleExtensions.ExtensionRecord).Select(record => BiffRecordReader.ReadUInt16(record.Payload, 14)).ToArray();
        Assert.Equal(16, block.Length);
        Assert.Equal(16, block.Distinct().Count());
        Assert.All(block, index => Assert.InRange(index, 0, Payloads(records, FormatRecord).Length - 1));
        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal("FFF1E2D3", reloaded.Sheets[0].Cell(1, 1).GetStyle().FillColorArgb);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void An_outdated_checksum_is_renewed_only_when_formats_were_just_added(bool added) {
        byte[] original = ReadFixture("ExcelPreservationCorpus/excel-populated-macro.xls");
        byte[] checksum = Assert.Single(Payloads(ReadRecords(original), LegacyXlsStyleExtensions.ChecksumRecord));
        byte[] outdated = (byte[])checksum.Clone();
        byte[] workbook = original;
        if (added) {
            workbook = Save(original, italic: true);
            Replace(workbook, Assert.Single(Payloads(ReadRecords(workbook), LegacyXlsStyleExtensions.ChecksumRecord)), checksum);
        } else {
            // As after a program that changed a format and doesn't know the checksum.
            outdated[16] ^= 0x55;
            Replace(workbook, checksum, outdated);
        }

        IReadOnlyList<BiffRecord> saved = ReadRecords(Save(workbook, italic: false));
        Assert.Equal(added ? LegacyXlsStyleExtensions.BuildChecksum(Payloads(saved, FormatRecord)) : outdated,
            Assert.Single(Payloads(saved, LegacyXlsStyleExtensions.ChecksumRecord)));

        static byte[] Save(byte[] source, bool italic) {
            using var document = ExcelDocument.Load(new MemoryStream(source));
            ExcelCell cell = document.Sheets[0].Cell(1, 1);
            if (italic) cell.SetItalic(); else cell.SetStrikethrough();
            return document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        }

        static void Replace(byte[] file, byte[] value, byte[] replacement) {
            int at = file.AsSpan().IndexOf(value);
            Assert.True(at >= 0);
            replacement.CopyTo(file, at);
        }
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
