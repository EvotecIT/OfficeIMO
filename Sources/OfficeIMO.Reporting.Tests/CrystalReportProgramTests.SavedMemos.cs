using System.Data;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void MemoRowsResolveTextAndKeepEmptyAndMissingValuesDistinct() {
        using var rows = ReadMemoFixture();
        Assert.Equal(new[] { "Items.Note", "Items.Code" }, rows.Columns.Cast<DataColumn>().Select(c => c.ColumnName));
        Assert.Equal(new object[] { "Łódź\r\n文", "", DBNull.Value, "Łódź\r\n文" }, rows.Rows.Cast<DataRow>().Select(r => r[0]));
        Assert.Equal(new[] { 10, 11, 12, 13 }, rows.Rows.Cast<DataRow>().Select(r => (int)r[1]));
    }

    [Theory]
    [InlineData("column")]
    [InlineData("locator")]
    [InlineData("presence")]
    [InlineData("size")]
    [InlineData("offset")]
    [InlineData("alias")]
    [InlineData("terminator")]
    [InlineData("surrogate")]
    [InlineData("embedded")]
    [InlineData("overlap")]
    [InlineData("truncated")]
    [InlineData("surplus")]
    public void UntrustedMemoReferencesCannotChangeTheStoredRecord(string damage) =>
        Assert.Throws<InvalidDataException>(() => ReadMemoFixture(damage));

    [Fact]
    public void MemoReadChargesAliasedTextAndAllDecodedBuffers() {
        const int chars = 20 + 7 * 2;
        const int bytes = 26 * 2 + 4 * (9 + 12) + 30;
        using var exact = ReadMemoFixture(chars: chars, bytes: bytes);
        Assert.Equal(4, exact.Rows.Count);
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadMemoFixture(chars: chars - 1));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadMemoFixture(bytes: bytes - 1));
    }

    private static DataTable ReadMemoFixture(string damage = "", int chars = 2048, int bytes = 4096) {
        var fixture = MemoData(damage);
        var catalog = CrystalSavedIndexCatalog.Read(fixture.Fields, fixture.Metadata, new OfficeLegacyImportLimits(), default);
        using var stream = new MemoryStream(fixture.Rows);
        using var memos = new MemoryStream(fixture.Values);
        return CrystalSavedIndex.Read(stream, catalog, SyntheticFormatKey, new OfficeLegacyImportLimits {
            MaxTextCharacters = chars, MaxResourceBytes = bytes
        }, 0, default, memoStream: memos);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MemoPreflightAndSavedLoadRespectSubreportBoundaries(bool withChild) {
        var fixture = MemoData("");
        byte[] source = [
            .. Record(0x0064, Word(12), new byte[3]), .. Record(0x016d, new byte[32]), .. fixture.Fields,
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(1), Word(1),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. Formula("Saved Data Selection", 23)
        ];
        byte[] metadata = DefinitionStream(fixture.Metadata);
        metadata[5] = 1;
        OfficeCompoundStream[] saved = [
            new("DataSourceManager 0l", metadata), new("SavedRecordsStream 3l", fixture.Rows), new("MemoValuesStream 4l", fixture.Values)
        ];
        using var input = withChild ? UnlinkedParentReport(true, parent: source, saved: saved)
            : new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(source)), .. saved]));
        var options = new CrystalReportOptions { FormatKey = SyntheticFormatKey };
        var entry = ReportEstate.Inspect(input, CrystalReportImport.CreateEstateFormat(options));
        Assert.Equal(4, entry.DeclaredSavedRows);
        Assert.Equal(ReportEstateStatus.DefinitionCompiled, entry.Readiness[ReportOutputs.TabularXlsx].Status);
        input.Position = 0;
        var raw = CrystalReportImport.ExtractSavedRecords(input, options);
        using var rows = raw.CopyData("SavedRecords");
        Assert.Equal("Łódź\r\n文", rows.Rows[3][0]);
        input.Position = 0;
        if (withChild) {
            Assert.Equal("CRYSTAL_SAVED_CATALOG_UNSUPPORTED", entry.SavedDataFinding?.Code);
            Assert.Equal("CRYSTAL_PROFILE_UNSUPPORTED", Assert.Throws<ReportException>(() => CrystalReportImport.Load(input, options, true)).Code);
        } else {
            Assert.Null(entry.SavedDataFinding);
            var report = CrystalReportImport.Load(input, options, true);
            using var table = report.Compile(ReportOutputs.TabularXlsx).Prepare(new ReportRunOptions()).Run().CopyData("Records");
            Assert.Equal(rows.Rows.Cast<DataRow>().Select(row => row[0]), table.Rows.Cast<DataRow>().Select(row => row[0]));
        }
    }

    [Fact]
    public void ADeclaredMemoSpanRequiresCorrespondingBatches() {
        var fields = Field("Code", CrystalSavedFieldType.Int32);
        var column = Saved(7, Saved(0x41, Saved(0x40, Reference("Items.Code", 0, 0), Word(0)), Word(0), Word(1)));
        byte[] Metadata(int memo) => [.. column, .. Saved(0x2d, Word(5), new byte[4], Dword(1), new byte[12], Dword(3),
            Word(0x900), Dword(memo), new byte[20], Dword(24), new byte[20], Dword(10), new byte[8],
            Word(1), new byte[6], Saved(0x6d, Dword(1), Dword(5), Dword(0), Dword(24), Word(0)))];
        var limits = new OfficeLegacyImportLimits();
        Assert.Throws<InvalidDataException>(() => CrystalSavedIndexCatalog.Read(fields, Metadata(4), limits, default));
        Assert.Equal(1, CrystalSavedIndexCatalog.Read(fields, Metadata(0), limits, default).RecordCount);
    }

    private static (byte[] Fields, byte[] Metadata, byte[] Rows, byte[] Values) MemoData(string damage) {
        static byte[] Little(int value) => Enumerable.Reverse(Dword(value)).ToArray();
        static byte[] Encode(byte[] data, int first, int second, int third) =>
            Encrypt(OfficeZlibCodec.Compress(data), SyntheticFormatKey, [.. Little(first), .. Little(second), .. Little(third), .. Little(0)]);
        static byte[] Header(byte kind, int width, int capacity) =>
            [kind, 0, .. Little(4), .. Little(width), .. Little(capacity), .. new byte[12]];
        static byte[] Batch(int width, int offset, int length) =>
            Saved(0x6d, Dword(4), Dword(width), Dword(offset), Dword(length), new byte[12]);
        static byte[] Column(string name, int ordinal, int inline, int offset) =>
            Saved(7, Saved(0x41, Saved(0x40, Reference(name, 0, ordinal), Word(inline)), Word(0), Word(offset)));
        static byte[] Entry(int column, int start, int length) => [.. Little(column), .. Little(start), .. Little(length)];

        byte[] data = Encode([.. Header(2, 9, 1000), 3, .. Little(damage == "locator" ? 1 : 0), .. Little(10),
            3, .. Little(0), .. Little(11), damage == "presence" ? (byte)3 : (byte)2, .. Little(0), .. Little(12),
            3, .. Little(0), .. Little(13)], 1000, 4, 9);
        byte[] index = Encode([.. Header(3, 12, 853), .. Entry(damage == "column" ? 1 : 0, 0, 16),
            .. Entry(0, damage == "offset" ? 21 : 20, 2), .. Entry(0, 26, 0),
            .. Entry(0, damage == "overlap" ? 2 : 0, damage == "alias" ? 14 : 16)], 853, 4, 12);
        byte[] payload = [.. Little(damage == "size" ? 14 : 16), .. Encoding.Unicode.GetBytes("Łódź\r\n文\0"),
            .. Little(2), 0, 0, .. Little(0)];
        if (damage == "terminator") payload[18] = 65;
        if (damage == "surrogate") payload[5] = 0xd8;
        if (damage == "embedded") payload[4] = payload[5] = 0;
        byte[] values = Encode(damage == "surplus" ? [.. payload, 0] : payload, 1, 12, 12);
        byte[] empty = [.. Dword(0), 8, .. new byte[9]];
        byte[] directory = Saved(0x2d, Word(9), Word(1), Word(0), Dword(4), new byte[12],
            Dword(3), Word(0x900), Dword(4), Word(0x900), Dword(0), Word(0x900), Dword(0), Word(0x900), Word(0),
            Dword(0), Dword(data.Length + index.Length), new byte[20], Dword(values.Length), new byte[8],
            Word(2), Word(0), Word(0), Word(1), Batch(9, 0, data.Length), Batch(12, data.Length, index.Length),
            Batch(0, 0, values.Length), empty, empty);
        return ([.. Field("Note", CrystalSavedFieldType.Memo), .. Field("Code", CrystalSavedFieldType.Int32)],
            [.. Column("Items.Note", 0, 65535, 1), .. Column("Items.Code", 1, 0, 5), .. directory],
            [.. data, .. index], damage == "truncated" ? values.Take(values.Length - 1).ToArray() : values);
    }
}
