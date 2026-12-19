using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(0)]
    [InlineData(33120)]
    [InlineData(63143)]
    [InlineData(86399)]
    [InlineData(86400)]
    [InlineData(-1)]
    public void StoredTimestampsUseWholeSecondsWithoutRollingIntoAnotherDay(int seconds) {
        static byte[] Little(int value) => Enumerable.Reverse(Dword(value)).ToArray();
        const int width = 9;
        byte[] iv = [232, 3, 0, 0, 1, 0, 0, 0, width, 0, 0, 0, 0, 0, 0, 0];
        byte[] logical = [2, 0, 1, 0, 0, 0, width, 0, 0, 0, 232, 3, 0, 0, .. new byte[6], 1,
            .. Little(1721425 + 738886), .. Little(seconds)];
        byte[] encrypted = Encrypt(OfficeZlibCodec.Compress(logical), SyntheticFormatKey, iv);
        var limits = new LegacyImportLimits();
        byte[] batch = Saved(0x6d, Dword(1), Dword(width), Dword(0), Dword(encrypted.Length), Word(0));
        var catalog = CrystalSavedIndexCatalog.Read(Field("When", CrystalSavedFieldType.DateTime), [
            .. Saved(7, Saved(0x41, Saved(0x40, Reference("Items.When", 0, 0), Word(0)), Word(0), Word(1))),
            .. Saved(0x2d, Word(width), new byte[4], Dword(1), new byte[12], Dword(3), new byte[26],
                Dword(encrypted.Length), new byte[32], Word(1), new byte[6], batch)
        ], limits, default);
        using var snapshot = new MemoryStream(encrypted);
        DataTable Read() => CrystalSavedIndex.Read(snapshot, catalog, SyntheticFormatKey, limits, 0, default);
        if (seconds is < 0 or >= 86400) {
            Assert.Throws<NotSupportedException>(Read);
            return;
        }
        using var rows = Read();
        var actual = Assert.IsType<DateTime>(rows.Rows[0][0]);
        Assert.Equal(new DateTime(2024, 1, 2).AddSeconds(seconds), actual);
        Assert.Equal(DateTimeKind.Unspecified, actual.Kind);
    }

    [Fact]
    public void MonthlyChartRowsKeepSecondsAndAnOptionalNumberDoesNotFilterTheDataset() {
        using var native = MonthlyReport();
        var report = CrystalReport.Load(native);
        var prompt = Assert.Single(report.Parameters);
        Assert.True(prompt.IsOptional);
        Assert.Equal(typeof(double), prompt.ValueType);
        using var rows = report.CreateDataTable("Records");
        var first = new DateTime(2024, 1, 2, 9, 12, 27);
        rows.Rows.Add(first.AddMonths(1), 8);
        rows.Rows.Add(first, 9);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var plan = report.Compile(ReportOutputs.ExcelData);
        var result = plan.Prepare(options).Run();
        using var table = result.CopyData("Records");
        Assert.Equal(first, table.Rows[0][GroupField]);
        Assert.Equal(8, table.Rows[1]["Accounts.Units"]);
        options.Parameters.Set("Amount", 12d);
        using var supplied = plan.Prepare(options).Run().CopyData("Records");
        Assert.Equal(2, supplied.Rows.Count);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf)).Code);

        using var xlsx = new MemoryStream();
        result.SaveAsTabularXlsx(xlsx);
        xlsx.Position = 0;
        using var workbook = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var cell = Assert.Single(XDocument.Load(sheet).Descendants(ns + "c"), entry => (string?)entry.Attribute("r") == "A2");
        Assert.Equal(first.ToOADate(), double.Parse(cell.Element(ns + "v")!.Value, CultureInfo.InvariantCulture), 8);
    }

    [Theory]
    [InlineData("label")]
    [InlineData("order")]
    [InlineData("interval")]
    [InlineData("measure")]
    [InlineData("prompt")]
    [InlineData("directory")]
    public void MonthlyChartRequiresQualifiedScopeAndScalarParameters(string mutation) {
        using var native = MonthlyReport(mutation);
        var failure = Assert.Throws<NotSupportedException>(() => CrystalReport.Load(native));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.IsType<ReportException>(failure.InnerException).Code);
    }

    [Fact]
    public void SingleSummaryInAnOrdinaryChartDoesNotDeclareAMonthlyGroup() {
        var definition = Compile([
            .. Definition(Record(0x0064, Word(14), new byte[3])),
            .. Record(0x00b4, Record(0x00b3, Record(0x00ae)), new byte[4]),
            .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0009),
            .. Record(0x0128), .. Record(0x011c, [0, 0, 0], Word(1)),
            .. Record(0x0126, Dword(1), Dword(1), Dword(1), Word(1), new byte[8], Word(1), Word(0), Word(0xffff)),
            .. Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(3), Word(4), Dword(1), [0], Dword(4)),
                [6, 0, 0, 0], Reference(GroupField, 0, 0), Reference("", 0, 0xffff), new byte[4]), Word(2), Word(0)),
            .. Group(1), .. Record(0x00e6),
            .. Record(0x013f, Word(0)), .. Record(0x0140), .. Record(0x013f, Word(0)), .. Record(0x0140),
            .. Record(0x0127), .. Record(0x011d), .. Record(0x0121, [1]), .. Record(0x0129), .. Record(0x00b5)
        ]);
        Assert.Equal(GroupField, definition.Dataset.Execution?.Group?.Field);
        Assert.Empty(definition.ChartGrids);
    }

    private static MemoryStream MonthlyReport(string mutation = "") {
        byte[] parameter = Record(0x007a,
            Record(0x0071, Name("Amount"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            Word(0), Name(""), Word(0), Reference("", 0, 0xffff), [6], Word(0), Word(0), new byte[16],
            [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, 32).ToArray(),
            [0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1], Name("Amount"), new byte[8], [0], Name(""),
            Name("crobj://{11111111-2222-2222-2222-222222222222}"), [0, 0, 0, mutation == "prompt" ? (byte)0 : (byte)1]);
        parameter[3] = 1;
        byte[] options = Record(0x0160, [0, 1, 2], new byte[7], [1], new byte[5], [1], new byte[7], [1], new byte[11], [1, 0, 1], new byte[6]);
        byte[] contents = [
            .. Definition(Record(0x0064, Word(14), new byte[3]), groupLayout: [], regionType: CrystalSavedFieldType.DateTime, reportOptions: options,
                promptDirectory: [.. Dword(0), .. Dword(8), .. Dword(8), .. Dword(8), .. new byte[8], .. Dword(16), .. Dword(0)]),
            .. Field("Units", CrystalSavedFieldType.Int32), .. parameter,
            .. Formula("Detail Value Grid #3 Order", 5, "if IsNull ({" + GroupField + "})\r\nthen 2\r\nelse 2",
                [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference(GroupField, 0, 0), [0, 0, 1, .. new byte[16]]),
            .. Record(0x0079, Record(0x0071, Dword(1), Word(11), Word(64), Dword(1), [0, 0, 0], Word(128)),
                Word(0x0300), [2, 0, 0, 0, 1, 0]),
            .. Record(0x00b4, Record(0x00b3, Record(0x00ae)), new byte[4]),
            .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0009),
            .. Record(0x0128), .. Record(0x011c, [0, 0, 0], Word(1)),
            .. Record(0x0126, Dword(1), Dword(1), Dword(1), Word(mutation == "directory" ? 2 : 1), new byte[8], Word(1), Word(0), Word(0xffff)),
            .. Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(6), Word(8), Dword(1), [0], Dword(8)),
                new byte[4], mutation == "measure" ? Reference(GroupField, 0, 0) : Reference("Accounts.Units", 0, 1),
                Reference("", 0, 0xffff), new byte[4]), Word(2), Word(0)),
            .. Group(mutation == "order" ? 1 : 6, interval: mutation == "interval" ? (byte)0 : (byte)4,
                groupLabel: ("Group #3 Name", mutation == "label" ? 0 : 1), orderName: "@Detail Value Grid #3 Order"),
            .. Record(0x00e6), .. Record(0x013f, Word(0)), .. Record(0x0140), .. Record(0x013f, Word(0)), .. Record(0x0140),
            .. Record(0x0127), .. Record(0x011d), .. Record(0x0121, [1]), .. Record(0x0129), .. Record(0x00b5),
            .. Group(1, interval: 4), .. Record(0x00e6),
            .. Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(6), Word(8), Dword(1), [0], Dword(8)),
                new byte[4], Reference("Accounts.Units", 0, 1), Reference("", 0, 0xffff), new byte[4]), Word(1), Word(0))
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents)),
            new OfficeCompoundStream("PromptManager", new byte[16])]));
    }
}
