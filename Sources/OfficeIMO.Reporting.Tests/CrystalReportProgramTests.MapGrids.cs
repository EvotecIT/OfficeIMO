using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void XiMapAxesAndAmountsStayLocalToTheMap(int dimensions) {
        using var native = MapGridReport(dimensions);
        var definition = CrystalReport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("West", 7.5m, "Zulu", 2);
        rows.Rows.Add("East", 3.5m, "Beta", 1);
        rows.Rows.Add("East", 5.0m, "Alpha", 2);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.Xml | ReportOutputs.ExcelData).Prepare(options).Run();
        using var selected = result.CopyData("Records");
        Assert.Equal(dimensions == 1 ? new[] { "Beta", "Alpha", "Zulu" } : new[] { "Zulu", "Beta", "Alpha" },
            selected.Rows.Cast<DataRow>().Select(row => (string)row["Accounts.City"]));
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var data = XDocument.Load(xml);
        Assert.Empty(data.Descendants("Summary"));
        Assert.Equal(dimensions == 1 ? new[] { "East", "West" } : Array.Empty<string>(),
            data.Descendants("Group").Select(item => (string?)item.Attribute("key")));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
    }

    [Theory]
    [InlineData("label")]
    [InlineData("order")]
    [InlineData("scope")]
    [InlineData("closing")]
    [InlineData("operand")]
    public void XiMapGridRejectsUnboundReferencesAndMalformedBoundaries(string mutation) {
        using var native = MapGridReport(2, mutation);
        var failure = Assert.Throws<NotSupportedException>(() => CrystalReport.Load(native));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.IsType<ReportException>(failure.InnerException).Code);
    }

    private static MemoryStream MapGridReport(int dimensions, string mutation = "") {
        bool grouped = dimensions == 1;
        string[] fields = [GroupField, "Accounts.City"];
        const string amount = "Accounts.Amount";
        byte[] MapLabel(int id) => Record(0x0079, Record(0x0071, Dword(1), Word(11), Word(255), Dword(1),
            [0, 0, 1], Word(0xfffe)), Word(0x0300), [(byte)(id - 1), 0, 0, 0, 1, 0]);
        byte[] Order(int id, string field, int index) => Formula($"Detail Value Grid #{id} Order", 5,
            "if IsNull ({" + field + "})\r\nthen 2\r\nelse 2", [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8],
            Reference(field, 0, index), [0, 0, 1, .. new byte[16]]);
        byte[] contents = [
            .. Definition(Record(0x0064, Word(11), new byte[3]), groupLayout: [], groupName: grouped ? DeferredLabel(0) : [],
                groupOrder: grouped ? null : []),
            .. Field("Amount", CrystalSavedFieldType.Currency), .. Field("City", CrystalSavedFieldType.String),
            .. Field("Units", CrystalSavedFieldType.Int32),
            .. Calculated("Value", "{Accounts.Amount} * {Accounts.Units}", CrystalSavedFieldType.Currency, false, true,
                [Reference(amount, 0, 1), Reference("Accounts.Units", 0, 3)]),
            .. Enumerable.Range(0, dimensions).SelectMany(i => Order(i + 3, fields[i], 2 * i)),
            .. Calculated("City", "{Accounts.City}", CrystalSavedFieldType.String, false, true, [Reference("Accounts.City", 0, 2)]),
            .. Enumerable.Range(0, dimensions).SelectMany(i => MapLabel(i + 3)),
            .. Record(0x00b6, Record(0x00b3, Record(0x00ae, Record(0x009e, new byte[16]))), new byte[4]),
            .. Record(0x00be, new byte[4]), .. Record(0x00fd, [1]), .. Record(0x00ed, [1]), .. Record(0x0009, new byte[32]),
            .. Record(0x0119, [1]), .. Record(0x011c, [0, 0, 0], Word(grouped ? 3 : 1)),
            .. Record(0x0126, Dword(1), Dword(dimensions), Dword(1), Word(1), new byte[8], Word(1), Word(0), Word(0xffff)),
            .. Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(7), Word(8), Dword(1), [0], Dword(8)),
                new byte[4], grouped ? Reference(amount, 0, 1) : Reference("@Value", 1, mutation == "operand" ? 0 : 5),
                Reference(string.Empty, 0, 0xffff), new byte[4]), Word(mutation == "scope" ? 1 : 2), Word(0)),
            .. Enumerable.Range(0, dimensions).SelectMany(i => Group((grouped ? 7 : 6) + i + (mutation == "order" ? 1 : 0),
                field: fields[i], fieldOrdinal: 2 * i, compact: true, groupLabel: ($"Group #{i + 3} Name", grouped ? 1 : mutation == "label" ? 0 : i),
                orderName: $"@Detail Value Grid #{i + 3} Order").Concat(Record(0x00e6))),
            .. Record(0x013f, Word(0)), .. Record(0x0140), .. Record(0x013f, Word(0)), .. Record(0x0140),
            .. Record(0x0127), .. Record(0x011d), .. Record(0x011b, [1]),
            .. grouped ? Record(0x012a, new byte[14]) : Record(0x012d, Word(1), Word(1)),
            .. Record(0x011a), .. Record(0x00b7, mutation == "closing" ? [1] : []),
            .. grouped ? Group(1, compact: true).Concat(Record(0x00e6)) : Array.Empty<byte>()
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents))]));
    }
}
