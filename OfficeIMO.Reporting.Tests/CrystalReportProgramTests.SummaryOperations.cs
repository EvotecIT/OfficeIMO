using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string SummaryAmount = "Accounts.Amount";
    private const string SummaryIdentifier = "Accounts.Identifier";
    private const string SummaryStatus = "Accounts.Status";

    [Fact]
    public void CrystalFourteenSummariesUseSelectedValuesAndPreserveResultTypes() {
        var definition = ReadSummaryOperationsReport();
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(SummaryAmount, typeof(double));
        rows.Columns.Add(SummaryIdentifier, typeof(int));
        rows.Columns.Add(SummaryStatus, typeof(string));
        rows.Rows.Add("A", 2d, 7, "Live");
        rows.Rows.Add("B", 8d, 7, "Live");
        rows.Rows.Add("A", 6d, 7, "Live");
        rows.Rows.Add("A", DBNull.Value, 8, "Live");
        rows.Rows.Add("A", DBNull.Value, DBNull.Value, "Live");
        rows.Rows.Add("B", 1000d, 100, "Skip");

        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.DataXml);
        var result = plan.Prepare(new ReportRunOptions { Data = { ["Records"] = rows } }).Run();
        Assert.Equal(new[] { 3, 1 }, Assert.Single(result.Pages).Items.OfType<PlacedReportText>()
            .Select(text => Assert.IsType<int>(text.ScalarValue)));
        var data = ReadDataset(result);
        Assert.Equal(5, data.Element("Rows")!.Elements("Row").Count());
        var groups = data.Descendants("Group").ToArray();
        Assert.Equal(new[] { "A", "B" }, groups.Select(group => (string?)group.Attribute("key")));
        AssertSummaries(groups[0], average: 4, minimum: 2, maximum: 6, deviation: Math.Sqrt(8), count: 3, distinct: 2);
        AssertSummaries(groups[1], average: 8, minimum: 8, maximum: 8, deviation: null, count: 1, distinct: 1);
        AssertSummaries(data, average: 16d / 3, minimum: 2, maximum: 8, deviation: Math.Sqrt(28d / 3), count: 4, distinct: 2);
        Assert.Equal(9d, (double)CalculatedAverage(groups[0]));
        Assert.Equal(13d, (double)CalculatedAverage(groups[1]));

        using var empty = rows.Clone();
        var noRows = plan.Prepare(new ReportRunOptions { Data = { ["Records"] = empty } }).Run();
        var emptyData = ReadDataset(noRows);
        Assert.Empty(emptyData.Descendants("Group"));
        AssertSummaries(emptyData, average: null, minimum: null, maximum: null, deviation: null, count: 0, distinct: 0);

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Block));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION"
            && item.Message.IndexOf("Count of " + SummaryIdentifier, StringComparison.Ordinal) >= 0);
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());

        static XElement CalculatedAverage(XElement group) => Assert.Single(group.Descendants("Summary"),
            summary => (string?)summary.Attribute("field") == "@Adjusted amount" && (string?)summary.Attribute("operation") == "average");

        static XElement ReadDataset(ReportResult report) {
            using var stream = new MemoryStream();
            report.SaveAsDataXml(stream);
            stream.Position = 0;
            return Assert.Single(XDocument.Load(stream).Descendants("Dataset"));
        }

        static void AssertSummaries(XElement scope, double? average, double? minimum, double? maximum, double? deviation,
            int count, int distinct) {
            Assert.Collection(scope.Element("Summaries")!.Elements("Summary").Where(summary =>
                    (string?)summary.Attribute("field") != "@Adjusted amount"),
                value => Numeric(value, "average", average),
                value => Numeric(value, "standardDeviation", deviation),
                value => Numeric(value, "minimum", minimum),
                value => Numeric(value, "maximum", maximum),
                value => Integer(value, "count", count),
                value => Integer(value, "distinctCount", distinct));
        }

        static void Numeric(XElement value, string operation, double? expected) {
            Assert.Equal(operation, (string?)value.Attribute("operation"));
            Assert.Equal(SummaryAmount, (string?)value.Attribute("field"));
            Assert.Equal(expected.HasValue ? "double" : "null", (string?)value.Attribute("type"));
            if (expected is double number) Assert.Equal(number, (double)value, 12);
            else Assert.Empty(value.Value);
        }

        static void Integer(XElement value, string operation, int expected) {
            Assert.Equal(operation, (string?)value.Attribute("operation"));
            Assert.Equal(SummaryIdentifier, (string?)value.Attribute("field"));
            Assert.Equal("int32", (string?)value.Attribute("type"));
            Assert.Equal(expected, (int)value);
        }
    }

    [Theory]
    [InlineData(new double[] { 9e307, 9e307, -9e307, -9e307 }, 0d, 1e307, 10.392304845413264)]
    [InlineData(new double[] { 9e307, 9e307, -9e307, -9e307, 5 * double.Epsilon }, double.Epsilon, 1e307, 9d)]
    [InlineData(new double[] { -2d, -2d, 0d, 2d, 2d }, 0d, 1d, 2d)]
    [InlineData(new double[] { 1e16, 1d, -1e16 }, 1d / 3d, 1e16, 1d)]
    public void CrystalFourteenNumberSummariesPreserveCancellationAndFiniteDeviation(
        double[] amounts, double average, double deviationUnits, double scaledDeviation) {
        var definition = ReadSummaryOperationsReport();
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(SummaryAmount, typeof(double));
        rows.Columns.Add(SummaryIdentifier, typeof(int));
        rows.Columns.Add(SummaryStatus, typeof(string));
        for (int i = 0; i < amounts.Length; i++) rows.Rows.Add("A", amounts[i], i, "Live");
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions { Data = { ["Records"] = rows } }).Run();
        using var stream = new MemoryStream();
        result.SaveAsDataXml(stream);
        stream.Position = 0;
        var reportSummaries = Assert.Single(XDocument.Load(stream).Descendants("Dataset")).Element("Summaries")!;
        Assert.Equal(average, (double)Assert.Single(reportSummaries.Elements(), value => (string?)value.Attribute("operation") == "average"));
        double deviation = (double)Assert.Single(reportSummaries.Elements(), value => (string?)value.Attribute("operation") == "standardDeviation");
        Assert.Equal(scaledDeviation, deviation / deviationUnits, 12);
    }

    [Fact]
    public void CrystalFourteenCountRejectsNumberSizedResultMetadata() {
        var error = Assert.Throws<ReportException>(() => ReadSummaryOperationsReport(countWidth: 8));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Summary type metadata", error.Message);
    }

    private static ReportDefinition ReadSummaryOperationsReport(int countWidth = 4) {
        var unset = Reference(string.Empty, 0, 0xffff);
        var count = Reference("Count of " + SummaryIdentifier, 2, 4);
        byte[] footer = [
            .. Record(0x009f, NativeTextGeometry(2200, 250), count, new byte[6], Word(4), [2]),
            .. NativeTextProperties(true, unset, left: 0, top: 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset), .. Record(0x00f9),
            .. Record(0x00f9, Record(0x00f8, Word(0), [1], Word(1), Word(1), Word(0), [9, 0], Word(0), [0],
                Name(","), Name("."), Name(string.Empty), Word(0), new byte[4], Name("<Default Format>")), UnsetTextReferences(14)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        return ReadGroupCaption(inHeader: false, footerObject: footer, producerMajor: 14,
            recordSelection: Formula("Record Selection", 1, "{" + SummaryStatus + "} = \"Live\"",
                dependency: Reference(SummaryStatus, 0, 3), flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]),
            extraProgram: [.. Field("Amount", CrystalSavedFieldType.Number), .. Field("Identifier", CrystalSavedFieldType.Int32),
                .. Field("Status", CrystalSavedFieldType.String),
                .. Calculated("Adjusted amount", "{" + SummaryAmount + "} + 5", CrystalSavedFieldType.Number, false, true,
                    [Reference(SummaryAmount, 0, 1)]),
                .. Summaries(1), .. Summaries(0), .. Summary(1, "@Adjusted amount", 6, 6, 8, 1, pool: 1)]);

        byte[] Summaries(int level) => [
            .. Summary(1, SummaryAmount, 1, 6, 8, level), .. Summary(3, SummaryAmount, 1, 6, 8, level),
            .. Summary(5, SummaryAmount, 1, 6, 8, level), .. Summary(4, SummaryAmount, 1, 6, 8, level),
            .. Summary(6, SummaryIdentifier, 2, 4, countWidth, level), .. Summary(9, SummaryIdentifier, 2, 4, 4, level)
        ];

        static byte[] Summary(byte operation, string field, int ordinal, byte type, int width, int level, byte pool = 0) => Record(0x007f,
            Record(0x007e, Record(0x0071, Dword(1), Word(type), Word(width), Dword(1), [0], Dword(width)),
                [operation, 0, 0, 0], Reference(field, pool, ordinal), Reference(string.Empty, 0, 0xffff), new byte[4]),
            Word(1), Word(level));
    }
}
