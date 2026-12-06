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
        var result = plan.Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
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
        var noRows = plan.Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = empty } }).Run();
        var emptyData = ReadDataset(noRows);
        Assert.Empty(emptyData.Descendants("Group"));
        AssertSummaries(emptyData, average: null, minimum: null, maximum: null, deviation: null, count: 0, distinct: 0);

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
    [InlineData(false)]
    [InlineData(true)]
    public void CrystalFourteenRdlExportsEditableAggregatesInTheirOriginalScopes(bool integerAlias) {
        var definition = ReadSummaryOperationsReport(printAllSummaries: true, integerAlias: integerAlias);
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        XDocument doc;
        try {
            string path = Path.Combine(folder, "summaries.rdlc");
            File.WriteAllText(path, "Existing definition");
            var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, path, OfficeConversionLossPolicy.Block));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SUMMARY_PRECISION");
            Assert.Equal("Existing definition", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(folder)));

            var report = RdlReport.Save(definition, path, OfficeConversionLossPolicy.Allow);
            Assert.Contains(report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SUMMARY_PRECISION"
                && item.LossKind == OfficeConversionLossKind.Approximation);
            Assert.Equal(path, Assert.Single(Directory.GetFiles(folder)));
            doc = XDocument.Load(path);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
        var ns = doc.Root!.Name.Namespace;
        var group = Assert.Single(doc.Descendants(ns + "Group"), element => element.Element(ns + "GroupExpressions") is not null);
        string groupName = (string)group.Attribute("Name")!;
        var values = doc.Descendants(ns + "TextRun").Elements(ns + "Value").Select(value => value.Value).ToArray();
        foreach (string scope in new[] { groupName, "Records" }) {
            string amount = $"Fields!Accounts_Amount.Value, \"{scope}\"";
            string identifier = $"Fields!Accounts_Identifier.Value, \"{scope}\"";
            Assert.Contains($"=Avg({amount})", values);
            Assert.Contains($"=If(Count({amount}) < 2, Nothing, CObj(StDev({amount})))", values);
            Assert.Contains($"=Min({amount})", values);
            Assert.Contains($"=Max({amount})", values);
            Assert.Contains($"=Count({identifier})", values);
            Assert.Contains($"=CountDistinct({identifier})", values);
        }
        var calculated = Assert.Single(values, value => value.StartsWith("=Avg((Function", StringComparison.Ordinal));
        Assert.Contains("CDbl(", calculated);
        Assert.Contains(integerAlias ? "Fields!Accounts_Identifier.Value" : "5R", calculated);
        Assert.EndsWith($", \"{groupName}\")", calculated);
    }

    [Fact]
    public void CrystalFourteenRdlExtremumAloneReportsTheFiniteNumberContract() {
        var definition = ReadSummaryOperationsReport(groupSummaryIndex: 2);
        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_RANGE"
            && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.DoesNotContain(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SUMMARY_PRECISION");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CrystalNumericSwitchAverageExportsNumericBranchesAndKeepsEagerNullSemantics(bool eagerField) {
        var report = ReadSummaryOperationsReport(printAllSummaries: true, numericSwitch: eagerField);
        using var rows = new DataTable();
        foreach (var column in Assert.Single(report.Datasets).FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add("A", 1d, 7, "Live");
        rows.Rows.Add("B", DBNull.Value, 7, "Live");
        rows.Rows.Add("C", 5d, 9, "Live");
        rows.Rows.Add("D", 12d, 1, "Live");
        rows.Rows.Add("E", 12d, DBNull.Value, "Live");
        var result = report.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        using var data = new MemoryStream();
        result.SaveAsDataXml(data);
        data.Position = 0;
        var averages = XDocument.Load(data).Descendants("Group").Select(group => Assert.Single(group.Descendants("Summary"),
            summary => (string?)summary.Attribute("field") == "@Adjusted amount"))
            .Select(summary => (string?)summary.Attribute("type") == "double" ? (double?)summary : null);
        Assert.Equal(new double?[] { 10, eagerField ? null : 10, eagerField ? 5 : 6, 3, null }, averages);

        using var rdl = new MemoryStream();
        RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        string formula = Assert.Single(document.Descendants(ns + "TextRun").Elements(ns + "Value")
            .Select(value => value.Value), value => value.StartsWith("=Avg((Function", StringComparison.Ordinal));
        Assert.Contains("Fields!Accounts_Identifier.Value", formula);
        Assert.Contains(eagerField ? "System.Array.Exists" : "New Double()", formula);
        Assert.Contains(eagerField ? "Fields!Accounts_Amount.Value" : "10R, 99R, 6R", formula);
        Assert.Contains("CType(Nothing, Object)", formula);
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
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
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

    [Fact]
    public void CrystalFourteenSummaryFontPreservesTheLogicalNameAndReportsPortableMetrics() {
        var definition = ReadSummaryOperationsReport(useShellDialogFont: true);
        Assert.Empty(definition.Compile(ReportOutputs.DataXml).Diagnostics);
        var blocked = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_FONT_SUBSTITUTION", blocked.Code);
        Assert.Contains("MS Shell Dlg", blocked.Message);

        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(SummaryAmount, typeof(double));
        rows.Columns.Add(SummaryIdentifier, typeof(int));
        rows.Columns.Add(SummaryStatus, typeof(string));
        rows.Rows.Add("A", 2d, 7, "Live");
        var result = definition.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow)
            .Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        var text = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>());
        Assert.Equal("MS Shell Dlg", text.Appearance.FontFamily);
        Assert.Equal(1, Assert.IsType<int>(text.ScalarValue));
        Assert.Contains(result.Diagnostics, issue => issue.Code == blocked.Code && issue.LossKind == OfficeConversionLossKind.Approximation);

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var rdl = XDocument.Load(output);
        XNamespace ns = rdl.Root!.Name.Namespace;
        var count = Assert.Single(rdl.Descendants(ns + "Textbox"), box => box.Descendants(ns + "Value")
            .Any(value => value.Value.StartsWith("=Count(Fields!Accounts_Identifier.Value,", StringComparison.Ordinal)));
        Assert.Equal("MS Shell Dlg", Assert.Single(count.Descendants(ns + "FontFamily")).Value);
    }

    private static ReportDefinition ReadSummaryOperationsReport(int countWidth = 4, bool printAllSummaries = false,
        bool useShellDialogFont = false, bool integerAlias = false, int groupSummaryIndex = 4, byte[]? reportHeaderExtra = null,
        bool? numericSwitch = null) {
        var unset = Reference(string.Empty, 0, 0xffff);
        string[] names = ["Avg of " + SummaryAmount, "StdDev of " + SummaryAmount, "Min of " + SummaryAmount, "Max of " + SummaryAmount,
            "Count of " + SummaryIdentifier, "DistinctCount of " + SummaryIdentifier];
        byte[] shellDialogFont = [
            .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("MS Shell Dlg"), [0, 0, 1, 0, 10, 0, 0, 0, 0, 0, 0], Word(400), Dword(200)),
            .. Record(0x0102)
        ];
        byte[] PrintSummary(string name, int ordinal, int column, int decimals, bool nonNegative = false) => [
            .. Record(0x009f, NativeTextGeometry(1100, 250), Reference(name, 2, ordinal), new byte[6], Word(ordinal), [2]),
            .. NativeTextProperties(true, unset, left: 1120 * column, top: 0),
            .. (useShellDialogFont && ordinal == 4 ? shellDialogFont : NativeTextFont()),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset), .. Record(0x00f9),
            .. Record(0x00f9, Record(0x00f8, Word(0), [nonNegative ? (byte)3 : (byte)1], Word(nonNegative ? 0 : 1), Word(1),
                Word(decimals), [nonNegative ? (byte)11 : (byte)9, 0], Word(0), [0], Name(","), Name("."),
                Name(nonNegative ? "$" : string.Empty), Word(0), new byte[4], Name("<Default Format>"),
                nonNegative ? [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0] : []), UnsetTextReferences(14)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[][]? groupFooters = printAllSummaries ? [
            .. names.Select((name, index) => PrintSummary(name, index, index, index < 4 ? 2 : 0, nonNegative: index == 4)),
            PrintSummary("Avg of @Adjusted amount", 12, 6, 2)
        ] : null;
        byte[][]? reportFooters = printAllSummaries
            ? names.Select((name, index) => PrintSummary(name, index + names.Length, index, index < 4 ? 2 : 0)).ToArray()
            : null;
        string formula = numericSwitch is bool eager
            ? $@"Switch ({{{SummaryIdentifier}}} = 7, 10, {{{SummaryIdentifier}}} = 7, 99, {{{SummaryIdentifier}}} = 9, {(eager ? "{" + SummaryAmount + "}" : "6")}, true, 3)"
            : integerAlias ? "{" + SummaryIdentifier + "}" : "{" + SummaryAmount + "} + 5";
        byte[][] references = numericSwitch switch {
            true => [Reference(SummaryIdentifier, 0, 2), Reference(SummaryAmount, 0, 1)],
            false => [Reference(SummaryIdentifier, 0, 2)],
            null => [integerAlias ? Reference(SummaryIdentifier, 0, 2) : Reference(SummaryAmount, 0, 1)]
        };
        return ReadGroupCaption(inHeader: false,
            footerObject: PrintSummary(names[groupSummaryIndex], groupSummaryIndex, 0, groupSummaryIndex < 4 ? 2 : 0), producerMajor: 14,
            footerObjects: groupFooters, reportFooterObjects: reportFooters, reportHeaderExtra: reportHeaderExtra,
            recordSelection: Formula("Record Selection", 1, "{" + SummaryStatus + "} = \"Live\"",
                dependency: Reference(SummaryStatus, 0, 3), flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]),
            extraProgram: [.. Field("Amount", CrystalSavedFieldType.Number), .. Field("Identifier", CrystalSavedFieldType.Int32),
                .. Field("Status", CrystalSavedFieldType.String),
                .. Calculated("Adjusted amount", formula, CrystalSavedFieldType.Number, false, true, references),
                .. Summaries(1), .. Summaries(0), .. NativeRecordSummary(1, "@Adjusted amount", 6, 6, 8, 1, pool: 1)]);

        byte[] Summaries(int level) => [
            .. NativeRecordSummary(1, SummaryAmount, 1, 6, 8, level), .. NativeRecordSummary(3, SummaryAmount, 1, 6, 8, level),
            .. NativeRecordSummary(5, SummaryAmount, 1, 6, 8, level), .. NativeRecordSummary(4, SummaryAmount, 1, 6, 8, level),
            .. NativeRecordSummary(6, SummaryIdentifier, 2, 4, countWidth, level), .. NativeRecordSummary(9, SummaryIdentifier, 2, 4, 4, level)
        ];
    }

    private static byte[] NativeRecordSummary(byte operation, string field, int ordinal, byte type, int width, int level, byte pool = 0) =>
        Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(type), Word(width), Dword(1), [0], Dword(width)),
            [operation, 0, 0, 0], Reference(field, pool, ordinal), Reference(string.Empty, 0, 0xffff), new byte[4]),
            Word(1), Word(level));
}
