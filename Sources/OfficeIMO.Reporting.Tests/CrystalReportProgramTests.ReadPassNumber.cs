using System.Data;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeReadPassNumberRemainsWithItsRecordAfterSelectionAndSorting(bool basic) {
        using var source = ReadPassNumberReport(basic: basic);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Adjustment", typeof(double));
        rows.Rows.Add(20d, "First source record", "Use", 0d);
        rows.Rows.Add(100d, "Local filter excludes this", "Skip", 50d);
        rows.Rows.Add(30d, "First displayed record", "Use", -5d);
        rows.Rows.Add(10d, "Null operand", "Use", DBNull.Value);
        rows.Rows.Add(5d, "Last source record", "Use", 0d);
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData | ReportOutputs.Json)
            .Prepare(options);

        object?[] values = basic ? [130d, 40d, null, 140d] : [65d, 20d, null, 70d];
        foreach (var run in new[] { prepared.Run(), prepared.Run() }) {
            Assert.Equal(values, run.Pages.Select(page => Assert.IsType<PlacedReportText>(Assert.Single(page.Items)).ScalarValue));
            Assert.Equal(values, Assert.Single(run.FlowSections).Body.Select(band =>
                Assert.IsType<PlacedReportText>(Assert.Single(band.Items)).ScalarValue));
            Assert.Equal(new[] { 30d, 20d, 10d, 5d }, Assert.Single(run.Tables).Rows.Cast<DataRow>().Select(row => (double)row[0]));
        }
        using var data = new MemoryStream();
        prepared.Run().SaveAsDataJson(data);
        Assert.Contains("\"field\":\"@Reading\",\"operation\":\"sum\",\"type\":\"double\",\"value\":" + (basic ? "310" : "155"),
            Encoding.UTF8.GetString(data.ToArray()));

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION" &&
            item.Message.IndexOf("@Total reading", StringComparison.Ordinal) >= 0);
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());
    }

    [Fact]
    public void NativeReadPassNumberInARecordBoundHeaderIsBlankWhenNoRowsAreSelected() {
        using var source = ReadPassNumberReport(pageHeader: true);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Adjustment", typeof(double));
        rows.Rows.Add(100d, "Excluded", "Skip", 50d);
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        var header = Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(result.Pages).Items));
        Assert.Equal(string.Empty, header.Value);
        Assert.Null(header.ScalarValue);
        Assert.Empty(Assert.Single(result.Tables).Rows.Cast<DataRow>());
    }

    [Theory]
    [InlineData("Different", false, "Report variable binding")]
    [InlineData("Rolling", true, "Cyclic or deep formula dependency")]
    public void NativeReadPassNumberRejectsUnknownVariablesAndCyclicOperands(string variable, bool cyclic, string diagnostic) {
        using var source = ReadPassNumberReport(variable, cyclic);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(source, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    private static MemoryStream ReadPassNumberReport(string variable = "Rolling", bool cyclic = false, bool pageHeader = false, bool basic = false) {
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: flags);
        byte[] formulas = [
            .. Calculated("Total reading", basic
                ? "WhileReadingRecords\r\nGlobal Rolling As Number\r\nRolling = Rolling + {@Amount} * 2\r\nFormula = Rolling"
                : "global numbervar Rolling := Rolling + {@Amount};",
                CrystalSavedFieldType.Number, false, true, [Reference("@Amount", 1, 8)],
                fieldEvaluation: true, recurringGlobal: true, basicSyntax: basic),
            .. Calculated("Amount", "If {Items.Adjustment} <> 0 Then " + (cyclic ? "{@Reading}" : "{Items.Adjustment}") + " Else {Items.Code}",
                CrystalSavedFieldType.Number, false, true,
                [Reference("Items.Adjustment", 0, 3), .. (cyclic ? new[] { Reference("@Reading", 1, 9) } : []), Reference("Items.Code", 0, 0)]),
            .. Calculated("Reading", "{@Total reading}", CrystalSavedFieldType.Number, false, true, [Reference("@Total reading", 1, 7)])
        ];
        byte[] definition = [
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, recordSelection: selection,
                extraFields: [.. Field("Filter", CrystalSavedFieldType.String), .. Field("Adjustment", CrystalSavedFieldType.Number)],
                extraFormulas: formulas, additionalVariables: [variable]),
            .. Sort("Items.Code", 0, direction: 1),
            .. Record(0x007f, Record(0x007e, Record(0x0071, [0, 0, 0, 1, 0, 6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                new byte[4], Reference("@Reading", 1, 9), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(1), Word(0)),
            .. RecordScopedPageLayout(includePageHeader: pageHeader, headerName: "@Reading", headerIndex: 9, numericFurniture: true,
                conditionalPageHeader: false, includeReportFooter: false, pageHeight: 1250, displayedDetail: ("@Reading", 9, true, null))
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
