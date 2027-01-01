using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, "Exact,Zero,Lowercase,Blank label")]
    [InlineData(true, "Exact,Zero")]
    public void NativeFieldSelectionKeepsTheSameRowsInDataPrintAndRdl(bool withTextClause, string labels) {
        string predicate = "{Items.Code} = {Items.Other}" + (withTextClause ? " and {Items.Status} = \"STD\"" : "");
        using var source = NativeFieldSelectionReport(predicate, withTextClause);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Other", typeof(int));
        rows.Columns.Add("Items.Status", typeof(string));
        rows.Rows.Add(7, "Exact", 7, "STD");
        rows.Rows.Add(7, "Different", 8, "STD");
        rows.Rows.Add(0, "Zero", 0, "STD");
        rows.Rows.Add(1, "Lowercase", 1, "std");
        rows.Rows.Add(2, "Blank label", 2, DBNull.Value);
        rows.Rows.Add(DBNull.Value, "Null pair", DBNull.Value, "STD");
        rows.Rows.Add(0, "Null right", DBNull.Value, "STD");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9d);

        var prepared = definition.Compile(ReportOutputs.ExcelData | ReportOutputs.Pdf).Prepare(options);
        var result = prepared.Run();
        string[] expected = labels.Split(',');
        Assert.Equal(expected, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<string>(row["Items.Label"])));
        Assert.Equal(expected, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        Assert.Equal(7, rows.Rows.Count);

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        var filter = Assert.Single(xml.Descendants(ns + "Filter"));
        string expression = filter.Element(ns + "FilterExpression")!.Value;
        Assert.Contains("Fields!Items_Code.Value", expression);
        Assert.Contains("Fields!Items_Other.Value", expression);
        Assert.Contains("IsNothing(", expression);
        Assert.Equal(withTextClause, expression.Contains("System.String.CompareOrdinal", StringComparison.Ordinal));
        Assert.Equal(withTextClause, expression.Contains("Fields!Items_Status.Value", StringComparison.Ordinal));
        Assert.Equal("true", Assert.Single(filter.Descendants(ns + "FilterValue")).Value);
    }

    [Fact]
    public void NumericTextInANestedSelectionCannotChangeMembershipInRdl() {
        using var source = NativeFieldSelectionReport(
            "{Items.Other} > 0 And ToText({Items.Code} / {Items.Other}, 2) = '1.01'", false);
        var report = CrystalReport.LoadReport(source, [], useSavedData: false, 360).Definition;
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(201, "Included", 200, "Open");
        rows.Rows.Add(200, "Excluded", 200, "Open");
        var options = new ReportData {
            Tables = { ["Records"] = rows },
            Culture = System.Globalization.CultureInfo.GetCultureInfo("en-US")
        };
        options.Parameters.Set("LanguageCode", 9d);
        var result = report.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal("Included", Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Label"]);
        using var rdl = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_FILTER"
            && item.Location == "Record Selection" && item.LossKind == OfficeConversionLossKind.Failure);
        Assert.Equal(0, rdl.Length);
    }

    [Fact]
    public void StandaloneIntegerSelectionRunsBeforeBothPrintAndDataExport() {
        const string expression = "If IsNull({Items.Code}) Then True Else Abs({Items.Code} - 11) = 1";
        using var source = NativeFieldSelectionReport(expression, false, singleColumn: true);
        var report = CrystalReport.Load(source);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(10, "Lower", 7, "Open");
        rows.Rows.Add(11, "Equal", 8, "Open");
        rows.Rows.Add(12, "Upper", 9, "Closed");
        rows.Rows.Add(DBNull.Value, "Missing", 10, DBNull.Value);
        var data = new ReportData { Tables = { ["Records"] = rows } };
        data.Parameters.Set("LanguageCode", 9d);

        var result = report.Compile(ReportOutputs.ExcelData | ReportOutputs.Pdf).Prepare(data).Run();
        string[] expected = ["Lower", "Upper", "Missing"];
        Assert.Equal(expected, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(r => (string)r["Items.Label"]));
        Assert.Equal(expected, result.Pages.SelectMany(p => p.Items).OfType<PlacedReportText>().Select(t => t.Value));
        Assert.Equal(4, rows.Rows.Count);
    }

    [Fact]
    public void ParameterizedRowFormulasFilterBeforeLayoutAndFailClosedOnAnUntranslatableFilter() {
        const string expression = "If IsNull({Items.Other}) Then False Else "
            + "Abs({Items.Code} - {?LanguageCode}) = 1 And {Items.Status} Like 'O*' And {Items.Other} > 0";
        using var source = NativeFieldSelectionReport(expression, true, parameterized: true);
        var report = CrystalReport.LoadReport(source, [], useSavedData: false, 360).Definition;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Other", typeof(int));
        rows.Columns.Add("Items.Status", typeof(string));
        rows.Rows.Add(10, "Lower", 2, "Open");
        rows.Rows.Add(12, "Upper", 1, "open");
        rows.Rows.Add(11, "Same", 3, "Open");
        rows.Rows.Add(12, "Missing", DBNull.Value, "Open");
        rows.Rows.Add(12, "Other", 2, "Closed");
        var plan = report.Compile(ReportOutputs.ExcelData | ReportOutputs.Pdf);
        Check(11, ["Lower", "Upper"]);
        Check(9, ["Lower"]);
        Assert.Equal("REPORT_PARAMETER_RANGE", Assert.Throws<ReportException>(() => plan.Prepare(Options(12))).Code);

        using var rdl = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_TEXT_CONDITIONS"
            && item.Location == "Record Selection" && item.LossKind == OfficeConversionLossKind.Failure);
        Assert.Equal(0, rdl.Length);

        ReportData Options(double parameter) {
            var options = new ReportData { Tables = { ["Records"] = rows } };
            options.Parameters.Set("LanguageCode", parameter);
            return options;
        }

        void Check(double parameter, string[] expected) {
            var result = plan.Prepare(Options(parameter)).Run();
            Assert.Equal(expected, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<string>(row["Items.Label"])));
            Assert.Equal(expected, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        }
    }

    [Theory]
    [InlineData("{Items.Code} = {Items.Missing}", false, 14, "Unlisted record selection field")]
    [InlineData("{Items.Code} = 7", false, 14, "Unused record selection field")]
    [InlineData("{Items.Code} = {Items.Other}", false, 11, "Unresolved selection parameter")]
    public void NativeFieldSelectionRejectsUnqualifiedRowBindings(string predicate, bool withTextClause, int producer, string reason) {
        using var source = NativeFieldSelectionReport(predicate, withTextClause, producer);
        var error = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(source, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message);
    }

    private static MemoryStream NativeFieldSelectionReport(string predicate, bool withTextClause, int producer = 14,
        bool parameterized = false, bool singleColumn = false) {
        byte[][] references = [Reference("Items.Code", 0, 0),
            .. (singleColumn ? Array.Empty<byte[]>() : new[] { Reference("Items.Other", 0, 2) }),
            .. (parameterized ? new[] { Reference("?LanguageCode", 5, 0) } : Array.Empty<byte[]>()),
            .. (withTextClause ? new[] { Reference("Items.Status", 0, 3) } : Array.Empty<byte[]>())];
        byte[] attributes = new byte[19];
        attributes[2] = 1;
        // The compound selection stores the active flag while the direct equality can omit it.
        if (withTextClause) attributes[10] = 1;
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(references.Length), references.SelectMany(reference => reference).ToArray(), FormulaSource(predicate), [1], attributes), new byte[4]);
        byte[] contents = [.. Record(0x0064, Word(producer), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: selection,
                extraFields: [.. Field("Other", CrystalSavedFieldType.Int32), .. Field("Status", CrystalSavedFieldType.String)],
                extraFormulas: [
                    .. Calculated("Source status", "{Items.Status}", CrystalSavedFieldType.String, hasFormula: false, hasField: true,
                        [Reference("Items.Status", 0, 3)]),
                    .. singleColumn ? Calculated("Other value", "{Items.Other}", CrystalSavedFieldType.Number,
                        hasFormula: false, hasField: true, [Reference("Items.Other", 0, 2)]) : []
                ]),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 6000)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
