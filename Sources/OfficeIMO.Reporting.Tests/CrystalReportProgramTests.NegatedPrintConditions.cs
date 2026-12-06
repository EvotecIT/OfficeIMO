using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeNegatedSectionConditionKeepsNullFallbackAndExportsEditableVisibility() {
        byte[] formulas = [
            .. Calculated("Row", "{Items.Code}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Code", 0, 0)]),
            .. PrintCondition("Section_Visibility", 22, "Not ({Items.Label} = 'Include' Or {Items.Label} = 'Other')",
                [Reference("Items.Label", 0, 1)], 1)
        ];
        using var native = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formulas),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                conditionalDetail: true, displayedDetail: ("@Row", 7, true, null))]);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(11, "Include");
        rows.Rows.Add(12, "Skip");
        rows.Rows.Add(13, "Other");
        rows.Rows.Add(14, DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        Assert.Equal(new object?[] { 11d, 13d }, PrintedValues(definition.Compile(ReportOutputs.Pdf).Prepare(options)));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(output);
        string hidden = Assert.Single(report.Descendants(report.Root!.Name.Namespace + "Hidden")).Value;
        Assert.Contains("Not CBool(", hidden, StringComparison.Ordinal);
        Assert.Contains("If(IsNothing(", hidden, StringComparison.Ordinal);
        Assert.Contains("Fields!Items_Label.Value", hidden, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Not ({Items.Label} = 'Hold' Or {Items.Label} = 'Wait')")]
    [InlineData("{Items.Label} = 'Open' Or Not ({Items.Label} = 'Hold' Or {Items.Label} = 'Wait')")]
    public void NativeNegatedFontConditionKeepsAuthoredColorsAndExportsEditableStyle(string predicate) {
        byte[] fields = Field("DisplayDate", CrystalSavedFieldType.DateTime);
        byte[] color = PrintCondition("Font_Color", 1, $"If {predicate} Then crRed Else crGreen",
            [Reference("Items.Label", 0, 1)], 1);
        using var native = BlankSectionReport([.. DeclarativeDefinition(extraFields: fields, extraFormulas: color),
            .. ConditionalDetailLayout(-1, 7, displayedField: ("Items.DisplayDate", 0, 2))]);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        foreach (var field in definition.Datasets.Single().FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        var date = new DateTime(2026, 12, 5);
        rows.Rows.Add(1, "Open", date);
        rows.Rows.Add(2, "Hold", date.AddDays(1));
        rows.Rows.Add(3, DBNull.Value, date.AddDays(2));
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var report = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new int?[] { 0xff0000, 0x008000, 0x0000ff },
            Assert.Single(report.Pages).Items.OfType<PlacedReportText>().Select(text => text.Appearance.TextRgb));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var editable = XDocument.Load(output);
        string style = Assert.Single(editable.Descendants(editable.Root!.Name.Namespace + "Color")).Value;
        Assert.Contains("Not CBool(", style, StringComparison.Ordinal);
        Assert.Contains("#0000FF", style, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#FF0000", style, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#008000", style, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void NativePageHeaderWithPageNumberExportsSeparateNegatedParameterSuppression() {
        byte[] formulas = [
            .. Calculated("Page", "ToText(PageNumber,'#')", CrystalSavedFieldType.String, false, false,
                [Reference("Page Number", 3, 17)], printPhase: true),
            .. PrintCondition("Section_Visibility", 22, "Not ({?LanguageCode} = 11)", [Reference("?LanguageCode", 5, 0)], 1)
        ];
        using var native = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formulas),
            .. RecordScopedPageLayout(headerIndex: 7, includeReportFooter: false)]);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(11, "Items");
        var plan = definition.Compile(ReportOutputs.Pdf);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        Assert.Equal(new object?[] { "1", "Items" }, PrintedValues(plan.Prepare(options)));
        options.Parameters.Set("LanguageCode", 9d);
        Assert.Equal(new object?[] { "Items" }, PrintedValues(plan.Prepare(options)));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        var header = Assert.Single(report.Descendants(ns + "PageHeader"));
        Assert.Contains("Globals!PageNumber", Assert.Single(header.Descendants(ns + "Value")).Value, StringComparison.Ordinal);
        string hidden = Assert.Single(header.Descendants(ns + "Hidden")).Value;
        Assert.Contains("Not CBool(", hidden, StringComparison.Ordinal);
        Assert.Contains("Parameters!LanguageCode.Value", hidden, StringComparison.Ordinal);
    }

    [Fact]
    public void NativeSharedBooleanConditionsHitTheEditableExpressionBudget() {
        const int depth = 50;
        byte[] formulas = [
            .. Calculated("Row", "{Items.Code}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Code", 0, 0)]),
            .. PrintCondition("Section_Visibility", 22, "{@Rule50}", [Reference("@Rule50", 1, 9 + depth)], 1),
            .. BooleanFormula("Rule0", "{Items.Label} = 'show'", Reference("Items.Label", 0, 1)),
            .. Enumerable.Range(1, depth).SelectMany(index => BooleanFormula($"Rule{index}",
                $"{{@Rule{index - 1}}} = {{@Rule{index - 1}}}", Reference($"@Rule{index - 1}", 1, 8 + index)))
        ];
        using var native = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formulas),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                conditionalDetail: true, displayedDetail: ("@Row", 7, true, null))]);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;
        var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_LIMIT");
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }
}
