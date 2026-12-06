using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlNumericScalarReportsTheFiniteParameterConstraint() {
        byte[] source = [.. DeclarativeDefinition(additionalParameter: LanguageParameter("Amount@", 1, command: true),
                extraFormulas: Calculated("Adjust", "If {?Amount@} > 0 Then {?Amount@} Else 0", CrystalSavedFieldType.Number,
                    false, false, [Reference("?Amount@", 5, 1)])),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@Adjust", 7, true, null))];
        using var native = BlankSectionReport(source);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        Assert.False(Assert.Single(definition.Parameters, item => item.Name == "Amount@").AcceptsValue(double.PositiveInfinity));

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var limits = Assert.Single(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PARAMETER_LIMITS" &&
            item.Location == "Amount@" && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains("finite", limits.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RdlFooterCaptionUsesCalculatedNumericVisibilityAndItsNullFallback() {
        using var source = NumericReportFooter(guardNull: true, conditionalVisibility: true);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Foreign", typeof(double));
        rows.Columns.Add("Items.Local", typeof(double));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(5, "Last selected", 9.5d, 70d, "Use");
        rows.Rows.Add(90, "Input last", 100d, 110d, "Use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        var plan = definition.Compile(ReportOutputs.Pdf);
        foreach (var (language, foreign, local, visible) in new (double, double?, double?, bool)[] {
            (9, 9.5, 0, true), (11, 9.5, 0, false), (9, 0, 0, false), (9, null, null, false)
        }) {
            options.Parameters.Set("LanguageCode", language);
            rows.Rows[0]["Items.Foreign"] = (object?)foreign ?? DBNull.Value;
            rows.Rows[0]["Items.Local"] = (object?)local ?? DBNull.Value;
            var texts = plan.Prepare(options).Run().Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(item => item.Value);
            Assert.Equal(visible ? new[] { "Input last", "Last selected", "Freight" } : new[] { "Input last", "Last selected" }, texts);
        }

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        var footer = report.Descendants(ns + "Tablix").Last();
        var box = Assert.Single(footer.Descendants(ns + "Textbox"));
        string hidden = box.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value;
        Assert.Contains("Parameters!LanguageCode.Value", hidden);
        Assert.Contains("Last(Fields!Items_Foreign.Value,", hidden);
        Assert.Equal("Freight", box.Descendants(ns + "Value").Single().Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RdlNumericFooterPreservesCrystalConditionalAndNullSemantics(bool guardNull) {
        using var source = NumericReportFooter(guardNull);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Foreign", typeof(double));
        rows.Columns.Add("Items.Local", typeof(double));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(5, "Last selected", 9.5d, 70d, "Use");
        rows.Rows.Add(1, "Excluded", 120d, 130d, "Skip");
        rows.Rows.Add(90, "Input last", 100d, 110d, "Use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        foreach (var (foreign, local, expected) in new (double?, double?, string)[] {
            (9.5, 70, "9.50"), (0, 70, "70.00"), (null, 70, guardNull ? "70.00" : ""),
            (-8.25, null, "-8.25"), (0, null, "")
        }) {
            rows.Rows[0]["Items.Foreign"] = (object?)foreign ?? DBNull.Value;
            rows.Rows[0]["Items.Local"] = (object?)local ?? DBNull.Value;
            var texts = plan.Prepare(options).Run().Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(item => item.Value);
            Assert.Equal(new[] { "Input last", "Last selected", expected }, texts);
        }

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        var footer = report.Descendants(ns + "Tablix").Last();
        string region = (string)footer.Attribute("Name")!;
        var run = Assert.Single(footer.Descendants(ns + "TextRun"));
        string formula = run.Element(ns + "Value")!.Value;
        Assert.All(new[] { "Foreign", "Local" }, field => Assert.Contains($"Last(Fields!Items_{field}.Value, \"{region}\")", formula));
        Assert.Equal("F2", run.Element(ns + "Style")?.Element(ns + "Format")?.Value);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_RANGE");
    }

    private static MemoryStream NumericReportFooter(bool guardNull, bool conditionalVisibility = false) {
        byte[] fields = [.. Field("Foreign", CrystalSavedFieldType.Number), .. Field("Local", CrystalSavedFieldType.Number),
            .. Field("Filter", CrystalSavedFieldType.String)];
        string test = guardNull ? "(IsNull({Items.Foreign}) <> True) And {Items.Foreign} <> 0" : "{Items.Foreign} <> 0";
        byte[] formulas = Calculated("ClosingNumber", $"If {test} Then {{Items.Foreign}} Else {{Items.Local}}",
            CrystalSavedFieldType.Number, false, true, [Reference("Items.Foreign", 0, 2), Reference("Items.Local", 0, 3)]);
        if (conditionalVisibility) {
            formulas = [.. formulas, .. TextFormula("ClosingCaption", "'Freight'", "Freight".Length),
                .. PrintCondition("Object_Visibility", 22, "{?LanguageCode} = 11 Or {@ClosingNumber} = 0",
                    [Reference("?LanguageCode", 5, 0), Reference("@ClosingNumber", 1, 7)], 1, 9)];
        }
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] source = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFields: fields, extraFormulas: formulas,
                recordSelection: Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
                    dependency: Reference("Items.Filter", 0, 4), flags: flags)),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(footerName: "@ClosingNumber", footerIndex: 7, includePageHeader: false, pageHeight: 3500,
                numericFurniture: true, reportFooterObject: conditionalVisibility
                    ? DiscountVisibilityField("@ClosingCaption", 8, 9, numeric: false, left: 0) : null)];
        return BlankSectionReport(source);
    }
}
