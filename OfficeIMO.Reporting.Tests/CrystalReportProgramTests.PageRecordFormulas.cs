using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlPageFormulasUseTypedFieldsFromTheSameFirstOrLastRecord() {
        using var source = PageRecordFormulas();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Locale", typeof(int));
        rows.Columns.Add("Items.Address", typeof(string));
        rows.Columns.Add("Items.Rate", typeof(double));
        rows.Rows.Add(10, "D", 9, "D | %25", -0.004d);
        rows.Rows.Add(40, "A", 9, "München|%7C", 1234.125d);
        rows.Rows.Add(20, "C", 9, DBNull.Value, 8d);
        rows.Rows.Add(30, "B", 11, string.Empty, -1234.625d);
        var options = new ReportRunOptions { Data = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        var result = plan.Prepare(options).Run();
        Assert.Collection(result.Pages,
            page => Assert.Equal(new[] { "DE München|%7C 1,234.13", "A", "B", "Other  -1,234.63" }, Text(page)),
            page => Assert.Equal(new[] { string.Empty, "C", "D", "DE D | %25 -0.00" }, Text(page)));
        rows.Rows[1]["Items.Locale"] = 42;
        Assert.Equal(new[] { "A", "B", "Other  -1,234.63" }, Text(plan.Prepare(options).Run().Pages[0]));

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_RECORD_LIMIT" &&
            item.LossKind == OfficeConversionLossKind.Omission);
        var document = XDocument.Load(output);
        XNamespace ns = document.Root!.Name.Namespace;
        var box = Assert.Single(document.Descendants(ns + "Body").Descendants(ns + "Textbox"),
            item => item.Element(ns + "Visibility")?.Element(ns + "Hidden")?.Value == "true");
        string packed = Assert.Single(box.Descendants(ns + "Value")).Value;
        Assert.All(new[] { "Locale", "Address", "Rate" }, field => Assert.Contains($"Fields!Items_{field}.Value", packed));
        string name = (string)box.Attribute("Name")!;
        AssertPageValue("PageHeader", "First");
        AssertPageValue("PageFooter", "Last");
        string hidden = Assert.Single(document.Descendants(ns + "PageHeader").Descendants(ns + "Hidden"),
            value => value.Value.StartsWith("=", StringComparison.Ordinal)).Value;
        Assert.Contains($"First(ReportItems!{name}.Value)", hidden);
        Assert.Single(hidden.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));

        void AssertPageValue(string band, string aggregate) {
            string value = Assert.Single(document.Descendants(ns + band).Descendants(ns + "Value")).Value;
            Assert.Contains($"{aggregate}(ReportItems!{name}.Value)", value);
            Assert.Single(value.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));
        }

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    private static MemoryStream PageRecordFormulas() {
        byte[] fields = [.. Field("Locale", CrystalSavedFieldType.Int32), .. Field("Address", CrystalSavedFieldType.String),
            .. Field("Rate", CrystalSavedFieldType.Number)];
        byte[] formulas = [.. Calculated("Page label", "Switch({Items.Locale} = 9, 'DE ', True, 'Other ') + " +
            "{Items.Address} + ' ' + ToText({Items.Rate})", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Locale", 0, 2), Reference("Items.Address", 0, 3), Reference("Items.Rate", 0, 4)], textBytes: 160),
            .. PrintCondition("Object_Visibility", 22, "{Items.Locale} = 42 Or {Items.Rate} = 0",
                [Reference("Items.Locale", 0, 2), Reference("Items.Rate", 0, 4)], 1, 9)];
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas, extraFields: fields),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(headerName: "@Page label", headerIndex: 7, conditionalPageHeader: false, includeReportFooter: false,
                pageHeaderObject: DiscountVisibilityField("@Page label", 7, 8, numeric: false, left: 0, width: 5000),
                pageFooterName: "@Page label", pageFooterIndex: 7, pageHeight: 2300)];
        return BlankSectionReport(contents);
    }
}
