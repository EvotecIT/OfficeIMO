using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(12034, -604, "12034 1 von 2", "-604 2 af 2")]
    [InlineData(0, null, "0 1 von 2", "")]
    public void RdlIntegerMaskAndPageCountersUseThePhysicalPageAndItsFirstRecord(int first, int? last,
        string firstHeader, string lastHeader) {
        using var source = IntegerPageFormulas();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Document", typeof(int));
        rows.Rows.Add(4, "D", 99);
        rows.Rows.Add(3, "C", (object?)last ?? DBNull.Value);
        rows.Rows.Add(2, "B", 99);
        rows.Rows.Add(1, "A", first);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("de-DE") };
        options.Parameters.Set("LanguageCode", 11d);
        var pages = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages;
        Assert.Collection(pages,
            page => Assert.Equal(new[] { firstHeader, "A", "B" }, page.Items.OfType<PlacedReportText>().Select(item => item.Value)),
            page => Assert.Equal(new[] { lastHeader, "C", "D" }, page.Items.OfType<PlacedReportText>().Select(item => item.Value)));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(output);
        XNamespace ns = document.Root!.Name.Namespace;
        string header = Assert.Single(document.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value;
        Assert.Contains(".ToString(\"0\", System.Globalization.CultureInfo.CurrentCulture)", header);
        Assert.Contains("Globals!PageNumber", header);
        Assert.Contains("Globals!TotalPages", header);
        Assert.Single(header.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));
    }

    [Fact]
    public void RdlPageCountersAloneKeepTheHeaderOutsideTheTablix() {
        using var source = IntegerPageFormulas(recordScoped: false);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(output);
        XNamespace ns = document.Root!.Name.Namespace;
        string header = Assert.Single(document.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value;
        Assert.Contains("Globals!PageNumber", header);
        Assert.Contains("Globals!TotalPages", header);
        Assert.DoesNotContain("ReportItems!", header);
    }

    private static MemoryStream IntegerPageFormulas(bool recordScoped = true) {
        const string page = "ToText(PageNumber,'#')";
        const string total = "ToText(TotalPageCount,'#')";
        byte[] formulas = [
            .. Calculated("Document caption", "ToText({Items.Document},'#')", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Document", 0, 2)]),
            .. Calculated("Numbered caption", recordScoped ? $"{{@Document caption}} + ' ' + {page} + " +
                $"Switch({{Items.Label}} = 'A', ' von ', True, ' af ') + {total}" : $"{page} + ' of ' + {total}",
                CrystalSavedFieldType.String, false, true, recordScoped ? [Reference("@Document caption", 1, 7),
                    Reference("Page Number", 3, 17), Reference("Items.Label", 0, 1), Reference("Total Page Count", 3, 15)]
                    : [Reference("Page Number", 3, 17), Reference("Total Page Count", 3, 15)], printPhase: true)
        ];
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas,
                extraFields: Field("Document", CrystalSavedFieldType.Int32)),
            .. Sort("Items.Code", 0, direction: 0),
            .. RecordScopedPageLayout(headerName: "@Numbered caption", headerIndex: 8, conditionalPageHeader: false,
                includeReportFooter: false, pageHeight: 2000)];
        return BlankSectionReport(contents);
    }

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
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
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
