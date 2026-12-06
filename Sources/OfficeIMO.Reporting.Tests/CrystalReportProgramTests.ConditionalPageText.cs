using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlConditionalPageTextUsesOnlyTheChosenBranch() {
        using var source = ConditionalPageTextReport();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.ContactCode", typeof(int));
        rows.Columns.Add("Items.Address", typeof(string));
        rows.Columns.Add("Items.Contact", typeof(string));
        rows.Rows.Add(1, "Detail", 0, "Billing", DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        foreach (var (code, contact, expected) in new (int?, string?, string)[] {
            (0, null, "Billing"), (9, "Ada", "Billing Att: Ada"), (9, null, ""), (null, "Ada", "")
        }) {
            rows.Rows[0]["Items.ContactCode"] = (object?)code ?? DBNull.Value;
            rows.Rows[0]["Items.Contact"] = (object?)contact ?? DBNull.Value;
            var texts = Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>().Select(text => text.Value);
            Assert.Equal(new[] { expected, "Detail" }, texts);
        }

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(output);
        XNamespace ns = document.Root!.Name.Namespace;
        string title = Assert.Single(document.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value;
        Assert.Contains("If(CBool(", title);
        Assert.Single(title.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));
        string sourceValue = Assert.Single(document.Descendants(ns + "Body").Descendants(ns + "Value"),
            value => value.Value.Contains("System.String.Join", StringComparison.Ordinal)).Value;
        Assert.All(new[] { "Address", "ContactCode", "Contact" }, field => Assert.Contains($"Fields!Items_{field}.Value", sourceValue));
    }

    private static MemoryStream ConditionalPageTextReport() {
        byte[] fields = [.. Field("ContactCode", CrystalSavedFieldType.Int32), .. Field("Address", CrystalSavedFieldType.String),
            .. Field("Contact", CrystalSavedFieldType.String)];
        byte[] formulas = [
            .. Calculated("Contact line", "If {Items.ContactCode} <> 0 Then ' Att: ' + {Items.Contact} Else ''",
                CrystalSavedFieldType.String, false, true, [Reference("Items.ContactCode", 0, 2), Reference("Items.Contact", 0, 4)]),
            .. Calculated("Billing address", "{Items.Address} + {@Contact line}", CrystalSavedFieldType.String, true, true,
                [Reference("Items.Address", 0, 3), Reference("@Contact line", 1, 7)], textBytes: 120)
        ];
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas, extraFields: fields),
            .. RecordScopedPageLayout(headerName: "@Billing address", headerIndex: 8, conditionalPageHeader: false, includeReportFooter: false,
                pageHeight: 3500)];
        return BlankSectionReport(contents);
    }
}
